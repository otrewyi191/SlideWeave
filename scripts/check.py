"""Read back generated PPTX, optionally verify the rendered pages. Python 3.9+."""
from pathlib import Path
import argparse
import io
import json
import posixpath
import re
import sys
import unicodedata
import zipfile
from xml.etree import ElementTree as ET

NS = {k: 'http://schemas.openxmlformats.org/'+v+'/2006/main'
      for k,v in [('a','drawingml'),('p','presentationml'),('s','spreadsheetml')]}
NS['c'] = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
RID = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'

def need(ok, reason):
    if not ok:
        raise ValueError(reason)

def read(z,name):
    need(z.getinfo(name).file_size < 30_000_000, 'XML 过大')
    raw=z.read(name)
    need(b'<!DOCTYPE' not in raw, '不支持 DTD')
    return ET.fromstring(raw)

def target(z,name):
    rel=posixpath.join(posixpath.dirname(name),'_rels',posixpath.basename(name)+'.rels')
    return {r.get('Id'):posixpath.normpath(posixpath.join(posixpath.dirname(name),
            r.get('Target'))).lstrip('/') for r in read(z,rel) if r.get('TargetMode')!='External'}

def norm(s):
    return re.sub(r'\s+', '', unicodedata.normalize('NFKC',s))

def content(el):
    return ''.join(n.text or '' for n in el.findall('.//a:t',NS))

def workbook(z,part,series,pg):
    chart=read(z,part)
    root=chart.find('.//c:externalData',NS)
    need(root is not None,pg+' 图表缺少嵌入工作簿')
    file=target(z,part)[root.get(RID)]
    need(z.getinfo(file).file_size < 20_000_000,pg+' 嵌入工作簿过大')
    with zipfile.ZipFile(io.BytesIO(z.read(file))) as data:
        strings=[''.join(i.itertext()) for i in read(data,'xl/sharedStrings.xml')]
        sheet=read(data,'xl/worksheets/sheet1.xml')
        cells={}
        for cell in sheet.findall('.//s:c',NS):
            v=cell.findtext('s:v','',NS)
            cells[cell.get('r')]=strings[int(v)] if cell.get('t')=='s' else float(v)
    columns=chart.findall('.//c:ser',NS)
    need(len(columns)==len(series),pg+' 系列数量错误')
    for index,(node,orig) in enumerate(zip(columns,series)):
        def cached(key):
            return [i.text for i in node.findall('c:'+key+'//c:pt/c:v',NS)]
        col=chr(66+index)
        need(cached('tx')==[orig['name']]==[cells[col+'1']],pg+' 系列名不符')
        need(cached('cat')==orig['labels']==[cells['A'+str(i+2)] for i in range(len(orig['labels']))],pg+' 类别不符')
        need([float(v) for v in cached('val')]==orig['values']==
             [cells[col+str(i+2)] for i in range(len(orig['values']))],pg+' 图表缓存、数据表与输入数值不一致')

def package(file,pages):
    with zipfile.ZipFile(file) as z:
        need(sum(i.file_size for i in z.infolist())<350_000_000, '解包后超过 350 MB，先压缩素材')
        need(z.testzip() is None,'压缩包校验失败')
        for n in z.namelist():
            if n.endswith(('.xml','.rels')): read(z,n)
        pres='ppt/presentation.xml'
        rels=target(z,pres)
        slides=[rels[n.get(RID)] for n in read(z,pres).findall('p:sldIdLst/p:sldId',NS)]
        need(len(slides)==len(pages),'页数不一致')
        for no,(part,page) in enumerate(zip(slides,pages),1):
            pg=f'第 {no} 页'
            sl=read(z,part)
            rel=target(z,part)
            note=read(z,next(v for v in rel.values() if '/notesSlides/' in v))
            lines=[content(x) for x in note.findall('.//p:sp[p:txBody]/p:txBody/a:p',NS)]
            need(lines[:5+len(page['sources'])]==['Notes',page['notes'],'','','Sources',*page['sources']], pg+' 备注或来源缺失')
            shapes={x.find('p:nvSpPr/p:cNvPr',NS).get('name'):content(x)
                    for x in sl.findall('.//p:sp',NS)}
            for box in page['boxes']:
                if 'text' in box:
                    need(norm(shapes.get(box['role'],''))==norm(box['text']),pg+' 文本缺失 '+box['role'])
                if box['role']=='Photo':
                    need(sl.find('.//p:pic',NS) is not None,pg+' 缺图')
                if box['role']=='Page number':
                    need(sl.find('.//a:fld[@type="slidenum"]',NS) is not None,pg+' 缺少原生页码')
                if box['role']=='Table':
                    rows=[[content(c) for c in r.findall('a:tc',NS)] for r in sl.findall('.//a:tbl/a:tr',NS)]
                    need(rows==box['rows'],pg+' 原生表格内容不符')
            if page.get('series'):
                ref=sl.find('.//c:chart',NS)
                need(ref is not None,pg+' 缺少原生图表')
                workbook(z,rel[ref.get(RID)],page['series'],pg)

def pdf_engine():
    try:
        import pymupdf
        return pymupdf
    except ImportError:
        try:
            import fitz
            if hasattr(fitz, 'Matrix') and hasattr(fitz, 'open'):
                return fitz
        except ImportError:
            pass
    raise ValueError('PDF 和渲染检查需要 PyMuPDF，请用当前解释器安装：python -m pip install PyMuPDF')

def duplicate_ticks(lines, left, width):
    """Look for a vertical column of right-aligned numeric ticks near the plot's left edge."""
    candidates=[(right,top,norm(text)) for x,top,right,bottom,text in lines
                if right < left+width*.18 and re.fullmatch(r'[+\-−]?[\d,.]+(?:E[+\-]?\d+)?%?',norm(text))]
    for right,_,_ in candidates:
        column=sorted((y,t) for r,y,t in candidates if abs(r-right)<1.5)
        if len(column)<3 or column[-1][0]-column[0][0]<60:
            continue
        return sorted({a for (y,a),(z,b) in zip(column,column[1:]) if a==b and z-y>5})
    return []

def inspect_pdf(pdf,pages,folder):
    fitz=pdf_engine()
    errors=[]
    with fitz.open(pdf) as doc:
        need(len(doc)==len(pages),'PDF 发生意外分页')
        for i,(page,spec) in enumerate(zip(doc,pages),1):
            pg=f'第 {i} 页 '
            page.get_pixmap(matrix=fitz.Matrix(1.5,1.5),alpha=False).save(folder/f'page-{i:02d}.png')
            fw,fh=page.rect.width/960,page.rect.height/540
            lines=[]
            for block in page.get_text('dict',flags=0)['blocks']:
                for obj in block.get('lines',[]):
                    x0,y0,x1,y1=obj['bbox']
                    text=''.join(s['text'] for s in obj['spans'])
                    if norm(text):
                        lines.append((x0/fw,y0/fh,x1/fw,y1/fh,text))
            for x0,y0,x1,y1,t in lines:
                if x0 < -1 or y0 < -3 or x1>961 or y1>543 or '\ufffd' in t:
                    errors.append(pg+'页面边界或字形异常 '+t)
            for b in spec['boxes']:
                x,y,w,h=(b[k] for k in ('x','y','w','h'))
                found=[l for l in lines if x-2<=(l[0]+l[2])/2<=x+w+2 and y-2<=(l[1]+l[3])/2<=y+h+2]
                label=pg+b['role']
                actual=norm(''.join(l[4] for l in found))
                if 'text' in b:
                    if actual!=norm(b['text']): errors.append(label+' 实际文本与预期不符，请查断行、遮挡或缺字')
                    for l,r,u,d,t in found:
                        if l<x-3 or u>x+w+3 or d>y+h+2 or r<y-.25*b['size']-1:
                            errors.append(label+' 文字超出预留位置 '+t)
                if 'rows' in b:
                    for row in b['rows']:
                        for cell in row:
                            if norm(cell) not in actual: errors.append(label+' 可能漏字 '+cell)
                if b['role']=='Chart':
                    repeats=duplicate_ticks(found,x,w)
                    if repeats:
                        errors.append(label+' 纵轴刻度重复 '+', '.join(repeats)+'，请提高刻度精度')
                    for s in spec['series']:
                        for key in s['labels']+([s['name']] if len(spec['series'])>1 else []):
                            if norm(key) not in actual: errors.append(label+' 图例或横轴缺失 '+key)
                    for a,l in enumerate(found):
                        for other in found[:a]:
                            dx=min(l[2],other[2])-max(l[0],other[0])
                            dy=min(l[3],other[3])-max(l[1],other[1])
                            if dx>2 and dy>min(l[3]-l[1],other[3]-other[1])*.45:
                                errors.append(label+' 标签疑似相交 '+l[4]+' / '+other[4])
    need(not errors,'\n'.join(errors))

def main():
    parser=argparse.ArgumentParser()
    parser.add_argument('output',type=Path)
    group=parser.add_mutually_exclusive_group()
    group.add_argument('--render',nargs='?',const='auto',choices=('auto','powerpoint','libreoffice'),
                       help='Windows 优先 PowerPoint，其余使用 LibreOffice')
    group.add_argument('--pdf',type=Path)
    parser.add_argument('--soffice',type=Path,help='指定自定义安装的 LibreOffice 可执行文件')
    args=parser.parse_args()
    if args.soffice and not args.render:
        parser.error('--soffice 需配合 --render 使用')
    folder=args.output.resolve()
    ppt=folder/'deck.pptx'
    pages=json.loads((folder/'layout.json').read_text(encoding='utf-8'))['pages']
    package(ppt,pages)
    print(f'{len(pages)} 页结构、文字、备注及适用的表格和图表数据已回读。')
    if args.render:
        from render import render
        pdf_engine()
        args.pdf=render(ppt,args.render,args.soffice)
    if args.pdf:
        inspect_pdf(args.pdf,pages,folder)
        print('PDF 文本及位置抽查通过。请继续逐页查看 page-*.png 的实际效果。')
    else:
        print('尚未检查渲染和实际标签位置。可加 --render 或 --pdf 同稿.pdf，再逐页查看预览。')

if __name__=='__main__':
    try:
        main()
    except Exception as exc:
        sys.exit(f'检查未完成或发现问题，{type(exc).__name__} {exc}')
