"""Read only top-level design signals from an authorized .pptx, without exporting its copy."""
import sys
import json
from pathlib import Path
from collections import Counter
from zipfile import ZipFile
from check import NS, RID, content, read, target, need

def points(value):
    return round(int(value)/12700,1)

def profile(src):
    result={'pages':[]}
    colors=Counter()
    fonts=Counter()
    with ZipFile(src) as z:
        need(len(z.filelist)<20000,'压缩包条目过多，请另存少量参考页')
        pres='ppt/presentation.xml'
        xml=read(z,pres)
        rel=target(z,pres)
        size=xml.find('p:sldSz',NS)
        result['sizePt']=[points(size.get(k)) for k in ('cx','cy')]
        slide_ids=xml.findall('p:sldIdLst/p:sldId',NS)
        need(len(slide_ids)<=200,'请先挑选代表性页面')
        for n,slide in enumerate(slide_ids,1):
            part=rel[slide.get(RID)]
            page=read(z,part)
            objects=[]
            tree=page.find('p:cSld/p:spTree',NS)
            for el in tree:
                kind=el.tag.split('}')[-1]
                if kind not in ('sp','pic','grpSp','graphicFrame','cxnSp'): continue
                if el.find('.//c:chart',NS) is not None: kind='chart'
                elif el.find('.//a:tbl',NS) is not None: kind='table'
                elif kind=='sp' and content(el): kind='text'
                info={'type':kind}
                frame=el.find('p:spPr/a:xfrm',NS)
                if frame is None: frame=el.find('p:xfrm',NS)
                if frame is None: frame=el.find('p:grpSpPr/a:xfrm',NS)
                if frame is not None:
                    off=frame.find('a:off',NS)
                    ext=frame.find('a:ext',NS)
                    if off is not None and ext is not None:
                        info['boxPt']=[points(off.get('x')),points(off.get('y')),points(ext.get('cx')),points(ext.get('cy'))]
                if kind=='text':
                    info['chars']=len(content(el))
                    sizes=[int(r.get('sz'))/100 for r in el.findall('.//a:rPr[@sz]',NS)]
                    if sizes: info['largestPt']=max(sizes)
                objects.append(info)
            fill=page.find('p:cSld/p:bg/p:bgPr/a:solidFill/a:srgbClr',NS)
            result['pages'].append({'page':n,'background':fill.get('val') if fill is not None else None,'objects':objects})
            colors.update(i.get('val') for i in page.findall('.//a:srgbClr[@val]',NS))
            for key in ('ea','latin'):
                fonts.update(i.get('typeface') for i in page.findall('.//a:'+key+'[@typeface]',NS) if i.get('typeface'))
    result.update(directColors=colors.most_common(16),directFonts=fonts.most_common(8))
    return result

if __name__=='__main__':
    if len(sys.argv)!=2: sys.exit('用法：python scripts/profile.py 参考.pptx')
    try:
        src=Path(sys.argv[1])
        need(src.suffix.lower()=='.pptx','请提供 .pptx 文件')
        sys.stdout.reconfigure(encoding='utf-8')
        print(json.dumps(profile(src),ensure_ascii=False,indent=2))
    except Exception as exc:
        sys.exit('无法读取参考稿，请确认是完整、未加密的 PPTX。'+' '.join(str(exc).split()))
