'use strict';
const fs=require('node:fs'), path=require('node:path');
const pptxgen=require('pptxgenjs'), Zip=require('jszip');
const { loadImage }=require('@napi-rs/canvas');
const {fontFor,wrap,bounds,clean,list,palette}=require('./layout.cjs');
const pt=(x,y,w,h)=>({x:x/72,y:y/72,w:w/72,h:h/72});
const xml=s=>s.replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;').replaceAll('"','&quot;');
function chartData(p,font) {
  if(!['column','line'].includes(p.kind)) throw Error('kind 仅支持 column 或 line');
  const labels=list(p.labels,2,7,'横轴').map(t=>clean(t,'横轴'));
  if(new Set(labels).size!==labels.length) throw Error('横轴类别重复');
  labels.forEach(t=>wrap(t,465/labels.length,13,font,false,1,'横轴 '+t));
  if (!['0','0.0','0.00','0%','0.0%','#,##0'].includes(p.format||'0')) throw Error('不支持这种数字格式，请检查 format');
  const percent=p.format?.endsWith('%');
  const series=list(p.series,1,2,'系列').map(s=>{
    const name=clean(s.name,'系列名');
    wrap(name,168,13,font,false,1,'系列名');
    if(!Array.isArray(s.values)||s.values.length!==labels.length||s.values.some(v=>!Number.isFinite(v)))
      throw Error(name+' 的数值与横轴不匹配或存在缺失值');
    if(percent && s.values.some(v=>Math.abs(v)>1)) throw Error('百分比请用小数。若比率超出 100%，请改用其他版式或专用图表。');
    return {name,labels,values:s.values};
  });
  if(new Set(series.map(s=>s.name)).size!==series.length) throw Error('图表系列名重复');
  if (series.length*labels.length>10) throw Error('标注拥挤，请拆图或换表');
  return series;
}
async function compile(data,dir) {
  const pres = new pptxgen();
  const font=fontFor(data.font);
  const C=palette(data.theme||'review',data.palette);
  for (const key of Object.keys(data)) {
    if(!['slides','font','theme','palette','title','audience','purpose'].includes(key))
      throw Error('未知顶层字段 '+key);
  }
  const pages=list(data.slides,1,100,'slides');
  pres.layout='LAYOUT_WIDE';
  pres.author='叙页 SlideWeave'; pres.title=clean(data.title,'title');
  pres.subject=clean(data.purpose,'purpose'); const audience=clean(data.audience,'audience');
  pres.theme={headFontFace:font,bodyFontFace:font,lang:'zh-CN'};
  const report={font,width:960,height:540,pages:[],warnings:[]};
  const titles=new Set();
  const base=fs.realpathSync(dir);
  for(const [index,p] of pages.entries()){
   try{
    const s=pres.addSlide(), num=index+1;
    const fields={
      cover:'kicker subtitle meta image alt imageSource',
      chart:'subtitle measure kind format labels series metric label body source',
      table:'subtitle columns rows widths body source',
      feature:'image alt imageSource metric label body source',
      actions:'subtitle items source', compare:'subtitle items source',
      exhibit:'subtitle image alt imageSource items source',brief:'subtitle lead body items source',
      focus:'subtitle metric label body limit source',decision:'kicker body next'
    };
    if(!Object.hasOwn(fields,p.layout)) throw Error('未知 layout '+p.layout);
    const accepted=new Set(('layout title notes sources '+fields[p.layout]).split(' '));
    for(const field in p) if(!accepted.has(field)) throw Error('该版式不接收字段 '+field+'，请重新分配内容');
    const dark=['cover','decision'].includes(p.layout);
    const page={layout:p.layout,boxes:[],title:clean(p.title,'标题')};
    if(titles.has(page.title)) throw Error('与前页标题重复，请合并或重写');
    titles.add(page.title);
    if(p.layout==='cover' && index) throw Error('封面只能放在首页');
    if(index>=2 && p.layout===pages[index-1].layout && p.layout===pages[index-2].layout) report.warnings.push('第 '+num+' 页连续三页同构，请检查是否需要合并或换版');
    const notes=clean(p.notes,'讲解备注');
    const src=list(p.sources,1,15,'sources').map(v=>clean(v,'来源'));
    if(notes===page.title || notes===p.subtitle) throw Error('备注应补充解释，不能照抄标题或副题');
    if(!['cover','decision'].includes(p.layout) && (/^(背景|分析|市场分析|项目介绍|未来展望|解决方案|研究结论|核心优势|工作总结|下一步计划)$/.test(p.title)||p.title.length<5)) report.warnings.push('第 '+num+' 页标题可能只有栏目名，请补充判断');
    report.pages.push(page);
    const background=dark?C.ink:C.paper;
    s.background={color:background};
    const mark=(role,x,y,w,h,extra={})=>{
      const b={role,x,y,w,h,...extra};
      bounds(b,page.boxes);page.boxes.push(b);return pt(x,y,w,h);
    };
    function text(role,value,x,y,w,size,rows=1,color=C.ink,bold=false,align='left') {
      const lines=wrap(clean(value,role),w,size,font,bold,rows,role);
      const h=Math.ceil(size*1.48*lines.length);
      const content=lines.join('\n');
      if(lines.length>1 && lines.at(-1).length<3) report.warnings.push('第 '+num+' 页 '+role+' 末行过短，建议改写');
      s.addText(content,{...mark(role,x,y,w,h,{text:content,size}),objectName:role,fontFace:font,
        fontSize:size,color,bold,align,valign:'top',margin:0,paraSpaceAfter:0,paraSpaceBefore:0,
        wrap:false,lang:'zh-CN',isTextBox:true});
    }
    async function photo(x,y,w,h,mode='cover') {
      const rel=clean(p.image,'image');
      if (path.isAbsolute(rel)||rel.includes(':')||rel.includes('\\')||rel.split('/').includes('..')||!/\.(png|jpe?g)$/i.test(rel)) throw Error('图片限 JSON 同目录或子目录下的 PNG、JPEG 文件，路径分隔符用 /');
      const file=fs.realpathSync(path.join(base,rel));
      if(!file.startsWith(base+path.sep) || fs.statSync(file).size>20000000) throw Error('图片路径越界或超过 20 MB');
      const bytes=fs.readFileSync(file), isPng=bytes.subarray(0,8).toString('hex')==='89504e470d0a1a0a';
      if(!isPng&&bytes.subarray(0,3).toString('hex')!=='ffd8ff') throw Error('图片格式与扩展名不符');
      const img=await loadImage(bytes);
      const r=img.width/img.height;
      const description=clean(p.alt,'alt');
      if(Math.min(img.width/w,img.height/h)<1) report.warnings.push('第 '+num+' 页图片分辨率偏低');
      const box=mark('Photo',x,y,w,h);
      s.addImage({data:'data:image/'+(isPng?'png':'jpeg')+';base64,'+bytes.toString('base64'),x:box.x,y:box.y,w:r*5,h:5,
        sizing:{type:mode,w:box.w,h:box.h},objectName:'Photo',altText:description});
      src.push(clean(p.imageSource,'imageSource'));
    }
    const header=()=>{
      text('Title',p.title,48,25,864,32,1,C.ink,true);
      text('Subtitle',p.subtitle,49,85,862,17,1,C.dim);
    };
    const footer=(x=48,w=855)=>{
      text('Source',p.source,x,502,w,10.5,1,C.dim);
    };
    if((p.alt||p.imageSource)&&!p.image) throw Error('图片来源或描述缺少配套图片');
    switch(p.layout) {
      case 'cover': {
        const width=p.image?403:860;
        if(p.image) await photo(480,0,480,540);
        text('Audience',p.kicker||audience,48,50,width,15,1,C.hot,true);
        text('Title',p.title,46,158,width,45,2,C.paper,true);
        text('Subtitle',p.subtitle,49,315,width,20,2,C.paper);
        if(p.meta) text('Period',p.meta,49,472,width,13,1,C.hot);
        break;
      }
      case 'chart': {
        header(); footer();
        const series=chartData(p,font);
        const line=p.kind==='line';
        text('Chart heading',p.measure,49,147,530,16,1,C.ink,true);
        s.addChart(line?pres.ChartType.line:pres.ChartType.bar,structuredClone(series),{
          ...mark('Chart',46,185,540,280),objectName:'Chart',
          barDir:'col',barGrouping:'clustered',chartColors:[C.accent,C.second],
          catAxisLabelFontFace:font,catAxisLabelFontSize:13,catAxisLabelColor:C.body,
          catAxisLineColor:C.dim,catAxisLineSize:0.8,
          valAxisLabelFontFace:font,valAxisLabelFontSize:11,valAxisLabelColor:C.dim,
          valAxisLineShow:false,valGridLine:{color:'D5DAD7',size:0.6},catAxisLabelRotate:0,
          ...(!line && series.every(s=>s.values.every(v=>v>=0))?{valAxisMinVal:0}:{}),
          showLegend:series.length>1,legendFontFace:font,legendPos:'b',legendFontSize:13,
          legendColor:C.body,showValue:true,dataLabelPosition:line?'t':'outEnd',
          dataLabelColor:C.ink,dataLabelFormatCode:p.format||'0',dataLabelFontBold:true,
          dataLabelFontFace:font,
          dataLabelFontSize:13,
          lineDataSymbol:'circle',lineDataSymbolSize:6,lineSize:3,
          valAxisLabelFormatCode:p.format||'0',
        });
        text('Metric',p.metric,621,177,295,40,1,C.accent,true);
        text('Metric label',p.label,623,250,289,18,2,C.ink,true);
        text('Interpretation',p.body,623,326,288,17,5,C.body);
        page.series=series; break;
      }
      case 'table': {
        header(); footer();
        const cols=list(p.columns,2,6,'columns').length;
        const widths=list(p.widths||Array(cols).fill(1),cols,cols,'widths');
        if(widths.some(v=>!Number.isFinite(v)||v<=0)) throw Error('列宽需要正数');
        const colW=widths.map(v=>864*v/widths.reduce((a,b)=>a+b));
        const rows=[p.columns,...list(p.rows,2,6,'rows')];
        const rh=Math.min(62,288/rows.length);
        const table=rows.map((r,i)=>list(r,cols,cols,'行 '+(i+1)).map((v,j)=>{
          const value=clean(v,'表格第 '+(i+1)+' 行第 '+(j+1)+' 列');
          const bold=i===0||j===0;
          wrap(value,colW[j]-24,16,font,bold,1,'单元格「'+value+'」');
          const numeric=rows.slice(1).every(row=>/^[+\-−<>≤≥¥￥≈]?\s*\d/.test(row[j]));
          return {text:value,options:{bold,align:j&&numeric?'right':'left',color:i?C.ink:'FFFFFF',fill:i?(i%2?C.pale:C.paper):C.ink}};
        }));
        s.addTable(table,{...mark('Table',48,157,864,rh*rows.length,{rows:structuredClone(rows)}),colW:colW.map(v=>v/72),rowH:rh/72,
          objectName:'Table',margin:[0.03,0.15,0.03,0.15],fontFace:font,fontSize:16,autoPage:false,
          valign:'middle',border:{type:'none'},paraSpaceAfter:0,paraSpaceBefore:0});
        text('Implication',p.body,49,456,862,17,1,C.accent,true);
        break;
      }
      case 'feature': {
        await photo(0,0,420,540);
        text('Title',p.title,464,41,450,31,2,C.ink,true);
        text('Metric',p.metric,462,158,453,54,1,C.accent,true);
        text('Metric label',p.label,466,249,446,20,2,C.ink,true);
        text('Interpretation',p.body,467,341,441,18,5,C.body);
        footer(467,445);
        break;
      }
      case 'exhibit': {
        header();footer();
        await photo(48,147,524,317,'contain');
        list(p.items,2,2,'items').forEach((it,i)=>{
          text('Feature '+i,it.name,611,151+i*167,300,19,1,C.ink,true);
          text('Detail '+i,it.body,611,196+i*167,300,17,4,C.body);
        });
        break;
      }
      case 'brief': {
        header();footer();
        text('Lead',p.lead,47,159,359,31,3,C.accent,true);
        text('Context',p.body,49,327,360,17,5,C.body);
        const parts=list(p.items,2,3,'items');
        parts.forEach((it,i)=>{
          const y=150+i*(337/parts.length);
          text('Finding '+i,it.name,461,y,450,19,1,C.ink,true);
          text('Explanation '+i,it.body,461,y+37,447,17,parts.length===2?4:2,C.body);
        });
        break;
      }
      case 'compare': {
        header(); footer();
        list(p.items,2,2,'items').forEach((item,i)=>{
          const x=48+447*i;
          text('Option '+i,item.name,x,158,415,22,1,C.ink,true);
          text('Evidence '+i,item.value,x,216,414,32,1,C.accent,true);
          text('Reason '+i,item.body,x,292,409,18,4,C.body);
          text('Tradeoff '+i,item.limit,x,417,409,16,2,C.dim,true);
        });
        break;
      }
      case 'actions': {
        header();footer();
        const steps=list(p.items,2,4,'items');
        steps.forEach((it,i)=>{
          const y=139+(i+.5)*(335/steps.length)-28;
          text('Number '+i,String(i+1).padStart(2,'0'),48,y-3,64,27,1,C.accent,true);
          text('Task '+i,it.name,126,y,242,19,1,C.ink,true);
          text('Owner '+i,it.owner,127,y+34,240,14,1,C.dim);
          text('Action '+i,it.body,390,y,516,17,2,C.body);
        });break;
      }
      case 'focus': {
        header();footer();
        text('Metric',p.metric,43,184,375,60,1,C.accent,true);
        text('Metric label',p.label,49,296,365,19,2,C.ink,true);
        text('Evidence',p.body,455,178,455,20,4,C.body);
        text('Limitation',p.limit,456,332,453,17,4,C.dim);
        break;
      }
      case 'decision': {
        text('Topic',p.kicker||audience,49,51,853,15,1,C.hot,true);
        text('Title',p.title,46,138,868,38,2,C.paper,true);
        text('Request',p.body,49,292,839,21,3,C.paper);
        text('Criterion',p.next,49,441,860,17,2,C.hot,true);
        break;
      }
      default: throw Error('未知 layout '+p.layout);
    }
    s.addNotes([notes,...src]);
    page.notes=notes;page.sources=src;
   } catch(e) { throw Error('第 '+(index+1)+' 页 · '+e.message); }
  }
  if(pages.length!==pres.slides.length) throw Error('导出时意外分页，请检查表格');
  const buf=await pres.write({outputType:'nodebuffer'});
  const pkg=await Zip.loadAsync(buf);
  // Notes are real paragraphs, not text rendered on the slide.
  function para(value,label=false) {
    if(!value) return '<a:p/>';
    return '<a:p><a:pPr'+(label?'':' marL="228600" indent="-171450"')+'>'+
      (label?'<a:buNone/>':'<a:buChar char="•"/>')+'</a:pPr><a:r><a:rPr lang="zh-CN" sz="1300" b="'+
      (label?'1':'0')+'"><a:latin typeface="'+font+'"/><a:ea typeface="'+font+'"/></a:rPr><a:t>'+xml(value)+'</a:t></a:r></a:p>';
  }
  for(const [i,p] of report.pages.entries()){
    const fname='ppt/notesSlides/notesSlide'+(i+1)+'.xml';
    const notes=await pkg.file(fname).async('string');
    const body=[para('Notes',true),para(p.notes),para(),para(),para('Sources',true),...p.sources.map(t=>para(t))].join('');
    const fixed=notes.replace(/(<p:ph\b[^>]*type="body"[\s\S]*?<p:txBody>)[\s\S]*?(<\/p:txBody>)/,
      (_,head,tail)=>head+'<a:bodyPr/><a:lstStyle/>'+body+tail);
    if(fixed===notes) throw Error('未写入第 '+(i+1)+' 页备注');
    pkg.file(fname,fixed);
  }
  // Explicit East Asian type for native chart labels.
  for(const f of pkg.file(/^ppt\/charts\/chart\d+\.xml$/)){
    let c=await f.async('string');
    c=c.replace(/<a:latin\b[^>]*\/>(?!\s*<a:ea)/g,'<a:latin typeface="'+font+'"/><a:ea typeface="'+font+'"/>');
    pkg.file(f.name,c);
  }
  return {file:await pkg.generateAsync({type:'nodebuffer',compression:'DEFLATE'}),report};
}
async function main(){
  const [source,output]=process.argv.slice(2);
  if(!source||!output) throw Error('用法：node scripts/deck.cjs 方案.json 新输出目录');
  const data=JSON.parse(fs.readFileSync(source,'utf8').replace(/^\uFEFF/,''));
  const result=await compile(data,path.dirname(path.resolve(source)));
  if(fs.existsSync(output)) throw Error('目标已存在，请使用新输出目录以保留手改稿');
  fs.mkdirSync(path.dirname(path.resolve(output)),{recursive:true});
  fs.mkdirSync(output);
  fs.writeFileSync(path.join(output,'layout.json'),JSON.stringify(result.report,null,2));
  fs.writeFileSync(path.join(output,'deck.pptx'),result.file,{flag:'wx'});
  console.log('已导出 '+result.report.pages.length+' 页，字体 '+result.report.font+'。还需逐页渲染检查。');
  result.report.warnings.forEach(w=>console.warn('复核：'+w));
}
if(require.main===module) main().catch(e=>{console.error(e.message);process.exitCode=1;});
module.exports={compile,chartData};
