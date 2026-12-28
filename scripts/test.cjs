'use strict';
const assert=require('node:assert/strict');
const fs=require('node:fs'),path=require('node:path');
const Zip=require('jszip');
const {compile}=require('./deck.cjs');
const {bounds,palette,wrap,fontFor}=require('./layout.cjs');
const dir=path.resolve(__dirname,'../examples');
const original=JSON.parse(fs.readFileSync(path.join(dir,'coffee.json'),'utf8'));

async function testCharts() {
  const base=original.slides[1];
  function chart(title,kind,format,values) {
    const series=values.map((v,i)=>({name:['甲组','乙组'][i],values:v}));
    return {...base,title,kind,format,series};
  }
  const slides=[
    chart('全系列使用同一种柱色','column','#,##0',[[1000,-700,2500]]),
    chart('交叉点两侧有相近的百分比','line','0%',[[.20,.27,.33],[.21,.25,.34]]),
    chart('小范围变化仍应区分纵轴刻度','line','0.00',[[1.24,1.25,1.26]]),
    chart('两个系列重合的时点','line','0.0%',[[.20,.26,.34],[.21,.26,.33]]),
    {...chart('显式隐藏标签','line','0%',[[.20,.27,.33],[.21,.25,.34]]),showLabels:false},
    chart('两个系列相距很远','line','0%',[[.1,.2,.3],[.7,.8,.9]]),
  ];
  const {file,report}=await compile({...original,pageNumbers:true,slides},dir);
  const pkg=await Zip.loadAsync(file);
  const parts=pkg.file(/^ppt\/charts\/chart\d+\.xml$/)
    .sort((a,b)=>a.name.localeCompare(b.name,'en',{numeric:true}));
  assert.equal(parts.length,slides.length);
  const [bars,lines,narrow,ties,hidden,far]=await Promise.all(parts.map(f=>f.async('string')));
  assert.doesNotMatch(bars,/<c:dPt>/);
  assert.match(bars,/<c:barChart>[\s\S]*?<a:srgbClr val="AB461E"/);
  assert.match(lines,/<a:srgbClr val="46785E"/);
  assert.equal((lines.match(/<c:dLbl>/g)||[]).length,3);
  for (const [point] of lines.matchAll(/<c:dLbl>[\s\S]*?<\/c:dLbl>/g)) {
    assert.match(point,/<c:dLblPos val="b"\/>/);
    assert.match(point,/<c:numFmt formatCode="0%"/);
    for (const flag of ['showLegendKey','showCatName','showSerName'])
      assert(point.includes('<c:'+flag+' val="0"/>'));
  }
  assert.match(narrow,/<c:valAx>[\s\S]*?<c:numFmt formatCode="0\.00#+"/);
  assert.match(narrow,/<c:dLbls>[\s\S]*?<c:numFmt formatCode="0\.00"/);
  assert.match(ties,/<c:dLbl><c:idx val="1"\/>/);
  assert.doesNotMatch(hidden,/<c:showVal val="1"|<c:dLbl>/);
  assert.doesNotMatch(far,/<c:dLbl>/);
  assert.deepEqual(report.warnings.filter(w=>w.includes('标签可能重叠')).map(w=>w.split(' · ')[0]),
    ['第 2 页','第 4 页']);
  const slide=await pkg.file('ppt/slides/slide1.xml').async('string');
  assert.match(slide,/type="slidenum"/);
  assert.match(slide,/wrap="square"/);
  console.log('OK · 单系列柱色、原生标签避让和百分比格式、刻度精度、隐藏标签、页码和自动换行');
}

async function testDiagnostics() {
  const broken=structuredClone(original);
  broken.slides[0].image='missing.jpg';
  Object.assign(broken.slides[1],{title:'',notes:'',body:'TODO',kind:'pie',format:'?',labels:[]});
  broken.slides[2].rows[0][0]='';
  broken.slides[2].rows[1][1]='';
  broken.slides[4].items[1]=null;
  await assert.rejects(compile(broken,dir),err=>{
    assert.doesNotMatch(err.message,/ENOENT|TypeError|Cannot read/);
    for (const [n,key] of [[1,'图片「missing.jpg」不存在'],[2,'Title'],[2,'notes'],[2,'占位符'],
      [2,'kind'],[2,'format'],[2,'横轴'],[3,'第 2 行第 1 列'],[3,'第 3 行第 2 列'],[5,'Owner 1']]) {
      assert(err.message.split('\n').some(s=>s.startsWith('第 '+n+' 页')&&s.includes(key)),err.message);
    }
    return true;
  });
  const cover={...original.slides[0],title:'<b>示例</b> ☕'};
  const {file,report}=await compile({...original,pageNumbers:true,autoWrap:false,slides:[cover]},dir);
  assert(report.warnings.some(w=>w.includes('emoji')));
  assert(report.warnings.some(w=>w.includes('HTML')));
  const pkg=await Zip.loadAsync(file);
  const slide=await pkg.file('ppt/slides/slide1.xml').async('string');
  assert.doesNotMatch(slide,/type="slidenum"/);
  assert.match(slide,/wrap="none"/);
  assert.match(slide,/&lt;b&gt;/);
  console.log('OK · 同页与跨页错误汇总、缺图提示、特殊标题提示、封面与旧版换行');
}

async function run() {
  const {file,report}=await compile(original,dir);
  const pkg=await Zip.loadAsync(file);
  assert.equal(report.pages.length,6);
  if(report.warnings.length) console.warn(report.warnings);
  assert(pkg.file('ppt/charts/chart1.xml'));
  assert(pkg.file('ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx'));
  assert.match(await pkg.file('ppt/slides/slide3.xml').async('string'),/<a:tbl>/);
  assert.equal(pkg.file(/^ppt\/notesSlides\/notesSlide\d+\.xml$/).length,6);
  assert.match(await pkg.file('ppt/notesSlides/notesSlide2.xml').async('string'),/两组降幅相差/);
  console.log('OK · 6 页示例、原生图表、工作簿、原生表格、演讲备注');
  const alt=structuredClone(original);
  alt.theme='studio';
  alt.slides[1].kind='line';
  alt.slides[1].series=alt.slides[1].series.slice(0,1);
  const common={...original.slides[1]};
  const a={title:'演示单个指标的计算条件',subtitle:common.subtitle,notes:common.notes,sources:common.sources,source:common.source};
  alt.slides=[{...a,layout:'focus',metric:'1.9 分钟',label:common.label,body:common.body,limit:'模拟数值，仅用于排版测试。'},
    {...a,title:'比较两个方案的试验成本',layout:'compare',items:['甲','乙'].map(name=>({name,value:'两周',body:common.body,limit:'无节假日数据'}))},alt.slides[1]];
  const items=[{name:'到店等候',body:'在同一门店比较顾客到店后的等待时长，避免通勤时间影响判断。'},
    {name:'取杯延迟',body:'咖啡做好后，另外记录顾客取杯用了多久。'}];
  const {image,imageSource,alt:desc}=original.slides[3];
  alt.slides.push({...a,title:'分别观察两个环节',layout:'exhibit',image,imageSource,alt:desc,items},
    {...a,title:'门店如何定位超时环节',layout:'brief',lead:'同一杯咖啡，\n分段计时',body:'下一步先查顾客排队的时间，再查取杯的时间。',items});
  const result=await compile(alt,dir);
  assert.equal(result.report.pages.length,5);
  if(process.argv[2]) {
    fs.mkdirSync(process.argv[2]);
    fs.writeFileSync(path.join(process.argv[2],'deck.pptx'),result.file);
    fs.writeFileSync(path.join(process.argv[2],'layout.json'),JSON.stringify(result.report));
  }
  console.log('OK · 其他版式与折线图');
  await testCharts();
  await testDiagnostics();
  for(const [key,fn,err] of [
    ['超长标题',p=>p.title='测试中文超长标题'.repeat(9),/最多 1 行/],
    ['缺少来源',p=>p.sources=[],/sources/],
    ['占位符',p=>p.body='TODO',/占位符/],
    ['未知字段',p=>p.extra='文字',/不接收字段/],
    ['系列缺失',p=>p.series[0].values.pop(),/数值/],
    ['百分比尺度',p=>p.format='0%',/百分比/],
    ['重复类别',p=>p.labels[0]=p.labels[1],/类别重复/],
    ['图片越界',(_,d)=>d.slides[0].image='../secret.jpg',/限 JSON/],
    ['表格拥挤',(_,d)=>d.slides[2].rows[0][0]='区域内所有写字楼店铺的总体情况',/单元格/],
    ['列数有误',(_,d)=>d.slides[2].rows[1].pop(),/行 3/],
    ['颜色对比度',(_,d)=>d.palette={dim:'FFFFFF'},/对比度/],
    ['指定字体缺失',(_,d)=>d.font='SlideweaveMissingFont42',/SlideweaveMissingFont42/],
    ['图表标签开关',p=>p.showLabels='no',/showLabels/],
    ['非法页码开关',(_,d)=>d.pageNumbers=1,/pageNumbers/],
    ['非法换行开关',(_,d)=>d.autoWrap='false',/autoWrap/],
    ['缺少图片',(_,d)=>d.slides[3].image='不存在.jpg',/第 4 页.*不存在.jpg.*不存在/],
    ['缺少图片来源',(_,d)=>delete d.slides[0].imageSource,/imageSource/],
    ['缺少图片描述',(_,d)=>delete d.slides[3].alt,/alt/],
    ['格式限制',(_,d)=>d.slides[3].image='shop.svg',/PNG、JPEG/],
    ['未提供页',(_,d)=>d.slides=[],/slides/],
    ['超过页数上限',(p,d)=>d.slides=Array(101).fill(p),/slides/],
    ['空页对象',(_,d)=>d.slides[0]=null,/页面应为/],
    ['不支持的版式',p=>p.layout='foo',/未知 layout/],
    ['未知顶层字段',(_,d)=>d.extra=true,/未知顶层字段/],
    ['重复标题',(p,d)=>p.title=d.slides[0].title,/标题重复/],
    ['空标题',p=>p.title='',/Title/],
    ['备注照抄标题',p=>p.notes=p.title,/不能照抄/],
    ['缺少来源条目',p=>p.sources=[''],/sources\[0\]/],
    ['空表格',(_,d)=>d.slides[2].rows=[],/rows/],
    ['非法列宽',(_,d)=>d.slides[2].widths=[1,1,-1,1,1],/列宽/],
    ['无效主题',(_,d)=>d.theme='other',/theme/],
    ['配色格式',(_,d)=>d.palette={pale:'#EEEEEE'},/颜色格式/],
    ['空系列',p=>p.series=[],/系列/],
    ['缺少系列名',p=>p.series[0].name=' ',/系列名/],
    ['重复系列名',p=>p.series[0].name=p.series[1].name,/系列名重复/],
    ['非法数值',p=>p.series[1].values[0]=null,/缺失值/],
    ['非法数字格式',p=>p.format='0.000',/format/],
    ['未知图表类型',p=>p.kind='pie',/kind/],
    ['非法横轴标签',p=>p.labels[1]='',/横轴/],
    ['多余封面',(_,d)=>d.slides.push({...d.slides[0],title:'第二个封面'}),/封面只能/],
  ]){
    const d=structuredClone(original);
    fn(d.slides[1],d);
    await assert.rejects(compile(d,dir),err);
    console.log('已拦截 · '+key);
  }
  const box={x:1,y:1,w:42,h:42};
  assert.throws(()=>bounds(box,[{...box,x:12}]),/重叠/);
  assert.throws(()=>bounds({...box,x:951},[]),/画布/);
  palette('review');
  const lines=wrap('累计下降12.6个百分点，客户会感受到多少变化？',175,16,fontFor(),false,5,'测试');
  assert(lines.some(s=>s.includes('12.6个百分点')));
  assert(lines.every(s=>!/^[，。？！]/u.test(s)));
  console.log('OK · 相交、边界、中文数值和标点断行');
}
run().catch(e=>{console.error(e);process.exitCode=1;});
