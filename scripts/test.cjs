'use strict';
const assert=require('node:assert/strict');
const fs=require('node:fs'),path=require('node:path');
const Zip=require('jszip');
const {compile}=require('./deck.cjs');
const {bounds,palette,wrap,fontFor}=require('./layout.cjs');
const dir=path.resolve(__dirname,'../examples');
const original=JSON.parse(fs.readFileSync(path.join(dir,'coffee.json'),'utf8'));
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
