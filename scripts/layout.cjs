'use strict';
const { GlobalFonts, createCanvas } = require('@napi-rs/canvas');
const ctx = createCanvas(16,16).getContext('2d');
const { spawnSync } = require('node:child_process');

function fontFor(requested) {
  const fonts = GlobalFonts.families.map(item => item.family);
  const candidates = requested ? [requested] :
    ['Microsoft YaHei','PingFang SC','Noto Sans CJK SC','Source Han Sans SC','Noto Sans SC','WenQuanYi Micro Hei'];
  for (const f of candidates) {
    if (typeof f!=='string'||!/^[\p{L}\p{M}\d ._-]+$/u.test(f)) throw Error('字体「'+f+'」无效，请使用系统字体的完整名称');
    if (fonts.includes(f)) return f;
    // Skia can enumerate only the first family of a CJK collection.
    const fc = spawnSync('fc-match',['-f','%{family}',f],{encoding:'utf8'});
    if (fc.stdout?.split(',').includes(f)) return f;
  }
  throw Error((requested?'本机未找到字体「'+requested+'」':'本机缺少受支持的中文字体')+'。安装思源黑体 / Noto Sans CJK SC，或在 JSON 的 font 指定本机中文字体。');
}
function wrap(str, width, size, font, bold, maxLines, role) {
  ctx.font=(bold?'bold ':'')+(size*2)+'px "'+font+'"';
  const measure=s=>ctx.measureText(s).width/2;
  const max=width*0.955;
  const lines=[];
  for (const p of str.split('\n')) {
    // Never split a decimal, percentage, Latin word, or attached unit.
    const tokens=p.match(/[a-zA-Z0-9]+(?:[.,:/_+\-][a-zA-Z0-9]+)*(?:%|％|个百分点|万元|分钟|亿元|元|秒|人|家|单|月|年|天|周|日|倍|万)?|./gu)||[];
    const units=[];
    for (const t of tokens) {
      if (units.length && (/^[，。！？；：、）》」】,.!?)%”]/u.test(t)||/[（《「【(“]$/u.test(units.at(-1)))) units[units.length-1]+=t;
      else units.push(t);
    }
    if(!units.length||!p.trim())continue;
    if (p.length>1500) throw Error(role+' 段落过长，拆页或移入备注');
    if (measure(p)<=max) {lines.push(p.trim());continue;}
    // Balance lines within a paragraph. Prefer Chinese word and punctuation boundaries.
    const ends=new Set(Array.from(new Intl.Segmenter('zh',{granularity:'word'}).segment(p),s=>s.index));
    const best=new Array(units.length+1);
    best[0]={cost:0,rows:[]};
    let start=0;
    for(let i=0;i<units.length;i++){
      let buf='';
      if (measure(units[i])>max) throw Error(role+' 单个词组太宽，缩短「'+units[i]+'」或调整版式');
      for(let j=i;j<units.length;j++){
        buf+=units[j];
        const w=measure(buf.trim());
        if(w>max)break;
        if(!best[i]||!w)continue;
        const last=j===units.length-1;
        const awkward=!last&&!ends.has(start+buf.length);
        const cost=best[i].cost+5+(1-w/max)**2+(awkward?0.20:0)+
          (last&&w<max*.28?1:0)-(!last&&/[。，、！？；：]$/u.test(buf)?.11:0);
        if(!best[j+1]||best[j+1].cost>cost) best[j+1]={cost,rows:best[i].rows.concat(buf.trim())};
      }
      start+=units[i].length;
    }
    if(!best.at(-1)) throw Error(role+' 无法断行，请改写');
    lines.push(...best.at(-1).rows);
  }
  if (!lines.length || lines.length>maxLines) throw Error(role+' 需要 '+lines.length+' 行，最多 '+maxLines+' 行。请精简、换版或拆页。');
  return lines;
}
function bounds(a,others) {
  if (![a.x,a.y,a.w,a.h].every(Number.isFinite) || a.x<0 || a.y<0 || a.w<=0 || a.h<=0 || a.x+a.w>960.01 || a.y+a.h>540.01) {
    throw Error(a.role+' 超出画布');
  }
  for (const b of others) {
    const dx=Math.min(a.x+a.w,b.x+b.w)-Math.max(a.x,b.x);
    const dy=Math.min(a.y+a.h,b.y+b.h)-Math.max(a.y,b.y);
    if (dx>0.25 && dy>0.25) throw Error(a.role+' 与 '+b.role+' 重叠');
  }
}
function clean(s,k) {
  if(typeof s!=='string'||!s.trim()||/[\x00-\x09\x0b-\x1f]/.test(s)) throw Error(k+' 需要非空文本');
  if(/(?:\b(?:TODO|TBD|Lorem ipsum)\b|点击添加|在此输入|待填充|\{\{.*\}\})/i.test(s)) throw Error(k+' 含未替换的占位符');
  return s.trim();
}
function list(xs,min,max,k) {
  if(!Array.isArray(xs)||xs.length<min||xs.length>max) throw Error(k+' 数量应为 '+min+' 至 '+max);
  return xs;
}
const themes={
  review: {ink:'142E51',paper:'FFFFFF',body:'30475E',dim:'52657D',accent:'00796B',hot:'FFCF78',pale:'EDF5F6',second:'5B7796'},
  roast: {ink:'203D32',paper:'FCF8F0',body:'343B32',dim:'59665F',accent:'AB461E',hot:'FFB37C',pale:'F2E8D8',second:'46785E'},
  studio: {ink:'201945',paper:'FAF9FF',body:'34314F',dim:'645F7D',accent:'5D46C5',hot:'C4F46F',pale:'ECE8FF',second:'B04870'}
};
function palette(name,overrides={}) {
  if(!Object.hasOwn(themes,name)) throw Error('theme 选 review / roast / studio');
  const C={...themes[name]};
  for(const [key,value] of Object.entries(overrides)){
    if(!Object.hasOwn(C,key)||typeof value!=='string'||!/^[a-f0-9]{6}$/i.test(value))
      throw Error('未知的配色项或颜色格式错误 '+key);
    C[key]=value;
  }
  function lum(hex){
    const channels=hex.match(/../g).map(v=>parseInt(v,16)/255)
      .map(v=>v<=.04045?v/12.92:((v+.055)/1.055)**2.4);
    return channels.reduce((sum,v,i)=>sum+v*[.2126,.7152,.0722][i],0);
  }
  for(const [fg,bg,min] of [['ink','paper',4.5],['dim','paper',4.5],['body','paper',4.5],['ink','pale',4.5],['accent','paper',3],['hot','ink',4.5],['second','paper',3],['FFFFFF','ink',4.5]]){
    const a=lum(C[fg]||fg),b=lum(C[bg]);
    if((Math.max(a,b)+.05)/(Math.min(a,b)+.05)<min)
      throw Error(fg+' 与 '+bg+' 对比度偏低，请调整配色');
  }
  return C;
}
module.exports={fontFor,wrap,bounds,clean,list,palette};
