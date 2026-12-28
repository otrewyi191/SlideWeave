'use strict';
const {clean, list, wrap} = require('./layout.cjs');

function chartData(p, font) {
  const errors = [];
  function check(fn, fallback) {
    try { return fn(); }
    catch (e) { errors.push(e.message); return fallback; }
  }
  if (!['column','line'].includes(p.kind)) errors.push('kind 仅支持 column 或 line');
  if (!['0','0.0','0.00','0%','0.0%','#,##0'].includes(p.format ?? '0'))
    errors.push('不支持这种数字格式，请检查 format');
  if (p.showLabels !== undefined && typeof p.showLabels !== 'boolean')
    errors.push('showLabels 需要布尔值');
  const labels = check(() => list(p.labels,2,7,'横轴'), []).map((v,i) =>
    check(() => clean(v,'横轴第 '+(i+1)+' 项')));
  if (new Set(labels.filter(Boolean)).size !== labels.filter(Boolean).length)
    errors.push('横轴类别重复');
  for (const t of labels) if (t) check(() => wrap(t,465/labels.length,13,font,false,1,'横轴 '+t));
  const names = new Set();
  const series = check(() => list(p.series,1,2,'系列'), []).map((s,i) => {
    const key = 'series['+i+']';
    const name = check(() => clean(s?.name,key+' 系列名'));
    if (name) {
      check(() => wrap(name,168,13,font,false,1,key+' 系列名'));
      if (names.has(name)) errors.push('图表系列名重复 '+name);
      names.add(name);
    }
    const values = s?.values;
    if (!Array.isArray(values) || (labels.length && values.length !== labels.length) ||
        values.some(v => !Number.isFinite(v))) {
      errors.push(key+' '+(name||'')+' 的数值与横轴不匹配或存在缺失值');
    } else if (['0%','0.0%'].includes(p.format) && values.some(v => Math.abs(v)>1)) {
      errors.push(key+' 百分比请用小数。若比率超出 100%，请改用其他版式或专用图表。');
    }
    return {name,labels,values};
  });
  if (series.length*labels.length>10) errors.push('标注拥挤，请拆图或换表');
  if (errors.length) throw Error(errors.join('\n'));
  return series;
}

// Keep the axis automatic so subsequent workbook edits can rescale the chart.
// Number formats on data points stay exactly as requested.
function chartLayout(p, series) {
  const values = series.flatMap(s => s.values);
  const min = Math.min(...values), max = Math.max(...values);
  const extent = Math.max(Math.abs(min), Math.abs(max));
  const span = max-min;
  const range = p.kind === 'column' || span >= extent*0.2 || !span
    ? Math.max(span,extent) || 1 : span;
  const format = p.format ?? '0';
  const percent = format.endsWith('%');
  const base = format.replace('%','');
  const digits = base.split('.')[1]?.length || 0;
  const step = range * (percent ? 100 : 1) / 12;
  const precision = Math.max(digits, Math.ceil(-Math.log10(step)));
  let axisFormat = base;
  if (precision>digits) {
    axisFormat = precision > 10 ? '0.00000000000000E+00'
      : base + (digits ? '' : '.') + '#'.repeat(precision-digits+1);
  }
  if (percent) axisFormat += '%';

  // About 200 pt of the 280 pt chart remains after legend and axes. Reserve
  // one line of text plus marker clearance at every shared category.
  const below = [[],[]], close = [];
  if (p.kind === 'line' && series.length === 2 && p.showLabels !== false) {
    series[0].values.forEach((a,i) => {
      const b = series[1].values[i];
      if (Math.abs(a-b)*200/range < 26) {
        close.push(series[0].labels[i]);
        below[a < b ? 0 : 1].push(i);
      }
    });
  }
  return {axisFormat, below, close};
}

// PptxGenJS exposes a chart-wide position. Override individual native data
// labels so the lower series can change at each crossing.
function positionLabels(xml, below) {
  if (!below.some(points => points.length)) return xml;
  let index = 0;
  const result = xml.replace(/<c:ser>[\s\S]*?<\/c:ser>/g, series => {
    const points = below[index++];
    if (!points.length) return series;
    // Office defaults omitted flags to enabled on a point override. Copy the
    // series format and visibility flags, including the percentage format.
    const defaults = series.match(/<c:dLbls>([\s\S]*?)<\/c:dLbls>/)?.[1];
    if (!defaults?.includes('<c:dLblPos val="t"/>')) throw Error('图表缺少原生数据标签');
    const properties = defaults.replace('<c:dLblPos val="t"/>','<c:dLblPos val="b"/>')
      .replace(/<c:showLeaderLines[^>]*\/>/g, '');
    const overrides = points.map(i =>
      '<c:dLbl><c:idx val="'+i+'"/>'+properties+'</c:dLbl>').join('');
    return series.replace('<c:dLbls>', '<c:dLbls>'+overrides);
  });
  if (index!==2) throw Error('折线图系列与标签位置不匹配');
  return result;
}

module.exports = {chartData, chartLayout, positionLabels};
