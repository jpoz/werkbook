// Charts. The module reads charts(sheet) and draws each chart as SVG in
// #chart-layer, at the anchor cell of the chart. The charts show the current
// cell values. After each draw the module emits 'charts' with the list of
// the charts; chartedit.js selects and changes charts.
//
// Limits of this stage: the module does not use the colours and the number
// formats of the chart parts of a file. A chart kind that the module cannot
// draw shows as a box with a note.

import { el, S, on, emit, rawCall } from './core.js';
import { ensureExtent, render } from './grid.js';

const SVG_NS = 'http://www.w3.org/2000/svg';
// The series colours of the charts that the library writes (ooxml/chart.go).
const COLORS = ['#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47'];
const FONT_PX = 11;
const CHAR_PX = 6; // mean width of one character at FONT_PX
const TITLE_PX = 15;
const PAD = 10;

let layer = null;
let pending = false;

const colorOf = (i) => COLORS[i % COLORS.length];
const textWidth = (text, px) => String(text).length * CHAR_PX * ((px || FONT_PX) / FONT_PX);

function node(tag, attrs, text) {
  const n = document.createElementNS(SVG_NS, tag);
  for (const [k, v] of Object.entries(attrs || {})) n.setAttribute(k, String(v));
  if (text !== undefined) n.textContent = text;
  return n;
}

// tip adds a tooltip to a mark.
function tip(n, text) {
  n.append(node('title', null, text));
  return n;
}

function clip(text, maxPx) {
  const s = String(text);
  const max = Math.max(1, Math.floor(maxPx / CHAR_PX));
  return s.length > max ? `${s.slice(0, Math.max(1, max - 1))}…` : s;
}

function formatNumber(v) {
  if (!Number.isFinite(v)) return '';
  const n = Number(v.toPrecision(10));
  const abs = Math.abs(n);
  if (abs !== 0 && (abs >= 1e12 || abs < 1e-6)) return n.toExponential(2);
  return n.toLocaleString('en-US', { maximumFractionDigits: 6 });
}

// niceScale returns the limits and the step of an axis for the data range.
// zero is true for an axis that must have 0 (bars start at 0).
function niceScale(min, max, zero) {
  if (!Number.isFinite(min) || !Number.isFinite(max)) {
    min = 0;
    max = 1;
  }
  // An axis starts at 0 when the data is not far from it, as in Excel.
  if (zero || (min > 0 && min < (max * 5) / 6)) min = Math.min(min, 0);
  if (zero || (max < 0 && max > (min * 5) / 6)) max = Math.max(max, 0);
  if (min === max) {
    if (min === 0) max = 1;
    else if (min > 0) min = 0;
    else max = 0;
  }
  const raw = (max - min) / 5;
  const mag = 10 ** Math.floor(Math.log10(raw));
  const step = [1, 2, 2.5, 5, 10].map((m) => m * mag).find((s) => s >= raw) || 10 * mag;
  const lo = Math.floor(min / step) * step;
  const hi = Math.ceil(max / step) * step;
  const ticks = [];
  for (let i = 0; lo + i * step <= hi + step / 2 && i < 50; i += 1) ticks.push(lo + i * step);
  return { lo, hi, ticks };
}

function pointCount(chart) {
  return chart.series.reduce((n, s) => Math.max(n, s.values.length), 0);
}

function categoriesOf(chart) {
  const n = pointCount(chart);
  const src = chart.series.find((s) => s.categories.some((c) => c !== '')) || null;
  const out = [];
  for (let i = 0; i < n; i += 1) out.push(src && src.categories[i] ? src.categories[i] : String(i + 1));
  return out;
}

function valueRange(lists) {
  let min = Infinity;
  let max = -Infinity;
  for (const list of lists) {
    for (const v of list) {
      if (v === null || v === undefined) continue;
      if (v < min) min = v;
      if (v > max) max = v;
    }
  }
  return { min, max };
}

// legendItems are the entries of the legend: the series, or the slices of a
// pie chart.
function legendItems(chart) {
  if (chart.type === 'pie') {
    return categoriesOf(chart).map((label, i) => ({ label, color: colorOf(i), kind: 'box' }));
  }
  const kind = chart.type === 'line' ? 'line' : chart.type === 'scatter' ? 'dot' : 'box';
  return chart.series.map((s, i) => ({ label: s.name || `Series ${i + 1}`, color: colorOf(i), kind }));
}

// drawLegend draws the legend in the box and returns the box that stays for
// the plot.
function drawLegend(svg, chart, box) {
  const items = legendItems(chart);
  if (chart.legend === 'none' || !items.length) return box;
  const swatch = 18;
  const rowH = 16;
  const g = node('g', { class: 'chart-legend' });
  const mark = (item, x, y) => {
    if (item.kind === 'line') g.append(node('line', { x1: x, y1: y, x2: x + 12, y2: y, stroke: item.color, 'stroke-width': 2 }));
    else if (item.kind === 'dot') g.append(node('circle', { cx: x + 6, cy: y, r: 3.5, fill: item.color }));
    else g.append(node('rect', { x: x + 2, y: y - 4, width: 8, height: 8, fill: item.color }));
  };
  const out = { ...box };

  if (chart.legend === 'top' || chart.legend === 'bottom') {
    // One line of entries, in the centre. Entries that do not fit are left out.
    const widths = items.map((it) => swatch + Math.min(textWidth(it.label), 140) + 10);
    let count = 0;
    let total = 0;
    while (count < items.length && total + widths[count] <= box.w) {
      total += widths[count];
      count += 1;
    }
    const y = chart.legend === 'top' ? box.y + rowH / 2 : box.y + box.h - rowH / 2;
    let x = box.x + (box.w - total) / 2;
    for (let i = 0; i < count; i += 1) {
      mark(items[i], x, y);
      g.append(node('text', { x: x + swatch, y: y + 4 }, clip(items[i].label, 140)));
      x += widths[i];
    }
    out.h -= rowH + 6;
    if (chart.legend === 'top') out.y += rowH + 6;
  } else {
    const w = Math.min(Math.max(...items.map((it) => textWidth(it.label))) + swatch + 8, box.w * 0.35);
    const rows = Math.min(items.length, Math.max(1, Math.floor(box.h / rowH)));
    const x = chart.legend === 'left' ? box.x : box.x + box.w - w;
    let y = box.y + (box.h - rows * rowH) / 2 + rowH / 2;
    for (let i = 0; i < rows; i += 1) {
      mark(items[i], x, y);
      g.append(node('text', { x: x + swatch, y: y + 4 }, clip(items[i].label, w - swatch)));
      y += rowH;
    }
    out.w -= w + 8;
    if (chart.legend === 'left') out.x += w + 8;
  }
  svg.append(g);
  return out;
}

// valueAxis draws the ticks, the grid lines and the labels of a number axis.
// horizontal is true for an axis along the bottom. It returns the function
// from a value to a pixel position.
function valueAxis(svg, scale, plot, horizontal) {
  const span = scale.hi - scale.lo || 1;
  const pos = horizontal
    ? (v) => plot.x + ((v - scale.lo) / span) * plot.w
    : (v) => plot.y + plot.h - ((v - scale.lo) / span) * plot.h;
  for (const t of scale.ticks) {
    const p = pos(t);
    if (horizontal) {
      svg.append(node('line', { class: 'chart-grid', x1: p, y1: plot.y, x2: p, y2: plot.y + plot.h }));
      svg.append(node('text', { x: p, y: plot.y + plot.h + 14, 'text-anchor': 'middle' }, formatNumber(t)));
    } else {
      svg.append(node('line', { class: 'chart-grid', x1: plot.x, y1: p, x2: plot.x + plot.w, y2: p }));
      svg.append(node('text', { x: plot.x - 6, y: p + 4, 'text-anchor': 'end' }, formatNumber(t)));
    }
  }
  return pos;
}

// categoryLabels draws the labels of a category axis. Labels that would
// overlap are left out.
function categoryLabels(svg, labels, plot, horizontal) {
  const n = labels.length;
  if (!n) return;
  if (horizontal) {
    const band = plot.w / n;
    const widest = Math.min(Math.max(...labels.map((l) => textWidth(l))), 90) + 8;
    const step = Math.max(1, Math.ceil(widest / band));
    for (let i = 0; i < n; i += step) {
      svg.append(node('text', { x: plot.x + band * (i + 0.5), y: plot.y + plot.h + 14, 'text-anchor': 'middle' }, clip(labels[i], Math.max(band * step - 4, 24))));
    }
  } else {
    const band = plot.h / n;
    const step = Math.max(1, Math.ceil(14 / band));
    for (let i = 0; i < n; i += step) {
      // The first category is at the bottom, as in a bar chart of Excel.
      svg.append(node('text', { x: plot.x - 6, y: plot.y + plot.h - band * (i + 0.5) + 4, 'text-anchor': 'end' }, clip(labels[i], 90)));
    }
  }
}

function axisTitles(svg, chart, plot, box, horizontalBars) {
  const bottom = horizontalBars ? chart.yAxisTitle : chart.xAxisTitle;
  const left = horizontalBars ? chart.xAxisTitle : chart.yAxisTitle;
  if (bottom) {
    svg.append(node('text', { class: 'chart-axis-title', x: plot.x + plot.w / 2, y: box.y + box.h - 2, 'text-anchor': 'middle' }, clip(bottom, plot.w)));
  }
  if (left) {
    const cx = box.x + 9;
    const cy = plot.y + plot.h / 2;
    svg.append(node('text', { class: 'chart-axis-title', x: cx, y: cy, 'text-anchor': 'middle', transform: `rotate(-90 ${cx} ${cy})` }, clip(left, plot.h)));
  }
}

// plotBox makes room in the box for the labels and the titles of the axes.
function plotBox(chart, box, leftLabels, horizontalBars) {
  const bottomTitle = horizontalBars ? chart.yAxisTitle : chart.xAxisTitle;
  const leftTitle = horizontalBars ? chart.xAxisTitle : chart.yAxisTitle;
  const left = Math.min(Math.max(...leftLabels.map((l) => textWidth(l)), 12), 90) + 10 + (leftTitle ? 16 : 0);
  const bottom = 20 + (bottomTitle ? 16 : 0);
  return {
    x: box.x + left,
    y: box.y + 6,
    w: Math.max(box.w - left - 8, 10),
    h: Math.max(box.h - bottom - 6, 10),
  };
}

const pointLabel = (series, i, category, value) => `${series.name || `Series ${i + 1}`} · ${category}: ${formatNumber(value)}`;

function drawBars(svg, chart, box, horizontal) {
  const labels = categoriesOf(chart);
  const range = valueRange(chart.series.map((s) => s.values));
  const scale = niceScale(range.min, range.max, true);
  const tickLabels = scale.ticks.map(formatNumber);
  const plot = plotBox(chart, box, horizontal ? labels.map((l) => clip(l, 90)) : tickLabels, horizontal);
  const pos = valueAxis(svg, scale, plot, horizontal);
  categoryLabels(svg, labels, plot, !horizontal);
  axisTitles(svg, chart, plot, box, horizontal);

  const n = labels.length || 1;
  const band = (horizontal ? plot.h : plot.w) / n;
  // The gap between two groups is 150% of one bar (gapWidth 150).
  const bar = band / (chart.series.length + 1.5);
  const zero = pos(Math.min(Math.max(0, scale.lo), scale.hi));
  chart.series.forEach((s, si) => {
    s.values.forEach((v, i) => {
      if (v === null || v === undefined) return;
      const p = pos(v);
      const offset = band * i + bar * 0.75 + bar * si;
      const rect = horizontal
        // Category 1 is at the bottom, and series 1 is the lowest bar of a group.
        ? { x: Math.min(zero, p), y: plot.y + plot.h - offset - bar, width: Math.abs(p - zero), height: bar }
        : { x: plot.x + offset, y: Math.min(zero, p), width: bar, height: Math.abs(p - zero) };
      svg.append(tip(node('rect', { ...rect, fill: colorOf(si) }), pointLabel(s, si, labels[i], v)));
    });
  });
  svg.append(horizontal
    ? node('line', { class: 'chart-axis', x1: zero, y1: plot.y, x2: zero, y2: plot.y + plot.h })
    : node('line', { class: 'chart-axis', x1: plot.x, y1: zero, x2: plot.x + plot.w, y2: zero }));
}

function drawLines(svg, chart, box) {
  const labels = categoriesOf(chart);
  const range = valueRange(chart.series.map((s) => s.values));
  const scale = niceScale(range.min, range.max, false);
  const plot = plotBox(chart, box, scale.ticks.map(formatNumber), false);
  const pos = valueAxis(svg, scale, plot, false);
  categoryLabels(svg, labels, plot, true);
  axisTitles(svg, chart, plot, box, false);
  svg.append(node('line', { class: 'chart-axis', x1: plot.x, y1: plot.y + plot.h, x2: plot.x + plot.w, y2: plot.y + plot.h }));

  const band = plot.w / (labels.length || 1);
  chart.series.forEach((s, si) => {
    // A cell with no number makes a gap in the line.
    let run = [];
    const runs = [run];
    s.values.forEach((v, i) => {
      if (v === null || v === undefined) {
        if (run.length) {
          run = [];
          runs.push(run);
        }
        return;
      }
      run.push([plot.x + band * (i + 0.5), pos(v), i, v]);
    });
    for (const pts of runs) {
      if (pts.length > 1) {
        svg.append(node('polyline', { class: 'chart-line', points: pts.map((p) => `${p[0]},${p[1]}`).join(' '), stroke: colorOf(si) }));
      }
      for (const p of pts) {
        // A point with no neighbour shows as a dot; the other dots are only the target of the tooltip.
        const alone = pts.length === 1;
        svg.append(tip(node('circle', { cx: p[0], cy: p[1], r: alone ? 2.5 : 4, fill: colorOf(si), 'fill-opacity': alone ? 1 : 0 }), pointLabel(s, si, labels[p[2]], p[3])));
      }
    }
  });
}

function drawScatter(svg, chart, box) {
  // A point with no X number has its position in the series as X.
  const xs = chart.series.map((s) => s.values.map((_, i) => (s.x[i] === null || s.x[i] === undefined ? i + 1 : s.x[i])));
  const xr = valueRange(xs);
  const yr = valueRange(chart.series.map((s) => s.values));
  const xScale = niceScale(xr.min, xr.max, false);
  const yScale = niceScale(yr.min, yr.max, false);
  const plot = plotBox(chart, box, yScale.ticks.map(formatNumber), false);
  const yPos = valueAxis(svg, yScale, plot, false);
  const xPos = valueAxis(svg, xScale, plot, true);
  axisTitles(svg, chart, plot, box, false);
  svg.append(node('line', { class: 'chart-axis', x1: plot.x, y1: plot.y + plot.h, x2: plot.x + plot.w, y2: plot.y + plot.h }));
  chart.series.forEach((s, si) => {
    s.values.forEach((v, i) => {
      if (v === null || v === undefined) return;
      svg.append(tip(node('circle', { cx: xPos(xs[si][i]), cy: yPos(v), r: 3.5, fill: colorOf(si) }), pointLabel(s, si, formatNumber(xs[si][i]), v)));
    });
  });
}

function drawPie(svg, chart, box) {
  const s = chart.series[0];
  const labels = categoriesOf(chart);
  // A slice has the size of the absolute value, as in Excel.
  const values = s ? s.values.map((v) => (v === null || v === undefined ? 0 : Math.abs(v))) : [];
  const total = values.reduce((a, b) => a + b, 0);
  const cx = box.x + box.w / 2;
  const cy = box.y + box.h / 2;
  const r = Math.max(Math.min(box.w, box.h) / 2 - 4, 4);
  if (!(total > 0)) {
    svg.append(node('text', { class: 'chart-note', x: cx, y: cy, 'text-anchor': 'middle' }, 'No data'));
    return;
  }
  let angle = -Math.PI / 2; // 12 o'clock
  values.forEach((v, i) => {
    if (!(v > 0)) return;
    const sweep = (v / total) * 2 * Math.PI;
    const label = `${labels[i]}: ${formatNumber(s.values[i])} (${((v / total) * 100).toFixed(1)}%)`;
    if (sweep >= 2 * Math.PI - 1e-9) {
      svg.append(tip(node('circle', { cx, cy, r, fill: colorOf(i) }), label));
    } else {
      const x1 = cx + r * Math.cos(angle);
      const y1 = cy + r * Math.sin(angle);
      const x2 = cx + r * Math.cos(angle + sweep);
      const y2 = cy + r * Math.sin(angle + sweep);
      const d = `M${cx},${cy} L${x1},${y1} A${r},${r} 0 ${sweep > Math.PI ? 1 : 0} 1 ${x2},${y2} Z`;
      svg.append(tip(node('path', { class: 'chart-slice', d, fill: colorOf(i) }), label));
    }
    angle += sweep;
  });
}

const DRAW = {
  column: (svg, chart, box) => drawBars(svg, chart, box, false),
  bar: (svg, chart, box) => drawBars(svg, chart, box, true),
  line: drawLines,
  scatter: drawScatter,
  pie: drawPie,
};

// drawChart returns the SVG of one chart for the given size in pixels.
export function drawChart(chart, width, height) {
  const svg = node('svg', { class: 'chart', width, height, viewBox: `0 0 ${width} ${height}`, role: 'img', 'aria-label': chart.title || `${chart.type} chart` });
  let box = { x: PAD, y: PAD, w: Math.max(width - 2 * PAD, 10), h: Math.max(height - 2 * PAD, 10) };
  if (chart.title) {
    const lines = String(chart.title).split('\n').slice(0, 2);
    lines.forEach((line, i) => {
      svg.append(node('text', { class: 'chart-title', x: width / 2, y: box.y + TITLE_PX + i * (TITLE_PX + 3), 'text-anchor': 'middle' }, clip(line, (box.w * FONT_PX) / TITLE_PX)));
    });
    const used = lines.length * (TITLE_PX + 3) + 6;
    box = { ...box, y: box.y + used, h: Math.max(box.h - used, 10) };
  }
  const draw = DRAW[chart.type];
  const hasData = chart.series.some((s) => s.values.some((v) => v !== null && v !== undefined));
  if (!draw || !hasData) {
    const note = draw ? 'No data' : `This editor does not show ${chart.type || 'this kind of'} charts.`;
    svg.append(node('text', { class: 'chart-note', x: width / 2, y: box.y + box.h / 2, 'text-anchor': 'middle' }, note));
    return svg;
  }
  box = drawLegend(svg, chart, box);
  draw(svg, chart, box);
  return svg;
}

function refresh() {
  pending = false;
  if (!layer) return;
  if (S.state !== 'editor' || !S.sheet || !S.rows || !S.cols) {
    layer.replaceChildren();
    emit('charts', []);
    return;
  }
  // rawCall: an engine that has no charts function gives no charts, and no
  // error message.
  const res = rawCall('charts', [S.sheet]);
  const charts = res.ok && Array.isArray(res.charts) ? res.charts : [];
  const frag = document.createDocumentFragment();
  let lastRow = 0;
  let lastCol = 0;
  for (const [i, chart] of charts.entries()) {
    if (!chart || !Array.isArray(chart.series) || !(chart.width > 0) || !(chart.height > 0)) continue;
    const left = S.cols.offset(Math.max(1, chart.col));
    const top = S.rows.offset(Math.max(1, chart.row));
    const frame = document.createElement('div');
    frame.className = 'chart-frame';
    // The index of the chart for setChart and removeChart.
    frame.dataset.chartIndex = String(Number.isInteger(chart.index) ? chart.index : i);
    frame.style.left = `${left}px`;
    frame.style.top = `${top}px`;
    frame.style.width = `${chart.width}px`;
    frame.style.height = `${chart.height}px`;
    try {
      frame.append(drawChart(chart, chart.width, chart.height));
    } catch (err) {
      // One chart that fails must not hide the other charts.
      console.error('chart drawing failed', err);
      continue;
    }
    frag.append(frame);
    lastRow = Math.max(lastRow, S.rows.indexAt(top + chart.height));
    lastCol = Math.max(lastCol, S.cols.indexAt(left + chart.width));
  }
  layer.replaceChildren(frag);
  // The grid must reach the bottom right corner of each chart.
  if (lastRow > S.rowCount || lastCol > S.colCount) {
    ensureExtent(Math.min(lastRow, S.rowLimit), Math.min(lastCol, S.colLimit));
    render(false);
  }
  emit('charts', charts);
}

// schedule draws the charts one time for a group of events (a write emits
// 'write', and a layout change emits 'sheet' after it).
function schedule() {
  if (pending) return;
  pending = true;
  queueMicrotask(refresh);
}

export function init() {
  layer = document.createElement('div');
  layer.id = 'chart-layer';
  el.overlay.prepend(layer);
  on('sheet', schedule);
  on('write', schedule);
  on('workbook', schedule);
}
