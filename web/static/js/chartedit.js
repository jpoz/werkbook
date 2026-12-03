// Chart creation and editing. The "Chart" button in #tb-data (and the
// "Insert ... chart" commands in the command panel) makes a new chart from
// the current selection (or its data region) with one addChart call and one
// undo step, then selects it and opens #chart-panel with its settings.
//
// A click on a chart selects it and opens the panel #chart-panel with its
// settings. A change of a field is one setChart call and one undo step.
// Delete (or the button of the panel) removes the chart.
//
// The mouse moves the selected chart and changes its size: a drag of the
// chart moves it, and a drag of one of the eight handles of its border
// changes its size. The position of a chart is a cell, so the top left
// corner goes to the nearest cell corner; the right and the bottom edge
// move by pixels. One drag is one setChart call and one undo step. Escape
// ends a drag with no change.
//
// The engine decides what can change: a chart of an opened file (fixed) keeps
// its type and the number of its series, so those controls are disabled for
// it.

import {
  el, S, on, rawCall, mutate, registerKey, registerCommands, showStatus,
  parseRef, addrOf, clamp, MAX_ROWS, MAX_COLS, HEADER_H,
} from './core.js';
import { registerGridMouseDown, selRange, isSingleSelection, usedClamp } from './grid.js';
import { engineHas, toolButton } from './ui.js';
import { drawChart } from './charts.js';

const TYPES = [
  ['column', 'Column'],
  ['bar', 'Bar'],
  ['line', 'Line'],
  ['pie', 'Pie'],
  ['scatter', 'Scatter'],
];
const LEGENDS = [
  ['right', 'Right'],
  ['left', 'Left'],
  ['top', 'Top'],
  ['bottom', 'Bottom'],
  ['none', 'No legend'],
];
const MIN_SIZE = 80; // pixels
const MAX_SIZE = 4000;
const PANEL_GAP = 8;
const DRAG_START = 3; // pixels that the pointer moves before a drag starts
const MAX_INFERRED_SERIES = 20;
const SAMPLE_ROWS = 50;
const SAMPLE_COLS = 25;
// The handles of the border, by the edges that they move.
const HANDLES = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'];
const CURSORS = {
  move: 'move',
  n: 'ns-resize',
  s: 'ns-resize',
  e: 'ew-resize',
  w: 'ew-resize',
  nw: 'nwse-resize',
  se: 'nwse-resize',
  ne: 'nesw-resize',
  sw: 'nesw-resize',
};

const C = {}; // the controls of the panel
let built = false;
let charts = []; // the charts of the sheet on screen, from the last 'charts' event
// The selected chart: { sheet, index, count, at }. count is the number of
// charts of the sheet and at the cell selection, both at the time of the
// selection: a change of one of them ends the selection.
let selected = null;
// The drag of the selected chart: { kind, index, x0, y0, x, y } from the
// mousedown, and after the pointer moved (active) the chart, its box at the
// start (from), the scroll position at the start and the box of the last
// mousemove (box). kind is 'move' or a handle.
let drag = null;
// placeAfterDraw is true after a drag that changed the chart: the panel
// gets its side again when the chart is drawn at its new place.
let placeAfterDraw = false;
// pendingSelect is { sheet, index } right after addChart: onCharts selects
// the new chart as soon as charts.js draws it.
let pendingSelect = null;

const usable = () => S.state === 'editor' && Boolean(S.sheet) && engineHas('setChart') && engineHas('removeChart');
const canAdd = () => S.state === 'editor' && Boolean(S.sheet) && !S.edit && engineHas('addChart');
const layer = () => document.getElementById('chart-layer');
const chartAt = (index) => charts.find((c) => c && c.index === index) || null;
const selectionKey = () => `${S.anchor.row},${S.anchor.col},${S.focus.row},${S.focus.col}`;
const frameOf = (index) => {
  const node = layer();
  return node ? node.querySelector(`.chart-frame[data-chart-index="${index}"]`) : null;
};
// boxOf is the box of a chart in the layer, as charts.js draws it.
const boxOf = (chart) => ({
  left: S.cols.offset(Math.max(1, chart.col)),
  top: S.rows.offset(Math.max(1, chart.row)),
  width: chart.width,
  height: chart.height,
});

// specOf returns the setChart argument that gives a chart the settings that
// it has. The engine rejects unknown fields, so only fields of the contract
// are in it.
function specOf(chart) {
  return {
    type: chart.type,
    title: chart.title,
    xAxisTitle: chart.xAxisTitle,
    yAxisTitle: chart.yAxisTitle,
    legend: chart.legend,
    row: chart.row,
    col: chart.col,
    width: chart.width,
    height: chart.height,
    series: chart.series.map((s) => ({
      name: s.nameRef ? '' : s.name,
      nameRef: s.nameRef || '',
      categoriesRef: s.categoriesRef || '',
      valuesRef: s.valuesRef || '',
    })),
  };
}

// ------------------------------------------------------------------ controls

// show puts a value in a control and keeps it, so that changed() can tell a
// value of the user from the value of the chart. A field that the user did
// not change gives the setting of the chart back as it is: the text of a
// reference of a file must not change through a read and a write.
function show(control, value) {
  const text = String(value);
  control.value = text;
  control.dataset.shown = text;
}

const changed = (control) => control.value !== control.dataset.shown;

function input(type, label) {
  const node = document.createElement('input');
  node.type = type;
  node.spellcheck = false;
  node.autocomplete = 'off';
  node.setAttribute('aria-label', label);
  return node;
}

function dropdown(label, options) {
  const node = document.createElement('select');
  node.setAttribute('aria-label', label);
  setOptions(node, options);
  return node;
}

function setOptions(node, options) {
  node.replaceChildren(
    ...options.map(([value, text]) => {
      const opt = document.createElement('option');
      opt.value = value;
      opt.textContent = text;
      return opt;
    }),
  );
}

function button(label, className, onClick) {
  const btn = document.createElement('button');
  btn.type = 'button';
  btn.className = className;
  btn.textContent = label;
  btn.addEventListener('click', onClick);
  return btn;
}

function field(label, control) {
  const wrap = document.createElement('label');
  wrap.className = 'ce-field';
  const text = document.createElement('span');
  text.textContent = label;
  wrap.append(text, control);
  return { wrap, text };
}

function block(className, ...nodes) {
  const div = document.createElement('div');
  div.className = className;
  div.append(...nodes);
  return div;
}

// ---------------------------------------------------------------------- fill

// nameText is the text of the name field of a series: the literal name, or
// "=" and the reference of the cell that has the name.
const nameText = (s) => (s.nameRef ? `=${s.nameRef}` : s.name || '');

function seriesRow(i) {
  const row = { name: input('text', `Name of series ${i + 1}`), categories: input('text', ''), values: input('text', `Values of series ${i + 1}`) };
  row.title = document.createElement('span');
  row.title.className = 'ce-series-title';
  row.remove = button('Remove', 'btn link ce-small', () => apply((spec) => spec.series.splice(i, 1)));
  row.remove.setAttribute('aria-label', `Remove series ${i + 1}`);
  row.categoriesField = field('', row.categories);
  row.name.placeholder = 'Text, or =B1';
  row.values.placeholder = 'B2:B7';
  row.categories.placeholder = 'A2:A7';
  row.node = block(
    'ce-series',
    block('ce-row', row.title, row.remove),
    field('Name', row.name).wrap,
    row.categoriesField.wrap,
    field('Values', row.values).wrap,
  );
  return row;
}

// fill shows the settings of a chart in the panel. The rows of the series
// are made again only when their number changes, so the focus stays in a
// field while the chart follows an edit.
function fill(chart) {
  const known = TYPES.some(([value]) => value === chart.type);
  setOptions(C.type, known ? TYPES : [...TYPES, [chart.type, chart.type || 'Other']]);
  show(C.type, chart.type);
  show(C.title, chart.title || '');
  show(C.xTitle, chart.xAxisTitle || '');
  show(C.yTitle, chart.yAxisTitle || '');
  show(C.legend, chart.legend);
  show(C.cell, addrOf(chart.row, chart.col));
  show(C.width, chart.width);
  show(C.height, chart.height);

  const pie = chart.type === 'pie';
  const scatter = chart.type === 'scatter';
  C.xTitleText.textContent = scatter ? 'X axis title' : 'Category axis title';
  C.yTitleText.textContent = scatter ? 'Y axis title' : 'Value axis title';
  // A pie chart has no axes.
  C.xTitle.disabled = pie;
  C.yTitle.disabled = pie;
  C.type.disabled = Boolean(chart.fixed);
  C.note.hidden = !chart.fixed;

  if (C.rows.length !== chart.series.length) {
    C.rows = chart.series.map((_, i) => seriesRow(i));
    C.series.replaceChildren(...C.rows.map((row) => row.node));
  }
  chart.series.forEach((s, i) => {
    const row = C.rows[i];
    row.title.textContent = `Series ${i + 1}`;
    show(row.name, nameText(s));
    show(row.categories, s.categoriesRef || '');
    show(row.values, s.valuesRef || '');
    const label = scatter ? 'X values' : 'Categories';
    row.categoriesField.text.textContent = label;
    row.categories.setAttribute('aria-label', `${label} of series ${i + 1}`);
    row.remove.hidden = Boolean(chart.fixed) || chart.series.length < 2;
  });
  // A pie chart has one series.
  C.addSeries.hidden = Boolean(chart.fixed) || pie;
}

// ---------------------------------------------------------------------- read

const stripEquals = (text) => text.trim().replace(/^=\s*/, '');

function fail(message) {
  showStatus(message, 'error');
  return null;
}

function sizeOf(control, name) {
  const n = Number(control.value);
  if (!Number.isInteger(n) || n < MIN_SIZE || n > MAX_SIZE) {
    return fail(`The ${name} of a chart is a whole number from ${MIN_SIZE} to ${MAX_SIZE} pixels.`);
  }
  return n;
}

// readForm returns the setChart argument for the fields of the panel: the
// settings of the chart, with the values of the fields that the user
// changed. It shows a message and returns null for a value that is not
// valid.
function readForm(chart) {
  const spec = specOf(chart);
  if (changed(C.type)) spec.type = C.type.value;
  if (changed(C.title)) spec.title = C.title.value;
  if (changed(C.xTitle)) spec.xAxisTitle = C.xTitle.value;
  if (changed(C.yTitle)) spec.yAxisTitle = C.yTitle.value;
  if (changed(C.legend)) spec.legend = C.legend.value;
  if (changed(C.cell)) {
    const ref = parseRef(C.cell.value);
    if (!ref || ref.sheet !== undefined || ref.row1 !== ref.row2 || ref.col1 !== ref.col2) {
      return fail('The position of a chart is one cell, for example E2.');
    }
    spec.row = ref.row1;
    spec.col = ref.col1;
  }
  if (changed(C.width)) {
    spec.width = sizeOf(C.width, 'width');
    if (spec.width === null) return null;
  }
  if (changed(C.height)) {
    spec.height = sizeOf(C.height, 'height');
    if (spec.height === null) return null;
  }
  C.rows.forEach((row, i) => {
    const ser = spec.series[i];
    if (!ser) return;
    if (changed(row.name)) {
      const text = row.name.value;
      if (text.trim().startsWith('=')) {
        ser.name = '';
        ser.nameRef = stripEquals(text);
      } else {
        ser.name = text;
        ser.nameRef = '';
      }
    }
    if (changed(row.categories)) ser.categoriesRef = stripEquals(row.categories.value);
    if (changed(row.values)) ser.valuesRef = stripEquals(row.values.value);
  });
  return spec;
}

// --------------------------------------------------------------------- write

// apply writes the fields of the panel to the selected chart. change, when
// given, changes the argument before the call (add a series, for example).
// When the call fails, the panel shows the settings of the chart again.
function apply(change) {
  // After a change of the sheet on screen, the list has the charts of the
  // other sheet until the selection ends.
  if (!selected || selected.sheet !== S.sheet) return;
  const chart = chartAt(selected.index);
  if (!chart) return;
  const spec = readForm(chart);
  if (!spec) {
    fill(chart);
    return;
  }
  if (typeof change === 'function') change(spec);
  // A pie chart of the library has one series. A chart of a file keeps the
  // series that it has.
  let dropped = 0;
  if (!chart.fixed && spec.type === 'pie' && spec.series.length > 1) {
    dropped = spec.series.length - 1;
    spec.series = spec.series.slice(0, 1);
  }
  if (JSON.stringify(spec) === JSON.stringify(specOf(chart))) {
    fill(chart);
    return;
  }
  // mutate emits 'write': charts.js draws the charts again and emits
  // 'charts', and the panel then shows the new settings.
  const res = mutate('setChart', selected.sheet, selected.index, spec);
  if (!res.ok) {
    fill(chart);
    return;
  }
  if (dropped) {
    showStatus(`A pie chart has one series: ${dropped === 1 ? '1 series was' : `${dropped} series were`} removed. Undo brings ${dropped === 1 ? 'it' : 'them'} back.`, 'info');
  }
}

function addSeries() {
  apply((spec) => {
    // The new series is a copy of the last one, so it has valid references.
    const last = spec.series[spec.series.length - 1];
    spec.series.push({ ...last, name: `Series ${spec.series.length + 1}`, nameRef: '' });
  });
}

function removeSelected() {
  if (!selected) return;
  const { sheet, index } = selected;
  // The chart goes: a change of a field that is not applied yet goes too.
  drop();
  mutate('removeChart', sheet, index);
  el.grid.focus({ preventScroll: true });
}

// ----------------------------------------------------------------------- add

const rangeRef = (r1, c1, r2, c2) => (r1 === r2 && c1 === c2 ? addrOf(r1, c1) : `${addrOf(r1, c1)}:${addrOf(r2, c2)}`);
const isNum = (v) => typeof v === 'number' && Number.isFinite(v);
const isText = (v) => typeof v === 'string' && v.trim() !== '';

// chartSourceRange returns the cell range for a new chart: the clamped
// selection for a multi-cell selection, or the data region around the active
// cell for a single-cell selection.
function chartSourceRange() {
  if (isSingleSelection()) {
    if (engineHas('currentRegion')) {
      const res = rawCall('currentRegion', [S.sheet, S.anchor.row, S.anchor.col]);
      if (res.ok && res.range) {
        return { r1: res.range.row1, c1: res.range.col1, r2: res.range.row2, c2: res.range.col2 };
      }
    }
    return { r1: S.anchor.row, c1: S.anchor.col, r2: S.anchor.row, c2: S.anchor.col };
  }
  const clamped = usedClamp(selRange());
  if (clamped) return clamped;
  return { r1: S.anchor.row, c1: S.anchor.col, r2: S.anchor.row, c2: S.anchor.col };
}

// readSample reads a bounded top-left window of cell values from R so header
// and category detection never pulls a huge range across the WASM boundary.
function readSample(R) {
  if (!engineHas('getValues')) return null;
  const r2 = Math.min(R.r2, R.r1 + SAMPLE_ROWS - 1);
  const c2 = Math.min(R.c2, R.c1 + SAMPLE_COLS - 1);
  const res = rawCall('getValues', [S.sheet, R.r1, R.c1, r2, c2]);
  return res.ok && Array.isArray(res.values) ? res.values : null;
}

// inferChart builds the series, title and axis titles of a new chart of kind
// type from the range R and its sampled values.
function inferChart(R, sample, type) {
  const rows = R.r2 - R.r1 + 1;
  const cols = R.c2 - R.c1 + 1;
  const sRows = sample ? sample.length : 0;
  const sCols = sRows && Array.isArray(sample[0]) ? sample[0].length : 0;

  const rowHas = (ri, cStart, pred) => {
    if (ri >= sRows) return false;
    for (let c = cStart; c < sCols; c += 1) if (pred(sample[ri][c])) return true;
    return false;
  };
  const colHas = (ci, rStart, pred) => {
    if (ci >= sCols) return false;
    for (let r = rStart; r < sRows; r += 1) if (pred(sample[r][ci])) return true;
    return false;
  };
  const bodyHas = (rStart, cStart, pred) => {
    for (let r = rStart; r < sRows; r += 1) {
      for (let c = cStart; c < sCols; c += 1) if (pred(sample[r][c])) return true;
    }
    return false;
  };

  let title = '';
  let xAxisTitle = '';
  let yAxisTitle = '';
  let series = [];
  let emptyCell = false;

  if (rows === 1 && cols === 1) {
    emptyCell = !sample || sample[0][0] === null || sample[0][0] === '';
    series.push({ name: '', nameRef: '', categoriesRef: '', valuesRef: addrOf(R.r1, R.c1) });
  } else if (cols === 1) {
    const hasHeader = Boolean(sample && isText(sample[0][0]) && colHas(0, 1, isNum));
    if (hasHeader) {
      title = sample[0][0].trim();
      series.push({ name: '', nameRef: addrOf(R.r1, R.c1), categoriesRef: '', valuesRef: rangeRef(R.r1 + 1, R.c1, R.r2, R.c1) });
    } else {
      series.push({ name: '', nameRef: '', categoriesRef: '', valuesRef: rangeRef(R.r1, R.c1, R.r2, R.c1) });
    }
  } else if (rows === 1) {
    const hasHeader = Boolean(sample && isText(sample[0][0]) && rowHas(0, 1, isNum));
    if (hasHeader) {
      title = sample[0][0].trim();
      series.push({ name: '', nameRef: addrOf(R.r1, R.c1), categoriesRef: '', valuesRef: rangeRef(R.r1, R.c1 + 1, R.r1, R.c2) });
    } else {
      series.push({ name: '', nameRef: '', categoriesRef: '', valuesRef: rangeRef(R.r1, R.c1, R.r1, R.c2) });
    }
  } else if (sample && cols > rows && rowHas(0, 1, isText) && !rowHas(0, 1, isNum) && colHas(0, 1, isText) && !colHas(0, 1, isNum) && bodyHas(1, 1, isNum)) {
    // Wide table with categories across the top row and series names in the first column.
    const categoriesRef = rangeRef(R.r1, R.c1 + 1, R.r1, R.c2);
    const lastRow = Math.min(R.r2, R.r1 + MAX_INFERRED_SERIES);
    for (let r = R.r1 + 1; r <= lastRow; r += 1) {
      series.push({ name: '', nameRef: addrOf(r, R.c1), categoriesRef, valuesRef: rangeRef(r, R.c1 + 1, r, R.c2) });
    }
    if (series.length === 1 && isText(sample[1][0])) title = sample[1][0].trim();
  } else if (sample && cols > rows && rowHas(0, 0, isText) && !rowHas(0, 0, isNum) && !colHas(0, 1, isText) && bodyHas(1, 0, isNum)) {
    // Wide table with categories across the top row and numeric series below.
    const categoriesRef = rangeRef(R.r1, R.c1, R.r1, R.c2);
    const lastRow = Math.min(R.r2, R.r1 + MAX_INFERRED_SERIES);
    for (let r = R.r1 + 1; r <= lastRow; r += 1) {
      series.push({ name: '', nameRef: '', categoriesRef, valuesRef: rangeRef(r, R.c1, r, R.c2) });
    }
  } else {
    // Column-oriented table (the common layout).
    const hasHeader = Boolean(sample && rowHas(0, 0, isText) && !rowHas(0, 0, isNum) && bodyHas(1, 0, isNum));
    const rStart = hasHeader ? 1 : 0;
    const dataR1 = R.r1 + rStart;
    const hasCategories = type === 'scatter'
      ? true
      : Boolean(sample && colHas(0, rStart, isText) && !colHas(0, rStart, isNum) && bodyHas(rStart, 1, isNum));
    const cStart = hasCategories ? 1 : 0;
    const categoriesRef = hasCategories ? rangeRef(dataR1, R.c1, R.r2, R.c1) : '';
    const lastCol = Math.min(R.c2, R.c1 + cStart + MAX_INFERRED_SERIES - 1);
    for (let c = R.c1 + cStart; c <= lastCol; c += 1) {
      series.push({ name: '', nameRef: hasHeader ? addrOf(R.r1, c) : '', categoriesRef, valuesRef: rangeRef(dataR1, c, R.r2, c) });
    }
    if (series.length === 1 && hasHeader && sample && cStart < sCols && isText(sample[0][cStart])) {
      title = sample[0][cStart].trim();
    }
    if (type === 'scatter' && hasHeader && sample) {
      if (isText(sample[0][0])) xAxisTitle = sample[0][0].trim();
      if (series.length === 1 && sCols > 1 && isText(sample[0][1])) yAxisTitle = sample[0][1].trim();
    }
  }

  if (type === 'pie' && series.length > 1) {
    series = series.slice(0, 1);
    if (!title && sample && series[0].nameRef) {
      const ref = parseRef(series[0].nameRef);
      if (ref) {
        const sr = ref.row1 - R.r1;
        const sc = ref.col1 - R.c1;
        if (sr >= 0 && sr < sRows && sc >= 0 && sc < sCols && isText(sample[sr][sc])) {
          title = sample[sr][sc].trim();
        }
      }
    }
  }
  const legend = type === 'pie' || series.length > 1 ? 'right' : 'none';
  return { title, xAxisTitle, yAxisTitle, legend, series, emptyCell };
}

// pickAnchor chooses the top left cell for a new chart: to the right of the
// data range with one blank column (or below when near the right edge), and
// staggered so two new charts do not stack on the exact same cell.
function pickAnchor(R, emptyCell) {
  let row = R.r1;
  let col = R.c1;
  if (!emptyCell) {
    if (R.c2 + 2 <= MAX_COLS) {
      col = R.c2 + 2;
    } else {
      row = Math.min(R.r2 + 2, MAX_ROWS);
      col = R.c1;
    }
  }
  for (let tries = 0; tries < 25; tries += 1) {
    if (!charts.some((c) => c.row === row && c.col === col)) break;
    row = Math.min(row + 2, MAX_ROWS);
    col = Math.min(col + 1, MAX_COLS);
  }
  return { row, col };
}

function scrollChartIntoView(chart) {
  const box = boxOf(chart);
  const viewW = Math.max(0, el.grid.clientWidth - S.rw);
  const viewH = Math.max(0, el.grid.clientHeight - HEADER_H);
  const margin = 16;
  if (box.left < el.grid.scrollLeft) {
    el.grid.scrollLeft = Math.max(0, box.left - margin);
  } else if (box.left + box.width > el.grid.scrollLeft + viewW) {
    el.grid.scrollLeft = Math.max(0, Math.min(box.left - margin, box.left + box.width - viewW + margin));
  }
  if (box.top < el.grid.scrollTop) {
    el.grid.scrollTop = Math.max(0, box.top - margin);
  } else if (box.top + box.height > el.grid.scrollTop + viewH) {
    el.grid.scrollTop = Math.max(0, Math.min(box.top - margin, box.top + box.height - viewH + margin));
  }
}

function insertChart(type = 'column') {
  if (!canAdd()) return;
  deselect();
  const R = chartSourceRange();
  const sample = readSample(R);
  const inferred = inferChart(R, sample, type);
  const anchor = pickAnchor(R, inferred.emptyCell);
  const spec = {
    type,
    title: inferred.title,
    xAxisTitle: inferred.xAxisTitle,
    yAxisTitle: inferred.yAxisTitle,
    legend: inferred.legend,
    row: anchor.row,
    col: anchor.col,
    width: 0,
    height: 0,
    series: inferred.series,
  };
  const res = mutate('addChart', S.sheet, spec);
  if (!res.ok) return;
  if (Number.isInteger(res.index)) pendingSelect = { sheet: S.sheet, index: res.index };
}

function refreshAddButton() {
  if (C.addChart) C.addChart.disabled = !canAdd();
}

// ----------------------------------------------------------------- selection

// mark shows the selection: the border of the selected chart and the box
// with its handles. charts.js makes the nodes of the layer again at each
// draw, so each draw calls it.
function mark() {
  const node = layer();
  if (!node) return;
  for (const frame of node.querySelectorAll('.chart-frame')) {
    frame.classList.toggle('selected', Boolean(selected) && Number(frame.dataset.chartIndex) === selected.index);
  }
  let handles = node.querySelector('.chart-handles');
  const chart = selected ? chartAt(selected.index) : null;
  if (!chart || !frameOf(selected.index)) {
    if (handles) handles.remove();
    return;
  }
  if (!handles) {
    handles = block('chart-handles', ...HANDLES.map((dir) => {
      const handle = document.createElement('div');
      handle.className = 'ce-handle';
      handle.dataset.handle = dir;
      return handle;
    }));
    node.append(handles);
  }
  handles.classList.remove('ghost');
  setBox(handles, boxOf(chart));
}

function setBox(node, box) {
  node.style.left = `${box.left}px`;
  node.style.top = `${box.top}px`;
  node.style.width = `${box.width}px`;
  node.style.height = `${box.height}px`;
}

// flush applies the change of the field that has the focus. A field applies
// its value when it loses the focus (the change event).
function flush() {
  const active = document.activeElement;
  if (active && el.chartPanel.contains(active) && typeof active.blur === 'function') active.blur();
}

// place puts the panel at the right side of the window, or at the left side
// when it would cover the selected chart there and the left side is free.
function place() {
  const panel = el.chartPanel;
  panel.dataset.side = 'right';
  const node = layer();
  const frame = node && selected ? frameOf(selected.index) : null;
  if (!frame) return;
  const f = frame.getBoundingClientRect();
  const p = panel.getBoundingClientRect();
  if (f.right > p.left - PANEL_GAP && f.left >= p.width + (window.innerWidth - p.right) + PANEL_GAP) {
    panel.dataset.side = 'left';
  }
}

function select(index) {
  if (!chartAt(index)) return;
  flush();
  const chart = chartAt(index);
  if (!chart) return;
  selected = { sheet: S.sheet, index, count: charts.length, at: selectionKey() };
  mark();
  C.rows = [];
  fill(chart);
  el.chartPanel.hidden = false;
  place();
}

// drop ends the selection with no write.
function drop() {
  pendingSelect = null;
  cancelDrag();
  if (!selected) return;
  selected = null;
  mark();
  el.chartPanel.hidden = true;
}

// deselect ends the selection. The change of a field that has the focus is
// applied first.
function deselect() {
  if (!selected) return;
  flush();
  drop();
}

function onCharts(list) {
  charts = Array.isArray(list) ? list : [];
  const node = layer();
  if (node) node.classList.toggle('editable', usable() && charts.length > 0);
  if (pendingSelect) {
    const target = pendingSelect;
    pendingSelect = null;
    const created = target.sheet === S.sheet ? chartAt(target.index) : null;
    if (created && usable()) {
      scrollChartIntoView(created);
      select(target.index);
      el.grid.focus({ preventScroll: true });
      return;
    }
  }
  if (!selected) return;
  // An undo or a redo can add or remove a chart: the index is then the
  // index of a different chart.
  const chart = chartAt(selected.index);
  if (selected.sheet !== S.sheet || charts.length !== selected.count || !chart) {
    drop();
    return;
  }
  mark();
  fill(chart);
  if (placeAfterDraw) {
    placeAfterDraw = false;
    place();
  }
  // A draw in a drag (the grid got more rows, for example) made the nodes
  // of the layer again: the chart of the drag gets its box of the drag.
  if (drag && drag.active) {
    drag.chart = chart;
    dragUpdate();
  }
}

function onMouseDown(e) {
  if (!built || !usable() || S.edit) return false;
  const target = e.target instanceof Element ? e.target : null;
  // The handles are not in the frame of the chart.
  const handle = target ? target.closest('.ce-handle') : null;
  const frame = !handle && target ? target.closest('.chart-frame') : null;
  if (!handle && !frame) {
    deselect();
    return false;
  }
  e.preventDefault();
  if (frame) {
    const index = Number(frame.dataset.chartIndex);
    if (!selected || selected.index !== index) select(index);
  }
  // The grid has the focus, so that Delete, Escape and the undo keys apply.
  el.grid.focus({ preventScroll: true });
  if (selected) {
    drag = { kind: handle ? handle.dataset.handle : 'move', index: selected.index, x0: e.clientX, y0: e.clientY, x: e.clientX, y: e.clientY, active: false };
  }
  return true;
}

// ---------------------------------------------------------------------- drag

// nearest returns the row or the column whose start is nearest to a
// position of the layer.
function nearest(axis, px, max) {
  const i = axis.indexAt(px);
  return clamp(px - axis.offset(i) > axis.size(i) / 2 ? i + 1 : i, 1, max);
}

// edgeCell returns the row or the column for the top or the left edge of a
// chart whose other edge stays at end: the one nearest to the position that
// gives the chart a size from MIN_SIZE to MAX_SIZE.
function edgeCell(axis, px, end, max) {
  let i = nearest(axis, Math.max(0, px), max);
  while (i > 1 && end - axis.offset(i) < MIN_SIZE) i -= 1;
  while (i < max && end - axis.offset(i) > MAX_SIZE) i += 1;
  return i;
}

// dragBox returns the place of the chart for the position of the pointer:
// its cell, its size and its box in the layer. For a move, free is the box
// that follows the pointer with no cell.
function dragBox(d) {
  // A scroll in the drag moves the layer below the pointer.
  const dx = d.x - d.x0 + el.grid.scrollLeft - d.scrollLeft;
  const dy = d.y - d.y0 + el.grid.scrollTop - d.scrollTop;
  const from = d.from;
  if (d.kind === 'move') {
    const free = { left: Math.max(0, from.left + dx), top: Math.max(0, from.top + dy), width: from.width, height: from.height };
    const col = nearest(S.cols, free.left, MAX_COLS);
    const row = nearest(S.rows, free.top, MAX_ROWS);
    return { row, col, left: S.cols.offset(col), top: S.rows.offset(row), width: from.width, height: from.height, free };
  }
  let { left, top } = from;
  let right = from.left + from.width;
  let bottom = from.top + from.height;
  let { row, col } = d.chart;
  if (d.kind.includes('e')) right = left + clamp(Math.round(from.width + dx), MIN_SIZE, MAX_SIZE);
  if (d.kind.includes('s')) bottom = top + clamp(Math.round(from.height + dy), MIN_SIZE, MAX_SIZE);
  if (d.kind.includes('w')) {
    col = edgeCell(S.cols, from.left + dx, right, MAX_COLS);
    left = S.cols.offset(col);
  }
  if (d.kind.includes('n')) {
    row = edgeCell(S.rows, from.top + dy, bottom, MAX_ROWS);
    top = S.rows.offset(row);
  }
  return { row, col, left, top, width: Math.round(right - left), height: Math.round(bottom - top) };
}

// showDrag draws the chart of a drag in a box. ghost is the box of the
// dashed border that shows the place of the chart after a move; with no
// ghost the handles are on the box.
function showDrag(d, box, ghost) {
  const node = layer();
  const frame = frameOf(d.index);
  if (!node || !frame) return;
  frame.classList.toggle('dragging', Boolean(ghost));
  setBox(frame, box);
  const svg = frame.querySelector('svg');
  if (!svg || Number(svg.getAttribute('width')) !== box.width || Number(svg.getAttribute('height')) !== box.height) {
    try {
      frame.replaceChildren(drawChart(d.chart, box.width, box.height));
    } catch (err) {
      console.error('chart drawing failed', err);
    }
  }
  const handles = node.querySelector('.chart-handles');
  if (!handles) return;
  handles.classList.toggle('ghost', Boolean(ghost));
  setBox(handles, ghost || box);
}

function dragUpdate() {
  if (!drag || !drag.active) return;
  drag.box = dragBox(drag);
  if (drag.kind === 'move') showDrag(drag, drag.box.free, drag.box);
  else showDrag(drag, drag.box, null);
}

// dragTick is the animation frame loop of a drag. It scrolls the grid while
// the pointer is out of the grid.
function dragTick() {
  if (!drag || !drag.active) return;
  const g = el.grid.getBoundingClientRect();
  let dx = 0;
  let dy = 0;
  if (drag.y > g.bottom) dy = 30;
  else if (drag.y < g.top + HEADER_H) dy = -30;
  if (drag.x > g.right) dx = 60;
  else if (drag.x < g.left + S.rw) dx = -60;
  if (dx || dy) {
    el.grid.scrollTop += dy;
    el.grid.scrollLeft += dx;
    dragUpdate();
  }
  drag.raf = requestAnimationFrame(dragTick);
}

// startDrag makes the drag active when the pointer moved far enough from
// the place of the mousedown. It reads the chart at that time: the
// mousedown can apply the field of the panel that had the focus.
function startDrag() {
  const chart = selected && selected.sheet === S.sheet && selected.index === drag.index ? chartAt(drag.index) : null;
  if (!chart || !usable() || S.edit) {
    drag = null;
    return;
  }
  Object.assign(drag, { active: true, chart, from: boxOf(chart), scrollLeft: el.grid.scrollLeft, scrollTop: el.grid.scrollTop });
  // The cursor of the drag shows over all nodes, and the panel does not
  // cover the sheet below the pointer (chartedit.css).
  const root = document.documentElement;
  root.dataset.chartDrag = drag.kind;
  root.style.setProperty('--chart-drag-cursor', CURSORS[drag.kind] || 'move');
  drag.raf = requestAnimationFrame(dragTick);
}

// stopDrag ends the drag and returns it. The chart stays as the drag drew
// it.
function stopDrag() {
  const d = drag;
  drag = null;
  if (d && d.active) {
    cancelAnimationFrame(d.raf);
    const root = document.documentElement;
    delete root.dataset.chartDrag;
    root.style.removeProperty('--chart-drag-cursor');
  }
  return d;
}

// cancelDrag ends the drag with no change of the chart.
function cancelDrag() {
  const d = stopDrag();
  if (!d || !d.active) return;
  showDrag(d, d.from, null);
}

function onDragMove(e) {
  if (!drag) return;
  drag.x = e.clientX;
  drag.y = e.clientY;
  if (!drag.active) {
    if (Math.abs(drag.x - drag.x0) < DRAG_START && Math.abs(drag.y - drag.y0) < DRAG_START) return;
    startDrag();
  }
  dragUpdate();
}

function onDragEnd() {
  const d = stopDrag();
  if (!d || !d.active) return;
  const { chart, box } = d;
  const same = !box || (box.row === chart.row && box.col === chart.col && box.width === chart.width && box.height === chart.height);
  if (same || !selected || selected.index !== d.index) {
    showDrag(d, d.from, null);
    return;
  }
  // mutate emits 'write': charts.js draws the chart at its new place.
  placeAfterDraw = true;
  const res = mutate('setChart', selected.sheet, d.index, { ...specOf(chart), row: box.row, col: box.col, width: box.width, height: box.height });
  if (!res.ok) {
    placeAfterDraw = false;
    showDrag(d, d.from, null);
  }
}

function onDragKey(e) {
  if (!drag || !drag.active || e.key !== 'Escape') return;
  // The Escape key ends the drag, and not the selection.
  e.preventDefault();
  e.stopPropagation();
  cancelDrag();
}

// --------------------------------------------------------------------- build

function build() {
  const panel = el.chartPanel;
  if (!panel) return false;
  if (el.tbData) {
    C.addChart = toolButton(el.tbData, {
      id: 'chart-add',
      label: 'Chart',
      title: 'Insert a chart from the selection',
      ariaLabel: 'Insert chart',
      onClick: () => insertChart('column'),
    });
  }
  panel.setAttribute('role', 'region');
  panel.setAttribute('aria-label', 'Chart settings');

  const heading = document.createElement('h2');
  heading.textContent = 'Chart';
  const close = button('×', 'btn icon', () => {
    deselect();
    el.grid.focus({ preventScroll: true });
  });
  close.setAttribute('aria-label', 'Close the chart settings');
  close.title = 'Close';

  C.type = dropdown('Chart type', TYPES);
  C.title = input('text', 'Chart title');
  C.xTitle = input('text', 'Category axis title');
  C.yTitle = input('text', 'Value axis title');
  C.legend = dropdown('Legend', LEGENDS);
  C.cell = input('text', 'Cell of the top left corner');
  C.width = input('number', 'Width in pixels');
  C.height = input('number', 'Height in pixels');
  for (const control of [C.width, C.height]) {
    control.min = String(MIN_SIZE);
    control.max = String(MAX_SIZE);
    control.step = '1';
  }
  const xTitle = field('Category axis title', C.xTitle);
  const yTitle = field('Value axis title', C.yTitle);
  C.xTitleText = xTitle.text;
  C.yTitleText = yTitle.text;

  C.note = document.createElement('p');
  C.note.className = 'ce-note';
  C.note.textContent = 'This chart is from the file. Its type and the number of its series cannot change here.';

  C.rows = [];
  C.series = block('ce-series-list');
  C.addSeries = button('Add series', 'btn ce-small', addSeries);
  C.remove = button('Remove chart', 'btn danger', removeSelected);

  panel.replaceChildren(
    block('ce-row ce-head', heading, close),
    C.note,
    field('Type', C.type).wrap,
    field('Title', C.title).wrap,
    xTitle.wrap,
    yTitle.wrap,
    field('Legend', C.legend).wrap,
    block('ce-row ce-place', field('Position', C.cell).wrap, field('Width', C.width).wrap, field('Height', C.height).wrap),
    C.series,
    block('ce-row', C.addSeries),
    block('ce-row ce-foot', C.remove),
  );

  // A text field applies its value when the user commits it: Enter, or a
  // move of the focus. A list applies it at once.
  panel.addEventListener('change', (e) => {
    if (e.target instanceof HTMLInputElement || e.target instanceof HTMLSelectElement) apply();
  });
  panel.addEventListener('keydown', (e) => {
    if (e.isComposing || e.key !== 'Escape') return;
    e.preventDefault();
    // Escape takes back the text of the field, then closes the panel.
    const chart = selected ? chartAt(selected.index) : null;
    if (chart) fill(chart);
    drop();
    el.grid.focus({ preventScroll: true });
  });
  return true;
}

export function init() {
  built = build();
  if (!built) return;
  refreshAddButton();
  on('charts', onCharts);
  on('workbook', () => {
    drop();
    refreshAddButton();
  });
  on('sheet', refreshAddButton);
  on('edit:start', () => {
    deselect();
    refreshAddButton();
  });
  on('edit:end', refreshAddButton);
  // A move of the cell selection (the arrow keys, the name box, an undo
  // that selects its range) ends the selection of the chart.
  on('selection', () => {
    if (selected && selected.at !== selectionKey()) deselect();
  });
  registerGridMouseDown(onMouseDown);
  document.addEventListener('mousemove', onDragMove);
  document.addEventListener('mouseup', onDragEnd);
  // The capture phase: before the keys of the grid.
  document.addEventListener('keydown', onDragKey, true);
  window.addEventListener('blur', cancelDrag);

  const whenSelected = (fn) => () => {
    if (!selected) return false;
    fn();
    return true;
  };
  registerKey('grid', { key: 'Delete' }, whenSelected(removeSelected));
  registerKey('grid', { key: 'Backspace' }, whenSelected(removeSelected));
  registerKey('grid', { key: 'Escape' }, whenSelected(deselect));

  registerCommands([
    {
      id: 'chart-add-column',
      title: 'Insert column chart',
      group: 'Data',
      keywords: 'add new chart graph plot column',
      enabled: canAdd,
      run: () => insertChart('column'),
    },
    {
      id: 'chart-add-bar',
      title: 'Insert bar chart',
      group: 'Data',
      keywords: 'add new chart graph plot horizontal',
      enabled: canAdd,
      run: () => insertChart('bar'),
    },
    {
      id: 'chart-add-line',
      title: 'Insert line chart',
      group: 'Data',
      keywords: 'add new chart graph plot trend',
      enabled: canAdd,
      run: () => insertChart('line'),
    },
    {
      id: 'chart-add-pie',
      title: 'Insert pie chart',
      group: 'Data',
      keywords: 'add new chart graph plot slice share',
      enabled: canAdd,
      run: () => insertChart('pie'),
    },
    {
      id: 'chart-add-scatter',
      title: 'Insert scatter chart',
      group: 'Data',
      keywords: 'add new chart graph plot xy points',
      enabled: canAdd,
      run: () => insertChart('scatter'),
    },
  ]);
}
