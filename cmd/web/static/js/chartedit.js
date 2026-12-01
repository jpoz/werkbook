// Chart editing. A click on a chart selects it and opens the panel
// #chart-panel with its settings. A change of a field is one setChart call
// and one undo step. Delete (or the button of the panel) removes the chart.
//
// The engine decides what can change: a chart of an opened file (fixed) keeps
// its type, its position, its size and the number of its series, so those
// controls are disabled for it.
//
// Limits of this stage: the editor does not make new charts, and a chart
// does not move or change its size with the mouse.

import { el, S, on, mutate, registerKey, showStatus, parseRef, addrOf } from './core.js';
import { registerGridMouseDown } from './grid.js';
import { engineHas } from './ui.js';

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

const C = {}; // the controls of the panel
let built = false;
let charts = []; // the charts of the sheet on screen, from the last 'charts' event
// The selected chart: { sheet, index, count, at }. count is the number of
// charts of the sheet and at the cell selection, both at the time of the
// selection: a change of one of them ends the selection.
let selected = null;

const usable = () => S.state === 'editor' && Boolean(S.sheet) && engineHas('setChart') && engineHas('removeChart');
const layer = () => document.getElementById('chart-layer');
const chartAt = (index) => charts.find((c) => c && c.index === index) || null;
const selectionKey = () => `${S.anchor.row},${S.anchor.col},${S.focus.row},${S.focus.col}`;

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
  for (const control of [C.type, C.cell, C.width, C.height]) control.disabled = Boolean(chart.fixed);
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

// ----------------------------------------------------------------- selection

function mark() {
  const node = layer();
  if (!node) return;
  for (const frame of node.querySelectorAll('.chart-frame')) {
    frame.classList.toggle('selected', Boolean(selected) && Number(frame.dataset.chartIndex) === selected.index);
  }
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
  const frame = node && selected ? node.querySelector(`.chart-frame[data-chart-index="${selected.index}"]`) : null;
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
}

function onMouseDown(e) {
  if (!built || !usable() || S.edit) return false;
  const frame = e.target instanceof Element ? e.target.closest('.chart-frame') : null;
  if (!frame) {
    deselect();
    return false;
  }
  e.preventDefault();
  const index = Number(frame.dataset.chartIndex);
  if (!selected || selected.index !== index) select(index);
  // The grid has the focus, so that Delete, Escape and the undo keys apply.
  el.grid.focus({ preventScroll: true });
  return true;
}

// --------------------------------------------------------------------- build

function build() {
  const panel = el.chartPanel;
  if (!panel) return false;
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
  C.note.textContent = 'This chart is from the file. Its type, position, size and number of series cannot change here.';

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
  on('charts', onCharts);
  on('workbook', drop);
  on('edit:start', deselect);
  // A move of the cell selection (the arrow keys, the name box, an undo
  // that selects its range) ends the selection of the chart.
  on('selection', () => {
    if (selected && selected.at !== selectionKey()) deselect();
  });
  registerGridMouseDown(onMouseDown);

  const whenSelected = (fn) => () => {
    if (!selected) return false;
    fn();
    return true;
  };
  registerKey('grid', { key: 'Delete' }, whenSelected(removeSelected));
  registerKey('grid', { key: 'Backspace' }, whenSelected(removeSelected));
  registerKey('grid', { key: 'Escape' }, whenSelected(deselect));
}
