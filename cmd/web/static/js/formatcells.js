// "Format cells": the dialog with the number formats.
//
// It opens from the context menu of the cells, from the key Ctrl+1, and from
// "More formats…" of the format control of the toolbar (format.js). The
// dialog starts with the format of the active cell and shows the value of
// that cell with the format that the settings give. "Apply" is one setStyle
// call for the selection (one undo step).
//
// The settings and the format codes are in numfmt.js. The engine gives the
// format of a cell (cellFormat) and the sample text (formatPreview).

import { S, el, rawCall, registerKey } from './core.js';
import { selRange, setSelection, pointToCell } from './grid.js';
import { openMenu, engineHas } from './ui.js';
import { apply, canFormat } from './format.js';
import {
  CATEGORIES, SYMBOLS, DATE_CODES, TIME_CODES, MAX_DECIMALS, DEFAULTS, buildCode, parseCode,
} from './numfmt.js';

const D = {}; // the controls of the dialog
let spec = { ...DEFAULTS }; // the settings on screen
let cell = null; // the active cell at the time the dialog opened

// canFormatCells: the dialog can open now. format.js uses it for the
// command of the command panel.
export const canFormatCells = () => canFormat() && engineHas('cellFormat') && engineHas('formatPreview');
const usable = canFormatCells;

export const formatCellsIsOpen = () => Boolean(D.dialog && D.dialog.open);

// sampleOf returns the text that a format code gives for the sample value
// of the engine, or '' when the engine rejects the code.
function sampleOf(code) {
  const res = rawCall('formatPreview', [code]);
  return res.ok ? res.display : '';
}

// fillTypes puts the formats of the category date or time in the list. An
// option shows a sample date with the format, and the format code.
function fillTypes() {
  const codes = spec.category === 'time' ? TIME_CODES : DATE_CODES;
  const current = spec.category === 'time' ? spec.time : spec.date;
  const options = codes.map((code) => {
    const option = document.createElement('option');
    option.value = code;
    option.textContent = `${sampleOf(code)}  (${code})`;
    return option;
  });
  D.type.replaceChildren(...options);
  D.type.value = current;
}

// show puts the settings in the controls and shows the controls of the
// category.
function show() {
  for (const radio of D.categories.querySelectorAll('input')) radio.checked = radio.value === spec.category;
  for (const node of D.form.querySelectorAll('[data-for]')) {
    node.hidden = !node.dataset.for.split(' ').includes(spec.category);
  }
  D.decimals.value = String(spec.decimals);
  D.separator.checked = spec.separator;
  D.symbol.value = spec.symbol;
  D.negative.value = spec.negative;
  D.code.value = spec.custom;
  if (spec.category === 'date' || spec.category === 'time') fillTypes();
  preview();
}

// preview shows the value of the active cell with the format code of the
// settings. A code that the engine rejects cannot be applied.
function preview() {
  const code = buildCode(spec);
  const res = code.trim() === ''
    ? { ok: false, error: 'Type a format code.' }
    : rawCall('formatPreview', [code, cell.sheet, cell.row, cell.col]);
  D.ok.disabled = !res.ok;
  if (!res.ok) {
    D.sample.dataset.kind = 'error';
    D.sampleLabel.textContent = 'Sample';
    D.sampleText.textContent = res.error.charAt(0).toUpperCase() + res.error.slice(1);
    return;
  }
  delete D.sample.dataset.kind;
  // With no number in the active cell, the engine formats an example value.
  D.sampleLabel.textContent = res.sample ? 'Example' : 'Sample';
  D.sampleText.textContent = res.display;
}

function setCategory(category) {
  if (category === spec.category) return;
  // The custom code starts from the code of the settings that were on
  // screen, so a user can change a format that the dialog made.
  if (category === 'custom') spec.custom = buildCode(spec);
  spec.category = category;
  show();
}

// readControls takes the settings of the category from the controls.
function readControls() {
  const n = Math.trunc(Number(D.decimals.value));
  spec.decimals = Number.isFinite(n) ? Math.min(MAX_DECIMALS, Math.max(0, n)) : 0;
  spec.separator = D.separator.checked;
  spec.symbol = D.symbol.value;
  spec.negative = D.negative.value === 'parens' ? 'parens' : 'minus';
  spec.custom = D.code.value;
  if (spec.category === 'date' && D.type.value) spec.date = D.type.value;
  if (spec.category === 'time' && D.type.value) spec.time = D.type.value;
  preview();
}

// openFormatCells shows the dialog for the selection. It returns false when
// the editor cannot format now (no sheet, an open cell edit, an engine with
// no number format functions).
export function openFormatCells() {
  if (!D.dialog || formatCellsIsOpen() || S.confirmResolve || !usable()) return false;
  cell = { sheet: S.sheet, row: S.anchor.row, col: S.anchor.col };
  const res = rawCall('cellFormat', [cell.sheet, cell.row, cell.col]);
  spec = parseCode(res.ok ? res.code : 'General');
  D.dialog.returnValue = '';
  D.dialog.showModal();
  show();
  const current = D.categories.querySelector('input:checked');
  if (current) current.focus();
  return true;
}

function onClose() {
  el.grid.focus({ preventScroll: true });
  if (D.dialog.returnValue !== 'apply' || !cell || S.sheet !== cell.sheet) return;
  apply({ numFmtCode: buildCode(spec) });
}

// onCellMenu is the right click on the cells. A click out of the selection
// selects that cell first, as a click does.
function onCellMenu(e) {
  // The cells are in #cells and in the frozen panes. The panes have header
  // cells too; those have the menu of structure.js.
  if (!usable() || !e.target.closest('#cells, #pane-top, #pane-left, #pane-corner')) return;
  if (e.target.closest('[data-col-header], [data-row-header], #corner')) return;
  e.preventDefault();
  const p = pointToCell(e.clientX, e.clientY);
  const R = selRange();
  if (p.row < R.r1 || p.row > R.r2 || p.col < R.c1 || p.col > R.c2) setSelection(p, p, { scroll: false });
  el.grid.focus({ preventScroll: true });
  openMenu([{ cmd: 'format-cells', label: 'Format cells…', onSelect: openFormatCells }], e.clientX, e.clientY);
}

function build() {
  D.dialog = document.getElementById('format-dialog');
  D.form = document.getElementById('format-form');
  if (!D.dialog || !D.form || typeof D.dialog.showModal !== 'function') return false;
  D.categories = document.getElementById('format-categories');
  D.decimals = document.getElementById('format-decimals');
  D.separator = document.getElementById('format-separator');
  D.symbol = document.getElementById('format-symbol');
  D.negative = document.getElementById('format-negative');
  D.type = document.getElementById('format-type');
  D.code = document.getElementById('format-code');
  D.sample = document.getElementById('format-sample');
  D.sampleLabel = document.getElementById('format-sample-label');
  D.sampleText = document.getElementById('format-sample-text');
  D.ok = document.getElementById('format-ok');
  D.cancel = document.getElementById('format-cancel');

  for (const [value, label] of CATEGORIES) {
    const row = document.createElement('label');
    row.className = 'format-category';
    const radio = document.createElement('input');
    radio.type = 'radio';
    radio.name = 'format-category';
    radio.value = value;
    const text = document.createElement('span');
    text.textContent = label;
    row.append(radio, text);
    D.categories.append(row);
  }
  for (const symbol of SYMBOLS) {
    const option = document.createElement('option');
    option.value = symbol;
    option.textContent = symbol;
    D.symbol.append(option);
  }
  D.decimals.max = String(MAX_DECIMALS);
  return true;
}

export function init() {
  if (!build()) return;
  D.categories.addEventListener('change', (e) => setCategory(e.target.value));
  for (const node of [D.decimals, D.separator, D.symbol, D.negative, D.type, D.code]) {
    node.addEventListener('input', readControls);
  }
  // A double click on a date or time format applies it.
  D.type.addEventListener('dblclick', () => {
    if (!D.ok.disabled) D.form.requestSubmit(D.ok);
  });
  D.cancel.addEventListener('click', () => D.dialog.close(''));
  D.dialog.addEventListener('close', onClose);
  // The keys of the dialog are not keys of the grid.
  D.dialog.addEventListener('keydown', (e) => e.stopPropagation());

  el.grid.addEventListener('contextmenu', onCellMenu);
  // Ctrl+1 opens the dialog, as in Excel. While the editor cannot format,
  // the key is not used.
  registerKey('grid', { key: '1', mod: true }, () => openFormatCells());
}
