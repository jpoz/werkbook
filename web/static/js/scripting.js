// window.workbook: the scripting interface of the editor.
//
// A program that operates the editor for a user (an agent, a browser test, a
// bookmarklet) reads and writes cells with it, with no need to read pixels:
//
//   workbook.getRange('Q11:R68')          // the shown text, rows of columns
//   workbook.getValues('Q11:R68')         // numbers, strings, booleans, null
//   workbook.setFormula('R11', '=SUMIF(C:C,Q11#,G:G)')
//   workbook.help()                       // all functions
//
// A write goes through mutate of core.js, as each write of the editor does:
// it is one undo step, it sets the mark for unsaved changes and the grid
// shows it. The functions are synchronous. A failure throws an Error with a
// message that says what is wrong.
//
// The interface of the engine (web/README.md, "JavaScript API contract") has
// numbers for rows and columns and result objects. This interface has A1
// references and plain values, which is what a person or an agent types.

import { S, el, MAX_ROWS, MAX_COLS, addrOf, parseRef, rawCall, mutate, hasFunction } from './core.js';
import { setSelection, selRange, isSingleSelection } from './grid.js';
import { showSheet } from './sheets.js';
import { commitEdit } from './edit.js';

const HELP = `window.workbook: read and write the workbook of the editor.

A reference is text: "B5", "B5:D9", "Sheet2!A1:C3", "'My sheet'!A1", or "Q11#"
(the full range that the formula in Q11 spills into). With no sheet name it
is on the sheet on screen. A failure throws an Error.

Read
  sheets()            [{ name, usedRange, active }]; usedRange is "A1:R68" or null
  usedRange(sheet?)   "A1:R68", or null for an empty sheet
  getCell(ref)        { ref, sheet, display, value, input, formula, type, spill, readOnly }
  getRange(ref)       the shown text of each cell: rows of columns of strings
  getValues(ref)      the values: number, string, boolean, or null for an empty cell
  getFormulas(ref)    the editor text: "=SUM(A1:A3)" for a formula, else the typed value
  spillRange(ref)     "Q11:Q68" when the cell is in a spilled range, else null
  selection()         { sheet, active, range }

Write (each call is one undo step)
  setCell(ref, value)      a string as typed ("=A1*2", "12.5", "text"), a number, a
                           boolean, or null to clear; returns getCell(ref). A cell that
                           a formula spills into is read-only: write to the formula cell
  setFormula(ref, text)    the same, and adds the leading "=" when it is absent
  setRange(ref, rows)      rows of columns of values, from the top left cell of ref;
                           returns the range that was written, for example "Q10:R12"
  clearRange(ref)          removes values and formulas; styles stay
  select(ref)              selects the range and shows its sheet

Example
  workbook.setRange("Q10", [["Category", "Spent"]]);
  workbook.setFormula("Q11", '=SORT(UNIQUE(FILTER(C2:C500,C2:C500<>"")))');
  workbook.setFormula("R11", "=SUMIF(C:C,Q11#,G:G)");
  workbook.getRange("Q11#");`;

// -------------------------------------------------------------- references

function need() {
  if (S.state !== 'editor' || !S.sheet) throw new Error('No workbook is open in the editor.');
}

// call runs a read function of the engine. A failure is an Error.
function call(name, ...args) {
  const res = rawCall(name, args);
  if (!res.ok) throw new Error(`${name}: ${res.error}`);
  return res;
}

function sheetName(name) {
  if (name === undefined || name === null || name === '') return S.sheet;
  const lower = String(name).toLowerCase();
  const found = S.sheets.find((s) => s.name.toLowerCase() === lower);
  if (!found) throw new Error(`There is no sheet with the name "${name}".`);
  return found.name;
}

const rangeText = (r) => (r.row1 === r.row2 && r.col1 === r.col2
  ? addrOf(r.row1, r.col1)
  : `${addrOf(r.row1, r.col1)}:${addrOf(r.row2, r.col2)}`);

function spillOf(sheet, row, col) {
  if (!hasFunction('spillRange')) return null;
  const res = rawCall('spillRange', [sheet, row, col]);
  return res.ok && res.range ? res.range : null;
}

// resolve reads a reference: { sheet, row1, col1, row2, col2 }, with the
// corners in order.
function resolve(ref) {
  need();
  if (typeof ref !== 'string' || !ref.trim()) throw new Error('A reference is text, for example "B5" or "B5:D9".');
  const text = ref.trim();
  const spillOp = text.endsWith('#');
  const p = parseRef(spillOp ? text.slice(0, -1) : text);
  if (!p) throw new Error(`"${ref}" is not a reference. Use "B5", "B5:D9", "Sheet2!A1" or "Q11#".`);
  const out = {
    sheet: sheetName(p.sheet),
    row1: Math.min(p.row1, p.row2),
    col1: Math.min(p.col1, p.col2),
    row2: Math.max(p.row1, p.row2),
    col2: Math.max(p.col1, p.col2),
  };
  if (spillOp) {
    if (out.row1 !== out.row2 || out.col1 !== out.col2) throw new Error(`"${ref}": the # operator follows one cell, for example "Q11#".`);
    // As in a formula: a cell with no spilled range gives the cell itself.
    const rg = spillOf(out.sheet, out.row1, out.col1);
    if (rg && rg.row1 === out.row1 && rg.col1 === out.col1) Object.assign(out, rg);
  }
  return out;
}

// --------------------------------------------------------------------- read

function sheets() {
  need();
  return S.sheets.map((s) => ({
    name: s.name,
    usedRange: s.maxRow > 0 && s.maxCol > 0 ? rangeText({ row1: 1, col1: 1, row2: s.maxRow, col2: s.maxCol }) : null,
    active: s.name === S.sheet,
  }));
}

function usedRange(sheet) {
  need();
  const name = sheetName(sheet);
  return sheets().find((s) => s.name === name).usedRange;
}

// cellGrid reads the cells of a range and gives one value for each cell,
// rows of columns. pick gets the cell of the engine; empty is the value of
// a cell that the engine does not list.
function cellGrid(ref, pick, empty) {
  const r = resolve(ref);
  const res = call('getRange', r.sheet, r.row1, r.col1, r.row2, r.col2);
  const rows = [];
  for (let i = r.row1; i <= r.row2; i++) rows.push(new Array(r.col2 - r.col1 + 1).fill(empty));
  for (const cell of res.cells) rows[cell.row - r.row1][cell.col - r.col1] = pick(cell);
  return rows;
}

const getRange = (ref) => cellGrid(ref, (cell) => (cell.display == null ? '' : String(cell.display)), '');
const getFormulas = (ref) => cellGrid(ref, (cell) => (cell.input == null ? '' : String(cell.input)), '');

function getValues(ref) {
  const r = resolve(ref);
  return call('getValues', r.sheet, r.row1, r.col1, r.row2, r.col2).values;
}

// "Q11#" and "B5:D9" are ranges; getCell reads their first cell.
function getCell(ref) {
  const r = resolve(ref);
  return readCell(r.sheet, r.row1, r.col1);
}

function readCell(sheet, row, col) {
  const res = call('getRange', sheet, row, col, row, col);
  const cell = res.cells.length ? res.cells[0] : null;
  const spill = spillOf(sheet, row, col);
  return {
    ref: addrOf(row, col),
    sheet,
    display: cell && cell.display != null ? String(cell.display) : '',
    value: call('getValues', sheet, row, col, row, col).values[0][0],
    input: cell && cell.input != null ? String(cell.input) : '',
    formula: cell && cell.formula ? String(cell.input) : null,
    type: cell ? cell.type : 'empty',
    spill: spill ? rangeText(spill) : null,
    // A cell that a formula spills into takes no input.
    readOnly: Boolean(cell && cell.spill && !cell.formula),
  };
}

function spillRange(ref) {
  const r = resolve(ref);
  const rg = spillOf(r.sheet, r.row1, r.col1);
  return rg ? rangeText(rg) : null;
}

function selection() {
  need();
  const R = selRange();
  return {
    sheet: S.sheet,
    active: addrOf(S.anchor.row, S.anchor.col),
    range: isSingleSelection()
      ? addrOf(S.anchor.row, S.anchor.col)
      : rangeText({ row1: R.r1, col1: R.c1, row2: Math.min(R.r2, MAX_ROWS), col2: Math.min(R.c2, MAX_COLS) }),
  };
}

// -------------------------------------------------------------------- write

// inputOf gives the editor text of a value: the text that a user types.
function inputOf(value) {
  if (value === null || value === undefined) return '';
  if (typeof value === 'string') return value;
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  if (typeof value === 'number' && Number.isFinite(value)) return String(value);
  throw new Error(`A cell takes a string, a finite number, a boolean or null, not ${typeof value === 'number' ? value : typeof value}.`);
}

// write runs a function of the engine that changes the workbook. An open
// cell edit is committed first, as a click on a different cell does.
function write(name, ...args) {
  if (S.edit && !commitEdit(null, false)) throw new Error('The open cell edit cannot be committed. Press Escape in the editor, then try again.');
  const res = mutate(name, ...args);
  if (!res.ok) throw new Error(`${name}: ${res.error}`);
  return res;
}

// refuseSpill throws when a cell of the range takes its value from a formula
// in a different cell. The grid does not let a user type in such a cell;
// a write there would block the formula (#SPILL!).
function refuseSpill(sheet, box) {
  const res = call('getRange', sheet, box.row1, box.col1, box.row2, box.col2);
  const hit = res.cells.find((cell) => cell.spill && !cell.formula);
  if (!hit) return;
  const rg = spillOf(sheet, hit.row, hit.col);
  const owner = rg ? ` Write to ${addrOf(rg.row1, rg.col1)}, the cell that has the formula of ${rangeText(rg)}.` : '';
  throw new Error(`${addrOf(hit.row, hit.col)} is part of a spilled array and is read-only.${owner}`);
}

function setCell(ref, value) {
  const r = resolve(ref);
  if (r.row1 !== r.row2 || r.col1 !== r.col2) throw new Error(`setCell takes one cell, and "${ref}" is a range. Use setRange.`);
  const input = inputOf(value);
  refuseSpill(r.sheet, r);
  write('setCell', r.sheet, r.row1, r.col1, input);
  return readCell(r.sheet, r.row1, r.col1);
}

function setFormula(ref, text) {
  if (typeof text !== 'string' || !text.trim()) throw new Error('A formula is text, for example "=SUM(A1:A3)".');
  const formula = text.trim();
  return setCell(ref, formula.startsWith('=') ? formula : `=${formula}`);
}

function setRange(ref, rows) {
  const r = resolve(ref);
  if (!Array.isArray(rows) || !rows.every(Array.isArray)) {
    throw new Error('setRange takes rows of columns, for example [["Category", "Spent"], ["Food", 12.5]].');
  }
  const edits = [];
  let width = 0;
  rows.forEach((line, i) => {
    width = Math.max(width, line.length);
    line.forEach((value, j) => edits.push({ row: r.row1 + i, col: r.col1 + j, input: inputOf(value) }));
  });
  if (!edits.length) throw new Error('setRange got no values.');
  const box = { row1: r.row1, col1: r.col1, row2: r.row1 + rows.length - 1, col2: r.col1 + width - 1 };
  if (box.row2 > MAX_ROWS || box.col2 > MAX_COLS) throw new Error(`The values do not fit in the sheet from ${addrOf(r.row1, r.col1)}.`);
  refuseSpill(r.sheet, box);
  write('setCells', r.sheet, edits);
  return rangeText(box);
}

function clearRange(ref) {
  const r = resolve(ref);
  const res = write('clearRange', r.sheet, { row1: r.row1, col1: r.col1, row2: r.row2, col2: r.col2 });
  return { cleared: res.changed, skipped: res.skipped };
}

function select(ref) {
  const r = resolve(ref);
  if (S.edit && !commitEdit(null, false)) throw new Error('The open cell edit cannot be committed. Press Escape in the editor, then try again.');
  if (r.sheet !== S.sheet) showSheet(r.sheet);
  if (r.row2 > S.rowLimit || r.col2 > S.colLimit) throw new Error(`The grid can show rows 1 to ${S.rowLimit} and ${S.colLimit} columns.`);
  const anchor = { row: r.row1, col: r.col1 };
  // Show the active cell; a large range does not move the view to its far corner.
  setSelection(anchor, anchor);
  if (r.row2 !== r.row1 || r.col2 !== r.col1) setSelection(anchor, { row: r.row2, col: r.col2 }, { scroll: false });
  el.grid.focus({ preventScroll: true });
  return selection();
}

export function init() {
  window.workbook = Object.freeze({
    help: () => HELP,
    sheets,
    usedRange,
    getCell,
    getRange,
    getValues,
    getFormulas,
    spillRange,
    selection,
    setCell,
    setFormula,
    setRange,
    clearRange,
    select,
  });
  // A program that reads the DOM finds the interface from the grid.
  el.grid.dataset.scripting = 'window.workbook.help()';
  console.info('Werkbook: scripts can read and write cells with window.workbook. Call window.workbook.help() for the functions.');
}
