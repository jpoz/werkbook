// Import: the data of a CSV file goes into the workbook on screen.
//
// The button #import-csv, a drop of a text file on the editor (workbook.js
// sends it here), and the dialog #import-dialog. The dialog asks where the
// data goes: a new sheet, or the sheet on screen from the first cell of the
// selection. The engine reads the text and writes the cells (importCSVSheet,
// importCSV in cmd/web/README.md). One import is one undo step.

import { S, el, clamp, addrOf, showStatus, mutate, on, registerCommands } from './core.js';
import { selRange, setSelection } from './grid.js';
import { showSheet } from './sheets.js';
import { engineHas } from './ui.js';

// The module holds the text of the file two times for a short time, and the
// cells after that. A larger file is not read.
const MAX_FILE_BYTES = 64 * 1024 * 1024;
// A file above this size takes a moment; a message shows before the import.
const SLOW_FILE_BYTES = 1024 * 1024;
const TEXT_FILE = /\.(csv|tsv|tab|txt)$/i;
const TAB_FILE = /\.(tsv|tab)$/i;
const DELIMITERS = { comma: ',', semicolon: ';', tab: '\t', pipe: '|' };

const D = {}; // the controls of the dialog
let answer = null; // resolves the promise of ask()

// isTextFile reports whether a file is a file for an import (by its name).
export const isTextFile = (file) => TEXT_FILE.test(file.name);

export const importIsOpen = () => Boolean(D.dialog && D.dialog.open);

const usable = () => S.state === 'editor' && Boolean(S.sheet) && engineHas('importCSV') && engineHas('importCSVSheet');

const plural = (n, one, many) => `${n} ${n === 1 ? one : many}`;

// decode gives the text of a file. A CSV file has no field for its encoding.
// A byte order mark is the proof of UTF-16. Else the text is UTF-8, and when
// the bytes are not valid UTF-8 it is Windows-1252, which is what
// spreadsheet programs write for "CSV" on Windows.
function decode(buffer) {
  const bytes = new Uint8Array(buffer);
  if (bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe) return new TextDecoder('utf-16le').decode(bytes);
  if (bytes.length >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) return new TextDecoder('utf-16be').decode(bytes);
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(bytes);
  } catch (err) {
    return new TextDecoder('windows-1252').decode(bytes);
  }
}

// ask shows the dialog for a file. The result is { dest: 'sheet' | 'cell',
// delimiter: string }, or null when the user cancelled.
function ask(fileName, cell) {
  // Each import starts from the safe choices: a new sheet, and a separator
  // that fits this file.
  D.form.reset();
  D.file.textContent = fileName;
  D.cellLabel.textContent = `The sheet "${S.sheet}", from cell ${addrOf(cell.row, cell.col)}`;
  D.dialog.returnValue = '';
  D.dialog.showModal();
  return new Promise((resolve) => {
    answer = resolve;
  });
}

function onClose() {
  const resolve = answer;
  answer = null;
  if (!resolve) return;
  if (D.dialog.returnValue !== 'import') {
    resolve(null);
    return;
  }
  const dest = D.form.elements['import-dest'].value === 'cell' ? 'cell' : 'sheet';
  resolve({ dest, delimiter: DELIMITERS[D.delimiter.value] || '' });
}

// nextPaint lets the browser show a status message before a long call.
const nextPaint = () => new Promise((resolve) => requestAnimationFrame(() => setTimeout(resolve, 0)));

// importFile asks where the data of a text file goes, and imports it.
export async function importFile(file) {
  if (!file || importIsOpen() || S.confirmResolve) return;
  if (S.state !== 'editor' || !S.sheet) {
    const first = S.hasWorkbook ? 'Go back to the workbook' : 'Open or make a workbook first';
    showStatus(`"${file.name}" is not a workbook. ${first}, then import the file into it.`, 'error');
    return;
  }
  if (!usable()) return;
  if (S.edit) {
    showStatus('Complete the edit of the cell, then import the file.', 'info');
    return;
  }
  if (file.size > MAX_FILE_BYTES) {
    showStatus(`"${file.name}" is larger than ${MAX_FILE_BYTES / (1024 * 1024)} MB and cannot be imported.`, 'error');
    return;
  }

  // The data goes to the first cell of the selection.
  const R = selRange();
  const sheet = S.sheet;
  const cell = { row: R.r1, col: R.c1 };
  const choice = await ask(file.name, cell);
  el.grid.focus({ preventScroll: true });
  if (!choice) return;

  let text;
  try {
    if (file.size > SLOW_FILE_BYTES) {
      showStatus(`Importing "${file.name}"…`, 'info');
      await nextPaint();
    }
    text = decode(await file.arrayBuffer());
  } catch (err) {
    showStatus(`Could not read "${file.name}": ${err && err.message ? err.message : err}`, 'error');
    return;
  }
  // The read is not synchronous: the editor can be in a different state now.
  if (!usable() || S.edit || S.sheet !== sheet) return;

  // The engine rejects unknown fields, so only fields of the contract are sent.
  const opts = {};
  if (choice.delimiter) opts.delimiter = choice.delimiter;
  else if (TAB_FILE.test(file.name)) opts.delimiter = '\t';

  let res;
  if (choice.dest === 'sheet') {
    // The engine makes a valid sheet name from the file name.
    res = mutate('importCSVSheet', file.name.replace(/\.[^.]*$/, ''), text, opts);
    if (!res.ok) return;
    S.sheets = res.sheets;
    showSheet(res.sheet);
  } else {
    res = mutate('importCSV', sheet, cell.row, cell.col, text, opts);
    if (!res.ok) return;
    const anchor = { row: clamp(res.range.row1, 1, S.rowLimit), col: clamp(res.range.col1, 1, S.colLimit) };
    const focus = { row: clamp(res.range.row2, 1, S.rowLimit), col: clamp(res.range.col2, 1, S.colLimit) };
    setSelection(anchor, anchor);
    setSelection(anchor, focus, { scroll: false });
  }
  el.grid.focus({ preventScroll: true });

  const rows = res.range.row2 - res.range.row1 + 1;
  const cols = res.range.col2 - res.range.col1 + 1;
  const notes = [`Imported ${plural(rows, 'row', 'rows')} and ${plural(cols, 'column', 'columns')} from "${file.name}".`];
  if (res.clipped) notes.push('The data did not fit in the sheet and was cut.');
  if (res.skipped) {
    notes.push(`${plural(res.skipped, 'spilled cell is', 'spilled cells are')} read-only and did not change.`);
  }
  if (res.history && res.history.cleared) {
    notes.push('The import was too large for the undo history. The undo history is now empty.');
  }
  showStatus(notes.join(' '), 'info');
}

function refresh() {
  D.open.disabled = !usable();
}

export function init() {
  D.open = document.getElementById('import-csv');
  D.input = document.getElementById('csv-input');
  D.dialog = document.getElementById('import-dialog');
  D.form = document.getElementById('import-form');
  D.file = document.getElementById('import-file');
  D.cellLabel = document.getElementById('import-cell-label');
  D.delimiter = document.getElementById('import-delimiter');
  D.cancel = document.getElementById('import-cancel');
  if (!D.open || !D.dialog || typeof D.dialog.showModal !== 'function') {
    if (D.open) D.open.hidden = true;
    return;
  }

  D.open.addEventListener('click', () => D.input.click());
  registerCommands([{
    id: 'import-csv',
    title: 'Import CSV…',
    group: 'File',
    keywords: 'tsv text data file load add',
    enabled: () => usable() && !S.edit,
    run: () => D.input.click(),
  }]);
  D.input.addEventListener('change', () => {
    const file = D.input.files && D.input.files[0];
    D.input.value = '';
    importFile(file);
  });
  D.cancel.addEventListener('click', () => D.dialog.close(''));
  D.dialog.addEventListener('close', onClose);
  // The keys of the dialog are not keys of the grid.
  D.dialog.addEventListener('keydown', (e) => e.stopPropagation());

  refresh();
  on('workbook', refresh);
  on('sheet', refresh);
}
