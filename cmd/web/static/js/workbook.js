// Workbook: screens, load of the WASM module, open, new, download, the dirty
// mark, file drop, and the restore of the workbook that persist.js stored.

import {
  READY_TIMEOUT_MS, XLSX_MIME, el, screens, S, showStatus, clearStatus, rawCall, api, emit, confirmDialog,
  registerCommands,
} from './core.js';
import { render, updateSelectionUI, updateBars } from './grid.js';
import { showSheet, saveView } from './sheets.js';
import { endEdit } from './edit.js';
import * as persist from './persist.js';
import { isTextFile, importFile } from './import.js';

export function setState(state) {
  S.state = state;
  document.body.dataset.state = state;
  for (const key of Object.keys(screens)) screens[key].hidden = key !== state;
  if (state === 'start') el.backToEditor.hidden = !S.hasWorkbook;
}

function failLoad(detail) {
  if (S.state !== 'loading') return;
  el.loadErrorDetail.textContent = detail;
  setState('error');
}

export function boot() {
  if (typeof globalThis.Go !== 'function') {
    failLoad('wasm_exec.js is not available.');
    return;
  }
  if (!globalThis.WebAssembly || typeof WebAssembly.instantiateStreaming !== 'function') {
    failLoad('This browser does not support WebAssembly streaming.');
    return;
  }
  // The read of the stored workbook does not need the module, so it starts
  // before the module loads.
  const stored = persist.read();
  const go = new globalThis.Go();
  const timer = setTimeout(() => failLoad('The module did not become ready in time.'), READY_TIMEOUT_MS);
  globalThis.onWerkbookReady = () => {
    clearTimeout(timer);
    if (!globalThis.werkbook) {
      failLoad('The module did not set globalThis.werkbook.');
      return;
    }
    const v = rawCall('version', []);
    el.engineVersion.textContent = v.ok && v.version ? `werkbook ${v.version}` : '';
    renderExamples();
    stored.then((record) => {
      if (S.state !== 'loading') return;
      if (record) restore(record);
      if (S.state === 'loading') setState('start');
    });
  };
  // The path is relative to the page, not to this module.
  WebAssembly.instantiateStreaming(fetch('werkbook.wasm'), go.importObject)
    .then((r) => go.run(r.instance))
    .then(() => {
      // go.run resolves only when the Go program stops.
      clearTimeout(timer);
      if (S.state === 'loading') failLoad('The module stopped before it was ready.');
      else showStatus('The spreadsheet engine stopped. Load the page again.', 'error');
    })
    .catch((err) => {
      clearTimeout(timer);
      const msg = err && err.message ? err.message : String(err);
      if (S.state === 'loading') failLoad(`werkbook.wasm did not load: ${msg}`);
      else showStatus(`The spreadsheet engine stopped: ${msg}`, 'error');
    });
}

// ------------------------------------------------------- workbook lifecycle

// restore opens the workbook that persist.js stored, with the view that this
// tab had. The undo history is empty, as after each open.
function restore(record) {
  const res = rawCall('open', [record.data]);
  if (!res.ok) {
    // The record stays in the store until a different workbook replaces it:
    // a different build of the module can be able to read it.
    showStatus(`The stored workbook "${record.fileName}" did not open: ${res.error}`, 'error');
    return;
  }
  S.history = res.history || null;
  const view = persist.readView();
  loadWorkbook(res.sheets, record.fileName, view);
  if (!S.hasWorkbook) return;
  setDirty(Boolean(record.dirty));
  persist.settled();
  if (view && view.screen === 'start') {
    saveView();
    setState('start');
  }
}

async function confirmDiscard() {
  if (!S.hasWorkbook || !S.dirty) return true;
  return confirmDialog(`"${S.fileName}" has unsaved changes. Discard the changes?`, 'Discard changes');
}

async function openFile(file) {
  if (!file) return;
  if (S.state !== 'start' && S.state !== 'editor') return;
  if (!/\.xlsx$/i.test(file.name)) {
    showStatus(`"${file.name}" is not an .xlsx file.`, 'error');
    return;
  }
  if (!(await confirmDiscard())) return;
  let bytes;
  try {
    bytes = new Uint8Array(await file.arrayBuffer());
  } catch (err) {
    showStatus(`Could not read "${file.name}": ${err && err.message ? err.message : err}`, 'error');
    return;
  }
  const res = api('open', bytes);
  if (!res.ok) {
    afterFailedReplace();
    return;
  }
  S.history = res.history || null;
  loadWorkbook(res.sheets, file.name);
}

async function newWorkbook() {
  if (!(await confirmDiscard())) return;
  const res = api('newWorkbook');
  if (!res.ok) {
    afterFailedReplace();
    return;
  }
  S.history = res.history || null;
  loadWorkbook(res.sheets, 'workbook.xlsx');
}

// renderExamples builds the list of example workbooks of the start screen.
// An engine that has no examples gives no list.
function renderExamples() {
  const res = rawCall('examples', []);
  const list = res.ok && Array.isArray(res.examples) ? res.examples.filter((ex) => ex && ex.id && ex.title) : [];
  const nodes = list.map((ex) => {
    const button = document.createElement('button');
    button.type = 'button';
    button.className = 'example';
    button.dataset.example = ex.id;
    const title = document.createElement('span');
    title.className = 'example-title';
    title.textContent = ex.title;
    const text = document.createElement('span');
    text.className = 'example-text';
    text.textContent = ex.description || '';
    button.append(title, text);
    button.addEventListener('click', () => openExample(ex));
    return button;
  });
  el.exampleList.replaceChildren(...nodes);
  el.examples.hidden = !nodes.length;
}

async function openExample(ex) {
  if (S.state !== 'start' && S.state !== 'editor') return;
  if (!(await confirmDiscard())) return;
  const res = api('openExample', ex.id);
  if (!res.ok) {
    afterFailedReplace();
    return;
  }
  S.history = res.history || null;
  loadWorkbook(res.sheets, ex.fileName || `${ex.id}.xlsx`);
}

// The README does not say if the module keeps the old workbook when open
// fails, so ask the module.
function afterFailedReplace() {
  if (!S.hasWorkbook) return;
  const res = rawCall('sheets', []);
  if (res.ok && Array.isArray(res.sheets) && res.sheets.length) return;
  S.hasWorkbook = false;
  S.sheet = null;
  setState('start');
}

// loadWorkbook shows a workbook that the module opened. The caller stores
// the history state of the open or new result in S.history before the call.
// view is the result of persist.readView() for a restored workbook: its
// sheet is on screen, and each sheet gets its selection and scroll position.
export function loadWorkbook(sheets, fileName, view) {
  if (!Array.isArray(sheets) || !sheets.length) {
    showStatus('The workbook has no sheets.', 'error');
    afterFailedReplace();
    return;
  }
  clearStatus();
  endEdit();
  S.hasWorkbook = true;
  S.fileName = fileName;
  S.sheets = sheets;
  S.views.clear();
  S.sheet = null;
  setDirty(false);
  setState('editor');
  let first = sheets.find((s) => s.visible !== false) || sheets[0];
  if (view) {
    for (const [name, v] of view.views) if (sheets.some((s) => s.name === name)) S.views.set(name, v);
    first = sheets.find((s) => s.name === view.sheet) || first;
  }
  showSheet(first.name);
  el.grid.focus({ preventScroll: true });
  emit('workbook');
  emit('history', S.history);
}

export function setDirty(dirty) {
  S.dirty = dirty;
  el.dirty.hidden = !dirty;
  el.fileName.textContent = S.fileName;
  el.fileName.title = S.fileName;
  document.title = `${dirty ? '● ' : ''}${S.fileName} – Werkbook`;
}

function download() {
  const res = api('save');
  if (!res.ok) return;
  const url = URL.createObjectURL(new Blob([res.data], { type: XLSX_MIME }));
  const a = document.createElement('a');
  a.href = url;
  a.download = S.fileName;
  a.dataset.downloadLink = '';
  document.body.append(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 30000);
  setDirty(false);
  persist.changed();
  showStatus(`Downloaded ${S.fileName}.`, 'info');
}

// ------------------------------------------------- start screen and toolbar

// A modal dialog (the import, "Format cells") is open: a file drop does
// nothing until it closes.
const modalOpen = () => Boolean(document.querySelector('dialog[open]'));

const hasFiles = (e) => Boolean(e.dataTransfer && Array.from(e.dataTransfer.types || []).includes('Files'));

function setDropActive(active) {
  const usable = active && (S.state === 'start' || S.state === 'editor') && !modalOpen();
  el.dropZone.classList.toggle('drag-over', usable && S.state === 'start');
  el.dropOverlay.hidden = !(usable && S.state === 'editor');
}

export function init() {
  el.openFile.addEventListener('click', () => el.fileInput.click());
  el.fileInput.addEventListener('change', () => {
    const file = el.fileInput.files && el.fileInput.files[0];
    el.fileInput.value = '';
    openFile(file);
  });
  el.newWorkbook.addEventListener('click', newWorkbook);
  el.backToEditor.addEventListener('click', () => {
    if (!S.hasWorkbook) return;
    setState('editor');
    render(true);
    updateSelectionUI();
    updateBars();
    el.grid.focus({ preventScroll: true });
  });
  // The workbook stays open until the user selects a different one.
  const openAnother = () => {
    saveView();
    setState('start');
    el.openFile.focus();
  };
  el.openAnother.addEventListener('click', openAnother);
  el.download.addEventListener('click', download);
  const inEditor = () => S.state === 'editor';
  registerCommands([
    {
      id: 'download', title: 'Download workbook', group: 'File', keywords: 'save export xlsx file', enabled: inEditor, run: download,
    },
    {
      id: 'new-workbook', title: 'New workbook', group: 'File', keywords: 'create blank empty file', enabled: inEditor, run: newWorkbook,
    },
    {
      id: 'open-another', title: 'Open another file…', group: 'File', keywords: 'xlsx load workbook examples start', enabled: inEditor, run: openAnother,
    },
  ]);
  el.retryLoad.addEventListener('click', () => location.reload());

  document.addEventListener('dragenter', (e) => {
    if (!hasFiles(e)) return;
    e.preventDefault();
    S.dragDepth++;
    setDropActive(true);
  });
  document.addEventListener('dragover', (e) => {
    if (!hasFiles(e)) return;
    e.preventDefault();
    e.dataTransfer.dropEffect = S.state === 'start' || S.state === 'editor' ? 'copy' : 'none';
  });
  document.addEventListener('dragleave', (e) => {
    if (!hasFiles(e)) return;
    S.dragDepth = Math.max(0, S.dragDepth - 1);
    if (!S.dragDepth) setDropActive(false);
  });
  document.addEventListener('drop', (e) => {
    if (!hasFiles(e)) return;
    e.preventDefault();
    S.dragDepth = 0;
    setDropActive(false);
    if (modalOpen()) return;
    const file = e.dataTransfer.files && e.dataTransfer.files[0];
    // A text file is data for the workbook on screen, not a workbook.
    if (file && isTextFile(file)) importFile(file);
    else openFile(file);
  });
}
