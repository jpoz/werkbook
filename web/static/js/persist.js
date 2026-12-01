// Persist: the workbook and the view of a tab stay in the browser, so a load
// of the page shows them again (a reload by the user, the reload of
// make web-run, a new visit).
//
// There are two stores:
//
//   - IndexedDB has the workbook: the XLSX bytes of save(), the file name and
//     the dirty mark. There is one record for each tab that changed a
//     workbook.
//   - sessionStorage has the id of the record of this tab, and the view: the
//     screen, the sheet on screen, and the selection and the scroll position
//     of each sheet.
//
// A write to IndexedDB is not synchronous, and a page that goes away cannot
// wait for it. So a page that goes away with a change that IndexedDB did not
// confirm also puts the workbook in sessionStorage, which is synchronous. The
// next load of the tab moves that copy to IndexedDB. A workbook that is too
// large for sessionStorage has no such copy: its last change can be lost when
// the page goes away a moment after the change.
//
// A tab that has no record (a new tab) shows the newest record. It gets a
// record of its own at its first change, so two tabs with different workbooks
// do not write to the same record. A duplicate of a tab has the id of its
// source, so the two share one record.
//
// The undo history and the internal clipboard are in the memory of the
// module. They are not stored.
//
// A storage that is not available or is full is not an error for the user:
// the editor then works as an editor with no storage does.

import { MAX_ROWS, MAX_COLS, S, clamp, rawCall, on } from './core.js';
import { saveView } from './sheets.js';

const DB_NAME = 'werkbook';
const STORE = 'sessions';
const BY_TIME = 'savedAt';
const ID_KEY = 'werkbook.session';
const VIEW_KEY = 'werkbook.view';
const PENDING_KEY = 'werkbook.pending';
// sessionStorage has room for some megabytes of text for one origin, and
// base64 text is one third longer than the bytes.
const MAX_PENDING_BYTES = 3 * 1024 * 1024;
const KEEP = 5; // the number of records of other tabs that stay; older records are removed
const MIN_DELAY_MS = 150;
const MAX_DELAY_MS = 10000;
const READ_TIMEOUT_MS = 3000;

let id = '';
let db = null; // Promise of the IDBDatabase
let timer = 0;
let stale = false; // the workbook has a change that the store does not have
let delay = MIN_DELAY_MS;
let unstored = null; // the newest record that IndexedDB did not confirm
let pendingAt = 0; // savedAt of the copy in sessionStorage; 0 = no copy from this page
let warned = false;

function warn(err) {
  if (warned) return;
  warned = true;
  console.warn('The workbook is not stored in the browser:', err);
}

function sessionGet(key) {
  try {
    return sessionStorage.getItem(key);
  } catch (err) {
    return null;
  }
}

function sessionSet(key, value) {
  try {
    sessionStorage.setItem(key, value);
  } catch (err) {
    // No session storage: each load of the page is then a new tab.
  }
}

function sessionRemove(key) {
  try {
    sessionStorage.removeItem(key);
  } catch (err) {
    // No session storage.
  }
}

function tabId() {
  if (id) return id;
  id = sessionGet(ID_KEY) || '';
  if (!id) {
    // crypto.randomUUID needs a secure context, and make web-run also serves
    // plain HTTP to other computers. The id is not a secret.
    id = `${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 10)}`;
    sessionSet(ID_KEY, id);
  }
  return id;
}

function openDb() {
  if (!db) {
    db = new Promise((resolve, reject) => {
      const req = globalThis.indexedDB.open(DB_NAME, 1);
      req.onupgradeneeded = () => {
        req.result.createObjectStore(STORE, { keyPath: 'id' }).createIndex(BY_TIME, 'savedAt');
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
  }
  return db;
}

const done = (req) =>
  new Promise((resolve, reject) => {
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });

// readRecord gives the record of this tab, or the newest record for a tab
// that has none.
async function readRecord() {
  const store = (await openDb()).transaction(STORE, 'readonly').objectStore(STORE);
  const own = await done(store.get(tabId()));
  if (own) return own;
  const cursor = await done(store.index(BY_TIME).openCursor(null, 'prev'));
  return cursor ? cursor.value : null;
}

// prune removes the records of other tabs, except the newest ones. The key
// cursor does not read the bytes of the workbooks.
async function prune() {
  const store = (await openDb()).transaction(STORE, 'readwrite').objectStore(STORE);
  const req = store.index(BY_TIME).openKeyCursor(null, 'prev');
  let others = 0;
  req.onsuccess = () => {
    const cursor = req.result;
    if (!cursor) return;
    if (cursor.primaryKey !== tabId() && ++others > KEEP) store.delete(cursor.primaryKey);
    cursor.continue();
  };
}

const isRecord = (rec) =>
  Boolean(rec) && rec.data instanceof Uint8Array && rec.data.length > 0 && typeof rec.fileName === 'string' && rec.fileName !== '';

// read gives the stored workbook for this tab: { fileName, dirty, data }, or
// null when there is none. The promise does not reject, and a storage that
// does not answer gives null, so the start of the editor does not wait on it.
export function read() {
  const pending = readPending();
  const timeout = new Promise((resolve) => setTimeout(resolve, READ_TIMEOUT_MS, null));
  const record = readRecord()
    .then((rec) => {
      prune().catch(warn);
      return isRecord(rec) ? rec : null;
    })
    .catch((err) => {
      warn(err);
      return null;
    });
  return Promise.race([record, timeout]).then((rec) => {
    if (!pending) return rec;
    if (rec && rec.id === tabId() && rec.savedAt >= pending.savedAt) {
      sessionRemove(PENDING_KEY);
      return rec;
    }
    // The last write of the page that this tab had before did not get to
    // IndexedDB.
    pendingAt = pending.savedAt;
    store(pending);
    return pending;
  });
}

function put(record) {
  return openDb().then(
    (d) =>
      new Promise((resolve, reject) => {
        // A full disk shows as an abort of the transaction, not as an error
        // of the request.
        const tx = d.transaction(STORE, 'readwrite');
        tx.oncomplete = () => resolve();
        tx.onabort = () => reject(tx.error);
        tx.objectStore(STORE).put(record);
      }),
  );
}

// store puts a record in IndexedDB. The record is in unstored until
// IndexedDB confirms it. A copy in sessionStorage that is not newer than the
// record is then of no more use.
function store(record) {
  unstored = record;
  put(record)
    .then(() => {
      if (unstored === record) unstored = null;
      if (record.savedAt >= pendingAt) {
        pendingAt = 0;
        sessionRemove(PENDING_KEY);
      }
    })
    .catch(warn);
}

function write() {
  clearTimeout(timer);
  timer = 0;
  if (!stale || !S.hasWorkbook) return;
  stale = false;
  const start = performance.now();
  const res = rawCall('save', []);
  if (!res.ok) {
    warn(res.error);
    return;
  }
  // save() stops the page while it runs, and a large workbook takes a long
  // time. The next write then waits longer after the last change.
  delay = clamp(8 * (performance.now() - start), MIN_DELAY_MS, MAX_DELAY_MS);
  store({ id: tabId(), savedAt: Date.now(), fileName: S.fileName, dirty: S.dirty, data: res.data });
}

// ------------------------------------------- the copy in sessionStorage

function toBase64(bytes) {
  let text = '';
  for (let i = 0; i < bytes.length; i += 0x8000) text += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
  return btoa(text);
}

function fromBase64(text) {
  const bin = atob(text);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  return bytes;
}

function writePending(record) {
  if (record.data.length > MAX_PENDING_BYTES) return;
  pendingAt = record.savedAt;
  sessionSet(
    PENDING_KEY,
    JSON.stringify({ savedAt: record.savedAt, fileName: record.fileName, dirty: record.dirty, data: toBase64(record.data) }),
  );
}

function readPending() {
  try {
    const p = JSON.parse(sessionGet(PENDING_KEY) || 'null');
    if (!p || typeof p.data !== 'string') return null;
    const record = {
      id: tabId(),
      savedAt: Number(p.savedAt) || 0,
      fileName: p.fileName,
      dirty: Boolean(p.dirty),
      data: fromBase64(p.data),
    };
    return isRecord(record) ? record : null;
  } catch (err) {
    return null;
  }
}

// changed tells this module that the workbook, its name or its dirty mark is
// different. The write to the store comes a short time after the last call.
// A 'workbook' or 'write' event makes the call; code that changes the dirty
// mark with no such event must make it too.
export function changed() {
  stale = true;
  clearTimeout(timer);
  timer = setTimeout(write, delay);
}

// settled tells this module that the store has the workbook already: the
// workbook on screen is the one that read() gave.
export function settled() {
  stale = false;
  clearTimeout(timer);
  timer = 0;
}

// ---------------------------------------------------------------------- view

function writeView() {
  if (!S.hasWorkbook) return;
  // The grid has no scroll position while the start screen hides it. The
  // view of the sheet was stored when the start screen opened.
  if (S.state === 'editor') saveView();
  sessionSet(
    VIEW_KEY,
    JSON.stringify({ screen: S.state === 'start' ? 'start' : 'editor', sheet: S.sheet, views: [...S.views] }),
  );
}

const isCell = (c) =>
  Boolean(c) && Number.isInteger(c.row) && Number.isInteger(c.col) && c.row >= 1 && c.row <= MAX_ROWS && c.col >= 1 && c.col <= MAX_COLS;

const isView = (entry) => {
  if (!Array.isArray(entry) || typeof entry[0] !== 'string' || !entry[1]) return false;
  const v = entry[1];
  return isCell(v.anchor) && isCell(v.focus) && [v.top, v.left, v.rowCount, v.colCount].every((n) => Number.isFinite(n) && n >= 0);
};

// readView gives the stored view of this tab: { screen: 'editor' | 'start',
// sheet: string | null, views: [name, view][] } with the views of
// sheets.js, or null when there is none. The caller must ignore the sheets
// that the workbook does not have.
export function readView() {
  try {
    const v = JSON.parse(sessionGet(VIEW_KEY) || 'null');
    if (!v || !Array.isArray(v.views)) return null;
    return {
      screen: v.screen === 'start' ? 'start' : 'editor',
      sheet: typeof v.sheet === 'string' ? v.sheet : null,
      views: v.views.filter(isView),
    };
  } catch (err) {
    return null;
  }
}

// flush stores the view, and the workbook when a write is pending.
function flush() {
  writeView();
  write();
}

export function init() {
  on('workbook', changed);
  on('write', changed);
  document.addEventListener('visibilitychange', () => {
    if (document.visibilityState === 'hidden') flush();
  });
  window.addEventListener('pagehide', () => {
    flush();
    if (unstored) writePending(unstored);
  });
}
