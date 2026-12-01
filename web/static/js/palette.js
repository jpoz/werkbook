// Command panel: one place for the commands of the editor.
//
// Ctrl+K (Cmd+K on a Mac) or the button #palette-open opens the panel
// #palette. The user types a part of a command name, moves with the arrow
// keys and runs the command with Enter. The commands come from the command
// registry of core.js: each module registers its commands in init().

import { S, el, listCommands } from './core.js';

const IS_MAC = /Mac|iPhone|iPad/.test(navigator.platform || '');
// The groups show in this sequence. A group that is not in the list shows
// after them.
const GROUPS = ['File', 'Edit', 'Format', 'Data', 'Rows and columns', 'Sheets', 'Go to'];
const KEY_NAMES = IS_MAC
  ? { mod: '⌘', ctrl: '⌃', shift: '⇧', alt: '⌥', delete: '⌫' }
  : { mod: 'Ctrl', ctrl: 'Ctrl', shift: 'Shift', alt: 'Alt', delete: 'Delete' };

const D = {}; // the nodes of the panel
let all = []; // the commands, read when the panel opens
let shown = []; // the commands of the list, in the sequence of the list
let active = -1; // index in shown of the active command; -1 = none

export const paletteIsOpen = () => Boolean(D.dialog && D.dialog.open);

// keyText gives the text of a key of a command: 'mod+shift+Z' is "Ctrl+Shift+Z",
// and "⇧⌘Z" on a Mac.
function keyText(keys) {
  const parts = String(keys).split('+').map((part) => KEY_NAMES[part.toLowerCase()] || part);
  if (!IS_MAC) return parts.join('+');
  // On a Mac the modifiers have a fixed sequence and no plus sign.
  const order = ['⌃', '⌥', '⇧', '⌘'];
  const mods = parts.filter((p) => order.includes(p)).sort((a, b) => order.indexOf(a) - order.indexOf(b));
  return mods.join('') + parts.filter((p) => !order.includes(p)).join('');
}

const isEnabled = (cmd) => {
  try {
    return typeof cmd.enabled !== 'function' || Boolean(cmd.enabled());
  } catch (err) {
    return false;
  }
};

const groupIndex = (cmd) => {
  const i = GROUPS.indexOf(cmd.group);
  return i < 0 ? GROUPS.length : i;
};

// score tells how well a command fits the words of the query: 0 = it does
// not fit. Each word must be in the title, the group or the keywords. A word
// at the start of the title counts most, then a word at the start of a word
// of the title, then a word in the title, then a word in the other text.
// A command with a match text uses it in the place of its title.
function score(cmd, words) {
  const title = (cmd.match || cmd.title).toLowerCase();
  const other = `${cmd.group || ''} ${cmd.keywords || ''}`.toLowerCase();
  let total = 0;
  for (const word of words) {
    const at = title.indexOf(word);
    if (at === 0) total += 8;
    else if (at > 0 && !/[a-z0-9]/.test(title[at - 1])) total += 4;
    else if (at > 0) total += 2;
    else if (other.includes(word)) total += 1;
    else return 0;
  }
  return total;
}

// find returns the commands for the text of the input, in the sequence of
// the list. With no text: all commands, by group. With text: the commands
// that fit, the best first; a command that is not available now is last.
function find(text) {
  const words = text.toLowerCase().split(/\s+/).filter(Boolean);
  const list = all.map((cmd, order) => ({ cmd, order, enabled: isEnabled(cmd), score: words.length ? score(cmd, words) : 1 }));
  if (!words.length) return list.sort((a, b) => groupIndex(a.cmd) - groupIndex(b.cmd) || a.order - b.order);
  return list
    .filter((item) => item.score > 0)
    .sort((a, b) => Number(b.enabled) - Number(a.enabled) || b.score - a.score || groupIndex(a.cmd) - groupIndex(b.cmd) || a.order - b.order);
}

function setActive(index, scroll) {
  active = index;
  const nodes = D.list.querySelectorAll('[role="option"]');
  nodes.forEach((node, i) => node.setAttribute('aria-selected', i === active ? 'true' : 'false'));
  const node = nodes[active];
  if (node) {
    D.input.setAttribute('aria-activedescendant', node.id);
    if (scroll) node.scrollIntoView({ block: 'nearest' });
  } else {
    D.input.removeAttribute('aria-activedescendant');
  }
}

// move makes the next (or the previous) available command the active one.
// The list is a ring.
function move(step) {
  if (!shown.some((item) => item.enabled)) return;
  let i = active;
  do {
    i = (i + step + shown.length) % shown.length;
  } while (!shown[i].enabled);
  setActive(i, true);
}

function render() {
  const grouped = D.input.value.trim() === '';
  shown = find(D.input.value);
  const frag = document.createDocumentFragment();
  let group = null;
  shown.forEach((item, i) => {
    const { cmd } = item;
    if (grouped && cmd.group !== group) {
      group = cmd.group;
      const head = document.createElement('div');
      head.className = 'palette-group';
      head.setAttribute('role', 'presentation');
      head.textContent = group;
      frag.append(head);
    }
    const row = document.createElement('div');
    row.className = 'palette-item';
    row.id = `palette-item-${i}`;
    row.setAttribute('role', 'option');
    row.setAttribute('aria-selected', 'false');
    if (!item.enabled) row.setAttribute('aria-disabled', 'true');
    row.dataset.index = String(i);
    const title = document.createElement('span');
    title.className = 'palette-title';
    title.textContent = cmd.title;
    row.append(title);
    if (!grouped && cmd.group) {
      const tag = document.createElement('span');
      tag.className = 'palette-tag';
      tag.textContent = cmd.group;
      row.append(tag);
    }
    if (cmd.keys) {
      const keys = document.createElement('kbd');
      keys.className = 'palette-keys';
      keys.textContent = keyText(cmd.keys);
      row.append(keys);
    }
    frag.append(row);
  });
  D.list.replaceChildren(frag);
  D.list.scrollTop = 0;
  D.empty.hidden = shown.length > 0;
  setActive(shown.findIndex((item) => item.enabled), false);
}

// run closes the panel, gives the focus to the grid and runs the command.
function run(index) {
  const item = shown[index];
  if (!item || !item.enabled) return;
  D.dialog.close();
  el.grid.focus({ preventScroll: true });
  // The state can be different from the state at the time of the list.
  if (!isEnabled(item.cmd)) return;
  try {
    item.cmd.run();
  } catch (err) {
    console.error(`the command "${item.cmd.id}" failed`, err);
  }
}

// openPalette shows the panel. It returns false when the editor has no
// workbook on screen or a dialog is open.
export function openPalette() {
  if (!D.dialog || paletteIsOpen()) return false;
  if (S.state !== 'editor' || S.confirmResolve || document.querySelector('dialog[open]')) return false;
  D.input.value = '';
  // The input takes the focus, so an open cell edit commits before the
  // commands tell if they are available.
  D.dialog.showModal();
  D.input.focus();
  all = listCommands();
  render();
  return true;
}

function onKey(e) {
  if (e.isComposing) return;
  // The keys of the panel are not keys of the grid.
  e.stopPropagation();
  switch (e.key) {
    case 'ArrowDown':
      e.preventDefault();
      move(1);
      break;
    case 'ArrowUp':
      e.preventDefault();
      move(-1);
      break;
    case 'Enter':
      e.preventDefault();
      run(active);
      break;
    case 'Tab':
      // The input is the only control of the panel.
      e.preventDefault();
      break;
    default:
  }
}

// The key of the panel: Cmd+K on a Mac (Ctrl+K is a text key there),
// Ctrl+K on other computers.
function isPaletteKey(e) {
  const mod = IS_MAC ? e.metaKey && !e.ctrlKey : e.ctrlKey && !e.metaKey;
  return mod && !e.altKey && !e.shiftKey && (e.key === 'k' || e.key === 'K');
}

export function init() {
  D.dialog = document.getElementById('palette');
  D.input = document.getElementById('palette-input');
  D.list = document.getElementById('palette-list');
  D.empty = document.getElementById('palette-empty');
  D.open = document.getElementById('palette-open');
  if (!D.dialog || !D.input || !D.list || typeof D.dialog.showModal !== 'function') {
    if (D.open) D.open.hidden = true;
    return;
  }

  D.input.addEventListener('input', render);
  // The browser gives the focus back to the element that had it. That
  // element can be gone (the editor of a cell edit that the panel
  // committed); the grid then gets the focus, so the keys continue to work.
  D.dialog.addEventListener('close', () => {
    const now = document.activeElement;
    const lost = !now || now === document.body || D.dialog.contains(now) || now.closest('[hidden]');
    if (lost && S.state === 'editor') el.grid.focus({ preventScroll: true });
  });
  D.dialog.addEventListener('keydown', onKey);
  D.list.addEventListener('mousemove', (e) => {
    const row = e.target.closest('[role="option"]:not([aria-disabled])');
    if (row && Number(row.dataset.index) !== active) setActive(Number(row.dataset.index), false);
  });
  // A press in the list must not take the focus from the input.
  D.list.addEventListener('mousedown', (e) => e.preventDefault());
  D.list.addEventListener('click', (e) => {
    const row = e.target.closest('[role="option"]');
    if (row) run(Number(row.dataset.index));
  });
  // A press on the backdrop closes the panel.
  D.dialog.addEventListener('mousedown', (e) => {
    if (e.target === D.dialog) D.dialog.close();
  });

  // The key works with the focus in each part of the editor, so it is a
  // handler of the document, before the handlers of the parts.
  document.addEventListener('keydown', (e) => {
    if (!isPaletteKey(e)) return;
    if (paletteIsOpen()) {
      e.preventDefault();
      D.dialog.close();
    } else if (openPalette()) {
      e.preventDefault();
    }
  }, true);

  if (D.open) {
    const keys = D.open.querySelector('kbd');
    if (keys) keys.textContent = keyText('mod+K');
    D.open.title = `Find and run a command (${keyText('mod+K')})`;
    D.open.addEventListener('click', () => openPalette());
  }
}
