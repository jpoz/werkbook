// The outline of a spilled range.
//
// When the active cell is in the range of a dynamic array formula that
// spills into more cells (the cell of the formula or one of the cells after
// it), #spill-range shows a border around the full range, so its last cell
// is in view with no count of rows. The range is also in the attribute
// data-spill of #grid ("Q11:Q68") and in the tooltip of the name box. The
// name box takes "Q11#" to select the range (grid.js), and Ctrl+arrow in the
// range goes to its last cell (nav.js).
//
// The range comes from the engine (spillRange). While the engine does not
// have that function, the module does nothing.

import { S, el, addrOf, rawCall, hasFunction, on } from './core.js';
import { rectOf } from './grid.js';

let range = null; // the spilled range that has the active cell, or null

// activeSpill returns the spilled range that has the active cell:
// { row1, col1, row2, col2 }, or null.
export function activeSpill() {
  return range;
}

function lookup() {
  range = null;
  if (S.state !== 'editor' || !S.sheet || !hasFunction('spillRange')) return;
  const res = rawCall('spillRange', [S.sheet, S.anchor.row, S.anchor.col]);
  if (res.ok && res.range) range = res.range;
}

function draw() {
  const node = el.spillRange;
  if (!node) return;
  if (!range || S.state !== 'editor' || !S.rows) {
    node.hidden = true;
    delete el.grid.dataset.spill;
    el.nameBox.title = '';
    return;
  }
  const ref = `${addrOf(range.row1, range.col1)}:${addrOf(range.row2, range.col2)}`;
  const rows = range.row2 - range.row1 + 1;
  const cols = range.col2 - range.col1 + 1;
  el.grid.dataset.spill = ref;
  el.nameBox.title = `In the spilled range ${ref} (${rows} ${rows === 1 ? 'row' : 'rows'}, ${cols} ${cols === 1 ? 'column' : 'columns'}). `
    + `Type ${addrOf(range.row1, range.col1)}# here to select it.`;
  // The part of the range that is in the grid extent.
  const r = rectOf(range.row1, range.col1, Math.min(range.row2, S.rowCount), Math.min(range.col2, S.colCount));
  node.hidden = r.width <= 0 || r.height <= 0;
  node.dataset.range = ref;
  node.style.cssText = `left:${r.left - 1}px;top:${r.top - 1}px;width:${r.width + 1}px;height:${r.height + 1}px;`;
}

function refresh() {
  lookup();
  draw();
}

export function init() {
  // grid.js emits 'selection' after each selection change and after each
  // write, so the outline follows a range that grows.
  on('selection', refresh);
  on('sheet', refresh);
  on('workbook', refresh);
  // The grid extent can grow, and frozen panes move the overlays.
  on('render', draw);
}
