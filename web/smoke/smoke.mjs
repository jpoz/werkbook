// Smoke test of the built WASM module against the contract in ../README.md.
// Usage: node web/smoke/smoke.mjs <static dir>   (or: make web-smoke)
//
// It checks the wrapper layer that the Go unit tests cannot see: argument
// decoding, JSON shapes, Uint8Array results, and error results that do not
// throw. It prints one line for each check and exits with code 1 on the first
// failure.

import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import { pathToFileURL } from "node:url";

const dir = path.resolve(process.argv[2] || "web/static");
const TIMEOUT_MS = 60_000;

const timer = setTimeout(() => {
  console.log("FAIL timeout: the module was not ready or the checks did not end in 60 s");
  process.exit(1);
}, TIMEOUT_MS);

let count = 0;
function check(name, fn) {
  try {
    fn();
  } catch (err) {
    console.log(`FAIL ${name}`);
    console.log(String(err && err.message ? err.message : err));
    process.exit(1);
  }
  count++;
  console.log(`ok   ${name}`);
}

// ok asserts a success result and returns it.
function ok(res) {
  assert.equal(typeof res, "object");
  assert.equal(res.ok, true, `expected ok: true, got ${JSON.stringify(res)}`);
  return res;
}

// fails asserts a failure result with an error text that matches pattern.
function fails(res, pattern) {
  assert.equal(typeof res, "object");
  assert.equal(res.ok, false, `expected ok: false, got ${JSON.stringify(res)}`);
  assert.equal(typeof res.error, "string");
  if (pattern) assert.match(res.error, pattern);
  return res;
}

function cellAt(cells, row, col) {
  return cells.find((c) => c.row === row && c.col === col);
}

function R(row1, col1, row2, col2) {
  return { row1, col1, row2, col2 };
}

function assertHistory(h) {
  assert.equal(typeof h, "object", "the result has no history field");
  assert.equal(typeof h.canUndo, "boolean");
  assert.equal(typeof h.canRedo, "boolean");
  assert.equal(typeof h.undoLabel, "string");
  assert.equal(typeof h.redoLabel, "string");
  assert.equal(typeof h.depth, "number");
  assert.equal(h.canUndo, h.depth > 0);
}

// ---------------------------------------------------------------------------
// Step S0: the contract before stage 2.
// ---------------------------------------------------------------------------

function checksS0(wb) {
  check("S0 each function exists", () => {
    const names = [
      "version", "newWorkbook", "open", "sheets", "getRange", "sheetMeta", "charts", "examples", "openExample",
      "setCell", "setCells", "addSheet", "renameSheet", "deleteSheet", "save",
    ];
    for (const n of names) assert.equal(typeof wb[n], "function", `${n} is missing`);
  });

  check("S0 version", () => {
    assert.equal(typeof ok(wb.version()).version, "string");
  });

  check("examples open with charts, and an unknown id keeps the workbook", () => {
    const list = ok(wb.examples()).examples;
    assert.ok(list.length >= 6);
    for (const ex of list) {
      assert.ok(ex.id && ex.title && ex.description && ex.fileName.endsWith(".xlsx"), JSON.stringify(ex));
      const r = ok(wb.openExample(ex.id));
      assert.equal(r.history.canUndo, false);
      const charts = ok(wb.charts(r.sheets[0].name)).charts;
      assert.ok(charts.length >= 1, `${ex.id} has no chart`);
      assert.ok(charts[0].series[0].values.some((v) => typeof v === "number"));
    }
    assert.equal(wb.openExample("nope").ok, false);
    assert.equal(ok(wb.sheets()).sheets[0].name, "Grades");
  });

  check("S0 newWorkbook gives one empty sheet", () => {
    const r = ok(wb.newWorkbook());
    assert.deepEqual(r.sheets, [{ name: "Sheet1", maxRow: 0, maxCol: 0, visible: true }]);
    assert.deepEqual(ok(wb.getRange("Sheet1", 1, 1, 50, 20)).cells, []);
  });

  check("S0 setCell and setCells", () => {
    ok(wb.setCell("Sheet1", 1, 1, "2"));
    ok(wb.setCells("Sheet1", [
      { row: 2, col: 1, input: "3" },
      { row: 3, col: 1, input: "=SUM(A1:A2)" },
      { row: 1, col: 3, input: "=SEQUENCE(2)" },
    ]));
  });

  check("S0 getRange cell shapes", () => {
    const cells = ok(wb.getRange("Sheet1", 1, 1, 50, 20)).cells;
    assert.deepEqual(cellAt(cells, 3, 1), {
      row: 3, col: 1, display: "5", input: "=SUM(A1:A2)", type: "number", formula: true,
    });
    assert.deepEqual(cellAt(cells, 2, 3), {
      row: 2, col: 3, display: "2", input: "2", type: "number", formula: false, spill: true,
    });
  });

  check("S0 a write recalculates dependents", () => {
    ok(wb.setCell("Sheet1", 1, 1, "10"));
    assert.equal(ok(wb.getRange("Sheet1", 3, 1, 3, 1)).cells[0].display, "13");
  });

  check("S0 sheetMeta shape", () => {
    const r = ok(wb.sheetMeta("Sheet1"));
    assert.equal(typeof r.colWidths, "object");
    assert.equal(typeof r.rowHeights, "object");
    assert.ok(Array.isArray(r.merges));
  });

  check("charts of a sheet with no chart", () => {
    assert.deepEqual(ok(wb.charts("Sheet1")).charts, []);
    assert.equal(wb.charts("Nope").ok, false);
  });

  check("S0 addSheet, renameSheet, deleteSheet", () => {
    assert.equal(ok(wb.addSheet("Two")).sheets.length, 2);
    assert.equal(ok(wb.renameSheet("Two", "Second")).sheets[1].name, "Second");
    assert.equal(ok(wb.deleteSheet("Second")).sheets.length, 1);
    assert.deepEqual(ok(wb.sheets()).sheets.map((s) => s.name), ["Sheet1"]);
  });

  check("S0 usual errors give ok: false and do not throw", () => {
    fails(wb.getRange("Nope", 1, 1, 2, 2), /not found/);
    fails(wb.setCell("Sheet1", 0, 1, "x"), /out of range/);
    fails(wb.deleteSheet("Sheet1"));
    fails(wb.open(new Uint8Array([1, 2, 3])));
  });

  check("S0 a wrong argument type gives ok: false", () => {
    fails(wb.setCell("Sheet1", 1.5, 1, "x"), /integer/);
    fails(wb.setCell("Sheet1", 1, 1), /missing/);
    fails(wb.setCell("Sheet1", "1", 1, "x"));
    fails(wb.setCell(1, 1, 1, "x"));
    fails(wb.setCells("Sheet1", [{ row: 1 }]));
    fails(wb.setCells("Sheet1", "x"));
    fails(wb.getRange("Sheet1", 1, 1, 2));
    fails(wb.open("x"));
    fails(wb.addSheet(5));
  });

  check("S0 save then open gives the same cells", () => {
    const before = ok(wb.getRange("Sheet1", 1, 1, 50, 20)).cells;
    const saved = ok(wb.save());
    assert.ok(saved.data instanceof Uint8Array);
    assert.equal(saved.data[0], 0x50);
    assert.equal(saved.data[1], 0x4b);
    ok(wb.newWorkbook());
    const opened = ok(wb.open(saved.data));
    assert.equal(opened.sheets[0].maxRow, 3);
    assert.deepEqual(ok(wb.getRange("Sheet1", 1, 1, 50, 20)).cells, before);
    // An ArrayBuffer is accepted too.
    const buf = saved.data.buffer.slice(saved.data.byteOffset, saved.data.byteOffset + saved.data.byteLength);
    ok(wb.open(buf));
  });
}

// ---------------------------------------------------------------------------
// Milestone 1: history, clearRange, fill, copy, paste.
// ---------------------------------------------------------------------------

function checksM1(wb) {
  check("M1 each function exists", () => {
    for (const n of ["history", "undo", "redo", "clearRange", "fill", "copy", "paste"]) {
      assert.equal(typeof wb[n], "function", `${n} is missing`);
    }
  });

  check("M1 newWorkbook and open give an empty history", () => {
    const r = ok(wb.newWorkbook());
    assertHistory(r.history);
    assert.deepEqual(r.history, { canUndo: false, canRedo: false, undoLabel: "", redoLabel: "", depth: 0 });
    assert.deepEqual(ok(wb.history()).history, r.history);
    fails(wb.undo(), /nothing to undo/);
    fails(wb.redo(), /nothing to redo/);
  });

  check("M1 history shape after each write", () => {
    let r = ok(wb.setCell("Sheet1", 1, 1, "1"));
    assertHistory(r.history);
    assert.equal(r.history.depth, 1);
    assert.equal(r.history.canRedo, false);
    assert.notEqual(r.history.undoLabel, "");
    r = ok(wb.setCells("Sheet1", [{ row: 2, col: 1, input: "2" }, { row: 1, col: 2, input: "=A1*2" }]));
    assertHistory(r.history);
    assert.equal(r.history.depth, 2);
    r = ok(wb.addSheet("Other"));
    assertHistory(r.history);
    assert.equal(r.history.depth, 3);
    r = ok(wb.renameSheet("Other", "Second"));
    assertHistory(r.history);
    assert.equal(r.history.depth, 4);
  });

  check("M1 undo and redo shapes and effect", () => {
    let r = ok(wb.undo()); // rename
    assertHistory(r.history);
    assert.equal(typeof r.label, "string");
    assert.equal(r.select, null);
    assert.deepEqual(r.sheets.map((s) => s.name), ["Sheet1", "Other"]);
    assert.equal(r.history.canRedo, true);
    assert.equal(r.history.depth, 3);
    ok(wb.undo()); // add sheet
    r = ok(wb.undo()); // setCells
    assert.equal(r.sheet, "Sheet1");
    assert.deepEqual(r.select, R(1, 1, 2, 2));
    assert.deepEqual(ok(wb.getRange("Sheet1", 1, 1, 9, 9)).cells.map((c) => [c.row, c.col, c.input]), [[1, 1, "1"]]);
    r = ok(wb.redo());
    assert.equal(r.sheet, "Sheet1");
    assert.deepEqual(r.select, R(1, 1, 2, 2));
    assert.equal(r.history.depth, 2);
    assert.equal(cellAt(ok(wb.getRange("Sheet1", 1, 1, 9, 9)).cells, 1, 2).input, "=A1*2");
    // A new write clears the redo stack.
    r = ok(wb.setCell("Sheet1", 5, 5, "x"));
    assert.equal(r.history.canRedo, false);
    fails(wb.redo(), /nothing to redo/);
    ok(wb.undo());
  });

  check("M1 errors do not change history.depth", () => {
    const depth = ok(wb.history()).history.depth;
    fails(wb.setCell("Nope", 1, 1, "x"));
    fails(wb.setCells("Sheet1", [{ row: 3, col: 3, input: "ok" }, { row: 0, col: 1, input: "bad" }]));
    fails(wb.clearRange("Sheet1", { row1: 1, col1: 1, row2: 1 }));
    fails(wb.clearRange("Sheet1", { row1: 1, col1: 1, row2: 1, col2: 1, extra: 1 }));
    fails(wb.clearRange("Sheet1", "A1"));
    fails(wb.fill("Sheet1", R(1, 1, 1, 1), R(3, 3, 4, 4), true));
    fails(wb.fill("Sheet1", R(1, 1, 1, 1), R(1, 1, 3, 1), "yes"));
    fails(wb.paste("Sheet1", R(0, 1, 1, 1), "x"));
    fails(wb.paste("Sheet1", R(1, 1, 1, 1), 5));
    fails(wb.copy("Nope", R(1, 1, 1, 1), false));
    assert.equal(ok(wb.history()).history.depth, depth);
    // The rejected setCells did not write its first edit.
    assert.equal(cellAt(ok(wb.getRange("Sheet1", 1, 1, 9, 9)).cells, 3, 3), undefined);
  });

  check("M1 fill with a formula and a series", () => {
    // A1=1, A2=2, B1==A1*2
    let r = ok(wb.fill("Sheet1", R(1, 1, 2, 2), R(1, 1, 5, 2), true));
    assertHistory(r.history);
    assert.deepEqual(r.range, R(1, 1, 5, 2));
    assert.equal(typeof r.changed, "number");
    assert.equal(typeof r.skipped, "number");
    const cells = ok(wb.getRange("Sheet1", 1, 1, 5, 2)).cells;
    assert.equal(cellAt(cells, 5, 1).display, "5");
    assert.equal(cellAt(cells, 3, 2).input, "=A3*2");
    assert.equal(cellAt(cells, 5, 2).display, "10");
    r = ok(wb.undo());
    assert.deepEqual(r.select, R(1, 1, 5, 2));
    assert.equal(ok(wb.getRange("Sheet1", 3, 1, 5, 2)).cells.length, 0);
    ok(wb.redo());
  });

  check("M1 copy then paste shifts a formula", () => {
    let r = ok(wb.copy("Sheet1", R(1, 2, 1, 2), false));
    assert.equal(r.text, "2");
    assert.equal(r.cells, 1);
    assert.equal(r.internal, true);
    assertHistory(r.history);
    const depth = r.history.depth;
    r = ok(wb.paste("Sheet1", R(3, 5, 3, 5), r.text));
    assert.equal(r.mode, "internal");
    assert.deepEqual(r.range, R(3, 5, 3, 5));
    assert.equal(r.clipped, false);
    assert.equal(r.history.depth, depth + 1);
    assert.equal(cellAt(ok(wb.getRange("Sheet1", 3, 5, 3, 5)).cells, 3, 5).input, "=D3*2");
  });

  check("M1 copy id decides the paste mode", () => {
    const cp = ok(wb.copy("Sheet1", R(1, 2, 1, 2), false)); // B1 = =A1*2, shown 2
    assert.equal(typeof cp.id, "string");
    assert.ok(cp.id.length >= 16, `id = ${cp.id}`);
    // Equal id: internal, also when the text is different.
    assert.equal(ok(wb.paste("Sheet1", R(20, 5, 20, 5), "other", cp.id)).mode, "internal");
    // The clipboard has no id: the same text from a different program.
    let r = ok(wb.paste("Sheet1", R(21, 5, 21, 5), cp.text, ""));
    assert.equal(r.mode, "text");
    assert.equal(cellAt(ok(wb.getRange("Sheet1", 21, 5, 21, 5)).cells, 21, 5).input, "2");
    // A different id.
    assert.equal(ok(wb.paste("Sheet1", R(22, 5, 22, 5), cp.text, "0123456789abcdef")).mode, "text");
    // No id argument, undefined and null: the text compare.
    assert.equal(ok(wb.paste("Sheet1", R(23, 5, 23, 5), cp.text)).mode, "internal");
    assert.equal(ok(wb.paste("Sheet1", R(23, 5, 23, 5), cp.text, undefined)).mode, "internal");
    assert.equal(ok(wb.paste("Sheet1", R(23, 5, 23, 5), cp.text, null)).mode, "internal");
    fails(wb.paste("Sheet1", R(23, 5, 23, 5), cp.text, 5));
    // Empty text is nothing to paste.
    r = ok(wb.paste("Sheet1", R(20, 5, 20, 5), "", ""));
    assert.equal(r.changed, 0);
    assert.equal(cellAt(ok(wb.getRange("Sheet1", 20, 5, 20, 5)).cells, 20, 5).input, "=D20*2");
    ok(wb.clearRange("Sheet1", R(20, 5, 23, 5)));
  });

  check("M1 copy text has the input of constants", () => {
    ok(wb.setCell("Sheet1", 30, 1, "'007"));
    const cp = ok(wb.copy("Sheet1", R(30, 1, 30, 1), false));
    assert.equal(cp.text, "'007");
    ok(wb.clearRange("Sheet1", R(30, 1, 30, 1)));
  });

  check("M1 paste of other text is a text paste", () => {
    const r = ok(wb.paste("Sheet1", R(7, 1, 7, 1), "a\t1\r\n\"x\ty\"\t=1+1\r\n"));
    assert.equal(r.mode, "text");
    assert.deepEqual(r.range, R(7, 1, 8, 2));
    const cells = ok(wb.getRange("Sheet1", 7, 1, 8, 2)).cells;
    assert.deepEqual(cells.map((c) => [c.input, c.type]), [["a", "string"], ["1", "number"], ["x\ty", "string"], ["=1+1", "number"]]);
  });

  check("M1 cut is one undo step", () => {
    const before = ok(wb.history()).history.depth;
    let r = ok(wb.copy("Sheet1", R(7, 1, 8, 2), true));
    assert.equal(r.history.depth, before + 1);
    assert.equal(ok(wb.getRange("Sheet1", 7, 1, 8, 2)).cells.length, 0);
    r = ok(wb.undo());
    assert.equal(ok(wb.getRange("Sheet1", 7, 1, 8, 2)).cells.length, 4);
  });

  check("M1 clearRange", () => {
    const r = ok(wb.clearRange("Sheet1", R(8, 2, 7, 1))); // corners in any order
    assertHistory(r.history);
    assert.equal(r.changed, 4);
    assert.equal(r.skipped, 0);
    assert.equal(ok(wb.getRange("Sheet1", 7, 1, 8, 2)).cells.length, 0);
    ok(wb.undo());
    assert.equal(ok(wb.getRange("Sheet1", 7, 1, 8, 2)).cells.length, 4);
  });

  check("M1 deleteSheet clears the history", () => {
    ok(wb.addSheet("Temp"));
    const r = ok(wb.deleteSheet("Temp"));
    assert.deepEqual(r.history, { canUndo: false, canRedo: false, undoLabel: "", redoLabel: "", depth: 0 });
  });
}

// ---------------------------------------------------------------------------
// Milestone 2: formula help, layout, navigation.
// ---------------------------------------------------------------------------

function checksM2Formula(wb) {
	check("M2 functions() has more than 400 entries and SUM has arguments", () => {
		const fns = ok(wb.functions()).functions;
		assert.ok(fns.length > 400, `got ${fns.length} functions`);
		const names = fns.map((f) => f.name);
		assert.deepEqual(names, [...names].sort());
		const sum = fns.find((f) => f.name === "SUM");
		assert.deepEqual(sum.args, [
			{ name: "number1", optional: false, repeat: false },
			{ name: "number2", optional: true, repeat: true },
		]);
		assert.equal(sum.signature, "SUM(number1, [number2], ...)");
		assert.equal(typeof sum.summary, "string");
		assert.equal(typeof sum.minArgs, "number");
		assert.equal(typeof sum.variadic, "boolean");
		// Each record has an args array, also with no authored record.
		assert.ok(fns.every((f) => Array.isArray(f.args) && f.signature.startsWith(f.name + "(")));
		assert.ok(fns.some((f) => f.summary === "" && f.signature === f.name + "(...)"));
	});

	check("M2 formulaContext prefix", () => {
		const r = ok(wb.formulaContext("=SU", 3));
		assert.deepEqual(r.prefix, { start: 1, end: 3, text: "SU" });
		assert.equal(r.call, null);
		assert.deepEqual(r.refs, []);
	});

	check("M2 formulaContext call and refs", () => {
		const r = ok(wb.formulaContext("=SUMIF(A1:A3,", 13));
		assert.equal(r.prefix, null);
		assert.deepEqual(r.call, { name: "SUMIF", argIndex: 1, nameStart: 1 });
		assert.deepEqual(r.refs, [
			{ start: 7, end: 12, text: "A1:A3", sheet: "", kind: "range", range: R(1, 1, 3, 1), color: 0 },
		]);
	});

	check("M2 formulaContext offsets are UTF-16 code units", () => {
		const text = '="\u{1F600}"&A1+SU';
		const r = ok(wb.formulaContext(text, text.length));
		assert.equal(text.slice(r.prefix.start, r.prefix.end), "SU");
		assert.equal(text.slice(r.refs[0].start, r.refs[0].end), "A1");
	});

	check("M2 formulaContext with text that is not a formula", () => {
		assert.deepEqual(ok(wb.formulaContext("SUM(A1", 3)), { ok: true, prefix: null, call: null, refs: [] });
		assert.deepEqual(ok(wb.formulaContext("", 0)), { ok: true, prefix: null, call: null, refs: [] });
		ok(wb.formulaContext("=SUM(", 999));
		fails(wb.formulaContext(5, 0));
		fails(wb.formulaContext("=SU"));
		fails(wb.formulaContext("=SU", 1.5));
	});

	check("M2 cycleRef", () => {
		let r = ok(wb.cycleRef("=A1+B2", 3, 3));
		assert.deepEqual(r, { ok: true, text: "=$A$1+B2", selStart: 5, selEnd: 5, changed: true });
		r = ok(wb.cycleRef(r.text, r.selStart, r.selEnd));
		assert.equal(r.text, "=A$1+B2");
		r = ok(wb.cycleRef("=SUM(B2:C3)", 8, 8));
		assert.equal(r.text, "=SUM($B$2:$C$3)");
		r = ok(wb.cycleRef("=A1+B2", 1, 6));
		assert.deepEqual(r, { ok: true, text: "=$A$1+$B$2", selStart: 1, selEnd: 10, changed: true });
		r = ok(wb.cycleRef("=1+2", 2, 2));
		assert.deepEqual(r, { ok: true, text: "=1+2", selStart: 2, selEnd: 2, changed: false });
		fails(wb.cycleRef("=A1", 1));
		fails(wb.cycleRef(1, 1, 1));
	});
}

function checksM2Layout(wb) {
	check("M2 setColWidth then sheetMeta then save and open keeps the width", () => {
		ok(wb.newWorkbook());
		let r = ok(wb.setColWidth("Sheet1", 2, 4, 123));
		assertHistory(r.history);
		assert.equal(r.history.depth, 1);
		assert.equal(r.history.undoLabel, "Column width");
		assert.deepEqual(ok(wb.sheetMeta("Sheet1")).colWidths, { 2: 123, 3: 123, 4: 123 });
		r = ok(wb.setRowHeight("Sheet1", 3, 3, 41));
		assert.equal(r.history.undoLabel, "Row height");
		assert.deepEqual(ok(wb.sheetMeta("Sheet1")).rowHeights, { 3: 41 });

		const saved = ok(wb.save());
		ok(wb.open(saved.data));
		const meta = ok(wb.sheetMeta("Sheet1"));
		assert.deepEqual(meta.colWidths, { 2: 123, 3: 123, 4: 123 });
		assert.deepEqual(meta.rowHeights, { 3: 41 });
	});

	check("M2 setColWidth and setRowHeight: remove, limits, undo", () => {
		ok(wb.setColWidth("Sheet1", 3, 3, 0));
		assert.deepEqual(ok(wb.sheetMeta("Sheet1")).colWidths, { 2: 123, 4: 123 });
		ok(wb.setColWidth("Sheet1", 2, 2, 1));
		ok(wb.setRowHeight("Sheet1", 3, 3, 99999));
		let meta = ok(wb.sheetMeta("Sheet1"));
		assert.equal(meta.colWidths[2], 12);
		assert.equal(meta.rowHeights[3], 1000);
		let r = ok(wb.undo());
		assert.equal(r.label, "Row height");
		assert.deepEqual(r.select, R(3, 1, 3, 16384));
		r = ok(wb.undo());
		assert.deepEqual(r.select, R(1, 2, 1048576, 2));
		meta = ok(wb.sheetMeta("Sheet1"));
		assert.equal(meta.colWidths[2], 123);
		assert.equal(meta.rowHeights[3], 41);
		const depth = ok(wb.history()).history.depth;
		fails(wb.setColWidth("Sheet1", 0, 1, 50));
		fails(wb.setColWidth("Nope", 1, 1, 50));
		fails(wb.setColWidth("Sheet1", 1, 1, "50"));
		fails(wb.setRowHeight("Sheet1", 1, 1048577, 20));
		fails(wb.setRowHeight("Sheet1", 1, 1));
		assert.equal(ok(wb.history()).history.depth, depth);
	});
}

function checksM2Navigation(wb) {
	check("M2 findEdge", () => {
		ok(wb.newWorkbook());
		ok(wb.setCells("Sheet1", [1, 2, 3, 4, 5, 8].map((row) => ({ row, col: 1, input: String(row) }))));
		assert.deepEqual(ok(wb.findEdge("Sheet1", 1, 1, 1, 0)), { ok: true, row: 5, col: 1 });
		assert.deepEqual(ok(wb.findEdge("Sheet1", 5, 1, 1, 0)), { ok: true, row: 8, col: 1 });
		assert.deepEqual(ok(wb.findEdge("Sheet1", 8, 1, 1, 0)), { ok: true, row: 1048576, col: 1 });
		assert.deepEqual(ok(wb.findEdge("Sheet1", 8, 1, -1, 0)), { ok: true, row: 5, col: 1 });
		assert.deepEqual(ok(wb.findEdge("Sheet1", 1, 1, 0, 1)), { ok: true, row: 1, col: 16384 });
		assert.deepEqual(ok(wb.findEdge("Sheet1", 3, 4, 0, -1)), { ok: true, row: 3, col: 1 });
		fails(wb.findEdge("Sheet1", 1, 1, 1, 1));
		fails(wb.findEdge("Sheet1", 1, 1, 0, 0));
		fails(wb.findEdge("Sheet1", 1, 1, 2, 0));
		fails(wb.findEdge("Sheet1", 0, 1, 1, 0));
		fails(wb.findEdge("Nope", 1, 1, 1, 0));
	});

	check("M2 currentRegion", () => {
		ok(wb.newWorkbook());
		ok(wb.setCells("Sheet1", [
			{ row: 2, col: 2, input: "Name" }, { row: 2, col: 3, input: "Qty" },
			{ row: 3, col: 2, input: "a" }, { row: 3, col: 3, input: "5" },
			{ row: 4, col: 2, input: "b" }, { row: 4, col: 3, input: "7" },
		]));
		assert.deepEqual(ok(wb.currentRegion("Sheet1", 3, 3)), { ok: true, range: R(2, 2, 4, 3), header: true });
		assert.deepEqual(ok(wb.currentRegion("Sheet1", 9, 9)), { ok: true, range: R(9, 9, 9, 9), header: false });
		fails(wb.currentRegion("Sheet1", 0, 1));
		fails(wb.currentRegion("Nope", 1, 1));
	});
}

// ---------------------------------------------------------------------------
// Milestone 3: structure and format.
// ---------------------------------------------------------------------------

function checksSpill(wb) {
  check("spill operator, spillRange and getValues", () => {
    ok(wb.newWorkbook());
    ok(wb.setCells("Sheet1", [
      { row: 2, col: 3, input: "food" }, { row: 2, col: 7, input: "10" },
      { row: 3, col: 3, input: "rent" }, { row: 3, col: 7, input: "20" },
      { row: 4, col: 3, input: "food" }, { row: 4, col: 7, input: "30" },
      { row: 11, col: 17, input: '=SORT(UNIQUE(FILTER(C2:C100,C2:C100<>"")))' },
      { row: 11, col: 18, input: "=SUMIF(C:C,Q11#,G:G)" },
    ]));
    // Q11# is the full spilled list, so one formula gives a value for each category.
    const cells = ok(wb.getRange("Sheet1", 11, 17, 12, 18)).cells;
    assert.deepEqual(cellAt(cells, 11, 18), {
      row: 11, col: 18, display: "40", input: "=SUMIF(C:C,Q11#,G:G)", type: "number", formula: true,
    });
    assert.deepEqual(cellAt(cells, 12, 18), {
      row: 12, col: 18, display: "20", input: "20", type: "number", formula: false, spill: true,
    });

    assert.deepEqual(ok(wb.spillRange("Sheet1", 11, 17)), { ok: true, range: R(11, 17, 12, 17) });
    assert.deepEqual(ok(wb.spillRange("Sheet1", 12, 17)), { ok: true, range: R(11, 17, 12, 17) });
    assert.deepEqual(ok(wb.spillRange("Sheet1", 13, 17)), { ok: true, range: null });
    assert.deepEqual(ok(wb.spillRange("Sheet1", 2, 3)), { ok: true, range: null });
    fails(wb.spillRange("Nope", 1, 1));
    fails(wb.spillRange("Sheet1", 0, 1));

    assert.deepEqual(ok(wb.getValues("Sheet1", 11, 17, 13, 18)), {
      ok: true, values: [["food", 40], ["rent", 20], [null, null]],
    });
    fails(wb.getValues("Nope", 1, 1, 1, 1));
    fails(wb.getValues("Sheet1", 1, 1, 1048576, 16384));

    // A file has the function form; the editor text has the operator again.
    const { data } = ok(wb.save());
    ok(wb.open(data));
    assert.equal(ok(wb.getRange("Sheet1", 11, 18, 11, 18)).cells[0].input, "=SUMIF(C:C,Q11#,G:G)");
    assert.equal(ok(wb.getRange("Sheet1", 12, 18, 12, 18)).cells[0].display, "20");
    ok(wb.newWorkbook());
  });
}

function checksM3Structure(wb) {
  const inputs = (sheet) =>
    Object.fromEntries(ok(wb.getRange(sheet, 1, 1, 30, 10)).cells.map((c) => [`${c.row},${c.col}`, c.input]));

  check("M3 insertRows changes a formula; undo restores it", () => {
    ok(wb.newWorkbook());
    ok(wb.setCells("Sheet1", [
      ...[1, 2, 3, 4, 5].map((row) => ({ row, col: 1, input: String(row) })),
      { row: 1, col: 2, input: "=SUM(A1:A5)" },
      { row: 1, col: 3, input: "=A5" },
    ]));
    const before = inputs("Sheet1");
    let r = ok(wb.insertRows("Sheet1", 3, 1));
    assertHistory(r.history);
    assert.equal(r.history.undoLabel, "Insert rows");
    assert.equal(r.sheets[0].maxRow, 6);
    let now = inputs("Sheet1");
    assert.equal(now["1,2"], "=SUM(A1:A6)");
    assert.equal(now["1,3"], "=A6");
    assert.equal(now["3,1"], undefined);
    assert.equal(now["4,1"], "3");
    r = ok(wb.undo());
    assert.equal(r.label, "Insert rows");
    assert.deepEqual(r.select, R(3, 1, 3, 16384));
    assert.deepEqual(inputs("Sheet1"), before);
    ok(wb.redo());
    assert.equal(inputs("Sheet1")["1,3"], "=A6");
    ok(wb.undo());
  });

  check("M3 deleteRows and deleteCols give #REF!; undo restores", () => {
    const before = inputs("Sheet1");
    let r = ok(wb.deleteRows("Sheet1", 5, 1));
    assert.equal(r.history.undoLabel, "Delete rows");
    let now = inputs("Sheet1");
    assert.equal(now["1,2"], "=SUM(A1:A4)");
    assert.equal(now["1,3"], "=#REF!");
    assert.equal(cellAt(ok(wb.getRange("Sheet1", 1, 3, 1, 3)).cells, 1, 3).display, "#REF!");
    ok(wb.undo());
    assert.deepEqual(inputs("Sheet1"), before);

    r = ok(wb.deleteCols("Sheet1", 1, 1));
    assert.equal(r.history.undoLabel, "Delete columns");
    assert.equal(r.sheets[0].maxCol, 2);
    now = inputs("Sheet1");
    assert.equal(now["1,1"], "=SUM(#REF!)");
    assert.equal(now["1,2"], "=#REF!");
    r = ok(wb.undo());
    assert.deepEqual(r.select, R(1, 1, 1048576, 1));
    assert.deepEqual(inputs("Sheet1"), before);
  });

  check("M3 insertCols moves formulas and sizes", () => {
    ok(wb.setColWidth("Sheet1", 2, 2, 111));
    const r = ok(wb.insertCols("Sheet1", 2, 2));
    assert.equal(r.history.undoLabel, "Insert columns");
    const now = inputs("Sheet1");
    assert.equal(now["1,4"], "=SUM(A1:A5)");
    assert.equal(now["1,5"], "=A5");
    assert.deepEqual(ok(wb.sheetMeta("Sheet1")).colWidths, { 4: 111 });
    ok(wb.undo());
    assert.deepEqual(ok(wb.sheetMeta("Sheet1")).colWidths, { 2: 111 });
  });

  check("M3 structure errors do not change the history; sheetMeta has warnings", () => {
    const depth = ok(wb.history()).history.depth;
    fails(wb.insertRows("Sheet1", 0, 1), /out of range/);
    fails(wb.insertRows("Sheet1", 1, 0), /count/);
    fails(wb.deleteRows("Sheet1", 1048576, 2), /count/);
    fails(wb.deleteCols("Sheet1", 16385, 1), /out of range/);
    fails(wb.insertCols("Nope", 1, 1), /not found/);
    fails(wb.insertRows("Sheet1", 1));
    fails(wb.insertRows("Sheet1", "1", 1));
    fails(wb.deleteCols("Sheet1", 1.5, 1));
    assert.equal(ok(wb.history()).history.depth, depth);
    assert.deepEqual(ok(wb.sheetMeta("Sheet1")).warnings, []);
  });
}

function checksM3Style(wb) {
  check("M3 setStyle then getRange shows the style and numFmt; save and open keeps both", () => {
    ok(wb.newWorkbook());
    ok(wb.setCells("Sheet1", [{ row: 1, col: 1, input: "1234.5" }, { row: 1, col: 2, input: "0.25" }]));
    let r = ok(wb.setStyle("Sheet1", R(1, 1, 1, 2), { bold: true, fill: "#ffff00", align: "center" }));
    assertHistory(r.history);
    assert.equal(r.history.undoLabel, "Format");
    assert.equal(r.changed, 2);
    assert.equal(r.clamped, false);
    assert.deepEqual(r.range, R(1, 1, 1, 2));
    ok(wb.setStyle("Sheet1", R(1, 1, 1, 1), { numFmt: "currency" }));
    ok(wb.setStyle("Sheet1", R(1, 2, 1, 2), { numFmt: "percent", color: "#FF0000" }));

    const expectCells = () => {
      const cells = ok(wb.getRange("Sheet1", 1, 1, 1, 2)).cells;
      assert.equal(cells[0].display, "$1,234.50");
      assert.deepEqual(cells[0].style, { bold: true, fill: "#FFFF00", align: "center", numFmt: "currency" });
      assert.equal(cells[1].display, "25%");
      assert.deepEqual(cells[1].style, { bold: true, color: "#FF0000", fill: "#FFFF00", align: "center", numFmt: "percent" });
    };
    expectCells();
    const saved = ok(wb.save());
    ok(wb.open(saved.data));
    expectCells();
  });

  check("M3 setStyle: remove with null, clamp, undo", () => {
    let r = ok(wb.setStyle("Sheet1", R(1, 1, 1, 2), { fill: null, color: null, bold: false, align: "general", numFmt: "general" }));
    assert.equal(r.changed, 2);
    let cells = ok(wb.getRange("Sheet1", 1, 1, 1, 2)).cells;
    assert.equal(cells[0].style, undefined);
    assert.equal(cells[0].display, "1234.5");
    r = ok(wb.undo());
    assert.equal(r.label, "Format");
    cells = ok(wb.getRange("Sheet1", 1, 1, 1, 2)).cells;
    assert.equal(cells[1].style.numFmt, "percent");
    // A full column is limited to the used range.
    r = ok(wb.setStyle("Sheet1", R(1, 1, 1048576, 1), { italic: true }));
    assert.equal(r.clamped, true);
    assert.deepEqual(r.range, R(1, 1, 1, 1));
    assert.equal(r.changed, 1);
  });

  check("M3 setStyle errors", () => {
    const depth = ok(wb.history()).history.depth;
    fails(wb.setStyle("Sheet1", R(1, 1, 1, 1), { bold: "yes" }));
    fails(wb.setStyle("Sheet1", R(1, 1, 1, 1), { color: "red" }), /RRGGBB/);
    fails(wb.setStyle("Sheet1", R(1, 1, 1, 1), { numFmt: "custom" }), /numFmt/);
    fails(wb.setStyle("Sheet1", R(1, 1, 1, 1), { align: "top" }), /align/);
    fails(wb.setStyle("Sheet1", R(1, 1, 1, 1), { border: "thin" }));
    fails(wb.setStyle("Sheet1", R(1, 1, 1, 1), "bold"));
    fails(wb.setStyle("Sheet1", R(1, 1, 1, 1)));
    fails(wb.setStyle("Nope", R(1, 1, 1, 1), { bold: true }), /not found/);
    assert.equal(ok(wb.history()).history.depth, depth);
  });
}

// ---------------------------------------------------------------------------
// Milestone 4: freeze, sort, find.
// ---------------------------------------------------------------------------

// ---------------------------------------------------------------------------
// Chart edits.
// ---------------------------------------------------------------------------

// chartSpec returns the setChart argument that gives a chart the settings
// that it has.
function chartSpec(c) {
  return {
    type: c.type, title: c.title, xAxisTitle: c.xAxisTitle, yAxisTitle: c.yAxisTitle, legend: c.legend,
    row: c.row, col: c.col, width: c.width, height: c.height,
    series: c.series.map((s) => ({
      name: s.nameRef ? "" : s.name, nameRef: s.nameRef, categoriesRef: s.categoriesRef, valuesRef: s.valuesRef,
    })),
  };
}

function checksCharts(wb) {
  check("charts have an index, the fixed mark and the references of the series", () => {
    ok(wb.openExample("charts"));
    const charts = ok(wb.charts("Charts")).charts;
    assert.deepEqual(charts.map((c) => c.index), [0, 1, 2, 3, 4]);
    assert.equal(charts[0].fixed, false);
    const s = charts[0].series[0];
    assert.deepEqual([s.name, s.nameRef, s.categoriesRef, s.valuesRef],
      ["Sales", "Charts!$B$1", "Charts!$A$2:$A$7", "Charts!$B$2:$B$7"]);
  });

  check("setChart changes a chart of the library as one undo step", () => {
    const before = ok(wb.charts("Charts")).charts;
    const same = ok(wb.setChart("Charts", 0, chartSpec(before[0])));
    assertHistory(same.history);
    assert.equal(same.history.canUndo, false, "a setChart with no change made a step");

    const spec = chartSpec(before[0]);
    Object.assign(spec, { type: "line", title: "Edited", legend: "bottom", row: 3, col: 7, width: 320, height: 200 });
    spec.series = [{ name: "Only", nameRef: "", categoriesRef: "A2:A7", valuesRef: "C2:C7" }];
    const r = ok(wb.setChart("Charts", 0, spec));
    assertHistory(r.history);
    assert.equal(r.history.undoLabel, "Edit chart");
    const c = ok(wb.charts("Charts")).charts[0];
    assert.deepEqual([c.type, c.title, c.legend, c.row, c.col, c.width, c.height], ["line", "Edited", "bottom", 3, 7, 320, 200]);
    assert.equal(c.series.length, 1);
    assert.deepEqual([c.series[0].name, c.series[0].valuesRef, c.series[0].values[0]], ["Only", "Charts!$C$2:$C$7", 4]);

    const u = ok(wb.undo());
    assert.deepEqual([u.label, u.sheet, u.select], ["Edit chart", "Charts", null]);
    assert.deepEqual(ok(wb.charts("Charts")).charts, before);
    ok(wb.redo());
    assert.equal(ok(wb.charts("Charts")).charts[0].title, "Edited");
    ok(wb.undo());
  });

  check("setChart errors do not change the chart or the history", () => {
    const before = ok(wb.charts("Charts")).charts;
    const spec = chartSpec(before[0]);
    fails(wb.setChart("Charts", 9, spec), /out of range/);
    fails(wb.setChart("Nope", 0, spec), /not found/);
    fails(wb.setChart("Charts", 0, { ...spec, legend: "middle" }), /legend/);
    fails(wb.setChart("Charts", 0, { ...spec, series: [] }), /series/);
    fails(wb.setChart("Charts", 0, { ...spec, index: 0 }), /unknown field/);
    fails(wb.setChart("Charts", 0, "column"), /must be an object/);
    fails(wb.setChart("Charts", 0), /chart/);
    fails(wb.setChart("Charts", 0, { ...spec, series: [{ ...spec.series[0], valuesRef: "B2:C7" }] }));
    assert.deepEqual(ok(wb.charts("Charts")).charts, before);
    assert.equal(ok(wb.history()).history.canUndo, false);
  });

  check("removeChart removes a chart; undo puts it back", () => {
    const before = ok(wb.charts("Charts")).charts;
    const r = ok(wb.removeChart("Charts", 1));
    assertHistory(r.history);
    assert.equal(r.history.undoLabel, "Remove chart");
    const after = ok(wb.charts("Charts")).charts;
    assert.deepEqual(after.map((c) => [c.index, c.title]), [[0, "Column"], [1, "Line"], [2, "Pie"], [3, "Scatter"]]);
    fails(wb.removeChart("Charts", 4), /out of range/);
    fails(wb.removeChart("Nope", 0), /not found/);
    ok(wb.undo());
    assert.deepEqual(ok(wb.charts("Charts")).charts, before);
  });

  check("a chart of an opened file: the fixed settings fail, the other settings change and are saved", () => {
    ok(wb.openExample("charts"));
    ok(wb.open(ok(wb.save()).data));
    const before = ok(wb.charts("Charts")).charts;
    assert.equal(before[0].fixed, true);
    const spec = chartSpec(before[0]);
    fails(wb.setChart("Charts", 0, { ...spec, type: "line" }), /cannot change/);
    fails(wb.setChart("Charts", 0, { ...spec, series: spec.series.slice(0, 1) }), /cannot change/);
    fails(wb.setChart("Charts", 0, { ...spec, width: 0 }), /above 0/);
    assert.equal(ok(wb.history()).history.canUndo, false);

    spec.title = "Edited in the file";
    spec.legend = "none";
    spec.series[1] = { ...spec.series[1], name: "Costs", nameRef: "" };
    ok(wb.setChart("Charts", 0, spec));
    ok(wb.removeChart("Charts", 4));
    const edited = ok(wb.charts("Charts")).charts;
    ok(wb.open(ok(wb.save()).data));
    const saved = ok(wb.charts("Charts")).charts;
    assert.equal(saved.length, 4);
    assert.deepEqual([saved[0].title, saved[0].legend, saved[0].series[1].name, saved[0].series[1].nameRef],
      ["Edited in the file", "none", "Costs", ""]);
    assert.deepEqual(saved, edited);
  });

  check("a chart of an opened file moves and changes its size, as a drag in the UI does", () => {
    ok(wb.openExample("charts"));
    ok(wb.open(ok(wb.save()).data));
    const before = ok(wb.charts("Charts")).charts;
    const place = (c) => [c.row, c.col, c.width, c.height];
    const want = [before[1].row + 7, before[1].col + 2, before[1].width + 61, before[1].height - 23];
    const [row, col, width, height] = want;
    const r = ok(wb.setChart("Charts", 1, { ...chartSpec(before[1]), row, col, width, height }));
    assertHistory(r.history);
    assert.equal(r.history.undoLabel, "Edit chart");
    const moved = ok(wb.charts("Charts")).charts;
    assert.deepEqual(place(moved[1]), want);
    // Only the place of the chart changed.
    assert.deepEqual(moved.map((c, i) => (i === 1 ? { ...c, row: before[1].row, col: before[1].col, width: before[1].width, height: before[1].height } : c)), before);
    ok(wb.undo());
    assert.deepEqual(ok(wb.charts("Charts")).charts, before);
    ok(wb.redo());
    assert.deepEqual(ok(wb.charts("Charts")).charts, moved);
    ok(wb.open(ok(wb.save()).data));
    assert.deepEqual(ok(wb.charts("Charts")).charts, moved);
  });

  check("addChart creates a chart with default size, undo/redo, and save/open", () => {
    ok(wb.newWorkbook());
    ok(wb.setCells("Sheet1", [
      { row: 1, col: 1, input: "Month" }, { row: 1, col: 2, input: "Sales" },
      { row: 2, col: 1, input: "Jan" }, { row: 2, col: 2, input: "10" },
      { row: 3, col: 1, input: "Feb" }, { row: 3, col: 2, input: "25" },
    ]));
    const spec = {
      type: "column", title: "Sales", xAxisTitle: "", yAxisTitle: "", legend: "none",
      row: 1, col: 4, width: 0, height: 0,
      series: [{ name: "", nameRef: "B1", categoriesRef: "A2:A3", valuesRef: "B2:B3" }],
    };
    const r = ok(wb.addChart("Sheet1", spec));
    assert.equal(r.index, 0);
    assertHistory(r.history);
    assert.equal(r.history.undoLabel, "Add chart");
    const created = ok(wb.charts("Sheet1")).charts;
    assert.equal(created.length, 1);
    assert.deepEqual([created[0].type, created[0].title, created[0].fixed, created[0].row, created[0].col, created[0].width, created[0].height],
      ["column", "Sales", false, 1, 4, 480, 288]);
    assert.deepEqual(created[0].series[0].values, [10, 25]);

    const u = ok(wb.undo());
    assert.deepEqual([u.label, u.sheet, u.select], ["Add chart", "Sheet1", null]);
    assert.deepEqual(ok(wb.charts("Sheet1")).charts, []);
    ok(wb.redo());
    assert.deepEqual(ok(wb.charts("Sheet1")).charts, created);

    // Save and reopen makes the sheet have a passthrough drawing; adding a second chart works too.
    ok(wb.open(ok(wb.save()).data));
    const r2 = ok(wb.addChart("Sheet1", { ...spec, type: "line", title: "Trend", row: 16, col: 4 }));
    assert.equal(r2.index, 1);
    const both = ok(wb.charts("Sheet1")).charts;
    assert.equal(both.length, 2);
    assert.equal(both[0].fixed, true);
    assert.equal(both[1].fixed, false);
    assert.equal(both[1].title, "Trend");
    ok(wb.open(ok(wb.save()).data));
    assert.deepEqual(ok(wb.charts("Sheet1")).charts.map((c) => [c.title, c.type]), [["Sales", "column"], ["Trend", "line"]]);

    // Errors leave charts and history unchanged.
    const depth = ok(wb.history()).history.depth;
    fails(wb.addChart("Nope", spec), /not found/);
    fails(wb.addChart("Sheet1", { ...spec, type: "radar" }));
    fails(wb.addChart("Sheet1", { ...spec, index: 0 }), /unknown field/);
    fails(wb.addChart("Sheet1", { ...spec, series: [] }), /series/);
    fails(wb.addChart("Sheet1"), /chart/);
    assert.equal(ok(wb.history()).history.depth, depth);
  });
}

function checksM4(wb) {
  const col = (c, r1, r2) => {
    const cells = ok(wb.getRange("Sheet1", r1, c, r2, c)).cells;
    const out = [];
    for (let r = r1; r <= r2; r++) out.push((cellAt(cells, r, c) || { display: "" }).display);
    return out;
  };

  check("M4 setFreeze in sheetMeta and after save and open", () => {
    ok(wb.newWorkbook());
    assert.deepEqual(ok(wb.sheetMeta("Sheet1")).freeze, { rows: 0, cols: 0 });
    let r = ok(wb.setFreeze("Sheet1", 2, 1));
    assertHistory(r.history);
    assert.equal(r.history.undoLabel, "Freeze panes");
    assert.deepEqual(ok(wb.sheetMeta("Sheet1")).freeze, { rows: 2, cols: 1 });
    const saved = ok(wb.save());
    ok(wb.open(saved.data));
    assert.deepEqual(ok(wb.sheetMeta("Sheet1")).freeze, { rows: 2, cols: 1 });
    // A structural edit moves the freeze line; undo moves it back.
    ok(wb.insertRows("Sheet1", 1, 1));
    assert.deepEqual(ok(wb.sheetMeta("Sheet1")).freeze, { rows: 3, cols: 1 });
    r = ok(wb.undo());
    assert.deepEqual(ok(wb.sheetMeta("Sheet1")).freeze, { rows: 2, cols: 1 });
    ok(wb.setFreeze("Sheet1", 0, 0));
    r = ok(wb.undo());
    assert.equal(r.label, "Freeze panes");
    assert.equal(r.select, null);
    assert.deepEqual(ok(wb.sheetMeta("Sheet1")).freeze, { rows: 2, cols: 1 });
    fails(wb.setFreeze("Sheet1", -1, 0), /out of range/);
    fails(wb.setFreeze("Sheet1", 1));
    fails(wb.setFreeze("Nope", 1, 1), /not found/);
  });

  check("M4 sortRange", () => {
    ok(wb.newWorkbook());
    ok(wb.setCells("Sheet1", [
      { row: 1, col: 1, input: "Name" }, { row: 1, col: 2, input: "Qty" }, { row: 1, col: 3, input: "Double" },
      { row: 2, col: 1, input: "pear" }, { row: 2, col: 2, input: "30" }, { row: 2, col: 3, input: "=B2*2" },
      { row: 3, col: 1, input: "apple" }, { row: 3, col: 2, input: "10" }, { row: 3, col: 3, input: "=B3*2" },
      { row: 4, col: 1, input: "fig" }, { row: 4, col: 2, input: "20" }, { row: 4, col: 3, input: "=B4*2" },
    ]));
    assert.deepEqual(ok(wb.currentRegion("Sheet1", 3, 2)), { ok: true, range: R(1, 1, 4, 3), header: true });
    let r = ok(wb.sortRange("Sheet1", R(1, 1, 4, 3), [{ col: 2 }], true));
    assertHistory(r.history);
    assert.equal(r.history.undoLabel, "Sort");
    assert.deepEqual(r.range, R(1, 1, 4, 3));
    assert.ok(r.changed > 0);
    assert.deepEqual(col(1, 1, 4), ["Name", "apple", "fig", "pear"]);
    assert.deepEqual(col(3, 1, 4), ["Double", "20", "40", "60"]);
    assert.equal(cellAt(ok(wb.getRange("Sheet1", 2, 3, 2, 3)).cells, 2, 3).input, "=B2*2");
    r = ok(wb.sortRange("Sheet1", R(1, 1, 4, 3), [{ col: 1, desc: true }], true));
    assert.deepEqual(col(1, 1, 4), ["Name", "pear", "fig", "apple"]);
    r = ok(wb.undo());
    assert.equal(r.label, "Sort");
    assert.deepEqual(col(1, 1, 4), ["Name", "apple", "fig", "pear"]);
    const depth = ok(wb.history()).history.depth;
    fails(wb.sortRange("Sheet1", R(1, 1, 4, 3), [], true), /no sort key/);
    fails(wb.sortRange("Sheet1", R(1, 1, 4, 3), [{ col: 9 }], true), /not in the range/);
    fails(wb.sortRange("Sheet1", R(1, 1, 4, 3), { col: 1 }, true), /array/);
    fails(wb.sortRange("Sheet1", R(1, 1, 4, 3), [{ col: 1, order: "asc" }], true));
    fails(wb.sortRange("Sheet1", R(1, 1, 4, 3), [{ col: 1 }]));
    fails(wb.sortRange("Sheet1", R(1, 1, 4, 3), [{ col: 1 }], "yes"));
    assert.equal(ok(wb.history()).history.depth, depth);
  });

  check("M4 find", () => {
    // A2 apple, A3 fig, A4 pear; C2:C4 formulas.
    let r = ok(wb.find("Sheet1", "P"));
    assert.deepEqual(r, { ok: true, found: true, row: 2, col: 1, count: 2, wrapped: false });
    r = ok(wb.find("Sheet1", "p", { from: { row: 2, col: 1 } }));
    assert.deepEqual(r, { ok: true, found: true, row: 4, col: 1, count: 2, wrapped: false });
    r = ok(wb.find("Sheet1", "p", { from: { row: 4, col: 1 } }));
    assert.equal(r.wrapped, true);
    assert.equal(r.row, 2);
    r = ok(wb.find("Sheet1", "p", { from: { row: 2, col: 1 }, backward: true }));
    assert.deepEqual([r.row, r.wrapped], [4, true]);
    assert.equal(ok(wb.find("Sheet1", "P", { matchCase: true })).found, false);
    assert.equal(ok(wb.find("Sheet1", "fig", { wholeCell: true })).row, 3);
    assert.equal(ok(wb.find("Sheet1", "B3*", {})).col, 3);
    assert.equal(ok(wb.find("Sheet1", "40", { lookIn: "display" })).col, 3);
    assert.equal(ok(wb.find("Sheet1", "B3*", { lookIn: "display" })).found, false);
    assert.deepEqual(ok(wb.find("Sheet1", "zebra", null)), { ok: true, found: false, row: 0, col: 0, count: 0, wrapped: false });
    fails(wb.find("Sheet1", ""), /empty/);
    fails(wb.find("Sheet1", "x", { regex: true }));
    fails(wb.find("Sheet1", "x", { lookIn: "formula" }), /lookIn/);
    fails(wb.find("Sheet1", "x", "opts"));
    fails(wb.find("Sheet1", 5));
    fails(wb.find("Nope", "x"), /not found/);
  });

  check("M4 replace and replaceAll", () => {
    const depth = ok(wb.history()).history.depth;
    let r = ok(wb.replace("Sheet1", 2, 1, "apple", "plum"));
    assertHistory(r.history);
    assert.equal(r.replaced, true);
    assert.equal(r.history.undoLabel, "Replace");
    assert.deepEqual(col(1, 2, 2), ["plum"]);
    r = ok(wb.replace("Sheet1", 2, 1, "zebra", "x"));
    assert.equal(r.replaced, false);
    assert.equal(r.history.depth, depth + 1);
    // A replace in a formula keeps the formula.
    r = ok(wb.replace("Sheet1", 2, 3, "*2", "*3", { matchCase: true }));
    assert.equal(cellAt(ok(wb.getRange("Sheet1", 2, 3, 2, 3)).cells, 2, 3).input, "=B2*3");
    assert.deepEqual(col(3, 2, 2), ["30"]);

    r = ok(wb.replaceAll("Sheet1", "0", "5"));
    assert.equal(r.history.undoLabel, "Replace all");
    assert.equal(r.replaced, 3);
    assert.equal(r.skipped, 0);
    assert.deepEqual(col(2, 2, 4), ["15", "25", "35"]);
    r = ok(wb.undo());
    assert.equal(r.label, "Replace all");
    assert.deepEqual(r.select, R(2, 2, 4, 2));
    assert.deepEqual(col(2, 2, 4), ["10", "20", "30"]);
    r = ok(wb.replaceAll("Sheet1", "zebra", "x", { wholeCell: true }));
    assert.equal(r.replaced, 0);
    fails(wb.replace("Sheet1", 0, 1, "a", "b"), /out of range/);
    fails(wb.replace("Sheet1", 1, 1, "", "b"), /empty/);
    fails(wb.replace("Sheet1", 1, 1, "a"));
    fails(wb.replaceAll("Sheet1", "", "b"), /empty/);
    fails(wb.replaceAll("Sheet1", "a", 5));
    fails(wb.replaceAll("Nope", "a", "b"), /not found/);
  });
}

// ---------------------------------------------------------------------------
// Number formats: format codes, the format of a cell, the preview, and the
// codes of the "Format cells" dialog (static/js/numfmt.js).
// ---------------------------------------------------------------------------

function checksFormat(wb, numfmt) {
  check("format: each function exists", () => {
    for (const n of ["cellFormat", "formatPreview"]) assert.equal(typeof wb[n], "function", `${n} is missing`);
  });

  check("setStyle takes a format code; cellFormat gives it back", () => {
    ok(wb.newWorkbook());
    ok(wb.setCells("Sheet1", [
      { row: 1, col: 1, input: "-1234.567" }, { row: 2, col: 1, input: "45730.5" }, { row: 3, col: 1, input: "7" },
    ]));
    assert.equal(ok(wb.cellFormat("Sheet1", 1, 1)).code, "General");
    assert.equal(ok(wb.cellFormat("Sheet1", 99, 99)).code, "General");

    const code = '"€"#,##0.00;("€"#,##0.00)';
    let r = ok(wb.setStyle("Sheet1", R(1, 1, 1, 1), { numFmtCode: code }));
    assertHistory(r.history);
    assert.equal(r.history.undoLabel, "Format");
    assert.equal(r.changed, 1);
    ok(wb.setStyle("Sheet1", R(2, 1, 2, 1), { numFmtCode: "yyyy-mm-dd" }));
    ok(wb.setStyle("Sheet1", R(3, 1, 3, 1), { numFmtCode: '"$"#,##0.00' }));
    const cells = ok(wb.getRange("Sheet1", 1, 1, 3, 1)).cells;
    assert.equal(cellAt(cells, 1, 1).display, "(€1,234.57)");
    assert.equal(cellAt(cells, 1, 1).style.numFmt, "custom");
    assert.equal(cellAt(cells, 2, 1).display, "2025-03-14");
    assert.equal(cellAt(cells, 3, 1).style.numFmt, "currency", "the code of a preset gives the preset");
    assert.equal(ok(wb.cellFormat("Sheet1", 1, 1)).code, code);

    // The code is in the saved file.
    const data = ok(wb.save()).data;
    ok(wb.open(data));
    assert.equal(ok(wb.cellFormat("Sheet1", 1, 1)).code, code);
    assert.equal(cellAt(ok(wb.getRange("Sheet1", 1, 1, 1, 1)).cells, 1, 1).display, "(€1,234.57)");

    r = ok(wb.setStyle("Sheet1", R(1, 1, 1, 1), { numFmtCode: "General" }));
    assert.equal(ok(wb.cellFormat("Sheet1", 1, 1)).code, "General");
    ok(wb.undo());
    assert.equal(ok(wb.cellFormat("Sheet1", 1, 1)).code, code);

    const depth = ok(wb.history()).history.depth;
    fails(wb.setStyle("Sheet1", R(1, 1, 1, 1), { numFmtCode: "abc" }), /not valid/);
    fails(wb.setStyle("Sheet1", R(1, 1, 1, 1), { numFmtCode: "" }), /empty/);
    fails(wb.setStyle("Sheet1", R(1, 1, 1, 1), { numFmtCode: 5 }));
    fails(wb.setStyle("Sheet1", R(1, 1, 1, 1), { numFmtCode: "0.00", numFmt: "number" }), /numFmt/);
    fails(wb.cellFormat("Nope", 1, 1), /not found/);
    fails(wb.cellFormat("Sheet1", 0, 1));
    fails(wb.cellFormat("Sheet1"));
    assert.equal(ok(wb.history()).history.depth, depth, "a failure makes no undo step");
  });

  check("formatPreview formats the number of a cell, or a sample value", () => {
    ok(wb.newWorkbook());
    ok(wb.setCells("Sheet1", [{ row: 1, col: 1, input: "=2.5*2" }, { row: 2, col: 1, input: "pen" }]));
    assert.deepEqual(ok(wb.formatPreview("0.000", "Sheet1", 1, 1)), { ok: true, display: "5.000", sample: false });
    assert.deepEqual(ok(wb.formatPreview("0.0", "Sheet1", 2, 1)), { ok: true, display: "1234.6", sample: true });
    assert.deepEqual(ok(wb.formatPreview("0.0%")), { ok: true, display: "12.3%", sample: true });
    assert.equal(ok(wb.formatPreview("mmmm d, yyyy", null)).display, "March 14, 2025");
    assert.equal(ok(wb.formatPreview("General", undefined)).display, "1234.567");
    fails(wb.formatPreview("abc"), /not valid/);
    fails(wb.formatPreview(""), /empty/);
    fails(wb.formatPreview());
    fails(wb.formatPreview(5));
    fails(wb.formatPreview("0", "Nope", 1, 1), /not found/);
    fails(wb.formatPreview("0", "Sheet1", 0, 1));
    fails(wb.formatPreview("0", "Sheet1"));
    assert.equal(ok(wb.history()).history.depth, 1, "a preview makes no undo step");
  });

  check("a cell with the Text format keeps a number as text", () => {
    ok(wb.newWorkbook());
    ok(wb.setStyle("Sheet1", R(1, 1, 3, 1), { numFmtCode: "@" }));
    assert.equal(ok(wb.cellFormat("Sheet1", 2, 1)).code, "@");
    ok(wb.setCells("Sheet1", [{ row: 1, col: 1, input: "007" }, { row: 2, col: 1, input: "=1+2" }, { row: 3, col: 2, input: "007" }]));
    const cells = ok(wb.getRange("Sheet1", 1, 1, 3, 2)).cells;
    assert.equal(cellAt(cells, 1, 1).type, "string");
    assert.equal(cellAt(cells, 1, 1).display, "007");
    assert.equal(cellAt(cells, 2, 1).display, "3", "a formula is a formula");
    assert.equal(cellAt(cells, 3, 2).type, "number", "a cell with the general format");
  });

  // Each format code that the dialog can make: parseCode gives the settings
  // back, and the engine accepts the code.
  check("the codes of the Format cells dialog are valid for the engine", () => {
    const specs = [];
    for (const [category] of numfmt.CATEGORIES) {
      if (category === "custom") continue;
      const base = { ...numfmt.DEFAULTS, category };
      if (category === "date") {
        for (const date of numfmt.DATE_CODES) specs.push({ ...base, date });
      } else if (category === "time") {
        for (const time of numfmt.TIME_CODES) specs.push({ ...base, time });
      } else if (category === "general" || category === "text") {
        specs.push(base);
      } else {
        for (const decimals of [0, 1, 2, numfmt.MAX_DECIMALS]) {
          if (category === "percent" || category === "scientific") {
            specs.push({ ...base, decimals });
            continue;
          }
          for (const negative of ["minus", "parens"]) {
            if (category === "number") {
              for (const separator of [true, false]) specs.push({ ...base, decimals, negative, separator });
            } else {
              for (const symbol of numfmt.SYMBOLS) specs.push({ ...base, decimals, negative, symbol });
            }
          }
        }
      }
    }
    assert.equal(specs.length, 80);
    ok(wb.newWorkbook());
    for (const spec of specs) {
      const code = numfmt.buildCode(spec);
      assert.deepEqual(numfmt.parseCode(code), spec, `parseCode(${code})`);
      const p = ok(wb.formatPreview(code));
      assert.ok(p.display.length > 0, `${code} gives no text`);
      ok(wb.setStyle("Sheet1", R(1, 1, 1, 1), { numFmtCode: code }));
      assert.deepEqual(numfmt.parseCode(ok(wb.cellFormat("Sheet1", 1, 1)).code), spec, `cellFormat after ${code}`);
    }

    const show = (spec, value) => {
      ok(wb.setCell("Sheet1", 2, 1, value));
      return ok(wb.formatPreview(numfmt.buildCode({ ...numfmt.DEFAULTS, ...spec }), "Sheet1", 2, 1)).display;
    };
    assert.equal(show({ category: "number" }, "-1234.567"), "-1,234.57");
    assert.equal(show({ category: "number", separator: false, decimals: 0, negative: "parens" }, "-1234.567"), "(1235)");
    assert.equal(show({ category: "currency" }, "1234.5"), "$1,234.50");
    assert.equal(show({ category: "currency", symbol: "£", decimals: 0, negative: "parens" }, "-20"), "(£20)");
    assert.equal(show({ category: "percent", decimals: 1 }, "0.075"), "7.5%");
    assert.equal(show({ category: "scientific" }, "1234.5"), "1.23E+03");
    assert.equal(show({ category: "date", date: "yyyy-mm-dd" }, "45730.5"), "2025-03-14");
    assert.equal(show({ category: "time", time: "h:mm AM/PM" }, "45730.5"), "12:00 PM");

    // A code that the dialog cannot make is a custom code.
    for (const code of ['0.00" kg"', "[$-409]d-mmm-yyyy", "#,##0.00;[Red]-#,##0.00", '"CHF"#,##0.00', "0." + "0".repeat(11)]) {
      const spec = numfmt.parseCode(code);
      assert.equal(spec.category, "custom", code);
      assert.equal(numfmt.buildCode(spec), code);
    }
    assert.equal(numfmt.parseCode("").category, "general");
    assert.equal(numfmt.parseCode("GENERAL").category, "general");
  });
}

// ---------------------------------------------------------------------------
// Import of CSV text.
// ---------------------------------------------------------------------------

function checksImport(wb) {
  check("import: each function exists", () => {
    for (const n of ["importCSV", "importCSVSheet"]) assert.equal(typeof wb[n], "function", `${n} is missing`);
  });

  check("importCSV writes the fields at a cell as one undo step", () => {
    ok(wb.newWorkbook());
    ok(wb.setCell("Sheet1", 3, 3, "old"));
    const r = ok(wb.importCSV("Sheet1", 2, 2, "name,qty\r\n\"pen, blue\",\r\n02134,=1+2\r\n"));
    assertHistory(r.history);
    assert.equal(r.history.undoLabel, "Import");
    assert.equal(r.history.depth, 2);
    assert.equal(r.sheet, "Sheet1");
    assert.deepEqual(r.range, R(2, 2, 4, 3));
    assert.equal(r.changed, 6);
    assert.equal(r.skipped, 0);
    assert.equal(r.clipped, false);
    assert.equal(r.delimiter, ",");
    assert.deepEqual(r.sheets.map((s) => s.name), ["Sheet1"]);
    const cells = ok(wb.getRange("Sheet1", 1, 1, 5, 5)).cells;
    assert.equal(cellAt(cells, 3, 2).display, "pen, blue");
    assert.equal(cellAt(cells, 3, 3), undefined, "an empty field clears its cell");
    assert.equal(cellAt(cells, 4, 2).type, "string", "a number with leading zeros stays text");
    assert.equal(cellAt(cells, 4, 3).display, "3");
    ok(wb.undo());
    assert.equal(cellAt(ok(wb.getRange("Sheet1", 1, 1, 5, 5)).cells, 3, 3).display, "old");
  });

  check("importCSV reads the options and rejects bad arguments", () => {
    ok(wb.newWorkbook());
    let r = ok(wb.importCSV("Sheet1", 1, 1, "a,b;c", { delimiter: ";" }));
    assert.equal(r.delimiter, ";");
    assert.deepEqual(r.range, R(1, 1, 1, 2));
    r = ok(wb.importCSV("Sheet1", 1, 1, "a\tb", null));
    assert.equal(r.delimiter, "\t");
    ok(wb.importCSV("Sheet1", 1, 1, "a", undefined));
    ok(wb.importCSV("Sheet1", 1, 1, "a", {}));
    const depth = ok(wb.history()).history.depth;
    fails(wb.importCSV("Sheet1", 1, 1, "a,b", { delimiter: "x" }), /delimiter/);
    fails(wb.importCSV("Sheet1", 1, 1, "a,b", { separator: "," }), /opts/);
    fails(wb.importCSV("Sheet1", 1, 1, "a,b", [","]), /object/);
    fails(wb.importCSV("Sheet1", 1, 1, "a,b", ","), /object/);
    fails(wb.importCSV("Sheet1", 1, 1, ""), /no data/);
    fails(wb.importCSV("Sheet1", 1, 1, 5));
    fails(wb.importCSV("Sheet1", 0, 1, "a"));
    fails(wb.importCSV("Sheet1", 1.5, 1, "a"));
    fails(wb.importCSV("Nope", 1, 1, "a"), /not found/);
    fails(wb.importCSV("Sheet1", 1, 1));
    assert.equal(ok(wb.history()).history.depth, depth, "a failure makes no undo step");
  });

  check("importCSVSheet adds a sheet with the data as one undo step", () => {
    ok(wb.newWorkbook());
    let r = ok(wb.importCSVSheet("sales: 2024", "item;qty\npen;2\nink;3\n"));
    assertHistory(r.history);
    assert.equal(r.history.undoLabel, "Import");
    assert.equal(r.history.depth, 1);
    assert.equal(r.sheet, "sales_ 2024");
    assert.deepEqual(r.sheets.map((s) => s.name), ["Sheet1", "sales_ 2024"]);
    assert.deepEqual(r.range, R(1, 1, 3, 2));
    assert.equal(r.changed, 6);
    assert.equal(r.skipped, 0);
    assert.equal(r.clipped, false);
    assert.equal(r.delimiter, ";");
    assert.equal(cellAt(ok(wb.getRange(r.sheet, 1, 1, 3, 2)).cells, 3, 2).type, "number");

    // A name that a sheet has gets a number.
    assert.equal(ok(wb.importCSVSheet("SHEET1", "a", { delimiter: "," })).sheet, "SHEET1 (2)");

    let h = ok(wb.undo());
    assert.equal(h.label, "Import");
    h = ok(wb.undo());
    assert.deepEqual(h.sheets.map((s) => s.name), ["Sheet1"]);
    assert.equal(h.sheet, "Sheet1");
    assert.equal(h.select, null);
    h = ok(wb.redo());
    assert.equal(h.sheet, "sales_ 2024");
    assert.equal(cellAt(ok(wb.getRange(h.sheet, 1, 1, 3, 2)).cells, 2, 1).display, "pen");

    // The sheet is in the saved file.
    const data = ok(wb.save()).data;
    assert.deepEqual(ok(wb.open(data)).sheets.map((s) => s.name), ["Sheet1", "sales_ 2024"]);

    fails(wb.importCSVSheet("x", "\n\n"), /no data/);
    fails(wb.importCSVSheet("x", "a", { delimiter: "" + 5 }), /delimiter/);
    fails(wb.importCSVSheet(5, "a"));
    fails(wb.importCSVSheet("x"));
    assert.equal(ok(wb.sheets()).sheets.length, 2, "a failure adds no sheet");
  });
}

// ---------------------------------------------------------------------------
// Timing (information only, not a gate).
// ---------------------------------------------------------------------------

function timingImport(wb) {
  ok(wb.newWorkbook());
  const rows = 20000;
  const lines = ["id,name,qty,price,note"];
  for (let i = 1; i <= rows; i++) lines.push(`${i},item ${i},${i % 17},${(i * 1.25).toFixed(2)},"note, ${i}"`);
  const text = lines.join("\n");
  const start = performance.now();
  const r = ok(wb.importCSVSheet("big", text));
  const ms = performance.now() - start;
  console.log(`info importCSVSheet of ${r.changed} cells (${(text.length / 1e6).toFixed(1)} MB): ${ms.toFixed(0)} ms`);
}

function timingFormulaContext(wb) {
	const text = '=IF(SUMIFS(Sales!$C:$C,Sales!$A:$A,$A2,Sales!$B:$B,">="&B$1)>0,VLOOKUP($A2,Data!$A$1:$D$100,3,FALSE),SU';
	const n = 5000;
	const start = performance.now();
	for (let i = 0; i < n; i++) wb.formulaContext(text, text.length);
	const ms = performance.now() - start;
	console.log(`info ${n} formulaContext calls (${text.length} characters): ${ms.toFixed(0)} ms (${(ms / n).toFixed(3)} ms each)`);
}

function timing(wb) {
  ok(wb.newWorkbook());
  const n = 2000;
  const start = performance.now();
  for (let i = 1; i <= n; i++) {
    wb.setCell("Sheet1", i, 1, String(i));
    wb.getRange("Sheet1", 1, 1, 40, 20);
  }
  const ms = performance.now() - start;
  console.log(`info ${n} setCell + getRange pairs: ${ms.toFixed(0)} ms (${(ms / n).toFixed(2)} ms each)`);
}

// ---------------------------------------------------------------------------

// checksEngine checks the loader (static/js/engine.js) and the sessions.
function checksEngine(engine, globalsBefore) {
  check("engine has a version, the function names and createSession", () => {
    assert.equal(typeof engine.version, "string");
    assert.ok(engine.version.length > 0);
    assert.ok(Array.isArray(engine.functions));
    assert.ok(engine.functions.includes("getRange"));
    assert.equal(typeof engine.createSession, "function");
    assert.ok(engine.exited instanceof Promise);
  });

  check("the loader leaves no name on the global object but fs", () => {
    const added = Object.getOwnPropertyNames(globalThis).filter((name) => !globalsBefore.has(name));
    assert.deepEqual(added, ["fs"]);
    assert.equal(globalThis.werkbook, undefined);
    assert.equal(globalThis.Go, undefined);
  });

  check("a session has each function of the engine, and close", () => {
    const s = engine.createSession();
    for (const n of engine.functions) assert.equal(typeof s[n], "function", `${n} is missing`);
    assert.equal(typeof s.close, "function");
    assert.equal(ok(s.version()).version, engine.version);
    s.close();
  });

  check("sessions do not share a workbook, a history or a clipboard", () => {
    const a = engine.createSession();
    const b = engine.createSession();
    ok(a.newWorkbook());
    ok(b.newWorkbook());
    ok(a.setCell("Sheet1", 1, 1, "in a"));
    ok(a.addSheet("Only in a"));
    assert.deepEqual(ok(b.getRange("Sheet1", 1, 1, 5, 5)).cells, []);
    assert.deepEqual(ok(b.sheets()).sheets.map((sh) => sh.name), ["Sheet1"]);
    assert.equal(ok(a.history()).history.canUndo, true);
    assert.equal(ok(b.history()).history.canUndo, false);
    fails(b.undo(), /nothing to undo/);
    // A copy in one session is not the internal clipboard of the other.
    const copied = ok(a.copy("Sheet1", R(1, 1, 1, 1), false));
    const pasted = ok(b.paste("Sheet1", R(2, 2, 2, 2), copied.text, copied.id));
    assert.equal(pasted.mode, "text");
    assert.equal(cellAt(ok(b.getRange("Sheet1", 1, 1, 5, 5)).cells, 2, 2).input, "in a");
    assert.equal(ok(a.getRange("Sheet1", 2, 2, 2, 2)).cells.length, 0);
    a.close();
    b.close();
  });

  check("a closed session gives errors and does not throw, and the others work", () => {
    const a = engine.createSession();
    const b = engine.createSession();
    ok(a.newWorkbook());
    ok(b.newWorkbook());
    a.close();
    fails(a.sheets(), /session is closed/);
    fails(a.setCell("Sheet1", 1, 1, "x"), /session is closed/);
    fails(a.save(), /session is closed/);
    a.close(); // a second close is not an error
    ok(b.setCell("Sheet1", 1, 1, "x"));
    b.close();
  });
}

function run(engine, globalsBefore) {
  checksEngine(engine, globalsBefore);
  const wb = engine.createSession();
  checksS0(wb);
  // A milestone runs when its first function is in the module, so that the
  // script is valid at each step of the stage. A milestone that is partly
  // built fails at its first missing function.
  if (typeof wb.history === "function") checksM1(wb);
  else console.log("skip M1 (history is not in the module)");
  // Milestone 2 is delivered in three groups.
  if (typeof wb.functions === "function") checksM2Formula(wb);
  else console.log("skip M2 formula help (functions is not in the module)");
  if (typeof wb.setColWidth === "function") checksM2Layout(wb);
  else console.log("skip M2 layout (setColWidth is not in the module)");
  if (typeof wb.findEdge === "function") checksM2Navigation(wb);
  else console.log("skip M2 navigation (findEdge is not in the module)");
  if (typeof wb.spillRange === "function") checksSpill(wb);
  else console.log("skip spill references (spillRange is not in the module)");
  // Milestone 3 is delivered in two groups.
  if (typeof wb.insertRows === "function") checksM3Structure(wb);
  else console.log("skip M3 structure (insertRows is not in the module)");
  if (typeof wb.setStyle === "function") checksM3Style(wb);
  else console.log("skip M3 format (setStyle is not in the module)");
  if (typeof wb.setFreeze === "function") checksM4(wb);
  else console.log("skip M4 (setFreeze is not in the module)");
  if (typeof wb.setChart === "function") checksCharts(wb);
  else console.log("skip chart edits (setChart is not in the module)");
  if (typeof wb.cellFormat === "function") checksFormat(wb, numfmt);
  else console.log("skip number formats (cellFormat is not in the module)");
  if (typeof wb.importCSV === "function") checksImport(wb);
  else console.log("skip import (importCSV is not in the module)");
  if (typeof wb.formulaContext === "function") timingFormulaContext(wb);
  if (typeof wb.importCSVSheet === "function") timingImport(wb);
  timing(wb);
  console.log(`ALL OK (${count} checks)`);
}

// numfmt.js is a module of the UI with no import and no use of the DOM. A
// data URL loads it as an ES module in each version of Node.
const numfmt = await import(
  `data:text/javascript;base64,${fs.readFileSync(path.join(dir, "js/numfmt.js")).toString("base64")}`
);

// The loader is the module that the editor uses. Node cannot fetch a file,
// so the bytes of the module go to the loader.
const globalsBefore = new Set(Object.getOwnPropertyNames(globalThis));
const { loadEngine } = await import(pathToFileURL(path.join(dir, "js/engine.js")).href);
let engine;
try {
  engine = await loadEngine({ wasm: fs.readFileSync(path.join(dir, "werkbook.wasm")) });
} catch (err) {
  console.log(`FAIL loadEngine: ${err && err.message ? err.message : err}`);
  process.exit(1);
}
try {
  run(engine, globalsBefore);
} catch (err) {
  console.log("FAIL", err);
  process.exit(1);
}
clearTimeout(timer);
process.exit(0);
