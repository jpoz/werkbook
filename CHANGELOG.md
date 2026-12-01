# Changelog

## Unreleased

### Behavior changes of methods that exist

Callers of these three methods can see a different result than before.

- **`Sheet.RemoveRow(row)` now adjusts the workbook, and can fail.**
  - Before: it moved the cells and the merged ranges of the sheet. Formulas,
    defined names and tables kept their old text, so a formula such as
    `SUM(A1:A6)` read different cells after the call. It returned an error
    only for a row out of range.
  - Now: it is `DeleteRows(row, 1)`. Formulas in all sheets, defined names,
    tables, spill ranges and the frozen pane follow the cells. A reference to
    a cell of the removed row becomes `#REF!`.
  - New errors, with no change to the workbook: the row is the header row of
    a table (and the table is not removed as a whole), or the row is the only
    data row of a table.
- **`Sheet.SetColumnWidth(col, 0)` now removes the custom width.**
  - Before: the width 0 was stored and written to the file as a `<col>` with
    `width="0"`, which is a hidden-looking column.
  - Now: a width of zero or less removes the entry. The column has the
    default width, `GetColumnWidth` returns 0 for it, and no `<col>` element
    is written. To hide a column, a width of 0 is not a way any more.
- **`Sheet.SetRowHeight(row, 0)` now removes the custom height.**
  - Before: it made an empty row with height 0 if the row did not exist, so
    `MaxRow` could grow from a call that set no height.
  - Now: a height of zero or less removes the custom height, makes no row,
    and removes a row that has no cells and is not hidden.

### API

- **Insert and delete of rows and columns**: `Sheet.InsertRows`,
  `Sheet.DeleteRows`, `Sheet.InsertCols` and `Sheet.DeleteCols`. Formulas in
  all sheets, defined names, merged ranges, tables, spill ranges, row heights,
  column widths and the frozen pane follow the cells, with the rules of Excel
  (a range grows when rows are inserted in it, a reference to deleted cells
  becomes `#REF!`; a structured reference to a deleted table column becomes
  `#REF!` too). Each call returns a `*StructuralUndo` that restores the
  state from before the edit. `StructuralUndo.Undo` returns an error, and
  changes nothing, when the workbook changed after the edit; `File.ChangeMark`
  and `File.RestoreChangeMark` are for a caller that keeps an undo history
  and reverses later changes itself. All checks run before the first change,
  so an error leaves the workbook unchanged. The passthrough XML of a sheet
  (conditional formats, data validation, hyperlinks) is not adjusted;
  `Sheet.PassthroughElementNames` lists the kinds that a sheet has. The
  drawing part of a sheet is adjusted (see the charts of an opened file
  below).
- **Charts**: `Sheet.AddChart` puts a chart on a sheet, and `Sheet.Charts`
  lists the charts that `AddChart` made. The kinds are `ChartColumn`,
  `ChartBar`, `ChartLine`, `ChartPie` and `ChartScatter`, with a title, axis
  titles, a legend position, a top left cell and a size. A series refers to
  one row or one column of cells for its values, its categories and its
  name. The chart part has the cell values at save time as cached values, so
  the chart shows in applications that do not calculate. Series references
  and chart positions follow `InsertRows`, `DeleteRows`, `InsertCols`,
  `DeleteCols` (with undo), `SetSheetName` and `CopySheet`. `Sheet.Charts`
  also reads the charts of an opened file for display, and
  `Sheet.ChartData` gives the data of the series of a chart from the current
  cell values (or from the cache of the file, for a reference that has no
  cells in the workbook). Limits of this stage: the charts of an opened file
  are written back unchanged unless `SetChart`, `RemoveChart` or a
  structural edit or sheet rename changes them (see below), and `AddChart`
  returns
  `ErrSheetHasDrawing` for a sheet of an opened file that has a drawing part
  (charts, images or shapes).
- **Web editor**: the editor shows the charts of a sheet (column, bar, line,
  pie and scatter) and draws them again after each edit. A click on a chart
  selects it and opens a panel with its settings: type, title, axis titles,
  legend, position, size, and the name, the categories and the values of
  each series. Each change is one undo step (`setChart`). Delete, or the
  button of the panel, removes the chart (`removeChart`). The mouse moves
  the selected chart and changes its size with the eight handles of its
  border: the top left corner goes to the nearest cell corner, and one drag
  is one undo step. For a chart of an opened file the type and the number
  of series cannot change. See "Contract additions: charts" in
  `web/README.md`.
  The start screen has six example workbooks that open with one click
  (`examples`, `openExample`). `make web-run` now builds `werkbook.wasm`
  again when a Go file changes and reloads the open pages when a static
  file changes (server flag `-watch`, with `-dev`).
  The editor keeps the workbook and the view of each tab in the browser
  (IndexedDB and `sessionStorage`), so a load of the page shows them again:
  a reload by the user, the reload of `make web-run`, or a new visit. The
  undo history is not kept. See "Local state" in `web/README.md`.
  The editor imports a CSV file into the open workbook: the button "Import
  CSV" next to the sheet tabs, or a drop of the file on the editor. The data
  goes to a new sheet, or to the sheet on screen from the first cell of the
  selection. One import is one undo step (`importCSVSheet`, `importCSV`).
  The separator (comma, semicolon, tab or vertical bar) is found from the
  text. See "Contract additions: import" in `web/README.md`.
  The editor has a "Format cells" dialog for the number format of the
  selection: number, currency, percent, scientific, date, time, text, or a
  custom format code, with decimal places, the currency symbol and the form
  of negative numbers. It opens from the context menu of the cells, from
  Ctrl+1 and from "More formats…" of the toolbar, and shows the value of
  the active cell with the format. `setStyle` takes a format code
  (`numFmtCode`); `cellFormat` and `formatPreview` are new. A cell with the
  Text format keeps a number that the user types as text. See "Contract
  additions: number formats" in `web/README.md`.
  Ctrl+K (Cmd+K on a Mac) opens a command panel with the commands of the
  editor: file commands (import a CSV file, download), formats, sort,
  freeze, rows and columns, and sheets. The user types a part of a command
  name and runs it with Enter. See "Command panel" in `web/README.md`.
- **Cell snapshots**: `Sheet.SnapshotCell` and `Sheet.RestoreCell` read and
  write the full stored state of one cell (value, formula, formula kind,
  style) through `CellSnapshot`. They are the base for undo and for copy
  operations.
- **Freeze panes**: `Sheet.FreezePanes` and `Sheet.SetFreezePanes`. The
  freeze is read from and written to `<pane state="frozen">` of the first
  sheet view. When the freeze changes, the other sheet views, the selection
  of the active pane and the other parts of the first view are kept.
- **`Sheet.ColumnWidths`** returns all custom column widths.
- **`File.BeginBatchWrite` / `File.EndBatchWrite`**: suspend per-write
  dependent invalidation around bulk data loads. Each `SetValue`/`SetFormula`
  otherwise walks the whole transitive dependent graph, which made loading a
  few hundred rows into a formula-heavy workbook take minutes; batched, the
  same load takes milliseconds. Writes still bump `calcGen`, so formulas
  re-evaluate on the next `Recalculate` or `GetValue` exactly as before.

### OOXML

- **Unparsed OOXML now survives open/save round-trips.** Charts, drawings,
  images, themes and other package parts that werkbook does not parse are
  kept as opaque entries, together with their relationships and content
  types. Unrecognized workbook and worksheet elements (conditional
  formatting, data validations, hyperlinks, sheet views, page setup, and so
  on) and root attributes are re-emitted in schema order. The unmodeled
  parts of `xl/styles.xml` (`dxfs`, `tableStyles`, `colors`, `extLst`) and
  the attributes of `<workbookPr>` are preserved too, so preserved sheet XML
  keeps valid style references. `CopySheet` / `CloneSheetFrom` carry this
  metadata to the new sheet.

- **Chart parts are trees that can change (`ooxml.ChartPart`).** This is the
  base for chart edits; it adds no edit function to `Sheet` yet.
  - `ooxml.ParseChartPart` reads a chart part into a tree that keeps the
    bytes of the source. `ooxml.NewChartPart` makes the part of a new chart.
    A chart that `AddChart` made and a chart of an opened file now have the
    same kind of part.
  - `ChartPart.SetTitle`, `SetAxisTitle`, `SetLegendPos`, `SetSeriesName`,
    `SetSeriesCategories`, `SetSeriesValues` and `SetSeriesCache` change one
    setting. Content that the library does not model (colours, number
    formats, extensions) stays as it is, and a part with one change is the
    source part in all other bytes.
  - `ooxml.SheetChartRefs` lists the chart parts and the anchors of the
    drawing part of a sheet. `ooxml.ChartDef.XML` gives the writer a chart
    part to write as it is.
  - Behavior change: `Sheet.Charts` reads the settings of an added chart from
    its chart part. A title or a series name has no white space at its ends,
    and a pie chart has no axis titles, before a save as after an open.
  - `testdata/charts` has workbooks with charts from other applications
    (LibreOffice at this time); see its `README.md`.
- **Chart edits: `Sheet.SetChart` and `Sheet.RemoveChart`.**
  - `SetChart(index, c)` changes the chart at `index` in `Charts()`. For a
    chart that `AddChart` made, `c` is checked as for `AddChart` and replaces
    the chart. For a chart of an opened file, only the settings that differ
    from `Charts()[index]` are written into its chart part (title, axis
    titles, legend, series names and references); all other content of the
    part stays byte for byte. The cached values of a series whose references
    change are read again from the cells. A change of the type or the
    number of series of a chart of a file returns `ErrChartSettingFixed`. An
    error leaves the chart as it was.
  - A change of `Anchor`, `Width` or `Height` of a chart of an opened file
    is written to the anchor of the chart in the drawing part of the sheet
    (`ooxml.SetSheetChartAnchor`); the other bytes of the drawing stay. The
    anchor keeps its kind: a two-cell anchor gets a second corner for the
    size in pixels, from the sizes of the columns and rows of the sheet. A
    new `Anchor` puts the top left corner at the corner of the cell. A
    drawing part that another sheet also has (after a `CopySheet` in the
    same workbook) is copied for the sheet first, so the chart of the other
    sheet stays. The change returns `ErrChartSettingFixed` for an absolute
    anchor.
  - A chart of an opened file with a two-cell anchor now has the size of
    its cells at each read of `Charts()`: a `SetColumnWidth` or a
    `SetRowHeight` below the chart changes its `Width` or `Height`. Before,
    the chart kept the size of its first read.
  - `RemoveChart(index)` removes a chart. For a chart of an opened file, the
    anchor goes from the drawing part, and the chart part with its style and
    colour parts goes from the file when nothing else refers to it. Other
    drawings of the sheet stay. A drawing part that another sheet also has
    (after a `CopySheet` in the same workbook) is copied for the sheet
    first, so the other sheet keeps the chart.
  - Both return a `*ChartUndo`. `ChartUndo.Undo` restores the chart from
    before the edit; for a chart of an opened file it restores the tree of
    the chart part and the parts that a removal or a change of the anchor
    changed (a copy of a shared drawing part goes again), so the file has
    its old bytes again. As a `StructuralUndo`, it returns an error, and
    changes nothing, when the workbook changed after the edit.
  - `Sheet.ChartFromFile(index)` reports whether a chart is a chart of an
    opened file, which has settings that `SetChart` cannot change.
  - A sheet that shows the same chart part as another sheet (a `CopySheet`
    in the same workbook) now has a `SetChart` of that sheet in its
    `Charts()` at once.
  - `ooxml.RemoveSheetChart` does the removal on the opaque entries, and
    `ooxml.SheetChartRef.DrawingPath` gives the drawing part of a chart.
- **Charts of an opened file follow structural edits and sheet renames.**
  - The series references of the charts of a file follow `InsertRows`,
    `DeleteRows`, `InsertCols`, `DeleteCols` and `SetSheetName`, as the
    references of the charts that `AddChart` made do. The change is written
    into the chart part; its other content stays.
  - The anchors of the drawing part of the edited sheet move as Excel moves
    them: a two-cell anchor moves and sizes with its cells, a two-cell
    anchor with `editAs="oneCell"` and a one-cell anchor move with their top
    left cell, and an `editAs="absolute"` anchor and an absolute anchor stay.
    This is true for all objects of the drawing (charts, images, shapes):
    before this change they stayed at the same row and column numbers while
    the cells moved.
  - A drawing part that another sheet also has (a `CopySheet` in the same
    workbook) is copied for the edited sheet first, so the other sheet does
    not move.
  - `StructuralUndo.Undo` restores the drawing and chart parts.
  - `ooxml.ShiftDrawingAnchors` and `ooxml.SheetDrawingPaths` do the work on
    the parts.
  - The web editor has no warning for drawings and charts at a structural
    edit any more: `sheetMeta.warnings` does not list them.

### Web editor

- **`web` and `cmd/web`**: an in-browser XLSX editor (`web`) and a web server
  for it (`cmd/web`). The library runs in the browser as WebAssembly; the
  server only serves static files, and workbook data does not leave the
  browser. The package `web` embeds the files of the editor
  (`web.Static()`). The editor has undo and redo,
  fill, copy and paste of formulas, function autocomplete with argument
  hints, reference outlines and F4, column and row resize, insert and delete
  of rows and columns, number and cell formats, freeze panes, sort, and find
  and replace. The JavaScript API of the WebAssembly module is in
  `web/README.md`. Build it with `make web`; `make web-smoke` runs the
  contract test in Node.
- **Engine loader**: `web/static/js/engine.js` loads the WebAssembly
  module with `loadEngine()` and gives an engine that makes sessions
  (`engine.createSession()`). Each session has its own workbook, undo
  history and clipboard, and `close()` frees it. The module does not set
  `globalThis.werkbook` and does not call `globalThis.onWerkbookReady` any
  more, and the page does not load `wasm_exec.js` with a `<script>` element:
  the loader imports it and leaves no `Go`, `process` or `path` global. The
  loader has no DOM code, so it runs in Node and with no editor. See
  "JavaScript API contract" in `web/README.md`.

### Formula engine

- **Recalculation is linear in the number of formulas.** Each range read
  scanned all cells of the sheet for its used range, so a recalculation was
  quadratic: a sheet with 8,000 rows of nine numbers and one `SUM` per row
  took 6.5 s and now takes 14 ms. The range results are the same.
- **A reversed range reads the full range** (matches Excel): `SUM(A5:A1)` is
  `SUM(A1:A5)`, and `C1:A3` is `A1:C3`. Before, only the first row or column
  of the range was read.
- **Absolute row ranges**: `$1:$3`, `1:$3`, `$1:3` and `Sheet1!$1:$3` now
  parse and evaluate. Excel writes this form for print titles.
- **Reference rewriting**: `formula.ScanRefs` and `formula.RewriteRefs` find
  and change the references of a formula text and leave all other text byte
  for byte the same. `formula.ShiftRefs` (copy and fill),
  `formula.ApplyStructuralEdit` (insert and delete of rows and columns) and
  `formula.CycleAbsolute` (the F4 cycle) use them. `formula.EditContext`
  describes the caret position in a formula that a user is typing.
- **Function documentation**: `formula.FuncDocs` returns a signature, a
  summary and the argument list for each function; 171 functions have an
  authored record.
- `formula.Token` has an `End` offset.
- **`FILTER` now propagates errors in the `include` argument as a single
  scalar** (matches Excel). Previously the error spilled across the value
  shape, producing an N-row `#VALUE!` grid (e.g. `A2:A41`) and ignoring
  Excel's documented short-circuit behavior. The `if_empty` argument is also
  ignored in this case, with the error winning. Fixes #70.

## v0.11.0

### CLI

- **`wb serve` command**: New NDJSON-over-stdin/stdout interface for stateful,
  long-running workbook sessions. Avoids the per-command cost of opening and
  saving a file, letting external agents perform multiple operations on a
  single in-memory workbook.
- **`--dry-run` / `--validate-only` flags on `create`**: Build workbooks in
  memory without disk I/O so callers can verify complex specifications
  independently of filesystem side effects.
- **Embedded input JSON schemas in `capabilities`**: Capabilities output now
  includes formal JSON schemas for every structured input, giving agents a
  machine-readable contract to validate payloads against.
- **Formula discovery metadata**: Formula listings expose argument counts and
  types so callers can introspect what each function accepts.
- **Typed date/time cell support**: Cell operations accept an optional `type`
  field for `date`, `datetime`, and `time` values. Strings are parsed and
  converted to Excel serials with appropriate default number formats applied,
  preventing Excel from displaying raw serial numbers.
- **Inline typed row values**: Row data elements accept `{type, value, formula,
  style}` objects alongside scalar entries.
- **Duplicate-write detection**: `wb` warns when multiple operations target the
  same cell (e.g. a later row write clobbering an earlier formula).

### Compatibility

- **Cached spill values for dynamic array followers**: Saved files now persist
  cached values for spill follower cells and emit `<f ca="1"/>` tags. Excel
  re-evaluates on load and doesn't need this, but Apple Numbers and other
  consumers that cannot evaluate `_xlfn._xlws.FILTER` and friends now display
  spilled results correctly.

### Formula engine

- **`TRANSPOSE` registered as a dynamic array function**: The engine now
  correctly identifies and spills `TRANSPOSE` results.
- **Date-text operands in criteria**: `COUNTIF` / `SUMIF` / `AVERAGEIF`
  families coerce date-formatted text operands like `">=2026-01-01"` to
  numeric serials before comparison, matching Excel. ISO dash, US slash, and
  ISO slash formats are recognized.
- **`INDEX(range, 0)` implicit intersection**: In non-array context,
  `INDEX(range, 0)` now performs implicit intersection at the formula cell's
  row instead of returning `#VALUE!`.
- **`REGEXEXTRACT` mode 1 layout**: Returns a horizontal `1×n` array instead
  of a vertical `n×1` array, matching Excel.
- **Implicit intersection for range-origin arrays**: Array results that carry
  a range origin now collapse to a single cell correctly when used in
  non-array context (e.g. `INDEX` returning a vector).
- **Argument validation alignment**: `XLOOKUP`, `MATCH`, `TAKE`, and `DROP`
  argument validation matches Excel for omitted parameters and dimension
  constraints.
- **`COUNTA` / `SORT`**: Empty values and errors are processed correctly
  across argument types.

## v0.10.0

### Formula Engine v2

A large internal restructuring of the formula evaluator. Public APIs remain
compatible; the migration separates scalars, computed arrays, and worksheet
references into distinct runtime types so dynamic arrays, spill behavior, and
range semantics can be reasoned about explicitly.

- **`EvalValue` runtime model**: New internal envelope with `EvalScalar`,
  `EvalArray`, `EvalRef`, and `EvalKindError` kinds. Worksheet ranges and
  computed arrays no longer share a single `ValueArray` representation.
- **`RefValue` with bounds and 3D support**: Reference identity is preserved
  through `OFFSET`, `INDIRECT`, and selector functions instead of being
  flattened into anonymous arrays.
- **`ArrayValue` with explicit shape and `SpillClass`**: Replaces broad
  reliance on the legacy `NoSpill` flag with `SpillNone` / `SpillBounded` /
  `SpillUnbounded` / `SpillScalarOnly`.
- **Lazy `Grid` iteration**: Reducers and scans iterate references and arrays
  without eagerly materializing full-column / full-row inputs.
- **Unified `FuncSpec` contracts**: Argument loading, adaptation, and array
  lifting policy live on each function's spec instead of in scattered global
  maps. The old `funcMetaByName` semantic map has been removed; `RegisterWithMeta`
  is now a compatibility shim that produces a `FuncSpec`.
- **`CellEvalOutcome` (raw / display / spill split)**: The workbook layer now
  tracks raw evaluation result, displayed anchor value, and spill plan
  separately, so blocked spills cleanly expose `#SPILL!` while preserving the
  underlying array.
- **Eval-aware criteria & reducer paths**: `COUNTIF` / `SUMIF` / `AVERAGEIF`
  families and `SUM` / `COUNT` / `AVERAGE` / `MIN` / `MAX` consume `EvalValue`
  and `Grid` directly with far less adapter churn.

### New formula functions

- **Regex (3)**: `REGEXTEST`, `REGEXEXTRACT`, `REGEXREPLACE` (Excel 2024).
  Cached pattern compiler, Excel-style `$N` replacement expansion, and
  `instance_num` support. Patterns requiring backreferences/lookarounds (not
  supported by Go's RE2) return `#VALUE!`.

### Features

- **Intersection & union operators**: Space-separated range intersection
  (`A1:C3 B2:D4`) returns the rectangular overlap or `#NULL!`; parenthesized
  union references (`(A1:A2,C1:C2)`) flatten constituent areas.
- **Dynamic range references**: `A1:INDEX(A:A,n)` and similar reference-
  producing function calls are accepted on either side of `:` and built at
  runtime via `OpBuildRange`.
- **LAMBDA improvements**: `CellRef` accepts bare identifiers as parameter
  names (e.g. `running_sum`); `_xlpm.` prefixes are stripped on serialization;
  workbook-level named LAMBDAs can be invoked like functions; `ISOMITTED` is
  supported.
- **Sheet-qualified full-row ranges**: `Sheet1!2:3` and `'venture-dist'!2:3`
  now parse, mirroring the long-supported column-only form.

### Bug fixes

- **Error classification**: `evaluateFormula` no longer collapses every
  failure to `#NAME?`. Parse/compile failures produce `#NAME?`; expansion
  overflow and runtime engine errors produce `#VALUE!`.
- **Quoted sheet names in rewriters**: `ExpandTableRefs`, defined name
  expansion, `r1c1ToA1`, and `INDIRECT`'s sheet-prefix extraction are now
  quote-aware and correctly handle escaped `''` within sheet names.
- **Implicit intersection for mixed operands**: When one operand is a
  range-derived scalar and the other an anonymous array, the anonymous array
  is collapsed to its top-left element, matching Excel.
- **`IFERROR`/`IFNA` under legacy array context**: Nested under
  `SUMPRODUCT`-style array forcers, these apply implicit intersection;
  dynamic-array natives (`FILTER`, `SORT`, `UNIQUE`, …) still lift arrays.
- **`SUMIFS` error propagation**: Errors from referenced cells now propagate
  instead of being silently ignored.
- **`BYCOL`/`BYROW`**: Return `#VALUE!` (not `#CALC!`) when the lambda yields
  an array.
- **Element-wise lifting**: Financial scalar functions `DB`, `DDB`, `SLN`,
  `SYD` are registered as element-wise.

## v0.9.3

### Bug fixes

- **VLOOKUP/HLOOKUP approximate match**: Switched approximate match (`range_lookup=TRUE`) from linear scan to binary search, matching Excel's behavior on sorted data
- **XLOOKUP multi-column return arrays**: Return-array orientation logic now distinguishes row- vs column-oriented lookups, so multi-column returns select the matching column instead of flattening all return values

## v0.9.2

### Bug fixes

- **Tolerate leading `=` in `SetFormula`**: Formulas passed with a leading `=` (as typed in Excel) are now stripped at the public-API boundary. Previously the `=` nested inside the OOXML `<f>` element and saved as a `#NAME?` error cell.

## v0.9.1

### Features

- **Full column/row ranges in defined names**: `ResolveDefinedName` now supports full column (`A:H`) and full row (`2:2`) references, routing through the internal range resolver so dynamic spills and sparse ranges are preserved
- **`WithoutFormulas` open option**: New option on `Open` functions that skips dependency graph construction and formula evaluation for metadata-only reads, speeding up `wb info` and similar workflows
- **Spill array performance**: Precomputed bounds cache replaces O(rows) scans in hot evaluation loops, plus a new spill overlay tracking system that manages array formula spill states without full sheet iteration

### Bug fixes

- **DATEVALUE in FILTER**: DATEVALUE now participates in inherited array context, fixing FILTER operations with full-column DATEVALUE expressions
- **Uncached dynamic array spills**: Dynamic array formulas without cached spill ranges now evaluate on file load so dependent formulas see the spilled results
- **SUMPRODUCT / IF array context**: IF no longer inherits array context from SUMPRODUCT, matching Excel behavior
- **Oversized defined name ranges**: Bounded defined name ranges now reject materialization beyond the range cell count limit instead of risking OOM

## v0.9.0

### Features

- **Shared formula support**: Added shared formula parsing and external reference filtering in OOXML import
- **Dynamic array spill conflict detection**: Detect and handle spill conflicts for dynamic array formulas, matching Excel behavior
- **Spill control for imported formulas**: Dynamic array spill behavior is now preserved through import
- **Check command**: New `wb check` command for validating engine parity against Excel
- **Check config**: Configurable check runs with formula alignment improvements
- **Exported column conversion functions**: `ColumnToIndex` and `IndexToColumn` are now public API

### Bug fixes

- **Formula formatting and math alignment**: Aligned number formatting and math operations with Excel behavior
- **Inherited array context in error wrappers**: Fixed array context propagation through error-handling formula wrappers
- **IF in inherited array context**: IF function now correctly participates in inherited array context

## v0.8.1

- Added MIT license

## v0.8.0

### New formula functions (9 functions)

#### Higher-order array functions (6)
- `MAP`, `REDUCE`, `SCAN`
- `BYROW`, `BYCOL`, `MAKEARRAY`

#### Information functions (3)
- `SHEET`, `SHEETS`, `AREAS`

### Features

- **Dynamic array roundtrip**: Preserve dynamic array metadata (spill ranges, formulas) through read/write cycles
- **Spill array aggregation**: Range-based functions (SUM, AVERAGE, etc.) now correctly include spill array values

### Bug fixes

- **Dynamic array serialization**: Simplified and corrected dynamic array formula serialization in OOXML output
- **RANDARRAY spill handling**: Fixed spill range evaluation for RANDARRAY

### Test coverage

- Added comprehensive tests for 50+ formula functions covering financial, statistical, lookup, text, date, math, and database categories

## v0.7.1

### Security

- **Expansion bomb prevention**: Added size limits to formula range expansion to prevent denial-of-service via crafted spreadsheets

### Bug fixes

- **Array/scalar lifting**: Scalar functions now correctly lift over array arguments, matching Excel behavior
- **Full-column ranges**: Fixed AGGREGATE and other functions handling of full-column ranges (e.g. `A:A`)
- **Range trimming**: Preserved logical bounds when trimming ranges, fixing edge cases where trimmed ranges lost their original dimensions
- **Argument evaluation modes**: Refined how formula function arguments are evaluated, improving correctness for functions that mix scalar and range parameters

### Other

- Added regression tests for whole-column recalculation
- Updated README description

## v0.7.0

### New formula functions (64 functions)

#### Financial functions (25)
- `ACCRINT`, `ACCRINTM`
- `AMORDEGRC`, `AMORLINC`
- `COUPDAYBS`, `COUPDAYS`, `COUPDAYSNC`, `COUPNCD`, `COUPNUM`, `COUPPCD`
- `DISC`, `INTRATE`, `RECEIVED`
- `DURATION`, `MDURATION`
- `FVSCHEDULE`
- `PRICE`, `YIELD`, `PRICEDISC`, `YIELDDISC`, `PRICEMAT`, `YIELDMAT`
- `TBILLPRICE`, `TBILLYIELD`, `TBILLEQ`

#### Statistical functions (10)
- `AGGREGATE`
- `BINOM.DIST.RANGE`, `PROB`
- `CHISQ.TEST`, `F.TEST`, `T.TEST`, `Z.TEST`
- `MODE.MULT`, `STDEVA`, `STDEVPA`

#### Database functions (12)
- `DSUM`, `DAVERAGE`, `DCOUNT`, `DCOUNTA`
- `DGET`, `DMAX`, `DMIN`, `DPRODUCT`
- `DSTDEV`, `DSTDEVP`, `DVAR`, `DVARP`

#### Regression and array functions (6)
- `LINEST`, `LOGEST`, `TREND`, `GROWTH`
- `EXPAND`, `RANDARRAY`

#### Engineering functions (5)
- `BESSELI`, `BESSELJ`, `BESSELK`, `BESSELY`
- `IMSEC`

#### Other new functions (6)
- `ENCODEURL`, `HYPERLINK`
- `ISO.CEILING`
- `ISREF`
- `LET`, `OFFSET`

### Features

- **Core properties support**: Read and write workbook core properties (title, author, description, etc.)
- **Range guards**: Bounds checking for range operations
- **Qualified local names**: Formula engine supports qualified local defined name references

### Bug fixes

- **VLOOKUP**: Exact match now supports wildcards and skips empty cells
- **HLOOKUP**: Added wildcard matching; returns `#VALUE!` for `row_index < 1`
- **XLOOKUP**: Fixed `search_mode`, binary search support, and omitted `if_not_found` handling
- **SUMPRODUCT**: Treats boolean and text cell values as 0 to match Excel
- **SWITCH**, **LEN**, **UNICHAR**: Aligned behavior with Excel
- **OFFSET**: Match Excel behavior for negative height/width and nesting
- **T()**: Propagates error values instead of converting to string
- **DAY**, **MONTH**, **YEAR**: Accept date strings like Excel
- **WEEKDAY**: Match Excel behavior for serial numbers <= 60
- **PV**: Returns `#NUM!` instead of `Inf` for degenerate inputs
- **FVSCHEDULE**: Rejects booleans in schedule to match Excel
- **SYD**: Fixed argument validation and evaluation
- **AMORDEGRC**: Fixed rounding to match Excel behavior
- **AMORLINC**: Match Excel behavior
- **LINEST/LOGEST**: Fixed F-statistic calculation for near-perfect and perfect fit data
- **NORM.S.INV**: Improved precision with Newton-Raphson refinement
- **NORM.S.DIST**: Fixed spec/xlsx desync for 1-arg error case
- **PROB**: Match Excel behavior for zero and negative probabilities
- **T.TEST**: Paired mode skips non-numeric pairs to match Excel
- **BESSELI/BESSELJ**: Improved precision to match Excel
- **TBILLEQ**: Uses semi-annual compounding for DSM > 182 days
- **DISC/INTRATE/RECEIVED**: Fixed basis=1 day count for cross-year periods
- **COUP/DURATION** functions: Match Excel behavior
- **ISREF**: Returns `TRUE` for `INDIRECT`/`OFFSET` ref-returning functions
- **collectNumeric**: Ignores text/bool/empty cell refs (affects STDEV.S and other statistical functions)

### Test coverage

- Added comprehensive tests for 80+ formula functions

## v0.6.1

### Improvements

- **Zero external dependencies**: Removed `spf13/cobra` and `spf13/pflag` from the module. The community library now has no external dependencies (stdlib only). The CLI commands already parsed their own flags, so cobra was a redundant routing layer replaced by a simple command dispatcher.

## v0.6.0

### New formula functions (55 functions)

#### Complex number functions (22)
- `COMPLEX`, `IMAGINARY`, `IMREAL`, `IMABS`
- `IMSUM`, `IMSUB`, `IMPRODUCT`, `IMDIV`
- `IMARGUMENT`, `IMCONJUGATE`, `IMSQRT`, `IMPOWER`
- `IMEXP`, `IMLN`, `IMLOG2`, `IMLOG10`
- `IMSIN`, `IMCOS`, `IMTAN`
- `IMSINH`, `IMCOSH`, `IMSECH`, `IMCSC`, `IMCOT`, `IMCSCH`

#### Statistical distribution functions (25)
- `BINOM.DIST`, `BINOM.INV`, `NEGBINOM.DIST`
- `POISSON.DIST`, `EXPON.DIST`, `WEIBULL.DIST`
- `GAMMA`, `GAMMA.DIST`, `GAMMA.INV`
- `LOGNORM.DIST`, `LOGNORM.INV`
- `T.DIST`, `T.INV`, `T.DIST.RT`, `T.DIST.2T`, `T.INV.2T`
- `CHISQ.DIST`, `CHISQ.INV`, `CHISQ.DIST.RT`, `CHISQ.INV.RT`
- `F.DIST`, `F.INV`, `F.DIST.RT`, `F.INV.RT`
- `HYPGEOM.DIST`

#### Other new functions (8)
- `BETA.DIST`, `BETA.INV`
- `CONFIDENCE.NORM`, `CONFIDENCE.T`
- `PHI`, `GAUSS`, `SKEW.P`
- `ISPMT`
- `UNICHAR`, `UNICODE`
- `XMATCH`, `SORTBY`
- `CHOOSECOLS`, `CHOOSEROWS`
- `PERCENTILE.INC`, `QUARTILE.INC` (aliases)

### Features

- **Lambda support**: Formula engine now supports `LAMBDA` functions and 1904 date system
- **Dynamic array formulas**: Added support for dynamic array formula spill ranges
- **Sheet copying and cloning**: New `Sheet.Copy()` and `File.CloneSheet()` methods
- **Merge cell support**: Added sheet operations for merged cells
- **Defined names**: Added defined name resolution API and operations
- **Table support**: Added table and calc properties support
- **`_xlfn` prefix handling**: Extended function prefix mapping for better spreadsheet compatibility

### CLI improvements

- **`--show-formulas` flag**: Display raw formulas instead of computed values
- **Human-readable text output**: New default text output format with markdown table formatting

### Bug fixes

- Improved `NORM.INV` precision with Newton-Raphson refinement
- Fixed `GAMMA.DIST`, `LOGNORM.DIST`/`LOGNORM.INV`, and `WEIBULL.DIST` to match spreadsheet behavior
- Fixed `CODE` function to return underscore (95) for unmappable characters
- Fixed tilde escape handling in `COUNTIF`/`SUMIF` wildcard criteria
- Fixed `INDEX` to return `#VALUE!` for `row_num=0` in non-array context
- Fixed `_xludf.` prefixed functions to return `#NAME?` matching spreadsheet behavior
- Replaced `fmt.Sprintf` with `strconv` for number formatting (performance)

### Test coverage

- Added comprehensive tests for 70+ formula functions

## v0.4.1

### Bug fixes

- **`wb dep`: skip empty cells in range expansion**: When a formula depends on a range (e.g. `=SUM(A1:A100)`), the dep command no longer lists cells that have no value and no formula, reducing noise in the output.

## v0.4.0

### Breaking changes

- **CLI renamed from `werkbook` to `wb`**: The CLI binary is now installed as `wb` instead of `werkbook`. Update any scripts or aliases accordingly. Install with `go install github.com/jpoz/werkbook/cmd/wb@latest`.

- **Module path changed**: The Go module path is now `github.com/jpoz/werkbook` (previously `github.com/werkbook/werkbook`). Update your `import` statements and `go.mod` accordingly.

## v0.3.0

### CLI

#### New features

- **`--limit N` / `--head N` flag for `read`**: Limit output to the first N data rows. When used with `--headers`, the header row is not counted. When combined with `--where`, the limit applies after filtering.

- **`--all-sheets` flag for `read`**: Read all sheets in a workbook in a single command. JSON output wraps sheets in a `{"sheets": [...]}` array. Markdown separates sheets with `## SheetName` headers. CSV separates sheets with `# SheetName` comment lines. Mutually exclusive with `--sheet`. All other flags (`--range`, `--limit`, `--where`, `--headers`) apply independently per sheet.

- **`--where` filter flag for `read`**: Filter rows with repeatable `--where "column<op>value"` expressions (AND semantics). Supported operators: `=`, `!=`, `<`, `>`, `<=`, `>=`. Column references use header names when `--headers` is set, or column letters (A, B, ...) otherwise. Values are compared numerically when both sides parse as numbers; otherwise compared as strings (case-insensitive for `=`/`!=`).

- **`--style-summary` flag for `read`**: Adds a human-readable `style_summary` string to each cell (e.g. `"bold, 14pt, fill:#FF0000"`). In JSON output this is a field on each cell object. In markdown/CSV output a "Style" column is appended.

#### Improvements

- **`werkbook --help` and `werkbook -h`**: Now correctly display global usage instead of erroring with "unknown command". `werkbook help` (with no subcommand) now exits with code 0 instead of 4.

- **`werkbook edit --help`**: Added a note clarifying that setting cell values does not auto-expand formula ranges.
