//go:build js && wasm

// Command wasm is the WebAssembly entry point of the in-browser editor. It
// gives JavaScript an engine object that makes bridge.Session values and
// calls their functions. All workbook logic is in web/internal/bridge;
// this file only converts arguments and results. The loader is
// web/static/js/engine.js. The contract is in web/README.md.
package main

import (
	"bytes"
	"encoding/json"
	"errors"
	"fmt"
	"math"
	"os"
	"sort"
	"syscall/js"

	"github.com/jpoz/werkbook/web/internal/bridge"
)

// readyEnv is the environment variable that has the name of the ready
// function: a function of the JavaScript global object that the loader set
// for this instance of the module. The module calls it one time, with the
// engine object. The module sets no global of its own, so two instances, and
// a module of a different program, do not collide.
const readyEnv = "WERKBOOK_READY"

// handler implements one API function for the session s. It returns the
// result fields (a struct or map that encoding/json can encode, or nil for
// no fields).
type handler func(s *bridge.Session, args []js.Value) (any, error)

// bytesResult marks a result whose single field is binary data. JSON cannot
// carry it, so the wrapper copies it to a Uint8Array.
type bytesResult struct {
	field string
	data  []byte
}

// withHistory marks the result of a mutating function whose bridge method
// does not return the history state. The wrapper adds the `history` field.
type withHistory struct {
	fields any
}

type sheetsResult struct {
	Sheets []bridge.SheetInfo `json:"sheets"`
}

// sessions has the open sessions by id. Each session holds one workbook.
// JavaScript is single-threaded, so the map needs no lock.
var (
	sessions      = map[int]*bridge.Session{}
	lastSessionID int
)

var (
	errNoFunction    = errors.New("the function is not available")
	errSessionClosed = errors.New("the session is closed")
)

func main() {
	api := map[string]handler{
		"version":     version,
		"newWorkbook": newWorkbook,
		"open":        open,
		"sheets":      sheets,
		"getRange":    getRange,
		"getValues":   getValues,
		"sheetMeta":   sheetMeta,
		"charts":      charts,
		"examples":    examples,
		"openExample": openExample,
		"setCell":     setCell,
		"setCells":    setCells,
		"addSheet":    addSheet,
		"renameSheet": renameSheet,
		"deleteSheet": deleteSheet,
		"save":        save,

		// Milestone 1.
		"history":    history,
		"undo":       undo,
		"redo":       redo,
		"clearRange": clearRange,
		"fill":       fill,
		"copy":       copyCells,
		"paste":      paste,

		// Milestone 2.
		"functions":      functions,
		"formulaContext": formulaContext,
		"cycleRef":       cycleRef,
		"setColWidth":    setColWidth,
		"setRowHeight":   setRowHeight,
		"findEdge":       findEdge,
		"currentRegion":  currentRegion,
		"spillRange":     spillRange,

		// Milestone 3.
		"insertRows": insertRows,
		"deleteRows": deleteRows,
		"insertCols": insertCols,
		"deleteCols": deleteCols,
		"setStyle":   setStyle,

		// Milestone 4.
		"setFreeze":  setFreeze,
		"sortRange":  sortRange,
		"find":       find,
		"replace":    replace,
		"replaceAll": replaceAll,

		// Charts.
		"addChart":    addChart,
		"setChart":    setChart,
		"removeChart": removeChart,

		// Number formats.
		"cellFormat":    cellFormat,
		"formatPreview": formatPreview,

		// Import.
		"importCSV":      importCSV,
		"importCSVSheet": importCSVSheet,
	}

	var ready js.Value
	if name := os.Getenv(readyEnv); name != "" {
		ready = js.Global().Get(name)
	}
	if ready.Type() != js.TypeFunction {
		fmt.Fprintf(os.Stderr, "werkbook: the environment variable %s does not name a function; load the module with engine.js\n", readyEnv)
		os.Exit(1)
	}
	ready.Invoke(newEngine(api))

	// Block forever: the exported functions are valid only while main runs.
	select {}
}

// newEngine makes the object that the ready function gets. It is the private
// interface between this file and engine.js, which builds the session
// objects of the contract from it:
//
//	version        string
//	functions      string[], the names of the session functions
//	newSession()   makes a session with an empty workbook; returns its id
//	closeSession(id)
//	call(id, name, ...args)   calls the function name of the session id
//
// The functions of the module are made one time, not one time for each
// session, so a session that closes leaves nothing to release.
func newEngine(api map[string]handler) js.Value {
	names := make([]any, 0, len(api))
	for name := range api {
		names = append(names, name)
	}
	sort.Slice(names, func(i, j int) bool { return names[i].(string) < names[j].(string) })

	engine := js.Global().Get("Object").New()
	engine.Set("version", bridge.Version)
	engine.Set("functions", names)
	engine.Set("newSession", js.FuncOf(func(_ js.Value, _ []js.Value) any {
		lastSessionID++
		sessions[lastSessionID] = bridge.NewSession()
		return lastSessionID
	}))
	engine.Set("closeSession", js.FuncOf(func(_ js.Value, args []js.Value) any {
		if len(args) > 0 && args[0].Type() == js.TypeNumber {
			delete(sessions, args[0].Int())
		}
		return nil
	}))
	engine.Set("call", js.FuncOf(func(_ js.Value, args []js.Value) any {
		return call(api, args)
	}))
	return engine
}

// ---------------------------------------------------------------------------
// Handlers
// ---------------------------------------------------------------------------

func version(s *bridge.Session, args []js.Value) (any, error) {
	return map[string]string{"version": bridge.Version}, nil
}

// sheetsWithHistory is the result of the functions that return the sheet
// list and change the history.
func sheetsWithHistory(infos []bridge.SheetInfo, err error) (any, error) {
	if err != nil {
		return nil, err
	}
	return withHistory{fields: sheetsResult{Sheets: infos}}, nil
}

func newWorkbook(s *bridge.Session, args []js.Value) (any, error) {
	return sheetsWithHistory(s.New(), nil)
}

func open(s *bridge.Session, args []js.Value) (any, error) {
	data, err := argBytes(args, 0, "bytes")
	if err != nil {
		return nil, err
	}
	return sheetsWithHistory(s.Open(data))
}

func examples(s *bridge.Session, args []js.Value) (any, error) {
	return map[string][]bridge.Example{"examples": bridge.Examples()}, nil
}

func openExample(s *bridge.Session, args []js.Value) (any, error) {
	id, err := argString(args, 0, "id")
	if err != nil {
		return nil, err
	}
	return sheetsWithHistory(s.OpenExample(id))
}

func sheets(s *bridge.Session, args []js.Value) (any, error) {
	return sheetsResult{Sheets: s.Sheets()}, nil
}

func getRange(s *bridge.Session, args []js.Value) (any, error) {
	sheet, err := argString(args, 0, "sheet")
	if err != nil {
		return nil, err
	}
	var n [4]int
	for i, name := range []string{"row1", "col1", "row2", "col2"} {
		if n[i], err = argInt(args, i+1, name); err != nil {
			return nil, err
		}
	}
	cells, err := s.GetRange(sheet, n[0], n[1], n[2], n[3])
	if err != nil {
		return nil, err
	}
	return map[string][]bridge.Cell{"cells": cells}, nil
}

func getValues(s *bridge.Session, args []js.Value) (any, error) {
	sheet, err := argString(args, 0, "sheet")
	if err != nil {
		return nil, err
	}
	n, err := argInts(args, 1, "row1", "col1", "row2", "col2")
	if err != nil {
		return nil, err
	}
	values, err := s.GetValues(sheet, n[0], n[1], n[2], n[3])
	if err != nil {
		return nil, err
	}
	return map[string][][]any{"values": values}, nil
}

func sheetMeta(s *bridge.Session, args []js.Value) (any, error) {
	sheet, err := argString(args, 0, "sheet")
	if err != nil {
		return nil, err
	}
	return s.SheetMeta(sheet)
}

func charts(s *bridge.Session, args []js.Value) (any, error) {
	sheet, err := argString(args, 0, "sheet")
	if err != nil {
		return nil, err
	}
	list, err := s.Charts(sheet)
	if err != nil {
		return nil, err
	}
	return map[string][]bridge.Chart{"charts": list}, nil
}

func addChart(s *bridge.Session, args []js.Value) (any, error) {
	sheet, err := argString(args, 0, "sheet")
	if err != nil {
		return nil, err
	}
	var spec bridge.ChartSpec
	if err := argJSON(args, 1, "chart", &spec); err != nil {
		return nil, err
	}
	return s.AddChart(sheet, spec)
}

func setChart(s *bridge.Session, args []js.Value) (any, error) {
	sheet, err := argString(args, 0, "sheet")
	if err != nil {
		return nil, err
	}
	index, err := argInt(args, 1, "index")
	if err != nil {
		return nil, err
	}
	var spec bridge.ChartSpec
	if err := argJSON(args, 2, "chart", &spec); err != nil {
		return nil, err
	}
	return s.SetChart(sheet, index, spec)
}

func removeChart(s *bridge.Session, args []js.Value) (any, error) {
	sheet, err := argString(args, 0, "sheet")
	if err != nil {
		return nil, err
	}
	index, err := argInt(args, 1, "index")
	if err != nil {
		return nil, err
	}
	return s.RemoveChart(sheet, index)
}

func setCell(s *bridge.Session, args []js.Value) (any, error) {
	sheet, err := argString(args, 0, "sheet")
	if err != nil {
		return nil, err
	}
	row, err := argInt(args, 1, "row")
	if err != nil {
		return nil, err
	}
	col, err := argInt(args, 2, "col")
	if err != nil {
		return nil, err
	}
	input, err := argString(args, 3, "input")
	if err != nil {
		return nil, err
	}
	if err := s.SetCell(sheet, row, col, input); err != nil {
		return nil, err
	}
	return withHistory{}, nil
}

func setCells(s *bridge.Session, args []js.Value) (any, error) {
	sheet, err := argString(args, 0, "sheet")
	if err != nil {
		return nil, err
	}
	edits, err := argEdits(args, 1, "edits")
	if err != nil {
		return nil, err
	}
	if err := s.SetCells(sheet, edits); err != nil {
		return nil, err
	}
	return withHistory{}, nil
}

func addSheet(s *bridge.Session, args []js.Value) (any, error) {
	name, err := argString(args, 0, "name")
	if err != nil {
		return nil, err
	}
	return sheetsWithHistory(s.AddSheet(name))
}

func renameSheet(s *bridge.Session, args []js.Value) (any, error) {
	oldName, err := argString(args, 0, "oldName")
	if err != nil {
		return nil, err
	}
	newName, err := argString(args, 1, "newName")
	if err != nil {
		return nil, err
	}
	return sheetsWithHistory(s.RenameSheet(oldName, newName))
}

func deleteSheet(s *bridge.Session, args []js.Value) (any, error) {
	name, err := argString(args, 0, "name")
	if err != nil {
		return nil, err
	}
	return sheetsWithHistory(s.DeleteSheet(name))
}

func save(s *bridge.Session, args []js.Value) (any, error) {
	data, err := s.Save()
	if err != nil {
		return nil, err
	}
	return bytesResult{field: "data", data: data}, nil
}

func history(s *bridge.Session, args []js.Value) (any, error) {
	return withHistory{}, nil
}

func undo(s *bridge.Session, args []js.Value) (any, error) {
	return s.Undo()
}

func redo(s *bridge.Session, args []js.Value) (any, error) {
	return s.Redo()
}

func clearRange(s *bridge.Session, args []js.Value) (any, error) {
	sheet, err := argString(args, 0, "sheet")
	if err != nil {
		return nil, err
	}
	var rg bridge.Range
	if err := argJSON(args, 1, "range", &rg); err != nil {
		return nil, err
	}
	return s.ClearRange(sheet, rg)
}

func fill(s *bridge.Session, args []js.Value) (any, error) {
	sheet, err := argString(args, 0, "sheet")
	if err != nil {
		return nil, err
	}
	var src, dst bridge.Range
	if err := argJSON(args, 1, "src", &src); err != nil {
		return nil, err
	}
	if err := argJSON(args, 2, "dst", &dst); err != nil {
		return nil, err
	}
	series, err := argBool(args, 3, "series")
	if err != nil {
		return nil, err
	}
	return s.Fill(sheet, src, dst, series)
}

func copyCells(s *bridge.Session, args []js.Value) (any, error) {
	sheet, err := argString(args, 0, "sheet")
	if err != nil {
		return nil, err
	}
	var rg bridge.Range
	if err := argJSON(args, 1, "range", &rg); err != nil {
		return nil, err
	}
	cut, err := argBool(args, 2, "cut")
	if err != nil {
		return nil, err
	}
	return s.Copy(sheet, rg, cut)
}

func paste(s *bridge.Session, args []js.Value) (any, error) {
	sheet, err := argString(args, 0, "sheet")
	if err != nil {
		return nil, err
	}
	var dst bridge.Range
	if err := argJSON(args, 1, "dst", &dst); err != nil {
		return nil, err
	}
	text, err := argString(args, 2, "text")
	if err != nil {
		return nil, err
	}
	// The id is optional. Absent (undefined or null) means that the caller
	// cannot read the id from the system clipboard; "" means that the
	// clipboard has no id.
	var id *string
	if len(args) > 3 && !args[3].IsUndefined() && !args[3].IsNull() {
		v, err := argString(args, 3, "id")
		if err != nil {
			return nil, err
		}
		id = &v
	}
	return s.Paste(sheet, dst, text, id)
}

// argImportOptions reads the optional ImportOptions argument at index i.
func argImportOptions(args []js.Value, i int) (bridge.ImportOptions, error) {
	var opts bridge.ImportOptions
	if i >= len(args) || args[i].IsUndefined() || args[i].IsNull() {
		return opts, nil
	}
	if js.Global().Get("Array").Call("isArray", args[i]).Bool() {
		return opts, fmt.Errorf("argument %q must be an object", "opts")
	}
	err := argJSON(args, i, "opts", &opts)
	return opts, err
}

func importCSV(s *bridge.Session, args []js.Value) (any, error) {
	sheet, err := argString(args, 0, "sheet")
	if err != nil {
		return nil, err
	}
	n, err := argInts(args, 1, "row", "col")
	if err != nil {
		return nil, err
	}
	text, err := argString(args, 3, "text")
	if err != nil {
		return nil, err
	}
	opts, err := argImportOptions(args, 4)
	if err != nil {
		return nil, err
	}
	return s.ImportCSV(sheet, n[0], n[1], text, opts)
}

func importCSVSheet(s *bridge.Session, args []js.Value) (any, error) {
	name, err := argString(args, 0, "name")
	if err != nil {
		return nil, err
	}
	text, err := argString(args, 1, "text")
	if err != nil {
		return nil, err
	}
	opts, err := argImportOptions(args, 2)
	if err != nil {
		return nil, err
	}
	return s.ImportCSVSheet(name, text, opts)
}

func functions(s *bridge.Session, args []js.Value) (any, error) {
	return map[string][]bridge.FunctionInfo{"functions": s.Functions()}, nil
}

func formulaContext(s *bridge.Session, args []js.Value) (any, error) {
	text, err := argString(args, 0, "text")
	if err != nil {
		return nil, err
	}
	caret, err := argInt(args, 1, "caret")
	if err != nil {
		return nil, err
	}
	return s.FormulaContext(text, caret), nil
}

func cycleRef(s *bridge.Session, args []js.Value) (any, error) {
	text, err := argString(args, 0, "text")
	if err != nil {
		return nil, err
	}
	selStart, err := argInt(args, 1, "selStart")
	if err != nil {
		return nil, err
	}
	selEnd, err := argInt(args, 2, "selEnd")
	if err != nil {
		return nil, err
	}
	return s.CycleRef(text, selStart, selEnd), nil
}

// argInts reads the integer arguments from index first, one for each name.
func argInts(args []js.Value, first int, names ...string) ([]int, error) {
	out := make([]int, len(names))
	for i, name := range names {
		n, err := argInt(args, first+i, name)
		if err != nil {
			return nil, err
		}
		out[i] = n
	}
	return out, nil
}

func setColWidth(s *bridge.Session, args []js.Value) (any, error) {
	sheet, err := argString(args, 0, "sheet")
	if err != nil {
		return nil, err
	}
	n, err := argInts(args, 1, "col1", "col2", "px")
	if err != nil {
		return nil, err
	}
	return s.SetColWidth(sheet, n[0], n[1], n[2])
}

func setRowHeight(s *bridge.Session, args []js.Value) (any, error) {
	sheet, err := argString(args, 0, "sheet")
	if err != nil {
		return nil, err
	}
	n, err := argInts(args, 1, "row1", "row2", "px")
	if err != nil {
		return nil, err
	}
	return s.SetRowHeight(sheet, n[0], n[1], n[2])
}

func findEdge(s *bridge.Session, args []js.Value) (any, error) {
	sheet, err := argString(args, 0, "sheet")
	if err != nil {
		return nil, err
	}
	n, err := argInts(args, 1, "row", "col", "dRow", "dCol")
	if err != nil {
		return nil, err
	}
	return s.FindEdge(sheet, n[0], n[1], n[2], n[3])
}

func currentRegion(s *bridge.Session, args []js.Value) (any, error) {
	sheet, err := argString(args, 0, "sheet")
	if err != nil {
		return nil, err
	}
	n, err := argInts(args, 1, "row", "col")
	if err != nil {
		return nil, err
	}
	return s.CurrentRegion(sheet, n[0], n[1])
}

func spillRange(s *bridge.Session, args []js.Value) (any, error) {
	sheet, err := argString(args, 0, "sheet")
	if err != nil {
		return nil, err
	}
	n, err := argInts(args, 1, "row", "col")
	if err != nil {
		return nil, err
	}
	return s.SpillRange(sheet, n[0], n[1])
}

// structural wraps one of the four insert and delete methods.
func structural(first string, op func(s *bridge.Session, sheet string, at, count int) (bridge.StructureResult, error)) handler {
	return func(s *bridge.Session, args []js.Value) (any, error) {
		sheet, err := argString(args, 0, "sheet")
		if err != nil {
			return nil, err
		}
		n, err := argInts(args, 1, first, "count")
		if err != nil {
			return nil, err
		}
		return op(s, sheet, n[0], n[1])
	}
}

var (
	insertRows = structural("row", (*bridge.Session).InsertRows)
	deleteRows = structural("row", (*bridge.Session).DeleteRows)
	insertCols = structural("col", (*bridge.Session).InsertCols)
	deleteCols = structural("col", (*bridge.Session).DeleteCols)
)

func setStyle(s *bridge.Session, args []js.Value) (any, error) {
	sheet, err := argString(args, 0, "sheet")
	if err != nil {
		return nil, err
	}
	var rg bridge.Range
	if err := argJSON(args, 1, "range", &rg); err != nil {
		return nil, err
	}
	var patch bridge.StylePatch
	if err := argJSON(args, 2, "patch", &patch); err != nil {
		return nil, err
	}
	return s.SetStyle(sheet, rg, patch)
}

func cellFormat(s *bridge.Session, args []js.Value) (any, error) {
	sheet, err := argString(args, 0, "sheet")
	if err != nil {
		return nil, err
	}
	n, err := argInts(args, 1, "row", "col")
	if err != nil {
		return nil, err
	}
	return s.CellFormat(sheet, n[0], n[1])
}

func formatPreview(s *bridge.Session, args []js.Value) (any, error) {
	code, err := argString(args, 0, "code")
	if err != nil {
		return nil, err
	}
	// The cell is optional: with no sheet, the preview is of a sample value.
	if len(args) < 2 || args[1].IsUndefined() || args[1].IsNull() {
		return s.FormatPreview(code, nil)
	}
	sheet, err := argString(args, 1, "sheet")
	if err != nil {
		return nil, err
	}
	n, err := argInts(args, 2, "row", "col")
	if err != nil {
		return nil, err
	}
	return s.FormatPreview(code, &bridge.PreviewCell{Sheet: sheet, Row: n[0], Col: n[1]})
}

func setFreeze(s *bridge.Session, args []js.Value) (any, error) {
	sheet, err := argString(args, 0, "sheet")
	if err != nil {
		return nil, err
	}
	n, err := argInts(args, 1, "rows", "cols")
	if err != nil {
		return nil, err
	}
	return s.SetFreeze(sheet, n[0], n[1])
}

func sortRange(s *bridge.Session, args []js.Value) (any, error) {
	sheet, err := argString(args, 0, "sheet")
	if err != nil {
		return nil, err
	}
	var rg bridge.Range
	if err := argJSON(args, 1, "range", &rg); err != nil {
		return nil, err
	}
	if _, err := arg(args, 2, "keys"); err != nil {
		return nil, err
	}
	if !js.Global().Get("Array").Call("isArray", args[2]).Bool() {
		return nil, fmt.Errorf("argument %q must be an array", "keys")
	}
	var keys []bridge.SortKey
	if err := argJSON(args, 2, "keys", &keys); err != nil {
		return nil, err
	}
	header, err := argBool(args, 3, "header")
	if err != nil {
		return nil, err
	}
	return s.SortRange(sheet, rg, keys, header)
}

// argFindOptions reads the optional FindOptions argument at index i.
func argFindOptions(args []js.Value, i int) (bridge.FindOptions, error) {
	var opts bridge.FindOptions
	if i >= len(args) || args[i].IsUndefined() || args[i].IsNull() {
		return opts, nil
	}
	if js.Global().Get("Array").Call("isArray", args[i]).Bool() {
		return opts, fmt.Errorf("argument %q must be an object", "opts")
	}
	err := argJSON(args, i, "opts", &opts)
	return opts, err
}

func find(s *bridge.Session, args []js.Value) (any, error) {
	sheet, err := argString(args, 0, "sheet")
	if err != nil {
		return nil, err
	}
	query, err := argString(args, 1, "query")
	if err != nil {
		return nil, err
	}
	opts, err := argFindOptions(args, 2)
	if err != nil {
		return nil, err
	}
	return s.Find(sheet, query, opts)
}

func replace(s *bridge.Session, args []js.Value) (any, error) {
	sheet, err := argString(args, 0, "sheet")
	if err != nil {
		return nil, err
	}
	n, err := argInts(args, 1, "row", "col")
	if err != nil {
		return nil, err
	}
	query, err := argString(args, 3, "query")
	if err != nil {
		return nil, err
	}
	with, err := argString(args, 4, "replacement")
	if err != nil {
		return nil, err
	}
	opts, err := argFindOptions(args, 5)
	if err != nil {
		return nil, err
	}
	return s.Replace(sheet, n[0], n[1], query, with, opts)
}

func replaceAll(s *bridge.Session, args []js.Value) (any, error) {
	sheet, err := argString(args, 0, "sheet")
	if err != nil {
		return nil, err
	}
	query, err := argString(args, 1, "query")
	if err != nil {
		return nil, err
	}
	with, err := argString(args, 2, "replacement")
	if err != nil {
		return nil, err
	}
	opts, err := argFindOptions(args, 3)
	if err != nil {
		return nil, err
	}
	return s.ReplaceAll(sheet, query, with, opts)
}

// ---------------------------------------------------------------------------
// Results
// ---------------------------------------------------------------------------

// call runs one function of one session. The arguments are the session id,
// the function name and the arguments of the function. The result is always
// { ok: true, ...fields } or { ok: false, error }. It never throws; a panic
// in the library becomes an error result.
func call(api map[string]handler, args []js.Value) (result any) {
	name := "call"
	defer func() {
		if r := recover(); r != nil {
			result = failure(fmt.Errorf("%s: internal error: %v", name, r))
		}
	}()
	if len(args) < 2 || args[0].Type() != js.TypeNumber || args[1].Type() != js.TypeString {
		return failure(errors.New("call needs a session id and a function name"))
	}
	name = args[1].String()
	h, ok := api[name]
	if !ok {
		return failure(errNoFunction)
	}
	s, ok := sessions[args[0].Int()]
	if !ok {
		return failure(errSessionClosed)
	}
	fields, err := h(s, args[2:])
	if err != nil {
		return failure(err)
	}
	return success(s, fields)
}

func failure(err error) js.Value {
	obj := js.Global().Get("Object").New()
	obj.Set("ok", false)
	obj.Set("error", err.Error())
	return obj
}

// success converts the result fields to a JavaScript object. The fields go
// through JSON: one JSON.parse call is much cheaper than a syscall/js call
// for each property of a large getRange result.
func success(s *bridge.Session, fields any) js.Value {
	addHistory := false
	if wh, ok := fields.(withHistory); ok {
		addHistory = true
		fields = wh.fields
	}

	var obj js.Value
	switch f := fields.(type) {
	case nil:
		obj = js.Global().Get("Object").New()
	case bytesResult:
		obj = js.Global().Get("Object").New()
		arr := js.Global().Get("Uint8Array").New(len(f.data))
		js.CopyBytesToJS(arr, f.data)
		obj.Set(f.field, arr)
	default:
		parsed, err := toJS(fields)
		if err != nil {
			return failure(err)
		}
		obj = parsed
	}
	if addHistory {
		h, err := toJS(s.History())
		if err != nil {
			return failure(err)
		}
		obj.Set("history", h)
	}
	obj.Set("ok", true)
	return obj
}

func toJS(v any) (js.Value, error) {
	encoded, err := json.Marshal(v)
	if err != nil {
		return js.Value{}, fmt.Errorf("encode result: %w", err)
	}
	return js.Global().Get("JSON").Call("parse", string(encoded)), nil
}

// ---------------------------------------------------------------------------
// Arguments
// ---------------------------------------------------------------------------

func arg(args []js.Value, i int, name string) (js.Value, error) {
	if i >= len(args) || args[i].IsUndefined() || args[i].IsNull() {
		return js.Value{}, fmt.Errorf("argument %q is missing", name)
	}
	return args[i], nil
}

func argString(args []js.Value, i int, name string) (string, error) {
	v, err := arg(args, i, name)
	if err != nil {
		return "", err
	}
	if v.Type() != js.TypeString {
		return "", fmt.Errorf("argument %q must be a string", name)
	}
	return v.String(), nil
}

func argBool(args []js.Value, i int, name string) (bool, error) {
	v, err := arg(args, i, name)
	if err != nil {
		return false, err
	}
	if v.Type() != js.TypeBoolean {
		return false, fmt.Errorf("argument %q must be a boolean", name)
	}
	return v.Bool(), nil
}

func argInt(args []js.Value, i int, name string) (int, error) {
	v, err := arg(args, i, name)
	if err != nil {
		return 0, err
	}
	return toInt(v, fmt.Sprintf("argument %q", name))
}

func toInt(v js.Value, what string) (int, error) {
	if v.Type() != js.TypeNumber {
		return 0, fmt.Errorf("%s must be an integer", what)
	}
	f := v.Float()
	if f != math.Trunc(f) || math.IsInf(f, 0) || math.Abs(f) > math.MaxInt32 {
		return 0, fmt.Errorf("%s must be an integer", what)
	}
	return int(f), nil
}

// argJSON decodes an object argument (Range, StylePatch, ...) into dst. The
// value goes through JSON.stringify and a strict decoder: an unknown field
// and a wrong type are errors. A missing field keeps its zero value; the
// bridge rejects a zero row or column.
func argJSON(args []js.Value, i int, name string, dst any) error {
	v, err := arg(args, i, name)
	if err != nil {
		return err
	}
	if v.Type() != js.TypeObject {
		return fmt.Errorf("argument %q must be an object", name)
	}
	text := js.Global().Get("JSON").Call("stringify", v)
	if text.Type() != js.TypeString {
		return fmt.Errorf("argument %q cannot be encoded", name)
	}
	dec := json.NewDecoder(bytes.NewReader([]byte(text.String())))
	dec.DisallowUnknownFields()
	if err := dec.Decode(dst); err != nil {
		return fmt.Errorf("argument %q: %v", name, err)
	}
	return nil
}

func argBytes(args []js.Value, i int, name string) ([]byte, error) {
	v, err := arg(args, i, name)
	if err != nil {
		return nil, err
	}
	// Accept an ArrayBuffer as well: it is what File.arrayBuffer() gives.
	if v.InstanceOf(js.Global().Get("ArrayBuffer")) {
		v = js.Global().Get("Uint8Array").New(v)
	}
	if !v.InstanceOf(js.Global().Get("Uint8Array")) {
		return nil, fmt.Errorf("argument %q must be a Uint8Array", name)
	}
	data := make([]byte, v.Get("byteLength").Int())
	js.CopyBytesToGo(data, v)
	return data, nil
}

func argEdits(args []js.Value, i int, name string) ([]bridge.Edit, error) {
	v, err := arg(args, i, name)
	if err != nil {
		return nil, err
	}
	if !js.Global().Get("Array").Call("isArray", v).Bool() {
		return nil, fmt.Errorf("argument %q must be an array", name)
	}
	edits := make([]bridge.Edit, v.Length())
	for j := range edits {
		item := v.Index(j)
		if item.Type() != js.TypeObject {
			return nil, fmt.Errorf("%s[%d] must be an object {row, col, input}", name, j)
		}
		row, err := toInt(item.Get("row"), fmt.Sprintf("%s[%d].row", name, j))
		if err != nil {
			return nil, err
		}
		col, err := toInt(item.Get("col"), fmt.Sprintf("%s[%d].col", name, j))
		if err != nil {
			return nil, err
		}
		input := item.Get("input")
		if input.Type() != js.TypeString {
			return nil, fmt.Errorf("%s[%d].input must be a string", name, j)
		}
		edits[j] = bridge.Edit{Row: row, Col: col, Input: input.String()}
	}
	return edits, nil
}
