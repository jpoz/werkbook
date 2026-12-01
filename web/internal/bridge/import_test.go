package bridge

import (
	"reflect"
	"strings"
	"testing"

	werkbook "github.com/jpoz/werkbook"
)

func mustImport(t *testing.T, s *Session, sheet, at, text string) ImportResult {
	t.Helper()
	rg := rangeOf(t, at)
	res, err := s.ImportCSV(sheet, rg.Row1, rg.Col1, text, ImportOptions{})
	if err != nil {
		t.Fatalf("ImportCSV(%s): %v", at, err)
	}
	return res
}

func mustImportSheet(t *testing.T, s *Session, name, text string) ImportResult {
	t.Helper()
	res, err := s.ImportCSVSheet(name, text, ImportOptions{})
	if err != nil {
		t.Fatalf("ImportCSVSheet(%q): %v", name, err)
	}
	return res
}

func sheetNames(infos []SheetInfo) []string {
	names := make([]string, len(infos))
	for i, info := range infos {
		names[i] = info.Name
	}
	return names
}

func TestParseDelimitedCSV(t *testing.T) {
	tests := []struct {
		name string
		text string
		sep  byte
		want [][]string
	}{
		{"plain", "a,b\n1,2\n", ',', [][]string{{"a", "b"}, {"1", "2"}}},
		{"crlf and no last line end", "a,b\r\n1,2", ',', [][]string{{"a", "b"}, {"1", "2"}}},
		{"quotes", `"a,b","say ""hi""",c`, ',', [][]string{{"a,b", `say "hi"`, "c"}}},
		{"line end in a quoted field", "\"line 1\nline 2\",x\ny,z", ',', [][]string{{"line 1\nline 2", "x"}, {"y", "z"}}},
		{"empty fields and ragged rows", "a,,c\n,\nx", ',', [][]string{{"a", "", "c"}, {"", ""}, {"x"}}},
		{"empty line", "a\n\nb\n", ',', [][]string{{"a"}, {""}, {"b"}}},
		{"separator at the end of the text", "a,b,", ',', [][]string{{"a", "b", ""}}},
		{"quote in the middle is literal", `5" nail,x`, ',', [][]string{{`5" nail`, "x"}}},
		{"semicolon keeps commas", "a;1,5\nb;2,5", ';', [][]string{{"a", "1,5"}, {"b", "2,5"}}},
		{"tab is text for a comma", "a\tb,c", ',', [][]string{{"a\tb", "c"}}},
	}
	for _, tt := range tests {
		if got := parseDelimited(tt.text, tt.sep, 0); !reflect.DeepEqual(got, tt.want) {
			t.Errorf("%s: parseDelimited(%q) = %q, want %q", tt.name, tt.text, got, tt.want)
		}
	}

	// maxRows stops the parse; the rows that it returns are complete.
	got := parseDelimited("a,b\nc,d\ne,f\n", ',', 2)
	if want := [][]string{{"a", "b"}, {"c", "d"}}; !reflect.DeepEqual(got, want) {
		t.Errorf("maxRows 2 = %q, want %q", got, want)
	}
}

func TestDetectDelimiter(t *testing.T) {
	tests := []struct {
		name string
		text string
		want byte
	}{
		{"comma", "name,qty\npen,2\nink,5\n", ','},
		{"semicolon with decimal commas", "name;price\npen;1,5\nink;2,5\n", ';'},
		{"tab", "name\tqty\npen\t2\n", '\t'},
		{"pipe", "name|qty\npen|2\n", '|'},
		{"comma with semicolons in text", "id,notes\n1,a;b\n2,c;d\n", ','},
		{"tab with commas in text", "name\tnote\tqty\npen\tblue, fine\t2\nink\tblack, 50 ml\t5\n", '\t'},
		{"delimiter in quotes does not count", "\"a;b\",c\n\"d;e\",f\n", ','},
		{"one column", "name\npen\nink\n", ','},
		{"one row", "a;b;c", ';'},
		{"empty lines do not count", "a;b\n\n\nc;d\n", ';'},
		{"empty text", "", ','},
	}
	for _, tt := range tests {
		if got := detectDelimiter(tt.text); got != tt.want {
			t.Errorf("%s: detectDelimiter = %q, want %q", tt.name, got, tt.want)
		}
	}
}

// TestImportFieldRules checks the cell types that the fields of an import
// give: the input rules, with the exceptions that keep the text of a field.
func TestImportFieldRules(t *testing.T) {
	tests := []struct {
		field   string
		typ     string
		display string
	}{
		{"12", "number", "12"},
		{"-1.5", "number", "-1.5"},
		{"1e3", "number", "1000"},
		{"0", "number", "0"},
		{"0.5", "number", "0.5"},
		{"-0.25", "number", "-0.25"},
		{"true", "bool", "TRUE"},
		{"pen", "string", "pen"},
		{"2024-01-15", "string", "2024-01-15"},
		{"=1+2", "number", "3"},
		// The exceptions.
		{"02134", "string", "02134"},
		{"-007", "string", "-007"},
		{"00", "string", "00"},
		{"'tis", "string", "'tis"},
		{"1234567890123456", "string", "1234567890123456"},
		{"123456789012345", "number", "123456789012345"},
		{"0.000000000000000001", "number", "1E-18"},
	}
	var text strings.Builder
	for _, tt := range tests {
		text.WriteString(tt.field + "\n")
	}
	s := NewSession()
	mustImport(t, s, sheet1, "A1", text.String())
	cells := cellsByRef(t, s, sheet1, 1, 1, len(tests), 1)
	for i, tt := range tests {
		ref, _ := werkbook.CoordinatesToCellName(1, i+1)
		c := cells[ref]
		if c.Type != tt.typ || c.Display != tt.display {
			t.Errorf("field %q: type %q display %q, want %q %q", tt.field, c.Type, c.Display, tt.typ, tt.display)
		}
	}
}

func TestImportCSVAtCell(t *testing.T) {
	s := NewSession()
	if err := s.file.Sheet(sheet1).SetStyle("B3", &werkbook.Style{Font: &werkbook.Font{Bold: true}}); err != nil {
		t.Fatal(err)
	}
	mustSet(t, s, sheet1, "A1", "keep", "B3", "old", "C3", "old", "D2", "keep")
	before := dump(t, s, sheet1)

	// A byte order mark, a quoted field, an empty field and empty rows and
	// columns at the end.
	res := mustImport(t, s, sheet1, "B2", "\xEF\xBB\xBFname,qty,\r\n\"pen, blue\",,\r\n,,\r\n\r\n")
	want := ImportResult{
		Sheet: sheet1, Range: rangeOf(t, "B2:C3"), Changed: 4, Delimiter: ",",
	}
	want.History, want.Sheets = res.History, res.Sheets
	if !reflect.DeepEqual(res, want) {
		t.Errorf("result = %+v\nwant     %+v", res, want)
	}
	if res.History.UndoLabel != "Import" || res.History.Depth != 5 {
		t.Errorf("history = %+v, want the label Import and depth 5", res.History)
	}
	cells := cellsByRef(t, s, sheet1, 1, 1, 5, 5)
	for ref, display := range map[string]string{"A1": "keep", "B2": "name", "C2": "qty", "B3": "pen, blue", "D2": "keep"} {
		if cells[ref].Display != display {
			t.Errorf("%s = %q, want %q", ref, cells[ref].Display, display)
		}
	}
	// The empty field cleared C3. B3 has its style still.
	if c, ok := cells["C3"]; ok {
		t.Errorf("C3 = %+v, want an empty cell", c)
	}
	if st := cells["B3"].Style; st == nil || !st.Bold {
		t.Errorf("B3 style = %+v, want bold", st)
	}
	checkUndoRedo(t, s, sheet1, before)
}

func TestImportCSVDelimiterOption(t *testing.T) {
	s := NewSession()
	res, err := s.ImportCSV(sheet1, 1, 1, "a,b;c", ImportOptions{Delimiter: ";"})
	if err != nil {
		t.Fatal(err)
	}
	if res.Delimiter != ";" || res.Range != rangeOf(t, "A1:B1") {
		t.Errorf("result = %+v, want the delimiter ; and the range A1:B1", res)
	}
	if got := cellsByRef(t, s, sheet1, 1, 1, 1, 2)["A1"].Display; got != "a,b" {
		t.Errorf("A1 = %q, want a,b", got)
	}
	for _, bad := range []string{"x", ",,", " ", "\n", `"`} {
		if _, err := s.ImportCSV(sheet1, 1, 1, "a,b", ImportOptions{Delimiter: bad}); err == nil {
			t.Errorf("delimiter %q: no error", bad)
		}
	}
}

func TestImportCSVSpillAndMerge(t *testing.T) {
	s := NewSession()
	mustSet(t, s, sheet1, "A1", "=SEQUENCE(3)")
	if err := s.file.Sheet(sheet1).MergeCell("B1", "C1"); err != nil {
		t.Fatal(err)
	}
	// A2 is a spill follower (its anchor A1 is not in the range). C1 is
	// covered by the merged range B1:C1.
	res := mustImport(t, s, sheet1, "A2", "x,y,z")
	if res.Skipped != 1 || res.Changed != 2 {
		t.Errorf("skipped %d changed %d, want 1 and 2", res.Skipped, res.Changed)
	}
	res = mustImport(t, s, sheet1, "B1", "m,n,o")
	if res.Changed != 2 {
		t.Errorf("changed = %d, want 2 (the covered cell C1 is not written)", res.Changed)
	}
	cells := cellsByRef(t, s, sheet1, 1, 1, 3, 4)
	if cells["A2"].Display != "2" || cells["B1"].Display != "m" || cells["D1"].Display != "o" {
		t.Errorf("A2 %q B1 %q D1 %q, want 2, m, o", cells["A2"].Display, cells["B1"].Display, cells["D1"].Display)
	}
	if _, ok := cells["C1"]; ok {
		t.Errorf("C1 has a cell, want none")
	}
}

func TestImportCSVLimits(t *testing.T) {
	s := NewSession()
	// Data that goes below the last row is cut.
	res, err := s.ImportCSV(sheet1, werkbook.MaxRows, werkbook.MaxColumns-1, "a,b,c\nd,e,f", ImportOptions{})
	if err != nil {
		t.Fatal(err)
	}
	want := Range{Row1: werkbook.MaxRows, Col1: werkbook.MaxColumns - 1, Row2: werkbook.MaxRows, Col2: werkbook.MaxColumns}
	if !res.Clipped || res.Range != want || res.Changed != 2 {
		t.Errorf("result = %+v, want clipped, 2 cells in %+v", res, want)
	}

	// Errors change nothing and make no step.
	depth := s.History().Depth
	before := dump(t, s, sheet1)
	big := strings.Repeat(strings.Repeat("1,", 200)+"1\n", 1000) // 201,000 cells
	for name, call := range map[string]func() error{
		"too many cells": func() error { _, err := s.ImportCSV(sheet1, 1, 1, big, ImportOptions{}); return err },
		"empty text":     func() error { _, err := s.ImportCSV(sheet1, 1, 1, "", ImportOptions{}); return err },
		"no data": func() error {
			_, err := s.ImportCSV(sheet1, 1, 1, ",,\n\n\"\",\n", ImportOptions{Delimiter: ","})
			return err
		},
		"unknown sheet":  func() error { _, err := s.ImportCSV("Nope", 1, 1, "a", ImportOptions{}); return err },
		"row 0":          func() error { _, err := s.ImportCSV(sheet1, 0, 1, "a", ImportOptions{}); return err },
		"sheet: no data": func() error { _, err := s.ImportCSVSheet("x", "\n\n", ImportOptions{}); return err },
		"sheet: bad delimiter": func() error {
			_, err := s.ImportCSVSheet("x", "a", ImportOptions{Delimiter: "ab"})
			return err
		},
	} {
		if err := call(); err == nil {
			t.Errorf("%s: no error", name)
		}
	}
	if got := s.History().Depth; got != depth {
		t.Errorf("depth = %d, want %d", got, depth)
	}
	if got := dump(t, s, sheet1); got != before {
		t.Errorf("the workbook changed:\n%s\nwant:\n%s", got, before)
	}
	if got := sheetNames(s.Sheets()); len(got) != 1 {
		t.Errorf("sheets = %q, want one sheet", got)
	}
}

func TestImportCSVSheet(t *testing.T) {
	s := NewSession()
	mustSet(t, s, sheet1, "A1", "=SUM(sales!B:B)")
	before := dump(t, s, sheet1)

	res := mustImportSheet(t, s, "sales", "item;qty\npen;2\nink;3\n\"02134\";=B2+B3\n")
	if res.Sheet != "sales" || res.Range != rangeOf(t, "A1:B4") || res.Changed != 8 || res.Delimiter != ";" || res.Clipped {
		t.Errorf("result = %+v", res)
	}
	if got, want := sheetNames(res.Sheets), []string{sheet1, "sales"}; !reflect.DeepEqual(got, want) {
		t.Errorf("sheets = %q, want %q", got, want)
	}
	if res.History.UndoLabel != "Import" || res.History.Cleared {
		t.Errorf("history = %+v, want the label Import", res.History)
	}
	cells := cellsByRef(t, s, "sales", 1, 1, 4, 2)
	if cells["A1"].Display != "item" || cells["B2"].Type != "number" || cells["A4"].Type != "string" || cells["B4"].Display != "5" {
		t.Errorf("cells = %+v", cells)
	}
	// A formula on a different sheet sees the new sheet.
	if got := cellsByRef(t, s, sheet1, 1, 1, 1, 1)["A1"].Display; got != "10" {
		t.Errorf("Sheet1!A1 = %q, want 10", got)
	}
	after := dump(t, s, "sales")

	// One undo removes the sheet; one redo makes it again with its data.
	undo := mustUndo(t, s)
	if got := sheetNames(undo.Sheets); !reflect.DeepEqual(got, []string{sheet1}) || undo.Sheet != sheet1 || undo.Select != nil {
		t.Errorf("undo = %+v, want only Sheet1, shown, with no selection", undo)
	}
	if got := dump(t, s, sheet1); got != before {
		t.Errorf("state after undo:\n%s\nwant:\n%s", got, before)
	}
	redo := mustRedo(t, s)
	if redo.Sheet != "sales" || redo.Label != "Import" {
		t.Errorf("redo = %+v, want the sheet sales", redo)
	}
	if got := dump(t, s, "sales"); got != after {
		t.Errorf("state after redo:\n%s\nwant:\n%s", got, after)
	}

	// The sheet is in the saved file.
	data, err := s.Save()
	if err != nil {
		t.Fatal(err)
	}
	s2 := NewSession()
	if _, err := s2.Open(data); err != nil {
		t.Fatal(err)
	}
	if got := dump(t, s2, "sales"); got != after {
		t.Errorf("state after save and open:\n%s\nwant:\n%s", got, after)
	}
}

func TestImportSheetName(t *testing.T) {
	s := NewSession()
	tests := []struct{ name, want string }{
		{"data", "data"},
		{"DATA", "DATA (2)"},
		{"data", "data (3)"},
		{"sheet1", "sheet1 (2)"},
		{"", "Import"},
		{" ' ", "Import (2)"},
		{"a/b\\c?d*e[f]g:h", "a_b_c_d_e_f_g_h"},
		{"'quoted'", "quoted"},
		{strings.Repeat("x", 40), strings.Repeat("x", 31)},
		{strings.Repeat("x", 40), strings.Repeat("x", 27) + " (2)"},
		// The limit is in UTF-16 code units: this character has two.
		{strings.Repeat("😀", 20), strings.Repeat("😀", 15)},
	}
	for _, tt := range tests {
		if got := mustImportSheet(t, s, tt.name, "x").Sheet; got != tt.want {
			t.Errorf("name %q: sheet %q, want %q", tt.name, got, tt.want)
		}
	}
}

// TestImportCSVSheetLarge checks an import that is above the limit of the
// cell-level calls, and one that is above the cost limit of the history.
func TestImportCSVSheetLarge(t *testing.T) {
	row := strings.Repeat("1,", 499) + "1\n" // 500 cells

	s := NewSession()
	mustSet(t, s, sheet1, "A1", "x")
	res := mustImportSheet(t, s, "big", strings.Repeat(row, 500)) // 250,000 cells
	if res.Changed != 250_000 || res.Range != (Range{Row1: 1, Col1: 1, Row2: 500, Col2: 500}) {
		t.Errorf("result = %+v, want 250,000 cells in 500 x 500", res)
	}
	if res.History.Cleared || res.History.Depth != 2 {
		t.Errorf("history = %+v, want two steps", res.History)
	}
	mustUndo(t, s)
	if got := sheetNames(s.Sheets()); len(got) != 1 {
		t.Errorf("sheets after undo = %q, want one sheet", got)
	}

	res = mustImportSheet(t, s, "bigger", strings.Repeat(row, 1001)) // 500,500 cells
	if !res.History.Cleared || res.History.CanUndo {
		t.Errorf("history = %+v, want a cleared history", res.History)
	}
	if got := sheetNames(res.Sheets); !reflect.DeepEqual(got, []string{sheet1, "bigger"}) {
		t.Errorf("sheets = %q, want Sheet1 and bigger", got)
	}
}
