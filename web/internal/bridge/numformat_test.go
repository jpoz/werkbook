package bridge

import (
	"encoding/json"
	"strings"
	"testing"

	werkbook "github.com/jpoz/werkbook"
)

func mustCellFormat(t *testing.T, s *Session, ref string) string {
	t.Helper()
	rg := rangeOf(t, ref)
	res, err := s.CellFormat(sheet1, rg.Row1, rg.Col1)
	if err != nil {
		t.Fatalf("CellFormat(%s): %v", ref, err)
	}
	return res.Code
}

// jsonString encodes a string as a JSON value.
func jsonString(t *testing.T, text string) string {
	t.Helper()
	b, err := json.Marshal(text)
	if err != nil {
		t.Fatal(err)
	}
	return string(b)
}

func TestCheckFormatCode(t *testing.T) {
	tests := []struct {
		code   string
		stored string
		id     int
	}{
		{"General", "", 0},
		{"general", "", 0},
		{"@", "", 49},
		{"  0.000  ", "0.000", 0},
		{`"€"#,##0.00;("€"#,##0.00)`, `"€"#,##0.00;("€"#,##0.00)`, 0},
		{"yyyy-mm-dd", "yyyy-mm-dd", 0},
		// A code of a built-in format is stored by its ID.
		{"0.00", "", 2},
		{"#,##0.00", "", 4},
		{"0%", "", 9},
		{"m/d/yyyy", "", 14},
		{"#,##0.00;(#,##0.00)", "", 39},
	}
	for _, tt := range tests {
		stored, id, err := checkFormatCode(tt.code)
		if err != nil || stored != tt.stored || id != tt.id {
			t.Errorf("checkFormatCode(%q) = %q, %d, %v; want %q, %d", tt.code, stored, id, err, tt.stored, tt.id)
		}
	}
	for _, bad := range []string{"", "   ", "abc", "[[[", "0.00e+00", `"unclosed`, strings.Repeat("0", 256)} {
		if _, _, err := checkFormatCode(bad); err == nil {
			t.Errorf("checkFormatCode(%q): no error", bad)
		}
	}
	if _, _, err := checkFormatCode(strings.Repeat("0", 255)); err != nil {
		t.Errorf("a code of 255 characters: %v", err)
	}
}

func TestSetStyleNumFmtCode(t *testing.T) {
	s := NewSession()
	mustSet(t, s, sheet1, "A1", "1234.567", "A2", "-1234.567", "A3", "45730.5", "A4", "0.125", "A5", "text", "A6", "7")
	before := dump(t, s, sheet1)

	tests := []struct {
		ref, code string
		display   string
		preset    string // CellStyle.numFmt
	}{
		{"A1", "0.0", "1234.6", "custom"},
		{"A2", `"€"#,##0.00;("€"#,##0.00)`, "(€1,234.57)", "custom"},
		{"A3", "yyyy-mm-dd", "2025-03-14", "custom"},
		{"A4", "0.0%", "12.5%", "custom"},
		{"A5", "0.00", "text", "custom"},
		// The codes of the presets give the presets.
		{"A6", `"$"#,##0.00`, "$7.00", "currency"},
	}
	for _, tt := range tests {
		res := mustStyle(t, s, tt.ref, `{"numFmtCode":`+jsonString(t, tt.code)+`}`)
		if res.Changed != 1 {
			t.Errorf("%s: changed = %d, want 1", tt.ref, res.Changed)
		}
		cell := cellsByRef(t, s, sheet1, 1, 1, 6, 1)[tt.ref]
		if cell.Display != tt.display || cell.Style == nil || cell.Style.NumFmt != tt.preset {
			t.Errorf("%s with %q: display %q style %+v, want %q and numFmt %q", tt.ref, tt.code, cell.Display, cell.Style, tt.display, tt.preset)
		}
		if got := mustCellFormat(t, s, tt.ref); got != tt.code {
			t.Errorf("CellFormat(%s) = %q, want %q", tt.ref, got, tt.code)
		}
	}

	// The same code again changes nothing and makes no step.
	depth := s.History().Depth
	if res := mustStyle(t, s, "A1", `{"numFmtCode":"0.0"}`); res.Changed != 0 || s.History().Depth != depth {
		t.Errorf("the same code: changed %d depth %d, want 0 and %d", res.Changed, s.History().Depth, depth)
	}

	// The formats are in the saved file.
	data, err := s.Save()
	if err != nil {
		t.Fatal(err)
	}
	s2 := NewSession()
	if _, err := s2.Open(data); err != nil {
		t.Fatal(err)
	}
	if got, want := dump(t, s2, sheet1), dump(t, s, sheet1); got != want {
		t.Errorf("state after save and open:\n%s\nwant:\n%s", got, want)
	}
	for _, tt := range tests {
		if got := mustCellFormat(t, s2, tt.ref); got != tt.code {
			t.Errorf("after save and open: CellFormat(%s) = %q, want %q", tt.ref, got, tt.code)
		}
	}

	// "General" removes the format. The other parts of the style stay.
	mustStyle(t, s, "A1", `{"bold":true}`)
	mustStyle(t, s, "A1:A6", `{"numFmtCode":"General"}`)
	if st := styleOf(t, s, "A1"); st.NumFmt != "" || !st.Bold {
		t.Errorf("A1 style = %+v, want bold with the general format", st)
	}
	mustStyle(t, s, "A1", `{"bold":false}`)
	if got := dump(t, s, sheet1); got != before {
		t.Errorf("state with the general format:\n%s\nwant:\n%s", got, before)
	}
}

func TestSetStyleNumFmtCodeErrors(t *testing.T) {
	s := NewSession()
	mustSet(t, s, sheet1, "A1", "1")
	depth := s.History().Depth
	for _, patch := range []string{
		`{"numFmtCode":""}`,
		`{"numFmtCode":"abc"}`,
		`{"numFmtCode":"0.00","numFmt":"number"}`,
	} {
		if _, err := s.SetStyle(sheet1, rangeOf(t, "A1"), patchFromJSON(t, patch)); err == nil {
			t.Errorf("patch %s: no error", patch)
		}
	}
	if _, err := decodePatch(`{"numFmtCode":5}`); err == nil {
		t.Errorf("a code that is a number: no error")
	}
	if got := s.History().Depth; got != depth {
		t.Errorf("depth = %d, want %d", got, depth)
	}
}

func TestCellFormat(t *testing.T) {
	s := NewSession()
	sh := s.file.Sheet(sheet1)
	for ref, st := range map[string]*werkbook.Style{
		"A1": {NumFmtID: 4},
		"A2": {NumFmtID: 49},
		"A3": {NumFmt: "general"},
		"A4": {NumFmtID: 99}, // an ID that the bridge does not know
		"A5": {NumFmt: "[$-409]d-mmm-yyyy"},
		"A6": {Font: &werkbook.Font{Bold: true}},
	} {
		if err := sh.SetStyle(ref, st); err != nil {
			t.Fatal(err)
		}
	}
	for ref, want := range map[string]string{
		"A1": "#,##0.00", "A2": "@", "A3": "General", "A4": "General", "A5": "[$-409]d-mmm-yyyy", "A6": "General",
		"Z99": "General", // no cell
	} {
		if got := mustCellFormat(t, s, ref); got != want {
			t.Errorf("CellFormat(%s) = %q, want %q", ref, got, want)
		}
	}
	if _, err := s.CellFormat("Nope", 1, 1); err == nil {
		t.Errorf("unknown sheet: no error")
	}
	if _, err := s.CellFormat(sheet1, 0, 1); err == nil {
		t.Errorf("row 0: no error")
	}
}

func TestFormatPreview(t *testing.T) {
	s := NewSession()
	mustSet(t, s, sheet1, "A1", "-5", "A2", "=A1*-2.5", "A3", "pen", "A4", "TRUE")
	depth := s.History().Depth
	at := func(ref string) *PreviewCell {
		rg := rangeOf(t, ref)
		return &PreviewCell{Sheet: sheet1, Row: rg.Row1, Col: rg.Col1}
	}
	tests := []struct {
		name    string
		code    string
		cell    *PreviewCell
		display string
		sample  bool
	}{
		{"a number cell", `"$"#,##0.00;("$"#,##0.00)`, at("A1"), "($5.00)", false},
		{"a formula cell", "0.000", at("A2"), "12.500", false},
		{"general", "General", at("A2"), "12.5", false},
		{"a negative number has no date", "m/d/yyyy", at("A1"), "########", false},
		// Cells with no number, and no cell, give a sample.
		{"a text cell", "#,##0.00", at("A3"), "1,234.57", true},
		{"a boolean cell", "0", at("A4"), "1235", true},
		{"an empty cell", "0.0", at("B9"), "1234.6", true},
		{"no cell", "0.00E+00", nil, "1.23E+03", true},
		{"a percent format", "0.0%", nil, "12.3%", true},
		{"a date format", "dddd, mmmm d, yyyy", nil, "Friday, March 14, 2025", true},
		{"a time format", "h:mm:ss AM/PM", nil, "1:30:55 PM", true},
		{"the text format", "@", nil, "1234.567", true},
	}
	for _, tt := range tests {
		res, err := s.FormatPreview(tt.code, tt.cell)
		if err != nil {
			t.Errorf("%s: %v", tt.name, err)
			continue
		}
		if res.Display != tt.display || res.Sample != tt.sample {
			t.Errorf("%s: %+v, want %q sample %v", tt.name, res, tt.display, tt.sample)
		}
	}
	if _, err := s.FormatPreview("abc", nil); err == nil {
		t.Errorf("a code that is not valid: no error")
	}
	if _, err := s.FormatPreview("0", &PreviewCell{Sheet: "Nope", Row: 1, Col: 1}); err == nil {
		t.Errorf("unknown sheet: no error")
	}
	if _, err := s.FormatPreview("0", &PreviewCell{Sheet: sheet1, Row: 0, Col: 1}); err == nil {
		t.Errorf("row 0: no error")
	}
	// A preview changes nothing.
	if got := s.History().Depth; got != depth {
		t.Errorf("depth = %d, want %d", got, depth)
	}
	if got := mustCellFormat(t, s, "A1"); got != "General" {
		t.Errorf("CellFormat(A1) = %q, want General", got)
	}
}

// TestTextFormatInput checks the input rules for a cell with the Text
// format: a number and a boolean stay the text that was typed.
func TestTextFormatInput(t *testing.T) {
	s := NewSession()
	mustSet(t, s, sheet1, "A1", "5")
	mustStyle(t, s, "A1:A6", `{"numFmtCode":"@"}`)
	if got := mustCellFormat(t, s, "A3"); got != "@" {
		t.Errorf("CellFormat(A3) = %q, want @", got)
	}
	mustSet(t, s, sheet1, "A2", "007", "A3", "true", "A4", "=1+2", "A5", "'12", "A6", " 1e3 ")
	cells := cellsByRef(t, s, sheet1, 1, 1, 6, 1)
	tests := []struct{ ref, typ, display string }{
		{"A1", "number", "5"}, // a number from before the format stays a number
		{"A2", "string", "007"},
		{"A3", "string", "true"},
		{"A4", "number", "3"}, // a formula is a formula
		{"A5", "string", "12"},
		{"A6", "string", " 1e3 "},
	}
	for _, tt := range tests {
		if c := cells[tt.ref]; c.Type != tt.typ || c.Display != tt.display {
			t.Errorf("%s: type %q display %q, want %q %q", tt.ref, c.Type, c.Display, tt.typ, tt.display)
		}
	}
	// A paste of text and a clear follow the same rules.
	mustPasteID(t, s, sheet1, "A2", "0042", "")
	if c := cellsByRef(t, s, sheet1, 2, 1, 2, 1)["A2"]; c.Type != "string" || c.Display != "0042" {
		t.Errorf("A2 after a paste = %+v, want the text 0042", c)
	}
	mustSet(t, s, sheet1, "A2", "")
	if c, ok := cellsByRef(t, s, sheet1, 2, 1, 2, 1)["A2"]; ok && c.Type != "empty" {
		t.Errorf("A2 after a clear = %+v, want an empty cell", c)
	}
	// The Text format is in the saved file.
	data, err := s.Save()
	if err != nil {
		t.Fatal(err)
	}
	s2 := NewSession()
	if _, err := s2.Open(data); err != nil {
		t.Fatal(err)
	}
	if res, err := s2.CellFormat(sheet1, 3, 1); err != nil || res.Code != "@" {
		t.Errorf("after save and open: CellFormat(A3) = %q, %v; want @", res.Code, err)
	}

	// With the general format again, the input rules are the usual ones.
	mustStyle(t, s, "A2", `{"numFmt":"general"}`)
	mustSet(t, s, sheet1, "A2", "007")
	if c := cellsByRef(t, s, sheet1, 2, 1, 2, 1)["A2"]; c.Type != "number" {
		t.Errorf("A2 with the general format = %+v, want a number", c)
	}
}
