package werkbook

import (
	"bytes"
	"testing"

	"github.com/jpoz/werkbook/ooxml"
)

func TestWithSpillCacheReadsUncachedFollower(t *testing.T) {
	data := &ooxml.WorkbookData{
		Sheets: []ooxml.SheetData{{Name: "Sheet1", Rows: []ooxml.RowData{
			{Num: 1, Cells: []ooxml.CellData{{Ref: "A1", Formula: "SEQUENCE(2)", FormulaRef: "A1:A2", IsDynamicArray: true, Value: "1"}}},
			{Num: 2, Cells: []ooxml.CellData{{Ref: "A2", IsSpillFollower: true, Type: "str"}}},
		}}},
	}
	var buf bytes.Buffer
	if err := ooxml.WriteWorkbook(&buf, data); err != nil {
		t.Fatal(err)
	}
	f, err := OpenReader(bytes.NewReader(buf.Bytes()), WithSpillCache())
	if err != nil {
		t.Fatal(err)
	}
	s := f.Sheet("Sheet1")
	if s.rows[2].cells[1].cachedSpillFollower {
		t.Fatal("A2 was marked cached without an XLSX value")
	}
	got, err := s.GetValue("A2")
	if err != nil || got.Type != TypeNumber || got.Number != 2 {
		t.Fatalf("A2 = %+v, %v; want live spill value 2", got, err)
	}
}

func TestWithSpillCachePreservesEmptyStringFollowers(t *testing.T) {
	for _, cellType := range []string{"str", "inlineStr", "s"} {
		t.Run(cellType, func(t *testing.T) {
			data := &ooxml.WorkbookData{
				Sheets: []ooxml.SheetData{{Name: "Sheet1", Rows: []ooxml.RowData{
					{Num: 1, Cells: []ooxml.CellData{{Ref: "A1", Formula: "SEQUENCE(2)", FormulaRef: "A1:A2", IsDynamicArray: true, Value: "1"}}},
					{Num: 2, Cells: []ooxml.CellData{{Ref: "A2", IsSpillFollower: true, Type: cellType, HasValue: true}}},
				}}},
			}
			var buf bytes.Buffer
			if err := ooxml.WriteWorkbook(&buf, data); err != nil {
				t.Fatal(err)
			}
			f, err := OpenReader(bytes.NewReader(buf.Bytes()), WithSpillCache())
			if err != nil {
				t.Fatal(err)
			}
			s := f.Sheet("Sheet1")
			got, err := s.GetValue("A2")
			if err != nil || got.Type != TypeString || got.String != "" || !s.rows[2].cells[1].cachedSpillFollower {
				t.Fatalf("A2 = %+v, %v; want cached empty string", got, err)
			}
		})
	}
}

func TestColumnStyleSpillRoundTrip(t *testing.T) {
	f := New()
	s := f.Sheet("Sheet1")
	money := &Style{NumFmt: `#,##0;(#,##0);"—"`}
	anchor := &Style{NumFmt: "0.00"}
	must := func(err error) {
		t.Helper()
		if err != nil {
			t.Fatal(err)
		}
	}
	must(s.SetColumnStyle("B", money))
	must(s.SetColumnWidth("B", 24))
	must(s.SetColumnStyle("Z", money))
	s.colWidths[25] = 0
	if s.MaxRow() != 0 || s.MaxCol() != 0 {
		t.Fatalf("column styling expanded sheet to %d rows, %d columns", s.MaxRow(), s.MaxCol())
	}
	must(s.SetValue("A1", 2))
	must(s.SetFormula("B1", "SEQUENCE(A1)"))
	must(s.SetStyle("B1", anchor))

	write := func(f *File) []byte {
		t.Helper()
		var buf bytes.Buffer
		_, err := f.WriteTo(&buf)
		must(err)
		return buf.Bytes()
	}
	read := func(data []byte) *ooxml.WorkbookData {
		t.Helper()
		got, err := ooxml.ReadWorkbook(bytes.NewReader(data), int64(len(data)))
		must(err)
		return got
	}
	loaded, err := OpenReader(bytes.NewReader(write(f)))
	must(err)
	s = loaded.Sheet("Sheet1")
	style, err := s.GetStyle("Z1048576")
	must(err)
	if style == nil || style.NumFmt != money.NumFmt || s.MaxCol() != 2 {
		t.Fatalf("empty column style %v, sheet max column %d", style, s.MaxCol())
	}
	width, err := s.GetColumnWidth("B")
	must(err)
	if width != 24 {
		t.Fatalf("B width = %v, want 24", width)
	}
	loaded.Recalculate()
	data := write(loaded)
	got := read(data)
	colWidths := got.Sheets[0].ColWidths
	if len(colWidths) != 3 || colWidths[1].Min != 25 || !colWidths[1].HasWidth || colWidths[1].Width != 0 ||
		colWidths[2].Min != 26 || colWidths[2].HasWidth {
		t.Fatalf("expected explicit zero width on Y and style only on Z: %+v", colWidths)
	}
	for i, ref := range []string{"B1", "B2"} {
		row := got.Sheets[0].Rows[i]
		cell := row.Cells[len(row.Cells)-1]
		want := []*Style{anchor, money}[i]
		if cell.Ref != ref || cell.StyleIdx == 0 || got.Styles[cell.StyleIdx].NumFmt != want.NumFmt || cell.IsSpillFollower != (i == 1) {
			t.Fatalf("row %d: unexpected cell %+v", i+1, cell)
		}
	}
	cached, err := OpenReader(bytes.NewReader(data), WithSpillCache())
	must(err)
	cachedSheet := cached.Sheet("Sheet1")
	style, err = cachedSheet.GetStyle("B2")
	must(err)
	if style == nil || style.NumFmt != money.NumFmt {
		t.Fatalf("cached B2 style = %+v, want %s", style, money.NumFmt)
	}
	cloned, err := New().CloneSheetFrom(cachedSheet, "Clone")
	must(err)
	style, err = cloned.GetStyle("B2")
	must(err)
	if style == nil || style.NumFmt != money.NumFmt {
		t.Fatalf("cloned B2 style = %+v, want %s", style, money.NumFmt)
	}
	cachedData := read(write(cached))
	cell := cachedData.Sheets[0].Rows[1].Cells[0]
	if cell.Ref != "B2" || cell.Value != "2" || !cell.IsSpillFollower || cell.StyleIdx == 0 || cachedData.Styles[cell.StyleIdx].NumFmt != money.NumFmt {
		t.Fatalf("cached B2 lost its follower style on save: %+v", cell)
	}
	duplicateStyle := len(got.Styles)
	got.Styles = append(got.Styles, got.Styles[got.Sheets[0].Rows[1].Cells[0].StyleIdx])
	got.Sheets[0].Rows[1].Cells[0].StyleIdx = duplicateStyle
	duplicateLoaded, err := fileFromData(got, openConfig{})
	must(err)
	must(duplicateLoaded.Sheet("Sheet1").SetValue("A1", 1))
	duplicateLoaded.Recalculate()
	if rows := read(write(duplicateLoaded)).Sheets[0].Rows; len(rows) != 1 {
		t.Fatalf("duplicate follower style left a physical row: %+v", rows)
	}
	loaded, err = OpenReader(bytes.NewReader(data))
	must(err)
	s = loaded.Sheet("Sheet1")
	must(s.SetValue("A1", 1))
	loaded.Recalculate()
	got = read(write(loaded))
	if len(got.Sheets[0].Rows) != 1 {
		t.Fatalf("shrinking spill left a physical row: %+v", got.Sheets[0].Rows)
	}

	must(s.SetValue("A1", 3))
	must(s.SetValue("B2", "blocked"))
	style, err = s.GetStyle("B2")
	must(err)
	if style != nil {
		t.Fatalf("plain value has style %+v, want nil", style)
	}
	loaded.Recalculate()
	value, err := s.GetValue("B1")
	must(err)
	if value.Type != TypeError || value.String != "#SPILL!" {
		t.Fatalf("B1 = %+v, want #SPILL!", value)
	}
	got = read(write(loaded))
	rows := got.Sheets[0].Rows
	if len(rows) != 2 || len(rows[1].Cells) != 1 || rows[1].Cells[0].IsSpillFollower || rows[1].Cells[0].StyleIdx != 0 {
		t.Fatalf("blocked spill emitted a follower: %+v", rows)
	}
}

func TestColumnStyleFollowsStructuralEdits(t *testing.T) {
	s := New().Sheet("Sheet1")
	style := &Style{NumFmt: "0.00"}
	if err := s.SetColumnStyle("B", style); err != nil {
		t.Fatal(err)
	}
	undo, err := s.InsertCols(2, 1)
	if err != nil {
		t.Fatal(err)
	}
	if got, _ := s.GetStyle("C1"); got != style {
		t.Fatalf("C1 style after insert = %v, want %v", got, style)
	}
	if err := undo.Undo(); err != nil {
		t.Fatal(err)
	}
	if got, _ := s.GetStyle("B1"); got != style {
		t.Fatalf("B1 style after undo = %v, want %v", got, style)
	}
	if got, _ := s.GetStyle("C1"); got != nil {
		t.Fatalf("C1 style after undo = %v, want nil", got)
	}
}

func TestExplicitSpillFollowerStyleSurvivesShrink(t *testing.T) {
	f := New()
	s := f.Sheet("Sheet1")
	style := &Style{NumFmt: "0.00"}
	must := func(err error) {
		t.Helper()
		if err != nil {
			t.Fatal(err)
		}
	}
	must(s.SetColumnStyle("B", &Style{NumFmt: "0.000"}))
	must(s.SetValue("A1", 2))
	must(s.SetFormula("B1", "SEQUENCE(A1)"))
	must(s.SetStyle("B2", style))
	f.Recalculate()
	var buf bytes.Buffer
	_, err := f.WriteTo(&buf)
	must(err)
	loaded, err := OpenReader(bytes.NewReader(buf.Bytes()))
	must(err)
	must(loaded.Sheet("Sheet1").SetValue("A1", 1))
	loaded.Recalculate()
	buf.Reset()
	_, err = loaded.WriteTo(&buf)
	must(err)
	saved, err := ooxml.ReadWorkbook(bytes.NewReader(buf.Bytes()), int64(buf.Len()))
	must(err)
	rows := saved.Sheets[0].Rows
	if len(rows) != 2 || len(rows[1].Cells) != 1 {
		t.Fatalf("expected a styled blank in row 2 after shrink, got %+v", rows)
	}
	cell := rows[1].Cells[0]
	if cell.Ref != "B2" || cell.Value != "" || cell.IsSpillFollower || cell.StyleIdx == 0 || saved.Styles[cell.StyleIdx].NumFmt != style.NumFmt {
		t.Fatalf("expected B2 to retain its explicit style after shrink, got %+v", cell)
	}
}

func TestStyleToStyleData_Nil(t *testing.T) {
	sd := styleToStyleData(nil)
	if sd != (ooxml.StyleData{}) {
		t.Fatalf("expected zero StyleData for nil style, got %+v", sd)
	}
}

func TestStyleToStyleData_Font(t *testing.T) {
	s := &Style{
		Font: &Font{
			Name:      "Arial",
			Size:      14,
			Bold:      true,
			Italic:    true,
			Underline: true,
			Color:     "FF0000",
		},
	}
	sd := styleToStyleData(s)
	if sd.FontName != "Arial" {
		t.Errorf("FontName = %q, want %q", sd.FontName, "Arial")
	}
	if sd.FontSize != 14 {
		t.Errorf("FontSize = %g, want %g", sd.FontSize, 14.0)
	}
	if !sd.FontBold {
		t.Error("FontBold = false, want true")
	}
	if !sd.FontItalic {
		t.Error("FontItalic = false, want true")
	}
	if !sd.FontUL {
		t.Error("FontUL = false, want true")
	}
	if sd.FontColor != "FFFF0000" {
		t.Errorf("FontColor = %q, want %q", sd.FontColor, "FFFF0000")
	}
}

func TestStyleToStyleData_Fill(t *testing.T) {
	s := &Style{Fill: &Fill{Color: "00FF00"}}
	sd := styleToStyleData(s)
	if sd.FillColor != "FF00FF00" {
		t.Errorf("FillColor = %q, want %q", sd.FillColor, "FF00FF00")
	}
}

func TestStyleToStyleData_Border(t *testing.T) {
	s := &Style{
		Border: &Border{
			Left:   BorderSide{Style: BorderThin, Color: "000000"},
			Right:  BorderSide{Style: BorderMedium, Color: "111111"},
			Top:    BorderSide{Style: BorderThick, Color: "222222"},
			Bottom: BorderSide{Style: BorderDashed, Color: "333333"},
		},
	}
	sd := styleToStyleData(s)
	if sd.BorderLeftStyle != "thin" {
		t.Errorf("BorderLeftStyle = %q, want %q", sd.BorderLeftStyle, "thin")
	}
	if sd.BorderLeftColor != "FF000000" {
		t.Errorf("BorderLeftColor = %q, want %q", sd.BorderLeftColor, "FF000000")
	}
	if sd.BorderRightStyle != "medium" {
		t.Errorf("BorderRightStyle = %q, want %q", sd.BorderRightStyle, "medium")
	}
	if sd.BorderTopStyle != "thick" {
		t.Errorf("BorderTopStyle = %q, want %q", sd.BorderTopStyle, "thick")
	}
	if sd.BorderBottomStyle != "dashed" {
		t.Errorf("BorderBottomStyle = %q, want %q", sd.BorderBottomStyle, "dashed")
	}
}

func TestStyleToStyleData_Alignment(t *testing.T) {
	s := &Style{
		Alignment: &Alignment{
			Horizontal: HAlignCenter,
			Vertical:   VAlignTop,
			WrapText:   true,
		},
	}
	sd := styleToStyleData(s)
	if sd.HAlign != "center" {
		t.Errorf("HAlign = %q, want %q", sd.HAlign, "center")
	}
	if sd.VAlign != "top" {
		t.Errorf("VAlign = %q, want %q", sd.VAlign, "top")
	}
	if !sd.WrapText {
		t.Error("WrapText = false, want true")
	}
}

func TestStyleToStyleData_NumFmt(t *testing.T) {
	s := &Style{NumFmt: "#,##0.00"}
	sd := styleToStyleData(s)
	if sd.NumFmt != "#,##0.00" {
		t.Errorf("NumFmt = %q, want %q", sd.NumFmt, "#,##0.00")
	}

	s2 := &Style{NumFmtID: 14}
	sd2 := styleToStyleData(s2)
	if sd2.NumFmtID != 14 {
		t.Errorf("NumFmtID = %d, want %d", sd2.NumFmtID, 14)
	}
}

func TestStyleDataToStyle_ZeroValue(t *testing.T) {
	s := styleDataToStyle(ooxml.StyleData{})
	if s != nil {
		t.Fatalf("expected nil for zero StyleData, got %+v", s)
	}
}

func TestStyleDataToStyle_RoundTrip(t *testing.T) {
	original := &Style{
		Font: &Font{
			Name:      "Times New Roman",
			Size:      12,
			Bold:      true,
			Italic:    false,
			Underline: true,
			Color:     "0000FF",
		},
		Fill: &Fill{Color: "FFFF00"},
		Border: &Border{
			Left:   BorderSide{Style: BorderThin, Color: "000000"},
			Bottom: BorderSide{Style: BorderDouble, Color: "FF0000"},
		},
		Alignment: &Alignment{
			Horizontal: HAlignRight,
			Vertical:   VAlignCenter,
			WrapText:   true,
		},
		NumFmt: "0.00%",
	}
	sd := styleToStyleData(original)
	result := styleDataToStyle(sd)

	if result.Font.Name != original.Font.Name {
		t.Errorf("Font.Name = %q, want %q", result.Font.Name, original.Font.Name)
	}
	if result.Font.Size != original.Font.Size {
		t.Errorf("Font.Size = %g, want %g", result.Font.Size, original.Font.Size)
	}
	if result.Font.Bold != original.Font.Bold {
		t.Errorf("Font.Bold = %v, want %v", result.Font.Bold, original.Font.Bold)
	}
	if result.Font.Underline != original.Font.Underline {
		t.Errorf("Font.Underline = %v, want %v", result.Font.Underline, original.Font.Underline)
	}
	if result.Font.Color != original.Font.Color {
		t.Errorf("Font.Color = %q, want %q", result.Font.Color, original.Font.Color)
	}
	if result.Fill.Color != original.Fill.Color {
		t.Errorf("Fill.Color = %q, want %q", result.Fill.Color, original.Fill.Color)
	}
	if result.Border.Left.Style != original.Border.Left.Style {
		t.Errorf("Border.Left.Style = %v, want %v", result.Border.Left.Style, original.Border.Left.Style)
	}
	if result.Border.Bottom.Style != original.Border.Bottom.Style {
		t.Errorf("Border.Bottom.Style = %v, want %v", result.Border.Bottom.Style, original.Border.Bottom.Style)
	}
	if result.Alignment.Horizontal != original.Alignment.Horizontal {
		t.Errorf("Alignment.Horizontal = %v, want %v", result.Alignment.Horizontal, original.Alignment.Horizontal)
	}
	if result.Alignment.WrapText != original.Alignment.WrapText {
		t.Errorf("Alignment.WrapText = %v, want %v", result.Alignment.WrapText, original.Alignment.WrapText)
	}
	if result.NumFmt != original.NumFmt {
		t.Errorf("NumFmt = %q, want %q", result.NumFmt, original.NumFmt)
	}
}

func TestSetGetStyle(t *testing.T) {
	f := New()
	s := f.Sheet("Sheet1")

	style := &Style{
		Font: &Font{Bold: true, Size: 16, Name: "Arial"},
		Fill: &Fill{Color: "FFFF00"},
	}
	if err := s.SetStyle("A1", style); err != nil {
		t.Fatal(err)
	}

	got, err := s.GetStyle("A1")
	if err != nil {
		t.Fatal(err)
	}
	if got != style {
		t.Error("GetStyle did not return the same pointer")
	}

	// Nonexistent cell returns nil.
	got2, err := s.GetStyle("Z99")
	if err != nil {
		t.Fatal(err)
	}
	if got2 != nil {
		t.Errorf("expected nil for nonexistent cell, got %+v", got2)
	}
}

func TestSetStyle_InvalidRef(t *testing.T) {
	f := New()
	s := f.Sheet("Sheet1")
	err := s.SetStyle("!!!", &Style{})
	if err == nil {
		t.Error("expected error for invalid cell ref")
	}
}

func TestGetStyle_InvalidRef(t *testing.T) {
	f := New()
	s := f.Sheet("Sheet1")
	_, err := s.GetStyle("!!!")
	if err == nil {
		t.Error("expected error for invalid cell ref")
	}
}

func TestCellStyleAccessor(t *testing.T) {
	f := New()
	s := f.Sheet("Sheet1")

	// Cell with no style.
	if err := s.SetValue("A1", "hello"); err != nil {
		t.Fatal(err)
	}
	for row := range s.Rows() {
		for _, c := range row.Cells() {
			if c.Style() != nil {
				t.Error("expected nil style for unstyled cell")
			}
		}
	}

	// Cell with style.
	style := &Style{Font: &Font{Bold: true}}
	if err := s.SetStyle("A1", style); err != nil {
		t.Fatal(err)
	}
	for row := range s.Rows() {
		for _, c := range row.Cells() {
			if c.Style() != style {
				t.Error("Style() did not return expected pointer")
			}
		}
	}
}

func TestSetRangeStyle(t *testing.T) {
	f := New()
	s := f.Sheet("Sheet1")

	style := &Style{Font: &Font{Bold: true}}
	if err := s.SetRangeStyle("A1:C3", style); err != nil {
		t.Fatal(err)
	}

	// Verify all cells in the range have the style.
	for _, ref := range []string{"A1", "B1", "C1", "A2", "B2", "C2", "A3", "B3", "C3"} {
		got, err := s.GetStyle(ref)
		if err != nil {
			t.Fatalf("GetStyle(%s): %v", ref, err)
		}
		if got != style {
			t.Errorf("GetStyle(%s) did not return expected style", ref)
		}
	}
}

func TestSetRangeStyle_SingleCell(t *testing.T) {
	f := New()
	s := f.Sheet("Sheet1")
	style := &Style{Fill: &Fill{Color: "FF0000"}}
	if err := s.SetRangeStyle("B2", style); err != nil {
		t.Fatal(err)
	}
	got, _ := s.GetStyle("B2")
	if got != style {
		t.Error("single-cell range did not apply style")
	}
}

func TestSetRangeStyle_Reversed(t *testing.T) {
	f := New()
	s := f.Sheet("Sheet1")
	style := &Style{Font: &Font{Italic: true}}
	if err := s.SetRangeStyle("C3:A1", style); err != nil {
		t.Fatal(err)
	}
	got, _ := s.GetStyle("A1")
	if got != style {
		t.Error("reversed range did not apply style to A1")
	}
	got2, _ := s.GetStyle("C3")
	if got2 != style {
		t.Error("reversed range did not apply style to C3")
	}
}

func TestSetRangeStyle_Invalid(t *testing.T) {
	f := New()
	s := f.Sheet("Sheet1")
	err := s.SetRangeStyle("!!!:B2", &Style{})
	if err == nil {
		t.Error("expected error for invalid range")
	}
}

func TestSetRangeStyle_CreatesEmptyCells(t *testing.T) {
	f := New()
	s := f.Sheet("Sheet1")
	style := &Style{Font: &Font{Bold: true}}
	_ = s.SetRangeStyle("A1:B2", style)

	// All cells should exist even though no values were set.
	for _, ref := range []string{"A1", "A2", "B1", "B2"} {
		got, _ := s.GetStyle(ref)
		if got == nil {
			t.Errorf("cell %s should have been created with style", ref)
		}
	}
}

func TestRGBConversions(t *testing.T) {
	if got := rgbToARGB("FF0000"); got != "FFFF0000" {
		t.Errorf("rgbToARGB = %q, want FFFF0000", got)
	}
	if got := rgbToARGB(""); got != "" {
		t.Errorf("rgbToARGB empty = %q, want empty", got)
	}
	if got := argbToRGB("FFFF0000"); got != "FF0000" {
		t.Errorf("argbToRGB = %q, want FF0000", got)
	}
	if got := argbToRGB("FF00"); got != "FF00" {
		t.Errorf("argbToRGB short = %q, want FF00 (passthrough)", got)
	}
}
