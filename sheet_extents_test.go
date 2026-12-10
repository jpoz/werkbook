package werkbook

import "testing"

func TestStoredSheetExtentsAfterStructuralEdits(t *testing.T) {
	f := New()
	s := f.Sheet("Sheet1")
	check := func(sheet *Sheet, row, col int) {
		t.Helper()
		if r, c := sheet.MaxRow(), sheet.MaxCol(); r != row || c != col {
			t.Fatalf("%s extents = (%d, %d), want (%d, %d)", sheet.Name(), r, c, row, col)
		}
	}
	check(s, 0, 0)
	if err := s.SetValue("J10", 1); err != nil {
		t.Fatal(err)
	}
	if err := s.SetRowHeight(15, 20); err != nil {
		t.Fatal(err)
	}
	check(s, 15, 10)
	if err := s.SetRowHeight(15, 0); err != nil {
		t.Fatal(err)
	}
	check(s, 10, 10)

	tests := []struct {
		edit func(int, int) (*StructuralUndo, error)
		row  int
		col  int
	}{
		{s.InsertRows, 11, 10},
		{s.InsertCols, 10, 11},
		{s.DeleteRows, 0, 0},
		{s.DeleteCols, 0, 0},
	}
	for _, tt := range tests {
		undo, err := tt.edit(10, 1)
		if err != nil {
			t.Fatal(err)
		}
		check(s, tt.row, tt.col)
		if err := undo.Undo(); err != nil {
			t.Fatal(err)
		}
		check(s, 10, 10)
	}

	copy, err := f.CloneSheetFrom(s, "Copy")
	if err != nil {
		t.Fatal(err)
	}
	check(copy, 10, 10)
	if err := copy.RestoreCell(10, 10, CellSnapshot{}); err != nil {
		t.Fatal(err)
	}
	check(copy, 0, 0)
	if err := copy.SetStyle("Z20", &Style{NumFmt: "0.00"}); err != nil {
		t.Fatal(err)
	}
	check(copy, 20, 26)
	check(s, 10, 10)
}
