package bridge

import (
	"reflect"
	"testing"

	werkbook "github.com/jpoz/werkbook"
)

// spillSession has a category list in C2:C6 with amounts in G2:G6, and a
// spilled list of the categories at Q11 (food, fuel, rent).
func spillSession(t *testing.T) *Session {
	t.Helper()
	s := NewSession()
	mustSet(t, s, sheet1,
		"C2", "food", "G2", "10",
		"C3", "rent", "G3", "20",
		"C4", "food", "G4", "30",
		"C5", "fuel", "G5", "40",
		"C6", "rent", "G6", "50",
		"Q11", `=SORT(UNIQUE(FILTER(C2:C100,C2:C100<>"")))`,
	)
	return s
}

func TestSpillOperatorInput(t *testing.T) {
	s := spillSession(t)
	mustSet(t, s, sheet1, "R11", "=SUMIF(C:C,Q11#,G:G)", "T11", "=COUNTA(Q11#)")

	check := func(when string) {
		t.Helper()
		cells := cellsByRef(t, s, sheet1, 11, 17, 14, 20)
		for ref, want := range map[string]string{"R11": "40", "R12": "40", "R13": "70", "T11": "3"} {
			if got := cells[ref].Display; got != want {
				t.Errorf("%s: %s shows %q, want %q", when, ref, got, want)
			}
		}
		// The editor shows the operator form, also for a formula from a file.
		if got := cells["R11"].Input; got != "=SUMIF(C:C,Q11#,G:G)" {
			t.Errorf("%s: input of R11 = %q", when, got)
		}
		if !cells["R12"].Spill || !cells["R13"].Spill {
			t.Errorf("%s: R12 and R13 must be spill cells", when)
		}
	}
	check("after the edit")

	data, err := s.Save()
	if err != nil {
		t.Fatalf("Save: %v", err)
	}
	if _, err := s.Open(data); err != nil {
		t.Fatalf("Open: %v", err)
	}
	check("after save and open")

	// A new category: the two formulas follow with no edit.
	mustSet(t, s, sheet1, "C7", "art", "G7", "5")
	cells := cellsByRef(t, s, sheet1, 11, 17, 14, 20)
	if cells["R11"].Display != "5" || cells["R14"].Display != "70" || cells["T11"].Display != "4" {
		t.Errorf("after a new category: R11=%q R14=%q T11=%q", cells["R11"].Display, cells["R14"].Display, cells["T11"].Display)
	}
}

func TestSpillRange(t *testing.T) {
	s := spillSession(t)
	mustSet(t, s, sheet1, "A1", "=1+1", "B120", "=SEQUENCE(2,3)", "D30", "=SEQUENCE(3)", "D31", "x")

	spill := func(ref string) *Range {
		t.Helper()
		col, row, err := werkbook.CellNameToCoordinates(ref)
		if err != nil {
			t.Fatal(err)
		}
		res, err := s.SpillRange(sheet1, row, col)
		if err != nil {
			t.Fatalf("SpillRange(%s): %v", ref, err)
		}
		return res.Range
	}
	want := func(ref string, rg *Range) {
		t.Helper()
		got := spill(ref)
		if (got == nil) != (rg == nil) || (got != nil && *got != *rg) {
			t.Errorf("SpillRange(%s) = %+v, want %+v", ref, got, rg)
		}
	}
	list := &Range{Row1: 11, Col1: 17, Row2: 13, Col2: 17}
	want("Q11", list) // the cell of the formula
	want("Q12", list)
	want("Q13", list) // the last cell
	want("Q14", nil)  // the cell after the range
	want("Q10", nil)
	want("P12", nil)
	block := &Range{Row1: 120, Col1: 2, Row2: 121, Col2: 4}
	want("B120", block)
	want("D121", block)
	want("E121", nil)
	want("A1", nil)  // a formula with one result cell
	want("C2", nil)  // a value
	want("Z99", nil) // an empty cell
	want("D30", nil) // a blocked spill (#SPILL!)
	want("D32", nil)

	// The range follows the data.
	mustSet(t, s, sheet1, "C7", "art")
	want("Q14", &Range{Row1: 11, Col1: 17, Row2: 14, Col2: 17})

	if _, err := s.SpillRange("Nope", 1, 1); err == nil {
		t.Error("SpillRange of a missing sheet: no error")
	}
	if _, err := s.SpillRange(sheet1, 0, 1); err == nil {
		t.Error("SpillRange of row 0: no error")
	}
}

// Ctrl+arrow in a spilled list goes to its last cell (the end of the list
// is the question of the feedback that asked for SpillRange).
func TestFindEdgeInSpilledList(t *testing.T) {
	s := spillSession(t)
	if got := edge(t, s, "Q11", 1, 0); got != "Q13" {
		t.Errorf("down from the anchor: %s, want Q13", got)
	}
	if got := edge(t, s, "Q13", -1, 0); got != "Q11" {
		t.Errorf("up from the last cell: %s, want Q11", got)
	}
}

func TestGetValues(t *testing.T) {
	s := spillSession(t)
	mustSet(t, s, sheet1, "A1", "=1/4", "A2", "TRUE", "B1", "=1/0", "B2", "'007", "R11", "=SUMIF(C:C,Q11#,G:G)")
	// A number format does not change the value.
	if _, err := s.SetStyle(sheet1, Range{Row1: 1, Col1: 1, Row2: 1, Col2: 1}, StylePatch{NumFmt: strPtr("percent")}); err != nil {
		t.Fatalf("SetStyle: %v", err)
	}

	got, err := s.GetValues(sheet1, 1, 1, 3, 3)
	if err != nil {
		t.Fatalf("GetValues: %v", err)
	}
	want := [][]any{
		{0.25, "#DIV/0!", nil},
		{true, "007", "food"},
		{nil, nil, "rent"},
	}
	if !reflect.DeepEqual(got, want) {
		t.Errorf("GetValues(A1:C3) = %#v, want %#v", got, want)
	}

	// Spilled cells, the cells after them, and corners in any order.
	got, err = s.GetValues(sheet1, 14, 18, 11, 17)
	if err != nil {
		t.Fatalf("GetValues: %v", err)
	}
	want = [][]any{{"food", 40.0}, {"fuel", 40.0}, {"rent", 70.0}, {nil, nil}}
	if !reflect.DeepEqual(got, want) {
		t.Errorf("GetValues(Q11:R14) = %#v, want %#v", got, want)
	}

	// A range after the used range has the full shape, with empty cells.
	got, err = s.GetValues(sheet1, 5000, 100, 5001, 101)
	if err != nil || !reflect.DeepEqual(got, [][]any{{nil, nil}, {nil, nil}}) {
		t.Errorf("GetValues after the used range = %#v, %v", got, err)
	}

	if _, err := s.GetValues(sheet1, 1, 1, werkbook.MaxRows, werkbook.MaxColumns); err == nil {
		t.Error("GetValues of the full sheet: no error")
	}
	if _, err := s.GetValues("Nope", 1, 1, 1, 1); err == nil {
		t.Error("GetValues of a missing sheet: no error")
	}
	if _, err := s.GetValues(sheet1, 0, 1, 1, 1); err == nil {
		t.Error("GetValues of row 0: no error")
	}
}

// A spill that is blocked after the workbook came from a file has no range:
// the range that the file stored for the formula must not count.
func TestSpillRangeOfBlockedSpillFromFile(t *testing.T) {
	s := spillSession(t)
	data, err := s.Save()
	if err != nil {
		t.Fatalf("Save: %v", err)
	}
	if _, err := s.Open(data); err != nil {
		t.Fatalf("Open: %v", err)
	}
	if res, err := s.SpillRange(sheet1, 12, 17); err != nil || res.Range == nil || *res.Range != (Range{Row1: 11, Col1: 17, Row2: 13, Col2: 17}) {
		t.Fatalf("SpillRange(Q12) after open = %+v, %v", res.Range, err)
	}

	mustSet(t, s, sheet1, "Q12", "blocker")
	cells := cellsByRef(t, s, sheet1, 11, 17, 13, 17)
	if got := cells["Q11"].Display; got != "#SPILL!" {
		t.Fatalf("Q11 shows %q, want #SPILL!", got)
	}
	if cells["Q12"].Spill {
		t.Error("Q12 has its own value and must not be a spill cell")
	}
	for _, ref := range []string{"Q11", "Q12", "Q13"} {
		col, row, _ := werkbook.CellNameToCoordinates(ref)
		if res, err := s.SpillRange(sheet1, row, col); err != nil || res.Range != nil {
			t.Errorf("SpillRange(%s) of a blocked spill = %+v, %v", ref, res.Range, err)
		}
	}

	// The spill comes back when the blocker goes away.
	mustSet(t, s, sheet1, "Q12", "")
	if res, err := s.SpillRange(sheet1, 13, 17); err != nil || res.Range == nil {
		t.Errorf("SpillRange(Q13) after the blocker went away = %+v, %v", res.Range, err)
	}
}
