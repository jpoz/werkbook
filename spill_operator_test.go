package werkbook_test

import (
	"path/filepath"
	"strconv"
	"strings"
	"testing"

	werkbook "github.com/jpoz/werkbook"
)

// The spill operator (A1#) is the operator form of ANCHORARRAY(A1): the full
// array that the dynamic array formula in A1 spills.

func spillOperatorWorkbook(t *testing.T) (*werkbook.File, *werkbook.Sheet) {
	t.Helper()
	f := werkbook.New(werkbook.FirstSheet("Sheet1"))
	s := f.Sheet("Sheet1")
	rows := []struct {
		cat    string
		amount float64
	}{{"food", 10}, {"rent", 20}, {"food", 30}, {"fuel", 40}, {"rent", 50}}
	for i, r := range rows {
		mustSetValue(t, s, "C"+strconv.Itoa(i+2), r.cat)
		mustSetValue(t, s, "G"+strconv.Itoa(i+2), r.amount)
	}
	mustSetFormula(t, s, "Q11", `SORT(UNIQUE(FILTER(C2:C100,C2:C100<>"")))`)
	return f, s
}

func wantNumber(t *testing.T, s *werkbook.Sheet, cell string, want float64) {
	t.Helper()
	v, err := s.GetValue(cell)
	if err != nil {
		t.Fatalf("GetValue(%s): %v", cell, err)
	}
	if v.Type != werkbook.TypeNumber || v.Number != want {
		t.Errorf("%s = %#v, want number %v", cell, v, want)
	}
}

func TestSpillOperatorEvaluates(t *testing.T) {
	_, s := spillOperatorWorkbook(t)
	// The formula of the feedback: one formula that follows the size of the
	// spilled category list.
	mustSetFormula(t, s, "R11", `SUMIF(C:C,Q11#,G:G)`)
	mustSetFormula(t, s, "T11", `COUNTA(Q11#)`)
	mustSetFormula(t, s, "T12", `ROWS($Q$11#)`)
	mustSetFormula(t, s, "T13", `INDEX(Q11#,3)`)
	mustSetFormula(t, s, "T14", `SUM(R11#)`)

	// Q11:Q13 is food, fuel, rent.
	wantNumber(t, s, "R11", 40)
	wantNumber(t, s, "R12", 40)
	wantNumber(t, s, "R13", 70)
	wantNumber(t, s, "T11", 3)
	wantNumber(t, s, "T12", 3)
	if v, _ := s.GetValue("T13"); v.Type != werkbook.TypeString || v.String != "rent" {
		t.Errorf("T13 = %#v, want rent", v)
	}
	wantNumber(t, s, "T14", 150)

	// A new category makes the list and all its readers one row longer.
	mustSetValue(t, s, "C7", "art")
	mustSetValue(t, s, "G7", 5.0)
	wantNumber(t, s, "T11", 4)
	wantNumber(t, s, "R11", 5) // art
	wantNumber(t, s, "R14", 70)
	wantNumber(t, s, "T14", 155)
}

func TestSpillOperatorNeighborCases(t *testing.T) {
	_, s := spillOperatorWorkbook(t)
	// A cell with a value and no formula: the operator gives the value.
	mustSetValue(t, s, "A1", 7.0)
	mustSetFormula(t, s, "B1", `A1#+1`)
	wantNumber(t, s, "B1", 8)
	// An empty cell.
	mustSetFormula(t, s, "B2", `COUNTA(Z99#)`)
	wantNumber(t, s, "B2", 0)
	// A reference to a cell of the spill that is not the anchor gives the
	// value of that cell, not the array.
	mustSetFormula(t, s, "B3", `ROWS(Q12#)`)
	wantNumber(t, s, "B3", 1)
	// A blocked spill has an error in its anchor.
	mustSetValue(t, s, "Q12", "blocker")
	if v, _ := s.GetValue("Q11"); v.Type != werkbook.TypeError || v.String != "#SPILL!" {
		t.Fatalf("Q11 = %#v, want #SPILL!", v)
	}
	// An error literal after an operator or a comma is not the operator.
	mustSetFormula(t, s, "B5", `IFERROR(1/0,0)+ISNA(#N/A)`)
	wantNumber(t, s, "B5", 1)
	// The operator with no reference before it is not a formula.
	mustSetFormula(t, s, "B6", `SUM(A1)#`)
	if v, _ := s.GetValue("B6"); v.Type != werkbook.TypeError {
		t.Errorf("B6 = %#v, want an error", v)
	}
}

func TestSpillOperatorRoundTrip(t *testing.T) {
	f, s := spillOperatorWorkbook(t)
	mustSetFormula(t, s, "R11", `SUMIF(C:C,Q11#,G:G)`)
	mustSetFormula(t, s, "T11", `COUNTA($Q$11#)&" of "&ROWS(Sheet1!Q11#)`)
	wantNumber(t, s, "R13", 70)

	path := filepath.Join(t.TempDir(), "spill-operator.xlsx")
	if err := f.SaveAs(path); err != nil {
		t.Fatalf("SaveAs: %v", err)
	}

	// A file has no operator form: Excel reads only the function form.
	sheetXML := string(readSheetXML(t, path, "xl/worksheets/sheet1.xml"))
	for _, want := range []string{
		`SUMIF(C:C,_xlfn.ANCHORARRAY(Q11),G:G)`,
		`COUNTA(_xlfn.ANCHORARRAY($Q$11))&amp;&#34; of &#34;&amp;ROWS(_xlfn.ANCHORARRAY(Sheet1!Q11))`,
	} {
		if !strings.Contains(sheetXML, want) {
			t.Errorf("sheet XML does not have %s\nxml: %s", want, sheetXML)
		}
	}
	if strings.Contains(sheetXML, "Q11#") {
		t.Errorf("sheet XML has the operator form: %s", sheetXML)
	}

	f2, err := werkbook.Open(path)
	if err != nil {
		t.Fatalf("Open: %v", err)
	}
	s2 := f2.Sheet("Sheet1")
	f2.Recalculate()
	wantNumber(t, s2, "R11", 40)
	wantNumber(t, s2, "R12", 40)
	wantNumber(t, s2, "R13", 70)
	if v, _ := s2.GetValue("T11"); v.Type != werkbook.TypeString || v.String != "3 of 3" {
		t.Errorf("T11 after open = %#v, want 3 of 3", v)
	}
	// A formula from a file has the function form, as before.
	if got, _ := s2.GetFormula("R11"); got != `SUMIF(C:C,ANCHORARRAY(Q11),G:G)` {
		t.Errorf("R11 formula after open = %q", got)
	}
}
