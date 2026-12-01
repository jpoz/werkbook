package werkbook_test

import (
	"path/filepath"
	"reflect"
	"testing"

	"github.com/jpoz/werkbook"
)

func TestChartUndoOfAddedChart(t *testing.T) {
	_, s := chartFixture(t)
	addTestChart(t, s, "Sales")
	addTestChart(t, s, "Cost")
	before := s.Charts()

	c := s.Charts()[0]
	c.Type = werkbook.ChartLine
	c.Title = "Edited"
	c.Anchor = "G4"
	set, err := s.SetChart(0, c)
	if err != nil {
		t.Fatalf("SetChart: %v", err)
	}
	removed, err := s.RemoveChart(0)
	if err != nil {
		t.Fatalf("RemoveChart: %v", err)
	}
	if got := s.Charts(); len(got) != 1 || got[0].Title != "Cost" {
		t.Fatalf("Charts after RemoveChart = %+v", got)
	}

	// The undo values are valid in reverse order only.
	if err := set.Undo(); err == nil {
		t.Fatal("Undo of SetChart before the undo of the later RemoveChart: no error")
	}
	if err := removed.Undo(); err != nil {
		t.Fatalf("Undo of RemoveChart: %v", err)
	}
	if got := s.Charts(); len(got) != 2 || got[0].Title != "Edited" || got[1].Title != "Cost" {
		t.Fatalf("Charts after the undo of RemoveChart = %+v", got)
	}
	if err := removed.Undo(); err == nil {
		t.Error("second Undo of RemoveChart: no error")
	}
	if err := set.Undo(); err != nil {
		t.Fatalf("Undo of SetChart: %v", err)
	}
	if got := s.Charts(); !reflect.DeepEqual(got, before) {
		t.Errorf("Charts after both undos:\n got %+v\nwant %+v", got, before)
	}
}

func TestChartUndoRefusesAChangedWorkbook(t *testing.T) {
	_, s := chartFixture(t)
	addTestChart(t, s, "Sales")
	u, err := s.RemoveChart(0)
	if err != nil {
		t.Fatalf("RemoveChart: %v", err)
	}
	if err := s.SetValue("A1", "changed"); err != nil {
		t.Fatal(err)
	}
	if err := u.Undo(); err == nil {
		t.Fatal("Undo on a workbook that changed after the edit: no error")
	}
	if got := s.Charts(); len(got) != 0 {
		t.Errorf("an Undo that failed changed the charts: %+v", got)
	}
}

// TestChartUndoOfFileChart checks that the undo of an edit of a chart of an
// opened file gives a file with the parts of the file from before the edit.
func TestChartUndoOfFileChart(t *testing.T) {
	for _, file := range chartCorpusFiles(t) {
		f, err := werkbook.Open(file)
		if err != nil {
			t.Fatalf("%s: Open: %v", file, err)
		}
		s := firstChartSheet(t, file, f)
		before := s.Charts()
		unchanged := zipEntries(t, saveChartFile(t, f))
		mark := f.ChangeMark()

		// A legend that is removed and a title that changes: a SetChart
		// with the old settings does not give the old bytes for them.
		c := s.Charts()[0]
		c.Title = "Edited title"
		c.Legend = werkbook.ChartLegendNone
		set, err := s.SetChart(0, c)
		if err != nil {
			t.Fatalf("%s: SetChart: %v", file, err)
		}
		removed, err := s.RemoveChart(0)
		if err != nil {
			t.Fatalf("%s: RemoveChart: %v", file, err)
		}
		if got := len(s.Charts()); got != len(before)-1 {
			t.Fatalf("%s: %d charts after RemoveChart, want %d", file, got, len(before)-1)
		}

		if err := removed.Undo(); err != nil {
			t.Fatalf("%s: Undo of RemoveChart: %v", file, err)
		}
		got := s.Charts()
		if len(got) != len(before) || got[0].Title != "Edited title" || got[0].Legend != werkbook.ChartLegendNone {
			t.Fatalf("%s: Charts after the undo of RemoveChart = %+v", file, got)
		}
		// The edit of the chart is still in the file that is saved.
		reopened, err := werkbook.Open(saveChartFile(t, f))
		if err != nil {
			t.Fatalf("%s: Open of the saved file: %v", file, err)
		}
		if got := reopened.Sheet(s.Name()).Charts(); len(got) != len(before) || got[0].Title != "Edited title" {
			t.Errorf("%s: reopened charts after the undo of RemoveChart = %+v", file, got)
		}

		if err := set.Undo(); err != nil {
			t.Fatalf("%s: Undo of SetChart: %v", file, err)
		}
		if got := s.Charts(); !reflect.DeepEqual(got, before) {
			t.Errorf("%s: Charts after both undos:\n got %+v\nwant %+v", file, got, before)
		}
		if got := f.ChangeMark(); got != mark {
			t.Errorf("%s: change mark after both undos = %d, want %d", file, got, mark)
		}
		if got := zipEntries(t, saveChartFile(t, f)); !reflect.DeepEqual(got, unchanged) {
			t.Errorf("%s: the file after both undos is not the file from before the edits", file)
		}
	}
}

// TestSetChartOfSharedChartPart checks that a sheet that shows the same
// chart part as another sheet has the change of that sheet.
func TestSetChartOfSharedChartPart(t *testing.T) {
	file := filepath.Join("testdata", "charts", "libreoffice", "basic.xlsx")
	f, err := werkbook.Open(file)
	if err != nil {
		t.Fatal(err)
	}
	s := firstChartSheet(t, file, f)
	if _, err := f.CopySheet(s.Name(), "Copy"); err != nil {
		t.Fatalf("CopySheet: %v", err)
	}
	cp := f.Sheet("Copy")
	if len(cp.Charts()) == 0 {
		t.Skip("CopySheet does not share the drawing part")
	}
	old := cp.Charts()[0].Title

	c := s.Charts()[0]
	c.Title = "Shared edit"
	u, err := s.SetChart(0, c)
	if err != nil {
		t.Fatalf("SetChart: %v", err)
	}
	if got := cp.Charts()[0].Title; got != "Shared edit" {
		t.Errorf("title on the copy after SetChart = %q, want %q", got, "Shared edit")
	}
	if err := u.Undo(); err != nil {
		t.Fatalf("Undo: %v", err)
	}
	if got := cp.Charts()[0].Title; got != old {
		t.Errorf("title on the copy after the undo = %q, want %q", got, old)
	}
	if got := s.Charts()[0].Title; got != old {
		t.Errorf("title after the undo = %q, want %q", got, old)
	}
}

// TestChartUndoAfterStructuralUndo checks that the undo of a chart edit
// does not put back charts that a structural edit moved in the meantime:
// the undo of that edit gives the sheet other chart values.
func TestChartUndoAfterStructuralUndo(t *testing.T) {
	_, s := chartFixture(t)
	addTestChart(t, s, "Sales")
	addTestChart(t, s, "Cost")
	before := s.Charts()

	c := s.Charts()[0]
	c.Title = "Edited"
	set, err := s.SetChart(0, c)
	if err != nil {
		t.Fatalf("SetChart: %v", err)
	}
	rows, err := s.InsertRows(1, 3)
	if err != nil {
		t.Fatalf("InsertRows: %v", err)
	}
	if got := s.Charts()[1].Anchor; got != "E5" {
		t.Fatalf("anchor of the second chart after InsertRows = %s, want E5", got)
	}
	if err := rows.Undo(); err != nil {
		t.Fatalf("Undo of InsertRows: %v", err)
	}
	if err := set.Undo(); err != nil {
		t.Fatalf("Undo of SetChart: %v", err)
	}
	if got := s.Charts(); !reflect.DeepEqual(got, before) {
		t.Errorf("Charts after the undos:\n got %+v\nwant %+v", got, before)
	}
}
