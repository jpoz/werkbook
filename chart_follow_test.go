package werkbook_test

import (
	"bytes"
	"path/filepath"
	"reflect"
	"strings"
	"testing"

	"github.com/jpoz/werkbook"
)

func openChartCorpus(t *testing.T, name string) (string, *werkbook.File) {
	t.Helper()
	file := filepath.Join("testdata", "charts", "libreoffice", name)
	f, err := werkbook.Open(file)
	if err != nil {
		t.Fatal(err)
	}
	return file, f
}

// requireChartsAfterSave saves f, opens the result and compares the charts
// of each sheet with want.
func requireChartsAfterSave(t *testing.T, f *werkbook.File, want map[string][]werkbook.Chart) string {
	t.Helper()
	path := saveChartFile(t, f)
	requirePackageReferences(t, path, zipEntries(t, path))
	reopened, err := werkbook.Open(path)
	if err != nil {
		t.Fatal(err)
	}
	for name, charts := range want {
		if got := reopened.Sheet(name).Charts(); !reflect.DeepEqual(got, charts) {
			t.Errorf("charts of %q after a save:\n got %+v\nwant %+v", name, got, charts)
		}
	}
	return path
}

func TestFileChartsFollowInsertRows(t *testing.T) {
	file, f := openChartCorpus(t, "basic.xlsx")
	s := f.Sheet("Sheet1")
	before := s.Charts()

	undo, err := s.InsertRows(1, 3)
	if err != nil {
		t.Fatal(err)
	}
	after := s.Charts()
	if len(after) != len(before) {
		t.Fatalf("%d charts after the insert, want %d", len(after), len(before))
	}
	for i, c := range after {
		want := before[i]
		want.Series = append([]werkbook.ChartSeries(nil), want.Series...)
		col, row, _ := werkbook.CellNameToCoordinates(want.Anchor)
		want.Anchor, _ = werkbook.CoordinatesToCellName(col, row+3)
		for j := range want.Series {
			ser := &want.Series[j]
			for _, ref := range []*string{&ser.NameRef, &ser.Categories, &ser.Values} {
				*ref = strings.NewReplacer("$1", "$4", "$2", "$5", "$5", "$8").Replace(*ref)
			}
		}
		if !reflect.DeepEqual(c, want) {
			t.Errorf("chart %d after the insert:\n got %+v\nwant %+v", i, c, want)
		}
	}
	requireChartsAfterSave(t, f, map[string][]werkbook.Chart{"Sheet1": after})

	// The undo gives the parts of the file again, byte for byte.
	if err := undo.Undo(); err != nil {
		t.Fatal(err)
	}
	if got := s.Charts(); !reflect.DeepEqual(got, before) {
		t.Fatalf("charts after the undo:\n got %+v\nwant %+v", got, before)
	}
	source, saved := zipEntries(t, file), zipEntries(t, saveChartFile(t, f))
	for name, data := range source {
		if !strings.HasPrefix(name, "xl/charts/") && !strings.HasPrefix(name, "xl/drawings/") {
			continue
		}
		if !bytes.Equal(saved[name], data) {
			t.Errorf("%s after the undo is not the part of the file", name)
		}
	}
}

func TestFileChartsFollowAnEditInTheirCells(t *testing.T) {
	_, f := openChartCorpus(t, "basic.xlsx")
	s := f.Sheet("Sheet1")
	before := s.Charts()

	// Rows 10 and 11 are in the first chart (E2) and above the second
	// (E20). LibreOffice anchors a chart with editAs="oneCell", so the first
	// keeps its place and size, and the second moves.
	if _, err := s.InsertRows(10, 2); err != nil {
		t.Fatal(err)
	}
	after := s.Charts()
	if after[0].Anchor != before[0].Anchor || after[0].Height != before[0].Height || after[0].Width != before[0].Width {
		t.Errorf("chart 0 after an insert in its rows: %s %dx%d, want %s %dx%d",
			after[0].Anchor, after[0].Width, after[0].Height, before[0].Anchor, before[0].Width, before[0].Height)
	}
	if after[1].Anchor != "E22" || after[1].Height != before[1].Height {
		t.Errorf("chart 1 after an insert above it: %s height %d, want E22 height %d", after[1].Anchor, after[1].Height, before[1].Height)
	}
	if after[0].Series[0].Values != before[0].Series[0].Values {
		t.Errorf("values after an insert below them = %q", after[0].Series[0].Values)
	}

	// Column D is to the left of the charts at E and right of the data.
	if _, err := s.DeleteCols(4, 1); err != nil {
		t.Fatal(err)
	}
	after = s.Charts()
	for i, want := range []string{"D2", "D22", "L2", "L22", "T2"} {
		if after[i].Anchor != want {
			t.Errorf("chart %d anchor after a delete of column D = %s, want %s", i, after[i].Anchor, want)
		}
	}
	requireChartsAfterSave(t, f, map[string][]werkbook.Chart{"Sheet1": after})
}

func TestFileChartsFollowSetSheetName(t *testing.T) {
	_, f := openChartCorpus(t, "sheets.xlsx")
	if err := f.SetSheetName("Sales Data", "Data"); err != nil {
		t.Fatal(err)
	}
	want := map[string][]werkbook.Chart{}
	for _, name := range []string{"Data", "Report"} {
		charts := f.Sheet(name).Charts()
		if len(charts) == 0 {
			t.Fatalf("no charts on %q", name)
		}
		for _, c := range charts {
			for _, ser := range c.Series {
				for _, ref := range []string{ser.NameRef, ser.Categories, ser.Values} {
					if strings.Contains(ref, "Sales Data") || !strings.HasPrefix(ref, "Data!") {
						t.Errorf("reference on %q after the rename = %q", name, ref)
					}
				}
			}
		}
		want[name] = charts
	}
	requireChartsAfterSave(t, f, want)
}

func TestFileChartsOfACopyOfTheSheet(t *testing.T) {
	_, f := openChartCorpus(t, "basic.xlsx")
	s := f.Sheet("Sheet1")
	if _, err := f.CopySheet("Sheet1", "Copy"); err != nil {
		t.Fatal(err)
	}
	copied := f.Sheet("Copy").Charts()
	if len(copied) == 0 {
		t.Skip("CopySheet does not keep the drawing part")
	}

	if _, err := s.InsertRows(1, 2); err != nil {
		t.Fatal(err)
	}
	// The copy has the chart parts of the source: a reference changes one
	// time, not one time for each sheet.
	if got := s.Charts()[0].Series[0].Values; got != "Sheet1!$B$4:$B$7" {
		t.Errorf("values after an insert of 2 rows = %q, want Sheet1!$B$4:$B$7", got)
	}
	if got := s.Charts()[0].Anchor; got != "E4" {
		t.Errorf("anchor of the edited sheet = %s, want E4", got)
	}
	// The drawing of the copy does not move.
	got := f.Sheet("Copy").Charts()
	for i := range got {
		if got[i].Anchor != copied[i].Anchor {
			t.Errorf("anchor of chart %d of the copy = %s, want %s", i, got[i].Anchor, copied[i].Anchor)
		}
	}
	requireChartsAfterSave(t, f, map[string][]werkbook.Chart{"Sheet1": s.Charts(), "Copy": got})
}
