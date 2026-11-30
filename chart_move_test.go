package werkbook_test

import (
	"path/filepath"
	"reflect"
	"regexp"
	"strings"
	"testing"

	"github.com/jpoz/werkbook"
)

// drawingParts returns the drawing parts of the entries of a file.
func drawingParts(entries map[string][]byte) map[string]string {
	out := make(map[string]string)
	for name, data := range entries {
		if strings.HasPrefix(name, "xl/drawings/") && strings.HasSuffix(name, ".xml") {
			out[name] = string(data)
		}
	}
	return out
}

// TestSetChartMovesAFileChart checks a change of the anchor and the size of
// a chart of an opened file: the chart has the new place before and after a
// save, only the drawing part of the file changes, and the undo gives the
// file from before the change.
func TestSetChartMovesAFileChart(t *testing.T) {
	for _, file := range chartCorpusFiles(t) {
		f, err := werkbook.Open(file)
		if err != nil {
			t.Fatalf("%s: Open: %v", file, err)
		}
		s := firstChartSheet(t, file, f)
		before := s.Charts()

		// Columns and rows with their own size, on both sides of the edge
		// of the chart: the second corner of the anchor depends on them.
		for col, width := range map[string]float64{"H": 3, "J": 21.5, "M": 30} {
			if err := s.SetColumnWidth(col, width); err != nil {
				t.Fatal(err)
			}
		}
		for row, height := range map[int]float64{12: 40, 15: 7.5, 30: 61} {
			if err := s.SetRowHeight(row, height); err != nil {
				t.Fatal(err)
			}
		}
		sized := zipEntries(t, saveChartFile(t, f))
		sizedMark := f.ChangeMark()
		sizedCharts := s.Charts()

		want := s.Charts()[0]
		want.Title = "Moved"
		want.Anchor = "H12"
		want.Width += 137
		want.Height += 71
		u, err := s.SetChart(0, want)
		if err != nil {
			t.Fatalf("%s: SetChart: %v", file, err)
		}
		if got := s.Charts()[0]; !reflect.DeepEqual(got, want) {
			t.Fatalf("%s: chart after SetChart:\n got %+v\nwant %+v", file, got, want)
		}
		for i, c := range s.Charts()[1:] {
			if !reflect.DeepEqual(c, sizedCharts[i+1]) {
				t.Errorf("%s: chart %d changed with the move of chart 0", file, i+1)
			}
		}

		saved := zipEntries(t, saveChartFile(t, f))
		changed := 0
		for name, data := range saved {
			if string(data) == string(sized[name]) {
				continue
			}
			changed++
			if !strings.HasPrefix(name, "xl/drawings/") && !strings.HasPrefix(name, "xl/charts/") {
				t.Errorf("%s: part %s changed with the move of a chart", file, name)
			}
			requireWellFormed(t, name, data)
		}
		if changed != 2 || len(saved) != len(sized) {
			t.Errorf("%s: %d parts changed, want the drawing part and the chart part", file, changed)
		}
		requirePackageReferences(t, file, saved)
		reopened, err := werkbook.Open(saveChartFile(t, f))
		if err != nil {
			t.Fatalf("%s: Open of the saved file: %v", file, err)
		}
		if got := reopened.Sheet(s.Name()).Charts(); len(got) != len(before) || !reflect.DeepEqual(got[0], want) {
			t.Errorf("%s: reopened chart:\n got %+v\nwant %+v", file, got[0], want)
		}

		if err := u.Undo(); err != nil {
			t.Fatalf("%s: Undo: %v", file, err)
		}
		if got := s.Charts(); !reflect.DeepEqual(got, sizedCharts) {
			t.Errorf("%s: Charts after the undo:\n got %+v\nwant %+v", file, got, sizedCharts)
		}
		if got := f.ChangeMark(); got != sizedMark {
			t.Errorf("%s: change mark after the undo = %d, want %d", file, got, sizedMark)
		}
		if got := zipEntries(t, saveChartFile(t, f)); !reflect.DeepEqual(got, sized) {
			t.Errorf("%s: the file after the undo is not the file from before the move", file)
		}
	}
}

var anchorFromPattern = regexp.MustCompile(`(?s)<xdr:from>.*?</xdr:from>`)

// TestSetChartSizeOfAFileChartKeepsItsCorner checks that a change of the
// size only does not change the first corner of the anchor, with its
// distance from the corner of the cell.
func TestSetChartSizeOfAFileChartKeepsItsCorner(t *testing.T) {
	for _, file := range chartCorpusFiles(t) {
		f, err := werkbook.Open(file)
		if err != nil {
			t.Fatalf("%s: Open: %v", file, err)
		}
		s := firstChartSheet(t, file, f)
		before := drawingParts(zipEntries(t, saveChartFile(t, f)))

		want := s.Charts()[0]
		want.Width -= 50
		want.Height += 33
		if _, err := s.SetChart(0, want); err != nil {
			t.Fatalf("%s: SetChart: %v", file, err)
		}
		if got := s.Charts()[0]; !reflect.DeepEqual(got, want) {
			t.Fatalf("%s: chart after SetChart:\n got %+v\nwant %+v", file, got, want)
		}
		after := drawingParts(zipEntries(t, saveChartFile(t, f)))
		differ := 0
		for name, data := range after {
			if data == before[name] {
				continue
			}
			differ++
			if got, want := anchorFromPattern.FindAllString(data, -1), anchorFromPattern.FindAllString(before[name], -1); !reflect.DeepEqual(got, want) {
				t.Errorf("%s: %s: the first corners of the anchors changed:\n got %v\nwant %v", file, name, got, want)
			}
		}
		if differ != 1 {
			t.Errorf("%s: %d drawing parts changed, want 1", file, differ)
		}

		// A size that is not valid leaves the chart.
		bad := s.Charts()[0]
		bad.Width = 0
		if _, err := s.SetChart(0, bad); err == nil {
			t.Errorf("%s: SetChart with the width 0: no error", file)
		}
		if got := s.Charts()[0]; !reflect.DeepEqual(got, want) {
			t.Errorf("%s: chart after the error = %+v, want %+v", file, got, want)
		}
	}
}

// TestSetChartMovesAChartOfASavedFile checks the anchor that the library
// writes for AddChart: one cell and a size.
func TestSetChartMovesAChartOfASavedFile(t *testing.T) {
	f, s := chartFixture(t)
	addTestChart(t, s, "Sales")
	addTestChart(t, s, "Cost")
	f = reopen(t, f)
	s = f.Sheet("Sheet1")
	if !s.ChartFromFile(1) {
		t.Fatal("the chart of the opened file is not a chart of the file")
	}
	other := s.Charts()[0]

	want := s.Charts()[1]
	want.Anchor = "B20"
	want.Width, want.Height = 333, 211
	u, err := s.SetChart(1, want)
	if err != nil {
		t.Fatalf("SetChart: %v", err)
	}
	if got := s.Charts(); !reflect.DeepEqual(got, []werkbook.Chart{other, want}) {
		t.Fatalf("Charts after SetChart:\n got %+v\nwant %+v", got, []werkbook.Chart{other, want})
	}
	entries := zipEntries(t, saveChartFile(t, f))
	requireContains(t, "drawing1.xml", string(entries["xl/drawings/drawing1.xml"]),
		`<xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>19</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>`,
		`<xdr:ext cx="3171825" cy="2009775"/>`)
	if got := reopen(t, f).Sheet("Sheet1").Charts(); !reflect.DeepEqual(got, []werkbook.Chart{other, want}) {
		t.Errorf("reopened charts:\n got %+v\nwant %+v", got, []werkbook.Chart{other, want})
	}
	if err := u.Undo(); err != nil {
		t.Fatalf("Undo: %v", err)
	}
	if got := s.Charts()[1]; got.Anchor != "E2" || got.Width == 333 {
		t.Errorf("chart after the undo = %+v", got)
	}
}

// TestSetChartMoveOfSharedDrawing checks a change of the anchor and the size
// of a chart whose drawing part another sheet also has (a copy of the
// sheet): the sheet gets a drawing part of its own, the chart of the copy
// stays, and the undo gives the file from before the change.
func TestSetChartMoveOfSharedDrawing(t *testing.T) {
	file := filepath.Join("testdata", "charts", "libreoffice", "basic.xlsx")
	f, err := werkbook.Open(file)
	if err != nil {
		t.Fatal(err)
	}
	s := firstChartSheet(t, file, f)
	if _, err := f.CopySheet(s.Name(), "Copy"); err != nil {
		t.Fatalf("CopySheet: %v", err)
	}
	if len(f.Sheet("Copy").Charts()) == 0 {
		t.Skip("CopySheet does not share the drawing part")
	}
	before := s.Charts()
	orig := zipEntries(t, saveChartFile(t, f))

	want := append([]werkbook.Chart(nil), before...)
	want[0].Anchor = "Z99"
	want[0].Width += 40
	u, err := s.SetChart(0, want[0])
	if err != nil {
		t.Fatal(err)
	}
	if got := s.Charts(); !reflect.DeepEqual(got, want) {
		t.Errorf("charts after the move:\n got %+v\nwant %+v", got, want)
	}
	if got := f.Sheet("Copy").Charts(); !reflect.DeepEqual(got, before) {
		t.Errorf("charts of the copy after the move:\n got %+v\nwant %+v", got, before)
	}
	path := requireChartsAfterSave(t, f, map[string][]werkbook.Chart{s.Name(): want, "Copy": before})
	if got, n := len(drawingParts(zipEntries(t, path))), len(drawingParts(orig)); got != n+1 {
		t.Errorf("%d drawing parts after the move, want %d: one more for the sheet", got, n+1)
	}

	// An error after the copy of the drawing part leaves the file as it is:
	// the copy of the sheet has the shared part again after the undo, and a
	// size that is not valid changes nothing.
	if err := u.Undo(); err != nil {
		t.Fatal(err)
	}
	bad := before[0]
	bad.Anchor = "B2"
	bad.Width = 0
	if _, err := s.SetChart(0, bad); err == nil {
		t.Error("SetChart with the width 0: no error")
	}
	if got := s.Charts(); !reflect.DeepEqual(got, before) {
		t.Errorf("charts after the undo:\n got %+v\nwant %+v", got, before)
	}
	if got := f.Sheet("Copy").Charts(); !reflect.DeepEqual(got, before) {
		t.Errorf("charts of the copy after the undo:\n got %+v\nwant %+v", got, before)
	}
	if got := zipEntries(t, saveChartFile(t, f)); !reflect.DeepEqual(got, orig) {
		t.Error("the file after the undo is not the file from before the move")
	}
}

// TestMovedFileChartFollowsRows checks a move of a chart of an opened file
// together with an insert of rows: the chart follows the rows from its new
// place, a move after the insert starts from the place that the insert
// gave, and the undos in reverse order give the file from before.
func TestMovedFileChartFollowsRows(t *testing.T) {
	_, f := openChartCorpus(t, "basic.xlsx")
	s := f.Sheet("Sheet1")
	before := s.Charts()
	orig := zipEntries(t, saveChartFile(t, f))

	// The first chart of the file is at E2 and the second at E20.
	c := before[0]
	c.Anchor = "C30"
	c.Width += 24
	move, err := s.SetChart(0, c)
	if err != nil {
		t.Fatal(err)
	}
	insert, err := s.InsertRows(25, 3)
	if err != nil {
		t.Fatal(err)
	}
	after := s.Charts()
	if after[0].Anchor != "C33" || after[0].Width != c.Width || after[0].Height != c.Height {
		t.Errorf("moved chart after an insert above it: %s %dx%d, want C33 %dx%d",
			after[0].Anchor, after[0].Width, after[0].Height, c.Width, c.Height)
	}
	if after[1].Anchor != before[1].Anchor {
		t.Errorf("chart above the insert is at %s, want %s", after[1].Anchor, before[1].Anchor)
	}
	requireChartsAfterSave(t, f, map[string][]werkbook.Chart{"Sheet1": after})

	// The undo of the move is not valid before the undo of the insert.
	if err := move.Undo(); err == nil {
		t.Fatal("undo of the move with the insert after it: no error")
	}

	c = after[0]
	c.Anchor = "G4"
	c.Height += 15
	second, err := s.SetChart(0, c)
	if err != nil {
		t.Fatal(err)
	}
	if got := s.Charts()[0]; !reflect.DeepEqual(got, c) {
		t.Errorf("chart after the second move:\n got %+v\nwant %+v", got, c)
	}
	requireChartsAfterSave(t, f, map[string][]werkbook.Chart{"Sheet1": s.Charts()})

	for _, undo := range []func() error{second.Undo, insert.Undo, move.Undo} {
		if err := undo(); err != nil {
			t.Fatal(err)
		}
	}
	if got := s.Charts(); !reflect.DeepEqual(got, before) {
		t.Errorf("charts after the undos:\n got %+v\nwant %+v", got, before)
	}
	if got := zipEntries(t, saveChartFile(t, f)); !reflect.DeepEqual(got, orig) {
		t.Error("the file after the undos is not the file from before the edits")
	}
}

// TestSizeOfAFileChartFollowsItsCells checks that a chart with a two-cell
// anchor has the size of its cells at each read, and not the size from the
// first read.
func TestSizeOfAFileChartFollowsItsCells(t *testing.T) {
	file := filepath.Join("testdata", "charts", "libreoffice", "basic.xlsx")
	f, err := werkbook.Open(file)
	if err != nil {
		t.Fatal(err)
	}
	s := firstChartSheet(t, file, f)
	before := s.Charts()[0]
	if before.Anchor != "E2" {
		t.Fatalf("anchor of the chart = %s, the test needs E2", before.Anchor)
	}
	// Column F and row 3 are below the chart. The default sizes are 64 and
	// 20 pixels.
	if err := s.SetColumnWidth("F", 17); err != nil {
		t.Fatal(err)
	}
	if err := s.SetRowHeight(3, 45); err != nil {
		t.Fatal(err)
	}
	got := s.Charts()[0]
	if got.Width != before.Width+(17*7+5)-64 || got.Height != before.Height+60-20 {
		t.Errorf("size after the change of column F and row 3 = %d x %d, from %d x %d", got.Width, got.Height, before.Width, before.Height)
	}
	if reopened := reopen(t, f).Sheet(s.Name()).Charts()[0]; !reflect.DeepEqual(reopened, got) {
		t.Errorf("reopened chart = %+v, want %+v", reopened, got)
	}
}

// TestChartUndoAfterAnUndoneInsert checks the undo of a chart edit that
// left the tree of the chart part in the file, after an insert of rows and
// its undo. The insert changes the references of that tree in place, so the
// tree is not undo data of the chart edit: the undo of the chart edit must
// not bring the changed references back.
func TestChartUndoAfterAnUndoneInsert(t *testing.T) {
	edits := map[string]func(t *testing.T, s *werkbook.Sheet) *werkbook.ChartUndo{
		"move": func(t *testing.T, s *werkbook.Sheet) *werkbook.ChartUndo {
			c := s.Charts()[0]
			c.Anchor = "C30"
			u, err := s.SetChart(0, c)
			if err != nil {
				t.Fatal(err)
			}
			return u
		},
		// The copy of the sheet shows the chart part too, so the part stays.
		"removal": func(t *testing.T, s *werkbook.Sheet) *werkbook.ChartUndo {
			u, err := s.RemoveChart(1)
			if err != nil {
				t.Fatal(err)
			}
			return u
		},
	}
	for name, edit := range edits {
		t.Run(name, func(t *testing.T) {
			_, f := openChartCorpus(t, "basic.xlsx")
			s := f.Sheet("Sheet1")
			if _, err := f.CopySheet("Sheet1", "Copy"); err != nil {
				t.Fatalf("CopySheet: %v", err)
			}
			before := s.Charts()
			orig := zipEntries(t, saveChartFile(t, f))

			u := edit(t, s)
			// The rows are above the cells of the series.
			insert, err := s.InsertRows(1, 3)
			if err != nil {
				t.Fatal(err)
			}
			if got := s.Charts()[0].Series[0].Values; got == before[0].Series[0].Values {
				t.Fatalf("values after the insert = %q: the insert did not change them", got)
			}
			if err := insert.Undo(); err != nil {
				t.Fatal(err)
			}
			if err := u.Undo(); err != nil {
				t.Fatal(err)
			}
			if got := s.Charts(); !reflect.DeepEqual(got, before) {
				t.Errorf("charts after the undos:\n got %+v\nwant %+v", got, before)
			}
			if got := f.Sheet("Copy").Charts(); !reflect.DeepEqual(got, before) {
				t.Errorf("charts of the copy after the undos:\n got %+v\nwant %+v", got, before)
			}
			if got := zipEntries(t, saveChartFile(t, f)); !reflect.DeepEqual(got, orig) {
				t.Error("the file after the undos is not the file from before the edits")
			}
		})
	}
}
