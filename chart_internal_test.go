package werkbook

import (
	"archive/zip"
	"bytes"
	"io"
	"io/fs"
	"path/filepath"
	"strings"
	"testing"
)

func readZip(t *testing.T, path string) map[string][]byte {
	t.Helper()
	zr, err := zip.OpenReader(path)
	if err != nil {
		t.Fatalf("open %s: %v", path, err)
	}
	defer zr.Close()
	out := make(map[string][]byte, len(zr.File))
	for _, zf := range zr.File {
		rc, err := zf.Open()
		if err != nil {
			t.Fatal(err)
		}
		data, err := io.ReadAll(rc)
		rc.Close()
		if err != nil {
			t.Fatal(err)
		}
		out[zf.Name] = data
	}
	return out
}

// TestFileChartEditIsWrittenToItsPartOnly changes the chart part of a chart
// of an opened file through its tree, below Sheet.SetChart. The test proves
// the path from the tree of a chart part to the saved file: the save writes
// the changed part, and each other part of the file is the part of the
// source.
func TestFileChartEditIsWrittenToItsPartOnly(t *testing.T) {
	var files []string
	err := filepath.WalkDir(filepath.Join("testdata", "charts"), func(path string, d fs.DirEntry, err error) error {
		if err == nil && !d.IsDir() && strings.EqualFold(filepath.Ext(path), ".xlsx") {
			files = append(files, path)
		}
		return err
	})
	if err != nil || len(files) == 0 {
		t.Fatalf("testdata/charts: %d workbooks, error %v", len(files), err)
	}

	for _, file := range files {
		f, err := Open(file)
		if err != nil {
			t.Fatalf("%s: Open: %v", file, err)
		}
		var sheet *Sheet
		for _, s := range f.sheets {
			if len(s.Charts()) > 0 {
				sheet = s
				break
			}
		}
		if sheet == nil {
			t.Fatalf("%s: no sheet has a chart", file)
		}
		chart := sheet.allCharts()[0]
		if !chart.fromFile {
			t.Fatalf("%s: the chart is not a chart of the file", file)
		}
		before := sheet.Charts()[0]

		// A save with no change does not write the tree: the part of the
		// file stays.
		source := readZip(t, file)
		unchanged := filepath.Join(t.TempDir(), "unchanged.xlsx")
		if err := f.SaveAs(unchanged); err != nil {
			t.Fatal(err)
		}

		chart.part.SetTitle("Edited title")
		if err := chart.part.SetLegendPos("t"); err != nil {
			t.Fatal(err)
		}
		// The change shows with no save.
		if got := sheet.Charts()[0]; got.Title != "Edited title" || got.Legend != ChartLegendTop {
			t.Errorf("%s: Charts() after the change: title %q, legend %q", file, got.Title, got.Legend)
		}

		out := filepath.Join(t.TempDir(), "edited.xlsx")
		if err := f.SaveAs(out); err != nil {
			t.Fatalf("%s: SaveAs: %v", file, err)
		}
		base, saved := readZip(t, unchanged), readZip(t, out)
		var changed []string
		for name, data := range saved {
			if !bytes.Equal(data, base[name]) {
				changed = append(changed, name)
			}
		}
		if len(saved) != len(base) {
			t.Errorf("%s: the edited file has %d parts, the file with no edit has %d", file, len(saved), len(base))
		}
		if len(changed) != 1 || !strings.HasPrefix(changed[0], "xl/charts/chart") {
			t.Fatalf("%s: parts that changed = %v, want one chart part", file, changed)
		}
		part := saved[changed[0]]
		if !bytes.Contains(part, []byte("Edited title")) || !bytes.Contains(part, []byte(`legendPos val="t"`)) {
			t.Errorf("%s: %s does not have the changes\n%s", file, changed[0], part)
		}
		// The part is the part of the source with a different title and
		// legend position: it has the same length class and the same end.
		src := source[changed[0]]
		tail := src[len(src)-200:]
		if !bytes.HasSuffix(part, tail) {
			t.Errorf("%s: the end of %s is not the end of the source part", file, changed[0])
		}

		reopened, err := Open(out)
		if err != nil {
			t.Fatalf("%s: Open of the edited file: %v", file, err)
		}
		got := reopened.Sheet(sheet.name).Charts()[0]
		want := before
		want.Title, want.Legend = "Edited title", ChartLegendTop
		if got.Title != want.Title || got.Legend != want.Legend || got.Type != want.Type ||
			got.Anchor != want.Anchor || len(got.Series) != len(want.Series) {
			t.Errorf("%s: chart of the edited file:\n got %+v\nwant %+v", file, got, want)
		}
	}
}

// TestAddedChartHasAChartPart proves that a chart that AddChart made has
// the same kind of part as a chart of a file: a change to the part shows in
// Charts and in the saved file, and the save does not put its cached values
// in the part of the chart.
func TestAddedChartHasAChartPart(t *testing.T) {
	f := New()
	s := f.Sheet("Sheet1")
	for cell, v := range map[string]any{"A1": "Jan", "A2": "Feb", "B1": 1, "B2": 2} {
		if err := s.SetValue(cell, v); err != nil {
			t.Fatal(err)
		}
	}
	if err := s.AddChart(Chart{Type: ChartPie, Title: "T", Anchor: "D2", Series: []ChartSeries{{Categories: "A1:A2", Values: "B1:B2"}}}); err != nil {
		t.Fatal(err)
	}
	chart := s.allCharts()[0]
	if chart.fromFile {
		t.Fatal("an added chart is marked as a chart of a file")
	}
	live := chart.part.Bytes()
	if bytes.Contains(live, []byte("numCache")) || bytes.Contains(live, []byte("<c:dPt>")) {
		t.Errorf("the part of an added chart has cached values before a save:\n%s", live)
	}

	chart.part.SetTitle("Changed")
	if got := s.Charts()[0].Title; got != "Changed" {
		t.Errorf("Charts()[0].Title = %q after a change to the part", got)
	}
	live = chart.part.Bytes()

	out := filepath.Join(t.TempDir(), "added.xlsx")
	if err := f.SaveAs(out); err != nil {
		t.Fatal(err)
	}
	part := string(readZip(t, out)["xl/charts/chart1.xml"])
	for _, want := range []string{"<a:t>Changed</a:t>", `<c:ptCount val="2"/>`, "<c:numCache>", `<c:dPt><c:idx val="1"/>`} {
		if !strings.Contains(part, want) {
			t.Errorf("the saved chart part does not have %s\n%s", want, part)
		}
	}
	if !bytes.Equal(chart.part.Bytes(), live) {
		t.Error("the save changed the part of the chart")
	}

	// A structural edit moves the references in the part, and its undo
	// puts them back.
	undo, err := s.InsertRows(1, 2)
	if err != nil {
		t.Fatal(err)
	}
	if got := s.Charts()[0].Series[0].Values; got != "Sheet1!$B$3:$B$4" {
		t.Errorf("values after InsertRows = %q", got)
	}
	if err := undo.Undo(); err != nil {
		t.Fatal(err)
	}
	if got := s.Charts()[0]; got.Series[0].Values != "Sheet1!$B$1:$B$2" || got.Title != "Changed" {
		t.Errorf("chart after the undo = %+v", got)
	}
}
