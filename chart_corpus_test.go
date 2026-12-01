package werkbook_test

import (
	"archive/zip"
	"bytes"
	"io"
	"io/fs"
	"path/filepath"
	"strings"
	"testing"

	"github.com/jpoz/werkbook"
)

// chartCorpusFiles returns the workbooks of testdata/charts: files with
// charts that applications other than werkbook made.
func chartCorpusFiles(t *testing.T) []string {
	t.Helper()
	var files []string
	err := filepath.WalkDir(filepath.Join("testdata", "charts"), func(path string, d fs.DirEntry, err error) error {
		if err != nil {
			return err
		}
		if !d.IsDir() && strings.EqualFold(filepath.Ext(path), ".xlsx") {
			files = append(files, path)
		}
		return nil
	})
	if err != nil {
		t.Fatalf("walk testdata/charts: %v", err)
	}
	if len(files) == 0 {
		t.Fatal("testdata/charts has no workbooks")
	}
	return files
}

func zipEntries(t *testing.T, path string) map[string][]byte {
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
			t.Fatalf("%s: open %s: %v", path, zf.Name, err)
		}
		data, err := io.ReadAll(rc)
		rc.Close()
		if err != nil {
			t.Fatalf("%s: read %s: %v", path, zf.Name, err)
		}
		out[zf.Name] = data
	}
	return out
}

func isChartOrDrawingPart(name string) bool {
	return strings.HasPrefix(name, "xl/charts/") || strings.HasPrefix(name, "xl/drawings/")
}

// TestChartCorpusReadAndSaveKeepsTheParts opens each workbook of the test
// set, reads its charts and their data, and saves it. A read is no change:
// each chart part and each drawing part of the saved file is the part of the
// source, byte for byte.
func TestChartCorpusReadAndSaveKeepsTheParts(t *testing.T) {
	for _, file := range chartCorpusFiles(t) {
		f, err := werkbook.Open(file)
		if err != nil {
			t.Errorf("%s: Open: %v", file, err)
			continue
		}
		source := zipEntries(t, file)
		wantCharts := 0
		for name := range source {
			if strings.HasPrefix(name, "xl/charts/chart") && strings.HasSuffix(name, ".xml") {
				wantCharts++
			}
		}

		charts := 0
		for _, name := range f.SheetNames() {
			s := f.Sheet(name)
			for i, c := range s.Charts() {
				charts++
				if c.Type == "" || len(c.Series) == 0 || c.Width <= 0 || c.Height <= 0 || c.Anchor == "" {
					t.Errorf("%s: sheet %q chart %d = %+v, want a kind, series, an anchor and a size", file, name, i, c)
				}
				data, err := s.ChartData(i)
				if err != nil {
					t.Errorf("%s: sheet %q: ChartData(%d): %v", file, name, i, err)
					continue
				}
				for j, d := range data {
					if len(d.Values) == 0 {
						t.Errorf("%s: sheet %q chart %d series %d has no values", file, name, i, j)
					}
				}
			}
		}
		if charts != wantCharts {
			t.Errorf("%s: the sheets have %d charts, the file has %d chart parts", file, charts, wantCharts)
		}

		out := filepath.Join(t.TempDir(), "out.xlsx")
		if err := f.SaveAs(out); err != nil {
			t.Errorf("%s: SaveAs: %v", file, err)
			continue
		}
		saved := zipEntries(t, out)
		for name, want := range source {
			if !isChartOrDrawingPart(name) {
				continue
			}
			got, ok := saved[name]
			if !ok {
				t.Errorf("%s: the saved file has no %s", file, name)
			} else if !bytes.Equal(got, want) {
				t.Errorf("%s: %s changed in a save with no edit", file, name)
			}
		}
		if _, err := werkbook.Open(out); err != nil {
			t.Errorf("%s: Open of the saved file: %v", file, err)
		}
	}
}
