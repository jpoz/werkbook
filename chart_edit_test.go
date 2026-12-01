package werkbook_test

import (
	"bytes"
	"errors"
	"path"
	"path/filepath"
	"reflect"
	"regexp"
	"strconv"
	"strings"
	"testing"

	"github.com/jpoz/werkbook"
	"github.com/jpoz/werkbook/ooxml"
)

func addTestChart(t *testing.T, s *werkbook.Sheet, title string) {
	t.Helper()
	err := s.AddChart(werkbook.Chart{
		Type:   werkbook.ChartColumn,
		Title:  title,
		Anchor: "E2",
		Series: []werkbook.ChartSeries{{NameRef: "B1", Categories: "A2:A4", Values: "B2:B4"}},
	})
	if err != nil {
		t.Fatalf("AddChart: %v", err)
	}
}

func TestSetChartOfAddedChart(t *testing.T) {
	f, s := chartFixture(t)
	addTestChart(t, s, "Sales")

	c := s.Charts()[0]
	c.Type = werkbook.ChartLine
	c.Title = "Sales and cost"
	c.Legend = werkbook.ChartLegendBottom
	c.Anchor = "G4"
	c.Series = append(c.Series, werkbook.ChartSeries{NameRef: "C1", Categories: "A2:A4", Values: "C2:C4"})
	if _, err := s.SetChart(0, c); err != nil {
		t.Fatalf("SetChart: %v", err)
	}

	check := func(label string, got werkbook.Chart) {
		t.Helper()
		if got.Type != werkbook.ChartLine || got.Title != "Sales and cost" || got.Legend != werkbook.ChartLegendBottom ||
			got.Anchor != "G4" || len(got.Series) != 2 || got.Series[1].Values != "Sheet1!$C$2:$C$4" {
			t.Fatalf("%s: chart = %+v", label, got)
		}
	}
	check("Charts", s.Charts()[0])

	reopened, err := werkbook.Open(saveChartFile(t, f))
	if err != nil {
		t.Fatal(err)
	}
	check("reopened", reopened.Sheet("Sheet1").Charts()[0])
}

func TestSetChartErrorsLeaveTheChart(t *testing.T) {
	_, s := chartFixture(t)
	addTestChart(t, s, "Sales")
	before := s.Charts()[0]

	if _, err := s.SetChart(1, before); err == nil {
		t.Error("SetChart(1) of a sheet with one chart: no error")
	}
	bad := []func(c *werkbook.Chart){
		func(c *werkbook.Chart) { c.Legend = "middle" },
		func(c *werkbook.Chart) { c.Series[0].Name = "Both" },
		func(c *werkbook.Chart) { c.Series[0].Values = "B2:C4" },
		func(c *werkbook.Chart) { c.Series = nil },
		func(c *werkbook.Chart) { c.Type = "radar" },
	}
	for i, change := range bad {
		c := s.Charts()[0]
		c.Series = append([]werkbook.ChartSeries(nil), c.Series...)
		change(&c)
		if _, err := s.SetChart(0, c); err == nil {
			t.Errorf("change %d: no error", i)
		}
		if got := s.Charts()[0]; !reflect.DeepEqual(got, before) {
			t.Errorf("change %d: chart after the error = %+v, want %+v", i, got, before)
		}
	}
}

func TestRemoveChartOfAddedChart(t *testing.T) {
	f, s := chartFixture(t)
	addTestChart(t, s, "First")
	addTestChart(t, s, "Second")
	if _, err := s.RemoveChart(0); err != nil {
		t.Fatalf("RemoveChart: %v", err)
	}
	if got := s.Charts(); len(got) != 1 || got[0].Title != "Second" {
		t.Fatalf("Charts after RemoveChart = %+v", got)
	}
	if _, err := s.RemoveChart(1); err == nil {
		t.Error("RemoveChart(1) of a sheet with one chart: no error")
	}
	names := zipEntryNames(t, saveChartFile(t, f))
	if !names["xl/charts/chart1.xml"] || names["xl/charts/chart2.xml"] {
		t.Errorf("chart parts of the saved file: %v", names)
	}
}

// firstChartSheet returns the first sheet of f that has a chart.
func firstChartSheet(t *testing.T, file string, f *werkbook.File) *werkbook.Sheet {
	t.Helper()
	for _, name := range f.SheetNames() {
		if s := f.Sheet(name); len(s.Charts()) > 0 {
			return s
		}
	}
	t.Fatalf("%s: no sheet has a chart", file)
	return nil
}

func TestSetChartOfFileChart(t *testing.T) {
	for _, file := range chartCorpusFiles(t) {
		f, err := werkbook.Open(file)
		if err != nil {
			t.Fatalf("%s: Open: %v", file, err)
		}
		s := firstChartSheet(t, file, f)
		unchanged := saveChartFile(t, f)

		// A write of the chart with no change is no change.
		if _, err := s.SetChart(0, s.Charts()[0]); err != nil {
			t.Fatalf("%s: SetChart with no change: %v", file, err)
		}
		if a, b := zipEntries(t, unchanged), zipEntries(t, saveChartFile(t, f)); !reflect.DeepEqual(a, b) {
			t.Errorf("%s: SetChart with no change changed the file", file)
		}

		c := s.Charts()[0]
		last := c.Series[len(c.Series)-1]
		c.Title = "Edited title"
		c.Legend = werkbook.ChartLegendTop
		c.Series = append([]werkbook.ChartSeries(nil), c.Series...)
		c.Series[0].Name, c.Series[0].NameRef = "Renamed", ""
		c.Series[0].Values = last.Values
		if _, err := s.SetChart(0, c); err != nil {
			t.Fatalf("%s: SetChart: %v", file, err)
		}
		got := s.Charts()[0]
		if got.Title != "Edited title" || got.Legend != werkbook.ChartLegendTop || got.Series[0].Name != "Renamed" {
			t.Errorf("%s: Charts after SetChart = %+v", file, got)
		}
		out := saveChartFile(t, f)
		base, saved := zipEntries(t, unchanged), zipEntries(t, out)
		var changed []string
		for name, data := range saved {
			if !bytes.Equal(data, base[name]) {
				changed = append(changed, name)
			}
		}
		if len(changed) != 1 || !strings.HasPrefix(changed[0], "xl/charts/chart") {
			t.Fatalf("%s: parts that changed = %v, want one chart part", file, changed)
		}
		part := string(saved[changed[0]])
		requireWellFormed(t, changed[0], saved[changed[0]])
		requireContains(t, changed[0], part, "Edited title", `legendPos val="t"`, "Renamed")

		reopened, err := werkbook.Open(out)
		if err != nil {
			t.Fatalf("%s: Open of the edited file: %v", file, err)
		}
		rs := reopened.Sheet(s.Name())
		if got := rs.Charts()[0]; got.Title != "Edited title" || got.Series[0].Values != last.Values {
			t.Errorf("%s: reopened chart = %+v", file, got)
		}
		// The cache of the changed series in the saved part has the values
		// of its new cells. ChartData reads the cells, so the check reads
		// the part.
		cp, err := ooxml.ParseChartPart(saved[changed[0]])
		if err != nil {
			t.Fatal(err)
		}
		cache := cp.Def().Series[0].Values.Cache
		want, err := s.ChartData(0)
		if err != nil {
			t.Fatal(err)
		}
		if cache == nil || cache.Count != len(want[0].Values) || len(cache.Points) == 0 {
			t.Fatalf("%s: cache of the values of series 1 = %+v, want %d points", file, cache, len(want[0].Values))
		}
		for _, pt := range cache.Points {
			if v := want[0].Values[pt.Index]; v.Type != werkbook.TypeNumber || strconv.FormatFloat(v.Number, 'f', -1, 64) != pt.Value {
				t.Errorf("%s: cached point %d = %q, cell value %+v", file, pt.Index, pt.Value, v)
			}
		}
	}
}

func TestSetChartOfFileChartFixedSettings(t *testing.T) {
	for _, file := range chartCorpusFiles(t) {
		f, err := werkbook.Open(file)
		if err != nil {
			t.Fatalf("%s: Open: %v", file, err)
		}
		s := firstChartSheet(t, file, f)
		before := s.Charts()[0]
		changes := map[string]func(c *werkbook.Chart){
			"type":   func(c *werkbook.Chart) { c.Type = "radar" },
			"series": func(c *werkbook.Chart) { c.Series = append(c.Series, c.Series[0]) },
		}
		for name, change := range changes {
			c := s.Charts()[0]
			c.Series = append([]werkbook.ChartSeries(nil), c.Series...)
			change(&c)
			if _, err := s.SetChart(0, c); !errors.Is(err, werkbook.ErrChartSettingFixed) {
				t.Errorf("%s: change of the %s: error = %v, want ErrChartSettingFixed", file, name, err)
			}
		}
		// A change that is not valid after a valid one leaves the chart.
		c := s.Charts()[0]
		c.Title = "Not written"
		c.Legend = "middle"
		if _, err := s.SetChart(0, c); err == nil {
			t.Errorf("%s: SetChart with a bad legend: no error", file)
		}
		if got := s.Charts()[0]; !reflect.DeepEqual(got, before) {
			t.Errorf("%s: chart after the errors = %+v, want %+v", file, got, before)
		}
	}
}

var relTargetPattern = regexp.MustCompile(`Target="([^"]+)"`)

// requirePackageReferences fails the test for a relationship of a chart or
// drawing part whose target is not in the file, and for a content type
// override of a part that is not in the file.
func requirePackageReferences(t *testing.T, file string, parts map[string][]byte) {
	t.Helper()
	for name, data := range parts {
		if !strings.HasSuffix(name, ".rels") || !isChartOrDrawingPart(name) {
			continue
		}
		dir := path.Dir(path.Dir(name))
		for _, m := range relTargetPattern.FindAllStringSubmatch(string(data), -1) {
			target := path.Clean(path.Join(dir, m[1]))
			if _, ok := parts[target]; !ok {
				t.Errorf("%s: %s refers to %s, which is not in the file", file, name, target)
			}
		}
	}
	for _, m := range regexp.MustCompile(`PartName="/([^"]+)"`).FindAllStringSubmatch(string(parts["[Content_Types].xml"]), -1) {
		if _, ok := parts[m[1]]; !ok {
			t.Errorf("%s: [Content_Types].xml has an override for %s, which is not in the file", file, m[1])
		}
	}
}

func TestRemoveChartOfFileChart(t *testing.T) {
	for _, file := range chartCorpusFiles(t) {
		f, err := werkbook.Open(file)
		if err != nil {
			t.Fatalf("%s: Open: %v", file, err)
		}
		s := firstChartSheet(t, file, f)
		before := s.Charts()
		source := zipEntries(t, file)

		if _, err := s.RemoveChart(0); err != nil {
			t.Fatalf("%s: RemoveChart: %v", file, err)
		}
		if got := s.Charts(); !reflect.DeepEqual(got, before[1:]) && !(len(got) == 0 && len(before) == 1) {
			t.Fatalf("%s: Charts after RemoveChart:\n got %+v\nwant %+v", file, got, before[1:])
		}

		out := saveChartFile(t, f)
		saved := zipEntries(t, out)
		requirePackageReferences(t, file, saved)
		countCharts := func(parts map[string][]byte, prefix string) int {
			n := 0
			for name := range parts {
				if strings.HasPrefix(name, prefix) && strings.HasSuffix(name, ".xml") {
					n++
				}
			}
			return n
		}
		for _, prefix := range []string{"xl/charts/chart", "xl/charts/style", "xl/charts/colors"} {
			if got, want := countCharts(saved, prefix), countCharts(source, prefix)-1; got != want {
				t.Errorf("%s: %s parts after the removal = %d, want %d", file, prefix, got, want)
			}
		}
		for name, data := range saved {
			if strings.HasPrefix(name, "xl/drawings/drawing") && strings.HasSuffix(name, ".xml") {
				requireWellFormed(t, name, data)
			}
		}

		reopened, err := werkbook.Open(out)
		if err != nil {
			t.Fatalf("%s: Open of the saved file: %v", file, err)
		}
		if got := reopened.Sheet(s.Name()).Charts(); len(got) != len(before)-1 {
			t.Errorf("%s: reopened sheet has %d charts, want %d", file, len(got), len(before)-1)
		}

		// The other charts can be removed too, and the sheet has none.
		for len(s.Charts()) > 0 {
			if _, err := s.RemoveChart(len(s.Charts()) - 1); err != nil {
				t.Fatalf("%s: RemoveChart: %v", file, err)
			}
		}
		empty := saveChartFile(t, f)
		requirePackageReferences(t, file, zipEntries(t, empty))
		reopened, err = werkbook.Open(empty)
		if err != nil {
			t.Fatalf("%s: Open of the file with no charts on %q: %v", file, s.Name(), err)
		}
		if got := reopened.Sheet(s.Name()).Charts(); len(got) != 0 {
			t.Errorf("%s: sheet with all charts removed has %d charts", file, len(got))
		}
	}
}

func TestRemoveChartKeepsAnEditOfAnotherChart(t *testing.T) {
	file := filepath.Join("testdata", "charts", "libreoffice", "basic.xlsx")
	f, err := werkbook.Open(file)
	if err != nil {
		t.Fatal(err)
	}
	s := firstChartSheet(t, file, f)
	if len(s.Charts()) < 2 {
		t.Skip("needs two charts on one sheet")
	}
	c := s.Charts()[1]
	c.Title = "Kept edit"
	if _, err := s.SetChart(1, c); err != nil {
		t.Fatal(err)
	}
	if _, err := s.RemoveChart(0); err != nil {
		t.Fatal(err)
	}
	if got := s.Charts()[0].Title; got != "Kept edit" {
		t.Fatalf("title of the chart after the removal of the chart before it = %q", got)
	}
	reopened, err := werkbook.Open(saveChartFile(t, f))
	if err != nil {
		t.Fatal(err)
	}
	if got := reopened.Sheet(s.Name()).Charts()[0].Title; got != "Kept edit" {
		t.Errorf("reopened title = %q, want %q", got, "Kept edit")
	}
}

func TestRemoveChartOfSharedDrawing(t *testing.T) {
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
	// The sheet gets a drawing part of its own: the copy keeps its charts.
	n := len(s.Charts())
	orig := zipEntries(t, saveChartFile(t, f))
	u, err := s.RemoveChart(0)
	if err != nil {
		t.Fatal(err)
	}
	if len(s.Charts()) != n-1 || len(f.Sheet("Copy").Charts()) != n {
		t.Fatalf("charts after the removal = %d and %d, want %d and %d", len(s.Charts()), len(f.Sheet("Copy").Charts()), n-1, n)
	}
	path := saveChartFile(t, f)
	requirePackageReferences(t, path, zipEntries(t, path))
	reopened, err := werkbook.Open(path)
	if err != nil {
		t.Fatal(err)
	}
	if got := len(reopened.Sheet(s.Name()).Charts()); got != n-1 {
		t.Errorf("reopened charts of the sheet = %d, want %d", got, n-1)
	}
	if got := len(reopened.Sheet("Copy").Charts()); got != n {
		t.Errorf("reopened charts of the copy = %d, want %d", got, n)
	}

	// The undo takes the drawing part of the sheet away again.
	if err := u.Undo(); err != nil {
		t.Fatal(err)
	}
	if len(s.Charts()) != n || len(f.Sheet("Copy").Charts()) != n {
		t.Errorf("charts after the undo = %d and %d, want %d and %d", len(s.Charts()), len(f.Sheet("Copy").Charts()), n, n)
	}
	if got := zipEntries(t, saveChartFile(t, f)); !reflect.DeepEqual(got, orig) {
		t.Error("the file after the undo is not the file from before the removal")
	}
}
