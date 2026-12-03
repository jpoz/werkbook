package bridge

import (
	"bytes"
	"encoding/json"
	"errors"
	"testing"

	"github.com/jpoz/werkbook"
)

func chartSession(t *testing.T, chart werkbook.Chart) *Session {
	t.Helper()
	f := werkbook.New()
	sh := f.Sheet("Sheet1")
	rows := [][]any{{"Month", "Sales"}, {"Jan", 10}, {"Feb", "n/a"}, {"Mar", 30}}
	for r, row := range rows {
		for c, v := range row {
			ref, _ := werkbook.CoordinatesToCellName(c+1, r+1)
			if err := sh.SetValue(ref, v); err != nil {
				t.Fatal(err)
			}
		}
	}
	if err := sh.AddChart(chart); err != nil {
		t.Fatalf("AddChart: %v", err)
	}
	var buf bytes.Buffer
	if _, err := f.WriteTo(&buf); err != nil {
		t.Fatalf("WriteTo: %v", err)
	}
	s := NewSession()
	if _, err := s.Open(buf.Bytes()); err != nil {
		t.Fatalf("Open: %v", err)
	}
	return s
}

func chartsJSON(t *testing.T, s *Session, sheet string) string {
	t.Helper()
	charts, err := s.Charts(sheet)
	if err != nil {
		t.Fatalf("Charts: %v", err)
	}
	data, err := json.Marshal(charts)
	if err != nil {
		t.Fatal(err)
	}
	return string(data)
}

func TestChartsOfOpenedFile(t *testing.T) {
	s := chartSession(t, werkbook.Chart{
		Type: werkbook.ChartColumn, Title: "Sales", Anchor: "D3", Width: 300, Height: 200,
		XAxisTitle: "Month", YAxisTitle: "USD", Legend: werkbook.ChartLegendBottom,
		Series: []werkbook.ChartSeries{{NameRef: "B1", Categories: "A2:A4", Values: "B2:B5"}},
	})
	// The text cell and the empty cell have no number; the values are one
	// point longer than the categories.
	want := `[{"type":"column","index":0,"fixed":true,"title":"Sales","xAxisTitle":"Month","yAxisTitle":"USD","legend":"bottom","row":3,"col":4,"width":300,"height":200,` +
		`"series":[{"name":"Sales","nameRef":"Sheet1!$B$1","categoriesRef":"Sheet1!$A$2:$A$4","valuesRef":"Sheet1!$B$2:$B$5",` +
		`"categories":["Jan","Feb","Mar",""],"x":[null,null,null,null],"values":[10,null,30,null]}]}]`
	if got := chartsJSON(t, s, "Sheet1"); got != want {
		t.Errorf("Charts:\n got %s\nwant %s", got, want)
	}

	// A write shows in the chart data, and an undo takes it back.
	if err := s.SetCell("Sheet1", 3, 2, "20"); err != nil {
		t.Fatalf("SetCell: %v", err)
	}
	charts, err := s.Charts("Sheet1")
	if err != nil {
		t.Fatalf("Charts: %v", err)
	}
	if v := charts[0].Series[0].Values[1]; v == nil || *v != 20 {
		t.Errorf("value after the write = %v, want 20", v)
	}
	if _, err := s.Undo(); err != nil {
		t.Fatalf("Undo: %v", err)
	}
	if got := chartsJSON(t, s, "Sheet1"); got != want {
		t.Errorf("Charts after undo:\n got %s\nwant %s", got, want)
	}
}

func TestChartsScatterAndDefaults(t *testing.T) {
	s := chartSession(t, werkbook.Chart{
		Type: werkbook.ChartScatter, Anchor: "A1", Legend: werkbook.ChartLegendNone,
		Series: []werkbook.ChartSeries{{Name: "XY", Categories: "B2:B4", Values: "B2:B4"}},
	})
	// Number categories are the X values; the default size is the size of
	// the file.
	want := `[{"type":"scatter","index":0,"fixed":true,"title":"","xAxisTitle":"","yAxisTitle":"","legend":"none","row":1,"col":1,"width":480,"height":288,` +
		`"series":[{"name":"XY","nameRef":"","categoriesRef":"Sheet1!$B$2:$B$4","valuesRef":"Sheet1!$B$2:$B$4",` +
		`"categories":["10","n/a","30"],"x":[10,null,30],"values":[10,null,30]}]}]`
	if got := chartsJSON(t, s, "Sheet1"); got != want {
		t.Errorf("Charts:\n got %s\nwant %s", got, want)
	}
}

func TestChartsOfSheetWithNoChartAndErrors(t *testing.T) {
	s := NewSession()
	s.New()
	if got := chartsJSON(t, s, "Sheet1"); got != "[]" {
		t.Errorf("Charts of a sheet with no chart = %s, want []", got)
	}
	if _, err := s.Charts("Nope"); err == nil {
		t.Error("Charts of a sheet that is not in the workbook: no error")
	}
}

func TestChartSeriesLimitsAndDateCategories(t *testing.T) {
	fmtr := newFormatter(false)
	many := make([]werkbook.Value, maxChartPoints+10)
	for i := range many {
		many[i] = werkbook.Value{Type: werkbook.TypeNumber, Number: float64(i)}
	}
	if got := chartSeries(werkbook.ChartSeriesData{Values: many}, fmtr); len(got.Values) != maxChartPoints || len(got.Categories) != maxChartPoints {
		t.Errorf("series of %d points has %d values", len(many), len(got.Values))
	}

	dates := []werkbook.Value{{Type: werkbook.TypeNumber, Number: 45292}, {Type: werkbook.TypeBool, Bool: true}, {}}
	got := chartSeries(werkbook.ChartSeriesData{Categories: dates, CategoryFormat: "yyyy-mm-dd"}, fmtr)
	if want := []string{"2024-01-01", "TRUE", ""}; got.Categories[0] != want[0] || got.Categories[1] != want[1] || got.Categories[2] != want[2] {
		t.Errorf("categories = %q, want %q", got.Categories, want)
	}
	if got.X[0] == nil || *got.X[0] != 45292 || got.X[1] != nil {
		t.Errorf("x = %v", got.X)
	}
	// A format code that the format engine does not accept gives the
	// general text.
	if text := chartCategoryText(werkbook.Value{Type: werkbook.TypeNumber, Number: 1.5}, "General", fmtr); text != "1.5" {
		t.Errorf("general category text = %q", text)
	}
}

// specOf returns the spec that gives a chart the settings that it has.
func specOf(c Chart) ChartSpec {
	spec := ChartSpec{
		Type: c.Type, Title: c.Title, XAxisTitle: c.XAxisTitle, YAxisTitle: c.YAxisTitle, Legend: c.Legend,
		Row: c.Row, Col: c.Col, Width: c.Width, Height: c.Height,
	}
	for _, ser := range c.Series {
		ss := ChartSeriesSpec{NameRef: ser.NameRef, CategoriesRef: ser.CategoriesRef, ValuesRef: ser.ValuesRef}
		if ser.NameRef == "" {
			ss.Name = ser.Name
		}
		spec.Series = append(spec.Series, ss)
	}
	return spec
}

func chartsOf(t *testing.T, s *Session, sheet string) []Chart {
	t.Helper()
	charts, err := s.Charts(sheet)
	if err != nil {
		t.Fatalf("Charts: %v", err)
	}
	return charts
}

func TestSetChartOfAChartOfTheLibrary(t *testing.T) {
	s := NewSession()
	if _, err := s.OpenExample("charts"); err != nil {
		t.Fatalf("OpenExample: %v", err)
	}
	before := chartsJSON(t, s, "Charts")
	first := chartsOf(t, s, "Charts")[0]
	if first.Fixed || first.Index != 0 || first.Series[1].ValuesRef != "Charts!$C$2:$C$7" {
		t.Fatalf("chart of the example = %+v", first)
	}

	// The settings that the chart has make no step.
	res, err := s.SetChart("Charts", 0, specOf(first))
	if err != nil {
		t.Fatalf("SetChart with no change: %v", err)
	}
	if res.History.CanUndo {
		t.Errorf("SetChart with no change made a step: %+v", res.History)
	}

	// All settings of a chart of the library can change.
	spec := specOf(first)
	spec.Type = "line"
	spec.Title = "Edited"
	spec.Legend = "top"
	spec.Row, spec.Col = 4, 7
	spec.Width, spec.Height = 320, 200
	spec.Series = []ChartSeriesSpec{{Name: "Only", CategoriesRef: "A2:A7", ValuesRef: "c2:c7"}}
	res, err = s.SetChart("Charts", 0, spec)
	if err != nil {
		t.Fatalf("SetChart: %v", err)
	}
	if !res.History.CanUndo || res.History.UndoLabel != "Edit chart" {
		t.Errorf("history after SetChart = %+v", res.History)
	}
	got := chartsOf(t, s, "Charts")[0]
	if got.Type != "line" || got.Title != "Edited" || got.Legend != "top" || got.Row != 4 || got.Col != 7 ||
		got.Width != 320 || got.Height != 200 || len(got.Series) != 1 || got.Series[0].Name != "Only" ||
		got.Series[0].ValuesRef != "Charts!$C$2:$C$7" || *got.Series[0].Values[0] != 4 {
		t.Fatalf("chart after SetChart = %+v", got)
	}
	after := chartsJSON(t, s, "Charts")

	// A cell edit and a structural edit after the chart edit: the undo
	// data of the chart is valid again when they are undone.
	if err := s.SetCell("Charts", 2, 3, "99"); err != nil {
		t.Fatalf("SetCell: %v", err)
	}
	if _, err := s.InsertRows("Charts", 1, 2); err != nil {
		t.Fatalf("InsertRows: %v", err)
	}
	if got := chartsOf(t, s, "Charts")[0]; got.Row != 6 || got.Series[0].ValuesRef != "Charts!$C$4:$C$9" {
		t.Errorf("chart after InsertRows: row %d, values %s", got.Row, got.Series[0].ValuesRef)
	}
	for i := 0; i < 2; i++ {
		if _, err := s.Undo(); err != nil {
			t.Fatalf("Undo %d: %v", i, err)
		}
	}
	if got := chartsJSON(t, s, "Charts"); got != after {
		t.Errorf("charts after the undo of the later steps:\n got %s\nwant %s", got, after)
	}
	hr, err := s.Undo()
	if err != nil {
		t.Fatalf("Undo of the chart edit: %v", err)
	}
	if hr.Label != "Edit chart" || hr.Sheet != "Charts" || hr.Select != nil {
		t.Errorf("result of the undo = %+v", hr)
	}
	if got := chartsJSON(t, s, "Charts"); got != before {
		t.Errorf("charts after the undo:\n got %s\nwant %s", got, before)
	}
	for i := 0; i < 3; i++ {
		if _, err := s.Redo(); err != nil {
			t.Fatalf("Redo %d: %v", i, err)
		}
	}
	if got := chartsOf(t, s, "Charts")[0]; got.Title != "Edited" || got.Row != 6 {
		t.Errorf("chart after the redo of all steps = %+v", got)
	}
	for i := 0; i < 3; i++ {
		if _, err := s.Undo(); err != nil {
			t.Fatalf("second Undo %d: %v", i, err)
		}
	}
	if got := chartsJSON(t, s, "Charts"); got != before {
		t.Errorf("charts after the second undo of all steps:\n got %s\nwant %s", got, before)
	}
}

func TestSetChartOfAChartOfAFile(t *testing.T) {
	s := chartSession(t, werkbook.Chart{
		Type: werkbook.ChartColumn, Title: "Sales", Anchor: "D3", Width: 300, Height: 200,
		Series: []werkbook.ChartSeries{{NameRef: "B1", Categories: "A2:A4", Values: "B2:B4"}},
	})
	before := chartsJSON(t, s, "Sheet1")
	cur := chartsOf(t, s, "Sheet1")[0]
	if !cur.Fixed {
		t.Fatal("the chart of an opened file is not fixed")
	}
	if res, err := s.SetChart("Sheet1", 0, specOf(cur)); err != nil || res.History.CanUndo {
		t.Fatalf("SetChart with no change: history %+v, error %v", res.History, err)
	}

	// The settings that are fixed give an error and no step.
	fixed := map[string]func(*ChartSpec){
		"type":   func(c *ChartSpec) { c.Type = "line" },
		"series": func(c *ChartSpec) { c.Series = append(c.Series, c.Series[0]) },
	}
	for name, change := range fixed {
		spec := specOf(cur)
		change(&spec)
		if _, err := s.SetChart("Sheet1", 0, spec); !errors.Is(err, werkbook.ErrChartSettingFixed) {
			t.Errorf("change of the %s: error = %v, want ErrChartSettingFixed", name, err)
		}
	}
	if s.History().CanUndo || chartsJSON(t, s, "Sheet1") != before {
		t.Fatal("a SetChart that failed changed the chart or the history")
	}

	spec := specOf(cur)
	spec.Title = "Edited"
	spec.YAxisTitle = "USD"
	spec.Legend = "none"
	spec.Series[0].NameRef, spec.Series[0].Name = "", "Literal"
	spec.Series[0].ValuesRef = "B2:B3"
	if _, err := s.SetChart("Sheet1", 0, spec); err != nil {
		t.Fatalf("SetChart: %v", err)
	}
	check := func(label string, s *Session) {
		t.Helper()
		got := chartsOf(t, s, "Sheet1")[0]
		if got.Title != "Edited" || got.YAxisTitle != "USD" || got.Legend != "none" || got.Series[0].Name != "Literal" ||
			got.Series[0].NameRef != "" || got.Series[0].ValuesRef != "Sheet1!$B$2:$B$3" || len(got.Series[0].Values) != 3 {
			t.Fatalf("%s: chart = %+v", label, got)
		}
	}
	check("after SetChart", s)
	data, err := s.Save()
	if err != nil {
		t.Fatalf("Save: %v", err)
	}
	reopened := NewSession()
	if _, err := reopened.Open(data); err != nil {
		t.Fatalf("Open of the saved file: %v", err)
	}
	check("reopened", reopened)

	if _, err := s.Undo(); err != nil {
		t.Fatalf("Undo: %v", err)
	}
	if got := chartsJSON(t, s, "Sheet1"); got != before {
		t.Errorf("charts after the undo:\n got %s\nwant %s", got, before)
	}
	if _, err := s.Redo(); err != nil {
		t.Fatalf("Redo: %v", err)
	}
	check("after the redo", s)
}

func TestRemoveChart(t *testing.T) {
	sessions := map[string]func() (*Session, string){
		"library": func() (*Session, string) {
			s := NewSession()
			if _, err := s.OpenExample("charts"); err != nil {
				t.Fatalf("OpenExample: %v", err)
			}
			return s, "Charts"
		},
		"file": func() (*Session, string) {
			s := NewSession()
			if _, err := s.OpenExample("charts"); err != nil {
				t.Fatalf("OpenExample: %v", err)
			}
			data, err := s.Save()
			if err != nil {
				t.Fatalf("Save: %v", err)
			}
			if _, err := s.Open(data); err != nil {
				t.Fatalf("Open: %v", err)
			}
			return s, "Charts"
		},
	}
	for name, open := range sessions {
		s, sheet := open()
		before := chartsJSON(t, s, sheet)
		all := chartsOf(t, s, sheet)
		if all[0].Fixed != (name == "file") {
			t.Fatalf("%s: fixed = %v", name, all[0].Fixed)
		}

		res, err := s.RemoveChart(sheet, 1)
		if err != nil {
			t.Fatalf("%s: RemoveChart: %v", name, err)
		}
		if res.History.UndoLabel != "Remove chart" {
			t.Errorf("%s: history after RemoveChart = %+v", name, res.History)
		}
		got := chartsOf(t, s, sheet)
		if len(got) != len(all)-1 || got[0].Title != all[0].Title || got[1].Title != all[2].Title || got[1].Index != 1 {
			t.Fatalf("%s: charts after RemoveChart = %+v", name, got)
		}
		// An edit of a chart after the removal, then an undo of both.
		spec := specOf(got[1])
		spec.Title = "After the removal"
		if _, err := s.SetChart(sheet, 1, spec); err != nil {
			t.Fatalf("%s: SetChart after RemoveChart: %v", name, err)
		}
		data, err := s.Save()
		if err != nil {
			t.Fatalf("%s: Save: %v", name, err)
		}
		reopened := NewSession()
		if _, err := reopened.Open(data); err != nil {
			t.Fatalf("%s: Open of the saved file: %v", name, err)
		}
		if got := chartsOf(t, reopened, sheet); len(got) != len(all)-1 || got[1].Title != "After the removal" {
			t.Errorf("%s: charts of the saved file = %+v", name, got)
		}
		for i := 0; i < 2; i++ {
			if _, err := s.Undo(); err != nil {
				t.Fatalf("%s: Undo %d: %v", name, i, err)
			}
		}
		if got := chartsJSON(t, s, sheet); got != before {
			t.Errorf("%s: charts after the undo:\n got %s\nwant %s", name, got, before)
		}
		if _, err := s.Redo(); err != nil {
			t.Fatalf("%s: Redo: %v", name, err)
		}
		if got := chartsOf(t, s, sheet); len(got) != len(all)-1 {
			t.Errorf("%s: %d charts after the redo, want %d", name, len(got), len(all)-1)
		}
	}
}

func TestChartEditErrors(t *testing.T) {
	s := NewSession()
	if _, err := s.OpenExample("charts"); err != nil {
		t.Fatalf("OpenExample: %v", err)
	}
	before := chartsJSON(t, s, "Charts")
	cur := chartsOf(t, s, "Charts")[0]
	bad := map[string]func(*ChartSpec){
		"legend":       func(c *ChartSpec) { c.Legend = "middle" },
		"type":         func(c *ChartSpec) { c.Type = "radar" },
		"anchor":       func(c *ChartSpec) { c.Row = 0 },
		"no series":    func(c *ChartSpec) { c.Series = nil },
		"no values":    func(c *ChartSpec) { c.Series[0].ValuesRef = "" },
		"values block": func(c *ChartSpec) { c.Series[0].ValuesRef = "B2:C7" },
		"other sheet":  func(c *ChartSpec) { c.Series[0].ValuesRef = "Nope!B2:B7" },
	}
	for name, change := range bad {
		spec := specOf(cur)
		change(&spec)
		if _, err := s.SetChart("Charts", 0, spec); err == nil {
			t.Errorf("SetChart with a bad %s: no error", name)
		}
	}
	if _, err := s.SetChart("Charts", 9, specOf(cur)); err == nil {
		t.Error("SetChart with an index that has no chart: no error")
	}
	if _, err := s.SetChart("Nope", 0, specOf(cur)); err == nil {
		t.Error("SetChart on a sheet that is not in the workbook: no error")
	}
	if _, err := s.RemoveChart("Charts", -1); err == nil {
		t.Error("RemoveChart with a negative index: no error")
	}
	if _, err := s.RemoveChart("Nope", 0); err == nil {
		t.Error("RemoveChart on a sheet that is not in the workbook: no error")
	}
	if s.History().CanUndo || chartsJSON(t, s, "Charts") != before {
		t.Error("a call that failed changed the charts or the history")
	}
}

// TestSetChartMovesAChartOfAFile checks a change of the anchor and the
// size of a chart of an opened file, as the UI makes it with the mouse:
// one step, with an undo and a redo, and the place in the saved file.
func TestSetChartMovesAChartOfAFile(t *testing.T) {
	s := chartSession(t, werkbook.Chart{
		Type: werkbook.ChartColumn, Title: "Sales", Anchor: "D3", Width: 300, Height: 200,
		Series: []werkbook.ChartSeries{{NameRef: "B1", Categories: "A2:A4", Values: "B2:B4"}},
	})
	before := chartsJSON(t, s, "Sheet1")
	spec := specOf(chartsOf(t, s, "Sheet1")[0])
	spec.Row, spec.Col, spec.Width, spec.Height = 12, 2, 420, 260
	res, err := s.SetChart("Sheet1", 0, spec)
	if err != nil {
		t.Fatalf("SetChart: %v", err)
	}
	if !res.History.CanUndo || res.History.UndoLabel != "Edit chart" {
		t.Fatalf("history after the move = %+v", res.History)
	}
	place := func(s *Session) [4]int {
		c := chartsOf(t, s, "Sheet1")[0]
		return [4]int{c.Row, c.Col, c.Width, c.Height}
	}
	want := [4]int{12, 2, 420, 260}
	if got := place(s); got != want {
		t.Fatalf("place after the move = %v, want %v", got, want)
	}
	moved := chartsJSON(t, s, "Sheet1")

	if _, err := s.Undo(); err != nil {
		t.Fatalf("Undo: %v", err)
	}
	if got := chartsJSON(t, s, "Sheet1"); got != before {
		t.Errorf("charts after the undo:\n got %s\nwant %s", got, before)
	}
	if _, err := s.Redo(); err != nil {
		t.Fatalf("Redo: %v", err)
	}
	if got := chartsJSON(t, s, "Sheet1"); got != moved {
		t.Errorf("charts after the redo:\n got %s\nwant %s", got, moved)
	}
	data, err := s.Save()
	if err != nil {
		t.Fatalf("Save: %v", err)
	}
	reopened := NewSession()
	if _, err := reopened.Open(data); err != nil {
		t.Fatalf("Open of the saved file: %v", err)
	}
	if got := place(reopened); got != want {
		t.Errorf("place in the saved file = %v, want %v", got, want)
	}

	// A size that is not valid changes no chart and makes no step.
	spec.Width = 0
	if _, err := s.SetChart("Sheet1", 0, spec); err == nil {
		t.Error("SetChart with the width 0: no error")
	}
	if got := chartsJSON(t, s, "Sheet1"); got != moved {
		t.Errorf("charts after the error:\n got %s\nwant %s", got, moved)
	}
}

// TestChartOfAFileFollowsRowsInTheHistory checks a move of a chart of an
// opened file with an insert of rows after it: the chart follows the rows
// from its new place, and undo and redo go through both steps.
func TestChartOfAFileFollowsRowsInTheHistory(t *testing.T) {
	s := chartSession(t, werkbook.Chart{
		Type: werkbook.ChartColumn, Title: "Sales", Anchor: "D3", Width: 300, Height: 200,
		Series: []werkbook.ChartSeries{{NameRef: "B1", Categories: "A2:A4", Values: "B2:B4"}},
	})
	before := chartsJSON(t, s, "Sheet1")
	spec := specOf(chartsOf(t, s, "Sheet1")[0])
	spec.Row, spec.Col, spec.Width, spec.Height = 12, 2, 420, 260
	if _, err := s.SetChart("Sheet1", 0, spec); err != nil {
		t.Fatalf("SetChart: %v", err)
	}
	moved := chartsJSON(t, s, "Sheet1")
	// The rows are above the chart and above the cells of its series.
	if _, err := s.InsertRows("Sheet1", 1, 3); err != nil {
		t.Fatalf("InsertRows: %v", err)
	}
	c := chartsOf(t, s, "Sheet1")[0]
	if got, want := [4]int{c.Row, c.Col, c.Width, c.Height}, [4]int{15, 2, 420, 260}; got != want {
		t.Fatalf("place after the insert = %v, want %v", got, want)
	}
	if got, want := c.Series[0].ValuesRef, "Sheet1!$B$5:$B$7"; got != want {
		t.Errorf("values after the insert = %q, want %q", got, want)
	}
	inserted := chartsJSON(t, s, "Sheet1")

	for i, want := range []string{moved, before} {
		if _, err := s.Undo(); err != nil {
			t.Fatalf("Undo %d: %v", i+1, err)
		}
		if got := chartsJSON(t, s, "Sheet1"); got != want {
			t.Errorf("charts after undo %d:\n got %s\nwant %s", i+1, got, want)
		}
	}
	for i, want := range []string{moved, inserted} {
		if _, err := s.Redo(); err != nil {
			t.Fatalf("Redo %d: %v", i+1, err)
		}
		if got := chartsJSON(t, s, "Sheet1"); got != want {
			t.Errorf("charts after redo %d:\n got %s\nwant %s", i+1, got, want)
		}
	}
	data, err := s.Save()
	if err != nil {
		t.Fatalf("Save: %v", err)
	}
	reopened := NewSession()
	if _, err := reopened.Open(data); err != nil {
		t.Fatalf("Open of the saved file: %v", err)
	}
	if got := chartsJSON(t, reopened, "Sheet1"); got != inserted {
		t.Errorf("charts of the saved file:\n got %s\nwant %s", got, inserted)
	}
}

// TestChartsOfAFileGiveNoStructureWarning checks that a sheet with a
// drawing part has no warning for it: its charts move with rows and
// columns.
func TestChartsOfAFileGiveNoStructureWarning(t *testing.T) {
	s := chartSession(t, werkbook.Chart{
		Type: werkbook.ChartColumn, Title: "Sales", Anchor: "D3", Width: 300, Height: 200,
		Series: []werkbook.ChartSeries{{NameRef: "B1", Categories: "A2:A4", Values: "B2:B4"}},
	})
	if got := chartsOf(t, s, "Sheet1"); len(got) != 1 || !got[0].Fixed {
		t.Fatalf("charts of the file = %+v, want one chart of the file", got)
	}
	meta, err := s.SheetMeta("Sheet1")
	if err != nil {
		t.Fatalf("SheetMeta: %v", err)
	}
	if len(meta.Warnings) != 0 {
		t.Errorf("warnings of a sheet with a chart = %v, want none", meta.Warnings)
	}
}

func TestAddChartOnBlankSheet(t *testing.T) {
	s := NewSession()
	s.New()
	for _, edit := range []Edit{
		{Row: 1, Col: 1, Input: "Month"}, {Row: 1, Col: 2, Input: "Sales"},
		{Row: 2, Col: 1, Input: "Jan"}, {Row: 2, Col: 2, Input: "10"},
		{Row: 3, Col: 1, Input: "Feb"}, {Row: 3, Col: 2, Input: "20"},
	} {
		if err := s.SetCell("Sheet1", edit.Row, edit.Col, edit.Input); err != nil {
			t.Fatalf("SetCell: %v", err)
		}
	}

	// Default size (0, 0 -> 480x288) and anchor at A1 (1, 1).
	spec := ChartSpec{
		Type: "column", Title: "Monthly Sales", Legend: "none",
		Row: 1, Col: 1, Width: 0, Height: 0,
		Series: []ChartSeriesSpec{{NameRef: "B1", CategoriesRef: "A2:A3", ValuesRef: "B2:B3"}},
	}
	res, err := s.AddChart("Sheet1", spec)
	if err != nil {
		t.Fatalf("AddChart: %v", err)
	}
	if res.Index != 0 || !res.History.CanUndo || res.History.UndoLabel != "Add chart" {
		t.Fatalf("AddChart result = %+v", res)
	}
	got := chartsOf(t, s, "Sheet1")
	if len(got) != 1 || got[0].Fixed || got[0].Row != 1 || got[0].Col != 1 ||
		got[0].Width != 480 || got[0].Height != 288 || got[0].Title != "Monthly Sales" ||
		got[0].Series[0].ValuesRef != "Sheet1!$B$2:$B$3" || *got[0].Series[0].Values[1] != 20 {
		t.Fatalf("charts after AddChart = %+v", got)
	}
	addedJSON := chartsJSON(t, s, "Sheet1")

	// Undo removes the chart; redo puts it back.
	hr, err := s.Undo()
	if err != nil {
		t.Fatalf("Undo: %v", err)
	}
	if hr.Label != "Add chart" || hr.Sheet != "Sheet1" || hr.Select != nil {
		t.Errorf("Undo result = %+v", hr)
	}
	if len(chartsOf(t, s, "Sheet1")) != 0 {
		t.Fatalf("charts after undo = %+v, want empty", chartsOf(t, s, "Sheet1"))
	}
	if _, err := s.Redo(); err != nil {
		t.Fatalf("Redo: %v", err)
	}
	if got := chartsJSON(t, s, "Sheet1"); got != addedJSON {
		t.Errorf("charts after redo:\n got %s\nwant %s", got, addedJSON)
	}

	// Save and reopen preserves the chart.
	data, err := s.Save()
	if err != nil {
		t.Fatalf("Save: %v", err)
	}
	reopened := NewSession()
	if _, err := reopened.Open(data); err != nil {
		t.Fatalf("Open: %v", err)
	}
	rgot := chartsOf(t, reopened, "Sheet1")
	if len(rgot) != 1 || rgot[0].Title != "Monthly Sales" || rgot[0].Width != 480 || rgot[0].Height != 288 {
		t.Errorf("reopened charts = %+v", rgot)
	}
}

func TestAddChartOnSheetWithExistingFileChart(t *testing.T) {
	s := chartSession(t, werkbook.Chart{
		Type: werkbook.ChartColumn, Title: "Existing", Anchor: "D2", Width: 300, Height: 200,
		Series: []werkbook.ChartSeries{{NameRef: "B1", Categories: "A2:A4", Values: "B2:B4"}},
	})
	before := chartsJSON(t, s, "Sheet1")

	spec := ChartSpec{
		Type: "line", Title: "Added", Legend: "bottom",
		Row: 14, Col: 4, Width: 360, Height: 220,
		Series: []ChartSeriesSpec{{Name: "Trend", CategoriesRef: "A2:A4", ValuesRef: "B2:B4"}},
	}
	res, err := s.AddChart("Sheet1", spec)
	if err != nil {
		t.Fatalf("AddChart: %v", err)
	}
	if res.Index != 1 {
		t.Fatalf("AddChart index = %d, want 1", res.Index)
	}
	got := chartsOf(t, s, "Sheet1")
	if len(got) != 2 || !got[0].Fixed || got[1].Fixed || got[1].Index != 1 || got[1].Title != "Added" {
		t.Fatalf("charts = %+v", got)
	}

	// Newly added chart can change type; then InsertRows shifts both charts;
	// undoing all three steps restores the exact original state.
	editSpec := specOf(got[1])
	editSpec.Type = "pie"
	if _, err := s.SetChart("Sheet1", 1, editSpec); err != nil {
		t.Fatalf("SetChart on newly added chart: %v", err)
	}
	if _, err := s.InsertRows("Sheet1", 1, 2); err != nil {
		t.Fatalf("InsertRows: %v", err)
	}
	shifted := chartsOf(t, s, "Sheet1")
	if shifted[0].Row != 4 || shifted[1].Row != 16 || shifted[1].Type != "pie" {
		t.Fatalf("charts after InsertRows = %+v", shifted)
	}

	// Save & reopen keeps both charts.
	data, err := s.Save()
	if err != nil {
		t.Fatalf("Save: %v", err)
	}
	reopened := NewSession()
	if _, err := reopened.Open(data); err != nil {
		t.Fatalf("Open: %v", err)
	}
	if rgot := chartsOf(t, reopened, "Sheet1"); len(rgot) != 2 || rgot[0].Title != "Existing" || rgot[1].Title != "Added" || rgot[1].Type != "pie" {
		t.Fatalf("reopened charts = %+v", rgot)
	}

	for i := 0; i < 3; i++ {
		if _, err := s.Undo(); err != nil {
			t.Fatalf("Undo %d: %v", i+1, err)
		}
	}
	if got := chartsJSON(t, s, "Sheet1"); got != before {
		t.Errorf("charts after all undos:\n got %s\nwant %s", got, before)
	}
}

func TestAddChartErrors(t *testing.T) {
	s := NewSession()
	s.New()
	valid := ChartSpec{
		Type: "column", Legend: "right", Row: 1, Col: 3, Width: 0, Height: 0,
		Series: []ChartSeriesSpec{{ValuesRef: "A1:A3"}},
	}
	bad := map[string]func(*ChartSpec){
		"type":      func(c *ChartSpec) { c.Type = "radar" },
		"legend":    func(c *ChartSpec) { c.Legend = "middle" },
		"row":       func(c *ChartSpec) { c.Row = 0 },
		"col":       func(c *ChartSpec) { c.Col = 0 },
		"neg width": func(c *ChartSpec) { c.Width = -10 },
		"no series": func(c *ChartSpec) { c.Series = nil },
		"no values": func(c *ChartSpec) { c.Series[0].ValuesRef = "" },
		"pie two": func(c *ChartSpec) {
			c.Type = "pie"
			c.Series = []ChartSeriesSpec{{ValuesRef: "A1:A3"}, {ValuesRef: "B1:B3"}}
		},
		"bad sheet": func(c *ChartSpec) { c.Series[0].ValuesRef = "Nope!A1:A3" },
	}
	for name, mutateSpec := range bad {
		spec := valid
		spec.Series = append([]ChartSeriesSpec(nil), valid.Series...)
		mutateSpec(&spec)
		if _, err := s.AddChart("Sheet1", spec); err == nil {
			t.Errorf("AddChart with bad %s: no error", name)
		}
	}
	if _, err := s.AddChart("Nope", valid); err == nil {
		t.Error("AddChart on missing sheet: no error")
	}
	if s.History().CanUndo || len(chartsOf(t, s, "Sheet1")) != 0 {
		t.Error("failed AddChart changed charts or history")
	}
}
