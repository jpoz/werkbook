package bridge

import (
	"bytes"
	"encoding/json"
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
	want := `[{"type":"column","title":"Sales","xAxisTitle":"Month","yAxisTitle":"USD","legend":"bottom","row":3,"col":4,"width":300,"height":200,` +
		`"series":[{"name":"Sales","categories":["Jan","Feb","Mar",""],"x":[null,null,null,null],"values":[10,null,30,null]}]}]`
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
	want := `[{"type":"scatter","title":"","xAxisTitle":"","yAxisTitle":"","legend":"none","row":1,"col":1,"width":480,"height":288,` +
		`"series":[{"name":"XY","categories":["10","n/a","30"],"x":[10,null,30],"values":[10,null,30]}]}]`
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
