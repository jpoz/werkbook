// Command chartfixtures writes the source workbooks of the chart test
// files in testdata/charts.
//
// The workbooks have charts that werkbook made. An application then opens
// each workbook and saves it again, and the result is a test file with the
// chart parts of that application. See testdata/charts/README.md.
//
//	go run ./scripts/chartfixtures -out /tmp/chart-src
package main

import (
	"flag"
	"fmt"
	"log"
	"os"
	"path/filepath"

	"github.com/jpoz/werkbook"
)

func main() {
	out := flag.String("out", "", "directory for the source workbooks")
	flag.Parse()
	if *out == "" {
		log.Fatal("chartfixtures: -out is required")
	}
	if err := os.MkdirAll(*out, 0o755); err != nil {
		log.Fatal(err)
	}
	for name, build := range map[string]func() (*werkbook.File, error){
		"basic.xlsx":  basic,
		"sheets.xlsx": sheets,
	} {
		f, err := build()
		if err != nil {
			log.Fatalf("chartfixtures: %s: %v", name, err)
		}
		path := filepath.Join(*out, name)
		if err := f.SaveAs(path); err != nil {
			log.Fatalf("chartfixtures: %s: %v", name, err)
		}
		fmt.Println(path)
	}
}

func fill(s *werkbook.Sheet, rows [][]any) error {
	for r, row := range rows {
		for c, v := range row {
			cell, err := werkbook.CoordinatesToCellName(c+1, r+1)
			if err != nil {
				return err
			}
			if err := s.SetValue(cell, v); err != nil {
				return err
			}
		}
	}
	return nil
}

var salesRows = [][]any{
	{"Month", "Sales", "Cost"},
	{"Jan", 10, 4},
	{"Feb", 20, 8.5},
	{"Mar", 30, 12},
	{"Apr", 25, 14},
}

// basic has one chart of each kind that AddChart makes, on one sheet.
func basic() (*werkbook.File, error) {
	f := werkbook.New()
	s := f.Sheet("Sheet1")
	if err := fill(s, salesRows); err != nil {
		return nil, err
	}
	two := []werkbook.ChartSeries{
		{NameRef: "B1", Categories: "A2:A5", Values: "B2:B5"},
		{Name: "Cost", Categories: "A2:A5", Values: "C2:C5"},
	}
	charts := []werkbook.Chart{
		{Type: werkbook.ChartColumn, Title: "Sales & Cost", Anchor: "E2", XAxisTitle: "Month", YAxisTitle: "USD", Series: two},
		{Type: werkbook.ChartBar, Anchor: "E20", Width: 300, Height: 200, XAxisTitle: "Month", YAxisTitle: "USD",
			Legend: werkbook.ChartLegendBottom, Series: two},
		{Type: werkbook.ChartLine, Title: "Line", Anchor: "M2", Legend: werkbook.ChartLegendNone, Series: two},
		{Type: werkbook.ChartPie, Title: "Pie", Anchor: "M20", Legend: werkbook.ChartLegendLeft, Series: two[:1]},
		{Type: werkbook.ChartScatter, Anchor: "U2", XAxisTitle: "Sales", YAxisTitle: "Cost", Legend: werkbook.ChartLegendTop,
			Series: []werkbook.ChartSeries{{Name: "XY", Categories: "B2:B5", Values: "C2:C5"}}},
	}
	for _, c := range charts {
		if err := s.AddChart(c); err != nil {
			return nil, err
		}
	}
	return f, nil
}

// sheets has charts on two sheets, with data on a sheet whose name must
// have quotation marks in a reference.
func sheets() (*werkbook.File, error) {
	f := werkbook.New()
	data := f.Sheet("Sheet1")
	if err := f.SetSheetName("Sheet1", "Sales Data"); err != nil {
		return nil, err
	}
	if err := fill(data, salesRows); err != nil {
		return nil, err
	}
	report, err := f.NewSheet("Report")
	if err != nil {
		return nil, err
	}
	series := []werkbook.ChartSeries{{
		NameRef:    "'Sales Data'!B1",
		Categories: "'Sales Data'!A2:A5",
		Values:     "'Sales Data'!B2:B5",
	}}
	if err := report.AddChart(werkbook.Chart{Type: werkbook.ChartLine, Title: "Two lines\nof title", Anchor: "B2", Series: series}); err != nil {
		return nil, err
	}
	if err := data.AddChart(werkbook.Chart{Type: werkbook.ChartColumn, Anchor: "E2", YAxisTitle: "USD", Series: series}); err != nil {
		return nil, err
	}
	return f, nil
}
