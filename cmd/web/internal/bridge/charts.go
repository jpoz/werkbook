package bridge

import (
	"math"

	"github.com/jpoz/werkbook"
	"github.com/jpoz/werkbook/formula"
)

// maxChartPoints limits the points of one chart series that Charts returns.
// A chart with more points than pixels has no use on screen, and a series
// can refer to a column of a million cells.
const maxChartPoints = 5000

// Chart is one chart of a sheet, with the data to draw it. The anchor cell
// is 1-based. Sizes are in CSS pixels.
type Chart struct {
	// Type is "column", "bar", "line", "pie" or "scatter". A file can have
	// a chart of another kind (for example "area"); the UI shows a
	// placeholder for it.
	Type       string `json:"type"`
	Title      string `json:"title"`
	XAxisTitle string `json:"xAxisTitle"`
	YAxisTitle string `json:"yAxisTitle"`
	// Legend is "right", "left", "top", "bottom" or "none".
	Legend string        `json:"legend"`
	Row    int           `json:"row"`
	Col    int           `json:"col"`
	Width  int           `json:"width"`
	Height int           `json:"height"`
	Series []ChartSeries `json:"series"`
}

// ChartSeries is the data of one series. The three lists have the length of
// the longest of the categories and the values, with a limit of 5,000
// points.
type ChartSeries struct {
	Name string `json:"name"`
	// Categories is the display text of the category of each point ("" for
	// a point with no category).
	Categories []string `json:"categories"`
	// X is the category of each point as a number, and null when the
	// category is not a number. A scatter chart uses it.
	X []*float64 `json:"x"`
	// Values is the number of each point, and null for a cell that has no
	// number.
	Values []*float64 `json:"values"`
}

// Charts returns the charts of a sheet with the current values of the cells
// of their series.
func (s *Session) Charts(sheet string) ([]Chart, error) {
	sh, err := s.sheet(sheet)
	if err != nil {
		return nil, err
	}
	s.ensureCalculated()
	fmtr := newFormatter(s.file.Date1904())

	out := []Chart{}
	for i, c := range sh.Charts() {
		data, err := sh.ChartData(i)
		if err != nil {
			return nil, err
		}
		col, row, err := werkbook.CellNameToCoordinates(c.Anchor)
		if err != nil {
			col, row = 1, 1
		}
		chart := Chart{
			Type:       string(c.Type),
			Title:      c.Title,
			XAxisTitle: c.XAxisTitle,
			YAxisTitle: c.YAxisTitle,
			Legend:     chartLegendName(c.Legend),
			Row:        row,
			Col:        col,
			Width:      c.Width,
			Height:     c.Height,
			Series:     []ChartSeries{},
		}
		for _, d := range data {
			chart.Series = append(chart.Series, chartSeries(d, fmtr))
		}
		out = append(out, chart)
	}
	return out, nil
}

func chartLegendName(l werkbook.ChartLegend) string {
	if l == werkbook.ChartLegendRight {
		return "right"
	}
	return string(l)
}

func chartSeries(d werkbook.ChartSeriesData, fmtr formatter) ChartSeries {
	n := min(max(len(d.Categories), len(d.Values)), maxChartPoints)
	ser := ChartSeries{
		Name:       d.Name,
		Categories: make([]string, n),
		X:          make([]*float64, n),
		Values:     make([]*float64, n),
	}
	for i := 0; i < n; i++ {
		if i < len(d.Categories) {
			v := d.Categories[i]
			ser.Categories[i] = chartCategoryText(v, d.CategoryFormat, fmtr)
			ser.X[i] = chartNumber(v)
		}
		if i < len(d.Values) {
			ser.Values[i] = chartNumber(d.Values[i])
		}
	}
	return ser
}

// chartNumber returns the number of a value, or nil when the value is not a
// number that a chart can plot.
func chartNumber(v werkbook.Value) *float64 {
	if v.Type != werkbook.TypeNumber || math.IsNaN(v.Number) || math.IsInf(v.Number, 0) {
		return nil
	}
	n := v.Number
	return &n
}

func chartCategoryText(v werkbook.Value, code string, fmtr formatter) string {
	if v.Type == werkbook.TypeNumber {
		if code != "" && code != "General" {
			if text, ok := fmtr.format(v.Number, code); ok {
				return text
			}
		}
		return formula.ValueToString(formula.NumberVal(v.Number))
	}
	return fmtr.display(v, nil)
}
