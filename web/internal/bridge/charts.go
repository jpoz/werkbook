package bridge

import (
	"fmt"
	"math"
	"reflect"

	"github.com/jpoz/werkbook"
	"github.com/jpoz/werkbook/formula"
)

const (
	labelAddChart    = "Add chart"
	labelEditChart   = "Edit chart"
	labelRemoveChart = "Remove chart"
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
	Type string `json:"type"`
	// Index is the position of the chart in the list of the sheet. SetChart
	// and RemoveChart take it.
	Index int `json:"index"`
	// Fixed is true for a chart of an opened file: SetChart cannot change
	// its type and the number of its series.
	Fixed      bool   `json:"fixed"`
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
	// Name is the name that the chart shows: the literal name, or the text
	// of the cell of NameRef.
	Name string `json:"name"`
	// NameRef, CategoriesRef and ValuesRef are the references of the
	// series, with the sheet name and in absolute form ("" = none). For a
	// chart of an opened file they are the text of the file.
	NameRef       string `json:"nameRef"`
	CategoriesRef string `json:"categoriesRef"`
	ValuesRef     string `json:"valuesRef"`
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
		col, row := chartAnchorCell(c.Anchor)
		chart := Chart{
			Type:       string(c.Type),
			Index:      i,
			Fixed:      sh.ChartFromFile(i),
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
		for j, d := range data {
			ser := chartSeries(d, fmtr)
			if j < len(c.Series) {
				ser.NameRef = c.Series[j].NameRef
				ser.CategoriesRef = c.Series[j].Categories
				ser.ValuesRef = c.Series[j].Values
			}
			chart.Series = append(chart.Series, ser)
		}
		out = append(out, chart)
	}
	return out, nil
}

// chartAnchorCell returns the column and the row of the anchor of a chart,
// and the cell A1 for an anchor that is not a cell.
func chartAnchorCell(anchor string) (col, row int) {
	col, row, err := werkbook.CellNameToCoordinates(anchor)
	if err != nil {
		return 1, 1
	}
	return col, row
}

// ChartSpec is the settings of a chart for SetChart. The fields have the
// names and the meaning of the fields of Chart.
type ChartSpec struct {
	Type       string            `json:"type"`
	Title      string            `json:"title"`
	XAxisTitle string            `json:"xAxisTitle"`
	YAxisTitle string            `json:"yAxisTitle"`
	Legend     string            `json:"legend"`
	Row        int               `json:"row"`
	Col        int               `json:"col"`
	Width      int               `json:"width"`
	Height     int               `json:"height"`
	Series     []ChartSeriesSpec `json:"series"`
}

// ChartSeriesSpec is the settings of one series for SetChart. Name is the
// literal name; it is not used when NameRef is set.
type ChartSeriesSpec struct {
	Name          string `json:"name"`
	NameRef       string `json:"nameRef"`
	CategoriesRef string `json:"categoriesRef"`
	ValuesRef     string `json:"valuesRef"`
}

// ChartResult is the result of SetChart and RemoveChart.
type ChartResult struct {
	History HistoryState `json:"history"`
}

// AddChartResult is the result of AddChart.
type AddChartResult struct {
	Index   int          `json:"index"`
	History HistoryState `json:"history"`
}

// chartChange is one AddChart, SetChart or RemoveChart of the library. The
// library gives the data to reverse SetChart and RemoveChart
// (werkbook.ChartUndo), which is valid only in strict last-in, first-out
// order, as the data of a structureChange.
type chartChange struct {
	sheet  string
	index  int
	add    bool
	remove bool
	chart  werkbook.Chart // the new settings of a chart that is added or edited
	undo   *werkbook.ChartUndo
}

func (c *chartChange) cost() int { return 1 }

// A chart reads the cells: its settings cannot change a formula result.
func (c *chartChange) recalc() bool { return false }

func (c *chartChange) run(s *Session) error {
	sh := s.file.Sheet(c.sheet)
	if sh == nil {
		return fmt.Errorf("sheet %q not found", c.sheet)
	}
	if c.add {
		if err := sh.AddChart(c.chart); err != nil {
			return err
		}
		c.index = len(sh.Charts()) - 1
		return nil
	}
	var (
		u   *werkbook.ChartUndo
		err error
	)
	if c.remove {
		u, err = sh.RemoveChart(c.index)
	} else {
		u, err = sh.SetChart(c.index, c.chart)
	}
	if err != nil {
		return err
	}
	c.undo = u
	return nil
}

func (c *chartChange) apply(s *Session, redo bool) error {
	if redo {
		return c.run(s)
	}
	if c.add {
		sh := s.file.Sheet(c.sheet)
		if sh == nil {
			return fmt.Errorf("sheet %q not found", c.sheet)
		}
		_, err := sh.RemoveChart(c.index)
		return err
	}
	if c.undo == nil {
		return fmt.Errorf("internal error: no undo data for the chart of sheet %q", c.sheet)
	}
	err := c.undo.Undo()
	c.undo = nil
	return err
}

// chartFromSpec returns the library chart for spec. cur is the chart that
// spec replaces, or the zero value for a new chart.
func chartFromSpec(spec ChartSpec, cur werkbook.Chart) (werkbook.Chart, error) {
	out := werkbook.Chart{
		Type:       werkbook.ChartType(spec.Type),
		Title:      spec.Title,
		Anchor:     cur.Anchor,
		Width:      spec.Width,
		Height:     spec.Height,
		XAxisTitle: spec.XAxisTitle,
		YAxisTitle: spec.YAxisTitle,
	}
	switch spec.Legend {
	case "right":
		out.Legend = werkbook.ChartLegendRight
	case "left", "top", "bottom", "none":
		out.Legend = werkbook.ChartLegend(spec.Legend)
	default:
		return out, fmt.Errorf("unknown legend position %q", spec.Legend)
	}
	// The anchor of an existing chart stays as text when the cell is the
	// same: a chart of a file can have an anchor that Charts reports as A1.
	if col, row := chartAnchorCell(cur.Anchor); cur.Anchor == "" || spec.Col != col || spec.Row != row {
		anchor, err := werkbook.CoordinatesToCellName(spec.Col, spec.Row)
		if err != nil {
			return out, fmt.Errorf("chart anchor: %w", err)
		}
		out.Anchor = anchor
	}
	if len(spec.Series) == 0 {
		return out, fmt.Errorf("a chart needs one or more series")
	}
	for _, ss := range spec.Series {
		ser := werkbook.ChartSeries{NameRef: ss.NameRef, Categories: ss.CategoriesRef, Values: ss.ValuesRef}
		if ss.NameRef == "" {
			ser.Name = ss.Name
		}
		out.Series = append(out.Series, ser)
	}
	return out, nil
}

// chartAt returns the sheet and the chart at index of its charts.
func (s *Session) chartAt(sheet string, index int) (*werkbook.Sheet, werkbook.Chart, error) {
	sh, err := s.sheet(sheet)
	if err != nil {
		return nil, werkbook.Chart{}, err
	}
	charts := sh.Charts()
	if index < 0 || index >= len(charts) {
		return nil, werkbook.Chart{}, fmt.Errorf("chart index %d out of range [0, %d)", index, len(charts))
	}
	return sh, charts[index], nil
}

// AddChart puts a new chart with the settings of spec on a sheet, as one
// undo step, and returns its index.
func (s *Session) AddChart(sheet string, spec ChartSpec) (AddChartResult, error) {
	if _, err := s.sheet(sheet); err != nil {
		return AddChartResult{}, err
	}
	want, err := chartFromSpec(spec, werkbook.Chart{})
	if err != nil {
		return AddChartResult{}, err
	}
	change := &chartChange{sheet: sheet, add: true, chart: want}
	err = s.mutate(labelAddChart, func(rec *recorder) error {
		rec.setSheet(sheet)
		if err := change.run(s); err != nil {
			return err
		}
		rec.other = append(rec.other, change)
		return nil
	})
	if err != nil {
		return AddChartResult{}, err
	}
	return AddChartResult{Index: change.index, History: s.historyOfLastMutation()}, nil
}

// SetChart gives the chart at index of the charts of a sheet the settings
// of spec, as one undo step. A spec with the settings that the chart has
// makes no step. For a chart of an opened file (Chart.Fixed), a change of
// the type or the number of series fails.
func (s *Session) SetChart(sheet string, index int, spec ChartSpec) (ChartResult, error) {
	sh, cur, err := s.chartAt(sheet, index)
	if err != nil {
		return ChartResult{}, err
	}
	want, err := chartFromSpec(spec, cur)
	if err != nil {
		return ChartResult{}, err
	}
	change := &chartChange{sheet: sheet, index: index, chart: want}
	err = s.mutate(labelEditChart, func(rec *recorder) error {
		rec.setSheet(sheet)
		if err := change.run(s); err != nil {
			return err
		}
		if reflect.DeepEqual(sh.Charts()[index], cur) {
			// The library normalized the settings to the settings that the
			// chart had. Its undo gives the workbook its old mark back.
			return change.apply(s, false)
		}
		rec.other = append(rec.other, change)
		return nil
	})
	if err != nil {
		return ChartResult{}, err
	}
	return ChartResult{History: s.historyOfLastMutation()}, nil
}

// RemoveChart removes the chart at index of the charts of a sheet, as one
// undo step.
func (s *Session) RemoveChart(sheet string, index int) (ChartResult, error) {
	if _, _, err := s.chartAt(sheet, index); err != nil {
		return ChartResult{}, err
	}
	change := &chartChange{sheet: sheet, index: index, remove: true}
	err := s.mutate(labelRemoveChart, func(rec *recorder) error {
		rec.setSheet(sheet)
		if err := change.run(s); err != nil {
			return err
		}
		rec.other = append(rec.other, change)
		return nil
	})
	if err != nil {
		return ChartResult{}, err
	}
	return ChartResult{History: s.historyOfLastMutation()}, nil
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
