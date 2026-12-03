package werkbook

import (
	"errors"
	"fmt"
	"math"
	"strconv"
	"strings"

	"github.com/jpoz/werkbook/formula"
	"github.com/jpoz/werkbook/ooxml"
)

// ErrSheetHasDrawing is returned by AddChart for a sheet that has a drawing
// part from its file (charts, images or shapes that the library keeps as
// they are). A new chart cannot be put in such a part.
var ErrSheetHasDrawing = errors.New("sheet already has a drawing part")

// ChartType is the kind of a chart.
type ChartType string

const (
	// ChartColumn is a clustered chart with vertical bars.
	ChartColumn ChartType = "column"
	// ChartBar is a clustered chart with horizontal bars.
	ChartBar ChartType = "bar"
	// ChartLine is a line chart.
	ChartLine ChartType = "line"
	// ChartPie is a pie chart. It has one series.
	ChartPie ChartType = "pie"
	// ChartScatter is an XY chart with markers and no lines. The categories
	// of a series are its X values.
	ChartScatter ChartType = "scatter"
)

// ChartLegend is the position of the legend of a chart.
type ChartLegend string

const (
	// ChartLegendRight is the default position.
	ChartLegendRight  ChartLegend = ""
	ChartLegendLeft   ChartLegend = "left"
	ChartLegendTop    ChartLegend = "top"
	ChartLegendBottom ChartLegend = "bottom"
	// ChartLegendNone gives a chart with no legend.
	ChartLegendNone ChartLegend = "none"
)

// Default chart size in pixels, the size of a new chart in Excel.
const (
	defaultChartWidth  = 480
	defaultChartHeight = 288
	emuPerPixel        = 9525
)

// Chart models a chart on a worksheet.
type Chart struct {
	Type  ChartType
	Title string // "" = no title

	// Anchor is the cell of the top left corner, for example "E2".
	Anchor string
	// Width and Height are the size in pixels. 0 gives the default size
	// (480 x 288); Sheet.Charts returns the size that the chart has.
	Width, Height int

	// XAxisTitle is the title of the category axis (the X axis of a scatter
	// chart; the vertical axis of a bar chart). YAxisTitle is the title of
	// the value axis. A pie chart has no axes.
	XAxisTitle string
	YAxisTitle string

	Legend ChartLegend
	Series []ChartSeries
}

// ChartSeries is one data series of a chart.
//
// Values and Categories are references to one row or one column of cells,
// for example "B2:B10" or "Data!$B$2:$B$10". A reference with no sheet name
// refers to the sheet of the chart. Sheet.Charts returns them with the sheet
// name and in absolute form.
type ChartSeries struct {
	// Name is literal text. NameRef is a reference to one cell that has the
	// name. Set at most one of them.
	Name    string
	NameRef string
	// Categories are the labels of the points (the X values of a scatter
	// chart). Optional.
	Categories string
	// Values are the numbers of the points. Required.
	Values string
}

// sheetChart is one chart of a sheet: its chart part and its anchor.
//
// The chart part is the source of the settings of the chart. A chart that
// AddChart made and a chart of an opened file have the same kind of part;
// they are different in the owner of the anchor. The anchor of a chart of a
// file is in the passthrough drawing part of the sheet, and anchor, width
// and height are a read of it.
type sheetChart struct {
	part *ooxml.ChartPart
	// fromFile is true for a chart of the drawing part of an opened file.
	fromFile bool
	// path is the path of the chart part of a chart of a file, and
	// refIndex its index in ooxml.SheetChartRefs.
	path     string
	refIndex int
	// fileAnchor is the anchor of a chart of a file, as the drawing part
	// has it.
	fileAnchor ooxml.ChartDef
	// anchor is the cell of the top left corner, for example "E2".
	anchor        string
	width, height int // pixels
}

// view returns the settings of the chart that Chart models.
func (c *sheetChart) view() Chart {
	def := c.part.Def()
	out := Chart{
		Type:       ChartType(def.Type),
		Title:      def.Title,
		Anchor:     c.anchor,
		Width:      c.width,
		Height:     c.height,
		XAxisTitle: def.XAxisTitle,
		YAxisTitle: def.YAxisTitle,
		Legend:     chartLegendFromPos(def.LegendPos),
	}
	for _, sd := range def.Series {
		out.Series = append(out.Series, ChartSeries{
			Name:       sd.Name,
			NameRef:    sd.NameRef,
			Categories: sd.Categories.Formula,
			Values:     sd.Values.Formula,
		})
	}
	return out
}

func (c *sheetChart) clone() *sheetChart {
	out := *c
	out.part = c.part.Clone()
	return &out
}

// allCharts returns the charts of the sheet: the charts of the drawing part
// of an opened file, followed by the charts that AddChart put on it.
func (s *Sheet) allCharts() []*sheetChart {
	file := s.loadFileCharts()
	if len(s.charts) == 0 {
		return file
	}
	if len(file) == 0 {
		return s.charts
	}
	return append(append([]*sheetChart(nil), file...), s.charts...)
}

// Charts returns the charts of the sheet: the charts that AddChart put on
// it, or the charts of the drawing part of an opened file.
//
// The result has the settings that Chart models. For a chart of an opened
// file, the references are the text of the file, Type can be a kind that
// AddChart does not make (for example "area"), and Width and Height are
// the size in pixels with the default font of Excel. Like the charts that
// AddChart made, they follow SetSheetName and the insert and delete of rows
// and columns: the references change, and the charts of the edited sheet
// move with their cells.
func (s *Sheet) Charts() []Chart {
	charts := s.allCharts()
	if len(charts) == 0 {
		return nil
	}
	out := make([]Chart, len(charts))
	for i, c := range charts {
		out[i] = c.view()
	}
	return out
}

// ChartFromFile reports whether the chart at index in Charts() is a chart
// of the drawing part of an opened file. SetChart cannot change the type
// and the number of series of such a chart. It is false for a chart that
// AddChart made and for an index with no chart.
func (s *Sheet) ChartFromFile(index int) bool {
	charts := s.allCharts()
	return index >= 0 && index < len(charts) && charts[index].fromFile
}

// ChartSeriesData is the data of one chart series, read from the cells.
type ChartSeriesData struct {
	Name       string
	Categories []Value // nil for a series with no categories
	// CategoryFormat is the number format code of number categories, when
	// the file gives one (for example "m/d/yyyy"). "" = General.
	CategoryFormat string
	Values         []Value
}

// ChartData returns the data of the series of the chart at index in
// Charts(), with the current values of the cells.
//
// For a chart of an opened file, a series whose reference is not one row or
// one column of cells of this workbook (a multi-level category range, a
// defined name, another workbook) gives the values that the file has
// cached for it.
func (s *Sheet) ChartData(index int) ([]ChartSeriesData, error) {
	charts := s.allCharts()
	if index < 0 || index >= len(charts) {
		return nil, fmt.Errorf("chart index %d out of range [0, %d)", index, len(charts))
	}
	series := charts[index].part.Def().Series
	out := make([]ChartSeriesData, len(series))
	for i, sd := range series {
		d := ChartSeriesData{Name: sd.Name}
		if sd.NameRef != "" {
			if values := s.chartDataValues(sd.NameRef, nil); len(values) == 1 {
				d.Name = chartCacheText(values[0])
			} else if sd.NameCache != nil {
				d.Name = *sd.NameCache
			}
		}
		d.Categories = s.chartDataValues(sd.Categories.Formula, sd.Categories.Cache)
		if sd.Categories.Cache != nil {
			d.CategoryFormat = sd.Categories.Cache.FormatCode
		}
		d.Values = s.chartDataValues(sd.Values.Formula, sd.Values.Cache)
		out[i] = d
	}
	return out, nil
}

// maxChartCachePoints limits the values that a cache of a file can give,
// as the point count of a cache is text of the file.
const maxChartCachePoints = 1 << 20

// chartDataValues returns the values of the cells of a series reference of
// a chart on s, or the values of the cache when the reference has no cells
// that the library can read.
func (s *Sheet) chartDataValues(ref string, cache *ooxml.ChartCache) []Value {
	if ref != "" {
		if r, err := parseChartRef(ref, s.name); err == nil {
			if _, values := s.file.chartRefValues(r.String()); values != nil {
				return values
			}
		}
	}
	if cache == nil || cache.Count > maxChartCachePoints {
		return nil
	}
	values := make([]Value, cache.Count)
	for _, pt := range cache.Points {
		if pt.Index < 0 || pt.Index >= len(values) {
			continue
		}
		if cache.Numeric {
			if n, err := strconv.ParseFloat(strings.TrimSpace(pt.Value), 64); err == nil {
				values[pt.Index] = Value{Type: TypeNumber, Number: n}
			}
			continue
		}
		values[pt.Index] = Value{Type: TypeString, String: pt.Value}
	}
	return values
}

// loadFileCharts reads the charts of the drawing part of the sheet one
// time. The chart parts are parsed into trees that the file owns from then
// on (File.chartPart).
func (s *Sheet) loadFileCharts() []*sheetChart {
	if !s.fileChartsLoaded {
		s.fileChartsLoaded = true
		if !s.hasPassthroughDrawing() {
			return nil
		}
		for i, ref := range ooxml.SheetChartRefs(s.extraRels, s.file.opaqueEntries) {
			part := s.file.chartPart(ref.Path)
			if part == nil {
				continue
			}
			c := &sheetChart{part: part, fromFile: true, path: ref.Path, refIndex: i, fileAnchor: ref.Anchor}
			c.anchor, _ = CoordinatesToCellName(min(ref.Anchor.Col+1, MaxColumns), min(ref.Anchor.Row+1, MaxRows))
			s.fileCharts = append(s.fileCharts, c)
		}
	}
	// The size is not a part of the read: a chart with a two-cell anchor
	// has the size of its cells, and the columns and rows of the sheet can
	// have another size at each call.
	for _, c := range s.fileCharts {
		c.width, c.height = s.chartPixelSize(c.fileAnchor)
	}
	return s.fileCharts
}

// chartPart returns the chart part of an opened file at the path of an
// opaque entry, or nil when the part cannot be read as a chart. The part is
// parsed one time: the file keeps the tree, and a change to the tree is
// written by the next save.
func (f *File) chartPart(path string) *ooxml.ChartPart {
	if part, ok := f.chartParts[path]; ok {
		return part
	}
	var part *ooxml.ChartPart
	for i := range f.opaqueEntries {
		if f.opaqueEntries[i].Path == path {
			part, _ = ooxml.ParseChartPart(f.opaqueEntries[i].Data)
			break
		}
	}
	if f.chartParts == nil {
		f.chartParts = make(map[string]*ooxml.ChartPart)
	}
	f.chartParts[path] = part
	return part
}

// writeChartParts puts the chart parts that changed after the file was
// opened into the opaque entries that the writer gets.
func (f *File) writeChartParts(entries []ooxml.OpaqueEntry) {
	for i := range entries {
		if part := f.chartParts[entries[i].Path]; part != nil && part.Modified() {
			entries[i].Data = part.Bytes()
		}
	}
}

// Cell sizes in pixels of a sheet with the default font of Excel.
const (
	defaultColPixels = 64
	defaultRowPixels = 20
)

// chartPixelSize returns the size of a chart of a file in pixels. A chart
// with a two-cell anchor has the size of the cells between its corners.
func (s *Sheet) chartPixelSize(def ooxml.ChartDef) (width, height int) {
	if def.To == nil {
		return int(def.Width / emuPerPixel), int(def.Height / emuPerPixel)
	}
	// Columns and rows from the first corner up to, not including, the
	// cell of the second corner; both are 0-based.
	col1, col2 := def.Col+1, min(def.To.Col, MaxColumns)
	row1, row2 := def.Row+1, min(def.To.Row, MaxRows)
	width = max(col2-col1+1, 0) * defaultColPixels
	for col := range s.colWidths {
		if col >= col1 && col <= col2 {
			width += s.chartColPixels(col) - defaultColPixels
		}
	}
	height = max(row2-row1+1, 0) * defaultRowPixels
	if row2-row1 < len(s.rows) {
		// The usual chart has fewer rows than the sheet has rows with cells.
		for num := row1; num <= row2; num++ {
			height += s.chartRowPixels(num) - defaultRowPixels
		}
	} else {
		for num := range s.rows {
			if num >= row1 && num <= row2 {
				height += s.chartRowPixels(num) - defaultRowPixels
			}
		}
	}
	width += int((def.To.ColOff - def.ColOff) / emuPerPixel)
	height += int((def.To.RowOff - def.RowOff) / emuPerPixel)
	return max(width, 0), max(height, 0)
}

// chartColPixels returns the width of a 1-based column in pixels.
func (s *Sheet) chartColPixels(col int) int {
	if w, ok := s.colWidths[col]; ok {
		return int(math.Round(w*7 + 5))
	}
	return defaultColPixels
}

// chartRowPixels returns the height of a 1-based row in pixels.
func (s *Sheet) chartRowPixels(row int) int {
	if r := s.rows[row]; r != nil && r.height > 0 {
		return int(math.Round(r.height * 96 / 72))
	}
	return defaultRowPixels
}

func chartLegendFromPos(pos string) ChartLegend {
	switch pos {
	case "":
		return ChartLegendNone
	case "l":
		return ChartLegendLeft
	case "t":
		return ChartLegendTop
	case "b":
		return ChartLegendBottom
	default:
		return ChartLegendRight
	}
}

// AddChart puts a chart on the sheet. The chart is written as a chart part
// with the cell values of its series as cached values, so that it shows in
// applications that do not calculate.
//
// The series references follow the cells in InsertRows, DeleteRows,
// InsertCols and DeleteCols, and follow a sheet in SetSheetName.
//
// It returns ErrSheetHasDrawing when the sheet has a drawing reference whose
// drawing part is missing or cannot be read.
func (s *Sheet) AddChart(c Chart) error {
	if s.hasPassthroughDrawing() && !ooxml.CanAddSheetChart(s.extraRels, s.file.opaqueEntries) {
		return fmt.Errorf("add chart to sheet %q: %w", s.name, ErrSheetHasDrawing)
	}
	norm, err := s.normalizeChart(c)
	if err != nil {
		return err
	}
	part, err := ooxml.NewChartPart(norm.toDef(), s.file.date1904)
	if err != nil {
		return err
	}
	s.charts = append(s.charts, &sheetChart{part: part, anchor: norm.Anchor, width: norm.Width, height: norm.Height})
	s.file.changes++
	return nil
}

// toDef returns the settings of a normalized chart for a new chart part.
// The series have no cached values: the save puts them in a copy of the
// part.
func (c Chart) toDef() ooxml.ChartDef {
	def := ooxml.ChartDef{
		Type:       string(c.Type),
		Title:      c.Title,
		XAxisTitle: c.XAxisTitle,
		YAxisTitle: c.YAxisTitle,
		LegendPos:  chartLegendPos(c.Legend),
	}
	for _, ser := range c.Series {
		def.Series = append(def.Series, ooxml.ChartSeriesDef{
			Name:       ser.Name,
			NameRef:    ser.NameRef,
			Categories: ooxml.ChartDataRef{Formula: ser.Categories},
			Values:     ooxml.ChartDataRef{Formula: ser.Values},
		})
	}
	return def
}

func (s *Sheet) hasPassthroughDrawing() bool {
	for _, el := range s.extraElements {
		if el.Name == "drawing" {
			return true
		}
	}
	return false
}

func (s *Sheet) normalizeChart(c Chart) (Chart, error) {
	switch c.Type {
	case ChartColumn, ChartBar, ChartLine, ChartPie, ChartScatter:
	default:
		return Chart{}, fmt.Errorf("unknown chart type %q", c.Type)
	}
	switch c.Legend {
	case ChartLegendRight, ChartLegendLeft, ChartLegendTop, ChartLegendBottom, ChartLegendNone:
	default:
		return Chart{}, fmt.Errorf("unknown chart legend position %q", c.Legend)
	}

	col, row, err := CellNameToCoordinates(strings.ReplaceAll(c.Anchor, "$", ""))
	if err != nil {
		return Chart{}, fmt.Errorf("%w: chart anchor: %v", ErrInvalidCellRef, err)
	}
	anchor, err := CoordinatesToCellName(col, row)
	if err != nil {
		return Chart{}, fmt.Errorf("%w: chart anchor: %v", ErrInvalidCellRef, err)
	}
	if c.Width < 0 || c.Height < 0 {
		return Chart{}, fmt.Errorf("chart size %d x %d is negative", c.Width, c.Height)
	}

	if len(c.Series) == 0 {
		return Chart{}, errors.New("chart has no series")
	}
	if c.Type == ChartPie && len(c.Series) > 1 {
		return Chart{}, fmt.Errorf("a pie chart has one series, got %d", len(c.Series))
	}

	out := c
	out.Anchor = anchor
	// The stored chart has its real size, so Charts gives the same size
	// before a save and after an open of the file.
	if out.Width == 0 {
		out.Width = defaultChartWidth
	}
	if out.Height == 0 {
		out.Height = defaultChartHeight
	}
	out.Series = make([]ChartSeries, len(c.Series))
	for i, ser := range c.Series {
		n, err := s.normalizeChartSeries(ser)
		if err != nil {
			return Chart{}, fmt.Errorf("chart series %d: %w", i+1, err)
		}
		out.Series[i] = n
	}
	return out, nil
}

func (s *Sheet) normalizeChartSeries(ser ChartSeries) (ChartSeries, error) {
	out := ChartSeries{Name: ser.Name}
	if ser.Name != "" && ser.NameRef != "" {
		return ChartSeries{}, errors.New("set Name or NameRef, not both")
	}
	if ser.NameRef != "" {
		ref, err := s.normalizeChartRef(ser.NameRef)
		if err != nil {
			return ChartSeries{}, fmt.Errorf("name: %w", err)
		}
		if ref.cells() != 1 {
			return ChartSeries{}, fmt.Errorf("name: %q is not one cell", ser.NameRef)
		}
		out.NameRef = ref.String()
	}
	if strings.TrimSpace(ser.Values) == "" {
		return ChartSeries{}, errors.New("values: no reference")
	}
	vals, err := s.normalizeChartRef(ser.Values)
	if err != nil {
		return ChartSeries{}, fmt.Errorf("values: %w", err)
	}
	out.Values = vals.String()
	if strings.TrimSpace(ser.Categories) != "" {
		cats, err := s.normalizeChartRef(ser.Categories)
		if err != nil {
			return ChartSeries{}, fmt.Errorf("categories: %w", err)
		}
		out.Categories = cats.String()
	}
	return out, nil
}

// chartRef is a parsed series reference: one row or one column of cells on
// one sheet.
type chartRef struct {
	sheet                  string
	col1, row1, col2, row2 int
}

func (r chartRef) cells() int {
	return (r.col2 - r.col1 + 1) * (r.row2 - r.row1 + 1)
}

// String returns the reference as it is written to the chart part: with the
// sheet name and absolute, for example 'My Sheet'!$B$2:$B$10.
func (r chartRef) String() string {
	out := formatSheetRef(r.sheet) + "$" + ColumnNumberToName(r.col1) + "$" + strconv.Itoa(r.row1)
	if r.col1 != r.col2 || r.row1 != r.row2 {
		out += ":$" + ColumnNumberToName(r.col2) + "$" + strconv.Itoa(r.row2)
	}
	return out
}

// parseChartRef parses a series reference. A reference with no sheet name
// gets defaultSheet. The sheet does not have to exist.
func parseChartRef(ref, defaultSheet string) (chartRef, error) {
	text := strings.TrimPrefix(strings.TrimSpace(ref), "=")
	sheet, cells := defaultSheet, text
	if strings.Contains(text, "!") {
		var err error
		sheet, cells, err = parseDefinedNameRef(text)
		if err != nil {
			return chartRef{}, fmt.Errorf("%w: %v", ErrInvalidCellRef, err)
		}
	}
	col1, row1, col2, row2, err := RangeToCoordinates(strings.ReplaceAll(cells, "$", ""))
	if err != nil {
		return chartRef{}, fmt.Errorf("%w: %v", ErrInvalidCellRef, err)
	}
	if col1 != col2 && row1 != row2 {
		return chartRef{}, fmt.Errorf("%w: %q is not one row or one column", ErrInvalidCellRef, ref)
	}
	return chartRef{sheet: sheet, col1: col1, row1: row1, col2: col2, row2: row2}, nil
}

// normalizeChartRef parses a series reference of a chart on s and checks
// that its sheet is in the workbook.
func (s *Sheet) normalizeChartRef(ref string) (chartRef, error) {
	r, err := parseChartRef(ref, s.name)
	if err != nil {
		return chartRef{}, err
	}
	target := s.file.sheetFold(r.sheet)
	if target == nil {
		return chartRef{}, fmt.Errorf("%w: %q", ErrSheetNotFound, r.sheet)
	}
	r.sheet = target.name
	return r, nil
}

// sheetFold returns the sheet with the given name. Sheet names in references
// do not depend on letter case.
func (f *File) sheetFold(name string) *Sheet {
	if s := f.Sheet(name); s != nil {
		return s
	}
	for _, s := range f.sheets {
		if strings.EqualFold(s.name, name) {
			return s
		}
	}
	return nil
}

func cloneSheetCharts(in []*sheetChart) []*sheetChart {
	if len(in) == 0 {
		return nil
	}
	out := make([]*sheetChart, len(in))
	for i, c := range in {
		out[i] = c.clone()
	}
	return out
}

// eachChartRef calls fn for each series reference of the charts and writes
// a result that is different into the chart part. A part in seen is skipped,
// and each part is added to it: the charts of two sheets can share a part
// (a copy of a sheet of an opened file), and an edit goes to it one time.
// seen can be nil.
func eachChartRef(charts []*sheetChart, seen map[*ooxml.ChartPart]bool, fn func(ref string) string) {
	for _, c := range charts {
		if seen != nil {
			if seen[c.part] {
				continue
			}
			seen[c.part] = true
		}
		// Def gives the references before the changes of this loop.
		for i, sd := range c.part.Def().Series {
			if sd.NameRef != "" {
				if out := fn(sd.NameRef); out != sd.NameRef {
					_ = c.part.SetSeriesName(i, "", out)
				}
			}
			if ref := sd.Categories.Formula; ref != "" {
				if out := fn(ref); out != ref {
					_ = c.part.SetSeriesCategories(i, out)
				}
			}
			if ref := sd.Values.Formula; ref != "" {
				if out := fn(ref); out != ref && out != "" {
					_ = c.part.SetSeriesValues(i, out)
				}
			}
		}
	}
}

// renameSheetInCharts updates the series references of all charts after a
// sheet got a new name.
func (f *File) renameSheetInCharts(oldName, newName string) {
	seen := make(map[*ooxml.ChartPart]bool)
	for _, s := range f.sheets {
		eachChartRef(s.allCharts(), seen, func(ref string) string {
			return rewriteSheetRefsInFormula(ref, oldName, newName)
		})
	}
}

// snapshotCharts returns a copy of the charts of each sheet that has charts.
func (f *File) snapshotCharts() map[*Sheet][]*sheetChart {
	var out map[*Sheet][]*sheetChart
	for _, s := range f.sheets {
		if len(s.charts) == 0 {
			continue
		}
		if out == nil {
			out = make(map[*Sheet][]*sheetChart)
		}
		out[s] = cloneSheetCharts(s.charts)
	}
	return out
}

// shiftCharts applies an insert or a delete of rows or columns on sheet s to
// the charts of the workbook: series references in all sheets follow their
// cells, and the charts of s move with their anchor cell. A chart whose
// anchor cell is deleted stays at the position of the deleted band. The
// drawing parts of s move as Excel moves them (shiftSheetDrawings).
func (f *File) shiftCharts(s *Sheet, e formula.StructuralEdit) {
	seen := make(map[*ooxml.ChartPart]bool)
	for _, sh := range f.sheets {
		eachChartRef(sh.allCharts(), seen, func(ref string) string {
			out, _ := formula.ApplyStructuralEdit(ref, sh.name, e)
			return out
		})
	}
	for i := range s.charts {
		col, row, err := CellNameToCoordinates(s.charts[i].anchor)
		if err != nil {
			continue
		}
		if e.Cols {
			col = shiftedChartAnchor(e, col)
		} else {
			row = shiftedChartAnchor(e, row)
		}
		if anchor, err := CoordinatesToCellName(col, row); err == nil {
			s.charts[i].anchor = anchor
		}
	}
	f.shiftSheetDrawings(s, e)
}

func shiftedChartAnchor(e formula.StructuralEdit, at int) int {
	lo, _, gone := e.ShiftSpan(at, at)
	switch {
	case !gone:
		return lo
	case e.Delete:
		return e.At
	default:
		// An insert moved the anchor off the sheet.
		return axisLast(e.Cols)
	}
}

// chartsFromSheet returns the charts of src for a copy of the sheet with the
// name dstName. References to the source sheet refer to the copy, as in
// Excel.
func chartsFromSheet(src *Sheet, dstName string) []*sheetChart {
	out := cloneSheetCharts(src.charts)
	eachChartRef(out, nil, func(ref string) string {
		return rewriteSheetRefsInFormula(ref, src.name, dstName)
	})
	return out
}

// toData returns the chart for the writer: its anchor and its chart part.
// The part that is written is a copy with the date system of the workbook
// and with the values of the cells of the series as cached values. A
// reference to a sheet that is not in the workbook is written as #REF!; the
// chart keeps the reference.
func (c *sheetChart) toData(f *File, sheetIndex int) ooxml.ChartDef {
	part := c.part.Clone()
	part.SetDate1904(f.date1904)
	for i, sd := range c.part.Def().Series {
		var cache ooxml.ChartSeriesCache
		if sd.NameRef != "" {
			ref, values := f.chartRefValues(sd.NameRef)
			if ref != sd.NameRef {
				_ = part.SetSeriesName(i, "", ref)
			}
			if len(values) == 1 {
				text := chartCacheText(values[0])
				cache.Name = &text
			}
		}
		if formula := sd.Categories.Formula; formula != "" {
			ref, values := f.chartRefValues(formula)
			if ref != formula {
				_ = part.SetSeriesCategories(i, ref)
			}
			cache.Categories = chartCache(values, false)
		}
		if formula := sd.Values.Formula; formula != "" {
			ref, values := f.chartRefValues(formula)
			if ref != formula {
				_ = part.SetSeriesValues(i, ref)
			}
			cache.Values = chartCache(values, true)
		}
		_ = part.SetSeriesCache(i, cache)
	}
	part.FillPieSliceColors()

	col, row, _ := CellNameToCoordinates(c.anchor)
	return ooxml.ChartDef{
		SheetIndex: sheetIndex,
		XML:        part.Bytes(),
		Col:        max(col-1, 0),
		Row:        max(row-1, 0),
		Width:      int64(c.width) * emuPerPixel,
		Height:     int64(c.height) * emuPerPixel,
	}
}

func chartLegendPos(l ChartLegend) string {
	switch l {
	case ChartLegendNone:
		return ""
	case ChartLegendLeft:
		return "l"
	case ChartLegendTop:
		return "t"
	case ChartLegendBottom:
		return "b"
	default:
		return "r"
	}
}

// chartRefValues returns the reference text to write and the values of its
// cells, in order. values is nil when the reference has no cells: a
// reference that an edit made #REF! is written as it is, and a reference to
// a sheet that is not in the workbook is written as #REF!.
func (f *File) chartRefValues(ref string) (out string, values []Value) {
	r, err := parseChartRef(ref, "")
	if err != nil {
		return ref, nil
	}
	sh := f.sheetFold(r.sheet)
	if sh == nil {
		return "#REF!", nil
	}
	values = make([]Value, 0, r.cells())
	for row := r.row1; row <= r.row2; row++ {
		for col := r.col1; col <= r.col2; col++ {
			v, _ := sh.valueAt(col, row)
			values = append(values, v)
		}
	}
	return ref, values
}

// chartCache makes the cached points of a series reference. A number cache
// has the cells that are numbers. A text cache has all cells that are not
// empty. With numeric false, the cache is a number cache only when each
// cell with a value is a number (number categories and X values).
func chartCache(values []Value, numeric bool) *ooxml.ChartCache {
	if values == nil {
		return nil
	}
	if !numeric {
		numeric = true
		seen := false
		for _, v := range values {
			if v.Type == TypeEmpty {
				continue
			}
			seen = true
			if v.Type != TypeNumber {
				numeric = false
				break
			}
		}
		numeric = numeric && seen
	}
	cache := &ooxml.ChartCache{Numeric: numeric, Count: len(values)}
	for i, v := range values {
		switch {
		case v.Type == TypeEmpty:
			continue
		case numeric && (v.Type != TypeNumber || math.IsNaN(v.Number) || math.IsInf(v.Number, 0)):
			continue
		}
		cache.Points = append(cache.Points, ooxml.ChartPoint{Index: i, Value: chartCacheText(v)})
	}
	return cache
}

func chartCacheText(v Value) string {
	switch v.Type {
	case TypeNumber:
		return strconv.FormatFloat(v.Number, 'f', -1, 64)
	case TypeBool:
		if v.Bool {
			return "TRUE"
		}
		return "FALSE"
	case TypeString, TypeError:
		return v.String
	default:
		return ""
	}
}
