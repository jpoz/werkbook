package werkbook

import (
	"errors"
	"fmt"
	"slices"
	"strings"

	"github.com/jpoz/werkbook/ooxml"
)

// ErrChartSettingFixed is returned by SetChart for a change that the
// library cannot make to a chart of an opened file: a change of its type,
// its anchor, its size or the number of its series.
var ErrChartSettingFixed = errors.New("setting cannot change for a chart of an opened file")

// ErrChartDrawingShared is returned by RemoveChart for a chart of an opened
// file whose drawing part another sheet also has (a copy of the sheet in
// the same workbook, for example). The removal would change both sheets.
var ErrChartDrawingShared = errors.New("chart drawing part is shared with another sheet")

// SetChart changes the chart at index in Charts() to c. The usual use is a
// read, a change and a write:
//
//	c := sheet.Charts()[0]
//	c.Title = "Sales by month"
//	err := sheet.SetChart(0, c)
//
// For a chart that AddChart made, c is checked as for AddChart and replaces
// the chart.
//
// For a chart of an opened file, only the settings that differ from
// Charts()[index] are written to its chart part, and all other content of
// the part (colours, number formats, data labels, for example) stays as it
// is. Type, Anchor, Width, Height and the number of series must be the
// values of Charts()[index]; a change of one of them returns
// ErrChartSettingFixed. The cached values of a series whose references
// change are read again from the cells.
//
// An error leaves the chart as it was.
func (s *Sheet) SetChart(index int, c Chart) error {
	charts := s.allCharts()
	if index < 0 || index >= len(charts) {
		return fmt.Errorf("chart index %d out of range [0, %d)", index, len(charts))
	}
	sc := charts[index]
	if sc.fromFile {
		return s.setFileChart(sc, c)
	}
	norm, err := s.normalizeChart(c)
	if err != nil {
		return err
	}
	part, err := ooxml.NewChartPart(norm.toDef(), s.file.date1904)
	if err != nil {
		return err
	}
	s.charts[index] = &sheetChart{part: part, anchor: norm.Anchor, width: norm.Width, height: norm.Height}
	s.file.changes++
	return nil
}

func (s *Sheet) setFileChart(sc *sheetChart, c Chart) error {
	cur := sc.view()
	if c.Type != cur.Type {
		return fmt.Errorf("chart type %q to %q: %w", cur.Type, c.Type, ErrChartSettingFixed)
	}
	anchor, err := normalizeChartAnchor(c.Anchor)
	if err != nil {
		return err
	}
	if anchor != cur.Anchor {
		return fmt.Errorf("chart anchor %s to %s: %w", cur.Anchor, anchor, ErrChartSettingFixed)
	}
	if c.Width != cur.Width || c.Height != cur.Height {
		return fmt.Errorf("chart size %d x %d to %d x %d: %w", cur.Width, cur.Height, c.Width, c.Height, ErrChartSettingFixed)
	}
	if len(c.Series) != len(cur.Series) {
		return fmt.Errorf("chart series count %d to %d: %w", len(cur.Series), len(c.Series), ErrChartSettingFixed)
	}

	// The changes go to a copy, so that an error leaves the chart as it was.
	part := sc.part.Clone()
	if c.Title != cur.Title {
		part.SetTitle(c.Title)
	}
	axisTitles := []struct {
		axis      ooxml.ChartAxis
		name      string
		cur, want string
	}{
		{ooxml.ChartAxisX, "X", cur.XAxisTitle, c.XAxisTitle},
		{ooxml.ChartAxisY, "Y", cur.YAxisTitle, c.YAxisTitle},
	}
	for _, at := range axisTitles {
		if at.want == at.cur {
			continue
		}
		if err := part.SetAxisTitle(at.axis, at.want); err != nil {
			return fmt.Errorf("chart %s axis title: %w", at.name, err)
		}
	}
	if c.Legend != cur.Legend {
		switch c.Legend {
		case ChartLegendRight, ChartLegendLeft, ChartLegendTop, ChartLegendBottom, ChartLegendNone:
		default:
			return fmt.Errorf("unknown chart legend position %q", c.Legend)
		}
		if err := part.SetLegendPos(chartLegendPos(c.Legend)); err != nil {
			return err
		}
	}
	for i, ser := range c.Series {
		changed, err := s.setFileChartSeries(part, i, cur.Series[i], ser)
		if err != nil {
			return fmt.Errorf("chart series %d: %w", i+1, err)
		}
		if changed {
			s.file.refreshChartSeriesCache(part, i)
		}
	}

	if !part.Modified() || string(part.Bytes()) == string(sc.part.Bytes()) {
		return nil
	}
	sc.part = part
	s.file.chartParts[sc.path] = part
	s.file.changes++
	return nil
}

// setFileChartSeries writes the settings of series i that differ from cur
// to part. It reports whether a reference changed.
func (s *Sheet) setFileChartSeries(part *ooxml.ChartPart, i int, cur, want ChartSeries) (bool, error) {
	changed := false
	if want.Name != cur.Name || want.NameRef != cur.NameRef {
		if want.Name != "" && want.NameRef != "" {
			return false, errors.New("set Name or NameRef, not both")
		}
		nameRef := ""
		if want.NameRef != "" {
			ref, err := s.normalizeChartRef(want.NameRef)
			if err != nil {
				return false, fmt.Errorf("name: %w", err)
			}
			if ref.cells() != 1 {
				return false, fmt.Errorf("name: %q is not one cell", want.NameRef)
			}
			nameRef = ref.String()
		}
		if err := part.SetSeriesName(i, want.Name, nameRef); err != nil {
			return false, err
		}
		changed = nameRef != ""
	}
	if want.Categories != cur.Categories {
		formula := ""
		if strings.TrimSpace(want.Categories) != "" {
			ref, err := s.normalizeChartRef(want.Categories)
			if err != nil {
				return false, fmt.Errorf("categories: %w", err)
			}
			formula = ref.String()
		}
		if err := part.SetSeriesCategories(i, formula); err != nil {
			return false, err
		}
		changed = true
	}
	if want.Values != cur.Values {
		if strings.TrimSpace(want.Values) == "" {
			return false, errors.New("values: no reference")
		}
		ref, err := s.normalizeChartRef(want.Values)
		if err != nil {
			return false, fmt.Errorf("values: %w", err)
		}
		if err := part.SetSeriesValues(i, ref.String()); err != nil {
			return false, err
		}
		changed = true
	}
	return changed, nil
}

// refreshChartSeriesCache writes the values of the cells of the references
// of series i to the caches of the part. A reference whose cells the
// library cannot read (a defined name or another workbook, for example)
// keeps the cache that the part has.
func (f *File) refreshChartSeriesCache(part *ooxml.ChartPart, i int) {
	sd := part.Def().Series[i]
	cache := ooxml.ChartSeriesCache{
		Categories: f.chartDataCache(sd.Categories, false),
		Values:     f.chartDataCache(sd.Values, true),
	}
	if sd.NameRef != "" {
		cache.Name = sd.NameCache
		if values, ok := f.readableChartRefValues(sd.NameRef); ok && len(values) == 1 {
			text := chartCacheText(values[0])
			cache.Name = &text
		}
	}
	_ = part.SetSeriesCache(i, cache)
}

func (f *File) chartDataCache(ref ooxml.ChartDataRef, numeric bool) *ooxml.ChartCache {
	if values, ok := f.readableChartRefValues(ref.Formula); ok {
		return chartCache(values, numeric)
	}
	return ref.Cache
}

// readableChartRefValues returns the values of the cells of a reference to
// one row or one column of a sheet of the workbook.
func (f *File) readableChartRefValues(ref string) ([]Value, bool) {
	if ref == "" {
		return nil, false
	}
	r, err := parseChartRef(ref, "")
	if err != nil || r.sheet == "" || f.sheetFold(r.sheet) == nil {
		return nil, false
	}
	_, values := f.chartRefValues(ref)
	return values, values != nil
}

func normalizeChartAnchor(a string) (string, error) {
	col, row, err := CellNameToCoordinates(strings.ReplaceAll(a, "$", ""))
	if err != nil {
		return "", fmt.Errorf("%w: chart anchor: %v", ErrInvalidCellRef, err)
	}
	anchor, err := CoordinatesToCellName(col, row)
	if err != nil {
		return "", fmt.Errorf("%w: chart anchor: %v", ErrInvalidCellRef, err)
	}
	return anchor, nil
}

// RemoveChart removes the chart at index in Charts() from the sheet.
//
// For a chart of an opened file, the anchor of the chart is removed from
// the drawing part of the sheet, and the chart part with its style and
// colour parts is removed from the file when nothing else refers to it.
// Other drawings of the sheet (other charts, images, shapes) stay. It
// returns ErrChartDrawingShared when another sheet has the same drawing
// part.
func (s *Sheet) RemoveChart(index int) error {
	charts := s.allCharts()
	if index < 0 || index >= len(charts) {
		return fmt.Errorf("chart index %d out of range [0, %d)", index, len(charts))
	}
	sc := charts[index]
	if !sc.fromFile {
		s.charts = slices.Delete(s.charts, index, index+1)
		s.file.changes++
		return nil
	}

	f := s.file
	drawing := ""
	for _, ref := range ooxml.SheetChartRefs(s.extraRels, f.opaqueEntries) {
		if ref.Path == sc.path {
			drawing = ref.DrawingPath
			break
		}
	}
	for _, other := range f.sheets {
		if other == s {
			continue
		}
		for _, ref := range ooxml.SheetChartRefs(other.extraRels, f.opaqueEntries) {
			if strings.EqualFold(ref.DrawingPath, drawing) {
				return fmt.Errorf("remove chart from sheet %q: %w: %q", s.name, ErrChartDrawingShared, other.name)
			}
		}
	}

	// The tree of a chart part that changed is the source of its bytes, so
	// it goes into the entries before they change.
	f.writeChartParts(f.opaqueEntries)
	entries, err := ooxml.RemoveSheetChart(s.extraRels, f.opaqueEntries, sc.refIndex)
	if err != nil {
		return fmt.Errorf("remove chart from sheet %q: %w", s.name, err)
	}
	f.opaqueEntries = entries
	if !slices.ContainsFunc(entries, func(e ooxml.OpaqueEntry) bool { return e.Path == sc.path }) {
		delete(f.chartParts, sc.path)
	}
	s.fileCharts, s.fileChartsLoaded = nil, false
	f.changes++
	return nil
}
