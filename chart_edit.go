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

// ChartUndo reverses one SetChart or RemoveChart. A caller that keeps an
// undo history holds it; other callers can ignore it.
//
// It holds the state of the chart from before the edit: for a chart of an
// opened file, the tree of its chart part and, for a removal, the parts
// that the removal changed. Undo therefore restores the bytes of the file
// exactly, which a second SetChart with the old settings does not (a
// legend that was removed and added again has lost its formatting, for
// example).
//
// Undo is valid only for the workbook as the edit left it: it compares the
// change mark of the workbook (File.ChangeMark) and returns an error when
// the workbook changed. A caller that keeps a history must undo later
// changes first, in reverse order, and must give the workbook its mark back
// (File.RestoreChangeMark) when it reversed those changes by other means
// than an undo value of the library.
type ChartUndo struct {
	sheet                 *Sheet
	markBefore, markAfter uint64
	done                  bool

	// index is the index of the chart, and removed is true for a removal.
	index   int
	removed bool
	// chart is the chart from before the edit of a chart that AddChart
	// made. The edit took it out of the list of the sheet, so no later
	// change of the workbook (a structural edit and its undo, for example)
	// changes it. The other charts of the list are not undo data: they can
	// be other values at the time of the undo.
	chart *sheetChart
	// fromFile is true for an edit of a chart of an opened file. path is the
	// path of its chart part and part the tree of that part.
	fromFile bool
	path     string
	part     *ooxml.ChartPart
	// entries are the opaque entries of the file; nil when the edit did not
	// change them.
	entries []ooxml.OpaqueEntry
}

// newChartUndo takes the state that an edit of chart index, sc, can change.
func (s *Sheet) newChartUndo(index int, sc *sheetChart, removed bool) *ChartUndo {
	u := &ChartUndo{sheet: s, markBefore: s.file.changes, index: index, removed: removed}
	if sc.fromFile {
		u.fromFile, u.path, u.part = true, sc.path, sc.part
	} else {
		u.chart = sc
	}
	return u
}

// Undo restores the chart from before the edit. See the type comment for
// the condition: no other change after the edit.
func (u *ChartUndo) Undo() error {
	if u == nil || u.sheet == nil {
		return errors.New("chart undo: no edit")
	}
	if u.done {
		return errors.New("chart undo: the edit is already undone")
	}
	s := u.sheet
	f := s.file
	if f.Sheet(s.name) != s {
		return fmt.Errorf("chart undo: sheet %q is not in the workbook", s.name)
	}
	if f.changes != u.markAfter {
		return errors.New("chart undo: the workbook changed after the edit; undo the later changes first")
	}
	if !u.fromFile {
		// The mark says that the list has the charts that the edit left.
		if n := len(s.charts); u.index > n || (!u.removed && u.index == n) {
			return fmt.Errorf("chart undo: sheet %q has %d charts, no chart %d", s.name, n, u.index)
		}
	}
	u.done = true

	switch {
	case u.fromFile:
	case u.removed:
		s.charts = slices.Insert(s.charts, u.index, u.chart)
	default:
		s.charts[u.index] = u.chart
	}
	if u.fromFile {
		if u.entries != nil {
			f.opaqueEntries = u.entries
		}
		if f.chartParts == nil {
			f.chartParts = make(map[string]*ooxml.ChartPart)
		}
		f.chartParts[u.path] = u.part
		f.resetFileCharts()
	}
	// The workbook is in the state from before the edit again.
	f.changes = u.markBefore
	return nil
}

// resetFileCharts makes each sheet read the charts of its drawing part
// again. Two sheets can show the same chart part (a CopySheet in the same
// workbook), so a change of a part is a change for all sheets.
func (f *File) resetFileCharts() {
	for _, sh := range f.sheets {
		sh.fileCharts, sh.fileChartsLoaded = nil, false
	}
}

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
// An error leaves the chart as it was. The ChartUndo of a successful call
// restores the chart from before the call.
func (s *Sheet) SetChart(index int, c Chart) (*ChartUndo, error) {
	charts := s.allCharts()
	if index < 0 || index >= len(charts) {
		return nil, fmt.Errorf("chart index %d out of range [0, %d)", index, len(charts))
	}
	sc := charts[index]
	u := s.newChartUndo(index, sc, false)
	if sc.fromFile {
		if err := s.setFileChart(sc, c); err != nil {
			return nil, err
		}
		u.markAfter = s.file.changes
		return u, nil
	}
	norm, err := s.normalizeChart(c)
	if err != nil {
		return nil, err
	}
	part, err := ooxml.NewChartPart(norm.toDef(), s.file.date1904)
	if err != nil {
		return nil, err
	}
	s.charts[index] = &sheetChart{part: part, anchor: norm.Anchor, width: norm.Width, height: norm.Height}
	s.file.changes++
	u.markAfter = s.file.changes
	return u, nil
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
	s.file.chartParts[sc.path] = part
	// Another sheet can show the same chart part; each sheet reads it again.
	s.file.resetFileCharts()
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
// part. The ChartUndo of a successful call puts the chart back.
func (s *Sheet) RemoveChart(index int) (*ChartUndo, error) {
	charts := s.allCharts()
	if index < 0 || index >= len(charts) {
		return nil, fmt.Errorf("chart index %d out of range [0, %d)", index, len(charts))
	}
	sc := charts[index]
	u := s.newChartUndo(index, sc, true)
	if !sc.fromFile {
		s.charts = slices.Delete(s.charts, index, index+1)
		s.file.changes++
		u.markAfter = s.file.changes
		return u, nil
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
				return nil, fmt.Errorf("remove chart from sheet %q: %w: %q", s.name, ErrChartDrawingShared, other.name)
			}
		}
	}

	// The tree of a chart part that changed is the source of its bytes, so
	// it goes into the entries before they change. The entries are a copy:
	// the list of the file is the undo data, and an undo of the edit of a
	// part needs the bytes that the part had before.
	entries := slices.Clone(f.opaqueEntries)
	f.writeChartParts(entries)
	entries, err := ooxml.RemoveSheetChart(s.extraRels, entries, sc.refIndex)
	if err != nil {
		return nil, fmt.Errorf("remove chart from sheet %q: %w", s.name, err)
	}
	u.entries = f.opaqueEntries
	f.opaqueEntries = entries
	if !slices.ContainsFunc(entries, func(e ooxml.OpaqueEntry) bool { return e.Path == sc.path }) {
		delete(f.chartParts, sc.path)
	}
	s.fileCharts, s.fileChartsLoaded = nil, false
	f.changes++
	u.markAfter = f.changes
	return u, nil
}
