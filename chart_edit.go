package werkbook

import (
	"errors"
	"fmt"
	"slices"
	"strings"

	"github.com/jpoz/werkbook/ooxml"
)

// ErrChartSettingFixed is returned by SetChart for a change that the
// library cannot make to a chart of an opened file: a change of its type or
// of the number of its series, and a change of the anchor or the size of a
// chart whose anchor in the file has no cell (an absolute anchor).
var ErrChartSettingFixed = errors.New("setting cannot change for a chart of an opened file")

// ChartUndo reverses one SetChart or RemoveChart. A caller that keeps an
// undo history holds it; other callers can ignore it.
//
// It holds the state of the chart from before the edit: for a chart of an
// opened file, the tree of its chart part and, for a removal or a change of
// the anchor, the parts that the edit changed. Undo therefore restores the
// bytes of the file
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
	// path of its chart part. part is the tree of that part when the edit
	// took the tree out of the file (a change of a setting of the part, or
	// a removal of the part). It is nil when the tree stayed in the file (a
	// change of the anchor only, for example): a later structural edit
	// changes that tree in place, so it is not undo data, and the undo of
	// the structural edit gives the file the tree that the chart edit left.
	fromFile bool
	path     string
	part     *ooxml.ChartPart
	// entries are the opaque entries of the file; nil when the edit did not
	// change them.
	entries []ooxml.OpaqueEntry
	// rels are the relationships of the sheet; nil when the edit did not
	// change them. An edit of the drawing part changes them when another
	// sheet also has the part (sheetDrawingsOwned).
	rels []ooxml.OpaqueRel
}

// newChartUndo takes the state that an edit of chart index, sc, can change.
func (s *Sheet) newChartUndo(index int, sc *sheetChart, removed bool) *ChartUndo {
	u := &ChartUndo{sheet: s, markBefore: s.file.changes, index: index, removed: removed}
	if sc.fromFile {
		u.fromFile, u.path = true, sc.path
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
		if u.rels != nil {
			s.extraRels = u.rels
		}
		if u.part != nil {
			if f.chartParts == nil {
				f.chartParts = make(map[string]*ooxml.ChartPart)
			}
			f.chartParts[u.path] = u.part
		}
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
// is. Type and the number of series must be the values of Charts()[index];
// a change of one of them returns ErrChartSettingFixed. The cached values
// of a series whose references change are read again from the cells.
//
// A change of Anchor, Width or Height of a chart of an opened file is
// written to the anchor of the chart in the drawing part of the sheet; the
// other bytes of the drawing stay. The anchor keeps its kind (one cell with
// a size, or two cells). A new Anchor puts the top left corner of the chart
// at the corner of the cell; a change of the size only keeps the corner
// where the file has it. A drawing part that another sheet also has (a copy
// of the sheet in the same workbook) gets a copy for this sheet first, so
// the chart of the other sheet stays. The change returns
// ErrChartSettingFixed for an anchor of the file that has no cell.
//
// An error leaves the chart as it was. The ChartUndo of a successful call
// restores the chart from before the call.
func (s *Sheet) SetChart(index int, c Chart) (*ChartUndo, error) {
	charts := s.allCharts()
	if index < 0 || index >= len(charts) {
		return nil, fmt.Errorf("chart index %d out of range [0, %d)", index, len(charts))
	}
	sc := charts[index]
	if sc.fromFile {
		u := s.newChartUndo(index, sc, false)
		if err := s.setFileChart(sc, c, u); err != nil {
			return nil, err
		}
		u.markAfter = s.file.changes
		return u, nil
	}
	localIdx := index - len(s.loadFileCharts())
	u := s.newChartUndo(localIdx, sc, false)
	norm, err := s.normalizeChart(c)
	if err != nil {
		return nil, err
	}
	part, err := ooxml.NewChartPart(norm.toDef(), s.file.date1904)
	if err != nil {
		return nil, err
	}
	s.charts[localIdx] = &sheetChart{part: part, anchor: norm.Anchor, width: norm.Width, height: norm.Height}
	s.file.changes++
	u.markAfter = s.file.changes
	return u, nil
}

// setFileChart writes the settings of c that differ from the chart of a
// file. It puts what the call replaced into u, for the undo: the tree of
// the chart part, when a setting of the part changed; the opaque entries
// of the file, when the anchor of the chart changed; and the relationships
// of the sheet, when the sheet got a drawing part of its own for that
// change.
func (s *Sheet) setFileChart(sc *sheetChart, c Chart, u *ChartUndo) error {
	f := s.file
	cur := sc.view()
	if c.Type != cur.Type {
		return fmt.Errorf("chart type %q to %q: %w", cur.Type, c.Type, ErrChartSettingFixed)
	}
	anchor, err := normalizeChartAnchor(c.Anchor)
	if err != nil {
		return err
	}
	if len(c.Series) != len(cur.Series) {
		return fmt.Errorf("chart series count %d to %d: %w", len(cur.Series), len(c.Series), ErrChartSettingFixed)
	}
	// The entries with the new anchor, nil when the anchor stays, and the
	// relationships of the sheet for them, nil when they stay.
	var moved []ooxml.OpaqueEntry
	var movedRels []ooxml.OpaqueRel
	if anchor != cur.Anchor || c.Width != cur.Width || c.Height != cur.Height {
		if moved, movedRels, err = s.moveFileChart(sc, cur, anchor, c.Width, c.Height); err != nil {
			return err
		}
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

	partChanged := part.Modified() && string(part.Bytes()) != string(sc.part.Bytes())
	if !partChanged && moved == nil {
		return nil
	}
	if partChanged {
		u.part = sc.part
		f.chartParts[sc.path] = part
	}
	if moved != nil {
		u.entries, f.opaqueEntries = f.opaqueEntries, moved
	}
	if movedRels != nil {
		u.rels, s.extraRels = s.extraRels, movedRels
	}
	// Another sheet can show the same chart part; each sheet reads it again.
	f.resetFileCharts()
	f.changes++
	return nil
}

// moveFileChart returns the opaque entries of the file with a new anchor
// cell and a new size in pixels for a chart of the file. cur is the view of
// the chart, and anchor a cell name that normalizeChartAnchor gave.
//
// A drawing part that another sheet also has is not changed: the entries
// have a copy of it for this sheet, and the second result is the
// relationships of the sheet for the copy. It is nil when the relationships
// of the sheet stay. The file and the sheet do not change here.
func (s *Sheet) moveFileChart(sc *sheetChart, cur Chart, anchor string, width, height int) ([]ooxml.OpaqueEntry, []ooxml.OpaqueRel, error) {
	if width <= 0 || height <= 0 {
		return nil, nil, fmt.Errorf("chart size %d x %d: the width and the height of a chart of an opened file are above 0", width, height)
	}
	ref, ok := s.fileChartRef(sc)
	if !ok {
		return nil, nil, fmt.Errorf("chart of sheet %q: %w", s.name, ooxml.ErrNoSheetChart)
	}

	// The values of the file stay for each part of the anchor that the
	// change does not need: a size of the file is not always a whole number
	// of pixels.
	file := ref.Anchor
	a := ooxml.SheetChartAnchor{
		From:   ooxml.ChartAnchorCell{Col: file.Col, Row: file.Row, ColOff: file.ColOff, RowOff: file.RowOff},
		Width:  file.Width,
		Height: file.Height,
	}
	if file.To != nil {
		a.To = *file.To
	}
	newCell := anchor != cur.Anchor
	if newCell {
		col, row, err := CellNameToCoordinates(anchor)
		if err != nil {
			return nil, nil, fmt.Errorf("%w: chart anchor: %v", ErrInvalidCellRef, err)
		}
		a.From = ooxml.ChartAnchorCell{Col: col - 1, Row: row - 1}
	}
	if width != cur.Width {
		a.Width = int64(width) * emuPerPixel
	}
	if height != cur.Height {
		a.Height = int64(height) * emuPerPixel
	}
	if newCell || width != cur.Width {
		a.To.Col, a.To.ColOff = chartAnchorEnd(a.From.Col+1, a.From.ColOff+int64(width)*emuPerPixel, MaxColumns, s.chartColPixels)
	}
	if newCell || height != cur.Height {
		a.To.Row, a.To.RowOff = chartAnchorEnd(a.From.Row+1, a.From.RowOff+int64(height)*emuPerPixel, MaxRows, s.chartRowPixels)
	}

	// The copy of a drawing part has the anchors of its source in the same
	// order, so the index of the chart is the same.
	entries, rels, owned := s.file.sheetDrawingsOwned(s)
	entries, err := ooxml.SetSheetChartAnchor(rels, entries, sc.refIndex, a)
	if errors.Is(err, ooxml.ErrChartAnchorFixed) {
		return nil, nil, fmt.Errorf("chart anchor %s, size %d x %d to %s, %d x %d: %w: %v", cur.Anchor, cur.Width, cur.Height, anchor, width, height, ErrChartSettingFixed, err)
	}
	if err != nil {
		return nil, nil, fmt.Errorf("move chart of sheet %q: %w", s.name, err)
	}
	if !owned {
		rels = nil
	}
	return entries, rels, nil
}

// chartAnchorEnd returns the second corner of a two-cell anchor on one
// axis: the 0-based cell that has the point at the distance off, in EMU,
// from the start of the 1-based cell first, and the distance of the point
// from the start of that cell. pixels gives the size of a cell and limit is
// the last cell of the axis. It is the reverse of Sheet.chartPixelSize, so
// a chart has the size in Charts that SetChart gave it.
func chartAnchorEnd(first int, off int64, limit int, pixels func(int) int) (cell int, cellOff int64) {
	for first < limit {
		size := int64(pixels(first)) * emuPerPixel
		if off < size {
			break
		}
		off -= size
		first++
	}
	return first - 1, off
}

// fileChartRef returns the anchor of a chart of a file in the drawing part
// of the sheet.
func (s *Sheet) fileChartRef(sc *sheetChart) (ref ooxml.SheetChartRef, ok bool) {
	refs := ooxml.SheetChartRefs(s.extraRels, s.file.opaqueEntries)
	if sc.refIndex < 0 || sc.refIndex >= len(refs) {
		return ref, false
	}
	return refs[sc.refIndex], true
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
// Other drawings of the sheet (other charts, images, shapes) stay. A
// drawing part that another sheet also has (a copy of the sheet in the same
// workbook) gets a copy for this sheet first, so the other sheet keeps the
// chart. The ChartUndo of a successful call puts the chart back.
func (s *Sheet) RemoveChart(index int) (*ChartUndo, error) {
	charts := s.allCharts()
	if index < 0 || index >= len(charts) {
		return nil, fmt.Errorf("chart index %d out of range [0, %d)", index, len(charts))
	}
	sc := charts[index]
	if !sc.fromFile {
		localIdx := index - len(s.loadFileCharts())
		u := s.newChartUndo(localIdx, sc, true)
		s.charts = slices.Delete(s.charts, localIdx, localIdx+1)
		s.file.changes++
		u.markAfter = s.file.changes
		return u, nil
	}
	u := s.newChartUndo(index, sc, true)

	f := s.file

	// The removal works on copies of the lists of the file and of the
	// sheet: these lists are the undo data, and an error leaves them as
	// they are. A drawing part that another sheet also has is not changed:
	// the entries have a copy of it for this sheet.
	entries, rels, owned := f.sheetDrawingsOwned(s)
	if !owned {
		entries = slices.Clone(entries)
	}
	// The tree of a chart part that changed is the source of its bytes, so
	// it goes into the entries before they change. An undo of the edit of a
	// part needs the bytes that the part had before, which the list of the
	// file keeps.
	f.writeChartParts(entries)
	entries, err := ooxml.RemoveSheetChart(rels, entries, sc.refIndex)
	if err != nil {
		return nil, fmt.Errorf("remove chart from sheet %q: %w", s.name, err)
	}
	u.entries = f.opaqueEntries
	f.opaqueEntries = entries
	if owned {
		u.rels, s.extraRels = s.extraRels, rels
	}
	if !slices.ContainsFunc(entries, func(e ooxml.OpaqueEntry) bool { return e.Path == sc.path }) {
		u.part = sc.part
		delete(f.chartParts, sc.path)
	}
	s.fileCharts, s.fileChartsLoaded = nil, false
	f.changes++
	u.markAfter = f.changes
	return u, nil
}
