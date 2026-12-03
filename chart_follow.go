package werkbook

import (
	"fmt"
	"path"
	"slices"
	"strings"

	"github.com/jpoz/werkbook/formula"
	"github.com/jpoz/werkbook/ooxml"
)

// ownSheetDrawingsInData returns entries and the relationships of sheets[idx]
// with a private copy of any drawing part that another sheet in sheets also
// refers to. Used when building WorkbookData for save so CopySheet stays
// isolated when new charts are appended to one sheet's passthrough drawing.
func ownSheetDrawingsInData(sheets []ooxml.SheetData, idx int, entries []ooxml.OpaqueEntry) ([]ooxml.OpaqueEntry, []ooxml.OpaqueRel) {
	rels := sheets[idx].ExtraRels
	shared := func(p string) bool {
		for j := range sheets {
			if j == idx {
				continue
			}
			for _, q := range ooxml.SheetDrawingPaths(sheets[j].ExtraRels) {
				if strings.EqualFold(p, q) {
					return true
				}
			}
		}
		return false
	}
	owned := false
	for i, rel := range rels {
		paths := ooxml.SheetDrawingPaths([]ooxml.OpaqueRel{rel})
		if len(paths) == 0 || !shared(paths[0]) {
			continue
		}
		src := opaqueEntryIndex(entries, paths[0])
		if src < 0 {
			continue
		}
		if !owned {
			entries, rels, owned = slices.Clone(entries), slices.Clone(rels), true
		}
		dst := freeDrawingPath(entries)
		e := entries[src]
		e.Path = dst
		entries = append(entries, e)
		if r := opaqueEntryIndex(entries, drawingRelsPath(paths[0])); r >= 0 {
			re := entries[r]
			re.Path = drawingRelsPath(dst)
			entries = append(entries, re)
		}
		rels[i].Target = "../drawings/" + path.Base(dst)
	}
	return entries, rels
}

// shiftSheetDrawings moves the anchors of the drawing parts of s after an
// insert or a delete of rows or columns, as Excel moves the charts, images
// and shapes of the sheet. A drawing part that another sheet also has gets
// a copy of its own first, so that the other sheet does not change.
func (f *File) shiftSheetDrawings(s *Sheet, e formula.StructuralEdit) {
	paths := ooxml.SheetDrawingPaths(s.extraRels)
	if len(paths) == 0 {
		return
	}
	f.ownSheetDrawings(s)
	move := func(index int, offset int64, end bool) (int, int64) {
		return shiftedDrawingMarker(e, index, offset, end)
	}
	for _, p := range ooxml.SheetDrawingPaths(s.extraRels) {
		i := f.opaqueEntryIndex(p)
		if i < 0 {
			continue
		}
		data, changed, err := ooxml.ShiftDrawingAnchors(f.opaqueEntries[i].Data, e.Cols, move)
		if err != nil || !changed {
			continue
		}
		f.opaqueEntries[i].Data = data
	}
	// The anchors, sizes and indexes of the charts are a read of the
	// drawing: read them again.
	s.fileCharts, s.fileChartsLoaded = nil, false
}

// shiftedDrawingMarker returns the position of a marker of a drawing anchor
// (a 0-based line and an offset in it) after the edit. The marker of the
// bottom right corner at the start of a line (offset 0) is the end of the
// line before it: an insert there does not make the object larger. A marker
// in a deleted band goes to the start of the line after the band.
func shiftedDrawingMarker(e formula.StructuralEdit, index int, offset int64, end bool) (int, int64) {
	last := axisLast(e.Cols)
	if end && offset == 0 && index > 0 {
		// The last line of the object, 1-based, is index.
		line, _, gone := e.ShiftSpan(index, index)
		switch {
		case !gone:
			return line, 0
		case e.Delete:
			return e.At - 1, 0
		default:
			return last - 1, 0
		}
	}
	line, _, gone := e.ShiftSpan(index+1, index+1)
	switch {
	case !gone:
		return line - 1, offset
	case e.Delete:
		return e.At - 1, 0
	default:
		return last - 1, 0
	}
}

// ownSheetDrawings gives s a copy of each of its drawing parts that another
// sheet of the workbook also has (sheetDrawingsOwned).
func (f *File) ownSheetDrawings(s *Sheet) {
	entries, rels, owned := f.sheetDrawingsOwned(s)
	if !owned {
		return
	}
	f.opaqueEntries, s.extraRels = entries, rels
	s.fileCharts, s.fileChartsLoaded = nil, false
}

// sheetDrawingsOwned returns the opaque entries of the file and the
// relationships of s with a copy, for s, of each drawing part of s that
// another sheet of the workbook also has (a copy of a sheet in the same
// workbook has the drawing part of its source). The copy has the
// relationships of the source, so its charts and images are the same parts,
// and its anchors are in the same order.
//
// The file and the sheet do not change. owned is false when s shares no
// drawing part: the results are then the lists of the file and of the
// sheet. When it is true, they are new lists.
func (f *File) sheetDrawingsOwned(s *Sheet) (entries []ooxml.OpaqueEntry, rels []ooxml.OpaqueRel, owned bool) {
	entries, rels = f.opaqueEntries, s.extraRels
	for i, rel := range s.extraRels {
		paths := ooxml.SheetDrawingPaths([]ooxml.OpaqueRel{rel})
		if len(paths) == 0 || !f.drawingSharedWith(s, paths[0]) {
			continue
		}
		src := opaqueEntryIndex(entries, paths[0])
		if src < 0 {
			continue
		}
		if !owned {
			entries, rels, owned = slices.Clone(entries), slices.Clone(rels), true
		}
		dst := freeDrawingPath(entries)
		e := entries[src]
		e.Path = dst
		entries = append(entries, e)
		if r := opaqueEntryIndex(entries, drawingRelsPath(paths[0])); r >= 0 {
			re := entries[r]
			re.Path = drawingRelsPath(dst)
			entries = append(entries, re)
		}
		rels[i].Target = "../drawings/" + path.Base(dst)
	}
	return entries, rels, owned
}

// drawingSharedWith reports whether a sheet other than s has the drawing
// part at p.
func (f *File) drawingSharedWith(s *Sheet, p string) bool {
	for _, other := range f.sheets {
		if other == s {
			continue
		}
		for _, q := range ooxml.SheetDrawingPaths(other.extraRels) {
			if strings.EqualFold(p, q) {
				return true
			}
		}
	}
	return false
}

func (f *File) opaqueEntryIndex(p string) int {
	return opaqueEntryIndex(f.opaqueEntries, p)
}

func opaqueEntryIndex(entries []ooxml.OpaqueEntry, p string) int {
	for i := range entries {
		if strings.EqualFold(entries[i].Path, p) {
			return i
		}
	}
	return -1
}

// freeDrawingPath returns a path for a new drawing part of a file that has
// the entries.
func freeDrawingPath(entries []ooxml.OpaqueEntry) string {
	for n := 1; ; n++ {
		p := fmt.Sprintf("xl/drawings/drawing%d.xml", n)
		if opaqueEntryIndex(entries, p) < 0 {
			return p
		}
	}
}

func drawingRelsPath(p string) string {
	dir, base := path.Split(p)
	return dir + "_rels/" + base + ".rels"
}

// drawingSnapshot is the state of the drawing and chart parts of an opened
// file, for the undo of a structural edit.
type drawingSnapshot struct {
	entries    []ooxml.OpaqueEntry
	chartParts map[string]*ooxml.ChartPart
	rels       map[*Sheet][]ooxml.OpaqueRel
}

// snapshotDrawings returns the state of the drawing and chart parts, or nil
// for a workbook that has no sheet with a drawing part.
func (f *File) snapshotDrawings() *drawingSnapshot {
	var d *drawingSnapshot
	for _, s := range f.sheets {
		if len(ooxml.SheetDrawingPaths(s.extraRels)) == 0 {
			continue
		}
		if d == nil {
			d = &drawingSnapshot{rels: make(map[*Sheet][]ooxml.OpaqueRel)}
		}
		d.rels[s] = cloneOpaqueRels(s.extraRels)
	}
	if d == nil {
		return nil
	}
	d.entries = append([]ooxml.OpaqueEntry(nil), f.opaqueEntries...)
	d.chartParts = make(map[string]*ooxml.ChartPart, len(f.chartParts))
	for p, part := range f.chartParts {
		if part != nil {
			part = part.Clone()
		}
		d.chartParts[p] = part
	}
	return d
}

func (f *File) restoreDrawings(d *drawingSnapshot) {
	if d == nil {
		return
	}
	f.opaqueEntries = d.entries
	f.chartParts = d.chartParts
	for s, rels := range d.rels {
		s.extraRels = rels
	}
	for _, s := range f.sheets {
		s.fileCharts, s.fileChartsLoaded = nil, false
	}
}
