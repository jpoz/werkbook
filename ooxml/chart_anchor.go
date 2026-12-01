package ooxml

import (
	"errors"
	"fmt"
	"strconv"
)

// SheetChartAnchor is a place for a chart of the drawing part of a sheet,
// for SetSheetChartAnchor. The cells are 0-based and the offsets and the
// size are in EMU, as in the drawing part.
type SheetChartAnchor struct {
	// From is the cell of the top left corner.
	From ChartAnchorCell
	// To is the cell of the bottom right corner. Only a two-cell anchor
	// has it.
	To ChartAnchorCell
	// Width and Height are the size. Only a one-cell anchor has them.
	Width, Height int64
}

// ErrChartAnchorFixed is returned by SetSheetChartAnchor for an anchor
// that has no cell: an absolute anchor, whose place is a distance from the
// corner of the sheet.
var ErrChartAnchorFixed = errors.New("anchor of the chart has no cell")

// SetSheetChartAnchor gives chart index of SheetChartRefs a new place in
// the drawing part of a sheet, and returns the entries with the change. The
// input slice does not change.
//
// The kind of the anchor stays: a two-cell anchor gets From and To, and a
// one-cell anchor gets From, Width and Height. Only the text of the cells
// and the size of the anchor change; the other bytes of the drawing stay.
func SetSheetChartAnchor(rels []OpaqueRel, entries []OpaqueEntry, index int, a SheetChartAnchor) ([]OpaqueEntry, error) {
	out := make([]OpaqueEntry, len(entries))
	copy(out, entries)
	anchors := sheetChartAnchors(rels, out)
	if index < 0 || index >= len(anchors) {
		return nil, fmt.Errorf("%w: index %d, %d charts", ErrNoSheetChart, index, len(anchors))
	}
	node := anchors[index].node
	switch node.local {
	case "twoCellAnchor":
		if err := setAnchorCell(node, "from", a.From); err != nil {
			return nil, err
		}
		if err := setAnchorCell(node, "to", a.To); err != nil {
			return nil, err
		}
	case "oneCellAnchor":
		ext := node.child("ext")
		if ext == nil {
			return nil, errors.New("chart anchor has no <ext> element")
		}
		if err := setAnchorCell(node, "from", a.From); err != nil {
			return nil, err
		}
		ext.setAttr("cx", strconv.FormatInt(a.Width, 10))
		ext.setAttr("cy", strconv.FormatInt(a.Height, 10))
	default:
		return nil, fmt.Errorf("%w: <%s>", ErrChartAnchorFixed, node.local)
	}
	d := anchors[index].drawing
	setEntryData(out, d.path, d.doc.bytes())
	return out, nil
}

// setAnchorCell writes a cell to the <from> or <to> element of an anchor.
// The schema gives the element its four children, so one that is missing is
// an error and not a reason to add it.
func setAnchorCell(anchor *xmlNode, local string, c ChartAnchorCell) error {
	cell := anchor.child(local)
	fields := []struct {
		local string
		value int64
	}{
		{"col", int64(c.Col)},
		{"colOff", c.ColOff},
		{"row", int64(c.Row)},
		{"rowOff", c.RowOff},
	}
	for _, f := range fields {
		n := cell.child(f.local)
		if n == nil {
			return fmt.Errorf("chart anchor has no <%s> in <%s>", f.local, local)
		}
		n.setText(strconv.FormatInt(f.value, 10))
	}
	return nil
}
