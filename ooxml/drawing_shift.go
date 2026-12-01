package ooxml

import (
	"strconv"
	"strings"
)

// SheetDrawingPaths returns the paths of the drawing parts that the
// relationships of a sheet refer to.
func SheetDrawingPaths(rels []OpaqueRel) []string {
	var out []string
	for _, rel := range rels {
		if rel.TargetMode == "External" || !strings.HasSuffix(rel.Type, "/drawing") {
			continue
		}
		// The writer puts each sheet part in xl/worksheets.
		out = append(out, resolvePartTarget("xl/worksheets", rel.Target))
	}
	return out
}

// AnchorMove gives the new position of a marker of a drawing anchor on one
// axis: index is the 0-based row or column and offset the distance in EMU
// from its start. end is true for the marker of the bottom right corner of a
// two-cell anchor.
type AnchorMove func(index int, offset int64, end bool) (int, int64)

// ShiftDrawingAnchors moves the anchors of a drawing part on the axis of
// the rows (cols false) or the columns, as Excel moves objects after an
// insert or a delete of rows or columns:
//
//   - a two-cell anchor (the default "twoCell" edit mode) moves both of its
//     markers, so that it grows or shrinks with its cells;
//   - a two-cell anchor with editAs="oneCell" and a one-cell anchor move with
//     the marker of their top left corner, and keep their size;
//   - a two-cell anchor with editAs="absolute" and an absolute anchor do not
//     move.
//
// It returns the bytes of the part and whether they changed. Only the
// markers that move change; the other bytes of the part stay.
func ShiftDrawingAnchors(data []byte, cols bool, move AnchorMove) ([]byte, bool, error) {
	doc, err := parseXMLDoc(data)
	if err != nil {
		return nil, false, err
	}
	axis, offName := "row", "rowOff"
	if cols {
		axis, offName = "col", "colOff"
	}
	read := func(m *xmlNode) (int, int64, bool) {
		idx, off := m.child(axis), m.child(offName)
		if idx == nil {
			return 0, 0, false
		}
		i, err := strconv.Atoi(idx.content())
		if err != nil {
			return 0, 0, false
		}
		o, _ := strconv.ParseInt(off.content(), 10, 64)
		return i, o, true
	}
	write := func(m *xmlNode, i int, o int64) {
		if idx := m.child(axis); idx.content() != strconv.Itoa(i) {
			idx.setText(strconv.Itoa(i))
		}
		if off := m.child(offName); off != nil && off.content() != strconv.FormatInt(o, 10) {
			off.setText(strconv.FormatInt(o, 10))
		}
	}

	changed := false
	for _, anchor := range doc.root.elements() {
		var from, to *xmlNode
		switch anchor.local {
		case "twoCellAnchor":
			editAs, _ := anchor.attr("editAs")
			if editAs == "absolute" {
				continue
			}
			from, to = anchor.child("from"), anchor.child("to")
			if editAs == "oneCell" && from != nil && to != nil {
				fi, fo, ok1 := read(from)
				ti, to2, ok2 := read(to)
				if !ok1 || !ok2 {
					continue
				}
				ni, no := move(fi, fo, false)
				if ni == fi && no == fo {
					continue
				}
				write(from, ni, no)
				write(to, max(ti+ni-fi, ni), to2)
				changed = true
				continue
			}
		case "oneCellAnchor":
			from = anchor.child("from")
		default:
			continue
		}
		for _, m := range []*xmlNode{from, to} {
			if m == nil {
				continue
			}
			i, o, ok := read(m)
			if !ok {
				continue
			}
			if ni, no := move(i, o, m == to); ni != i || no != o {
				write(m, ni, no)
				changed = true
			}
		}
	}
	if !changed {
		return data, false, nil
	}
	return doc.bytes(), true, nil
}
