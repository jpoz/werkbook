package ooxml

import (
	"errors"
	"fmt"
	"path"
	"strings"
)

// sheetDrawing is a drawing part of a sheet, parsed, with its relationships.
type sheetDrawing struct {
	path     string
	doc      *xmlDoc
	relsPath string
	rels     *xmlDoc // nil when the drawing has no relationships part
	// targets maps an internal relationship ID to the path of its part.
	targets map[string]string
}

// chartAnchor is one anchor of a drawing that shows a chart.
type chartAnchor struct {
	drawing *sheetDrawing
	node    *xmlNode
	rid     string
	entry   *OpaqueEntry
}

// sheetChartAnchors lists the chart anchors of the drawing parts that the
// relationships of a sheet refer to, in the order of SheetChartRefs. An
// anchor whose chart part is not in entries is not in the result.
func sheetChartAnchors(rels []OpaqueRel, entries []OpaqueEntry) []chartAnchor {
	byPath := make(map[string]*OpaqueEntry, len(entries))
	for i := range entries {
		byPath[strings.ToLower(entries[i].Path)] = &entries[i]
	}
	part := func(p string) []byte {
		if e := byPath[strings.ToLower(p)]; e != nil {
			return e.Data
		}
		return nil
	}

	var out []chartAnchor
	for _, rel := range rels {
		if rel.TargetMode == "External" || !strings.HasSuffix(rel.Type, "/drawing") {
			continue
		}
		// The writer puts each sheet part in xl/worksheets.
		drawingPath := resolvePartTarget("xl/worksheets", rel.Target)
		data := part(drawingPath)
		if len(data) == 0 {
			continue
		}
		doc, err := parseXMLDoc(data)
		if err != nil {
			continue
		}
		d := &sheetDrawing{path: drawingPath, doc: doc, targets: make(map[string]string)}
		dir, base := path.Split(drawingPath)
		d.relsPath = dir + "_rels/" + base + ".rels"
		if relsData := part(d.relsPath); len(relsData) > 0 {
			if relsDoc, err := parseXMLDoc(relsData); err == nil {
				d.rels = relsDoc
				for _, r := range relsDoc.root.all("Relationship") {
					id, _ := r.attr("Id")
					target, _ := r.attr("Target")
					if mode, _ := r.attr("TargetMode"); mode != "External" && id != "" {
						d.targets[id] = resolvePartTarget(dir, target)
					}
				}
			}
		}
		for _, anchor := range doc.root.elements() {
			switch anchor.local {
			case "oneCellAnchor", "twoCellAnchor", "absoluteAnchor":
			default:
				continue
			}
			ref := anchor.path("graphicFrame", "graphic", "graphicData", "chart")
			if ref == nil {
				continue
			}
			rid, _ := ref.attrNS("id", NSOfficeDocument, NSOfficeDocumentStrict)
			entry := byPath[strings.ToLower(d.targets[rid])]
			if entry == nil {
				continue
			}
			out = append(out, chartAnchor{drawing: d, node: anchor, rid: rid, entry: entry})
		}
	}
	return out
}

// ErrNoSheetChart is returned by RemoveSheetChart for an index that is not
// the index of a chart of SheetChartRefs.
var ErrNoSheetChart = errors.New("no such chart in the drawing of the sheet")

// RemoveSheetChart takes chart index of SheetChartRefs off the drawing part
// of a sheet, and returns the entries with the change. The input slice does
// not change.
//
// The anchor of the chart is removed from the drawing part; the other bytes
// of the drawing stay. When no other element of the drawing refers to the
// chart part, its relationship is removed from the drawing, and the chart
// part, its relationships part and the parts that only the chart part
// refers to (its style and colour parts, for example) are removed from the
// entries. Only parts below xl/charts/ and xl/drawings/ are removed: a part
// elsewhere (an image, for example) can have a reference from a part that
// is not in the entries, such as a sheet.
func RemoveSheetChart(rels []OpaqueRel, entries []OpaqueEntry, index int) ([]OpaqueEntry, error) {
	out := make([]OpaqueEntry, len(entries))
	copy(out, entries)
	anchors := sheetChartAnchors(rels, out)
	if index < 0 || index >= len(anchors) {
		return nil, fmt.Errorf("%w: index %d, %d charts", ErrNoSheetChart, index, len(anchors))
	}
	a := anchors[index]
	d := a.drawing
	chartPath := a.entry.Path
	d.doc.root.remove(a.node)
	d.doc.root.childrenChanged()

	// Another element of the drawing can refer to the same chart part.
	if !refersToRID(d.doc.root, a.rid) && d.rels != nil {
		for _, r := range d.rels.root.all("Relationship") {
			if id, _ := r.attr("Id"); id == a.rid {
				d.rels.root.remove(r)
				d.rels.root.childrenChanged()
			}
		}
	}
	setEntryData(out, d.path, d.doc.bytes())
	if d.rels != nil {
		setEntryData(out, d.relsPath, d.rels.bytes())
	}
	return pruneUnreferencedParts(out, chartPath), nil
}

// refersToRID reports whether an element below n has an r:id, r:embed or
// r:link attribute with the relationship ID.
func refersToRID(n *xmlNode, rid string) bool {
	for _, c := range n.elements() {
		for _, local := range []string{"id", "embed", "link"} {
			if v, ok := c.attrNS(local, NSOfficeDocument, NSOfficeDocumentStrict); ok && v == rid {
				return true
			}
		}
		if refersToRID(c, rid) {
			return true
		}
	}
	return false
}

func setEntryData(entries []OpaqueEntry, p string, data []byte) {
	for i := range entries {
		if strings.EqualFold(entries[i].Path, p) {
			entries[i].Data = data
			return
		}
	}
}

// relsPathOf returns the path of the relationships part of a part.
func relsPathOf(p string) string {
	dir, base := path.Split(p)
	return dir + "_rels/" + base + ".rels"
}

// relsSourceDir returns the directory of the part that a relationships part
// belongs to, and false for a path that is not a relationships part.
func relsSourceDir(relsPath string) (string, bool) {
	dir, base := path.Split(relsPath)
	if !strings.HasSuffix(base, ".rels") || path.Base(dir) != "_rels" {
		return "", false
	}
	src := path.Dir(strings.TrimSuffix(dir, "/"))
	if src == "." {
		src = ""
	}
	return src, true
}

// relTargets returns the paths of the internal targets of a relationships
// part.
func relTargets(relsPath string, data []byte) []string {
	dir, ok := relsSourceDir(relsPath)
	if !ok {
		return nil
	}
	root := parseXMLTree(data)
	if root == nil {
		return nil
	}
	var out []string
	for _, r := range root.all("Relationship") {
		if mode, _ := r.attr("TargetMode"); mode == "External" {
			continue
		}
		if target, _ := r.attr("Target"); target != "" {
			out = append(out, resolvePartTarget(dir, target))
		}
	}
	return out
}

// pruneUnreferencedParts removes the part at start when no relationships
// part of the entries refers to it, with its relationships part, and then
// the parts that it referred to that no other part refers to. It removes
// only chart and drawing parts.
func pruneUnreferencedParts(entries []OpaqueEntry, start string) []OpaqueEntry {
	queue := []string{start}
	for len(queue) > 0 {
		p := queue[0]
		queue = queue[1:]
		if lp := strings.ToLower(p); !strings.HasPrefix(lp, "xl/charts/") && !strings.HasPrefix(lp, "xl/drawings/") {
			continue
		}
		var own []byte
		hasPart, referenced := false, false
		relsPath := relsPathOf(p)
		for _, e := range entries {
			switch {
			case strings.EqualFold(e.Path, p):
				hasPart = true
			case strings.EqualFold(e.Path, relsPath):
				own = e.Data
			default:
				for _, t := range relTargets(e.Path, e.Data) {
					if strings.EqualFold(t, p) {
						referenced = true
					}
				}
			}
		}
		if !hasPart || referenced {
			continue
		}
		kept := entries[:0:0]
		for _, e := range entries {
			if !strings.EqualFold(e.Path, p) && !strings.EqualFold(e.Path, relsPath) {
				kept = append(kept, e)
			}
		}
		entries = kept
		queue = append(queue, relTargets(relsPath, own)...)
	}
	return entries
}
