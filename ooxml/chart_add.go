package ooxml

import (
	"errors"
	"fmt"
	"path"
	"strconv"
	"strings"
)

const (
	nsSpreadsheetDrawingStrict = "http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing"
	relTypeChartStrict         = NSOfficeDocumentStrict + "/chart"
)

// ErrNoSheetDrawing is returned by AddSheetCharts when a sheet has no
// parseable drawing part in the opaque entries.
var ErrNoSheetDrawing = errors.New("no drawing part for the sheet")

// CanAddSheetChart reports whether rels refer to a drawing part in entries
// that AddSheetCharts can append a chart anchor to.
func CanAddSheetChart(rels []OpaqueRel, entries []OpaqueEntry) bool {
	_, _, _, ok := firstSheetDrawing(rels, entries)
	return ok
}

// AddSheetCharts appends charts to the drawing part of a sheet in entries,
// adding each chart part and its drawing relationship. The input slice does
// not change. Existing anchors, shapes, images and charts in the drawing
// part keep their bytes unchanged.
func AddSheetCharts(rels []OpaqueRel, entries []OpaqueEntry, charts []ChartDef, date1904 bool) ([]OpaqueEntry, error) {
	if len(charts) == 0 {
		return entries, nil
	}
	out := make([]OpaqueEntry, len(entries))
	copy(out, entries)

	drawingPath, doc, _, ok := firstSheetDrawing(rels, out)
	if !ok {
		return nil, ErrNoSheetDrawing
	}

	dir := path.Dir(drawingPath)
	relsPath := relsPathOf(drawingPath)
	relsDoc, hasRels, err := loadOrNewRelsDoc(out, relsPath)
	if err != nil {
		return nil, fmt.Errorf("drawing rels %s: %w", relsPath, err)
	}

	taken := make(map[string]struct{}, len(out)+len(charts))
	for _, e := range out {
		taken[strings.ToLower(e.Path)] = struct{}{}
	}
	usedRIDs := make(map[string]struct{})
	for _, r := range relsDoc.root.all("Relationship") {
		if id, ok := r.attr("Id"); ok && id != "" {
			usedRIDs[id] = struct{}{}
		}
	}

	nextShapeID := maxShapeID(doc.root) + 1
	if nextShapeID < 2 {
		nextShapeID = 2
	}
	chartCount := len(sheetChartAnchors(rels, out))
	nextChart := 1
	nextRID := 1

	strict := doc.root.namespace() == nsSpreadsheetDrawingStrict
	relType := RelTypeChart
	if strict {
		relType = relTypeChartStrict
	}

	for _, cd := range charts {
		for {
			p := chartPartPath(nextChart)
			if _, exists := taken[strings.ToLower(p)]; !exists {
				break
			}
			nextChart++
		}
		partNum := nextChart
		cPath := chartPartPath(partNum)
		taken[strings.ToLower(cPath)] = struct{}{}
		nextChart++

		chartData := cd.XML
		if len(chartData) == 0 {
			body, err := renderChartXML(cd, partNum, date1904)
			if err != nil {
				return nil, fmt.Errorf("render chart %s: %w", cPath, err)
			}
			chartData = append([]byte(xmlHeader), body...)
		}
		out = append(out, OpaqueEntry{
			Path:        cPath,
			ContentType: contentTypeChart,
			Data:        chartData,
		})

		var rid string
		for {
			rid = fmt.Sprintf("rId%d", nextRID)
			nextRID++
			if _, exists := usedRIDs[rid]; !exists {
				break
			}
		}
		usedRIDs[rid] = struct{}{}

		target := relativePartTarget(dir, cPath)
		relNode := newRelationshipNode(relsDoc.root.prefix, rid, relType, target)
		relsDoc.root.append(relNode)
		relsDoc.root.childrenChanged()

		chartCount++
		anchorNode := newChartAnchorNode(doc.root, cd, nextShapeID, fmt.Sprintf("Chart %d", chartCount), rid, strict)
		nextShapeID++
		doc.root.append(anchorNode)
		doc.root.childrenChanged()
	}

	setEntryData(out, drawingPath, doc.bytes())
	if hasRels {
		setEntryData(out, relsPath, relsDoc.bytes())
	} else {
		out = append(out, OpaqueEntry{
			Path: relsPath,
			Data: relsDoc.bytes(),
		})
	}
	return out, nil
}

// firstSheetDrawing finds and parses the first drawing part referenced by
// rels in entries.
func firstSheetDrawing(rels []OpaqueRel, entries []OpaqueEntry) (drawingPath string, doc *xmlDoc, idx int, ok bool) {
	byPath := make(map[string]int, len(entries))
	for i := range entries {
		byPath[strings.ToLower(entries[i].Path)] = i
	}
	for _, rel := range rels {
		if rel.TargetMode == "External" || !strings.HasSuffix(rel.Type, "/drawing") {
			continue
		}
		p := resolvePartTarget("xl/worksheets", rel.Target)
		i, exists := byPath[strings.ToLower(p)]
		if !exists || len(entries[i].Data) == 0 {
			continue
		}
		d, err := parseXMLDoc(entries[i].Data)
		if err != nil || d.root == nil || d.root.local != "wsDr" {
			continue
		}
		return entries[i].Path, d, i, true
	}
	return "", nil, -1, false
}

func loadOrNewRelsDoc(entries []OpaqueEntry, relsPath string) (doc *xmlDoc, existed bool, err error) {
	for i := range entries {
		if strings.EqualFold(entries[i].Path, relsPath) && len(entries[i].Data) > 0 {
			d, err := parseXMLDoc(entries[i].Data)
			if err != nil {
				return nil, false, err
			}
			return d, true, nil
		}
	}
	empty := []byte(xmlHeader + `<Relationships xmlns="` + NSRelationships + `"></Relationships>`)
	d, err := parseXMLDoc(empty)
	if err != nil {
		return nil, false, err
	}
	return d, false, nil
}

func maxShapeID(root *xmlNode) int {
	best := 1
	var walk func(n *xmlNode)
	walk = func(n *xmlNode) {
		if n.kind == xmlElement && n.local == "cNvPr" {
			if v, ok := n.attr("id"); ok {
				if id, err := strconv.Atoi(v); err == nil && id > best {
					best = id
				}
			}
		}
		for _, c := range n.children {
			walk(c)
		}
	}
	walk(root)
	return best
}

func relativePartTarget(baseDir, targetPath string) string {
	baseParts := strings.Split(strings.Trim(path.Clean(baseDir), "/"), "/")
	targetParts := strings.Split(strings.Trim(path.Clean(targetPath), "/"), "/")
	common := 0
	for common < len(baseParts) && common < len(targetParts) && baseParts[common] == targetParts[common] {
		common++
	}
	var rel []string
	for i := common; i < len(baseParts); i++ {
		if baseParts[i] != "" && baseParts[i] != "." {
			rel = append(rel, "..")
		}
	}
	rel = append(rel, targetParts[common:]...)
	return strings.Join(rel, "/")
}

func newRelationshipNode(prefix, id, relType, target string) *xmlNode {
	var b xmlBuf
	b.empty("Relationship", "Id", id, "Type", relType, "Target", target)
	nodes, err := parseXMLFragment(b.buf.Bytes())
	if err != nil {
		panic(fmt.Sprintf("ooxml: relationship fragment: %v", err))
	}
	if prefix != "" {
		nodes[0].renamePrefixes([]string{""}, []string{prefix})
	}
	return nodes[0]
}

func newChartAnchorNode(root *xmlNode, cd ChartDef, shapeID int, name, rid string, strict bool) *xmlNode {
	mainNS, chartNS, relNS := NSDrawingMain, NSDrawingChart, NSOfficeDocument
	if strict {
		mainNS, chartNS, relNS = nsDrawingMainStrict, nsDrawingChartStrict, NSOfficeDocumentStrict
	}
	mainPrefix := "a"
	declareMain := false
	if p, ok := root.prefixFor(mainNS); ok && p != "" {
		mainPrefix = p
	} else {
		for i := 1; root.namespaceOf(mainPrefix) != ""; i++ {
			mainPrefix = "a" + strconv.Itoa(i)
		}
		declareMain = true
	}

	var b xmlBuf
	b.start("xdr:oneCellAnchor")
	b.start("xdr:from")
	b.text("xdr:col", strconv.Itoa(cd.Col))
	b.text("xdr:colOff", "0")
	b.text("xdr:row", strconv.Itoa(cd.Row))
	b.text("xdr:rowOff", "0")
	b.end()
	b.empty("xdr:ext", "cx", strconv.FormatInt(cd.Width, 10), "cy", strconv.FormatInt(cd.Height, 10))
	b.start("xdr:graphicFrame", "macro", "")
	b.start("xdr:nvGraphicFramePr")
	b.empty("xdr:cNvPr", "id", strconv.Itoa(shapeID), "name", name)
	b.empty("xdr:cNvGraphicFramePr")
	b.end()
	b.start("xdr:xfrm")
	b.empty("a:off", "x", "0", "y", "0")
	b.empty("a:ext", "cx", "0", "cy", "0")
	b.end()
	b.start("a:graphic")
	b.start("a:graphicData", "uri", chartNS)
	b.empty("c:chart", "xmlns:c", chartNS, "xmlns:r", relNS, "r:id", rid)
	b.end()
	b.end()
	b.end()
	b.empty("xdr:clientData")
	b.end()

	nodes, err := parseXMLFragment(b.buf.Bytes())
	if err != nil {
		panic(fmt.Sprintf("ooxml: chart anchor fragment: %v", err))
	}
	node := nodes[0]
	node.renamePrefixes([]string{"xdr", "a"}, []string{root.prefix, mainPrefix})
	if declareMain {
		node.attrs = append(node.attrs, xmlAttr{prefix: "xmlns", local: mainPrefix, value: mainNS})
		node.touch()
	}
	return node
}
