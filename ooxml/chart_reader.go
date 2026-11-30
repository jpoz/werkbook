package ooxml

import (
	"bytes"
	"encoding/xml"
	"path"
	"strconv"
	"strings"
)

// xmlNode is one element of a parsed XML part. The chart reader looks up
// elements by local name, so it does not depend on namespace prefixes.
type xmlNode struct {
	name     xml.Name
	attrs    []xml.Attr
	children []*xmlNode
	text     string
}

func parseXMLTree(data []byte) *xmlNode {
	dec := xml.NewDecoder(bytes.NewReader(data))
	var stack []*xmlNode
	var root *xmlNode
	for {
		tok, err := dec.Token()
		if err != nil {
			// At the end of a well-formed part the stack is empty.
			if len(stack) != 0 {
				return nil
			}
			return root
		}
		switch t := tok.(type) {
		case xml.StartElement:
			n := &xmlNode{name: t.Name, attrs: append([]xml.Attr(nil), t.Attr...)}
			if len(stack) > 0 {
				parent := stack[len(stack)-1]
				parent.children = append(parent.children, n)
			} else if root == nil {
				root = n
			}
			stack = append(stack, n)
		case xml.EndElement:
			if len(stack) > 0 {
				stack = stack[:len(stack)-1]
			}
		case xml.CharData:
			if len(stack) > 0 {
				stack[len(stack)-1].text += string(t)
			}
		}
	}
}

// child returns the first child with the local name, or nil. It is safe on
// a nil node, so lookups can be chained.
func (n *xmlNode) child(local string) *xmlNode {
	if n == nil {
		return nil
	}
	for _, c := range n.children {
		if c.name.Local == local {
			return c
		}
	}
	return nil
}

// path follows a chain of child lookups.
func (n *xmlNode) path(locals ...string) *xmlNode {
	for _, local := range locals {
		n = n.child(local)
	}
	return n
}

func (n *xmlNode) all(local string) []*xmlNode {
	if n == nil {
		return nil
	}
	var out []*xmlNode
	for _, c := range n.children {
		if c.name.Local == local {
			out = append(out, c)
		}
	}
	return out
}

// attr returns the value of the attribute with the local name; ok is false
// when the element does not have it.
func (n *xmlNode) attr(local string) (value string, ok bool) {
	if n == nil {
		return "", false
	}
	for _, a := range n.attrs {
		if a.Name.Local == local {
			return a.Value, true
		}
	}
	return "", false
}

// val returns the "val" attribute, the usual form of a chart setting.
func (n *xmlNode) val() string {
	v, _ := n.attr("val")
	return v
}

func (n *xmlNode) content() string {
	if n == nil {
		return ""
	}
	return n.text
}

func (n *xmlNode) int64Content() int64 {
	v, _ := strconv.ParseInt(strings.TrimSpace(n.content()), 10, 64)
	return v
}

// collectText appends the text of all descendants with the local name.
func (n *xmlNode) collectText(local string, b *strings.Builder) {
	if n == nil {
		return
	}
	for _, c := range n.children {
		if c.name.Local == local {
			b.WriteString(c.text)
			continue
		}
		c.collectText(local, b)
	}
}

// resolvePartTarget resolves a relationship target against the directory
// of the part that has the relationship.
func resolvePartTarget(baseDir, target string) string {
	if strings.HasPrefix(target, "/") {
		return strings.TrimPrefix(path.Clean(target), "/")
	}
	return strings.TrimPrefix(path.Clean("/"+baseDir+"/"+target), "/")
}

// ParseSheetCharts reads the charts of a sheet from the opaque parts of the
// workbook: the drawing part that the relationships of the sheet refer to,
// and the chart parts of that drawing. rels are the passthrough
// relationships of the sheet (SheetData.ExtraRels). The result is in the
// order of the anchors of the drawing.
//
// It is a read for display. It does not fail: a part that is missing or
// that it cannot read gives no chart, and settings that ChartDef does not
// model are ignored. The parts stay the source of what the writer writes.
func ParseSheetCharts(rels []OpaqueRel, entries []OpaqueEntry) []ChartDef {
	byPath := make(map[string][]byte, len(entries))
	for _, e := range entries {
		byPath[strings.ToLower(e.Path)] = e.Data
	}
	part := func(p string) []byte { return byPath[strings.ToLower(p)] }

	var out []ChartDef
	for _, rel := range rels {
		if rel.TargetMode == "External" || !strings.HasSuffix(rel.Type, "/drawing") {
			continue
		}
		// The writer puts each sheet part in xl/worksheets.
		drawingPath := resolvePartTarget("xl/worksheets", rel.Target)
		drawing := parseXMLTree(part(drawingPath))
		if drawing == nil {
			continue
		}
		dir, base := path.Split(drawingPath)
		chartTargets := make(map[string]string)
		if relsRoot := parseXMLTree(part(dir + "_rels/" + base + ".rels")); relsRoot != nil {
			for _, r := range relsRoot.all("Relationship") {
				id, _ := r.attr("Id")
				target, _ := r.attr("Target")
				if mode, _ := r.attr("TargetMode"); mode != "External" && id != "" {
					chartTargets[id] = resolvePartTarget(dir, target)
				}
			}
		}
		for _, anchor := range drawing.children {
			switch anchor.name.Local {
			case "oneCellAnchor", "twoCellAnchor", "absoluteAnchor":
			default:
				continue
			}
			ref := anchor.path("graphicFrame", "graphic", "graphicData", "chart")
			if ref == nil {
				continue
			}
			var rid string
			for _, a := range ref.attrs {
				if a.Name.Local == "id" && (a.Name.Space == NSOfficeDocument || a.Name.Space == NSOfficeDocumentStrict) {
					rid = a.Value
				}
			}
			chartSpace := parseXMLTree(part(chartTargets[rid]))
			if chartSpace == nil {
				continue
			}
			cd, ok := parseChartSpace(chartSpace)
			if !ok {
				continue
			}
			parseChartAnchor(anchor, &cd)
			out = append(out, cd)
		}
	}
	return out
}

func parseChartAnchor(anchor *xmlNode, cd *ChartDef) {
	cell := func(n *xmlNode) ChartAnchorCell {
		return ChartAnchorCell{
			Col:    int(n.child("col").int64Content()),
			Row:    int(n.child("row").int64Content()),
			ColOff: n.child("colOff").int64Content(),
			RowOff: n.child("rowOff").int64Content(),
		}
	}
	if from := anchor.child("from"); from != nil {
		c := cell(from)
		cd.Col, cd.Row, cd.ColOff, cd.RowOff = max(c.Col, 0), max(c.Row, 0), c.ColOff, c.RowOff
	} else if pos := anchor.child("pos"); pos != nil {
		// An absolute anchor: the distance from the corner of the sheet.
		x, _ := pos.attr("x")
		y, _ := pos.attr("y")
		cd.ColOff, _ = strconv.ParseInt(x, 10, 64)
		cd.RowOff, _ = strconv.ParseInt(y, 10, 64)
	}
	if to := anchor.child("to"); to != nil {
		c := cell(to)
		cd.To = &c
		return
	}
	if ext := anchor.child("ext"); ext != nil {
		cx, _ := ext.attr("cx")
		cy, _ := ext.attr("cy")
		cd.Width, _ = strconv.ParseInt(cx, 10, 64)
		cd.Height, _ = strconv.ParseInt(cy, 10, 64)
	}
}

// chartGroupType maps the element of a chart group (<c:barChart>, ...) to
// a chart kind.
func chartGroupType(group *xmlNode) string {
	switch group.name.Local {
	case "barChart", "bar3DChart":
		if group.child("barDir").val() == "bar" {
			return ChartTypeBar
		}
		return ChartTypeColumn
	case "lineChart", "line3DChart":
		return ChartTypeLine
	case "pieChart", "pie3DChart", "doughnutChart", "ofPieChart":
		return ChartTypePie
	case "scatterChart":
		return ChartTypeScatter
	default:
		name := strings.TrimSuffix(group.name.Local, "Chart")
		return strings.TrimSuffix(name, "3D")
	}
}

func parseChartSpace(chartSpace *xmlNode) (ChartDef, bool) {
	chart := chartSpace.child("chart")
	plotArea := chart.child("plotArea")
	if plotArea == nil {
		return ChartDef{}, false
	}
	var cd ChartDef
	for _, group := range plotArea.children {
		if !strings.HasSuffix(group.name.Local, "Chart") {
			continue
		}
		// A chart can have more than one group (a combination chart). The
		// kind of the first group is the kind of the chart; the series of
		// all groups are kept.
		if cd.Type == "" {
			cd.Type = chartGroupType(group)
		}
		for _, ser := range group.all("ser") {
			cd.Series = append(cd.Series, parseChartSeries(ser))
		}
	}
	if cd.Type == "" {
		return ChartDef{}, false
	}
	cd.Title = chartTitleText(chart.child("title"))

	for _, ax := range plotArea.children {
		title := chartTitleText(ax.child("title"))
		switch ax.name.Local {
		case "catAx", "dateAx":
			if cd.XAxisTitle == "" {
				cd.XAxisTitle = title
			}
		case "valAx":
			// The two axes of a scatter chart are value axes: the one at
			// the bottom or the top has the X values.
			pos := ax.child("axPos").val()
			if cd.Type == ChartTypeScatter && (pos == "b" || pos == "t") {
				if cd.XAxisTitle == "" {
					cd.XAxisTitle = title
				}
			} else if cd.YAxisTitle == "" {
				cd.YAxisTitle = title
			}
		}
	}

	if legend := chart.child("legend"); legend != nil {
		cd.LegendPos = "r"
		switch pos := legend.child("legendPos").val(); pos {
		case "l", "t", "b":
			cd.LegendPos = pos
		}
	}
	return cd, true
}

// chartTitleText returns the text of a <c:title>: rich text, or the cached
// text of a cell reference.
func chartTitleText(title *xmlNode) string {
	tx := title.child("tx")
	if tx == nil {
		return ""
	}
	if rich := tx.child("rich"); rich != nil {
		var lines []string
		for _, p := range rich.all("p") {
			var b strings.Builder
			p.collectText("t", &b)
			lines = append(lines, b.String())
		}
		return strings.TrimSpace(strings.Join(lines, "\n"))
	}
	return tx.path("strRef", "strCache", "pt", "v").content()
}

func parseChartSeries(ser *xmlNode) ChartSeriesDef {
	var sd ChartSeriesDef
	if tx := ser.child("tx"); tx != nil {
		if ref := tx.child("strRef"); ref != nil {
			sd.NameRef = ref.child("f").content()
			if v := ref.path("strCache", "pt", "v"); v != nil {
				text := v.text
				sd.NameCache = &text
			}
		} else {
			sd.Name = tx.child("v").content()
		}
	}
	cat := ser.child("cat")
	if cat == nil {
		cat = ser.child("xVal")
	}
	val := ser.child("val")
	if val == nil {
		val = ser.child("yVal")
	}
	sd.Categories = parseChartDataRef(cat)
	sd.Values = parseChartDataRef(val)
	return sd
}

// parseChartDataRef reads a series data source: a reference with a cache
// (numRef, strRef) or literal data (numLit, strLit). A multi-level
// reference gives the formula and no cache.
func parseChartDataRef(src *xmlNode) ChartDataRef {
	if src == nil {
		return ChartDataRef{}
	}
	for _, c := range src.children {
		switch c.name.Local {
		case "numRef":
			return ChartDataRef{Formula: c.child("f").content(), Cache: parseChartCache(c.child("numCache"), true)}
		case "strRef":
			return ChartDataRef{Formula: c.child("f").content(), Cache: parseChartCache(c.child("strCache"), false)}
		case "multiLvlStrRef":
			return ChartDataRef{Formula: c.child("f").content()}
		case "numLit":
			return ChartDataRef{Cache: parseChartCache(c, true)}
		case "strLit":
			return ChartDataRef{Cache: parseChartCache(c, false)}
		}
	}
	return ChartDataRef{}
}

func parseChartCache(cache *xmlNode, numeric bool) *ChartCache {
	if cache == nil {
		return nil
	}
	out := &ChartCache{Numeric: numeric, FormatCode: cache.child("formatCode").content()}
	for _, pt := range cache.all("pt") {
		idxText, _ := pt.attr("idx")
		idx, err := strconv.Atoi(idxText)
		if err != nil || idx < 0 {
			continue
		}
		out.Points = append(out.Points, ChartPoint{Index: idx, Value: pt.child("v").content()})
		out.Count = max(out.Count, idx+1)
	}
	if n, err := strconv.Atoi(cache.child("ptCount").val()); err == nil && n > out.Count {
		out.Count = n
	}
	return out
}
