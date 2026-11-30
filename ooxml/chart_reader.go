package ooxml

import (
	"path"
	"strconv"
	"strings"
)

// parseXMLTree returns the root element of an XML part, or nil for a part
// that the reader cannot parse.
func parseXMLTree(data []byte) *xmlNode {
	if len(data) == 0 {
		return nil
	}
	doc, err := parseXMLDoc(data)
	if err != nil {
		return nil
	}
	return doc.root
}

// resolvePartTarget resolves a relationship target against the directory
// of the part that has the relationship.
func resolvePartTarget(baseDir, target string) string {
	if strings.HasPrefix(target, "/") {
		return strings.TrimPrefix(path.Clean(target), "/")
	}
	return strings.TrimPrefix(path.Clean("/"+baseDir+"/"+target), "/")
}

// SheetChartRef is one chart of the drawing part of a sheet: the path of its
// chart part and its anchor. Only the anchor fields of Anchor are set.
type SheetChartRef struct {
	// Path is the path of the chart part, as the OpaqueEntry has it.
	Path   string
	Anchor ChartDef
}

// SheetChartRefs lists the charts of a sheet from the opaque parts of the
// workbook: the anchors of the drawing part that the relationships of the
// sheet refer to, with the chart part of each. rels are the passthrough
// relationships of the sheet (SheetData.ExtraRels). The result is in the
// order of the anchors of the drawing.
//
// It does not fail: a drawing part that is missing or that it cannot read
// gives no chart. An anchor whose chart part is not in entries is not in
// the result.
func SheetChartRefs(rels []OpaqueRel, entries []OpaqueEntry) []SheetChartRef {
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

	var out []SheetChartRef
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
		for _, anchor := range drawing.elements() {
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
			entry := byPath[strings.ToLower(chartTargets[rid])]
			if entry == nil {
				continue
			}
			cr := SheetChartRef{Path: entry.Path}
			parseChartAnchor(anchor, &cr.Anchor)
			out = append(out, cr)
		}
	}
	return out
}

// ParseSheetCharts reads the charts of a sheet from the opaque parts of the
// workbook: SheetChartRefs, with the settings of each chart part that
// ChartDef models.
//
// It is a read for display. It does not fail: a part that is missing or
// that it cannot read gives no chart, and settings that ChartDef does not
// model are ignored.
func ParseSheetCharts(rels []OpaqueRel, entries []OpaqueEntry) []ChartDef {
	byPath := make(map[string][]byte, len(entries))
	for _, e := range entries {
		byPath[e.Path] = e.Data
	}
	var out []ChartDef
	for _, ref := range SheetChartRefs(rels, entries) {
		part, err := ParseChartPart(byPath[ref.Path])
		if err != nil {
			continue
		}
		cd := part.Def()
		cd.Col, cd.Row, cd.ColOff, cd.RowOff = ref.Anchor.Col, ref.Anchor.Row, ref.Anchor.ColOff, ref.Anchor.RowOff
		cd.To, cd.Width, cd.Height = ref.Anchor.To, ref.Anchor.Width, ref.Anchor.Height
		out = append(out, cd)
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
	switch group.local {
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
		name := strings.TrimSuffix(group.local, "Chart")
		return strings.TrimSuffix(name, "3D")
	}
}

// chartGroups returns the chart groups of a plot area (<c:barChart>, ...).
// A chart can have more than one (a combination chart).
func chartGroups(plotArea *xmlNode) []*xmlNode {
	var out []*xmlNode
	for _, group := range plotArea.elements() {
		if strings.HasSuffix(group.local, "Chart") {
			out = append(out, group)
		}
	}
	return out
}

// chartAxes returns the axes of a plot area that can have the title of the
// category axis (x) and of the value axis (y), in the order of the part.
func chartAxes(plotArea *xmlNode, chartType string) (x, y []*xmlNode) {
	for _, ax := range plotArea.elements() {
		switch ax.local {
		case "catAx", "dateAx":
			x = append(x, ax)
		case "valAx":
			// The two axes of a scatter chart are value axes: the one at
			// the bottom or the top has the X values.
			pos := ax.child("axPos").val()
			if chartType == ChartTypeScatter && (pos == "b" || pos == "t") {
				x = append(x, ax)
			} else {
				y = append(y, ax)
			}
		}
	}
	return x, y
}

func parseChartSpace(chartSpace *xmlNode) (ChartDef, bool) {
	chart := chartSpace.child("chart")
	plotArea := chart.child("plotArea")
	if plotArea == nil {
		return ChartDef{}, false
	}
	var cd ChartDef
	for _, group := range chartGroups(plotArea) {
		// The kind of the first group is the kind of the chart; the series
		// of all groups are kept.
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

	firstTitle := func(axes []*xmlNode) string {
		for _, ax := range axes {
			if title := chartTitleText(ax.child("title")); title != "" {
				return title
			}
		}
		return ""
	}
	xAxes, yAxes := chartAxes(plotArea, cd.Type)
	cd.XAxisTitle, cd.YAxisTitle = firstTitle(xAxes), firstTitle(yAxes)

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
				text := v.text()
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
	for _, c := range src.elements() {
		switch c.local {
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
