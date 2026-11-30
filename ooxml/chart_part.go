package ooxml

import (
	"errors"
	"fmt"
	"strconv"
	"strings"
)

// Strict OOXML namespaces of chart parts.
const (
	nsDrawingMainStrict  = "http://purl.oclc.org/ooxml/drawingml/main"
	nsDrawingChartStrict = "http://purl.oclc.org/ooxml/drawingml/chart"
)

// ChartPart is one chart part (xl/charts/chartN.xml) as a tree that can
// change.
//
// The part is the full source of the chart: the settings that ChartDef
// models are read from it (Def), and a change is written into it (the Set
// functions). Content that the library does not model (colours, number
// formats, extensions) stays in the part as it is. A change replaces only
// the elements that it must; all other bytes of the part are the bytes of
// the source.
//
// A ChartPart is not safe for use from more than one goroutine.
type ChartPart struct {
	doc      *xmlDoc
	modified bool
	def      *ChartDef // the result of Def, until the next change
}

// ChartAxis selects an axis of a chart.
type ChartAxis int

const (
	// ChartAxisX is the category axis: the X value axis of a scatter
	// chart, and the vertical axis of a bar chart.
	ChartAxisX ChartAxis = iota
	// ChartAxisY is the value axis.
	ChartAxisY
)

// ErrNoChartAxis is returned by SetAxisTitle for a chart that does not have
// the axis (a pie chart, for example).
var ErrNoChartAxis = errors.New("chart has no such axis")

// ParseChartPart parses a chart part. It fails for a part that is not
// well-formed XML or that has no chart with a plot area and a chart group.
func ParseChartPart(data []byte) (*ChartPart, error) {
	doc, err := parseXMLDoc(data)
	if err != nil {
		return nil, fmt.Errorf("chart part: %w", err)
	}
	p := &ChartPart{doc: doc}
	if !doc.root.is("chartSpace") {
		return nil, fmt.Errorf("chart part: root element is <%s>, want chartSpace", doc.root.name())
	}
	if _, ok := parseChartSpace(doc.root); !ok {
		return nil, errors.New("chart part: no chart group in the plot area")
	}
	return p, nil
}

// NewChartPart makes a chart part from the settings of a ChartDef: one of
// the chart kinds of the ChartType constants, with the default look of the
// writer. The anchor fields of def are not used.
func NewChartPart(def ChartDef, date1904 bool) (*ChartPart, error) {
	body, err := renderChartXML(def, 1, date1904)
	if err != nil {
		return nil, err
	}
	data := make([]byte, 0, len(xmlHeader)+len(body))
	data = append(data, xmlHeader...)
	data = append(data, body...)
	p, err := ParseChartPart(data)
	if err != nil {
		return nil, err
	}
	return p, nil
}

// Bytes returns the part. For a part with no change, it is the source of
// the part, byte for byte.
func (p *ChartPart) Bytes() []byte {
	return p.doc.bytes()
}

// Modified reports whether a Set function changed the part.
func (p *ChartPart) Modified() bool {
	return p.modified
}

// Clone returns a copy of the part. A change to the copy does not change p.
func (p *ChartPart) Clone() *ChartPart {
	return &ChartPart{doc: p.doc.clone(), modified: p.modified, def: p.def}
}

// Def returns the settings of the chart that ChartDef models. The anchor
// fields and SheetIndex are not set: they are not in the chart part. The
// caller must not change the slices and the caches of the result.
func (p *ChartPart) Def() ChartDef {
	if p.def == nil {
		def, _ := parseChartSpace(p.doc.root)
		p.def = &def
	}
	return *p.def
}

func (p *ChartPart) changed() {
	p.modified = true
	p.def = nil
}

func (p *ChartPart) chart() *xmlNode {
	return p.doc.root.child("chart")
}

// Schema order of the child elements that the Set functions add.
var (
	chartSpaceOrder = []string{"date1904", "lang", "roundedCorners", "AlternateContent", "style", "clrMapOvr",
		"pivotSource", "protection", "chart", "spPr", "txPr", "externalData", "printSettings", "userShapes", "extLst"}
	chartOrder = []string{"title", "autoTitleDeleted", "pivotFmts", "view3D", "floor", "sideWall", "backWall",
		"plotArea", "legend", "plotVisOnly", "dispBlanksAs", "showDLblsOverMax", "extLst"}
	chartTitleOrder  = []string{"tx", "layout", "overlay", "spPr", "txPr", "extLst"}
	chartLegendOrder = []string{"legendPos", "legendEntry", "layout", "overlay", "spPr", "txPr", "extLst"}
	// The axis kinds have the same first elements.
	chartAxisOrder = []string{"axId", "scaling", "delete", "axPos", "majorGridlines", "minorGridlines", "title",
		"numFmt", "majorTickMark", "minorTickMark", "tickLblPos", "spPr", "txPr", "crossAx", "crosses", "crossesAt",
		"auto", "crossBetween", "lblAlgn", "lblOffset", "baseTimeUnit", "majorUnit", "majorTimeUnit", "minorUnit",
		"minorTimeUnit", "tickLblSkip", "tickMarkSkip", "noMultiLvlLbl", "dispUnits", "extLst"}
	// The series of all chart kinds, merged: each kind has a subset in
	// this order.
	chartSeriesOrder = []string{"idx", "order", "tx", "spPr", "invertIfNegative", "pictureOptions", "marker",
		"explosion", "dPt", "dLbls", "trendline", "errBars", "cat", "xVal", "val", "yVal", "smooth", "shape",
		"bubbleSize", "bubble3D", "extLst"}
	chartRefOrder = []string{"f", "numCache", "strCache", "multiLvlStrCache", "extLst"}
)

// fragment parses XML that an xmlBuf made with the prefixes "c" and "a",
// and gives its elements the prefixes that the part has at parent for the
// chart namespace and the DrawingML namespace. parent is an element of the
// chart namespace.
func (p *ChartPart) fragment(b *xmlBuf, parent *xmlNode) []*xmlNode {
	nodes, err := parseXMLFragment(b.buf.Bytes())
	if err != nil {
		// The input is the output of this package.
		panic(fmt.Sprintf("ooxml: chart fragment: %v", err))
	}
	usesMain := false
	var walk func(n *xmlNode)
	walk = func(n *xmlNode) {
		if n.kind == xmlElement && n.prefix == "a" {
			usesMain = true
		}
		for _, c := range n.children {
			walk(c)
		}
	}
	for _, n := range nodes {
		walk(n)
	}

	mainNS := NSDrawingMain
	if parent.namespace() == nsDrawingChartStrict {
		mainNS = nsDrawingMainStrict
	}
	mainPrefix := "a"
	declare := false
	if usesMain {
		if prefix, ok := parent.prefixFor(mainNS); ok && prefix != "" {
			mainPrefix = prefix
		} else {
			// The part has no prefix for DrawingML here: the fragment
			// declares one that is free.
			for i := 1; parent.namespaceOf(mainPrefix) != ""; i++ {
				mainPrefix = "a" + strconv.Itoa(i)
			}
			declare = true
		}
	}
	for _, n := range nodes {
		n.renamePrefixes([]string{"c", "a"}, []string{parent.prefix, mainPrefix})
		if declare && n.kind == xmlElement {
			n.attrs = append(n.attrs, xmlAttr{prefix: "xmlns", local: mainPrefix, value: mainNS})
			n.touch()
		}
	}
	return nodes
}

// element returns the one element of a fragment.
func (p *ChartPart) element(b *xmlBuf, parent *xmlNode) *xmlNode {
	return p.fragment(b, parent)[0]
}

// SetDate1904 sets the date system of the chart, which must be the date
// system of the workbook.
func (p *ChartPart) SetDate1904(v bool) {
	root := p.doc.root
	if n := root.child("date1904"); n != nil {
		// With no val attribute, the element means true.
		if cur, ok := n.attr("val"); (ok && isDate1904Value(cur) == v) || (!ok && v) {
			return
		}
		n.setAttr("val", boolVal(v))
		p.changed()
		return
	}
	if !v {
		return
	}
	var b xmlBuf
	b.val("c:date1904", "1")
	root.insertOrdered(p.element(&b, root), chartSpaceOrder)
	p.changed()
}

// SetTitle sets the title of the chart. "\n" is between the lines of a
// title. "" removes the title. A title that the part has keeps its format;
// a title that referred to a cell becomes literal text.
func (p *ChartPart) SetTitle(title string) {
	chart := p.chart()
	if p.Def().Title == strings.TrimSpace(title) && (title != "" || chart.child("title") == nil) {
		return
	}
	p.setTitle(chart, chartOrder, title)
	// With no title of its own, a chart with one series would show the
	// series name as its title.
	deleted := boolVal(title == "")
	if n := chart.child("autoTitleDeleted"); n != nil {
		n.setAttr("val", deleted)
	} else {
		var b xmlBuf
		b.val("c:autoTitleDeleted", deleted)
		chart.insertOrdered(p.element(&b, chart), chartOrder)
	}
	p.changed()
}

// SetAxisTitle sets the title of an axis. "" removes the title. It returns
// ErrNoChartAxis for a chart that does not have the axis.
func (p *ChartPart) SetAxisTitle(axis ChartAxis, title string) error {
	def := p.Def()
	xAxes, yAxes := chartAxes(p.chart().child("plotArea"), def.Type)
	axes, cur := xAxes, def.XAxisTitle
	if axis == ChartAxisY {
		axes, cur = yAxes, def.YAxisTitle
	}
	if len(axes) == 0 {
		return ErrNoChartAxis
	}
	if cur == strings.TrimSpace(title) {
		return nil
	}
	// The title that Def reads is the first title of these axes.
	target := axes[0]
	for _, ax := range axes {
		if chartTitleText(ax.child("title")) != "" {
			target = ax
			break
		}
	}
	p.setTitle(target, chartAxisOrder, title)
	p.changed()
	return nil
}

// setTitle sets, adds or removes the <title> child of parent (the chart or
// an axis).
func (p *ChartPart) setTitle(parent *xmlNode, order []string, title string) {
	node := parent.child("title")
	if title == "" {
		if node != nil {
			parent.remove(node)
		}
		return
	}
	if node == nil {
		var b xmlBuf
		writeChartTitle(&b, title)
		parent.insertOrdered(p.element(&b, parent), order)
		return
	}
	if rich := node.path("tx", "rich"); rich != nil && p.setRichText(rich, title) {
		return
	}
	// A title with a cell reference, or with no text of its own: new
	// literal text. The other settings of the title stay.
	var b xmlBuf
	writeChartTitle(&b, title)
	tx := p.element(&b, parent).child("tx")
	if old := node.child("tx"); old != nil {
		node.replace(old, tx)
		return
	}
	node.insertOrdered(tx, chartTitleOrder)
}

// setRichText puts text in a <c:rich> body, one paragraph for each line.
// The paragraphs have the paragraph properties of the first paragraph and
// the run properties of its first run. It reports false for a body that has
// no paragraph to use as the pattern.
func (p *ChartPart) setRichText(rich *xmlNode, text string) bool {
	paragraphs := rich.all("p")
	if len(paragraphs) == 0 {
		return false
	}
	first := paragraphs[0]
	pattern := &xmlNode{kind: xmlElement, prefix: first.prefix, local: "p"}
	if pPr := first.child("pPr"); pPr != nil {
		pattern.append(pPr.clone())
	}
	run := &xmlNode{kind: xmlElement, prefix: first.prefix, local: "r"}
	if rPr := first.path("r", "rPr"); rPr != nil {
		run.append(rPr.clone())
	}
	run.append(&xmlNode{kind: xmlElement, prefix: first.prefix, local: "t"})
	pattern.append(run)
	if end := first.child("endParaRPr"); end != nil {
		pattern.append(end.clone())
	}

	at := rich.index(first)
	for _, old := range paragraphs {
		rich.remove(old)
	}
	for i, line := range strings.Split(text, "\n") {
		para := pattern.clone()
		para.path("r", "t").setText(line)
		rich.insert(at+i, para)
	}
	return true
}

// SetLegendPos sets the position of the legend: "r", "l", "t" or "b". ""
// removes the legend. A legend that the part has keeps its other settings.
func (p *ChartPart) SetLegendPos(pos string) error {
	switch pos {
	case "", "r", "l", "t", "b":
	default:
		return fmt.Errorf("unknown chart legend position %q", pos)
	}
	chart := p.chart()
	legend := chart.child("legend")
	switch {
	case pos == "":
		if legend == nil {
			return nil
		}
		chart.remove(legend)
	case legend == nil:
		var b xmlBuf
		b.start("c:legend")
		b.val("c:legendPos", pos)
		b.val("c:overlay", "0")
		b.end()
		chart.insertOrdered(p.element(&b, chart), chartOrder)
	default:
		node := legend.child("legendPos")
		if node == nil {
			// With no position, a legend is at the right.
			if pos == "r" {
				return nil
			}
			var b xmlBuf
			b.val("c:legendPos", pos)
			legend.insertOrdered(p.element(&b, legend), chartLegendOrder)
		} else {
			if node.val() == pos {
				return nil
			}
			node.setAttr("val", pos)
		}
	}
	p.changed()
	return nil
}

// seriesNodes returns the <ser> elements of the chart, in the order of the
// series of Def.
func (p *ChartPart) seriesNodes() []*xmlNode {
	var out []*xmlNode
	for _, group := range chartGroups(p.chart().child("plotArea")) {
		out = append(out, group.all("ser")...)
	}
	return out
}

func (p *ChartPart) series(i int) (*xmlNode, error) {
	nodes := p.seriesNodes()
	if i < 0 || i >= len(nodes) {
		return nil, fmt.Errorf("chart series index %d out of range [0, %d)", i, len(nodes))
	}
	return nodes[i], nil
}

// SetSeriesName sets the name of series i: literal text (name), or a
// reference to the cell that has the name (nameRef). With the two empty,
// the series has no name. It does not change the cache of a reference; see
// SetSeriesCache.
func (p *ChartPart) SetSeriesName(i int, name, nameRef string) error {
	if name != "" && nameRef != "" {
		return errors.New("set name or nameRef, not both")
	}
	ser, err := p.series(i)
	if err != nil {
		return err
	}
	tx := ser.child("tx")
	switch {
	case name == "" && nameRef == "":
		if tx == nil {
			return nil
		}
		ser.remove(tx)
	case nameRef != "":
		if f := tx.path("strRef", "f"); f != nil {
			if f.text() == nameRef {
				return nil
			}
			f.setText(nameRef)
			break
		}
		p.replaceSeriesName(ser, tx, "", nameRef)
	default:
		if v := tx.child("v"); v != nil && tx.child("strRef") == nil {
			if v.text() == name {
				return nil
			}
			v.setText(name)
			break
		}
		p.replaceSeriesName(ser, tx, name, "")
	}
	p.changed()
	return nil
}

func (p *ChartPart) replaceSeriesName(ser, tx *xmlNode, name, nameRef string) {
	var b xmlBuf
	writeSeriesName(&b, name, nameRef, nil)
	node := p.element(&b, ser)
	if tx != nil {
		ser.replace(tx, node)
		return
	}
	ser.insertOrdered(node, chartSeriesOrder)
}

// seriesData returns the data source element of a series: <cat> or <xVal>
// for the categories, <val> or <yVal> for the values. name is the name that
// the element has, or must have, in the chart group of the series.
func seriesData(ser *xmlNode, values bool) (node *xmlNode, name string) {
	xy := ser.parent.is("scatterChart") || ser.parent.is("bubbleChart")
	switch {
	case values && xy:
		name = "yVal"
	case values:
		name = "val"
	case xy:
		name = "xVal"
	default:
		name = "cat"
	}
	return ser.child(name), name
}

// seriesRef returns the reference element of a data source: <numRef>,
// <strRef> or <multiLvlStrRef>.
func seriesRef(data *xmlNode) *xmlNode {
	for _, c := range data.elements() {
		switch c.local {
		case "numRef", "strRef", "multiLvlStrRef":
			return c
		}
	}
	return nil
}

// SetSeriesCategories sets the reference to the cells of the categories of
// series i (the X values of a scatter chart), for example
// "Sheet1!$A$2:$A$10". "" removes the categories. It does not change the
// cache of the reference; see SetSeriesCache.
func (p *ChartPart) SetSeriesCategories(i int, formula string) error {
	return p.setSeriesFormula(i, false, formula)
}

// SetSeriesValues sets the reference to the cells of the values of series
// i. It does not change the cache of the reference; see SetSeriesCache.
func (p *ChartPart) SetSeriesValues(i int, formula string) error {
	if formula == "" {
		return errors.New("chart series values: no reference")
	}
	return p.setSeriesFormula(i, true, formula)
}

func (p *ChartPart) setSeriesFormula(i int, values bool, formula string) error {
	ser, err := p.series(i)
	if err != nil {
		return err
	}
	data, name := seriesData(ser, values)
	if formula == "" {
		if data == nil {
			return nil
		}
		ser.remove(data)
		p.changed()
		return nil
	}
	if ref := seriesRef(data); ref != nil {
		f := ref.child("f")
		if f != nil && f.text() == formula {
			return nil
		}
		if f == nil {
			var b xmlBuf
			b.text("c:f", formula)
			ref.insertOrdered(p.element(&b, ref), chartRefOrder)
		} else {
			f.setText(formula)
		}
		p.changed()
		return nil
	}
	// No data source, or literal data: a new reference. Values and the X
	// values of a scatter chart are numbers.
	var b xmlBuf
	writeDataRef(&b, "c:"+name, ChartDataRef{Formula: formula}, values || name == "xVal")
	node := p.element(&b, ser)
	if data != nil {
		ser.replace(data, node)
	} else {
		ser.insertOrdered(node, chartSeriesOrder)
	}
	p.changed()
	return nil
}

// ChartSeriesCache is the cached data of the references of one series: the
// values of the cells at write time. nil removes a cache.
type ChartSeriesCache struct {
	// Name is the text of the cell of the series name. It is used only
	// for a series whose name is a reference.
	Name *string
	// Categories is a number cache or a text cache (ChartCache.Numeric).
	Categories *ChartCache
	// Values is a number cache.
	Values *ChartCache
}

// SetSeriesCache replaces the cached data of the references of series i.
// Applications that do not calculate (file previews, for example) show the
// cached data.
//
// The number format code of a number cache that the part has is kept. The
// reference of the categories becomes a number reference or a text
// reference, as the cache is. A data source that is not one reference
// (literal data, a multi-level reference) does not change.
func (p *ChartPart) SetSeriesCache(i int, cache ChartSeriesCache) error {
	ser, err := p.series(i)
	if err != nil {
		return err
	}
	if ref := ser.path("tx", "strRef"); ref != nil {
		p.removeCaches(ref)
		if cache.Name != nil {
			var b xmlBuf
			writeNameCache(&b, *cache.Name)
			ref.insertOrdered(p.element(&b, ref), chartRefOrder)
		}
	}
	if data, _ := seriesData(ser, false); data != nil {
		p.setDataCache(data, cache.Categories, false)
	}
	if data, _ := seriesData(ser, true); data != nil {
		p.setDataCache(data, cache.Values, true)
	}
	p.changed()
	return nil
}

// removeCaches removes the cache of a reference element and returns the
// number format code of a number cache.
func (p *ChartPart) removeCaches(ref *xmlNode) (formatCode string) {
	for _, c := range ref.elements() {
		switch c.local {
		case "numCache":
			if code := c.child("formatCode"); code != nil {
				formatCode = code.text()
			}
			ref.remove(c)
		case "strCache":
			ref.remove(c)
		}
	}
	return formatCode
}

func (p *ChartPart) setDataCache(data *xmlNode, cache *ChartCache, values bool) {
	ref := seriesRef(data)
	if ref == nil || ref.local == "multiLvlStrRef" {
		return
	}
	formatCode := p.removeCaches(ref)
	if cache == nil {
		return
	}
	numeric := values || cache.Numeric
	if kind := map[bool]string{true: "numRef", false: "strRef"}[numeric]; ref.local != kind {
		ref.local = kind
		ref.touch()
	}
	if formatCode == "" {
		formatCode = "General"
	}
	var b xmlBuf
	writeDataCache(&b, cache, numeric, formatCode)
	ref.insertOrdered(p.element(&b, ref), chartRefOrder)
}

// FillPieSliceColors gives each slice of the pie series of the chart a
// colour of the palette of the writer, for the slices that have no data
// point settings. The number of slices of a series is the number of points
// of the cache of its values, so SetSeriesCache comes first.
//
// It is for a chart that NewChartPart made: a workbook from this writer has
// no theme part, and applications other than Excel then draw a slice with
// an automatic colour with no fill.
func (p *ChartPart) FillPieSliceColors() {
	for _, group := range chartGroups(p.chart().child("plotArea")) {
		if !group.is("pieChart") {
			continue
		}
		for _, ser := range group.all("ser") {
			data, _ := seriesData(ser, true)
			count := parseChartDataRef(data).Cache
			if count == nil {
				continue
			}
			have := make(map[string]bool)
			for _, pt := range ser.all("dPt") {
				have[pt.child("idx").val()] = true
			}
			for pt := 0; pt < min(count.Count, maxPieSliceColors); pt++ {
				if have[strconv.Itoa(pt)] {
					continue
				}
				var b xmlBuf
				writePieSlice(&b, pt)
				ser.insertOrdered(p.element(&b, ser), chartSeriesOrder)
				p.changed()
			}
		}
	}
}
