package ooxml

import (
	"archive/zip"
	"bytes"
	"encoding/xml"
	"fmt"
	"io"
	"strconv"
	"strings"
)

const (
	NSDrawingMain        = "http://schemas.openxmlformats.org/drawingml/2006/main"
	NSDrawingChart       = "http://schemas.openxmlformats.org/drawingml/2006/chart"
	NSSpreadsheetDrawing = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"

	RelTypeDrawing       = NSOfficeDocument + "/drawing"
	RelTypeDrawingStrict = NSOfficeDocumentStrict + "/drawing"
	RelTypeChart         = NSOfficeDocument + "/chart"

	contentTypeDrawing = "application/vnd.openxmlformats-officedocument.drawing+xml"
	contentTypeChart   = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"
)

// Chart kinds of ChartDef.Type.
const (
	ChartTypeColumn  = "column"
	ChartTypeBar     = "bar"
	ChartTypeLine    = "line"
	ChartTypePie     = "pie"
	ChartTypeScatter = "scatter"
)

// ChartDef holds the definition of one chart that the writer makes as a
// chart part, with an anchor in the drawing part of its sheet.
//
// ReadWorkbook does not fill it: the charts of a file are kept as opaque
// parts (see OpaqueEntry). SheetChartRefs finds them, and ParseChartPart
// reads one of them.
type ChartDef struct {
	SheetIndex int // 0-based index into WorkbookData.Sheets
	// XML is the full chart part (ChartPart.Bytes). When it is set, the
	// writer writes it as it is and uses only SheetIndex and the anchor
	// fields (Col, Row, Width, Height) of the ChartDef.
	XML []byte
	// Type is one of the ChartType* constants. ParseSheetCharts can also
	// give the name of a chart kind that the writer does not make, for
	// example "area" or "radar".
	Type  string
	Title string // "" = no title

	// XAxisTitle is the title of the category axis (the X value axis of a
	// scatter chart). YAxisTitle is the title of the value axis. A pie chart
	// has no axes.
	XAxisTitle string
	YAxisTitle string

	// LegendPos is the OOXML legend position: "r", "l", "t" or "b". "" = no
	// legend.
	LegendPos string

	// Col and Row are the 0-based cell of the top left corner. Width and
	// Height are the size in EMU.
	Col, Row      int
	Width, Height int64

	// The fields below are set only by ParseSheetCharts. ColOff and RowOff
	// are the distance in EMU from the corner of the cell. To is the cell of
	// the bottom right corner of a chart with a two-cell anchor; such a
	// chart has no Width and Height.
	ColOff, RowOff int64
	To             *ChartAnchorCell

	Series []ChartSeriesDef
}

// ChartAnchorCell is a corner of a chart: a 0-based cell and the distance in
// EMU from the top left corner of the cell.
type ChartAnchorCell struct {
	Col, Row       int
	ColOff, RowOff int64
}

// ChartSeriesDef holds one data series of a chart.
type ChartSeriesDef struct {
	// Name is literal series text. NameRef is a reference to the cell that
	// has the text, with NameCache as its cached text. At most one of Name
	// and NameRef is set.
	Name      string
	NameRef   string
	NameCache *string

	Categories ChartDataRef // optional: Formula "" = no categories
	Values     ChartDataRef
}

// ChartDataRef is a reference from a series to worksheet cells, with the
// values of the cells at write time. Applications that do not calculate
// (file previews, for example) show the cached values.
type ChartDataRef struct {
	Formula string      // for example Sheet1!$B$2:$B$10, without '='
	Cache   *ChartCache // nil = no cache (the reference has no cells)
}

// ChartCache holds the cached points of a ChartDataRef.
type ChartCache struct {
	Numeric bool // true: number cache, false: text cache
	// FormatCode is the number format of a number cache that the reader
	// found. The writer does not use it: ChartPart.SetSeriesCache keeps
	// the format code that the part has.
	FormatCode string
	Count      int          // number of cells in the reference
	Points     []ChartPoint // the cells that have a value, by ascending Index
}

// ChartPoint is one cached value. Index is the 0-based position of the cell
// in the reference.
type ChartPoint struct {
	Index int
	Value string
}

type chartWriteInfo struct {
	PartNum int
	Def     ChartDef
}

// drawingWriteInfo is the drawing part that the writer makes for one sheet.
type drawingWriteInfo struct {
	PartNum int
	Charts  []chartWriteInfo
}

func drawingPartPath(n int) string { return fmt.Sprintf("xl/drawings/drawing%d.xml", n) }

func drawingRelsPath(n int) string {
	return fmt.Sprintf("xl/drawings/_rels/drawing%d.xml.rels", n)
}

func chartPartPath(n int) string { return fmt.Sprintf("xl/charts/chart%d.xml", n) }

// buildDrawingWritePlan gives each sheet that has charts one drawing part
// and gives each chart one chart part. Part numbers skip the paths of the
// opaque parts, so that the charts and drawings of other sheets that the
// file had stay as they are.
func buildDrawingWritePlan(data *WorkbookData) (map[int]drawingWriteInfo, error) {
	if len(data.Charts) == 0 {
		return nil, nil
	}
	taken := make(map[string]struct{}, len(data.OpaqueEntries))
	for _, e := range data.OpaqueEntries {
		taken[strings.ToLower(e.Path)] = struct{}{}
	}
	free := func(paths ...string) bool {
		for _, p := range paths {
			if _, ok := taken[strings.ToLower(p)]; ok {
				return false
			}
		}
		return true
	}

	bySheet := make(map[int][]ChartDef)
	for _, cd := range data.Charts {
		if cd.SheetIndex < 0 || cd.SheetIndex >= len(data.Sheets) {
			return nil, fmt.Errorf("chart %q: sheet index %d out of range", cd.Title, cd.SheetIndex)
		}
		if len(cd.XML) == 0 && !validChartType(cd.Type) {
			return nil, fmt.Errorf("chart %q: unknown chart type %q", cd.Title, cd.Type)
		}
		bySheet[cd.SheetIndex] = append(bySheet[cd.SheetIndex], cd)
	}

	plan := make(map[int]drawingWriteInfo, len(bySheet))
	nextDrawing, nextChart := 1, 1
	for i := range data.Sheets {
		defs := bySheet[i]
		if len(defs) == 0 {
			continue
		}
		// One sheet has one <drawing> element. The anchors of a drawing
		// part that the file had are not parsed, so a new chart cannot be
		// put in it.
		if hasExtraElementName(data.Sheets[i].ExtraElements, "drawing") {
			return nil, fmt.Errorf("sheet %q: cannot add charts to a sheet that already has a drawing part", data.Sheets[i].Name)
		}
		for !free(drawingPartPath(nextDrawing), drawingRelsPath(nextDrawing)) {
			nextDrawing++
		}
		dw := drawingWriteInfo{PartNum: nextDrawing}
		nextDrawing++
		for _, cd := range defs {
			for !free(chartPartPath(nextChart)) {
				nextChart++
			}
			dw.Charts = append(dw.Charts, chartWriteInfo{PartNum: nextChart, Def: cd})
			nextChart++
		}
		plan[i] = dw
	}
	return plan, nil
}

func validChartType(t string) bool {
	switch t {
	case ChartTypeColumn, ChartTypeBar, ChartTypeLine, ChartTypePie, ChartTypeScatter:
		return true
	}
	return false
}

func writeDrawings(zw *zip.Writer, plan map[int]drawingWriteInfo, sheetCount int, date1904 bool) error {
	for i := 0; i < sheetCount; i++ {
		dw, ok := plan[i]
		if !ok {
			continue
		}
		if err := writeDrawingXML(zw, dw); err != nil {
			return err
		}
		rels := xlsxRelationships{Xmlns: NSRelationships}
		for j, cw := range dw.Charts {
			rels.Relationships = append(rels.Relationships, xlsxRelationship{
				ID:     fmt.Sprintf("rId%d", j+1),
				Type:   RelTypeChart,
				Target: fmt.Sprintf("../charts/chart%d.xml", cw.PartNum),
			})
			if err := writeChartXML(zw, cw, date1904); err != nil {
				return err
			}
		}
		if err := writeXML(zw, drawingRelsPath(dw.PartNum), rels); err != nil {
			return err
		}
	}
	return nil
}

// xmlBuf writes prefixed XML elements. encoding/xml cannot keep a chosen
// namespace prefix, and chart parts use three (c, a, r).
type xmlBuf struct {
	buf   bytes.Buffer
	stack []string
}

// start writes <name k="v" ...>; attrs are key, value pairs.
func (b *xmlBuf) start(name string, attrs ...string) {
	b.tag(name, attrs, false)
	b.stack = append(b.stack, name)
}

func (b *xmlBuf) end() {
	name := b.stack[len(b.stack)-1]
	b.stack = b.stack[:len(b.stack)-1]
	b.buf.WriteString("</" + name + ">")
}

// empty writes <name k="v" .../>.
func (b *xmlBuf) empty(name string, attrs ...string) {
	b.tag(name, attrs, true)
}

// val writes <name val="v"/>, the usual form of a chart setting.
func (b *xmlBuf) val(name, v string) {
	b.tag(name, []string{"val", v}, true)
}

// text writes <name>text</name>.
func (b *xmlBuf) text(name, text string) {
	b.buf.WriteString("<" + name + ">")
	_ = xml.EscapeText(&b.buf, []byte(text))
	b.buf.WriteString("</" + name + ">")
}

func (b *xmlBuf) tag(name string, attrs []string, selfClose bool) {
	b.buf.WriteString("<" + name)
	for i := 0; i+1 < len(attrs); i += 2 {
		b.buf.WriteString(" " + attrs[i] + `="`)
		_ = xml.EscapeText(&b.buf, []byte(attrs[i+1]))
		b.buf.WriteString(`"`)
	}
	if selfClose {
		b.buf.WriteString("/>")
		return
	}
	b.buf.WriteString(">")
}

func (b *xmlBuf) writeTo(zw *zip.Writer, path string) error {
	return writeXMLPart(zw, path, b.buf.Bytes())
}

// writeXMLPart writes a part that has no XML declaration, with the
// declaration of the writer.
func writeXMLPart(zw *zip.Writer, path string, body []byte) error {
	w, err := zw.Create(path)
	if err != nil {
		return fmt.Errorf("create %s: %w", path, err)
	}
	if _, err := io.WriteString(w, xmlHeader); err != nil {
		return err
	}
	_, err = w.Write(body)
	return err
}

// writeRawPart writes a part as it is.
func writeRawPart(zw *zip.Writer, path string, data []byte) error {
	w, err := zw.Create(path)
	if err != nil {
		return fmt.Errorf("create %s: %w", path, err)
	}
	_, err = w.Write(data)
	return err
}

func writeDrawingXML(zw *zip.Writer, dw drawingWriteInfo) error {
	var b xmlBuf
	b.start("xdr:wsDr", "xmlns:xdr", NSSpreadsheetDrawing, "xmlns:a", NSDrawingMain)
	for i, cw := range dw.Charts {
		// A one-cell anchor has the top left cell and a fixed size, so the
		// writer does not need the column widths and row heights.
		b.start("xdr:oneCellAnchor")
		b.start("xdr:from")
		b.text("xdr:col", strconv.Itoa(cw.Def.Col))
		b.text("xdr:colOff", "0")
		b.text("xdr:row", strconv.Itoa(cw.Def.Row))
		b.text("xdr:rowOff", "0")
		b.end()
		b.empty("xdr:ext", "cx", strconv.FormatInt(cw.Def.Width, 10), "cy", strconv.FormatInt(cw.Def.Height, 10))
		b.start("xdr:graphicFrame", "macro", "")
		b.start("xdr:nvGraphicFramePr")
		// Shape id 1 is the drawing itself.
		b.empty("xdr:cNvPr", "id", strconv.Itoa(i+2), "name", fmt.Sprintf("Chart %d", i+1))
		b.empty("xdr:cNvGraphicFramePr")
		b.end()
		b.start("xdr:xfrm")
		b.empty("a:off", "x", "0", "y", "0")
		b.empty("a:ext", "cx", "0", "cy", "0")
		b.end()
		b.start("a:graphic")
		b.start("a:graphicData", "uri", NSDrawingChart)
		b.empty("c:chart", "xmlns:c", NSDrawingChart, "xmlns:r", NSOfficeDocument, "r:id", fmt.Sprintf("rId%d", i+1))
		b.end()
		b.end()
		b.end()
		b.empty("xdr:clientData")
		b.end()
	}
	b.end()
	return b.writeTo(zw, drawingPartPath(dw.PartNum))
}

// writeChartXML writes one chart part: the part that the ChartDef has, or
// the part that renderChartXML makes from its settings.
func writeChartXML(zw *zip.Writer, cw chartWriteInfo, date1904 bool) error {
	if len(cw.Def.XML) > 0 {
		return writeRawPart(zw, chartPartPath(cw.PartNum), cw.Def.XML)
	}
	body, err := renderChartXML(cw.Def, cw.PartNum, date1904)
	if err != nil {
		return err
	}
	return writeXMLPart(zw, chartPartPath(cw.PartNum), body)
}

// renderChartXML makes the root element of a chart part from the settings
// of a ChartDef. The order of the elements is the order of the chart schema
// (CT_ChartSpace, CT_Chart, CT_BarChart, ...); Excel offers to repair a file
// that has them in a different order. axisSeed makes the axis ids; they only
// have to be unique in the chart part.
func renderChartXML(cd ChartDef, axisSeed int, date1904 bool) ([]byte, error) {
	var b xmlBuf
	b.start("c:chartSpace", "xmlns:c", NSDrawingChart, "xmlns:a", NSDrawingMain, "xmlns:r", NSOfficeDocument)
	b.val("c:date1904", boolVal(date1904))
	// The schema default is rounded corners; Excel makes charts without.
	b.val("c:roundedCorners", "0")
	b.start("c:chart")
	if cd.Title != "" {
		writeChartTitle(&b, cd.Title)
	}
	// With no title of its own, a chart with one series would show the
	// series name as its title.
	b.val("c:autoTitleDeleted", boolVal(cd.Title == ""))

	b.start("c:plotArea")
	b.empty("c:layout")
	catAxID := strconv.Itoa(500000000 + axisSeed*2)
	valAxID := strconv.Itoa(500000001 + axisSeed*2)
	switch cd.Type {
	case ChartTypeColumn, ChartTypeBar:
		b.start("c:barChart")
		if cd.Type == ChartTypeBar {
			b.val("c:barDir", "bar")
		} else {
			b.val("c:barDir", "col")
		}
		b.val("c:grouping", "clustered")
		b.val("c:varyColors", "0")
		for i, s := range cd.Series {
			writeSeriesStart(&b, i, s)
			b.start("c:spPr")
			writeSolidFill(&b, chartColor(i))
			b.end()
			b.val("c:invertIfNegative", "0")
			writeDataRef(&b, "c:cat", s.Categories, false)
			writeDataRef(&b, "c:val", s.Values, true)
			b.end()
		}
		b.val("c:gapWidth", "150")
		b.val("c:axId", catAxID)
		b.val("c:axId", valAxID)
		b.end()
		if cd.Type == ChartTypeBar {
			writeCategoryAxis(&b, catAxID, valAxID, "l", cd.XAxisTitle)
			writeValueAxis(&b, valAxID, catAxID, "b", cd.YAxisTitle, "between", true)
		} else {
			writeCategoryAxis(&b, catAxID, valAxID, "b", cd.XAxisTitle)
			writeValueAxis(&b, valAxID, catAxID, "l", cd.YAxisTitle, "between", true)
		}
	case ChartTypeLine:
		b.start("c:lineChart")
		b.val("c:grouping", "standard")
		b.val("c:varyColors", "0")
		for i, s := range cd.Series {
			writeSeriesStart(&b, i, s)
			b.start("c:spPr")
			b.start("a:ln", "w", chartLineWidth, "cap", "rnd")
			writeSolidFill(&b, chartColor(i))
			b.empty("a:round")
			b.end()
			b.end()
			b.start("c:marker")
			b.val("c:symbol", "none")
			b.end()
			writeDataRef(&b, "c:cat", s.Categories, false)
			writeDataRef(&b, "c:val", s.Values, true)
			b.val("c:smooth", "0")
			b.end()
		}
		b.val("c:marker", "1")
		b.val("c:axId", catAxID)
		b.val("c:axId", valAxID)
		b.end()
		writeCategoryAxis(&b, catAxID, valAxID, "b", cd.XAxisTitle)
		writeValueAxis(&b, valAxID, catAxID, "l", cd.YAxisTitle, "between", true)
	case ChartTypePie:
		b.start("c:pieChart")
		b.val("c:varyColors", "1")
		for i, s := range cd.Series {
			writeSeriesStart(&b, i, s)
			// Each slice has its own colour.
			for pt := 0; pt < pieSliceCount(s); pt++ {
				writePieSlice(&b, pt)
			}
			writeDataRef(&b, "c:cat", s.Categories, false)
			writeDataRef(&b, "c:val", s.Values, true)
			b.end()
		}
		b.val("c:firstSliceAng", "0")
		b.end()
	case ChartTypeScatter:
		b.start("c:scatterChart")
		b.val("c:scatterStyle", "lineMarker")
		b.val("c:varyColors", "0")
		for i, s := range cd.Series {
			writeSeriesStart(&b, i, s)
			// Markers only: the line between the points has no fill.
			b.start("c:spPr")
			b.start("a:ln", "w", chartLineWidth)
			b.empty("a:noFill")
			b.end()
			b.end()
			b.start("c:marker")
			b.val("c:symbol", "circle")
			b.val("c:size", "5")
			b.start("c:spPr")
			writeSolidFill(&b, chartColor(i))
			b.end()
			b.end()
			writeDataRef(&b, "c:xVal", s.Categories, s.Categories.Cache == nil || s.Categories.Cache.Numeric)
			writeDataRef(&b, "c:yVal", s.Values, true)
			b.val("c:smooth", "0")
			b.end()
		}
		b.val("c:axId", catAxID)
		b.val("c:axId", valAxID)
		b.end()
		writeValueAxis(&b, catAxID, valAxID, "b", cd.XAxisTitle, "midCat", false)
		writeValueAxis(&b, valAxID, catAxID, "l", cd.YAxisTitle, "midCat", true)
	default:
		return nil, fmt.Errorf("chart %q: unknown chart type %q", cd.Title, cd.Type)
	}
	b.end() // plotArea

	if cd.LegendPos != "" {
		b.start("c:legend")
		b.val("c:legendPos", cd.LegendPos)
		b.val("c:overlay", "0")
		b.end()
	}
	b.val("c:plotVisOnly", "1")
	b.val("c:dispBlanksAs", "gap")
	b.end() // chart
	b.end() // chartSpace
	return b.buf.Bytes(), nil
}

// chartColors are the series colours, in the order of the accent colours of
// the Office theme. They are written as explicit colours: a workbook from
// this writer has no theme part, and applications other than Excel then
// draw a series with an automatic colour with no fill.
var chartColors = [...]string{"4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47"}

const (
	chartGridlineColor = "D9D9D9"
	chartLineWidth     = "28575" // 2.25 pt in EMU
	// maxPieSliceColors is a limit for the per-slice colour entries of a
	// pie series on a large range.
	maxPieSliceColors = 256
)

func chartColor(i int) string {
	return chartColors[i%len(chartColors)]
}

func writeSolidFill(b *xmlBuf, rgb string) {
	b.start("a:solidFill")
	b.val("a:srgbClr", rgb)
	b.end()
}

// writePieSlice writes the <c:dPt> that gives slice pt of a pie series its
// colour.
func writePieSlice(b *xmlBuf, pt int) {
	b.start("c:dPt")
	b.val("c:idx", strconv.Itoa(pt))
	b.val("c:bubble3D", "0")
	b.start("c:spPr")
	writeSolidFill(b, chartColor(pt))
	b.end()
	b.end()
}

func pieSliceCount(s ChartSeriesDef) int {
	if s.Values.Cache == nil {
		return 0
	}
	return min(s.Values.Cache.Count, maxPieSliceColors)
}

func boolVal(v bool) string {
	if v {
		return "1"
	}
	return "0"
}

// writeChartTitle writes a <c:title> with literal text, for the chart or for
// an axis.
func writeChartTitle(b *xmlBuf, title string) {
	b.start("c:title")
	b.start("c:tx")
	b.start("c:rich")
	b.empty("a:bodyPr")
	b.empty("a:lstStyle")
	b.start("a:p")
	b.start("a:r")
	b.empty("a:rPr", "lang", "en-US")
	b.text("a:t", title)
	b.end()
	b.end()
	b.end()
	b.end()
	b.val("c:overlay", "0")
	b.end()
}

// writeSeriesStart opens <c:ser> and writes the parts that all chart kinds
// share: index, order and name. The caller writes the rest and closes it.
func writeSeriesStart(b *xmlBuf, idx int, s ChartSeriesDef) {
	b.start("c:ser")
	b.val("c:idx", strconv.Itoa(idx))
	b.val("c:order", strconv.Itoa(idx))
	writeSeriesName(b, s.Name, s.NameRef, s.NameCache)
}

// writeSeriesName writes the <c:tx> of a series: a reference to the cell
// that has the name, or literal text. With no name it writes nothing.
func writeSeriesName(b *xmlBuf, name, nameRef string, nameCache *string) {
	switch {
	case nameRef != "":
		b.start("c:tx")
		b.start("c:strRef")
		b.text("c:f", nameRef)
		if nameCache != nil {
			writeNameCache(b, *nameCache)
		}
		b.end()
		b.end()
	case name != "":
		b.start("c:tx")
		b.text("c:v", name)
		b.end()
	}
}

// writeNameCache writes the cache of the reference of a series name.
func writeNameCache(b *xmlBuf, text string) {
	b.start("c:strCache")
	b.val("c:ptCount", "1")
	b.start("c:pt", "idx", "0")
	b.text("c:v", text)
	b.end()
	b.end()
}

// writeDataRef writes a series data source (<c:cat>, <c:val>, <c:xVal> or
// <c:yVal>) as a number reference or a text reference. A reference with no
// formula is not written.
func writeDataRef(b *xmlBuf, name string, ref ChartDataRef, numeric bool) {
	if ref.Formula == "" {
		return
	}
	if ref.Cache != nil && !numeric {
		numeric = ref.Cache.Numeric
	}
	refName := "c:strRef"
	if numeric {
		refName = "c:numRef"
	}
	b.start(name)
	b.start(refName)
	b.text("c:f", ref.Formula)
	if ref.Cache != nil {
		writeDataCache(b, ref.Cache, numeric, "General")
	}
	b.end()
	b.end()
}

// writeDataCache writes the cached points of a series reference: a
// <c:numCache> with the number format code, or a <c:strCache>.
func writeDataCache(b *xmlBuf, cache *ChartCache, numeric bool, formatCode string) {
	if numeric {
		b.start("c:numCache")
		b.text("c:formatCode", formatCode)
	} else {
		b.start("c:strCache")
	}
	b.val("c:ptCount", strconv.Itoa(cache.Count))
	for _, pt := range cache.Points {
		b.start("c:pt", "idx", strconv.Itoa(pt.Index))
		b.text("c:v", pt.Value)
		b.end()
	}
	b.end()
}

func writeCategoryAxis(b *xmlBuf, id, crossID, pos, title string) {
	b.start("c:catAx")
	writeAxisStart(b, id, pos, title, false)
	b.val("c:crossAx", crossID)
	b.val("c:crosses", "autoZero")
	b.val("c:auto", "1")
	b.val("c:lblAlgn", "ctr")
	b.val("c:lblOffset", "100")
	b.val("c:noMultiLvlLbl", "0")
	b.end()
}

func writeValueAxis(b *xmlBuf, id, crossID, pos, title, crossBetween string, gridlines bool) {
	b.start("c:valAx")
	writeAxisStart(b, id, pos, title, gridlines)
	b.val("c:crossAx", crossID)
	b.val("c:crosses", "autoZero")
	b.val("c:crossBetween", crossBetween)
	b.end()
}

// writeAxisStart writes the elements that the category axis and the value
// axis share, up to the tick label position.
func writeAxisStart(b *xmlBuf, id, pos, title string, gridlines bool) {
	b.val("c:axId", id)
	b.start("c:scaling")
	b.val("c:orientation", "minMax")
	b.end()
	b.val("c:delete", "0")
	b.val("c:axPos", pos)
	if gridlines {
		b.start("c:majorGridlines")
		b.start("c:spPr")
		b.start("a:ln", "w", "9525")
		writeSolidFill(b, chartGridlineColor)
		b.end()
		b.end()
		b.end()
	}
	if title != "" {
		writeChartTitle(b, title)
	}
	b.empty("c:numFmt", "formatCode", "General", "sourceLinked", "1")
	b.val("c:majorTickMark", "out")
	b.val("c:minorTickMark", "none")
	b.val("c:tickLblPos", "nextTo")
}
