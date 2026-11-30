package ooxml

import (
	"bytes"
	"errors"
	"path/filepath"
	"reflect"
	"strings"
	"testing"
)

// excelDialectChart is a chart part in the form that Excel writes: a
// combination chart with theme colours, text properties, a markup
// compatibility block and extension lists. It is written by hand for these
// tests; it is not a file from Excel. Real files are in testdata/charts.
const excelDialectChart = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:c16r2="http://schemas.microsoft.com/office/drawing/2015/06/chart"><c:date1904 val="0"/><c:lang val="en-US"/><c:roundedCorners val="0"/><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="c14" xmlns:c14="http://schemas.microsoft.com/office/drawing/2007/8/2/chart"><c14:style val="102"/></mc:Choice><mc:Fallback><c:style val="2"/></mc:Fallback></mc:AlternateContent><c:chart><c:title><c:tx><c:rich><a:bodyPr rot="0" spcFirstLastPara="1" vertOverflow="ellipsis" vert="horz" wrap="square" anchor="ctr" anchorCtr="1"/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1400" b="0" i="0" u="none" strike="noStrike" kern="1200" spc="0" baseline="0"><a:solidFill><a:schemeClr val="tx1"><a:lumMod val="65000"/><a:lumOff val="35000"/></a:schemeClr></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:pPr><a:r><a:rPr lang="en-US" i="1"/><a:t>Quarterly</a:t></a:r><a:r><a:rPr lang="en-US" b="1"/><a:t> Sales</a:t></a:r><a:endParaRPr lang="en-US"/></a:p></c:rich></c:tx><c:overlay val="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln><a:effectLst/></c:spPr></c:title><c:autoTitleDeleted val="0"/><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/><c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:f>Data!$B$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Sales</c:v></c:pt></c:strCache></c:strRef></c:tx><c:spPr><a:solidFill><a:schemeClr val="accent1"/></a:solidFill><a:ln><a:noFill/></a:ln><a:effectLst/></c:spPr><c:invertIfNegative val="0"/><c:cat><c:strRef><c:f>Data!$A$2:$A$4</c:f><c:strCache><c:ptCount val="3"/><c:pt idx="0"><c:v>Q1</c:v></c:pt><c:pt idx="1"><c:v>Q2</c:v></c:pt><c:pt idx="2"><c:v>Q3</c:v></c:pt></c:strCache></c:strRef></c:cat><c:val><c:numRef><c:f>Data!$B$2:$B$4</c:f><c:numCache><c:formatCode>#,##0.00</c:formatCode><c:ptCount val="3"/><c:pt idx="0"><c:v>10</c:v></c:pt><c:pt idx="1"><c:v>20</c:v></c:pt><c:pt idx="2"><c:v>30</c:v></c:pt></c:numCache></c:numRef></c:val><c:extLst><c:ext uri="{C3380CC4-5D6E-409C-BE32-E72D297353CC}" xmlns:c16="http://schemas.microsoft.com/office/drawing/2014/chart"><c16:uniqueId val="{00000000-ABCD-4E1F-8A2B-000000000001}"/></c:ext></c:extLst></c:ser><c:dLbls><c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls><c:gapWidth val="219"/><c:overlap val="-27"/><c:axId val="111"/><c:axId val="222"/></c:barChart><c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/><c:ser><c:idx val="1"/><c:order val="1"/><c:tx><c:v>Target</c:v></c:tx><c:spPr><a:ln w="28575" cap="rnd"><a:solidFill><a:schemeClr val="accent2"/></a:solidFill><a:round/></a:ln><a:effectLst/></c:spPr><c:marker><c:symbol val="none"/></c:marker><c:cat><c:strRef><c:f>Data!$A$2:$A$4</c:f></c:strRef></c:cat><c:val><c:numLit><c:formatCode>General</c:formatCode><c:ptCount val="3"/><c:pt idx="0"><c:v>15</c:v></c:pt><c:pt idx="1"><c:v>15</c:v></c:pt><c:pt idx="2" formatCode="0.0"><c:v>15</c:v></c:pt></c:numLit></c:val><c:smooth val="0"/></c:ser><c:marker val="1"/><c:axId val="111"/><c:axId val="222"/></c:lineChart><c:catAx><c:axId val="111"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:spPr><a:noFill/><a:ln w="9525" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="tx1"><a:lumMod val="15000"/><a:lumOff val="85000"/></a:schemeClr></a:solidFill><a:round/></a:ln></c:spPr><c:crossAx val="222"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx><c:valAx><c:axId val="222"/><c:scaling><c:orientation val="minMax"/><c:max val="40"/><c:min val="0"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:majorGridlines><c:spPr><a:ln w="9525"><a:solidFill><a:schemeClr val="tx1"><a:lumMod val="15000"/><a:lumOff val="85000"/></a:schemeClr></a:solidFill></a:ln></c:spPr></c:majorGridlines><c:title><c:tx><c:strRef><c:f>Data!$D$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>USD</c:v></c:pt></c:strCache></c:strRef></c:tx><c:overlay val="0"/><c:txPr><a:bodyPr rot="-5400000" vert="horz"/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1000"/></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr></c:title><c:numFmt formatCode="#,##0" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="111"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx><c:spPr><a:noFill/></c:spPr></c:plotArea><c:legend><c:legendPos val="b"/><c:overlay val="0"/><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="900"/></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr></c:legend><c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/><c:extLst><c:ext uri="{56B9EC1D-385E-4148-901F-78D8002777C0}" xmlns:c16r3="http://schemas.microsoft.com/office/drawing/2017/03/chart"><c16r3:dataDisplayOptions16><c16r3:dispNaAsBlank val="1"/></c16r3:dataDisplayOptions16></c:ext></c:extLst></c:chart><c:spPr><a:solidFill><a:schemeClr val="bg1"/></a:solidFill></c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr/></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr><c:printSettings><c:headerFooter/><c:pageMargins b="0.75" l="0.7" r="0.7" t="0.75" header="0.3" footer="0.3"/><c:pageSetup/></c:printSettings></c:chartSpace>`

// bareChart is a chart part with the chart namespace as the default
// namespace, with no DrawingML prefix, with indentation and CRLF, and with
// no title, legend, series name or categories: each Set function must add
// its element.
const bareChart = "<?xml version='1.0' encoding='UTF-8'?>\r\n" +
	"<!-- made by hand -->\r\n" +
	"<chartSpace xmlns='http://schemas.openxmlformats.org/drawingml/2006/chart'>\r\n" +
	"  <chart>\r\n" +
	"    <plotArea>\r\n" +
	"      <areaChart>\r\n" +
	"        <ser>\r\n" +
	"          <idx val='0'/>\r\n" +
	"          <order val='0'/>\r\n" +
	"          <val><numRef><f>Data!$B$2:$B$4</f></numRef></val>\r\n" +
	"        </ser>\r\n" +
	"        <axId val='1'/><axId val='2'/>\r\n" +
	"      </areaChart>\r\n" +
	"      <catAx><axId val='1'/><crossAx val='2'/></catAx>\r\n" +
	"      <valAx><axId val='2'/><crossAx val='1'/></valAx>\r\n" +
	"    </plotArea>\r\n" +
	"    <plotVisOnly val='1'/>\r\n" +
	"  </chart>\r\n" +
	"</chartSpace>\r\n"

// chartPartSamples returns chart parts of each origin: the five kinds that
// NewChartPart makes, the parts of the files of testdata/charts, and the
// parts that are written by hand for the tests.
func chartPartSamples(t *testing.T) map[string][]byte {
	t.Helper()
	out := map[string][]byte{
		"hand/excel-dialect": []byte(excelDialectChart),
		"hand/bare":          []byte(bareChart),
	}
	series := []ChartSeriesDef{
		{NameRef: "Sheet1!$B$1", Categories: ChartDataRef{Formula: "Sheet1!$A$2:$A$4"}, Values: ChartDataRef{Formula: "Sheet1!$B$2:$B$4"}},
		{Name: "Cost", Categories: ChartDataRef{Formula: "Sheet1!$A$2:$A$4"}, Values: ChartDataRef{Formula: "Sheet1!$C$2:$C$4"}},
	}
	for _, kind := range []string{ChartTypeColumn, ChartTypeBar, ChartTypeLine, ChartTypePie, ChartTypeScatter} {
		def := ChartDef{Type: kind, Title: "T & <t>", XAxisTitle: "X", YAxisTitle: "Y", LegendPos: "r", Series: series}
		if kind == ChartTypePie {
			def.Series = series[:1]
		}
		part, err := NewChartPart(def, false)
		if err != nil {
			t.Fatalf("NewChartPart(%s): %v", kind, err)
		}
		out["new/"+kind] = part.Bytes()
	}
	for _, file := range chartCorpus(t) {
		for name, data := range zipParts(t, file) {
			if strings.HasPrefix(name, "xl/charts/chart") && strings.HasSuffix(name, ".xml") {
				out[filepath.Base(filepath.Dir(file))+"/"+filepath.Base(file)+":"+name] = data
			}
		}
	}
	return out
}

// requireValidChartPart checks what Excel needs from a chart part to open it
// with no repair message, as far as the tests can: the part is well-formed,
// each prefix is declared, and the child elements that the library adds or
// moves are in the order of the schema.
func requireValidChartPart(t *testing.T, name string, data []byte) {
	t.Helper()
	doc, err := parseXMLDoc(data)
	if err != nil {
		t.Fatalf("%s: not well-formed: %v\n%s", name, err, data)
	}
	orders := map[string][]string{
		"chartSpace": chartSpaceOrder, "chart": chartOrder, "title": chartTitleOrder, "legend": chartLegendOrder,
		"catAx": chartAxisOrder, "valAx": chartAxisOrder, "dateAx": chartAxisOrder, "serAx": chartAxisOrder,
		"ser": chartSeriesOrder, "numRef": chartRefOrder, "strRef": chartRefOrder,
	}
	var walk func(n *xmlNode)
	walk = func(n *xmlNode) {
		if n.kind != xmlElement {
			return
		}
		if n.namespace() == "" {
			t.Fatalf("%s: <%s> has a prefix that is not declared\n%s", name, n.name(), data)
		}
		for _, a := range n.attrs {
			if a.prefix != "" && a.prefix != "xmlns" && a.prefix != "xml" && n.namespaceOf(a.prefix) == "" {
				t.Fatalf("%s: attribute %s:%s of <%s> has a prefix that is not declared", name, a.prefix, a.local, n.name())
			}
		}
		if order, ok := orders[n.local]; ok && strings.HasSuffix(n.namespace(), "/chart") {
			last, lastName := -1, ""
			for _, c := range n.elements() {
				rank := -1
				for i, local := range order {
					if local == c.local {
						rank = i
					}
				}
				if rank < 0 {
					continue
				}
				if rank < last {
					t.Fatalf("%s: in <%s>, <%s> is after <%s>; the schema has it before\n%s", name, n.name(), c.name(), lastName, data)
				}
				last, lastName = rank, c.name()
			}
		}
		for _, c := range n.children {
			walk(c)
		}
	}
	walk(doc.root)
}

// reparsed returns the settings that a new parse of the part gives, and
// fails when they are different from the settings of the part in memory.
func reparsed(t *testing.T, name string, p *ChartPart) ChartDef {
	t.Helper()
	data := p.Bytes()
	requireValidChartPart(t, name, data)
	again, err := ParseChartPart(data)
	if err != nil {
		t.Fatalf("%s: parse of the written part: %v\n%s", name, err, data)
	}
	if got, want := again.Def(), p.Def(); !reflect.DeepEqual(got, want) {
		t.Fatalf("%s: settings after a write and a parse:\n got %+v\nwant %+v", name, got, want)
	}
	return again.Def()
}

// requireChangeInside fails when the bytes of old that are not in changed
// are not all between the first open marker and the close marker after it.
// With no close marker, the bytes must be in the open marker.
func requireChangeInside(t *testing.T, name string, old, changed []byte, open, closeMarker string) {
	t.Helper()
	prefix := 0
	for prefix < len(old) && prefix < len(changed) && old[prefix] == changed[prefix] {
		prefix++
	}
	suffix := 0
	for suffix < len(old)-prefix && suffix < len(changed)-prefix && old[len(old)-1-suffix] == changed[len(changed)-1-suffix] {
		suffix++
	}
	start := bytes.Index(old, []byte(open))
	if start < 0 {
		t.Fatalf("%s: the source has no %s", name, open)
	}
	end := start + len(open)
	if closeMarker != "" {
		i := bytes.Index(old[start:], []byte(closeMarker))
		if i < 0 {
			t.Fatalf("%s: the source has no %s after %s", name, closeMarker, open)
		}
		end = start + i + len(closeMarker)
	}
	if prefix < start || len(old)-suffix > end {
		t.Fatalf("%s: the change is at bytes %d..%d of the source; %s...%s is at %d..%d\nsource:  %s\nchanged: %s",
			name, prefix, len(old)-suffix, open, closeMarker, start, end, old, changed)
	}
}

func TestChartPartKeepsTheSourceBytes(t *testing.T) {
	for name, data := range chartPartSamples(t) {
		p, err := ParseChartPart(data)
		if err != nil {
			t.Errorf("%s: %v", name, err)
			continue
		}
		requireValidChartPart(t, name, data)
		def := p.Def()
		if def.Type == "" || len(def.Series) == 0 {
			t.Errorf("%s: Def() = %+v, want a kind and series", name, def)
		}
		// A set of each value that the part has is no change.
		p.SetTitle(def.Title)
		if def.Title == "" {
			// "" removes a title element that has no text of its own, so
			// only a part with no such element stays the same.
			p = mustParseChartPart(t, data)
		}
		for axis, title := range map[ChartAxis]string{ChartAxisX: def.XAxisTitle, ChartAxisY: def.YAxisTitle} {
			if err := p.SetAxisTitle(axis, title); err != nil && !errors.Is(err, ErrNoChartAxis) {
				t.Errorf("%s: SetAxisTitle: %v", name, err)
			}
		}
		if err := p.SetLegendPos(def.LegendPos); err != nil {
			t.Errorf("%s: SetLegendPos: %v", name, err)
		}
		for i, sd := range def.Series {
			if err := p.SetSeriesName(i, sd.Name, sd.NameRef); err != nil {
				t.Errorf("%s: SetSeriesName: %v", name, err)
			}
			if sd.Categories.Formula != "" {
				if err := p.SetSeriesCategories(i, sd.Categories.Formula); err != nil {
					t.Errorf("%s: SetSeriesCategories: %v", name, err)
				}
			}
			if sd.Values.Formula != "" {
				if err := p.SetSeriesValues(i, sd.Values.Formula); err != nil {
					t.Errorf("%s: SetSeriesValues: %v", name, err)
				}
			}
		}
		if p.Modified() {
			t.Errorf("%s: Modified() is true after sets of the values that the part has", name)
		}
		if got := p.Bytes(); !bytes.Equal(got, data) {
			t.Errorf("%s: the part changed with no change of a setting:\n got %s\nwant %s", name, got, data)
		}
		if got := p.Clone().Bytes(); !bytes.Equal(got, data) {
			t.Errorf("%s: the copy is not the part", name)
		}
	}
}

func mustParseChartPart(t *testing.T, data []byte) *ChartPart {
	t.Helper()
	p, err := ParseChartPart(data)
	if err != nil {
		t.Fatalf("ParseChartPart: %v", err)
	}
	return p
}

// TestChartPartSetFunctions does each change on each sample part, on its
// own and one after the other, and reads the result with a new parse.
func TestChartPartSetFunctions(t *testing.T) {
	for name, data := range chartPartSamples(t) {
		base := mustParseChartPart(t, data).Def()
		all := mustParseChartPart(t, data) // gets each change, one after the other
		want := base
		want.Series = append([]ChartSeriesDef(nil), base.Series...)

		// step does a change on a new copy of the source and on the part
		// that has all changes, and checks the two results.
		step := func(label string, change func(p *ChartPart) error, expect func(d *ChartDef)) *ChartPart {
			t.Helper()
			single := mustParseChartPart(t, data)
			if err := change(single); err != nil {
				t.Fatalf("%s: %s: %v", name, label, err)
			}
			alone := base
			alone.Series = append([]ChartSeriesDef(nil), base.Series...)
			expect(&alone)
			if got := reparsed(t, name+": "+label, single); !reflect.DeepEqual(got, alone) {
				t.Fatalf("%s: %s:\n got %+v\nwant %+v\n%s", name, label, got, alone, single.Bytes())
			}
			if err := change(all); err != nil {
				t.Fatalf("%s: %s after the other changes: %v", name, label, err)
			}
			expect(&want)
			if got := reparsed(t, name+": "+label+" (all)", all); !reflect.DeepEqual(got, want) {
				t.Fatalf("%s: %s after the other changes:\n got %+v\nwant %+v\n%s", name, label, got, want, all.Bytes())
			}
			return single
		}

		step("SetTitle", func(p *ChartPart) error { p.SetTitle("New & <title>\nline 2"); return nil },
			func(d *ChartDef) { d.Title = "New & <title>\nline 2" })
		step("SetTitle none", func(p *ChartPart) error { p.SetTitle(""); return nil },
			func(d *ChartDef) { d.Title = "" })
		step("SetTitle again", func(p *ChartPart) error { p.SetTitle("Back"); return nil },
			func(d *ChartDef) { d.Title = "Back" })

		probe := mustParseChartPart(t, data)
		hasAxes := probe.SetAxisTitle(ChartAxisX, "probe") == nil
		if hasAxes {
			step("SetAxisTitle X", func(p *ChartPart) error { return p.SetAxisTitle(ChartAxisX, "Axis X") },
				func(d *ChartDef) { d.XAxisTitle = "Axis X" })
			step("SetAxisTitle Y", func(p *ChartPart) error { return p.SetAxisTitle(ChartAxisY, "Axis Y") },
				func(d *ChartDef) { d.YAxisTitle = "Axis Y" })
			step("SetAxisTitle X none", func(p *ChartPart) error { return p.SetAxisTitle(ChartAxisX, "") },
				func(d *ChartDef) { d.XAxisTitle = "" })
		} else if base.Type != ChartTypePie {
			t.Errorf("%s: a %s chart has no axis for a title", name, base.Type)
		}

		for _, pos := range []string{"t", "", "l", "r", "b"} {
			step("SetLegendPos "+pos, func(p *ChartPart) error { return p.SetLegendPos(pos) },
				func(d *ChartDef) { d.LegendPos = pos })
		}

		for i := range base.Series {
			step("SetSeriesName text", func(p *ChartPart) error { return p.SetSeriesName(i, "Name & <1>", "") },
				func(d *ChartDef) {
					d.Series[i].Name, d.Series[i].NameRef, d.Series[i].NameCache = "Name & <1>", "", nil
				})
			step("SetSeriesName reference", func(p *ChartPart) error { return p.SetSeriesName(i, "", "'My Data'!$Z$1") },
				func(d *ChartDef) {
					d.Series[i].Name, d.Series[i].NameRef = "", "'My Data'!$Z$1"
					// A reference that the part had keeps its cache. The part
					// with all changes has literal text at this step.
					if d == &want || base.Series[i].NameRef == "" {
						d.Series[i].NameCache = nil
					}
				})
			step("SetSeriesName none", func(p *ChartPart) error { return p.SetSeriesName(i, "", "") },
				func(d *ChartDef) { d.Series[i].Name, d.Series[i].NameRef, d.Series[i].NameCache = "", "", nil })

			step("SetSeriesValues", func(p *ChartPart) error { return p.SetSeriesValues(i, "'My Data'!$C$2:$C$9") },
				func(d *ChartDef) {
					d.Series[i].Values.Formula = "'My Data'!$C$2:$C$9"
					if base.Series[i].Values.Formula == "" {
						// Literal data became a reference with no cache.
						d.Series[i].Values.Cache = nil
					}
				})
			step("SetSeriesCategories", func(p *ChartPart) error { return p.SetSeriesCategories(i, "'My Data'!$A$2:$A$9") },
				func(d *ChartDef) {
					d.Series[i].Categories.Formula = "'My Data'!$A$2:$A$9"
					if base.Series[i].Categories.Formula == "" {
						d.Series[i].Categories.Cache = nil
					}
				})

			text := "Cached name"
			cache := ChartSeriesCache{
				Name:       &text,
				Categories: &ChartCache{Numeric: true, Count: 3, Points: []ChartPoint{{Index: 0, Value: "1"}, {Index: 2, Value: "3"}}},
				Values:     &ChartCache{Numeric: true, Count: 3, Points: []ChartPoint{{Index: 0, Value: "1.5"}, {Index: 1, Value: "2.5"}}},
			}
			step("SetSeriesCache", func(p *ChartPart) error {
				// The series must have a name reference and categories for
				// the three caches.
				if err := p.SetSeriesName(i, "", "'My Data'!$Z$1"); err != nil {
					return err
				}
				if err := p.SetSeriesCategories(i, "'My Data'!$A$2:$A$9"); err != nil {
					return err
				}
				if err := p.SetSeriesValues(i, "'My Data'!$C$2:$C$9"); err != nil {
					return err
				}
				return p.SetSeriesCache(i, cache)
			}, func(d *ChartDef) {
				sd := &d.Series[i]
				sd.Name, sd.NameRef, sd.NameCache = "", "'My Data'!$Z$1", &text
				sd.Categories.Formula, sd.Values.Formula = "'My Data'!$A$2:$A$9", "'My Data'!$C$2:$C$9"
				// A number cache keeps the format code that the part had.
				format := func(old *ChartCache) string {
					if old != nil && old.Numeric && old.FormatCode != "" && old.Count >= 0 {
						return old.FormatCode
					}
					return "General"
				}
				cats, vals := *cache.Categories, *cache.Values
				cats.FormatCode = format(base.Series[i].Categories.Cache)
				if base.Series[i].Categories.Formula == "" {
					cats.FormatCode = "General"
				}
				vals.FormatCode = format(base.Series[i].Values.Cache)
				if base.Series[i].Values.Formula == "" {
					vals.FormatCode = "General"
				}
				sd.Categories.Cache, sd.Values.Cache = &cats, &vals
			})
			step("SetSeriesCache none", func(p *ChartPart) error { return p.SetSeriesCache(i, ChartSeriesCache{}) },
				func(d *ChartDef) {
					sd := &d.Series[i]
					sd.NameCache = nil
					if sd.Categories.Formula != "" {
						sd.Categories.Cache = nil
					}
					if sd.Values.Formula != "" {
						sd.Values.Cache = nil
					}
				})
			step("SetSeriesCategories none", func(p *ChartPart) error { return p.SetSeriesCategories(i, "") },
				func(d *ChartDef) { d.Series[i].Categories = ChartDataRef{} })
		}

		if !all.Modified() {
			t.Errorf("%s: Modified() is false after the changes", name)
		}
	}
}

func TestChartPartChangesOnlyItsElement(t *testing.T) {
	src := []byte(excelDialectChart)

	p := mustParseChartPart(t, src)
	p.SetTitle("One\nTwo")
	got := p.Bytes()
	requireChangeInside(t, "SetTitle", src, got, "<c:title>", "</c:title>")
	// The title keeps its paragraph properties and the properties of its
	// first run; each line is one paragraph.
	for _, want := range []string{
		`<a:bodyPr rot="0" spcFirstLastPara="1" vertOverflow="ellipsis" vert="horz" wrap="square" anchor="ctr" anchorCtr="1"/>`,
		`<a:latin typeface="+mn-lt"/>`,
		`<a:r><a:rPr lang="en-US" i="1"/><a:t>One</a:t></a:r><a:endParaRPr lang="en-US"/></a:p>`,
		`<a:r><a:rPr lang="en-US" i="1"/><a:t>Two</a:t></a:r><a:endParaRPr lang="en-US"/></a:p></c:rich>`,
		`</c:tx><c:overlay val="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln><a:effectLst/></c:spPr></c:title>`,
	} {
		if !bytes.Contains(got, []byte(want)) {
			t.Errorf("SetTitle: the part does not have %s\n%s", want, got)
		}
	}
	if bytes.Contains(got, []byte(" Sales")) {
		t.Errorf("SetTitle: the part has the text of the second run of the old title\n%s", got)
	}

	p = mustParseChartPart(t, src)
	if err := p.SetLegendPos("t"); err != nil {
		t.Fatal(err)
	}
	requireChangeInside(t, "SetLegendPos", src, p.Bytes(), `<c:legendPos val="b"/>`, "")

	p = mustParseChartPart(t, src)
	if err := p.SetSeriesValues(0, "Data!$B$2:$B$9"); err != nil {
		t.Fatal(err)
	}
	requireChangeInside(t, "SetSeriesValues", src, p.Bytes(), "<c:f>Data!$B$2:$B$4</c:f>", "")

	// The title of the value axis refers to a cell: the new text replaces
	// the reference, and the text properties of the title stay.
	p = mustParseChartPart(t, src)
	if err := p.SetAxisTitle(ChartAxisY, "EUR"); err != nil {
		t.Fatal(err)
	}
	got = p.Bytes()
	requireChangeInside(t, "SetAxisTitle", src, got, "<c:tx><c:strRef><c:f>Data!$D$1</c:f>", "</c:tx>")
	if want := `<a:t>EUR</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/><c:txPr><a:bodyPr rot="-5400000" vert="horz"/>`; !bytes.Contains(got, []byte(want)) {
		t.Errorf("SetAxisTitle: the part does not have %s\n%s", want, got)
	}

	// A new cache keeps the number format code of the cache of the part.
	p = mustParseChartPart(t, src)
	if err := p.SetSeriesCache(0, ChartSeriesCache{Values: &ChartCache{Numeric: true, Count: 1, Points: []ChartPoint{{Index: 0, Value: "7"}}}}); err != nil {
		t.Fatal(err)
	}
	got = p.Bytes()
	if want := `<c:numCache><c:formatCode>#,##0.00</c:formatCode><c:ptCount val="1"/><c:pt idx="0"><c:v>7</c:v></c:pt></c:numCache></c:numRef></c:val><c:extLst>`; !bytes.Contains(got, []byte(want)) {
		t.Errorf("SetSeriesCache: the part does not have %s\n%s", want, got)
	}
	// Literal data is not a reference: it has no cache to replace.
	if err := p.SetSeriesCache(1, ChartSeriesCache{Values: &ChartCache{Numeric: true, Count: 1}}); err != nil {
		t.Fatal(err)
	}
	if want := `<c:pt idx="2" formatCode="0.0"><c:v>15</c:v></c:pt></c:numLit>`; !bytes.Contains(p.Bytes(), []byte(want)) {
		t.Errorf("SetSeriesCache changed literal data\n%s", p.Bytes())
	}
}

func TestChartPartAddsElementsWithThePrefixesOfThePart(t *testing.T) {
	p := mustParseChartPart(t, []byte(bareChart))
	p.SetTitle("Title")
	if err := p.SetAxisTitle(ChartAxisX, "X"); err != nil {
		t.Fatal(err)
	}
	if err := p.SetLegendPos("b"); err != nil {
		t.Fatal(err)
	}
	if err := p.SetSeriesName(0, "", "Data!$B$1"); err != nil {
		t.Fatal(err)
	}
	if err := p.SetSeriesCategories(0, "Data!$A$2:$A$4"); err != nil {
		t.Fatal(err)
	}
	p.SetDate1904(true)
	got := string(p.Bytes())
	requireValidChartPart(t, "bare", p.Bytes())
	// The chart namespace is the default namespace, so the new elements
	// have no prefix. The part has no prefix for DrawingML, so the title
	// declares one.
	for _, want := range []string{
		"<chartSpace xmlns='http://schemas.openxmlformats.org/drawingml/2006/chart'>\r\n  <date1904 val=\"1\"/><chart>",
		"<chart>\r\n    <title xmlns:a=\"" + NSDrawingMain + "\"><tx><rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang=\"en-US\"/><a:t>Title</a:t></a:r></a:p></rich></tx><overlay val=\"0\"/></title><autoTitleDeleted val=\"0\"/><plotArea>\r\n",
		"<order val='0'/>\r\n          <tx><strRef><f>Data!$B$1</f></strRef></tx><cat><strRef><f>Data!$A$2:$A$4</f></strRef></cat><val><numRef><f>Data!$B$2:$B$4</f></numRef></val>\r\n",
		`<catAx><axId val='1'/><title xmlns:a="` + NSDrawingMain + `">`,
		"</title><crossAx val='2'/></catAx>",
		"</plotArea>\r\n    <legend><legendPos val=\"b\"/><overlay val=\"0\"/></legend><plotVisOnly val='1'/>\r\n",
	} {
		if !strings.Contains(got, want) {
			t.Errorf("the part does not have %q\n%s", want, got)
		}
	}
	if strings.Contains(got, "<c:") {
		t.Errorf("the part has an element with the prefix c, which it does not declare\n%s", got)
	}
}

func TestChartPartErrors(t *testing.T) {
	for name, data := range map[string]string{
		"not xml":       "chart",
		"other root":    `<a xmlns="urn:x"/>`,
		"no plot area":  `<c:chartSpace xmlns:c="` + NSDrawingChart + `"><c:chart/></c:chartSpace>`,
		"no chart kind": `<c:chartSpace xmlns:c="` + NSDrawingChart + `"><c:chart><c:plotArea/></c:chart></c:chartSpace>`,
	} {
		if _, err := ParseChartPart([]byte(data)); err == nil {
			t.Errorf("%s: ParseChartPart: no error", name)
		}
	}
	if _, err := NewChartPart(ChartDef{Type: "radar"}, false); err == nil {
		t.Error("NewChartPart with a kind that the writer does not make: no error")
	}

	p := mustParseChartPart(t, []byte(excelDialectChart))
	if err := p.SetLegendPos("x"); err == nil {
		t.Error("SetLegendPos(x): no error")
	}
	if err := p.SetSeriesName(0, "a", "B1"); err == nil {
		t.Error("SetSeriesName with text and a reference: no error")
	}
	if err := p.SetSeriesValues(0, ""); err == nil {
		t.Error("SetSeriesValues with no reference: no error")
	}
	for _, i := range []int{-1, 2} {
		if err := p.SetSeriesValues(i, "A1"); err == nil {
			t.Errorf("SetSeriesValues(%d): no error", i)
		}
		if err := p.SetSeriesCache(i, ChartSeriesCache{}); err == nil {
			t.Errorf("SetSeriesCache(%d): no error", i)
		}
	}
	if p.Modified() {
		t.Error("Modified() is true after calls that failed")
	}

	pie, err := NewChartPart(ChartDef{Type: ChartTypePie, Series: []ChartSeriesDef{{Values: ChartDataRef{Formula: "S!$A$1:$A$3"}}}}, false)
	if err != nil {
		t.Fatal(err)
	}
	if err := pie.SetAxisTitle(ChartAxisX, "X"); !errors.Is(err, ErrNoChartAxis) {
		t.Errorf("SetAxisTitle on a pie chart: error = %v, want ErrNoChartAxis", err)
	}
}

func TestChartPartCloneIsIndependent(t *testing.T) {
	p := mustParseChartPart(t, []byte(excelDialectChart))
	before := p.Def()
	c := p.Clone()
	c.SetTitle("Copy")
	if err := c.SetSeriesValues(0, "Data!$Z$1:$Z$2"); err != nil {
		t.Fatal(err)
	}
	if p.Modified() || !bytes.Equal(p.Bytes(), []byte(excelDialectChart)) {
		t.Error("a change to the copy changed the part")
	}
	if !reflect.DeepEqual(p.Def(), before) {
		t.Errorf("Def() of the part after a change to the copy = %+v", p.Def())
	}
	if c.Def().Title != "Copy" || !c.Modified() {
		t.Errorf("the copy: Title = %q, Modified = %v", c.Def().Title, c.Modified())
	}
}

func TestChartPartDate1904AndPieSlices(t *testing.T) {
	pie, err := NewChartPart(ChartDef{Type: ChartTypePie, Series: []ChartSeriesDef{{Values: ChartDataRef{Formula: "S!$A$1:$A$3"}}}}, false)
	if err != nil {
		t.Fatal(err)
	}
	src := pie.Bytes()
	pie.SetDate1904(false)
	pie.FillPieSliceColors() // no cache: no slices
	if pie.Modified() || !bytes.Equal(pie.Bytes(), src) {
		t.Errorf("changes with no effect changed the part:\n%s", pie.Bytes())
	}

	pie.SetDate1904(true)
	if err := pie.SetSeriesCache(0, ChartSeriesCache{Values: &ChartCache{Numeric: true, Count: 3}}); err != nil {
		t.Fatal(err)
	}
	pie.FillPieSliceColors()
	pie.FillPieSliceColors() // a second call adds nothing
	got := string(pie.Bytes())
	requireValidChartPart(t, "pie", pie.Bytes())
	if n := strings.Count(got, "<c:dPt>"); n != 3 {
		t.Errorf("the pie series has %d data points, want 3\n%s", n, got)
	}
	for _, want := range []string{
		`<c:date1904 val="1"/>`,
		`<c:dPt><c:idx val="2"/><c:bubble3D val="0"/><c:spPr><a:solidFill><a:srgbClr val="A5A5A5"/></a:solidFill></c:spPr></c:dPt><c:val>`,
	} {
		if !strings.Contains(got, want) {
			t.Errorf("the part does not have %s\n%s", want, got)
		}
	}
}

// TestNewChartPartWithCachesIsValid makes each chart kind as a save of the
// library does: a new part, then the cached values of the series.
func TestNewChartPartWithCachesIsValid(t *testing.T) {
	text := "Sales"
	for _, kind := range []string{ChartTypeColumn, ChartTypeBar, ChartTypeLine, ChartTypePie, ChartTypeScatter} {
		for _, numericCategories := range []bool{false, true} {
			p, err := NewChartPart(ChartDef{Type: kind, Title: "T", XAxisTitle: "X", YAxisTitle: "Y", LegendPos: "b", Series: []ChartSeriesDef{{
				NameRef:    "S!$B$1",
				Categories: ChartDataRef{Formula: "S!$A$2:$A$4"},
				Values:     ChartDataRef{Formula: "S!$B$2:$B$4"},
			}}}, true)
			if err != nil {
				t.Fatalf("NewChartPart(%s): %v", kind, err)
			}
			cache := ChartSeriesCache{
				Name:       &text,
				Categories: &ChartCache{Numeric: numericCategories, Count: 3, Points: []ChartPoint{{Index: 0, Value: "1"}, {Index: 1, Value: "2"}}},
				Values:     &ChartCache{Numeric: true, Count: 3, Points: []ChartPoint{{Index: 0, Value: "10"}, {Index: 2, Value: "30"}}},
			}
			if err := p.SetSeriesCache(0, cache); err != nil {
				t.Fatal(err)
			}
			p.FillPieSliceColors()
			def := reparsed(t, kind, p)
			sd := def.Series[0]
			if sd.NameCache == nil || *sd.NameCache != text {
				t.Errorf("%s: name cache = %v", kind, sd.NameCache)
			}
			if sd.Categories.Cache == nil || sd.Categories.Cache.Numeric != numericCategories || len(sd.Categories.Cache.Points) != 2 {
				t.Errorf("%s: categories cache = %+v, want numeric %v with 2 points", kind, sd.Categories.Cache, numericCategories)
			}
			if sd.Values.Cache == nil || !sd.Values.Cache.Numeric || sd.Values.Cache.Count != 3 {
				t.Errorf("%s: values cache = %+v", kind, sd.Values.Cache)
			}
			if got := string(p.Bytes()); !strings.Contains(got, `<c:date1904 val="1"/>`) {
				t.Errorf("%s: the part does not have the 1904 date system", kind)
			}
		}
	}
}
