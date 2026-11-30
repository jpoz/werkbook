package ooxml

import (
	"reflect"
	"testing"
)

// A drawing as Excel writes it: a two-cell anchor, a picture next to the
// chart, and a chart part with settings that the reader does not model.
func TestParseSheetChartsExcelShapes(t *testing.T) {
	const drawing = `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:pic/><xdr:clientData/></xdr:twoCellAnchor>
<xdr:twoCellAnchor>
  <xdr:from><xdr:col>3</xdr:col><xdr:colOff>19050</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>9525</xdr:rowOff></xdr:from>
  <xdr:to><xdr:col>10</xdr:col><xdr:colOff>28575</xdr:colOff><xdr:row>20</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
  <xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>
  <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId7"/></a:graphicData></a:graphic></xdr:graphicFrame>
  <xdr:clientData/>
</xdr:twoCellAnchor>
<xdr:absoluteAnchor><xdr:pos x="95250" y="190500"/><xdr:ext cx="952500" cy="476250"/>
  <xdr:graphicFrame><a:graphic><a:graphicData><chart xmlns="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:rel="http://schemas.openxmlformats.org/officeDocument/2006/relationships" rel:id="rId8"/></a:graphicData></a:graphic></xdr:graphicFrame>
</xdr:absoluteAnchor>
<xdr:oneCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="1" cy="1"/>
  <xdr:graphicFrame><a:graphic><a:graphicData><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdMissing"/></a:graphicData></a:graphic></xdr:graphicFrame>
</xdr:oneCellAnchor>
</xdr:wsDr>`
	const rels = `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId7" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart5.xml"/>
<Relationship Id="rId8" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="/xl/charts/chart6.xml"/>
</Relationships>`
	// A combination chart: bars and a line, a title in two paragraphs, a
	// date axis, a category cache with a date format, and a multi-level
	// category reference.
	const combo = `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
<c:chart>
<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>Sales </a:t></a:r><a:r><a:t>2024</a:t></a:r></a:p><a:p><a:r><a:t>by month</a:t></a:r></a:p></c:rich></c:tx></c:title>
<c:plotArea><c:layout/>
<c:barChart><c:barDir val="bar"/><c:grouping val="stacked"/>
  <c:ser><c:idx val="0"/><c:order val="0"/>
    <c:tx><c:strRef><c:f>Data!$B$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Units</c:v></c:pt></c:strCache></c:strRef></c:tx>
    <c:cat><c:numRef><c:f>Data!$A$2:$A$4</c:f><c:numCache><c:formatCode>m/d/yyyy</c:formatCode><c:ptCount val="3"/><c:pt idx="0"><c:v>45292</c:v></c:pt><c:pt idx="2"><c:v>45352</c:v></c:pt></c:numCache></c:numRef></c:cat>
    <c:val><c:numRef><c:f>Data!$B$2:$B$4</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="3"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2.5</c:v></c:pt></c:numCache></c:numRef></c:val>
  </c:ser>
  <c:axId val="1"/><c:axId val="2"/>
</c:barChart>
<c:lineChart>
  <c:ser><c:tx><c:v>Target</c:v></c:tx>
    <c:cat><c:multiLvlStrRef><c:f>Data!$A$2:$B$4</c:f><c:multiLvlStrCache><c:ptCount val="3"/></c:multiLvlStrCache></c:multiLvlStrRef></c:cat>
    <c:val><c:numLit><c:ptCount val="2"/><c:pt idx="0"><c:v>7</c:v></c:pt><c:pt idx="1"><c:v>8</c:v></c:pt></c:numLit></c:val>
  </c:ser>
</c:lineChart>
<c:dateAx><c:axId val="1"/><c:title><c:tx><c:strRef><c:f>Data!$A$1</c:f><c:strCache><c:pt idx="0"><c:v>Month</c:v></c:pt></c:strCache></c:strRef></c:tx></c:title></c:dateAx>
<c:valAx><c:axId val="2"/><c:axPos val="b"/><c:title><c:tx><c:rich><a:p><a:r><a:t>Units</a:t></a:r></a:p></c:rich></c:tx></c:title></c:valAx>
</c:plotArea>
<c:legend><c:legendPos val="tr"/></c:legend>
</c:chart></c:chartSpace>`
	// No namespace prefixes, a scatter chart, no legend, and a chart kind
	// that the writer does not make comes second in another test.
	const scatter = `<chartSpace xmlns="http://schemas.openxmlformats.org/drawingml/2006/chart"><chart><plotArea>
<scatterChart><ser><xVal><numRef><f>S!$A$1:$A$2</f></numRef></xVal><yVal><numRef><f>S!$B$1:$B$2</f></numRef></yVal></ser></scatterChart>
<valAx><axPos val="l"/><title><tx><rich><p xmlns="http://schemas.openxmlformats.org/drawingml/2006/main"><r><t>Y</t></r></p></rich></tx></title></valAx>
<valAx><axPos val="b"/><title><tx><rich><p xmlns="http://schemas.openxmlformats.org/drawingml/2006/main"><r><t>X</t></r></p></rich></tx></title></valAx>
</plotArea></chart></chartSpace>`

	sheetRels := []OpaqueRel{
		{ID: "rId1", Type: NSOfficeDocument + "/vmlDrawing", Target: "../drawings/vmlDrawing1.vml"},
		{ID: "rId2", Type: RelTypeDrawing, Target: "../drawings/drawing3.xml"},
	}
	entries := []OpaqueEntry{
		{Path: "xl/drawings/drawing3.xml", Data: []byte(drawing)},
		{Path: "xl/drawings/_rels/drawing3.xml.rels", Data: []byte(rels)},
		{Path: "xl/charts/chart5.xml", Data: []byte(combo)},
		{Path: "xl/charts/chart6.xml", Data: []byte(scatter)},
	}
	units := "Units"
	want := []ChartDef{
		{
			Type: ChartTypeBar, Title: "Sales 2024\nby month", XAxisTitle: "Month", YAxisTitle: "Units", LegendPos: "r",
			Col: 3, Row: 5, ColOff: 19050, RowOff: 9525,
			To: &ChartAnchorCell{Col: 10, Row: 20, ColOff: 28575},
			Series: []ChartSeriesDef{
				{
					NameRef: "Data!$B$1", NameCache: &units,
					Categories: ChartDataRef{Formula: "Data!$A$2:$A$4", Cache: &ChartCache{
						Numeric: true, FormatCode: "m/d/yyyy", Count: 3,
						Points: []ChartPoint{{Index: 0, Value: "45292"}, {Index: 2, Value: "45352"}},
					}},
					Values: ChartDataRef{Formula: "Data!$B$2:$B$4", Cache: &ChartCache{
						Numeric: true, FormatCode: "General", Count: 3,
						Points: []ChartPoint{{Index: 0, Value: "1"}, {Index: 1, Value: "2.5"}},
					}},
				},
				{
					Name:       "Target",
					Categories: ChartDataRef{Formula: "Data!$A$2:$B$4"},
					Values: ChartDataRef{Cache: &ChartCache{
						Numeric: true, Count: 2, Points: []ChartPoint{{Index: 0, Value: "7"}, {Index: 1, Value: "8"}},
					}},
				},
			},
		},
		{
			Type: ChartTypeScatter, XAxisTitle: "X", YAxisTitle: "Y",
			ColOff: 95250, RowOff: 190500, Width: 952500, Height: 476250,
			Series: []ChartSeriesDef{{
				Categories: ChartDataRef{Formula: "S!$A$1:$A$2"},
				Values:     ChartDataRef{Formula: "S!$B$1:$B$2"},
			}},
		},
	}
	got := ParseSheetCharts(sheetRels, entries)
	if !reflect.DeepEqual(got, want) {
		t.Fatalf("ParseSheetCharts:\n got %+v\nwant %+v", got, want)
	}
}

func TestParseSheetChartsKindsAndBadParts(t *testing.T) {
	chartOf := func(group string) string {
		return `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea>` + group + `</c:plotArea></c:chart></c:chartSpace>`
	}
	drawingOf := func(rid string) string {
		return `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:oneCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:row>2</xdr:row></xdr:from><xdr:ext cx="9525" cy="19050"/><xdr:graphicFrame><a:graphic><a:graphicData><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="` + rid + `"/></a:graphicData></a:graphic></xdr:graphicFrame></xdr:oneCellAnchor></xdr:wsDr>`
	}
	const rels = `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Target="../charts/chart1.xml"/></Relationships>`
	sheetRels := []OpaqueRel{{ID: "rId1", Type: RelTypeDrawingStrict, Target: "../drawings/drawing1.xml"}}

	tests := []struct {
		name     string
		chart    string
		wantType string // "" = no chart
	}{
		{name: "column", chart: chartOf(`<c:barChart><c:barDir val="col"/></c:barChart>`), wantType: ChartTypeColumn},
		{name: "bar with no direction", chart: chartOf(`<c:bar3DChart/>`), wantType: ChartTypeColumn},
		{name: "line", chart: chartOf(`<c:line3DChart/>`), wantType: ChartTypeLine},
		{name: "doughnut", chart: chartOf(`<c:doughnutChart/>`), wantType: ChartTypePie},
		{name: "area", chart: chartOf(`<c:area3DChart/>`), wantType: "area"},
		{name: "radar", chart: chartOf(`<c:radarChart/>`), wantType: "radar"},
		{name: "no chart group", chart: chartOf(`<c:layout/>`)},
		{name: "no plot area", chart: `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart/></c:chartSpace>`},
		{name: "not well-formed", chart: `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:barChart/>`},
		{name: "empty part", chart: ""},
	}
	for _, tt := range tests {
		t.Run(tt.name, func(t *testing.T) {
			got := ParseSheetCharts(sheetRels, []OpaqueEntry{
				{Path: "xl/drawings/drawing1.xml", Data: []byte(drawingOf("rId1"))},
				{Path: "xl/drawings/_rels/drawing1.xml.rels", Data: []byte(rels)},
				{Path: "xl/charts/chart1.xml", Data: []byte(tt.chart)},
			})
			if tt.wantType == "" {
				if len(got) != 0 {
					t.Fatalf("got %+v, want no chart", got)
				}
				return
			}
			want := []ChartDef{{Type: tt.wantType, Col: 1, Row: 2, Width: 9525, Height: 19050}}
			if !reflect.DeepEqual(got, want) {
				t.Fatalf("got %+v, want %+v", got, want)
			}
		})
	}

	// Parts that are not in the package, and a drawing that is not XML.
	for name, entries := range map[string][]OpaqueEntry{
		"no parts":       nil,
		"no rels part":   {{Path: "xl/drawings/drawing1.xml", Data: []byte(drawingOf("rId1"))}},
		"broken drawing": {{Path: "xl/drawings/drawing1.xml", Data: []byte("<xdr:wsDr")}},
	} {
		if got := ParseSheetCharts(sheetRels, entries); len(got) != 0 {
			t.Errorf("%s: got %+v, want no chart", name, got)
		}
	}
}
