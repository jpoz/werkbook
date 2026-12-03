package ooxml

import (
	"bytes"
	"errors"
	"strings"
	"testing"
)

func TestAddSheetChartsAppendsToExistingDrawing(t *testing.T) {
	part1, err := NewChartPart(ChartDef{
		Type:   ChartTypeColumn,
		Title:  "First",
		Series: []ChartSeriesDef{{Values: ChartDataRef{Formula: "Sheet1!$B$2:$B$4"}}},
	}, false)
	if err != nil {
		t.Fatal(err)
	}
	part2, err := NewChartPart(ChartDef{
		Type:   ChartTypeLine,
		Title:  "Second",
		Series: []ChartSeriesDef{{Values: ChartDataRef{Formula: "Sheet1!$C$2:$C$4"}}},
	}, false)
	if err != nil {
		t.Fatal(err)
	}

	existingAnchor := `<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>10</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>15</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="5" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="` + NSDrawingChart + `"><c:chart xmlns:c="` + NSDrawingChart + `" xmlns:r="` + NSOfficeDocument + `" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`
	drawingXML := xmlHeader + `<xdr:wsDr xmlns:xdr="` + NSSpreadsheetDrawing + `" xmlns:a="` + NSDrawingMain + `">` + existingAnchor + `</xdr:wsDr>`
	drawingRels := xmlHeader + `<Relationships xmlns="` + NSRelationships + `"><Relationship Id="rId1" Type="` + RelTypeChart + `" Target="../charts/chart1.xml"/></Relationships>`

	rels := []OpaqueRel{{ID: "rId1", Type: RelTypeDrawing, Target: "../drawings/drawing1.xml"}}
	entries := []OpaqueEntry{
		{Path: "xl/drawings/drawing1.xml", ContentType: contentTypeDrawing, Data: []byte(drawingXML)},
		{Path: "xl/drawings/_rels/drawing1.xml.rels", Data: []byte(drawingRels)},
		{Path: "xl/charts/chart1.xml", ContentType: contentTypeChart, Data: part1.Bytes()},
	}
	if !CanAddSheetChart(rels, entries) {
		t.Fatal("CanAddSheetChart = false, want true")
	}

	origDrawing := append([]byte(nil), entries[0].Data...)
	updated, err := AddSheetCharts(rels, entries, []ChartDef{{
		XML:    part2.Bytes(),
		Col:    1,
		Row:    10,
		Width:  480 * 9525,
		Height: 288 * 9525,
	}}, false)
	if err != nil {
		t.Fatalf("AddSheetCharts: %v", err)
	}
	// Input slice must not change.
	if !bytes.Equal(entries[0].Data, origDrawing) {
		t.Fatal("AddSheetCharts modified the input drawing entry")
	}

	// Existing anchor bytes stay verbatim.
	var gotDrawing string
	var gotChart2 OpaqueEntry
	for _, e := range updated {
		switch e.Path {
		case "xl/drawings/drawing1.xml":
			gotDrawing = string(e.Data)
		case "xl/charts/chart2.xml":
			gotChart2 = e
		}
	}
	if !strings.Contains(gotDrawing, existingAnchor) {
		t.Errorf("existing anchor was altered:\n%s", gotDrawing)
	}
	if !strings.Contains(gotDrawing, `id="6"`) {
		t.Errorf("new chart shape id should be 6 (max+1):\n%s", gotDrawing)
	}
	if gotChart2.ContentType != contentTypeChart || !bytes.Equal(gotChart2.Data, part2.Bytes()) {
		t.Errorf("chart2 entry = %q (len %d), want contentTypeChart", gotChart2.ContentType, len(gotChart2.Data))
	}

	// Both charts parse back in order.
	parsed := ParseSheetCharts(rels, updated)
	if len(parsed) != 2 {
		t.Fatalf("ParseSheetCharts count = %d, want 2", len(parsed))
	}
	if parsed[0].Title != "First" || parsed[1].Title != "Second" {
		t.Errorf("titles = %q, %q; want First, Second", parsed[0].Title, parsed[1].Title)
	}
	if parsed[1].Col != 1 || parsed[1].Row != 10 || parsed[1].Width != 480*9525 || parsed[1].Height != 288*9525 {
		t.Errorf("parsed[1] anchor = (%d,%d) %dx%d", parsed[1].Col, parsed[1].Row, parsed[1].Width, parsed[1].Height)
	}
}

func TestAddSheetChartsDefaultNamespaceAndNoRels(t *testing.T) {
	part, err := NewChartPart(ChartDef{
		Type:   ChartTypePie,
		Title:  "Share",
		Series: []ChartSeriesDef{{Values: ChartDataRef{Formula: "Sheet1!$B$2:$B$4"}}},
	}, false)
	if err != nil {
		t.Fatal(err)
	}
	// Drawing using default namespace, no xmlns:a on root, and no .rels part yet.
	drawingXML := xmlHeader + `<wsDr xmlns="` + NSSpreadsheetDrawing + `"><oneCellAnchor><from><col>0</col><colOff>0</colOff><row>0</row><rowOff>0</rowOff></from><ext cx="100" cy="100"/><sp/><clientData/></oneCellAnchor></wsDr>`
	rels := []OpaqueRel{{ID: "rId1", Type: RelTypeDrawing, Target: "../drawings/drawing1.xml"}}
	entries := []OpaqueEntry{
		{Path: "xl/drawings/drawing1.xml", ContentType: contentTypeDrawing, Data: []byte(drawingXML)},
	}

	updated, err := AddSheetCharts(rels, entries, []ChartDef{{
		XML:    part.Bytes(),
		Col:    3,
		Row:    2,
		Width:  300 * 9525,
		Height: 200 * 9525,
	}}, false)
	if err != nil {
		t.Fatalf("AddSheetCharts: %v", err)
	}

	parsed := ParseSheetCharts(rels, updated)
	if len(parsed) != 1 || parsed[0].Title != "Share" || parsed[0].Type != ChartTypePie {
		t.Fatalf("ParseSheetCharts = %+v", parsed)
	}
	// Verify xmlns:a was declared on the appended oneCellAnchor and unprefixed wsDr tags were used.
	for _, e := range updated {
		if e.Path == "xl/drawings/drawing1.xml" {
			s := string(e.Data)
			if !strings.Contains(s, `<oneCellAnchor xmlns:a="`+NSDrawingMain+`">`) {
				t.Errorf("expected unprefixed oneCellAnchor with xmlns:a declaration:\n%s", s)
			}
		}
	}
}

func TestAddSheetChartsMissingDrawing(t *testing.T) {
	rels := []OpaqueRel{{ID: "rId1", Type: RelTypeDrawing, Target: "../drawings/drawing1.xml"}}
	if CanAddSheetChart(rels, nil) {
		t.Fatal("CanAddSheetChart = true for missing drawing")
	}
	_, err := AddSheetCharts(rels, nil, []ChartDef{{Col: 0, Row: 0, Width: 100, Height: 100}}, false)
	if !errors.Is(err, ErrNoSheetDrawing) {
		t.Fatalf("AddSheetCharts error = %v, want ErrNoSheetDrawing", err)
	}
}
