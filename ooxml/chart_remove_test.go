package ooxml

import (
	"errors"
	"strings"
	"testing"
)

func chartRemoveFixture() ([]OpaqueRel, []OpaqueEntry) {
	frame := func(rid string) string {
		return `<xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:row>0</xdr:row></xdr:from>` +
			`<xdr:graphicFrame><a:graphic><a:graphicData><c:chart r:id="` + rid + `"/></a:graphicData></a:graphic></xdr:graphicFrame>` +
			`<xdr:clientData/></xdr:twoCellAnchor>`
	}
	drawing := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` + "\n" +
		`<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" ` +
		`xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ` +
		`xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ` +
		`xmlns:r="` + NSOfficeDocument + `">` +
		frame("rId1") + frame("rId1") + frame("rId2") +
		`<xdr:oneCellAnchor><xdr:pic><xdr:blipFill><a:blip r:embed="rId3"/></xdr:blipFill></xdr:pic><xdr:clientData/></xdr:oneCellAnchor>` +
		`</xdr:wsDr>`
	rels := func(targets ...string) string {
		var b strings.Builder
		b.WriteString(`<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`)
		for i, t := range targets {
			b.WriteString(`<Relationship Id="rId` + string(rune('1'+i)) + `" Type="x" Target="` + t + `"/>`)
		}
		b.WriteString(`</Relationships>`)
		return b.String()
	}
	entries := []OpaqueEntry{
		{Path: "xl/drawings/drawing1.xml", Data: []byte(drawing)},
		{Path: "xl/drawings/_rels/drawing1.xml.rels", Data: []byte(rels("../charts/chart1.xml", "../charts/chart2.xml", "../media/image1.png"))},
		{Path: "xl/charts/chart1.xml", Data: []byte("<c:chartSpace/>")},
		{Path: "xl/charts/_rels/chart1.xml.rels", Data: []byte(rels("style1.xml", "colors1.xml", "../media/image1.png"))},
		{Path: "xl/charts/style1.xml", Data: []byte("<cs:chartStyle/>")},
		{Path: "xl/charts/colors1.xml", Data: []byte("<cs:colorStyle/>")},
		{Path: "xl/charts/chart2.xml", Data: []byte("<c:chartSpace/>")},
		{Path: "xl/charts/_rels/chart2.xml.rels", Data: []byte(rels("style2.xml"))},
		{Path: "xl/charts/style2.xml", Data: []byte("<cs:chartStyle/>")},
		{Path: "xl/media/image1.png", Data: []byte("png")},
	}
	sheetRels := []OpaqueRel{{ID: "rId1", Type: RelTypeDrawing, Target: "../drawings/drawing1.xml"}}
	return sheetRels, entries
}

func entryPaths(entries []OpaqueEntry) map[string]string {
	out := make(map[string]string, len(entries))
	for _, e := range entries {
		out[e.Path] = string(e.Data)
	}
	return out
}

func TestRemoveSheetChart(t *testing.T) {
	rels, entries := chartRemoveFixture()
	source := entryPaths(entries)

	if refs := SheetChartRefs(rels, entries); len(refs) != 3 || refs[0].DrawingPath != "xl/drawings/drawing1.xml" {
		t.Fatalf("SheetChartRefs = %+v, want 3 charts of drawing1.xml", refs)
	}
	if _, err := RemoveSheetChart(rels, entries, 3); !errors.Is(err, ErrNoSheetChart) {
		t.Fatalf("RemoveSheetChart(3) error = %v, want ErrNoSheetChart", err)
	}

	// The first anchor of chart1: the second anchor still shows chart1, so
	// the relationship and the parts of chart1 stay.
	out, err := RemoveSheetChart(rels, entries, 0)
	if err != nil {
		t.Fatal(err)
	}
	if got := entryPaths(entries); len(got) != len(source) || got["xl/drawings/drawing1.xml"] != source["xl/drawings/drawing1.xml"] {
		t.Fatal("RemoveSheetChart changed its input")
	}
	parts := entryPaths(out)
	if refs := SheetChartRefs(rels, out); len(refs) != 2 || refs[0].Path != "xl/charts/chart1.xml" || refs[1].Path != "xl/charts/chart2.xml" {
		t.Fatalf("SheetChartRefs after one removal = %+v", refs)
	}
	if len(parts) != len(source) || !strings.Contains(parts["xl/drawings/_rels/drawing1.xml.rels"], `Id="rId1"`) {
		t.Fatalf("parts after the removal of a shared anchor = %v", parts)
	}
	if strings.Count(parts["xl/drawings/drawing1.xml"], "<xdr:twoCellAnchor>") != 2 {
		t.Fatalf("drawing after one removal:\n%s", parts["xl/drawings/drawing1.xml"])
	}

	// The second anchor of chart1: chart1, its relationships, its style and
	// its colours go. The image stays: the drawing refers to it too.
	out, err = RemoveSheetChart(rels, out, 0)
	if err != nil {
		t.Fatal(err)
	}
	parts = entryPaths(out)
	for _, gone := range []string{"xl/charts/chart1.xml", "xl/charts/_rels/chart1.xml.rels", "xl/charts/style1.xml", "xl/charts/colors1.xml"} {
		if _, ok := parts[gone]; ok {
			t.Errorf("%s is in the entries after the removal of chart1", gone)
		}
	}
	for _, kept := range []string{"xl/charts/chart2.xml", "xl/charts/style2.xml", "xl/media/image1.png", "xl/drawings/drawing1.xml"} {
		if _, ok := parts[kept]; !ok {
			t.Errorf("%s is not in the entries after the removal of chart1", kept)
		}
	}
	drawingRels := parts["xl/drawings/_rels/drawing1.xml.rels"]
	if strings.Contains(drawingRels, `Id="rId1"`) || !strings.Contains(drawingRels, `Id="rId2"`) || !strings.Contains(drawingRels, `Id="rId3"`) {
		t.Errorf("drawing relationships after the removal of chart1:\n%s", drawingRels)
	}
	if _, err := parseXMLDoc([]byte(parts["xl/drawings/drawing1.xml"])); err != nil {
		t.Errorf("drawing is not well-formed: %v", err)
	}
	if refs := SheetChartRefs(rels, out); len(refs) != 1 || refs[0].Path != "xl/charts/chart2.xml" {
		t.Fatalf("SheetChartRefs after the removal of chart1 = %+v", refs)
	}
}

func TestRelsSourceDir(t *testing.T) {
	for in, want := range map[string]string{
		"_rels/.rels":                         "",
		"xl/_rels/workbook.xml.rels":          "xl",
		"xl/drawings/_rels/drawing1.xml.rels": "xl/drawings",
	} {
		if got, ok := relsSourceDir(in); !ok || got != want {
			t.Errorf("relsSourceDir(%q) = %q, %v; want %q", in, got, ok, want)
		}
	}
	if _, ok := relsSourceDir("xl/charts/chart1.xml"); ok {
		t.Error("relsSourceDir of a part that is not a relationships part: ok")
	}
}
