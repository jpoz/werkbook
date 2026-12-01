package ooxml

import (
	"errors"
	"strings"
	"testing"
)

func chartAnchorFixture() ([]OpaqueRel, []OpaqueEntry) {
	frame := func(rid string) string {
		return `<xdr:graphicFrame macro=""><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>` +
			`<a:graphic><a:graphicData><c:chart r:id="` + rid + `"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/>`
	}
	drawing := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` + "\n" +
		`<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" ` +
		`xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ` +
		`xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ` +
		`xmlns:r="` + NSOfficeDocument + `">` +
		`<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>1</xdr:col><xdr:colOff>9525</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>19050</xdr:rowOff></xdr:from>` +
		`<xdr:to><xdr:col>8</xdr:col><xdr:colOff>304800</xdr:colOff><xdr:row>16</xdr:row><xdr:rowOff>76200</xdr:rowOff></xdr:to>` + frame("rId1") + `</xdr:twoCellAnchor>` +
		`<xdr:oneCellAnchor><xdr:from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>` +
		`<xdr:ext cx="4572000" cy="2743200"/>` + frame("rId2") + `</xdr:oneCellAnchor>` +
		`<xdr:absoluteAnchor><xdr:pos x="100" y="200"/><xdr:ext cx="300" cy="400"/>` + frame("rId3") + `</xdr:absoluteAnchor>` +
		`<xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:row>0</xdr:row></xdr:from>` +
		`<xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>` + frame("rId4") + `</xdr:twoCellAnchor>` +
		`</xdr:wsDr>`
	var rels strings.Builder
	rels.WriteString(`<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`)
	entries := []OpaqueEntry{{Path: "xl/drawings/drawing1.xml", Data: []byte(drawing)}, {}}
	for _, n := range []string{"1", "2", "3", "4"} {
		rels.WriteString(`<Relationship Id="rId` + n + `" Type="x" Target="../charts/chart` + n + `.xml"/>`)
		entries = append(entries, OpaqueEntry{Path: "xl/charts/chart" + n + ".xml", Data: []byte("<c:chartSpace/>")})
	}
	rels.WriteString(`</Relationships>`)
	entries[1] = OpaqueEntry{Path: "xl/drawings/_rels/drawing1.xml.rels", Data: []byte(rels.String())}
	sheetRels := []OpaqueRel{{ID: "rId1", Type: RelTypeDrawing, Target: "../drawings/drawing1.xml"}}
	return sheetRels, entries
}

func TestSetSheetChartAnchor(t *testing.T) {
	rels, entries := chartAnchorFixture()
	source := entryPaths(entries)
	drawing := source["xl/drawings/drawing1.xml"]
	place := SheetChartAnchor{
		From:   ChartAnchorCell{Col: 3, Row: 5},
		To:     ChartAnchorCell{Col: 9, ColOff: 123, Row: 20, RowOff: 456},
		Width:  1905000,
		Height: 952500,
	}

	// A two-cell anchor takes the two cells, and not the size.
	out, err := SetSheetChartAnchor(rels, entries, 0, place)
	if err != nil {
		t.Fatalf("SetSheetChartAnchor(0): %v", err)
	}
	want := strings.Replace(drawing,
		`<xdr:from><xdr:col>1</xdr:col><xdr:colOff>9525</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>19050</xdr:rowOff></xdr:from>`+
			`<xdr:to><xdr:col>8</xdr:col><xdr:colOff>304800</xdr:colOff><xdr:row>16</xdr:row><xdr:rowOff>76200</xdr:rowOff></xdr:to>`,
		`<xdr:from><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>`+
			`<xdr:to><xdr:col>9</xdr:col><xdr:colOff>123</xdr:colOff><xdr:row>20</xdr:row><xdr:rowOff>456</xdr:rowOff></xdr:to>`, 1)
	if got := entryPaths(out)["xl/drawings/drawing1.xml"]; got != want {
		t.Errorf("drawing after the change of the two-cell anchor:\n got %s\nwant %s", got, want)
	}
	if refs := SheetChartRefs(rels, out); refs[0].Anchor.Col != 3 || refs[0].Anchor.Row != 5 || refs[0].Anchor.ColOff != 0 ||
		refs[0].Anchor.To == nil || *refs[0].Anchor.To != place.To {
		t.Errorf("anchor of chart 1 after the change = %+v", refs[0].Anchor)
	}

	// A one-cell anchor takes the first cell and the size.
	out, err = SetSheetChartAnchor(rels, entries, 1, place)
	if err != nil {
		t.Fatalf("SetSheetChartAnchor(1): %v", err)
	}
	want = strings.Replace(drawing,
		`<xdr:from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="4572000" cy="2743200"/>`,
		`<xdr:from><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="1905000" cy="952500"/>`, 1)
	if got := entryPaths(out)["xl/drawings/drawing1.xml"]; got != want {
		t.Errorf("drawing after the change of the one-cell anchor:\n got %s\nwant %s", got, want)
	}

	// The anchors that the function cannot change give an error.
	if _, err := SetSheetChartAnchor(rels, entries, 2, place); !errors.Is(err, ErrChartAnchorFixed) {
		t.Errorf("SetSheetChartAnchor of an absolute anchor: error = %v, want ErrChartAnchorFixed", err)
	}
	if _, err := SetSheetChartAnchor(rels, entries, 3, place); err == nil {
		t.Error("SetSheetChartAnchor of an anchor with no <colOff>: no error")
	}
	if _, err := SetSheetChartAnchor(rels, entries, 4, place); !errors.Is(err, ErrNoSheetChart) {
		t.Errorf("SetSheetChartAnchor(4) error = %v, want ErrNoSheetChart", err)
	}

	// The input entries are as they were after each call.
	if got := entryPaths(entries); len(got) != len(source) {
		t.Fatalf("input entries after the calls: %d, want %d", len(got), len(source))
	} else {
		for p, data := range source {
			if got[p] != data {
				t.Errorf("input entry %s changed", p)
			}
		}
	}
}
