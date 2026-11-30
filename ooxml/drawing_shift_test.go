package ooxml

import (
	"strconv"
	"strings"
	"testing"
)

func TestShiftDrawingAnchors(t *testing.T) {
	marker := func(tag string, col, row int) string {
		return `<xdr:` + tag + `><xdr:col>` + itoa(col) + `</xdr:col><xdr:colOff>7</xdr:colOff>` +
			`<xdr:row>` + itoa(row) + `</xdr:row><xdr:rowOff>9</xdr:rowOff></xdr:` + tag + `>`
	}
	two := func(editAs string) string {
		attr := ""
		if editAs != "" {
			attr = ` editAs="` + editAs + `"`
		}
		return `<xdr:twoCellAnchor` + attr + `>` + marker("from", 1, 2) + marker("to", 3, 6) + `<xdr:clientData/></xdr:twoCellAnchor>`
	}
	drawing := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` + "\n" +
		`<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">` +
		two("") + two("twoCell") + two("oneCell") + two("absolute") +
		`<xdr:oneCellAnchor>` + marker("from", 1, 2) + `<xdr:ext cx="1" cy="1"/><xdr:clientData/></xdr:oneCellAnchor>` +
		`<xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="1" cy="1"/><xdr:clientData/></xdr:absoluteAnchor>` +
		`</xdr:wsDr>`

	// An insert of 10 rows at 0-based row 4: below the top of the anchors
	// and above their bottom. The end flag is checked too.
	var ends []bool
	move := func(index int, offset int64, end bool) (int, int64) {
		ends = append(ends, end)
		if index >= 4 {
			return index + 10, offset
		}
		return index, offset
	}
	out, changed, err := ShiftDrawingAnchors([]byte(drawing), false, move)
	if err != nil || !changed {
		t.Fatalf("ShiftDrawingAnchors = changed %v, error %v", changed, err)
	}
	doc, err := parseXMLDoc(out)
	if err != nil {
		t.Fatal(err)
	}
	rows := func(a *xmlNode) string {
		var parts []string
		for _, m := range []string{"from", "to"} {
			if n := a.child(m); n != nil {
				parts = append(parts, n.child("row").content()+"/"+n.child("rowOff").content()+"/"+n.child("col").content())
			}
		}
		return strings.Join(parts, " ")
	}
	anchors := doc.root.elements()
	for i, want := range []string{
		"2/9/1 16/9/3", // twoCell: the bottom moves, the anchor grows
		"2/9/1 16/9/3",
		"2/9/1 6/9/3", // oneCell: the top does not move, so nothing does
		"2/9/1 6/9/3", // absolute
		"2/9/1",
	} {
		if got := rows(anchors[i]); got != want {
			t.Errorf("anchor %d (%s) = %s, want %s", i, anchors[i].local, got, want)
		}
	}
	if want := []bool{false, true, false, true, false, false}; strings.Join(boolStrings(ends), ",") != strings.Join(boolStrings(want), ",") {
		t.Errorf("end flags = %v, want %v", ends, want)
	}

	// A move of all rows: a oneCell anchor keeps its size.
	out, _, err = ShiftDrawingAnchors([]byte(drawing), false, func(i int, o int64, _ bool) (int, int64) { return i + 3, o })
	if err != nil {
		t.Fatal(err)
	}
	doc, _ = parseXMLDoc(out)
	if got := rows(doc.root.elements()[2]); got != "5/9/1 9/9/3" {
		t.Errorf("oneCell anchor after a move of 3 rows = %s, want 5/9/1 9/9/3", got)
	}
	if got := rows(doc.root.elements()[3]); got != "2/9/1 6/9/3" {
		t.Errorf("absolute anchor after a move of 3 rows = %s", got)
	}

	// The columns: only the col markers change.
	out, _, err = ShiftDrawingAnchors([]byte(drawing), true, func(i int, o int64, _ bool) (int, int64) { return i + 1, 0 })
	if err != nil {
		t.Fatal(err)
	}
	doc, _ = parseXMLDoc(out)
	if got := rows(doc.root.elements()[0]); got != "2/9/2 6/9/4" {
		t.Errorf("anchor after a column move = %s, want 2/9/2 6/9/4", got)
	}
	if !strings.Contains(string(out), `<xdr:colOff>0</xdr:colOff>`) || !strings.Contains(string(out), `<xdr:rowOff>9</xdr:rowOff>`) {
		t.Errorf("offsets after a column move:\n%s", out)
	}

	// No move: the input bytes come back.
	same, changed, err := ShiftDrawingAnchors([]byte(drawing), false, func(i int, o int64, _ bool) (int, int64) { return i, o })
	if err != nil || changed || string(same) != drawing {
		t.Errorf("ShiftDrawingAnchors with no move: changed %v, error %v", changed, err)
	}
}

func itoa(n int) string { return strconv.Itoa(n) }

func boolStrings(in []bool) []string {
	out := make([]string, len(in))
	for i, b := range in {
		if b {
			out[i] = "t"
		} else {
			out[i] = "f"
		}
	}
	return out
}

func TestSheetDrawingPaths(t *testing.T) {
	rels := []OpaqueRel{
		{ID: "rId1", Type: RelTypeDrawing, Target: "../drawings/drawing2.xml"},
		{ID: "rId2", Type: RelTypeDrawing, Target: "/xl/drawings/drawing3.xml"},
		{ID: "rId3", Type: RelTypeDrawing, Target: "http://x/d.xml", TargetMode: "External"},
		{ID: "rId4", Type: "http://x/vmlDrawing", Target: "../drawings/vmlDrawing1.vml"},
	}
	got := strings.Join(SheetDrawingPaths(rels), ",")
	if want := "xl/drawings/drawing2.xml,xl/drawings/drawing3.xml"; got != want {
		t.Errorf("SheetDrawingPaths = %s, want %s", got, want)
	}
}
