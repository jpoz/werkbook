package werkbook_test

import (
	"archive/zip"
	"bytes"
	"encoding/xml"
	"errors"
	"io"
	"path/filepath"
	"reflect"
	"strings"
	"testing"

	"github.com/jpoz/werkbook"
	"github.com/jpoz/werkbook/ooxml"
)

// chartFixture returns a workbook with a small table of data on Sheet1:
// months in A2:A4, two number columns in B2:C4 and headers in row 1.
func chartFixture(t *testing.T) (*werkbook.File, *werkbook.Sheet) {
	t.Helper()
	f := werkbook.New()
	s := f.Sheet("Sheet1")
	rows := [][]any{
		{"Month", "Sales", "Cost"},
		{"Jan", 10, 4},
		{"Feb", 20, 8.5},
		{"Mar", 30, 12},
	}
	for r, row := range rows {
		for c, v := range row {
			cell, err := werkbook.CoordinatesToCellName(c+1, r+1)
			if err != nil {
				t.Fatal(err)
			}
			if err := s.SetValue(cell, v); err != nil {
				t.Fatalf("SetValue(%s): %v", cell, err)
			}
		}
	}
	return f, s
}

func saveChartFile(t *testing.T, f *werkbook.File) string {
	t.Helper()
	path := filepath.Join(t.TempDir(), "chart.xlsx")
	if err := f.SaveAs(path); err != nil {
		t.Fatalf("SaveAs: %v", err)
	}
	return path
}

// requireWellFormed fails the test if data is not well-formed XML.
func requireWellFormed(t *testing.T, name string, data []byte) {
	t.Helper()
	dec := xml.NewDecoder(bytes.NewReader(data))
	for {
		if _, err := dec.Token(); err != nil {
			if errors.Is(err, io.EOF) {
				return
			}
			t.Fatalf("%s is not well-formed XML: %v\n%s", name, err, data)
		}
	}
}

func requireContains(t *testing.T, name, got string, wants ...string) {
	t.Helper()
	for _, want := range wants {
		if !strings.Contains(got, want) {
			t.Fatalf("expected %s to contain %s:\n%s", name, want, got)
		}
	}
}

func requireInOrder(t *testing.T, name, got string, parts ...string) {
	t.Helper()
	pos := 0
	for _, part := range parts {
		i := strings.Index(got[pos:], part)
		if i < 0 {
			t.Fatalf("expected %s to contain %s after offset %d:\n%s", name, part, pos, got)
		}
		pos += i + len(part)
	}
}

func zipEntryNames(t *testing.T, path string) map[string]bool {
	t.Helper()
	zr, err := zip.OpenReader(path)
	if err != nil {
		t.Fatalf("open zip: %v", err)
	}
	defer zr.Close()
	names := make(map[string]bool, len(zr.File))
	for _, zf := range zr.File {
		names[zf.Name] = true
	}
	return names
}

func TestAddChartWritesChartAndDrawingParts(t *testing.T) {
	f, s := chartFixture(t)
	err := s.AddChart(werkbook.Chart{
		Type:       werkbook.ChartColumn,
		Title:      "Sales & Cost",
		Anchor:     "E2",
		XAxisTitle: "Month",
		YAxisTitle: "USD",
		Series: []werkbook.ChartSeries{
			{NameRef: "B1", Categories: "A2:A4", Values: "B2:B4"},
			{Name: "Cost <est>", Categories: "Sheet1!$A$2:$A$4", Values: "=sheet1!C2:C4"},
		},
	})
	if err != nil {
		t.Fatalf("AddChart: %v", err)
	}
	path := saveChartFile(t, f)

	sheetXML := string(readSheetXML(t, path, "xl/worksheets/sheet1.xml"))
	requireContains(t, "sheet1.xml", sheetXML,
		`xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`,
		`</sheetData><drawing r:id="rId1"/></worksheet>`,
	)
	requireContains(t, "sheet1.xml.rels", string(readSheetXML(t, path, "xl/worksheets/_rels/sheet1.xml.rels")),
		`<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>`,
	)
	requireContains(t, "[Content_Types].xml", string(readSheetXML(t, path, "[Content_Types].xml")),
		`<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`,
		`<Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`,
	)

	drawing := readSheetXML(t, path, "xl/drawings/drawing1.xml")
	requireWellFormed(t, "drawing1.xml", drawing)
	requireContains(t, "drawing1.xml", string(drawing),
		// E2 as 0-based column 4 and row 1; the default size in EMU.
		`<xdr:from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>`,
		`<xdr:ext cx="4572000" cy="2743200"/>`,
		`<xdr:cNvPr id="2" name="Chart 1"/>`,
		`r:id="rId1"/>`,
	)
	requireContains(t, "drawing1.xml.rels", string(readSheetXML(t, path, "xl/drawings/_rels/drawing1.xml.rels")),
		`<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/>`,
	)

	chart := readSheetXML(t, path, "xl/charts/chart1.xml")
	requireWellFormed(t, "chart1.xml", chart)
	chartXML := string(chart)
	requireContains(t, "chart1.xml", chartXML,
		`<a:t>Sales &amp; Cost</a:t>`,
		`<c:autoTitleDeleted val="0"/>`,
		`<c:barDir val="col"/>`,
		// Series 1: the name is a reference with its cached text.
		`<c:tx><c:strRef><c:f>Sheet1!$B$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Sales</c:v></c:pt></c:strCache></c:strRef></c:tx>`,
		`<c:cat><c:strRef><c:f>Sheet1!$A$2:$A$4</c:f><c:strCache><c:ptCount val="3"/><c:pt idx="0"><c:v>Jan</c:v></c:pt><c:pt idx="1"><c:v>Feb</c:v></c:pt><c:pt idx="2"><c:v>Mar</c:v></c:pt></c:strCache></c:strRef></c:cat>`,
		`<c:val><c:numRef><c:f>Sheet1!$B$2:$B$4</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="3"/><c:pt idx="0"><c:v>10</c:v></c:pt><c:pt idx="1"><c:v>20</c:v></c:pt><c:pt idx="2"><c:v>30</c:v></c:pt></c:numCache></c:numRef></c:val>`,
		// Series 2: literal name; the sheet name gets the letter case of the sheet.
		`<c:f>Sheet1!$C$2:$C$4</c:f>`,
		`<c:pt idx="1"><c:v>8.5</c:v></c:pt>`,
		// The second series has the second colour.
		`<c:order val="1"/><c:tx><c:v>Cost &lt;est&gt;</c:v></c:tx><c:spPr><a:solidFill><a:srgbClr val="ED7D31"/></a:solidFill></c:spPr>`,
		`<c:legendPos val="r"/>`,
	)
	// The schema order of the main elements.
	requireInOrder(t, "chart1.xml", chartXML,
		`<c:chartSpace `, `<c:date1904 val="0"/>`, `<c:roundedCorners val="0"/>`, `<c:chart>`, `<c:title>`,
		`<c:autoTitleDeleted`, `<c:plotArea>`, `<c:barChart>`, `<c:ser>`, `</c:barChart>`,
		`<c:catAx>`, `<a:t>Month</a:t>`, `</c:catAx>`, `<c:valAx>`, `<a:t>USD</a:t>`, `</c:valAx>`, `</c:plotArea>`,
		`<c:legend>`, `<c:plotVisOnly`, `<c:dispBlanksAs`, `</c:chart>`,
	)

	got := s.Charts()
	if len(got) != 1 {
		t.Fatalf("Charts() = %d charts, want 1", len(got))
	}
	want := []werkbook.ChartSeries{
		{NameRef: "Sheet1!$B$1", Categories: "Sheet1!$A$2:$A$4", Values: "Sheet1!$B$2:$B$4"},
		{Name: "Cost <est>", Categories: "Sheet1!$A$2:$A$4", Values: "Sheet1!$C$2:$C$4"},
	}
	for i, ser := range got[0].Series {
		if ser != want[i] {
			t.Errorf("series %d = %+v, want %+v", i, ser, want[i])
		}
	}
	// Charts returns a copy.
	got[0].Series[0].Values = "changed"
	if s.Charts()[0].Series[0].Values != "Sheet1!$B$2:$B$4" {
		t.Error("a change to the result of Charts changed the sheet")
	}
}

func TestAddChartTypes(t *testing.T) {
	tests := []struct {
		chartType werkbook.ChartType
		wants     []string
		order     []string
		absent    []string
	}{
		{
			chartType: werkbook.ChartBar,
			wants: []string{
				`<c:barDir val="bar"/>`, `<c:catAx><c:axId val="500000002"/>`,
				`<c:order val="0"/><c:spPr><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></c:spPr><c:invertIfNegative val="0"/>`,
			},
			order: []string{`<c:catAx>`, `<c:axPos val="l"/>`, `<c:valAx>`, `<c:axPos val="b"/>`},
		},
		{
			chartType: werkbook.ChartLine,
			wants: []string{
				`<c:lineChart><c:grouping val="standard"/>`,
				`<c:spPr><a:ln w="28575" cap="rnd"><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill><a:round/></a:ln></c:spPr><c:marker><c:symbol val="none"/></c:marker><c:cat>`,
			},
			order: []string{`</c:val>`, `<c:smooth val="0"/></c:ser>`, `<c:marker val="1"/>`, `<c:axId`, `<c:catAx>`, `<c:valAx>`},
		},
		{
			chartType: werkbook.ChartPie,
			wants: []string{
				`<c:pieChart><c:varyColors val="1"/>`, `<c:firstSliceAng val="0"/></c:pieChart></c:plotArea>`,
				// One colour for each of the three slices.
				`<c:order val="0"/><c:dPt><c:idx val="0"/><c:bubble3D val="0"/><c:spPr><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></c:spPr></c:dPt>`,
				`<c:dPt><c:idx val="2"/><c:bubble3D val="0"/><c:spPr><a:solidFill><a:srgbClr val="A5A5A5"/></a:solidFill></c:spPr></c:dPt><c:cat>`,
			},
			absent: []string{`<c:catAx>`, `<c:valAx>`, `<c:axId`},
		},
		{
			chartType: werkbook.ChartScatter,
			wants: []string{
				`<c:scatterStyle val="lineMarker"/>`,
				`<c:spPr><a:ln w="28575"><a:noFill/></a:ln></c:spPr><c:marker><c:symbol val="circle"/><c:size val="5"/><c:spPr><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></c:spPr></c:marker><c:xVal>`,
				// Number X values are a number reference.
				`<c:xVal><c:numRef><c:f>Sheet1!$B$2:$B$4</c:f><c:numCache>`,
				`<c:yVal><c:numRef><c:f>Sheet1!$C$2:$C$4</c:f>`,
				`<c:crossBetween val="midCat"/>`,
			},
			order:  []string{`</c:scatterChart>`, `<c:valAx>`, `<c:axPos val="b"/>`, `<c:valAx>`, `<c:axPos val="l"/>`},
			absent: []string{`<c:catAx>`, `<c:cat>`},
		},
	}
	for _, tt := range tests {
		t.Run(string(tt.chartType), func(t *testing.T) {
			f, s := chartFixture(t)
			ser := werkbook.ChartSeries{Categories: "A2:A4", Values: "B2:B4"}
			if tt.chartType == werkbook.ChartScatter {
				ser = werkbook.ChartSeries{Categories: "B2:B4", Values: "C2:C4"}
			}
			if err := s.AddChart(werkbook.Chart{Type: tt.chartType, Anchor: "E2", Series: []werkbook.ChartSeries{ser}}); err != nil {
				t.Fatalf("AddChart: %v", err)
			}
			chart := readSheetXML(t, saveChartFile(t, f), "xl/charts/chart1.xml")
			requireWellFormed(t, "chart1.xml", chart)
			chartXML := string(chart)
			requireContains(t, "chart1.xml", chartXML, tt.wants...)
			requireContains(t, "chart1.xml", chartXML, `<c:autoTitleDeleted val="1"/>`)
			if len(tt.order) > 0 {
				requireInOrder(t, "chart1.xml", chartXML, tt.order...)
			}
			for _, absent := range append(tt.absent, `<c:title>`) {
				if strings.Contains(chartXML, absent) {
					t.Errorf("chart1.xml must not contain %s:\n%s", absent, chartXML)
				}
			}
		})
	}
}

func TestAddChartCachesComputedValuesAndSkipsCellsWithNoNumber(t *testing.T) {
	f, s := chartFixture(t)
	// B5 is a formula, B6 is empty, B7 is text, B8 is an error.
	if err := s.SetFormula("B5", "SUM(B2:B4)"); err != nil {
		t.Fatal(err)
	}
	if err := s.SetValue("B7", "n/a"); err != nil {
		t.Fatal(err)
	}
	if err := s.SetFormula("B8", "1/0"); err != nil {
		t.Fatal(err)
	}
	// Number categories with a gap, and categories of mixed types.
	for cell, v := range map[string]any{"D2": 2020, "D4": 2022, "E2": 1, "E3": "two", "E4": true} {
		if err := s.SetValue(cell, v); err != nil {
			t.Fatal(err)
		}
	}
	err := s.AddChart(werkbook.Chart{
		Type:   werkbook.ChartLine,
		Anchor: "G1",
		Legend: werkbook.ChartLegendNone,
		Series: []werkbook.ChartSeries{
			{Values: "B2:B8"},
			{Categories: "D2:D4", Values: "B2:B4"},
			{Categories: "E2:E4", Values: "B2:B4"},
			// A row of cells, and a reference to empty cells.
			{Categories: "A1:C1", Values: "B2:C2"},
			{Categories: "X1:X2", Values: "Y1:Y2"},
		},
	})
	if err != nil {
		t.Fatalf("AddChart: %v", err)
	}
	chartXML := string(readSheetXML(t, saveChartFile(t, f), "xl/charts/chart1.xml"))
	requireContains(t, "chart1.xml", chartXML,
		// The formula result is cached; the empty cell, the text and the
		// error have no point, and the count is the size of the range.
		`<c:f>Sheet1!$B$2:$B$8</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="7"/><c:pt idx="0"><c:v>10</c:v></c:pt><c:pt idx="1"><c:v>20</c:v></c:pt><c:pt idx="2"><c:v>30</c:v></c:pt><c:pt idx="3"><c:v>60</c:v></c:pt></c:numCache>`,
		`<c:cat><c:numRef><c:f>Sheet1!$D$2:$D$4</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="3"/><c:pt idx="0"><c:v>2020</c:v></c:pt><c:pt idx="2"><c:v>2022</c:v></c:pt></c:numCache></c:numRef></c:cat>`,
		`<c:cat><c:strRef><c:f>Sheet1!$E$2:$E$4</c:f><c:strCache><c:ptCount val="3"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>two</c:v></c:pt><c:pt idx="2"><c:v>TRUE</c:v></c:pt></c:strCache></c:strRef></c:cat>`,
		`<c:f>Sheet1!$A$1:$C$1</c:f><c:strCache><c:ptCount val="3"/><c:pt idx="0"><c:v>Month</c:v></c:pt>`,
		`<c:f>Sheet1!$B$2:$C$2</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="2"/><c:pt idx="0"><c:v>10</c:v></c:pt><c:pt idx="1"><c:v>4</c:v></c:pt></c:numCache>`,
		`<c:cat><c:strRef><c:f>Sheet1!$X$1:$X$2</c:f><c:strCache><c:ptCount val="2"/></c:strCache></c:strRef></c:cat>`,
		`<c:val><c:numRef><c:f>Sheet1!$Y$1:$Y$2</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="2"/></c:numCache></c:numRef></c:val>`,
	)
	if strings.Contains(chartXML, "<c:legend>") {
		t.Errorf("chart with ChartLegendNone has a legend:\n%s", chartXML)
	}

	// The cache is made at save time, not at AddChart time.
	if err := s.SetValue("B2", 100); err != nil {
		t.Fatal(err)
	}
	chartXML = string(readSheetXML(t, saveChartFile(t, f), "xl/charts/chart1.xml"))
	requireContains(t, "chart1.xml", chartXML,
		`<c:pt idx="0"><c:v>100</c:v></c:pt><c:pt idx="1"><c:v>20</c:v></c:pt><c:pt idx="2"><c:v>30</c:v></c:pt><c:pt idx="3"><c:v>150</c:v></c:pt>`,
	)
}

func TestAddChartValidation(t *testing.T) {
	ok := werkbook.ChartSeries{Values: "B2:B4"}
	tests := []struct {
		name    string
		chart   werkbook.Chart
		wantErr error  // checked with errors.Is when not nil
		wantMsg string // part of the message
	}{
		{name: "no type", chart: werkbook.Chart{Anchor: "E2", Series: []werkbook.ChartSeries{ok}}, wantMsg: "unknown chart type"},
		{name: "unknown type", chart: werkbook.Chart{Type: "radar", Anchor: "E2", Series: []werkbook.ChartSeries{ok}}, wantMsg: "unknown chart type"},
		{name: "unknown legend", chart: werkbook.Chart{Type: werkbook.ChartLine, Anchor: "E2", Legend: "middle", Series: []werkbook.ChartSeries{ok}}, wantMsg: "legend"},
		{name: "no anchor", chart: werkbook.Chart{Type: werkbook.ChartLine, Series: []werkbook.ChartSeries{ok}}, wantErr: werkbook.ErrInvalidCellRef},
		{name: "range anchor", chart: werkbook.Chart{Type: werkbook.ChartLine, Anchor: "E2:F3", Series: []werkbook.ChartSeries{ok}}, wantErr: werkbook.ErrInvalidCellRef},
		{name: "negative size", chart: werkbook.Chart{Type: werkbook.ChartLine, Anchor: "E2", Width: -1, Series: []werkbook.ChartSeries{ok}}, wantMsg: "negative"},
		{name: "no series", chart: werkbook.Chart{Type: werkbook.ChartLine, Anchor: "E2"}, wantMsg: "no series"},
		{name: "pie with two series", chart: werkbook.Chart{Type: werkbook.ChartPie, Anchor: "E2", Series: []werkbook.ChartSeries{ok, ok}}, wantMsg: "one series"},
		{name: "no values", chart: werkbook.Chart{Type: werkbook.ChartLine, Anchor: "E2", Series: []werkbook.ChartSeries{{Categories: "A2:A4"}}}, wantMsg: "values"},
		{name: "values block", chart: werkbook.Chart{Type: werkbook.ChartLine, Anchor: "E2", Series: []werkbook.ChartSeries{{Values: "B2:C4"}}}, wantErr: werkbook.ErrInvalidCellRef},
		{name: "categories block", chart: werkbook.Chart{Type: werkbook.ChartLine, Anchor: "E2", Series: []werkbook.ChartSeries{{Categories: "A1:B2", Values: "B2:B4"}}}, wantErr: werkbook.ErrInvalidCellRef},
		{name: "full column", chart: werkbook.Chart{Type: werkbook.ChartLine, Anchor: "E2", Series: []werkbook.ChartSeries{{Values: "B:B"}}}, wantErr: werkbook.ErrInvalidCellRef},
		{name: "not a reference", chart: werkbook.Chart{Type: werkbook.ChartLine, Anchor: "E2", Series: []werkbook.ChartSeries{{Values: "SUM(B2:B4)"}}}, wantErr: werkbook.ErrInvalidCellRef},
		{name: "sheet not found", chart: werkbook.Chart{Type: werkbook.ChartLine, Anchor: "E2", Series: []werkbook.ChartSeries{{Values: "Other!B2:B4"}}}, wantErr: werkbook.ErrSheetNotFound},
		{name: "name and name ref", chart: werkbook.Chart{Type: werkbook.ChartLine, Anchor: "E2", Series: []werkbook.ChartSeries{{Name: "x", NameRef: "B1", Values: "B2:B4"}}}, wantMsg: "not both"},
		{name: "name ref range", chart: werkbook.Chart{Type: werkbook.ChartLine, Anchor: "E2", Series: []werkbook.ChartSeries{{NameRef: "B1:C1", Values: "B2:B4"}}}, wantMsg: "not one cell"},
	}
	for _, tt := range tests {
		t.Run(tt.name, func(t *testing.T) {
			f, s := chartFixture(t)
			mark := f.ChangeMark()
			err := s.AddChart(tt.chart)
			if err == nil {
				t.Fatal("AddChart: no error")
			}
			if tt.wantErr != nil && !errors.Is(err, tt.wantErr) {
				t.Errorf("AddChart error = %v, want %v", err, tt.wantErr)
			}
			if !strings.Contains(err.Error(), tt.wantMsg) {
				t.Errorf("AddChart error = %q, want it to contain %q", err, tt.wantMsg)
			}
			if len(s.Charts()) != 0 || f.ChangeMark() != mark {
				t.Error("a failed AddChart changed the workbook")
			}
		})
	}
}

func TestChartsOnMoreThanOneSheet(t *testing.T) {
	f, s := chartFixture(t)
	other, err := f.NewSheet("My Charts")
	if err != nil {
		t.Fatal(err)
	}
	if err := s.AddTable(werkbook.Table{DisplayName: "Sales", Ref: "A1:C4"}); err != nil {
		t.Fatalf("AddTable: %v", err)
	}
	series := []werkbook.ChartSeries{{Categories: "Sheet1!A2:A4", Values: "Sheet1!B2:B4"}}
	for _, add := range []struct {
		sheet *werkbook.Sheet
		chart werkbook.Chart
	}{
		{other, werkbook.Chart{Type: werkbook.ChartLine, Anchor: "A1", Series: series}},
		{other, werkbook.Chart{Type: werkbook.ChartPie, Anchor: "$A$20", Width: 300, Height: 200, Series: series}},
		{s, werkbook.Chart{Type: werkbook.ChartBar, Anchor: "E2", Series: series}},
	} {
		if err := add.sheet.AddChart(add.chart); err != nil {
			t.Fatalf("AddChart: %v", err)
		}
	}
	path := saveChartFile(t, f)

	// Sheet1 has the table and one chart; the table keeps the first id.
	requireContains(t, "sheet1.xml", string(readSheetXML(t, path, "xl/worksheets/sheet1.xml")),
		`<drawing r:id="rId2"/><tableParts count="1"><tablePart r:id="rId1"/></tableParts>`)
	requireContains(t, "sheet1.xml.rels", string(readSheetXML(t, path, "xl/worksheets/_rels/sheet1.xml.rels")),
		`Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table"`,
		`Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"`,
	)
	requireContains(t, "drawing1.xml.rels", string(readSheetXML(t, path, "xl/drawings/_rels/drawing1.xml.rels")),
		`Id="rId1"`, `Target="../charts/chart1.xml"`)

	// The second sheet has one drawing with two anchors.
	requireContains(t, "sheet2.xml.rels", string(readSheetXML(t, path, "xl/worksheets/_rels/sheet2.xml.rels")),
		`Target="../drawings/drawing2.xml"`)
	drawing := string(readSheetXML(t, path, "xl/drawings/drawing2.xml"))
	requireInOrder(t, "drawing2.xml", drawing,
		`<xdr:cNvPr id="2" name="Chart 1"/>`, `r:id="rId1"/>`,
		`<xdr:col>0</xdr:col>`, `<xdr:row>19</xdr:row>`, `<xdr:ext cx="2857500" cy="1905000"/>`,
		`<xdr:cNvPr id="3" name="Chart 2"/>`, `r:id="rId2"/>`,
	)
	requireContains(t, "drawing2.xml.rels", string(readSheetXML(t, path, "xl/drawings/_rels/drawing2.xml.rels")),
		`Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart2.xml"`,
		`Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart3.xml"`,
	)
	requireContains(t, "chart2.xml", string(readSheetXML(t, path, "xl/charts/chart2.xml")), `<c:lineChart>`)
	requireContains(t, "chart3.xml", string(readSheetXML(t, path, "xl/charts/chart3.xml")), `<c:pieChart>`)
}

// A saved chart is a passthrough part of the file when the file is opened
// again: it stays in the file as it is, and Charts reads it for display.
func TestChartSurvivesOpenAndSave(t *testing.T) {
	f, s := chartFixture(t)
	chart := werkbook.Chart{Type: werkbook.ChartColumn, Title: "T", Anchor: "E2", Series: []werkbook.ChartSeries{{Values: "B2:B4"}}}
	if err := s.AddChart(chart); err != nil {
		t.Fatalf("AddChart: %v", err)
	}
	first := saveChartFile(t, f)

	reopened, err := werkbook.Open(first)
	if err != nil {
		t.Fatalf("Open: %v", err)
	}
	rs := reopened.Sheet("Sheet1")
	if got := rs.Charts(); len(got) != 1 || got[0].Title != "T" {
		t.Errorf("Charts() of an opened file = %+v, want the chart of the file", got)
	}
	// A chart on a new sheet gets part names that the file does not have,
	// leaving the drawing and chart parts of Sheet1 untouched.
	added, err := reopened.NewSheet("More")
	if err != nil {
		t.Fatal(err)
	}
	chart.Series = []werkbook.ChartSeries{{Values: "Sheet1!C2:C4"}}
	if err := added.AddChart(chart); err != nil {
		t.Fatalf("AddChart on a new sheet: %v", err)
	}
	second := saveChartFile(t, reopened)

	for _, part := range []string{"xl/drawings/drawing1.xml", "xl/drawings/_rels/drawing1.xml.rels", "xl/charts/chart1.xml"} {
		if !bytes.Equal(readSheetXML(t, first, part), readSheetXML(t, second, part)) {
			t.Errorf("%s changed in the second save", part)
		}
	}
	requireContains(t, "sheet1.xml", string(readSheetXML(t, second, "xl/worksheets/sheet1.xml")), `<drawing r:id="rId1"/>`)
	requireContains(t, "sheet2.xml.rels", string(readSheetXML(t, second, "xl/worksheets/_rels/sheet2.xml.rels")),
		`Target="../drawings/drawing2.xml"`)
	requireContains(t, "drawing2.xml.rels", string(readSheetXML(t, second, "xl/drawings/_rels/drawing2.xml.rels")),
		`Target="../charts/chart2.xml"`)
	requireContains(t, "chart2.xml", string(readSheetXML(t, second, "xl/charts/chart2.xml")), `<c:f>Sheet1!$C$2:$C$4</c:f>`)
	contentTypes := string(readSheetXML(t, second, "[Content_Types].xml"))
	for _, part := range []string{"/xl/drawings/drawing1.xml", "/xl/drawings/drawing2.xml", "/xl/charts/chart1.xml", "/xl/charts/chart2.xml"} {
		if n := strings.Count(contentTypes, `PartName="`+part+`"`); n != 1 {
			t.Errorf("[Content_Types].xml has %d overrides for %s, want 1:\n%s", n, part, contentTypes)
		}
	}
	if _, err := werkbook.Open(second); err != nil {
		t.Fatalf("Open of the second save: %v", err)
	}
}

func TestAddChartToSheetWithExistingDrawing(t *testing.T) {
	f, s := chartFixture(t)
	firstChart := werkbook.Chart{Type: werkbook.ChartColumn, Title: "First", Anchor: "E2", Series: []werkbook.ChartSeries{{Values: "B2:B4"}}}
	if err := s.AddChart(firstChart); err != nil {
		t.Fatalf("AddChart: %v", err)
	}
	first := saveChartFile(t, f)

	reopened, err := werkbook.Open(first)
	if err != nil {
		t.Fatalf("Open: %v", err)
	}
	rs := reopened.Sheet("Sheet1")
	secondChart := werkbook.Chart{
		Type: werkbook.ChartLine, Title: "Second", Anchor: "E18",
		Series: []werkbook.ChartSeries{{NameRef: "C1", Categories: "A2:A4", Values: "C2:C4"}},
	}
	if err := rs.AddChart(secondChart); err != nil {
		t.Fatalf("AddChart on sheet with drawing: %v", err)
	}
	if got := rs.Charts(); len(got) != 2 || got[0].Title != "First" || got[1].Title != "Second" {
		t.Fatalf("Charts() = %+v, want [First, Second]", got)
	}
	if !rs.ChartFromFile(0) || rs.ChartFromFile(1) {
		t.Fatalf("ChartFromFile = (%v, %v), want (true, false)", rs.ChartFromFile(0), rs.ChartFromFile(1))
	}

	// The newly added chart is not fixed: its type and series can change, with undo.
	edited := rs.Charts()[1]
	edited.Type = werkbook.ChartBar
	edited.Title = "Second edited"
	edited.Series = append(edited.Series, werkbook.ChartSeries{NameRef: "B1", Categories: "A2:A4", Values: "B2:B4"})
	uSet, err := rs.SetChart(1, edited)
	if err != nil {
		t.Fatalf("SetChart on newly added chart: %v", err)
	}
	if got := rs.Charts()[1]; got.Type != werkbook.ChartBar || len(got.Series) != 2 {
		t.Fatalf("after SetChart = %+v", got)
	}
	uRem, err := rs.RemoveChart(1)
	if err != nil {
		t.Fatalf("RemoveChart on newly added chart: %v", err)
	}
	if len(rs.Charts()) != 1 {
		t.Fatalf("Charts after RemoveChart = %d, want 1", len(rs.Charts()))
	}
	if err := uRem.Undo(); err != nil {
		t.Fatalf("Undo RemoveChart: %v", err)
	}
	if got := rs.Charts(); len(got) != 2 || got[1].Title != "Second edited" {
		t.Fatalf("Charts after Undo RemoveChart = %+v", got)
	}
	if err := uSet.Undo(); err != nil {
		t.Fatalf("Undo SetChart: %v", err)
	}
	if got := rs.Charts()[1]; got.Type != werkbook.ChartLine || got.Title != "Second" || len(got.Series) != 1 {
		t.Fatalf("Charts after Undo SetChart = %+v", got)
	}

	// CopySheet with a shared drawing: adding a chart to the copy keeps the source unchanged.
	cp, err := reopened.CopySheet("Sheet1", "Copy")
	if err != nil {
		t.Fatalf("CopySheet: %v", err)
	}
	if err := cp.AddChart(werkbook.Chart{Type: werkbook.ChartPie, Title: "Copy only", Anchor: "J2", Series: []werkbook.ChartSeries{{Values: "B2:B4"}}}); err != nil {
		t.Fatalf("AddChart on copy: %v", err)
	}

	second := saveChartFile(t, reopened)
	// Original chart1.xml is preserved byte-for-byte.
	if !bytes.Equal(readSheetXML(t, first, "xl/charts/chart1.xml"), readSheetXML(t, second, "xl/charts/chart1.xml")) {
		t.Errorf("xl/charts/chart1.xml changed in the second save")
	}

	final, err := werkbook.Open(second)
	if err != nil {
		t.Fatalf("Open second save: %v", err)
	}
	if got := final.Sheet("Sheet1").Charts(); len(got) != 2 || got[0].Title != "First" || got[1].Title != "Second" || got[1].Type != werkbook.ChartLine {
		t.Errorf("final Sheet1 charts = %+v", got)
	}
	if got := final.Sheet("Copy").Charts(); len(got) != 3 || got[2].Title != "Copy only" || got[2].Type != werkbook.ChartPie {
		t.Errorf("final Copy charts = %+v", got)
	}
}

func TestAddChartToFileWithOpaqueDrawing(t *testing.T) {
	dir := t.TempDir()
	src := filepath.Join(dir, "template.xlsx")
	writeOpaquePassthroughFixture(t, src)
	f, err := werkbook.Open(src)
	if err != nil {
		t.Fatalf("Open: %v", err)
	}
	chart := werkbook.Chart{Type: werkbook.ChartLine, Title: "Added", Anchor: "E2", Series: []werkbook.ChartSeries{{Values: "Sheet1!A1:A3"}}}
	if err := f.Sheet("Sheet1").AddChart(chart); err != nil {
		t.Fatalf("AddChart on Sheet1 with opaque drawing: %v", err)
	}
	added, err := f.NewSheet("Charts")
	if err != nil {
		t.Fatal(err)
	}
	if err := added.AddChart(chart); err != nil {
		t.Fatalf("AddChart on new sheet: %v", err)
	}
	dst := filepath.Join(dir, "out.xlsx")
	if err := f.SaveAs(dst); err != nil {
		t.Fatalf("SaveAs: %v", err)
	}
	// The original chart part of the file keeps its name and content.
	if !bytes.Equal(readSheetXML(t, src, "xl/charts/chart1.xml"), readSheetXML(t, dst, "xl/charts/chart1.xml")) {
		t.Errorf("xl/charts/chart1.xml changed")
	}
	requireContains(t, "chart2.xml", string(readSheetXML(t, dst, "xl/charts/chart2.xml")), `<c:lineChart>`)
	requireContains(t, "chart3.xml", string(readSheetXML(t, dst, "xl/charts/chart3.xml")), `<c:lineChart>`)
	names := zipEntryNames(t, dst)
	for _, part := range []string{"xl/drawings/drawing1.xml", "xl/drawings/drawing2.xml", "xl/drawings/_rels/drawing2.xml.rels"} {
		if !names[part] {
			t.Errorf("%s is not in the file", part)
		}
	}
	reopened, err := werkbook.Open(dst)
	if err != nil {
		t.Fatalf("Open out.xlsx: %v", err)
	}
	if got := reopened.Sheet("Charts").Charts(); len(got) != 1 || got[0].Title != "Added" {
		t.Errorf("Charts sheet charts = %+v", got)
	}
}

func TestChartFollowsSheetRenameCopyAndDelete(t *testing.T) {
	f, s := chartFixture(t)
	data, err := f.NewSheet("Data")
	if err != nil {
		t.Fatal(err)
	}
	if err := data.SetValue("A1", 7); err != nil {
		t.Fatal(err)
	}
	if err := s.AddChart(werkbook.Chart{
		Type:   werkbook.ChartLine,
		Anchor: "E2",
		Series: []werkbook.ChartSeries{
			{NameRef: "B1", Categories: "A2:A4", Values: "B2:B4"},
			{Values: "Data!A1:A3"},
		},
	}); err != nil {
		t.Fatalf("AddChart: %v", err)
	}

	// A copy of the sheet has a copy of the chart. References to the source
	// sheet refer to the copy; other references stay.
	cp, err := f.CopySheet("Sheet1", "Copy")
	if err != nil {
		t.Fatalf("CopySheet: %v", err)
	}
	got := cp.Charts()
	if len(got) != 1 {
		t.Fatalf("copy has %d charts, want 1", len(got))
	}
	if want := (werkbook.ChartSeries{NameRef: "Copy!$B$1", Categories: "Copy!$A$2:$A$4", Values: "Copy!$B$2:$B$4"}); got[0].Series[0] != want {
		t.Errorf("copy series 1 = %+v, want %+v", got[0].Series[0], want)
	}
	if got[0].Series[1].Values != "Data!$A$1:$A$3" {
		t.Errorf("copy series 2 values = %q", got[0].Series[1].Values)
	}
	if s.Charts()[0].Series[0].Values != "Sheet1!$B$2:$B$4" {
		t.Errorf("the copy changed the source chart: %+v", s.Charts()[0].Series[0])
	}

	// A new name that needs quotes.
	if err := f.SetSheetName("Sheet1", "Q1 Sales"); err != nil {
		t.Fatalf("SetSheetName: %v", err)
	}
	if err := f.SetSheetName("Data", "Raw"); err != nil {
		t.Fatalf("SetSheetName: %v", err)
	}
	got = s.Charts()
	if want := (werkbook.ChartSeries{NameRef: "'Q1 Sales'!$B$1", Categories: "'Q1 Sales'!$A$2:$A$4", Values: "'Q1 Sales'!$B$2:$B$4"}); got[0].Series[0] != want {
		t.Errorf("series 1 after rename = %+v, want %+v", got[0].Series[0], want)
	}
	if got[0].Series[1].Values != "Raw!$A$1:$A$3" {
		t.Errorf("series 2 values after rename = %q", got[0].Series[1].Values)
	}
	path := saveChartFile(t, f)
	requireContains(t, "chart1.xml", string(readSheetXML(t, path, "xl/charts/chart1.xml")),
		`<c:f>&#39;Q1 Sales&#39;!$B$2:$B$4</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="3"/><c:pt idx="0"><c:v>10</c:v></c:pt>`,
		`<c:f>Raw!$A$1:$A$3</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="3"/><c:pt idx="0"><c:v>7</c:v></c:pt></c:numCache>`,
	)

	// A reference to a deleted sheet is written as #REF!, with no cache.
	if err := f.DeleteSheet("Raw"); err != nil {
		t.Fatalf("DeleteSheet: %v", err)
	}
	path = saveChartFile(t, f)
	requireContains(t, "chart1.xml", string(readSheetXML(t, path, "xl/charts/chart1.xml")),
		`<c:val><c:numRef><c:f>#REF!</c:f></c:numRef></c:val>`)

	// The charts of a deleted sheet go with the sheet.
	if err := f.DeleteSheet("Copy"); err != nil {
		t.Fatalf("DeleteSheet: %v", err)
	}
	path = saveChartFile(t, f)
	names := zipEntryNames(t, path)
	if !names["xl/charts/chart1.xml"] || names["xl/charts/chart2.xml"] || names["xl/drawings/drawing2.xml"] {
		t.Errorf("unexpected chart parts after the delete of the copy: %v", names)
	}
}

func TestChartFollowsInsertAndDeleteOfRowsAndColumns(t *testing.T) {
	f, s := chartFixture(t)
	other, err := f.NewSheet("Other")
	if err != nil {
		t.Fatal(err)
	}
	series := []werkbook.ChartSeries{{NameRef: "Sheet1!B1", Categories: "Sheet1!A2:A4", Values: "Sheet1!B2:B4"}}
	if err := s.AddChart(werkbook.Chart{Type: werkbook.ChartColumn, Anchor: "E6", Series: series}); err != nil {
		t.Fatal(err)
	}
	if err := other.AddChart(werkbook.Chart{Type: werkbook.ChartLine, Anchor: "E6", Series: series}); err != nil {
		t.Fatal(err)
	}
	check := func(step, anchor, otherAnchor string, want werkbook.ChartSeries) {
		t.Helper()
		got := s.Charts()[0]
		if got.Anchor != anchor || got.Series[0] != want {
			t.Errorf("%s: chart = anchor %s, series %+v; want anchor %s, series %+v", step, got.Anchor, got.Series[0], anchor, want)
		}
		// A chart on another sheet keeps its position; its references follow.
		gotOther := other.Charts()[0]
		if gotOther.Anchor != otherAnchor || gotOther.Series[0] != want {
			t.Errorf("%s: chart on the other sheet = anchor %s, series %+v; want anchor %s, series %+v", step, gotOther.Anchor, gotOther.Series[0], otherAnchor, want)
		}
	}
	start := werkbook.ChartSeries{NameRef: "Sheet1!$B$1", Categories: "Sheet1!$A$2:$A$4", Values: "Sheet1!$B$2:$B$4"}

	// An insert in the range makes the range larger and moves the anchor.
	undoRows, err := s.InsertRows(3, 2)
	if err != nil {
		t.Fatalf("InsertRows: %v", err)
	}
	check("insert rows", "E8", "E6", werkbook.ChartSeries{NameRef: "Sheet1!$B$1", Categories: "Sheet1!$A$2:$A$6", Values: "Sheet1!$B$2:$B$6"})
	if err := undoRows.Undo(); err != nil {
		t.Fatalf("Undo: %v", err)
	}
	check("undo insert rows", "E6", "E6", start)

	if _, err := s.InsertCols(1, 1); err != nil {
		t.Fatalf("InsertCols: %v", err)
	}
	check("insert column", "F6", "E6", werkbook.ChartSeries{NameRef: "Sheet1!$C$1", Categories: "Sheet1!$B$2:$B$4", Values: "Sheet1!$C$2:$C$4"})

	// A delete of a part of the range makes it smaller.
	if _, err := s.DeleteRows(4, 1); err != nil {
		t.Fatalf("DeleteRows: %v", err)
	}
	check("delete row", "F5", "E6", werkbook.ChartSeries{NameRef: "Sheet1!$C$1", Categories: "Sheet1!$B$2:$B$3", Values: "Sheet1!$C$2:$C$3"})

	// A delete of the column of the values makes the references #REF!. The
	// anchor column F is deleted too: the chart stays at the deleted band.
	undoCols, err := s.DeleteCols(3, 4)
	if err != nil {
		t.Fatalf("DeleteCols: %v", err)
	}
	check("delete columns", "C5", "E6", werkbook.ChartSeries{NameRef: "#REF!", Categories: "Sheet1!$B$2:$B$3", Values: "#REF!"})
	path := saveChartFile(t, f)
	chart := readSheetXML(t, path, "xl/charts/chart1.xml")
	requireWellFormed(t, "chart1.xml", chart)
	requireContains(t, "chart1.xml", string(chart),
		`<c:tx><c:strRef><c:f>#REF!</c:f></c:strRef></c:tx>`,
		`<c:val><c:numRef><c:f>#REF!</c:f></c:numRef></c:val>`,
	)
	requireContains(t, "drawing1.xml", string(readSheetXML(t, path, "xl/drawings/drawing1.xml")),
		`<xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row>`)

	if err := undoCols.Undo(); err != nil {
		t.Fatalf("Undo: %v", err)
	}
	check("undo delete columns", "F5", "E6", werkbook.ChartSeries{NameRef: "Sheet1!$C$1", Categories: "Sheet1!$B$2:$B$3", Values: "Sheet1!$C$2:$C$3"})
}

func reopen(t *testing.T, f *werkbook.File) *werkbook.File {
	t.Helper()
	out, err := werkbook.Open(saveChartFile(t, f))
	if err != nil {
		t.Fatalf("Open: %v", err)
	}
	return out
}

func numbers(vals ...float64) []werkbook.Value {
	out := make([]werkbook.Value, len(vals))
	for i, v := range vals {
		out[i] = werkbook.Value{Type: werkbook.TypeNumber, Number: v}
	}
	return out
}

func texts(vals ...string) []werkbook.Value {
	out := make([]werkbook.Value, len(vals))
	for i, v := range vals {
		out[i] = werkbook.Value{Type: werkbook.TypeString, String: v}
	}
	return out
}

// Each chart kind that AddChart writes reads back from the file with the
// same settings.
func TestChartsOfOpenedFile(t *testing.T) {
	f, s := chartFixture(t)
	two := []werkbook.ChartSeries{
		{NameRef: "B1", Categories: "A2:A4", Values: "B2:B4"},
		{Name: "Cost", Categories: "A2:A4", Values: "C2:C4"},
	}
	added := []werkbook.Chart{
		{Type: werkbook.ChartColumn, Title: "Sales & Cost", Anchor: "E2", XAxisTitle: "Month", YAxisTitle: "USD", Series: two},
		{Type: werkbook.ChartBar, Anchor: "E20", Width: 300, Height: 200, XAxisTitle: "Month", YAxisTitle: "USD", Legend: werkbook.ChartLegendBottom, Series: two},
		{Type: werkbook.ChartLine, Title: "Line", Anchor: "M2", Legend: werkbook.ChartLegendNone, Series: two},
		{Type: werkbook.ChartPie, Title: "Pie", Anchor: "M20", Legend: werkbook.ChartLegendLeft, Series: two[:1]},
		{Type: werkbook.ChartScatter, Anchor: "U2", XAxisTitle: "Sales", YAxisTitle: "Cost", Legend: werkbook.ChartLegendTop,
			Series: []werkbook.ChartSeries{{Name: "XY", Categories: "B2:B4", Values: "C2:C4"}}},
	}
	for _, c := range added {
		if err := s.AddChart(c); err != nil {
			t.Fatalf("AddChart: %v", err)
		}
	}
	// Charts gives the references with the sheet name and the default size
	// as numbers, before the save and after the open.
	want := s.Charts()
	if want[0].Width != 480 || want[0].Height != 288 || want[1].Width != 300 || want[1].Height != 200 {
		t.Fatalf("sizes of the added charts = %dx%d and %dx%d", want[0].Width, want[0].Height, want[1].Width, want[1].Height)
	}

	rs := reopen(t, f).Sheet("Sheet1")
	got := rs.Charts()
	if !reflect.DeepEqual(got, want) {
		t.Fatalf("Charts() of the opened file:\n got %+v\nwant %+v", got, want)
	}

	data, err := rs.ChartData(0)
	if err != nil {
		t.Fatalf("ChartData: %v", err)
	}
	wantData := []werkbook.ChartSeriesData{
		{Name: "Sales", Categories: texts("Jan", "Feb", "Mar"), Values: numbers(10, 20, 30)},
		{Name: "Cost", Categories: texts("Jan", "Feb", "Mar"), Values: numbers(4, 8.5, 12)},
	}
	if !reflect.DeepEqual(data, wantData) {
		t.Errorf("ChartData(0):\n got %+v\nwant %+v", data, wantData)
	}

	// The data is the data of the cells, not the cache of the file.
	for cell, v := range map[string]any{"B1": "Revenue", "B3": 99, "A4": "March"} {
		if err := rs.SetValue(cell, v); err != nil {
			t.Fatal(err)
		}
	}
	data, err = rs.ChartData(0)
	if err != nil {
		t.Fatalf("ChartData: %v", err)
	}
	wantData[0] = werkbook.ChartSeriesData{Name: "Revenue", Categories: texts("Jan", "Feb", "March"), Values: numbers(10, 99, 30)}
	wantData[1].Categories = texts("Jan", "Feb", "March")
	if !reflect.DeepEqual(data, wantData) {
		t.Errorf("ChartData(0) after edits:\n got %+v\nwant %+v", data, wantData)
	}

	if _, err := rs.ChartData(len(got)); err == nil {
		t.Error("ChartData with an index out of range: no error")
	}
	if _, err := rs.ChartData(-1); err == nil {
		t.Error("ChartData(-1): no error")
	}
}

func TestChartDataOfAddedChart(t *testing.T) {
	f, s := chartFixture(t)
	if got := s.Charts(); got != nil {
		t.Fatalf("Charts() of a sheet with no chart = %+v", got)
	}
	if _, err := s.ChartData(0); err == nil {
		t.Error("ChartData on a sheet with no chart: no error")
	}
	if err := s.SetFormula("B5", "SUM(B2:B4)"); err != nil {
		t.Fatal(err)
	}
	if err := s.AddChart(werkbook.Chart{Type: werkbook.ChartLine, Anchor: "E2", Series: []werkbook.ChartSeries{
		{NameRef: "B1", Values: "B2:B6"},
		{Name: "Other", Categories: "A2:A3", Values: "Sheet1!C2:C3"},
	}}); err != nil {
		t.Fatalf("AddChart: %v", err)
	}
	data, err := s.ChartData(0)
	if err != nil {
		t.Fatalf("ChartData: %v", err)
	}
	want := []werkbook.ChartSeriesData{
		// A formula result, and an empty cell at the end.
		{Name: "Sales", Values: append(numbers(10, 20, 30, 60), werkbook.Value{})},
		{Name: "Other", Categories: texts("Jan", "Feb"), Values: numbers(4, 8.5)},
	}
	if !reflect.DeepEqual(data, want) {
		t.Errorf("ChartData:\n got %+v\nwant %+v", data, want)
	}

	// A reference that an edit made #REF! has no data.
	if _, err := s.DeleteCols(3, 1); err != nil {
		t.Fatal(err)
	}
	data, err = s.ChartData(0)
	if err != nil {
		t.Fatalf("ChartData: %v", err)
	}
	if data[1].Values != nil || len(data[1].Categories) != 2 {
		t.Errorf("series with a #REF! reference = %+v", data[1])
	}
	_ = f
}

// A series whose reference has no cells in the workbook shows the values
// that the file has cached.
func TestChartDataFallsBackToTheCacheOfTheFile(t *testing.T) {
	name := "Cached name"
	data := &ooxml.WorkbookData{
		Sheets: []ooxml.SheetData{{Name: "Sheet1"}},
		Charts: []ooxml.ChartDef{{
			Type: ooxml.ChartTypeLine, Width: 100 * 9525, Height: 50 * 9525,
			Series: []ooxml.ChartSeriesDef{{
				NameRef:   "[1]Other!$A$1",
				NameCache: &name,
				Categories: ooxml.ChartDataRef{Formula: "Gone!$A$1:$A$3", Cache: &ooxml.ChartCache{
					Count: 3, Points: []ooxml.ChartPoint{{Index: 0, Value: "a"}, {Index: 2, Value: "c"}},
				}},
				Values: ooxml.ChartDataRef{Formula: "SalesName", Cache: &ooxml.ChartCache{
					Numeric: true, Count: 3, Points: []ooxml.ChartPoint{{Index: 0, Value: "1.5"}, {Index: 1, Value: "x"}, {Index: 2, Value: "3"}},
				}},
			}},
		}},
	}
	var buf bytes.Buffer
	if err := ooxml.WriteWorkbook(&buf, data); err != nil {
		t.Fatalf("WriteWorkbook: %v", err)
	}
	f, err := werkbook.OpenReader(&buf)
	if err != nil {
		t.Fatalf("OpenReader: %v", err)
	}
	s := f.Sheet("Sheet1")
	charts := s.Charts()
	if len(charts) != 1 || charts[0].Width != 100 || charts[0].Height != 50 || charts[0].Series[0].Values != "SalesName" {
		t.Fatalf("Charts() = %+v", charts)
	}
	got, err := s.ChartData(0)
	if err != nil {
		t.Fatalf("ChartData: %v", err)
	}
	want := []werkbook.ChartSeriesData{{
		Name:       "Cached name",
		Categories: []werkbook.Value{{Type: werkbook.TypeString, String: "a"}, {}, {Type: werkbook.TypeString, String: "c"}},
		Values:     []werkbook.Value{{Type: werkbook.TypeNumber, Number: 1.5}, {}, {Type: werkbook.TypeNumber, Number: 3}},
	}}
	if !reflect.DeepEqual(got, want) {
		t.Errorf("ChartData:\n got %+v\nwant %+v", got, want)
	}
}
