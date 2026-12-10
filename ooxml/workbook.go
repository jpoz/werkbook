package ooxml

import (
	"encoding/xml"
	"fmt"
	"strconv"
)

type xlsxWorkbookPr struct {
	Date1904 string `xml:"date1904,attr,omitempty"`
}

// isDate1904Value reports whether a workbookPr date1904 attribute value
// selects the 1904 date system.
func isDate1904Value(v string) bool {
	return v == "1" || v == "true"
}

// xlsxExtLst is kept as raw XML because the future-function workbook payload
// mirrors Excel-authored markup exactly, including x15/xcalcf-prefixed nodes.
type xlsxExtLst struct {
	InnerXML string `xml:",innerxml"`
}

type xlsxCalcPr struct {
	CalcMode       string `xml:"calcMode,attr,omitempty"`
	CalcID         int    `xml:"calcId,attr,omitempty"`
	FullCalcOnLoad string `xml:"fullCalcOnLoad,attr,omitempty"`
	ForceFullCalc  string `xml:"forceFullCalc,attr,omitempty"`
	CalcCompleted  string `xml:"calcCompleted,attr,omitempty"`
}

// xlsxWorkbook field order intentionally matches the workbook child-element
// order that Excel writes and expects. In particular, <calcPr> and <extLst>
// must come after <sheets> and <definedNames>; emitting them earlier causes
// Excel to offer workbook repair for future-function files.
type xlsxWorkbook struct {
	XMLName      xml.Name          `xml:"workbook"`
	Xmlns        string            `xml:"xmlns,attr"`
	XmlnsR       string            `xml:"xmlns:r,attr"`
	WorkbookPr   *xlsxWorkbookPr   `xml:"workbookPr,omitempty"`
	Sheets       xlsxSheets        `xml:"sheets"`
	DefinedNames *xlsxDefinedNames `xml:"definedNames,omitempty"`
	CalcPr       *xlsxCalcPr       `xml:"calcPr,omitempty"`
	ExtLst       *xlsxExtLst       `xml:"extLst,omitempty"`
}

type xlsxDefinedNames struct {
	DefinedName []xlsxDefinedName `xml:"definedName"`
}

type xlsxDefinedName struct {
	Name         string `xml:"name,attr"`
	LocalSheetID *int   `xml:"localSheetId,attr"`
	Value        string `xml:",chardata"`
}

type xlsxSheets struct {
	Sheet []xlsxSheet `xml:"sheet"`
}

type xlsxSheet struct {
	Name    string
	SheetID int
	RID     string
	State   string
}

// UnmarshalXML handles both transitional and strict OOXML namespaces for the r:id attribute.
func (s *xlsxSheet) UnmarshalXML(d *xml.Decoder, start xml.StartElement) error {
	for _, attr := range start.Attr {
		switch attr.Name.Local {
		case "name":
			s.Name = attr.Value
		case "sheetId":
			id, err := strconv.Atoi(attr.Value)
			if err != nil {
				return err
			}
			s.SheetID = id
		case "id":
			if attr.Name.Space == NSOfficeDocument || attr.Name.Space == NSOfficeDocumentStrict {
				s.RID = attr.Value
			}
		case "state":
			s.State = attr.Value
		}
	}
	return d.Skip()
}

// MarshalXML writes the sheet element with the r:id attribute.
// We use the raw "r:id" local name to match the xmlns:r prefix declared
// on the parent <workbook> element. Go's encoding/xml would otherwise
// re-declare the namespace with a different prefix on every <sheet>,
// which is semantically valid XML but triggers the file-repair dialog in spreadsheet applications.
func (s xlsxSheet) MarshalXML(e *xml.Encoder, start xml.StartElement) error {
	start.Name = xml.Name{Local: "sheet"}
	start.Attr = []xml.Attr{
		{Name: xml.Name{Local: "name"}, Value: s.Name},
		{Name: xml.Name{Local: "sheetId"}, Value: fmt.Sprintf("%d", s.SheetID)},
		{Name: xml.Name{Local: "r:id"}, Value: s.RID},
	}
	if s.State != "" {
		start.Attr = append(start.Attr, xml.Attr{Name: xml.Name{Local: "state"}, Value: s.State})
	}
	if err := e.EncodeToken(start); err != nil {
		return err
	}
	return e.EncodeToken(start.End())
}

// DefinedName represents a named range or named formula from the workbook.
type DefinedName struct {
	Name         string // the defined name (e.g. "OneRange")
	Value        string // the reference or expression (e.g. "Sheet1!$A$10")
	LocalSheetID int    // -1 for global; otherwise 0-based sheet index
}

// WorkbookData is the internal boundary between the public API and the ooxml package.
type WorkbookData struct {
	Date1904       bool // true if the workbook uses the 1904 date system
	CalcProps      CalcPropertiesData
	CoreProps      CorePropertiesData
	CorePropsRaw   []byte
	RootAttrs      []RawAttr
	ExtraElements  []RawElement
	Sheets         []SheetData
	Styles         []StyleData   // index 0 = default (empty)
	// StyleRootAttrs and StyleExtraElements preserve the parts of
	// xl/styles.xml that StyleData does not model (dxfs, tableStyles, colors,
	// extLst), which sheet passthrough XML refers to by index.
	StyleRootAttrs     []RawAttr
	StyleExtraElements []RawElement
	Tables         []TableDef    // table definitions parsed from xl/tables/table*.xml
	// Charts are the charts that the writer makes as new chart parts. The
	// reader leaves it empty: the charts of a file stay in OpaqueEntries.
	Charts         []ChartDef
	DefinedNames   []DefinedName // named ranges/formulas from <definedNames>
	OpaqueEntries  []OpaqueEntry
	ExtraRels      []OpaqueRel
	ExtraRootRels  []OpaqueRel
	OpaqueDefaults []OpaqueDefault
}

// CalcPropertiesData holds workbook-level calculation settings from <calcPr>.
type CalcPropertiesData struct {
	Mode           string
	ID             int
	FullCalcOnLoad bool
	ForceFullCalc  bool
	Completed      bool
}

// MergeCellData holds one merged range.
type MergeCellData struct {
	StartAxis string
	EndAxis   string
}

// StyleData is the intermediate representation of a cell style,
// passed between the public API and the ooxml layer.
type StyleData struct {
	FontName   string
	FontColor  string // 8-char ARGB
	FontSize   float64
	FontBold   bool
	FontItalic bool
	FontUL     bool

	FillColor string // 8-char ARGB

	BorderLeftStyle   string // OOXML border style string
	BorderLeftColor   string // 8-char ARGB
	BorderRightStyle  string
	BorderRightColor  string
	BorderTopStyle    string
	BorderTopColor    string
	BorderBottomStyle string
	BorderBottomColor string

	HAlign   string // OOXML horizontal alignment
	VAlign   string // OOXML vertical alignment
	WrapText bool

	NumFmtID int    // built-in number format ID
	NumFmt   string // custom format string
}

// TableDef holds the definition of a table (ListObject).
type TableDef struct {
	Name            string   // internal name
	DisplayName     string   // display name (used in structured references)
	Ref             string   // range reference, e.g. "A1:E20"
	SheetIndex      int      // 0-based index into WorkbookData.Sheets
	Columns         []string // column names in order
	HeaderRowCount  int      // number of header rows (default 1)
	TotalsRowCount  int      // number of totals rows (default 0)
	HasAutoFilter   bool     // true if the table has an <autoFilter> element
	HasActiveFilter bool     // true if table has autoFilter with active filterColumn elements
	Style           *TableStyleData
}

// TableStyleData holds the <tableStyleInfo> attributes for a table.
type TableStyleData struct {
	Name              string
	ShowFirstColumn   bool
	ShowLastColumn    bool
	ShowRowStripes    bool
	ShowColumnStripes bool
}

// ColWidthData holds the width and default style for a range of columns.
type ColWidthData struct {
	Min      int     // 1-based first column
	Max      int     // 1-based last column
	Width    float64 // column width in character units
	HasWidth bool    // width was specified, even if zero
	StyleIdx int     // index into WorkbookData.Styles; 0 = default
}

// SheetData holds the data for a single worksheet.
type SheetData struct {
	Name          string
	State         string // "", "hidden", or "veryHidden"
	RootAttrs     []RawAttr
	Rows          []RowData
	ColWidths     []ColWidthData
	MergeCells    []MergeCellData
	ExtraRels     []OpaqueRel
	ExtraElements []RawElement
	// Freeze is the frozen pane to write. Nil means that the caller does not
	// model it: the preserved <sheetViews> element is written as it is. The
	// reader does not set it; use FrozenPane(ExtraElements) to read the pane
	// of a file.
	Freeze *FreezePane
}

// RowData holds the data for a single row.
type RowData struct {
	Num    int // 1-based
	Height float64
	Hidden bool
	Cells  []CellData
}

// CellData holds the data for a single cell.
type CellData struct {
	Ref             string // e.g. "A1"
	Type            string // "s" (shared string), "b" (bool), "inlineStr", "str", "e", or "" (number)
	Value           string // raw value (SST index for strings, "0"/"1" for bools, float string for numbers)
	HasValue        bool   // true when the cell has a <v> or inline <is> value element
	Formula         string // formula text (empty = no formula)
	FormulaType     string // OOXML formula type, e.g. "array", "shared"
	FormulaRef      string // OOXML formula ref attribute for array/shared formulas
	IsArrayFormula  bool   // true if the formula is a CSE (Ctrl+Shift+Enter) array formula
	IsDynamicArray  bool   // true if the formula uses dynamic-array spill semantics
	IsSpillFollower bool   // true if this is a cached spill follower cell (no formula text, but emit <f ca="1"/> so consumers like Apple Numbers recognize the cached value as part of a dynamic array)
	HasCMMetadata   bool   // true if cell had cm!=0 in OOXML (XLDAPR dynamic-array metadata index)
	SharedIndex     int    // shared formula group index (si attribute); -1 if not a shared formula
	StyleIdx        int    // index into WorkbookData.Styles; 0 = default
}

// OpaqueEntry is a package part werkbook does not parse but preserves across
// open/write round-trips.
type OpaqueEntry struct {
	Path        string
	ContentType string
	Data        []byte
}

// OpaqueRel preserves a relationship entry that werkbook does not interpret.
type OpaqueRel struct {
	ID         string
	Type       string
	Target     string
	TargetMode string
}

// OpaqueDefault preserves a [Content_Types].xml Default mapping for an
// extension that the writer does not synthesize itself.
type OpaqueDefault struct {
	Extension   string
	ContentType string
}
