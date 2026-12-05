package collab

import (
	"math"
	"strconv"
	"strings"

	werkbook "github.com/jpoz/werkbook"
	"github.com/jpoz/werkbook/formula"
)

// Kind is the kind of a cell's content.
type Kind uint8

const (
	KindEmpty Kind = iota
	KindNumber
	KindString
	KindBool
	KindError   // an error literal such as #N/A, in Text
	KindFormula // formula text without '=', in Text, with Refs
	kindEnd
)

// Content is what a user put in a cell: a value or a formula. It is never a
// formula result. Results are computed by each replica from the content.
type Content struct {
	Kind   Kind
	Number float64
	Bool   bool
	Text   string
	// Refs has one entry for each reference of a formula, in the sequence
	// that formula.ScanRefs finds them in Text.
	Refs []Ref
}

// Ref is one reference of a formula, with stable ids in place of
// coordinates. The text of the formula keeps the reference as the author
// wrote it; a replica writes it again from the ids against its own row and
// column order (Doc.formulaText). So a reference follows its cells through
// inserts and deletes made by anyone, also ones the author never saw.
type Ref struct {
	// Keep is true for a reference that is kept as written: a reference to
	// a sheet that is not in the document (or a 3D reference), a reference
	// to a whole row or column axis, or one past the last row or column.
	Keep bool
	// Sheet is the sheet of a reference with a sheet name. It is zero for a
	// reference with no sheet name, which refers to the sheet of the
	// formula.
	Sheet ID
	// From and To are the corners in the sequence of the text. A
	// column-only reference (A:C) has no Row ids; a row-only reference
	// (1:3) has no Col ids. To is equal to From for a single cell.
	From, To Point
}

// Point is one corner of a reference.
type Point struct {
	Row, Col       ID
	AbsRow, AbsCol bool
}

// Value returns the content of a Go value: nil, a string, a bool, or a
// number.
func Value(v any) (Content, bool) {
	switch x := v.(type) {
	case nil:
		return Content{}, true
	case string:
		return Content{Kind: KindString, Text: x}, true
	case bool:
		return Content{Kind: KindBool, Bool: x}, true
	case int:
		return Content{Kind: KindNumber, Number: float64(x)}, true
	case int64:
		return Content{Kind: KindNumber, Number: float64(x)}, true
	case float64:
		if math.IsNaN(x) || math.IsInf(x, 0) {
			return Content{}, false
		}
		return Content{Kind: KindNumber, Number: x}, true
	}
	return Content{}, false
}

// equal reports whether two contents are the same.
func (c Content) equal(o Content) bool {
	if c.Kind != o.Kind || c.Text != o.Text || c.Bool != o.Bool || len(c.Refs) != len(o.Refs) {
		return false
	}
	if c.Number != o.Number && !(math.IsNaN(c.Number) && math.IsNaN(o.Number)) {
		return false
	}
	for i := range c.Refs {
		if c.Refs[i] != o.Refs[i] {
			return false
		}
	}
	return true
}

// werkbookValue converts a value content to a werkbook value.
func (c Content) werkbookValue() werkbook.Value {
	switch c.Kind {
	case KindNumber:
		return werkbook.Value{Type: werkbook.TypeNumber, Number: c.Number}
	case KindString:
		return werkbook.Value{Type: werkbook.TypeString, String: c.Text}
	case KindBool:
		return werkbook.Value{Type: werkbook.TypeBool, Bool: c.Bool}
	case KindError:
		return werkbook.Value{Type: werkbook.TypeError, String: c.Text}
	}
	return werkbook.Value{}
}

// valueText is the editor text of a value content.
func (c Content) valueText() string {
	switch c.Kind {
	case KindNumber:
		return strconv.FormatFloat(c.Number, 'g', -1, 64)
	case KindBool:
		return strings.ToUpper(strconv.FormatBool(c.Bool))
	case KindString, KindError:
		return c.Text
	}
	return ""
}

// wholeAxis reports whether a column-only or row-only reference covers the
// whole axis (A:XFD, 1:1048576). Such a reference means "all" and never
// moves, so it is kept as written.
func wholeAxis(site formula.RefSite) bool {
	switch site.Kind {
	case formula.RefCols:
		return min(site.From.Col, site.To.Col) == 1 && max(site.From.Col, site.To.Col) == maxCols
	case formula.RefRows:
		return min(site.From.Row, site.To.Row) == 1 && max(site.From.Row, site.To.Row) == maxRows
	}
	return false
}
