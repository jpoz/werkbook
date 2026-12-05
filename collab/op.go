package collab

import (
	"fmt"

	werkbook "github.com/jpoz/werkbook"
)

// OpKind is the kind of an op.
type OpKind uint8

const (
	// OpAddSheet adds a sheet after the sheet After (zero: first). The id of
	// the sheet is the ID of the op. Fields: After, Name.
	OpAddSheet OpKind = 1 + iota
	// OpRenameSheet sets the name of a sheet. Last write wins. Fields:
	// Sheet, Name.
	OpRenameSheet
	// OpDeleteSheet hides a sheet. Fields: Sheet.
	OpDeleteSheet
	// OpInsertLines inserts Count rows (or columns, with Cols) after the
	// row After (zero: first). The new rows have the ids ID, ID+1, ...,
	// ID+Count-1. Fields: Sheet, Cols, After, Count.
	OpInsertLines
	// OpDeleteLines hides rows (or columns). Fields: Sheet, Cols, Spans.
	OpDeleteLines
	// OpSetCell sets the content of a cell. Last write wins. Fields: Sheet,
	// Row, Col, Content.
	OpSetCell
	// OpSetStyle sets the style of a cell; nil is the default style. Last
	// write wins, apart from the content. Fields: Sheet, Row, Col, Style.
	OpSetStyle
	opKindEnd
)

func (k OpKind) String() string {
	switch k {
	case OpAddSheet:
		return "AddSheet"
	case OpRenameSheet:
		return "RenameSheet"
	case OpDeleteSheet:
		return "DeleteSheet"
	case OpInsertLines:
		return "InsertLines"
	case OpDeleteLines:
		return "DeleteLines"
	case OpSetCell:
		return "SetCell"
	case OpSetStyle:
		return "SetStyle"
	}
	return fmt.Sprintf("OpKind(%d)", uint8(k))
}

// Op is one change to a document: the unit of the log. Each kind uses some
// of the fields; the comment of the kind lists them. Ops name rows, columns
// and sheets by id, never by position.
type Op struct {
	ID      ID
	Kind    OpKind
	Sheet   ID
	After   ID
	Cols    bool
	Count   uint64
	Spans   []Span
	Row     ID
	Col     ID
	Name    string
	Content Content
	Style   *werkbook.Style
}

// last returns the largest Seq that the op uses: an insert of n rows takes
// n ids.
func (op Op) last() uint64 {
	if op.Kind == OpInsertLines && op.Count > 1 {
		return op.ID.Seq + op.Count - 1
	}
	return op.ID.Seq
}

// check rejects an op that no replica can apply, whatever else it has.
func (op Op) check() error {
	if op.ID.Replica == 0 || op.ID.Seq == 0 {
		return fmt.Errorf("collab: %v op with invalid id %v", op.Kind, op.ID)
	}
	switch op.Kind {
	case OpAddSheet, OpRenameSheet, OpDeleteSheet, OpDeleteLines, OpSetCell, OpSetStyle:
	case OpInsertLines:
		limit := uint64(maxRows)
		if op.Cols {
			limit = maxCols
		}
		if op.Count == 0 || op.Count > limit || op.ID.Seq > ^uint64(0)-op.Count {
			return fmt.Errorf("collab: insert of %d lines", op.Count)
		}
	default:
		return fmt.Errorf("collab: unknown op kind %d", op.Kind)
	}
	if op.Kind == OpSetCell && op.Content.Kind >= kindEnd {
		return fmt.Errorf("collab: unknown content kind %d", op.Content.Kind)
	}
	for _, s := range op.Spans {
		if s.N == 0 || s.Start.Seq == 0 || s.Start.Seq > ^uint64(0)-s.N {
			return fmt.Errorf("collab: invalid span %v+%d", s.Start, s.N)
		}
	}
	return nil
}
