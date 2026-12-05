package collab

import (
	"encoding/json"
	"fmt"

	werkbook "github.com/jpoz/werkbook"
)

// File builds a werkbook file from the visible state and calculates it.
// Each replica calculates for itself: formula results are never in the log.
//
// This is a full build. An editor that keeps a File open applies each op
// to it instead; that belongs to the integration with the web editor.
func (d *Doc) File() (*werkbook.File, error) {
	sheets := d.Sheets()
	f := werkbook.New()
	if len(sheets) == 0 {
		// Possible when two replicas delete the last two sheets at the
		// same time. A workbook needs a sheet.
		return f, nil
	}
	if err := f.SetSheetName("Sheet1", sheets[0].Name); err != nil {
		return nil, fmt.Errorf("collab: sheet %q: %w", sheets[0].Name, err)
	}
	for _, s := range sheets[1:] {
		if _, err := f.NewSheet(s.Name); err != nil {
			return nil, fmt.Errorf("collab: sheet %q: %w", s.Name, err)
		}
	}
	names := d.names()
	cells := d.visibleCells()
	f.BeginBatchWrite()
	err := d.writeCells(f, sheets, names, cells)
	f.EndBatchWrite()
	if err != nil {
		return nil, err
	}
	f.Recalculate()
	return f, nil
}

func (d *Doc) writeCells(f *werkbook.File, sheets []SheetInfo, names map[ID]string, cells map[ID][]visibleCell) error {
	for _, s := range sheets {
		ws := f.Sheet(s.Name)
		for _, c := range cells[s.ID] {
			ref, err := werkbook.CoordinatesToCellName(c.col, c.row)
			if err != nil {
				return err
			}
			switch content := c.state.content; content.Kind {
			case KindEmpty:
			case KindFormula:
				err = ws.SetFormula(ref, d.formulaText(c.sheet, content, names))
			default:
				err = ws.SetValue(ref, content.werkbookValue())
			}
			if err == nil && c.state.style != nil {
				err = ws.SetStyle(ref, c.state.style)
			}
			if err != nil {
				return fmt.Errorf("collab: %s!%s: %w", s.Name, ref, err)
			}
		}
	}
	return nil
}

// styleKey is a stable text form of a style, for Dump.
func styleKey(s *werkbook.Style) string {
	b, _ := json.Marshal(s)
	return string(b)
}
