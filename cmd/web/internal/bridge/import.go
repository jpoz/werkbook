package bridge

import (
	"errors"
	"fmt"
	"strings"
	"unicode/utf16"

	werkbook "github.com/jpoz/werkbook"
)

const labelImport = "Import"

// Import limits.
const (
	// maxImportCells is the largest number of cells with data that
	// ImportCSVSheet writes. ImportCSV has the limit of all cell-level
	// calls (maxOpCells), because it keeps the old state of each cell.
	maxImportCells = 2_000_000
	// detectRows is the number of rows that the search for the delimiter
	// reads.
	detectRows = 50
	// maxSheetNameLen is the limit of Excel for a sheet name, in UTF-16
	// code units.
	maxSheetNameLen = 31
)

// importDelimiters are the field separators that an import accepts, in the
// sequence of preference when the text fits two of them equally well.
var importDelimiters = [...]byte{',', ';', '\t', '|'}

// ImportOptions are the options of ImportCSV and ImportCSVSheet.
type ImportOptions struct {
	// Delimiter is the field separator: ",", ";", a tab or "|". "" means
	// that the bridge finds it from the text.
	Delimiter string `json:"delimiter,omitempty"`
}

// ImportResult is the result of ImportCSV and ImportCSVSheet.
type ImportResult struct {
	History HistoryState `json:"history"`
	// Sheet is the sheet that has the data. For ImportCSVSheet it is the
	// name that the new sheet got.
	Sheet  string      `json:"sheet"`
	Sheets []SheetInfo `json:"sheets"`
	// Range is the range of the data on the sheet.
	Range Range `json:"range"`
	// Changed is the number of cells that were written.
	Changed int `json:"changed"`
	// Skipped is the number of read-only spill cells that were not written.
	Skipped int `json:"skipped"`
	// Clipped is true when a part of the data did not fit on the sheet.
	Clipped bool `json:"clipped"`
	// Delimiter is the field separator that was used.
	Delimiter string `json:"delimiter"`
}

// ImportCSV writes delimited text (CSV) to a sheet, with its first field at
// row, col, as one undo step. It is a text paste with the import rules for
// the fields (importSnapshot): an empty field clears its cell, the styles of
// the cells stay, and a read-only spill cell is skipped. See the rules in
// cmd/web/README.md.
func (s *Session) ImportCSV(sheet string, row, col int, text string, opts ImportOptions) (ImportResult, error) {
	sh, err := s.sheet(sheet)
	if err != nil {
		return ImportResult{}, err
	}
	if _, err := cellRef(row, col); err != nil {
		return ImportResult{}, err
	}
	grid, delim, err := parseImport(text, opts)
	if err != nil {
		return ImportResult{}, err
	}
	grid, clipped := clipGrid(grid, werkbook.MaxRows-row+1, werkbook.MaxColumns-col+1)
	target := Range{Row1: row, Col1: col, Row2: row + len(grid) - 1, Col2: col + gridWidth(grid) - 1}
	if target.cells() > maxOpCells {
		return ImportResult{}, fmt.Errorf("the data has more than %d cells; import it to a new sheet", maxOpCells)
	}

	s.ensureCalculated()
	spills := s.spillRects(sh)
	merges := sheetMerges(sh)
	res := ImportResult{Sheet: sheet, Range: target, Clipped: clipped, Delimiter: delim}
	err = s.mutate(labelImport, func(rec *recorder) error {
		rec.setSheet(sheet)
		rec.setRange(target)
		var err error
		res.Changed, res.Skipped, err = writeFields(rec, sh, target, grid, merges, spills, importSnapshot)
		return err
	})
	if err != nil {
		return ImportResult{}, err
	}
	res.History = s.historyOfLastMutation()
	res.Sheets = s.Sheets()
	return res, nil
}

// ImportCSVSheet adds a sheet at the end of the workbook and writes
// delimited text (CSV) to it from A1, as one undo step. name is a suggestion
// for the name of the sheet (usually the file name); see importSheetName.
//
// The step keeps no old cell state, so the call has a higher limit than the
// cell-level calls. An import that is above the cost limit of the history
// still runs; it clears the history, as a large structural step does.
func (s *Session) ImportCSVSheet(name, text string, opts ImportOptions) (ImportResult, error) {
	grid, delim, err := parseImport(text, opts)
	if err != nil {
		return ImportResult{}, err
	}
	grid, clipped := clipGrid(grid, werkbook.MaxRows, werkbook.MaxColumns)
	ch := &sheetImportChange{name: s.importSheetName(name), rows: grid}
	for _, row := range grid {
		for _, field := range row {
			if field != "" {
				ch.cells++
			}
		}
	}
	if ch.cells > maxImportCells {
		return ImportResult{}, fmt.Errorf("the data has more than %d cells", maxImportCells)
	}

	err = s.mutate(labelImport, func(rec *recorder) error {
		sh, err := s.file.NewSheet(ch.name)
		if err != nil {
			return err
		}
		// From here a failure removes the sheet again (rollback).
		rec.other = append(rec.other, ch)
		// After an undo the sheet is gone; the step then shows the last sheet.
		rec.undoSheet, rec.redoSheet = "", ch.name
		return ch.fill(sh)
	})
	if err != nil {
		return ImportResult{}, err
	}
	return ImportResult{
		History:   s.historyOfLastMutation(),
		Sheet:     ch.name,
		Sheets:    s.Sheets(),
		Range:     Range{Row1: 1, Col1: 1, Row2: len(grid), Col2: gridWidth(grid)},
		Changed:   ch.cells,
		Clipped:   clipped,
		Delimiter: delim,
	}, nil
}

// sheetImportChange is the step of ImportCSVSheet: a new sheet with the
// fields of the text. An undo removes the sheet, so the change holds no old
// cell state. It keeps the fields for a redo.
type sheetImportChange struct {
	name  string
	rows  [][]string
	cells int // fields that are not empty
}

func (c *sheetImportChange) cost() int    { return c.cells }
func (c *sheetImportChange) recalc() bool { return true }

func (c *sheetImportChange) apply(s *Session, redo bool) error {
	if !redo {
		s.clipboardSheetGone(c.name)
		return s.file.DeleteSheet(c.name)
	}
	sh, err := s.file.NewSheet(c.name)
	if err != nil {
		return err
	}
	s.file.BeginBatchWrite()
	defer s.file.EndBatchWrite()
	return c.fill(sh)
}

// fill writes the fields to the new sheet, from A1.
func (c *sheetImportChange) fill(sh *werkbook.Sheet) error {
	for i, row := range c.rows {
		for j, field := range row {
			if field == "" {
				continue
			}
			if err := sh.RestoreCell(j+1, i+1, importSnapshot(werkbook.CellSnapshot{}, field)); err != nil {
				return err
			}
		}
	}
	return nil
}

// importSnapshot is inputSnapshot for a field of imported text. The input
// rules are for text that a user types. Three of their effects would change
// the data of a file, so a field keeps its text as it is when:
//   - it starts with an apostrophe (the input rules remove it);
//   - it is a number with leading zeros, such as a postal code or an id
//     ("02134");
//   - it is a number with more than 15 significant digits, which a cell
//     cannot hold exactly (a card number, a long id).
func importSnapshot(base werkbook.CellSnapshot, field string) werkbook.CellSnapshot {
	if importKeepsText(field) {
		return base.WithValue(werkbook.Value{Type: werkbook.TypeString, String: field})
	}
	return inputSnapshot(base, field)
}

func importKeepsText(field string) bool {
	if strings.HasPrefix(field, "'") {
		return true
	}
	t := strings.TrimSpace(field)
	if _, ok := parseNumber(t); !ok {
		return false
	}
	t = strings.TrimLeft(t, "+-")
	if len(t) >= 2 && t[0] == '0' && t[1] >= '0' && t[1] <= '9' {
		return true
	}
	digits := 0
	for i := 0; i < len(t) && t[i] != 'e' && t[i] != 'E'; i++ {
		// Zeros before the first other digit are not significant.
		if t[i] >= '1' && t[i] <= '9' || t[i] == '0' && digits > 0 {
			digits++
		}
	}
	return digits > 15
}

// parseImport decodes the text of an import. It returns the fields and the
// delimiter that was used. Empty rows at the end of the text and empty
// columns at its right are not part of the data. Text with no data is an
// error.
func parseImport(text string, opts ImportOptions) ([][]string, string, error) {
	// A byte order mark is not data.
	text = strings.TrimPrefix(text, "\xEF\xBB\xBF")
	var delim byte
	switch {
	case opts.Delimiter == "":
		delim = detectDelimiter(text)
	case len(opts.Delimiter) == 1 && strings.IndexByte(string(importDelimiters[:]), opts.Delimiter[0]) >= 0:
		delim = opts.Delimiter[0]
	default:
		return nil, "", errors.New(`the delimiter must be ",", ";", a tab or "|"`)
	}
	grid := parseDelimited(text, delim, 0)

	// The data is the rows and columns to the last field that is not empty.
	height, width := 0, 0
	for i, row := range grid {
		for j := len(row) - 1; j >= 0; j-- {
			if row[j] != "" {
				height = i + 1
				width = max(width, j+1)
				break
			}
		}
	}
	if height == 0 {
		return nil, "", errors.New("the text has no data")
	}
	grid, _ = clipGrid(grid, height, width)
	return grid, string(delim), nil
}

// detectDelimiter finds the field separator of delimited text from its first
// rows: the delimiter that gives the same number of fields (two or more) on
// the largest part of the rows. When two delimiters are equal on that, the
// one that gives more fields is used. Text with one column gives a comma.
func detectDelimiter(text string) byte {
	best := importDelimiters[0]
	bestShare, bestWidth := 0.0, 0
	for _, d := range importDelimiters {
		counts := map[int]int{}
		total := 0
		for _, row := range parseDelimited(text, d, detectRows) {
			if len(row) == 1 && row[0] == "" {
				continue // an empty line
			}
			counts[len(row)]++
			total++
		}
		// The most frequent number of fields; the larger number on a tie.
		width, n := 0, 0
		for w, c := range counts {
			if c > n || (c == n && w > width) {
				width, n = w, c
			}
		}
		if width < 2 {
			continue
		}
		share := float64(n) / float64(total)
		if share > bestShare || (share == bestShare && width > bestWidth) {
			best, bestShare, bestWidth = d, share, width
		}
	}
	return best
}

// clipGrid limits a grid to maxRows rows and maxCols columns. It reports
// whether a field that is not empty was removed.
func clipGrid(grid [][]string, maxRows, maxCols int) ([][]string, bool) {
	clipped := false
	hasData := func(row []string) bool {
		for _, field := range row {
			if field != "" {
				return true
			}
		}
		return false
	}
	if len(grid) > maxRows {
		for _, row := range grid[maxRows:] {
			clipped = clipped || hasData(row)
		}
		grid = grid[:maxRows]
	}
	for i, row := range grid {
		if len(row) > maxCols {
			clipped = clipped || hasData(row[maxCols:])
			grid[i] = row[:maxCols]
		}
	}
	return grid, clipped
}

func gridWidth(grid [][]string) int {
	w := 0
	for _, row := range grid {
		w = max(w, len(row))
	}
	return w
}

// importSheetName makes the name of the sheet of an import from the name
// that the caller suggests. The characters that Excel does not permit in a
// sheet name become "_", the name is cut to 31 characters, and an empty name
// becomes "Import". When a sheet has the name already (letter case is not
// important), the name gets a number: "data (2)".
func (s *Session) importSheetName(name string) string {
	var b strings.Builder
	for _, r := range name {
		if strings.ContainsRune(`\/?*[]:`, r) || r < 0x20 || r == 0x7f {
			r = '_'
		}
		b.WriteRune(r)
	}
	// A sheet name cannot start or end with an apostrophe.
	trim := func(name string) string { return strings.Trim(name, " '") }
	base := trim(cutUTF16(trim(b.String()), maxSheetNameLen))
	if base == "" {
		base = "Import"
	}

	taken := func(name string) bool {
		for _, have := range s.file.SheetNames() {
			if strings.EqualFold(have, name) {
				return true
			}
		}
		return false
	}
	name = base
	for n := 2; taken(name); n++ {
		suffix := fmt.Sprintf(" (%d)", n)
		name = trim(cutUTF16(base, maxSheetNameLen-len(suffix))) + suffix
	}
	return name
}

// cutUTF16 cuts a string to at most n UTF-16 code units and keeps each
// character whole.
func cutUTF16(s string, n int) string {
	units := 0
	for i, r := range s {
		units += utf16.RuneLen(r)
		if units > n {
			return s[:i]
		}
	}
	return s
}
