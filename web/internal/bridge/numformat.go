package bridge

import (
	"errors"
	"fmt"
	"strings"
	"unicode/utf16"

	werkbook "github.com/jpoz/werkbook"
)

const (
	generalFormatCode = "General"
	textFormatCode    = "@"
	// textFormatID is the built-in number format ID of the Text format.
	textFormatID = 49
	// maxFormatCodeLen is the limit of Excel for a number format code, in
	// UTF-16 code units.
	maxFormatCodeLen = 255
)

// Sample values for FormatPreview: a number, a part of one (for a percent
// format) and a date with a time (14 March 2025, 13:30:55).
const (
	sampleNumber  = 1234.567
	samplePercent = 0.1234
	sampleDate    = 45730.56313657407
)

// builtinNumFmtIDs maps a format code to its built-in number format ID. A
// code of the table is stored by its ID, as Excel does.
var builtinNumFmtIDs = func() map[string]int {
	ids := make(map[string]int, len(builtinNumFmts))
	for id, code := range builtinNumFmts {
		ids[code] = id
	}
	return ids
}()

// isTextFormat reports whether a style has the Text format.
func isTextFormat(st *werkbook.Style) bool {
	if st == nil {
		return false
	}
	if st.NumFmt != "" {
		return st.NumFmt == textFormatCode
	}
	return st.NumFmtID == textFormatID
}

// formatCodeOf returns the number format code of a style: the code that the
// file has, the code of a built-in format, or "General".
func formatCodeOf(st *werkbook.Style) string {
	switch {
	case st == nil:
		return generalFormatCode
	case isTextFormat(st):
		return textFormatCode
	case st.NumFmt != "":
		if strings.EqualFold(st.NumFmt, generalFormatCode) {
			return generalFormatCode
		}
		return st.NumFmt
	}
	if code, ok := builtinNumFmts[st.NumFmtID]; ok {
		return code
	}
	return generalFormatCode
}

// checkFormatCode validates a number format code of a caller and returns
// its stored form: the code, or the ID of a built-in format. The general
// format is the code "" with the ID 0.
func checkFormatCode(code string) (stored string, id int, err error) {
	code = strings.TrimSpace(code)
	switch {
	case code == "":
		return "", 0, errors.New("the format code is empty")
	case strings.EqualFold(code, generalFormatCode):
		return "", 0, nil
	case code == textFormatCode:
		return "", textFormatID, nil
	case len(utf16.Encode([]rune(code))) > maxFormatCodeLen:
		return "", 0, fmt.Errorf("the format code has more than %d characters", maxFormatCodeLen)
	}
	// The format engine is the judge: a code that it cannot use for a
	// positive number, a negative number and zero is not valid.
	f := newFormatter(false)
	for _, n := range []float64{sampleNumber, -sampleNumber, 0} {
		if _, ok := f.format(n, code); !ok {
			return "", 0, fmt.Errorf("the format code %q is not valid", code)
		}
	}
	if id, ok := builtinNumFmtIDs[code]; ok {
		return "", id, nil
	}
	return code, 0, nil
}

// CellFormat is the result of CellFormat.
type CellFormat struct {
	// Code is the number format code of the cell; "General" for the general
	// format.
	Code string `json:"code"`
}

// CellFormat returns the number format code of a cell. A cell that does not
// exist has the general format.
func (s *Session) CellFormat(sheet string, row, col int) (CellFormat, error) {
	sh, err := s.sheet(sheet)
	if err != nil {
		return CellFormat{}, err
	}
	if _, err := cellRef(row, col); err != nil {
		return CellFormat{}, err
	}
	return CellFormat{Code: formatCodeOf(sh.SnapshotCell(col, row).Style())}, nil
}

// PreviewCell is the cell whose value FormatPreview shows.
type PreviewCell struct {
	Sheet    string
	Row, Col int
}

// FormatPreview is the result of FormatPreview.
type FormatPreview struct {
	// Display is the text that the value shows with the format code.
	Display string `json:"display"`
	// Sample is true when the value is a sample value: no cell was given,
	// or the cell has no number.
	Sample bool `json:"sample"`
}

// FormatPreview returns the display text that a number format code gives:
// for the number of a cell, or for a sample value when cell is nil or the
// cell has no number (text shows as it is with each format). The sample is a
// date for a date or time format. It fails for a code that SetStyle rejects.
func (s *Session) FormatPreview(code string, cell *PreviewCell) (FormatPreview, error) {
	stored, id, err := checkFormatCode(code)
	if err != nil {
		return FormatPreview{}, err
	}
	st := &werkbook.Style{NumFmt: stored, NumFmtID: id}

	v := werkbook.Value{}
	if cell != nil {
		sh, err := s.sheet(cell.Sheet)
		if err != nil {
			return FormatPreview{}, err
		}
		ref, err := cellRef(cell.Row, cell.Col)
		if err != nil {
			return FormatPreview{}, err
		}
		s.ensureCalculated()
		if v, err = sh.GetValue(ref); err != nil {
			return FormatPreview{}, fmt.Errorf("read %s: %w", ref, err)
		}
	}
	res := FormatPreview{}
	if v.Type != werkbook.TypeNumber {
		res.Sample = true
		v = werkbook.Value{Type: werkbook.TypeNumber, Number: sampleNumber}
		switch {
		case werkbook.IsDateFormat(st.NumFmt, st.NumFmtID):
			v.Number = sampleDate
		case strings.Contains(formatCodeOf(st), "%"):
			v.Number = samplePercent
		}
	}
	res.Display = newFormatter(s.file.Date1904()).display(v, st)
	return res, nil
}
