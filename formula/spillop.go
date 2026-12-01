package formula

import "strings"

// This file converts between the two text forms of a spill reference: the
// operator form that a user types (A1#) and the function form that a file
// stores (ANCHORARRAY(A1), with the _xlfn. prefix in the XML). The parser
// reads both forms as the same call.

// ExpandSpillOperator rewrites each spill reference in operator form to the
// function form: SUM(A1#) becomes SUM(ANCHORARRAY(A1)). All other text stays
// byte for byte the same. It returns f unchanged when f has no spill
// operator or cannot be tokenized.
func ExpandSpillOperator(f string) string {
	if strings.IndexByte(f, '#') < 0 {
		return f
	}
	tokens, err := Tokenize(f)
	if err != nil {
		return f
	}
	var b strings.Builder
	last := 0
	for i, tok := range tokens {
		if tok.Type != TokSpill || i == 0 {
			continue
		}
		// The lexer gives TokSpill only directly after a reference token.
		ref := tokens[i-1]
		b.WriteString(f[last:ref.Pos])
		b.WriteString("ANCHORARRAY(")
		b.WriteString(f[ref.Pos:ref.End])
		b.WriteByte(')')
		last = tok.End
	}
	if last == 0 {
		return f
	}
	b.WriteString(f[last:])
	return b.String()
}

// CollapseAnchorArray rewrites each ANCHORARRAY call whose argument is one
// reference to the operator form: SUM(ANCHORARRAY(A1)) becomes SUM(A1#). The
// _xlfn. prefix of the call is accepted. A call with any other argument
// stays as it is. It returns f unchanged when f has no such call or cannot
// be tokenized.
func CollapseAnchorArray(f string) string {
	if len(f) < len("ANCHORARRAY(") {
		return f
	}
	tokens, err := Tokenize(f)
	if err != nil {
		return f
	}
	var b strings.Builder
	last := 0
	for i := 0; i+2 < len(tokens); i++ {
		fn, ref, closing := tokens[i], tokens[i+1], tokens[i+2]
		if fn.Type != TokFunc || ref.Type != TokCellRef || closing.Type != TokRParen {
			continue
		}
		if normalizeFuncName(strings.TrimSuffix(fn.Value, "(")) != "ANCHORARRAY" {
			continue
		}
		// A reference that the spill operator would not follow directly
		// (spaces in the call) keeps the function form.
		if ref.Pos != fn.End || closing.Pos != ref.End {
			continue
		}
		b.WriteString(f[last:fn.Pos])
		b.WriteString(f[ref.Pos:ref.End])
		b.WriteByte('#')
		last = closing.End
		i += 2
	}
	if last == 0 {
		return f
	}
	b.WriteString(f[last:])
	return b.String()
}
