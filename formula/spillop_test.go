package formula

import (
	"strings"
	"testing"
)

func TestLexSpillOperator(t *testing.T) {
	types := func(t *testing.T, src string) []TokenType {
		t.Helper()
		tokens, err := Tokenize(src)
		if err != nil {
			t.Fatalf("Tokenize(%q): %v", src, err)
		}
		out := make([]TokenType, 0, len(tokens))
		for _, tok := range tokens {
			out = append(out, tok.Type)
		}
		return out
	}
	tests := []struct {
		src  string
		want []TokenType
	}{
		{"A1#", []TokenType{TokCellRef, TokSpill, TokEOF}},
		{"$Q$11#", []TokenType{TokCellRef, TokSpill, TokEOF}},
		{"Sheet2!A1#", []TokenType{TokCellRef, TokSpill, TokEOF}},
		{"'My sheet'!A1#", []TokenType{TokCellRef, TokSpill, TokEOF}},
		{"SUM(A1#)", []TokenType{TokFunc, TokCellRef, TokSpill, TokRParen, TokEOF}},
		{"A1#+1", []TokenType{TokCellRef, TokSpill, TokOp, TokNumber, TokEOF}},
		// An error literal keeps its meaning where no reference is before it.
		{"#N/A", []TokenType{TokError, TokEOF}},
		{"A1+#REF!", []TokenType{TokCellRef, TokOp, TokError, TokEOF}},
		{"IF(A1,#N/A,1)", []TokenType{TokFunc, TokCellRef, TokComma, TokError, TokComma, TokNumber, TokRParen, TokEOF}},
		// A space before '#' makes it an error literal: an intersection with
		// an error value, as before.
		{"A1 #REF!", []TokenType{TokCellRef, TokError, TokEOF}},
		// An error literal directly after a reference has the tokens that it
		// had before the operator existed (the parser rejects the text).
		{"A1#REF!", []TokenType{TokCellRef, TokError, TokEOF}},
		{"A1#N/A", []TokenType{TokCellRef, TokError, TokEOF}},
		// Letters after the operator that make no error literal.
		{"A1#*N1", []TokenType{TokCellRef, TokSpill, TokOp, TokCellRef, TokEOF}},
	}
	for _, tt := range tests {
		got := types(t, tt.src)
		if len(got) != len(tt.want) {
			t.Errorf("Tokenize(%q) = %v, want %v", tt.src, got, tt.want)
			continue
		}
		for i := range got {
			if got[i] != tt.want[i] {
				t.Errorf("Tokenize(%q) = %v, want %v", tt.src, got, tt.want)
				break
			}
		}
	}

	// A '#' that follows no reference and starts no error literal stays an error.
	for _, src := range []string{"#", "1#", "SUM(A1)#", `"a"#`, "A1##"} {
		if _, err := Tokenize(src); err == nil {
			t.Errorf("Tokenize(%q): no error", src)
		}
	}
}

func TestParseSpillOperator(t *testing.T) {
	// The operator form and the function form give the same tree.
	pairs := []struct{ op, fn string }{
		{"A1#", "ANCHORARRAY(A1)"},
		{"$Q$11#", "ANCHORARRAY($Q$11)"},
		{"Sheet2!A1#", "ANCHORARRAY(Sheet2!A1)"},
		{"'My sheet'!A1#", "ANCHORARRAY('My sheet'!A1)"},
		{"SUMIF(C:C,Q11#,G:G)", "SUMIF(C:C,ANCHORARRAY(Q11),G:G)"},
		{"COUNTA(Q11#)+ROWS(R11#)", "COUNTA(ANCHORARRAY(Q11))+ROWS(ANCHORARRAY(R11))"},
		// The operator binds tighter than all other operators.
		{"-A1#", "-ANCHORARRAY(A1)"},
		{"A1#%", "ANCHORARRAY(A1)%"},
		{"A1#^2", "ANCHORARRAY(A1)^2"},
		{"A1#&\"x\"", "ANCHORARRAY(A1)&\"x\""},
		{"@A1#", "@ANCHORARRAY(A1)"},
		{"A1:B2#", "A1:ANCHORARRAY(B2)"},
		{"A1# B1:B9", "ANCHORARRAY(A1) B1:B9"},
		{"INDEX(A1#,2)", "INDEX(ANCHORARRAY(A1),2)"},
	}
	for _, p := range pairs {
		op, err := Parse(p.op)
		if err != nil {
			t.Errorf("Parse(%q): %v", p.op, err)
			continue
		}
		fn, err := Parse(p.fn)
		if err != nil {
			t.Errorf("Parse(%q): %v", p.fn, err)
			continue
		}
		if op.String() != fn.String() {
			t.Errorf("Parse(%q) = %s, want the tree of %q: %s", p.op, op, p.fn, fn)
		}
	}
}

func TestExpandSpillOperator(t *testing.T) {
	tests := []struct{ in, want string }{
		{"", ""},
		{"A1+B2", "A1+B2"},
		{"A1#", "ANCHORARRAY(A1)"},
		{"SUMIF(C:C,Q11#,G:G)", "SUMIF(C:C,ANCHORARRAY(Q11),G:G)"},
		{"SUM($Q$11#)/COUNTA(Sheet2!A1#)", "SUM(ANCHORARRAY($Q$11))/COUNTA(ANCHORARRAY(Sheet2!A1))"},
		{"SUM('My sheet'!A1#)", "SUM(ANCHORARRAY('My sheet'!A1))"},
		{" SUM( a1# ) ", " SUM( ANCHORARRAY(a1) ) "},
		// Text that is not the operator stays.
		{`IF(A1="A1#",#N/A,1)`, `IF(A1="A1#",#N/A,1)`},
		{"IFERROR(A1,#REF!)", "IFERROR(A1,#REF!)"},
		{"ANCHORARRAY(A1)", "ANCHORARRAY(A1)"},
		// Text that the lexer does not accept stays.
		{`SUM(A1#,"open`, `SUM(A1#,"open`},
	}
	for _, tt := range tests {
		if got := ExpandSpillOperator(tt.in); got != tt.want {
			t.Errorf("ExpandSpillOperator(%q) = %q, want %q", tt.in, got, tt.want)
		}
	}
}

func TestCollapseAnchorArray(t *testing.T) {
	tests := []struct{ in, want string }{
		{"", ""},
		{"A1+B2", "A1+B2"},
		{"ANCHORARRAY(A1)", "A1#"},
		{"_xlfn.ANCHORARRAY(A1)", "A1#"},
		{"anchorarray($Q$11)", "$Q$11#"},
		{"SUMIF(C:C,ANCHORARRAY(Q11),G:G)", "SUMIF(C:C,Q11#,G:G)"},
		{"SUM(ANCHORARRAY('My sheet'!A1))+ROWS(ANCHORARRAY(B2))", "SUM('My sheet'!A1#)+ROWS(B2#)"},
		// Only a call with one reference has an operator form.
		{"ANCHORARRAY(A1:B2)", "ANCHORARRAY(A1:B2)"},
		{"ANCHORARRAY(INDEX(A:A,2))", "ANCHORARRAY(INDEX(A:A,2))"},
		{"ANCHORARRAY( A1 )", "ANCHORARRAY( A1 )"},
		{`CONCAT("ANCHORARRAY(A1)",B1)`, `CONCAT("ANCHORARRAY(A1)",B1)`},
	}
	for _, tt := range tests {
		got := CollapseAnchorArray(tt.in)
		if got != tt.want {
			t.Errorf("CollapseAnchorArray(%q) = %q, want %q", tt.in, got, tt.want)
		}
		// The operator form expands to the function form again.
		if tt.want != tt.in {
			back := ExpandSpillOperator(got)
			if want := strings.ToUpper(StripXlfnPrefixes(tt.in)); strings.ToUpper(back) != want {
				t.Errorf("ExpandSpillOperator(%q) = %q, want %q in any letter case", got, back, want)
			}
		}
	}
}

func TestSpillOperatorIsDynamicArrayFormula(t *testing.T) {
	for f, want := range map[string]bool{
		"SUMIF(C:C,Q11#,G:G)": true,
		"Q11#":                true,
		"SUMIF(C:C,Q11,G:G)":  false,
		"IFERROR(A1,#N/A)":    false,
	} {
		if got := IsDynamicArrayFormula(f); got != want {
			t.Errorf("IsDynamicArrayFormula(%q) = %v, want %v", f, got, want)
		}
	}
}

func TestSpillOperatorWithPrefixes(t *testing.T) {
	// The write path of a file: the operator has the prefixed function form.
	got := AddXlpmPrefixes(AddXlfnPrefixes(ExpandSpillOperator("SUMIF(C:C,Q11#,G:G)")))
	if want := "SUMIF(C:C,_xlfn.ANCHORARRAY(Q11),G:G)"; got != want {
		t.Errorf("got %q, want %q", got, want)
	}
	// The other token rewrites keep an operator that is in the text.
	if got := AddXlfnPrefixes("UNIQUE(Q11#)"); got != "_xlfn.UNIQUE(Q11#)" {
		t.Errorf("AddXlfnPrefixes kept %q", got)
	}
	if got := StripXlfnPrefixes("_xlfn.UNIQUE(Q11#)"); got != "UNIQUE(Q11#)" {
		t.Errorf("StripXlfnPrefixes gave %q", got)
	}
}
