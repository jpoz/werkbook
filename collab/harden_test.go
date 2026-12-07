package collab

import (
	"math"
	"reflect"
	"strings"
	"testing"

	werkbook "github.com/jpoz/werkbook"
)

// A range whose last row was deleted ends at the last row that is left. A
// row inserted directly below that row is outside the range, as a row
// inserted directly below any range is (TestInsertAtRangeEdges). It lands
// before the deleted corner in the order, so "the nearest visible row
// before the corner" is not the end of the range.
func TestShrunkRangeEnd(t *testing.T) {
	tests := []struct {
		name  string
		edits func(r *replica, sh ID)
		want  string
	}{
		{"delete the last row", func(r *replica, sh ID) {
			r.do(r.doc.DeleteRows(sh, 10, 1))
		}, "=SUM(A1:A9)"},
		{"then insert directly below", func(r *replica, sh ID) {
			r.do(r.doc.DeleteRows(sh, 10, 1))
			r.do(r.doc.InsertRows(sh, 10, 1))
			r.do(r.doc.InsertRows(sh, 10, 3))
			r.do(r.doc.InsertRows(sh, 12, 1))
		}, "=SUM(A1:A9)"},
		{"then insert inside", func(r *replica, sh ID) {
			r.do(r.doc.DeleteRows(sh, 10, 1))
			r.do(r.doc.InsertRows(sh, 9, 2))
		}, "=SUM(A1:A11)"},
		{"insert above the last row, then delete it", func(r *replica, sh ID) {
			r.do(r.doc.InsertRows(sh, 10, 1))
			r.do(r.doc.DeleteRows(sh, 11, 1))
		}, "=SUM(A1:A10)"},
		// The range ends at row 9 after the first delete, so a row
		// inserted above row 9 is inside, and stays inside when row 9
		// goes: it was inserted after the corner was deleted, but before
		// the row that made it the end.
		{"delete, insert inside, delete the new last row", func(r *replica, sh ID) {
			r.do(r.doc.DeleteRows(sh, 10, 1))
			r.do(r.doc.InsertRows(sh, 9, 1))
			r.do(r.doc.DeleteRows(sh, 10, 1))
		}, "=SUM(A1:A9)"},
		{"delete, insert below, delete the new last row", func(r *replica, sh ID) {
			r.do(r.doc.DeleteRows(sh, 10, 1))
			r.do(r.doc.InsertRows(sh, 10, 1))
			r.do(r.doc.DeleteRows(sh, 9, 1))
		}, "=SUM(A1:A8)"},
		// A row inserted below the range and deleted again is not an
		// element of the range: it does not pull a later row in.
		{"rows below come and go", func(r *replica, sh ID) {
			r.do(r.doc.DeleteRows(sh, 10, 1))
			r.do(r.doc.InsertRows(sh, 10, 1))
			r.do(r.doc.InsertRows(sh, 10, 1))
			r.do(r.doc.DeleteRows(sh, 11, 1))
		}, "=SUM(A1:A9)"},
		{"delete all rows of the range", func(r *replica, sh ID) {
			r.do(r.doc.DeleteRows(sh, 10, 1))
			r.do(r.doc.InsertRows(sh, 10, 2))
			r.do(r.doc.DeleteRows(sh, 1, 9))
		}, "=SUM(#REF!)"},
		{"the first row is deleted too", func(r *replica, sh ID) {
			r.do(r.doc.DeleteRows(sh, 10, 1))
			r.do(r.doc.DeleteRows(sh, 1, 1))
			r.do(r.doc.InsertRows(sh, 1, 1))
			r.do(r.doc.InsertRows(sh, 10, 1))
		}, "=SUM(A2:A9)"},
	}
	for _, tt := range tests {
		t.Run(tt.name, func(t *testing.T) {
			alice, bob, sh := pair(t)
			// The formula is in column C of row 30, which the edits move.
			alice.set(sh, "C30", "=SUM(A1:A10)")
			sync(t, alice, bob)
			tt.edits(bob, sh)
			sync(t, alice, bob)
			for _, r := range []*replica{alice, bob} {
				got := ""
				for row := 20; row <= 40 && got == ""; row++ {
					got, _ = r.doc.CellInput(sh, row, 3)
				}
				if got != tt.want {
					t.Errorf("replica %d: %q, want %q", r.doc.Replica(), got, tt.want)
				}
			}
		})
	}

	t.Run("columns and reversed corners", func(t *testing.T) {
		alice, bob, sh := pair(t)
		alice.set(sh, "A30", "=SUM(E1:B1)") // the last corner in the order is E
		sync(t, alice, bob)
		bob.do(bob.doc.DeleteCols(sh, 5, 1))
		bob.do(bob.doc.InsertCols(sh, 5, 2))
		sync(t, alice, bob)
		if got := alice.input(sh, "A30"); got != "=SUM(D1:B1)" {
			t.Fatalf("A30 = %q", got)
		}
	})
}

// One op with a Seq near 2^64 must not make the clock of a replica wrap:
// its next ops would use old ids again and lose to every earlier write.
func TestSeqLimit(t *testing.T) {
	alice, _, sh := pair(t)
	alice.set(sh, "A1", 1)
	cell := Op{Kind: OpSetCell, Sheet: sh, Row: ID{Seq: 1}, Col: ID{Seq: 1}, Content: Content{Kind: KindNumber, Number: 7}}
	for _, seq := range []uint64{maxSeq + 1, 1 << 60, math.MaxUint64 - 1, math.MaxUint64} {
		op := cell
		op.ID = ID{Seq: seq, Replica: 666}
		if err := alice.doc.Apply(op); err == nil {
			t.Fatalf("Apply of an op with Seq %d = nil error", seq)
		}
	}
	insert := Op{ID: ID{Seq: maxSeq - 1, Replica: 666}, Kind: OpInsertLines, Sheet: sh, Count: 3}
	if err := alice.doc.Apply(insert); err == nil {
		t.Fatal("Apply of an insert whose ids pass the limit = nil error")
	}
	span := Op{ID: ID{Seq: 9, Replica: 666}, Kind: OpDeleteLines, Sheet: sh, Spans: []Span{{Start: ID{Seq: 1}, N: math.MaxUint64 - 1}}}
	if err := alice.doc.Apply(span); err == nil {
		t.Fatal("Apply of a delete with a span past the limit = nil error")
	}
	if alice.doc.Pending() != 0 {
		t.Fatalf("%d invalid ops were parked", alice.doc.Pending())
	}
	op := alice.do(alice.doc.SetValue(sh, 1, 1, 2))
	if op.ID.Seq > 10 || alice.input(sh, "A1") != "2" {
		t.Fatalf("after the invalid ops: id %v, A1 = %q", op.ID, alice.input(sh, "A1"))
	}

	// The largest valid Seq is taken. The replica then makes no more ops:
	// it gives an error and never an id that was used before.
	last := cell
	last.ID = ID{Seq: maxSeq, Replica: 666}
	if err := alice.doc.Apply(last); err != nil {
		t.Fatal(err)
	}
	if got := alice.input(sh, "A1"); got != "7" {
		t.Fatalf("A1 = %q, want 7", got)
	}
	for i := 0; i < 3; i++ {
		if op, err := alice.doc.SetValue(sh, 1, 1, 3); err == nil {
			t.Fatalf("SetValue at the limit made op %v", op.ID)
		}
		if op, err := alice.doc.InsertRows(sh, 1, 1); err == nil {
			t.Fatalf("InsertRows at the limit made op %v", op.ID)
		}
	}
	if got := alice.input(sh, "A1"); got != "7" {
		t.Fatalf("A1 = %q, want 7", got)
	}
}

// An edit that is refused leaves the clock as it was. Before, the clock
// moved first, so a refused insert of n rows moved it by n.
func TestRefusedEditKeepsClock(t *testing.T) {
	alice, _, sh := pair(t)
	before := alice.do(alice.doc.SetValue(sh, 1, 1, 1))
	refused := []func() (Op, error){
		func() (Op, error) { return alice.doc.InsertRows(sh, 1, math.MaxInt64) },
		func() (Op, error) { return alice.doc.InsertRows(sh, 1, maxRows+1) },
		func() (Op, error) { return alice.doc.InsertCols(sh, 1, maxCols+1) },
		func() (Op, error) { return alice.doc.SetFormula(sh, 1, 1, "="+strings.Repeat("1+", maxFormulaLen)+"1") },
	}
	for i, edit := range refused {
		for k := 0; k < 3; k++ {
			if op, err := edit(); err == nil {
				t.Fatalf("edit %d made op %v", i, op.ID)
			}
		}
	}
	after := alice.do(alice.doc.SetValue(sh, 1, 1, 2))
	if after.ID.Seq != before.ID.Seq+1 {
		t.Fatalf("op after the refused edits has id %v, the op before has %v", after.ID, before.ID)
	}
	if got := alice.input(sh, "A1"); got != "2" {
		t.Fatalf("A1 = %q, want 2", got)
	}
}

func TestFormulaLengthLimit(t *testing.T) {
	alice, bob, sh := pair(t)
	// The limit counts characters, not bytes.
	fits := `="` + strings.Repeat("é", maxFormulaLen-2) + `"`
	if _, err := alice.doc.SetFormula(sh, 1, 1, fits); err != nil {
		t.Fatalf("formula of %d characters: %v", maxFormulaLen, err)
	}
	if _, err := alice.doc.SetFormula(sh, 1, 1, fits+"&A2"); err == nil {
		t.Fatal("formula over the limit = nil error")
	}
	// Every replica refuses the op, so it cannot split them.
	long := Op{ID: ID{Seq: 90, Replica: 9}, Kind: OpSetCell, Sheet: sh, Row: ID{Seq: 2}, Col: ID{Seq: 1},
		Content: Content{Kind: KindFormula, Text: strings.Repeat("A1+", 30000) + "1"}}
	for _, r := range []*replica{alice, bob} {
		if err := r.doc.Apply(long); err == nil {
			t.Fatal("Apply of a formula over the limit = nil error")
		}
		if _, err := r.doc.File(); err != nil {
			t.Fatal(err)
		}
	}
}

// A formula that werkbook refuses must not stop the build for every
// replica. A formula in the limit can pass werkbook's own limit when its
// references are written again: sheet names have no limit yet.
func TestFileSurvivesFormulaThatWerkbookRefuses(t *testing.T) {
	alice, bob, sh := pair(t)
	data := alice.do(alice.doc.AddSheet("Data")).ID
	alice.set(data, "A1", 5)
	alice.set(sh, "A1", "=Data!A1+1")
	alice.set(sh, "A2", "=B2*2")
	alice.set(sh, "B2", 21)
	alice.do(alice.doc.RenameSheet(data, strings.Repeat("n", 70000)))
	sync(t, alice, bob)
	for _, r := range []*replica{alice, bob} {
		f, err := r.doc.File()
		if err != nil {
			t.Fatalf("replica %d: %v", r.doc.Replica(), err)
		}
		ws := f.Sheet("Sheet1")
		if v, _ := ws.GetValue("A1"); v.Type != werkbook.TypeError {
			t.Errorf("replica %d: A1 = %#v, want an error value", r.doc.Replica(), v)
		}
		if v, _ := ws.GetValue("A2"); v.Number != 42 {
			t.Errorf("replica %d: A2 = %#v, want 42", r.doc.Replica(), v)
		}
	}
	// The formula is still in the state: a shorter name brings it back.
	bob.do(bob.doc.RenameSheet(data, "Data"))
	sync(t, alice, bob)
	f, err := alice.doc.File()
	if err != nil {
		t.Fatal(err)
	}
	if v, _ := f.Sheet("Sheet1").GetValue("A1"); v.Number != 6 {
		t.Fatalf("A1 = %#v, want 6", v)
	}
}

// The style of a cell changes only by an op. The caller's style, the op and
// the built file each have their own copy.
func TestStyleIsCopied(t *testing.T) {
	alice, bob, sh := pair(t)
	style := &werkbook.Style{Font: &werkbook.Font{Bold: true}, Fill: &werkbook.Fill{Color: "FFFF00"}}
	op := alice.do(alice.doc.SetStyle(sh, 1, 1, style))
	alice.sendTo(bob)
	want := alice.doc.Dump()

	style.Font.Bold = false // the caller uses its style again
	style.Fill = nil
	if got := alice.doc.Dump(); got != want {
		t.Fatalf("a change to the caller's style changed the document:\n%s", got)
	}
	if op.Style.Font == nil || !op.Style.Font.Bold || op.Style.Fill == nil {
		t.Fatalf("a change to the caller's style changed the op: %+v", op.Style)
	}
	op.Style.Font.Italic = true // the op that was applied, changed later
	alice.out[len(alice.out)-1].Style.Font.Italic = true
	for _, r := range []*replica{alice, bob} {
		if got := r.doc.Dump(); got != want {
			t.Fatalf("replica %d: a change to an applied op changed the document:\n%s", r.doc.Replica(), got)
		}
	}
	f, err := alice.doc.File()
	if err != nil {
		t.Fatal(err)
	}
	built, _ := f.Sheet("Sheet1").GetStyle("A1")
	if built == nil || built.Font == nil || !built.Font.Bold {
		t.Fatalf("style of the built file: %+v", built)
	}
	built.Font.Bold = false
	built.Fill.Color = "000000"
	if got := alice.doc.Dump(); got != want {
		t.Fatalf("a change to the style of the built file changed the document:\n%s", got)
	}
}

// cloneStyle lists the fields of werkbook.Style by hand. This test fails
// when werkbook adds a field that a plain copy would share.
func TestCloneStyleSharesNothing(t *testing.T) {
	if cloneStyle(nil) != nil {
		t.Fatal("cloneStyle(nil) is not nil")
	}
	var plain func(reflect.Type) bool
	plain = func(tp reflect.Type) bool {
		switch tp.Kind() {
		case reflect.Pointer, reflect.Slice, reflect.Map, reflect.Interface, reflect.Chan, reflect.Func:
			return false
		case reflect.Struct:
			for i := 0; i < tp.NumField(); i++ {
				if !plain(tp.Field(i).Type) {
					return false
				}
			}
		case reflect.Array:
			return plain(tp.Elem())
		}
		return true
	}
	style := &werkbook.Style{}
	v := reflect.ValueOf(style).Elem()
	for i := 0; i < v.NumField(); i++ {
		field, name := v.Field(i), v.Type().Field(i).Name
		switch {
		case field.Kind() == reflect.Pointer && plain(field.Type().Elem()):
			field.Set(reflect.New(field.Type().Elem()))
		case !plain(field.Type()):
			t.Fatalf("werkbook.Style.%s (%v) is a kind of field that cloneStyle does not copy", name, field.Type())
		}
	}
	clone := reflect.ValueOf(cloneStyle(style)).Elem()
	for i := 0; i < v.NumField(); i++ {
		if v.Field(i).Kind() == reflect.Pointer && clone.Field(i).Pointer() == v.Field(i).Pointer() {
			t.Fatalf("cloneStyle shares werkbook.Style.%s", v.Type().Field(i).Name)
		}
	}
	if !reflect.DeepEqual(cloneStyle(style), style) {
		t.Fatal("the clone is not equal to the style")
	}
}

// An op that is delivered again while it waits is kept once.
func TestParkedOpIsKeptOnce(t *testing.T) {
	alice := newReplica(t, 1)
	sh := alice.do(alice.doc.AddSheet("S")).ID
	ins := alice.do(alice.doc.InsertRows(sh, 1, 1))
	set := alice.do(alice.doc.SetValue(sh, 1, 1, "x"))
	bob := newReplica(t, 2)
	for i := 0; i < 50; i++ {
		if err := bob.doc.Apply(set, ins); err != nil {
			t.Fatal(err)
		}
	}
	kept := 0
	for _, ops := range bob.doc.waitSheet {
		kept += len(ops)
	}
	for _, byID := range bob.doc.waitLine {
		for _, ops := range byID {
			kept += len(ops)
		}
	}
	if bob.doc.Pending() != 2 || kept != 2 {
		t.Fatalf("pending = %d and %d ops kept, want 2 and 2", bob.doc.Pending(), kept)
	}
	alice.sendTo(bob)
	if bob.doc.Pending() != 0 || bob.input(sh, "A1") != "x" {
		t.Fatalf("pending = %d, A1 = %q", bob.doc.Pending(), bob.input(sh, "A1"))
	}
	if len(bob.doc.waitSheet) != 0 || len(bob.doc.waitLine) != 0 {
		t.Fatalf("ops are still indexed: %d by sheet, %d by line", len(bob.doc.waitSheet), len(bob.doc.waitLine))
	}
}

// An op can wait for several things in turn: its sheet, its row, its
// column, and the sheet, rows and columns of each reference. It is applied
// when the last one arrives, in whatever sequence they come.
func TestParkedOpWaitsForEachDependency(t *testing.T) {
	alice := newReplica(t, 1)
	sh := alice.do(alice.doc.AddSheet("S")).ID
	other := alice.do(alice.doc.AddSheet("Other")).ID
	deps := []Op{
		alice.out[0], alice.out[1],
		alice.do(alice.doc.InsertRows(sh, 3, 2)),
		alice.do(alice.doc.InsertCols(sh, 2, 1)),
		alice.do(alice.doc.InsertRows(other, 1, 4)),
		alice.do(alice.doc.InsertCols(other, 1, 4)),
	}
	// B4 is in the new row and column; the references name new rows and
	// columns of both sheets.
	formula := alice.do(alice.doc.SetFormula(sh, 4, 2, "=SUM(Other!A1:D4)+B3+A4"))
	del := alice.do(alice.doc.DeleteRows(sh, 2, 3)) // an old row and the two new rows
	want := alice.doc.Dump()

	for _, order := range [][]int{{0, 1, 2, 3, 4, 5}, {5, 4, 3, 2, 1, 0}, {3, 5, 0, 2, 4, 1}, {1, 4, 5, 2, 3, 0}} {
		bob := newReplica(t, 2)
		if err := bob.doc.Apply(del, formula); err != nil {
			t.Fatal(err)
		}
		for n, i := range order {
			if bob.doc.Pending() == 0 {
				t.Fatalf("order %v: nothing waits after %d of the dependencies", order, n)
			}
			if err := bob.doc.Apply(deps[i]); err != nil {
				t.Fatal(err)
			}
		}
		if bob.doc.Pending() != 0 {
			t.Fatalf("order %v: %d ops still wait", order, bob.doc.Pending())
		}
		if got := bob.doc.Dump(); got != want {
			t.Fatalf("order %v:\n%s--- want ---\n%s", order, got, want)
		}
	}
}

// A chain of ops that each need the one before, delivered last first. Each
// op frees the next one; the cost must not grow with the square of the
// chain (it took 15 seconds for 32,000 ops before the index).
func TestParkedChainInReverse(t *testing.T) {
	n := 20000
	if testing.Short() {
		n = 2000
	}
	alice := newReplica(t, 1)
	sh := alice.do(alice.doc.AddSheet("S")).ID
	for i := 0; i < n; i++ {
		alice.do(alice.doc.InsertRows(sh, 10+i, 1)) // each below the one before
	}
	bob := newReplica(t, 2)
	for i := len(alice.out) - 1; i > 0; i-- {
		if err := bob.doc.Apply(alice.out[i]); err != nil {
			t.Fatal(err)
		}
	}
	if bob.doc.Pending() != n {
		t.Fatalf("pending = %d, want %d", bob.doc.Pending(), n)
	}
	if err := bob.doc.Apply(alice.out[0]); err != nil {
		t.Fatal(err)
	}
	if bob.doc.Pending() != 0 {
		t.Fatalf("pending = %d, want 0", bob.doc.Pending())
	}
	want, _ := alice.doc.sheets[sh].rows.at(9 + n)
	if got, _ := bob.doc.sheets[sh].rows.at(9 + n); got != want {
		t.Fatalf("row %d is %v, want %v", 9+n, got, want)
	}
}
