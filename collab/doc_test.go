package collab

import (
	"strings"
	"testing"

	werkbook "github.com/jpoz/werkbook"
)

// replica is a Doc in a test, with the ops it made.
type replica struct {
	t   *testing.T
	doc *Doc
	out []Op
}

func newReplica(t *testing.T, id ReplicaID) *replica {
	t.Helper()
	d, err := New(id)
	if err != nil {
		t.Fatal(err)
	}
	return &replica{t: t, doc: d}
}

// do records the op of a local edit and fails the test on an error.
func (r *replica) do(op Op, err error) Op {
	r.t.Helper()
	if err != nil {
		r.t.Fatal(err)
	}
	r.out = append(r.out, op)
	return op
}

// sendTo applies the ops of r that the other replica has not had yet.
func (r *replica) sendTo(o *replica) {
	r.t.Helper()
	if err := o.doc.Apply(r.out...); err != nil {
		r.t.Fatal(err)
	}
}

func (r *replica) input(sheet ID, ref string) string {
	r.t.Helper()
	col, row, err := werkbook.CellNameToCoordinates(ref)
	if err != nil {
		r.t.Fatal(err)
	}
	s, err := r.doc.CellInput(sheet, row, col)
	if err != nil {
		r.t.Fatal(err)
	}
	return s
}

func (r *replica) set(sheet ID, ref string, v any) {
	r.t.Helper()
	col, row, err := werkbook.CellNameToCoordinates(ref)
	if err != nil {
		r.t.Fatal(err)
	}
	if s, ok := v.(string); ok && strings.HasPrefix(s, "=") {
		r.do(r.doc.SetFormula(sheet, row, col, s))
		return
	}
	r.do(r.doc.SetValue(sheet, row, col, v))
}

// pair returns two replicas that share a document with one sheet.
func pair(t *testing.T) (alice, bob *replica, sheet ID) {
	t.Helper()
	alice, bob = newReplica(t, 1), newReplica(t, 2)
	sheet = alice.do(alice.doc.AddSheet("Sheet1")).ID
	alice.sendTo(bob)
	return alice, bob, sheet
}

func sync(t *testing.T, rs ...*replica) {
	t.Helper()
	for _, a := range rs {
		for _, b := range rs {
			if a != b {
				a.sendTo(b)
			}
		}
	}
	want := rs[0].doc.Dump()
	for _, r := range rs[1:] {
		if got := r.doc.Dump(); got != want {
			t.Fatalf("replicas differ:\n%s\n---\n%s", want, got)
		}
		if r.doc.Pending() != 0 {
			t.Fatalf("replica %d has %d parked ops", r.doc.Replica(), r.doc.Pending())
		}
	}
}

// The case that last-write-wins by coordinate gets wrong: Alice edits B10
// and writes a formula over A1:A10 while Bob inserts a row at 5. Both edits
// must follow the rows.
func TestConcurrentInsertKeepsIntent(t *testing.T) {
	alice, bob, sh := pair(t)
	alice.set(sh, "B10", "x")
	alice.set(sh, "A12", "=SUM(A1:A10)")
	bob.do(bob.doc.InsertRows(sh, 5, 1))
	sync(t, alice, bob)

	for _, r := range []*replica{alice, bob} {
		if got := r.input(sh, "B11"); got != "x" {
			t.Errorf("replica %d: B11 = %q, want x", r.doc.Replica(), got)
		}
		if got := r.input(sh, "A13"); got != "=SUM(A1:A11)" {
			t.Errorf("replica %d: A13 = %q, want =SUM(A1:A11)", r.doc.Replica(), got)
		}
	}
}

func TestInsertAtRangeEdges(t *testing.T) {
	alice, bob, sh := pair(t)
	alice.set(sh, "C1", "=SUM(A2:A4)")
	sync(t, alice, bob)

	bob.do(bob.doc.InsertRows(sh, 2, 1)) // above the range: it moves
	sync(t, alice, bob)
	if got := alice.input(sh, "C1"); got != "=SUM(A3:A5)" {
		t.Fatalf("after insert above: %q", got)
	}
	bob.do(bob.doc.InsertRows(sh, 6, 2)) // directly below the range: no change
	sync(t, alice, bob)
	if got := alice.input(sh, "C1"); got != "=SUM(A3:A5)" {
		t.Fatalf("after insert below: %q", got)
	}
	bob.do(bob.doc.InsertRows(sh, 4, 1)) // inside the range: it grows
	sync(t, alice, bob)
	if got := alice.input(sh, "C1"); got != "=SUM(A3:A6)" {
		t.Fatalf("after insert inside: %q", got)
	}
}

func TestDeletedReferences(t *testing.T) {
	alice, bob, sh := pair(t)
	alice.set(sh, "E20", "=SUM(A2:A10)+A3+$B$12+SUM(C5:C6)")
	bob.do(bob.doc.DeleteRows(sh, 1, 3))
	bob.do(bob.doc.DeleteRows(sh, 2, 2)) // the old rows 5 and 6
	sync(t, alice, bob)

	// Old rows 1-3 and 5-6 are gone; E20 is now at E15. A2:A10 lost its
	// first two and two inner rows: old rows 4 and 7-10 are left, now 1..5.
	// A3 is gone. $B$12 moved to row 7. C5:C6 is gone completely.
	want := "=SUM(A1:A5)+#REF!+$B$7+SUM(#REF!)"
	for _, r := range []*replica{alice, bob} {
		if got := r.input(sh, "E15"); got != want {
			t.Errorf("replica %d: E15 = %q, want %q", r.doc.Replica(), got, want)
		}
	}
}

func TestEditInDeletedRowIsHidden(t *testing.T) {
	alice, bob, sh := pair(t)
	alice.set(sh, "A5", "lost")
	alice.set(sh, "A6", "kept")
	bob.do(bob.doc.DeleteRows(sh, 5, 1))
	sync(t, alice, bob)
	if got := bob.input(sh, "A5"); got != "kept" {
		t.Fatalf("A5 = %q, want kept", got)
	}
}

func TestConcurrentWritesSameCell(t *testing.T) {
	alice, bob, sh := pair(t)
	alice.set(sh, "A1", "alice")
	bob.set(sh, "A1", "bob")
	sync(t, alice, bob)
	// Same Seq: the larger replica id wins.
	if got := alice.input(sh, "A1"); got != "bob" {
		t.Fatalf("A1 = %q, want bob", got)
	}
	// A write made after seeing the other one always wins.
	alice.set(sh, "A1", "alice again")
	sync(t, alice, bob)
	if got := bob.input(sh, "A1"); got != "alice again" {
		t.Fatalf("A1 = %q", got)
	}
}

func TestStyleAndContentAreSeparate(t *testing.T) {
	alice, bob, sh := pair(t)
	alice.set(sh, "A1", 42)
	bob.do(bob.doc.SetStyle(sh, 1, 1, &werkbook.Style{Font: &werkbook.Font{Bold: true}}))
	sync(t, alice, bob)
	f, err := alice.doc.File()
	if err != nil {
		t.Fatal(err)
	}
	v, _ := f.Sheet("Sheet1").GetValue("A1")
	st, _ := f.Sheet("Sheet1").GetStyle("A1")
	if v.Number != 42 || st == nil || st.Font == nil || !st.Font.Bold {
		t.Fatalf("A1 = %v, style %+v", v, st)
	}
}

func TestRenameSheetFollowsFormulas(t *testing.T) {
	alice, bob, sh := pair(t)
	data := alice.do(alice.doc.AddSheet("Data")).ID
	alice.set(data, "A1", 5)
	alice.set(sh, "A1", "=Data!A1*2")
	sync(t, alice, bob)
	bob.do(bob.doc.RenameSheet(data, "My Inputs"))
	bob.do(bob.doc.InsertRows(data, 1, 1))
	sync(t, alice, bob)
	if got := alice.input(sh, "A1"); got != "='My Inputs'!A2*2" {
		t.Fatalf("A1 = %q", got)
	}
	f, err := alice.doc.File()
	if err != nil {
		t.Fatal(err)
	}
	if v, _ := f.Sheet("Sheet1").GetValue("A1"); v.Number != 10 {
		t.Fatalf("A1 value = %v", v)
	}

	alice.do(alice.doc.DeleteSheet(data))
	sync(t, alice, bob)
	if got := bob.input(sh, "A1"); got != "=#REF!*2" {
		t.Fatalf("A1 after delete = %q", got)
	}
}

func TestSameSheetNameAtOnce(t *testing.T) {
	alice, bob, _ := pair(t)
	a := alice.do(alice.doc.AddSheet("Budget")).ID
	b := bob.do(bob.doc.AddSheet("Budget")).ID
	sync(t, alice, bob)
	got := map[ID]string{}
	for _, s := range alice.doc.Sheets() {
		got[s.ID] = s.Name
	}
	if !(got[a] == "Budget" && got[b] == "Budget (2)") && !(got[b] == "Budget" && got[a] == "Budget (2)") {
		t.Fatalf("sheets = %v", alice.doc.Sheets())
	}
	if _, err := alice.doc.File(); err != nil {
		t.Fatal(err)
	}
}

func TestOutOfOrderDeliveryParks(t *testing.T) {
	alice, bob, sh := pair(t)
	ins := alice.do(alice.doc.InsertRows(sh, 1, 2))
	set := alice.do(alice.doc.SetValue(sh, 2, 1, "new row"))
	if err := bob.doc.Apply(set); err != nil {
		t.Fatal(err)
	}
	if bob.doc.Pending() != 1 {
		t.Fatalf("pending = %d, want 1", bob.doc.Pending())
	}
	if err := bob.doc.Apply(ins, ins, set); err != nil {
		t.Fatal(err)
	}
	if bob.doc.Pending() != 0 || bob.input(sh, "A2") != "new row" {
		t.Fatalf("pending %d, A2 %q", bob.doc.Pending(), bob.input(sh, "A2"))
	}
}

func TestFileCalculates(t *testing.T) {
	alice, bob, sh := pair(t)
	for i := 1; i <= 10; i++ {
		alice.do(alice.doc.SetValue(sh, i, 1, i))
	}
	alice.set(sh, "B1", "=SUM(A1:A10)")
	bob.do(bob.doc.InsertRows(sh, 3, 1))
	bob.set(sh, "A3", 100)
	sync(t, alice, bob)
	f, err := bob.doc.File()
	if err != nil {
		t.Fatal(err)
	}
	formulaText, _ := f.Sheet("Sheet1").GetFormula("B1")
	v, _ := f.Sheet("Sheet1").GetValue("B1")
	if formulaText != "SUM(A1:A11)" || v.Number != 155 {
		t.Fatalf("B1 = %q -> %v", formulaText, v)
	}
}

func TestInvalidOps(t *testing.T) {
	d, _ := New(1)
	bad := []Op{
		{Kind: OpSetCell},                                 // no id
		{ID: ID{Seq: 1, Replica: 2}, Kind: 99},            // unknown kind
		{ID: ID{Seq: 1, Replica: 2}, Kind: OpInsertLines}, // no count
		{ID: ID{Seq: 1, Replica: 2}, Kind: OpInsertLines, Count: maxRows + 1},
		{ID: ID{Seq: 1, Replica: 2}, Kind: OpDeleteLines, Spans: []Span{{Start: ID{Seq: 1}}}},
	}
	for _, op := range bad {
		if err := d.Apply(op); err == nil {
			t.Errorf("Apply(%+v) = nil, want an error", op)
		}
	}
	if d.Pending() != 0 {
		t.Fatalf("invalid ops were parked")
	}
	if _, err := New(0); err == nil {
		t.Fatal("New(0) = nil error")
	}
}
