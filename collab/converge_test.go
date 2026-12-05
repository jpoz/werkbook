package collab

import (
	"fmt"
	"math/rand"
	"strings"
	"testing"

	werkbook "github.com/jpoz/werkbook"
)

// TestConvergence is the property that the design rests on: replicas that
// edit at the same time and get each other's ops late, out of order, more
// than once, and through the wire codec, end with the same state and the
// same calculated values.
//
// Odd seeds write only formulas that refer to rows below their own cell.
// Inserts and deletes never change the order of existing rows, so those
// formulas can never form a cycle, and the test compares calculated values.
// Even seeds write any formula, cycles too, and compare only the state:
// werkbook's result for a reference cycle depends on map order today, so
// two builds of the same workbook can differ.
func TestConvergence(t *testing.T) {
	seeds := 300
	if testing.Short() {
		seeds = 40
	}
	for seed := 0; seed < seeds; seed++ {
		t.Run(fmt.Sprint(seed), func(t *testing.T) { converge(t, int64(seed)) })
	}
}

type simReplica struct {
	doc  *Doc
	have map[int]bool // indexes in the log of the ops the replica has
}

func converge(t *testing.T, seed int64) {
	rng := rand.New(rand.NewSource(seed))
	acyclic := seed%2 == 1
	n := 2 + rng.Intn(3)
	reps := make([]*simReplica, n)
	for i := range reps {
		d, err := New(ReplicaID(rng.Uint64()|1) + ReplicaID(i))
		if err != nil {
			t.Fatal(err)
		}
		reps[i] = &simReplica{doc: d, have: map[int]bool{}}
	}
	var log []Op
	emit := func(r *simReplica) func(Op, error) {
		return func(op Op, err error) {
			if err != nil {
				return // a local edit that this state refuses, such as a duplicate name
			}
			r.have[len(log)] = true
			log = append(log, op)
		}
	}

	// The first replica creates the document and shares it.
	emit(reps[0])(reps[0].doc.AddSheet("S1"))
	deliver(t, rng, reps, log, 1.0)

	rounds := 5 + rng.Intn(20)
	for round := 0; round < rounds; round++ {
		for _, r := range reps {
			for k := rng.Intn(5); k > 0; k-- {
				randomEdit(rng, r, acyclic, emit)
			}
		}
		deliver(t, rng, reps, log, rng.Float64())
	}
	deliver(t, rng, reps, log, 1.0)

	want := reps[0].doc.Dump()
	var wantValues string
	if acyclic {
		wantValues = values(t, reps[0].doc)
	}
	for _, r := range reps {
		if r.doc.Pending() != 0 {
			t.Fatalf("replica %d: %d parked ops", r.doc.Replica(), r.doc.Pending())
		}
		if got := r.doc.Dump(); got != want {
			t.Fatalf("replica %d differs:\n%s\n--- want ---\n%s", r.doc.Replica(), got, want)
		}
		if !acyclic {
			if _, err := r.doc.File(); err != nil {
				t.Fatal(err)
			}
			continue
		}
		if got := values(t, r.doc); got != wantValues {
			t.Fatalf("replica %d values differ:\n%s\n--- want ---\n%s", r.doc.Replica(), got, wantValues)
		}
	}
}

// deliver gives each replica a random part (frac) of the ops it does not
// have, shuffled, with some duplicates, through the codec.
func deliver(t *testing.T, rng *rand.Rand, reps []*simReplica, log []Op, frac float64) {
	t.Helper()
	for _, r := range reps {
		var batch []Op
		for i, op := range log {
			switch {
			case !r.have[i] && (frac >= 1 || rng.Float64() < frac):
				r.have[i] = true
				batch = append(batch, op)
			case r.have[i] && rng.Intn(20) == 0:
				batch = append(batch, op) // a duplicate
			}
		}
		rng.Shuffle(len(batch), func(i, j int) { batch[i], batch[j] = batch[j], batch[i] })
		payload, err := EncodeBatch(batch)
		if err != nil {
			t.Fatal(err)
		}
		_, body, _, err := Unframe(Frame(DiscSheetOps, payload))
		if err != nil {
			t.Fatal(err)
		}
		decoded, err := DecodeBatch(body)
		if err != nil {
			t.Fatal(err)
		}
		// Apply in a few calls, so some ops park across calls.
		for len(decoded) > 0 {
			k := 1 + rng.Intn(len(decoded))
			if err := r.doc.Apply(decoded[:k]...); err != nil {
				t.Fatal(err)
			}
			decoded = decoded[k:]
		}
	}
}

func randomEdit(rng *rand.Rand, r *simReplica, acyclic bool, emit func(*simReplica) func(Op, error)) {
	d := r.doc
	sheets := d.Sheets()
	if len(sheets) == 0 {
		emit(r)(d.AddSheet(fmt.Sprintf("S%d", rng.Intn(4))))
		return
	}
	sh := sheets[rng.Intn(len(sheets))].ID
	row, col := 1+rng.Intn(12), 1+rng.Intn(5)
	switch k := rng.Intn(100); {
	case k < 35:
		var v any
		switch rng.Intn(4) {
		case 0:
			v = rng.Intn(100)
		case 1:
			v = fmt.Sprintf("t%d", rng.Intn(10))
		case 2:
			v = rng.Intn(2) == 0
		}
		emit(r)(d.SetValue(sh, row, col, v))
	case k < 60:
		emit(r)(d.SetFormula(sh, row, col, randomFormula(rng, sheets, row, acyclic)))
	case k < 66:
		var st *werkbook.Style
		if rng.Intn(3) > 0 {
			st = &werkbook.Style{Font: &werkbook.Font{Bold: rng.Intn(2) == 0}, NumFmt: "0.00"}
		}
		emit(r)(d.SetStyle(sh, row, col, st))
	case k < 74:
		emit(r)(d.InsertRows(sh, 1+rng.Intn(12), 1+rng.Intn(3)))
	case k < 80:
		emit(r)(d.InsertCols(sh, 1+rng.Intn(5), 1+rng.Intn(2)))
	case k < 88:
		emit(r)(d.DeleteRows(sh, 1+rng.Intn(12), 1+rng.Intn(3)))
	case k < 92:
		emit(r)(d.DeleteCols(sh, 1+rng.Intn(5), 1+rng.Intn(2)))
	case k < 95:
		emit(r)(d.AddSheet(fmt.Sprintf("S%d", rng.Intn(4))))
	case k < 98:
		emit(r)(d.RenameSheet(sh, fmt.Sprintf("S %d", rng.Intn(4))))
	default:
		emit(r)(d.DeleteSheet(sh))
	}
}

func randomFormula(rng *rand.Rand, sheets []SheetInfo, row int, acyclic bool) string {
	// lo is the first row a reference may name: below the formula's own
	// row in acyclic mode.
	lo := 1
	if acyclic {
		lo = row + 1
	}
	pickRow := func() int { return lo + rng.Intn(14) }
	cell := func() string {
		ref, _ := werkbook.CoordinatesToCellName(1+rng.Intn(5), pickRow())
		if rng.Intn(4) == 0 {
			ref = "$" + ref
		}
		return ref
	}
	qual := func() string {
		if rng.Intn(4) > 0 {
			return ""
		}
		name := sheets[rng.Intn(len(sheets))].Name
		if rng.Intn(5) == 0 {
			name = "Gone"
		}
		if strings.ContainsAny(name, " ()") {
			return "'" + name + "'!"
		}
		return name + "!"
	}
	parts := []string{}
	for k := 1 + rng.Intn(3); k > 0; k-- {
		switch rng.Intn(6) {
		case 0, 1:
			parts = append(parts, qual()+cell())
		case 2, 3:
			parts = append(parts, "SUM("+qual()+cell()+":"+cell()+")")
		case 4:
			if acyclic {
				parts = append(parts, "1")
			} else {
				parts = append(parts, "COUNTA(B:C)")
			}
		default:
			r1, r2 := pickRow(), pickRow()
			parts = append(parts, fmt.Sprintf("COUNT(%d:%d)", r1, r2))
		}
	}
	return "=" + strings.Join(parts, "+")
}

// values returns the calculated value of each visible cell.
func values(t *testing.T, d *Doc) string {
	t.Helper()
	f, err := d.File()
	if err != nil {
		t.Fatal(err)
	}
	var b strings.Builder
	cells := d.visibleCells()
	for _, s := range d.Sheets() {
		ws := f.Sheet(s.Name)
		for _, c := range cells[s.ID] {
			ref, _ := werkbook.CoordinatesToCellName(c.col, c.row)
			v, err := ws.GetValue(ref)
			if err != nil {
				t.Fatal(err)
			}
			fmt.Fprintf(&b, "%s!%s=%#v\n", s.Name, ref, v)
		}
	}
	return b.String()
}
