package collab

import (
	"math/rand"
	"sort"
	"testing"
)

// TestAxisAgainstSlice checks the positions of one replica's axis against a
// plain slice of ids: an insert at a position puts the new elements there,
// a delete takes exactly the elements at its positions away, and at, locate
// and len agree with the slice after every step.
func TestAxisAgainstSlice(t *testing.T) {
	seeds := int64(200)
	if testing.Short() {
		seeds = 20
	}
	for seed := int64(0); seed < seeds; seed++ {
		rng := rand.New(rand.NewSource(seed))
		d, _ := New(7)
		op, _ := d.AddSheet("S")
		sh := op.ID
		ax := d.sheets[sh].cols
		model := make([]ID, maxCols)
		for i := range model {
			model[i] = ID{Seq: uint64(i + 1)}
		}
		for step := 0; step < 200; step++ {
			if rng.Intn(2) == 0 {
				at := 1 + rng.Intn(41)
				n := 1 + rng.Intn(4)
				op, err := d.InsertCols(sh, at, n)
				if err != nil {
					t.Fatalf("seed %d: %v", seed, err)
				}
				ins := make([]ID, n)
				for i := range ins {
					ins[i] = op.ID.add(uint64(i))
				}
				model = append(model[:at-1], append(ins, model[at-1:]...)...)
			} else {
				at := 1 + rng.Intn(40)
				n := 1 + rng.Intn(6)
				if _, err := d.DeleteCols(sh, at, n); err != nil {
					t.Fatalf("seed %d: %v", seed, err)
				}
				model = append(model[:at-1], model[at-1+n:]...)
			}
			if ax.len() != len(model) {
				t.Fatalf("seed %d step %d: len %d, want %d", seed, step, ax.len(), len(model))
			}
			for _, pos := range []int{1, 2, 3, 5, 17, 39, 40, 41, 60, len(model)} {
				got, ok := ax.at(pos)
				if !ok || got != model[pos-1] {
					t.Fatalf("seed %d step %d: at(%d) = %v, want %v", seed, step, pos, got, model[pos-1])
				}
				p, ok := ax.locate(got)
				if !ok || !p.alive || p.pos != pos {
					t.Fatalf("seed %d step %d: locate(%v) = %+v, want position %d", seed, step, got, p, pos)
				}
			}
		}
		checkTree(t, ax)
	}
}

// checkTree checks the counts, the links and the heap order of the tree.
func checkTree(t *testing.T, a *axis) {
	t.Helper()
	var walk func(p, up *piece) (int, uint64)
	walk = func(p, up *piece) (int, uint64) {
		if p == nil {
			return 0, 0
		}
		if p.up != up {
			t.Fatalf("piece %v+%d: wrong parent link", p.r.start, p.lo)
		}
		if up != nil && up.prio < p.prio {
			t.Fatalf("piece %v+%d: priority above its parent's", p.r.start, p.lo)
		}
		if p.lo >= p.hi || p.hi > p.r.n {
			t.Fatalf("piece %v: offsets %d..%d of a run of %d", p.r.start, p.lo, p.hi, p.r.n)
		}
		lv, la := walk(p.left, p)
		rv, ra := walk(p.right, p)
		vis, all := lv+rv+p.own(), la+ra+(p.hi-p.lo)
		if p.vis != vis || p.all != all {
			t.Fatalf("piece %v+%d: counts %d/%d, want %d/%d", p.r.start, p.lo, p.vis, p.all, vis, all)
		}
		return vis, all
	}
	walk(a.root, nil)
}

// naiveElement is one element of the reference model of TestAxisAgainstTree:
// the tree that the comment of axis describes, one node for each element,
// with no runs and no pieces.
type naiveElement struct {
	parent ID
	dead   bool
}

func naiveOrder(els map[ID]*naiveElement) []ID {
	kids := map[ID][]ID{}
	for id, e := range els {
		kids[e.parent] = append(kids[e.parent], id)
	}
	for _, k := range kids {
		sort.Slice(k, func(i, j int) bool {
			if bi, bj := k[i].isBase(), k[j].isBase(); bi != bj {
				return bj
			}
			return k[j].Less(k[i])
		})
	}
	var out []ID
	var stack []ID
	push := func(parent ID) {
		k := kids[parent]
		for i := len(k) - 1; i >= 0; i-- {
			stack = append(stack, k[i])
		}
	}
	push(ID{})
	for len(stack) > 0 {
		id := stack[len(stack)-1]
		stack = stack[:len(stack)-1]
		if !els[id].dead {
			out = append(out, id)
		}
		push(id)
	}
	return out
}

// TestAxisAgainstTree checks the order of the axis against the reference
// model. Convergence tests compare replicas that run the same code; this
// one compares the code with the definition of the order. Several replicas
// insert and delete at the same time, and a fresh axis that gets all ops in
// a random sequence must have the order of the model.
func TestAxisAgainstTree(t *testing.T) {
	const base = 30
	type axisOp struct {
		insert        bool
		start, parent ID
		n             uint64
		spans         []Span
		id            ID
	}
	type axisReplica struct {
		ax    *axis
		id    ReplicaID
		clock uint64
		have  map[int]bool
	}
	ready := func(ax *axis, o axisOp) bool {
		if o.insert {
			return ax.has(o.parent)
		}
		for _, s := range o.spans {
			if _, missing := ax.missing(s); missing {
				return false
			}
		}
		return true
	}
	seeds := int64(300)
	if testing.Short() {
		seeds = 30
	}
	for seed := int64(0); seed < seeds; seed++ {
		rng := rand.New(rand.NewSource(seed))
		apply := func(ax *axis, o axisOp) {
			if o.insert {
				if err := ax.insert(o.start, o.parent, o.n); err != nil {
					t.Fatalf("seed %d: %v", seed, err)
				}
				return
			}
			for _, s := range o.spans {
				if err := ax.remove(s, o.id); err != nil {
					t.Fatalf("seed %d: %v", seed, err)
				}
			}
		}
		var log []axisOp
		reps := make([]*axisReplica, 2+rng.Intn(3))
		for i := range reps {
			reps[i] = &axisReplica{ax: newAxis(base), id: ReplicaID(10 + i), have: map[int]bool{}}
		}
		for round := 0; round < 30; round++ {
			for _, r := range reps {
				for k := rng.Intn(3); k > 0; k-- {
					var o axisOp
					o.id = ID{Seq: r.clock + 1, Replica: r.id}
					if l := r.ax.len(); l == 0 || rng.Intn(3) > 0 {
						at := 1 + rng.Intn(l+1)
						o.insert, o.start, o.n = true, o.id, uint64(1+rng.Intn(4))
						if at > 1 {
							o.parent, _ = r.ax.at(at - 1)
						}
						r.clock += o.n
					} else {
						at := 1 + rng.Intn(l)
						o.spans, _ = r.ax.spans(at, 1+rng.Intn(min(3, l-at+1)))
						r.clock++
					}
					apply(r.ax, o)
					r.have[len(log)] = true
					log = append(log, o)
				}
			}
			// Each replica gets a random part of the ops of the others.
			for _, r := range reps {
				for i, o := range log {
					if !r.have[i] && rng.Intn(3) == 0 && ready(r.ax, o) {
						r.have[i] = true
						r.clock = max(r.clock, o.id.Seq+o.n)
						apply(r.ax, o)
					}
				}
			}
		}

		els := map[ID]*naiveElement{}
		for i := uint64(1); i <= base; i++ {
			els[ID{Seq: i}] = &naiveElement{parent: ID{Seq: i - 1}}
		}
		for _, o := range log {
			for i := uint64(0); o.insert && i < o.n; i++ {
				parent := o.parent
				if i > 0 {
					parent = o.start.add(i - 1)
				}
				els[o.start.add(i)] = &naiveElement{parent: parent}
			}
		}
		for _, o := range log {
			for _, s := range o.spans {
				for i := uint64(0); i < s.N; i++ {
					els[s.Start.add(i)].dead = true
				}
			}
		}
		want := naiveOrder(els)

		got := newAxis(base)
		pending := rng.Perm(len(log))
		for len(pending) > 0 {
			var later []int
			for _, i := range pending {
				if !ready(got, log[i]) {
					later = append(later, i)
					continue
				}
				apply(got, log[i])
			}
			if len(later) == len(pending) {
				t.Fatalf("seed %d: %d ops can never be applied", seed, len(later))
			}
			pending = later
		}
		checkTree(t, got)
		if got.len() != len(want) {
			t.Fatalf("seed %d: %d elements, the model has %d", seed, got.len(), len(want))
		}
		for i, id := range want {
			if at, _ := got.at(i + 1); at != id {
				t.Fatalf("seed %d: position %d is %v, the model has %v", seed, i+1, at, id)
			}
		}
	}
}

// A delete keeps the smallest ID of the ops that made it, whatever the
// sequence they arrive in and however they overlap.
func TestAxisDeleteKeepsSmallestID(t *testing.T) {
	stamp := func(seq uint64) ID { return ID{Seq: seq, Replica: 5} }
	deletes := []struct {
		span Span
		at   ID
	}{
		{Span{Start: ID{Seq: 3}, N: 6}, stamp(40)},
		{Span{Start: ID{Seq: 5}, N: 2}, stamp(20)},
		{Span{Start: ID{Seq: 1}, N: 4}, stamp(30)},
		{Span{Start: ID{Seq: 8}, N: 5}, stamp(10)},
	}
	want := map[uint64]uint64{1: 30, 2: 30, 3: 30, 4: 30, 5: 20, 6: 20, 7: 40, 8: 10, 9: 10, 10: 10, 11: 10, 12: 10}
	for _, order := range [][]int{{0, 1, 2, 3}, {3, 2, 1, 0}, {1, 3, 0, 2}, {2, 0, 3, 1}} {
		a := newAxis(20)
		for _, i := range order {
			if err := a.remove(deletes[i].span, deletes[i].at); err != nil {
				t.Fatal(err)
			}
		}
		checkTree(t, a)
		if a.len() != 8 {
			t.Fatalf("order %v: %d visible, want 8", order, a.len())
		}
		for seq := uint64(1); seq <= 20; seq++ {
			p, _, _ := a.find(ID{Seq: seq})
			if w, dead := want[seq]; p.dead != dead || (dead && p.deadAt != stamp(w)) {
				t.Fatalf("order %v: element %d: dead %v at %v, want %v at %d", order, seq, p.dead, p.deadAt, dead, w)
			}
		}
	}
}
