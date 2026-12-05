package collab

import (
	"errors"
	"sort"
)

// axis is a sequence CRDT: the order of the rows of a sheet, of its columns,
// or of the sheets of a workbook. Each element has a permanent id. An insert
// adds elements after an existing element; a delete hides elements and never
// removes them, so an op that names a deleted element still finds it.
//
// The order is a tree walk (the RGA and Fugue family). Each element is a
// child of the element it was inserted after. The order is: an element,
// then its children, then the elements after it. Children are ordered by id,
// the largest first, so a new insert lands directly after the element it
// names. The order depends only on the set of (id, parent) pairs, so every
// replica that has the same ops has the same order, in whatever sequence
// the ops arrived.
//
// Elements are kept in runs: one insert of n rows is one run of n ids, and
// the rows that a sheet has from the start are one run of the base ids
// (replica 0, seq 1..n). Element i+1 of a run is the last child of element
// i. That is correct for the base run because base ids are ordered before
// all other ids (see before), and for any other run because an insert inside
// a run is made by a replica that saw the whole run, so its Seq is larger
// than every Seq of the run.
type axis struct {
	byReplica map[ReplicaID][]*run // sorted by start.Seq
	head      []*run               // runs inserted at the start, in order

	// The order, computed again after a change (rebuild).
	dirty bool
	segs  []seg
	// live[i] is the number of visible elements before segs[i]; the last
	// entry is the total.
	live    []int
	runSegs map[*run][]int // indexes of the segs of a run, in offset order
}

type run struct {
	start  ID
	n      uint64
	parent ID // the element that start was inserted after; zero for the start

	// kids holds the runs inserted after element offset, in order.
	kids    map[uint64][]*run
	kidOffs []uint64 // keys of kids, sorted
	dead    []offSpan
}

// offSpan is a half-open range of offsets in a run.
type offSpan struct{ lo, hi uint64 }

// seg is a part of a run in the order: offsets lo..hi-1, all visible or all
// deleted.
type seg struct {
	r      *run
	lo, hi uint64
	alive  bool
}

var errMissing = errors.New("collab: element not known")

func newAxis(baseLen uint64) *axis {
	a := &axis{byReplica: map[ReplicaID][]*run{}, dirty: true}
	if baseLen > 0 {
		r := &run{start: ID{Seq: 1}, n: baseLen}
		a.byReplica[0] = []*run{r}
		a.head = []*run{r}
	}
	return a
}

// before reports whether sibling run x comes before sibling run y.
func before(x, y *run) bool {
	xb, yb := x.start.isBase(), y.start.isBase()
	if xb != yb {
		return yb
	}
	return y.start.Less(x.start)
}

// find returns the run and the offset of an element.
func (a *axis) find(id ID) (*run, uint64, bool) {
	runs := a.byReplica[id.Replica]
	i := sort.Search(len(runs), func(i int) bool { return runs[i].start.Seq > id.Seq }) - 1
	if i < 0 {
		return nil, 0, false
	}
	r := runs[i]
	off := id.Seq - r.start.Seq
	if off >= r.n {
		return nil, 0, false
	}
	return r, off, true
}

// has reports whether the element is known. The zero id (the start) always
// is.
func (a *axis) has(id ID) bool {
	if id.IsZero() {
		return true
	}
	_, _, ok := a.find(id)
	return ok
}

// hasSpan reports whether all elements of the span are known.
func (a *axis) hasSpan(s Span) bool {
	id, n := s.Start, s.N
	for n > 0 {
		r, off, ok := a.find(id)
		if !ok {
			return false
		}
		k := min(n, r.n-off)
		id, n = id.add(k), n-k
	}
	return true
}

// insert adds a run of n elements, start .. start+n-1, after the element
// parent. An insert of a run that is already known does nothing. The caller
// checks that parent is known.
func (a *axis) insert(start, parent ID, n uint64) error {
	if _, _, ok := a.find(start); ok {
		return nil
	}
	if n == 0 || start.Replica == 0 {
		return errors.New("collab: invalid insert")
	}
	if last := start.add(n - 1); !a.free(start, last) {
		return errors.New("collab: insert overlaps known ids")
	}
	r := &run{start: start, n: n, parent: parent}
	if parent.IsZero() {
		a.head = insertSorted(a.head, r)
	} else {
		pr, off, ok := a.find(parent)
		if !ok {
			return errMissing
		}
		if pr.kids == nil {
			pr.kids = map[uint64][]*run{}
		}
		if _, ok := pr.kids[off]; !ok {
			i := sort.Search(len(pr.kidOffs), func(i int) bool { return pr.kidOffs[i] >= off })
			pr.kidOffs = append(pr.kidOffs, 0)
			copy(pr.kidOffs[i+1:], pr.kidOffs[i:])
			pr.kidOffs[i] = off
		}
		pr.kids[off] = insertSorted(pr.kids[off], r)
	}
	runs := a.byReplica[start.Replica]
	i := sort.Search(len(runs), func(i int) bool { return runs[i].start.Seq > start.Seq })
	runs = append(runs, nil)
	copy(runs[i+1:], runs[i:])
	runs[i] = r
	a.byReplica[start.Replica] = runs
	a.dirty = true
	return nil
}

// free reports whether no known run has an id in first..last (one replica).
func (a *axis) free(first, last ID) bool {
	for _, r := range a.byReplica[first.Replica] {
		if r.start.Seq <= last.Seq && first.Seq < r.start.Seq+r.n {
			return false
		}
	}
	return true
}

func insertSorted(list []*run, r *run) []*run {
	i := sort.Search(len(list), func(i int) bool { return before(r, list[i]) })
	list = append(list, nil)
	copy(list[i+1:], list[i:])
	list[i] = r
	return list
}

// remove hides the elements of the span. Hiding an element twice does
// nothing. The caller checks that the span is known.
func (a *axis) remove(s Span) error {
	id, n := s.Start, s.N
	for n > 0 {
		r, off, ok := a.find(id)
		if !ok {
			return errMissing
		}
		k := min(n, r.n-off)
		r.dead = addSpan(r.dead, offSpan{off, off + k})
		id, n = id.add(k), n-k
	}
	a.dirty = true
	return nil
}

// addSpan adds s to a sorted list of disjoint spans and merges what touches.
func addSpan(list []offSpan, s offSpan) []offSpan {
	out := make([]offSpan, 0, len(list)+1)
	i := 0
	for ; i < len(list) && list[i].hi < s.lo; i++ {
		out = append(out, list[i])
	}
	for ; i < len(list) && list[i].lo <= s.hi; i++ {
		s.lo = min(s.lo, list[i].lo)
		s.hi = max(s.hi, list[i].hi)
	}
	out = append(out, s)
	return append(out, list[i:]...)
}

// rebuild computes the order again after a change.
func (a *axis) rebuild() {
	if !a.dirty {
		return
	}
	a.segs = a.segs[:0]
	for _, r := range a.head {
		a.walk(r)
	}
	a.live = make([]int, len(a.segs)+1)
	a.runSegs = make(map[*run][]int)
	for i, s := range a.segs {
		a.live[i+1] = a.live[i]
		if s.alive {
			a.live[i+1] += int(s.hi - s.lo)
		}
		a.runSegs[s.r] = append(a.runSegs[s.r], i)
	}
	a.dirty = false
}

// walk appends the segs of a run and of the runs inserted inside it.
func (a *axis) walk(r *run) {
	cur := uint64(0)
	for _, off := range r.kidOffs {
		a.emit(r, cur, off+1)
		for _, k := range r.kids[off] {
			a.walk(k)
		}
		cur = off + 1
	}
	a.emit(r, cur, r.n)
}

// emit appends offsets lo..hi-1 of a run, split where deletes start and end.
func (a *axis) emit(r *run, lo, hi uint64) {
	for _, d := range r.dead {
		if lo >= hi || d.lo >= hi {
			break
		}
		if d.hi <= lo {
			continue
		}
		if d.lo > lo {
			a.segs = append(a.segs, seg{r: r, lo: lo, hi: d.lo, alive: true})
		}
		end := min(d.hi, hi)
		a.segs = append(a.segs, seg{r: r, lo: max(d.lo, lo), hi: end})
		lo = end
	}
	if lo < hi {
		a.segs = append(a.segs, seg{r: r, lo: lo, hi: hi, alive: true})
	}
}

// len returns the number of visible elements.
func (a *axis) len() int {
	a.rebuild()
	return a.live[len(a.live)-1]
}

// at returns the id of the visible element at 1-based position pos.
func (a *axis) at(pos int) (ID, bool) {
	a.rebuild()
	if pos < 1 || pos > a.live[len(a.live)-1] {
		return ID{}, false
	}
	i := sort.Search(len(a.segs), func(i int) bool { return a.live[i+1] >= pos })
	s := a.segs[i]
	return s.r.start.add(s.lo + uint64(pos-a.live[i]-1)), true
}

// place is where an element is in the order.
type place struct {
	alive bool
	// pos is the 1-based position of a visible element. For a deleted
	// element it is the number of visible elements before it, so the
	// nearest visible element before it is at pos and after it at pos+1.
	pos int
	// seg and off order elements, deleted ones too.
	seg int
	off uint64
}

func (p place) before(q place) bool {
	if p.seg != q.seg {
		return p.seg < q.seg
	}
	return p.off < q.off
}

// locate returns the place of a known element.
func (a *axis) locate(id ID) (place, bool) {
	r, off, ok := a.find(id)
	if !ok {
		return place{}, false
	}
	a.rebuild()
	idx := a.runSegs[r]
	j := sort.Search(len(idx), func(j int) bool { return a.segs[idx[j]].hi > off })
	if j == len(idx) {
		return place{}, false
	}
	i := idx[j]
	s := a.segs[i]
	p := place{alive: s.alive, pos: a.live[i], seg: i, off: off}
	if s.alive {
		p.pos += int(off-s.lo) + 1
	}
	return p, true
}

// spans returns the ids of the visible elements at positions pos ..
// pos+n-1, as runs of consecutive ids.
func (a *axis) spans(pos, n int) ([]Span, bool) {
	a.rebuild()
	if n < 1 || pos < 1 || pos+n-1 > a.live[len(a.live)-1] {
		return nil, false
	}
	var out []Span
	i := sort.Search(len(a.segs), func(i int) bool { return a.live[i+1] >= pos })
	skip := uint64(pos - a.live[i] - 1)
	for ; n > 0 && i < len(a.segs); i++ {
		s := a.segs[i]
		if !s.alive {
			continue
		}
		lo := s.lo + skip
		skip = 0
		k := min(uint64(n), s.hi-lo)
		start := s.r.start.add(lo)
		if last := len(out) - 1; last >= 0 && out[last].Start.add(out[last].N) == start {
			out[last].N += k
		} else {
			out = append(out, Span{Start: start, N: k})
		}
		n -= int(k)
	}
	return out, true
}
