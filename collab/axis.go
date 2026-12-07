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
//
// The order itself is kept in a balanced tree of pieces (a treap with
// subtree counts). A piece is a part of a run that is all visible or all
// deleted. An insert or a delete splits at most two pieces and changes one
// path of the tree, so a change and a lookup by position or by id each take
// logarithmic time; nothing is computed again from the start.
//
// How the runs are cut into pieces depends on the sequence in which the ops
// arrived. Nothing that a caller can see may depend on it: every result is
// defined per element.
type axis struct {
	// byReplica has the pieces of each replica, sorted by their first id.
	// The runs of one replica do not overlap, so its pieces do not either.
	// A split adds one entry with a copy of the entries after it; that is
	// the one step that is linear, in the pieces of a single replica.
	byReplica map[ReplicaID][]*piece
	head      []*run // runs inserted at the start (see run.kids for the sequence)
	root      *piece
	rng       uint64 // state of the generator of tree priorities
}

type run struct {
	start  ID
	n      uint64
	parent ID // the element that start was inserted after; zero for the start

	// kids holds the runs inserted after element offset, the last one in
	// the order first. A new run nearly always has the largest id, which
	// makes it the first in the order: it is added at the end of the list.
	kids map[uint64][]*run
}

// piece is offsets lo..hi-1 of a run, all visible or all deleted. It is one
// node of the order tree.
type piece struct {
	r      *run
	lo, hi uint64
	dead   bool
	// deadAt is the smallest ID of the ops that deleted the piece.
	deadAt ID

	prio            uint64
	up, left, right *piece
	// vis and all count the visible elements and all elements of the
	// subtree of the piece.
	vis int
	all uint64
}

var errMissing = errors.New("collab: element not known")

func newAxis(baseLen uint64) *axis {
	a := &axis{byReplica: map[ReplicaID][]*piece{}, rng: 0x9E3779B97F4A7C15}
	if baseLen > 0 {
		r := &run{start: ID{Seq: 1}, n: baseLen}
		a.head = []*run{r}
		p := &piece{r: r, hi: baseLen}
		a.link(nil, p)
		a.index(p)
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

// first returns the Seq of the first id of the piece.
func (p *piece) first() uint64 { return p.r.start.Seq + p.lo }

// own returns the number of visible elements of the piece itself.
func (p *piece) own() int {
	if p.dead {
		return 0
	}
	return int(p.hi - p.lo)
}

// fix computes the counts of a piece from its children.
func (p *piece) fix() {
	p.vis, p.all = p.own(), p.hi-p.lo
	if p.left != nil {
		p.vis += p.left.vis
		p.all += p.left.all
	}
	if p.right != nil {
		p.vis += p.right.vis
		p.all += p.right.all
	}
}

// fixUp computes the counts again from a changed piece to the root.
func (a *axis) fixUp(p *piece) {
	for ; p != nil; p = p.up {
		p.fix()
	}
}

// rotateUp moves x one level up, over its parent.
func (a *axis) rotateUp(x *piece) {
	y := x.up
	g := y.up
	if y.left == x {
		y.left = x.right
		if x.right != nil {
			x.right.up = y
		}
		x.right = y
	} else {
		y.right = x.left
		if x.left != nil {
			x.left.up = y
		}
		x.left = y
	}
	y.up, x.up = x, g
	switch {
	case g == nil:
		a.root = x
	case g.left == y:
		g.left = x
	default:
		g.right = x
	}
	y.fix()
	x.fix()
}

// link puts the new piece p into the order directly after the piece after
// (nil: at the start).
func (a *axis) link(after, p *piece) {
	a.rng ^= a.rng << 13
	a.rng ^= a.rng >> 7
	a.rng ^= a.rng << 17
	p.prio = a.rng
	switch {
	case a.root == nil:
		a.root = p
	case after == nil:
		q := a.root
		for q.left != nil {
			q = q.left
		}
		q.left, p.up = p, q
	case after.right == nil:
		after.right, p.up = p, after
	default:
		q := after.right
		for q.left != nil {
			q = q.left
		}
		q.left, p.up = p, q
	}
	a.fixUp(p)
	for p.up != nil && p.up.prio < p.prio {
		a.rotateUp(p)
	}
}

// index adds a new piece to the pieces of its replica.
func (a *axis) index(p *piece) {
	list := a.byReplica[p.r.start.Replica]
	seq := p.first()
	i := sort.Search(len(list), func(i int) bool { return list[i].first() > seq })
	list = append(list, nil)
	copy(list[i+1:], list[i:])
	list[i] = p
	a.byReplica[p.r.start.Replica] = list
}

// split cuts a piece at offset m (lo < m < hi) and returns the new piece,
// which has the offsets from m on.
func (a *axis) split(p *piece, m uint64) *piece {
	q := &piece{r: p.r, lo: m, hi: p.hi, dead: p.dead, deadAt: p.deadAt}
	p.hi = m
	// q is linked below p, so link also computes the counts of p again.
	a.link(p, q)
	a.index(q)
	return q
}

// next returns the piece after p in the order.
func (p *piece) next() *piece {
	if p.right != nil {
		p = p.right
		for p.left != nil {
			p = p.left
		}
		return p
	}
	for p.up != nil && p.up.right == p {
		p = p.up
	}
	return p.up
}

// prev returns the piece before p in the order.
func (p *piece) prev() *piece {
	if p.left != nil {
		p = p.left
		for p.right != nil {
			p = p.right
		}
		return p
	}
	for p.up != nil && p.up.left == p {
		p = p.up
	}
	return p.up
}

// before returns the number of visible elements and of all elements that
// are before the piece in the order.
func (p *piece) before() (vis int, all uint64) {
	if p.left != nil {
		vis, all = p.left.vis, p.left.all
	}
	for q := p; q.up != nil; q = q.up {
		u := q.up
		if u.right != q {
			continue
		}
		vis += u.own()
		all += u.hi - u.lo
		if u.left != nil {
			vis += u.left.vis
			all += u.left.all
		}
	}
	return vis, all
}

// find returns the piece and the offset in its run of an element.
func (a *axis) find(id ID) (*piece, uint64, bool) {
	list := a.byReplica[id.Replica]
	i := sort.Search(len(list), func(i int) bool { return list[i].first() > id.Seq }) - 1
	if i < 0 {
		return nil, 0, false
	}
	p := list[i]
	off := id.Seq - p.r.start.Seq
	if off >= p.hi {
		return nil, 0, false
	}
	return p, off, true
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

// missing returns the first element of the span that is not known.
func (a *axis) missing(s Span) (ID, bool) {
	id, n := s.Start, s.N
	for n > 0 {
		p, off, ok := a.find(id)
		if !ok {
			return id, true
		}
		// A run is known as a whole.
		k := min(n, p.r.n-off)
		id, n = id.add(k), n-k
	}
	return ID{}, false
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
	if !a.free(start, start.add(n-1)) {
		return errors.New("collab: insert overlaps known ids")
	}
	r := &run{start: start, n: n, parent: parent}
	// after is the piece that the run comes directly after: the piece that
	// ends with its parent when the run is the first child, else the piece
	// that ends the child before it and everything inserted inside that.
	var after *piece
	if parent.IsZero() {
		var i int
		a.head, i = insertSorted(a.head, r)
		if i+1 < len(a.head) {
			after = a.last(a.head[i+1])
		}
	} else {
		pp, off, ok := a.find(parent)
		if !ok {
			return errMissing
		}
		pr := pp.r
		if pr.kids == nil {
			pr.kids = map[uint64][]*run{}
		}
		list, i := insertSorted(pr.kids[off], r)
		pr.kids[off] = list
		if i+1 < len(list) {
			after = a.last(list[i+1])
		} else {
			if off+1 < pp.hi {
				a.split(pp, off+1)
			}
			after = pp
		}
	}
	p := &piece{r: r, hi: n}
	a.link(after, p)
	a.index(p)
	return nil
}

// last returns the piece that ends a run and everything inserted inside it:
// the last piece of the run, or of the last run inserted after its last
// element, and so on.
func (a *axis) last(r *run) *piece {
	for {
		kids := r.kids[r.n-1]
		if len(kids) == 0 {
			break
		}
		r = kids[0]
	}
	p, _, _ := a.find(r.start.add(r.n - 1))
	return p
}

// free reports whether no known run has an id in first..last (one replica).
func (a *axis) free(first, last ID) bool {
	list := a.byReplica[first.Replica]
	i := sort.Search(len(list), func(i int) bool { return list[i].r.start.Seq+list[i].hi > first.Seq })
	return i == len(list) || list[i].first() > last.Seq
}

// insertSorted adds a run to a list of siblings (the last one in the order
// first) and returns its index. The sibling before it in the order is the
// next one in the list.
func insertSorted(list []*run, r *run) ([]*run, int) {
	i := sort.Search(len(list), func(i int) bool { return before(list[i], r) })
	list = append(list, nil)
	copy(list[i+1:], list[i:])
	list[i] = r
	return list, i
}

// remove hides the elements of the span; at is the ID of the op. Hiding an
// element twice does nothing, apart from keeping the smaller ID. The caller
// checks that the span is known.
func (a *axis) remove(s Span, at ID) error {
	id, n := s.Start, s.N
	for n > 0 {
		p, off, ok := a.find(id)
		if !ok {
			return errMissing
		}
		k := min(n, p.hi-off)
		if !p.dead || at.Less(p.deadAt) {
			if off > p.lo {
				p = a.split(p, off)
			}
			if k < p.hi-p.lo {
				a.split(p, p.lo+k)
			}
			p.dead, p.deadAt = true, at
			a.fixUp(p)
		}
		id, n = id.add(k), n-k
	}
	return nil
}

// len returns the number of visible elements.
func (a *axis) len() int {
	if a.root == nil {
		return 0
	}
	return a.root.vis
}

// pieceAt returns the piece of the visible element at 1-based position pos,
// and the index of the element among the elements of the piece.
func (a *axis) pieceAt(pos int) (*piece, uint64, bool) {
	if pos < 1 || pos > a.len() {
		return nil, 0, false
	}
	p := a.root
	for {
		if p.left != nil {
			if pos <= p.left.vis {
				p = p.left
				continue
			}
			pos -= p.left.vis
		}
		own := p.own()
		if pos <= own {
			return p, uint64(pos - 1), true
		}
		pos -= own
		p = p.right
	}
}

// at returns the id of the visible element at 1-based position pos.
func (a *axis) at(pos int) (ID, bool) {
	p, i, ok := a.pieceAt(pos)
	if !ok {
		return ID{}, false
	}
	return p.r.start.add(p.lo + i), true
}

// place is where an element is in the order.
type place struct {
	alive bool
	// pos is the 1-based position of a visible element. For a deleted
	// element it is the number of visible elements before it, so the
	// nearest visible element before it is at pos and after it at pos+1.
	pos int
	// idx orders elements, deleted ones too.
	idx uint64
	p   *piece
}

func (p place) before(q place) bool { return p.idx < q.idx }

// locate returns the place of a known element.
func (a *axis) locate(id ID) (place, bool) {
	p, off, ok := a.find(id)
	if !ok {
		return place{}, false
	}
	vis, all := p.before()
	pl := place{alive: !p.dead, pos: vis, idx: all + off - p.lo, p: p}
	if pl.alive {
		pl.pos += int(off-p.lo) + 1
	}
	return pl, true
}

// rangeEnd returns the position of the last element of a range whose last
// corner was deleted: the last visible element before the corner that is
// still in the range. It is 0 when there is none. written is the ID of the
// op that wrote the range.
//
// The nearest visible element before the corner is not always in the range.
// An insert goes after the element above it, so a row that is inserted
// directly below the last row of a range lands before the deleted corner in
// the order. As in Excel, such a row is outside the range.
//
// An element is in the range when it existed when the range was written,
// or when it was inserted above an element of the range that was not
// deleted at that time. "At that time" is the order of the IDs, which is
// the true order for ops that saw each other and a fair one for ops that
// did not. So the walk goes back from the corner and keeps the largest ID
// of a delete of an element of the range: an element with a smaller ID than
// that (or than written) is in the range.
func (a *axis) rangeEnd(corner *piece, written ID) int {
	bound := written
	if bound.Less(corner.deadAt) {
		bound = corner.deadAt
	}
	for p := corner.prev(); p != nil; p = p.prev() {
		if !p.r.start.isBase() && !p.r.start.Less(bound) {
			continue // inserted below the range
		}
		if !p.dead {
			vis, _ := p.before()
			return vis + p.own()
		}
		if bound.Less(p.deadAt) {
			bound = p.deadAt
		}
	}
	return 0
}

// spans returns the ids of the visible elements at positions pos ..
// pos+n-1, as runs of consecutive ids.
func (a *axis) spans(pos, n int) ([]Span, bool) {
	if n < 1 || pos < 1 || pos+n-1 > a.len() {
		return nil, false
	}
	var out []Span
	p, skip, _ := a.pieceAt(pos)
	for ; n > 0 && p != nil; p = p.next() {
		if p.dead {
			continue
		}
		lo := p.lo + skip
		skip = 0
		k := min(uint64(n), p.hi-lo)
		start := p.r.start.add(lo)
		if last := len(out) - 1; last >= 0 && out[last].Start.add(out[last].N) == start {
			out[last].N += k
		} else {
			out = append(out, Span{Start: start, N: k})
		}
		n -= int(k)
	}
	return out, true
}
