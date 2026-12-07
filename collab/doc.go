package collab

import (
	"cmp"
	"errors"
	"fmt"
	"slices"
	"strings"

	werkbook "github.com/jpoz/werkbook"
	"github.com/jpoz/werkbook/formula"
)

const (
	maxRows = 1048576
	maxCols = 16384

	// maxSeq is the largest Seq of an id. An op with a larger Seq is
	// invalid for every replica, and a replica whose clock is at maxSeq
	// makes no more ops. Without a limit one op with a Seq near 2^64 would
	// make the clock of every replica that gets it wrap: their next ops
	// would use ids again and lose to every write made before. The limit
	// is 2^53-1 so that a Seq is exact in a float64, and so in JSON and
	// JavaScript.
	maxSeq = 1<<53 - 1

	// maxFormulaLen is the largest number of characters of a formula, as
	// in Excel.
	maxFormulaLen = 8192
)

// Doc is one replica of a collaborative workbook.
//
// The state is a set of registers and sequences, and it is a function of the
// set of ops that the replica has: two replicas with the same ops have the
// same state, in whatever order and however many times the ops arrived.
//
//   - Cell content, cell style and sheet names are last-write-wins
//     registers: each keeps the value of the op with the largest ID.
//   - The sheets of the workbook, and the rows and the columns of each
//     sheet, are sequences of stable ids (see axis). Cells are keyed by
//     (sheet, row id, column id), so an edit stays on its cell when someone
//     else inserts or deletes rows.
//
// An op that names a row, column or sheet that the replica does not know
// yet waits (is parked) until the op that made it arrives.
//
// A Doc is not safe for concurrent use.
type Doc struct {
	replica ReplicaID
	clock   uint64

	sheetOrder *axis
	sheets     map[ID]*sheetState
	cells      map[cellKey]*cellState

	// Parked ops, by the first thing that each one waits for (see
	// missing), so that an op that arrives finds the ops it frees without
	// a look at the others. parked has the ids of all of them: an op that
	// is delivered again while it waits is not kept twice.
	parked    map[ID]struct{}
	waitSheet map[ID][]Op
	waitLine  map[lineKey]map[ID][]Op
}

// lineKey names the rows or the columns of a sheet.
type lineKey struct {
	sheet ID
	cols  bool
}

// dep is something that an op waits for: a sheet, or with line a row or a
// column of the sheet.
type dep struct {
	sheet ID
	line  bool
	cols  bool
	id    ID
}

type sheetState struct {
	id         ID
	name       string
	nameAt     ID
	rows, cols *axis
}

type cellKey struct{ sheet, row, col ID }

type cellState struct {
	content   Content
	contentAt ID
	style     *werkbook.Style
	styleAt   ID
}

// New returns an empty document for a replica. It has no sheets; the
// replica that creates a document adds the first sheet, and the others get
// it from that replica's ops.
func New(replica ReplicaID) (*Doc, error) {
	if replica == 0 {
		return nil, errors.New("collab: replica id 0 is reserved")
	}
	return &Doc{
		replica:    replica,
		sheetOrder: newAxis(0),
		sheets:     map[ID]*sheetState{},
		cells:      map[cellKey]*cellState{},
		parked:     map[ID]struct{}{},
		waitSheet:  map[ID][]Op{},
		waitLine:   map[lineKey]map[ID][]Op{},
	}, nil
}

// Replica returns the replica id of the document.
func (d *Doc) Replica() ReplicaID { return d.replica }

// Pending returns the number of ops that wait for an op they depend on.
func (d *Doc) Pending() int { return len(d.parked) }

// Apply applies ops from other replicas (or the replica's own ops again,
// which does nothing). An op whose dependencies are not known yet is kept
// and applied when they arrive. An op that is invalid for every replica is
// an error; the other ops of the call are applied.
func (d *Doc) Apply(ops ...Op) error {
	var errs []error
	for _, op := range ops {
		if err := op.check(); err != nil {
			errs = append(errs, err)
			continue
		}
		d.clock = max(d.clock, op.last())
		if w, waits := d.missing(op); waits {
			d.park(op, w)
			continue
		}
		if err := d.apply(op); err != nil {
			errs = append(errs, err)
			continue
		}
		errs = d.release(op, errs)
	}
	return errors.Join(errs...)
}

// park keeps an op until w is known.
func (d *Doc) park(op Op, w dep) {
	if _, twice := d.parked[op.ID]; twice {
		return
	}
	d.parked[op.ID] = struct{}{}
	if !w.line {
		d.waitSheet[w.sheet] = append(d.waitSheet[w.sheet], op)
		return
	}
	key := lineKey{w.sheet, w.cols}
	byID := d.waitLine[key]
	if byID == nil {
		byID = map[ID][]Op{}
		d.waitLine[key] = byID
	}
	byID[w.id] = append(byID[w.id], op)
}

// release applies the parked ops that waited for what the applied op made,
// then the ops that waited for those, and so on.
func (d *Doc) release(op Op, errs []error) []error {
	queue := d.wake(op, nil)
	for len(queue) > 0 {
		next := queue[len(queue)-1]
		queue = queue[:len(queue)-1]
		if w, waits := d.missing(next); waits {
			d.park(next, w) // it waits for something more
			continue
		}
		if err := d.apply(next); err != nil {
			errs = append(errs, err)
			continue
		}
		queue = d.wake(next, queue)
	}
	return errs
}

// wake takes the ops that waited for the sheet or the lines that the
// applied op made out of the parked ops and adds them to queue.
func (d *Doc) wake(op Op, queue []Op) []Op {
	if len(d.parked) == 0 {
		return queue
	}
	take := func(ops []Op) {
		for _, w := range ops {
			delete(d.parked, w.ID)
		}
		queue = append(queue, ops...)
	}
	switch op.Kind {
	case OpAddSheet:
		take(d.waitSheet[op.ID])
		delete(d.waitSheet, op.ID)
	case OpInsertLines:
		key := lineKey{op.Sheet, op.Cols}
		byID := d.waitLine[key]
		if uint64(len(byID)) < op.Count {
			for id, ops := range byID {
				if id.Replica == op.ID.Replica && id.Seq >= op.ID.Seq && id.Seq-op.ID.Seq < op.Count {
					take(ops)
					delete(byID, id)
				}
			}
		} else {
			for i := uint64(0); i < op.Count; i++ {
				id := op.ID.add(i)
				if ops, ok := byID[id]; ok {
					take(ops)
					delete(byID, id)
				}
			}
		}
		if len(byID) == 0 {
			delete(d.waitLine, key)
		}
	}
	return queue
}

// missing returns the first row, column or sheet that the op names and
// that is not known. The op can be applied when there is none.
func (d *Doc) missing(op Op) (dep, bool) {
	if op.Kind == OpAddSheet {
		if op.After.IsZero() || d.sheets[op.After] != nil {
			return dep{}, false
		}
		return dep{sheet: op.After}, true
	}
	sh := d.sheets[op.Sheet]
	if sh == nil {
		return dep{sheet: op.Sheet}, true
	}
	switch op.Kind {
	case OpInsertLines:
		if !sh.axis(op.Cols).has(op.After) {
			return dep{sheet: op.Sheet, line: true, cols: op.Cols, id: op.After}, true
		}
	case OpDeleteLines:
		ax := sh.axis(op.Cols)
		for _, s := range op.Spans {
			if id, ok := ax.missing(s); ok {
				return dep{sheet: op.Sheet, line: true, cols: op.Cols, id: id}, true
			}
		}
	case OpSetCell, OpSetStyle:
		if w, waits := sh.missingPoint(op.Sheet, op.Row, op.Col); waits {
			return w, true
		}
		for _, r := range op.Content.Refs {
			if r.Keep {
				continue
			}
			id, target := op.Sheet, sh
			if !r.Sheet.IsZero() {
				id = r.Sheet
				if target = d.sheets[id]; target == nil {
					return dep{sheet: id}, true
				}
			}
			for _, p := range [2]Point{r.From, r.To} {
				if w, waits := target.missingPoint(id, p.Row, p.Col); waits {
					return w, true
				}
			}
		}
	}
	return dep{}, false
}

// missingPoint returns the row or the column that is not known, if one is.
// id is the id of the sheet.
func (s *sheetState) missingPoint(id, row, col ID) (dep, bool) {
	if !s.rows.has(row) {
		return dep{sheet: id, line: true, id: row}, true
	}
	if !s.cols.has(col) {
		return dep{sheet: id, line: true, cols: true, id: col}, true
	}
	return dep{}, false
}

func (s *sheetState) axis(cols bool) *axis {
	if cols {
		return s.cols
	}
	return s.rows
}

// apply applies an op whose dependencies are known.
func (d *Doc) apply(op Op) error {
	switch op.Kind {
	case OpAddSheet:
		if d.sheets[op.ID] != nil {
			return nil
		}
		if err := d.sheetOrder.insert(op.ID, op.After, 1); err != nil {
			return err
		}
		d.sheets[op.ID] = &sheetState{
			id:     op.ID,
			name:   op.Name,
			nameAt: op.ID,
			rows:   newAxis(maxRows),
			cols:   newAxis(maxCols),
		}
	case OpRenameSheet:
		sh := d.sheets[op.Sheet]
		if sh.nameAt.Less(op.ID) {
			sh.name, sh.nameAt = op.Name, op.ID
		}
	case OpDeleteSheet:
		return d.sheetOrder.remove(Span{Start: op.Sheet, N: 1}, op.ID)
	case OpInsertLines:
		return d.sheets[op.Sheet].axis(op.Cols).insert(op.ID, op.After, op.Count)
	case OpDeleteLines:
		ax := d.sheets[op.Sheet].axis(op.Cols)
		for _, s := range op.Spans {
			if err := ax.remove(s, op.ID); err != nil {
				return err
			}
		}
	case OpSetCell:
		c := d.cell(op)
		if c.contentAt.Less(op.ID) {
			c.content, c.contentAt = op.Content, op.ID
		}
	case OpSetStyle:
		c := d.cell(op)
		if c.styleAt.Less(op.ID) {
			// The op belongs to the caller: the state keeps its own copy.
			c.style, c.styleAt = cloneStyle(op.Style), op.ID
		}
	}
	return nil
}

func (d *Doc) cell(op Op) *cellState {
	k := cellKey{op.Sheet, op.Row, op.Col}
	c := d.cells[k]
	if c == nil {
		c = &cellState{}
		d.cells[k] = c
	}
	return c
}

// local stamps and applies an op made by this replica, and returns it for
// the caller to send.
//
// The clock moves only when the op is applied: an edit that is refused
// leaves the replica as it was.
func (d *Doc) local(op Op) (Op, error) {
	if d.clock >= maxSeq {
		return Op{}, errors.New("collab: the clock of the document is at its limit")
	}
	op.ID = ID{Seq: d.clock + 1, Replica: d.replica}
	if err := op.check(); err != nil {
		return Op{}, err
	}
	if _, waits := d.missing(op); waits {
		return Op{}, errors.New("collab: internal error: local op is not ready")
	}
	if err := d.apply(op); err != nil {
		return Op{}, err
	}
	d.clock = op.last()
	// A parked op can only wait for an id of this replica when its own id
	// is out of order, which no honest replica makes. It is still applied
	// here, as on the replicas that get the two ops in one Apply, so that
	// the state stays a function of the set of ops. An error is the fault
	// of that op, not of this edit.
	d.release(op, nil)
	return op, nil
}

// SheetInfo describes one visible sheet.
type SheetInfo struct {
	ID ID
	// Name is the name a workbook shows. Two sheets that got the same name
	// at the same time get different names here (see names).
	Name string
}

// Sheets returns the visible sheets in order.
func (d *Doc) Sheets() []SheetInfo {
	n := d.sheetOrder.len()
	out := make([]SheetInfo, 0, n)
	names := d.names()
	for i := 1; i <= n; i++ {
		id, _ := d.sheetOrder.at(i)
		out = append(out, SheetInfo{ID: id, Name: names[id]})
	}
	return out
}

// SheetID returns the id of the visible sheet with a name (case is
// ignored, as in Excel).
func (d *Doc) SheetID(name string) (ID, bool) {
	for id, n := range d.names() {
		if strings.EqualFold(n, name) {
			return id, true
		}
	}
	return ID{}, false
}

// names returns the names of the visible sheets. Sheet names must be
// unique, but two replicas can give two sheets the same name at the same
// time. Every replica then gives the later sheet in the order a suffix, so
// all replicas show the same names.
func (d *Doc) names() map[ID]string {
	out := map[ID]string{}
	taken := map[string]bool{}
	n := d.sheetOrder.len()
	for i := 1; i <= n; i++ {
		id, _ := d.sheetOrder.at(i)
		base := d.sheets[id].name
		if base == "" {
			base = "Sheet"
		}
		name := base
		for k := 2; taken[strings.ToLower(name)]; k++ {
			name = fmt.Sprintf("%s (%d)", base, k)
		}
		taken[strings.ToLower(name)] = true
		out[id] = name
	}
	return out
}

// visibleSheet returns a visible sheet.
func (d *Doc) visibleSheet(id ID) (*sheetState, error) {
	sh := d.sheets[id]
	if sh == nil {
		return nil, fmt.Errorf("collab: sheet %v not found", id)
	}
	if p, ok := d.sheetOrder.locate(id); !ok || !p.alive {
		return nil, fmt.Errorf("collab: sheet %v is deleted", id)
	}
	return sh, nil
}

// AddSheet adds a sheet at the end of the workbook.
func (d *Doc) AddSheet(name string) (Op, error) {
	if name == "" {
		return Op{}, errors.New("collab: empty sheet name")
	}
	if _, ok := d.SheetID(name); ok {
		return Op{}, fmt.Errorf("collab: sheet %q already exists", name)
	}
	after, _ := d.sheetOrder.at(d.sheetOrder.len())
	return d.local(Op{Kind: OpAddSheet, After: after, Name: name})
}

// RenameSheet renames a sheet. Formulas that refer to it follow, because
// they refer to it by id.
func (d *Doc) RenameSheet(sheet ID, name string) (Op, error) {
	if _, err := d.visibleSheet(sheet); err != nil {
		return Op{}, err
	}
	if name == "" {
		return Op{}, errors.New("collab: empty sheet name")
	}
	if other, ok := d.SheetID(name); ok && other != sheet {
		return Op{}, fmt.Errorf("collab: sheet %q already exists", name)
	}
	return d.local(Op{Kind: OpRenameSheet, Sheet: sheet, Name: name})
}

// DeleteSheet deletes a sheet. The last visible sheet cannot be deleted.
func (d *Doc) DeleteSheet(sheet ID) (Op, error) {
	if _, err := d.visibleSheet(sheet); err != nil {
		return Op{}, err
	}
	if d.sheetOrder.len() <= 1 {
		return Op{}, errors.New("collab: cannot delete the only sheet")
	}
	return d.local(Op{Kind: OpDeleteSheet, Sheet: sheet})
}

// InsertRows inserts n rows at row at: the row that was at at moves to
// at+n.
func (d *Doc) InsertRows(sheet ID, at, n int) (Op, error) {
	return d.insertLines(sheet, false, at, n)
}

// InsertCols inserts n columns at column at.
func (d *Doc) InsertCols(sheet ID, at, n int) (Op, error) {
	return d.insertLines(sheet, true, at, n)
}

// DeleteRows deletes the rows at .. at+n-1.
func (d *Doc) DeleteRows(sheet ID, at, n int) (Op, error) {
	return d.deleteLines(sheet, false, at, n)
}

// DeleteCols deletes the columns at .. at+n-1.
func (d *Doc) DeleteCols(sheet ID, at, n int) (Op, error) {
	return d.deleteLines(sheet, true, at, n)
}

func (d *Doc) insertLines(sheet ID, cols bool, at, n int) (Op, error) {
	sh, err := d.visibleSheet(sheet)
	if err != nil {
		return Op{}, err
	}
	ax := sh.axis(cols)
	if n < 1 || at < 1 || at > ax.len()+1 {
		return Op{}, fmt.Errorf("collab: cannot insert %d lines at %d", n, at)
	}
	var after ID
	if at > 1 {
		after, _ = ax.at(at - 1)
	}
	return d.local(Op{Kind: OpInsertLines, Sheet: sheet, Cols: cols, After: after, Count: uint64(n)})
}

func (d *Doc) deleteLines(sheet ID, cols bool, at, n int) (Op, error) {
	sh, err := d.visibleSheet(sheet)
	if err != nil {
		return Op{}, err
	}
	spans, ok := sh.axis(cols).spans(at, n)
	if !ok {
		return Op{}, fmt.Errorf("collab: cannot delete %d lines at %d", n, at)
	}
	return d.local(Op{Kind: OpDeleteLines, Sheet: sheet, Cols: cols, Spans: spans})
}

// cellIDs returns the row and column ids of a visible cell.
func (d *Doc) cellIDs(sheet ID, row, col int) (*sheetState, ID, ID, error) {
	sh, err := d.visibleSheet(sheet)
	if err != nil {
		return nil, ID{}, ID{}, err
	}
	r, ok1 := sh.rows.at(row)
	c, ok2 := sh.cols.at(col)
	if !ok1 || !ok2 || row > maxRows || col > maxCols {
		return nil, ID{}, ID{}, fmt.Errorf("collab: no cell at row %d, column %d", row, col)
	}
	return sh, r, c, nil
}

// SetValue sets a cell to a value: nil, a string, a bool or a number.
func (d *Doc) SetValue(sheet ID, row, col int, v any) (Op, error) {
	content, ok := Value(v)
	if !ok {
		return Op{}, fmt.Errorf("collab: unsupported value %T", v)
	}
	_, r, c, err := d.cellIDs(sheet, row, col)
	if err != nil {
		return Op{}, err
	}
	return d.local(Op{Kind: OpSetCell, Sheet: sheet, Row: r, Col: c, Content: content})
}

// SetFormula sets a cell to a formula. A leading '=' is optional.
func (d *Doc) SetFormula(sheet ID, row, col int, text string) (Op, error) {
	sh, r, c, err := d.cellIDs(sheet, row, col)
	if err != nil {
		return Op{}, err
	}
	text = strings.TrimPrefix(text, "=")
	content := Content{Kind: KindFormula, Text: text, Refs: d.formulaRefs(sh, text)}
	return d.local(Op{Kind: OpSetCell, Sheet: sheet, Row: r, Col: c, Content: content})
}

// SetStyle sets the style of a cell; nil is the default style.
func (d *Doc) SetStyle(sheet ID, row, col int, style *werkbook.Style) (Op, error) {
	_, r, c, err := d.cellIDs(sheet, row, col)
	if err != nil {
		return Op{}, err
	}
	// The op gets its own copy: the caller may change its style later.
	return d.local(Op{Kind: OpSetStyle, Sheet: sheet, Row: r, Col: c, Style: cloneStyle(style)})
}

// formulaRefs gives each reference of a formula its ids, against the
// current order of rows, columns and sheets.
func (d *Doc) formulaRefs(own *sheetState, text string) []Ref {
	sites := formula.ScanRefs(text)
	if len(sites) == 0 {
		return nil
	}
	refs := make([]Ref, len(sites))
	for i, site := range sites {
		refs[i] = d.formulaRef(own, site)
	}
	return refs
}

func (d *Doc) formulaRef(own *sheetState, site formula.RefSite) Ref {
	keep := Ref{Keep: true}
	if site.SheetEnd != "" || wholeAxis(site) {
		return keep
	}
	var ref Ref
	target := own
	if site.Sheet != "" {
		id, ok := d.SheetID(site.Sheet)
		if !ok {
			return keep
		}
		ref.Sheet, target = id, d.sheets[id]
	}
	for i, p := range [2]formula.RefPoint{site.From, site.To} {
		pt := Point{AbsRow: p.AbsRow, AbsCol: p.AbsCol}
		if p.Row > 0 {
			id, ok := target.rows.at(p.Row)
			if !ok {
				return keep
			}
			pt.Row = id
		}
		if p.Col > 0 {
			id, ok := target.cols.at(p.Col)
			if !ok {
				return keep
			}
			pt.Col = id
		}
		if i == 0 {
			ref.From = pt
		} else {
			ref.To = pt
		}
	}
	return ref
}

// formulaText writes the text of a formula against the current order: each
// reference names the cells its ids are at now. A single cell that was
// deleted becomes #REF!. A range whose first or last row was deleted
// shrinks to the rows that are left, as in Excel; a range with no rows left
// becomes #REF!. at is the ID of the op that wrote the formula.
func (d *Doc) formulaText(own *sheetState, c Content, at ID, names map[ID]string) string {
	i := 0
	text := formula.RewriteRefs(c.Text, func(site formula.RefSite) (formula.RefSite, formula.RefAction) {
		i++
		if i > len(c.Refs) {
			return site, formula.RefKeep
		}
		ref := c.Refs[i-1]
		if ref.Keep {
			return site, formula.RefKeep
		}
		target := own
		if !ref.Sheet.IsZero() {
			name, ok := names[ref.Sheet]
			if !ok {
				return site, formula.RefInvalid
			}
			site.Sheet, target = name, d.sheets[ref.Sheet]
		}
		if site.Kind != formula.RefCols {
			from, to, ok := spanPos(target.rows, ref.From.Row, ref.To.Row, site.Kind == formula.RefCell, maxRows, at)
			if !ok {
				return site, formula.RefInvalid
			}
			site.From.Row, site.To.Row = from, to
		}
		if site.Kind != formula.RefRows {
			from, to, ok := spanPos(target.cols, ref.From.Col, ref.To.Col, site.Kind == formula.RefCell, maxCols, at)
			if !ok {
				return site, formula.RefInvalid
			}
			site.From.Col, site.To.Col = from, to
		}
		return site, formula.RefReplace
	})
	if i != len(c.Refs) {
		// Not made by formulaRefs: keep the text as it is.
		return c.Text
	}
	return text
}

// spanPos returns the current positions of the two corners of a reference
// on one axis. The corners can be in either order in the text; the one that
// is first in the order snaps forward when it was deleted, the other snaps
// back to the last element that is still in the range (axis.rangeEnd).
// written is the ID of the op that wrote the reference.
func spanPos(ax *axis, a, b ID, single bool, limit int, written ID) (int, int, bool) {
	pa, ok1 := ax.locate(a)
	pb, ok2 := ax.locate(b)
	if !ok1 || !ok2 {
		return 0, 0, false
	}
	if single {
		if !pa.alive || pa.pos > limit {
			return 0, 0, false
		}
		return pa.pos, pa.pos, true
	}
	reversed := pb.before(pa)
	lo, hi := pa, pb
	if reversed {
		lo, hi = pb, pa
	}
	loPos, hiPos := lo.pos, hi.pos
	if !lo.alive {
		loPos++
	}
	if !hi.alive {
		hiPos = ax.rangeEnd(hi.p, written)
	}
	if loPos > hiPos || hiPos < 1 || hiPos > limit {
		return 0, 0, false
	}
	if reversed {
		return hiPos, loPos, true
	}
	return loPos, hiPos, true
}

// CellInput returns the text that an editor shows for a cell: "=" and the
// formula for a formula, else the value. It is "" for an empty cell.
func (d *Doc) CellInput(sheet ID, row, col int) (string, error) {
	sh, r, c, err := d.cellIDs(sheet, row, col)
	if err != nil {
		return "", err
	}
	cs := d.cells[cellKey{sheet, r, c}]
	if cs == nil {
		return "", nil
	}
	return d.input(sh, cs, d.names()), nil
}

func (d *Doc) input(sh *sheetState, cs *cellState, names map[ID]string) string {
	if cs.content.Kind == KindFormula {
		return "=" + d.formulaText(sh, cs.content, cs.contentAt, names)
	}
	return cs.content.valueText()
}

// visibleCell is a cell with content or a style at a visible position.
type visibleCell struct {
	sheet    *sheetState
	row, col int
	state    *cellState
}

// visibleCells returns the cells of the visible sheets that are at visible
// positions in the grid, by sheet and then by position.
func (d *Doc) visibleCells() map[ID][]visibleCell {
	out := map[ID][]visibleCell{}
	for k, cs := range d.cells {
		if cs.content.Kind == KindEmpty && cs.style == nil {
			continue
		}
		sp, ok := d.sheetOrder.locate(k.sheet)
		if !ok || !sp.alive {
			continue
		}
		sh := d.sheets[k.sheet]
		rp, ok1 := sh.rows.locate(k.row)
		cp, ok2 := sh.cols.locate(k.col)
		if !ok1 || !ok2 || !rp.alive || !cp.alive || rp.pos > maxRows || cp.pos > maxCols {
			continue
		}
		out[k.sheet] = append(out[k.sheet], visibleCell{sheet: sh, row: rp.pos, col: cp.pos, state: cs})
	}
	for _, cells := range out {
		slices.SortFunc(cells, func(a, b visibleCell) int {
			if a.row != b.row {
				return cmp.Compare(a.row, b.row)
			}
			return cmp.Compare(a.col, b.col)
		})
	}
	return out
}

// Dump returns a text form of the visible state: the sheets in order and
// the input of each cell. Two replicas that have the same ops have the same
// dump. It is for tests and debugging.
func (d *Doc) Dump() string {
	var b strings.Builder
	names := d.names()
	cells := d.visibleCells()
	for _, s := range d.Sheets() {
		fmt.Fprintf(&b, "[%s]\n", s.Name)
		for _, c := range cells[s.ID] {
			ref, _ := werkbook.CoordinatesToCellName(c.col, c.row)
			fmt.Fprintf(&b, "%s %q", ref, d.input(c.sheet, c.state, names))
			if c.state.style != nil {
				fmt.Fprintf(&b, " style=%s", styleKey(c.state.style))
			}
			b.WriteByte('\n')
		}
	}
	return b.String()
}
