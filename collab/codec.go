package collab

import (
	"bytes"
	"encoding/binary"
	"encoding/json"
	"errors"
	"fmt"
	"math"

	werkbook "github.com/jpoz/werkbook"
)

// Wire format. See README.md for the layout.
//
// A batch of ops travels in the frame of rogue's serde
// ([disc u16 LE][len u32 LE][payload]), so it can share a connection, an op
// store and the ack and sync messages with Pointy's text ops.

// DiscSheetOps is the proposed rogue discriminator of a batch of sheet ops
// (sheet_ops_v0). The registry belongs to rogue (serde/discriminators.md);
// 0x40 is the first value after the core range.
const DiscSheetOps = 0x40

const (
	refKeep = 1 << iota
	refFromAbsRow
	refFromAbsCol
	refToAbsRow
	refToAbsCol
)

// EncodeBatch returns the payload of a batch of ops.
//
// The payload starts with a table of the replica ids that the batch uses;
// an id in an op names its replica by index. A random 64-bit replica id is
// ten bytes as a varint, and one cell write names four ids, so the table
// takes most of the size of a batch away.
func EncodeBatch(ops []Op) ([]byte, error) {
	e := encoder{index: map[ReplicaID]uint64{}}
	for _, op := range ops {
		if err := e.op(op); err != nil {
			return nil, err
		}
	}
	head := binary.AppendUvarint(nil, uint64(len(e.table)))
	for _, r := range e.table {
		head = binary.AppendUvarint(head, uint64(r))
	}
	head = binary.AppendUvarint(head, uint64(len(ops)))
	return append(head, e.buf...), nil
}

// DecodeBatch reads the payload of a batch of ops. It never panics on bad
// input.
func DecodeBatch(b []byte) ([]Op, error) {
	d := decoder{buf: b}
	replicas := d.count(1)
	for i := uint64(0); i < replicas && d.err == nil; i++ {
		d.table = append(d.table, ReplicaID(d.uvarint()))
	}
	n := d.count(3) // an op is at least a kind and an id
	var ops []Op
	for i := uint64(0); i < n && d.err == nil; i++ {
		ops = append(ops, d.op())
	}
	if d.err == nil && len(d.buf) != 0 {
		d.fail("%d bytes after the last op", len(d.buf))
	}
	if d.err != nil {
		return nil, d.err
	}
	return ops, nil
}

// Frame wraps a payload in the rogue wire frame.
func Frame(disc uint16, payload []byte) []byte {
	out := make([]byte, 6, 6+len(payload))
	binary.LittleEndian.PutUint16(out, disc)
	binary.LittleEndian.PutUint32(out[2:], uint32(len(payload)))
	return append(out, payload...)
}

// Unframe reads one rogue wire frame of a variable-size type and returns
// the discriminator, the payload and the rest of the input.
func Unframe(b []byte) (disc uint16, payload, rest []byte, err error) {
	if len(b) < 6 {
		return 0, nil, nil, errors.New("collab: truncated frame header")
	}
	disc = binary.LittleEndian.Uint16(b)
	n := binary.LittleEndian.Uint32(b[2:])
	if uint64(n) > uint64(len(b)-6) {
		return 0, nil, nil, errors.New("collab: truncated frame payload")
	}
	return disc, b[6 : 6+n], b[6+n:], nil
}

type encoder struct {
	buf []byte
	// table has the replica ids that the ops use, in the sequence of
	// their first use, and index the place of each one in it, from 1.
	// Index 0 is replica 0: the base rows and columns and the zero id.
	table []ReplicaID
	index map[ReplicaID]uint64
}

func (e *encoder) uvarint(v uint64) { e.buf = binary.AppendUvarint(e.buf, v) }
func (e *encoder) byte(v byte)      { e.buf = append(e.buf, v) }
func (e *encoder) bool(v bool) {
	if v {
		e.byte(1)
	} else {
		e.byte(0)
	}
}
func (e *encoder) bytes(v []byte) { e.uvarint(uint64(len(v))); e.buf = append(e.buf, v...) }
func (e *encoder) string(v string) {
	e.uvarint(uint64(len(v)))
	e.buf = append(e.buf, v...)
}
func (e *encoder) id(v ID) {
	i := uint64(0)
	if v.Replica != 0 {
		i = e.index[v.Replica]
		if i == 0 {
			e.table = append(e.table, v.Replica)
			i = uint64(len(e.table))
			e.index[v.Replica] = i
		}
	}
	e.uvarint(i)
	e.uvarint(v.Seq)
}

func (e *encoder) op(op Op) error {
	e.byte(byte(op.Kind))
	e.id(op.ID)
	switch op.Kind {
	case OpAddSheet:
		e.id(op.After)
		e.string(op.Name)
	case OpRenameSheet:
		e.id(op.Sheet)
		e.string(op.Name)
	case OpDeleteSheet:
		e.id(op.Sheet)
	case OpInsertLines:
		e.id(op.Sheet)
		e.bool(op.Cols)
		e.id(op.After)
		e.uvarint(op.Count)
	case OpDeleteLines:
		e.id(op.Sheet)
		e.bool(op.Cols)
		e.uvarint(uint64(len(op.Spans)))
		for _, s := range op.Spans {
			e.id(s.Start)
			e.uvarint(s.N)
		}
	case OpSetCell:
		e.id(op.Sheet)
		e.id(op.Row)
		e.id(op.Col)
		e.content(op.Content)
	case OpSetStyle:
		e.id(op.Sheet)
		e.id(op.Row)
		e.id(op.Col)
		// The style is JSON for now: werkbook.Style is still growing, and
		// JSON lets old readers skip fields they do not know.
		if op.Style == nil {
			e.bytes(nil)
		} else {
			b, err := styleJSON(op.Style)
			if err != nil {
				return err
			}
			e.bytes(b)
		}
	default:
		return fmt.Errorf("collab: cannot encode op kind %d", op.Kind)
	}
	return nil
}

func (e *encoder) content(c Content) {
	e.byte(byte(c.Kind))
	switch c.Kind {
	case KindNumber:
		e.buf = binary.LittleEndian.AppendUint64(e.buf, math.Float64bits(c.Number))
	case KindBool:
		e.bool(c.Bool)
	case KindString, KindError:
		e.string(c.Text)
	case KindFormula:
		e.string(c.Text)
		e.uvarint(uint64(len(c.Refs)))
		for _, r := range c.Refs {
			e.byte(refFlags(r))
			if r.Keep {
				continue
			}
			e.id(r.Sheet)
			e.id(r.From.Row)
			e.id(r.From.Col)
			e.id(r.To.Row)
			e.id(r.To.Col)
		}
	}
}

func refFlags(r Ref) byte {
	var flags byte
	set := func(bit byte, on bool) {
		if on {
			flags |= bit
		}
	}
	set(refKeep, r.Keep)
	set(refFromAbsRow, r.From.AbsRow)
	set(refFromAbsCol, r.From.AbsCol)
	set(refToAbsRow, r.To.AbsRow)
	set(refToAbsCol, r.To.AbsCol)
	return flags
}

// styleJSON returns a style as JSON without the fields that have their zero
// value: a reader gives a field that is not there its zero value, so the
// style that is read is the same. A bold font is 22 bytes this way and 153
// with all fields.
//
// It works on the JSON and not on the fields of werkbook.Style, so a field
// that werkbook adds later is written with no change here.
func styleJSON(s *werkbook.Style) ([]byte, error) {
	full, err := json.Marshal(s)
	if err != nil {
		return nil, err
	}
	var fields map[string]any
	dec := json.NewDecoder(bytes.NewReader(full))
	dec.UseNumber() // keep numbers as text: a float64 is not exact for all of them
	if err := dec.Decode(&fields); err != nil {
		return nil, err
	}
	dropZero(fields, true)
	return json.Marshal(fields) // keys are sorted: the bytes are stable
}

// dropZero removes the fields with a zero value. A group with no fields
// left goes too, apart from the groups of the style itself (top): those are
// pointers, and an empty group is not the same as no group.
func dropZero(fields map[string]any, top bool) {
	for name, v := range fields {
		switch v := v.(type) {
		case nil:
			delete(fields, name)
		case string:
			if v == "" {
				delete(fields, name)
			}
		case json.Number:
			if v == "0" {
				delete(fields, name)
			}
		case bool:
			if !v {
				delete(fields, name)
			}
		case map[string]any:
			dropZero(v, false)
			if len(v) == 0 && !top {
				delete(fields, name)
			}
		}
	}
}

type decoder struct {
	buf []byte
	err error
	// table has the replica ids of the batch (see encoder).
	table []ReplicaID
}

func (d *decoder) fail(format string, args ...any) {
	if d.err == nil {
		d.err = fmt.Errorf("collab: decode: "+format, args...)
	}
}

func (d *decoder) uvarint() uint64 {
	if d.err != nil {
		return 0
	}
	v, n := binary.Uvarint(d.buf)
	if n <= 0 {
		d.fail("bad varint")
		return 0
	}
	d.buf = d.buf[n:]
	return v
}

func (d *decoder) byte() byte {
	if d.err != nil {
		return 0
	}
	if len(d.buf) < 1 {
		d.fail("truncated")
		return 0
	}
	v := d.buf[0]
	d.buf = d.buf[1:]
	return v
}

func (d *decoder) bool() bool {
	switch d.byte() {
	case 0:
		return false
	case 1:
		return true
	}
	d.fail("bad bool")
	return false
}

func (d *decoder) bytes() []byte {
	n := d.uvarint()
	if d.err != nil {
		return nil
	}
	if n > uint64(len(d.buf)) {
		d.fail("truncated")
		return nil
	}
	v := d.buf[:n:n]
	d.buf = d.buf[n:]
	return v
}

func (d *decoder) string() string { return string(d.bytes()) }

func (d *decoder) id() ID {
	i, seq := d.uvarint(), d.uvarint()
	if i == 0 || d.err != nil {
		return ID{Seq: seq}
	}
	if i > uint64(len(d.table)) {
		d.fail("replica index %d, the batch has %d", i, len(d.table))
		return ID{}
	}
	return ID{Replica: d.table[i-1], Seq: seq}
}

// count reads a count of items that each take at least min bytes.
func (d *decoder) count(min int) uint64 {
	n := d.uvarint()
	if d.err == nil && n > uint64(len(d.buf)/min) {
		d.fail("count %d is larger than the payload", n)
		return 0
	}
	return n
}

func (d *decoder) op() Op {
	op := Op{Kind: OpKind(d.byte()), ID: d.id()}
	switch op.Kind {
	case OpAddSheet:
		op.After = d.id()
		op.Name = d.string()
	case OpRenameSheet:
		op.Sheet = d.id()
		op.Name = d.string()
	case OpDeleteSheet:
		op.Sheet = d.id()
	case OpInsertLines:
		op.Sheet = d.id()
		op.Cols = d.bool()
		op.After = d.id()
		op.Count = d.uvarint()
	case OpDeleteLines:
		op.Sheet = d.id()
		op.Cols = d.bool()
		n := d.count(3)
		for i := uint64(0); i < n && d.err == nil; i++ {
			op.Spans = append(op.Spans, Span{Start: d.id(), N: d.uvarint()})
		}
	case OpSetCell:
		op.Sheet, op.Row, op.Col = d.id(), d.id(), d.id()
		op.Content = d.content()
	case OpSetStyle:
		op.Sheet, op.Row, op.Col = d.id(), d.id(), d.id()
		if b := d.bytes(); len(b) > 0 && d.err == nil {
			op.Style = new(werkbook.Style)
			if err := json.Unmarshal(b, op.Style); err != nil {
				d.fail("style: %v", err)
			}
		}
	default:
		d.fail("unknown op kind %d", op.Kind)
	}
	return op
}

func (d *decoder) content() Content {
	c := Content{Kind: Kind(d.byte())}
	switch c.Kind {
	case KindEmpty:
	case KindNumber:
		if len(d.buf) < 8 {
			d.fail("truncated")
			return c
		}
		c.Number = math.Float64frombits(binary.LittleEndian.Uint64(d.buf))
		d.buf = d.buf[8:]
	case KindBool:
		c.Bool = d.bool()
	case KindString, KindError:
		c.Text = d.string()
	case KindFormula:
		c.Text = d.string()
		n := d.count(1)
		for i := uint64(0); i < n && d.err == nil; i++ {
			flags := d.byte()
			r := Ref{
				Keep: flags&refKeep != 0,
				From: Point{AbsRow: flags&refFromAbsRow != 0, AbsCol: flags&refFromAbsCol != 0},
				To:   Point{AbsRow: flags&refToAbsRow != 0, AbsCol: flags&refToAbsCol != 0},
			}
			if !r.Keep {
				r.Sheet = d.id()
				r.From.Row, r.From.Col = d.id(), d.id()
				r.To.Row, r.To.Col = d.id(), d.id()
			}
			c.Refs = append(c.Refs, r)
		}
	default:
		d.fail("unknown content kind %d", c.Kind)
	}
	return c
}
