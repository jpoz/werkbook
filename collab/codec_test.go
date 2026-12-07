package collab

import (
	"bytes"
	"reflect"
	"testing"

	werkbook "github.com/jpoz/werkbook"
)

func sampleOps() []Op {
	id := func(r, s uint64) ID { return ID{Replica: ReplicaID(r), Seq: s} }
	return []Op{
		{ID: id(7, 1), Kind: OpAddSheet, Name: "Sheet1"},
		{ID: id(7, 2), Kind: OpAddSheet, After: id(7, 1), Name: "Données ✓"},
		{ID: id(9, 3), Kind: OpRenameSheet, Sheet: id(7, 2), Name: "Data"},
		{ID: id(9, 4), Kind: OpDeleteSheet, Sheet: id(7, 2)},
		{ID: id(7, 5), Kind: OpInsertLines, Sheet: id(7, 1), Cols: true, After: id(0, 3), Count: 4},
		{ID: id(7, 9), Kind: OpDeleteLines, Sheet: id(7, 1), Spans: []Span{{Start: id(0, 5), N: 3}, {Start: id(7, 6), N: 1}}},
		{ID: id(1<<63, 10), Kind: OpSetCell, Sheet: id(7, 1), Row: id(0, 1), Col: id(7, 5), Content: Content{Kind: KindNumber, Number: -1.5e300}},
		{ID: id(7, 11), Kind: OpSetCell, Sheet: id(7, 1), Row: id(0, 1), Col: id(0, 1), Content: Content{Kind: KindString, Text: "héllo"}},
		{ID: id(7, 12), Kind: OpSetCell, Sheet: id(7, 1), Row: id(0, 1), Col: id(0, 1), Content: Content{Kind: KindBool, Bool: true}},
		{ID: id(7, 13), Kind: OpSetCell, Sheet: id(7, 1), Row: id(0, 1), Col: id(0, 1), Content: Content{Kind: KindError, Text: "#N/A"}},
		{ID: id(7, 14), Kind: OpSetCell, Sheet: id(7, 1), Row: id(0, 1), Col: id(0, 1), Content: Content{}},
		{ID: id(7, 15), Kind: OpSetCell, Sheet: id(7, 1), Row: id(0, 2), Col: id(0, 1), Content: Content{
			Kind: KindFormula,
			Text: "SUM($A$1:B3)+Other!C:C+[1]X!A1",
			Refs: []Ref{
				{From: Point{Row: id(0, 1), Col: id(0, 1), AbsRow: true, AbsCol: true}, To: Point{Row: id(0, 3), Col: id(0, 2)}},
				{Sheet: id(7, 2), From: Point{Col: id(0, 3)}, To: Point{Col: id(0, 3)}},
				{Keep: true},
			},
		}},
		{ID: id(7, 16), Kind: OpSetStyle, Sheet: id(7, 1), Row: id(0, 1), Col: id(0, 1), Style: &werkbook.Style{
			Font: &werkbook.Font{Name: "Inter", Size: 11, Bold: true, Color: "FF0000"},
			Fill: &werkbook.Fill{Color: "00FF00"}, NumFmt: "0.00%",
		}},
		{ID: id(7, 17), Kind: OpSetStyle, Sheet: id(7, 1), Row: id(0, 1), Col: id(0, 1)},
	}
}

func TestCodecRoundTrip(t *testing.T) {
	ops := sampleOps()
	payload, err := EncodeBatch(ops)
	if err != nil {
		t.Fatal(err)
	}
	disc, body, rest, err := Unframe(Frame(DiscSheetOps, payload))
	if err != nil || disc != DiscSheetOps || len(rest) != 0 || !bytes.Equal(body, payload) {
		t.Fatalf("frame: disc %d rest %d err %v", disc, len(rest), err)
	}
	got, err := DecodeBatch(body)
	if err != nil {
		t.Fatal(err)
	}
	if !reflect.DeepEqual(got, ops) {
		t.Fatalf("round trip differs:\n got %+v\nwant %+v", got, ops)
	}
}

func TestDecodeRejectsTruncation(t *testing.T) {
	payload, _ := EncodeBatch(sampleOps())
	for n := 0; n < len(payload); n++ {
		if _, err := DecodeBatch(payload[:n]); err == nil {
			t.Fatalf("DecodeBatch of %d of %d bytes = nil error", n, len(payload))
		}
	}
	if _, err := DecodeBatch(append(payload, 0)); err == nil {
		t.Fatal("trailing byte accepted")
	}
	if _, _, _, err := Unframe([]byte{0x40, 0, 9, 0, 0, 0, 1}); err == nil {
		t.Fatal("short frame accepted")
	}
}

// FuzzDecodeBatch checks that the decoder never panics, and that what it
// accepts encodes back to bytes that decode to the same ops.
func FuzzDecodeBatch(f *testing.F) {
	payload, _ := EncodeBatch(sampleOps())
	f.Add(payload)
	f.Add([]byte{})
	f.Add([]byte{0xff, 0xff, 0xff, 0xff, 0x0f})
	f.Fuzz(func(t *testing.T, b []byte) {
		ops, err := DecodeBatch(b)
		if err != nil {
			return
		}
		again, err := EncodeBatch(ops)
		if err != nil {
			t.Fatal(err)
		}
		ops2, err := DecodeBatch(again)
		if err != nil {
			t.Fatal(err)
		}
		if !reflect.DeepEqual(ops, ops2) {
			t.Fatalf("unstable round trip")
		}
		// Applying arbitrary decoded ops must not panic either.
		d, _ := New(1)
		_ = d.Apply(ops...)
		_ = d.Dump()
		_, _ = d.File()
	})
}

// A style travels without the fields that have their zero value, and is the
// same style when it is read.
func TestStyleEncoding(t *testing.T) {
	styles := []*werkbook.Style{
		{},
		{Font: &werkbook.Font{}}, // an empty group is not the same as no group
		{Font: &werkbook.Font{Bold: true}},
		{NumFmtID: 14},
		{
			Font:      &werkbook.Font{Name: "Inter", Size: 10.5, Bold: true, Italic: true, Underline: true, Color: "FF0000"},
			Fill:      &werkbook.Fill{Color: "00FF00"},
			Border:    &werkbook.Border{Left: werkbook.BorderSide{Style: werkbook.BorderThin, Color: "000000"}, Bottom: werkbook.BorderSide{Style: werkbook.BorderDouble}},
			Alignment: &werkbook.Alignment{WrapText: true},
			NumFmt:    `#,##0.00;[Red]-#,##0.00`,
		},
	}
	for _, style := range styles {
		op := Op{ID: ID{Seq: 3, Replica: 7}, Kind: OpSetStyle, Sheet: ID{Seq: 1, Replica: 7}, Row: ID{Seq: 1}, Col: ID{Seq: 1}, Style: style}
		payload, err := EncodeBatch([]Op{op})
		if err != nil {
			t.Fatal(err)
		}
		got, err := DecodeBatch(payload)
		if err != nil {
			t.Fatal(err)
		}
		if !reflect.DeepEqual(got, []Op{op}) {
			t.Fatalf("style %+v was read as %+v", style, got[0].Style)
		}
	}
	bold, err := styleJSON(styles[2])
	if err != nil {
		t.Fatal(err)
	}
	if want := `{"Font":{"Bold":true}}`; string(bold) != want {
		t.Fatalf("bold style = %s, want %s", bold, want)
	}
}

// An id names its replica by its place in the table of the batch, so a
// batch has each replica id once.
func TestReplicaTable(t *testing.T) {
	replica := ReplicaID(0xDEADBEEFCAFEF00D) // ten bytes as a varint
	sheet := ID{Seq: 1, Replica: replica}
	var ops []Op
	for i := uint64(0); i < 100; i++ {
		ops = append(ops, Op{ID: ID{Seq: 2 + i, Replica: replica}, Kind: OpSetCell, Sheet: sheet, Row: ID{Seq: 1 + i}, Col: ID{Seq: 1},
			Content: Content{Kind: KindNumber, Number: float64(i)}})
	}
	payload, err := EncodeBatch(ops)
	if err != nil {
		t.Fatal(err)
	}
	if got, err := DecodeBatch(payload); err != nil || !reflect.DeepEqual(got, ops) {
		t.Fatalf("round trip: %v", err)
	}
	// kind, id, sheet, row, col: 9 bytes, and 9 for the number.
	if per := len(payload) / len(ops); per > 20 {
		t.Fatalf("%d bytes for each cell write", per)
	}

	// No replicas in the table, one op, whose id names replica 1.
	bad := []byte{0, 1, byte(OpDeleteSheet), 1, 5, 0, 1}
	if _, err := DecodeBatch(bad); err == nil {
		t.Fatal("an id with a replica that is not in the table was accepted")
	}
	// The same op with replica 9 in the table.
	good := []byte{1, 9, 1, byte(OpDeleteSheet), 1, 5, 0, 1}
	got, err := DecodeBatch(good)
	want := []Op{{ID: ID{Seq: 5, Replica: 9}, Kind: OpDeleteSheet, Sheet: ID{Seq: 1}}}
	if err != nil || !reflect.DeepEqual(got, want) {
		t.Fatalf("got %+v, %v", got, err)
	}
}
