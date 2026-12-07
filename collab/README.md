# collab

`collab` makes a werkbook workbook editable by several people at once. It is
pure Go with no dependencies beyond werkbook, and it is designed to share a
transport, an op store and end-to-end encryption with Pointy's
[rogue](https://github.com/pointyink/rogue) as the spreadsheet half of a
collaborative office suite.

Status: first slice. The data model, the ops, the merge rules, the wire
codec and a werkbook build are done and tested. Integration with the web
editor, the transport, snapshots, encryption and undo are next (see below).

## The model

The source of truth is an append-only log of ops. XLSX is import and export
only. Each replica folds the ops it has into its state and builds a werkbook
`File` from it, which it calculates for itself. Ops carry what users typed
(values, formula text, styles, structure), never formula results, so no
server needs the formula engine and every op can be encrypted end to end.

The state is a function of the set of ops a replica has. Two replicas with
the same ops have the same state, whatever order the ops came in and however
many times. Two building blocks give that:

- **Last-write-wins registers** for cell content, cell style and sheet
  names. Every op has a Lamport stamp `(seq, replica)`; a register keeps the
  value of the largest stamp. Content and style are separate registers, so a
  bold and a concurrent edit of the same cell both survive.
- **Sequences of stable ids** for the sheets of a workbook and the rows and
  columns of each sheet (an RGA/Fugue-style tree, in `axis.go`). Cells are
  keyed by `(sheet id, row id, column id)`, never by coordinates.

Stable ids are what make concurrent structure edits keep their intent.
Alice edits B10 while Bob inserts a row at 5: with coordinate keys her edit
lands on the wrong row. With ids it stays on its cell, which is now B11.

### Formulas

A formula is stored as the text the author typed plus, for each reference
in it, the ids of the cells it names (`Content.Refs`). When a replica builds
its workbook, it writes each reference again against its current order of
rows, columns and sheets. So `=SUM(A1:A10)` typed by Alice becomes
`=SUM(A1:A11)` after Bob's concurrent insert at row 5, on every replica.
A range whose first or last row was deleted shrinks to the rows that are
left; a deleted single cell, a range with no rows left, or a deleted sheet
becomes `#REF!`. A renamed sheet is followed, because references name sheets
by id. The formula engine itself is unchanged: ids exist only in the log.

A row inserted directly below a range is outside it, as in Excel, also when
the last row of the range was deleted before. That case needs care: an
insert goes after the row above it, so the new row is before the deleted
corner in the order. A delete therefore keeps the id of its op, and a row is
in the range only if it was inserted above a row of the range that was not
deleted yet (`axis.rangeEnd`). For ops that did not see each other, "yet" is
the order of the ids, which is one of the two results that Excel could give.

A formula has at most 8,192 characters, as in Excel. Every replica refuses a
longer one, so it never reaches a build. If werkbook still refuses a formula
when the workbook is built (written against the current rows and sheet
names it can be larger than it was), that one cell shows `#VALUE!` on every
replica and the rest of the workbook is built.

### Ops that arrive early

An op that names a row, column or sheet that the replica does not have yet
(because the op that made it is still on its way) is parked and applied when
that op arrives. An op that no replica can apply returns an error.

Parked ops are kept by the first thing they wait for, so an op that arrives
finds the ops it frees directly, and an op that is delivered again while it
waits is kept once.

### Ids and the clock

A Seq is at most 2^53-1 (exact in a float64, so in JSON and JavaScript). An
op with a larger Seq is invalid for every replica. Without the limit, one op
with a Seq near 2^64 would make the clock of every replica wrap, and their
next ops would use old ids again and lose to every earlier write. An edit
that is refused does not move the clock. A replica whose clock is at the
limit makes no more ops and says so: one op with the largest valid Seq can
still stop the writes to a document, but nothing is lost without a word.

### Speed

The order of rows, columns and sheets is a balanced tree of pieces of runs
with counts, so an insert, a delete and a lookup by position or by id take
logarithmic time. 32,000 single row inserts take about 20 ms, also when a
lookup follows each one. A build of the workbook (`File`) is still a full
build: about 250 ms for 200,000 cells, nearly all of it in werkbook (cell
writes, formula compile, calculation). The integration with the editor
replaces it with changes to an open `File`.

## API

```go
alice, _ := collab.New(aliceReplicaID) // random 64-bit id per session
op, _ := alice.AddSheet("Sheet1")
send(op)

bob, _ := collab.New(bobReplicaID)
bob.Apply(received...)                 // any order, duplicates ok

sheet, _ := bob.SheetID("Sheet1")
op, _ = bob.SetFormula(sheet, 12, 1, "=SUM(A1:A10)")
op, _ = bob.InsertRows(sheet, 5, 1)

f, _ := bob.File()                     // *werkbook.File, calculated
```

Local edits take positions (as the user sees them), turn them into ids,
apply the op and return it for the caller to send. Ops: `AddSheet`,
`RenameSheet`, `DeleteSheet`, `InsertRows`/`Cols`, `DeleteRows`/`Cols`,
`SetValue`, `SetFormula`, `SetStyle`.

## Wire format

A batch of ops travels in rogue's serde frame,
`[disc u16 LE][len u32 LE][payload]`, with the proposed discriminator
`0x40` (`sheet_ops_v0`, the first value after rogue's core range). It can
then share rogue's connection, op store, `ack_v0` and sync messages.

Payload: `uvarint replicas`, then that many replica ids (uvarints), then
`uvarint count` and `count` ops. Integers are uvarints; a string is
`uvarint length, bytes`. An id is `replica index, seq`: index 0 is replica 0
(the base rows and columns, and the zero id), index k is entry k of the
table. A random 64-bit replica id is ten bytes as a varint and one cell
write names four ids, so the table halves a batch of cell writes (19 bytes
for a number on base rows, 37 before) and takes more off formulas.

| op | fields after `kind u8, id` |
| --- | --- |
| 1 AddSheet | after id, name |
| 2 RenameSheet | sheet id, name |
| 3 DeleteSheet | sheet id |
| 4 InsertLines | sheet id, cols u8, after id, count (new ids are id .. id+count-1) |
| 5 DeleteLines | sheet id, cols u8, span count, spans (start id, n) |
| 6 SetCell | sheet id, row id, col id, content |
| 7 SetStyle | sheet id, row id, col id, style (length-prefixed JSON without zero-valued fields; length 0 = default) |

Content: `kind u8`, then nothing (empty), `f64 LE` (number), `u8` (bool),
a string (string, error literal), or for a formula the text, a ref count and
per ref `flags u8` (keep, and the four `$` flags), then unless keep: sheet
id (0:0 = own sheet), from row, from col, to row, to col.

Differences from rogue's `node_id_v0` worth agreeing on: the replica id here
is 64 bits, not 16. With last-write-wins a replica id collision silently
loses writes, and with random 16-bit ids the chance of one reaches 50% at
about 300 sessions on a document. Seq is 64 bits for the same headroom.

## Tests

- `TestConvergence`: 2 to 4 replicas make random edits (values, formulas
  across sheets, styles, row and column inserts and deletes, sheet add,
  rename, delete), get each other's ops partly, shuffled, duplicated and
  through the codec, over many rounds, then everything. All replicas must
  end with the same state and the same calculated values. 300 seeds. The
  test fails if cell writes ignore stamps or if the row order depends on
  arrival order.
- Scenario tests for intent: edits beside concurrent inserts and deletes,
  range edges, deleted references, sheet rename and delete, two sheets
  added with the same name at once, out-of-order delivery.
- Codec round trip of every op kind, truncation, and `FuzzDecodeBatch`
  (decode, re-encode, apply; never panics).
- The order against two models (`axis_test.go`): a plain slice for the
  positions of one replica, and the tree of the definition, one node for
  each element, for several replicas. Convergence tests compare replicas
  that run the same code; these compare the code with the definition.
- `harden_test.go`: ops that must not harm a document (a Seq past the
  limit, a formula that is too long or that werkbook refuses), edits that
  are refused, styles that the caller changes later, and parked ops.

## Known limits

- Two replicas can delete the last two sheets at the same time; the
  workbook is then empty, and `File` gives one empty sheet.
- Sort is not an op yet. Written as cell writes, an edit made at the same
  time to a sorted range can land on the row's old position. A row move op
  fixes it.
- After rows are deleted, the sheet has fewer than 1,048,576 rows, so the
  last rows cannot be addressed until rows are inserted again.
- Volatile functions (`RAND`, `NOW`) give each replica its own results.
- Not yet covered: defined names, tables, merged cells, charts, column
  widths and row heights, freeze panes.
- werkbook calculates a reference cycle differently from build to build
  today (it depends on map order). The convergence test compares calculated
  values only for formulas that cannot form a cycle; that is a werkbook
  engine issue to fix separately.

## Next

1. Integration with the web editor: emit ops from `Session.mutate`
   (`web/internal/bridge/history.go`) and apply remote ops to the open
   `File` without a full build. Two tabs synced over `BroadcastChannel`.
2. Transport: route discriminator `0x40` through rogue's `sync-client`.
3. Snapshots written by clients (the server cannot compact encrypted ops),
   then encryption of op payloads with the document key.
4. Collaborative undo: undo writes the inverse of your own last step as a
   new op, and skips cells that someone else changed since.
5. Presence (selections) over `json_envelope_v0`.

## Rejected: the XLSX XML as the CRDT

rogue makes HTML the CRDT, but the XLSX XML cannot play that role. Cells
refer to strings and styles by index into other parts, so concurrent appends
collide. A row insert rewrites every later `r` attribute and every formula
that points past it. Excel refuses files a merge can easily produce, such as
duplicate cells or rows out of order. The XML holds formula results, so
every recalculation would write ops. And an XLSX is many parts that must
agree. For documents the file format is the editing model; for sheets the
editing model is cells on rows and columns, and the XML is how it is saved.
What we keep: ops have the fields of an OOXML cell, and parts werkbook does
not model will travel in snapshots as whole blobs.
