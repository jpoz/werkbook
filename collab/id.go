package collab

import "fmt"

// ReplicaID names one writer of a document: one editor session. Each
// replica of a document must have its own id. Replica 0 is reserved for the
// rows and columns that every sheet has from the start.
//
// The id is 64 bits wide on purpose. Last-write-wins breaks ties on the
// replica, so two sessions with the same id can silently lose writes; a
// random 64-bit id makes that practically impossible, a random 16-bit id
// does not (see plans/08-collaboration.md).
type ReplicaID uint64

// ID is a Lamport stamp: the identity and the order of an op, and the
// identity of one row, column or sheet.
//
// Seq is one more than the largest Seq the replica had seen when it made
// the op, so an op is always ordered after every op it could have seen.
// Ops that no replica saw before the other (concurrent ops) are ordered by
// Seq and then by Replica, which every replica computes in the same way.
type ID struct {
	Seq     uint64
	Replica ReplicaID
}

// Less reports whether a is ordered before b.
func (a ID) Less(b ID) bool {
	if a.Seq != b.Seq {
		return a.Seq < b.Seq
	}
	return a.Replica < b.Replica
}

// IsZero reports whether the id is the zero id. The zero id means "none"
// (no op yet, or the start of a sequence).
func (a ID) IsZero() bool { return a == ID{} }

func (a ID) String() string { return fmt.Sprintf("%d:%d", a.Replica, a.Seq) }

// add returns the id of the element n places after a in the same run.
func (a ID) add(n uint64) ID { return ID{Seq: a.Seq + n, Replica: a.Replica} }

// isBase reports whether a names one of the rows or columns that a sheet
// has from the start.
func (a ID) isBase() bool { return a.Replica == 0 && a.Seq != 0 }

// Span is a run of n consecutive ids of one replica: Start, Start+1, ...
type Span struct {
	Start ID
	N     uint64
}
