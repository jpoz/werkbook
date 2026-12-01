package werkbook

import (
	"testing"

	"github.com/jpoz/werkbook/formula"
)

func TestShiftedDrawingMarker(t *testing.T) {
	insert := formula.StructuralEdit{At: 5, Count: 2}            // rows 5 and 6 are new
	del := formula.StructuralEdit{At: 3, Count: 2, Delete: true} // rows 3 and 4 go
	last := formula.StructuralEdit{At: MaxRows, Count: 1}
	for _, tc := range []struct {
		name   string
		e      formula.StructuralEdit
		index  int
		offset int64
		end    bool
		want   int
		wantO  int64
	}{
		{"insert above the line", insert, 4, 9, false, 6, 9},
		{"insert below the line", insert, 3, 9, false, 3, 9},
		{"insert at the end of the object", insert, 4, 0, true, 4, 0},
		{"insert in the last line of the object", insert, 4, 10, true, 6, 10},
		{"delete of the line", del, 2, 9, false, 2, 0},
		{"delete above the line", del, 5, 9, false, 3, 9},
		{"delete of the last line of the object", del, 4, 0, true, 2, 0},
		{"delete of the line of the end", del, 3, 50, true, 2, 0},
		{"delete above the end", del, 6, 0, true, 4, 0},
		{"insert that pushes the line off the sheet", last, MaxRows - 1, 9, false, MaxRows - 1, 0},
	} {
		got, gotO := shiftedDrawingMarker(tc.e, tc.index, tc.offset, tc.end)
		if got != tc.want || gotO != tc.wantO {
			t.Errorf("%s: shiftedDrawingMarker(%d, %d, %v) = %d, %d; want %d, %d",
				tc.name, tc.index, tc.offset, tc.end, got, gotO, tc.want, tc.wantO)
		}
	}
}
