package werkbook

import "testing"

func BenchmarkStoredSheetExtents(b *testing.B) {
	s := New().Sheet("Sheet1")
	for row := 1; row <= 256; row++ {
		r := s.ensureRow(row)
		for col := 1; col <= 256; col++ {
			r.ensureCell(col)
		}
	}
	if s.MaxRow() != 256 || s.MaxCol() != 256 {
		b.Fatal("incorrect extents")
	}
	b.ReportAllocs()
	b.ResetTimer()
	for i := 0; i < b.N; i++ {
		if s.MaxRow() != 256 || s.MaxCol() != 256 {
			b.Fatal("incorrect extents")
		}
	}
}
