package bridge

import (
	"testing"
)

// Each example opens, has no cell with an error or an unknown function, has
// its charts with data, and survives a save and an open.
func TestExamples(t *testing.T) {
	wantCharts := map[string]int{"charts": 5, "sales": 3, "budget": 2, "loan": 2, "arrays": 1, "grades": 3}
	examples := Examples()
	if len(examples) != len(wantCharts) {
		t.Fatalf("Examples() has %d entries, want %d", len(examples), len(wantCharts))
	}
	seen := map[string]bool{}
	for _, ex := range examples {
		t.Run(ex.ID, func(t *testing.T) {
			if ex.Title == "" || ex.Description == "" || ex.FileName == "" || seen[ex.ID] {
				t.Fatalf("example entry is not complete or not unique: %+v", ex)
			}
			seen[ex.ID] = true

			s := NewSession()
			sheets, err := s.OpenExample(ex.ID)
			if err != nil {
				t.Fatalf("OpenExample: %v", err)
			}
			if len(sheets) == 0 || sheets[0].MaxRow < 2 {
				t.Fatalf("sheets = %+v", sheets)
			}
			check := func(s *Session, step string) {
				t.Helper()
				charts := 0
				for _, info := range s.Sheets() {
					cells, err := s.GetRange(info.Name, 1, 1, info.MaxRow, info.MaxCol)
					if err != nil {
						t.Fatalf("%s: GetRange: %v", step, err)
					}
					for _, c := range cells {
						if c.Type == "error" {
							t.Errorf("%s: %s!R%dC%d (%s) = %s", step, info.Name, c.Row, c.Col, c.Input, c.Display)
						}
					}
					list, err := s.Charts(info.Name)
					if err != nil {
						t.Fatalf("%s: Charts: %v", step, err)
					}
					for _, chart := range list {
						charts++
						// The UI does not draw a chart with no size.
						if chart.Width <= 0 || chart.Height <= 0 || chart.Row < 1 || chart.Col < 1 {
							t.Errorf("%s: chart %q has size %dx%d at R%dC%d", step, chart.Title, chart.Width, chart.Height, chart.Row, chart.Col)
						}
						for _, ser := range chart.Series {
							numbers := 0
							for _, v := range ser.Values {
								if v != nil {
									numbers++
								}
							}
							if numbers == 0 || numbers != len(ser.Values) {
								t.Errorf("%s: chart %q series %q has %d numbers in %d points", step, chart.Title, ser.Name, numbers, len(ser.Values))
							}
							if ser.Name == "" {
								t.Errorf("%s: chart %q has a series with no name", step, chart.Title)
							}
						}
					}
				}
				if charts != wantCharts[ex.ID] {
					t.Errorf("%s: %d charts, want %d", step, charts, wantCharts[ex.ID])
				}
			}
			check(s, "built")

			data, err := s.Save()
			if err != nil {
				t.Fatalf("Save: %v", err)
			}
			reopened := NewSession()
			if _, err := reopened.Open(data); err != nil {
				t.Fatalf("Open of the saved example: %v", err)
			}
			check(reopened, "saved and opened")
		})
	}
}

func TestExampleValues(t *testing.T) {
	display := func(t *testing.T, id, sheet string, row, col int) string {
		t.Helper()
		s := NewSession()
		if _, err := s.OpenExample(id); err != nil {
			t.Fatalf("OpenExample: %v", err)
		}
		cells, err := s.GetRange(sheet, row, col, row, col)
		if err != nil || len(cells) != 1 {
			t.Fatalf("GetRange: %v, %d cells", err, len(cells))
		}
		return cells[0].Display
	}
	tests := []struct {
		name, id, sheet string
		row, col        int
		want            string
	}{
		{"sales best month", "sales", "Sales", 16, 2, "Dec"},
		{"sales best region", "sales", "Sales", 18, 2, "North"},
		{"budget over plan", "budget", "Budget", 15, 2, "3"},
		{"loan payment", "loan", "Loan", 4, 2, "2,838.70"},
		{"loan last balance", "loan", "Loan", 127, 5, "0.00"},
		{"arrays unique spill", "arrays", "Orders", 5, 6, "South"},
		{"arrays sort spill", "arrays", "Orders", 2, 11, "40"},
		{"arrays filter spill", "arrays", "Orders", 4, 15, "Lamp"},
		{"grades letter", "grades", "Grades", 2, 7, "A"},
		{"grades rank", "grades", "Grades", 9, 8, "1"},
		{"grades count of F", "grades", "Grades", 6, 11, "2"},
	}
	for _, tt := range tests {
		t.Run(tt.name, func(t *testing.T) {
			if got := display(t, tt.id, tt.sheet, tt.row, tt.col); got != tt.want {
				t.Errorf("%s!R%dC%d = %q, want %q", tt.sheet, tt.row, tt.col, got, tt.want)
			}
		})
	}
}

func TestOpenExampleUnknownKeepsTheWorkbook(t *testing.T) {
	s := NewSession()
	if err := s.SetCell("Sheet1", 1, 1, "keep"); err != nil {
		t.Fatal(err)
	}
	if _, err := s.OpenExample("nope"); err == nil {
		t.Fatal("OpenExample with an unknown id: no error")
	}
	cells, err := s.GetRange("Sheet1", 1, 1, 1, 1)
	if err != nil || len(cells) != 1 || cells[0].Display != "keep" {
		t.Errorf("the workbook changed: %+v, %v", cells, err)
	}
	if !s.History().CanUndo {
		t.Error("the history changed")
	}

	// An example replaces the workbook and clears the history.
	if _, err := s.OpenExample("charts"); err != nil {
		t.Fatalf("OpenExample: %v", err)
	}
	if s.History().CanUndo {
		t.Error("the history of the old workbook stays after OpenExample")
	}
}
