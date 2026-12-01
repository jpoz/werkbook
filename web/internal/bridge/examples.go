package bridge

import (
	"fmt"
	"strings"

	"github.com/jpoz/werkbook"
)

// Example describes one example workbook that the module can make.
type Example struct {
	ID          string `json:"id"`
	Title       string `json:"title"`
	Description string `json:"description"`
	// FileName is the name that the UI gives the workbook.
	FileName string `json:"fileName"`
}

type exampleDef struct {
	Example
	build func(b *exampleBuilder)
}

// exampleDefs are the example workbooks, in the sequence of the start
// screen. Each one is built in memory with the public API of the library,
// so the module has no example files.
var exampleDefs = []exampleDef{
	{Example{"charts", "Chart gallery", "One chart of each kind: column, bar, line, pie and scatter.", "chart-gallery.xlsx"}, buildChartGallery},
	{Example{"sales", "Sales dashboard", "Monthly sales of four regions with totals, a best-month lookup and three charts.", "sales-dashboard.xlsx"}, buildSalesDashboard},
	{Example{"budget", "Monthly budget", "Planned and actual spending by category, with differences and percentages.", "monthly-budget.xlsx"}, buildBudget},
	{Example{"loan", "Loan calculator", "PMT with a payment schedule of 120 months. Change the inputs and the charts follow.", "loan-calculator.xlsx"}, buildLoan},
	{Example{"arrays", "Dynamic arrays", "UNIQUE, SORT, FILTER and SEQUENCE formulas that spill, and a chart on a spilled range.", "dynamic-arrays.xlsx"}, buildDynamicArrays},
	{Example{"grades", "Gradebook", "Averages, letter grades with IFS, ranks, and a chart of the grade distribution.", "gradebook.xlsx"}, buildGradebook},
}

// Examples returns the example workbooks.
func Examples() []Example {
	out := make([]Example, len(exampleDefs))
	for i, def := range exampleDefs {
		out[i] = def.Example
	}
	return out
}

// OpenExample replaces the workbook with the example that has the given id,
// and clears the history and the internal clipboard. If the id is not known,
// the session keeps the workbook and the history it had.
func (s *Session) OpenExample(id string) ([]SheetInfo, error) {
	f, err := buildExample(id)
	if err != nil {
		return nil, err
	}
	s.setFile(f)
	return s.Sheets(), nil
}

func buildExample(id string) (*werkbook.File, error) {
	for _, def := range exampleDefs {
		if def.ID != id {
			continue
		}
		b := &exampleBuilder{}
		def.build(b)
		if b.err != nil {
			return nil, fmt.Errorf("example %q: %w", id, b.err)
		}
		return b.file, nil
	}
	return nil, fmt.Errorf("example %q not found", id)
}

// exampleBuilder writes one example workbook. It keeps the first error, so
// a build function has no error checks.
type exampleBuilder struct {
	file *werkbook.File
	sh   *werkbook.Sheet
	err  error
}

func (b *exampleBuilder) fail(err error) {
	if b.err == nil && err != nil {
		b.err = err
	}
}

// sheet starts the workbook with a sheet of the given name.
func (b *exampleBuilder) sheet(name string) {
	b.file = werkbook.New(werkbook.FirstSheet(name))
	b.sh = b.file.Sheet(name)
}

// set writes one cell. A string that starts with "=" is a formula.
func (b *exampleBuilder) set(col, row int, v any) {
	ref, err := werkbook.CoordinatesToCellName(col, row)
	if err != nil {
		b.fail(err)
		return
	}
	if text, ok := v.(string); ok && strings.HasPrefix(text, "=") {
		b.fail(b.sh.SetFormula(ref, text[1:]))
		return
	}
	b.fail(b.sh.SetValue(ref, v))
}

// row writes the values in one row, from column col to the right. A nil
// value leaves its cell empty.
func (b *exampleBuilder) row(col, row int, vals ...any) {
	for i, v := range vals {
		if v != nil {
			b.set(col+i, row, v)
		}
	}
}

func (b *exampleBuilder) style(rng string, st *werkbook.Style) {
	b.fail(b.sh.SetRangeStyle(rng, st))
}

func (b *exampleBuilder) widths(width float64, cols ...string) {
	for _, col := range cols {
		b.fail(b.sh.SetColumnWidth(col, width))
	}
}

func (b *exampleBuilder) chart(c werkbook.Chart) {
	b.fail(b.sh.AddChart(c))
}

func (b *exampleBuilder) freeze(rows, cols int) {
	b.fail(b.sh.SetFreezePanes(rows, cols))
}

// Styles of the examples.
var (
	exampleHeader = &werkbook.Style{Font: &werkbook.Font{Bold: true, Color: "FFFFFF"}, Fill: &werkbook.Fill{Color: "0F766E"}}
	exampleBold   = &werkbook.Style{Font: &werkbook.Font{Bold: true}}
	exampleNote   = &werkbook.Style{Font: &werkbook.Font{Italic: true, Color: "646C76"}}
)

func numFmt(code string, bold bool) *werkbook.Style {
	st := &werkbook.Style{NumFmt: code}
	if bold {
		st.Font = &werkbook.Font{Bold: true}
	}
	return st
}

var monthNames = []string{"Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"}

func buildChartGallery(b *exampleBuilder) {
	b.sheet("Charts")
	b.row(1, 1, "Month", "Sales", "Cost")
	for i, vals := range [][2]float64{{10, 4}, {20, 8.5}, {30, 12}, {25, 15}, {34, 16}, {41, 19}} {
		b.row(1, i+2, monthNames[i], vals[0], vals[1])
	}
	b.style("A1:C1", exampleHeader)
	b.row(1, 9, "Change a number: all charts follow.")
	b.style("A9", exampleNote)

	two := []werkbook.ChartSeries{
		{NameRef: "B1", Categories: "A2:A7", Values: "B2:B7"},
		{NameRef: "C1", Categories: "A2:A7", Values: "C2:C7"},
	}
	b.chart(werkbook.Chart{Type: werkbook.ChartColumn, Title: "Column", Anchor: "E1", XAxisTitle: "Month", YAxisTitle: "USD", Series: two})
	b.chart(werkbook.Chart{Type: werkbook.ChartBar, Title: "Bar", Anchor: "K1", Legend: werkbook.ChartLegendBottom, Series: two})
	b.chart(werkbook.Chart{Type: werkbook.ChartLine, Title: "Line", Anchor: "E15", Series: two})
	b.chart(werkbook.Chart{Type: werkbook.ChartPie, Title: "Pie", Anchor: "K15", Series: two[:1]})
	b.chart(werkbook.Chart{
		Type: werkbook.ChartScatter, Title: "Scatter", Anchor: "E29", XAxisTitle: "Sales", YAxisTitle: "Cost",
		Legend: werkbook.ChartLegendNone,
		Series: []werkbook.ChartSeries{{Name: "Cost vs sales", Categories: "B2:B7", Values: "C2:C7"}},
	})
}

func buildSalesDashboard(b *exampleBuilder) {
	b.sheet("Sales")
	b.row(1, 1, "Month", "North", "South", "East", "West", "Total")
	data := [][4]int{
		{4200, 3100, 2800, 3600}, {4500, 3300, 2600, 3900}, {5100, 3600, 3100, 4100}, {4800, 3900, 3500, 4000},
		{5300, 4200, 3700, 4400}, {5900, 4600, 4100, 4700}, {6200, 4400, 4500, 5100}, {6000, 4700, 4300, 5300},
		{5600, 4300, 3900, 4900}, {5200, 4000, 3600, 4600}, {5800, 4500, 4200, 5000}, {6700, 5200, 4800, 5600},
	}
	for i, d := range data {
		r := i + 2
		b.row(1, r, monthNames[i], d[0], d[1], d[2], d[3], fmt.Sprintf("=SUM(B%d:E%d)", r, r))
	}
	b.row(1, 14, "Total", "=SUM(B2:B13)", "=SUM(C2:C13)", "=SUM(D2:D13)", "=SUM(E2:E13)", "=SUM(F2:F13)")
	b.row(1, 16, "Best month", "=INDEX(A2:A13,MATCH(MAX(F2:F13),F2:F13,0))")
	b.row(1, 17, "Average month", "=AVERAGE(F2:F13)")
	b.row(1, 18, "Best region", "=INDEX(B1:E1,MATCH(MAX(B14:E14),B14:E14,0))")

	b.style("A1:F1", exampleHeader)
	b.style("B2:F13", numFmt("#,##0", false))
	b.style("A14", exampleBold)
	b.style("B14:F14", numFmt("#,##0", true))
	b.style("A16:A18", exampleBold)
	b.style("B17", numFmt("#,##0", false))
	b.widths(14, "A")
	b.freeze(1, 0)

	var regions []werkbook.ChartSeries
	for _, col := range []string{"B", "C", "D", "E"} {
		regions = append(regions, werkbook.ChartSeries{NameRef: col + "1", Categories: "A2:A13", Values: col + "2:" + col + "13"})
	}
	b.chart(werkbook.Chart{Type: werkbook.ChartColumn, Title: "Sales by region", Anchor: "H1", Width: 620, Height: 300, XAxisTitle: "Month", YAxisTitle: "USD", Series: regions})
	b.chart(werkbook.Chart{
		Type: werkbook.ChartLine, Title: "Total sales", Anchor: "H16", Width: 620, Height: 260, Legend: werkbook.ChartLegendNone,
		Series: []werkbook.ChartSeries{{NameRef: "F1", Categories: "A2:A13", Values: "F2:F13"}},
	})
	b.chart(werkbook.Chart{
		Type: werkbook.ChartPie, Title: "Share of the year", Anchor: "A20", Width: 500, Height: 280,
		Series: []werkbook.ChartSeries{{Name: "Year", Categories: "B1:E1", Values: "B14:E14"}},
	})
}

func buildBudget(b *exampleBuilder) {
	b.sheet("Budget")
	b.row(1, 1, "Income", 5200)
	b.row(1, 3, "Category", "Planned", "Actual", "Difference", "Used")
	items := []struct {
		name            string
		planned, actual float64
	}{
		{"Rent", 1600, 1600}, {"Food", 650, 712.4}, {"Transport", 220, 187.5}, {"Utilities", 180, 203.15},
		{"Insurance", 240, 240}, {"Leisure", 300, 356}, {"Savings", 800, 800}, {"Other", 150, 98.6},
	}
	first, last := 4, 3+len(items)
	for i, it := range items {
		r := first + i
		b.row(1, r, it.name, it.planned, it.actual, fmt.Sprintf("=B%d-C%d", r, r), fmt.Sprintf("=C%d/B%d", r, r))
	}
	total := last + 1
	b.row(1, total, "Total",
		fmt.Sprintf("=SUM(B%d:B%d)", first, last),
		fmt.Sprintf("=SUM(C%d:C%d)", first, last),
		fmt.Sprintf("=B%d-C%d", total, total),
		fmt.Sprintf("=C%d/B%d", total, total))
	b.row(1, total+2, "Left over", fmt.Sprintf("=B1-C%d", total))
	b.row(1, total+3, "Over plan", fmt.Sprintf("=COUNTIF(D%d:D%d,\"<0\")", first, last), "categories")

	money := "#,##0.00"
	b.style("A1", exampleBold)
	b.style("B1", numFmt(money, true))
	b.style("A3:E3", exampleHeader)
	b.style(fmt.Sprintf("B%d:D%d", first, last), numFmt(money, false))
	b.style(fmt.Sprintf("E%d:E%d", first, last), numFmt("0%", false))
	b.style(fmt.Sprintf("A%d", total), exampleBold)
	b.style(fmt.Sprintf("B%d:D%d", total, total), numFmt(money, true))
	b.style(fmt.Sprintf("E%d", total), numFmt("0%", true))
	b.style(fmt.Sprintf("A%d:A%d", total+2, total+3), exampleBold)
	b.style(fmt.Sprintf("B%d", total+2), numFmt(money, true))
	b.widths(14, "A", "B", "C", "D")

	cats := fmt.Sprintf("A%d:A%d", first, last)
	b.chart(werkbook.Chart{
		Type: werkbook.ChartBar, Title: "Planned and actual", Anchor: "G1", Width: 560, Height: 340, Legend: werkbook.ChartLegendBottom,
		Series: []werkbook.ChartSeries{
			{NameRef: "B3", Categories: cats, Values: fmt.Sprintf("B%d:B%d", first, last)},
			{NameRef: "C3", Categories: cats, Values: fmt.Sprintf("C%d:C%d", first, last)},
		},
	})
	b.chart(werkbook.Chart{
		Type: werkbook.ChartPie, Title: "Actual spending", Anchor: "G18", Width: 560, Height: 300,
		Series: []werkbook.ChartSeries{{NameRef: "C3", Categories: cats, Values: fmt.Sprintf("C%d:C%d", first, last)}},
	})
}

func buildLoan(b *exampleBuilder) {
	const months = 120
	b.sheet("Loan")
	b.row(1, 1, "Loan amount", 250000)
	b.row(1, 2, "Annual rate", 0.065)
	b.row(1, 3, "Months", months)
	b.row(1, 4, "Monthly payment", "=-PMT(B2/12,B3,B1)")
	b.row(1, 5, "Total interest", "=B4*B3-B1")
	b.row(4, 1, "The schedule has 120 rows. Change the amount or the rate.")
	b.style("D1", exampleNote)

	b.row(1, 7, "Month", "Payment", "Interest", "Principal", "Balance")
	first := 8
	for i := 0; i < months; i++ {
		r := first + i
		prev := "$B$1"
		if i > 0 {
			prev = fmt.Sprintf("E%d", r-1)
		}
		b.row(1, r, i+1, "=$B$4",
			fmt.Sprintf("=%s*$B$2/12", prev),
			fmt.Sprintf("=B%d-C%d", r, r),
			// The last balance is 0, not a rounding remainder.
			fmt.Sprintf("=ROUND(%s-D%d,2)", prev, r))
	}
	last := first + months - 1

	money := "#,##0.00"
	b.style("A1:A5", exampleBold)
	b.style("B1", numFmt("#,##0", false))
	b.style("B2", numFmt("0.00%", false))
	b.style("B4:B5", numFmt(money, true))
	b.style("A7:E7", exampleHeader)
	b.style(fmt.Sprintf("B%d:E%d", first, last), numFmt(money, false))
	b.widths(17, "A")
	b.widths(13, "B", "C", "D", "E")
	b.freeze(7, 0)

	cats := fmt.Sprintf("A%d:A%d", first, last)
	b.chart(werkbook.Chart{
		Type: werkbook.ChartLine, Title: "Balance", Anchor: "G3", Width: 600, Height: 280, Legend: werkbook.ChartLegendNone,
		XAxisTitle: "Month",
		Series:     []werkbook.ChartSeries{{NameRef: "E7", Categories: cats, Values: fmt.Sprintf("E%d:E%d", first, last)}},
	})
	b.chart(werkbook.Chart{
		Type: werkbook.ChartLine, Title: "Interest and principal of each payment", Anchor: "G18", Width: 600, Height: 280,
		Legend: werkbook.ChartLegendBottom, XAxisTitle: "Month",
		Series: []werkbook.ChartSeries{
			{NameRef: "C7", Categories: cats, Values: fmt.Sprintf("C%d:C%d", first, last)},
			{NameRef: "D7", Categories: cats, Values: fmt.Sprintf("D%d:D%d", first, last)},
		},
	})
}

func buildDynamicArrays(b *exampleBuilder) {
	b.sheet("Orders")
	b.row(1, 1, "Region", "Product", "Units", "Price")
	orders := []struct {
		region, product string
		units           int
		price           float64
	}{
		{"East", "Desk", 12, 240}, {"West", "Chair", 30, 85}, {"North", "Lamp", 18, 35}, {"East", "Chair", 22, 85},
		{"South", "Desk", 7, 240}, {"West", "Lamp", 40, 35}, {"North", "Desk", 9, 240}, {"South", "Chair", 26, 85},
		{"East", "Lamp", 33, 35}, {"West", "Desk", 11, 240}, {"North", "Chair", 15, 85}, {"South", "Lamp", 21, 35},
	}
	for i, o := range orders {
		b.row(1, i+2, o.region, o.product, o.units, o.price)
	}
	b.style("A1:D1", exampleHeader)

	// One formula in the first cell of each block; the result spills.
	b.row(6, 1, "UNIQUE", "Units")
	b.set(6, 2, "=UNIQUE(A2:A13)")
	for r := 2; r <= 5; r++ {
		b.set(7, r, fmt.Sprintf("=SUMIF($A$2:$A$13,F%d,$C$2:$C$13)", r))
	}
	b.row(9, 1, "SORT by units, largest first")
	b.set(9, 2, "=SORT(A2:D13,3,-1)")
	b.row(14, 1, "FILTER: East only")
	b.set(14, 2, `=FILTER(A2:D13,A2:A13="East")`)
	b.row(19, 1, "SEQUENCE")
	b.set(19, 2, "=SEQUENCE(5,2,10,10)")
	b.style("F1:G1", exampleHeader)
	b.style("I1", exampleHeader)
	b.style("N1", exampleHeader)
	b.style("S1", exampleHeader)
	b.widths(26, "I")
	b.widths(18, "N")

	b.row(1, 15, "The chart reads the spilled regions in F2:F5. Add an order for a region to change it.")
	b.style("A15", exampleNote)
	b.chart(werkbook.Chart{
		Type: werkbook.ChartColumn, Title: "Units by region", Anchor: "A17", Width: 520, Height: 280, Legend: werkbook.ChartLegendNone,
		Series: []werkbook.ChartSeries{{NameRef: "G1", Categories: "F2:F5", Values: "G2:G5"}},
	})
}

func buildGradebook(b *exampleBuilder) {
	b.sheet("Grades")
	b.row(1, 1, "Student", "Quiz 1", "Quiz 2", "Midterm", "Final", "Average", "Grade", "Rank")
	students := []struct {
		name   string
		scores [4]int
	}{
		{"Ada", [4]int{95, 88, 92, 97}}, {"Ben", [4]int{72, 65, 70, 78}}, {"Chen", [4]int{84, 91, 79, 88}},
		{"Dara", [4]int{58, 62, 55, 64}}, {"Eli", [4]int{90, 85, 94, 89}}, {"Fay", [4]int{77, 80, 83, 74}},
		{"Gus", [4]int{66, 71, 62, 69}}, {"Hana", [4]int{99, 96, 93, 98}}, {"Ivo", [4]int{81, 74, 86, 80}},
		{"Jo", [4]int{45, 58, 52, 61}},
	}
	first, last := 2, 1+len(students)
	for i, st := range students {
		r := first + i
		b.row(1, r, st.name, st.scores[0], st.scores[1], st.scores[2], st.scores[3],
			fmt.Sprintf("=ROUND(AVERAGE(B%d:E%d),1)", r, r),
			fmt.Sprintf(`=IFS(F%d>=90,"A",F%d>=80,"B",F%d>=70,"C",F%d>=60,"D",TRUE,"F")`, r, r, r, r),
			fmt.Sprintf("=RANK(F%d,$F$%d:$F$%d)", r, first, last))
	}
	avg := last + 1
	b.row(1, avg, "Class average")
	for col, name := range []string{"B", "C", "D", "E", "F"} {
		b.set(col+2, avg, fmt.Sprintf("=ROUND(AVERAGE(%s%d:%s%d),1)", name, first, name, last))
	}
	b.style("A1:H1", exampleHeader)
	b.style(fmt.Sprintf("A%d:F%d", avg, avg), exampleBold)
	b.widths(14, "A")
	b.freeze(1, 1)

	b.row(10, 1, "Grade", "Students")
	for i, g := range []string{"A", "B", "C", "D", "F"} {
		b.row(10, i+2, g, fmt.Sprintf("=COUNTIF($G$%d:$G$%d,J%d)", first, last, i+2))
	}
	b.style("J1:K1", exampleHeader)

	b.chart(werkbook.Chart{
		Type: werkbook.ChartColumn, Title: "Grade distribution", Anchor: "J8", Width: 420, Height: 260, Legend: werkbook.ChartLegendNone,
		XAxisTitle: "Grade", YAxisTitle: "Students",
		Series: []werkbook.ChartSeries{{NameRef: "K1", Categories: "J2:J6", Values: "K2:K6"}},
	})
	b.chart(werkbook.Chart{
		Type: werkbook.ChartBar, Title: "Average by student", Anchor: "A14", Width: 520, Height: 300, Legend: werkbook.ChartLegendNone,
		Series: []werkbook.ChartSeries{{NameRef: "F1", Categories: fmt.Sprintf("A%d:A%d", first, last), Values: fmt.Sprintf("F%d:F%d", first, last)}},
	})
	b.chart(werkbook.Chart{
		Type: werkbook.ChartScatter, Title: "Midterm and final", Anchor: "P8", Width: 420, Height: 260, Legend: werkbook.ChartLegendNone,
		XAxisTitle: "Midterm", YAxisTitle: "Final",
		Series: []werkbook.ChartSeries{{Name: "Students", Categories: fmt.Sprintf("D%d:D%d", first, last), Values: fmt.Sprintf("E%d:E%d", first, last)}},
	})
}
