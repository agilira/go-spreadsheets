package spreadsheets

import (
	"context"
	"fmt"
	"path/filepath"
	"testing"
	"time"

	"github.com/stretchr/testify/assert"
)

func rawOf(t *testing.T, f *File, cell string) string {
	t.Helper()
	v, err := f.GetCellValue("Sheet1", cell, Options{RawCellValue: true})
	assert.NoError(t, err)
	return v
}

// The results written are those of the file as it is: read back by who
// works nothing out, right after a change.
func TestRecalculate(t *testing.T) {
	f, array, ref := NewFile(), STCellFormulaTypeArray, "D1:D3"
	assert.NoError(t, f.SetSheetCol("Sheet1", "A1", &[]float64{1.5, 2.2, 3.8}))
	assert.NoError(t, f.SetSheetCol("Sheet1", "B1", &[]int{2, 3, 1}))
	for cell, formula := range map[string]string{
		"C1": "A1*B1", "C4": "SUM(A1:A3)", "C5": "C4>7", "C6": `"Tot: "&C4`, "C7": "1/0", "C8": "Z9", "C9": "1/3",
	} {
		assert.NoError(t, f.SetCellFormula("Sheet1", cell, formula))
	}
	assert.NoError(t, f.SetCellFormula("Sheet1", "D1", "A1:A3*B1:B3", FormulaOpts{Type: &array, Ref: &ref}))
	want := map[string]string{"C1": "3", "C4": "7.5", "C5": "1", "C6": "Tot: 7.5", "C7": "#DIV/0!", "C8": "0", "D1": "3", "D2": "6.6000000000000005", "D3": "3.8"}
	issues, err := f.Recalculate(t.Context())
	assert.NoError(t, err)
	assert.Empty(t, issues)
	path := filepath.Join(t.TempDir(), "a.xlsx")
	assert.NoError(t, f.SaveAs(path))
	f, err = OpenFile(path)
	assert.NoError(t, err)
	for cell, v := range want {
		assert.Equal(t, v, rawOf(t, f, cell), cell)
	}
	issues, err = f.CheckFormulas(t.Context())
	assert.NoError(t, err)
	assert.Empty(t, issues)

	assert.NoError(t, f.SetCellValue("Sheet1", "A1", 10))
	assert.Equal(t, "7.5", rawOf(t, f, "C4"), "old until recalculated")
	issues, err = f.CheckFormulas(t.Context())
	assert.NoError(t, err)
	assert.Len(t, issues, 4) // C1, C4, C6 and D1: C5 stays true
	assert.Contains(t, issues, FormulaIssue{Sheet: "Sheet1", Cell: "C4", Formula: "SUM(A1:A3)", Stored: "7.5", Calculated: "16"})
	issues, err = f.Recalculate(t.Context())
	assert.NoError(t, err)
	assert.Empty(t, issues)
	assert.Equal(t, []string{"20", "16", "Tot: 16", "20"}, []string{rawOf(t, f, "C1"), rawOf(t, f, "C4"), rawOf(t, f, "C6"), rawOf(t, f, "D1")})
}

// What cannot be worked out is said and left, with all that needs it: IFERROR
// does not hide it.
func TestRecalculateUnknown(t *testing.T) {
	f := NewFile()
	for i, formula := range []string{"NOSUCH(1)", "A1+1", "IFERROR(A2,5)", "SUM(Table9[x])", "SUM(B1:B2 B2:B3)", "2+2", "IFERROR(nosuchname,7)"} {
		cell := fmt.Sprintf("A%d", i+1)
		assert.NoError(t, f.SetCellFormula("Sheet1", cell, formula))
	}
	ws, err := f.workSheetReader("Sheet1")
	assert.NoError(t, err)
	for i := range ws.SheetData.Row {
		ws.SheetData.Row[i].C[0].V, ws.SheetData.Row[i].C[0].T = "42", ""
	}
	issues, err := f.Recalculate(t.Context())
	assert.NoError(t, err)
	var left []string
	for _, issue := range issues {
		assert.ErrorIs(t, issue.Err, ErrFormulaUnknown)
		assert.Equal(t, "42", issue.Stored)
		left = append(left, issue.Cell)
	}
	assert.Equal(t, []string{"A1", "A2", "A3", "A4", "A5"}, left)
	assert.Equal(t, []string{"42", "42", "4", "7"}, []string{rawOf(t, f, "A1"), rawOf(t, f, "A3"), rawOf(t, f, "A6"), rawOf(t, f, "A7")})
}

// A cell that needs itself is said, with those that need it.
func TestRecalculateCircular(t *testing.T) {
	f := NewFile()
	for cell, formula := range map[string]string{"A1": "B1+1", "B1": "A1+1", "C1": "A1*2", "D1": "1+1"} {
		assert.NoError(t, f.SetCellFormula("Sheet1", cell, formula))
	}
	issues, err := f.Recalculate(t.Context())
	assert.NoError(t, err)
	assert.Len(t, issues, 3)
	assert.Equal(t, "2", rawOf(t, f, "D1"))
}

// Time and chance are no mistakes; cells deeper than one calculation goes
// are worked out in more.
func TestRecalculateLongAndVolatile(t *testing.T) {
	f := NewFile()
	assert.NoError(t, f.SetCellFormula("Sheet1", "B1", "NOW()"))
	assert.NoError(t, f.SetCellFormula("Sheet1", "B2", "B1+1"))
	_, err := f.Recalculate(t.Context())
	assert.NoError(t, err)
	issues, err := f.CheckFormulas(t.Context())
	assert.NoError(t, err)
	assert.Empty(t, issues)
	last := maxCalcDepth / 2 // from the bottom: each needs the one below
	for r := 1; r < last; r++ {
		assert.NoError(t, f.SetCellFormula("Sheet1", fmt.Sprintf("A%d", r), fmt.Sprintf("A%d+1", r+1)))
	}
	assert.NoError(t, f.SetCellValue("Sheet1", fmt.Sprintf("A%d", last), 1))
	issues, err = f.Recalculate(t.Context())
	assert.NoError(t, err)
	assert.Empty(t, issues)
	assert.Equal(t, fmt.Sprint(last), rawOf(t, f, "A1"))
}

// The caller's time is the whole workbook's.
func TestRecalculateBounded(t *testing.T) {
	f := NewFile()
	for r := 1; r <= 50; r++ {
		assert.NoError(t, f.SetCellFormula("Sheet1", fmt.Sprintf("A%d", r), "SUMPRODUCT(ROW(A1:A1000000)*COLUMN(A1:A1))"))
	}
	ctx, stop := context.WithTimeout(t.Context(), 500*time.Millisecond)
	defer stop()
	begun := time.Now()
	_, err := f.Recalculate(ctx)
	assert.ErrorIs(t, err, context.DeadlineExceeded)
	assert.Less(t, time.Since(begun), 5*time.Second)
}

// lateContext is one whose time is up and that does not say so yet.
type lateContext struct{ context.Context }

func (lateContext) Deadline() (time.Time, bool) { return time.Now().Add(-time.Millisecond), true }

func TestRecalculateTimeUpUnsaid(t *testing.T) {
	f := NewFile()
	assert.NoError(t, f.SetCellFormula("Sheet1", "A1", "1+1"))
	_, err := f.Recalculate(lateContext{t.Context()})
	assert.ErrorIs(t, err, context.DeadlineExceeded)
}

// A circular dependency chain longer than maxCalcDepth must terminate promptly
// and be flagged as unknown rather than looping up to TotalRows.
func TestRecalculateDeepCycleTerminates(t *testing.T) {
	defer func(was time.Duration) { maxCalcTime = was }(maxCalcTime)
	maxCalcTime = 500 * time.Millisecond // it takes all it is given
	f := NewFile()
	const n = maxCalcDepth + 5
	for r := 1; r < n; r++ {
		assert.NoError(t, f.SetCellFormula("Sheet1", fmt.Sprintf("A%d", r), fmt.Sprintf("A%d+1", r+1)))
	}
	assert.NoError(t, f.SetCellFormula("Sheet1", fmt.Sprintf("A%d", n), "A1+1"))
	// Allow more than maxCalcTime so workedOut's own shared deadline fires
	// rather than racing ctx.Deadline().
	ctx, cancel := context.WithTimeout(context.Background(), maxCalcTime+5*time.Second)
	defer cancel()
	_, met, err := f.workedOut(ctx, "Sheet1", "A1", "")
	assert.NoError(t, err)
	assert.NotZero(t, met&metUnknown)
}

// A long way made by parts gives what it gives at once, without holding all
// of it: half a gigabyte for one of 25000 cells.
func TestRecalculateByParts(t *testing.T) {
	const last = 6 * calcDepthAtOnce
	f := NewFile()
	for r := 1; r < last; r++ { // each needs the one below, by way of a range too
		formula := fmt.Sprintf("A%d+1", r+1)
		if r%7 == 0 {
			formula = fmt.Sprintf("SUM(A%d:B%d)+1", r+1, r+1)
		}
		assert.NoError(t, f.SetCellFormula("Sheet1", fmt.Sprintf("A%d", r), formula))
	}
	assert.NoError(t, f.SetCellValue("Sheet1", fmt.Sprintf("A%d", last), 1))
	issues, err := f.Recalculate(t.Context())
	assert.NoError(t, err)
	assert.Empty(t, issues)
	assert.Equal(t, fmt.Sprint(last), rawOf(t, f, "A1"))

	// names in names are all of one cell: there are no parts
	f = NewFile()
	const names = calcDepthAtOnce + 500
	for i := range names {
		assert.NoError(t, f.setNameForTest(fmt.Sprintf("n_%d", i), fmt.Sprintf("n_%d+1", i+1)))
	}
	assert.NoError(t, f.setNameForTest(fmt.Sprintf("n_%d", names), "1"))
	assert.NoError(t, f.SetCellFormula("Sheet1", "A1", "n_0"))
	issues, err = f.Recalculate(t.Context())
	assert.NoError(t, err)
	assert.Empty(t, issues)
	assert.Equal(t, fmt.Sprint(names+1), rawOf(t, f, "A1"))
}

// setNameForTest is SetDefinedName without looking at the names there are.
func (f *File) setNameForTest(name, of string) error {
	wb, err := f.workbookReader()
	if err != nil {
		return err
	}
	if wb.DefinedNames == nil {
		wb.DefinedNames = &xlsxDefinedNames{}
	}
	wb.DefinedNames.DefinedName = append(wb.DefinedNames.DefinedName, xlsxDefinedName{Name: name, Data: of})
	return nil
}
