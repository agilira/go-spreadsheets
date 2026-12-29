package spreadsheets

import (
	"context"
	"fmt"
	"math"
	"math/rand"
	"strconv"
	"testing"
	"time"

	"github.com/stretchr/testify/assert"
)

// lookedFor are values that are, or are nearly, equal to each other in all
// the ways there are.
func lookedFor() []formulaArg {
	all := []formulaArg{newEmptyFormulaArg(), newBoolFormulaArg(true), newBoolFormulaArg(false), newErrorFormulaArg(formulaErrorNA, "x"), newErrorFormulaArg(formulaErrorDIV, "x")}
	for _, n := range []float64{0, math.Copysign(0, -1), 1, -1, 0.1 + 0.2, 0.3, 12, 100, 0.12, 1e15, 1e15 + 1, 123456789012345, 1234567890123456, 1234567890123457, 1234567890123458, 5e-324, 1e-310, math.MaxFloat64, 1e21, 46385} {
		for _, near := range []float64{n, math.Nextafter(n, math.Inf(1)), math.Nextafter(n, math.Inf(-1)), n * (1 + 4e-16), n * (1 + 3e-15), n * (1 - 3e-15), n * (1 + 3e-14), n * (1 + 1e-12)} {
			if !math.IsInf(near, 0) {
				all = append(all, formulaArg{Type: ArgNumber, Number: near})
			}
		}
	}
	for _, s := range []string{"", " ", "Rossi", "ROSSI", "rossi", "ros*", "ro?si", "r~*", "r*", "12", " 12 ", "12%", "0.30000000000000004", "1e2", "TRUE", "è", "È", "e", "straße", "STRASSE", "ſ", "s", "K", "\u212a", "k", "İ", "i", "ı", "I", "σ", "ς", "Σ", "\xff", "\xfe", "\ufffd", "#N/A", "=12", "<>12", ">1", "=rossi", "<>rossi", "2026-12-29", "Å", "\u212b", "å", "ǅ", "ǆ", "Ǆ"} {
		all = append(all, newStringFormulaArg(s))
	}
	return all
}

// The index of a column finds what reading all of it finds.
func TestKeptColumn(t *testing.T) {
	f, values := NewFile(), lookedFor()
	fn := &formulaFuncs{f: f, sheet: "Sheet1", cell: "A1", ctx: &calcContext{until: time.Now().Add(time.Hour)}}
	random := rand.New(rand.NewSource(1))
	for range 8 {
		matrix := make([][]formulaArg, 0, 400)
		for range 400 {
			matrix = append(matrix, []formulaArg{values[random.Intn(len(values))], newNumberFormulaArg(random.Float64())})
		}
		kept := &keptRange{matrix: matrix}
		narrow := make([][]formulaArg, len(matrix))
		for i := range matrix {
			narrow[i] = matrix[i][:1:1]
		}
		keptNarrow, others := &keptRange{matrix: narrow}, make([][]formulaArg, len(matrix))
		for i := range matrix {
			others[i] = matrix[i][1:]
		}
		for _, rows := range []int{1, 7, 100, 399, 400, 50} { // longer and shorter
			column := formulaArg{Type: ArgMatrix, Matrix: narrow[:rows]}
			fast := column
			fast.kept = keptNarrow
			assert.True(t, indexed(fast, 0, func(*keptColumn) {}))
			table := formulaArg{Type: ArgMatrix, Matrix: matrix[:rows], kept: kept}
			numbers := newMatrixFormulaArg(others[:rows])
			for _, v := range values {
				for _, wild := range []bool{false, true} {
					for _, fromEnd := range []bool{false, true} {
						want := lookupExact(v, lookupColumn(column.Matrix, 0), wild, fromEnd)
						if got := lookupInColumn(v, fast, wild, fromEnd); got != want || lookupInColumn(v, table, wild, fromEnd) != want {
							t.Fatalf("%#v in %d rows: %d, not %d", v, rows, got, want)
						}
					}
				}
				assert.Equal(t, fn.countMatching([]formulaArg{column, v}), fn.countMatching([]formulaArg{fast, v}), "%#v", v)
				two := newStringFormulaArg(">0.5")
				assert.Equal(t, fn.countMatching([]formulaArg{column, v, numbers, two}), fn.countMatching([]formulaArg{fast, v, numbers, two}), "%#v", v)
				a, failedA := fn.valuesMatching(numbers, []formulaArg{column, v}, true)
				b, failedB := fn.valuesMatching(numbers, []formulaArg{fast, v}, true)
				assert.Equal(t, a, b, "%#v", v) // in the same order: the sum has the same last digit
				assert.Equal(t, failedA, failedB)
			}
		}
	}
	// an array made from the one kept is not taken for it
	kept := &keptRange{matrix: [][]formulaArg{{newNumberFormulaArg(1)}, {newNumberFormulaArg(2)}}}
	other := formulaArg{Type: ArgMatrix, Matrix: [][]formulaArg{{newNumberFormulaArg(2)}, {newNumberFormulaArg(1)}}, kept: kept}
	assert.Equal(t, 1, lookupInColumn(newNumberFormulaArg(1), other, false, false))
	assert.False(t, indexed(formulaArg{Type: ArgMatrix, kept: kept}, 0, nil))
}

// The formulas of a workbook give the same with the index and without it:
// CalcCellValue asks for each range once, and keeps none.
func TestLookupsBothWays(t *testing.T) {
	f := NewFile()
	words := []any{"Rossi", "rossi", "Bianchi", 12, "12", 0.1 + 0.2, 0.3, true, nil, "", 7, 7.5, "ver*", "Verdi"}
	for row := 1; row <= 60; row++ {
		assert.NoError(t, f.SetSheetRow("Sheet1", fmt.Sprint("A", row), &[]any{words[(row*5)%len(words)], row, words[(row*3)%len(words)]}))
		for i, formula := range []string{
			"COUNTIF(A$1:A$60,C%d)", "COUNTIF(A$1:A%d,\"rossi\")", "SUMIF(A:A,C%d,B:B)", "SUMIFS(B$1:B$60,A$1:A$60,C%d,B$1:B$60,\">9\")",
			"VLOOKUP(C%d,A$1:B$60,2,FALSE)", "MATCH(C%d,A:A,0)", "XLOOKUP(C%d,A$1:A$60,B$1:B$60,\"no\",0,-1)", "MATCH(%d,B$1:B$60,1)", "SUM(INDEX(1:9,%d-ROW()+1,0))",
		} {
			cell, err := CoordinatesToCellName(27+i, row)
			assert.NoError(t, err)
			assert.NoError(t, f.SetCellFormula("Sheet1", cell, fmt.Sprintf(formula, row)))
		}
	}
	_, err := f.Recalculate(context.Background())
	assert.NoError(t, err)
	for row := 1; row <= 60; row++ {
		for i := range 8 {
			cell, _ := CoordinatesToCellName(27+i, row)
			written, err := f.GetCellValue("Sheet1", cell, Options{RawCellValue: true})
			assert.NoError(t, err)
			f.clearCalcCache()
			alone, _ := f.CalcCellValue("Sheet1", cell, Options{RawCellValue: true})
			assert.Equal(t, alone, written, cell)
		}
	}
}

// What takes a moment in Excel takes one here: these read hundreds of
// millions of cells, or a million names of cells for each formula.
func TestLongColumnsAreQuick(t *testing.T) {
	const rows = 10000
	f := NewFile()
	for row := 1; row <= rows; row++ {
		assert.NoError(t, f.SetSheetRow("Sheet1", "A"+strconv.Itoa(row), &[]any{"client " + strconv.Itoa(row*7919%rows), row}))
		assert.NoError(t, f.SetCellFormula("Sheet1", "C"+strconv.Itoa(row), fmt.Sprintf(`COUNTIF(A:A,A%d)`, row)))
		assert.NoError(t, f.SetCellFormula("Sheet1", "D"+strconv.Itoa(row), fmt.Sprintf(`VLOOKUP(A%d,A$1:B$%d,2,FALSE)`, row, rows)))
		assert.NoError(t, f.SetCellFormula("Sheet1", "E"+strconv.Itoa(row), fmt.Sprintf(`COUNTIF(A$1:A%d,A%d)`, row, row)))
	}
	ctx, cancel := context.WithTimeout(context.Background(), 20*time.Second) // some 0.5 s; it was minutes
	defer cancel()
	issues, err := f.Recalculate(ctx)
	assert.NoError(t, err)
	assert.Empty(t, issues)
	assertCell(t, f, "Sheet1", "C10000", "1")
	assertCell(t, f, "Sheet1", "D777", "777")

	f = NewFile()
	assert.NoError(t, f.SetCellFormula("Sheet1", "A1", "ROW(A1:A64)*COLUMN(A1:XFD1)", FormulaOpts{Type: stringPtr(STCellFormulaTypeArray), Ref: stringPtr("A1:CV64")}))
	ctx, cancel = context.WithTimeout(context.Background(), 20*time.Second)
	defer cancel()
	_, err = f.Recalculate(ctx)
	assert.NoError(t, err)
	assertCell(t, f, "Sheet1", "CV64", "6400")
}

// Where a cell is does not ask what is in it: these are numbers in Excel
// even in one of the cells they name.
func TestPlacesAreNotRead(t *testing.T) {
	for formula, want := range map[string]string{
		"ROWS(A$1:A1)": "1", "ROW(A1)": "1", "COLUMNS($A1:B1)": "2", "COLUMN(A1)+ROW(A1:A3)": "2", "SUMPRODUCT(ROW(A1:A3)*1)": "6",
		"ROWS(here)": "4", "ISREF(A1)": "TRUE", "SHEET(A1)": "1", "ISFORMULA(A1)": "TRUE", "ROWS(A:A)": "1048576", "COLUMNS(1:1)": "16384",
		"ROWS(A2:A1048576)": "1048575", "COLUMNS(B1:XFD1)": "16383", "ROWS(A5:A1)": "5", "ROW(A5:A2)": "2", "COLUMN(D1:B1)": "2",
		"ROWS({1;2;3})": "3", "COLUMNS({1,2,3})": "3", "ROWS(No!A1)": "#REF!", "ROWS(#REF!)": "#REF!",
	} {
		f := NewFile()
		assert.NoError(t, f.SetDefinedName(&DefinedName{Name: "here", RefersTo: "Sheet1!$A$1:$A$4"}))
		assert.NoError(t, f.SetCellFormula("Sheet1", "A1", formula))
		issues, err := f.Recalculate(context.Background())
		assert.NoError(t, err)
		assert.Empty(t, issues, formula)
		got, err := f.GetCellValue("Sheet1", "A1")
		assert.NoError(t, err)
		assert.Equal(t, want, got, formula)
	}
	// what reads the cell too still goes round, by a name as well
	for _, formula := range []string{"A1+ROW(A1)", "ROWS(A1:A2)+SUM(A1:A2)", "ROW(A1)+loop", "ROWS(A1:A2)*A1"} {
		f := NewFile()
		assert.NoError(t, f.SetDefinedName(&DefinedName{Name: "loop", RefersTo: "Sheet1!$A$1+1"}))
		assert.NoError(t, f.SetCellFormula("Sheet1", "A1", formula))
		issues, err := f.Recalculate(context.Background())
		assert.NoError(t, err)
		if assert.Len(t, issues, 1, formula) {
			assert.ErrorIs(t, issues[0].Err, ErrFormulaCircular, formula)
		}
	}
	// ROW() in an array is of each cell's own row, ROW(A1:A3) of the range
	f := NewFile()
	assert.NoError(t, f.SetCellFormula("Sheet1", "B2", "ROW()*10", FormulaOpts{Type: stringPtr(STCellFormulaTypeArray), Ref: stringPtr("B2:B4")}))
	assert.NoError(t, f.SetCellFormula("Sheet1", "C2", "ROW(C1:C3)*10", FormulaOpts{Type: stringPtr(STCellFormulaTypeArray), Ref: stringPtr("C2:C4")}))
	_, err := f.Recalculate(context.Background())
	assert.NoError(t, err)
	assertCell(t, f, "Sheet1", "B4", "40")
	assertCell(t, f, "Sheet1", "C4", "30")
}
