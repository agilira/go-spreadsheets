// Copyright (c) 2026 AGILira - A. Giordano
// SPDX-License-Identifier: BSD-3-Clause

package spreadsheets

import (
	"bytes"
	"context"
	"testing"

	"github.com/stretchr/testify/assert"
)

// reopened is the workbook saved and opened again.
func reopened(t *testing.T, f *File) *File {
	t.Helper()
	b, err := f.WriteToBuffer()
	assert.NoError(t, err)
	f, err = OpenReader(bytes.NewReader(b.Bytes()))
	assert.NoError(t, err)
	return f
}

const sharedData = `<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f t="shared" ref="B1:B4" si="0">A1*2+D$1</f><v>2</v></c><c r="C1"><f t="shared" ref="C1:C2" si="1">A1+rate</f><v>1</v></c></row>
<row r="2"><c r="A2"><v>2</v></c><c r="B2"><f t="shared" si="0"/><v>4</v></c><c r="C2"><f t="shared" si="1"/><v>2</v></c></row>
<row r="3"><c r="A3"><v>3</v></c><c r="B3"><f t="shared" si="0"/><v>6</v></c></row>
<row r="4"><c r="A4"><v>4</v></c><c r="B4"><f t="shared" si="0"/><v>8</v></c></row>`

func formulasOf(t *testing.T, f *File, cells ...string) (out []string) {
	t.Helper()
	for _, cell := range cells {
		formula, err := f.GetCellFormula("Sheet1", cell)
		assert.NoError(t, err)
		out = append(out, formula)
	}
	return out
}

// The first cell of a shared formula changes, or goes: the others keep theirs.
func TestSharedFormulaKept(t *testing.T) {
	for name, change := range map[string]func(*File) error{
		"value":   func(f *File) error { return f.SetCellValue("Sheet1", "B1", 5) },
		"formula": func(f *File) error { return f.SetCellFormula("Sheet1", "B1", "1+1") },
		"none":    func(f *File) error { return f.SetCellFormula("Sheet1", "B1", "") },
	} {
		f := ofSheet(t, sharedData)
		assert.NoError(t, change(f), name)
		f = reopened(t, f)
		assert.Equal(t, []string{"A2*2+D$1", "A3*2+D$1", "A4*2+D$1", "A1+rate", "A2+rate"}, formulasOf(t, f, "B2", "B3", "B4", "C1", "C2"), name)
	}
	f := ofSheet(t, sharedData)
	assert.NoError(t, f.RemoveRow("Sheet1", 2))
	assert.NoError(t, f.InsertRows("Sheet1", 2, 2))
	f = reopened(t, f)
	assert.Equal(t, []string{"A1*2+D$1", "A4*2+D$1", "A5*2+D$1", "A1+rate"}, formulasOf(t, f, "B1", "B4", "B5", "C1"))
	assert.NoError(t, f.SetCellValue("Sheet1", "A4", 100))
	_, err := f.Recalculate(context.Background())
	assert.NoError(t, err)
	got, _ := f.GetCellValue("Sheet1", "B4")
	assert.Equal(t, "200", got)
	assert.NoError(t, ofSheet(t, `<row r="1"><c r="A1"><f t="shared" ref="A1:A2">1</f></c><c r="B1"><f t="shared" si="1"/></c></row>`).SetCellValue("Sheet1", "A1", 1))
}

func TestRowsTakenOut(t *testing.T) {
	for formula, want := range map[string]string{
		"A1+A2+A3": "A1+#REF!+A2", "SUM(A2:A2)": "SUM(#REF!)", "SUM(A1:A2)": "SUM(A1:A1)", "SUM(A2:A3)": "SUM(A2:A2)",
		"SUM(A1:A3)": "SUM(A1:A2)", "$A$2*2": "#REF!*2", "SUM(3:4)": "SUM(2:3)", "SUM(A:A)": "SUM(A:A)", "rate*2+SUM(A3:A1)": "rate*2+SUM(A2:A1)",
	} {
		f := NewFile()
		assert.NoError(t, f.SetCellFormula("Sheet1", "D1", formula))
		assert.NoError(t, f.RemoveRow("Sheet1", 2))
		assert.Equal(t, []string{want}, formulasOf(t, f, "D1"), formula)
	}
	for formula, want := range map[string]string{"A1+B1+C1": "A1+#REF!+B1", "SUM(B:B)": "SUM(#REF!)", "SUM(A:C)": "SUM(A:B)", "iva*A1": "iva*A1"} {
		f := NewFile()
		assert.NoError(t, f.SetCellFormula("Sheet1", "D1", formula))
		assert.NoError(t, f.RemoveCol("Sheet1", "B"))
		assert.Equal(t, []string{want}, formulasOf(t, f, "C1"), formula)
	}
	f := NewFile()
	assert.NoError(t, f.SetCellFormula("Sheet1", "B2", "A2*$C$1+A1+SUM(A2:A3)"))
	assert.NoError(t, f.DuplicateRowTo("Sheet1", 2, 5))
	assert.Equal(t, []string{"A2*$C$1+A1+SUM(A2:A3)", "A5*$C$1+A4+SUM(A5:A6)"}, formulasOf(t, f, "B2", "B5"))
	assert.NoError(t, f.DuplicateRowTo("Sheet1", 2, 1))
	assert.Equal(t, []string{"A1*$C$2+#REF!+SUM(A1:A2)", "A3*$C$2+A2+SUM(A3:A4)"}, formulasOf(t, f, "B1", "B3"))
}

// An array formula is not cut; one that moves whole goes on.
func TestArrayAndRows(t *testing.T) {
	const data = `<row r="1"><c r="A1"><v>10</v></c></row>
<row r="2"><c r="A2"><v>20</v></c><c r="C2"><f t="array" ref="C2:C4">A1:A3*2</f><v>20</v></c><c r="D2"><f>SUM(C2:C4)</f><v>120</v></c></row>
<row r="3"><c r="A3"><v>30</v></c><c r="C3"><v>40</v></c></row><row r="4"><c r="C4"><v>60</v></c></row>`
	f := ofSheet(t, data)
	assert.NoError(t, f.SetCellValue("Sheet1", "A1", 10))
	for _, row := range []int{2, 3, 4} {
		assert.Equal(t, errArrayCut, f.RemoveRow("Sheet1", row))
	}
	assert.Equal(t, errArrayCut, f.InsertRows("Sheet1", 3, 1))
	assert.Equal(t, errArrayCut, f.DuplicateRowTo("Sheet1", 1, 4))
	assert.Equal(t, "120", calcOf(t, f, "SUM(C2:C4)"))
	assert.NoError(t, f.InsertRows("Sheet1", 2, 1))
	assert.NoError(t, f.InsertCols("Sheet1", "B", 1))
	issues, err := f.Recalculate(context.Background())
	assert.NoError(t, err)
	assert.Empty(t, issues)
	assert.Equal(t, []string{"A1:A4*2", "SUM(D3:D5)"}, formulasOf(t, f, "D3", "E3"))
}

// The rows a filter hides, of the worksheet or of a table, are not in a
// SUBTOTAL; those hidden by hand are, but for 109.
func TestSubtotalHidden(t *testing.T) {
	f := NewFile()
	assert.NoError(t, f.SetSheetCol("Sheet1", "A1", &[]any{"n", 1, 2, 4}))
	assert.NoError(t, f.SetRowVisible("Sheet1", 3, false))
	assert.Equal(t, "7", calcOf(t, f, "SUBTOTAL(9,A2:A4)"))
	assert.Equal(t, "5", calcOf(t, f, "SUBTOTAL(109,A2:A4)"))
	assert.NoError(t, f.AutoFilter("Sheet1", "F10:F20", nil))
	assert.Equal(t, "7", calcOf(t, f, "SUBTOTAL(9,A2:A4)"))
	assert.NoError(t, f.AutoFilter("Sheet1", "A1:A4", []AutoFilterOptions{{Column: "A", Expression: "x != 2"}}))
	assert.Equal(t, "5", calcOf(t, f, "SUBTOTAL(9,A2:A4)"))
	assert.NoError(t, f.SetRowVisible("Sheet1", 3, true))
	assert.Equal(t, "7", calcOf(t, f, "SUBTOTAL(9,A2:A4)"))

	f = NewFile()
	assert.NoError(t, f.SetSheetCol("Sheet1", "A1", &[]any{"n", 1, 2, 4}))
	assert.NoError(t, f.AddTable("Sheet1", &Table{Range: "A1:A4", Name: "T"}))
	assert.NoError(t, f.SetRowVisible("Sheet1", 3, false))
	assert.Equal(t, "7", calcOf(t, f, "SUBTOTAL(9,A2:A4)"))
	table, _ := f.Pkg.Load("xl/tables/table1.xml")
	f.Pkg.Store("xl/tables/table1.xml", bytes.Replace(table.([]byte), []byte(`<autoFilter ref="A1:A4"></autoFilter>`),
		[]byte(`<autoFilter ref="A1:A4"><filterColumn colId="0"><filters><filter val="1"/></filters></filterColumn></autoFilter>`), 1))
	f.clearCalcCache()
	assert.Equal(t, "5", calcOf(t, f, "SUBTOTAL(9,A2:A4)"))
}

// An array of results that no longer has the size it had is said.
func TestSpreadLookup(t *testing.T) {
	f := ofSheet(t, `<row r="1"><c r="A1"><v>10</v></c><c r="B1"><v>1</v></c><c r="C1"><v>20</v></c><c r="D1" cm="1"><f t="array" ref="D1:D2">_xlfn.XLOOKUP(C1:C2,A1:A2,B1:B2)</f><v>2</v></c></row>
<row r="2"><c r="A2"><v>20</v></c><c r="B2"><v>2</v></c><c r="C2"><v>10</v></c><c r="D2"><v>1</v></c></row>`)
	issues, err := f.CheckFormulas(context.Background())
	assert.NoError(t, err)
	assert.Empty(t, issues)
	assert.NoError(t, f.SetCellFormula("Sheet1", "C1", "1/0"))
	_, err = f.Recalculate(context.Background())
	assert.NoError(t, err)
	got, _ := f.GetCellValue("Sheet1", "D2")
	assert.Equal(t, "1", got)
}
