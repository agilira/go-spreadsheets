package spreadsheets

import (
	"context"
	"strings"
	"testing"

	"github.com/stretchr/testify/assert"
)

// Only the references of a formula change, the rest stays as it is written:
// each of these was broken, in all the workbook, by a row put in anywhere.
func TestReferencesMoveAlone(t *testing.T) {
	for _, c := range []struct{ formula, inserted, removed, copied string }{
		// two rows put in at 3, row 3 taken out, copied one row down
		{`SUM({1,2;3,4})*A4`, `SUM({1,2;3,4})*A6`, `SUM({1,2;3,4})*A3`, `SUM({1,2;3,4})*A5`},
		{`SUM(A1:C9 B2:B8)`, `SUM(A1:C11 B2:B10)`, `SUM(A1:C8 B2:B7)`, `SUM(A2:C10 B3:B9)`},
		{`SUM(A4:INDEX(A:A,5))`, `SUM(A6:INDEX(A:A,5))`, `SUM(A3:INDEX(A:A,5))`, `SUM(A5:INDEX(A:A,5))`},
		{`SUM(Sheet1!A4:Sheet1!B9)`, `SUM(Sheet1!A6:Sheet1!B11)`, `SUM(Sheet1!A3:Sheet1!B8)`, `SUM(Sheet1!A5:Sheet1!B10)`},
		{`SUM(sheet1!A3:B3)`, `SUM(sheet1!A5:B5)`, `SUM(#REF!)`, `SUM(sheet1!A4:B4)`},
		{`"a""b"&A4&"A4"`, `"a""b"&A6&"A4"`, `"a""b"&A3&"A4"`, `"a""b"&A5&"A4"`},
		{`'My sheet'!A4+'It''s'!A4`, `'My sheet'!A4+'It''s'!A4`, `'My sheet'!A4+'It''s'!A4`, `'My sheet'!A5+'It''s'!A5`},
		{`'2027'!A4+[1]Sheet1!A4`, `'2027'!A4+[1]Sheet1!A4`, `'2027'!A4+[1]Sheet1!A4`, `'2027'!A5+[1]Sheet1!A5`},
		{`SUM(Jan:Mar!A4)+A4`, `SUM(Jan:Mar!A4)+A6`, `SUM(Jan:Mar!A4)+A3`, `SUM(Jan:Mar!A5)+A5`},
		{`T1[@a]+T1[[#All],[A4]]+A4`, `T1[@a]+T1[[#All],[A4]]+A6`, `T1[@a]+T1[[#All],[A4]]+A3`, `T1[@a]+T1[[#All],[A4]]+A5`},
		{`T1[[A4]:[B''4]]&A4`, `T1[[A4]:[B''4]]&A6`, `T1[[A4]:[B''4]]&A3`, `T1[[A4]:[B''4]]&A5`},
		{`IF(A4=#N/A,#REF!,#DIV/0!)`, `IF(A6=#N/A,#REF!,#DIV/0!)`, `IF(A3=#N/A,#REF!,#DIV/0!)`, `IF(A5=#N/A,#REF!,#DIV/0!)`},
		{`( A4 + 1 )*-A4%`, `( A6 + 1 )*-A6%`, `( A3 + 1 )*-A3%`, `( A5 + 1 )*-A5%`},
		{`LOG10(A4)+1E3+1.5+$A$4+A$4`, `LOG10(A6)+1E3+1.5+$A$6+A$6`, `LOG10(A3)+1E3+1.5+$A$3+A$3`, `LOG10(A5)+1E3+1.5+$A$4+A$4`},
		{`SUM(3:5)+SUM(B:D)+SUM($3:$5)`, `SUM(5:7)+SUM(B:D)+SUM($5:$7)`, `SUM(3:4)+SUM(B:D)+SUM($3:$4)`, `SUM(4:6)+SUM(B:D)+SUM($3:$5)`},
		{`_xlfn.ANCHORARRAY(A4)+A4#`, `_xlfn.ANCHORARRAY(A6)+A6#`, `_xlfn.ANCHORARRAY(A3)+A3#`, `_xlfn.ANCHORARRAY(A5)+A5#`},
		{`IF(A4,,A5)+rate`, `IF(A6,,A7)+rate`, `IF(A3,,A4)+rate`, `IF(A5,,A6)+rate`},
		{"\"open&A4", "\"open&A4", "\"open&A4", "\"open&A4"},
		{`'open!A4`, `'open!A4`, `'open!A4`, `'open!A4`},
		{`T1[open!A4`, `T1[open!A4`, `T1[open!A4`, `T1[open!A4`},
	} {
		f := NewFile()
		_, err := f.NewSheet("Other")
		assert.NoError(t, err)
		got, err := f.adjustFormulaRef("Sheet1", "Sheet1", c.formula, false, rows, 3, 2)
		assert.NoError(t, err)
		assert.Equal(t, c.inserted, got)
		got, err = f.adjustFormulaRef("Sheet1", "Sheet1", c.formula, false, rows, 3, -1)
		assert.NoError(t, err)
		assert.Equal(t, c.removed, got)
		assert.Equal(t, c.copied, shiftFormula(c.formula, 0, 1))
	}
}

// What a formula says is the same after a row that is not in it is put in,
// a copy of its row, or a shared formula given to each of its cells.
func TestFormulasOfOthersStay(t *testing.T) {
	f := NewFile()
	_, err := f.NewSheet("My sheet")
	assert.NoError(t, err)
	assert.NoError(t, f.SetSheetCol("My sheet", "A1", &[]any{1, 2, 3, 4, 5, 6}))
	for cell, formula := range map[string]string{"B2": "SUM({1,2;3,4})", "B3": "SUM('My sheet'!A2:'My sheet'!A4)", "B4": "SUM(A1:C9 B2:B8)"} {
		assert.NoError(t, f.SetCellFormula("Sheet1", cell, formula))
	}
	assert.NoError(t, f.SetCellFormula("Sheet1", "D2", "'My sheet'!A2*2"))
	assert.NoError(t, f.InsertRowsLike("Sheet1", 3, 1, 2))
	assert.NoError(t, f.InsertRows("My sheet", 2, 1))
	for cell, want := range map[string]string{"B2": "SUM({1,2;3,4})", "B3": "SUM({1,2;3,4})", "D3": "'My sheet'!A4*2", "B4": "SUM('My sheet'!A3:'My sheet'!A5)", "B5": "SUM(A1:C10 B2:B9)"} {
		got, err := f.GetCellFormula("Sheet1", cell)
		assert.NoError(t, err)
		assert.Equal(t, want, got, cell)
	}
	for cell, want := range map[string]string{"B4": "9", "D3": "6"} {
		got, err := f.CalcCellValue("Sheet1", cell)
		assert.NoError(t, err)
		assert.Equal(t, want, got, cell)
	}
}

// A cell pushed off the sheet is #REF!, and the sheet is not left half done.
func TestReferencePushedOff(t *testing.T) {
	f := NewFile()
	assert.NoError(t, f.SetCellFormula("Sheet1", "B5", "A1048576+A4"))
	assert.NoError(t, f.SetCellFormula("Sheet1", "B6", "SUM(XFD1,A1:A4)"))
	assert.NoError(t, f.InsertRows("Sheet1", 2, 1))
	assert.NoError(t, f.InsertCols("Sheet1", "A", 1))
	for cell, want := range map[string]string{"C6": "#REF!+B5", "C7": "SUM(#REF!,B1:B5)"} {
		got, err := f.GetCellFormula("Sheet1", cell)
		assert.NoError(t, err)
		assert.Equal(t, want, got)
	}
	issues, err := f.Recalculate(context.Background())
	assert.NoError(t, err)
	assert.Empty(t, issues)
}

func FuzzReferences(f *testing.F) {
	for _, s := range []string{"A1+'x y'!B2:C3", "T[[#All],[a]]&\"b\"\"\"", "A:A 1:2", "[1]S!A1#", "Jan:Mar!A1", "#REF!A1", "A1:Sheet1!B2:C3"} {
		f.Add(s)
	}
	f.Fuzz(func(t *testing.T, formula string) {
		same, err := rewriteReferences(formula, func(_, cells string) (string, error) { return cells, nil })
		if err != nil || same != formula {
			t.Fatalf("%q became %q, %v", formula, same, err)
		}
		if moved := shiftFormula(formula, 0, 1); strings.Count(moved, `"`) != strings.Count(formula, `"`) {
			t.Fatalf("%q became %q", formula, moved)
		}
	})
}
