// Copyright 2026 AGILira - A. Giordano. All rights reserved. Use of this
// source code is governed by a BSD-style license that can be found in the
// LICENSE file.

package spreadsheets

import (
	"context"
	"strings"
	"testing"

	"github.com/stretchr/testify/assert"
)

// withTotals is a table as Excel makes it, A1:C4, its last row the totals.
func withTotals(t *testing.T) *File {
	f := NewFile()
	for i, row := range [][]any{{"Item", "Qty", "Tot"}, {"a", 1, 10}, {"b", 2, 20}, {"Total"}} {
		cell, _ := CoordinatesToCellName(1, i+1)
		assert.NoError(t, f.SetSheetRow("Sheet1", cell, &row))
	}
	assert.NoError(t, f.AddTable("Sheet1", &Table{Range: "A1:C4", Name: "V"}))
	text := tableNow(t, f)
	text = strings.Replace(text, `ref="A1:C4"`, `ref="A1:C4" totalsRowCount="1"`, 1)
	text = strings.Replace(text, `<autoFilter ref="A1:C4"`, `<autoFilter ref="A1:C3"`, 1)
	text = strings.Replace(text, `name="Tot"></tableColumn>`, `name="Tot" totalsRowFunction="sum"><calculatedColumnFormula>V[[#This Row],[Qty]]*Sheet1!$F$9</calculatedColumnFormula></tableColumn>`, 1)
	assert.Contains(t, text, "calculatedColumnFormula")
	f.Pkg.Store("xl/tables/table1.xml", []byte(text))
	assert.NoError(t, f.SetCellFormula("Sheet1", "C4", "SUBTOTAL(109,V[Tot])"))
	assert.NoError(t, f.SetCellFormula("Sheet1", "H1", "V[[#Totals],[Tot]]"))
	return f
}

func tableNow(t *testing.T, f *File) string {
	content, ok := f.Pkg.Load("xl/tables/table1.xml")
	assert.True(t, ok)
	return string(content.([]byte))
}

func TestTableKeepsItsTotals(t *testing.T) {
	f := withTotals(t)
	assert.NoError(t, f.InsertRowsLike("Sheet1", 4, 1, 3))
	assert.NoError(t, f.SetCellValue("Sheet1", "C4", 30))
	assert.NoError(t, f.InsertCols("Sheet1", "C", 1))
	assert.NoError(t, f.SetCellValue("Sheet1", "C1", "New"))
	issues, err := f.Recalculate(context.Background())
	assert.NoError(t, err)
	assert.Empty(t, issues)
	for cell, want := range map[string]string{"D5": "60", "I1": "60"} {
		got, _ := f.GetCellValue("Sheet1", cell)
		assert.Equal(t, want, got, cell)
	}
	now := tableNow(t, f)
	for _, want := range []string{`ref="A1:D5"`, `totalsRowCount="1"`, `<autoFilter ref="A1:D4"`, `totalsRowFunction="sum"`, "Sheet1!$G$10"} {
		assert.Contains(t, now, want)
	}
	assert.NoError(t, f.InsertRowsLike("Sheet1", 6, 1, 5)) // below the totals
	assert.Contains(t, tableNow(t, f), `ref="A1:D5"`)
	assert.NoError(t, f.RemoveRow("Sheet1", 5)) // the totals
	assert.Contains(t, tableNow(t, f), `ref="A1:D4"`)
	assert.NotContains(t, tableNow(t, f), "totalsRowCount")
}

func TestResizeTable(t *testing.T) {
	f := withTotals(t)
	assert.NoError(t, f.SetCellValue("Sheet1", "D1", "Tax"))
	assert.NoError(t, f.SetCellValue("Sheet1", "D2", 5))
	assert.NoError(t, f.ResizeTable("Sheet1", "v", "A1:D4"))
	assert.NoError(t, f.SetCellFormula("Sheet1", "H2", "SUM(V[Tax])"))
	got, err := f.CalcCellValue("Sheet1", "H2")
	assert.NoError(t, err)
	assert.Equal(t, "5", got)
	assert.Contains(t, tableNow(t, f), `<autoFilter ref="A1:D3"`)
	for _, wrong := range [][2]string{{"v", "A2:D4"}, {"v", "A1:D2"}, {"v", "x"}, {"other", "A1:D4"}} {
		assert.Error(t, f.ResizeTable("Sheet1", wrong[0], wrong[1]))
	}
	assert.Error(t, f.ResizeTable("None", "v", "A1:D4"))
	assert.Error(t, NewFile().ResizeTable("Sheet1", "v", "A1:D4"))
}

func TestCircularSaid(t *testing.T) {
	f := NewFile()
	for cell, formula := range map[string]string{"A1": "A1*2", "A2": "B2", "B2": "A2+1", "A3": "SUM(A3:A4)", "A5": "LET(x,1,x)", "A6": "1+1"} {
		assert.NoError(t, f.SetCellFormula("Sheet1", cell, formula))
	}
	issues, err := f.Recalculate(context.Background())
	assert.NoError(t, err)
	circular := map[string]bool{}
	for _, i := range issues {
		assert.ErrorIs(t, i.Err, ErrFormulaUnknown)
		if i.Err == ErrFormulaCircular {
			circular[i.Cell] = true
		}
	}
	assert.Equal(t, map[string]bool{"A1": true, "A2": true, "B2": true, "A3": true}, circular)
}
