package spreadsheets

import (
	"context"
	"testing"

	"github.com/stretchr/testify/assert"
)

func TestStructuredReferences(t *testing.T) {
	f := NewFile()
	_, err := f.NewSheet("L'altro")
	assert.NoError(t, err)
	for i, row := range [][]any{{"Voce", "Prezzo [€]", "Q"}, {"a", 1.5, 2}, {"b", 2.5, 4}, {"c", 3, 6}} {
		cell, _ := CoordinatesToCellName(2, i+3)
		assert.NoError(t, f.SetSheetRow("L'altro", cell, &row))
	}
	assert.NoError(t, f.AddTable("L'altro", &Table{Range: "B3:D6", Name: "Tab1"}))
	for formula, want := range map[string]string{
		"SUM(Tab1[Q])": "12", "SUM(tab1[q])": "12", "SUM(Tab1)": "19", "SUM(Tab1[])": "19", "COUNTA(Tab1[[#All],[Voce]])": "4",
		"COUNTA(Tab1[#Headers])": "3", "SUM(Tab1[[Prezzo '[€']]:[Q]])": "19", "SUM(Tab1[[#Data],[Prezzo '[€']]])": "7",
		"SUMPRODUCT(Tab1[Q],Tab1[Prezzo '[€']])": "31", `SUMIFS(Tab1[Q],Tab1[Voce],"b")`: "4", "ROWS(Tab1[[#Headers],[#Data],[Q]])": "4",
		"SUM(Tab1[Nessuna])": "#REF!", "SUM(Tab1[#Totals])": "#REF!", "SUM(Tab1[Prezzo '[€']]:Tab1[Q])": "19", `LEN("a]:b[c]")`: "7", "SUM(Tab1[@Q])": "#VALUE!",
	} {
		assert.NoError(t, f.SetCellFormula("Sheet1", "A1", formula))
		got, _ := f.CalcCellValue("Sheet1", "A1")
		assert.Equal(t, want, got, formula)
	}
	for _, formula := range []string{"Tab1[@Q]*Tab1[@[Prezzo '[€']]]", "Tab1[[#This Row],[Q]]*Tab1[[#This Row],[Prezzo '[€']]]"} {
		assert.NoError(t, f.SetCellFormula("L'altro", "F5", formula))
		got, err := f.CalcCellValue("L'altro", "F5")
		assert.NoError(t, err)
		assert.Equal(t, "10", got, formula)
	}
	assert.NoError(t, f.SetCellFormula("Sheet1", "A1", "SUM(Tab1[Q])"))
	report, err := f.Recalculate(context.Background())
	assert.NoError(t, err)
	assert.Empty(t, report)
	// a row put in at the end is in
	assert.NoError(t, f.InsertRowsLike("L'altro", 7, 1, 6))
	assert.NoError(t, f.SetSheetRow("L'altro", "B7", &[]any{"d", 1, 8}))
	got, err := f.CalcCellValue("Sheet1", "A1")
	assert.NoError(t, err)
	assert.Equal(t, "20", got)
}
