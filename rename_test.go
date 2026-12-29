package spreadsheets

import (
	"testing"

	"github.com/stretchr/testify/assert"
)

func TestRenameSheetIn(t *testing.T) {
	for _, c := range [][4]string{
		{"=Dati!A1+SUM(dati!A1:A3)", "Dati", "Mio", "=Mio!A1+SUM(Mio!A1:A3)"},
		{"'Dati uno'!A1", "Dati uno", "Mio", "Mio!A1"},
		{"'Dell''anno'!B2", "Dell'anno", "L'altro", "'L''altro'!B2"},
		{`IF(Dati!A1="Dati!A1","'Dati'!",1)`, "Dati", "Due fogli", `IF('Due fogli'!A1="Dati!A1","'Dati'!",1)`},
		{"MyDati!A1+DatiB!A1", "Dati", "Mio", "MyDati!A1+DatiB!A1"},
		{"[1]Dati!A1+'[1]Dati'!A1", "Dati", "Mio", "[1]Dati!A1+'[1]Dati'!A1"},
		{"SUM(Jan:Mar!A1)", "Mar", "A1", "SUM('Jan:A1'!A1)"},
		{"Dati!A1", "Dati", "2027", "'2027'!A1"},
		{"A1+B2", "Dati", "Mio", "A1+B2"},
		{"IFERROR(#REF!+Ref!A1,#VALUE!)", "Ref", "Mio", "IFERROR(#REF!+Mio!A1,#VALUE!)"},
		{"Dati!#REF!+Value!A1+#VALUE!", "Value", "Mio", "Dati!#REF!+Mio!A1+#VALUE!"},
		{`'C:\x\[b.xlsx]Dati'!A1`, "C", "Mio", `'C:\x\[b.xlsx]Dati'!A1`},
		{"😀!A1", "😀", "Mio", "Mio!A1"},
		{"A1:Dati!B2+$A$1:Dati!B2", "Dati", "Mio", "A1:Mio!B2+$A$1:Mio!B2"},
	} {
		assert.Equal(t, c[3], renameSheetIn(c[0], c[1], c[2]), c[0])
	}
}

func TestSetSheetNameEverywhere(t *testing.T) {
	f := NewFile()
	assert.NoError(t, f.SetSheetName("Sheet1", "Dell'anno"))
	assert.NoError(t, f.SetSheetCol("Dell'anno", "A1", &[]int{1, 2, 3}))
	_, err := f.NewSheet("Rif")
	assert.NoError(t, err)
	assert.NoError(t, f.SetCellFormula("Rif", "A1", "SUM('Dell''anno'!A1:A3)"))
	assert.NoError(t, f.SetDefinedName(&DefinedName{Name: "Tutto", RefersTo: "'Dell''anno'!$A$1:$A$3"}))
	assert.NoError(t, f.AddChart("Rif", "D1", &Chart{Type: Col, Series: []ChartSeries{{Values: "'Dell''anno'!$A$1:$A$3"}}}))
	list := NewDataValidation(true)
	list.Sqref = "B1"
	list.SetSqrefDropList("'Dell''anno'!$A$1:$A$3")
	assert.NoError(t, f.AddDataValidation("Rif", list))
	assert.NoError(t, f.SetCellHyperLink("Rif", "A2", "'Dell''anno'!A1", "Location"))

	assert.NoError(t, f.SetSheetName("Dell'anno", "Mio"))
	formula, err := f.GetCellFormula("Rif", "A1")
	assert.NoError(t, err)
	assert.Equal(t, "SUM(Mio!A1:A3)", formula)
	got, err := f.CalcCellValue("Rif", "A1")
	assert.NoError(t, err)
	assert.Equal(t, "6", got)
	assert.Equal(t, "Mio!$A$1:$A$3", f.GetDefinedName()[0].RefersTo)
	lists, err := f.GetDataValidations("Rif")
	assert.NoError(t, err)
	assert.Equal(t, "Mio!$A$1:$A$3", lists[0].Formula1)
	_, link, err := f.GetCellHyperLink("Rif", "A2")
	assert.NoError(t, err)
	assert.Equal(t, "Mio!A1", link)
	chart, _ := f.Pkg.Load("xl/charts/chart1.xml")
	assert.Contains(t, string(chart.([]byte)), "<f>Mio!$A$1:$A$3</f>")
}

// A table whose names are not those of its heads is a damaged one to Excel.
func TestTableColumnsFollowTheirHeads(t *testing.T) {
	f := NewFile()
	assert.NoError(t, f.SetSheetRow("Sheet1", "A1", &[]string{"Voce", "Prezzo"}))
	assert.NoError(t, f.SetSheetRow("Sheet1", "A2", &[]any{"a", 1}))
	assert.NoError(t, f.AddTable("Sheet1", &Table{Range: "A1:B2", Name: "T"}))
	assert.NoError(t, f.InsertCols("Sheet1", "B", 1))
	assert.NoError(t, f.SetCellStr("Sheet1", "B1", "Sconto"))
	assert.NoError(t, f.SetCellStr("Sheet1", "C1", "Costo"))
	_, err := f.WriteToBuffer()
	assert.NoError(t, err)
	table, _ := f.Pkg.Load("xl/tables/table1.xml")
	for _, name := range []string{"Voce", "Sconto", "Costo"} {
		assert.Contains(t, string(table.([]byte)), `name="`+name+`"`)
	}
	assert.NotContains(t, string(table.([]byte)), "Prezzo")
}
