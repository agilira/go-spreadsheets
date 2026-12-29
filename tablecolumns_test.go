package spreadsheets

import (
	"context"
	"strings"
	"testing"

	"github.com/stretchr/testify/assert"
)

// A head with another text keeps all that its column has, and the formulas
// that ask for it follow.
func TestHeadRenamed(t *testing.T) {
	f := withTotals(t)
	assert.NoError(t, f.SetDefinedName(&DefinedName{Name: "Quanti", RefersTo: "V[Qty]"}))
	formulas := map[string][2]string{
		"J1": {`SUM(V[Tot])+SUM(v[tot])&"V[Tot]"`, `SUM(V[[Gran '[€'] tot]])+SUM(v[[Gran '[€'] tot]])&"V[Tot]"`},
		"J2": {"V[@Tot]+V[[#This Row],[Tot]]", "V[[#This Row],[Gran '[€'] tot]]+V[[#This Row],[Gran '[€'] tot]]"},
		"J3": {"SUM(V[[Item]:[Tot]])+SUM(W[Tot])", "SUM(V[[Item]:[Gran '[€'] tot]])+SUM(W[Tot])"},
		"J4": {"SUM(Quanti)", "SUM(Quanti)"},
	}
	for cell, c := range formulas {
		assert.NoError(t, f.SetCellFormula("Sheet1", cell, c[0]))
	}
	assert.NoError(t, f.SetCellValue("Sheet1", "C1", "Gran [€] tot"))
	assert.NoError(t, f.SetCellValue("Sheet1", "B1", "Pezzi"))
	assert.NoError(t, f.SetCellFormula("Sheet1", "J5", "SUM(V[Pezzi])"))

	// already before it is saved the formulas find their columns
	for cell, want := range map[string]string{"C4": "30", "J2": "20", "J4": "3", "J5": "3"} {
		got, err := f.CalcCellValue("Sheet1", cell)
		assert.NoError(t, err)
		assert.Equal(t, want, got, cell)
	}
	f = rezipped(t, f, "")
	for cell, c := range formulas {
		got, err := f.GetCellFormula("Sheet1", cell)
		assert.NoError(t, err)
		assert.Equal(t, c[1], got)
	}
	assert.Equal(t, "V[Pezzi]", f.GetDefinedName()[0].RefersTo)
	now := tableNow(t, f)
	for _, want := range []string{`name="Gran [€] tot" totalsRowFunction="sum"`, "V[[#This Row],[Pezzi]]*Sheet1!$F$9"} {
		assert.Contains(t, now, want)
	}
	issues, err := f.Recalculate(context.Background())
	assert.NoError(t, err)
	for _, i := range issues {
		assert.Equal(t, "J3", i.Cell, i.Formula) // W is no table
	}
}

// Names with lines, twice, that are no text or that are missing.
func TestHeadsOfAllKinds(t *testing.T) {
	f := NewFile()
	assert.NoError(t, f.SetSheetRow("Sheet1", "A1", &[]any{"a\nb", "Column2", nil, "x", "X", 1.5, true, "_x000a_"}))
	assert.NoError(t, f.SetCellFormula("Sheet1", "I1", `"y"&"z"`))
	assert.NoError(t, f.AddTable("Sheet1", &Table{Range: "A1:I3", Name: "T"}))
	names := func() (out []string) {
		table, err := f.decodeTable([]byte(tableNow(t, f)))
		assert.NoError(t, err)
		for _, c := range table.TableColumns.TableColumn {
			out = append(out, c.Name)
		}
		return
	}
	want := []string{"a_x000a_b", "Column2", "Column3", "x", "Column5", "1.5", "TRUE", "_x005F_x000a_", "yz"}
	assert.Equal(t, want, names())
	was := tableNow(t, f)
	f = rezipped(t, f, "")
	assert.Equal(t, was, tableNow(t, f), "nothing to name again")
	for cell, head := range map[string]string{"F1": "1.5", "G1": "TRUE", "E1": "Column5", "I1": "yz"} {
		kind, err := f.GetCellType("Sheet1", cell)
		assert.NoError(t, err)
		assert.Equal(t, CellTypeSharedString, kind)
		assertCell(t, f, "Sheet1", cell, head)
	}
	// a name made is never one there is
	f = NewFile()
	assert.NoError(t, f.SetSheetRow("Sheet1", "A1", &[]any{nil, "column1", "Column3", nil}))
	assert.NoError(t, f.AddTable("Sheet1", &Table{Range: "A1:D3", Name: "T"}))
	assert.Equal(t, []string{"Column2", "column1", "Column3", "Column4"}, names())
}

// The heads a table is given when it is saved are texts the file declares.
func TestFirstTextBornAtSave(t *testing.T) {
	f := NewFile()
	assert.NoError(t, f.SetCellValue("Sheet1", "A2", 1))
	assert.NoError(t, f.AddTable("Sheet1", &Table{Range: "A1:B3", Name: "T"}))
	f = rezipped(t, f, "")
	assert.NoError(t, f.SetCellValue("Sheet1", "A1", 7))
	f = rezipped(t, f, "")
	assertCell(t, f, "Sheet1", "A1", "7")
	types, err := f.contentTypesReader()
	assert.NoError(t, err)
	found := 0
	for _, o := range types.Overrides {
		if o.PartName == "/xl/sharedStrings.xml" {
			found++
		}
	}
	assert.Equal(t, 1, found)
}

// Tables without heads: no row of data is taken for one.
func TestTableWithoutHeads(t *testing.T) {
	f := NewFile()
	no := false
	for i, row := range [][]any{{"a", "b"}, {1, 2}, {3, 4}, {5, 6}} {
		cell, _ := CoordinatesToCellName(1, i+1)
		assert.NoError(t, f.SetSheetRow("Sheet1", cell, &row))
	}
	assert.NoError(t, f.AddTable("Sheet1", &Table{Range: "A1:B4", Name: "T", ShowHeaderRow: &no}))
	assert.NoError(t, f.SetCellFormula("Sheet1", "H1", "SUM(T[b])"))
	check := func(cell, want string) {
		t.Helper()
		got, err := f.CalcCellValue("Sheet1", cell)
		assert.NoError(t, err)
		assert.Equal(t, want, got)
	}
	check("H1", "12")
	assert.NoError(t, f.InsertCols("Sheet1", "B", 1))
	check("I1", "12")
	assertCell(t, f, "Sheet1", "A2", "1")
	assertCell(t, f, "Sheet1", "B2", "")
	assert.NoError(t, f.RemoveRow("Sheet1", 2)) // data, not heads
	check("I1", "10")
	assert.NoError(t, f.ResizeTable("Sheet1", "T", "A2:D3"))
	assertCell(t, f, "Sheet1", "D2", "")
	assertCell(t, f, "Sheet1", "A2", "3")
	check("I1", "10")
}

func TestTableNumbersThatLie(t *testing.T) {
	for _, lie := range []string{`headerRowCount="-5"`, `headerRowCount="9223372036854775807"`, `totalsRowCount="-3"`, `totalsRowCount="9223372036854775807"`, `headerRowCount="9" totalsRowCount="9"`} {
		f := withTotals(t)
		f.Pkg.Store("xl/tables/table1.xml", []byte(strings.Replace(tableNow(t, f), `totalsRowCount="1"`, lie, 1)))
		for _, formula := range []string{"SUM(V)", "SUM(V[Tot])", "COUNTA(V[#All])", "COUNTA(V[#Headers])", "V[@Tot]", "V[#Totals]"} {
			assert.NoError(t, f.SetCellFormula("Sheet1", "J2", formula))
			_, _ = f.CalcCellValue("Sheet1", "J2")
		}
		_, err := f.Recalculate(context.Background())
		assert.NoError(t, err)
		assert.NoError(t, f.InsertRows("Sheet1", 3, 1))
		assert.NoError(t, f.InsertCols("Sheet1", "B", 2))
		assert.NoError(t, f.RemoveRow("Sheet1", 3))
		_ = f.ResizeTable("Sheet1", "V", "A1:E3")
		rezipped(t, f, "")
	}
}

func TestTablesApart(t *testing.T) {
	f := withTotals(t)
	assert.Equal(t, ErrTableOverlap, f.AddTable("Sheet1", &Table{Range: "C4:D9", Name: "Other"}))
	assert.NoError(t, f.AddTable("Sheet1", &Table{Range: "E1:F4", Name: "Other"}))
	assert.Equal(t, ErrTableOverlap, f.ResizeTable("Sheet1", "V", "A1:E4"))
	assert.Equal(t, ErrExistsTableName, f.AddTable("Sheet1", &Table{Range: "H1:I4", Name: "other"}))
	assert.NoError(t, f.DeleteTable("OTHER"))
	assert.NoError(t, f.ResizeTable("Sheet1", "V", "A1:E4"))
}

// What a filter asks of a column goes where the column goes.
func TestFilterFollowsItsColumn(t *testing.T) {
	asks := `<filterColumn colId="1"><filters><filter val="1"></filter></filters></filterColumn><filterColumn colId="2"><filters><filter val="20"></filter></filters></filterColumn>`
	open := func() *File {
		f := withTotals(t)
		f.Pkg.Store("xl/tables/table1.xml", []byte(strings.Replace(tableNow(t, f), `<autoFilter ref="A1:C3">`, `<autoFilter ref="A1:C3">`+asks, 1)))
		return f
	}
	columns := func(f *File) (out []int) {
		table, err := f.decodeTable([]byte(tableNow(t, f)))
		assert.NoError(t, err)
		for _, c := range table.AutoFilter.FilterColumn {
			out = append(out, c.ColID)
		}
		return
	}
	for _, c := range []struct {
		do   func(f *File) error
		want []int
	}{
		{func(f *File) error { return f.InsertCols("Sheet1", "A", 1) }, []int{1, 2}},
		{func(f *File) error { return f.InsertCols("Sheet1", "C", 2) }, []int{1, 4}},
		{func(f *File) error { return f.RemoveCol("Sheet1", "A") }, []int{0, 1}},
		{func(f *File) error { return f.RemoveCol("Sheet1", "B") }, []int{1}},
		{func(f *File) error { return f.ResizeTable("Sheet1", "V", "A1:B4") }, []int{1}},
		{func(f *File) error { return f.ResizeTable("Sheet1", "V", "B1:D4") }, []int{0, 1}},
	} {
		f := open()
		assert.Equal(t, []int{1, 2}, columns(f))
		assert.NoError(t, c.do(f))
		assert.Equal(t, c.want, columns(f))
	}
	f := open() // the column taken out takes its own away, the others keep theirs
	assert.NoError(t, f.RemoveCol("Sheet1", "B"))
	assert.Contains(t, tableNow(t, f), `name="Tot" totalsRowFunction="sum"`)
	assert.NotContains(t, tableNow(t, f), "Qty\"")
}

// A table left with no row is no more, and nothing of it stays.
func TestTableLeftEmpty(t *testing.T) {
	f := withTotals(t)
	assert.NoError(t, f.RemoveRow("Sheet1", 2))
	assert.NoError(t, f.RemoveRow("Sheet1", 2))
	tables, err := f.GetTables("Sheet1")
	assert.NoError(t, err)
	assert.Empty(t, tables)
	f = rezipped(t, f, "")
	assert.Empty(t, partsWith(f, "tables/table1.xml"))
	_, there := f.Pkg.Load("xl/tables/table1.xml")
	assert.False(t, there)

	f = NewFile() // as tall as the sheet
	assert.NoError(t, f.AddTable("Sheet1", &Table{Range: "A1:B1048576", Name: "T"}))
	assert.NoError(t, f.InsertRows("Sheet1", 5, 3))
	assert.Contains(t, tableNow(t, f), `ref="A1:B1048576"`)
	assert.NoError(t, f.SetCellFormula("Sheet1", "D1", "COUNTA(T[])"))
	issues, err := f.Recalculate(context.Background())
	assert.NoError(t, err)
	for _, i := range issues {
		assert.ErrorIs(t, i.Err, ErrFormulaUnknown)
	}
}

// After a resize what was calculated before is not kept.
func TestResizeForgetsWhatWasCalculated(t *testing.T) {
	f := withTotals(t)
	assert.NoError(t, f.SetSheetCol("Sheet1", "D1", &[]any{"Tax", 5, 6}))
	assert.NoError(t, f.SetCellFormula("Sheet1", "H2", "COLUMNS(V)"))
	for _, c := range [][2]string{{"A1:D4", "4"}, {"A1:B4", "2"}} {
		_, err := f.CalcCellValue("Sheet1", "H2")
		assert.NoError(t, err)
		assert.NoError(t, f.ResizeTable("Sheet1", "V", c[0]))
		got, err := f.CalcCellValue("Sheet1", "H2")
		assert.NoError(t, err)
		assert.Equal(t, c[1], got)
	}
}

func TestTablesAsked(t *testing.T) {
	names := map[string]string{"a": "n n", "b c": "d"}
	for was, want := range map[string]string{
		"T[a]": "T[[n n]]", "t[A]+T[b c]": "t[[n n]]+T[d]", "T[@a]": "T[@[n n]]", "T[@[b c]]": "T[@[d]]",
		"[1]!T[a]": "[1]!T[a]", "'x.xlsx'!T[a]": "'x.xlsx'!T[a]", "Book.xlsx!T[a]+T[a]": "Book.xlsx!T[a]+T[[n n]]",
		"T[#All]": "T[#All]", "T[]": "T[]", "T": "T", "T[a": "T[a", "TT[a]": "TT[a]", "T[[#All],[a]:[b c]]": "T[[#All],[n n]:[d]]", "T[": "T[", "#REF!T[a]": "#REF!T[a]",
	} {
		assert.Equal(t, want, renameColumnsIn(was, "T", names))
	}
	for was, want := range map[string]string{
		"T[@a]*2": "T[[#This Row],[a]]*2", "T[@[b c]]": "T[[#This Row],[b c]]", "T[@]": "T[#This Row]", "T[@[a]:[b]]": "T[[#This Row],[a]:[b]]",
		"T[a]": "T[a]", `"T[@a]"`: `"T[@a]"`, "T[@a": "T[@a", "T[@it's]": "T[[#This Row],[it's]]",
	} {
		assert.Equal(t, want, storedTables(was))
	}
	for was, want := range map[string]string{
		"SUM(T[a]:T[b])": "SUM(T[[a]:[b]])", "T[a]:U[b]": "T[a]:U[b]", "T[#All]:T[b]": "T[#All]:T[b]", `"T[a]:T[b]"`: `"T[a]:T[b]"`, "T[a]:t[b]+T[c]:T[d]": "T[[a]:[b]]+T[[c]:[d]]",
	} {
		assert.Equal(t, want, joinColumns(was))
	}
}
