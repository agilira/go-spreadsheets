package spreadsheets

import (
	"path/filepath"
	"testing"

	"github.com/stretchr/testify/assert"
)

// A text written over, or taken out, is no more in the file: whoever got it
// could read it there.
func TestTextsForgotten(t *testing.T) {
	made := func() *File {
		f := NewFile()
		_, err := f.NewSheet("Two")
		assert.NoError(t, err)
		assert.NoError(t, f.SetSheetCol("Sheet1", "A1", &[]any{"secret", "kept", "both", "zlast"}))
		assert.NoError(t, f.SetSheetCol("Two", "A1", &[]any{"both", "of two", 7}))
		assert.NoError(t, f.SetCellFormula("Two", "B1", `IF(A1='x y'!A1,"a","b")`))
		return rezipped(t, f, "")
	}
	for name, c := range map[string]struct {
		do         func(f *File) error
		gone, kept []string
	}{
		"nothing":     {func(f *File) error { return f.SetCellValue("Sheet1", "Z1", 1) }, nil, []string{"secret", "kept", "both", "zlast", "of two"}},
		"number over": {func(f *File) error { return f.SetCellValue("Sheet1", "A1", 5) }, []string{"secret"}, []string{"kept", "both", "zlast", "of two"}},
		"text over":   {func(f *File) error { return f.SetCellValue("Sheet1", "A1", "new") }, []string{"secret"}, []string{"new", "kept", "both"}},
		"formula":     {func(f *File) error { return f.SetCellFormula("Sheet1", "A1", "1") }, []string{"secret"}, []string{"kept"}},
		"emptied":     {func(f *File) error { return f.SetCellValue("Sheet1", "A1", nil) }, []string{"secret"}, []string{"kept"}},
		"row":         {func(f *File) error { return f.RemoveRow("Sheet1", 1) }, []string{"secret"}, []string{"kept", "both", "zlast"}},
		"column":      {func(f *File) error { return f.RemoveCol("Sheet1", "A") }, []string{"secret", "kept", "zlast"}, []string{"both", "of two"}},
		"sheet":       {func(f *File) error { return f.DeleteSheet("Two") }, []string{"of two"}, []string{"secret", "both"}},
		"in two":      {func(f *File) error { return f.SetCellValue("Sheet1", "A3", 1) }, nil, []string{"both"}},
	} {
		f := made()
		assert.NoError(t, c.do(f))
		want, err := f.GetRows("Sheet1")
		assert.NoError(t, err)
		for range 2 { // and written again it is the same
			f = rezipped(t, f, "")
			for _, text := range c.gone {
				assert.Empty(t, partsWith(f, text), "%s: %s", name, text)
			}
			for _, text := range c.kept {
				assert.NotEmpty(t, partsWith(f, text), "%s: %s", name, text)
			}
			got, err := f.GetRows("Sheet1")
			assert.NoError(t, err)
			assert.Equal(t, want, got, name)
		}
	}
	// the text may come back, after it was saved without
	f := made()
	assert.NoError(t, f.SetCellValue("Sheet1", "A1", 5))
	_, err := f.WriteToBuffer()
	assert.NoError(t, err)
	assert.NoError(t, f.SetCellValue("Sheet1", "A1", "secret"))
	f = rezipped(t, f, "")
	assertCell(t, f, "Sheet1", "A1", "secret")
	assertCell(t, f, "Sheet1", "A2", "kept")
}

// In the files of others no text in use is ever taken for one that is not.
func TestTextsOfOthersStay(t *testing.T) {
	for _, name := range []string{"Book1.xlsx", "SharedStrings.xlsx", "MergeCell.xlsx", "CalcChain.xlsx"} {
		f, err := OpenFile(filepath.Join("test", name))
		assert.NoError(t, err)
		sheets := f.GetSheetList()
		want := map[string][][]string{}
		assert.NoError(t, f.SetCellValue(sheets[0], "ZZ1", "x"))
		assert.NoError(t, f.SetCellValue(sheets[0], "ZZ1", 1)) // a text is lost
		for _, sheet := range sheets {
			want[sheet], err = f.GetRows(sheet)
			assert.NoError(t, err)
		}
		g := rezipped(t, f, "")
		for _, sheet := range sheets {
			got, err := g.GetRows(sheet)
			assert.NoError(t, err)
			assert.Equal(t, want[sheet], got, "%s %s", name, sheet)
		}
		assert.NoError(t, f.Close())
	}
}

func TestTextsUsed(t *testing.T) {
	around := func(rows string) []byte {
		return []byte("<worksheet><sheetData>" + rows + "</sheetData></worksheet>")
	}
	used := make([]bool, 3)
	assert.True(t, textsUsed(around(`<row><c r="A1" t="s"><v>1</v></c><c r="B1"><v>0</v></c><c t="s"/><c r="C1" t="s"></c><c r="D1" t="s"><f>1</f><v> 2 </v></c><c t="s"><v>9</v></c></row>`), used))
	assert.Equal(t, []bool{false, true, true}, used)
	for _, unsure := range []string{`<row><c t='s'><v>1</v></c></row>`, "<row><c\nt=\"s\"><v>1</v></c></row>", `<row><c t = "s"><v>1</v></c></row>`, `<row><c t="s"><v>x</v></c></row>`, `<row><c t="s"><v>1</c></row>`, `<row><!-- --></row>`, `<row><c t="s"><v xml:space="preserve">1</v></c></row>`, `<row><c t="s"`} {
		assert.False(t, textsUsed(around(unsure), used), unsure)
	}
	assert.False(t, textsUsed([]byte(`<x:worksheet><x:sheetData><x:row/></x:sheetData></x:worksheet>`), used))
	assert.True(t, textsUsed([]byte(`<chartsheet/>`), used))
}

// A sheet that cannot be looked into for sure keeps all the texts.
func TestTextsStayWhenUnsure(t *testing.T) {
	cell := `<row r="1"><c r="A1" t="s"><v>0</v></c></row>`
	used := make([]bool, 1)
	utf16 := []byte{0xff, 0xfe}
	for _, b := range []byte(`<worksheet><sheetData>` + cell + `</sheetData></worksheet>`) {
		utf16 = append(utf16, b, 0)
	}
	for name, sheet := range map[string][]byte{
		"nothing read": nil,
		"utf-16":       utf16,
		"two, empty":   []byte(`<worksheet><extLst><ext><sheetData/></ext></extLst><sheetData>` + cell + `</sheetData></worksheet>`),
		"two, open":    []byte(`<worksheet><extLst><ext><sheetData></sheetData></ext></extLst><sheetData>` + cell + `</sheetData></worksheet>`),
		"a prefix":     []byte(`<x:worksheet><sheetData/><x:sheetData>` + cell + `</x:sheetData></x:worksheet>`),
	} {
		assert.False(t, textsUsed(sheet, used), name)
	}
	assert.True(t, textsUsed([]byte(`<worksheet><sheetData/></worksheet>`), used))
	assert.Equal(t, []bool{false}, used)

	f := NewFile()
	_, err := f.NewSheet("Two")
	assert.NoError(t, err)
	assert.NoError(t, f.SetCellValue("Sheet1", "A1", "goes"))
	assert.NoError(t, f.SetCellValue("Two", "A1", "stays"))
	f = rezipped(t, f, "xl/worksheets/sheet2.xml", "<sheetData>", `<extLst><ext><sheetData/></ext></extLst><sheetData>`)
	assert.NoError(t, f.SetCellValue("Sheet1", "A1", "other"))
	f = rezipped(t, f, "")
	assertCell(t, f, "Two", "A1", "stays")
}
