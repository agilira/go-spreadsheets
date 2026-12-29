package spreadsheets

import (
	"bytes"
	"context"
	"encoding/xml"
	"io"
	"io/fs"
	"math"
	"os"
	"path/filepath"
	"strconv"
	"strings"
	"testing"

	"github.com/stretchr/testify/assert"
)

// oddSheet has every field a row and a cell may have.
func oddSheet() xlsxSheetData {
	one, yes, no := uint(1), true, false
	nasty := " a<b>&\"c\"'d'\t\n\r\x01\xff😀]]> "
	return xlsxSheetData{Row: []xlsxRow{
		{},
		{R: 1, Spans: "1:3", S: 2, CustomFormat: true, Ht: float64Ptr(15.75), Hidden: true, CustomHeight: true, OutlineLevel: 7, Collapsed: true, ThickTop: true, ThickBot: true, Ph: true},
		{R: 2, Ht: float64Ptr(0), C: []xlsxC{
			{}, {R: "A2"}, {R: "B2", S: 3, T: nasty, V: nasty}, {R: "C2", S: -1, Cm: &one, Vm: &one, Ph: &yes}, {R: "D2", Ph: &no, V: "0"},
			{R: "E2", F: &xlsxF{}}, {R: "F2", F: &xlsxF{Content: nasty, T: "shared", Aca: true, Ref: "A1:B2", Dt2D: true, Dtr: true, Del1: true, Del2: true, R1: "A1", R2: "B1", Ca: true, Si: intPtr(0), Bx: true}, V: "1"},
			{R: "G2", T: "inlineStr", IS: &xlsxSI{T: &xlsxT{Val: nasty, Space: xml.Attr{Name: xml.Name{Space: NameSpaceXML, Local: "space"}, Value: "preserve"}}}},
			{R: "H2", XMLSpace: "preserve", V: " x "},
		}},
	}}
}

// The rows are written as encoding/xml writes them, to the byte.
func TestSheetDataWrittenTheSame(t *testing.T) {
	same := func(d xlsxSheetData) {
		t.Helper()
		type sheet struct {
			XMLName xml.Name `xml:"http://schemas.openxmlformats.org/spreadsheetml/2006/main worksheet"`
			Data    any      `xml:"sheetData"`
		}
		want, err := xml.Marshal(sheet{Data: plainSheetData(d)})
		assert.NoError(t, err)
		got, err := xml.Marshal(sheet{Data: d})
		assert.NoError(t, err)
		assert.Equal(t, string(want), string(got))
	}
	same(xlsxSheetData{})
	same(oddSheet())
	for _, name := range []string{"Book1.xlsx", "SharedStrings.xlsx", "MergeCell.xlsx", "CalcChain.xlsx"} {
		f, err := OpenFile(filepath.Join("test", name))
		assert.NoError(t, err)
		for _, sheet := range f.GetSheetList() {
			if ws, err := f.workSheetReader(sheet); err == nil {
				same(ws.SheetData)
			}
		}
		assert.NoError(t, f.Close())
	}
}

// What is read from a worksheet in memory is what is read from its text.
func TestValuesReadTheSame(t *testing.T) {
	made := func() *File {
		f := NewFile()
		assert.NoError(t, f.SetSheetRow("Sheet1", "B2", &[]any{"a", 1.5, true, nil, "", " x "}))
		assert.NoError(t, f.SetSheetRow("Sheet1", "A9", &[]any{0.1 + 0.2, 1e300, nil}))
		assert.NoError(t, f.SetCellFormula("Sheet1", "K4", "1+1"))
		assert.NoError(t, f.SetCellFormula("Sheet1", "C12", "1+1"))
		assert.NoError(t, f.SetCellStr("Sheet1", "D13", ""))
		date, err := f.NewStyle(&Style{NumFmt: 14})
		assert.NoError(t, err)
		assert.NoError(t, f.SetCellStyle("Sheet1", "C2", "C2", date))
		assert.NoError(t, f.SetCellStyle("Sheet1", "F15", "G16", date))
		return f
	}
	files := map[string]func() *File{"made": made, "empty": func() *File { return NewFile() }}
	for _, name := range []string{"Book1.xlsx", "SharedStrings.xlsx", "MergeCell.xlsx", "CalcChain.xlsx", "BadWorkbook.xlsx"} {
		files[name] = func() *File {
			f, err := OpenFile(filepath.Join("test", name))
			assert.NoError(t, err)
			return f
		}
	}
	for name, open := range files {
		for _, raw := range []bool{false, true} {
			loaded := open()
			for n, sheet := range append(loaded.GetSheetList(), loaded.GetSheetList()...) {
				if n < len(loaded.GetSheetList()) { // first as text, then in memory
					if loaded.loadedSheet(sheet) != nil {
						continue
					}
				} else if _, err := loaded.workSheetReader(sheet); err != nil {
					continue
				}
				rows, err := loaded.Rows(sheet)
				assert.NoError(t, err)
				rowsWant := [][]string{}
				for n := 1; rows.Next(); n++ {
					row, err := rows.Columns(Options{RawCellValue: raw})
					assert.NoError(t, err)
					if len(row) > 0 {
						for len(rowsWant) < n {
							rowsWant = append(rowsWant, nil)
						}
						rowsWant[n-1] = row
					}
				}
				cols, err := loaded.Cols(sheet)
				assert.NoError(t, err)
				colsWant := [][]string{}
				for cols.Next() {
					col, err := cols.Rows(Options{RawCellValue: raw})
					assert.NoError(t, err)
					colsWant = append(colsWant, col)
				}
				rowsGot, err := loaded.GetRows(sheet, Options{RawCellValue: raw})
				assert.NoError(t, err)
				colsGot, err := loaded.GetCols(sheet, Options{RawCellValue: raw})
				assert.NoError(t, err)
				assert.Equal(t, rowsWant, rowsGot, name)
				assert.Equal(t, colsWant, colsGot, name)
			}
			assert.NoError(t, loaded.Close())
		}
	}
}

// Reading a cell leaves in it all the digits it has.
func TestReadingChangesNothing(t *testing.T) {
	f := NewFile()
	assert.NoError(t, f.SetCellValue("Sheet1", "A1", 1.0/3))
	assert.NoError(t, f.SetCellValue("Sheet1", "A2", 1234567890123456789))
	was, err := f.GetCellValue("Sheet1", "A1", Options{RawCellValue: true})
	assert.NoError(t, err)
	assertCell(t, f, "Sheet1", "A1", "0.333333333333333")
	_, err = f.GetRows("Sheet1")
	assert.NoError(t, err)
	_, err = f.GetCols("Sheet1")
	assert.NoError(t, err)
	_, err = f.CalcCellValue("Sheet1", "A2")
	assert.NoError(t, err)
	for cell, want := range map[string]string{"A1": was, "A2": "1234567890123456789"} {
		got, err := f.GetCellValue("Sheet1", cell, Options{RawCellValue: true})
		assert.NoError(t, err)
		assert.Equal(t, want, got)
	}
}

// A text that looks like what the file writes for a letter stays that text.
func TestTextThatLooksEscaped(t *testing.T) {
	f := NewFile()
	texts := []string{"_x000a_", "_x005F_x000a_", "_x0041_b", "a\nb", " _x ", "_x005F_"}
	for i, text := range texts {
		cell, _ := CoordinatesToCellName(1, i+1)
		assert.NoError(t, f.SetCellValue("Sheet1", cell, text))
		assert.NoError(t, f.SetCellValue("Sheet1", "B"+cell[1:], text))
		assert.NoError(t, f.SetCellFormula("Sheet1", "C"+cell[1:], "A"+cell[1:]))
		assert.NoError(t, f.SetCellValue("Sheet1", "D"+cell[1:], "x"))
	}
	assert.Len(t, f.SharedStrings.SI, len(texts)+1, "each once")
	_, err := f.Recalculate(context.Background())
	assert.NoError(t, err)
	f = rezipped(t, f, "")
	for i, text := range texts {
		for _, col := range []string{"A", "B", "C"} {
			assertCell(t, f, "Sheet1", col+strconv.Itoa(i+1), text)
		}
	}
}

func TestCompareNumbers(t *testing.T) {
	for _, c := range []struct {
		a, b float64
		want int
	}{{0.1 + 0.2, 0.3, 0}, {1, 1.00000000000001, -1}, {1, 1.000000000000001, 0}, {2, 1, 1}, {-1, 1, -1}, {0, 1e-300, -1}, {1e300, 1e300 * (1 + 1e-15), 0},
		{999999999999999, 1000000000000000, -1}, {123456789012345.6, 123456789012345.7, 0}, {0, 0, 0}} {
		assert.Equal(t, c.want, compareNumbers(c.a, c.b), "%v %v", c.a, c.b)
		assert.Equal(t, -c.want, compareNumbers(c.b, c.a), "%v %v", c.b, c.a)
	}
}

// The quick answer is the one the texts of 15 digits give.
func FuzzCompareNumbers(f *testing.F) {
	f.Add(0.3, uint16(1))
	f.Add(1e-300, uint16(40))
	f.Add(123456789012345.0, uint16(9))
	f.Fuzz(func(t *testing.T, a float64, steps uint16) {
		if math.IsNaN(a) || math.IsInf(a, 0) {
			return
		}
		b := a
		for range steps % 100 {
			b = math.Nextafter(b, math.Inf(1))
		}
		if math.IsInf(b, 0) {
			return
		}
		if same := numberText(a) == numberText(b); same && compareNumbers(a, b) != 0 {
			t.Fatalf("%v and %v", a, b)
		}
	})
}

// A file that cannot be written leaves the one there as it was.
func TestSaveKeepsTheFileThere(t *testing.T) {
	folder := t.TempDir()
	name := filepath.Join(folder, "book.xlsx")
	f := NewFile()
	assert.NoError(t, f.SetCellValue("Sheet1", "A1", "before"))
	assert.NoError(t, f.SaveAs(name))
	before, err := os.ReadFile(name)
	assert.NoError(t, err)

	f.ZipWriter = func(io.Writer) ZipWriter { return &brokenZip{} }
	assert.Error(t, f.SaveAs(name))
	after, err := os.ReadFile(name)
	assert.NoError(t, err)
	assert.Equal(t, before, after)
	assert.Equal(t, ErrWorkbookFileFormat, f.SaveAs(filepath.Join(folder, "book.txt")))
	assert.Equal(t, name, f.Path, "the name of a file not saved is not taken")

	f = NewFile()
	assert.NoError(t, os.Chmod(name, 0o600))
	link := filepath.Join(folder, "link.xlsx")
	if os.Symlink(name, link) == nil {
		assert.NoError(t, f.SaveAs(link))
		at, err := os.Lstat(link)
		assert.NoError(t, err)
		assert.NotZero(t, at.Mode()&os.ModeSymlink, "a link stays one")
	}
	assert.NoError(t, f.SaveAs(name))
	at, err := os.Stat(name)
	assert.NoError(t, err)
	if at.Mode().Perm() != 0o666 { // Windows has no others
		assert.Equal(t, os.FileMode(0o600), at.Mode().Perm())
	}
	entries, err := os.ReadDir(folder)
	assert.NoError(t, err)
	for _, e := range entries {
		assert.NotContains(t, e.Name(), ".tmp")
	}
	assert.Error(t, f.SaveAs(filepath.Join(folder, "none", "book.xlsx")))
}

type brokenZip struct{}

func (*brokenZip) Create(string) (io.Writer, error) { return nil, io.ErrShortWrite }
func (*brokenZip) AddFS(fs.FS) error                { return nil }
func (*brokenZip) Close() error                     { return nil }

// decodedBoth reads a worksheet the quick way and with encoding/xml alone.
func decodedBoth(t *testing.T, data []byte) {
	t.Helper()
	f := NewFile()
	slow := new(xlsxWorksheet)
	quick, errQuick := f.decodeSheet(data)
	errSlow := f.xmlNewDecoder(bytes.NewReader(namespaceStrictToTransitional(data))).Decode(slow)
	if errSlow == io.EOF {
		errSlow = nil
	}
	assert.Equal(t, errSlow == nil, errQuick == nil, "%v %v", errSlow, errQuick)
	if errSlow == nil {
		assert.Equal(t, slow, quick)
	}
}

const sheetAround = `<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:x14ac="urn:x"><dimension ref="A1"/><sheetData>`

// The quick reader of the rows gives what encoding/xml gives, for what is
// written well and for what is not.
func TestSheetsReadTheSame(t *testing.T) {
	quick := 0
	names, err := filepath.Glob(filepath.Join("test", "*.xls*"))
	assert.NoError(t, err)
	for _, name := range names {
		if info, err := os.Stat(name); err != nil || info.Size() > 200_000 {
			continue
		}
		f, err := OpenFile(name)
		if err != nil {
			continue
		}
		f.Pkg.Range(func(k, v any) bool {
			if path, _ := k.(string); strings.HasPrefix(path, "xl/worksheets/sheet") {
				decodedBoth(t, v.([]byte))
				if _, body, _, ok := cutRows(v.([]byte)); ok {
					if _, ok = readRows(body, ""); ok {
						quick++
					}
				}
			}
			return true
		})
		assert.NoError(t, f.Close())
	}
	assert.Greater(t, quick, 10, "the quick way is taken")
	for _, rows := range oddRows {
		decodedBoth(t, []byte(sheetAround+rows+"</sheetData><mergeCells/></worksheet>"))
	}
	for _, whole := range []string{
		"", "x", "<worksheet>", "<worksheet><sheetData></worksheet>", "<worksheet><sheetData></sheetData></sheetData></worksheet>",
		"<worksheet><other><sheetData><row/></sheetData></other></worksheet>", "<worksheet><!-- <sheetData> --><sheetData><row/></sheetData></worksheet>",
		"<worksheet><sheetData><row r=\"1\"/></sheetData><sheetData><row r=\"2\"/></sheetData></worksheet>",
		"<?xml version=\"1.0\" encoding=\"ISO-8859-1\"?><worksheet><sheetData><row r=\"1\"/></sheetData></worksheet>",
		"<x:worksheet xmlns:x=\"urn\"><x:sheetData><x:row r=\"1\"/></x:sheetData></x:worksheet>", "<worksheet><sheetData><row r=\"1\"/></sheetData><unclosed>",
	} {
		decodedBoth(t, []byte(whole))
	}
}

var oddRows = []string{
	``, ` `, `<row/>`, `<row r="1"></row>`, `<row r="1"/><row r="3" ht="12.5" customHeight="1" hidden="true" spans="1:2" x14ac:dyDescent="0.25" outlineLevel="7"/>`,
	`<row r="x"/>`, `<row r=""/>`, `<row r=" 1 "/>`, `<row r="1" outlineLevel="256"/>`, `<row r='1'/>`, `<row r = "1"/>`, `<row r="1"r="2"/>`, `<rows r="1"/>`, `<row r="1"><c r="A1"/></row >`,
	`<row r="1"><c r="A1" s="1" t="s"><v>0</v></c><c r="B1"><f>A1&amp;"&lt;&#10;&#x41;"</f><v/></c><c/><c></c></row>`, `<row><c><v>a</v><v>b</v></c></row>`, `<row><c><f>1</f><f>2</f></c></row>`,
	`<row><c t="inlineStr"><is><t xml:space="preserve"> a </t></is></c><c><is><r><t>x</t></r></is></c></row>`, `<row><c><is><t>a</t></is></c><c><is></is></c><c><is/></c></row>`, `<row><c><is><t space="x">a</t></is></c></row>`,
	`<row><c xml:space="preserve" cm="1" vm="2" ph="1"><v xml:space="preserve"> 1</v></c></row>`, `<row><c cm="-1"/></row>`, `<row><c><v>&nope;</v></c></row>`, `<row><c><v>&#1;</v></c></row>`, `<row><c><v>&#xD800;</v></c></row>`, `<row><c><v>&#13;a</v></c></row>`,
	"<row><c><v>a\r\nb</v></c></row>", "<row><c><v>a\x01</v></c></row>", "<row><c><v>\xff</v></c></row>", "<row><c><v>\uffff</v></c></row>", `<row><c><v>]]></v></c></row>`, `<row><c><v><![CDATA[a<b]]></v></c></row>`, `<row><!-- c --><c/></row>`,
	`<row>text<c/></row>`, `<row><c>text<v>1</v></c></row>`, `<row><c><v>1<b/>2</v></c></row>`, `<row><c><extLst><ext/></extLst></c></row>`, `<row xmlns="urn:y"><c/></row>`, `<row><c r="A&amp;1"/></row>`, `<row><c r="A<1"/></row>`,
	`<row><c><f t="shared" ref="A1:A2" si="0" ca="1">B1</f></c><c><f t="shared" si="0"/></c><c><f t="dataTable" dt2D="1" dtr="0" r1="A1" r2="B1" del1="0" del2="1" bx="1" aca="1"></f></c></row>`, `<row><c><v>1</v></row></c>`, `<row><c`, `<row r="1`, `<row><c><v>1`, `<row a:b:c="1"/>`, `<row :r="1"/>`, `<row 1r="1"/>`, `<row s="1" s="2"/>`,
}

// Any text between the rows' brackets is read as encoding/xml reads it.
func FuzzReadRows(f *testing.F) {
	for _, rows := range oddRows {
		f.Add(rows)
	}
	f.Fuzz(func(t *testing.T, rows string) {
		decodedBoth(t, []byte(sheetAround+rows+"</sheetData></worksheet>"))
	})
}

func TestPlainCell(t *testing.T) {
	for _, name := range []string{"A1", "ZZ99", "XFD1048576", "XFE1", "A1048577", "A0", "A01", "a1", "$A$1", "A", "1", "", "AAAA1", "A99999999", "A1B", "É1", "A+1", "A-1", "XFD0"} {
		split, row, err := SplitCellName(name)
		col := -1
		if err == nil && row <= TotalRows {
			col, err = ColumnNameToNumber(split)
		} else {
			row = -1
		}
		gotCol, gotRow, gotErr := CellNameToCoordinates(name)
		assert.Equal(t, []int{col, row}, []int{gotCol, gotRow}, name)
		assert.Equal(t, err == nil && row > 0, gotErr == nil, name)
	}
}
