package spreadsheets

import (
	"archive/zip"
	"bytes"
	"context"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"regexp"
	"runtime/debug"
	"strings"
	"testing"
	"time"

	"github.com/stretchr/testify/assert"
)

// openParts are the parts of a small workbook, each with something in it.
var openParts = []struct{ name, content string }{
	{"xl/worksheets/sheet1.xml", `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:C3"/><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2"/></sheetView></sheetViews><cols><col min="1" max="3" width="9" customWidth="1"/></cols><sheetData><row r="1" ht="20"><c r="A1" t="s"><v>0</v></c><c r="B1" s="1"><v>46385.5</v></c><c r="C1" t="b"><v>1</v></c></row><row r="2"><c r="A2"><f t="shared" ref="A2:A3" si="0">B1*2</f><v>1</v></c><c r="B2"><f t="array" ref="B2:B3">C1:C2+1</f><v>2</v></c><c r="C2" t="inlineStr"><is><t>x</t></is></c></row><row r="3"><c r="A3"><f t="shared" si="0"/></c><c r="B3"/><c r="C3" t="e"><v>#N/A</v></c></row></sheetData><autoFilter ref="A1:C3"/><mergeCells count="1"><mergeCell ref="E1:F2"/></mergeCells><conditionalFormatting sqref="A1:A3"><cfRule type="expression" priority="1"><formula>A1&gt;1</formula></cfRule></conditionalFormatting><dataValidations count="1"><dataValidation type="list" sqref="C1"><formula1>"a,b"</formula1></dataValidation></dataValidations></worksheet>`},
	{"xl/sharedStrings.xml", `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="2" uniqueCount="2"><si><t>one</t></si><si><r><rPr><b/></rPr><t xml:space="preserve">two </t></r></si></sst>`},
	{"xl/workbook.xml", `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><workbookPr date1904="0"/><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets><definedNames><definedName name="rate" localSheetId="0">Sheet1!$B$1</definedName></definedNames></workbook>`},
	{"xl/styles.xml", `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="170" formatCode="dd/mm/yyyy;[Red]-0.0"/></numFmts><fonts count="1"><font><sz val="11"/></font></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="170" applyNumberFormat="1"/></cellXfs></styleSheet>`},
	{"xl/_rels/workbook.xml.rels", `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>`},
	{"[Content_Types].xml", `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/></Types>`},
	{"_rels/.rels", `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`},
}

// FuzzOpen opens a workbook one part of which is anything, then reads it,
// calculates it, changes it and saves it: errors are fine, a panic is not.
func FuzzOpen(f *testing.F) {
	for i, part := range openParts {
		f.Add(uint8(i), []byte(part.content))
	}
	f.Add(uint8(255), []byte("PK\x03\x04"))
	f.Fuzz(func(t *testing.T, which uint8, content []byte) {
		if len(content) <= 1<<14 {
			openWith(t, int(which), content)
		}
	})
}

// TestOpenBroken breaks the workbook one thing at a time: each value of an
// attribute, each text, each element taken out.
func TestOpenBroken(t *testing.T) {
	nothingLeft(t)
	attribute, text := regexp.MustCompile(`="([^"]*)"`), regexp.MustCompile(`>([^<>]+)<`)
	element := regexp.MustCompile(`<[^/?][^>]*/>|<[a-zA-Z:0-9]+[^>/]*>[^<]*</[^>]+>`)
	broken := 0
	for i, part := range openParts {
		try := func(from, to int, with string) {
			content := part.content[:from] + with + part.content[to:]
			defer func() {
				if r := recover(); r != nil {
					t.Errorf("%s: %q in place of %q: %v\n%s", part.name, with, part.content[from:to], r, debug.Stack())
				}
			}()
			openWith(t, i, []byte(content))
			broken++
		}
		for _, at := range append(attribute.FindAllStringSubmatchIndex(part.content, -1), text.FindAllStringSubmatchIndex(part.content, -1)...) {
			for _, with := range []string{"", "-1", "0", "99999999999999999999", "70000", "x", "A0", "A1:", "B9:A1", "XFD1048577", "1e999", "$"} {
				try(at[2], at[3], with)
			}
		}
		for _, at := range element.FindAllStringIndex(part.content, -1) {
			try(at[0], at[1], "")
			try(at[1], at[1], part.content[at[0]:at[1]])
		}
	}
	assert.Greater(t, broken, 1000)
}

// TestOpenBrokenRich is TestOpenBroken of a workbook with what a worksheet
// may have besides cells: each attribute of each kind of element once.
func TestOpenBrokenRich(t *testing.T) {
	nothingLeft(t)
	x := NewFile()
	assert.NoError(t, x.SetSheetRow("Sheet1", "A1", &[]any{"name", "price", "date"}))
	for row := 2; row < 5; row++ {
		assert.NoError(t, x.SetSheetRow("Sheet1", fmt.Sprintf("A%d", row), &[]any{"x", row, time.Now()}))
	}
	assert.NoError(t, x.AddTable("Sheet1", &Table{Range: "A1:C4", Name: "prices"}))
	assert.NoError(t, x.AddComment("Sheet1", Comment{Cell: "A2", Author: "a", Text: "note"}))
	assert.NoError(t, x.AddPicture("Sheet1", "H1", filepath.Join("test", "images", "excel.png"), nil))
	assert.NoError(t, x.AddChart("Sheet1", "J1", &Chart{Type: Col, Series: []ChartSeries{{Name: "Sheet1!$B$1", Categories: "Sheet1!$A$2:$A$4", Values: "Sheet1!$B$2:$B$4"}}}))
	assert.NoError(t, x.SetCellHyperLink("Sheet1", "A3", "https://example.com", "External"))
	assert.NoError(t, x.SetPanes("Sheet1", &Panes{Freeze: true, YSplit: 1, TopLeftCell: "A2", ActivePane: "bottomLeft"}))
	assert.NoError(t, x.AddPivotTable(&PivotTableOptions{DataRange: "Sheet1!A1:C4", PivotTableRange: "Sheet1!M1:P9", Rows: []PivotTableField{{Data: "name", SelectedItems: []string{"x"}}}, Data: []PivotTableField{{Data: "price", ShowValuesAs: PivotTableShowValuesAs{Type: PivotTableShowValuesAsPercentOf, BaseField: "name", BaseItem: "x"}}}}))
	style, err := x.NewStyle(&Style{Font: &Font{Bold: true, Color: "FF0000"}, Fill: Fill{Type: "pattern", Pattern: 1, Color: []string{"00FF00"}}, Border: []Border{{Type: "left", Style: 1, Color: "0000FF"}}})
	assert.NoError(t, err)
	assert.NoError(t, x.SetCellStyle("Sheet1", "B1", "B2", style))
	buf, err := x.WriteToBuffer()
	assert.NoError(t, err)
	archive, err := zip.NewReader(bytes.NewReader(buf.Bytes()), int64(buf.Len()))
	assert.NoError(t, err)
	names, parts := []string{}, map[string][]byte{}
	for _, file := range archive.File {
		r, err := file.Open()
		assert.NoError(t, err)
		names = append(names, file.Name)
		parts[file.Name], err = io.ReadAll(r)
		assert.NoError(t, err)
		_ = r.Close()
	}
	element, attribute := regexp.MustCompile(`<([a-zA-Z:0-9]+)([^>]*)>`), regexp.MustCompile(`([a-zA-Z:0-9]+)="([^"]*)"`)
	broken := 0
	for _, name := range names {
		part, seen := string(parts[name]), map[string]bool{}
		if !strings.HasSuffix(name, ".xml") && !strings.HasSuffix(name, ".rels") && !strings.HasSuffix(name, ".vml") {
			continue
		}
		try := func(what, content string) {
			defer func() {
				if r := recover(); r != nil {
					t.Errorf("%s: %s: %v\n%s", name, what, r, debug.Stack())
				}
			}()
			var book bytes.Buffer
			w := zip.NewWriter(&book)
			for _, other := range names {
				if other == name && content == "" { // the part is not there
					continue
				}
				p, _ := w.CreateHeader(&zip.FileHeader{Name: other}) // not compressed: there are thousands of them
				if other == name {
					_, _ = p.Write([]byte(content))
					continue
				}
				_, _ = p.Write(parts[other])
			}
			_ = w.Close()
			useBookWith(book.Bytes(), openOptions[broken%2])
			broken++
		}
		try("taken out", "")
		for _, e := range element.FindAllStringSubmatchIndex(part, -1) {
			tag := part[e[2]:e[3]]
			if !seen[tag] {
				seen[tag] = true
				try("without "+tag, strings.ReplaceAll(strings.ReplaceAll(part, "<"+tag+" ", "<none "), "</"+tag+">", "</none>"))
			}
			for _, a := range attribute.FindAllStringSubmatchIndex(part[e[4]:e[5]], -1) {
				of := tag + "." + part[e[4]+a[2]:e[4]+a[3]]
				if seen[of] || strings.Contains(of, "xmlns") {
					continue
				}
				seen[of] = true
				for _, with := range []string{"", "-1", "x", "99999999"} {
					try(of+"="+with, part[:e[4]+a[4]]+with+part[e[4]+a[5]:])
				}
			}
		}
	}
	assert.Greater(t, broken, 500)
}

// openWith opens a workbook with content as one of its parts, or as the
// whole file, and does with it what programs do.
func openWith(t *testing.T, which int, content []byte) {
	book := content // the file itself
	if which < len(openParts) {
		var buf bytes.Buffer
		archive := zip.NewWriter(&buf)
		for i, part := range openParts {
			w, err := archive.CreateHeader(&zip.FileHeader{Name: part.name})
			if err != nil {
				t.Fatal(err)
			}
			if i != which {
				_, _ = w.Write([]byte(part.content))
				continue
			}
			_, _ = w.Write(content)
		}
		_ = archive.Close()
		book = buf.Bytes()
	}
	useBook(book)
}

// useBook does with a file what programs do.
func useBook(book []byte) {
	for _, opts := range openOptions {
		useBookWith(book, opts)
	}
}

// openOptions are the ways a file is read: held, and through temporary files.
var openOptions = [2]Options{{UnzipSizeLimit: 1 << 22, UnzipXMLSizeLimit: 1 << 22}, {UnzipSizeLimit: 1 << 22, UnzipXMLSizeLimit: 64}}

func useBookWith(book []byte, opts Options) {
	x, err := OpenReader(bytes.NewReader(book), opts)
	if err != nil {
		return
	}
	defer func() { _ = x.Close() }()
	ctx, cancel := context.WithTimeout(context.Background(), time.Second)
	defer cancel()
	for _, sheet := range x.GetSheetList() {
		if rows, err := x.Rows(sheet); err == nil {
			for i := 0; i < 50 && rows.Next(); i++ {
				_, _ = rows.Columns()
			}
			_ = rows.Close()
		}
		_, _ = x.GetCellValue(sheet, "B1")
		_, _ = x.GetCellFormula(sheet, "A3")
		merged, _ := x.GetMergeCells(sheet)
		for _, m := range merged {
			_, _, _ = m.GetStartAxis(), m.GetEndAxis(), m.GetCellValue()
		}
		_, _ = x.GetConditionalFormats(sheet)
		_, _ = x.GetDataValidations(sheet)
		_, _ = x.SearchSheet(sheet, "two ")
		_, _ = x.GetComments(sheet)
		_, _ = x.GetTables(sheet)
		_, _ = x.GetPictures(sheet, "H1")
		_, _ = x.GetPictureCells(sheet)
		_, _ = x.GetPivotTables(sheet)
		_, _ = x.GetPanes(sheet)
		_, _ = x.GetSlicers(sheet)
		_, _ = x.GetFormControls(sheet)
		_, _ = x.GetSheetView(sheet, 0)
		_, _ = x.GetSheetProtection(sheet)
		_, _ = x.GetHeaderFooter(sheet)
		_, _ = x.GetPageMargins(sheet)
		_, _ = x.GetSheetDimension(sheet)
		_, _ = x.GetColOutlineLevel(sheet, "B")
		_, _ = x.GetColStyle(sheet, "B")
		if cols, err := x.Cols(sheet); err == nil {
			for i := 0; i < 5 && cols.Next(); i++ {
				_, _ = cols.Rows()
			}
		}
		_, _ = x.GetPageLayout(sheet)
		_, _ = x.GetSheetProps(sheet)
		_, _ = x.GetSheetVisible(sheet)
		_, _ = x.GetColWidth(sheet, "B")
		_, _ = x.GetRowHeight(sheet, 1)
		_, _ = x.GetCellRichText(sheet, "A1")
		_, _, _ = x.GetCellHyperLink(sheet, "A1")
		if style, err := x.GetCellStyle(sheet, "B1"); err == nil {
			_, _ = x.GetStyle(style)
		}
	}
	_, _ = x.GetDocProps()
	_, _ = x.GetAppProps()
	_, _ = x.GetCustomProps()
	_, _ = x.GetWorkbookProps()
	_, _ = x.GetCalcProps()
	_, _ = x.GetDefaultFont()
	_ = x.GetDefinedName()
	_, _ = x.Recalculate(ctx)
	for _, sheet := range x.GetSheetList() {
		_ = x.SetCellValue(sheet, "A2", 5)
		_ = x.SetColWidth(sheet, "B", "C", 20)
		_ = x.InsertRows(sheet, 2, 1)
		_ = x.InsertCols(sheet, "B", 1)
		_ = x.DuplicateRow(sheet, 1)
		_ = x.RemoveRow(sheet, 1)
		_ = x.RemoveCol(sheet, "A")
	}
	_, _ = x.WriteToBuffer()
}

// TestOpenBrokenEncrypted breaks a file with a password one byte at a time,
// where its parts say their sizes, and cuts it.
func TestOpenBrokenEncrypted(t *testing.T) {
	nothingLeft(t)
	x := NewFile()
	buf, err := x.WriteToBuffer()
	assert.NoError(t, err)
	standard, err := Encrypt(buf.Bytes(), &Options{Password: "password"})
	assert.NoError(t, err)
	agile, err := os.ReadFile(filepath.Join("test", "encryptSHA1.xlsx"))
	assert.NoError(t, err)
	quick := bytes.Replace(agile, []byte(`spinCount="100000"`), []byte(`spinCount="000001"`), 1) // each try would take a tenth of a second
	assert.NotEqual(t, agile, quick)
	for name, book := range map[string][]byte{"standard": standard, "agile": quick} {
		open := func(what string, content []byte) {
			defer func() {
				if r := recover(); r != nil {
					t.Errorf("%s, %s: %v\n%s", name, what, r, debug.Stack())
				}
			}()
			if x, err := OpenReader(bytes.NewReader(content), Options{Password: "password"}); err == nil {
				_ = x.Close()
			}
		}
		info := []int{0, 24, 48, 68} // the header, and what the file says of its parts
		for _, mark := range []string{"R\x00o\x00o\x00t\x00", "E\x00n\x00c\x00r\x00y\x00p\x00t\x00i\x00o\x00n\x00I\x00", "E\x00n\x00c\x00r\x00y\x00p\x00t\x00e\x00d\x00P\x00", "\x03\x00\x02\x00\x24\x00", "\x04\x00\x04\x00\x40\x00"} {
			if at := bytes.Index(book, []byte(mark)); at >= 0 {
				for i := 0; i < 256; i += 8 {
					info = append(info, at+i)
				}
			}
		}
		for _, at := range info {
			for _, with := range [][]byte{{0, 0, 0, 0}, {255, 255, 255, 255 - byte(at&64)<<1}} {
				if at+4 > len(book) {
					continue
				}
				content := append([]byte(nil), book...)
				copy(content[at:], with)
				open(fmt.Sprintf("byte %d = %v", at, with), content)
			}
		}
		for size := 0; size < len(book); size += max(len(book)/20, 1) {
			open(fmt.Sprintf("cut at %d", size), book[:size])
		}
		for _, change := range [][2]string{{`spinCount="000001"`, `spinCount="-00001"`}, {`spinCount="000001"`, `spinCount="99999999999999"`}, {`keyBits="`, `keyBits="9`}, {`blockSize="16"`, `blockSize="00"`}, {`saltValue="`, `saltValue="=`}, {`hashAlgorithm="SHA1"`, `hashAlgorithm="NONE"`}, {`<keyEncryptor `, `<keyEncrypto_ `}} {
			from, to := change[0], change[1]
			if content := bytes.Replace(book, []byte(from), []byte(to), -1); !bytes.Equal(content, book) {
				open(to, content)
			}
		}
	}
}

// What a small file may ask for ends soon, within bounds.
func TestAskedTooMuch(t *testing.T) {
	x := NewFile()
	assert.NoError(t, x.SetSheetRow("Sheet1", "A1", &[]int{1, 1}))
	for row := 2; row <= 60; row++ { // each row holds twice the one above
		for _, col := range []string{"A", "B"} {
			assert.NoError(t, x.SetCellFormula("Sheet1", fmt.Sprintf("%s%d", col, row), fmt.Sprintf("A%d:B%d", row-1, row-1)))
		}
	}
	for cell, formula := range map[string]string{
		"D1": "XLOOKUP(A60:B60,A60:B60,A60:B60)", "D2": "SUM(A60:B60)", "D3": "MUNIT(3000)", "D4": "MUNIT(1E+18)", "D5": "MUNIT(0)",
		"D6": `BASE(1,2,2000000000)`, "D7": `REPT("a",2000000000)`, "D8": `SUBSTITUTE(REPT("a",32000),"a",REPT("b",32000))`, "D9": `FIXED(1,2000000000)`,
	} {
		assert.NoError(t, x.SetCellFormula("Sheet1", cell, formula))
	}
	ctx, cancel := context.WithTimeout(context.Background(), 10*time.Second)
	defer cancel()
	_, err := x.CheckFormulas(ctx)
	assert.NoError(t, err)
	for _, cell := range []string{"D3", "D4", "D5", "D6", "D7", "D8", "D9"} {
		_, err := x.CalcCellValue("Sheet1", cell)
		assert.Error(t, err, cell)
	}
	_, err = OpenReader(bytes.NewReader(nil), Options{UnzipSizeLimit: -1})
	assert.Error(t, err)
}

// nothingLeft: when the test is over, no temporary file is.
func nothingLeft(t *testing.T) {
	dir := t.TempDir()
	t.Setenv("TMPDIR", dir)
	t.Setenv("TMP", dir)
	t.Cleanup(func() {
		left, err := os.ReadDir(dir)
		assert.NoError(t, err)
		assert.Empty(t, len(left), "temporary files left")
	})
}

// A file that does not open leaves no temporary file, nor do two parts of
// one name.
func TestOpenLeavesNoTemporaryFile(t *testing.T) {
	nothingLeft(t)
	var b bytes.Buffer
	w := zip.NewWriter(&b)
	for _, part := range [][2]string{{"xl/worksheets/sheet1.xml", strings.Repeat("<a/>", 100)}, {"xl/worksheets/sheet1.xml", strings.Repeat("<b/>", 100)}, {"xl/calcChain.xml", "<broken"}} {
		p, err := w.Create(part[0])
		assert.NoError(t, err)
		_, err = p.Write([]byte(part[1]))
		assert.NoError(t, err)
	}
	assert.NoError(t, w.Close())
	_, err := OpenReader(bytes.NewReader(b.Bytes()), Options{UnzipSizeLimit: 1 << 22, UnzipXMLSizeLimit: 64})
	assert.Error(t, err)
}
