package spreadsheets

import (
	"archive/zip"
	"bytes"
	"context"
	"image"
	"image/png"
	"io"
	"strings"
	"sync"
	"testing"

	"github.com/stretchr/testify/assert"
)

// rezipped is the file saved, with a text of a part changed, opened again: a
// file as another program writes it.
func rezipped(t *testing.T, f *File, part string, pairs ...string) *File {
	t.Helper()
	saved, err := f.WriteToBuffer()
	assert.NoError(t, err)
	in, err := zip.NewReader(bytes.NewReader(saved.Bytes()), int64(saved.Len()))
	assert.NoError(t, err)
	var out bytes.Buffer
	w := zip.NewWriter(&out)
	for _, file := range in.File {
		r, err := file.Open()
		assert.NoError(t, err)
		content, err := io.ReadAll(r)
		assert.NoError(t, err)
		if file.Name == part {
			changed := strings.NewReplacer(pairs...).Replace(string(content))
			assert.NotEqual(t, string(content), changed, part)
			content = []byte(changed)
		}
		to, err := w.Create(file.Name)
		assert.NoError(t, err)
		_, err = to.Write(content)
		assert.NoError(t, err)
	}
	assert.NoError(t, w.Close())
	opened, err := OpenReader(bytes.NewReader(out.Bytes()))
	assert.NoError(t, err)
	return opened
}

// onePixel is a picture.
var onePixel = func() []byte {
	var b bytes.Buffer
	_ = png.Encode(&b, image.NewRGBA(image.Rect(0, 0, 1, 1)))
	return b.Bytes()
}()

func partsWith(f *File, text string) (names []string) {
	f.Pkg.Range(func(k, v any) bool {
		if content, ok := v.([]byte); ok && strings.Contains(string(content), text) {
			names = append(names, k.(string))
		}
		return true
	})
	return names
}

func assertCell(t *testing.T, f *File, sheet, cell, want string) {
	t.Helper()
	got, err := f.GetCellValue(sheet, cell)
	assert.NoError(t, err)
	assert.Equal(t, want, got, sheet+"!"+cell)
}

// Excel numbers its sheets as they were made, their parts as they are.
func TestSheetsWithOtherNumbers(t *testing.T) {
	two := func(first, second string) *File {
		f := NewFile()
		_, err := f.NewSheet("Two")
		assert.NoError(t, err)
		assert.NoError(t, f.SetCellValue("Sheet1", "A1", "one"))
		assert.NoError(t, f.SetCellValue("Two", "A1", "precious"))
		assert.NoError(t, f.SetCellHyperLink("Sheet1", "A1", "https://a.example", "External"))
		return rezipped(t, f, "xl/workbook.xml", `sheetId="1"`, `sheetId="`+first+`"`, `sheetId="2"`, `sheetId="`+second+`"`)
	}
	// a new sheet does not take the part of another
	f := two("1", "0")
	_, err := f.NewSheet("New")
	assert.NoError(t, err)
	assert.NoError(t, f.SetCellValue("New", "A1", "new"))
	f = rezipped(t, f, "")
	assertCell(t, f, "Two", "A1", "precious")
	assertCell(t, f, "New", "A1", "new")
	// a copy goes where the sheet is, with its links
	f = two("7", "8")
	assert.NoError(t, f.CopySheet(0, 1))
	to, err := f.NewSheet("Copy")
	assert.NoError(t, err)
	assert.NoError(t, f.CopySheet(0, to))
	f = rezipped(t, f, "")
	for _, sheet := range f.GetSheetList() {
		assertCell(t, f, sheet, "A1", "one")
		ok, link, err := f.GetCellHyperLink(sheet, "A1")
		assert.NoError(t, err)
		assert.True(t, ok)
		assert.Equal(t, "https://a.example", link)
	}
}

// A copy does not ask for the comments and the drawings it has not.
func TestCopySheetAsksForNothingMissing(t *testing.T) {
	f := NewFile()
	assert.NoError(t, f.AddComment("Sheet1", Comment{Cell: "A1", Text: "said"}))
	to, err := f.NewSheet("Copy")
	assert.NoError(t, err)
	assert.NoError(t, f.CopySheet(0, to))
	_, err = f.WriteToBuffer()
	assert.NoError(t, err)
	copied, _ := f.Pkg.Load("xl/worksheets/sheet2.xml")
	assert.NotContains(t, string(copied.([]byte)), "legacyDrawing")
	assert.NoError(t, f.AddChartSheet("Chart", &Chart{Type: Col, Series: []ChartSeries{{Values: "Sheet1!$A$1:$A$2"}}}))
	assert.Error(t, f.CopySheet(0, 2))
}

func TestDeleteSheetTakesAllOfIt(t *testing.T) {
	f := NewFile()
	_, err := f.NewSheet("S")
	assert.NoError(t, err)
	assert.NoError(t, f.SetSheetRow("S", "A1", &[]any{"SECRET", "b"}))
	assert.NoError(t, f.SetSheetRow("S", "A2", &[]any{"x", 1}))
	assert.NoError(t, f.AddTable("S", &Table{Range: "A1:B2", Name: "T"}))
	assert.NoError(t, f.AddComment("S", Comment{Cell: "A1", Text: "COMMENTED"}))
	chart := &Chart{Type: Col, Series: []ChartSeries{{Values: "S!$B$2:$B$3"}}, Title: ChartTitle{Paragraph: []RichTextRun{{Text: "CHARTED"}}}}
	assert.NoError(t, f.AddChart("S", "D1", chart))
	chart.Title.Paragraph[0].Text = "STAYS"
	assert.NoError(t, f.AddChart("Sheet1", "D1", chart))
	assert.NoError(t, f.SetCellFormula("Sheet1", "A1", "SUM(S!B2:B3)+B1"))
	assert.NoError(t, f.SetDefinedName(&DefinedName{Name: "N", RefersTo: "S!$B$2"}))
	assert.NoError(t, f.DeleteSheet("s"))
	f = rezipped(t, f, "")
	for _, gone := range []string{"COMMENTED", "CHARTED", "S!"} {
		assert.Empty(t, partsWith(f, gone), gone)
	}
	assert.Empty(t, partsWith(f, "SECRET"))
	assert.Len(t, partsWith(f, "STAYS"), 1)
	assertFormula(t, f, "A1", "SUM(#REF!)+B1")
	assert.Equal(t, "#REF!", f.GetDefinedName()[0].RefersTo)
	assert.Empty(t, partsWith(f, "/xl/tables/table1.xml"))
}

func TestSetSheetNameTakenOrMissing(t *testing.T) {
	f := NewFile()
	_, err := f.NewSheet("B")
	assert.NoError(t, err)
	assert.NoError(t, f.SetCellValue("B", "A1", 7))
	assert.NoError(t, f.SetCellFormula("Sheet1", "A1", "B!A1"))
	assert.Equal(t, ErrExistsSheet, f.SetSheetName("Sheet1", "b"))
	assert.Equal(t, ErrSheetNotExist{"C"}, f.SetSheetName("C", "D"))
	assert.Equal(t, []string{"Sheet1", "B"}, f.GetSheetList())
	assert.NoError(t, f.SetSheetName("b", "New one")) // letters of the other case
	assert.Equal(t, []string{"Sheet1", "New one"}, f.GetSheetList())
	assertFormula(t, f, "A1", "'New one'!A1")
	got, err := f.CalcCellValue("Sheet1", "A1")
	assert.NoError(t, err)
	assert.Equal(t, "7", got)
}

// The formulas that are not in cells follow a sheet renamed and rows put in.
func TestFormulasOutsideCells(t *testing.T) {
	f := NewFile()
	_, err := f.NewSheet("B")
	assert.NoError(t, err)
	assert.NoError(t, f.AddFormControl("B", FormControl{Cell: "A1", Type: FormControlCheckBox, Text: "x"}))
	assert.NoError(t, f.AddFormControl("B", FormControl{Cell: "C1", Type: FormControlSpinButton, MinVal: 1, MaxVal: 9, CurrentVal: 2, CellLink: "D5"}))
	assert.NoError(t, f.SetSheetRow("B", "H1", &[]any{"a", "b"}))
	assert.NoError(t, f.AddTable("B", &Table{Range: "H1:I2", Name: "T"}))
	table, _ := f.Pkg.Load("xl/tables/table1.xml")
	f.Pkg.Store("xl/tables/table1.xml", []byte(strings.Replace(string(table.([]byte)), `name="b"></tableColumn>`, `name="b"><calculatedColumnFormula>Sheet1!$C$9*T[a]&amp;"&lt;"</calculatedColumnFormula></tableColumn>`, 1)))
	for i := range f.VMLDrawing["xl/drawings/vmlDrawing1.vml"].Shape {
		shape := &f.VMLDrawing["xl/drawings/vmlDrawing1.vml"].Shape[i]
		shape.Val = strings.ReplaceAll(shape.Val, "<x:FmlaLink>D5<", "<x:FmlaLink>Sheet1!$C$9<")
	}
	rule := "Sheet1!$C$9>1"
	assert.NoError(t, f.SetConditionalFormat("B", "A1:A9", []ConditionalFormatOptions{{Type: "formula", Criteria: rule}}))
	assert.NoError(t, f.AddShape("B", &Shape{Cell: "E5", Type: "rect"}))
	assert.NoError(t, f.SetSheetName("Sheet1", "My data"))
	assert.NoError(t, f.InsertRows("My data", 2, 1))
	_, err = f.WriteToBuffer()
	assert.NoError(t, err)
	assert.Empty(t, partsWith(f, "Sheet1!"))
	assert.ElementsMatch(t, []string{"xl/tables/table1.xml", "xl/drawings/vmlDrawing1.vml"}, partsWith(f, "'My data'!$C$10"))
	assert.Equal(t, []string{"xl/worksheets/sheet2.xml"}, partsWith(f, "&#39;My data&#39;!$C$10&gt;1"))
	table, _ = f.Pkg.Load("xl/tables/table1.xml")
	assert.Contains(t, string(table.([]byte)), `'My data'!$C$10*T[a]&amp;"&lt;"<`, "written as XML once")
}

// The formula of a rule is as for its first cell, that may be taken out.
func TestRulesFollowTheirCells(t *testing.T) {
	f := NewFile()
	assert.NoError(t, f.SetConditionalFormat("Sheet1", "A5:B9", []ConditionalFormatOptions{{Type: "formula", Criteria: "$A5>$D$1+$D$20"}}))
	list := NewDataValidation(true)
	list.Sqref = "C5:C9"
	assert.NoError(t, list.SetRange("A5", "$D$20", DataValidationTypeWhole, DataValidationOperatorBetween))
	assert.NoError(t, f.AddDataValidation("Sheet1", list))
	ws, err := f.workSheetReader("Sheet1")
	assert.NoError(t, err)
	ws.ExtLst = &xlsxExtLst{Ext: `<ext><x14:conditionalFormatting><x14:cfRule><xm:f>A5&gt;Sheet1!$D$20</xm:f></x14:cfRule><xm:sqref>A5:A9</xm:sqref></x14:conditionalFormatting>` +
		`<x14:sparkline><xm:f>Sheet1!A5:D5</xm:f><xm:sqref>E5</xm:sqref></x14:sparkline></ext>`}
	check := func(place, rule, lists, first, ext string) {
		t.Helper()
		formats, err := f.GetConditionalFormats("Sheet1")
		assert.NoError(t, err)
		if assert.Contains(t, formats, place) {
			assert.Equal(t, rule, formats[place][0].Criteria)
		}
		all, err := f.GetDataValidations("Sheet1")
		assert.NoError(t, err)
		assert.Equal(t, lists, all[0].Sqref)
		assert.Equal(t, first, all[0].Formula1)
		assert.Equal(t, ext, ws.ExtLst.Ext)
	}
	assert.NoError(t, f.InsertRows("Sheet1", 2, 1))
	check("A6:B10", "$A6>$D$1+$D$21", "C6:C10", "A6", `<ext><x14:conditionalFormatting><x14:cfRule><xm:f>A6&gt;Sheet1!$D$21</xm:f></x14:cfRule><xm:sqref>A6:A10</xm:sqref></x14:conditionalFormatting>`+
		`<x14:sparkline><xm:f>Sheet1!A6:D6</xm:f><xm:sqref>E6</xm:sqref></x14:sparkline></ext>`)
	assert.NoError(t, f.RemoveRow("Sheet1", 6)) // the first of the rule
	check("A6:B9", "$A6>$D$1+$D$20", "C6:C9", "A6", `<ext><x14:conditionalFormatting><x14:cfRule><xm:f>A6&gt;Sheet1!$D$20</xm:f></x14:cfRule><xm:sqref>A6:A9</xm:sqref></x14:conditionalFormatting></ext>`)
}

func TestPictureLinksFollow(t *testing.T) {
	f := NewFile()
	link, kind := "#Sheet1!D8", "Location"
	assert.NoError(t, f.AddPictureFromBytes("Sheet1", "A1", &Picture{Extension: ".png", File: onePixel, Format: &GraphicOptions{Hyperlink: link, HyperlinkType: kind}}))
	assert.NoError(t, f.SetSheetName("Sheet1", "New"))
	rels, err := f.relsReader("xl/drawings/_rels/drawing1.xml.rels")
	assert.NoError(t, err)
	assert.Contains(t, rels.Relationships[0].Target+rels.Relationships[1].Target, "#New!D8")
	assert.Equal(t, `<worksheetSource ref="A1:B2" sheet="Sheet1" r:id="rId1"/>`, string(renameCacheSource([]byte(`<worksheetSource ref="A1:B2" sheet="Sheet1" r:id="rId1"/>`), "Sheet1", "New")))
	assert.Equal(t, `<worksheetSource ref="A1:B2" sheet="New"/>`, string(renameCacheSource([]byte(`<worksheetSource ref="A1:B2" sheet="Sheet1"/>`), "Sheet1", "New")))
}

// A table stays when a row above it is taken out, and goes with its heads.
func TestTableAndRowsTakenOut(t *testing.T) {
	for _, c := range []struct {
		at    string
		row   int
		after string
	}{{"A3:B6", 1, "A2:B5"}, {"C5:D9", 3, "C4:D8"}, {"C5:D9", 5, ""}, {"A3:B6", 3, ""}, {"A3:B6", 4, "A3:B5"}, {"A3:B6", 7, "A3:B6"}} {
		f := NewFile()
		assert.NoError(t, f.AddTable("Sheet1", &Table{Range: c.at, Name: "T"}))
		assert.NoError(t, f.RemoveRow("Sheet1", c.row))
		tables, err := f.GetTables("Sheet1")
		assert.NoError(t, err)
		if c.after == "" {
			assert.Empty(t, tables, c.at)
			continue
		}
		if assert.Len(t, tables, 1, c.at) {
			assert.Equal(t, c.after, tables[0].Range)
		}
	}
	_, err := NewFile().Recalculate(context.Background())
	assert.NoError(t, err)
}

// Breaks between pages, ranges free to write in and errors not to be shown
// go with their cells.
func TestPlacesFollowTheirCells(t *testing.T) {
	f := NewFile()
	for _, cell := range []string{"A5", "A9", "D1"} {
		assert.NoError(t, f.InsertPageBreak("Sheet1", cell))
	}
	assert.NoError(t, f.AddIgnoredErrors("Sheet1", "C5:C9", IgnoredErrorsNumberStoredAsText))
	assert.NoError(t, f.SetCellValue("Sheet1", "F12", 1))
	f = rezipped(t, f, "xl/worksheets/sheet1.xml", "</sheetData>", `</sheetData><protectedRanges><protectedRange sqref="B5:B9 E5" name="one"/><protectedRange password="CC1A" sqref="D7" name="two"><securityDescriptor>x</securityDescriptor></protectedRange></protectedRanges>`)
	ws, err := f.workSheetReader("Sheet1")
	assert.NoError(t, err)
	check := func(rowsWant, colsWant []int, errors, protected string) {
		t.Helper()
		ids := func(b *xlsxBreaks) (out []int) {
			assert.Equal(t, len(b.Brk), b.Count)
			assert.Equal(t, len(b.Brk), b.ManualBreakCount)
			for _, brk := range b.Brk {
				out = append(out, brk.ID)
			}
			return
		}
		assert.Equal(t, rowsWant, ids(&ws.RowBreaks.xlsxBreaks))
		assert.Equal(t, colsWant, ids(&ws.ColBreaks.xlsxBreaks))
		assert.Equal(t, errors, ws.IgnoredErrors.IgnoredError[0].Sqref)
		var places []string
		for _, m := range protectedPlace.FindAllStringSubmatch(ws.ProtectedRanges.Content, -1) {
			places = append(places, m[2])
		}
		assert.Equal(t, protected, strings.Join(places, "|"))
	}
	check([]int{4, 8}, []int{3}, "C5:C9", "B5:B9 E5|D7")
	assert.NoError(t, f.InsertRows("Sheet1", 5, 2)) // where a page begins
	check([]int{6, 10}, []int{3}, "C7:C11", "B7:B11 E7|D9")
	assert.NoError(t, f.InsertCols("Sheet1", "A", 1))
	check([]int{6, 10}, []int{4}, "D7:D11", "C7:C11 F7|E9")
	assert.NoError(t, f.RemoveRow("Sheet1", 7)) // the first of a page: the next begins it
	check([]int{6, 9}, []int{4}, "D7:D10", "C7:C10|E8")
	assert.NoError(t, f.RemoveRow("Sheet1", 8)) // all that two is of
	check([]int{6, 8}, []int{4}, "D7:D9", "C7:C9")
	for range 3 {
		assert.NoError(t, f.RemoveRow("Sheet1", 7))
	}
	assert.Nil(t, ws.IgnoredErrors)
	assert.Nil(t, ws.ProtectedRanges)
	assert.Len(t, ws.RowBreaks.Brk, 1, "two breaks in one place are one")
}

func TestSheetNamesInFormulas(t *testing.T) {
	assert.Equal(t, ErrSheetNameInvalid, checkSheetName("a\x01b"))
	assert.Equal(t, ErrSheetNameInvalid, checkSheetName("a\nb"))
	f := NewFile()
	for name, want := range map[string]string{"2027": "'2027'!$A$1", "A1": "'A1'!$A$1", "Dati": "Dati!$A$1", "l'altro": "'l''altro'!$A$1", "Età_1": "Età_1!$A$1"} {
		assert.NoError(t, f.SetCellFormula("Sheet1", "B1", `ADDRESS(1,1,1,TRUE,"`+name+`")`))
		assertCalc(t, f, "B1", want)
	}
}

func assertCalc(t *testing.T, f *File, cell, want string) {
	t.Helper()
	got, err := f.CalcCellValue("Sheet1", cell)
	assert.NoError(t, err)
	assert.Equal(t, want, got)
}

// A cell that leaves the calculation chain takes no other one's sheet.
func TestChainKeepsItsSheets(t *testing.T) {
	f := NewFile()
	_, err := f.NewSheet("Two")
	assert.NoError(t, err)
	for _, sheet := range []string{"Sheet1", "Two"} {
		assert.NoError(t, f.SetCellFormula(sheet, "A1", "1"))
		assert.NoError(t, f.SetCellFormula(sheet, "A2", "2"))
	}
	f.CalcChain = nil // read again
	f.Pkg.Store(defaultXMLPathCalcChain, []byte(`<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="A1" i="1"/><c r="A2"/><c r="A1" i="2"/><c r="A2"/></calcChain>`))
	f.addRels(f.getWorkbookRelsPath(), "http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain", "calcChain.xml", "")
	assert.NoError(t, f.SetCellValue("Two", "A1", 1))
	assert.Equal(t, []xlsxCalcChainC{{R: "A1", I: 1}, {R: "A2", I: 1}, {R: "A2", I: 2}}, f.CalcChain.C)
	assert.NoError(t, f.SetCellValue("Two", "A2", 1))
	assert.Len(t, f.CalcChain.C, 2)
	assert.NoError(t, f.SetCellValue("Sheet1", "A1", 1))
	assert.NoError(t, f.SetCellValue("Sheet1", "A2", 1))
	f = rezipped(t, f, "")
	assert.Empty(t, partsWith(f, "calcChain"), "no part, and nothing that asks for it")
}

// Calls at the same time on a file, those said to be safe and formulas.
func TestCallsTogether(t *testing.T) {
	f := NewFile()
	_, err := f.NewSheet("Two")
	assert.NoError(t, err)
	var wg sync.WaitGroup
	for i := range 8 {
		wg.Go(func() {
			sheet := []string{"Sheet1", "Two"}[i%2]
			for n := 1; n <= 40; n++ {
				cell, _ := CoordinatesToCellName(i+1, n)
				style, err := f.NewStyle(&Style{Font: &Font{Size: float64(8 + i*40 + n)}, NumFmt: 2})
				assert.NoError(t, err)
				assert.NoError(t, f.SetCellValue(sheet, cell, n))
				assert.NoError(t, f.SetCellStyle(sheet, cell, cell, style))
				assert.NoError(t, f.SetCellFormula(sheet, cell, "1+1"))
				assert.NoError(t, f.SetCellStr(sheet, cell, "x"))
				_, err = f.GetCellValue(sheet, cell)
				assert.NoError(t, err)
				if n%10 == 0 {
					_, err = f.GetRows(sheet)
					assert.NoError(t, err)
					_, err = f.GetCols(sheet)
					assert.NoError(t, err)
				}
			}
		})
	}
	wg.Wait()
	rows, err := f.GetRows("Two")
	assert.NoError(t, err)
	assert.Len(t, rows, 40)
}
