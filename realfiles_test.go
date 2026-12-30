package spreadsheets

import (
	"bytes"
	"context"
	"encoding/xml"
	"fmt"
	"io"
	"strconv"
	"strings"
	"testing"
	"time"

	"github.com/stretchr/testify/assert"
)

// What files of other programs have, and people write.

// soundXML fails for a part that is not XML, or uses a prefix it has not
// declared or an attribute twice.
func soundXML(t *testing.T, name string, part []byte) {
	t.Helper()
	d := xml.NewDecoder(bytes.NewReader(part))
	for first := true; ; first = false {
		token, err := d.Token()
		if err == io.EOF {
			return
		}
		assert.NoError(t, err, name)
		if err != nil {
			return
		}
		if p, ok := token.(xml.ProcInst); ok && !first {
			t.Errorf("%s has a declaration in it: %s", name, p.Inst)
		}
		e, ok := token.(xml.StartElement)
		if !ok {
			continue
		}
		seen := map[xml.Name]bool{}
		for _, a := range e.Attr {
			assert.False(t, seen[a.Name], "%s: <%s> has %s twice", name, e.Name.Local, a.Name.Local)
			seen[a.Name] = true
		}
		if s := e.Name.Space; s != "" && !strings.Contains(s, ":") {
			t.Errorf("%s: the prefix %s is not declared", name, s)
		}
	}
}

// savedParts saves f and gives its parts, each of them checked.
func savedParts(t *testing.T, f *File) map[string]string {
	t.Helper()
	out, err := f.WriteToBuffer()
	assert.NoError(t, err)
	g, err := OpenReader(bytes.NewReader(out.Bytes()))
	assert.NoError(t, err)
	parts := map[string]string{}
	g.Pkg.Range(func(k, v any) bool {
		name := k.(string)
		if content := v.([]byte); strings.HasSuffix(name, ".xml") {
			soundXML(t, name, content)
			parts[name] = string(content)
		}
		return true
	})
	return parts
}

func TestFormulaOnManyLines(t *testing.T) {
	f := NewFile()
	assert.NoError(t, f.SetSheetRow("Sheet1", "B1", &[]any{1}))
	assert.NoError(t, f.SetSheetRow("Sheet1", "B2", &[]any{2}))
	_, err := f.NewSheet("My sheet")
	assert.NoError(t, err)
	assert.NoError(t, f.SetCellValue("My sheet", "A1", 7))
	for formula, want := range map[string]string{
		"SUM(\n1,2\n)": "3", "B1\n+B2": "3", "SUM(1,\r\n2)": "3", "SUM(\t1,2)": "3", "\nB1+B2\n": "3", "SUM(B1:\nB2)": "3", "SUM(B1\n:B2)": "3",
		"IF(B1>0,\n  \"a\nb\",\n  2)": "a\nb", "IF(B1=1,\n\tIF(B2=2,\n\t\t\"yes\",\n\t\t\"no\"),\n\t0)": "yes",
		"'My sheet'!A1\n*\n2": "14", "\"tab\there\"": "tab\there", "LEN(\"\n\"\"\n\")": "3", "B1 \n <> \n B2": "TRUE",
	} {
		assert.NoError(t, f.SetCellFormula("Sheet1", "A1", formula))
		got, err := f.CalcCellValue("Sheet1", "A1")
		assert.NoError(t, err, "%q", formula)
		assert.Equal(t, want, got, "%q", formula)
		kept, err := f.GetCellFormula("Sheet1", "A1")
		assert.NoError(t, err)
		assert.Equal(t, formula, kept)
	}
}

func TestNamespaceInsideASheet(t *testing.T) {
	const main = `xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"`
	f := NewFile()
	f.Pkg.Store("xl/worksheets/sheet1.xml", []byte(`<worksheet `+main+` xmlns:r="`+SourceRelationship.Value+`"><sheetData/><oleObjects><oleObject progId="P" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId3" `+main+`></oleObject></oleObjects></worksheet>`))
	f.Sheet.Delete("xl/worksheets/sheet1.xml")
	f.xmlAttr.Delete("xl/worksheets/sheet1.xml")
	assert.NoError(t, f.SetCellValue("Sheet1", "A1", 1))
	assert.Contains(t, savedParts(t, f)["xl/worksheets/sheet1.xml"], `progId="P"`)
}

// The prefix of an extension may be declared on the list of them.
func TestNamespaceOnExtensionList(t *testing.T) {
	f := NewFile()
	f.Pkg.Store("xl/worksheets/sheet1.xml", []byte(`<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/><extLst xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}"><x14:dataValidations count="1" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:dataValidation type="list"><x14:formula1><xm:f>Sheet2!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>B2</xm:sqref></x14:dataValidation></x14:dataValidations></ext><ext uri="{X}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:other/></ext></extLst></worksheet>`))
	f.Sheet.Delete("xl/worksheets/sheet1.xml")
	f.xmlAttr.Delete("xl/worksheets/sheet1.xml")
	assert.NoError(t, f.SetCellValue("Sheet1", "A1", 1))
	assert.Contains(t, savedParts(t, f)["xl/worksheets/sheet1.xml"], "Sheet2!$A$1:$A$3")
}

// Properties that name sheets there are not keep their one declaration.
func TestTitlesKeepOneDeclaration(t *testing.T) {
	f := NewFile()
	f.Pkg.Store(defaultXMLPathDocPropsApp, []byte(`<?xml version="1.0" encoding="utf-8" standalone="yes" ?><Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Application>Other</Application><TitlesOfParts><vt:vector size="1" baseType="lpstr"><vt:lpstr>Gone</vt:lpstr></vt:vector></TitlesOfParts></Properties>`))
	app := savedParts(t, f)[defaultXMLPathDocPropsApp]
	assert.Contains(t, app, "Other")
	assert.NotContains(t, app, "Gone")
	assert.Equal(t, 1, strings.Count(app, "<?xml"))
}

// Fonts written in two ways, one for a program and one for the others, are
// all there: the cells name them by their place.
func TestFontsInAlternateContent(t *testing.T) {
	f := NewFile()
	id, err := f.NewStyle(&Style{Font: &Font{Family: "Arial", Size: 9}})
	assert.NoError(t, err)
	assert.NoError(t, f.SetCellStyle("Sheet1", "A1", "A1", id))
	f.styleSheetWriter()
	styles := string(f.readXML(defaultXMLPathStyles))
	from, to := strings.Index(styles, "<fonts"), strings.Index(styles, "</fonts>")
	two := `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:hs="http://schemas.haansoft.com/office/spreadsheet/8.0" Requires="hs"><font hs:extension="1"><sz val="5"/><name val="No"/></font></mc:Choice><mc:Fallback>`
	fonts := strings.NewReplacer("<font>", two+"<font>", "</font>", "</font></mc:Fallback></mc:AlternateContent>").Replace(styles[from:to])
	f.Pkg.Store(defaultXMLPathStyles, []byte(styles[:from]+fonts+styles[to:]))
	f.Styles = nil
	style, err := f.GetStyle(id)
	assert.NoError(t, err)
	assert.Equal(t, "Arial", style.Font.Family)
	assert.Equal(t, 9.0, style.Font.Size)
	assert.NoError(t, f.SetCellValue("Sheet1", "A1", 1))
	assert.NotContains(t, savedParts(t, f)[defaultXMLPathStyles], `"No"`)
}

// The result of a formula on more cells may be kept among the shared texts.
func TestStoredResultIsASharedText(t *testing.T) {
	f := NewFile()
	f.Pkg.Store(defaultXMLPathSharedStrings, []byte(`<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>Alice</t></si><si><t>Bob</t></si></sst>`))
	f.Pkg.Store("xl/worksheets/sheet1.xml", []byte(`<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="str"><f t="array" ref="B1:B2">A1:A2</f><v>Alice</v></c></row><row r="2"><c r="A2" t="s"><v>1</v></c><c r="B2" t="s"><v>1</v></c></row><row r="3"><c r="C3" t="s"><f>A1</f><v>1</v></c></row></sheetData></worksheet>`))
	f.Sheet.Delete("xl/worksheets/sheet1.xml")
	f.SharedStrings = nil
	issues, err := f.CheckFormulas(context.Background())
	assert.NoError(t, err)
	assert.Equal(t, []FormulaIssue{{Sheet: "Sheet1", Cell: "C3", Formula: "A1", Stored: "Bob", Calculated: "Alice"}}, issues)
}

func TestPlainAlternatives(t *testing.T) {
	for in, want := range map[string]string{
		`<a/>`: `<a/>`,
		`<mc:AlternateContent><mc:Choice Requires="x"><n/></mc:Choice><mc:Fallback><y/></mc:Fallback></mc:AlternateContent><b/>`:                                                   `<y/><b/>`,
		`<mc:AlternateContent><mc:Choice Requires="x"><n/></mc:Choice></mc:AlternateContent><b/><mc:AlternateContent x="1"><mc:Fallback> <y/></mc:Fallback></mc:AlternateContent>`: `<b/> <y/>`,
		`<mc:AlternateContent><mc:Fallback/></mc:AlternateContent><b/>`:                                                                                                            `<b/>`,
	} {
		assert.Equal(t, want, string(plainAlternatives([]byte(in))))
	}
}

// What a table and its filters say with a 0, or by saying nothing, stays, and
// so do their extensions: the description of a table is one.
func TestTableKeepsWhatItSays(t *testing.T) {
	const ext = `<extLst><ext uri="{504A1905-F514-4f6f-8877-14C23A59335A}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:table altTextSummary="The gifts of the year"/></ext></extLst>`
	said := []string{
		`headerRowDxfId="0"`, `dataDxfId="0"`, `totalsRowDxfId="0"`, `headerRowBorderDxfId="0"`, `tableBorderDxfId="0"`, `totalsRowBorderDxfId="0"`,
		`<filterColumn colId="0" showButton="false">`, `<colorFilter dxfId="0">`, `<iconFilter iconSet="3Arrows">`, `<top10 val="3">`,
		`<dateGroupItem dateTimeGrouping="hour" day="2" hour="0" month="1" year="2026">`, `altTextSummary="The gifts of the year"`,
		`<tableColumn id="1" name="a" headerRowDxfId="0" dataDxfId="0" totalsRowDxfId="0">`,
	}
	f := NewFile()
	assert.NoError(t, f.SetSheetRow("Sheet1", "A1", &[]any{"a", "b", "c", "d"}))
	assert.NoError(t, f.SetSheetRow("Sheet1", "A2", &[]any{1, 2, 3, 4}))
	assert.NoError(t, f.AddTable("Sheet1", &Table{Range: "A1:D2", Name: "T"}))
	f.Pkg.Store("xl/tables/table1.xml", []byte(`<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="T" displayName="T" ref="A1:D2" headerRowDxfId="0" dataDxfId="0" totalsRowDxfId="0" headerRowBorderDxfId="0" tableBorderDxfId="0" totalsRowBorderDxfId="0">`+
		`<autoFilter ref="A1:D2"><filterColumn colId="0" showButton="0"><colorFilter dxfId="0"/></filterColumn><filterColumn colId="1"><iconFilter iconSet="3Arrows"/></filterColumn>`+
		`<filterColumn colId="2"><top10 val="3"/></filterColumn><filterColumn colId="3"><filters><dateGroupItem year="2026" month="1" day="2" hour="0" dateTimeGrouping="hour"/></filters></filterColumn></autoFilter>`+
		`<tableColumns count="4"><tableColumn id="1" name="a" headerRowDxfId="0" dataDxfId="0" totalsRowDxfId="0"/><tableColumn id="2" name="b"/><tableColumn id="3" name="c"/><tableColumn id="4" name="d"/></tableColumns>`+ext+`</table>`))
	assert.NoError(t, f.InsertRows("Sheet1", 1, 1))
	table := savedParts(t, f)["xl/tables/table1.xml"]
	assert.Contains(t, table, `ref="A2:D3"`)
	for _, s := range said {
		assert.Contains(t, table, s)
	}
	assert.Contains(t, table, `<tableColumn id="2" name="b">`)
}

// What is off in a file, and is on when nothing is said, stays off; elements
// kept as they are keep their attributes too.
func TestAttributesOfOthersStay(t *testing.T) {
	const main = `xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"`
	f := NewFile()
	f.Pkg.Store("xl/worksheets/sheet1.xml", []byte(`<worksheet `+main+`><sheetPr><pageSetUpPr autoPageBreaks="0" fitToPage="1"/></sheetPr>`+
		`<sheetViews><sheetView showOutlineSymbols="0" workbookViewId="0"/></sheetViews><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>`+
		`<sheetCalcPr fullCalcOnLoad="1"/><scenarios current="1" show="1" sqref="B1"><scenario name="s" count="1"><inputCells r="A1" val="2"/></scenario></scenarios>`+
		`<dataConsolidate function="average" topLabels="1"/><customSheetViews><customSheetView guid="{00000000-0000-0000-0000-000000000001}" showGridLines="0" showRowCol="0" outlineSymbols="0" zeroValues="0" showRuler="0"/></customSheetViews>`+
		`<printOptions gridLines="1" gridLinesSet="0"/><pageSetup usePrinterDefaults="0"/></worksheet>`))
	f.Sheet.Delete("xl/worksheets/sheet1.xml")
	f.xmlAttr.Delete("xl/worksheets/sheet1.xml")
	f.Pkg.Store("xl/workbook.xml", []byte(`<workbook `+main+` xmlns:r="`+SourceRelationship.Value+`"><fileSharing readOnlyRecommended="1" userName="A" algorithmName="SHA-512" hashValue="aa" saltValue="bb" spinCount="100000"/>`+
		`<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets><oleSize ref="A1:B2"/><webPublishing codePage="1252"/></workbook>`))
	f.WorkBook = nil
	f.Pkg.Store("xl/styles.xml", []byte(`<styleSheet `+main+`><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="2"><border/><border><start style="thin"/><end style="thick"/></border></borders>`+
		`<cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="1"><xf/></cellXfs><dxfs count="1"><dxf><border outline="0"><left style="thin"/></border></dxf></dxfs></styleSheet>`))
	f.Styles = nil
	assert.NoError(t, f.SetCellValue("Sheet1", "A2", 1))
	_, err := f.NewStyle(&Style{Font: &Font{Bold: true}})
	assert.NoError(t, err)
	_, err = f.NewSheet("Other")
	assert.NoError(t, err)
	parts := savedParts(t, f)
	for part, said := range map[string][]string{
		"xl/worksheets/sheet1.xml": {
			`autoPageBreaks="false"`, `showOutlineSymbols="false"`, `<sheetCalcPr fullCalcOnLoad="1">`, `<scenarios current="1" show="1" sqref="B1"><scenario`,
			`<dataConsolidate function="average" topLabels="1">`, `showGridLines="false"`, `showRowCol="false"`, ` outlineSymbols="false"`, `zeroValues="false"`,
			`showRuler="false"`, `gridLinesSet="false"`, `usePrinterDefaults="false"`,
		},
		"xl/workbook.xml": {
			`<fileSharing readOnlyRecommended="1" userName="A" algorithmName="SHA-512" hashValue="aa" saltValue="bb" spinCount="100000">`,
			`<oleSize ref="A1:B2">`, `<webPublishing codePage="1252">`,
		},
		"xl/styles.xml": {`<border outline="false"><left style="thin">`, `<left style="thin"></left><right style="thick"></right>`},
	} {
		for _, s := range said {
			assert.Contains(t, parts[part], s, part)
		}
	}
}

// A bar without its number, and icons chosen one by one, beside a rule that is
// taken away.
func TestExtendedRulesOfOthersStay(t *testing.T) {
	const list = `<ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:conditionalFormattings>` +
		`<x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:cfRule type="dataBar" id="{00000000-0000-0000-0000-000000000001}"><x14:dataBar minLength="0" maxLength="100" showValue="0"><x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/></x14:dataBar></x14:cfRule><xm:sqref>A1:A5</xm:sqref></x14:conditionalFormatting>` +
		`<x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:cfRule type="iconSet" priority="2" id="{00000000-0000-0000-0000-000000000002}"><x14:iconSet custom="1"><x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo><x14:cfvo type="percent"><xm:f>33</xm:f></x14:cfvo><x14:cfvo type="percent"><xm:f>67</xm:f></x14:cfvo><x14:cfIcon iconSet="3Flags" iconId="0"/><x14:cfIcon iconSet="NoIcons" iconId="0"/><x14:cfIcon iconSet="3Flags" iconId="2"/></x14:iconSet></x14:cfRule><xm:sqref>B1:B5</xm:sqref></x14:conditionalFormatting>` +
		`</x14:conditionalFormattings></ext>`
	f := NewFile()
	ws, err := f.workSheetReader("Sheet1")
	assert.NoError(t, err)
	ws.ExtLst = &xlsxExtLst{Ext: list}
	assert.NoError(t, f.SetConditionalFormat("Sheet1", "D1:D5", []ConditionalFormatOptions{{Type: "icon_set", IconStyle: "3Stars"}}))
	assert.NoError(t, f.UnsetConditionalFormat("Sheet1", "D1:D5 A5"))
	sheet := savedParts(t, f)["xl/worksheets/sheet1.xml"]
	assert.Contains(t, sheet, strings.Replace(list[strings.Index(list, "<x14:conditionalFormattings>"):], "A1:A5", "A1:A4", 1))
	assert.NotContains(t, sheet, "3Stars")
	assert.NoError(t, f.UnsetConditionalFormat("Sheet1", "A1:B5"))
	assert.NotContains(t, savedParts(t, f)["xl/worksheets/sheet1.xml"], "x14:conditionalFormatting")
}

// A cell written where a function goes, as in B11(A1:A3), is an error that
// can be caught, not a formula that cannot be worked out.
func TestCellCalledAsAFunction(t *testing.T) {
	f := NewFile()
	assert.NoError(t, f.SetSheetRow("Sheet1", "A1", &[]any{5, 100}))
	for formula, want := range map[string]string{
		"B11(A1)": "#REF!", "$B$11(A1)": "#REF!", "Sheet1!B11(A1)": "#REF!", "IFERROR(B11(A1),7)": "7", "IFERROR(IF(MIN(A1)=0,1,B11(A1)),A1+1)": "6", "LOG10(B1)": "2",
	} {
		assert.NoError(t, f.SetCellFormula("Sheet1", "C1", formula))
		issues, err := f.Recalculate(context.Background())
		assert.NoError(t, err)
		for _, issue := range issues {
			assert.NotErrorIs(t, issue.Err, ErrFormulaUnknown, formula)
		}
		got, err := f.GetCellValue("Sheet1", "C1")
		assert.NoError(t, err)
		assert.Equal(t, want, got, formula)
	}
}

// Whatever is written over a formula takes its place, a day too.
func TestValueOverAFormula(t *testing.T) {
	day := time.Date(2027, 1, 4, 0, 0, 0, 0, time.UTC)
	for _, value := range []any{day, 90 * time.Minute, 7, 7.5, float32(2), true, "text", []byte("text"), nil, uint8(3)} {
		f := NewFile()
		assert.NoError(t, f.SetCellValue("Sheet1", "A1", 5))
		assert.NoError(t, f.SetCellFormula("Sheet1", "B1", "A1+1"))
		assert.NoError(t, f.SetCellValue("Sheet1", "B1", value))
		wrote, err := f.GetCellValue("Sheet1", "B1", Options{RawCellValue: true})
		assert.NoError(t, err)
		formula, err := f.GetCellFormula("Sheet1", "B1")
		assert.NoError(t, err)
		assert.Empty(t, formula, "%T", value)
		_, err = f.Recalculate(context.Background())
		assert.NoError(t, err)
		now, err := f.GetCellValue("Sheet1", "B1", Options{RawCellValue: true})
		assert.NoError(t, err)
		assert.Equal(t, wrote, now, "%T", value)
	}
}

// The chart of a pivot table leaves its grand total out: what it draws is the
// pivot's, not the cells it is at.
func TestPivotChartStays(t *testing.T) {
	const pie = `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">%s<c:val><c:numRef><c:f>Sheet1!$A$1:$A$3</c:f><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt></c:numCache></c:numRef></c:val></c:chartSpace>`
	for source, stays := range map[string]bool{"": false, `<c:pivotSource><c:name>[a.xlsx]Sheet1!P</c:name><c:fmtId val="0"/></c:pivotSource>`: true} {
		f := NewFile()
		for i, v := range []int{1, 2, 3} {
			assert.NoError(t, f.SetCellValue("Sheet1", "A"+strconv.Itoa(i+1), v))
		}
		was := fmt.Sprintf(pie, source)
		f.Pkg.Store("xl/charts/chart1.xml", []byte(was))
		_, err := f.Recalculate(context.Background())
		assert.NoError(t, err)
		assert.Equal(t, stays, string(f.readXML("xl/charts/chart1.xml")) == was, source)
	}
}

// Who opens the file has the pivot tables made again from their cells.
func TestPivotsAreMadeAgain(t *testing.T) {
	const (
		name   = "xl/pivotCache/pivotCacheDefinition1.xml"
		cache  = `<?xml version="1.0"?><pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"%s recordCount="2"><cacheSource type="worksheet"><worksheetSource %s/></cacheSource><extLst><ext xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:pivotCacheDefinition pivotCacheId="2"/></ext></extLst></pivotCacheDefinition>`
		inside = `name="Costs"`
	)
	for _, c := range []struct{ was, now, source string }{
		{"", ` refreshOnLoad="1"`, inside},
		{` refreshOnLoad="0"`, ` refreshOnLoad="1"`, inside},
		{` refreshOnLoad="1"`, ` refreshOnLoad="1"`, inside},
		{"", "", inside + ` r:id="rId1"`}, // another file's
	} {
		f := NewFile()
		f.Pkg.Store(name, fmt.Appendf(nil, cache, c.was, c.source))
		_, err := f.Recalculate(context.Background())
		assert.NoError(t, err)
		got := string(f.readXML(name))
		assert.Equal(t, strings.Count(c.now, "refresh"), strings.Count(got, "refreshOnLoad"), got)
		assert.Contains(t, got, c.now)
		assert.Contains(t, got, `<x14:pivotCacheDefinition pivotCacheId="2"/>`)
		assert.NoError(t, xml.Unmarshal([]byte(got), new(xlsxPivotCacheDefinition)))
	}
}

func TestTableStylesKeepWhatTheyAreFor(t *testing.T) {
	const styles = `<tableStyle name="a" pivot="0" table="0" count="0"/><tableStyle name="b" table="0" count="0"/><tableStyle name="c" pivot="0" count="0"/>`
	f := NewFile()
	var got xlsxTableStyles
	assert.NoError(t, xml.Unmarshal([]byte(`<tableStyles count="3">`+styles+`</tableStyles>`), &got))
	s, err := f.stylesReader()
	assert.NoError(t, err)
	s.TableStyles = &got
	f.styleSheetWriter()
	out := string(f.readXML("xl/styles.xml"))
	for _, want := range []string{`name="a" pivot="false" count="0" table="false"`, `name="b" count="0" table="false"`, `name="c" pivot="false" count="0"></`} {
		assert.Contains(t, out, want)
	}
}

// The conditions of a number format choose its section, as in Excel.
func TestNumberFormatConditions(t *testing.T) {
	const thousands = `[>=1000000]0.0,,"M";[>=1000]0.0,"K";0`
	for _, c := range []struct{ code, value, want string }{
		{`[<10]#" Wow"`, "1", "1 Wow"},
		{`[<10]#" Wow"`, "10", "10"},
		{`[< 10]#" Wow"`, "1", "1 Wow"},
		{`[<      10]#" Wow"`, "10", "10"},
		{`[=10]#" Wow"`, "1", "1"},
		{`[<>10]#" Wow"`, "10", "10"},
		{`[<=-10]#" Wow"`, "-11", "-11 Wow"},
		{`[=-10]#" Wow"`, "-9", "-9"},
		{`[=1]0" day";0" days"`, "1", "1 day"},
		{`[=1]0" day";0" days"`, "7", "7 days"},
		{`[=1]0" day";0" days"`, "-7", "-7 days"},
		{thousands, "1250000", "1.3M"},
		{thousands, "350000", "350.0K"},
		{thousands, "12", "12"},
		{thousands, "-5000", "-5000"},
		{`[>100]0.0;0;"none"`, "50", "none"},
		{`[>100]0.0;0;"some"`, "-50", "50"},
		{`[>100]0.0;[<10]0.00`, "50", "####"},
		{`[Red][>100]0.0;[Blue]0`, "50", "50"},
		{`[>100]0.0;0;0;"it is "@`, "words", "it is words"},
		{`[>100]0.0;0`, "words", "words"},
		{`[h]:mm`, "1.5", "36:00"},
	} {
		kind := CellTypeNumber
		if c.value == "words" {
			kind = CellTypeSharedString
		}
		assert.Equal(t, c.want, format(c.value, c.code, false, kind, nil), "%s of %s", c.code, c.value)
	}
}

func TestTextWithNoFormat(t *testing.T) {
	f := NewFile()
	assert.NoError(t, f.SetCellValue("Sheet1", "A1", 5))
	for _, formula := range []string{`TEXT(A1,"")`, `TEXT(A1,B1)`, `TEXT(C1,B1)`} {
		assert.NoError(t, f.SetCellFormula("Sheet1", "D1", formula))
		got, err := f.CalcCellValue("Sheet1", "D1")
		assert.NoError(t, err)
		assert.Empty(t, got, formula)
	}
}

// Excel keeps the results of a file its own version saved: those not worked
// out here it is asked for as it opens the file.
func TestUnknownIsLeftToExcel(t *testing.T) {
	for formula, want := range map[string]bool{`TEXT(A1,"ggg")`: true, `A1+1`: false} {
		f := NewFile()
		assert.NoError(t, f.SetCellValue("Sheet1", "A1", 5))
		assert.NoError(t, f.SetCellFormula("Sheet1", "B1", formula))
		_, err := f.Recalculate(context.Background())
		assert.NoError(t, err)
		props, err := f.GetCalcProps()
		assert.NoError(t, err)
		assert.Equal(t, want, props.FullCalcOnLoad != nil && *props.FullCalcOnLoad, formula)
	}
}
