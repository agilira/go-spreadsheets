package spreadsheets

import (
	"bytes"
	"context"
	"encoding/xml"
	"io"
	"strings"
	"testing"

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
