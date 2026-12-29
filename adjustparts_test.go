package spreadsheets

import (
	"bytes"
	"encoding/xml"
	"io"
	"strings"
	"testing"

	"github.com/stretchr/testify/assert"
)

// salesBook is a table of three rows, 2 to 4, with a total, a share, a
// running total, a chart, a comment, rules, a name and a filter.
func salesBook(t *testing.T) *File {
	f := NewFile()
	for i, v := range []int{10, 20, 30} {
		row := string(rune('2' + i))
		assert.NoError(t, f.SetCellValue("Sheet1", "A"+row, "voice "+row))
		assert.NoError(t, f.SetCellValue("Sheet1", "B"+row, v))
		assert.NoError(t, f.SetCellFormula("Sheet1", "C"+row, "B"+row+"/SUM(B$2:B$4)"))
		assert.NoError(t, f.SetCellFormula("Sheet1", "D"+row, "SUM(B$2:B"+row+")"))
		assert.NoError(t, f.SetCellFormula("Sheet1", "E"+row, "SUM(B"+row+":D"+row+")"))
	}
	assert.NoError(t, f.SetCellValue("Sheet1", "B1", "sales"))
	assert.NoError(t, f.SetCellFormula("Sheet1", "B5", "SUM(B2:B4)"))
	assert.NoError(t, f.SetCellFormula("Sheet1", "F1", "SUM(B2:B4)+B4"))
	assert.NoError(t, f.AddChart("Sheet1", "H2", &Chart{Type: Col, Series: []ChartSeries{{Name: "Sheet1!$B$1", Categories: "Sheet1!$A$2:$A$4", Values: "Sheet1!$B$2:$B$4"}}}))
	assert.NoError(t, f.AddComment("Sheet1", Comment{Cell: "B3", Author: "a", Text: "third"}))
	assert.NoError(t, f.AddComment("Sheet1", Comment{Cell: "B5", Author: "a", Text: "total"}))
	assert.NoError(t, f.SetDefinedName(&DefinedName{Name: "Sales", RefersTo: "Sheet1!$B$2:$B$4"}))
	assert.NoError(t, f.AutoFilter("Sheet1", "A1:B4", nil))
	assert.NoError(t, f.SetConditionalFormat("Sheet1", "B2:B4", []ConditionalFormatOptions{{Type: "data_bar", Criteria: "=", MinType: "min", MaxType: "max", BarColor: "#638EC6"}}))
	_, err := f.NewSheet("Other")
	assert.NoError(t, err)
	assert.NoError(t, f.SetCellFormula("Other", "A1", "SUM(Sheet1!B2:B4)"))
	return f
}

// saved is f written and opened again.
func saved(t *testing.T, f *File) *File {
	b, err := f.WriteToBuffer()
	assert.NoError(t, err)
	g, err := OpenReader(bytes.NewReader(b.Bytes()))
	assert.NoError(t, err)
	return g
}

func formulasAre(t *testing.T, f *File, want map[string]string) {
	t.Helper()
	for at, formula := range want {
		sheet, cell, ok := strings.Cut(at, "!")
		if !ok {
			sheet, cell = "Sheet1", at
		}
		got, err := f.GetCellFormula(sheet, cell)
		assert.NoError(t, err)
		assert.Equal(t, formula, got, at)
	}
}

func chartOf(t *testing.T, f *File) string {
	v, ok := f.Pkg.Load("xl/charts/chart1.xml")
	assert.True(t, ok)
	return string(v.([]byte))
}

func commentsAt(t *testing.T, f *File) map[string]string {
	got, err := f.GetComments("Sheet1")
	assert.NoError(t, err)
	at := map[string]string{}
	for _, c := range got {
		at[c.Cell] = c.Text
	}
	return at
}

func TestInsertRowsLikeAfterTheLast(t *testing.T) {
	for _, reopened := range []bool{false, true} {
		f := salesBook(t)
		if reopened {
			f = saved(t, f)
		}
		assert.NoError(t, f.InsertRowsLike("Sheet1", 5, 2, 4))
		formulasAre(t, f, map[string]string{
			"B7": "SUM(B2:B6)", "F1": "SUM(B2:B6)+B4", "Other!A1": "SUM(Sheet1!B2:B6)",
			"C2": "B2/SUM(B$2:B$6)", "C6": "B6/SUM(B$2:B$6)", "D4": "SUM(B$2:B4)", "D6": "SUM(B$2:B6)", "E4": "SUM(B4:D4)", "E5": "SUM(B5:D5)",
		})
		assert.Contains(t, chartOf(t, f), "Sheet1!$B$2:$B$6")
		assert.Contains(t, chartOf(t, f), "Sheet1!$A$2:$A$6")
		assert.Equal(t, "Sheet1!$B$2:$B$6", f.GetDefinedName()[0].RefersTo)
		g := saved(t, f)
		assert.Equal(t, map[string]string{"B3": "third", "B7": "total"}, commentsAt(t, g))
		ws, err := g.workSheetReader("Sheet1")
		assert.NoError(t, err)
		assert.Equal(t, "A1:B6", strings.ReplaceAll(ws.AutoFilter.Ref, "$", ""))
		assert.Equal(t, "B2:B6", ws.ConditionalFormatting[0].SQRef)
		v, ok := g.Pkg.Load("xl/drawings/vmlDrawing1.vml")
		assert.True(t, ok)
		assert.Contains(t, string(v.([]byte)), "Row>6<")
	}
}

func TestInsertRowsLikeBeforeTheFirst(t *testing.T) {
	f := salesBook(t)
	assert.NoError(t, f.InsertRowsLike("Sheet1", 2, 1, 2))
	formulasAre(t, f, map[string]string{"B6": "SUM(B2:B5)", "C2": "B2/SUM(B$2:B$5)", "C5": "B5/SUM(B$2:B$5)", "E2": "SUM(B2:D2)", "F1": "SUM(B2:B5)+B5"})
	assert.Contains(t, chartOf(t, f), "Sheet1!$B$2:$B$5")
}

func TestInsertRowsLikeInTheMiddle(t *testing.T) {
	f := salesBook(t)
	style, err := f.NewStyle(&Style{Font: &Font{Bold: true}})
	assert.NoError(t, err)
	assert.NoError(t, f.SetCellStyle("Sheet1", "A3", "A3", style))
	assert.NoError(t, f.MergeCell("Sheet1", "F3", "G3"))
	assert.NoError(t, f.InsertRowsLike("Sheet1", 4, 1, 3))
	formulasAre(t, f, map[string]string{"B6": "SUM(B2:B5)", "C4": "B4/SUM(B$2:B$5)", "D4": "SUM(B$2:B4)"})
	got, err := f.GetCellStyle("Sheet1", "A4")
	assert.NoError(t, err)
	assert.Equal(t, style, got)
	merged, err := f.GetMergeCells("Sheet1")
	assert.NoError(t, err)
	assert.Len(t, merged, 2)
}

func TestInsertRowsLikeATable(t *testing.T) {
	f := NewFile()
	for cell, v := range map[string]any{"A1": "a", "B1": "b", "A2": 1, "B2": 2, "A3": 3, "B3": 4} {
		assert.NoError(t, f.SetCellValue("Sheet1", cell, v))
	}
	assert.NoError(t, f.AddTable("Sheet1", &Table{Range: "A1:B3", Name: "T"}))
	assert.NoError(t, f.InsertRowsLike("Sheet1", 4, 1, 3))
	tables, err := f.GetTables("Sheet1")
	assert.NoError(t, err)
	assert.Equal(t, "A1:B4", tables[0].Range)
}

func TestInsertRowsLikeNotAsked(t *testing.T) {
	f := salesBook(t)
	assert.Error(t, f.InsertRowsLike("Sheet1", 0, 1, 1))
	assert.Error(t, f.InsertRowsLike("Sheet1", 5, 0, 4))
	assert.Error(t, f.InsertRowsLike("Sheet1", 5, 1, 2))
	assert.Error(t, f.InsertRowsLike("Sheet1", 5, TotalRows, 4))
	assert.Error(t, f.InsertRowsLike("None", 5, 1, 4))
	assert.NoError(t, f.InsertRowsLike("Sheet1", 50, 1, 49))
	// InsertRows grows nothing
	assert.NoError(t, f.InsertRows("Sheet1", 5, 1))
	formulasAre(t, f, map[string]string{"B6": "SUM(B2:B4)"})
}

func TestRowsAndColumnsMoveChartsAndComments(t *testing.T) {
	for _, reopened := range []bool{false, true} {
		f := salesBook(t)
		if reopened {
			f = saved(t, f)
		}
		assert.NoError(t, f.InsertCols("Sheet1", "A", 1))
		assert.Contains(t, chartOf(t, f), "Sheet1!$C$2:$C$4")
		assert.NoError(t, f.RemoveRow("Sheet1", 3))
		assert.Contains(t, chartOf(t, f), "Sheet1!$C$2:$C$3")
		g := saved(t, f)
		assert.Equal(t, map[string]string{"C4": "total"}, commentsAt(t, g))
		v, _ := g.Pkg.Load("xl/drawings/vmlDrawing1.vml")
		assert.Equal(t, 1, strings.Count(string(v.([]byte)), "ObjectType"))
		assert.Contains(t, string(v.([]byte)), "Row>3<")
		assert.Contains(t, string(v.([]byte)), "Column>2<")
		assert.NoError(t, g.AddComment("Sheet1", Comment{Cell: "A1", Author: "a", Text: "new"}))
		assert.Equal(t, map[string]string{"C4": "total", "A1": "new"}, commentsAt(t, saved(t, g)))
	}
}

// A drawing as openpyxl writes it: its own namespaces are kept.
const plainDrawing = `<wsDr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"><oneCellAnchor><from><col>7</col><colOff>0</colOff><row>4</row><rowOff>0</rowOff></from><ext cx="5400000" cy="2700000" /><graphicFrame><nvGraphicFramePr><cNvPr id="1" name="Chart 1" /><cNvGraphicFramePr /></nvGraphicFramePr><xfrm /><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rId1" /></a:graphicData></a:graphic></graphicFrame><clientData /></oneCellAnchor><absoluteAnchor><pos x="1" y="1"/></absoluteAnchor><twoCellAnchor editAs="oneCell"><from><col>1</col><colOff>0</colOff><row>9</row><rowOff>0</rowOff></from><to><col>2</col><colOff>0</colOff><row>12</row><rowOff>0</rowOff></to></twoCellAnchor></wsDr>`

func wellFormed(t *testing.T, content string) {
	t.Helper()
	d := xml.NewDecoder(strings.NewReader(content))
	for {
		token, err := d.Token()
		if err == io.EOF {
			return
		}
		assert.NoError(t, err)
		if start, ok := token.(xml.StartElement); ok {
			// a prefix with no namespace is left as it is written
			assert.False(t, start.Name.Space != "" && !strings.Contains(start.Name.Space, ":"), start.Name)
		}
	}
}

func TestRowsLeaveADrawingAsItIs(t *testing.T) {
	f := saved(t, salesBook(t))
	f.Pkg.Store("xl/drawings/drawing1.xml", []byte(plainDrawing))
	assert.NoError(t, f.InsertRows("Sheet1", 3, 2))
	v, _ := f.Pkg.Load("xl/drawings/drawing1.xml")
	want := strings.NewReplacer("<row>4<", "<row>6<", "<row>9<", "<row>11<", "<row>12<", "<row>14<").Replace(plainDrawing)
	assert.Equal(t, want, string(v.([]byte)))
	assert.NoError(t, f.InsertCols("Sheet1", "C", 1))
	v, _ = f.Pkg.Load("xl/drawings/drawing1.xml")
	assert.Contains(t, string(v.([]byte)), "<col>8<")
	assert.Equal(t, ErrMaxRows, f.adjustDrawingPart("xl/drawings/drawing1.xml", rows, 1, TotalRows))

	// one more chart in it: written again, with its namespaces
	assert.NoError(t, f.AddChart("Sheet1", "M2", &Chart{Type: Col, Series: []ChartSeries{{Values: "Sheet1!$B$2:$B$4"}}}))
	g := saved(t, f)
	v, _ = g.Pkg.Load("xl/drawings/drawing1.xml")
	wellFormed(t, string(v.([]byte)))
	assert.Equal(t, 2, strings.Count(string(v.([]byte)), "<c:chart "))
	assert.Contains(t, string(v.([]byte)), `<pos x="1" y="1"/>`)
}
