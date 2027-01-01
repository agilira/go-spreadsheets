package spreadsheets

import (
	"bytes"
	"context"
	"regexp"
	"strings"
	"sync"
	"testing"

	"github.com/stretchr/testify/assert"
)

// aChartOf is a chart of two columns, with its names in the third.
func aChartOf(kind ChartType) *Chart {
	return &Chart{Type: kind, Series: []ChartSeries{{Name: "Sheet1!$B$1", Categories: "Sheet1!$A$2:$A$3", Values: "Sheet1!$B$2:$B$3"}}}
}

func withRows(t *testing.T, names ...any) *File {
	t.Helper()
	f := NewFile()
	assert.NoError(t, f.SetSheetRow("Sheet1", "A1", &[]any{"Month", "Sales"}))
	assert.NoError(t, f.SetSheetCol("Sheet1", "A2", &names))
	assert.NoError(t, f.SetSheetCol("Sheet1", "B2", &[]any{10, 20}))
	return f
}

// again is the workbook as who opens it has it.
func again(t *testing.T, f *File) *File {
	t.Helper()
	b, err := f.WriteToBuffer()
	assert.NoError(t, err)
	out, err := OpenReader(bytes.NewReader(b.Bytes()))
	assert.NoError(t, err)
	return out
}

func TestANewChartHasItsValues(t *testing.T) {
	f := withRows(t, "Jan", "Feb")
	assert.NoError(t, f.AddChart("Sheet1", "D2", aChartOf(Col)))
	_, err := f.Recalculate(context.Background())
	assert.NoError(t, err)
	got := string(f.readXML("xl/charts/chart1.xml"))
	assert.Contains(t, got, `<strCache><ptCount val="1"/><pt idx="0"><v>Sales</v></pt></strCache>`)
	assert.Contains(t, got, `<strCache><ptCount val="2"/><pt idx="0"><v>Jan</v></pt><pt idx="1"><v>Feb</v></pt></strCache>`)
	assert.Contains(t, got, `<numCache><formatCode>General</formatCode><ptCount val="2"/><pt idx="0"><v>10</v></pt><pt idx="1"><v>20</v></pt></numCache>`)
}

// The points of a scatter chart are where their numbers say; those with names
// are one after the other.
func TestScatterKeepsItsNumbers(t *testing.T) {
	for _, c := range []struct {
		names []any
		want  string
	}{
		{[]any{1.5, 9}, `<xVal><numRef><f>Sheet1!$A$2:$A$3</f><numCache><formatCode>General</formatCode><ptCount val="2"/><pt idx="0"><v>1.5</v></pt>`},
		{[]any{"Jan", "Feb"}, `<xVal><strRef><f>Sheet1!$A$2:$A$3</f><strCache><ptCount val="2"/><pt idx="0"><v>Jan</v></pt>`},
	} {
		f := withRows(t, c.names...)
		assert.NoError(t, f.AddChart("Sheet1", "D2", aChartOf(Scatter)))
		_, err := f.Recalculate(context.Background())
		assert.NoError(t, err)
		assert.Contains(t, string(f.readXML("xl/charts/chart1.xml")), c.want)
	}
}

func TestChartsAreFoundAndTakenOut(t *testing.T) {
	f := withRows(t, "Jan", "Feb")
	for _, cell := range []string{"D2", "D20"} {
		assert.NoError(t, f.AddChart("Sheet1", cell, aChartOf(Col)))
	}
	assert.NoError(t, f.AddPicture("Sheet1", "M2", "test/images/excel.png", nil))
	assert.NoError(t, f.AddShape("Sheet1", &Shape{Cell: "D2", Type: "rect"}))
	for _, f := range []*File{f, again(t, f)} {
		all, err := f.GetDrawn("Sheet1")
		assert.NoError(t, err)
		if !assert.Len(t, all, 4) {
			return
		}
		assert.Equal(t, "D2", all[0].From)
		assert.NotEmpty(t, all[0].To)
		assert.Equal(t, "xl/charts/chart1.xml", all[0].Chart)
		assert.Equal(t, Drawn{From: "D20", To: all[1].To, Chart: "xl/charts/chart2.xml"}, all[1])
		assert.Empty(t, all[2].Chart, "a picture")

		assert.NoError(t, f.DeleteChart("Sheet1", "D2"))
		left, err := f.GetDrawn("Sheet1")
		assert.NoError(t, err)
		assert.Len(t, left, 3, "the shape of the same cell stays")
		_, there := f.Pkg.Load("xl/charts/chart1.xml")
		assert.False(t, there, "nothing of it stays in the file")
		// the next one does not take the place of the one that is left
		assert.NoError(t, f.AddChart("Sheet1", "D2", aChartOf(Pie)))
		now := again(t, f)
		all, err = now.GetDrawn("Sheet1")
		assert.NoError(t, err)
		assert.Len(t, all, 4)
		assert.Contains(t, string(now.readXML("xl/charts/chart2.xml")), "barChart")
		assert.Contains(t, string(now.readXML("xl/charts/chart3.xml")), "pieChart")
		assert.NotContains(t, string(now.readXML(defaultXMLPathContentTypes)), "chart1.xml")
	}
}

// Days along a chart are days, that each reader writes as it does.
func TestChartOfDays(t *testing.T) {
	f := withRows(t, 45962, 45963)
	day, err := f.NewStyle(&Style{NumFmt: 14})
	assert.NoError(t, err)
	assert.NoError(t, f.SetCellStyle("Sheet1", "A2", "A3", day))
	assert.NoError(t, f.AddChart("Sheet1", "D2", aChartOf(Line)))
	_, err = f.Recalculate(context.Background())
	assert.NoError(t, err)
	assert.Contains(t, string(f.readXML("xl/charts/chart1.xml")), `<cat><numRef><f>Sheet1!$A$2:$A$3</f><numCache><formatCode>mm-dd-yy</formatCode><ptCount val="2"/><pt idx="0"><v>45962</v></pt>`)
}

func TestNothingDrawn(t *testing.T) {
	all, err := NewFile().GetDrawn("Sheet1")
	assert.NoError(t, err)
	assert.Empty(t, all)
	_, err = NewFile().GetDrawn("None")
	assert.Error(t, err)
}

// A chart that keeps its size ends where it is seen to, not in its first cell.
func TestChartOfItsOwnSize(t *testing.T) {
	f := withRows(t, "Jan", "Feb")
	for cell, kind := range map[string]string{"D2": "oneCell", "D40": "twoCell"} {
		c := aChartOf(Col)
		c.Format.Positioning = kind
		assert.NoError(t, f.AddChart("Sheet1", cell, c))
	}
	all, err := f.GetDrawn("Sheet1")
	assert.NoError(t, err)
	assert.Len(t, all, 2)
	for _, d := range all {
		assert.Contains(t, []string{"K16", "K54"}, d.To)
	}
}

// Each kind of chart has what its schema has, in its order.
func TestChartsKeepToTheSchema(t *testing.T) {
	of := func(kind ChartType) string {
		f := withRows(t, "Jan", "Feb")
		c := aChartOf(kind)
		c.Series[0].DataPoint = []ChartDataPoint{{Index: 0, Fill: Fill{Type: "pattern", Pattern: 1, Color: []string{"FF0000"}}}}
		assert.NoError(t, f.AddChart("Sheet1", "D2", c))
		return string(f.readXML("xl/charts/chart1.xml"))
	}
	assert.Regexp(t, `(?s)</tx>.*<invertIfNegative.*<dLbls>.*<cat>`, of(Col))
	assert.Regexp(t, `(?s)</tx>.*<marker>.*<dLbls>.*<cat>.*<smooth`, of(Line))
	for kind, not := range map[ChartType][]string{
		Col: {"<smooth"}, Line: {"<invertIfNegative"}, Pie: {"<invertIfNegative", "<smooth"},
		Scatter: {"<invertIfNegative", "<auto ", "<lblOffset"}, Bubble: {"<auto ", "<smooth"}, StockHighLowClose: {"<varyColors", "<lblAlgn"},
	} {
		for _, name := range not {
			assert.NotContains(t, of(kind), name, kind)
		}
	}
}

// A sheet taken out leaves its number free, and no other's drawing is taken.
func TestDrawingsKeepApart(t *testing.T) {
	f := withRows(t, "Jan", "Feb")
	for _, name := range []string{"Two", "Three"} {
		_, err := f.NewSheet(name)
		assert.NoError(t, err)
	}
	assert.NoError(t, f.AddChart("Sheet1", "D2", aChartOf(Col)))
	assert.NoError(t, f.AddChart("Two", "D2", aChartOf(Col)))
	assert.NoError(t, f.DeleteSheet("Sheet1"))
	assert.NoError(t, f.AddChart("Three", "D9", aChartOf(Col)))
	assert.NoError(t, f.AddPicture("Three", "D30", "test/images/excel.png", nil))
	f = again(t, f)
	two, err := f.GetDrawn("Two")
	assert.NoError(t, err)
	assert.Len(t, two, 1)
	three, err := f.GetDrawn("Three")
	assert.NoError(t, err)
	assert.Len(t, three, 2)
}

// A drawing may be called anything.
func TestADrawingWithNoNumber(t *testing.T) {
	f := again(t, oneChart(t))
	rename := func(part, old, now string) {
		was := f.readXML(part)
		assert.Contains(t, string(was), old)
		f.Pkg.Store(part, bytes.ReplaceAll(was, []byte(old), []byte(now)))
	}
	rename("xl/worksheets/_rels/sheet1.xml.rels", "../drawings/drawing1.xml", "/xl/drawings/drawing.xml")
	rename("[Content_Types].xml", "drawings/drawing1.xml", "drawings/drawing.xml")
	for was, now := range map[string]string{"xl/drawings/drawing1.xml": "xl/drawings/drawing.xml", "xl/drawings/_rels/drawing1.xml.rels": "xl/drawings/_rels/drawing.xml.rels"} {
		f.Pkg.Store(now, f.readXML(was))
		f.Pkg.Delete(was)
	}
	assert.NoError(t, f.AddChart("Sheet1", "D20", aChartOf(Col)))
	assert.NoError(t, f.AddShape("Sheet1", &Shape{Cell: "D40", Type: "rect"}))
	f = again(t, f)
	all, err := f.GetDrawn("Sheet1")
	assert.NoError(t, err)
	if assert.Len(t, all, 3) {
		assert.Equal(t, "xl/charts/chart2.xml", all[1].Chart)
	}
	assert.NotContains(t, string(f.readXML("[Content_Types].xml")), "drawing0")
}

func oneChart(t *testing.T) *File {
	t.Helper()
	f := withRows(t, "Jan", "Feb")
	assert.NoError(t, f.AddChart("Sheet1", "D2", aChartOf(Col)))
	return f
}

// What another chart has too is left, and so are the things in a group.
func TestDeleteChartLeavesWhatIsOfOthers(t *testing.T) {
	f := oneChart(t)
	assert.NoError(t, f.AddChart("Sheet1", "D20", aChartOf(Col)))
	f = again(t, f)
	style := `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2011/relationships/chartStyle" Target="%s"/></Relationships>`
	f.Pkg.Store("xl/charts/_rels/chart1.xml.rels", []byte(strings.Replace(style, "%s", "style1.xml", 1)))
	f.Pkg.Store("xl/charts/_rels/chart2.xml.rels", []byte(strings.Replace(style, "%s", "/xl/charts/style1.xml", 1)))
	f.Pkg.Store("xl/charts/style1.xml", []byte("<style/>"))
	assert.NoError(t, f.DeleteChart("Sheet1", "D2"))
	assert.NotEmpty(t, f.readXML("xl/charts/style1.xml"))
	assert.NoError(t, f.DeleteChart("Sheet1", "D20"))
	assert.Empty(t, f.readXML("xl/charts/style1.xml"))

	f = again(t, oneChart(t))
	const part = "xl/drawings/drawing1.xml"
	was := string(f.readXML(part))
	frame := regexp.MustCompile(`(?s)<xdr:graphicFrame.*</xdr:graphicFrame>`).FindString(was)
	assert.NotEmpty(t, frame)
	f.Pkg.Store(part, []byte(strings.Replace(was, frame, "<xdr:grpSp>"+frame+"</xdr:grpSp>", 1)))
	all, err := f.GetDrawn("Sheet1")
	assert.NoError(t, err)
	if assert.Len(t, all, 1) {
		assert.Empty(t, all[0].Chart)
	}
	assert.NoError(t, f.DeleteChart("Sheet1", "D2"))
	all, _ = f.GetDrawn("Sheet1")
	assert.Len(t, all, 1)
}

// To look where the charts are writes nothing.
func TestGetDrawnLeavesTheFileAsItIs(t *testing.T) {
	f := again(t, oneChart(t))
	const part = "xl/drawings/drawing1.xml"
	was := bytes.Replace(f.readXML(part), []byte("<xdr:clientData"), []byte("<!-- mine --><xdr:clientData"), 1)
	f.Pkg.Store(part, was)
	all, err := f.GetDrawn("Sheet1")
	assert.NoError(t, err)
	assert.Len(t, all, 1)
	assert.Equal(t, string(was), string(again(t, f).readXML(part)))
}

func TestAreNumbersWholeColumnFast(t *testing.T) {
	f := withRows(t, 1, 2)
	assert.False(t, allNumbers(f, "Sheet1!$A$1:$A$1048576"), "A1 is text 'Month'")
	assert.NoError(t, f.SetCellValue("Sheet1", "A1", 0))
	assert.True(t, allNumbers(f, "Sheet1!$A$1:$A$1048576"))
	assert.NoError(t, f.AddChart("Sheet1", "D2", &Chart{Type: Scatter, Series: []ChartSeries{{Categories: "Sheet1!$A$1:$A$1048576", Values: "Sheet1!$B$2:$B$3"}}}))
	assert.Contains(t, string(f.readXML("xl/charts/chart1.xml")), "<xVal><numRef>")
}

func TestDeleteChartPreservesSharedRelAndGroup(t *testing.T) {
	// Duplicate chart anchor inside a <grpSp> sharing rId1 with D2.
	f := again(t, oneChart(t))
	const part = "xl/drawings/drawing1.xml"
	was := string(f.readXML(part))
	frame := regexp.MustCompile(`(?s)<xdr:graphicFrame.*</xdr:graphicFrame>`).FindString(was)
	assert.NotEmpty(t, frame)
	groupAnchor := `<xdr:twoCellAnchor><xdr:from><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>20</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>10</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>34</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:grpSp>` + frame + `</xdr:grpSp><xdr:clientData/></xdr:twoCellAnchor>`
	f.Pkg.Store(part, []byte(strings.Replace(was, "</xdr:wsDr>", groupAnchor+"</xdr:wsDr>", 1)))
	assert.NoError(t, f.DeleteChart("Sheet1", "D2"))
	assert.NotEmpty(t, f.readXML("xl/charts/chart1.xml"), "chart still used by group must stay")
	assert.Contains(t, string(f.readXML("xl/drawings/_rels/drawing1.xml.rels")), "rId1")
}

func TestChartInIgnoresShapeTextAndComments(t *testing.T) {
	assert.Empty(t, chartIn(`<xdr:sp><xdr:txBody><a:p><a:r><a:t><c:chart r:id="rId1"/></a:t></a:r></a:p></xdr:txBody></xdr:sp>`))
	assert.Empty(t, chartIn(`<xdr:graphicFrame><!-- <c:chart r:id="rId1"/> --></xdr:graphicFrame>`))
	assert.Empty(t, chartIn(`<xdr:grpSp><xdr:graphicFrame><c:chart r:id="rId1"/></xdr:graphicFrame></xdr:grpSp>`))
	assert.Equal(t, "rId2", chartIn(`<xdr:graphicFrame><c:chart r:id='rId2'/></xdr:graphicFrame>`))
}

func TestDrawingPartAndChartPartNormalization(t *testing.T) {
	assert.Empty(t, drawingPart(""))
	assert.Equal(t, "xl/drawings/drawing1.xml", drawingPart("../drawings/../drawings/drawing1.xml"))
	assert.Equal(t, "xl/worksheets/drawings/drawing1.xml", drawingPart("drawings/drawing1.xml"))

	f := NewFile()
	rels := "xl/drawings/_rels/drawing1.xml.rels"
	f.Relationships.Store(rels, &xlsxRelationships{Relationships: []xlsxRelationship{
		{ID: "rId1", Target: "https://evil.example/c.xml", TargetMode: "External"},
		{ID: "rId2", Target: "/xl/charts/../charts/chart1.xml"},
	}})
	assert.Empty(t, f.chartPart(rels, "rId1"))
	assert.Equal(t, "xl/charts/chart1.xml", f.chartPart(rels, "rId2"))
}

// Past the cells that are looked at, numbers are still numbers.
func TestManyNumbersAreNumbers(t *testing.T) {
	f := NewFile()
	many := make([]any, mostLooked+1)
	for i := range many {
		many[i] = i
	}
	assert.NoError(t, f.SetSheetCol("Sheet1", "A1", &many))
	assert.True(t, allNumbers(f, "Sheet1!$A$1:$A$1048576"))
	assert.NoError(t, f.SetCellValue("Sheet1", "A9", "nine"))
	assert.False(t, allNumbers(f, "Sheet1!$A$1:$A$1048576"))
}

func allNumbers(f *File, ref string) bool {
	numbers, texts := f.whatIsIn(ref)
	return numbers && !texts
}

func recalculated(t *testing.T, f *File) string {
	t.Helper()
	_, err := f.Recalculate(context.Background())
	assert.NoError(t, err)
	return string(f.readXML("xl/charts/chart1.xml"))
}

// What is along a chart may be written after it, or be worked out.
func TestNamesAndNumbersAreWhatTheyAreNow(t *testing.T) {
	f := withRows(t, 1, 2)
	assert.NoError(t, f.AddChart("Sheet1", "D2", aChartOf(Col)))
	assert.NoError(t, f.SetSheetCol("Sheet1", "A2", &[]any{"Jan", "Feb"}))
	assert.Contains(t, recalculated(t, f), `<cat><strRef><f>Sheet1!$A$2:$A$3</f><strCache><ptCount val="2"/><pt idx="0"><v>Jan</v></pt><pt idx="1"><v>Feb</v></pt></strCache></strRef></cat>`)
	assert.NoError(t, f.SetSheetCol("Sheet1", "A2", &[]any{2025, 2026}))
	assert.Contains(t, recalculated(t, f), `<cat><numRef><f>Sheet1!$A$2:$A$3</f><numCache><formatCode>General</formatCode><ptCount val="2"/><pt idx="0"><v>2025</v></pt>`)

	f = withRows(t)
	assert.NoError(t, f.SetCellFormula("Sheet1", "A2", "1.5*2"))
	assert.NoError(t, f.SetCellFormula("Sheet1", "A3", "A2+6"))
	assert.NoError(t, f.AddChart("Sheet1", "D2", aChartOf(Scatter)))
	assert.Contains(t, recalculated(t, f), `<xVal><numRef><f>Sheet1!$A$2:$A$3</f><numCache><formatCode>General</formatCode><ptCount val="2"/><pt idx="0"><v>3</v></pt>`)

	// 01 is a name, and an error is neither
	assert.NoError(t, f.SetCellFormula("Sheet1", "A2", `TEXT(1,"00")`))
	assert.Contains(t, recalculated(t, f), "<xVal><strRef>")
	assert.NoError(t, f.SetCellFormula("Sheet1", "A2", "NA()"))
	assert.NoError(t, f.SetCellFormula("Sheet1", "A3", "7"))
	assert.Contains(t, recalculated(t, f), "<xVal><numRef>")
}

// Whole columns and whole rows are drawn as far as they have something.
func TestChartOfWholeColumnsAndRows(t *testing.T) {
	f := withRows(t, 1.5, 9)
	assert.NoError(t, f.SetCellValue("Sheet1", "A1", 0))
	assert.NoError(t, f.SetCellValue("Sheet1", "B1", 5))
	assert.NoError(t, f.AddChart("Sheet1", "D2", &Chart{Type: Scatter, Series: []ChartSeries{{Categories: "Sheet1!$A:$A", Values: "Sheet1!$B:$B"}, {Values: "Sheet1!$3:$3"}}}))
	got := recalculated(t, f)
	assert.Contains(t, got, `<f>Sheet1!$A:$A</f><numCache><formatCode>General</formatCode><ptCount val="3"/><pt idx="0"><v>0</v></pt><pt idx="1"><v>1.5</v></pt><pt idx="2"><v>9</v></pt>`)
	assert.Contains(t, got, `<f>Sheet1!$B:$B</f><numCache><formatCode>General</formatCode><ptCount val="3"/>`)
	assert.Contains(t, got, `<f>Sheet1!$3:$3</f><numCache><formatCode>General</formatCode><ptCount val="2"/><pt idx="0"><v>9</v></pt><pt idx="1"><v>20</v></pt>`)
}

func TestMergedCellsAreDrawnOnce(t *testing.T) {
	f := withRows(t, "Jan", "Feb")
	assert.NoError(t, f.MergeCell("Sheet1", "B2", "B3"))
	assert.NoError(t, f.AddChart("Sheet1", "D2", aChartOf(Col)))
	assert.Contains(t, recalculated(t, f), `<ptCount val="2"/><pt idx="0"><v>10</v></pt></numCache>`)
}

// Something at the end of the sheet, or out of it, does not hide the others.
func TestDrawnAtTheEndOfTheSheet(t *testing.T) {
	f := withRows(t, "Jan", "Feb")
	for _, cell := range []string{"D2", "XFD1", "A1048576"} {
		assert.NoError(t, f.AddChart("Sheet1", cell, aChartOf(Col)))
	}
	all, err := f.GetDrawn("Sheet1")
	assert.NoError(t, err)
	if assert.Len(t, all, 3) {
		assert.Equal(t, "XFD1", all[1].From)
		assert.Equal(t, "A1048576", all[2].From)
	}
	assert.Equal(t, "A1", cornerCell(-5, -1))
	assert.Equal(t, "XFD1048576", cornerCell(99999, 9999999))
}

func TestFormatsOfEachCountry(t *testing.T) {
	assert.Equal(t, "mm-dd-yy", ofItsCountry(31))
	assert.Equal(t, "mm-dd-yy", ofItsCountry(57))
	assert.Equal(t, builtInNumFmt[20], ofItsCountry(33))
	assert.Empty(t, ofItsCountry(5))
}

func TestChartsOfAbsoluteAnchorsStay(t *testing.T) {
	f := again(t, oneChart(t))
	const part = "xl/drawings/drawing1.xml"
	was := string(f.readXML(part))
	frame := regexp.MustCompile(`(?s)<xdr:graphicFrame.*</xdr:graphicFrame>`).FindString(was)
	f.Pkg.Store(part, []byte(strings.Replace(was, "</xdr:wsDr>", `<xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="9" cy="9"/>`+frame+`<xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>`, 1)))
	assert.NoError(t, f.DeleteChart("Sheet1", "D2"))
	assert.NotEmpty(t, f.readXML("xl/charts/chart1.xml"))
}

func TestHugeNumbersOfParts(t *testing.T) {
	f := oneChart(t)
	f.Pkg.Store("xl/charts/chart99999999999999999999.xml", []byte("<chartSpace/>"))
	assert.Equal(t, 1, f.lastChart())
}

// A cell that is none leaves the sheet as it was.
func TestAddChartNowhere(t *testing.T) {
	f := withRows(t, "Jan", "Feb")
	assert.Error(t, f.AddChart("Sheet1", "D", aChartOf(Col)))
	ws, err := f.workSheetReader("Sheet1")
	assert.NoError(t, err)
	assert.Nil(t, ws.Drawing)
}

// Things drawn in many sheets at once each have their own drawing.
func TestDrawingsMadeTogether(t *testing.T) {
	f := NewFile()
	names := []string{"Sheet1"}
	for _, n := range strings.Split("abcdefghijk", "") {
		_, err := f.NewSheet(n)
		assert.NoError(t, err)
		names = append(names, n)
	}
	var done sync.WaitGroup
	for _, n := range names {
		done.Go(func() {
			assert.NoError(t, f.AddPicture(n, "B2", "test/images/excel.png", nil))
			_, err := f.GetDrawn(n)
			assert.NoError(t, err)
		})
	}
	done.Wait()
	parts := map[string]bool{}
	for _, n := range names {
		ws, err := f.workSheetReader(n)
		assert.NoError(t, err)
		parts[f.drawingOf(ws, n)] = true
	}
	assert.Len(t, parts, len(names))
}

// A picture goes from a drawing the sheet names from the root of the file.
func TestDeletePictureOfARootedDrawing(t *testing.T) {
	f := NewFile()
	assert.NoError(t, f.AddPicture("Sheet1", "B2", "test/images/excel.png", nil))
	f = again(t, f)
	const rels = "xl/worksheets/_rels/sheet1.xml.rels"
	f.Pkg.Store(rels, bytes.Replace(f.readXML(rels), []byte("../drawings/"), []byte("/xl/drawings/"), 1))
	assert.NoError(t, f.DeletePicture("Sheet1", "B2"))
	all, err := f.GetDrawn("Sheet1")
	assert.NoError(t, err)
	assert.Empty(t, all)
}
