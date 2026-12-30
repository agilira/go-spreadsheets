package spreadsheets

import (
	"context"
	"testing"

	"github.com/stretchr/testify/assert"
)

const (
	aChart = `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart>`
	months = `<c:strRef><c:f>Sheet1!$A$2:$A$4</c:f><c:strCache><c:ptCount val="3"/><c:pt idx="0"><c:v>Jan</c:v></c:pt><c:pt idx="1"><c:v>Feb</c:v></c:pt><c:pt idx="2"><c:v>Mar</c:v></c:pt></c:strCache></c:strRef>`
	sales  = `<c:numRef><c:f>Sheet1!$B$2:$B$4</c:f><c:numCache><c:formatCode>0.0</c:formatCode><c:ptCount val="3"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1" formatCode="0%"><c:v>2.0</c:v></c:pt><c:pt idx="2"><c:v>3</c:v></c:pt></c:numCache></c:numRef>`
)

// chartAfter gives what a chart has after its workbook is worked out.
func chartAfter(t *testing.T, chart string, change func(*File)) string {
	t.Helper()
	f := NewFile()
	assert.NoError(t, f.SetSheetCol("Sheet1", "A2", &[]any{"Jan", "Feb", "Mar"}))
	assert.NoError(t, f.SetSheetCol("Sheet1", "B2", &[]any{1, 2, 3}))
	f.Pkg.Store("xl/charts/chart1.xml", []byte(chart))
	change(f)
	_, err := f.Recalculate(context.Background())
	assert.NoError(t, err)
	return string(f.readXML("xl/charts/chart1.xml"))
}

func TestChartFollowsItsCells(t *testing.T) {
	chart := aChart + months + sales + `</c:chart></c:chartSpace>`
	assert.Equal(t, chart, chartAfter(t, chart, func(*File) {}), "nothing changed")
	got := chartAfter(t, chart, func(f *File) {
		assert.NoError(t, f.SetCellValue("Sheet1", "A2", "R&D"))
		assert.NoError(t, f.SetCellFormula("Sheet1", "B3", "B2*20"))
		assert.NoError(t, f.SetCellValue("Sheet1", "B4", nil))
	})
	assert.Contains(t, got, `<c:strCache><c:ptCount val="3"/><c:pt idx="0"><c:v>R&amp;D</c:v></c:pt><c:pt idx="1"><c:v>Feb</c:v></c:pt>`)
	assert.Contains(t, got, `<c:numCache><c:formatCode>0.0</c:formatCode><c:ptCount val="3"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1" formatCode="0%"><c:v>20</c:v></c:pt></c:numCache>`)
	got = chartAfter(t, chart, func(f *File) {
		assert.NoError(t, f.SetCellValue("Sheet1", "B3", "none"))
		assert.NoError(t, f.SetCellFormula("Sheet1", "B4", "NA()"))
	})
	assert.Contains(t, got, `<c:pt idx="1" formatCode="0%"><c:v>0</c:v></c:pt><c:pt idx="2"><c:v>#N/A</c:v></c:pt>`)
}

func TestChartAndHiddenRows(t *testing.T) {
	hide := func(f *File) { assert.NoError(t, f.SetRowVisible("Sheet1", 3, false)) }
	two := `<c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1" formatCode="0%"><c:v>3</c:v></c:pt></c:numCache>`
	assert.Contains(t, chartAfter(t, aChart+sales+`<c:plotVisOnly val="1"/></c:chart></c:chartSpace>`, hide), two)
	all := aChart + sales + `<c:plotVisOnly val="0"/></c:chart></c:chartSpace>`
	assert.Equal(t, all, chartAfter(t, all, hide))
}

func TestChartOfLabelsOnLevels(t *testing.T) {
	chart := aChart + `<c:multiLvlStrRef><c:f>Sheet1!$A$2:$B$4</c:f><c:multiLvlStrCache><c:ptCount val="3"/><c:lvl><c:pt idx="0"><c:v>9</c:v></c:pt></c:lvl><c:lvl><c:pt idx="0"><c:v>Old</c:v></c:pt></c:lvl></c:multiLvlStrCache></c:multiLvlStrRef></c:chart></c:chartSpace>`
	got := chartAfter(t, chart, func(*File) {})
	assert.Contains(t, got, `<c:ptCount val="3"/><c:lvl><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt><c:pt idx="2"><c:v>3</c:v></c:pt></c:lvl><c:lvl><c:pt idx="0"><c:v>Jan</c:v></c:pt>`)
}

// What is not cells of a sheet there stays as it is.
func TestChartOfOtherThings(t *testing.T) {
	for _, ref := range []string{"[1]Sheet1!$B$2:$B$4", "Gone!$B$2:$B$4", "Sheet1!Sales", "(Sheet1!$B$2,Sheet1!$B$4)", "Sheet1!$B:$B", "#REF!", "Sheet1!$A$2:$B$4"} {
		chart := aChart + `<c:numRef><c:f>` + ref + `</c:f><c:numCache><c:ptCount val="1"/><c:pt idx="0"><c:v>7</c:v></c:pt></c:numCache></c:numRef></c:chart></c:chartSpace>`
		assert.Equal(t, chart, chartAfter(t, chart, func(*File) {}), ref)
	}
}
