package spreadsheets

import (
	"fmt"
	"math/rand"
	"strconv"
	"strings"
	"testing"
	"time"

	"github.com/stretchr/testify/assert"
)

func assertLink(t *testing.T, f *File, cell, want string) {
	t.Helper()
	ok, target, err := f.GetCellHyperLink("Sheet1", cell)
	assert.NoError(t, err)
	assert.Equal(t, want != "", ok, cell)
	assert.Equal(t, want, target, cell)
}

// Other programs call the relations as they like, and two links may have
// the same one.
func TestLinksOfOthers(t *testing.T) {
	made := func() *File {
		f := NewFile()
		for i, to := range []string{"https://one.example", "https://two.example"} {
			assert.NoError(t, f.SetCellHyperLink("Sheet1", "A"+strconv.Itoa(i+1), to, "External"))
		}
		f = rezipped(t, f, "xl/worksheets/_rels/sheet1.xml.rels", `Id="rId1"`, `Id="link-a"`)
		return rezipped(t, f, "xl/worksheets/sheet1.xml", `"rId1"`, `"link-a"`, `</hyperlinks>`, `<hyperlink ref="A3" r:id="link-a"/><hyperlink ref="C1:D9" r:id="rId2"/></hyperlinks>`)
	}
	f := made()
	assertLink(t, f, "A1", "https://one.example")
	assertLink(t, f, "A3", "https://one.example")
	assertLink(t, f, "D9", "https://two.example")
	assert.NoError(t, f.SetCellHyperLink("Sheet1", "A1", "https://new.example", "External"))
	for range 2 {
		assertLink(t, f, "A1", "https://new.example")
		assertLink(t, f, "A3", "https://one.example") // it is not of A1 alone
		f = rezipped(t, f, "")
	}
	assert.NoError(t, f.SetCellHyperLink("Sheet1", "A3", "https://newer.example", "External"))
	assertLink(t, f, "A3", "https://newer.example")
	f = rezipped(t, f, "")
	assertLink(t, f, "A3", "https://newer.example")

	// where a link led goes with the last one that has it
	f = made()
	assert.NoError(t, f.SetCellHyperLink("Sheet1", "A1", "Sheet1!B2", "Location"))
	f = rezipped(t, f, "")
	assertLink(t, f, "A1", "Sheet1!B2")
	assertLink(t, f, "A3", "https://one.example")
	assert.NoError(t, f.SetCellHyperLink("Sheet1", "A3", "", "None"))
	assert.NoError(t, f.SetCellHyperLink("Sheet1", "A3", "", "None"))
	f = rezipped(t, f, "")
	assertLink(t, f, "A3", "")
	assertLink(t, f, "A2", "https://two.example")
	assert.Empty(t, partsWith(f, "one.example"))

	// rows
	f = made()
	assert.NoError(t, f.InsertRows("Sheet1", 2, 1))
	assertLink(t, f, "A1", "https://one.example")
	assertLink(t, f, "A3", "https://two.example")
	assertLink(t, f, "A4", "https://one.example")
	assertLink(t, f, "D10", "https://two.example")
	assert.NoError(t, f.SetCellHyperLink("Sheet1", "A4", "https://four.example", "External"))
	assertLink(t, f, "A4", "https://four.example")
	assert.NoError(t, f.RemoveCol("Sheet1", "C"))
	assert.NoError(t, f.RemoveCol("Sheet1", "C"))
	assert.NoError(t, f.RemoveRow("Sheet1", 1))
	f = rezipped(t, f, "")
	assert.Empty(t, partsWith(f, "#REF!"))
	assertLink(t, f, "A2", "https://two.example")
	assertLink(t, f, "A3", "https://four.example")

	// what is not a link leaves nothing: <hyperlinks/> is a file Excel repairs
	f = NewFile()
	assert.Error(t, f.SetCellHyperLink("Sheet1", "A1", "x", "Other"))
	assert.NoError(t, f.SetCellHyperLink("Sheet1", "A1", "", "None"))
	assert.Empty(t, partsWith(rezipped(t, f, ""), "hyperlinks"))
}

// These took the square of how many there are.
func TestManyOfThem(t *testing.T) {
	const n = 10000
	f, start := NewFile(), time.Now()
	for row := 1; row <= n; row++ {
		at := strconv.Itoa(row)
		assert.NoError(t, f.SetCellRichText("Sheet1", "A"+at, []RichTextRun{{Text: "bold " + strconv.Itoa(row%(n/2)), Font: &Font{Bold: true}}}))
		assert.NoError(t, f.SetCellHyperLink("Sheet1", "A"+at, "https://example.org/"+at, "External"))
	}
	ws, err := f.workSheetReader("Sheet1")
	assert.NoError(t, err)
	ws.MergeCells = &xlsxMergeCells{}
	for row := 1; row <= n; row++ {
		ws.MergeCells.Cells = append(ws.MergeCells.Cells, &xlsxMergeCell{Ref: fmt.Sprintf("C%d:D%d", row, row)})
	}
	f = rezipped(t, f, "")
	assert.Less(t, time.Since(start), 20*time.Second) // some 0.7 s; it was half a minute
	assertCell(t, f, "Sheet1", "A5001", "bold 1")
	assertLink(t, f, "A10000", "https://example.org/10000")
	sst, err := f.sharedStringsReader()
	assert.NoError(t, err)
	assert.Len(t, sst.SI, n/2, "the same text, the same format: once")
}

// A text with a format takes the place of all the cell had.
func TestRichTextOverAll(t *testing.T) {
	f := NewFile()
	runs := []RichTextRun{{Text: "plain, "}, {Text: "bold", Font: &Font{Bold: true}}}
	assert.NoError(t, f.SetCellFormula("Sheet1", "A1", "1+1"))
	assert.NoError(t, f.SetCellRichText("Sheet1", "A1", runs))
	formula, err := f.GetCellFormula("Sheet1", "A1")
	assert.NoError(t, err)
	assert.Empty(t, formula)
	f = rezipped(t, f, "")
	assertCell(t, f, "Sheet1", "A1", "plain, bold")
	assert.NoError(t, f.SetCellRichText("Sheet1", "A2", runs)) // the one of the file is found
	assert.NoError(t, f.SetCellRichText("Sheet1", "A3", runs[:1]))
	assert.NoError(t, f.SetCellValue("Sheet1", "A1", 1))
	assert.NoError(t, f.SetCellValue("Sheet1", "A2", 1))
	f = rezipped(t, f, "")
	assert.Empty(t, partsWith(f, "bold"))
	assertCell(t, f, "Sheet1", "A3", "plain, ")
	assert.NoError(t, f.SetCellRichText("Sheet1", "A4", runs)) // and after it was forgotten
	f = rezipped(t, f, "")
	assertCell(t, f, "Sheet1", "A4", "plain, bold")
}

// apart is what comparing each with each says.
func TestApart(t *testing.T) {
	random, both := rand.New(rand.NewSource(1)), [2]int{}
	for range 5000 {
		var ranges [][]int
		for range 2 + random.Intn(6) {
			x, y := random.Intn(12)+1, random.Intn(12)+1
			ranges = append(ranges, []int{x, y, x + random.Intn(4), y + random.Intn(4)})
		}
		want := true
		for i := range ranges {
			for j := range i {
				want = want && !isOverlap(ranges[i], ranges[j])
			}
		}
		if want {
			both[0]++
		} else {
			both[1]++
		}
		assert.Equal(t, want, apart(ranges), "%v", ranges)
	}
	assert.NotZero(t, both[0])
	assert.NotZero(t, both[1])
}

// The list of the sheets in the properties of a file goes when it is no more
// true, and stays as it is when it is.
func TestTitlesForgotten(t *testing.T) {
	made := func() *File {
		f := NewFile()
		for _, name := range []string{"Secret plan", "R&D"} {
			_, err := f.NewSheet(name)
			assert.NoError(t, err)
		}
		assert.NoError(t, f.SetDefinedName(&DefinedName{Name: "rate", RefersTo: "Sheet1!$A$1"}))
		f.saveFileList(defaultXMLPathDocPropsApp, []byte(`<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Application>Microsoft Excel</Application><HeadingPairs><vt:vector size="4" baseType="variant"><vt:variant><vt:lpstr>Fogli di lavoro</vt:lpstr></vt:variant><vt:variant><vt:i4>3</vt:i4></vt:variant></vt:vector></HeadingPairs><TitlesOfParts><vt:vector size="5" baseType="lpstr"><vt:lpstr>Sheet1</vt:lpstr><vt:lpstr>Secret plan</vt:lpstr><vt:lpstr>R&amp;D</vt:lpstr><vt:lpstr>rate</vt:lpstr><vt:lpstr>'Secret plan'!Area_stampa</vt:lpstr></vt:vector></TitlesOfParts><Company>ACME</Company></Properties>`))
		return f
	}
	f := made()
	assert.NoError(t, f.SetCellValue("Sheet1", "A1", 1))
	assert.Equal(t, []string{"docProps/app.xml"}, partsWith(rezipped(t, f, ""), "Area_stampa"))
	for name, change := range map[string]func(*File) error{
		"renamed":   func(f *File) error { return f.SetSheetName("Secret plan", "Plan") },
		"taken out": func(f *File) error { return f.DeleteSheet("Secret plan") },
		"put in":    func(f *File) error { _, err := f.NewSheet("More"); return err },
		"a name":    func(f *File) error { return f.DeleteDefinedName(&DefinedName{Name: "rate"}) },
	} {
		f := made()
		assert.NoError(t, change(f), name)
		f = rezipped(t, f, "")
		app := string(f.readXML(defaultXMLPathDocPropsApp))
		assert.NotContains(t, app, "Secret", name)
		assert.NotContains(t, app, "HeadingPairs", name)
		props, err := f.GetAppProps()
		assert.NoError(t, err)
		assert.Equal(t, "ACME", props.Company, name)
	}
}

// How cells were sorted, and those that are watched, go with them.
func TestSortsAndWatchesMove(t *testing.T) {
	sort := `<sortState xmlns:x="u" ref="A2:B5"><sortCondition descending="1" ref="B2:B5"/></sortState>`
	made := func(sort string) *File {
		f := NewFile()
		assert.NoError(t, f.SetSheetCol("Sheet1", "A1", &[]any{"h", 1, 2, 3, 4}))
		assert.NoError(t, f.SetSheetCol("Sheet1", "D1", &[]any{"h", 1, 2, 3, 4}))
		assert.NoError(t, f.AutoFilter("Sheet1", "A1:B5", nil))
		assert.NoError(t, f.AddTable("Sheet1", &Table{Range: "D1:E5", Name: "T"}))
		f = rezipped(t, f, "xl/worksheets/sheet1.xml", `<autoFilter ref="$A$1:$B$5"></autoFilter>`, `<autoFilter ref="A1:B5">`+sort+`</autoFilter><cellWatches><cellWatch r="B3"/><cellWatch r="B9"/></cellWatches>`)
		return rezipped(t, f, "xl/tables/table1.xml", `<tableColumns`, strings.NewReplacer("A2", "D2", "B2", "E2", "B5", "E5").Replace(sort)+`<tableColumns`)
	}
	f := made(sort)
	assert.NoError(t, f.InsertRows("Sheet1", 1, 2))
	f = rezipped(t, f, "")
	for _, now := range []string{`ref="A4:B7"><sortCondition descending="1" ref="B4:B7"`, `ref="D4:E7"><sortCondition descending="1" ref="E4:E7"`, `<cellWatch r="B5"`, `<cellWatch r="B11"`} {
		assert.Len(t, partsWith(f, now), 1, now)
	}
	assert.NoError(t, f.RemoveRow("Sheet1", 5))
	assert.NoError(t, f.RemoveCol("Sheet1", "E"))
	f = rezipped(t, f, "")
	assert.Len(t, partsWith(f, `<sortState ref="A4:B6"`), 1)
	assert.Empty(t, partsWith(f, `<sortState ref="D`)) // the column it was by is no more
	assert.Empty(t, partsWith(f, `"B5"`))
	assert.Len(t, partsWith(f, `<cellWatch r="B10"`), 1)

	// a name of a space that would no more be declared makes no file
	f = made(`<sortState xmlns:x="u" ref="A2:B5"><x:sortCondition ref="B2:B5"/></sortState>`)
	assert.NoError(t, f.SetCellValue("Sheet1", "D1", "another"))
	f = rezipped(t, f, "")
	assert.Empty(t, partsWith(f, "x:sort"))
}
