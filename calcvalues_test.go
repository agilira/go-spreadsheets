// Copyright (c) 2026 AGILira - A. Giordano
// SPDX-License-Identifier: BSD-3-Clause

package spreadsheets

import (
	"archive/zip"
	"bytes"
	"context"
	"encoding/binary"
	"fmt"
	"strings"
	"testing"
	"time"

	"github.com/stretchr/testify/assert"
)

// ofSheet is a workbook whose first worksheet has that data, as a file
// written by another program would have it.
func ofSheet(t testing.TB, data string) *File {
	t.Helper()
	f := NewFile()
	b, err := f.WriteToBuffer()
	assert.NoError(t, err)
	f, err = OpenReader(bytes.NewReader(b.Bytes()))
	assert.NoError(t, err)
	f.Pkg.Store("xl/worksheets/sheet1.xml", []byte(`<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>`+data+`</sheetData></worksheet>`))
	return f
}

const valuesData = `<row r="1"><c r="A1"><v>10</v></c><c r="B1"><v>1</v></c><c r="C1" t="inlineStr"><is><t>x</t></is></c><c r="D1" t="b"><v>1</v></c><c r="E1" t="inlineStr"><is><t>12</t></is></c><c r="G1" t="inlineStr"><is><t>Rossi</t></is></c><c r="J1"><f>%s</f><v>%s</v></c></row>
<row r="2"><c r="A2"><v>20</v></c><c r="B2"><v>2</v></c><c r="D2" t="str"><f>""</f><v></v></c><c r="G2" t="inlineStr"><is><t>Bianchi</t></is></c></row>
<row r="3"><c r="A3"><v>30</v></c><c r="B3"><v>3</v></c><c r="C3" t="e"><v>#N/A</v></c><c r="G3" t="inlineStr"><is><t>rossi</t></is></c></row>
<row r="4"><c r="A4"><f>SUBTOTAL(9,A1:A3)</f><v>60</v></c></row>`

var escaped = strings.NewReplacer("&", "&amp;", "<", "&lt;", ">", "&gt;")

func TestFormulaValues(t *testing.T) {
	for formula, want := range map[string]string{
		"ROUNDDOWN(53.08,2)": "53.08", "ROUNDDOWN(1.2,1)": "1.2", "ROUNDDOWN(-1.29,1)": "-1.2", "ROUNDUP(1.2,1)": "1.2",
		"ROUNDUP(1.21,1)": "1.3", "ROUNDUP(3,-2)": "100", "ROUND(111867.135,2)": "111867.14", "ROUND(1.005,2)": "1.01",
		"ROUND(1234.5678,2)": "1234.57", "ROUND(-2.5,0)": "-3", "ROUND(1250,-2)": "1300", "ROUND(49,-2)": "0", "ROUND(50,-2)": "100",
		"FLOOR(1.2,0.1)": "1.2", "FLOOR(0.7,0.1)": "0.7", "CEILING(1.1,0.1)": "1.1", "FLOOR.MATH(0.7,0.1)": "0.7",
		"TEXT(1.005,\"0.00\")": "1.01", "FIXED(1.005,2)": "1.01",
		"EDATE(46385,1)": "46416", "EDATE(46385,-12)": "46020", "EDATE(DATE(2026,10,31),4)": "46446", "EDATE(DATE(2026,12,31),12)": "46752",
		"TIME(25,0,0)=1/24": "TRUE", "DATE(26,1,1)": "9498", "TRIM(\"  a   b \")": "a b",
		"INDIRECT(\"A1\")+1": "11", "SUM(INDIRECT(\"A1:A3\"))": "60", "SUM(INDIRECT(\"amt\"))": "60", "INDIRECT(\"Sheet1!A2\")": "20",
		"INDIRECT(\"R2C1\",FALSE)": "20", "INDIRECT(\"nothing\")": "#REF!",
		"TREND(A1:A3,B1:B3,4)": "40", "ROUND(GROWTH(A1:A3,B1:B3,4),4)": "54.5136",
		"AGGREGATE(9,0,A1:A4)": "60", "AGGREGATE(9,4,A1:A4)": "120", "AGGREGATE(9,4,A1:C3)": "#N/A", "AGGREGATE(9,6,A1:C3)": "66",
		"AGGREGATE(14,6,A1:A3/(B1:B3>1),1)": "30",
		"LOOKUP(9.99E+307,A:A)":             "60", "LOOKUP(2,1/(G1:G3=\"Bianchi\"),A1:A3)": "20", "LOOKUP(5,A1:A3)": "#N/A",
		"XLOOKUP(25,A1:A3,B1:B3,\"no\",-1)": "2", "XLOOKUP(25,A1:A3,B1:B3,\"no\",1)": "3", "XLOOKUP(5,A1:A3,B1:B3,\"no\",-1)": "no",
		"XLOOKUP(35,A1:A3,B1:B3,\"no\",-1)": "3", "VLOOKUP(12,E1:E1,1,0)": "#N/A", "VLOOKUP(2,CHOOSE({1,2},B1:B3,A1:A3),2,0)": "20",
		"SUM(INDEX(A1:A3,{1,3}))": "40", "COUNTA(C3)": "1", "COUNTA(D2)": "1", "COUNTA(A1:C3)": "8", "SUBTOTAL(3,A1:C3)": "8",
		"AVERAGEA(C1:C2,3)": "1.5", "MINA(A1:A3,C1)": "0", "100*lordo": "122",
		"SUMPRODUCT(BINOM.DIST(B1:B3,10,0.5,FALSE))":       "0.1708984375",
		"ROUND(SUMPRODUCT(POISSON.DIST(B1:B3,2,FALSE)),4)": "0.7218",
		"GCD(A1:A3)":                        "10",
		"LCM(A1:A3)":                        "60",
		"MULTINOMIAL(B1:B3)":                "60",
		"ROUND(HARMEAN(A1:A3),4)":           "16.3636",
		"ROUND(HARMEAN(A1,A2,A3),4)":        "16.3636",
		"ROUND(AVEDEV(A1:A3),4)":            "6.6667",
		"IMSUM(B1:B3)":                      "6",
		"COUNTIF(A1:A3,\">0:30\")":          "3",
		"SUMIFS(A1:A3,A1:A3,\"<2020-1-1\")": "60",
		"MONTH(Z1)":                         "1",
		"YEAR(Z1)":                          "1900",
		"DAY(Z1)":                           "0",
		"EDATE(Z1,1)":                       "31",
		"EOMONTH(Z1,0)":                     "31",
		"SUM(LOOKUP({10,20},A1:A3,B1:B3))":  "3",
		"SUM(AGGREGATE(14,6,A1:A3,{1,2}))":  "50",
		"SUM(XLOOKUP({10,30},A1:A3,B1:B3))": "4",
		"MATCH(12,E1:E3,0)":                 "#N/A",
		"MATCH(\"10\",A1:A3,0)":             "#N/A",
		"MATCH(\"20\",A1:A3)":               "#N/A",
		"VLOOKUP(1,D1:E3,2,0)":              "#N/A",
		"XLOOKUP(1,D1:D3,A1:A3)":            "#N/A",
		"MATCH(\"ross*\",G1:G3,0)":          "1",
		"MATCH(25,A1:A3)":                   "2",
		"MATCH(\">5\",A1:A3,0)":             "#N/A",
		"ISNUMBER(D1)":                      "FALSE",
		"UNICODE(\"€\")":                    "8364",
		"CODE(\"è\")":                       "232",
		"CODE(\"€\")":                       "128",
		"CHAR(128)":                         "€",
		"CODE(\"\")":                        "#VALUE!",
		"FIXED(1234.567)":                   "1,234.57",
		"SEARCH(\"~*\",\"a*b\")":            "2",
		"SEARCH(\"b~?\",\"aab?\",2)":        "3",
		"FORMULATEXT(A4)":                   "=SUBTOTAL(9,A1:A3)",
		"FORMULATEXT(A1)":                   "#N/A",
		"ADDRESS(1,2,1,TRUE,\"S 2\")":       "'S 2'!$B$1",
		"PRODUCT(G1:G3)":                    "0",
		"BASE(-1,2)":                        "#NUM!",
		"AVERAGEA(A1:A3,\"x\")":             "#VALUE!",
		"CEILING(5,0)":                      "0",
		"CEILING.MATH(5,0)":                 "0",
		"FLOOR.MATH(5,0)":                   "0",
		"FLOOR(5,0)":                        "#DIV/0!",
		"ROUND(DURATION(43282,54058,0.08,0.09,2,1),5)":  "10.91915",
		"ROUND(MDURATION(39448,42370,0.08,0.09,2,1),5)": "5.73567",
		"AMORDEGRC(2400,39679,39813,300,1,0.15,1)":      "776",
		"AMORLINC(2400,39679,39813,300,1,0.15,1)":       "360",
		"\"é\"<\"z\"":                         "TRUE",
		"MATCH(\"m\",{\"a\",\"é\",\"z\"},1)":  "2",
		"\"perché\"=\"perche\"":               "FALSE",
		"MONTH(\"2026/12/29\")":               "12",
		"DATEVALUE(\"2026/1/9\")":             "46031",
		"TEXT(\"2026-12-29\",\"dd/mm/yyyy\")": "29/12/2026",
		"TEXT(\"2026-12-29\",\"@\")":          "2026-12-29",
		"TEXT(Z1,\"mm\")":                     "01", "HOUR(0.9999999)": "0", "SECOND(0.0001)": "9", "TIME(1.9,0,0)*24": "1",
		"RANK(20,A1:A3)": "2", "RANK(20,A1:A3,1)": "2", "RANK(30,A1:A3)": "1", "_xlfn.RANK.AVG(1,{1;1;3},1)": "1.5", "RANK(4,A1:A3)": "#N/A",
		"PERCENTILE(A1:A3,2)": "#NUM!", "INDEX(A1:A3,-1)": "#VALUE!", "WEEKDAY(46385,4)": "#NUM!", "CEILING(5,-2)": "#NUM!",
		"SUMPRODUCT(N(A1:A3))": "10", "SUMPRODUCT(N(A1:A3>10))": "2", "ISREF(A1)": "TRUE", "ISREF(1)": "FALSE",
		"_xlfn.NUMBERVALUE(\"1.234,56\",\",\",\".\")": "1234.56", "_xlfn.NUMBERVALUE(\" 3 5% \")": "0.35", "_xlfn.NUMBERVALUE(\"x\")": "#VALUE!",
		"SUM(TREND(A1:A3,,{4;5}))": "90",
		"TIME(0,0,40000)":          "#NUM!",
		"COMBIN(5,6)":              "#NUM!",
		"VLOOKUP(10,A1:B3,0,0)":    "#VALUE!",
		"VLOOKUP(10,A1:B3,3,0)":    "#REF!",
		"A1+#REF!":                 "#REF!",
		"\"2026-12-29\"+1":         "46386", "\"10:30\"+0": "0.4375", "\"n/a\"+1": "#VALUE!", "SUM(Nope!A1)": "#REF!",
	} {
		f := ofSheet(t, fmt.Sprintf(valuesData, escaped.Replace(formula), ""))
		assert.NoError(t, f.SetDefinedName(&DefinedName{Name: "amt", RefersTo: "Sheet1!$A$1:$A$3"}))
		assert.NoError(t, f.SetDefinedName(&DefinedName{Name: "iva", RefersTo: "0.22"}))
		assert.NoError(t, f.SetDefinedName(&DefinedName{Name: "lordo", RefersTo: "iva+1"}))
		issues, err := f.Recalculate(context.Background())
		assert.NoError(t, err, formula)
		assert.Empty(t, issues, formula)
		got, _ := f.CalcCellValue("Sheet1", "J1")
		assert.Equal(t, want, got, formula)
	}
}

// What cannot be worked out is said, whatever hides it, and left as it was.
func TestFormulaUnknownSaid(t *testing.T) {
	for _, formula := range []string{
		"IFERROR(_xlfn.LET(_xlpm.x,1,_xlpm.x+1),0)", "IFERROR(FOO(C3),0)", "IFERROR(SUM(Vendite),0)", "IFERROR(\"29/12/2026\"+1,0)",
		"IFERROR(\"1,000\"+1,0)", "IFERROR(_xlfn.NUMBERVALUE(\"1,5\"),0)", "ISREF(INDEX(A1:A3,1))", "LARGE(A1:A3,1.5)", "SUM(INDEX(A1:B3,2))", "IFERROR(_xlfn.AGGREGATE(9,6,A1:A3*1),0)", "IFERROR(\"1 1/2\"+1,0)", "IFERROR(\"12/2026\"+0,0)", "IFERROR(DATEVALUE(\"12/29/2026\"),0)", "IFERROR(SUMPRODUCT(ROW(B:B)*(B:B>0)),0)", "IFERROR(INDIRECT(\"R[1]C\",FALSE),0)",
		"COUNTIF(A1:A3,\"<1 Jan 2020\")", "COUNTIF(A1:A3,\"<1,000\")", "SUMIFS(A1:A3,A1:A3,\"<01-gen-2030\")", "COUNTIF(A1:A3,\"$10\")", "COUNTIF(A1:A3,\"<31/12/2026\")", "TEXT(46385,\"gg/mm/aaaa\")", "SUMPRODUCT(CUMIPMT(A1:A3,2,3,1,1,0))", "SUMPRODUCT(N(INDIRECT(\"A\"&ROW(A1:A3))))",
	} {
		f := ofSheet(t, fmt.Sprintf(valuesData, escaped.Replace(formula), "7"))
		_, err := f.NewSheet("T")
		assert.NoError(t, err)
		assert.NoError(t, f.SetSheetRow("T", "A1", &[]string{"p"}))
		assert.NoError(t, f.SetCellValue("T", "A2", 5))
		assert.NoError(t, f.AddTable("T", &Table{Range: "A1:A2", Name: "Vendite"}))
		issues, err := f.Recalculate(context.Background())
		assert.NoError(t, err, formula)
		if assert.Len(t, issues, 1, formula) {
			assert.Equal(t, "J1", issues[0].Cell)
		}
		got, _ := f.GetCellValue("Sheet1", "J1")
		assert.Equal(t, "7", got, formula)
	}
}

// A what-if table, an array that now spreads further, a formula shared with
// none: said, with the cells that need them.
func TestFormulaCellsUnknown(t *testing.T) {
	f := ofSheet(t, `<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f t="dataTable" ref="B1:B2" dt2D="0" dtr="0" r1="A1"/><v>41</v></c><c r="C1"><f>B2+1</f><v>43</v></c></row>
<row r="2"><c r="A2"><v>2</v></c><c r="B2"><v>42</v></c><c r="D2"><f t="shared" si="7"/><v>9</v></c></row>
<row r="3"><c r="A3"><v>3</v></c></row>
<row r="4"><c r="A4" cm="1"><f t="array" ref="A4:A5">A1:A3*2</f><v>2</v></c></row><row r="5"><c r="A5"><v>4</v></c><c r="B5"><f>SUM(A4:A6)</f><v>6</v></c></row>`)
	issues, err := f.Recalculate(context.Background())
	assert.NoError(t, err)
	var cells []string
	for _, issue := range issues {
		cells = append(cells, issue.Cell)
		assert.ErrorIs(t, issue.Err, ErrFormulaUnknown)
	}
	assert.Equal(t, []string{"B1", "C1", "D2", "A4", "A5", "B5"}, cells)
	got, _ := f.GetCellValue("Sheet1", "B1")
	assert.Equal(t, "41", got)
}

func TestDates1904(t *testing.T) {
	f := NewFile()
	yes := true
	assert.NoError(t, f.SetWorkbookProps(&WorkbookPropsOptions{Date1904: &yes}))
	assert.NoError(t, f.SetCellValue("Sheet1", "A1", time.Date(2026, 12, 29, 0, 0, 0, 0, time.UTC)))
	for formula, want := range map[string]string{
		"YEAR(A1)": "2026", "MONTH(A1)": "12", "DAY(A1)": "29", "A1-DATE(2026,12,29)": "0", "EDATE(A1,1)-A1": "31",
		"A1-\"2026-12-28\"": "1", "NETWORKDAYS(A1,A1)": "1", "COUNTIF(A1,\"2026-12-29\")": "1", "COUNTIF(A1,\">2026-12-01\")": "1", "DAYS(\"2026-12-30\",A1)": "1", "YEAR(Z9)": "1904", "WORKDAY(A1,1)-A1": "1",
	} {
		assert.NoError(t, f.SetCellFormula("Sheet1", "B1", formula))
		got, err := f.CalcCellValue("Sheet1", "B1")
		assert.NoError(t, err, formula)
		assert.Equal(t, want, got, formula)
	}
}

// Setting the first cell of an array takes away the values of the others.
func TestArrayReplaced(t *testing.T) {
	f := ofSheet(t, `<row r="1"><c r="A1"><f t="array" ref="A1:A3">{1;2;3}</f><v>1</v></c></row><row r="2"><c r="A2"><v>2</v></c></row><row r="3"><c r="A3"><v>3</v></c></row>`)
	assert.NoError(t, f.SetCellValue("Sheet1", "A1", 5))
	assert.Equal(t, "5", calcOf(t, f, "SUM(A1:A3)"))
}

// Files made to fill the memory, or never to end.
func TestHostileFiles(t *testing.T) {
	var far, same, sums strings.Builder
	for i := 1; i <= 4000; i++ {
		fmt.Fprintf(&far, `<row r="%d"><c r="XFD%d"><f>1+1</f></c></row>`, i, i)
	}
	for range 100000 {
		same.WriteString(`<row r="1"><c r="A1"><f>B1+1</f></c></row>`)
	}
	for i := 1; i <= 1000; i++ { // more would pass the 10 seconds under -race
		fmt.Fprintf(&sums, `<row r="%d"><c r="A%d"><f>SUM(A%d:A1001)+1</f></c></row>`, i, i, i+1)
	}
	limit := func() context.Context {
		ctx, done := context.WithTimeout(context.Background(), 20*time.Second)
		t.Cleanup(done)
		return ctx
	}
	_, err := ofSheet(t, far.String()).Recalculate(limit())
	assert.Equal(t, errEmptyCells, err)
	begun := time.Now()
	_, err = ofSheet(t, same.String()).Recalculate(limit())
	assert.NoError(t, err)
	assert.Less(t, time.Since(begun), 10*time.Second)
	f := ofSheet(t, sums.String())
	issues, err := f.Recalculate(limit())
	assert.NoError(t, err)
	assert.Empty(t, issues)
	got, _ := f.GetCellValue("Sheet1", "A991")
	assert.Equal(t, "512", got) // 2^9, and so on up

	var packed bytes.Buffer
	z := zip.NewWriter(&packed)
	w, err := z.Create("xl/media/a.xml")
	assert.NoError(t, err)
	spaces := bytes.Repeat([]byte{' '}, 1<<20)
	for range 200 {
		_, err = w.Write(spaces)
		assert.NoError(t, err)
	}
	assert.NoError(t, z.Close())
	_, err = OpenReader(bytes.NewReader(packed.Bytes()))
	assert.Equal(t, ErrUnzipRatio, err)
}

// TestZipBombSheetAndLyingHeader verifies that xl/worksheets/sheet*.xml cannot
// bypass ErrUnzipRatio and that a forged UncompressedSize64 header cannot bypass
// UnzipSizeLimit.
func TestZipBombSheetAndLyingHeader(t *testing.T) {
	makeZip := func(name string, mb int) []byte {
		var buf bytes.Buffer
		z := zip.NewWriter(&buf)
		w, err := z.Create(name)
		assert.NoError(t, err)
		spaces := bytes.Repeat([]byte{' '}, 1<<20)
		for range mb {
			_, err = w.Write(spaces)
			assert.NoError(t, err)
		}
		assert.NoError(t, z.Close())
		return buf.Bytes()
	}

	// Sheet entry with >128 MB decompressed from ~200 KB compressed must fail ratio check.
	sheetBomb := makeZip("xl/worksheets/sheet1.xml", 200)
	_, err := OpenReader(bytes.NewReader(sheetBomb))
	assert.Equal(t, ErrUnzipRatio, err)

	// Entry whose header lies (claims 10 bytes while actually decompressing 20 MB):
	// Go's archive/zip stops with zip.ErrFormat, and readFile must propagate it
	// instead of silently swallowing the error.
	lying := makeZip("xl/media/a.xml", 20)
	// Central directory header uncompressed size at PK\x01\x02 + 24 (uint32 LE).
	cd := bytes.Index(lying, []byte("PK\x01\x02"))
	if cd < 0 {
		t.Fatal("missing central directory header")
	}
	binary.LittleEndian.PutUint32(lying[cd+24:cd+28], 10)

	const limit = 1 << 20
	_, err = OpenReader(bytes.NewReader(lying), Options{UnzipSizeLimit: limit})
	assert.ErrorIs(t, err, zip.ErrFormat)
}

// The ranges kept are those of now: a value set, and a sort, change nothing
// for the others.
func TestRangesKept(t *testing.T) {
	f := ofSheet(t, `<row r="1"><c r="A1"><v>3</v></c><c r="B1"><f>SUM(A1:A3)</f></c><c r="C1"><f>_xlfn.SORTBY(A1:A3,A1:A3)</f></c><c r="D1"><f>INDEX(A1:A3,1)</f></c></row>
<row r="2"><c r="A2"><v>1</v></c><c r="B2"><f>SUM(A1:A3)</f></c><c r="C2"><f>MEDIAN(A1:A3)</f></c><c r="D2"><f>INDEX(A1:A3,1)</f></c></row>
<row r="3"><c r="A3"><f>1+1</f></c><c r="B3"><f>SMALL(A1:A3,1)</f></c><c r="C3"><f>LARGE(A1:A3,1)</f></c><c r="D3"><f>INDEX(A1:A3,3)</f></c></row>
<row r="4"><c r="A4"><f>SUM(A4:A5)</f><v>8</v></c><c r="B4"><f>SUM(A4:A5)</f><v>9</v></c><c r="C4"><f>SUM(A4:A5)</f><v>9</v></c></row>`)
	issues, err := f.Recalculate(context.Background())
	assert.NoError(t, err)
	assert.Len(t, issues, 3) // the circle, and those that wait for it
	for cell, want := range map[string]string{"B1": "6", "B2": "6", "C2": "2", "D1": "3", "D2": "3", "B3": "1", "C3": "3", "D3": "2", "C4": "9"} {
		got, _ := f.GetCellValue("Sheet1", cell)
		assert.Equal(t, want, got, cell)
	}
	assert.NoError(t, f.SetCellValue("Sheet1", "A1", 10))
	_, err = f.Recalculate(context.Background())
	assert.NoError(t, err)
	got, _ := f.GetCellValue("Sheet1", "B2")
	assert.Equal(t, "13", got)
}
