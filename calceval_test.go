package spreadsheets

import (
	"context"
	"fmt"
	"runtime"
	"strings"
	"testing"
	"time"

	"github.com/stretchr/testify/assert"
)

// salesFile has names, amounts, quantities, negatives and an error in E2.
func salesFile(t *testing.T) *File {
	t.Helper()
	f := NewFile()
	for i, row := range [][]interface{}{{"Rossi", 10, 2, -4, 1}, {"Bianchi", 20, 3, -6, nil}, {"rossi", 30, 4, -8, 3}} {
		assert.NoError(t, f.SetSheetRow("Sheet1", fmt.Sprintf("A%d", i+1), &row))
	}
	assert.NoError(t, f.SetCellFormula("Sheet1", "E2", "1/0"))
	return f
}

func calcOf(t *testing.T, f *File, formula string, opts ...FormulaOpts) string {
	t.Helper()
	assert.NoError(t, f.SetCellFormula("Sheet1", "H1", formula, opts...))
	result, _ := f.CalcCellValue("Sheet1", "H1", Options{RawCellValue: true})
	return result
}

// What Excel answers. The values marked as wrong before were so with no
// error at all.
func TestFormulaArrays(t *testing.T) {
	f := salesFile(t)
	for formula, want := range map[string]string{
		// arrays inside a formula: only their first cells were taken
		`SUMPRODUCT((A1:A3="Rossi")*B1:B3)`:                  "40",
		`SUMPRODUCT(--(B1:B3>15),B1:B3)`:                     "50",
		`SUMPRODUCT(B1:B3*C1:C3)`:                            "200",
		`SUMPRODUCT((B1:B3>=20)*(B1:B3<=30)*C1:C3)`:          "7",
		`SUMPRODUCT(LEN(A1:A3))`:                             "17",
		`SUMPRODUCT(ROUND(B1:B3/3,0))`:                       "20",
		`SUMPRODUCT(1/COUNTIF(A1:A3,A1:A3))`:                 "2",
		`SUMPRODUCT(SUMIF(A1:A3,{"Rossi","Bianchi"},B1:B3))`: "60",
		`SUMPRODUCT({1,2,3}*{1;2})`:                          "18",
		`SUMPRODUCT((A1:A3<>"Rossi")*1)`:                     "1",
		// what is inside what
		`MIN(36,B1/ABS(AVERAGE(D1:D3)))`:              "1.66666666666667",
		`IF(AVERAGE(D1:D3)>=0,36,MIN(36,C3/ABS(D1)))`: "1",
		`((((1+2)*3)-4)/5)^2`:                         "1",
		`2*(B1+B2*(C1-1))/(C2-2)`:                     "60",
		`SUM((B1:B2,C3))`:                             "34",
		// the operators' order
		`-2^2`: "4", `2^3^2`: "64", `10-2-3`: "5", `2+3&"x"`: "5x", `50%*10`: "5", `--"5"`: "5", `1+2>2`: "TRUE", `-50%`: "-0.5",
		// IF looked at 1 alone, and took an error for false
		`IF(5,"yes","no")`: "yes", `IF(0,"yes","no")`: "no", `IF(E2,"yes","no")`: "#DIV/0!", `IF(TRUE,1,1/0)`: "1", `IF(FALSE,1)`: "FALSE", `IF(B1>5,,2)`: "0",
		// an error in a function was 0
		`ROUND(1/0,2)`: "#DIV/0!", `ABS(E2)`: "#DIV/0!", `SUM(E1:E3)`: "#DIV/0!", `E2+1`: "#DIV/0!", `IFERROR(SUM(E1:E3),"n/a")`: "n/a",
		`COUNT(E1:E3)`: "2", `ISERROR(E2)`: "TRUE", `ROW(E2)`: "2", `IFERROR(E1,9)`: "1",
		// values of different kinds
		`"a"="A"`: "TRUE", `"b">"A"`: "TRUE", `"1"=1`: "FALSE", `"a">9`: "TRUE", `TRUE>"z"`: "TRUE", `Z9=0`: "TRUE", `Z9=""`: "TRUE", `Z9+1`: "1",
		`"x"+1`: "#VALUE!", `0^0`: "#NUM!", `10^400`: "#NUM!", `0^-1`: "#DIV/0!",
		`AND(B1:B3>0)`: "TRUE", `SUMPRODUCT(ROW(A1:A3))`: "6", `SUMPRODUCT((MOD(ROW(B1:B3),2)=1)*B1:B3)`: "40", `SUMPRODUCT(COLUMN(A1:C1)*1)`: "6", `ROW(A2:A3)`: "2", `AND(B1:B3)`: "TRUE", `OR(B1>99,C1=2)`: "TRUE", `XOR(TRUE,TRUE,TRUE)`: "TRUE",
		// not known: an error, never a value
		`NOSUCH(1)`: "#VALUE!", `nosuchname`: "#NAME?", `SUM(A1:B2 B2:C3)`: "#NAME?", `1+`: "#NAME?", `(1`: "#NAME?", `{1,2;3}`: "#VALUE!", `#N/A`: "#N/A",
	} {
		assert.Equal(t, want, calcOf(t, f, formula), formula)
	}
}

// An array formula works on its ranges whole, and each cell it covers
// shows its place of the array.
func TestFormulaArrayEntered(t *testing.T) {
	f, array, one := salesFile(t), STCellFormulaTypeArray, "H1:H1"
	for formula, want := range map[string]string{
		`SUM(B1:B3*C1:C3)`: "200", `SUM(IF(A1:A3="Rossi",B1:B3))`: "40", `MAX(IF(A1:A3="Bianchi",B1:B3,0))`: "20", `SUM(IFERROR(E1:E3,0))`: "4", `AND(B1:B3>0)`: "TRUE",
	} {
		assert.Equal(t, want, calcOf(t, f, formula, FormulaOpts{Type: &array, Ref: &one}), formula)
	}
	ref := "J1:K4"
	assert.NoError(t, f.SetCellFormula("Sheet1", "J1", "B1:B3*2", FormulaOpts{Type: &array, Ref: &ref}))
	for cell, want := range map[string]string{"J1": "20", "J3": "60", "K2": "40", "J4": "#N/A"} {
		got, _ := f.CalcCellValue("Sheet1", cell)
		assert.Equal(t, want, got, cell)
	}
}

// Of a range where one value goes, the cell in line with the formula.
func TestFormulaInLine(t *testing.T) {
	f := salesFile(t)
	for cell, want := range map[string]string{"H1": "11", "H3": "31", "H7": "#VALUE!"} {
		assert.NoError(t, f.SetCellFormula("Sheet1", cell, "B1:B3+1"))
		got, _ := f.CalcCellValue("Sheet1", cell)
		assert.Equal(t, want, got, cell)
	}
	assert.NoError(t, f.SetCellFormula("Sheet1", "C9", "A1:D1"))
	got, _ := f.CalcCellValue("Sheet1", "C9")
	assert.Equal(t, "2", got)
	assert.Equal(t, "20", calcOf(t, f, "_xlfn.SINGLE(B2:B2)"))
}

// A name is a place, a constant or a formula.
func TestFormulaNames(t *testing.T) {
	f := salesFile(t)
	for name, refTo := range map[string]string{"vat": "0.22", "amounts": "Sheet1!$B$1:$B$3", "total": "SUM(Sheet1!$B$1:$B$3)*2", "loop": "loop+1"} {
		assert.NoError(t, f.SetDefinedName(&DefinedName{Name: name, RefersTo: refTo}))
	}
	assert.Equal(t, "2.2", calcOf(t, f, "B1*vat"))
	assert.Equal(t, "60", calcOf(t, f, "SUM(amounts)"))
	assert.Equal(t, "121", calcOf(t, f, "total+1"))
	assert.Equal(t, "#NUM!", calcOf(t, f, "loop"))
}

// A file cannot end the program: what has no end is an error of its cell.
func TestFormulaHostile(t *testing.T) {
	array := STCellFormulaTypeArray
	for _, formula := range []string{"_xlfn.ANCHORARRAY(F1)", "_xlfn.ANCHORARRAY(F1:F2)", "_xlfn.ANCHORARRAY(XFD1048576)", "SUM(_xlfn.ANCHORARRAY(F1),F1)"} { // CVE-2026-107216
		f, ref := NewFile(), "F1:F2"
		assert.NoError(t, f.SetCellFormula("Sheet1", "F1", formula, FormulaOpts{Type: &array, Ref: &ref}))
		_, _ = f.CalcCellValue("Sheet1", "F1")
		_, _ = f.CalcCellValue("Sheet1", "F2")
	}
	f := NewFile()
	assert.NoError(t, f.SetCellFormula("Sheet1", "A1", "B1+1"))
	assert.NoError(t, f.SetCellFormula("Sheet1", "B1", "A1+1"))
	_, err := f.CalcCellValue("Sheet1", "A1")
	assert.NoError(t, err)

	assert.Equal(t, "#NAME?", calcOf(t, f, strings.Repeat("(", 5000)+"1"+strings.Repeat(")", 5000)))
	assert.Equal(t, "#NAME?", calcOf(t, f, strings.Repeat("ABS(", 1000)+"1"+strings.Repeat(")", 1000)))
	assert.Equal(t, "-1", calcOf(t, f, strings.Repeat("-", 5001)+"1"))
	assert.Equal(t, "0", calcOf(t, NewFile(), "SUM(A2:XFC1048575)"))
	assert.Equal(t, "#NUM!", calcOf(t, f, "SUMPRODUCT(ROW(A1:A1048576)*COLUMN(A1:XFD1))"))
	assert.Equal(t, errArraySize, NewFile().SetCellFormula("Sheet1", "A1", "1", FormulaOpts{Type: &array, Ref: func() *string { r := "A1:XFD1048576"; return &r }()}))
}

// Cells each waiting for the one before: worked out from the top, or an
// error when that goes too deep; never kept as wrong.
func TestFormulaChain(t *testing.T) {
	f, last := NewFile(), maxCalcDepth/2
	assert.NoError(t, f.SetCellValue("Sheet1", "A1", 1))
	for r := 2; r <= last; r++ {
		assert.NoError(t, f.SetCellFormula("Sheet1", fmt.Sprintf("A%d", r), fmt.Sprintf("A%d+1", r-1)))
	}
	for _, r := range []int{last, last / 3, 2 * last / 3} { // the longest first, with nothing known
		got, err := f.CalcCellValue("Sheet1", fmt.Sprintf("A%d", r))
		assert.NoError(t, err)
		assert.Equal(t, fmt.Sprint(r), got)
	}
}

// auditFile is the sheet of the audit of 29/12: names, amounts, small
// numbers, an error among numbers, a number as text, a logical.
func auditFile(t *testing.T) *File {
	t.Helper()
	f := NewFile()
	for i, row := range [][]interface{}{{"Rossi", 10, 2, nil, 1}, {"Bianchi", 20, 3}, {"rossi", 30, 4, nil, 3}, {"12", true}} {
		assert.NoError(t, f.SetSheetRow("Sheet1", fmt.Sprintf("A%d", i+1), &row))
	}
	assert.NoError(t, f.SetCellFormula("Sheet1", "E2", "1/0"))
	return f
}

// Each of these was a wrong number, or a wrong text, with no error.
func TestFormulaAudit(t *testing.T) {
	array := STCellFormulaTypeArray
	for _, c := range []struct{ cell, formula, want string }{
		// IF gives a range as it is, an empty cell as empty
		{"H1", `SUM(IF(B1>5,B1:B3,0))`, "60"}, {"H2", `SUM(IF(B1=10,B1:B3,C1:C3))`, "60"}, {"H9", `IFERROR(SUM(IF(TRUE,B1:B3,0)),0)`, "60"},
		{"H2", `COUNTIF(IF(TRUE,A1:A3),"Rossi")`, "2"}, {"H1", `IF(TRUE,Z9)=""`, "TRUE"}, {"H1", `IF(TRUE,Z9,1)&"x"`, "x"}, {"H1", `IF(TRUE,Z9)`, "0"},
		{"H1", `Z9`, "0"}, {"H1", `SUMPRODUCT(IF(B1:B3>15,B1:B3))`, "0"},
		// logicals and texts of a range or an array are no numbers
		{"{H1", `SMALL(IF(B1:B3>10,B1:B3),1)`, "20"}, {"{H1", `LARGE(IF(B1:B3>10,B1:B3),3)`, "#NUM!"}, {"{H1", `MEDIAN(IF(B1:B3>10,B1:B3))`, "25"},
		{"{H1", `COUNT(IF(B1:B3>10,1))`, "2"}, {"{H1", `PRODUCT(IF(B1:B3>10,B1:B3))`, "600"}, {"{H1", `VAR(IF(B1:B3>10,B1:B3))`, "50"},
		{"{H1", `SUM(B1:B3>10)`, "0"}, {"{H1", `SUM(--(B1:B3>10))`, "2"}, {"{H1", `PERCENTILE(IF(B1:B3>10,B1:B3),0)`, "20"},
		{"{H1", `INDEX(A1:A3,SMALL(IF(B1:B3>10,ROW(B1:B3)),1))`, "Bianchi"},
		{"H1", `SUMPRODUCT(A1:A3="Rossi",B1:B3)`, "0"}, {"H1", `SUM(B1:B4)`, "60"}, {"H1", `SMALL(B1:B4,1)`, "10"}, {"H1", `MEDIAN(B1:B4)`, "20"},
		{"H1", `SUM(A4,1)`, "1"}, {"H1", `MAX(A4,1)`, "1"}, {"H1", `SUM("12",1)`, "13"}, {"H1", `SUM(TRUE,1)`, "2"}, {"H1", `SUM("x",1)`, "#VALUE!"},
		{"H1", `COUNT(B1:B4,"x","3",TRUE)`, "5"}, {"H1", `MIN(B1:B3,)`, "0"}, {"H1", `AND(,TRUE)`, "FALSE"}, {"H1", `AND(A1,TRUE)`, "TRUE"},
		// many asked at once, or the one in line
		{"H1", `SUM(LARGE(B1:B3,{1,2}))`, "50"}, {"H1", `SUM(SMALL(B1:B3,{1;2}))`, "30"}, {"H1", `MAX(INDEX((A1:A3="Rossi")*B1:B3,0))`, "30"},
		{"H1", `INDEX(B1:B3,MATCH(1,INDEX((A1:A3="rossi")*(B1:B3>15),0),0))`, "30"}, {"H3", `RANK(B1:B3,B1:B3)`, "1"},
		{"H3", `CONCATENATE(A:A,"x")`, "rossix"}, {"H3", `SWITCH(B1:B3,10,"a",30,"c")`, "c"}, {"H3", `CHOOSE(C1:C3,"a","b","c","d")`, "d"},
		{"H1", `SUMPRODUCT(IFS(C1:C3>2,1,TRUE,0))`, "2"}, {"H1", `SUMPRODUCT(CEILING.MATH(B1:B3,7))`, "70"}, {"H1", `SUM(CHOOSE(2,A1:A3,B1:B3))`, "60"},
		{"H1", `CHOOSE(1,5,1/0)`, "5"}, {"H1", `SWITCH("A","a",1,2)`, "1"}, {"H1", `SWITCH(9,1,2)`, "#N/A"}, {"H1", `INDEX(A1:C1,2)`, "10"},
		// an error among what is taken
		{"H1", `SUBTOTAL(9,E1:E3)`, "#DIV/0!"}, {"H1", `SUBTOTAL(2,E1:E3)`, "2"}, {"H1", `CORREL(E1:E3,B1:B3)`, "#DIV/0!"}, {"H1", `GCD(E1:E3)`, "#DIV/0!"},
		{"H1", `SUMIF(A1:A3,"Bianchi",E1:E3)`, "#DIV/0!"}, {"H1", `SUMIF(A1:A3,"Rossi",E1:E3)`, "4"}, {"H1", `MAXIFS(E1:E3,A1:A3,"Bianchi")`, "#DIV/0!"},
		{"H1", `SWITCH(1/0,1,2,3)`, "#DIV/0!"}, {"H1", `IFS(1/0,1,TRUE,2)`, "#DIV/0!"},
		// what a function took of a range
		{"H1", `ROUND(NPV(0.1,B1:B3),2)`, "48.16"}, {"H1", `ROUND(NPV(0.1,10,20,30),2)`, "48.16"},
		// criteria
		{"H1", `COUNTIF(A1:A5,12)`, "1"}, {"H1", `COUNTIF(C1:C5,"")`, "2"}, {"H1", `COUNTIF(B1:B5,"<15")`, "1"}, {"H1", `SUMIF(A1:A3,"Rossi",B1)`, "40"},
		{"H1", `COUNTBLANK(B:B)`, "1048572"}, {"H1", `COUNTIF(A1:A3,"<>rossi")`, "1"}, {"H1", `COUNTIF(A1:A3,"?o*")`, "2"}, {"H1", `COUNTIF(B1:B4,TRUE)`, "1"},
		{"H1", `SUMIFS(B1:B3,A1:A3,"Rossi",C1:C3,">=4")`, "30"}, {"H1", `SUMIFS(B1:B3,A1:A2,"Rossi")`, "#VALUE!"}, {"H1", `AVERAGEIF(A1:A3,"nobody",B1:B3)`, "#DIV/0!"},
		{"H1", `COUNTIF(B1:B3,">01/02/2024")`, "#VALUE!"}, {"H1", `COUNTIF(B1:B3,"<2024-01-01")`, "3"},
		// numbers as texts, texts as numbers, the 15 digits
		{"H1", `"Tot: "&1500000`, "Tot: 1500000"}, {"H1", `LEN(1234567)`, "7"}, {"H1", `LEFT(1234567,3)`, "123"}, {"H1", `0.1+0.2&""`, "0.3"},
		{"H1", `0.1+0.2=0.3`, "TRUE"}, {"H1", `0.1+0.2-0.3`, "0"}, {"H1", `1/3&""`, "0.333333333333333"}, {"H1", `1E+21&""`, "1E+21"}, {"H1", `0.0001&""`, "0.0001"},
		{"H1", `"0x1p3"+0`, "#VALUE!"}, {"H1", `"1_0"+0`, "#VALUE!"}, {"H1", `ABS("inf")`, "#VALUE!"}, {"H1", `"5%"+1`, "1.05"}, {"H1", `COMBIN(1E9,5E8)`, "#NUM!"},
		{"H1", `COMBIN(5,2)`, "10"}, {"H1", `PERMUT(5,2)`, "20"}, {"H1", `GCD(24,36)`, "12"}, {"H1", `ROUND(MDETERM({2,1,3;0,4,1;5,2,6}),6)`, "-11"},
		{"H1", `ROUND(SUM(MINVERSE({4,7;2,6})),6)`, "0.1"},
	} {
		f, ref := auditFile(t), ""
		cell, entered := strings.CutPrefix(c.cell, "{")
		var opts []FormulaOpts
		if entered {
			ref = cell + ":" + cell
			opts = append(opts, FormulaOpts{Type: &array, Ref: &ref})
		}
		assert.NoError(t, f.SetCellFormula("Sheet1", cell, c.formula, opts...))
		got, _ := f.CalcCellValue("Sheet1", cell, Options{RawCellValue: true})
		assert.Equal(t, c.want, got, c.cell+" "+c.formula)
	}
}

// A subtotal passes over the subtotals in its range, and the rows hidden.
func TestFormulaSubtotal(t *testing.T) {
	f := NewFile()
	for r, v := range []interface{}{10, 20, nil, 30, nil} {
		assert.NoError(t, f.SetCellValue("Sheet1", fmt.Sprintf("A%d", r+1), v))
	}
	assert.NoError(t, f.SetCellFormula("Sheet1", "A3", "SUBTOTAL(9,A1:A2)"))
	assert.NoError(t, f.SetCellFormula("Sheet1", "A5", "SUBTOTAL(9,A1:A4)"))
	got, err := f.CalcCellValue("Sheet1", "A5")
	assert.NoError(t, err)
	assert.Equal(t, "60", got)
	assert.NoError(t, f.SetRowVisible("Sheet1", 2, false))
	assert.Equal(t, "60", calcOf(t, f, "SUBTOTAL(9,A1:A4)"))
	assert.Equal(t, "40", calcOf(t, f, "SUBTOTAL(109,A1:A4)"))
}

// A cell an array covers has no value of its own; the array changed, all
// of it changes.
func TestFormulaArrayChanged(t *testing.T) {
	array := STCellFormulaTypeArray
	of := func(f *File, cell string) string {
		got, _ := f.CalcCellValue("Sheet1", cell)
		return got
	}
	made := func(ref string) *File {
		f := NewFile()
		assert.NoError(t, f.SetSheetCol("Sheet1", "A1", &[]int{10, 20, 30}))
		assert.NoError(t, f.SetCellFormula("Sheet1", "C1", "A1:A3*2", FormulaOpts{Type: &array, Ref: &ref}))
		return f
	}
	f := made("C1:C3")
	assert.Equal(t, errArrayPart, f.SetCellValue("Sheet1", "C2", 7))
	assert.Equal(t, errArrayPart, f.SetCellFormula("Sheet1", "C2", "1+1"))
	assert.Equal(t, "40", of(f, "C2"))
	assert.NoError(t, f.SetCellValue("Sheet1", "A2", 5))
	assert.Equal(t, "10", of(f, "C2"))
	buf, err := f.WriteToBuffer() // opened again, nothing worked out yet
	assert.NoError(t, err)
	f, err = OpenReader(buf)
	assert.NoError(t, err)
	assert.Equal(t, errArrayPart, f.SetCellFormula("Sheet1", "C2", "1+1"))
	assert.NoError(t, f.SetCellFormula("Sheet1", "C1", "5"))
	assert.Equal(t, []string{"5", ""}, []string{of(f, "C1"), of(f, "C2")})
	assert.NoError(t, f.SetCellValue("Sheet1", "C2", 7))
	assert.Equal(t, "7", of(f, "C2"))
	f = made("C1:C3")
	assert.NoError(t, f.SetCellFormula("Sheet1", "C1", ""))
	assert.Equal(t, []string{"", ""}, []string{of(f, "C1"), of(f, "C3")})
	f = made("C1:C3")
	ref := "C1:C2"
	assert.NoError(t, f.SetCellFormula("Sheet1", "C1", "A1:A3*3", FormulaOpts{Type: &array, Ref: &ref}))
	assert.Equal(t, []string{"60", ""}, []string{of(f, "C2"), of(f, "C3")})
	// what an array shows, in its own shape
	f = made("C1:C3")
	assert.NoError(t, f.SetSheetCol("Sheet1", "B1", &[]int{1, 2, 3}))
	assert.Equal(t, "280", calcOf(t, f, "SUMPRODUCT(_xlfn.ANCHORARRAY(C1)*B1:B3)"))
	assert.Equal(t, "40", calcOf(t, f, "INDEX(_xlfn.ANCHORARRAY(C1),2,1)"))
}

// What takes no end of time, memory or stack is an error, soon.
func TestFormulaEndless(t *testing.T) {
	f := NewFile()
	name := func(name, of string) { assert.NoError(t, f.SetDefinedName(&DefinedName{Name: name, RefersTo: of})) }
	name("lp", strings.Repeat("ABS(", 200)+"lp"+strings.Repeat(")", 200))
	assert.Equal(t, "#NUM!", calcOf(t, f, "lp"))
	for i := range 60 {
		name(fmt.Sprintf("nn_%d", i), fmt.Sprintf("nn_%d+nn_%d", i+1, i+1))
	}
	name("nn_60", "1")
	assert.Equal(t, "1099511627776", calcOf(t, f, "nn_20"))
	assert.NoError(t, f.SetCellValue("Sheet1", "A1", 1))
	for r := 2; r <= 3000; r++ {
		assert.NoError(t, f.SetCellFormula("Sheet1", fmt.Sprintf("A%d", r), strings.Repeat("ABS(", 60)+fmt.Sprintf("A%d", r-1)+strings.Repeat(")", 60)))
	}
	limit := maxCalcTime
	defer func() { maxCalcTime = limit }()
	maxCalcTime = time.Minute                   // the race detector makes it many times slower
	assert.Equal(t, "1", calcOf(t, f, "A3000")) // some 180000 one in the other, by parts
	maxCalcTime = limit
	defer func(was int) { maxLiveCells = was }(maxLiveCells)
	maxLiveCells = 1 << 20
	begun := time.Now()
	for _, formula := range []string{
		`COMBIN(1E15,5E14)`, `FACT(1E300)`, `PERMUT(1E15,1E14)`, `BESSELK(1,1E12)`, `BINOM.INV(1E12,0.5,0.5)`, `GCD(1E300,3)`, `CUMIPMT(0.1,1E12,1,1,1E12,0)`, `REPT("x",1E12)`,
		`MUNIT(30000)`, `MUNIT(1E10)`, `MDETERM(MUNIT(200))`, `SUM(MINVERSE(MUNIT(200)))`, `REPT(REPT("x",32767),32767)`,
		`SUMPRODUCT(` + strings.TrimSuffix(strings.Repeat("ROW(A1:A250000)*1,", 21), ",") + `)`,
	} {
		_ = calcOf(t, f, formula)
	}
	assert.Less(t, time.Since(begun), 30*time.Second)
	assert.NoError(t, f.SetCellValue("Sheet1", "K1", "xxxxxxxxxx"))
	for r := 2; r <= 40; r++ {
		assert.NoError(t, f.SetCellFormula("Sheet1", fmt.Sprintf("K%d", r), fmt.Sprintf("K%d&K%d", r-1, r-1)))
	}
	assert.Equal(t, "#VALUE!", calcOf(t, f, "LEN(K40)"))
}

// A cell at the sheet's end makes no million cells of the empty rows before
// it, nor works out each: it took 1.4 GB.
func TestWholeColumnsMemory(t *testing.T) {
	f := NewFile()
	assert.NoError(t, f.SetSheetRow("Sheet1", "A1", &[]int{1, 2}))
	assert.NoError(t, f.SetSheetRow("Sheet1", "A2", &[]int{3, 4}))
	var before, after runtime.MemStats
	runtime.ReadMemStats(&before)
	assert.NoError(t, f.SetSheetRow("Sheet1", "A1048576", &[]int{5, 6}))
	for formula, want := range map[string]string{
		"SUMPRODUCT(A:A*B:B)": "44", "SUM(A:A)": "9", "COUNTBLANK(A:A)": "1048573", "ROWS(A:A)": "1048576",
		"SUMPRODUCT((A:A=0)*1)": "1048573", "SUMPRODUCT((A:A>1)*B:B)": "10", "SUMIF(A:A,5,B:B)": "6", "INDEX(A:A,1048576)": "5",
	} {
		assert.Equal(t, want, calcOf(t, f, formula), formula)
	}
	runtime.ReadMemStats(&after)
	assert.Less(t, (after.TotalAlloc-before.TotalAlloc)>>20, uint64(1800), "MB for all the formulas")
}

// Regression tests for NaN results and union memory bounds.
func TestFormulaNaNAndUnionBounds(t *testing.T) {
	f := NewFile()
	assert.Equal(t, formulaErrorNUM, calcOf(t, f, "(-2)^0.5"))
	assert.NoError(t, f.SetCellFormula("Sheet1", "B1", "(-2)^0.5"))
	issues, err := f.Recalculate(context.Background())
	assert.NoError(t, err)
	assert.Empty(t, issues)
	got, err := f.GetCellValue("Sheet1", "B1", Options{RawCellValue: true})
	assert.NoError(t, err)
	assert.Equal(t, formulaErrorNUM, got)

	// Union over more than maxArrayCells must return #NUM! instead of OOM.
	assert.Equal(t, formulaErrorNUM, calcOf(t, f, "SUM((A1:A1000000,A1:A1000000))"))
}

func FuzzFormula(f *testing.F) {
	for _, seed := range []string{"SUM(A1:B2)*2", "IF(A1>1,\"a\",{1,2;3,4})", "-(1%)^2&\"x\"", "SUMPRODUCT((A1:A3=1)*B1:B3)", "_xlfn.ANCHORARRAY(H1)", "OFFSET(A1,1,1,2,2)", "INDIRECT(\"H1\")", "@A1:A3", "A1:", "'x'!A1"} {
		f.Add(seed)
	}
	f.Fuzz(func(t *testing.T, formula string) {
		if len(formula) > 200 || strings.Contains(strings.ToUpper(formula), "REPT") {
			return
		}
		x := NewFile()
		_ = x.SetSheetRow("Sheet1", "A1", &[]interface{}{1, "b", true, nil, -2.5})
		_ = x.SetCellFormula("Sheet1", "H1", formula)
		_, _ = x.CalcCellValue("Sheet1", "H1")
	})
}
