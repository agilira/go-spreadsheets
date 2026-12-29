// calcvalues.go: the rules on values that the functions of calc.go share:
// decimals, the order of a lookup, the date system.
//
// Copyright (c) 2026 AGILira - A. Giordano
// SPDX-License-Identifier: BSD-3-Clause

package spreadsheets

import (
	"errors"
	"fmt"
	"math"
	"reflect"
	"regexp"
	"slices"
	"strconv"
	"strings"
	"sync"
	"time"
	"unicode"
	"unicode/utf8"

	"golang.org/x/text/unicode/norm"
	"unicode/utf16"
)

// roundDecimal rounds a number at a decimal place, on the 15 digits Excel
// holds of it: 1.005 is 1.005, not the binary number a little below.
func roundDecimal(number, digits float64, mode roundMode) float64 {
	if number == 0 || math.IsInf(number, 0) || math.IsNaN(number) {
		return number
	}
	digits = math.Trunc(max(-400, min(400, digits)))
	text := strconv.FormatFloat(math.Abs(number), 'e', 14, 64) // d.dddde+xx
	mantissa, exponent, _ := strings.Cut(text, "e")
	exp, _ := strconv.Atoi(exponent)
	all := strings.Replace(mantissa, ".", "", 1)
	kept := exp + 1 + int(digits)
	if kept >= len(all) {
		return number
	}
	more := false
	switch mode {
	case closest:
		more = kept >= 0 && all[kept] >= '5'
	case up:
		more = kept < 0 || strings.Trim(all[kept:], "0") != ""
	}
	whole := "0"
	if kept > 0 {
		whole = all[:kept]
	}
	n, _ := strconv.ParseInt(whole, 10, 64)
	if more {
		n++
	}
	out, _ := strconv.ParseFloat(strconv.FormatInt(n, 10)+"e"+strconv.Itoa(-int(digits)), 64)
	return math.Copysign(out, number)
}

// wholeTimes is how many times step is in number, and what is left: 1.2 is
// 12 times 0.1, not 11.99.
func wholeTimes(number, step float64) (whole, left float64) {
	times := number / step
	if near := math.Round(times); near != 0 && math.Abs(times-near) <= 1e-14*math.Abs(near) {
		return near, 0
	}
	return math.Modf(times)
}

// cleanNumber is the number of its first 15 digits: 12*0.1 is 1.2.
func cleanNumber(n float64) float64 {
	out, err := strconv.ParseFloat(strconv.FormatFloat(n, 'g', 15, 64), 64)
	if err != nil {
		return n
	}
	return out
}

// trimSpaces takes away the spaces around, and all but one of those within.
func trimSpaces(text string) string {
	words := strings.FieldsFunc(text, func(r rune) bool { return r == ' ' })
	return strings.Join(words, " ")
}

// asMatrix is a value alone as an array of one.
func asMatrix(arg formulaArg) formulaArg {
	if arg.Type == ArgMatrix {
		return arg
	}
	if arg.Type == ArgList {
		return newMatrixFormulaArg([][]formulaArg{arg.List})
	}
	return newMatrixFormulaArg([][]formulaArg{{arg}})
}

// lookupLine is the row or the column of an array that is looked in, the
// longer way, or the last one, that answers.
func lookupLine(arg formulaArg, last bool) []*formulaArg {
	matrix := asMatrix(arg).Matrix
	width := matrixWidth(matrix)
	if width == 0 {
		return nil
	}
	if width > len(matrix) {
		row := matrix[0]
		if last {
			row = matrix[len(matrix)-1]
		}
		return lookupRow(row)
	}
	at := 0
	if last {
		at = width - 1
	}
	if arg.Type == ArgMatrix {
		return columnLine(arg, at)
	}
	return lookupColumn(matrix, at)
}

// lookupKind says of what a value is: only those of a kind are compared.
func lookupKind(v formulaArg) int {
	switch v.Type {
	case ArgNumber, ArgString:
		return valueRank(v) + 1
	}
	return 0
}

// lookupSorted is the place of the last value not past the one looked for,
// as a search by halves finds it, and of those equal the last in a row;
// empty cells, errors and values of another kind are passed over.
// LOOKUP(9.99E+307,A:A) is so the last number.
func lookupSorted(value formulaArg, line []*formulaArg) int {
	value = emptyAs(value, newNumberFormulaArg(0))
	kind, found := lookupKind(value), -1
	for low, high := 0, len(line)-1; low <= high; {
		mid := low + (high-low)/2
		at := mid
		for at <= high && lookupKind(*line[at]) != kind {
			at++
		}
		if at > high {
			high = mid - 1
			continue
		}
		order := compareValues(*line[at], value)
		if order > 0 {
			high = mid - 1
			continue
		}
		found, low = at, at+1
		if order == 0 {
			for found+1 < len(line) && lookupKind(*line[found+1]) == kind && compareValues(*line[found+1], value) == 0 {
				found++
			}
			return found
		}
	}
	return found
}

// clockOf is a date and its time, to the nearest second, as Excel reads the
// clock.
func clockOf(date float64) time.Time {
	seconds := math.Round((date - math.Floor(date)) * 86400)
	return time.Unix(int64(seconds), 0).UTC()
}

// lookupRow is a row of an array: where its values are, not copies.
func lookupRow(row []formulaArg) []*formulaArg {
	line := make([]*formulaArg, len(row))
	for i := range row {
		line[i] = &row[i]
	}
	return line
}

// lookupColumn is a column of an array: where its values are, not copies.
func lookupColumn(matrix [][]formulaArg, at int) []*formulaArg {
	line, none := make([]*formulaArg, len(matrix)), newEmptyFormulaArg()
	for r, row := range matrix {
		if line[r] = &none; at < len(row) {
			line[r] = &row[at]
		}
	}
	return line
}

// lookupExact is the place of the value looked for: a number is never the
// text of its digits, nor TRUE 1. A text may have wildcards.
func lookupExact(value formulaArg, line []*formulaArg, wild, fromEnd bool) int {
	value = emptyAs(value, newNumberFormulaArg(0))
	kind, asked := lookupKind(value), criterion{value: value}
	if kind == 0 {
		return -1
	}
	if wild && value.Type == ArgString {
		asked.wildcards(value.String)
	}
	for n := range line {
		i := n
		if fromEnd {
			i = len(line) - 1 - n
		}
		if lookupKind(*line[i]) != kind {
			continue
		}
		if value.Type != ArgString {
			if compareValues(*line[i], value) == 0 {
				return i
			}
			continue
		}
		if asked.re != nil && asked.re.MatchString(line[i].String) || asked.re == nil && strings.EqualFold(line[i].String, asked.value.String) {
			return i
		}
	}
	return -1
}

// lookupHalves is lookupExact by halves, in a line in order: up, or down.
func lookupHalves(value formulaArg, line []*formulaArg, down bool) int {
	for low, high := 0, len(line)-1; low <= high; {
		mid := low + (high-low)/2
		if down {
			mid = low + (high-low+1)/2
		}
		order := compareValues(*line[mid], value)
		if order == 0 && lookupKind(*line[mid]) == lookupKind(value) {
			return mid
		}
		if order < 0 != down {
			low = mid + 1
		} else {
			high = mid - 1
		}
	}
	return -1
}

// unitsEnd is where the first units of text end, in bytes. A letter counts
// one, or two when it is of the longer ones, and is not cut.
func unitsEnd(text string, units float64) int {
	var n float64
	for at, letter := range text {
		n += float64(utf16.RuneLen(letter))
		if n > units {
			return at
		}
	}
	return len(text)
}

// findIn is where find is in the text within, from the letter start on, the
// first being 1; 0 when it is not there. A search takes wildcards.
func findIn(find, within string, search bool, start int) int {
	if start > countUTF16String(within) {
		return 0
	}
	from := unitsEnd(within, float64(start-1))
	at := strings.Index(within[from:], find)
	if search && strings.ContainsAny(find, "*?~") {
		var c criterion
		pattern := strings.TrimSuffix(strings.TrimPrefix(c.wildcards(find), "(?is)^"), "$")
		re, err := regexp.Compile("(?is)" + pattern)
		if err != nil {
			return 0
		}
		at = -1
		if found := re.FindStringIndex(within[from:]); found != nil {
			at = found[0]
		}
	}
	if at < 0 {
		return 0
	}
	return countUTF16String(within[:from+at]) + 1
}

// excelDate is the day of a date as Excel has it: 0 is 0 January 1900.
func excelDate(n float64) (year, month, day int) {
	if n < 1 {
		return 1900, 1, 0
	}
	at := timeFromExcelTime(n, false)
	return at.Year(), int(at.Month()), at.Day()
}

// foldMarks takes the accents off a text: è is an e.
func foldMarks(text string) string {
	return strings.Map(func(r rune) rune {
		if unicode.Is(unicode.Mn, r) {
			return -1
		}
		return r
	}, norm.NFD.String(text))
}

// compareTexts orders two texts whatever their case, a letter with an
// accent by the letter it is: perché comes before perdere.
func compareTexts(a, b string) int {
	a, b = strings.ToLower(a), strings.ToLower(b)
	if a == b {
		return 0
	}
	for i := range len(a) + len(b) {
		if i < len(a) && a[i] >= utf8.RuneSelf || i >= len(a) && b[i-len(a)] >= utf8.RuneSelf {
			if order := strings.Compare(foldMarks(a), foldMarks(b)); order != 0 {
				return order
			}
			break
		}
	}
	return strings.Compare(a, b)
}

// hiddenByFilter says a filter hides that row: one with something asked,
// of the worksheet or of a table, that covers it.
func (f *File) hiddenByFilter(ws *xlsxWorksheet, sheet string, row int) bool {
	covers := func(filter *xlsxAutoFilter) bool {
		if filter == nil || len(filter.FilterColumn) == 0 {
			return false
		}
		at, err := rangeRefToCoordinates(filter.Ref)
		return err == nil && min(at[1], at[3]) < row && row <= max(at[1], at[3])
	}
	return covers(ws.AutoFilter) || slices.ContainsFunc(f.calcBook().filters[sheet], covers)
}

// lookupNearest is the place of the value looked for, else of the next one
// below it or above it, whatever their order; from the end, asked for.
func lookupNearest(value formulaArg, line []*formulaArg, below, fromEnd bool) int {
	value = emptyAs(value, newNumberFormulaArg(0))
	best := -1
	for n := range line {
		i := n
		if fromEnd {
			i = len(line) - 1 - n
		}
		if lookupKind(*line[i]) == 0 { // the kinds are in order too: a text is past any number
			continue
		}
		order := compareValues(*line[i], value)
		if order == 0 {
			return i
		}
		if order < 0 != below {
			continue
		}
		if best < 0 || (compareValues(*line[i], *line[best]) > 0) == below && compareValues(*line[i], *line[best]) != 0 {
			best = i
		}
	}
	return best
}

// knownFunctions are the names of the functions of calc.go.
var knownFunctions = sync.OnceValue(func() map[string]bool {
	all, of := map[string]bool{}, reflect.TypeFor[*formulaFuncs]()
	for i := range of.NumMethod() {
		all[of.Method(i).Name] = true
	}
	return all
})

// calcBook is what formulas ask of the workbook, read once: the names it
// defines, its tables, how it counts the days.
type calcBook struct {
	names    map[string]string
	tables   map[string]*calcTable
	date1904 bool
	filters  map[string][]*xlsxAutoFilter // of the tables, by worksheet
}

func (f *File) calcBook() *calcBook {
	if kept := f.calcNames.Load(); kept != nil {
		return kept
	}
	book := &calcBook{names: map[string]string{}, tables: map[string]*calcTable{}, filters: map[string][]*xlsxAutoFilter{}}
	for _, name := range f.GetDefinedName() {
		scope := name.Scope
		if scope == "Workbook" {
			scope = ""
		}
		book.names[scope+"\x00"+strings.ToLower(name.Name)] = name.RefersTo
	}
	for _, sheet := range f.GetSheetList() {
		tables, _ := f.GetTables(sheet)
		for _, table := range tables {
			content, ok := f.Pkg.Load(table.tableXML)
			if !ok {
				continue
			}
			t, err := f.decodeTable(content.([]byte))
			if err != nil {
				continue
			}
			if t.AutoFilter != nil {
				book.filters[sheet] = append(book.filters[sheet], t.AutoFilter)
			}
			if own, ok := f.tableOf(sheet, &t); ok {
				book.tables[strings.ToLower(table.Name)] = own
			}
		}
	}
	if wb, err := f.workbookReader(); err == nil && wb.WorkbookPr != nil {
		book.date1904 = wb.WorkbookPr.Date1904
	}
	f.calcNames.Store(book)
	return book
}

// days1904 is how many days later the days of a 1904 workbook start.
const days1904 = 1462

var (
	// dateArguments are the places of the dates in the arguments of a
	// function; dateResults give one.
	dateArguments = map[string][]int{
		"YEAR": {0}, "MONTH": {0}, "DAY": {0}, "WEEKDAY": {0}, "WEEKNUM": {0}, "ISOWEEKNUM": {0}, "EDATE": {0}, "EOMONTH": {0},
		"DAYS360": {0, 1}, "YEARFRAC": {0, 1}, "DATEDIF": {0, 1}, "DAYS": {0, 1}, "NETWORKDAYS": {0, 1, 2}, "NETWORKDAYSdotINTL": {0, 1, 3},
		"WORKDAY": {0, 2}, "WORKDAYdotINTL": {0, 3},
	}
	dateResults = names(`DATE DATEVALUE TODAY NOW EDATE EOMONTH WORKDAY WORKDAYdotINTL`)
	// datedFinance count on dates in ways not made for 1904.
	datedFinance = names(`ACCRINT ACCRINTM AMORDEGRC AMORLINC COUPDAYBS COUPDAYS COUPDAYSNC COUPNCD COUPNUM COUPPCD CUMIPMT DISC
		DURATION INTRATE MDURATION ODDFPRICE ODDFYIELD ODDLPRICE ODDLYIELD PRICE PRICEDISC PRICEMAT RECEIVED TBILLEQ TBILLPRICE
		TBILLYIELD YIELD YIELDDISC YIELDMAT VALUE`)
	// dateReaders take a date written as a text.
	dateReaders = names(`DATEVALUE VALUE YEAR MONTH DAY WEEKDAY WEEKNUM ISOWEEKNUM EDATE EOMONTH DAYS DAYS360 YEARFRAC DATEDIF
		NETWORKDAYS NETWORKDAYSdotINTL WORKDAY WORKDAYdotINTL`)
	// localDate is a date whose day and month, or whose words, are read
	// by the country of who opens the file.
	localDate = regexp.MustCompile(`(?i)^\s*(\d{1,2}\s*[-/.]\s*\d{1,2}(\s*[-/.]\s*\d{2,4})?|\d{1,2}[-/]\d{4}|\d+ +\d+/\d+|\d{4}[-/.]\d{1,2}([-/.]\d{1,2})?|` +
		`\d{1,2}[-/. ]*(` + monthNames + `)[a-zéûä]*\.?([-/., ]+\d{2,4})?|(` + monthNames + `)[a-zéûä]*\.?[-/ ]+\d{1,4}(,? +\d{2,4})?)(\s+\d{1,2}:\d\d.*)?\s*$`)
	isoDate   = regexp.MustCompile(`^\s*(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:[ T]+(\S.*?))?\s*$`)
	clockTime = regexp.MustCompile(`(?i)^\s*(\d{1,4}):([0-5]?\d)(?::([0-5]?\d(?:\.\d+)?))?\s*(am|pm)?\s*$`)
	// localNumber is a number with the signs of a country: 1,000 is a
	// thousand or one.
	localNumber = regexp.MustCompile(`^\s*[-+(]?\s*[$€£¥]?\s*[-+]?((\d{1,3}([.,' \x{a0}]\d{3})+|\d+)([.,]\d*)?|[.,]\d+)\s*[$€£¥%]?\s*\)?\s*$`)
)

// monthNames begin the months in the languages of who is likely to write
// them: English, Italian, French, German, Spanish.
const monthNames = `jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec|gen|mag|giu|lug|ago|set|ott|dic|fév|fev|avr|mai|juin|juil|aoû|aou|déc|mär|mrz|okt|dez|ene|abr`

// formatParts are what TEXT writes as it is, or knows in any country.
var formatParts = regexp.MustCompile(`(?i)"[^"]*"|\\.|\[[^\]]*\]|_.|\*.|general|am/pm|a/p`)

// localFormat says a format of TEXT is written for a country: gg/mm/aaaa.
func localFormat(format string) bool {
	return strings.ContainsAny(strings.ToLower(formatParts.ReplaceAllString(format, "")), "agjtu")
}

// dateSystem gives a function its dates as days since 1900, which is how
// calc.go counts them; back says that its result is a date to turn again.
func (e formulaEval) dateSystem(name string, args []formulaArg) (out []formulaArg, back bool) {
	if name == "TEXT" && len(args) == 2 && args[1].Type == ArgString {
		if localFormat(args[1].String) {
			e.ctx.met |= metUnknown
		}
		if args[0].Type == ArgString && !strings.Contains(args[1].String, "@") {
			args = []formulaArg{e.dated(args[0]), args[1]}
		}
	}
	if dateReaders[name] {
		for i, arg := range args {
			if arg.Type != ArgString {
				continue
			}
			if m := isoDate.FindStringSubmatch(arg.String); m != nil {
				if m[4] == "" { // 2026/1/9 as 2026-01-09
					month, _ := strconv.Atoi(m[2])
					day, _ := strconv.Atoi(m[3])
					args = append([]formulaArg(nil), args...)
					args[i] = newStringFormulaArg(fmt.Sprintf("%s-%02d-%02d", m[1], month, day))
				}
				continue
			}
			if localDate.MatchString(arg.String) || name == "VALUE" && strings.ContainsAny(arg.String, ",$€£¥") {
				e.ctx.met |= metUnknown
			}
		}
	}
	if !e.f.calcBook().date1904 {
		return args, false
	}
	if datedFinance[name] || name == "TEXT" && len(args) == 2 && strings.ContainsAny(strings.ToLower(args[1].Value()), "dmyhs") {
		e.ctx.met |= metUnknown
	}
	out = append([]formulaArg(nil), args...)
	for _, i := range dateArguments[name] {
		if i >= len(out) {
			continue
		}
		switch arg := out[i]; {
		case arg.Type == ArgEmpty:
			out[i] = newNumberFormulaArg(days1904)
		case arg.Type == ArgNumber && !arg.Boolean:
			out[i].Number += days1904
		case arg.Type == ArgMatrix:
			matrix := make([][]formulaArg, len(arg.Matrix))
			for r, row := range arg.Matrix {
				matrix[r] = append([]formulaArg(nil), row...)
				for c := range row {
					if row[c].Type == ArgEmpty {
						matrix[r][c] = newNumberFormulaArg(days1904)
					} else if row[c].Type == ArgNumber && !row[c].Boolean {
						matrix[r][c].Number += days1904
					}
				}
			}
			out[i].Matrix = matrix
		}
	}
	return out, dateResults[name]
}

// dated is a text that reads as a date or a time as its number, for the
// arithmetic: "2026-12-29"+1. One each country reads its own way is
// unknown, and stays as it is.
func (e formulaEval) dated(v formulaArg) formulaArg {
	if v.Type != ArgString {
		return v
	}
	if _, ok := textNumber(v.String); ok {
		return v
	}
	if m := isoDate.FindStringSubmatch(v.String); m != nil {
		year, _ := strconv.Atoi(m[1])
		month, _ := strconv.Atoi(m[2])
		day, _ := strconv.Atoi(m[3])
		date := time.Date(year, time.Month(month), day, 0, 0, 0, 0, time.UTC)
		if year < 1900 || int(date.Month()) != month || date.Day() != day {
			return v
		}
		n, err := timeToExcelTime(date, e.f.calcBook().date1904)
		if err != nil {
			return v
		}
		if m[4] != "" {
			clock, ok := clockNumber(m[4])
			if !ok {
				return v
			}
			n += clock
		}
		return newNumberFormulaArg(n)
	}
	if n, ok := clockNumber(v.String); ok {
		return newNumberFormulaArg(n)
	}
	if localDate.MatchString(v.String) || localNumber.MatchString(v.String) {
		e.ctx.met |= metUnknown
	}
	return v
}

// clockNumber is a time of the day as a part of it.
func clockNumber(text string) (float64, bool) {
	m := clockTime.FindStringSubmatch(text)
	if m == nil {
		return 0, false
	}
	h, _ := strconv.ParseFloat(m[1], 64)
	minutes, _ := strconv.ParseFloat(m[2], 64)
	seconds := 0.0
	if m[3] != "" {
		seconds, _ = strconv.ParseFloat(m[3], 64)
	}
	if half := strings.ToLower(m[4]); half != "" {
		if h < 1 || h > 12 {
			return 0, false
		}
		if h = math.Mod(h, 12); half == "pm" {
			h += 12
		}
	}
	return (h*3600 + minutes*60 + seconds) / 86400, true
}

// isNoSheet says the reference is to a worksheet there is not.
func isNoSheet(err error) bool {
	var missing ErrSheetNotExist
	return errors.As(err, &missing)
}
