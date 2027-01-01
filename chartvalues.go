// chartvalues.go: the values of the charts, as their cells have them
//
// A chart keeps a copy of the cells it draws, and who opens the file without
// reading them again (a viewer, a phone, a presentation) draws the copy.
//
// Copyright (c) 2026 AGILira - A. Giordano
// SPDX-License-Identifier: BSD-3-Clause

package spreadsheets

import (
	"context"
	"html"
	"regexp"
	"slices"
	"strconv"
	"strings"
)

var (
	// chartCopy is a reference of a chart and the copy of its cells.
	chartCopy = regexp.MustCompile(`(?s)<(?:\w+:)?f(?:\s[^<>]*)?>([^<]+)</(?:\w+:)?f>\s*<(?:\w+:)?(num|str|multiLvlStr)Cache(?:\s[^<>]*)?>(.*?)</(?:\w+:)?(?:num|str|multiLvlStr)Cache>`)
	// chartPoints are the values in it, and chartCount how many places they have.
	chartPoints = regexp.MustCompile(`(?s)<((?:\w+:)?)pt\s([^<>]*)>\s*<(?:\w+:)?v>([^<]*)</(?:\w+:)?v>\s*</(?:\w+:)?pt>`)
	chartCount  = regexp.MustCompile(`<((?:\w+:)?)ptCount\s+val="(\d+)"\s*(?:/>|>\s*</(?:\w+:)?ptCount>)`)
	chartLevel  = regexp.MustCompile(`(?s)(<(?:\w+:)?lvl>)(.*?)(</(?:\w+:)?lvl>)`)
	// chartNames are the names along a chart, or its points, with their copy.
	chartNames = regexp.MustCompile(`(?s)(<(?:\w+:)?(?:cat|xVal)>\s*)<((?:\w+:)?)(num|str)Ref>\s*(<(?:\w+:)?f(?:\s[^<>]*)?>([^<]+)</(?:\w+:)?f>)\s*<(?:\w+:)?(?:num|str)Cache>.*?</(?:\w+:)?(?:num|str)Cache>\s*</(?:\w+:)?(?:num|str)Ref>`)
	chartIndex = regexp.MustCompile(`\bidx="(\d+)"`)
	// chartPivot is in a chart of a pivot table: it draws what that one has,
	// without its totals.
	chartPivot  = regexp.MustCompile(`<(?:\w+:)?pivotSource[\s>]`)
	chartHidden = regexp.MustCompile(`<(?:\w+:)?plotVisOnly\s+val="(?:0|false)"`)
)

// refreshCharts writes in the charts the values their cells have now.
func (f *File) refreshCharts(ctx context.Context) error {
	var names []string
	f.Pkg.Range(func(k, _ any) bool {
		if name := k.(string); strings.HasPrefix(name, "xl/charts/chart") && strings.HasSuffix(name, ".xml") {
			names = append(names, name)
		}
		return true
	})
	for _, name := range names {
		was := f.readXML(name)
		if chartPivot.Match(was) {
			continue
		}
		all := chartHidden.Match(was)
		now := chartCopy.ReplaceAllFunc(chartNames.ReplaceAllFunc(was, f.namesOrNumbers), func(found []byte) []byte {
			if ctx.Err() != nil {
				return found
			}
			m := chartCopy.FindSubmatch(found)
			fresh, ok := f.chartValues(html.UnescapeString(string(m[1])), string(m[2]), string(m[3]), all)
			if !ok {
				return found
			}
			at := len(found) - len(m[3]) - len(found[strings.LastIndex(string(found), "</"):])
			return slices.Concat(found[:at], []byte(fresh), found[at+len(m[3]):])
		})
		if err := ended(ctx); err != nil {
			return err
		}
		f.Pkg.Store(name, now)
	}
	return nil
}

// namesOrNumbers writes the names along a chart as names, and the numbers as
// numbers, when their cells have the other now: their copy is then to be filled
// in.
func (f *File) namesOrNumbers(found []byte) []byte {
	m := chartNames.FindSubmatch(found)
	before, p, kind, written := string(m[1]), string(m[2]), string(m[3]), string(m[4])
	ref := html.UnescapeString(string(m[5]))
	numbers, texts := f.whatIsIn(ref)
	format := ""
	switch {
	case kind == "num" && texts:
		kind = "str"
	case kind == "str" && numbers && !texts:
		kind, format = "num", "<"+p+"formatCode>"+formulaEscaper.Replace(f.newNumCache(ref).FormatCode)+"</"+p+"formatCode>"
	default:
		return found
	}
	return []byte(before + "<" + p + kind + "Ref>" + written + "<" + p + kind + "Cache>" + format + "<" + p + `ptCount val="0"/></` + p + kind + "Cache></" + p + kind + "Ref>")
}

// chartValues is the inside of a copy with the values of the cells of ref;
// all, of the hidden ones too. ok is false when they are no row or column of a
// sheet there is.
func (f *File) chartValues(ref, kind, was string, all bool) (string, bool) {
	sheet, area := chartArea(ref)
	if sheet == "" {
		return "", false
	}
	ws, err := f.workSheetReader(sheet)
	if err != nil {
		return "", false
	}
	area = ws.filledPart(area)
	levels := len(chartLevel.FindAllString(was, -1))
	wide, tall := area[2]-area[0]+1, area[3]-area[1]+1
	switch {
	case kind != "multiLvlStr" && (wide == 1 || tall == 1):
		return f.chartLine(ws, sheet, area, kind, was, was, all)
	case kind != "multiLvlStr" || levels != wide && levels != tall:
		return "", false
	}
	level, ok := 0, true // the first is the nearest to the values
	fresh := chartLevel.ReplaceAllStringFunc(was, func(found string) string {
		m, line := chartLevel.FindStringSubmatch(found), slices.Clone(area)
		if levels == wide {
			line[0], line[2] = area[2]-level, area[2]-level
		} else {
			line[1], line[3] = area[3]-level, area[3]-level
		}
		level++
		points, done := f.chartLine(ws, sheet, line, kind, m[2], was, all)
		ok = ok && done
		return m[1] + points + m[3]
	})
	return withCount(fresh, len(shownPlaces(ws, area, all, levels == wide))), ok
}

// cornersOf are the first and the last cell of a reference, without $.
func cornersOf(sides []referenceSide) (first, last string) {
	first, last, ranged := strings.Cut(strings.ReplaceAll(sides[0].cells, "$", ""), ":")
	if len(sides) > 1 {
		return first, strings.ReplaceAll(sides[1].cells, "$", "")
	}
	if !ranged {
		last = first
	}
	return first, last
}

// shownPlaces are the rows of an area, or its columns, that a chart draws.
func shownPlaces(ws *xlsxWorksheet, area []int, all, down bool) []int {
	first, last, hidden := area[0], area[2], map[int]bool{}
	if down {
		first, last = area[1], area[3]
		for _, r := range ws.SheetData.Row {
			hidden[r.R] = r.Hidden
		}
	} else if ws.Cols != nil {
		for _, c := range ws.Cols.Col {
			for at := max(c.Min, first); c.Hidden && at <= min(c.Max, last); at++ {
				hidden[at] = true
			}
		}
	}
	places := make([]int, 0, last-first+1)
	for at := first; at <= last; at++ {
		if all || !hidden[at] {
			places = append(places, at)
		}
	}
	return places
}

// withCount is the inside of a copy with its number of places.
func withCount(inside string, n int) string {
	return chartCount.ReplaceAllString(inside, `<${1}ptCount val="`+strconv.Itoa(n)+`"/>`)
}

// chartLine is was with the values of a row or a column of cells: whole is the
// copy it is in, where the way its names are written is to be found.
func (f *File) chartLine(ws *xlsxWorksheet, sheet string, area []int, kind, was, whole string, all bool) (string, bool) {
	count := chartCount.FindStringSubmatch(whole)
	if count == nil {
		return "", false
	}
	down := area[1] != area[3]
	places := shownPlaces(ws, area, all, down)
	old, more := map[int]string{}, map[int]string{}
	for _, m := range chartPoints.FindAllStringSubmatch(was, -1) {
		if idx := chartIndex.FindStringSubmatch(m[2]); idx != nil {
			at, _ := strconv.Atoi(idx[1])
			old[at], more[at] = html.UnescapeString(m[3]), strings.TrimSpace(strings.Replace(m[2], idx[0], "", 1))
		}
	}
	same, points, p := count[2] == strconv.Itoa(len(places)), strings.Builder{}, count[1]
	last := 0
	if n := len(ws.SheetData.Row); n > 0 {
		last = ws.SheetData.Row[n-1].R
	}
	for i, at := range places {
		col, row := at, area[1]
		if down {
			col, row = area[0], at
		}
		if row > last {
			break
		}
		value, there := f.chartValue(sheet, col, row, kind == "num")
		was, had := old[i]
		same = same && there == had && (value == was || kind == "num" && sameNumber(value, was))
		delete(old, i)
		if !there {
			continue
		}
		points.WriteString("<" + p + `pt idx="` + strconv.Itoa(i) + `"`)
		if more[i] != "" {
			points.WriteString(" " + more[i])
		}
		points.WriteString("><" + p + "v>" + formulaEscaper.Replace(value) + "</" + p + "v></" + p + "pt>")
	}
	if same && len(old) == 0 {
		return was, true
	}
	inside := withCount(chartPoints.ReplaceAllLiteralString(was, ""), len(places))
	if cut := chartCount.FindStringIndex(inside); cut != nil {
		return inside[:cut[1]] + points.String() + inside[cut[1]:], true
	}
	return points.String() + inside, true
}

func sameNumber(a, b string) bool {
	x, err := strconv.ParseFloat(a, 64)
	y, e := strconv.ParseFloat(b, 64)
	return err == nil && e == nil && x == y
}

// chartValue is a cell as a chart has it: a number, 0 for a text among
// numbers, or a text as it is shown. there is false for an empty cell.
func (f *File) chartValue(sheet string, col, row int, number bool) (value string, there bool) {
	cell, err := CoordinatesToCellName(col, row)
	if err != nil || f.isCovered(sheet, cell) {
		return "", false
	}
	value, err = f.GetCellValue(sheet, cell, Options{RawCellValue: number})
	if err != nil || value == "" {
		return "", false
	}
	if _, err := strconv.ParseFloat(value, 64); number && err != nil && !slices.Contains(writtenErrors, value) {
		return "0", true
	}
	return value, true
}

// newNumCache and newStrRef have a copy with nothing in it yet: Recalculate
// writes there the values of the cells, for who does not read them. The
// numbers are shown as the first cell of ref shows its own.
func (f *File) newNumCache(ref string) *cNumCache {
	n := &cNumCache{FormatCode: "General", PtCount: &attrValInt{Val: intPtr(0)}}
	if sheet, area := chartArea(ref); sheet != "" {
		cell, _ := CoordinatesToCellName(area[0], area[1])
		if code := f.formatOf(sheet, cell); code != "" {
			n.FormatCode = code
		}
	}
	return n
}

func newStrRef(ref string) *cStrRef {
	r := &cStrRef{F: ref}
	if sheet, _ := chartArea(ref); sheet != "" {
		r.StrCache = &cStrCache{PtCount: &attrValInt{Val: intPtr(0)}}
	}
	return r
}

// newCat is where the points of a chart are, numbers or days, or what they are
// named.
func (f *File) newCat(ref string) *cCat {
	if numbers, texts := f.whatIsIn(ref); numbers && !texts {
		return &cCat{NumRef: &cNumRef{F: ref, NumCache: f.newNumCache(ref)}}
	}
	return &cCat{StrRef: newStrRef(ref)}
}

// chartArea is the sheet and the cells, from column and row to column and row,
// that a chart's reference names; "" for one of no sheet, as a name written
// there.
func chartArea(ref string) (sheet string, area []int) {
	sides, end := referenceAt(ref, 0)
	if len(sides) == 0 || end != len(ref) || sides[0].sheet == "" {
		return "", nil
	}
	first, last := cornersOf(sides)
	switch sideShape(first) { // whole columns, whole rows
	case "A":
		first, last = first+"1", last+strconv.Itoa(TotalRows)
	case "1":
		first, last = "A"+first, lastColumn+last
	}
	area, err := cellRefsToCoordinates(first, last)
	if err != nil {
		return "", nil
	}
	_ = sortCoordinates(area)
	return sides[0].sheet, area
}

// mostLooked is how many cells are looked at to tell numbers from names.
const mostLooked = 100_000

// lastColumn is the last column a sheet has.
const lastColumn = "XFD"

// whatIsIn says whether the cells of ref have numbers, and texts, of the first
// ones with something in them.
func (f *File) whatIsIn(ref string) (numbers, texts bool) {
	sheet, area := chartArea(ref)
	if sheet == "" {
		return false, false
	}
	ws, err := f.workSheetReader(sheet)
	if err != nil {
		return false, false
	}
	for _, at := range ws.filledIn(area, mostLooked) {
		number, text := f.kindAt(sheet, at[0], at[1])
		numbers, texts = numbers || number, texts || text
	}
	return numbers, texts
}

// filledPart is the area up to the last row, or the last column, with something
// in it, when it goes on to the end of the sheet.
func (ws *xlsxWorksheet) filledPart(area []int) []int {
	out := slices.Clone(area)
	if area[3] < TotalRows && area[2] < MaxColumns {
		return out
	}
	wide, tall := ws.filledTo()
	if area[3] == TotalRows {
		out[3] = max(area[1], tall)
	}
	if area[2] == MaxColumns {
		out[2] = max(area[0], wide)
	}
	return out
}

// filledTo is the last column and the last row with something in them.
func (ws *xlsxWorksheet) filledTo() (wide, tall int) {
	for _, row := range ws.SheetData.Row {
		for _, c := range row.C {
			if c.V == "" && c.IS == nil && c.F == nil {
				continue
			}
			tall = max(tall, row.R)
			if col, _, err := CellNameToCoordinates(c.R); err == nil {
				wide = max(wide, col)
			}
		}
	}
	return wide, tall
}

// filledIn are the column and the row of the cells of an area that have a
// value, the first ones up to most: those of a whole column are few.
func (ws *xlsxWorksheet) filledIn(area []int, most int) (out [][2]int) {
	for _, row := range ws.SheetData.Row {
		if !within(row.R, area[1], area[3]) {
			continue
		}
		for _, c := range row.C {
			if c.V == "" && c.IS == nil {
				continue
			}
			col, _, err := CellNameToCoordinates(c.R)
			if err != nil || !within(col, area[0], area[2]) {
				continue
			}
			if out = append(out, [2]int{col, row.R}); len(out) == most {
				return out
			}
		}
	}
	return out
}

func within(n, first, last int) bool { return first <= n && n <= last }

// kindAt: what the cell has is a number, or a text; neither for one that has
// nothing, an error, or a formula with no result yet.
func (f *File) kindAt(sheet string, col, row int) (number, text bool) {
	cell, _ := CoordinatesToCellName(col, row)
	value, err := f.GetCellValue(sheet, cell, Options{RawCellValue: true})
	kind, _ := f.GetCellType(sheet, cell)
	if err != nil || value == "" || kind == CellTypeError {
		return false, false
	}
	_, err = strconv.ParseFloat(value, 64)
	number = err == nil && (kind == CellTypeUnset || kind == CellTypeNumber)
	return number, !number
}

// isCovered: the cell is under a merged one, and not its first: it has nothing
// of its own.
func (f *File) isCovered(sheet, cell string) bool {
	ws, err := f.workSheetReader(sheet)
	if err != nil {
		return false
	}
	ws.mu.Lock()
	defer ws.mu.Unlock()
	first, err := ws.mergeCellsParser(cell)
	return err == nil && first != cell
}

// formatOf is the number format of a cell, as it is written; "" for none.
func (f *File) formatOf(sheet, cell string) string {
	id, err := f.GetCellStyle(sheet, cell)
	if err != nil {
		return ""
	}
	s, err := f.GetStyle(id)
	switch {
	case err != nil || s.CustomNumFmt == nil && s.NumFmt == 0:
		return ""
	case s.CustomNumFmt != nil:
		return *s.CustomNumFmt
	}
	if code, ok := builtInNumFmt[s.NumFmt]; ok {
		return code
	}
	return ofItsCountry(s.NumFmt)
}

// ofItsCountry is the format of days or of hours for those that each country
// writes in its own way, "" for the others.
func ofItsCountry(id int) string {
	switch {
	case within(id, 32, 35):
		return builtInNumFmt[20]
	case within(id, 27, 36), within(id, 50, 58):
		return builtInNumFmt[14]
	}
	return ""
}
