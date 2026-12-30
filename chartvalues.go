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
	chartIndex  = regexp.MustCompile(`\bidx="(\d+)"`)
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
		now := chartCopy.ReplaceAllFunc(was, func(found []byte) []byte {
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

// chartValues is the inside of a copy with the values of the cells of ref;
// all, of the hidden ones too. ok is false when they are no row or column of a
// sheet there is.
func (f *File) chartValues(ref, kind, was string, all bool) (string, bool) {
	sides, end := referenceAt(ref, 0)
	if len(sides) == 0 || end != len(ref) || sides[0].sheet == "" {
		return "", false
	}
	area, err := cellRefsToCoordinates(cornersOf(sides))
	ws, e := f.workSheetReader(sides[0].sheet)
	if err != nil || e != nil {
		return "", false
	}
	_ = sortCoordinates(area)
	levels := len(chartLevel.FindAllString(was, -1))
	wide, tall := area[2]-area[0]+1, area[3]-area[1]+1
	switch {
	case kind != "multiLvlStr" && (wide == 1 || tall == 1):
		return f.chartLine(ws, sides[0].sheet, area, kind, was, was, all)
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
		points, done := f.chartLine(ws, sides[0].sheet, line, kind, m[2], was, all)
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
	if err != nil {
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
