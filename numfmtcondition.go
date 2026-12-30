// numfmtcondition.go: the conditions of a number format, [>=1000]0.0,"K";0
//
// Copyright (c) 2026 AGILira - A. Giordano
// SPDX-License-Identifier: BSD-3-Clause

package spreadsheets

import (
	"regexp"
	"strconv"
	"strings"
)

var (
	// formatWhole are the parts of a format to be taken whole, and what
	// divides its sections.
	formatWhole = regexp.MustCompile(`"[^"]*"|\\.|_.|\*.|\[[^\]]*\]|;`)
	// formatCondition is a condition: [<10], [>= -5].
	formatCondition = regexp.MustCompile(`^\[\s*(<=|>=|<>|<|>|=)\s*([+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?)\s*\]$`)
)

// formatSection is a section of a number format, without its condition.
type formatSection struct {
	code, sign string // sign is "" for no condition
	than       float64
}

// takes says whether the section has a condition that n meets.
func (s formatSection) takes(n float64) bool {
	switch s.sign {
	case "<":
		return n < s.than
	case "<=":
		return n <= s.than
	case ">":
		return n > s.than
	case ">=":
		return n >= s.than
	case "=":
		return n == s.than
	case "<>":
		return n != s.than
	}
	return false
}

// conditionalSections are the sections of a format that has conditions; nil
// for one that has none.
func conditionalSections(code string) []formatSection {
	if !strings.ContainsAny(code, "<>=") {
		return nil
	}
	all, from, some := []formatSection{{}}, 0, false
	for _, at := range formatWhole.FindAllStringIndex(code, -1) {
		part, last := code[at[0]:at[1]], &all[len(all)-1]
		m := formatCondition.FindStringSubmatch(part)
		if part != ";" && m == nil {
			continue
		}
		last.code += code[from:at[0]]
		from = at[1]
		if m == nil {
			all = append(all, formatSection{})
			continue
		}
		last.sign, some = m[1], true
		last.than, _ = strconv.ParseFloat(m[2], 64)
	}
	if !some {
		return nil
	}
	all[len(all)-1].code += code[from:]
	return all
}

// sectionFor is the format of the number n among sections with conditions,
// and whether n goes without its sign, which that section is of itself.
func sectionFor(all []formatSection, n float64) (code string, unsigned bool) {
	first := all[0]
	if first.takes(n) || first.sign == "" && n >= 0 && (len(all) < 3 || n > 0) {
		return first.code, false
	}
	if len(all) == 1 {
		return "General", false
	}
	second := all[1]
	switch {
	case second.takes(n):
		return second.code, false
	case second.sign == "" && len(all) == 2:
		return second.code, false
	case second.sign == "" && n < 0:
		return second.code, true
	case len(all) == 2:
		return `"####"`, true // none is for it: Excel fills the cell so
	}
	return all[2].code, false
}

// conditionalFormat is a value and the one section it is to be written with.
func conditionalFormat(all []formatSection, value string, cellType CellType) (string, string) {
	isNumber, _, _ := isNumeric(value)
	if cellType != CellTypeNumber && cellType != CellTypeDate || !isNumber {
		if last := all[len(all)-1].code; len(all) > 3 || strings.Contains(last, "@") {
			return value, ";;;" + last
		}
		return value, "@"
	}
	n, _ := strconv.ParseFloat(value, 64)
	code, unsigned := sectionFor(all, n)
	if unsigned {
		value = strings.TrimPrefix(value, "-")
	}
	return value, code
}
