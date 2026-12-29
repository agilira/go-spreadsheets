// Copyright 2026 AGILira - A. Giordano. All rights reserved. Use of this
// source code is governed by a BSD-style license that can be found in the
// LICENSE file.

package spreadsheets

import (
	"strings"
	"unicode/utf8"
)

// notInWords are the letters that end a word of a formula: a name, a cell, a
// sheet written without quotes.
const notInWords = " \t\r\n\"'!:;,+-*/^&=<>(){}[]#%@|~"

// writtenErrors are the errors a formula may have in it.
var writtenErrors = []string{
	formulaErrorDIV, formulaErrorNAME, formulaErrorNA, formulaErrorNUM, formulaErrorVALUE, formulaErrorREF,
	formulaErrorNULL, formulaErrorSPILL, formulaErrorCALC, formulaErrorGETTINGDATA,
}

// rewriteReferences is the formula with each reference replaced by what fn
// makes of it. All the rest, spaces, quotes and arrays included, stays as it
// is written. fn is given the sheet, "" when there is none, and the cells:
// A1, $A$1:B2, A:A, 2:3. Sheet1!A1:Sheet1!B2 is given as one, A1:B2.
func rewriteReferences(formula string, fn func(sheet, cells string) (string, error)) (string, error) {
	var b strings.Builder
	last := 0
	for at := 0; at < len(formula); {
		sides, next := referenceAt(formula, at)
		if len(sides) == 0 {
			at = next
			continue
		}
		cells := make([]string, len(sides))
		for i, s := range sides {
			cells[i] = s.cells
		}
		was := strings.Join(cells, ":")
		now, err := fn(sides[0].sheet, was)
		if err != nil {
			return formula, err
		}
		if now != was {
			b.WriteString(formula[last:at])
			if parts := strings.Split(now, ":"); len(parts) == len(sides) && now != formulaErrorREF {
				for i, s := range sides {
					parts[i] = s.prefix + parts[i]
				}
				now = strings.Join(parts, ":")
			}
			b.WriteString(now)
			last = next
		}
		at = next
	}
	if last == 0 {
		return formula, nil
	}
	return b.String() + formula[last:], nil
}

// referenceSide is a side of a reference: 'My sheet'!$B$2.
type referenceSide struct {
	prefix string // as it is written, with its !
	sheet  string // without quotes
	cells  string
}

// referenceAt is the reference that begins at a place of the formula, and
// where to go on; no sides when what is there is something else.
func referenceAt(formula string, at int) ([]referenceSide, int) {
	first, end := sideAt(formula, at)
	if first.cells == "" {
		return nil, max(end, at+1)
	}
	sides, shape := []referenceSide{first}, sideShape(first.cells)
	for end < len(formula) && formula[end] == ':' {
		side, next := sideAt(formula, end+1)
		if side.cells == "" || sideShape(side.cells) != shape || side.sheet != "" && !strings.EqualFold(side.sheet, first.sheet) {
			break
		}
		sides, end = append(sides, side), next
	}
	if len(sides) == 1 && shape != "A1" { // rate, 12: no cells
		return nil, end
	}
	return sides, end
}

// sideShape is A1 for a cell, A for a column, 1 for a row.
func sideShape(cells string) string {
	m := adjustPart.FindStringSubmatch(cells)
	switch {
	case m == nil || m[2] == "" && m[4] == "":
		return ""
	case m[2] == "":
		return "1"
	case m[4] == "":
		return "A"
	}
	return "A1"
}

// sideAt reads a side of a reference; without cells when what is there is
// something else, that ends at the place given.
func sideAt(formula string, at int) (referenceSide, int) {
	side := referenceSide{}
	end := at
	switch {
	case at >= len(formula):
		return side, at
	case formula[at] == '"':
		return side, pastQuoted(formula, at)
	case formula[at] == '#':
		return side, pastError(formula, at)
	case formula[at] == '\'':
		if end = pastQuoted(formula, at); end >= len(formula) || formula[end] != '!' {
			return side, end
		}
		side.sheet = strings.ReplaceAll(formula[at+1:end-1], "''", "'")
	default:
		if formula[at] == '[' { // of another workbook, [1]Sheet1!, or of a table
			if end = pastBrackets(formula, at); end == pastWord(formula, end) {
				return side, end
			}
		}
		end = pastWord(formula, end)
		if other := pastWord(formula, min(end+1, len(formula))); end > at && end < len(formula) && formula[end] == ':' &&
			other < len(formula) && formula[other] == '!' && sideShape(formula[at:end]) != "A1" {
			end = other // Jan:Mar!
		}
		if end == at || end >= len(formula) || formula[end] != '!' {
			if formula[at] != '[' && !callsOrAsks(formula, end) && sideShape(formula[at:end]) != "" {
				side.cells = formula[at:end]
			}
			return side, end
		}
		side.sheet = formula[at:end]
	}
	side.prefix = formula[at : end+1]
	from := end + 1
	if end = pastWord(formula, from); !callsOrAsks(formula, end) && sideShape(formula[from:end]) != "" {
		side.cells = formula[from:end]
	}
	return side, end
}

// callsOrAsks says whether the word that ends there is a function, LOG10(,
// or a table, T1[.
func callsOrAsks(formula string, end int) bool {
	return end < len(formula) && (formula[end] == '(' || formula[end] == '[')
}

func pastWord(formula string, at int) int {
	for at < len(formula) {
		r, size := utf8.DecodeRuneInString(formula[at:])
		if strings.ContainsRune(notInWords, r) {
			break
		}
		at += size
	}
	return at
}

// pastQuoted is where a text, or a name in quotes, ends; a quote twice is
// one of its letters.
func pastQuoted(formula string, at int) int {
	quote := formula[at]
	for at++; at < len(formula); at++ {
		if formula[at] != quote {
			continue
		}
		if at+1 == len(formula) || formula[at+1] != quote {
			return at + 1
		}
		at++
	}
	return at
}

// pastBrackets is where the brackets of a table end: [[#All],[It”s]].
func pastBrackets(formula string, at int) int {
	depth := 0
	for ; at < len(formula); at++ {
		switch formula[at] {
		case '\'':
			at++ // the letter after it is as it is
		case '[':
			depth++
		case ']':
			if depth--; depth == 0 {
				return at + 1
			}
		}
	}
	return len(formula)
}

// pastError is where an error ends, #REF! or #N/A; what follows a cell, as in
// A1#, is one letter.
func pastError(formula string, at int) int {
	for _, e := range writtenErrors {
		if len(formula)-at >= len(e) && strings.EqualFold(formula[at:at+len(e)], e) {
			return at + len(e)
		}
	}
	return at + 1
}

// shiftFormula is the formula of a cell copied to one so many columns and
// rows from it: what is relative goes along, what has a $ stays.
func shiftFormula(formula string, dCol, dRow int) string {
	out, _ := rewriteReferences(formula, func(_, cells string) (string, error) {
		return shiftCell(cells, dCol, dRow), nil
	})
	return out
}

// sheetOnce is the formula with the sheet of a range named once, as the
// parser takes it: 'My sheet'!A1:'My sheet'!B2 is 'My sheet'!A1:B2.
func sheetOnce(formula string) string {
	if strings.Count(formula, "!") < 2 {
		return formula
	}
	var b strings.Builder
	last := 0
	for at := 0; at < len(formula); {
		sides, next := referenceAt(formula, at)
		if len(sides) > 1 && sides[0].prefix != "" {
			b.WriteString(formula[last:at] + sides[0].prefix)
			for i, s := range sides {
				if i > 0 {
					b.WriteByte(':')
				}
				b.WriteString(s.cells)
			}
			last = next
		}
		at = next
	}
	return b.String() + formula[last:]
}
