// calcindex.go: where each value of a column is, for the formulas that look
// for one. Ten thousand COUNTIF or VLOOKUP over ten thousand rows read a
// hundred million cells; with this, each reads those it is after.
//
// What is found is what a reading of all the cells finds: the index gives
// those that may be equal, and the same comparison as always decides.
//
// Copyright (c) 2026 AGILira - A. Giordano
// SPDX-License-Identifier: BSD-3-Clause

package spreadsheets

import (
	"math"
	"slices"
	"strings"
	"sync"
	"unicode"
)

// keptRange is a range with its values, asked for more than once. It only
// grows, and by rows: those it has do not change.
type keptRange struct {
	mu      sync.Mutex
	matrix  [][]formulaArg
	columns map[int]*keptColumn
}

// keptColumn is a column of it: its values in order, and where they are.
type keptColumn struct {
	line []*formulaArg
	// all has each value there is, numbers and texts those that may be
	// equal to one
	all     map[cellValue]*valueRows
	numbers map[uint64][]*valueRows
	texts   map[string][]*valueRows
	// odd is of a value that is none of those a cell has
	odd bool
}

// cellValue is what a cell has, to the last bit and letter.
type cellValue struct {
	kind   ArgType
	yes    bool
	number uint64
	text   string
}

// valueRows is a value, and the rows that have it, in order.
type valueRows struct {
	value *formulaArg
	at    []int
}

// before is how many of the rows are before that one.
func (s *valueRows) before(row int) int {
	at, _ := slices.BinarySearch(s.at, row)
	return at
}

// indexed calls fn with the column at of arg, when arg has the values of a
// range that is kept; false when it has not.
func indexed(arg formulaArg, at int, fn func(*keptColumn)) bool {
	k, rows := arg.kept, len(arg.Matrix)
	if k == nil || rows == 0 || at >= len(arg.Matrix[0]) {
		return false
	}
	k.mu.Lock()
	defer k.mu.Unlock()
	same := func(r int) bool {
		return len(k.matrix[r]) > at && len(arg.Matrix[r]) > at && &k.matrix[r][at] == &arg.Matrix[r][at]
	}
	if rows > len(k.matrix) || !same(0) || !same(rows-1) {
		return false
	}
	c := k.columns[at]
	if c == nil {
		c = &keptColumn{all: map[cellValue]*valueRows{}, numbers: map[uint64][]*valueRows{}, texts: map[string][]*valueRows{}}
		if k.columns == nil {
			k.columns = map[int]*keptColumn{}
		}
		k.columns[at] = c
	}
	for r := len(c.line); r < rows; r++ {
		c.add(&arg.Matrix[r][at])
	}
	if c.odd {
		return false
	}
	fn(c)
	return true
}

// add puts a value after the others.
func (c *keptColumn) add(v *formulaArg) {
	row := len(c.line)
	c.line = append(c.line, v)
	key := cellValue{kind: v.Type}
	switch v.Type {
	case ArgNumber:
		key.yes, key.number = v.Boolean, math.Float64bits(v.Number)
	case ArgString, ArgError:
		key.text = v.String
	case ArgEmpty:
		return // none looks for it here
	default:
		c.odd = true
		return
	}
	s := c.all[key]
	if s == nil {
		s = &valueRows{value: v}
		c.all[key] = s
		switch {
		case v.Type == ArgNumber && !v.Boolean:
			c.numbers[nearNumber(v.Number)] = append(c.numbers[nearNumber(v.Number)], s)
		case v.Type == ArgString:
			c.texts[anyCase(v.String)] = append(c.texts[anyCase(v.String)], s)
			if n, ok := textNumber(v.String); ok { // a criterion takes "12" for 12
				c.numbers[nearNumber(n)] = append(c.numbers[nearNumber(n)], s)
			}
		}
	}
	s.at = append(s.at, row)
}

// nearNumber is the same, or the next one, for numbers that compareNumbers
// has as equal: they are no further from each other than 2e-14 of
// themselves, and it changes at some 6e-14.
func nearNumber(n float64) uint64 {
	if n == 0 {
		n = 0 // and not -0
	}
	return math.Float64bits(n) >> 8
}

// anyCase is the same for texts that differ by their case alone.
func anyCase(text string) string {
	return strings.Map(func(r rune) rune {
		least := r
		for next := unicode.SimpleFold(r); next != r; next = unicode.SimpleFold(next) {
			least = min(least, next)
		}
		return least
	}, strings.ToLower(text))
}

// equal are the values equals says yes to, of those that may be value.
func (c *keptColumn) equal(value formulaArg, equals func(formulaArg) bool) []*valueRows {
	var found []*valueRows
	take := func(those []*valueRows) {
		for _, s := range those {
			if equals(*s.value) {
				found = append(found, s)
			}
		}
	}
	if value.Type == ArgString {
		take(c.texts[anyCase(value.String)])
		return found
	}
	near := nearNumber(value.Number)
	take(c.numbers[near-1])
	take(c.numbers[near])
	take(c.numbers[near+1])
	return found
}

// ofValue says the criterion asks for a number or a text, as they are.
func (c *criterion) ofValue() bool {
	return (c.op == "" || c.op == "=") && c.re == nil && (c.kind == criterionNumber || c.kind == criterionText)
}

// rowsOf are the rows of all those values before the one given, in order.
func rowsOf(found []*valueRows, before int) []int {
	if len(found) == 1 {
		return found[0].at[:found[0].before(before)]
	}
	var rows []int
	for _, s := range found {
		rows = append(rows, s.at[:s.before(before)]...)
	}
	slices.Sort(rows)
	return rows
}

// columnLine is a column of an array, as lookupColumn gives it.
func columnLine(arg formulaArg, at int) (line []*formulaArg) {
	if !indexed(arg, at, func(c *keptColumn) { line = c.line[:len(arg.Matrix):len(arg.Matrix)] }) {
		line = lookupColumn(arg.Matrix, at)
	}
	return line
}

// lookupInColumn is lookupExact in the first column of an array.
func lookupInColumn(value, arg formulaArg, wild, fromEnd bool) int {
	at, done := -1, false
	asked := criterion{value: emptyAs(value, newNumberFormulaArg(0))}
	if kind := asked.value; kind.Type == ArgString && wild {
		asked.wildcards(kind.String)
	}
	if v := asked.value; asked.re == nil && (v.Type == ArgString || v.Type == ArgNumber && !v.Boolean) {
		kind := lookupKind(v)
		done = indexed(arg, 0, func(c *keptColumn) {
			for _, s := range c.equal(v, func(cell formulaArg) bool {
				if lookupKind(cell) != kind {
					return false
				}
				if v.Type == ArgString {
					return strings.EqualFold(cell.String, v.String)
				}
				return compareValues(cell, v) == 0
			}) {
				n := s.before(len(arg.Matrix))
				switch {
				case n == 0:
				case fromEnd:
					at = max(at, s.at[n-1])
				case at < 0 || s.at[0] < at:
					at = s.at[0]
				}
			}
		})
	}
	if done {
		return at
	}
	return lookupExact(value, columnLine(arg, 0), wild, fromEnd)
}

// lookupInLine is lookupExact in an array of one row or one column.
func lookupInLine(value, arg formulaArg, wild, fromEnd bool) int {
	if matrixWidth(arg.Matrix) == 1 {
		return lookupInColumn(value, arg, wild, fromEnd)
	}
	return lookupExact(value, lookupLine(arg, false), wild, fromEnd)
}
