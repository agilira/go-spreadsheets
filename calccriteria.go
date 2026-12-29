// calccriteria.go: COUNTIF, SUMIF and their family, one way for all of
// them: what a criterion asks, and the cells it is asked of.
//
// Copyright (c) 2026 AGILira - A. Giordano
// SPDX-License-Identifier: BSD-3-Clause

package spreadsheets

import (
	"container/list"
	"math"
	"regexp"
	"strings"
)

// criterion is what a cell is asked: ">=10", "Ross*", "", "<>x".
type criterion struct {
	op    string // =, <>, <, <=, >, >=; "" for a value given as itself
	kind  criterionKind
	value formulaArg
	re    *regexp.Regexp
}

type criterionKind byte

const (
	criterionText criterionKind = iota
	criterionNumber
	criterionLogical
	criterionError
	criterionBlank
)

// newCriterion reads a criterion; failed is an error when it cannot be
// told what it asks, never a criterion no cell answers.
func (fn *formulaFuncs) newCriterion(arg formulaArg) (c criterion, failed formulaArg) {
	switch {
	case arg.Type == ArgError:
		return criterion{kind: criterionError, value: arg}, formulaArg{}
	case arg.Type == ArgEmpty || arg.Type == ArgUnknown:
		return criterion{kind: criterionNumber, value: newNumberFormulaArg(0)}, formulaArg{}
	case arg.Type == ArgNumber && arg.Boolean:
		return criterion{kind: criterionLogical, value: arg}, formulaArg{}
	case arg.Type == ArgNumber:
		return criterion{kind: criterionNumber, value: arg}, formulaArg{}
	}
	text := arg.Value()
	for _, op := range []string{"<>", "<=", ">=", "<", ">", "="} {
		if rest, ok := strings.CutPrefix(text, op); ok {
			c.op, text = op, rest
			break
		}
	}
	if text == "" {
		c.kind = criterionBlank
		return c, formulaArg{}
	}
	if n, ok := textNumber(text); ok {
		c.kind, c.value = criterionNumber, newNumberFormulaArg(n)
		return c, formulaArg{}
	}
	if yes := strings.EqualFold(text, "TRUE"); yes || strings.EqualFold(text, "FALSE") {
		c.kind, c.value = criterionLogical, newBoolFormulaArg(yes)
		return c, formulaArg{}
	}
	if at := (formulaEval{f: fn.f, ctx: fn.ctx}).dated(newStringFormulaArg(text)); at.Type == ArgNumber {
		c.kind, c.value = criterionNumber, at
		return c, formulaArg{}
	} else if localDate.MatchString(text) || localNumber.MatchString(text) {
		return c, newErrorFormulaArg(formulaErrorVALUE, text+" can be read in more than one way: use DATE() or a plain number")
	}
	if strings.HasPrefix(text, "#") {
		c.kind, c.value = criterionError, newErrorFormulaArg(strings.ToUpper(text), text)
		return c, formulaArg{}
	}
	c.value = newStringFormulaArg(strings.ToLower(text))
	if c.op == "" || c.op == "=" || c.op == "<>" {
		c.wildcards(text)
	}
	return c, formulaArg{}
}

// wildcards reads * and ?, and ~ before one that is itself, and gives the
// expression of the text.
func (c *criterion) wildcards(text string) string {
	var pattern, plain strings.Builder
	wild := false
	for i := 0; i < len(text); i++ {
		switch ch := text[i]; {
		case ch == '~' && i+1 < len(text) && strings.IndexByte("*?~", text[i+1]) >= 0:
			i++
			pattern.WriteString(regexp.QuoteMeta(text[i : i+1]))
			plain.WriteByte(text[i])
		case ch == '*':
			wild = true
			pattern.WriteString(".*")
		case ch == '?':
			wild = true
			pattern.WriteString(".")
		default:
			pattern.WriteString(quotedByte(ch))
			plain.WriteByte(ch)
		}
	}
	c.value = newStringFormulaArg(strings.ToLower(plain.String()))
	if wild {
		c.re, _ = regexp.Compile("(?is)^" + pattern.String() + "$")
	}
	return "(?is)^" + pattern.String() + "$"
}

func quotedByte(ch byte) string {
	if ch < 0x80 {
		return regexp.QuoteMeta(string(rune(ch)))
	}
	return string([]byte{ch}) // a part of a longer character
}

// answers says whether the cell v is one asked for.
func (c *criterion) answers(v formulaArg) bool {
	if c.op == "<>" {
		return !c.equals(v)
	}
	if c.op == "" || c.op == "=" {
		return c.equals(v)
	}
	switch c.kind {
	case criterionNumber:
		return v.Type == ArgNumber && !v.Boolean && compared(c.op, compareNumbers(v.Number, c.value.Number))
	case criterionLogical:
		return v.Type == ArgNumber && v.Boolean && compared(c.op, compareNumbers(v.Number, c.value.Number))
	case criterionText:
		return v.Type == ArgString && compared(c.op, compareTexts(v.String, c.value.String))
	}
	return false
}

func (c *criterion) equals(v formulaArg) bool {
	switch c.kind {
	case criterionNumber:
		if v.Type == ArgString {
			n, ok := textNumber(v.String)
			return ok && compareNumbers(n, c.value.Number) == 0
		}
		return v.Type == ArgNumber && !v.Boolean && compareNumbers(v.Number, c.value.Number) == 0
	case criterionLogical:
		return v.Type == ArgNumber && v.Boolean && v.Number == c.value.Number
	case criterionError:
		return v.Type == ArgError && v.String == c.value.String
	case criterionBlank:
		return v.Type == ArgEmpty || v.Type == ArgUnknown || c.op == "" && v.Type == ArgString && v.String == ""
	}
	if v.Type != ArgString {
		return false
	}
	if c.re != nil {
		return c.re.MatchString(v.String)
	}
	return strings.ToLower(v.String) == c.value.String
}

// area is the cells of an argument: those it has, and how many it covers
// (a whole column is given no further than the sheet's last row).
type area struct {
	matrix     [][]formulaArg
	rows, cols int
}

func areaOf(arg formulaArg) area {
	switch arg.Type {
	case ArgMatrix:
	case ArgList:
		arg.Matrix = [][]formulaArg{arg.List}
	default:
		arg.Matrix = [][]formulaArg{{arg}}
	}
	a := area{matrix: arg.Matrix, rows: len(arg.Matrix), cols: matrixWidth(arg.Matrix)}
	if arg.cellRanges != nil && arg.cellRanges.Len() == 1 {
		cr := arg.cellRanges.Front().Value.(cellRange)
		a.rows, a.cols = abs(cr.To.Row-cr.From.Row)+1, abs(cr.To.Col-cr.From.Col)+1
	}
	return a
}

func abs(n int) int { return max(n, -n) }

func (a area) at(r, c int) formulaArg {
	if r < len(a.matrix) && c < len(a.matrix[r]) {
		return a.matrix[r][c]
	}
	return newEmptyFormulaArg()
}

// matching calls each with the place of each cell that answers all of the
// criteria: pairs is ranges and what each is asked. It gives how many
// more answer past the cells the sheet has.
func (fn *formulaFuncs) matching(pairs []formulaArg, each func(r, c int)) (more float64, failed formulaArg) {
	areas, asked := make([]area, 0, len(pairs)/2), make([]criterion, 0, len(pairs)/2)
	rows, cols, blank := 0, 0, true
	for i := 0; i+1 < len(pairs); i += 2 {
		a := areaOf(pairs[i])
		c, failed := fn.newCriterion(pairs[i+1])
		if failed.Type == ArgError {
			return 0, failed
		}
		if len(areas) > 0 && (a.rows != areas[0].rows || a.cols != areas[0].cols) {
			return 0, newErrorFormulaArg(formulaErrorVALUE, formulaErrorVALUE)
		}
		areas, asked = append(areas, a), append(asked, c)
		rows, cols = max(rows, len(a.matrix)), max(cols, matrixWidth(a.matrix))
		blank = blank && c.answers(newEmptyFormulaArg())
	}
	try := func(r, c int) {
		for i := range asked {
			if !asked[i].answers(areas[i].at(r, c)) {
				return
			}
		}
		each(r, c)
	}
	if few, ok := fewestRows(pairs, asked, cols); ok {
		for _, r := range few {
			try(r, 0)
		}
		return 0, formulaArg{} // no empty cell is one of them
	}
	for r := range rows {
		for c := range cols {
			try(r, c)
		}
	}
	if blank && len(areas) > 0 {
		more = float64(areas[0].rows)*float64(areas[0].cols) - float64(rows)*float64(cols)
	}
	return more, formulaArg{}
}

// fewestRows are the rows of the one column, the index of a range kept
// says, that may answer all of the criteria: those of the one with fewest.
func fewestRows(pairs []formulaArg, asked []criterion, cols int) (few []int, ok bool) {
	if cols != 1 {
		return nil, false
	}
	for i := range asked {
		if !asked[i].ofValue() {
			continue
		}
		indexed(pairs[2*i], 0, func(c *keptColumn) {
			found, count := c.equal(asked[i].value, asked[i].answers), 0
			for _, s := range found {
				count += s.before(len(pairs[2*i].Matrix))
			}
			if !ok || count < len(few) {
				few, ok = rowsOf(found, len(pairs[2*i].Matrix)), true
			}
		})
	}
	return few, ok
}

// countOf is how many cells of a column answer a criterion, by its index.
func countOf(pairs []formulaArg, asked *criterion) (count int, ok bool) {
	if len(pairs) != 2 || matrixWidth(pairs[0].Matrix) != 1 || !asked.ofValue() {
		return 0, false
	}
	ok = indexed(pairs[0], 0, func(c *keptColumn) {
		for _, s := range c.equal(asked.value, asked.answers) {
			count += s.before(len(pairs[0].Matrix))
		}
	})
	return count, ok
}

func argsOf(in *list.List) []formulaArg {
	args := make([]formulaArg, 0, in.Len())
	for arg := in.Front(); arg != nil; arg = arg.Next() {
		args = append(args, arg.Value.(formulaArg))
	}
	return args
}

// countMatching is COUNTIF and COUNTIFS.
func (fn *formulaFuncs) countMatching(pairs []formulaArg) formulaArg {
	if len(pairs) == 2 && pairs[0].kept != nil {
		if asked, failed := fn.newCriterion(pairs[1]); failed.Type != ArgError {
			if count, ok := countOf(pairs, &asked); ok {
				return newNumberFormulaArg(float64(count))
			}
		}
	}
	count := 0
	more, failed := fn.matching(pairs, func(int, int) { count++ })
	if failed.Type == ArgError {
		return failed
	}
	return newNumberFormulaArg(float64(count) + more)
}

// valuesMatching are the numbers of from at the places that answer pairs;
// an error there is the answer.
func (fn *formulaFuncs) valuesMatching(from formulaArg, pairs []formulaArg, sameShape bool) (values []float64, failed formulaArg) {
	if from.Type == ArgError && from.cellRefs == nil {
		return nil, from
	}
	source, asked := areaOf(from), areaOf(pairs[0])
	if source.rows != asked.rows || source.cols != asked.cols {
		if sameShape {
			return nil, newErrorFormulaArg(formulaErrorVALUE, formulaErrorVALUE)
		}
		// SUMIF takes the first cell, and as many as it asks
		if source, failed = fn.reshaped(from, asked); failed.Type == ArgError {
			return nil, failed
		}
	}
	_, wrong := fn.matching(pairs, func(r, c int) {
		switch v := source.at(r, c); {
		case v.Type == ArgError && failed.Type != ArgError:
			failed = v
		case v.Type == ArgNumber && !v.Boolean:
			values = append(values, v.Number)
		}
	})
	if wrong.Type == ArgError {
		return nil, wrong
	}
	return values, failed
}

// reshaped is the area as large as like, from the first cell of from.
func (fn *formulaFuncs) reshaped(from formulaArg, like area) (area, formulaArg) {
	var first cellRef
	switch {
	case from.cellRanges != nil && from.cellRanges.Len() == 1:
		cr := from.cellRanges.Front().Value.(cellRange)
		first = cellRef{Sheet: cr.From.Sheet, Col: min(cr.From.Col, cr.To.Col), Row: min(cr.From.Row, cr.To.Row)}
	case from.cellRefs != nil && from.cellRefs.Len() == 1:
		first = from.cellRefs.Front().Value.(cellRef)
	default:
		return areaOf(from), formulaArg{}
	}
	ranges := list.New()
	ranges.PushBack(cellRange{From: first, To: cellRef{
		Sheet: first.Sheet, Col: min(first.Col+like.cols-1, MaxColumns), Row: min(first.Row+like.rows-1, TotalRows),
	}})
	arg, err := fn.f.rangeResolver(fn.ctx, list.New(), ranges)
	if err != nil {
		return area{}, newErrorFormulaArg(formulaErrorVALUE, err.Error())
	}
	return areaOf(arg), formulaArg{}
}

// overMatching is SUMIF, AVERAGEIF (single) and SUMIFS, AVERAGEIFS,
// MAXIFS, MINIFS: total of the values that answer.
func (fn *formulaFuncs) overMatching(name string, argsList *list.List, single bool, total func([]float64) formulaArg) formulaArg {
	args := argsOf(argsList)
	var from formulaArg
	switch {
	case single && len(args) != 2 && len(args) != 3:
		return newErrorFormulaArg(formulaErrorVALUE, name+" requires at least 2 arguments")
	case single && len(args) == 3:
		from, args = args[2], args[:2]
	case single:
		from = args[0]
	case len(args) < 3:
		return newErrorFormulaArg(formulaErrorVALUE, name+" requires at least 3 arguments")
	case len(args)%2 != 1:
		return newErrorFormulaArg(formulaErrorNA, formulaErrorNA)
	default:
		from, args = args[0], args[1:]
	}
	values, failed := fn.valuesMatching(from, args, !single)
	if failed.Type == ArgError {
		return failed
	}
	return total(values)
}

func sumOf(values []float64) formulaArg {
	sum := 0.0
	for _, v := range values {
		sum += v
	}
	return newNumberFormulaArg(sum)
}

func averageOf(values []float64) formulaArg {
	if len(values) == 0 {
		return newErrorFormulaArg(formulaErrorDIV, formulaErrorDIV)
	}
	return newNumberFormulaArg(sumOf(values).Number / float64(len(values)))
}

// furthest is the largest (by 1) or the smallest (by -1), 0 of none.
func furthest(by float64) func([]float64) formulaArg {
	return func(values []float64) formulaArg {
		if len(values) == 0 {
			return newNumberFormulaArg(0)
		}
		best := math.Inf(-1)
		for _, v := range values {
			best = max(best, by*v)
		}
		return newNumberFormulaArg(by * best)
	}
}
