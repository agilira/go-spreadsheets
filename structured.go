// Copyright 2026 AGILira - A. Giordano. All rights reserved. Use of this
// source code is governed by a BSD-style license that can be found in the
// LICENSE file.

package spreadsheets

import (
	"container/list"
	"regexp"
	"strings"
)

// calcTable is a table as formulas ask for its cells: Table1[Price].
type calcTable struct {
	sheet                  string
	left, top, right, last int
	heads, totals          int // how many rows of each
	columns                []string
	had                    []string // the names they have in the file, still
}

// tableOf is the table as a calculation needs it, its columns named as their
// heads are now.
func (f *File) tableOf(sheet string, t *xlsxTable) (*calcTable, bool) {
	at, err := rangeRefToCoordinates(t.Ref)
	if err != nil {
		return nil, false
	}
	out := &calcTable{sheet: sheet, left: at[0], top: at[1], right: at[2], last: at[3], heads: t.heads(), totals: t.TotalsRowCount}
	for col := out.left; col <= out.right; col++ {
		name, had := "", ""
		if i := col - out.left; t.TableColumns != nil && i < len(t.TableColumns.TableColumn) {
			had = bstrUnmarshal(t.TableColumns.TableColumn[i].Name)
		}
		if out.heads > 0 {
			cell, _ := CoordinatesToCellName(col, out.top)
			name, _ = f.GetCellValue(sheet, cell, Options{RawCellValue: true})
		} else {
			name = had
		}
		out.columns, out.had = append(out.columns, name), append(out.had, had)
	}
	return out, true
}

// structuredItem is a part of what is asked of a table: [Price], [#All]. A
// ' keeps the letter after it as it is.
var structuredItem = regexp.MustCompile(`\[((?:'.|[^\[\]'])*)\]`)

// structured is the value of Table1[...], and false when it is no table's.
func (e formulaEval) structured(text string) (formulaArg, bool) {
	name, asked, _ := strings.Cut(text, "[")
	t := e.f.calcBook().tables[strings.ToLower(name)]
	if t == nil {
		return formulaArg{}, false
	}
	wrong := newErrorFormulaArg(formulaErrorREF, formulaErrorREF)
	cr := cellRange{From: cellRef{Sheet: t.sheet, Col: t.left, Row: t.top + t.heads}, To: cellRef{Sheet: t.sheet, Col: t.right, Row: t.last - t.totals}}
	parts, columns := tableParts(strings.TrimSuffix(asked, "]"))
	if len(parts) > 0 {
		row := 0
		if e.sheet == t.sheet {
			_, row, _ = CellNameToCoordinates(e.cell)
		}
		if failed := t.rows(parts, row, &cr); failed != "" {
			return newErrorFormulaArg(failed, failed), true
		}
	}
	if len(columns) > 0 {
		from, to := t.column(columns[0]), t.column(columns[len(columns)-1])
		if from < 0 || to < 0 {
			return wrong, true
		}
		cr.From.Col, cr.To.Col = t.left+min(from, to), t.left+max(from, to)
	}
	if cr.From.Row > cr.To.Row {
		return wrong, true
	}
	ranges := list.New()
	ranges.PushBack(cr)
	arg, err := e.f.rangeResolver(e.ctx, list.New(), ranges)
	if err != nil { // more cells than are calculated
		e.ctx.met |= metUnknown
		return newErrorFormulaArg(formulaErrorNUM, err.Error()), true
	}
	return arg, true
}

// tableParts are the sections (#all, #this row) and the columns, one or the
// first and the last, named between the outer brackets.
func tableParts(asked string) (sections, columns []string) {
	if rest, ok := strings.CutPrefix(asked, "@"); ok {
		sections, asked = append(sections, "#this row"), rest
	}
	items := []string{asked}
	if strings.HasPrefix(strings.TrimSpace(asked), "[") {
		items = nil
		for _, m := range structuredItem.FindAllStringSubmatch(asked, -1) {
			items = append(items, m[1])
		}
	}
	for _, item := range items {
		if strings.HasPrefix(item, "#") {
			sections = append(sections, strings.ToLower(item))
		} else if item != "" {
			columns = append(columns, unquoteColumn(item))
		}
	}
	return sections, columns
}

func unquoteColumn(name string) string {
	var b strings.Builder
	kept := false
	for _, r := range name {
		if r == '\'' && !kept {
			kept = true
			continue
		}
		kept = false
		b.WriteRune(r)
	}
	return b.String()
}

func (t *calcTable) column(name string) int {
	for _, names := range [][]string{t.columns, t.had} {
		for i, c := range names {
			if strings.EqualFold(c, name) {
				return i
			}
		}
	}
	return -1
}

// rows sets the rows of cr to those of the sections; row is the formula's.
// It returns the error of a formula that asks for rows there are not.
func (t *calcTable) rows(sections []string, row int, cr *cellRange) string {
	first, last := t.last+1, 0
	for _, s := range sections {
		from, to := 0, 0
		switch s {
		case "#all":
			from, to = t.top, t.last
		case "#data":
			from, to = t.top+t.heads, t.last-t.totals
		case "#headers":
			from, to = t.top, t.top+t.heads-1
		case "#totals":
			from, to = t.last-t.totals+1, t.last
		case "#this row":
			from, to = row, row
			if row < t.top+t.heads || row > t.last-t.totals {
				return formulaErrorVALUE
			}
		}
		if from == 0 || from > to {
			return formulaErrorREF
		}
		first, last = min(first, from), max(last, to)
	}
	cr.From.Row, cr.To.Row = first, last
	return ""
}

// The brackets inside the outer ones of Table1[[#All],[Price]] go to the
// parser as other letters, which are nobody's: it knows one pair alone.
const foldedOpen, foldedClose = '\uE0F0', '\uE0F1'

var unfoldTables = strings.NewReplacer(string(foldedOpen), "[", string(foldedClose), "]")

func foldTables(formula string) string {
	if strings.Count(formula, "[") < 2 && !strings.Contains(formula, "'[") && !strings.Contains(formula, "']") {
		return formula
	}
	out := []rune(formula)
	depth := 0
	var quote rune // of a text or of a sheet's name, outside brackets
	for i := 0; i < len(out); i++ {
		r := out[i]
		switch {
		case quote != 0:
			if r == quote {
				quote = 0
			}
		case depth == 0 && (r == '"' || r == '\''):
			quote = r
		case depth > 0 && r == '\'' && i+1 < len(out):
			i++ // the letter after it is as it is
			out[i] = folded(out[i])
		case r == '[':
			if depth++; depth > 1 {
				out[i] = foldedOpen
			}
		case r == ']' && depth > 0:
			if depth--; depth > 0 {
				out[i] = foldedClose
			}
		}
	}
	return string(out)
}

func folded(r rune) rune {
	switch r {
	case '[':
		return foldedOpen
	case ']':
		return foldedClose
	}
	return r
}
