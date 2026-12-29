// adjustformula.go: what becomes of the formulas of a workbook when rows
// and columns are put in or taken out.
//
// Copyright (c) 2026 AGILira - A. Giordano
// SPDX-License-Identifier: BSD-3-Clause

package spreadsheets

import (
	"errors"
	"regexp"
	"slices"
	"strconv"
	"strings"

	"github.com/xuri/efp"
)

var (
	errArrayCut    = errors.New("rows and columns cannot be put in or taken out inside an array formula")
	errSharedParts = errors.New("the shared formulas are too long to be given to each cell")
)

// beforeAdjust makes the formulas ready for rows or columns put in (offset
// above 0) or taken out at num. A shared formula is given to each of its
// cells: one text cannot say what each becomes. An array formula is not
// cut, as in Excel, but for those that spread by themselves.
func (f *File) beforeAdjust(sheet string, dir adjustDirection, num, offset int) error {
	ws, err := f.workSheetReader(sheet)
	if err != nil {
		return err
	}
	low, high := 1, 3
	if dir == columns {
		low, high = 0, 2
	}
	var gone [][]int
	for r := range ws.SheetData.Row {
		for i := range ws.SheetData.Row[r].C {
			c := &ws.SheetData.Row[r].C[i]
			if c.F == nil || c.F.T != STCellFormulaTypeArray || !strings.Contains(c.F.Ref, ":") {
				continue
			}
			at, err := rangeRefToCoordinates(c.F.Ref)
			if err != nil {
				return err
			}
			_ = sortCoordinates(at)
			if at[low] == at[high] || num > at[high] || num < at[low] || offset > 0 && num == at[low] {
				continue
			}
			if c.Cm == nil || *c.Cm == 0 {
				return errArrayCut
			}
			if offset < 0 && num == at[low] {
				gone = append(gone, at)
			}
		}
	}
	for _, name := range f.GetSheetList() {
		other, err := f.workSheetReader(name)
		if err != nil {
			if err.Error() == newNotWorksheetError(name).Error() {
				continue
			}
			return err
		}
		if err = other.unshare(func(_ int, formula string) bool { return name == sheet || strings.Contains(formula, "!") }); err != nil {
			return err
		}
	}
	for _, at := range gone { // the first cell goes, and what it spread with it
		for r := at[1]; r <= at[3] && r <= len(ws.SheetData.Row); r++ {
			for col := at[0]; col <= at[2] && col <= len(ws.SheetData.Row[r-1].C); col++ {
				if c := &ws.SheetData.Row[r-1].C[col-1]; c.F == nil {
					c.V, c.T, c.IS = "", "", nil
				}
			}
		}
	}
	ws.forgetArrays()
	f.formulaChecked = false
	return nil
}

// forgetArrays takes the array formulas off the cells they cover, to be
// given again from their first cells.
func (ws *xlsxWorksheet) forgetArrays() {
	for r := range ws.SheetData.Row {
		for i := range ws.SheetData.Row[r].C {
			c := &ws.SheetData.Row[r].C[i]
			c.f, c.at = "", [2]int{}
		}
	}
	ws.arraysSet = false
}

// unshare gives each cell of the shared formulas that of says its own.
func (ws *xlsxWorksheet) unshare(of func(si int, formula string) bool) error {
	type shared struct {
		parser   efp.Parser
		tokens   []efp.Token
		places   []int
		texts    []string
		col, row int
	}
	first := map[int]*shared{}
	var from []*xlsxC
	each := func(fn func(*xlsxC) error) error {
		for r := range ws.SheetData.Row {
			for i := range ws.SheetData.Row[r].C {
				if c := &ws.SheetData.Row[r].C[i]; c.F != nil && c.F.Si != nil && c.F.T == STCellFormulaTypeShared {
					if err := fn(c); err != nil {
						return err
					}
				}
			}
		}
		return nil
	}
	if err := each(func(c *xlsxC) error {
		if c.F.Ref == "" || first[*c.F.Si] != nil || !of(*c.F.Si, c.F.Content) {
			return nil
		}
		s := &shared{parser: efp.ExcelParser()}
		var err error
		if s.col, s.row, err = CellNameToCoordinates(c.R); err != nil {
			return err
		}
		s.tokens = s.parser.Parse(c.F.Content)
		for i, token := range s.tokens {
			if token.TType == efp.TokenTypeOperand && token.TSubType == efp.TokenSubTypeRange {
				s.places, s.texts = append(s.places, i), append(s.texts, token.TValue)
			}
		}
		first[*c.F.Si], from = s, append(from, c)
		return nil
	}); err != nil || len(first) == 0 {
		return err
	}
	size := 0
	if err := each(func(c *xlsxC) error {
		s := first[*c.F.Si]
		if s == nil || c.F.Ref != "" {
			return nil
		}
		col, row, err := CellNameToCoordinates(c.R)
		if err != nil {
			return err
		}
		for i, place := range s.places {
			s.tokens[place].TValue = shiftCell(s.texts[i], col-s.col, row-s.row)
		}
		formula := s.parser.Render()
		if size += len(formula); size > maxCalcText {
			return errSharedParts
		}
		c.F = &xlsxF{Content: formula, Ca: c.F.Ca}
		return nil
	}); err != nil {
		return err
	}
	for _, c := range from {
		ws.formulaSI.Delete(*c.F.Si)
		c.F = &xlsxF{Content: c.F.Content, Ca: c.F.Ca}
	}
	return nil
}

// unshareFrom is unshare of the formula whose first cell c is.
func (ws *xlsxWorksheet) unshareFrom(c *xlsxC) error {
	if c.F == nil || c.F.Si == nil || c.F.Ref == "" || c.F.T != STCellFormulaTypeShared {
		return nil
	}
	si := *c.F.Si
	return ws.unshare(func(other int, _ string) bool { return other == si })
}

// adjustPart is a side of a reference: $B$2, B, 2.
var adjustPart = regexp.MustCompile(`^(\$?)([A-Za-z]{1,3})?(\$?)([0-9]{1,7})?$`)

// adjustReference is the reference text (A1, $A$1:B2, A:A, 2:3) after rows
// or columns are put in or taken out; "#REF!" when all of it is taken out.
// keepRelative leaves alone the parts without a $.
func adjustReference(text string, keepRelative bool, dir adjustDirection, num, offset int, g *rangeGrowth) (string, error) {
	sides := strings.Split(text, ":")
	if len(sides) > 2 { // A1:A2:A3, each on its own
		for i, side := range sides {
			both, err := adjustReference(side+":"+side, keepRelative, dir, num, offset, nil)
			if err != nil {
				return text, err
			}
			sides[i], _, _ = strings.Cut(both, ":")
		}
		return strings.Join(sides, ":"), nil
	}
	parts, at := make([][]string, len(sides)), make([]int, len(sides))
	for i, side := range sides {
		m := adjustPart.FindStringSubmatch(side)
		if m == nil || m[2] == "" && m[4] == "" || len(sides) == 1 && (m[2] == "" || m[4] == "") {
			return text, nil // a name
		}
		if m[2] == "" && m[1] != "" { // $2
			m[1], m[3] = "", m[1]
		}
		parts[i] = m
		if m[2] != "" {
			col, err := ColumnNameToNumber(m[2])
			if err != nil {
				return text, err
			}
			if dir == columns && !(keepRelative && m[1] == "") {
				at[i] = col
			}
		}
		if m[4] != "" && dir == rows && !(keepRelative && m[3] == "") {
			at[i], _ = strconv.Atoi(m[4])
		}
	}
	last := len(at) - 1
	from, to := 0, last // the places of the first and of the last
	if at[0] > at[last] {
		from, to = last, 0
	}
	limit, tooFar := TotalRows, ErrMaxRows
	if dir == columns {
		limit, tooFar = MaxColumns, ErrColumnNumber
	}
	switch {
	case at[0] == 0 || at[last] == 0: // a part that stays: each on its own
		for i := range at {
			if at[i] >= num && at[i] != 0 {
				at[i] = max(1, at[i]+offset)
			}
		}
	case offset < 0:
		taken := num - offset // the first one kept after
		if at[from] >= num && at[to] < taken {
			return formulaErrorREF, nil
		}
		if at[from] >= taken {
			at[from] += offset
		} else if at[from] >= num {
			at[from] = num
		}
		if to != from {
			if at[to] >= taken {
				at[to] += offset
			} else if at[to] >= num {
				at[to] = num - 1
			}
		}
	default:
		grows := to != from && dir == rows && g.grows(at[from], at[to], num, parts[from][2] == parts[to][2], parts[to][3] != "")
		if at[from] >= num && !(grows && !g.after) {
			at[from] += offset
		}
		if to != from && (at[to] >= num || grows) {
			at[to] = min(at[to]+offset, max(limit, at[from]))
		}
	}
	for i, m := range parts {
		if at[i] > limit {
			return text, tooFar
		}
		if at[i] != 0 && dir == columns {
			m[2], _ = ColumnNumberToName(at[i])
		} else if at[i] != 0 {
			m[4] = strconv.Itoa(at[i])
		}
		sides[i] = m[1] + m[2] + m[3] + m[4]
	}
	return strings.Join(sides, ":"), nil
}

// largestNumber is the largest number written in a formula: no row it
// names is past it.
func largestNumber(formula string) int {
	largest, number := 0, 0
	for i := range len(formula) {
		if c := formula[i]; c >= '0' && c <= '9' {
			number = min(number*10+int(c-'0'), TotalRows)
			largest = max(largest, number)
		} else {
			number = 0
		}
	}
	return largest
}

// isDefinedName says whether text is a name of the workbook, or of the
// worksheet.
func (f *File) isDefinedName(sheet, text string) bool {
	wb, err := f.workbookReader()
	if err != nil || wb.DefinedNames == nil {
		return false
	}
	return slices.ContainsFunc(wb.DefinedNames.DefinedName, func(name xlsxDefinedName) bool {
		return strings.EqualFold(name.Name, text) && (name.LocalSheetID == nil || *name.LocalSheetID < 0 || f.GetSheetName(*name.LocalSheetID) == sheet)
	})
}

// copyFormulas makes the formulas of a row copied by rows down as Excel
// does: what is relative goes with the row, what has a $ stays.
func (r *xlsxRow) copyFormulas(by int) error {
	for i := range r.C {
		c := &r.C[i]
		c.f, c.at = "", [2]int{}
		if c.F == nil {
			continue
		}
		formula := *c.F
		c.F = &formula
		if formula.Ref != "" {
			at, err := rangeRefToCoordinates(formula.Ref + strings.Repeat(":"+formula.Ref, 1-min(1, strings.Count(formula.Ref, ":"))))
			if err != nil {
				return err
			}
			at[1], at[3] = at[1]+by, at[3]+by
			if c.F.Ref, err = coordinatesToRangeRef(at); err != nil {
				return err
			}
		}
		parser := efp.ExcelParser()
		tokens := parser.Parse(formula.Content)
		for j, token := range tokens {
			if token.TType == efp.TokenTypeOperand && token.TSubType == efp.TokenSubTypeRange {
				tokens[j].TValue = shiftCell(token.TValue, 0, by)
			}
		}
		c.F.Content = parser.Render()
	}
	return nil
}
