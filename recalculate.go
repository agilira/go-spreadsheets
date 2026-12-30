// recalculate.go: the results of the formulas, checked and written
//
// A file keeps each formula's result beside it, and who opens it without
// working them out (a viewer, a phone, a script) reads that. After a change
// those results are old: Recalculate writes the new ones.
//
// Copyright (c) 2026 AGILira - A. Giordano
// SPDX-License-Identifier: BSD-3-Clause

package spreadsheets

import (
	"context"
	"errors"
	"fmt"
	"math"
	"regexp"
	"slices"
	"strconv"
	"strings"
	"time"
)

// ErrFormulaUnknown is of a formula this package cannot work out: a
// function or a reference it does not know, or too much to calculate. Its
// cell, and those that need it, are left as they were.
var ErrFormulaUnknown = errors.New("the formula cannot be calculated here")

// ErrFormulaCircular is of a formula that needs its own result, by itself or
// by way of others, and of those that need such a one. It is an
// ErrFormulaUnknown too.
var ErrFormulaCircular = fmt.Errorf("%w: it, or a cell it needs, needs its own result", ErrFormulaUnknown)

// FormulaIssue is a formula whose result is not the one in the file, or
// that cannot be worked out.
type FormulaIssue struct {
	Sheet, Cell, Formula string
	// Stored is the result in the file, Calculated the one worked out here
	Stored, Calculated string
	// Err is ErrFormulaUnknown when there is none, or ErrFormulaCircular
	Err error
}

// What a calculation met on its way, kept with each cell it worked out.
const (
	metUnknown  uint8 = 1 << iota // what this package does not know
	metVolatile                   // the time, or chance: another result each time
	metCircular                   // a cell that needs its own result
)

// volatileFormula gives another result each time it is worked out.
var volatileFormula = regexp.MustCompile(`(?i)\b(NOW|TODAY|RAND|RANDBETWEEN|RANDARRAY)\(`)

// CheckFormulas gives the formulas whose result here is not the one in the
// file, and those that cannot be worked out; it changes nothing. A file
// with none can be changed and recalculated with no number going wrong
// unsaid. A formula with no result in the file, and one of the time or of
// chance, has nothing to be checked against. ctx bounds the time of all.
func (f *File) CheckFormulas(ctx context.Context) ([]FormulaIssue, error) {
	var issues []FormulaIssue
	f.clearCalcCache()
	err := f.eachFormula(ctx, func(c *xlsxC, issue FormulaIssue, result formulaArg, met uint8) {
		switch {
		case met&metUnknown != 0:
			issue.Calculated, issue.Err = "", whyUnknown(met)
		case met&metVolatile != 0 || c.V == "" && c.T != "str" || sameResult(c.T, issue.Stored, result):
			return
		}
		issues = append(issues, issue)
	})
	return issues, err
}

// Recalculate works out every formula of the workbook and writes its result
// in its cell, and in the charts the values of their cells, as the file is to
// be saved. It gives those it cannot work out, left as they were: their
// results may be old. Those and the pivot tables are left to the program that
// opens the file, which is asked for them. ctx bounds the time of all; cut
// short, some results are written and some not.
func (f *File) Recalculate(ctx context.Context) ([]FormulaIssue, error) {
	var issues []FormulaIssue
	f.clearCalcCache()
	err := f.eachFormula(ctx, func(c *xlsxC, issue FormulaIssue, result formulaArg, met uint8) {
		if met&metUnknown != 0 {
			issue.Calculated, issue.Err = "", whyUnknown(met)
			issues = append(issues, issue)
			return
		}
		c.V, c.T = storedResult(result)
		c.IS = nil
	})
	if err == nil && len(issues) > 0 {
		again := true // Excel keeps results of its own version, however old
		err = f.SetCalcProps(&CalcPropsOptions{FullCalcOnLoad: &again})
	}
	if err == nil {
		f.refreshPivots()
		err = f.refreshCharts(ctx)
	}
	return issues, err
}

var (
	pivotCache   = regexp.MustCompile(`<(?:\w+:)?pivotCacheDefinition\s[^>]*>`)
	pivotCells   = regexp.MustCompile(`<(?:\w+:)?worksheetSource\s[^>]*>`)
	pivotAnother = regexp.MustCompile(`\s\w+:id\s*=`) // the cells are another file's
	pivotAgain   = regexp.MustCompile(`\srefreshOnLoad\s*=\s*(?:"[^"]*"|'[^']*')`)
)

// refreshPivots has the pivot tables made again from their cells by the
// program that opens the file: they are not worked out here.
func (f *File) refreshPivots() {
	f.Pkg.Range(func(k, _ any) bool {
		name := k.(string)
		if !strings.HasPrefix(name, "xl/pivotCache/pivotCacheDefinition") {
			return true
		}
		was := f.readXML(name)
		if source := pivotCells.Find(was); source == nil || pivotAnother.Match(source) {
			return true
		}
		if at := pivotCache.FindIndex(was); at != nil { // the first is the root
			tag := pivotAgain.ReplaceAll(was[at[0]:at[1]-1], nil)
			f.Pkg.Store(name, slices.Concat(was[:at[0]], tag, []byte(` refreshOnLoad="1">`), was[at[1]:]))
		}
		return true
	})
}

func whyUnknown(met uint8) error {
	if met&metCircular != 0 {
		return ErrFormulaCircular
	}
	return ErrFormulaUnknown
}

// eachFormula calls fn with each cell that has a formula and its result.
func (f *File) eachFormula(ctx context.Context, fn func(*xlsxC, FormulaIssue, formulaArg, uint8)) error {
	if err := f.loadStringItems(ctx); err != nil {
		return err
	}
	for _, sheet := range f.GetSheetList() {
		ws, err := f.workSheetReader(sheet)
		if err != nil {
			if err.Error() == newNotWorksheetError(sheet).Error() {
				continue // a sheet of a chart
			}
			return err
		}
		if err = ws.setArrayFormulas(); err != nil {
			return err
		}
		f.dataTables = f.dataTables || len(ws.dataTables) > 0
		for r := range ws.SheetData.Row {
			for i := range ws.SheetData.Row[r].C {
				c := &ws.SheetData.Row[r].C[i]
				if c.F == nil && c.f == "" {
					continue
				}
				if c.F != nil && c.F.T == formulaTypeDataTable {
					fn(c, FormulaIssue{Sheet: sheet, Cell: c.R, Formula: "TABLE()", Stored: c.V}, formulaArg{}, metUnknown)
					continue
				}
				formula, err := f.getCellFormula(sheet, c.R, true)
				if err != nil {
					return err
				}
				if formula == "" {
					if c.F != nil && c.F.T == STCellFormulaTypeShared { // the formula it shares is not there
						fn(c, FormulaIssue{Sheet: sheet, Cell: c.R, Stored: c.V}, formulaArg{}, metUnknown)
					}
					continue
				}
				result, met, err := f.workedOut(ctx, sheet, c.R, formula)
				if err != nil {
					return err
				}
				issue := FormulaIssue{Sheet: sheet, Cell: c.R, Formula: formula, Stored: c.V}
				if c.T == "s" { // kept among the shared texts, as by some programs
					issue.Stored, _ = f.GetCellValue(sheet, c.R, Options{RawCellValue: true})
				}
				issue.Calculated, _ = storedResult(result)
				fn(c, issue, result, met)
			}
		}
	}
	return nil
}

// loadStringItems reads the shared strings kept in a temporary file, which
// may take long, within ctx.
func (f *File) loadStringItems(ctx context.Context) error {
	f.mu.Lock()
	defer f.mu.Unlock()
	if _, large := f.tempFiles.Load(defaultXMLPathSharedStrings); !large || f.sharedStringTemp != nil {
		return ctx.Err()
	}
	return f.readStringItems(ctx)
}

// workedOut is a cell's result, whatever the cells it waits for: too many,
// one each waiting for the next, those furthest are worked out first.
func (f *File) workedOut(ctx context.Context, sheet, cell, formula string) (formulaArg, uint8, error) {
	first := [2]string{sheet, cell}
	deadline := time.Now().Add(maxCalcTime)
	if end, ok := ctx.Deadline(); ok && end.Before(deadline) {
		deadline = end
	}
	seen, most := map[[2]string]bool{first: true}, calcDepthAtOnce
	for waiting := [][2]string{first}; ; {
		if err := ended(ctx); err != nil {
			return formulaArg{}, 0, err
		}
		if time.Now().After(deadline) {
			return formulaArg{}, metUnknown, nil
		}
		at := waiting[len(waiting)-1]
		calc := &calcContext{until: deadline, most: most}
		if at == first {
			calc.formula = formula
		}
		result, _ := f.cellResolver(calc, at[0], at[1])
		if err := ended(ctx); err != nil {
			return formulaArg{}, 0, err
		}
		if calc.tooDeep && calc.deepAt[1] != "" && calc.deepAt != at && !seen[calc.deepAt] && len(waiting) < TotalRows {
			seen[calc.deepAt] = true
			waiting = append(waiting, calc.deepAt)
			continue
		}
		if calc.tooDeep && most < maxCalcDepth { // not by parts: names in names, or round and round
			most = maxCalcDepth
			continue
		}
		if waiting = waiting[:len(waiting)-1]; len(waiting) == 0 || calc.tooDeep {
			if at != first || calc.tooDeep {
				calc.met |= metUnknown
			}
			return result, calc.met, nil
		}
	}
}

// ended is why ctx is over. Its time may be up a moment before it says so.
func ended(ctx context.Context) error {
	if end, ok := ctx.Deadline(); ok && !time.Now().Before(end) {
		return context.DeadlineExceeded
	}
	return ctx.Err()
}

// storedResult is a result as a cell keeps it: its value and its type.
func storedResult(v formulaArg) (value, kind string) {
	switch v.Type {
	case ArgNumber:
		if v.Boolean {
			return strconv.Itoa(int(v.Number)), "b"
		}
		return strconv.FormatFloat(v.Number, 'G', -1, 64), ""
	case ArgError:
		return v.String, "e"
	case ArgString:
		return bstrMarshal(v.String), "str"
	}
	return "0", ""
}

func sameResult(as, stored string, v formulaArg) bool {
	value, kind := storedResult(v)
	if as == "" || as == "n" {
		number, err := strconv.ParseFloat(stored, 64)
		return err == nil && v.Type == ArgNumber && !v.Boolean && math.Abs(number-v.Number) <= 1e-12*max(1, math.Abs(number))
	}
	return (kind == as || kind == "str" && as == "s") && strings.EqualFold(value, stored)
}
