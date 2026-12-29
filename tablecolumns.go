// Copyright 2026 AGILira - A. Giordano. All rights reserved. Use of this
// source code is governed by a BSD-style license that can be found in the
// LICENSE file.

package spreadsheets

import (
	"bytes"
	"encoding/xml"
	"io"
	"slices"
	"strconv"
	"strings"
)

// decodeTable reads a table; how many rows of heads and of totals it says to
// have is kept to those there are.
func (f *File) decodeTable(content []byte) (xlsxTable, error) {
	t := xlsxTable{}
	if err := f.xmlNewDecoder(bytes.NewReader(namespaceStrictToTransitional(content))).Decode(&t); err != nil && err != io.EOF {
		return t, err
	}
	if at, err := rangeRefToCoordinates(t.Ref); err == nil {
		_ = sortCoordinates(at)
		tall := at[3] - at[1] + 1
		if t.HeaderRowCount != nil {
			*t.HeaderRowCount = min(max(*t.HeaderRowCount, 0), tall)
		}
		t.TotalsRowCount = min(max(t.TotalsRowCount, 0), tall-t.heads())
	}
	return t, nil
}

// heads is how many rows of heads the table has: one, when it does not say.
func (t *xlsxTable) heads() int {
	if t.HeaderRowCount != nil {
		return *t.HeaderRowCount
	}
	return 1
}

// A table's part writes a line in a column's name as _x000a_.
var nameLines = strings.NewReplacer("\r", "_x000d_", "\n", "_x000a_")

func storedColumnName(name string) string { return nameLines.Replace(bstrMarshal(name)) }

// setTableColumns gives the table a column for each from x1 to x2: those it
// has already, in their places, nil for a new one, with all that is theirs.
// Their names are those the heads, in the row y1, have now; without heads,
// those they had. It returns the names that are no more, and the new ones.
func (f *File) setTableColumns(sheet string, showHeaderRow bool, x1, y1, x2 int, tbl *xlsxTable) (map[string]string, error) {
	was := make([]*xlsxTableColumn, x2-x1+1)
	if tbl != nil && tbl.TableColumns != nil {
		copy(was, tbl.TableColumns.TableColumn)
	}
	names, ids, last := make([]string, len(was)), map[int]bool{}, 0
	asked := map[string]bool{}
	for i, column := range was {
		if column != nil {
			names[i], last = bstrUnmarshal(column.Name), max(last, column.ID)
		}
		if showHeaderRow {
			cell, err := CoordinatesToCellName(x1+i, y1)
			if err != nil {
				return nil, err
			}
			names[i] = f.tableHeadText(sheet, cell)
		}
		asked[strings.ToLower(names[i])] = true
	}
	taken, renamed := map[string]bool{"": true}, map[string]string{}
	columns := make([]*xlsxTableColumn, len(was))
	for i, name := range names {
		if taken[strings.ToLower(name)] {
			for n := i + 1; ; n++ {
				if name = "Column" + strconv.Itoa(n); !asked[strings.ToLower(name)] && !taken[strings.ToLower(name)] {
					break
				}
			}
			if showHeaderRow {
				cell, _ := CoordinatesToCellName(x1+i, y1)
				_ = f.SetCellStr(sheet, cell, name)
			}
		}
		taken[strings.ToLower(name)] = true
		column := was[i]
		if column == nil {
			column = &xlsxTableColumn{}
		} else if old := bstrUnmarshal(column.Name); old != name {
			renamed[old] = name
		}
		column.Name = storedColumnName(name)
		if column.ID < 1 || ids[column.ID] {
			last++
			column.ID = last
		}
		ids[column.ID] = true
		columns[i] = column
	}
	for old, name := range renamed { // two that changed places: each formula goes on with its name
		if taken[strings.ToLower(old)] && !strings.EqualFold(old, name) {
			delete(renamed, old)
		}
	}
	tbl.TableColumns = &xlsxTableColumns{Count: len(columns), TableColumn: columns}
	return renamed, nil
}

// tableHeadText is the text of a cell that is a head; what is no text is
// made one, as Excel does.
func (f *File) tableHeadText(sheet, cell string) string {
	raw := Options{RawCellValue: true}
	name, _ := f.GetCellValue(sheet, cell, raw)
	kind, _ := f.GetCellType(sheet, cell)
	if kind == CellTypeSharedString || kind == CellTypeInlineString {
		return name
	}
	switch formula, _ := f.GetCellFormula(sheet, cell); {
	case name == "" && formula != "":
		name, _ = f.CalcCellValue(sheet, cell, raw)
	case kind == CellTypeBool:
		name, _ = f.GetCellValue(sheet, cell)
	}
	if name != "" {
		_ = f.SetCellStr(sheet, cell, name)
	}
	return name
}

// moveColumns makes room among the columns of the table, that begins at the
// column first, for those put in, and takes out those of columns taken out.
func (t *xlsxTable) moveColumns(dir adjustDirection, first, last, num, offset int) {
	if dir == rows || t.TableColumns == nil {
		return
	}
	columns := make([]*xlsxTableColumn, last-first+1)
	copy(columns, t.TableColumns.TableColumn)
	switch {
	case offset > 0 && first < num && num <= last:
		columns = slices.Insert(columns, num-first, make([]*xlsxTableColumn, offset)...)
	case offset < 0 && num <= last && num-offset > first:
		columns = slices.Delete(columns, max(num-first, 0), min(num-offset-first, len(columns)))
	}
	t.TableColumns.TableColumn = columns
}

// dropTable takes the table at idx out of the worksheet, and its part out of
// the file.
func (f *File) dropTable(ws *xlsxWorksheet, sheet string, idx int) {
	rID := ws.TableParts.TableParts[idx].RID
	path := f.tablePath(sheet, rID)
	f.Pkg.Delete(path)
	_ = f.removeContentTypesPart(ContentTypeSpreadSheetMLTable, "/"+path)
	f.deleteSheetRelationships(sheet, rID)
	ws.TableParts.TableParts = slices.Delete(ws.TableParts.TableParts, idx, idx+1)
	if ws.TableParts.Count = len(ws.TableParts.TableParts); ws.TableParts.Count == 0 {
		ws.TableParts = nil
	}
}

func (f *File) tablePath(sheet, rID string) string {
	return strings.TrimPrefix(strings.ReplaceAll(f.getSheetRelationshipsTargetByID(sheet, rID), "..", "xl"), "/")
}

// tableOver says whether a table of the worksheet, not the one named so, has
// some of these cells.
func (f *File) tableOver(sheet, but string, at []int) bool {
	tables, _ := f.GetTables(sheet)
	for _, t := range tables {
		its, err := rangeRefToCoordinates(t.Range)
		if err != nil || but != "" && strings.EqualFold(t.Name, but) {
			continue
		}
		_ = sortCoordinates(its)
		if at[0] <= its[2] && its[0] <= at[2] && at[1] <= its[3] && its[1] <= at[3] {
			return true
		}
	}
	return false
}

// nameTables gives the columns of each table the names their heads have now,
// and those names to the formulas: Excel takes a table whose names are not
// those of its heads for a damaged one.
func (f *File) nameTables() {
	f.Sheet.Range(func(p, v any) bool {
		if ws, ok := v.(*xlsxWorksheet); ok && ws != nil {
			path, _ := p.(string)
			f.nameTableColumns(path, ws)
		}
		return true
	})
}

func (f *File) nameTableColumns(path string, ws *xlsxWorksheet) {
	if ws.TableParts == nil {
		return
	}
	sheet := ""
	for name, at := range f.sheetMap {
		if at == path {
			sheet = name
		}
	}
	if sheet == "" {
		return
	}
	for _, part := range ws.TableParts.TableParts {
		at := f.tablePath(sheet, part.RID)
		content, ok := f.Pkg.Load(at)
		if !ok {
			continue
		}
		if t, renamed := f.namedColumns(sheet, content.([]byte)); t != nil {
			if next, err := xml.Marshal(t); err == nil {
				f.saveFileList(at, next)
				_ = f.renameColumns(t.Name, renamed)
			}
		}
	}
}

// namedColumns is the table with the names its heads have, nil when it has
// them already, and the names that are no more.
func (f *File) namedColumns(sheet string, content []byte) (*xlsxTable, map[string]string) {
	t, err := f.decodeTable(content)
	if err != nil {
		return nil, nil
	}
	at, err := rangeRefToCoordinates(t.Ref)
	if err != nil || t.TableColumns == nil || t.heads() == 0 {
		return nil, nil
	}
	same := len(t.TableColumns.TableColumn) == at[2]-at[0]+1
	for i := 0; same && i < len(t.TableColumns.TableColumn); i++ {
		cell, _ := CoordinatesToCellName(at[0]+i, at[1])
		head, err := f.GetCellValue(sheet, cell, Options{RawCellValue: true})
		if err != nil {
			return nil, nil
		}
		same = head == bstrUnmarshal(t.TableColumns.TableColumn[i].Name)
	}
	if same {
		return nil, nil
	}
	renamed, err := f.setTableColumns(sheet, true, at[0], at[1], at[2], &t)
	if err != nil {
		return nil, nil
	}
	return &t, renamed
}

// renameColumns gives the columns of a table their new names in all the
// formulas that ask for them.
func (f *File) renameColumns(table string, renamed map[string]string) error {
	if len(renamed) == 0 {
		return nil
	}
	names := make(map[string]string, len(renamed))
	for old, name := range renamed {
		names[strings.ToLower(old)] = name
	}
	if wb, err := f.workbookReader(); err == nil && wb.DefinedNames != nil {
		for i := range wb.DefinedNames.DefinedName {
			name := &wb.DefinedNames.DefinedName[i]
			name.Data = renameColumnsIn(name.Data, table, names)
		}
	}
	f.clearCalcCache()
	return f.changeFormulas(func(_, formula string) (string, error) {
		return renameColumnsIn(formula, table, names), nil
	})
}

// tableAsked is a place of a formula that asks for the cells of a table:
// Table1[Price], from its name to past its last bracket.
type tableAsked struct{ from, open, to int }

func tablesAsked(formula string) (found []tableAsked) {
	if !strings.Contains(formula, "[") {
		return nil
	}
	outside := -1 // what is after a !, of another workbook
	for at := 0; at < len(formula); {
		switch formula[at] {
		case '"', '\'':
			at = pastQuoted(formula, at)
		case '[':
			at = pastBrackets(formula, at)
		default:
			end := pastWord(formula, at)
			if end == at {
				if at++; formula[at-1] == '!' {
					outside = at
				}
				continue
			}
			if end < len(formula) && formula[end] == '[' {
				to := pastBrackets(formula, end)
				if at != outside && formula[to-1] == ']' {
					found = append(found, tableAsked{at, end, to})
				}
				end = to
			}
			at = end
		}
	}
	return found
}

// renameColumnsIn is the formula with the new names of the columns of a
// table; those they had are given in small letters.
func renameColumnsIn(formula, table string, names map[string]string) string {
	var b strings.Builder
	last := 0
	for _, t := range tablesAsked(formula) {
		if !strings.EqualFold(formula[t.from:t.open], table) {
			continue
		}
		b.WriteString(formula[last : t.open+1])
		b.WriteString(renameAsked(formula[t.open+1:t.to-1], names))
		last = t.to - 1
	}
	return b.String() + formula[last:]
}

func renameAsked(asked string, names map[string]string) string {
	row, columns := "", asked
	if rest, ok := strings.CutPrefix(asked, "@"); ok {
		row, columns = "@", rest
	}
	if strings.HasPrefix(strings.TrimSpace(columns), "[") {
		return row + structuredItem.ReplaceAllStringFunc(columns, func(item string) string {
			if name, ok := names[strings.ToLower(unquoteColumn(item[1:len(item)-1]))]; ok && item[1] != '#' {
				return "[" + quoteColumn(name) + "]"
			}
			return item
		})
	}
	name, ok := names[strings.ToLower(unquoteColumn(columns))]
	if !ok || strings.HasPrefix(columns, "#") {
		return asked
	}
	if pastWord(name, 0) < len(name) {
		return row + "[" + quoteColumn(name) + "]"
	}
	return row + name
}

// quoteColumn is a column's name as a formula has it between brackets.
func quoteColumn(name string) string {
	var b strings.Builder
	for _, r := range name {
		if strings.ContainsRune("[]#'@", r) {
			b.WriteByte('\'')
		}
		b.WriteRune(r)
	}
	return b.String()
}

// joinColumns writes T[a]:T[b] as T[[a]:[b]], the same cells.
func joinColumns(formula string) string {
	if !strings.Contains(formula, "]:") {
		return formula
	}
	var b strings.Builder
	last := 0
	asked := tablesAsked(formula)
	for i := 0; i+1 < len(asked); i++ {
		first, second := asked[i], asked[i+1]
		from, to := formula[first.open+1:first.to-1], formula[second.open+1:second.to-1]
		if second.from != first.to+1 || formula[first.to] != ':' || !strings.EqualFold(formula[first.from:first.open], formula[second.from:second.open]) ||
			from == "" || to == "" || strings.ContainsAny(from[:1]+to[:1], "[#@") {
			continue
		}
		b.WriteString(formula[last:first.open] + "[[" + from + "]:[" + to + "]]")
		last = second.to
		i++
	}
	return b.String() + formula[last:]
}

// storedTables writes T[@a], of the row the formula is in, as a file has to
// have it: T[[#This Row],[a]]. Excel shows the first and takes a file with it
// for a damaged one.
func storedTables(formula string) string {
	if !strings.Contains(formula, "[@") {
		return formula
	}
	var b strings.Builder
	last := 0
	for _, t := range tablesAsked(formula) {
		column, ok := strings.CutPrefix(formula[t.open+1:t.to-1], "@")
		if !ok {
			continue
		}
		switch column = strings.TrimSpace(column); {
		case column == "":
			column = "#This Row"
		case column[0] == '[':
			column = "[#This Row]," + column
		default:
			column = "[#This Row],[" + column + "]"
		}
		b.WriteString(formula[last:t.open+1] + column)
		last = t.to - 1
	}
	return b.String() + formula[last:]
}
