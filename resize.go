// Copyright 2026 AGILira - A. Giordano. All rights reserved. Use of this
// source code is governed by a BSD-style license that can be found in the
// LICENSE file.

package spreadsheets

import (
	"encoding/xml"
	"slices"
	"strings"
)

// ResizeTable changes the cells a table has, from its heads on, such as
// A1:D9: columns put beside it are taken in so, with the names in its row of
// heads. The heads stay where they are, and the totals, if it has them, last.
func (f *File) ResizeTable(sheet, name, rangeRef string) error {
	ws, err := f.workSheetReader(sheet)
	if err != nil {
		return err
	}
	at, err := rangeRefToCoordinates(rangeRef)
	if err != nil {
		return err
	}
	_ = sortCoordinates(at)
	if ws.TableParts == nil {
		return newNoExistTableError(name)
	}
	for _, part := range ws.TableParts.TableParts {
		path := f.tablePath(sheet, part.RID)
		content, ok := f.Pkg.Load(path)
		if !ok {
			continue
		}
		t, err := f.decodeTable(content.([]byte))
		if err != nil {
			return err
		}
		if strings.EqualFold(t.Name, name) {
			return f.resizeTable(sheet, path, &t, at)
		}
	}
	return newNoExistTableError(name)
}

func (f *File) resizeTable(sheet, path string, t *xlsxTable, at []int) error {
	was, err := rangeRefToCoordinates(t.Ref)
	if err != nil {
		return err
	}
	if at[1] != was[1] || at[3]-at[1]+1 < 1+t.heads()+t.TotalsRowCount {
		return ErrParameterInvalid
	}
	if f.tableOver(sheet, t.Name, at) {
		return ErrTableOverlap
	}
	t.Ref, _ = coordinatesToRangeRef(at)
	t.keepColumns(was, at)
	t.filterAll(at)
	renamed, err := f.setTableColumns(sheet, t.heads() > 0, at[0], at[1], at[2], t)
	if err != nil {
		return err
	}
	next, err := xml.Marshal(t)
	if err != nil {
		return err
	}
	f.saveFileList(path, next)
	f.clearCalcCache()
	return f.renameColumns(t.Name, renamed)
}

// keepColumns leaves to the table that had the cells was the columns it has
// in those of at too, and what its filter asks of them.
func (t *xlsxTable) keepColumns(was, at []int) {
	by := at[0] - was[0]
	if t.TableColumns != nil {
		columns := make([]*xlsxTableColumn, at[2]-at[0]+1)
		for i, column := range t.TableColumns.TableColumn {
			if i-by >= 0 && i-by < len(columns) {
				columns[i-by] = column
			}
		}
		t.TableColumns.TableColumn = columns
	}
	t.SortState = nil // how it was sorted, when it was of other cells
	if t.AutoFilter != nil {
		t.AutoFilter.SortState = nil
		t.AutoFilter.FilterColumn = slices.DeleteFunc(t.AutoFilter.FilterColumn, func(c *xlsxFilterColumn) bool {
			c.ColID -= by
			return c.ColID < 0 || c.ColID > at[2]-at[0]
		})
	}
}
