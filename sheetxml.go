// Copyright 2026 AGILira - A. Giordano. All rights reserved. Use of this
// source code is governed by a BSD-style license that can be found in the
// LICENSE file.

package spreadsheets

import (
	"bytes"
	"encoding/xml"
	"strconv"
)

// plainSheetData is written as encoding/xml does.
type plainSheetData xlsxSheetData

// MarshalXML writes the rows and the cells, byte for byte, as encoding/xml
// would, which looks at the type of each field of each cell to do it.
func (d xlsxSheetData) MarshalXML(e *xml.Encoder, start xml.StartElement) error {
	size := 0
	for r := range d.Row {
		size += 24 + 40*len(d.Row[r].C)
	}
	w := sheetXML{}
	w.out.Grow(size)
	for r := range d.Row {
		if !w.row(&d.Row[r]) {
			return e.EncodeElement(plainSheetData(d), start)
		}
	}
	return e.EncodeElement(struct {
		Content []byte `xml:",innerxml"`
	}{w.out.Bytes()}, start)
}

type sheetXML struct {
	out    bytes.Buffer
	number [32]byte
}

func (w *sheetXML) text(name, s string) {
	if s != "" {
		w.out.WriteString(name)
		_ = xml.EscapeText(&w.out, []byte(s))
		w.out.WriteByte('"')
	}
}

func (w *sheetXML) integer(name string, n int) {
	w.out.WriteString(name)
	w.out.Write(strconv.AppendInt(w.number[:0], int64(n), 10))
	w.out.WriteByte('"')
}

func (w *sheetXML) yes(name string, is bool) {
	if is {
		w.out.WriteString(name)
		w.out.WriteString(`true"`)
	}
}

func (w *sheetXML) unsigned(name string, n *uint) {
	if n != nil {
		w.out.WriteString(name)
		w.out.Write(strconv.AppendUint(w.number[:0], uint64(*n), 10))
		w.out.WriteByte('"')
	}
}

func (w *sheetXML) row(r *xlsxRow) bool {
	w.out.WriteString("<row")
	if r.R != 0 {
		w.integer(` r="`, r.R)
	}
	w.text(` spans="`, r.Spans)
	if r.S != 0 {
		w.integer(` s="`, r.S)
	}
	w.yes(` customFormat="`, r.CustomFormat)
	if r.Ht != nil {
		w.out.WriteString(` ht="`)
		w.out.Write(strconv.AppendFloat(w.number[:0], *r.Ht, 'g', -1, 64))
		w.out.WriteByte('"')
	}
	w.yes(` hidden="`, r.Hidden)
	w.yes(` customHeight="`, r.CustomHeight)
	if r.OutlineLevel != 0 {
		w.integer(` outlineLevel="`, int(r.OutlineLevel))
	}
	w.yes(` collapsed="`, r.Collapsed)
	w.yes(` thickTop="`, r.ThickTop)
	w.yes(` thickBot="`, r.ThickBot)
	w.yes(` ph="`, r.Ph)
	w.out.WriteByte('>')
	for i := range r.C {
		if !w.cell(&r.C[i]) {
			return false
		}
	}
	w.out.WriteString("</row>")
	return true
}

// cell writes a cell; false when it has what only encoding/xml writes.
func (w *sheetXML) cell(c *xlsxC) bool {
	w.out.WriteString("<c")
	w.text(` xml:space="`, string(c.XMLSpace))
	w.text(` r="`, c.R)
	if c.S != 0 {
		w.integer(` s="`, c.S)
	}
	w.text(` t="`, c.T)
	w.unsigned(` cm="`, c.Cm)
	w.unsigned(` vm="`, c.Vm)
	if c.Ph != nil {
		w.out.WriteString(` ph="` + strconv.FormatBool(*c.Ph) + `"`)
	}
	w.out.WriteByte('>')
	if c.F != nil {
		w.formula(c.F)
	}
	if c.V != "" {
		w.out.WriteString("<v>")
		_ = xml.EscapeText(&w.out, []byte(c.V))
		w.out.WriteString("</v>")
	}
	if c.IS != nil {
		if xml.NewEncoder(&w.out).EncodeElement(c.IS, xml.StartElement{Name: xml.Name{Local: "is"}}) != nil {
			return false
		}
	}
	w.out.WriteString("</c>")
	return true
}

func (w *sheetXML) formula(f *xlsxF) {
	w.out.WriteString("<f")
	w.text(` t="`, f.T)
	w.yes(` aca="`, f.Aca)
	w.text(` ref="`, f.Ref)
	w.yes(` dt2D="`, f.Dt2D)
	w.yes(` dtr="`, f.Dtr)
	w.yes(` del1="`, f.Del1)
	w.yes(` del2="`, f.Del2)
	w.text(` r1="`, f.R1)
	w.text(` r2="`, f.R2)
	w.yes(` ca="`, f.Ca)
	if f.Si != nil {
		w.integer(` si="`, *f.Si)
	}
	w.yes(` bx="`, f.Bx)
	w.out.WriteByte('>')
	_ = xml.EscapeText(&w.out, []byte(f.Content))
	w.out.WriteString("</f>")
}

// loadedSheet is the worksheet when it is in memory already.
func (f *File) loadedSheet(sheet string) *xlsxWorksheet {
	if checkSheetName(sheet) != nil {
		return nil
	}
	name, ok := f.getSheetXMLPath(sheet)
	if !ok {
		return nil
	}
	if loaded, ok := f.Sheet.Load(name); ok && loaded != nil {
		return loaded.(*xlsxWorksheet)
	}
	return nil
}

// sheetAtOnce is the worksheet with all its rows, for them to be read.
func (f *File) sheetAtOnce(sheet string) *xlsxWorksheet {
	if ws := f.loadedSheet(sheet); ws != nil {
		return ws
	}
	return f.textSheet(sheet)
}

// loadedValues gives fn the value of each cell of ws, as GetRows and GetCols
// read them, row after row. It returns false, to have them read from the
// file's text, when the rows and the cells are not in order or have errors.
func (f *File) loadedValues(ws *xlsxWorksheet, raw bool, fn func(col, row int, value string, formula bool)) bool {
	ws.mu.Lock()
	defer ws.mu.Unlock()
	sst, err := f.sharedStringsReader()
	if err != nil {
		return false
	}
	lastRow := 0
	for r := range ws.SheetData.Row {
		row := &ws.SheetData.Row[r]
		if row.R <= lastRow || row.R > TotalRows {
			return false
		}
		lastRow = row.R
		lastCol := 0
		for i := range row.C {
			col, at, err := CellNameToCoordinates(row.C[i].R)
			if err != nil || at != row.R || col <= lastCol {
				return false
			}
			lastCol = col
			value, _ := row.C[i].getValueFrom(f, sst, raw)
			fn(col, at, value, row.C[i].F != nil)
		}
	}
	return true
}
