// Copyright 2026 AGILira - A. Giordano. All rights reserved. Use of this
// source code is governed by a BSD-style license that can be found in the
// LICENSE file.

package spreadsheets

import (
	"bytes"
	"encoding/xml"
	"io"
	"strconv"
	"strings"
	"unicode/utf8"
)

// xlsxSpace is an xml:space attribute, "preserve" or nothing.
type xlsxSpace string

// MarshalXMLAttr writes the attribute, if there is one.
func (s xlsxSpace) MarshalXMLAttr(xml.Name) (xml.Attr, error) {
	if s == "" {
		return xml.Attr{}, nil
	}
	return xml.Attr{Name: xml.Name{Space: NameSpaceXML, Local: "space"}, Value: string(s)}, nil
}

// UnmarshalXMLAttr reads the attribute.
func (s *xlsxSpace) UnmarshalXMLAttr(attr xml.Attr) error {
	*s = xlsxSpace(attr.Value)
	return nil
}

const rowsOpen, rowsClose = "<sheetData>", "</sheetData>"

// decodeSheet reads a worksheet. Its rows are read here when they are written
// as programs write them; encoding/xml, that takes far longer and far more
// memory, reads all the rest, and the rows too when they have anything else.
func (f *File) decodeSheet(data []byte) (*xlsxWorksheet, error) {
	data = namespaceStrictToTransitional(data)
	if head, body, tail, ok := cutRows(data); ok {
		ws := new(xlsxWorksheet)
		err := f.xmlNewDecoder(io.MultiReader(bytes.NewReader(head), strings.NewReader(rowsOpen+rowsClose), bytes.NewReader(tail))).Decode(ws)
		if err == nil && ws.SheetData.XMLName.Local == "sheetData" { // it is where the rows are
			if ws.SheetData.Row, ok = readRows(body, ws.SheetData.XMLName.Space); ok {
				return ws, nil
			}
		}
	}
	ws := new(xlsxWorksheet)
	if err := f.xmlNewDecoder(bytes.NewReader(data)).Decode(ws); err != nil && err != io.EOF {
		return ws, err
	}
	return ws, nil
}

// cutRows cuts a worksheet around its rows, if they are in plain UTF-8 with
// no letter XML does not allow.
func cutRows(data []byte) (head, body, tail []byte, ok bool) {
	at := bytes.Index(data, []byte(rowsOpen))
	if at < 0 {
		return
	}
	head, body = data[:at], data[at+len(rowsOpen):]
	if at = bytes.Index(body, []byte(rowsClose)); at < 0 {
		return
	}
	body, tail = body[:at], body[at+len(rowsClose):]
	if bytes.Contains(head, []byte("<!")) || bytes.Contains(tail, []byte("<sheetData")) || !utf8.Valid(body) || bytes.Contains(body, []byte("]]>")) {
		return
	}
	if _, encoding, said := strings.Cut(strings.ToLower(string(head[:min(len(head), 200)])), "encoding="); said && !strings.HasPrefix(strings.TrimLeft(encoding, `"'`), "utf-8") {
		return
	}
	for i, c := range body {
		if c < ' ' && c != '\n' && c != '\t' || c == 0xEF && i+2 < len(body) && body[i+1] == 0xBF && body[i+2] >= 0xBE {
			return
		}
	}
	return head, body, tail, true
}

// rowsReader reads the rows of a worksheet; ok is false from the first thing
// it does not know.
type rowsReader struct {
	src       string
	at        int
	ok        bool
	namespace string
}

func readRows(body []byte, namespace string) ([]xlsxRow, bool) {
	r := rowsReader{src: string(body), ok: true, namespace: namespace}
	rows := make([]xlsxRow, 0, strings.Count(r.src, "<row"))
	for r.ok {
		r.blank()
		if r.at == len(r.src) {
			if len(rows) == 0 {
				rows = nil
			}
			return rows, true
		}
		if !r.name("<row") {
			break
		}
		rows = append(rows, xlsxRow{})
		r.row(&rows[len(rows)-1])
	}
	return nil, false
}

func (r *rowsReader) blank() {
	for r.at < len(r.src) && (r.src[r.at] == ' ' || r.src[r.at] == '\n' || r.src[r.at] == '\t') {
		r.at++
	}
}

// name passes over the name of an element, all of it.
func (r *rowsReader) name(open string) bool {
	if !strings.HasPrefix(r.src[r.at:], open) || r.at+len(open) >= len(r.src) {
		return false
	}
	switch r.src[r.at+len(open)] {
	case ' ', '>', '/', '\n', '\t':
		r.at += len(open)
		return true
	}
	return false
}

func (r *rowsReader) text(text string) bool {
	if strings.HasPrefix(r.src[r.at:], text) {
		r.at += len(text)
		return true
	}
	return false
}

// attribute is the next attribute of an element, name "" at its end; closed
// when the element ends there too.
func (r *rowsReader) attribute() (name, value string, closed bool) {
	was := r.at
	r.blank()
	if r.text(">") {
		return "", "", false
	}
	if r.text("/>") {
		return "", "", true
	}
	eq := strings.IndexByte(r.src[r.at:], '=')
	if r.at == was || eq < 1 || r.at+eq+2 >= len(r.src) {
		r.ok = false
		return "", "", true
	}
	name = r.src[r.at : r.at+eq]
	quote := r.src[r.at+eq+1]
	r.at += eq + 2
	end := strings.IndexByte(r.src[r.at:], quote)
	if quote != '"' && quote != '\'' || end < 0 {
		r.ok = false
		return "", "", true
	}
	value = r.src[r.at : r.at+end]
	r.at += end + 1
	for i := 0; i < len(name); i++ {
		if c := name[i]; (c < 'a' || 'z' < c) && (c < 'A' || 'Z' < c) && (c < '0' || '9' < c || i == 0) && (c != ':' || i == 0) {
			r.ok = false
		}
	}
	if strings.HasPrefix(name, "xmlns") || strings.ContainsAny(value, "&<\n\t") {
		r.ok = false
	}
	if prefix, local, has := strings.Cut(name, ":"); has {
		if name = local; local == "" || prefix == "" || strings.Contains(local, ":") {
			r.ok = false
		}
	}
	return name, value, false
}

func (r *rowsReader) integer(s string) int {
	n, err := strconv.Atoi(s)
	r.ok = r.ok && err == nil
	return n
}

func (r *rowsReader) unsigned(s string, bits int) uint64 {
	n, err := strconv.ParseUint(s, 10, bits)
	r.ok = r.ok && err == nil
	return n
}

func (r *rowsReader) yes(s string) bool {
	b, err := strconv.ParseBool(s)
	r.ok = r.ok && err == nil
	return b
}

func (r *rowsReader) row(row *xlsxRow) {
	for r.ok {
		name, value, closed := r.attribute()
		if closed {
			return
		}
		if name == "" {
			break
		}
		switch name {
		case "r":
			row.R = r.integer(value)
		case "spans":
			row.Spans = value
		case "s":
			row.S = r.integer(value)
		case "customFormat":
			row.CustomFormat = r.yes(value)
		case "ht":
			ht, err := strconv.ParseFloat(value, 64)
			row.Ht, r.ok = &ht, r.ok && err == nil
		case "hidden":
			row.Hidden = r.yes(value)
		case "customHeight":
			row.CustomHeight = r.yes(value)
		case "outlineLevel":
			row.OutlineLevel = uint8(r.unsigned(value, 8)) // #nosec G115 -- of 8 bits
		case "collapsed":
			row.Collapsed = r.yes(value)
		case "thickTop":
			row.ThickTop = r.yes(value)
		case "thickBot":
			row.ThickBot = r.yes(value)
		case "ph":
			row.Ph = r.yes(value)
		}
	}
	if !r.ok {
		return
	}
	if end := strings.Index(r.src[r.at:], "</row>"); end > 0 {
		if n := strings.Count(r.src[r.at:r.at+end], "<c "); n > 0 {
			row.C = make([]xlsxC, 0, n)
		}
	}
	for r.ok {
		r.blank()
		if r.text("</row>") {
			return
		}
		if !r.name("<c") {
			r.ok = false
			return
		}
		row.C = append(row.C, xlsxC{})
		r.cell(&row.C[len(row.C)-1])
	}
}

func (r *rowsReader) cell(c *xlsxC) {
	for r.ok {
		name, value, closed := r.attribute()
		if closed {
			return
		}
		if name == "" {
			break
		}
		switch name {
		case "r":
			c.R = value
		case "s":
			c.S = r.integer(value)
		case "t":
			c.T = value
		case "space":
			c.XMLSpace = xlsxSpace(value)
		case "cm":
			n := uint(r.unsigned(value, strconv.IntSize))
			c.Cm = &n
		case "vm":
			n := uint(r.unsigned(value, strconv.IntSize))
			c.Vm = &n
		case "ph":
			b := r.yes(value)
			c.Ph = &b
		}
	}
	valued := false
	for r.ok {
		r.blank()
		switch {
		case r.text("</c>"):
			return
		case r.name("<v") && !valued:
			valued = true
			c.V = r.content("</v>")
		case r.name("<f") && c.F == nil:
			c.F = &xlsxF{}
			r.formula(c.F)
		case r.text("<is>") && c.IS == nil && r.name("<t"):
			t := &xlsxT{XMLName: xml.Name{Space: r.namespace, Local: "t"}}
			c.IS = &xlsxSI{T: t}
			t.Val = r.spaced("</t>", &t.Space)
			r.ok = r.ok && r.text("</is>")
		default:
			r.ok = false
		}
	}
}

// content is the text of an element, whose attributes say nothing.
func (r *rowsReader) content(end string) string {
	var space xml.Attr
	return r.spaced(end, &space)
}

func (r *rowsReader) spaced(end string, space *xml.Attr) string {
	for r.ok {
		from := r.at
		name, value, closed := r.attribute()
		if closed {
			return ""
		}
		if name == "" {
			break
		}
		if name == "space" {
			r.ok = r.ok && strings.HasPrefix(strings.TrimLeft(r.src[from:], " \n\t"), "xml:")
			*space = xml.Attr{Name: xml.Name{Space: NameSpaceXML, Local: "space"}, Value: value}
		}
	}
	return r.chars(end)
}

func (r *rowsReader) formula(f *xlsxF) {
	for r.ok {
		name, value, closed := r.attribute()
		if closed {
			return
		}
		if name == "" {
			break
		}
		switch name {
		case "t":
			f.T = value
		case "aca":
			f.Aca = r.yes(value)
		case "ref":
			f.Ref = value
		case "dt2D":
			f.Dt2D = r.yes(value)
		case "dtr":
			f.Dtr = r.yes(value)
		case "del1":
			f.Del1 = r.yes(value)
		case "del2":
			f.Del2 = r.yes(value)
		case "r1":
			f.R1 = value
		case "r2":
			f.R2 = value
		case "ca":
			f.Ca = r.yes(value)
		case "si":
			n := r.integer(value)
			f.Si = &n
		case "bx":
			f.Bx = r.yes(value)
		}
	}
	f.Content = r.chars("</f>")
}

// chars is the text up to the end of its element.
func (r *rowsReader) chars(end string) string {
	if !r.ok {
		return ""
	}
	n := strings.IndexByte(r.src[r.at:], '<')
	if n < 0 {
		r.ok = false
		return ""
	}
	text := r.src[r.at : r.at+n]
	r.at += n
	if !r.text(end) {
		r.ok = false
		return ""
	}
	if strings.IndexByte(text, '&') < 0 {
		return text
	}
	var b strings.Builder
	b.Grow(len(text))
	for text != "" {
		plain, rest, has := strings.Cut(text, "&")
		b.WriteString(plain)
		if !has {
			break
		}
		name, after, closed := strings.Cut(rest, ";")
		letter, known := entity(name)
		if !closed || !known {
			r.ok = false
			return ""
		}
		b.WriteRune(letter)
		text = after
	}
	return b.String()
}

func entity(name string) (rune, bool) {
	switch name {
	case "amp":
		return '&', true
	case "lt":
		return '<', true
	case "gt":
		return '>', true
	case "quot":
		return '"', true
	case "apos":
		return '\'', true
	}
	digits, base := strings.TrimPrefix(name, "#"), 10
	if digits == name || digits == "" {
		return 0, false
	}
	if digits[0] == 'x' {
		digits, base = digits[1:], 16
	}
	n, err := strconv.ParseUint(digits, base, 21)
	letter := rune(n) // #nosec G115 -- of 21 bits
	allowed := letter == '\t' || letter == '\n' || letter == '\r' || letter >= ' ' && letter != 0xFFFE && letter != 0xFFFF && utf8.ValidRune(letter)
	return letter, err == nil && allowed
}

// maxRowsAtOnce is how long the rows of a sheet not in memory may be to be
// read all at once.
const maxRowsAtOnce = 1 << 25

// textSheet has the rows of a sheet that is not in memory, to be read and
// let go; nil when they are better read one by one.
func (f *File) textSheet(sheet string) *xlsxWorksheet {
	if checkSheetName(sheet) != nil {
		return nil
	}
	name, ok := f.getSheetXMLPath(sheet)
	if !ok {
		return nil
	}
	data := f.readXML(name)
	if len(data) == 0 || len(data) > maxRowsAtOnce {
		return nil
	}
	_, body, _, ok := cutRows(data)
	if !ok {
		return nil
	}
	ws := &xlsxWorksheet{}
	if ws.SheetData.Row, ok = readRows(body, ""); !ok {
		return nil
	}
	return ws
}
