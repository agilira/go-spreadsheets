// Copyright 2026 AGILira - A. Giordano. All rights reserved. Use of this
// source code is governed by a BSD-style license that can be found in the
// LICENSE file.

package spreadsheets

import (
	"bytes"
	"strings"
)

// forgetTexts empties the shared texts no cell has any more, when some cell
// lost its own: written over or taken out, they would still be in the file
// for who looks inside it. The others keep their places. The worksheets are
// to be written already.
func (f *File) forgetTexts() {
	if !f.textsLost.Swap(false) || f.SharedStrings == nil && len(f.readXML(defaultXMLPathSharedStrings)) == 0 {
		return
	}
	sst, err := f.sharedStringsReader()
	if err != nil || sst == nil {
		return
	}
	used := make([]bool, len(sst.SI))
	for _, path := range f.sheetMap {
		if _, streamed := f.streams[path]; streamed { // it has its own texts
			continue
		}
		if !textsUsed(f.readBytes(path), used) {
			return // not sure of all that is used: nothing goes
		}
	}
	sst.mu.Lock()
	defer sst.mu.Unlock()
	for i := range sst.SI {
		if !used[i] {
			sst.SI[i] = xlsxSI{T: &xlsxT{}}
		}
	}
	f.richTexts = nil
	for text, i := range f.sharedStringsMap {
		if i < len(used) && !used[i] {
			delete(f.sharedStringsMap, text)
		}
	}
}

// textsUsed marks the shared texts the cells of a worksheet have; false when
// it is written in a way that is not looked into here.
func textsUsed(sheet []byte, used []bool) bool {
	switch named := bytes.Count(sheet, []byte("sheetData")); {
	case bytes.Contains(sheet, []byte("<!")):
		return false
	case named == 0:
		return bytes.Contains(sheet, []byte("<chartsheet"))
	case named == 1:
		return bytes.Contains(sheet, []byte("<sheetData/>"))
	case named > 2: // there are others, and which one has the cells is not said here
		return false
	}
	_, body, _, ok := cutRows(namespaceStrictToTransitional(sheet))
	if !ok || bytes.Contains(body, []byte("<!")) || bytes.Contains(body, []byte("<c\n")) || bytes.Contains(body, []byte("<c\t")) {
		return false
	}
	for {
		at := bytes.Index(body, []byte("<c "))
		if at < 0 {
			return true
		}
		body = body[at:]
		end := bytes.IndexByte(body, '>')
		if end < 0 {
			return false
		}
		tag := body[:end]
		body = body[end+1:]
		if bytes.ContainsAny(tag, "'\t\n") || bytes.Contains(tag, []byte("= ")) || bytes.Contains(tag, []byte(" =")) {
			return false
		}
		if !bytes.Contains(tag, []byte(` t="s"`)) || tag[len(tag)-1] == '/' {
			continue
		}
		cell, _, closed := bytes.Cut(body, []byte("</c>"))
		_, value, valued := bytes.Cut(cell, []byte("<v>"))
		value, _, ended := bytes.Cut(value, []byte("</v>"))
		if !valued && closed && !bytes.Contains(cell, []byte("<v")) {
			continue
		}
		number := 0
		digits := strings.TrimSpace(string(value))
		for _, d := range digits {
			if d < '0' || '9' < d || number > len(used) {
				return false
			}
			number = number*10 + int(d-'0')
		}
		if !closed || !ended || digits == "" {
			return false
		}
		if number < len(used) {
			used[number] = true
		}
	}
}
