// Copyright 2026 AGILira - A. Giordano. All rights reserved. Use of this
// source code is governed by a BSD-style license that can be found in the
// LICENSE file.

package spreadsheets

import (
	"bytes"
	"html"
	"regexp"
	"strings"
)

// sheetWord is a sheet's name without quotes, or a cell's.
const sheetWord = `[^` + `\s"'!:;,+\-*/^&=<>(){}\[\]#%@|~` + `]+`

var (
	// sheetPrefix is what a formula has before a cell of another sheet: 'My
	// sheet'!, Sheet1!, Jan:Mar!; or a text in quotes or an error, #REF!,
	// passed over.
	sheetPrefix = regexp.MustCompile(`"(?:[^"]|"")*"|#(?i:REF|VALUE|NUM|NULL|NAME|DIV/0|N/A|SPILL|CALC)[!?]?|'(?:[^']|'')*'!|(?:` + sheetWord + `:)?` + sheetWord + `!`)
	plainSheet  = regexp.MustCompile(`^[\p{L}_][\p{L}\p{N}_.]*$`)
	cellLike    = regexp.MustCompile(`(?i)^(\$?[a-z]{1,3}\$?\d+|r\d*c?\d*|c\d*|true|false)$`)
	// cacheOutside is of a source in another workbook
	cacheOutside = regexp.MustCompile(`\s\w+:id="`)
	cacheSource  = regexp.MustCompile(`(<(?:\w+:)?worksheetSource\s[^<>]*\bsheet=")([^"<>]+)("[^<>]*)`)
)

// renameSheetIn is the formula with the sheet source named target.
func renameSheetIn(formula, source, target string) string {
	if !strings.Contains(formula, "!") {
		return formula
	}
	var b strings.Builder
	last := 0
	for _, at := range sheetPrefix.FindAllStringIndex(formula, -1) {
		found := formula[at[0]:at[1]]
		// a text, or a sheet of another workbook: [1]Sheet1!
		if found[0] == '"' || found[0] == '#' || at[0] > 0 && formula[at[0]-1] == ']' {
			continue
		}
		b.WriteString(formula[last:at[0]])
		b.WriteString(renamePrefix(found, source, target))
		last = at[1]
	}
	return b.String() + formula[last:]
}

func renamePrefix(prefix, source, target string) string {
	name := strings.TrimSuffix(prefix, "!")
	if first, rest, ok := strings.Cut(name, ":"); ok && name[0] != '\'' && cellLike.MatchString(first) {
		return first + ":" + renamePrefix(rest+"!", source, target) // A1:Sheet1!B2
	}
	if name[0] == '\'' {
		if strings.ContainsAny(name, "[]") { // 'C:\[Book.xlsx]Sheet1'!
			return prefix
		}
		name = strings.ReplaceAll(name[1:len(name)-1], "''", "'")
	}
	names, changed := strings.Split(name, ":"), false
	for i, n := range names {
		if strings.EqualFold(n, source) {
			names[i], changed = target, true
		}
	}
	if !changed {
		return prefix
	}
	for _, n := range names {
		if !plainSheet.MatchString(n) || cellLike.MatchString(n) {
			return "'" + strings.ReplaceAll(strings.Join(names, ":"), "'", "''") + "'!"
		}
	}
	return strings.Join(names, ":") + "!"
}

// renameReferences makes all that names the sheet source name it target, as
// Excel does: formulas, rules, lists, links, charts, controls and pivot
// tables.
func (f *File) renameReferences(source, target string) error {
	change := func(_, formula string) (string, error) { return renameSheetIn(formula, source, target), nil }
	if err := f.changeFormulas(change); err != nil {
		return err
	}
	for _, name := range f.GetSheetList() {
		ws, err := f.workSheetReader(name)
		if err != nil || ws.Hyperlinks == nil {
			continue
		}
		for i := range ws.Hyperlinks.Hyperlink {
			if link := &ws.Hyperlinks.Hyperlink[i]; link.RID == "" { // else of another file
				link.Location = renameSheetIn(link.Location, source, target)
			}
		}
	}
	var drawings []string
	f.Pkg.Range(func(k, v any) bool {
		path, _ := k.(string)
		if strings.HasPrefix(path, "xl/drawings/_rels/") {
			drawings = append(drawings, path)
		}
		if content, ok := v.([]byte); ok && strings.HasPrefix(path, "xl/pivotCache/") && strings.HasSuffix(path, ".xml") {
			if next := renameCacheSource(content, source, target); !bytes.Equal(next, content) {
				f.Pkg.Store(path, next)
			}
		}
		return true
	})
	f.Relationships.Range(func(k, _ any) bool {
		if path, _ := k.(string); strings.HasPrefix(path, "xl/drawings/_rels/") {
			drawings = append(drawings, path)
		}
		return true
	})
	for _, path := range drawings { // the links of pictures: #Sheet1!A1
		rels, err := f.relsReader(path)
		if err != nil || rels == nil {
			continue
		}
		for i := range rels.Relationships {
			if at, ok := strings.CutPrefix(rels.Relationships[i].Target, "#"); ok {
				rels.Relationships[i].Target = "#" + renameSheetIn(at, source, target)
			}
		}
	}
	return nil
}

// changeFormulas changes every formula of the workbook but those of names.
func (f *File) changeFormulas(change formulaChange) error {
	for _, name := range f.GetSheetList() {
		if checkSheetName(name) != nil {
			continue // a name no formula can have
		}
		ws, err := f.workSheetReader(name)
		if err != nil {
			if err.Error() == newNotWorksheetError(name).Error() {
				continue // a sheet that is a chart
			}
			return err
		}
		if err = ws.changeCells(name, change); err != nil {
			return err
		}
	}
	return f.changeParts(change)
}

func renameCacheSource(content []byte, source, target string) []byte {
	return cacheSource.ReplaceAllFunc(content, func(found []byte) []byte {
		m := cacheSource.FindSubmatch(found)
		if cacheOutside.Match(found) || !strings.EqualFold(html.UnescapeString(string(m[2])), source) {
			return found
		}
		return []byte(string(m[1]) + attributeEscaper.Replace(target) + string(m[3]))
	})
}

var attributeEscaper = strings.NewReplacer("&", "&amp;", "<", "&lt;", ">", "&gt;", `"`, "&quot;")
