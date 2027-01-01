// Copyright 2026 AGILira - A. Giordano. All rights reserved. Use of this
// source code is governed by a BSD-style license that can be found in the
// LICENSE file.

package spreadsheets

import (
	"bytes"
	"html"
	"path"
	"regexp"
	"slices"
	"strings"
)

// formulaChange is what a formula becomes; sheet is where it is, "" when it
// is of no worksheet, as in a chart.
type formulaChange func(sheet, formula string) (string, error)

var (
	// formulaParts are the parts, kept as they are, whose formulas may name
	// a sheet, and the elements that hold them.
	formulaParts = []struct {
		prefix  string
		element *regexp.Regexp
	}{
		{"xl/charts/", chartFormula},
		{"xl/tables/", regexp.MustCompile(`(<(?:\w+:)?(?:calculatedColumnFormula|totalsRowFormula)(?:\s[^<>]*)?>)([^<]+)(</)`)},
		{"xl/drawings/", shapeLink},
		{"xl/drawings/", controlLink},
		{"xl/ctrlProps/", regexp.MustCompile(`(\bfmla(?:Link|Range|Group|Txbx)=")([^"<>]+)(")`)},
	}
	shapeLink   = regexp.MustCompile(`(<(?:\w+:)?sp\s[^<>]*\btextlink=")([^"<>]+)(")`)
	controlLink = regexp.MustCompile(`(<x:Fmla(?:Link|Range|Group|Txbx)>)([^<]+)(</)`)
	extFormula  = regexp.MustCompile(`(<(?:\w+:)?f>)([^<]+)(</(?:\w+:)?f>)`)
	extPlaces   = regexp.MustCompile(`(<(?:\w+:)?sqref>)([^<]+)(</)`)
	// extRule is what a later Excel added to the rules, lists and small
	// charts of some cells.
	extRule = regexp.MustCompile(`(?s)<x14:(?:conditionalFormatting|dataValidation|sparkline)[\s>].*?</x14:(?:conditionalFormatting|dataValidation|sparkline)>`)
)

// changeInXML changes the second group of each match, a formula as XML
// writes it.
func changeInXML(content []byte, in *regexp.Regexp, sheet string, change formulaChange) ([]byte, error) {
	var failed error
	next := in.ReplaceAllFunc(content, func(found []byte) []byte {
		m := in.FindSubmatch(found)
		was := html.UnescapeString(string(m[2]))
		now, err := change(sheet, was)
		if err != nil {
			failed = err
		}
		if err != nil || now == was {
			return found
		}
		escaper := formulaEscaper
		if m[3][0] == '"' {
			escaper = attributeEscaper
		}
		return []byte(string(m[1]) + escaper.Replace(now) + string(m[3]))
	})
	if failed != nil {
		return content, failed
	}
	return next, nil
}

// changeParts changes the formulas that are in no worksheet: of charts,
// tables, shapes and controls.
func (f *File) changeParts(change formulaChange) error {
	owners := f.tableOwners()
	var failed error
	f.Pkg.Range(func(k, v any) bool {
		name, _ := k.(string)
		content, ok := v.([]byte)
		if !ok || !strings.HasSuffix(name, ".xml") && !strings.HasSuffix(name, ".vml") {
			return true
		}
		next := content
		for _, p := range formulaParts {
			if failed == nil && strings.HasPrefix(name, p.prefix) {
				next, failed = changeInXML(next, p.element, owners[name], change)
			}
		}
		if failed == nil && !bytes.Equal(next, content) {
			f.Pkg.Store(name, next)
			delete(f.DecodeVMLDrawing, name)
		}
		return failed == nil
	})
	if failed != nil {
		return failed
	}
	text := func(s *string, in *regexp.Regexp) {
		next, err := changeInXML([]byte(*s), in, "", change)
		if err != nil {
			failed = err
		}
		*s = string(next)
	}
	for _, vml := range f.VMLDrawing {
		for i := range vml.Shape {
			text(&vml.Shape[i].Val, controlLink)
		}
	}
	f.Drawings.Range(func(_, v any) bool {
		drawing, ok := v.(*xlsxWsDr)
		if !ok || drawing == nil {
			return true
		}
		for _, anchors := range [][]*xdrCellAnchor{drawing.TwoCellAnchor, drawing.OneCellAnchor, drawing.AbsoluteAnchor} {
			for _, a := range anchors {
				text(&a.GraphicFrame, shapeLink)
				if a.Sp != nil && a.Sp.Textlink != "" {
					now, err := change("", a.Sp.Textlink)
					if err != nil {
						failed = err
						continue
					}
					a.Sp.Textlink = now
				}
			}
		}
		return true
	})
	return failed
}

// tableOwners is the worksheet each table's part is of.
func (f *File) tableOwners() map[string]string {
	owners := map[string]string{}
	for _, sheet := range f.GetSheetList() {
		ws, err := f.workSheetReader(sheet)
		if err != nil || ws.TableParts == nil {
			continue
		}
		for _, part := range ws.TableParts.TableParts {
			if part != nil {
				owners[strings.TrimPrefix(strings.ReplaceAll(f.getSheetRelationshipsTargetByID(sheet, part.RID), "..", "xl"), "/")] = sheet
			}
		}
	}
	return owners
}

// changeCells changes the formulas of the cells of ws, those of its lists,
// and changeRules' ones.
func (ws *xlsxWorksheet) changeCells(sheet string, change formulaChange) error {
	for r := range ws.SheetData.Row {
		for c := range ws.SheetData.Row[r].C {
			cell := &ws.SheetData.Row[r].C[c]
			if cell.F == nil {
				continue
			}
			now, err := change(sheet, cell.F.Content)
			if err != nil {
				return err
			}
			cell.F.Content = now
		}
	}
	if ws.DataValidations != nil {
		for _, v := range ws.DataValidations.DataValidation {
			for _, x := range []*xlsxInnerXML{v.Formula1, v.Formula2} {
				if x == nil {
					continue
				}
				was := html.UnescapeString(x.Content)
				now, err := change(sheet, was)
				if err != nil {
					return err
				}
				if now != was {
					x.Content = formulaEscaper.Replace(now)
				}
			}
		}
	}
	return ws.changeRules(sheet, change)
}

// changeRules changes the formulas of the conditional formats of ws, and of
// what a later Excel added to it.
func (ws *xlsxWorksheet) changeRules(sheet string, change formulaChange) error {
	for _, format := range ws.ConditionalFormatting {
		if format == nil {
			continue
		}
		for _, rule := range format.CfRule {
			for i, was := range rule.Formula {
				now, err := change(sheet, was)
				if err != nil {
					return err
				}
				rule.Formula[i] = now
			}
		}
	}
	if ws.ExtLst == nil {
		return nil
	}
	ext, err := changeInXML([]byte(ws.ExtLst.Ext), extFormula, sheet, change)
	ws.ExtLst.Ext = string(ext)
	return err
}

// rebaseRule is the formula of a rule or of a list of the cells places, that
// is written as for the first of them, when that one is about to be taken
// out: as for the first that stays.
func rebaseRule(places, formula string, dir adjustDirection, num, offset int) string {
	if offset > 0 {
		return formula
	}
	first := 0
	for _, place := range strings.Fields(places) {
		at, err := rangeRefToCoordinates(place + strings.Repeat(":"+place, 1-min(1, strings.Count(place, ":"))))
		if err != nil {
			return formula
		}
		_ = sortCoordinates(at)
		from := at[0]
		if dir == rows {
			from = at[1]
		}
		if first == 0 || from < first {
			first = from
		}
	}
	if by := num - offset - first; first >= num && by > 0 {
		if dir == rows {
			return shiftFormula(formula, 0, by)
		}
		return shiftFormula(formula, by, 0)
	}
	return formula
}

// adjustExtRules moves the rules, the lists and the small charts a later
// Excel added, with their cells. Those whose cells are taken out go.
func (f *File) adjustExtRules(ws *xlsxWorksheet, dir adjustDirection, num, offset int) error {
	if ws.ExtLst == nil {
		return nil
	}
	var failed error
	ws.ExtLst.Ext = extRule.ReplaceAllStringFunc(ws.ExtLst.Ext, func(rule string) string {
		m := extPlaces.FindStringSubmatch(rule)
		if m == nil {
			return rule
		}
		now, err := f.adjustCellRef(m[2], dir, num, offset)
		if err != nil {
			failed = err
			return rule
		}
		if now == "" {
			return ""
		}
		if !strings.HasPrefix(rule, "<x14:sparkline") {
			next, _ := changeInXML([]byte(rule), extFormula, "", func(_, formula string) (string, error) {
				return rebaseRule(m[2], formula, dir, num, offset), nil
			})
			rule = string(next)
		}
		return strings.Replace(rule, m[0], m[1]+now+m[3], 1)
	})
	return failed
}

// removeOrphans takes out the parts that a part taken out was the only one
// to ask for, by its relationships: tables, comments, drawings, charts.
func (f *File) removeOrphans(relsPath string) {
	rels, _ := f.relsReader(relsPath)
	f.Pkg.Delete(relsPath)
	f.Relationships.Delete(relsPath)
	if rels == nil {
		return
	}
	asked := f.askedParts()
	from := path.Dir(path.Dir(relsPath))
	for _, rel := range rels.Relationships {
		part := partOf(from, rel)
		if part == "" || asked[part] {
			continue
		}
		f.dropPart(part)
	}
}

// dropPart takes a part out of the file, with those only it asks for.
func (f *File) dropPart(part string) {
	f.Pkg.Delete(part)
	f.Drawings.Delete(part)
	delete(f.Comments, part)
	delete(f.VMLDrawing, part)
	delete(f.DecodeVMLDrawing, part)
	if content, err := f.contentTypesReader(); err == nil {
		content.mu.Lock()
		content.Overrides = slices.DeleteFunc(content.Overrides, func(o xlsxOverride) bool { return o.PartName == "/"+part })
		content.mu.Unlock()
	}
	f.removeOrphans(path.Dir(part) + "/_rels/" + path.Base(part) + ".rels")
}

// partOf is the part a relationship of a part in the folder from asks for,
// "" when it is outside the file.
func partOf(from string, rel xlsxRelationship) string {
	if rel.TargetMode == "External" || rel.Target == "" || strings.HasPrefix(rel.Target, "#") {
		return ""
	}
	if strings.HasPrefix(rel.Target, "/") {
		return strings.TrimPrefix(path.Clean(rel.Target), "/")
	}
	return path.Join(from, rel.Target)
}

// askedParts are the parts some relationship of the file asks for.
func (f *File) askedParts() map[string]bool {
	paths, asked := map[string]bool{}, map[string]bool{}
	add := func(k, _ any) bool {
		if name, _ := k.(string); strings.HasSuffix(name, ".rels") {
			paths[name] = true
		}
		return true
	}
	f.Pkg.Range(add)
	f.Relationships.Range(add)
	for name := range paths {
		if rels, _ := f.relsReader(name); rels != nil {
			for _, rel := range rels.Relationships {
				asked[partOf(path.Dir(path.Dir(name)), rel)] = true
			}
		}
	}
	return asked
}
