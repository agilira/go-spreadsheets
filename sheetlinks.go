// Copyright 2026 AGILira - A. Giordano. All rights reserved. Use of this
// source code is governed by a BSD-style license that can be found in the
// LICENSE file.

package spreadsheets

import (
	"cmp"
	"encoding/xml"
	"html"
	"regexp"
	"slices"
	"strconv"
	"strings"
)

// of is the place of the link of that very cell or range, -1 for none.
func (h *xlsxHyperlinks) of(ref string) int {
	if h.places == nil || len(h.places) > len(h.Hyperlink) {
		h.places = make(map[string]int, len(h.Hyperlink))
		h.placed = 0
	}
	for ; h.placed < len(h.Hyperlink); h.placed++ {
		if at := h.Hyperlink[h.placed].Ref; at != "" {
			if _, ok := h.places[at]; !ok {
				h.places[at] = h.placed
			}
		}
	}
	if at, ok := h.places[ref]; ok {
		return at
	}
	return -1
}

// keep leaves the links fn says yes to, which may change them.
func (h *xlsxHyperlinks) keep(fn func(*xlsxHyperlink) bool) {
	kept := h.Hyperlink[:0]
	for i := range h.Hyperlink {
		if fn(&h.Hyperlink[i]) {
			kept = append(kept, h.Hyperlink[i])
		}
	}
	h.Hyperlink, h.places, h.placed = kept, nil, 0
}

// dropLinkTargets takes out the relations that the links taken out had, and
// that no other one has.
func (f *File) dropLinkTargets(ws *xlsxWorksheet, sheet string, gone []string) {
	for _, id := range gone {
		if id != "" && (ws.Hyperlinks == nil || !slices.ContainsFunc(ws.Hyperlinks.Hyperlink, func(link xlsxHyperlink) bool { return link.RID == id })) {
			f.deleteSheetRelationships(sheet, id)
		}
	}
}

// newRelationID is an ID none of the relations has.
func (r *xlsxRelationships) newRelationID() int {
	next := r.last + 1
	id := "rId" + strconv.Itoa(next)
	if r.last == 0 || slices.ContainsFunc(r.Relationships, func(rel xlsxRelationship) bool { return rel.ID == id }) {
		next = 1
		for _, rel := range r.Relationships {
			n, _ := strconv.Atoi(strings.TrimPrefix(rel.ID, "rId"))
			next = max(next, n+1)
		}
	}
	r.last = next
	return next
}

// apart says no two of the ranges have a cell in common. It looks from the
// first row down, at those that have not ended yet.
func apart(ranges [][]int) bool {
	order := slices.Clone(ranges)
	slices.SortFunc(order, func(a, b []int) int { return cmp.Compare(min(a[1], a[3]), min(b[1], b[3])) })
	var open [][]int
	for _, r := range order {
		top := min(r[1], r[3])
		open = slices.DeleteFunc(open, func(o []int) bool { return max(o[1], o[3]) < top })
		if slices.ContainsFunc(open, func(o []int) bool { return isOverlap(o, r) }) {
			return false
		}
		open = append(open, r)
	}
	return true
}

// richTexts are the shared texts with a format, by all they are.
type richTexts struct {
	of     *xlsxSST
	looked int
	at     map[string]int
}

// richTextAt is the place of a text with a format among the shared ones,
// where it is put when it is not there.
func (f *File) richTextAt(sst *xlsxSST, si xlsxSI) (int, error) {
	f.mu.Lock()
	defer f.mu.Unlock()
	sst.mu.Lock()
	defer sst.mu.Unlock()
	if f.richTexts == nil || f.richTexts.of != sst || f.richTexts.looked > len(sst.SI) {
		f.richTexts = &richTexts{of: sst, at: map[string]int{}}
	}
	known := f.richTexts
	for ; known.looked < len(sst.SI); known.looked++ {
		if sst.SI[known.looked].R == nil {
			continue
		}
		key, err := xml.Marshal(&sst.SI[known.looked])
		if err != nil {
			return 0, err
		}
		if _, ok := known.at[string(key)]; !ok {
			known.at[string(key)] = known.looked
		}
	}
	key, err := xml.Marshal(&si)
	if err != nil {
		return 0, err
	}
	if at, ok := known.at[string(key)]; ok {
		return at, nil
	}
	sst.SI = append(sst.SI, si)
	sst.Count, sst.UniqueCount = len(sst.SI), len(sst.SI)
	known.looked = len(sst.SI)
	known.at[string(key)] = len(sst.SI) - 1
	return len(sst.SI) - 1, nil
}

var (
	partTitles   = regexp.MustCompile(`(?s)<(?:\w+:)?TitlesOfParts>.*?</(?:\w+:)?TitlesOfParts>`)
	partHeadings = regexp.MustCompile(`(?s)<(?:\w+:)?HeadingPairs>.*?</(?:\w+:)?HeadingPairs>`)
	partTitle    = regexp.MustCompile(`<(?:\w+:)?lpstr>([^<]*)</`)
)

// trimTitles takes out the list of the sheets and the names the properties of
// the file have, when they are no more those: it would tell the names of the
// sheets taken out. Excel writes it anew.
func (f *File) trimTitles() {
	content := f.readXML(defaultXMLPathDocPropsApp)
	list := partTitles.Find(content)
	if list == nil {
		return
	}
	sheets := map[string]bool{}
	for _, sheet := range f.GetSheetList() {
		sheets[sheet] = true
	}
	names := map[string]bool{}
	for _, name := range f.GetDefinedName() {
		names[name.Name] = true
	}
	still, listed := true, 0
	for _, m := range partTitle.FindAllSubmatch(list, -1) {
		title := html.UnescapeString(string(m[1]))
		if sheets[title] {
			listed++
			continue
		}
		at := strings.LastIndex(title, "!") // Sheet1!Print_Area, in the language of who saved it
		still = still && (names[title] || at > 0 && sheets[strings.ReplaceAll(strings.Trim(title[:at], "'"), "''", "'")])
	}
	if still && listed >= len(sheets) {
		return
	}
	content = partHeadings.ReplaceAll(partTitles.ReplaceAll(content, nil), nil)
	f.Pkg.Store(defaultXMLPathDocPropsApp, content) // it has its declaration
}

// sortedBy is a column, or a row, that cells are in order by.
var (
	sortedBy  = regexp.MustCompile(`(?s)(<sortCondition\s[^<>]*?\bref=")([^"<>]+)("(?:[^<>]*/>|.*?</sortCondition>))`)
	otherName = regexp.MustCompile(`[<\s]\w+:\w+`)
	watched   = regexp.MustCompile(`(?s)(<(?:\w+:)?cellWatch\s[^<>]*?\br=")([^"<>]+)("[^<>]*/>)`)
)

// adjustSort moves the cells in order, and what they are by, with them. What
// cannot be told goes: it is how they were sorted last, and nothing else.
func (f *File) adjustSort(s *xlsxSortState, dir adjustDirection, num, offset int) *xlsxSortState {
	if s == nil || otherName.MatchString(s.Content) { // a name of another space, said on what is not kept
		return nil
	}
	ref, err := f.adjustCellRef(s.Ref, dir, num, offset)
	if err != nil || ref == "" {
		return nil
	}
	moved, err := f.adjustRefsIn(s.Content, sortedBy, dir, num, offset)
	if err != nil || !strings.Contains(moved, "sortCondition") {
		return nil
	}
	s.Ref, s.Content = ref, moved
	return s
}

// adjustRefsIn moves the cells named in a content: at finds what goes with
// them, in three parts, the cells the second.
func (f *File) adjustRefsIn(content string, at *regexp.Regexp, dir adjustDirection, num, offset int) (string, error) {
	var failed error
	moved := at.ReplaceAllStringFunc(content, func(found string) string {
		m := at.FindStringSubmatch(found)
		now, err := f.adjustCellRef(m[2], dir, num, offset)
		if err != nil {
			failed = err
			return found
		}
		if now == "" {
			return ""
		}
		return m[1] + now + m[3]
	})
	return moved, failed
}

// MarshalXML leaves out one with names of another space, declared on what is
// not kept: the file would not open.
func (s *xlsxSortState) MarshalXML(e *xml.Encoder, start xml.StartElement) error {
	if s == nil || otherName.MatchString(s.Content) {
		return nil
	}
	type plain xlsxSortState
	return e.EncodeElement((*plain)(s), start)
}
