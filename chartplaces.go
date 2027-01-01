// chartplaces.go: where the charts and the pictures of a sheet are
//
// Copyright (c) 2026 AGILira - A. Giordano
// SPDX-License-Identifier: BSD-3-Clause

package spreadsheets

import (
	"math"
	"path"
	"regexp"
	"slices"
	"strconv"
	"strings"
)

var (
	// drawnChart is the chart in an anchor.
	drawnChart = regexp.MustCompile(`<(?:\w+:)?chart\s[^<>]*?\b\w+:id=(?:"([^"]+)"|'([^']+)')`)
	// drawnFrame is a graphicFrame holding a chart or table.
	drawnFrame = regexp.MustCompile(`<(?:\w+:)?graphicFrame[\s>]`)
	// xmlComment matches XML comments.
	xmlComment = regexp.MustCompile(`(?s)<!--.*?-->`)
	// chartNumber is the number in the name of a chart's part.
	chartNumber = regexp.MustCompile(`^/?xl/charts/chart(\d+)\.xml$`)
	// drawingNumber is the number in the name of a drawing's part.
	drawingNumber = regexp.MustCompile(`^/?xl/drawings/drawing(\d+)\.xml$`)
	// drawnGroup is several things moved as one.
	drawnGroup = regexp.MustCompile(`<(?:\w+:)?grpSp[\s>]`)
)

// Drawn is a chart, a picture or a shape over the cells of a sheet.
type Drawn struct {
	// From and To are the cells of its first and last corner; To is "" for
	// one that has a size and no last cell.
	From, To string
	// Chart is the part of the file the chart is in, as xl/charts/chart1.xml;
	// "" for a picture, a shape, or a group of them, charts included.
	Chart string
}

// GetDrawn gives the charts, the pictures and the shapes of a sheet, in the
// order they were put there: first those with two corners, then those that have
// a size. This function is concurrency safe.
func (f *File) GetDrawn(sheet string) ([]Drawn, error) {
	f.mu.Lock()
	ws, err := f.workSheetReader(sheet)
	f.mu.Unlock()
	if err != nil {
		return nil, err
	}
	part := f.drawingOf(ws, sheet)
	if part == "" {
		return nil, nil
	}
	var wsDr *xlsxWsDr
	if changed, ok := f.Drawings.Load(part); ok {
		wsDr = changed.(*xlsxWsDr)
		wsDr.mu.Lock()
		defer wsDr.mu.Unlock()
	} else if wsDr, err = f.readDrawing(part); err != nil {
		return nil, err
	}
	var out []Drawn
	for _, a := range slices.Concat(wsDr.TwoCellAnchor, wsDr.OneCellAnchor) {
		d, err := f.drawnAt(a, drawingRelsOf(part))
		if err != nil {
			return nil, err
		}
		if d.From != "" {
			out = append(out, d)
		}
	}
	return out, nil
}

// drawingOf is the part of a sheet's drawing, "" for none.
func (f *File) drawingOf(ws *xlsxWorksheet, sheet string) string {
	ws.mu.Lock()
	defer ws.mu.Unlock()
	if ws.Drawing == nil {
		return ""
	}
	return drawingPart(f.getSheetRelationshipsTargetByID(sheet, ws.Drawing.RID))
}

// drawingPart is the part a sheet's relationship to its drawing names.
func drawingPart(target string) string {
	return partOf("xl/worksheets", xlsxRelationship{Target: target})
}

func drawingRelsOf(part string) string { return "xl/drawings/_rels/" + path.Base(part) + ".rels" }

// chartIn is the relationship of the chart an anchor is of, "" when it is of
// something else.
func chartIn(anchor string) string {
	clean := xmlComment.ReplaceAllString(anchor, "")
	if !drawnFrame.MatchString(clean) || drawnGroup.MatchString(clean) {
		return ""
	}
	m := drawnChart.FindStringSubmatch(clean)
	if m == nil {
		return ""
	}
	return m[1] + m[2]
}

// drawnAt is what an anchor has.
func (f *File) drawnAt(a *xdrCellAnchor, rels string) (d Drawn, err error) {
	from, to, err := f.cornersOfAnchor(a)
	if err != nil || from == nil {
		return d, err
	}
	d.From = cornerCell(from.Col, from.Row)
	if to != nil {
		d.To = cornerCell(to.Col, to.Row)
	}
	if id := chartIn(a.GraphicFrame); id != "" {
		d.Chart = f.chartPart(rels, id)
	}
	return d, err
}

// cornerCell is the cell of a corner, in the sheet even when a file says one out
// of it.
func cornerCell(col, row int) string {
	cell, _ := CoordinatesToCellName(min(max(col, 0), MaxColumns-1)+1, min(max(row, 0), TotalRows-1)+1)
	return cell
}

// cornersOfAnchor are the corners of an anchor, whether it was made here or is
// still as it was read.
func (f *File) cornersOfAnchor(a *xdrCellAnchor) (*xlsxFrom, *xlsxTo, error) {
	if a.From != nil {
		return a.From, a.To, nil
	}
	read := new(decodeCellAnchor)
	if err := f.xmlNewDecoder(strings.NewReader("<decodeCellAnchor>" + a.GraphicFrame + "</decodeCellAnchor>")).Decode(read); err != nil || read.From == nil {
		return nil, nil, err
	}
	from := &xlsxFrom{Col: read.From.Col, Row: read.From.Row}
	if read.To == nil {
		return from, nil, nil
	}
	return from, &xlsxTo{Col: read.To.Col, Row: read.To.Row}, nil
}

// chartPart is the part a drawing's relationship names.
func (f *File) chartPart(rels, id string) string {
	rel := f.getDrawingRelationships(rels, id)
	if rel == nil {
		return ""
	}
	return partOf("xl/drawings", *rel)
}

// dropChart removes a single chart relationship rID from a drawing's
// relationships, and removes the chart part itself when no other relationship
// references it.
func (f *File) dropChart(rels, rID string) error {
	if rID == "" {
		return nil
	}
	part := f.chartPart(rels, rID)
	f.deleteDrawingRels(rels, rID)
	if part != "" && !f.askedParts()[part] {
		f.dropPart(part)
	}
	return nil
}

// addDrawingType says what a drawing's part is, by its name.
func (f *File) addDrawingType(part string) error {
	if err := f.setContentTypePartImageExtensions(); err != nil {
		return err
	}
	return f.addOverride("/"+part, ContentTypeDrawing)
}

// lastPart is the highest number a part of that kind has: the next one takes
// none that is there, when one before was taken out.
func (f *File) lastPart(kind *regexp.Regexp) int {
	last := 0
	look := func(k, _ any) bool {
		if m := kind.FindStringSubmatch(k.(string)); m != nil {
			if n, err := strconv.Atoi(m[1]); err == nil && n < math.MaxInt32 {
				last = max(last, n)
			}
		}
		return true
	}
	f.Pkg.Range(look)
	f.Drawings.Range(look)
	return last
}

func (f *File) lastChart() int { return f.lastPart(chartNumber) }

func (f *File) lastDrawing() int { return f.lastPart(drawingNumber) }
