package spreadsheets

import (
	"bytes"
	"encoding/xml"
	"regexp"
	"slices"
	"strconv"
	"strings"
)

// rangeGrowth has the ranges that end where rows are put in take them in: a
// total stays the total of all when a row is added after the last.
type rangeGrowth struct {
	// after: the ranges that end at the row before the new ones grow; else
	// those that begin at the row after them
	after bool
	// row is where the formula at hand is, as the rows were; 0 for one of
	// another worksheet, of a name or of a chart
	row int
}

// grows says whether the range of rows from-to, of an only column when
// oneColumn, takes in the rows put in at num.
func (g *rangeGrowth) grows(from, to, num int, oneColumn, fixed bool) bool {
	switch {
	case g == nil:
		return false
	case g.after && to != num-1 || !g.after && from != num:
		return false
	case from == to && !oneColumn: // the cells of a row
		return false
	}
	// a running total of each row stays its own, a share of the whole grows
	return g.row < from || g.row > to || fixed
}

// InsertRowsLike inserts n rows before row, each a copy of the row like,
// that is the one before (row-1) or the one now there (row): its styles,
// height, rules and formulas, and its values. The ranges that end at the row
// before, or begin at the one there, take the new rows in, in formulas,
// names, tables, filters, charts and rules: a row added after the last is in
// the total. For example, two rows after row 9, as it is:
//
//	err := f.InsertRowsLike("Sheet1", 10, 2, 9)
func (f *File) InsertRowsLike(sheet string, row, n, like int) error {
	if row < 1 || like < 1 {
		return newInvalidRowNumberError(min(row, like))
	}
	if n < 1 || like != row && like != row-1 {
		return ErrParameterInvalid
	}
	if row >= TotalRows || n >= TotalRows {
		return ErrMaxRows
	}
	f.growth = &rangeGrowth{after: like < row}
	err := f.adjustHelper(sheet, rows, row, n)
	f.growth = nil
	if err != nil {
		return err
	}
	if like == row {
		like += n // where it is now
	}
	ws, err := f.workSheetReader(sheet)
	if err != nil {
		return err
	}
	at, first := -1, len(ws.SheetData.Row) // the row like, and the first past those put in
	kept := ws.SheetData.Row[:0]
	for _, r := range ws.SheetData.Row {
		if r.R >= row && r.R < row+n { // made empty, to fill the sheet
			continue
		}
		if r.R == like {
			at = len(kept)
		}
		if r.R >= row+n {
			first = min(first, len(kept))
		}
		kept = append(kept, r)
	}
	ws.SheetData.Row = kept
	if at == -1 {
		return nil // an empty row
	}
	made := make([]xlsxRow, n)
	for i := range made {
		if err = copyRow(&kept[at], &made[i], row+i); err != nil {
			return err
		}
	}
	first = min(first, len(kept))
	ws.SheetData.Row = append(kept[:first:first], append(made, kept[first:]...)...)
	for i := range n {
		if err = f.copyRowRules(ws, sheet, like, row+i); err != nil {
			return err
		}
	}
	return nil
}

// adjustParts moves what the charts, the tables, the shapes and the controls
// of the workbook take from the cells of a worksheet.
func (f *File) adjustParts(sheet string, dir adjustDirection, num, offset int) error {
	return f.changeParts(func(at, formula string) (string, error) {
		return f.adjustFormulaRef(sheet, at, formula, false, dir, num, offset)
	})
}

// chartFormula is a reference in a chart: <c:f>Sheet1!$A$1:$A$4</c:f>.
var chartFormula = regexp.MustCompile(`(<(?:\w+:)?f(?:\s[^<>]*)?>)([^<]+)(</(?:\w+:)?f>)`)

var (
	drawingAnchors = [2]*regexp.Regexp{
		regexp.MustCompile(`(?s)<(?:\w+:)?oneCellAnchor[\s>].*?</(?:\w+:)?oneCellAnchor>`),
		regexp.MustCompile(`(?s)<(?:\w+:)?twoCellAnchor[\s>].*?</(?:\w+:)?twoCellAnchor>`),
	}
	anchorFrom   = regexp.MustCompile(`(?s)<(?:\w+:)?from>.*?</(?:\w+:)?from>`)
	anchorTo     = regexp.MustCompile(`(?s)<(?:\w+:)?to>.*?</(?:\w+:)?to>`)
	anchorColumn = regexp.MustCompile(`(<(?:\w+:)?col>\s*)(\d+)(\s*</)`)
	anchorRow    = regexp.MustCompile(`(<(?:\w+:)?row>\s*)(\d+)(\s*</)`)
	anchorEditAs = regexp.MustCompile(`^<[^<>]*\seditAs\s*=\s*["'](\w+)["']`)
)

// adjustDrawingPart moves the pictures and the charts of a drawing with
// their cells, and leaves all else in it as the file has it.
func (f *File) adjustDrawingPart(path string, dir adjustDirection, num, offset int) error {
	v, ok := f.Pkg.Load(path)
	content, isBytes := v.([]byte)
	if !ok || !isBytes {
		return nil
	}
	var err error
	next := content
	for _, anchors := range drawingAnchors {
		next = anchors.ReplaceAllFunc(next, func(found []byte) []byte {
			moved, e := movedAnchor(string(found), dir, num, offset)
			if e != nil {
				err = e
			}
			return []byte(moved)
		})
	}
	if err == nil {
		f.Pkg.Store(path, next)
	}
	return err
}

// movedAnchor is an anchor where its cells go.
func movedAnchor(anchor string, dir adjustDirection, num, offset int) (string, error) {
	editAs := ""
	if m := anchorEditAs.FindStringSubmatch(anchor); m != nil {
		editAs = m[1]
	}
	at := anchorFrom.FindString(anchor)
	if at == "" || editAs == "absolute" {
		return anchor, nil
	}
	from := xlsxFrom{Col: placeIn(at, anchorColumn), Row: placeIn(at, anchorRow)}
	ok, err := from.adjustDrawings(dir, num, offset, editAs)
	if err != nil {
		return anchor, err
	}
	anchor = strings.Replace(anchor, at, placedIn(at, from.Col, from.Row), 1)
	if at = anchorTo.FindString(anchor); at == "" {
		return anchor, nil
	}
	to := xlsxTo{Col: placeIn(at, anchorColumn), Row: placeIn(at, anchorRow)}
	if err = to.adjustDrawings(dir, num, offset, ok || editAs == ""); err != nil {
		return anchor, err
	}
	return strings.Replace(anchor, at, placedIn(at, to.Col, to.Row), 1), nil
}

func placeIn(at string, what *regexp.Regexp) int {
	if m := what.FindStringSubmatch(at); m != nil {
		n, _ := strconv.Atoi(m[2])
		return n
	}
	return 0
}

func placedIn(at string, col, row int) string {
	at = anchorColumn.ReplaceAllString(at, "${1}"+strconv.Itoa(col)+"${3}")
	return anchorRow.ReplaceAllString(at, "${1}"+strconv.Itoa(row)+"${3}")
}

// drawingSpaces are the namespaces the first element of a drawing names,
// but for those it is written with: what is inside may need them.
func (f *File) drawingSpaces(path string) []xml.Attr {
	d := f.xmlNewDecoder(bytes.NewReader(namespaceStrictToTransitional(f.readXML(path))))
	for {
		token, err := d.Token()
		if err != nil {
			return nil
		}
		start, ok := token.(xml.StartElement)
		if !ok {
			continue
		}
		var out []xml.Attr
		for _, a := range start.Attr {
			if a.Name.Space != "xmlns" || a.Name.Local == "a" || a.Name.Local == "r" || a.Name.Local == "xdr" {
				continue
			}
			out = append(out, xml.Attr{Name: xml.Name{Local: "xmlns:" + a.Name.Local}, Value: a.Value})
		}
		return out
	}
}

// movedPlace is where the row or the column at (from 1) goes; false when it
// is taken out.
func movedPlace(at, num, offset int) (int, bool) {
	switch {
	case at < num:
		return at, true
	case offset < 0 && at < num-offset:
		return at, false
	}
	return at + offset, true
}

// adjustComments moves the comments of a worksheet with their cells.
func (f *File) adjustComments(ws *xlsxWorksheet, sheet string, dir adjustDirection, num, offset int) error {
	sheetXML, ok := f.getSheetXMLPath(sheet)
	if !ok {
		return nil
	}
	target := f.getSheetComments(strings.TrimPrefix(sheetXML, "xl/worksheets/"))
	if target == "" {
		return nil
	}
	if !strings.HasPrefix(target, "/") {
		target = "xl" + strings.TrimPrefix(target, "..")
	}
	comments, err := f.commentsReader(strings.TrimPrefix(target, "/"))
	if err != nil || comments == nil {
		return err
	}
	kept := comments.CommentList.Comment[:0]
	for _, c := range comments.CommentList.Comment {
		col, row, err := CellNameToCoordinates(c.Ref)
		if err != nil { // not of a cell: left as it is
			kept = append(kept, c)
			continue
		}
		if dir == rows {
			row, ok = movedPlace(row, num, offset)
		} else {
			col, ok = movedPlace(col, num, offset)
		}
		if !ok {
			continue
		}
		if c.Ref, err = CoordinatesToCellName(col, row); err != nil {
			return err
		}
		kept = append(kept, c)
	}
	comments.CommentList.Comment, comments.cells = kept, nil
	if ws.LegacyDrawing == nil {
		return nil
	}
	drawing := f.getSheetRelationshipsTargetByID(sheet, ws.LegacyDrawing.RID)
	return f.adjustCommentShapes(strings.TrimPrefix(strings.ReplaceAll(drawing, "..", "xl"), "/"), dir, num, offset)
}

var (
	vmlShape  = regexp.MustCompile(`(?s)<(?:\w+:)?shape[\s>].*?</(?:\w+:)?shape>`)
	vmlNote   = regexp.MustCompile(`ObjectType\s*=\s*["']Note["']`)
	vmlRow    = regexp.MustCompile(`(<(?:\w+:)?Row>\s*)(\d+)(\s*</)`)
	vmlColumn = regexp.MustCompile(`(<(?:\w+:)?Column>\s*)(\d+)(\s*</)`)
	vmlAnchor = regexp.MustCompile(`(<(?:\w+:)?Anchor>)([^<]*)(</)`)
)

// adjustCommentShapes moves the boxes of the comments in a drawing.
func (f *File) adjustCommentShapes(path string, dir adjustDirection, num, offset int) error {
	if vml := f.VMLDrawing[path]; vml != nil {
		kept := vml.Shape[:0]
		for _, s := range vml.Shape {
			val, ok := movedShape(s.Val, dir, num, offset)
			if ok {
				s.Val = val
				kept = append(kept, s)
			}
		}
		vml.Shape = kept
		return nil
	}
	v, ok := f.Pkg.Load(path)
	content, isBytes := v.([]byte)
	if !ok || !isBytes {
		return nil
	}
	f.Pkg.Store(path, vmlShape.ReplaceAllFunc(content, func(shape []byte) []byte {
		val, ok := movedShape(string(shape), dir, num, offset)
		if !ok {
			return nil
		}
		return []byte(val)
	}))
	delete(f.DecodeVMLDrawing, path)
	return nil
}

// movedShape is the shape of a comment where its cell goes; false when the
// cell is taken out. Another shape is left as it is.
func movedShape(shape string, dir adjustDirection, num, offset int) (string, bool) {
	place, from, to := vmlRow, 2, 6
	if dir == columns {
		place, from, to = vmlColumn, 0, 4
	}
	m := place.FindStringSubmatch(shape)
	if m == nil || !vmlNote.MatchString(shape) {
		return shape, true
	}
	was, _ := strconv.Atoi(m[2])
	now, ok := movedPlace(was+1, num, offset)
	if !ok {
		return "", false
	}
	by := now - 1 - was
	if by == 0 {
		return shape, true
	}
	shape = place.ReplaceAllString(shape, "${1}"+strconv.Itoa(was+by)+"${3}")
	return vmlAnchor.ReplaceAllStringFunc(shape, func(found string) string {
		m := vmlAnchor.FindStringSubmatch(found)
		at := strings.Split(m[2], ",")
		if len(at) != 8 {
			return found
		}
		for _, i := range []int{from, to} {
			n, err := strconv.Atoi(strings.TrimSpace(at[i]))
			if err != nil {
				return found
			}
			at[i] = " " + strconv.Itoa(max(0, n+by))
		}
		return m[1] + strings.Join(at, ",") + m[3]
	}), true
}

// protectedPlace is a range of cells some may write in, the sheet protected.
var protectedPlace = regexp.MustCompile(`(?s)(<(?:\w+:)?protectedRange\s[^<>]*?\bsqref=")([^"<>]+)("(?:[^<>]*/>|.*?</(?:\w+:)?protectedRange>))`)

// adjustPlaces moves the breaks between pages, the ranges that may be written
// in and the errors not to be shown with their cells.
func (f *File) adjustPlaces(ws *xlsxWorksheet, dir adjustDirection, num, offset int) error {
	if dir == rows && ws.RowBreaks != nil {
		if ws.RowBreaks.move(num, offset, TotalRows); len(ws.RowBreaks.Brk) == 0 {
			ws.RowBreaks = nil
		}
	}
	if dir == columns && ws.ColBreaks != nil {
		if ws.ColBreaks.move(num, offset, MaxColumns); len(ws.ColBreaks.Brk) == 0 {
			ws.ColBreaks = nil
		}
	}
	if ws.ProtectedRanges != nil {
		var err error
		if ws.ProtectedRanges.Content, err = f.adjustRefsIn(ws.ProtectedRanges.Content, protectedPlace, dir, num, offset); err != nil {
			return err
		}
		if strings.TrimSpace(ws.ProtectedRanges.Content) == "" {
			ws.ProtectedRanges = nil
		}
	}
	if ws.CellWatches != nil {
		var err error
		if ws.CellWatches.Content, err = f.adjustRefsIn(ws.CellWatches.Content, watched, dir, num, offset); err != nil {
			return err
		}
		if strings.TrimSpace(ws.CellWatches.Content) == "" {
			ws.CellWatches = nil
		}
	}
	ws.SortState = f.adjustSort(ws.SortState, dir, num, offset)
	if ws.IgnoredErrors != nil {
		kept := ws.IgnoredErrors.IgnoredError[:0]
		for _, e := range ws.IgnoredErrors.IgnoredError {
			now, err := f.adjustCellRef(e.Sqref, dir, num, offset)
			if err != nil {
				return err
			}
			if e.Sqref = now; now != "" {
				kept = append(kept, e)
			}
		}
		if ws.IgnoredErrors.IgnoredError = kept; len(kept) == 0 {
			ws.IgnoredErrors = nil
		}
	}
	return nil
}

// move moves the breaks, each after the row or the column of its number,
// with what begins the page after it.
func (b *xlsxBreaks) move(num, offset, last int) {
	seen := map[int]bool{0: true}
	b.ManualBreakCount = 0
	b.Brk = slices.DeleteFunc(b.Brk, func(brk *xlsxBrk) bool {
		if brk == nil {
			return true
		}
		if at, ok := movedPlace(brk.ID+1, num, offset); ok {
			brk.ID = at - 1
		} else {
			brk.ID = num - 1
		}
		if seen[brk.ID] || brk.ID >= last {
			return true
		}
		if seen[brk.ID] = true; brk.Man {
			b.ManualBreakCount++
		}
		return false
	})
	b.Count = len(b.Brk)
}
