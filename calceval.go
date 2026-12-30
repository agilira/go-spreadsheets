// calceval.go: a formula read into a tree and evaluated, for the functions
// of calc.go. It takes the place of the evaluator by stacks, which had no
// arithmetic of arrays: B1:B3*C1:C3 was the first cells' product, and
// SUMPRODUCT((A1:A3="x")*B1:B3) a wrong number with no error.
//
// What is not known is an error, never a value.
//
// Copyright (c) 2026 AGILira - A. Giordano
// SPDX-License-Identifier: BSD-3-Clause

package spreadsheets

import (
	"container/list"
	"errors"
	"math"
	"reflect"
	"regexp"
	"slices"
	"strconv"
	"strings"
	"time"

	"github.com/xuri/efp"
)

const (
	// maxFormulaNesting bounds what is inside what in a formula: Excel's
	// own bound is 64 functions.
	maxFormulaNesting = 256
	// maxCalcDepth bounds what waits for something else to be worked out:
	// cells, names, functions in functions, all together. A stack that
	// grows with a file's content ends the program, and no recover stops
	// it (audit 29/12: at some 150000).
	maxCalcDepth = 50000
	// calcDepthAtOnce is how deep Recalculate goes at once: a longer way is
	// made by parts, from its end, with a tenth of the memory.
	calcDepthAtOnce = 5000
	// maxCalcText bounds the text of all the results held.
	maxCalcText = 1 << 28
	// maxArrayCells bounds the cells of a range or of an array made.
	maxArrayCells = 1 << 20
)

var (
	errCalcDepth = errors.New("the formulas refer to one another too deeply")
	errArraySize = errors.New("the range is too large to calculate")
	errCalcTime  = errors.New("the formulas take too long to calculate")
	errTextAll   = errors.New("the formulas make too much text to hold")
	errTextSize  = errors.New("the text is longer than a cell holds")
	errArrayPart = errors.New("the cell is part of an array formula: change the array's first cell")
)

// These are less for the tests that go as far as they allow.
var (
	// maxCalcTime bounds the working out of a cell, with all it needs.
	maxCalcTime = 10 * time.Second
	// maxLiveCells bounds the cells of the ranges and arrays held at once.
	maxLiveCells = 1 << 22
)

// deepest is how much may wait for something else here.
func (ctx *calcContext) deepest() int {
	if ctx.most > 0 {
		return ctx.most
	}
	return maxCalcDepth
}

// stop says maxCalcDepth was met at that cell.
func (ctx *calcContext) stop(sheet, cell string) {
	if !ctx.tooDeep {
		ctx.deepAt = [2]string{sheet, cell}
	}
	ctx.tooDeep = true
}

// spent says the time of a calculation is over; it is looked at now and
// then, not at each step.
func (ctx *calcContext) spent() bool {
	if ctx.until.IsZero() {
		ctx.until = time.Now().Add(maxCalcTime)
	}
	if ctx.steps++; ctx.steps%256 == 0 && time.Now().After(ctx.until) {
		ctx.tooDeep = true
	}
	return ctx.tooDeep && time.Now().After(ctx.until)
}

// plainNumber is how a number is written; a text Go reads as one ("inf",
// "0x1p3", "1_000") is none.
var plainNumber = regexp.MustCompile(`^[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?$`)

// textNumber is the number a text reads as.
func textNumber(text string) (float64, bool) {
	text = strings.TrimSpace(text)
	by := 1.0
	if rest, ok := strings.CutSuffix(text, "%"); ok {
		text, by = strings.TrimSpace(rest), 100
	}
	if text == "" || !strings.ContainsAny(text[len(text)-1:], "0123456789.") || !plainNumber.MatchString(text) {
		return 0, false
	}
	n, err := strconv.ParseFloat(text, 64)
	return n / by, err == nil
}

// numberText is a number as a text has it, 15 digits at most: 1500000,
// never 1.5e+06.
func numberText(n float64) string {
	if n == 0 {
		return "0"
	}
	if a := math.Abs(n); a >= 1e21 || a < 1e-19 {
		mantissa, exponent, _ := strings.Cut(strconv.FormatFloat(n, 'E', 14, 64), "E")
		return strings.TrimSuffix(strings.TrimRight(mantissa, "0"), ".") + "E" + exponent
	}
	rounded, _ := strconv.ParseFloat(strconv.FormatFloat(n, 'g', 15, 64), 64)
	return strconv.FormatFloat(rounded, 'f', -1, 64)
}

// compareNumbers orders two numbers by the 15 digits Excel looks at:
// 0.1+0.2 is 0.3.
func compareNumbers(a, b float64) int {
	// 15 digits that are the same are no further from each other than 1e-14
	apart, size := math.Abs(a-b), max(math.Abs(a), math.Abs(b))
	if a == b || apart <= 5e-16*size || !(apart > 2e-14*size) && numberText(a) == numberText(b) {
		return 0
	}
	if a < b {
		return -1
	}
	return 1
}

// formulaNode is a part of a formula.
type formulaNode struct {
	kind nodeKind
	// text is a reference, a text, an operator, a function's name
	text string
	// value is a constant's
	value formulaArg
	// args are what the operator or the function is of; an array's rows
	args []*formulaNode
}

type nodeKind byte

const (
	nodeConstant nodeKind = iota
	nodeReference
	nodeMissing // an argument left out: IF(A1,,2)
	nodeInfix
	nodeNegative
	nodePercent
	nodeFunction
	nodeUnion
	nodeArray
	nodeArrayRow
)

// infixPriority is how tightly an operator holds, a union apart; a minus
// before a value, and a percent after it, hold more than all of them.
var infixPriority = map[string]int{
	"=": 1, "<>": 1, "<": 1, "<=": 1, ">": 1, ">=": 1,
	"&": 2, "+": 3, "-": 3, "*": 4, "/": 4, "^": 5,
}

// formulaParser reads a formula's tokens.
type formulaParser struct {
	tokens []efp.Token
	at     int
	depth  int
}

// lineParts are the texts of a formula, the names in quotes and the columns of
// tables, which are kept as they are; the colons with the space beside them;
// and the line ends and the tabs.
var lineParts = regexp.MustCompile(`"[^"]*"|'[^']*'|\[(?:'.|[^\[\]'])*\]|\s*:\s*|[\n\r\t]`)

// onOneLine is the formula with a space for each line end and tab outside
// quotes: they part its pieces, as spaces do, and the parser knows spaces
// alone.
func onOneLine(formula string) string {
	if !strings.ContainsAny(formula, "\n\r\t") {
		return formula
	}
	return strings.TrimSpace(lineParts.ReplaceAllStringFunc(formula, func(part string) string {
		if part = strings.TrimSpace(part); part == "" {
			return " "
		}
		return part
	}))
}

// parseFormula reads the formula's tree.
func parseFormula(formula string) (*formulaNode, error) {
	ps := efp.ExcelParser()
	tokens := ps.Parse(foldTables(joinColumns(sheetOnce(onOneLine(formula)))))
	if tokens == nil {
		return nil, nil
	}
	for i := range tokens {
		tokens[i].TValue = unfoldTables.Replace(tokens[i].TValue)
	}
	p := formulaParser{tokens: tokens}
	node, err := p.expression(1)
	if err == nil && p.at != len(p.tokens) {
		err = ErrInvalidFormula
	}
	return node, err
}

func (p *formulaParser) peek() efp.Token {
	if p.at < len(p.tokens) {
		return p.tokens[p.at]
	}
	return efp.Token{}
}

// deeper counts what is inside what; the caller calls the function given.
func (p *formulaParser) deeper() (func(), error) {
	if p.depth++; p.depth > maxFormulaNesting {
		return nil, ErrInvalidFormula
	}
	return func() { p.depth-- }, nil
}

// expression reads operators of at least that priority, left to right.
func (p *formulaParser) expression(priority int) (*formulaNode, error) {
	left, err := p.operand()
	if err != nil {
		return nil, err
	}
	for {
		token := p.peek()
		pri := infixPriority[token.TValue]
		if token.TType != efp.TokenTypeOperatorInfix || pri < priority || pri == 0 {
			return left, nil
		}
		p.at++
		right, err := p.expression(pri + 1)
		if err != nil {
			return nil, err
		}
		left = &formulaNode{kind: nodeInfix, text: token.TValue, args: []*formulaNode{left, right}}
	}
}

// operand reads a value with its minus signs and its percents: -2^2 is 4
// and -2% is -0.02, as in Excel.
func (p *formulaParser) operand() (*formulaNode, error) {
	negatives := 0
	for p.peek().TType == efp.TokenTypeOperatorPrefix {
		negatives++
		p.at++
	}
	node, err := p.primary()
	if err != nil {
		return nil, err
	}
	for p.peek().TType == efp.TokenTypeOperatorPostfix {
		p.at++
		node = &formulaNode{kind: nodePercent, args: []*formulaNode{node}}
	}
	if negatives > 0 {
		node = &formulaNode{kind: nodeNegative, args: []*formulaNode{node}}
		if negatives%2 == 0 { // --x is x as a number
			node = &formulaNode{kind: nodeNegative, args: []*formulaNode{node}}
		}
	}
	return node, nil
}

func (p *formulaParser) primary() (*formulaNode, error) {
	token := p.peek()
	p.at++
	switch {
	case token.TType == efp.TokenTypeOperand:
		return constantNode(token)
	case isBeginParenthesesToken(token):
		return p.parentheses()
	case isFunctionStartToken(token):
		return p.function(token)
	}
	return nil, ErrInvalidFormula
}

func constantNode(token efp.Token) (*formulaNode, error) {
	switch token.TSubType {
	case efp.TokenSubTypeRange:
		if strings.EqualFold(token.TValue, "TRUE") || strings.EqualFold(token.TValue, "FALSE") {
			return &formulaNode{value: newBoolFormulaArg(strings.EqualFold(token.TValue, "TRUE"))}, nil
		}
		return &formulaNode{kind: nodeReference, text: token.TValue}, nil
	case efp.TokenSubTypeNumber:
		n, err := strconv.ParseFloat(token.TValue, 64)
		if err != nil {
			return nil, ErrInvalidFormula
		}
		return &formulaNode{value: newNumberFormulaArg(n)}, nil
	case efp.TokenSubTypeLogical:
		return &formulaNode{value: newBoolFormulaArg(strings.EqualFold(token.TValue, "TRUE"))}, nil
	case efp.TokenSubTypeError:
		return &formulaNode{value: newErrorFormulaArg(token.TValue, token.TValue)}, nil
	case efp.TokenSubTypeText:
		return &formulaNode{value: newStringFormulaArg(token.TValue)}, nil
	}
	return nil, ErrInvalidFormula
}

// parentheses reads (…), or a union (…,…).
func (p *formulaParser) parentheses() (*formulaNode, error) {
	out, err := p.deeper()
	if err != nil {
		return nil, err
	}
	defer out()
	var parts []*formulaNode
	for {
		part, err := p.expression(1)
		if err != nil {
			return nil, err
		}
		parts = append(parts, part)
		token := p.peek()
		p.at++
		if isEndParenthesesToken(token) {
			break
		}
		if token.TType != efp.TokenTypeOperatorInfix || token.TSubType != efp.TokenSubTypeUnion {
			return nil, ErrInvalidFormula // a space between two ranges, among others
		}
	}
	if len(parts) == 1 {
		return parts[0], nil
	}
	return &formulaNode{kind: nodeUnion, args: parts}, nil
}

// function reads a function's arguments, or an array's rows and values.
func (p *formulaParser) function(start efp.Token) (*formulaNode, error) {
	out, err := p.deeper()
	if err != nil {
		return nil, err
	}
	defer out()
	node := &formulaNode{kind: nodeFunction, text: start.TValue}
	switch start.TValue {
	case "ARRAY":
		node.kind = nodeArray
	case "ARRAYROW":
		node.kind = nodeArrayRow
	}
	if isFunctionStopToken(p.peek()) { // NOW()
		p.at++
		return node, nil
	}
	for {
		token := p.peek()
		if token.TType == efp.TokenTypeArgument || isFunctionStopToken(token) {
			node.args = append(node.args, &formulaNode{kind: nodeMissing, value: newEmptyFormulaArg()})
		} else {
			arg, err := p.expression(1)
			if err != nil {
				return nil, err
			}
			node.args = append(node.args, arg)
		}
		token = p.peek()
		p.at++
		if isFunctionStopToken(token) {
			return node, nil
		}
		if token.TType != efp.TokenTypeArgument {
			return nil, ErrInvalidFormula
		}
	}
}

// formulaEval evaluates the formula of one cell.
type formulaEval struct {
	f           *File
	ctx         *calcContext
	sheet, cell string
	// array: ranges are worked on whole, as in an array formula and in
	// SUMPRODUCT; else each is the cell in line with the formula's.
	array bool
	// entered: the formula is entered as an array's; IF and IFERROR ask
	// for that, even in SUMPRODUCT
	entered bool
}

// evalFormula is the value of the formula in cell.
func (f *File) evalFormula(ctx *calcContext, sheet, cell, formula string) (formulaArg, error) {
	if volatileFormula.MatchString(formula) {
		ctx.met |= metVolatile
	}
	node, err := parseFormula(formula)
	if err != nil {
		ctx.met |= metUnknown
		return newErrorFormulaArg(formulaErrorNAME, err.Error()), err
	}
	if node == nil {
		return newEmptyFormulaArg(), nil
	}
	array, at := f.arrayFormula(sheet, cell)
	e := formulaEval{f: f, ctx: ctx, sheet: sheet, cell: cell, array: array, entered: array}
	var result formulaArg
	if array {
		result = e.arrayOf(node, formula, at)
	} else {
		result = e.eval(node)
	}
	if result = e.inLine(result); result.Type == ArgEmpty {
		return newNumberFormulaArg(0), nil // =Z9, of an empty cell
	}
	if result.Type == ArgList {
		result = newMatrixFormulaArg([][]formulaArg{result.List})
	}
	if result.Type == ArgMatrix {
		if !slices.ContainsFunc(result.Matrix, func(row []formulaArg) bool { return len(row) > 0 }) {
			return newNumberFormulaArg(0), nil
		}
		if result = placeOf(result, at[0], at[1]); result.Type == ArgEmpty {
			return newNumberFormulaArg(0), nil
		}
	}
	if result.Type == ArgError {
		return result, errors.New(result.Error)
	}
	return result, nil
}

// arrayFormula says the cell's formula is entered as an array's, and which
// place of the array the cell shows.
func (f *File) arrayFormula(sheet, cell string) (array bool, at [2]int) {
	_, _ = f.getCellStringFunc(sheet, cell, func(_ *xlsxWorksheet, c *xlsxC) (string, bool, error) {
		array, at = c.f != "" || c.F != nil && c.F.T == STCellFormulaTypeArray, c.at
		return "", true, nil
	})
	return array, at
}

// placeInFormula asks for the cell the formula is in: ROW(), not ROW(A1).
var placeInFormula = regexp.MustCompile(`(?i)\b(ROW\(\s*\)|COLUMN\(\s*\)|CELL\()`)

// arrayDone is an array formula worked out, for all its cells.
type arrayDone struct {
	result formulaArg
	met    uint8
}

// arrayOf is the whole value of an array formula, worked out once for all
// the cells it covers. One that Excel spreads as far as it goes, and that
// now goes further or less, needs cells the file has not: it is unknown.
func (e formulaEval) arrayOf(n *formulaNode, formula string, at [2]int) formulaArg {
	col, row, err := CellNameToCoordinates(e.cell)
	if err != nil {
		return newErrorFormulaArg(formulaErrorVALUE, err.Error())
	}
	first, _ := CoordinatesToCellName(col-at[1], row-at[0])
	rows, cols, spreads := e.f.arrayExtent(e.sheet, first)
	check := func(result formulaArg) formulaArg {
		m := asMatrix(result).Matrix
		if spreads && (len(m) != rows || matrixWidth(m) != cols) {
			e.ctx.met |= metUnknown
		}
		return result
	}
	if rows*cols <= 1 || placeInFormula.MatchString(formula) {
		return check(e.eval(n))
	}
	key := e.sheet + "!{" + first
	if done, ok := e.f.arrayCache.Load(key); ok {
		e.ctx.met |= done.(arrayDone).met
		return done.(arrayDone).result
	}
	if e.ctx.making[key] { // it reads its own cells
		e.ctx.met |= metUnknown
		return newNumberFormulaArg(0)
	}
	if e.ctx.making == nil {
		e.ctx.making = map[string]bool{}
	}
	e.ctx.making[key] = true
	before := e.ctx.met
	e.ctx.met, e.cell = 0, first
	result := check(e.eval(n))
	delete(e.ctx.making, key)
	if !e.ctx.tooDeep {
		e.f.arrayCache.Store(key, arrayDone{result: result, met: e.ctx.met})
	}
	e.ctx.met |= before
	return result
}

// arrayExtent is how many rows and columns the array formula of that first
// cell covers, and whether Excel spreads it as far as it goes.
func (f *File) arrayExtent(sheet, first string) (rows, cols int, spreads bool) {
	rows, cols = 1, 1
	_, _ = f.getCellStringFunc(sheet, first, func(_ *xlsxWorksheet, c *xlsxC) (string, bool, error) {
		if c.F == nil {
			return "", true, nil
		}
		spreads = c.Cm != nil && *c.Cm > 0
		if at, err := rangeRefToCoordinates(c.F.Ref); err == nil {
			_ = sortCoordinates(at)
			rows, cols = at[3]-at[1]+1, at[2]-at[0]+1
		}
		return "", true, nil
	})
	return rows, cols, spreads
}

// eval is the value of a part of the formula, a range as it is.
func (e formulaEval) eval(n *formulaNode) formulaArg {
	if e.ctx.depth++; e.ctx.depth > e.ctx.deepest() {
		e.ctx.depth--
		e.ctx.stop(e.sheet, e.cell)
		return newErrorFormulaArg(formulaErrorNUM, errCalcDepth.Error())
	}
	defer func() { e.ctx.depth-- }()
	if e.ctx.spent() {
		return newErrorFormulaArg(formulaErrorNUM, errCalcTime.Error())
	}
	return e.value(n)
}

// held counts the cells of arg among those held; false, they are too many.
// The caller gives them back, as live was.
func (e formulaEval) held(arg formulaArg) bool {
	if arg.Type == ArgMatrix {
		e.ctx.live += len(arg.Matrix) * matrixWidth(arg.Matrix)
	}
	return e.ctx.live <= maxLiveCells
}

func (e formulaEval) value(n *formulaNode) formulaArg {
	switch n.kind {
	case nodeReference:
		return e.reference(n.text)
	case nodeInfix:
		live := e.ctx.live
		defer func() { e.ctx.live = live }()
		l := e.operand(n.args[0])
		if !e.held(l) {
			return newErrorFormulaArg(formulaErrorNUM, errArraySize.Error())
		}
		r := e.operand(n.args[1])
		if !e.held(r) {
			return newErrorFormulaArg(formulaErrorNUM, errArraySize.Error())
		}
		return e.each([]formulaArg{l, r}, func(v []formulaArg) formulaArg {
			if strings.Contains("+-*/^", n.text) {
				return infixValue(n.text, e.dated(v[0]), e.dated(v[1]))
			}
			return infixValue(n.text, v[0], v[1])
		})
	case nodeNegative, nodePercent:
		return e.each([]formulaArg{e.operand(n.args[0])}, func(v []formulaArg) formulaArg {
			x := operandNumber(e.dated(v[0]))
			if x.Type == ArgError {
				return x
			}
			if n.kind == nodePercent {
				return newNumberFormulaArg(x.Number / 100)
			}
			return newNumberFormulaArg(0 - x.Number) // never -0
		})
	case nodeFunction:
		return e.function(n)
	case nodeUnion:
		return e.union(n)
	case nodeArray:
		return e.constantArray(n)
	}
	return n.value
}

// operand is what an operator works on: a range whole in an array's
// formula, else its cell in line with the formula's.
func (e formulaEval) operand(n *formulaNode) formulaArg {
	arg := e.inLine(e.eval(n))
	if arg.Type == ArgList {
		arg = newMatrixFormulaArg([][]formulaArg{arg.List})
	}
	return arg
}

// inLine is a range's cell in line with the formula's, whatever gave it (a
// reference, IF, INDIRECT), but in an array's formula.
func (e formulaEval) inLine(arg formulaArg) formulaArg {
	if !e.array && arg.cellRanges != nil && arg.cellRanges.Len() > 0 {
		return e.intersect(arg)
	}
	return arg
}

// intersect is Excel's implicit intersection: of a range of one column,
// the cell in the formula's row; of one row, in its column.
func (e formulaEval) intersect(arg formulaArg) formulaArg {
	if arg.Type != ArgMatrix {
		return arg
	}
	if len(arg.Matrix) == 1 && len(arg.Matrix[0]) == 1 {
		return arg.Matrix[0][0]
	}
	none := newErrorFormulaArg(formulaErrorVALUE, formulaErrorVALUE)
	if arg.cellRanges == nil || arg.cellRanges.Len() != 1 || len(arg.Matrix) == 0 {
		return none
	}
	cr := arg.cellRanges.Front().Value.(cellRange)
	col, row, err := CellNameToCoordinates(e.cell)
	if err != nil {
		return none
	}
	atRow, atCol := row-min(cr.From.Row, cr.To.Row), col-min(cr.From.Col, cr.To.Col)
	if cr.From.Row == cr.To.Row {
		atRow = 0
	}
	if cr.From.Col == cr.To.Col {
		atCol = 0
	}
	if atRow < 0 || atCol < 0 || row > max(cr.From.Row, cr.To.Row) && atRow != 0 || col > max(cr.From.Col, cr.To.Col) && atCol != 0 {
		return none
	}
	if atRow >= len(arg.Matrix) || atCol >= len(arg.Matrix[atRow]) { // past what the sheet has
		return newEmptyFormulaArg()
	}
	return arg.Matrix[atRow][atCol]
}

// reference is a cell's, a range's or a name's value.
func (e formulaEval) reference(text string) formulaArg {
	refTo := e.refTo(text)
	if refTo == "" {
		if strings.HasPrefix(text, "[0]!") {
			return newErrorFormulaArg(formulaErrorNAME, formulaErrorNAME)
		}
		return e.cells(text)
	}
	if arg, err := e.f.parseReference(e.ctx, e.sheet, refTo); err == nil {
		return arg
	}
	// a name of a constant or of a formula: worked out once, and none in
	// its own making
	key := strings.Join([]string{e.sheet, e.cell, strconv.FormatBool(e.array), strconv.FormatBool(e.entered), strings.ToLower(text)}, "\x00")
	if v, ok := e.ctx.values[key]; ok {
		return v
	}
	if e.ctx.values == nil {
		e.ctx.values = map[string]formulaArg{}
	}
	e.ctx.values[key] = newErrorFormulaArg(formulaErrorNUM, "the name "+text+" refers to itself")
	e.ctx.placeOnly = false
	node, err := parseFormula(refTo)
	if err != nil || node == nil {
		e.ctx.met |= metUnknown
		return newErrorFormulaArg(formulaErrorNAME, formulaErrorNAME)
	}
	v := e.eval(node)
	e.ctx.values[key] = v
	return v
}

// refTo is what the name text is of, the sheet's own before the
// workbook's; "" when there is none. The names are read once.
func (e formulaEval) refTo(text string) string {
	names := e.f.calcBook().names
	if len(names) == 0 {
		return ""
	}
	text = strings.ToLower(text)
	name, whole := strings.CutPrefix(text, "[0]!") // of the workbook, said so
	if own := names[e.sheet+"\x00"+name]; own != "" && !whole {
		return own
	}
	return names["\x00"+name]
}

func (e formulaEval) cells(text string) formulaArg {
	if v, ok := e.structured(text); ok {
		return v
	}
	arg, err := e.f.parseReference(e.ctx, e.sheet, text)
	if err != nil && (strings.ContainsAny(text, "[:") || errors.Is(err, errArraySize)) {
		e.ctx.met |= metUnknown // a table's, another file's; a name none has is #NAME? in Excel too
	}
	switch {
	case errors.Is(err, errArraySize), errors.Is(err, errCalcTime):
		return newErrorFormulaArg(formulaErrorNUM, err.Error())
	case isNoSheet(err):
		return newErrorFormulaArg(formulaErrorREF, err.Error())
	case arg.Type == ArgError && err != nil:
		return newErrorFormulaArg(arg.String, err.Error())
	case err != nil:
		return newErrorFormulaArg(formulaErrorNAME, err.Error())
	}
	return arg
}

// union is (A1:A3,C1): all their cells, in one row.
func (e formulaEval) union(n *formulaNode) formulaArg {
	live := e.ctx.live
	defer func() { e.ctx.live = live }()
	var all []formulaArg
	for _, part := range n.args {
		arg := e.eval(part)
		if arg.Type == ArgError {
			return arg
		}
		if !e.held(arg) {
			return newErrorFormulaArg(formulaErrorNUM, errArraySize.Error())
		}
		if arg.Type == ArgEmpty {
			if len(all) >= maxArrayCells {
				return newErrorFormulaArg(formulaErrorNUM, errArraySize.Error())
			}
			all = append(all, arg)
			continue
		}
		items := arg.ToList()
		if len(items) > maxArrayCells-len(all) {
			return newErrorFormulaArg(formulaErrorNUM, errArraySize.Error())
		}
		all = append(all, items...)
	}
	return newMatrixFormulaArg([][]formulaArg{all})
}

// constantArray is {1,2;3,4}.
func (e formulaEval) constantArray(n *formulaNode) formulaArg {
	matrix := make([][]formulaArg, len(n.args))
	for i, row := range n.args {
		if row.kind != nodeArrayRow || len(row.args) != len(n.args[0].args) {
			return newErrorFormulaArg(formulaErrorVALUE, ErrInvalidFormula.Error())
		}
		for _, v := range row.args {
			matrix[i] = append(matrix[i], e.eval(v))
		}
	}
	return newMatrixFormulaArg(matrix)
}

// each gives fn the values at each place of args, those of one
// row, one column or one value alone repeated; a place one of them has
// not is #N/A. Values alone give a value alone.
func (e formulaEval) each(args []formulaArg, fn func([]formulaArg) formulaArg) formulaArg {
	return e.eachRow(args, true, fn)
}

// eachRow is each; once says that the same values have the same result, so
// a row that is the one before it is not worked out again.
func (e formulaEval) eachRow(args []formulaArg, once bool, fn func([]formulaArg) formulaArg) formulaArg {
	rows, cols, array := 1, 1, false
	for _, arg := range args {
		if arg.Type == ArgMatrix {
			array = true
			rows, cols = max(rows, len(arg.Matrix)), max(cols, matrixWidth(arg.Matrix))
		}
	}
	at := make([]formulaArg, len(args))
	if !array {
		copy(at, args)
		return fn(at)
	}
	if int64(rows)*int64(cols) > maxArrayCells {
		return newErrorFormulaArg(formulaErrorNUM, errArraySize.Error())
	}
	if rows == TotalRows { // a whole column is held as far as its data goes
		for _, arg := range args {
			if arg.Type == ArgMatrix && len(arg.Matrix) != 1 && len(arg.Matrix) != rows {
				e.ctx.met |= metUnknown
			}
		}
	}
	out := make([][]formulaArg, rows)
	var free []formulaArg // the rows are made some at a time: one by one, a million weigh more
	for r := range out {
		if e.ctx.spent() {
			return newErrorFormulaArg(formulaErrorNUM, errCalcTime.Error())
		}
		if once && r > 0 && sameRows(args, r) {
			out[r] = out[r-1]
			continue
		}
		if len(free) < cols {
			free = make([]formulaArg, max(1, min(rows-r, 512/cols))*cols)
		}
		out[r], free = free[:cols:cols], free[cols:]
		for c := range out[r] {
			for i, arg := range args {
				at[i] = placeOf(arg, r, c)
			}
			out[r][c] = fn(at)
		}
	}
	return newMatrixFormulaArg(out)
}

func matrixWidth(m [][]formulaArg) int {
	if len(m) == 0 {
		return 0
	}
	return len(m[0])
}

// sameRows says row r of the arrays is the very row before it, shared.
func sameRows(args []formulaArg, r int) bool {
	for _, arg := range args {
		if arg.Type != ArgMatrix || len(arg.Matrix) == 1 {
			continue
		}
		if r >= len(arg.Matrix) {
			return false
		}
		row, before := arg.Matrix[r], arg.Matrix[r-1]
		if len(row) == 0 || len(row) != len(before) || &row[0] != &before[0] {
			return false
		}
	}
	return true
}

func placeOf(arg formulaArg, r, c int) formulaArg {
	if arg.Type != ArgMatrix {
		return arg
	}
	if len(arg.Matrix) == 1 {
		r = 0
	}
	if matrixWidth(arg.Matrix) == 1 {
		c = 0
	}
	if r >= len(arg.Matrix) || c >= len(arg.Matrix[r]) {
		return newErrorFormulaArg(formulaErrorNA, formulaErrorNA)
	}
	return arg.Matrix[r][c]
}

// operandNumber is a value as an operator takes it: an empty cell is 0, a
// text a number only when it reads as one.
func operandNumber(arg formulaArg) formulaArg {
	switch arg.Type {
	case ArgError:
		return arg
	case ArgEmpty, ArgUnknown:
		return newNumberFormulaArg(0)
	case ArgNumber:
		return newNumberFormulaArg(arg.Number)
	}
	n, ok := textNumber(arg.Value())
	if !ok {
		return newErrorFormulaArg(formulaErrorVALUE, formulaErrorVALUE)
	}
	return newNumberFormulaArg(n)
}

// infixValue is l op r, of two values alone.
func infixValue(op string, l, r formulaArg) formulaArg {
	if l.Type == ArgError {
		return l
	}
	if r.Type == ArgError {
		return r
	}
	switch op {
	case "&":
		text := l.Value() + r.Value()
		if len(text) > TotalCellChars && countUTF16String(text) > TotalCellChars {
			return newErrorFormulaArg(formulaErrorVALUE, errTextSize.Error())
		}
		return newStringFormulaArg(text)
	case "=", "<>", "<", "<=", ">", ">=":
		return newBoolFormulaArg(compared(op, compareValues(l, r)))
	}
	x, y := operandNumber(l), operandNumber(r)
	if x.Type == ArgError {
		return x
	}
	if y.Type == ArgError {
		return y
	}
	return arithmetic(op, x.Number, y.Number)
}

func arithmetic(op string, x, y float64) formulaArg {
	var n float64
	switch op {
	case "+":
		n = x + y
	case "-":
		n = x - y
	case "*":
		n = x * y
	case "/":
		if y == 0 {
			return newErrorFormulaArg(formulaErrorDIV, formulaErrorDIV)
		}
		n = x / y
	case "^":
		if x == 0 && y == 0 {
			return newErrorFormulaArg(formulaErrorNUM, formulaErrorNUM)
		}
		if x == 0 && y < 0 {
			return newErrorFormulaArg(formulaErrorDIV, formulaErrorDIV)
		}
		n = math.Pow(x, y)
	default:
		return newErrorFormulaArg(formulaErrorVALUE, ErrInvalidFormula.Error())
	}
	if math.IsInf(n, 0) || math.IsNaN(n) {
		return newErrorFormulaArg(formulaErrorNUM, formulaErrorNUM)
	}
	if (op == "+" || op == "-") && math.Abs(n) < 1e-15*max(math.Abs(x), math.Abs(y)) {
		n = 0 // 0.1+0.2-0.3: what is left past the 15 digits
	}
	return newNumberFormulaArg(n)
}

func compared(op string, order int) bool {
	switch op {
	case "=":
		return order == 0
	case "<>":
		return order != 0
	case "<":
		return order < 0
	case "<=":
		return order <= 0
	case ">":
		return order > 0
	}
	return order >= 0
}

// compareValues orders two values as Excel: numbers before texts before
// logicals, texts whatever their case, an empty cell as the other's
// nothing: 0, "" or FALSE.
func compareValues(l, r formulaArg) int {
	l, r = emptyAs(l, r), emptyAs(r, l)
	if a, b := valueRank(l), valueRank(r); a != b {
		return a - b
	}
	if l.Type == ArgNumber {
		return compareNumbers(l.Number, r.Number)
	}
	return compareTexts(l.Value(), r.Value())
}

func emptyAs(v, other formulaArg) formulaArg {
	if v.Type != ArgEmpty && v.Type != ArgUnknown {
		return v
	}
	switch {
	case other.Type == ArgString:
		return newStringFormulaArg("")
	case other.Type == ArgNumber && other.Boolean:
		return newBoolFormulaArg(false)
	}
	return newNumberFormulaArg(0)
}

func valueRank(v formulaArg) int {
	switch {
	case v.Type == ArgNumber && v.Boolean:
		return 2
	case v.Type == ArgNumber:
		return 0
	}
	return 1
}

// placeResults are the functions that may give a place of a worksheet.
var placeResults = map[string]bool{"INDEX": true, "OFFSET": true, "INDIRECT": true, "XLOOKUP": true, "IF": true, "CHOOSE": true, "IFS": true, "SWITCH": true}

// calledCell tells whether what is called as a function is a cell: a cell never
// holds one.
func calledCell(name string) bool {
	_, _, err := CellNameToCoordinates(name[strings.LastIndexByte(name, '!')+1:])
	return err == nil
}

// function is the value of a function: its arguments made as it takes
// them, then calc.go's own.
func (e formulaEval) function(n *formulaNode) formulaArg {
	name := functionName(n.text)
	switch name {
	case "IF":
		return e.when(n)
	case "IFERROR", "IFNA":
		return e.whenError(n, name)
	case "CHOOSE":
		return e.choose(n)
	case "IFS", "SWITCH":
		return e.firstOf(n, name)
	case "SINGLE": // @A1:A3
		if len(n.args) == 1 {
			return e.intersect(e.eval(n.args[0]))
		}
	}
	if !knownFunctions()[name] { // said whatever its arguments are
		if calledCell(name) {
			return newErrorFormulaArg(formulaErrorREF, formulaErrorREF)
		}
		e.ctx.met |= metUnknown
	}
	live := e.ctx.live
	defer func() { e.ctx.live = live }()
	args := make([]formulaArg, len(n.args))
	for i, a := range n.args {
		in := e
		in.array = e.array || arrayFunctions[name] || name == "INDEX" && i == 0
		if a.kind == nodeReference && placeOnlyFunctions[name] { // =ROWS(A$1:A1), in A1
			e.ctx.placeOnly = true
		}
		args[i] = in.eval(a)
		e.ctx.placeOnly = false
		if a.kind == nodeMissing && (numericFunctions[name] || logicalFunctions[name]) {
			args[i] = newNumberFormulaArg(0) // MIN(A1:A3,)
		}
		if !e.held(args[i]) {
			return newErrorFormulaArg(formulaErrorNUM, errArraySize.Error())
		}
	}
	switch {
	case len(args) != 1:
	case name == "ISREF" && n.args[0].kind == nodeFunction && placeResults[functionName(n.args[0].text)]:
		e.ctx.met |= metUnknown // these give a place, here only its value
	case (name == "N" || name == "T") && args[0].cellRanges != nil && matrixWidth(args[0].Matrix) > 0:
		args[0] = args[0].Matrix[0][0] // of a range, its first cell
	}
	e.array = e.array || arrayFunctions[name]
	if e.array && len(args) == 1 && args[0].cellRanges != nil && args[0].cellRanges.Len() == 1 {
		switch cr := args[0].cellRanges.Front().Value.(cellRange); name {
		case "ROW":
			return countedFrom(min(cr.From.Row, cr.To.Row), max(cr.From.Row, cr.To.Row), true)
		case "COLUMN":
			return countedFrom(min(cr.From.Col, cr.To.Col), max(cr.From.Col, cr.To.Col), false)
		}
	}
	return e.call(name, args)
}

// countedFrom is the numbers from first to last: one a row, or in a row.
func countedFrom(first, last int, rows bool) formulaArg {
	if last-first >= maxArrayCells {
		return newErrorFormulaArg(formulaErrorNUM, errArraySize.Error())
	}
	all := make([]formulaArg, 0, last-first+1)
	for n := first; n <= last; n++ {
		all = append(all, newNumberFormulaArg(float64(n)))
	}
	if !rows {
		return newMatrixFormulaArg([][]formulaArg{all})
	}
	matrix := make([][]formulaArg, len(all))
	for i := range all {
		matrix[i] = all[i : i+1]
	}
	return newMatrixFormulaArg(matrix)
}

// functionName is the name of the method of a function written so.
func functionName(text string) string {
	text = strings.ToUpper(text)
	for _, prefix := range []string{"_XLFN.", "_XLWS."} {
		text = strings.TrimPrefix(text, prefix)
	}
	return strings.ReplaceAll(text, ".", "dot")
}

// call gives a function its arguments: an error is the answer of one that
// does not look at errors; what takes one value, given many, is asked for
// each in an array's formula, else for the one in line with the formula.
func (e formulaEval) call(name string, args []formulaArg) formulaArg {
	if !errorFunctions[name] {
		for _, arg := range args {
			// a cell in error is still a place
			if arg.Type == ArgError && !(placeFunctions[name] && arg.cellRefs != nil) {
				return arg
			}
			if !totalFunctions[name] {
				continue
			}
			if failed, ok := errorIn(arg); ok {
				return failed
			}
		}
	}
	single := func(int) bool { return scalarFunctions[name] || atpFunctions[name] }
	if criteria, ok := criteriaFunctions[name]; ok {
		single = criteria
	}
	if name == "AGGREGATE" && len(args) == 4 && args[0].ToNumber().Number >= 14 {
		single = func(i int) bool { return i == 3 }
	}
	if name == "INDIRECT" && len(args) > 0 && args[0].Type == ArgMatrix && len(args[0].ToList()) > 1 {
		e.ctx.met |= metUnknown // many places at once
	}
	each, many := make([]formulaArg, len(args)), false
	for i, arg := range args {
		if each[i] = newEmptyFormulaArg(); arg.Type != ArgMatrix || !single(i) {
			continue
		}
		if noRange := addinFunctions[name] && arg.cellRanges != nil; noRange {
			return newErrorFormulaArg(formulaErrorVALUE, formulaErrorVALUE)
		}
		if atpFunctions[name] && arg.cellRanges != nil && len(arg.ToList()) > 1 {
			e.ctx.met |= metUnknown // whether they take it is of each version of Excel
			return newErrorFormulaArg(formulaErrorVALUE, formulaErrorVALUE)
		}
		if !e.array && arg.cellRanges != nil {
			args[i] = e.intersect(arg)
			if args[i].Type == ArgError && !errorFunctions[name] {
				return args[i]
			}
			continue
		}
		each[i], many = arg, true
	}
	if !many {
		if failed := e.asNumbers(name, args); failed.Type == ArgError {
			return failed
		}
		return e.invoke(name, args)
	}
	return e.eachRow(each, !strings.HasPrefix(name, "RAND"), func(at []formulaArg) formulaArg {
		one := make([]formulaArg, len(args))
		for i := range args {
			if one[i] = args[i]; each[i].Type == ArgMatrix {
				one[i] = at[i]
			}
			if one[i].Type == ArgError && !errorFunctions[name] {
				return one[i]
			}
		}
		if failed := e.asNumbers(name, one); failed.Type == ArgError {
			return failed
		}
		if result := e.invoke(name, one); result.Type != ArgMatrix || len(result.Matrix) == 0 || len(result.Matrix[0]) == 0 {
			return result
		} else { //nolint:revive // the place holds one value
			return result.Matrix[0][0]
		}
	})
}

// asNumbers makes the arguments of a function of numbers as it takes them:
// of a range or an array the numbers alone, never its texts, its logicals
// or its empty cells; a value given as itself, a number or an error.
func (e formulaEval) asNumbers(name string, args []formulaArg) formulaArg {
	first, last := 0, len(args)
	switch {
	case name == "SUBTOTAL" && len(args) > 1:
		which := int(args[0].ToNumber().Number)
		for i := 1; i < len(args); i++ {
			args[i] = e.subtotalled(args[i], which > 100, true, "SUBTOTAL(")
		}
		if which%100 == 2 || which%100 == 3 {
			return formulaArg{}
		}
		for _, arg := range args[1:] {
			if failed, ok := errorIn(arg); ok {
				return failed
			}
		}
		first = 1
	case name == "AGGREGATE" && len(args) > 2:
		which, failed := e.aggregated(args)
		if failed.Type == ArgError || which == 2 || which == 3 {
			return failed
		}
		if first = 2; which >= 14 {
			last = 3
		}
	case textAsZero[name]:
		for i, arg := range args {
			if arg.Type == ArgMatrix || arg.Type == ArgList || arg.cellRefs != nil && arg.cellRefs.Len() > 0 {
				args[i] = valuesOf(arg)
			} else if arg.Type == ArgString {
				if args[i] = operandNumber(e.dated(arg)); args[i].Type == ArgError {
					return args[i]
				}
			}
		}
		return formulaArg{}
	case name == "SUMPRODUCT":
		for i, arg := range args {
			if arg.Type == ArgMatrix {
				args[i] = numbersInPlace(arg)
			}
		}
		return formulaArg{}
	case !numericFunctions[name]:
		return formulaArg{}
	case listFunctions[name]:
		last = min(1, last)
	case name == "RANK" || name == "RANKdotEQ" || name == "RANKdotAVG":
		first, last = 1, min(2, last)
	}
	for i := first; i < last; i++ {
		arg := args[i]
		if arg.Type == ArgMatrix || arg.Type == ArgList || arg.cellRefs != nil && arg.cellRefs.Len() > 0 {
			args[i] = numbersOf(arg)
			continue
		}
		if name == "COUNT" {
			if arg.Type != ArgError && operandNumber(arg).Type == ArgError {
				args[i] = newEmptyFormulaArg()
			}
			continue
		}
		if args[i] = operandNumber(e.dated(arg)); args[i].Type == ArgError {
			return args[i]
		}
	}
	return formulaArg{}
}

// numbersOf are the numbers of a range or an array, in one row.
func numbersOf(arg formulaArg) formulaArg {
	matrix, count, size := asMatrix(arg).Matrix, 0, 0
	for _, row := range matrix {
		size += len(row)
		for i := range row {
			if row[i].Type == ArgNumber && !row[i].Boolean {
				count++
			}
		}
	}
	if count == size && size > 0 { // as they are
		return newMatrixFormulaArg(matrix)
	}
	numbers := make([]formulaArg, 0, count)
	for _, row := range matrix {
		for i := range row {
			if row[i].Type == ArgNumber && !row[i].Boolean {
				numbers = append(numbers, row[i])
			}
		}
	}
	return newMatrixFormulaArg([][]formulaArg{numbers})
}

// valuesOf are the values of a range as AVERAGEA takes them, in one row: a
// text is 0, a logical 0 or 1, an empty cell nothing.
func valuesOf(arg formulaArg) formulaArg {
	var numbers []formulaArg
	for _, v := range asMatrix(arg).ToList() {
		switch v.Type {
		case ArgNumber:
			numbers = append(numbers, newNumberFormulaArg(v.Number))
		case ArgString:
			numbers = append(numbers, newNumberFormulaArg(0))
		}
	}
	return newMatrixFormulaArg([][]formulaArg{numbers})
}

// numbersInPlace is the array with 0 for what is no number.
func numbersInPlace(arg formulaArg) formulaArg {
	out := make([][]formulaArg, len(arg.Matrix))
	for r, row := range arg.Matrix {
		if r > 0 && sameRows([]formulaArg{arg}, r) {
			out[r] = out[r-1]
			continue
		}
		out[r] = make([]formulaArg, len(row))
		for c, v := range row {
			if out[r][c] = newNumberFormulaArg(0); v.Type == ArgNumber && !v.Boolean {
				out[r][c] = v
			}
		}
	}
	return newMatrixFormulaArg(out)
}

// subtotalled is a range as SUBTOTAL takes it: without the cells that are
// totals themselves (nested says which functions), the rows a filter hides
// and, asked for (109), those hidden by hand.
func (e formulaEval) subtotalled(arg formulaArg, hidden, filtered bool, nested ...string) formulaArg {
	if arg.Type != ArgMatrix || arg.cellRanges == nil || arg.cellRanges.Len() != 1 {
		return arg
	}
	cr := arg.cellRanges.Front().Value.(cellRange)
	ws, err := e.f.workSheetReader(cr.From.Sheet)
	if err != nil {
		return newErrorFormulaArg(formulaErrorVALUE, err.Error())
	}
	row0, col0 := min(cr.From.Row, cr.To.Row), min(cr.From.Col, cr.To.Col)
	out := make([][]formulaArg, 0, len(arg.Matrix))
	for r, row := range arg.Matrix {
		if at := row0 + r; at <= len(ws.SheetData.Row) && ws.SheetData.Row[at-1].Hidden && (hidden || filtered && e.f.hiddenByFilter(ws, cr.From.Sheet, at)) {
			continue
		}
		kept := row
		for c := range row {
			if len(nested) == 0 || row[c].Type == ArgEmpty {
				continue
			}
			name, _ := CoordinatesToCellName(col0+c, row0+r)
			formula, _ := e.f.getCellFormula(cr.From.Sheet, name, true)
			formula = strings.ToUpper(formula)
			if formula != "" && slices.ContainsFunc(nested, func(of string) bool { return strings.Contains(formula, of) }) {
				if &kept[0] == &row[0] {
					kept = append([]formulaArg(nil), row...)
				}
				kept[c] = newEmptyFormulaArg()
			}
		}
		out = append(out, kept)
	}
	return newMatrixFormulaArg(out)
}

// aggregated leaves out of the arguments of AGGREGATE what its option says:
// the totals inside, the hidden rows, the errors. An error left in is the
// answer, except of those that count.
func (e formulaEval) aggregated(args []formulaArg) (which int, failed formulaArg) {
	which = int(args[0].ToNumber().Number)
	option := int(args[1].ToNumber().Number)
	var nested []string
	if option < 4 {
		nested = []string{"SUBTOTAL(", "AGGREGATE("}
	}
	hidden, errorsOut := option%2 == 1, option%4 >= 2
	last := len(args)
	if which >= 14 {
		last = 3
	}
	for i := 2; i < last && which < 14; i++ {
		if args[i].Type == ArgMatrix && args[i].cellRanges == nil { // it takes ranges alone
			e.ctx.met |= metUnknown
			return which, newErrorFormulaArg(formulaErrorVALUE, formulaErrorVALUE)
		}
	}
	for i := 2; i < last; i++ {
		arg := e.subtotalled(args[i], hidden, false, nested...)
		if !errorsOut {
			if first, ok := errorIn(asMatrix(arg)); ok && which != 2 && which != 3 {
				return which, first
			}
		} else if _, ok := errorIn(asMatrix(arg)); ok {
			out := make([][]formulaArg, len(asMatrix(arg).Matrix))
			for r, row := range asMatrix(arg).Matrix {
				out[r] = append([]formulaArg(nil), row...)
				for c := range row {
					if row[c].Type == ArgError {
						out[r][c] = newEmptyFormulaArg()
					}
				}
			}
			arg = newMatrixFormulaArg(out)
		}
		args[i] = arg
	}
	return which, formulaArg{}
}

// choose is CHOOSE: the one asked for alone is worked out, a range as it is.
func (e formulaEval) choose(n *formulaNode) formulaArg {
	if len(n.args) < 2 {
		return newErrorFormulaArg(formulaErrorVALUE, "CHOOSE requires 2 arguments")
	}
	pick := func(v formulaArg, of func(int) formulaArg) formulaArg {
		at := operandNumber(v)
		switch i := int(at.Number); {
		case at.Type == ArgError:
			return at
		case at.Number < 1 || i >= len(n.args):
			return newErrorFormulaArg(formulaErrorVALUE, "index_num should be <= to the number of values")
		default:
			return of(i)
		}
	}
	index := e.operand(n.args[0])
	if index.Type != ArgMatrix {
		return pick(index, func(i int) formulaArg { return e.eval(n.args[i]) })
	}
	live := e.ctx.live
	defer func() { e.ctx.live = live }()
	if !e.held(index) {
		return newErrorFormulaArg(formulaErrorNUM, errArraySize.Error())
	}
	all := []formulaArg{index}
	e.array = true // CHOOSE({1,2},B1:B3,A1:A3) is the two columns, in any formula
	for _, a := range n.args[1:] {
		v := e.operand(a)
		if !e.held(v) {
			return newErrorFormulaArg(formulaErrorNUM, errArraySize.Error())
		}
		all = append(all, v)
	}
	return e.each(all, func(v []formulaArg) formulaArg {
		return pick(v[0], func(i int) formulaArg { return v[i] })
	})
}

// firstOf is IFS and SWITCH: the first that is so.
func (e formulaEval) firstOf(n *formulaNode, name string) formulaArg {
	args, first := n.args, 0
	if name == "SWITCH" {
		if first = 1; len(args) < 3 {
			return newErrorFormulaArg(formulaErrorVALUE, "SWITCH requires at least 3 arguments")
		}
	} else if len(args) < 2 {
		return newErrorFormulaArg(formulaErrorVALUE, "IFS requires at least 2 arguments")
	}
	live := e.ctx.live
	defer func() { e.ctx.live = live }()
	all, array := make([]formulaArg, len(args)), false
	asked := func(i int) bool { return i < first || (i-first)%2 == 0 }
	for i, a := range args { // the values asked; the answers only of an array
		if asked(i) {
			all[i] = e.operand(a)
			if !e.held(all[i]) {
				return newErrorFormulaArg(formulaErrorNUM, errArraySize.Error())
			}
			array = array || all[i].Type == ArgMatrix
		}
	}
	answer := func(v []formulaArg, of func(int) formulaArg) formulaArg {
		if first == 1 && v[0].Type == ArgError {
			return v[0]
		}
		for i := first; i+1 < len(v); i += 2 {
			yes := false
			if first == 1 {
				yes = v[i].Type != ArgError && compareValues(v[0], v[i]) == 0
			} else {
				var failed formulaArg
				if yes, failed = truth(v[i]); failed.Type == ArgError {
					return failed
				}
			}
			if yes {
				return of(i + 1)
			}
		}
		if first == 1 && len(v)%2 == 0 {
			return of(len(v) - 1)
		}
		return newErrorFormulaArg(formulaErrorNA, formulaErrorNA)
	}
	if !array {
		return answer(all, func(i int) formulaArg { return e.eval(args[i]) })
	}
	for i, a := range args {
		if !asked(i) {
			all[i] = e.operand(a)
			if !e.held(all[i]) {
				return newErrorFormulaArg(formulaErrorNUM, errArraySize.Error())
			}
		}
	}
	return e.each(all, func(v []formulaArg) formulaArg {
		return answer(v, func(i int) formulaArg { return v[i] })
	})
}

// invoke calls calc.go's function. One that breaks on what it is given is
// an error of its cell, not the program's end.
func (e formulaEval) invoke(name string, args []formulaArg) (result formulaArg) {
	defer func() {
		if r := recover(); r != nil {
			e.ctx.met |= metUnknown
			result = newErrorFormulaArg(formulaErrorVALUE, "the "+name+" function cannot take these arguments")
		}
	}()
	if flatFunctions[name] && len(args) > 0 {
		if args = flatArguments(args); len(args) == 0 {
			switch name {
			case "GCD", "LCM", "IMSUM":
				return newNumberFormulaArg(0)
			case "MULTINOMIAL", "IMPRODUCT":
				return newNumberFormulaArg(1)
			}
			return newErrorFormulaArg(formulaErrorNUM, formulaErrorNUM)
		}
	}
	args, back := e.dateSystem(name, args)
	in := list.New()
	for _, arg := range args {
		in.PushBack(arg)
	}
	result = callFuncByName(&formulaFuncs{f: e.f, sheet: e.sheet, cell: e.cell, ctx: e.ctx}, name, []reflect.Value{reflect.ValueOf(in)})
	if back && result.Type == ArgNumber {
		result.Number -= days1904
	}
	switch {
	case result.Type == ArgEmpty && !lookupFunctions[name]:
		return newStringFormulaArg("") // none, not an empty cell
	case result.Type == ArgMatrix && len(result.ToList()) == 0:
		return newErrorFormulaArg(formulaErrorCALC, "the "+name+" function has no result for these arguments")
	case result.Type == ArgNumber && (math.IsInf(result.Number, 0) || math.IsNaN(result.Number)):
		return newErrorFormulaArg(formulaErrorNUM, formulaErrorNUM)
	case result.Type == ArgString && len(result.String) > TotalCellChars && countUTF16String(result.String) > TotalCellChars:
		return newErrorFormulaArg(formulaErrorVALUE, errTextSize.Error())
	}
	return result
}

// flatArguments is all the values of the arguments, one for each.
func flatArguments(args []formulaArg) []formulaArg {
	var all []formulaArg
	for _, arg := range args {
		if arg.Type != ArgMatrix {
			all = append(all, arg)
			continue
		}
		for _, v := range arg.ToList() {
			if v.Type != ArgEmpty {
				all = append(all, v)
			}
		}
	}
	return all
}

func errorIn(arg formulaArg) (formulaArg, bool) {
	for _, row := range arg.Matrix {
		for i := range row {
			if row[i].Type == ArgError {
				return row[i], true
			}
		}
	}
	return formulaArg{}, false
}

// when is IF: only the side asked for is worked out.
func (e formulaEval) when(n *formulaNode) formulaArg {
	if len(n.args) == 0 {
		return newErrorFormulaArg(formulaErrorVALUE, "IF requires at least 1 argument")
	}
	if len(n.args) > 3 {
		return newErrorFormulaArg(formulaErrorVALUE, "IF accepts at most 3 arguments")
	}
	asked := e
	asked.array = e.entered
	cond := asked.operand(n.args[0])
	if cond.Type != ArgMatrix {
		yes, failed := truth(cond)
		switch {
		case failed.Type == ArgError:
			return failed
		case yes && len(n.args) == 1:
			return newBoolFormulaArg(true)
		case yes:
			return e.side(n.args[1])
		case len(n.args) < 3:
			return newBoolFormulaArg(false)
		}
		return e.side(n.args[2])
	}
	live := e.ctx.live
	defer func() { e.ctx.live = live }()
	if !e.held(cond) {
		return newErrorFormulaArg(formulaErrorNUM, errArraySize.Error())
	}
	sides := []formulaArg{cond, newBoolFormulaArg(true), newBoolFormulaArg(false)}
	for i := 1; i < len(n.args); i++ {
		if sides[i] = e.operand(n.args[i]); n.args[i].kind == nodeMissing {
			sides[i] = newNumberFormulaArg(0)
		}
		if !e.held(sides[i]) {
			return newErrorFormulaArg(formulaErrorNUM, errArraySize.Error())
		}
	}
	return e.each(sides, func(v []formulaArg) formulaArg {
		yes, failed := truth(v[0])
		switch {
		case failed.Type == ArgError:
			return failed
		case yes:
			return v[1]
		}
		return v[2]
	})
}

// side is what IF or IFERROR answers, a range or an empty cell as it is;
// one left out is 0.
func (e formulaEval) side(n *formulaNode) formulaArg {
	if n.kind == nodeMissing {
		return newNumberFormulaArg(0)
	}
	return e.eval(n)
}

// truth is a value as a condition.
func truth(v formulaArg) (bool, formulaArg) {
	switch v.Type {
	case ArgError:
		return false, v
	case ArgNumber:
		return v.Number != 0, formulaArg{}
	case ArgString:
		if strings.EqualFold(v.String, "TRUE") || strings.EqualFold(v.String, "FALSE") {
			return strings.EqualFold(v.String, "TRUE"), formulaArg{}
		}
		return false, newErrorFormulaArg(formulaErrorVALUE, formulaErrorVALUE)
	}
	return false, formulaArg{}
}

// whenError is IFERROR and IFNA.
func (e formulaEval) whenError(n *formulaNode, name string) formulaArg {
	if len(n.args) != 2 {
		return newErrorFormulaArg(formulaErrorVALUE, name+" requires 2 arguments")
	}
	is := func(v formulaArg) bool {
		return v.Type == ArgError && (name == "IFERROR" || v.String == formulaErrorNA)
	}
	asked := e
	asked.array = e.entered
	value := asked.side(n.args[0])
	if value.Type != ArgMatrix {
		if is(value) {
			return e.side(n.args[1])
		}
		return value
	}
	if _, wrong := errorIn(value); !wrong {
		return value // a range as it is
	}
	if value = asked.inLine(value); value.Type != ArgMatrix {
		if is(value) {
			return e.side(n.args[1])
		}
		return value
	}
	return e.each([]formulaArg{value, e.operand(n.args[1])}, func(v []formulaArg) formulaArg {
		if is(v[0]) {
			return v[1]
		}
		return v[0]
	})
}

// logicals calls fn with each logical of the arguments of AND, OR and XOR:
// in a range or an array, texts and empty cells are passed over. None at
// all is an error.
func logicals(argsList *list.List, fn func(bool)) formulaArg {
	found := false
	for arg := argsList.Front(); arg != nil; arg = arg.Next() {
		v := arg.Value.(formulaArg)
		if v.Type == ArgMatrix || v.Type == ArgList {
			for _, one := range v.ToList() {
				if one.Type == ArgError {
					return one
				}
				if one.Type == ArgNumber {
					found = true
					fn(one.Number != 0)
				}
			}
			continue
		}
		if v.Type == ArgEmpty || v.Type == ArgUnknown || v.Type == ArgString && v.cellRefs != nil {
			continue
		}
		yes, failed := truth(v)
		if failed.Type == ArgError {
			return failed
		}
		found = true
		fn(yes)
	}
	if !found {
		return newErrorFormulaArg(formulaErrorVALUE, formulaErrorVALUE)
	}
	return formulaArg{}
}

func names(all string) map[string]bool {
	out := map[string]bool{}
	for _, name := range strings.Fields(all) {
		out[name] = true
	}
	return out
}

var (
	// arrayFunctions work on whole arrays, in any formula.
	arrayFunctions = names(`SUMPRODUCT MMULT MDETERM MINVERSE TRANSPOSE LOOKUP FREQUENCY SUMX2MY2 SUMX2PY2 SUMXMY2
		SORTBY UNIQUE XLOOKUP AGGREGATE LINEST LOGEST TREND GROWTH`)
	// errorFunctions look at the errors they are given.
	errorFunctions = names(`ISERROR ISERR ISNA ERRORdotTYPE TYPE ISBLANK ISNUMBER ISTEXT ISNONTEXT ISLOGICAL ISREF ISFORMULA
		COUNT COUNTA COUNTBLANK COUNTIF COUNTIFS AGGREGATE XLOOKUP`)
	// placeFunctions ask where a cell is, not what is in it.
	placeFunctions = names(`ROW ROWS COLUMN COLUMNS OFFSET FORMULATEXT CELL SHEET SHEETS ANCHORARRAY SUMIF SUMIFS AVERAGEIF
		AVERAGEIFS MAXIFS MINIFS`)
	// placeOnlyFunctions never look at what is there: they may be of the
	// very cell they are in.
	placeOnlyFunctions = names(`ROW ROWS COLUMN COLUMNS ISREF SHEET ISFORMULA FORMULATEXT`)
	// lookupFunctions give a cell, which may be empty.
	lookupFunctions = names(`INDEX VLOOKUP HLOOKUP LOOKUP XLOOKUP INDIRECT ANCHORARRAY T N`)
	// totalFunctions fail when one of the cells they take has an error.
	totalFunctions = names(`SUM SUMPRODUCT SUMSQ PRODUCT AVERAGE AVERAGEA MIN MINA MAX MAXA MEDIAN STDEV STDEVdotS STDEVdotP STDEVP STDEVA
		STDEVPA VAR VARdotS VARdotP VARP VARA VARPA LARGE SMALL PERCENTILE PERCENTILEdotINC PERCENTILEdotEXC PERCENTRANK
		PERCENTRANKdotINC PERCENTRANKdotEXC QUARTILE QUARTILEdotINC QUARTILEdotEXC GEOMEAN HARMEAN AND OR XOR NPV IRR MIRR XNPV XIRR
		CONCAT TEXTJOIN MODE MODEdotSNGL MODEdotMULT AVEDEV DEVSQ KURT SKEW SKEWdotP TRIMMEAN RANK RANKdotEQ RANKdotAVG CORREL PEARSON
		RSQ SLOPE INTERCEPT STEYX FORECAST FORECASTdotLINEAR COVAR COVARIANCEdotP COVARIANCEdotS SUMXMY2 SUMX2MY2 SUMX2PY2 GCD LCM
		MULTINOMIAL MMULT MDETERM MINVERSE FREQUENCY SERIESSUM`)
	// logicalFunctions take one left out as FALSE, numericFunctions as 0;
	// of what is in ranges these take the numbers alone (asNumbers).
	logicalFunctions = names(`AND OR XOR`)
	numericFunctions = names(`SUM SUMSQ PRODUCT AVERAGE MIN MAX COUNT MEDIAN STDEV STDEVdotS STDEVdotP STDEVP VAR VARdotS VARdotP VARP
		GCD LCM MULTINOMIAL LARGE SMALL PERCENTILE PERCENTILEdotINC PERCENTILEdotEXC PERCENTRANK PERCENTRANKdotINC PERCENTRANKdotEXC
		QUARTILE QUARTILEdotINC QUARTILEdotEXC GEOMEAN HARMEAN MODE MODEdotSNGL AVEDEV DEVSQ KURT SKEW SKEWdotP TRIMMEAN RANK RANKdotEQ
		RANKdotAVG`)
	// flatFunctions of calc.go take each value as an argument.
	flatFunctions = names(`GCD LCM MULTINOMIAL HARMEAN AVEDEV IMSUM IMPRODUCT`)
	// atpFunctions, of the old Analysis ToolPak, take one value for each
	// argument, and many only of an array.
	atpFunctions = names(`ACCRINT ACCRINTM AMORDEGRC AMORLINC BESSELI BESSELJ BESSELK BESSELY COMPLEX COUPDAYBS COUPDAYS COUPDAYSNC COUPNCD
		COUPNUM COUPPCD CUMIPMT CUMPRINC DISC DOLLARDE DOLLARFR DURATION ERF ERFC IMABS IMAGINARY IMARGUMENT IMCONJUGATE IMCOS IMCOSH
		IMCOT IMCSC IMCSCH IMDIV IMEXP IMLN IMLOG10 IMLOG2 IMPOWER IMREAL IMSEC IMSECH IMSIN IMSINH IMSQRT IMSUB IMTAN INTRATE
		MDURATION ODDFPRICE ODDFYIELD ODDLPRICE ODDLYIELD PRICE PRICEDISC PRICEMAT RECEIVED TBILLEQ TBILLPRICE TBILLYIELD YIELD
		YIELDDISC YIELDMAT EUROCONVERT`)
	// textAsZero take the texts of a range as 0.
	textAsZero = names(`AVERAGEA MINA MAXA VARA VARPA STDEVA STDEVPA`)
	// listFunctions take numbers first, then what is asked of them.
	listFunctions = names(`LARGE SMALL PERCENTILE PERCENTILEdotINC PERCENTILEdotEXC PERCENTRANK PERCENTRANKdotINC PERCENTRANKdotEXC
		QUARTILE QUARTILEdotINC QUARTILEdotEXC TRIMMEAN`)
	// addinFunctions, of the old Analysis ToolPak, take no range.
	addinFunctions = names(`YEARFRAC CONVERT SQRTPI DELTA GESTEP HEX2DEC HEX2BIN HEX2OCT DEC2BIN DEC2HEX DEC2OCT BIN2DEC BIN2HEX
		BIN2OCT OCT2BIN OCT2DEC OCT2HEX EDATE EOMONTH WEEKNUM MROUND QUOTIENT RANDBETWEEN FACTDOUBLE ISEVEN ISODD`)
	// scalarFunctions take one value for each argument.
	scalarFunctions = names(`ABS SIGN INT TRUNC ROUND ROUNDUP ROUNDDOWN CEILING FLOOR EVEN ODD MOD SQRT EXP LN LOG LOG10 POWER RADIANS
		DEGREES SIN COS TAN ASIN ACOS ATAN ATAN2 SINH COSH TANH ASINH ACOSH ATANH COT COTH ACOT ACOTH SEC SECH CSC CSCH
		CEILINGdotMATH CEILINGdotPRECISE FLOORdotMATH FLOORdotPRECISE ISOdotCEILING FACT COMBIN COMBINA PERMUT PERMUTATIONA ROMAN
		ARABIC BASE DECIMAL BITAND BITOR BITXOR BITLSHIFT BITRSHIFT NUMBERVALUE LEN LENB LEFT LEFTB RIGHT RIGHTB MID MIDB UPPER LOWER PROPER TRIM
		CLEAN SUBSTITUTE REPLACE REPLACEB REPT FIND FINDB SEARCH SEARCHB EXACT CHAR CODE UNICHAR UNICODE VALUE NUMBERVALUE TEXT FIXED
		DOLLAR CONCATENATE T N DATE DATEVALUE TIME TIMEVALUE YEAR MONTH DAY HOUR MINUTE SECOND WEEKDAY ISOWEEKNUM DAYS DAYS360 DATEDIF
		NOT ISERROR ISERR ISNA ISBLANK ISNUMBER ISTEXT ISNONTEXT ISLOGICAL ERRORdotTYPE NORMdotDIST NORMDIST NORMdotSdotDIST NORMSDIST
		NORMdotINV NORMINV NORMdotSdotINV NORMSINV STANDARDIZE PHI GAUSS PMT PV FV NPER RATE IPMT PPMT EFFECT NOMINAL SLN SYD DDB DB
		RRI PDURATION ADDRESS HYPERLINK BAHTTEXT BETADIST BETAINV BETAdotDIST BETAdotINV BINOMDIST BINOMdotDIST BINOMdotDISTdotRANGE
		BINOMdotINV CHIDIST CHIINV CHISQdotDIST CHISQdotDISTdotRT CHISQdotINV CHISQdotINVdotRT CONFIDENCE CONFIDENCEdotNORM
		CONFIDENCEdotT CRITBINOM DBCS ENCODEURL ERFdotPRECISE ERFCdotPRECISE EXPONDIST EXPONdotDIST FDIST FINV FdotDIST FdotDISTdotRT
		FdotINV FdotINVdotRT FISHER FISHERINV GAMMA GAMMADIST GAMMAINV GAMMALN GAMMALNdotPRECISE GAMMAdotDIST GAMMAdotINV HYPGEOMDIST
		HYPGEOMdotDIST ISPMT LOGINV LOGNORMDIST LOGNORMdotDIST LOGNORMdotINV NEGBINOMDIST NEGBINOMdotDIST POISSON POISSONdotDIST
		TDIST TINV TdotDIST TdotDISTdot2T TdotDISTdotRT TdotINV TdotINVdot2T VDB WEIBULL WEIBULLdotDIST VALUETOTEXT
		YEARFRAC CONVERT SQRTPI DELTA GESTEP HEX2DEC HEX2BIN HEX2OCT DEC2BIN DEC2HEX DEC2OCT BIN2DEC BIN2HEX BIN2OCT OCT2BIN OCT2DEC
		OCT2HEX EDATE EOMONTH WEEKNUM MROUND QUOTIENT RANDBETWEEN FACTDOUBLE ISEVEN ISODD`)
	// criteriaFunctions take ranges, and one value at the places said.
	criteriaFunctions = map[string]func(int) bool{}
)

func init() {
	second, odd := func(i int) bool { return i == 1 }, func(i int) bool { return i%2 == 1 }
	pairs, notSecond := func(i int) bool { return i > 0 && i%2 == 0 }, func(i int) bool { return i != 1 }
	first, places := func(i int) bool { return i == 0 }, func(i int) bool { return i > 0 }
	for name := range listFunctions {
		criteriaFunctions[name] = second
	}
	for _, of := range []struct {
		names string
		at    func(int) bool
	}{
		{"COUNTIF SUMIF AVERAGEIF", second}, {"COUNTIFS", odd}, {"SUMIFS AVERAGEIFS MAXIFS MINIFS", pairs},
		{"VLOOKUP HLOOKUP MATCH", notSecond}, {"RANK RANKdotEQ RANKdotAVG LOOKUP XLOOKUP FORECAST FORECASTdotLINEAR TEXTBEFORE TEXTAFTER", first}, {"INDEX", places},
		{"WORKDAY NETWORKDAYS", func(i int) bool { return i < 2 }},
		{"WORKDAYdotINTL NETWORKDAYSdotINTL", func(i int) bool { return i < 3 }}, {"ZTEST ZdotTEST", places}, {"PROB", func(i int) bool { return i > 1 }},
		{"NPV", first},
	} {
		for name := range names(of.names) {
			criteriaFunctions[name] = of.at
		}
	}
}
