# What differs from Excelize 2.11.0

The names of the API are the same. These results and behaviours are not. "Before" is Excelize 2.11.0; "here" is what Excel answers, as documented and as found in files saved by it.

In the examples, rows 1 to 3 have A = Rossi, Bianchi, rossi; B = 10, 20, 30; C = 2, 3, 4; A4 is the text "12", B4 is TRUE; E = 1, `=1/0`, 3. `{…}` is a formula entered as an array's.

## Results

| Formula | Before | Here |
|---|---|---|
| **Ranges inside a formula** | | |
| `SUMPRODUCT((A1:A3="Rossi")*B1:B3)` | 10 | 40 |
| `SUMPRODUCT(--(B1:B3>15),B1:B3)` | 60 | 50 |
| `SUMPRODUCT(B1:B3*C1:C3)` | 20 | 200 |
| `SUM(IF(B1>5,B1:B3,0))` | 10 | 60 |
| `SUM(LARGE(B1:B3,{1,2}))` | 30 | 50 |
| `NPV(0.1,B1:B3)` | 9.09 | 48.16 |
| `MIN(36,B1/ABS(AVERAGE(C1:C3)))` | error | 3.33 |
| **Conditions** | | |
| `IF(5,"yes","no")` | no | yes |
| `IF(E2,"yes","no")` | no | `#DIV/0!` |
| `AND(B1:B3)` | `#VALUE!` | TRUE |
| `SWITCH("A","a",1,2)` | 2 | 1 |
| **Errors** | | |
| `ROUND(1/0,2)`, `E2+1` | 0, 1 | `#DIV/0!` |
| `SUBTOTAL(9,E1:E3)` | 4 | `#DIV/0!` |
| `SUMIF(A1:A3,"Bianchi",E1:E3)` | 0 | `#DIV/0!` |
| **Logicals and texts in a range** | | |
| `SUM(B1:B4)` | 61 | 60 |
| `MAX(A4,1)` | 12 | 1 |
| `{SMALL(IF(B1:B3>10,B1:B3),1)}` | `#NUM!` | 20 |
| **Criteria** | | |
| `COUNTIF(A1:A4,12)` | 0 | 1 |
| `SUMIF(A1:A3,"Rossi",B1)` | 0 | 40 |
| `COUNTBLANK(B:B)` | 0 | 1048572 |
| **Numbers and texts** | | |
| `"Tot: "&1500000` | Tot: 1.5e+06 | Tot: 1500000 |
| `LEN(1234567)` | 12 | 7 |
| `0.1+0.2=0.3` | FALSE | TRUE |
| `SUM("x",1)` | 1 | `#VALUE!` |
| `=Z9`, an empty cell | empty | 0 |
| `MINVERSE`, `MDETERM` | wrong values, minutes from 12 rows | by elimination |
| `OCT2HEX(9)` | 9 | `#NUM!` |
| **Decimals** | | |
| `ROUNDDOWN(53.08,2)` | 53.07 | 53.08 |
| `ROUND(111867.135,2)` | 111867.13 | 111867.14 |
| `FLOOR(0.7,0.1)` | 0.6 | 0.7 |
| `TEXT(1.005,"0.00")` | 1.00 | 1.01 |
| **Dates** | | |
| `EDATE(DATE(2026,12,29),1)` | 29 January 2026 | 29 January 2027 |
| `TIME(25,0,0)` | 1.0417 | 0.0417 |
| `DATE(26,1,1)` | -684461 | 9498 |
| `"2026-12-29"+1` | `#VALUE!` | 46386 |
| `YEAR` of a date, in a workbook that counts from 1904 | 4 years less | the year |
| **Lookups** | | |
| `LOOKUP(2,1/(A1:A3="Bianchi"),B1:B3)` | `#VALUE!` | 20 |
| `XLOOKUP(25,B1:B3,C1:C3,"no",-1)` | 2 | 3 |
| `VLOOKUP(12,A4:A4,1,0)`, `MATCH(12,A4:A4,0)` | 12, 1 | `#N/A` |
| `VLOOKUP(10,B1:C3,5,0)` | `#N/A` | `#REF!` |
| `SUM(INDEX(B1:B3,{1,3}))` | 10 | 40 |
| `INDIRECT("B1")` | the text shown | the value, and of other sheets and names |
| **Others** | | |
| `TREND(B1:B3,C1:C3,5)` | 10 | 40 |
| `AGGREGATE`, its options | not looked at | as asked |
| `COUNTA` of an error, of a formula's `""` | 0 | 1 |
| `AVERAGEA`, `MINA`, `VARA` of the texts in a range | read as numbers | 0 |
| `TRIM("a   b")` | a   b | a b |
| `SUMPRODUCT(BINOM.DIST(C1:C3,10,0.5,FALSE))`, and 100 other functions of one value | the first value alone | all of them |
| `GCD(B1:B3)`, `HARMEAN(B1:B3)`, `AVEDEV(B1:B3)` | 0, `#N/A`, 10 | 10, 16.36, 6.67 |
| `ISNUMBER(TRUE)` | TRUE | FALSE |
| `CODE("è")`, `UNICODE("€")` | 195, 226 | 232, 8364 |
| `HOUR(0.9999999)`, `SECOND(0.0001)`, `TIME(1.9,0,0)*24` | 23, 8, 1.9 | 0, 9, 1 |
| `PERCENTILE(A1:A3,2)` | `#N/A` | `#NUM!` |
| `MONTH`, `YEAR` of an empty cell | 12, 1899 | 1, 1900 |
| `FIXED(1234.567)` | 1,234.567 | 1,234.57 |
| `"é"<"z"` | FALSE | TRUE |

`SUBTOTAL` passes over the subtotals in its range and the rows a filter hides, of the worksheet or of a table; the rows hidden by hand only as `SUBTOTAL(109,…)`.

## Ranges where one value goes

In a formula not entered as an array's, `=B1:B3+1` is of the cell in the formula's row, as in Excel, and `#VALUE!` when there is none. It was the first cell. `SUMPRODUCT` and the like take ranges whole; `IF` and `IFERROR` inside them do so only in an array formula.

## Tables and names

`Table1`, `Table1[Price]`, `Table1[[#All],[Price]:[Quantity]]`, `Table1[@Price]` and the like are worked out. They were an error. `SetCellFormula` writes `Table1[@Price]` as files have it, `Table1[[#This Row],[Price]]`.

A column whose head gets another text keeps its total, its formula and its filter, and the formulas follow the new name when the file is saved.

## Behaviour

- **A sheet renamed** is renamed in formulas, rules, lists, links, charts and pivot tables too. They kept the old name, and gave `#REF!`.

- **A cell inside an array formula cannot be set alone**: `SetCellValue` and `SetCellFormula` return an error, as Excel does. The array's first cell changes all of it, and the values of the others go. Before, the value was lost.
- **Rows and columns taken out**: a reference to one of them is `#REF!`, as in Excel. `A1+A2` became `A1+A1`.
- **A reference pushed off the sheet** by rows or columns put in is `#REF!`. The whole insertion was an error.
- **`SetSheetName`** returns an error when the sheet is not there, or the name is another sheet's. It did nothing.
- **A sheet deleted** takes its tables, comments, drawings and charts with it, and references to it become `#REF!`.
- **`Save` and `SaveAs`** write a new file and put it in place of the old one when it is whole.
- **A text written over or taken out** is no more in the saved file. It stayed among the shared strings. A pivot table keeps its own copy of the values, as in Excel, until it is refreshed there.
- **`ROWS(A$1:A1)` in A1**, and the like, is a number: where a cell is does not ask what is in it. It was a circular formula.
- **`SetCellRichText`** on a cell with a formula takes its place. The formula stayed.
- **An encrypted file that was changed** is `ErrWorkbookTampered`.
- **Two tables over the same cells** are `ErrTableOverlap`.
- **`GetRows` and `GetCols`** return an error when cells cannot be read. They gave the rows before, or none.
- **Rows and columns inside an array formula** cannot be put in or taken out: an error, as in Excel.
- **A row duplicated** has its formulas go with it: `=A2*$C$1` of row 2 is `=A5*$C$1` in row 5.
- **A shared formula** stays in its other cells when its first one changes. They lost it, and kept the last value.
- **`ANCHORARRAY`** gives the array in its own shape. It was turned on its side.
- **Array formulas** are worked out whole, not rewritten cell by cell.
- **Names** may be constants and formulas, not places alone.
- **A formula that cannot be read** is `#NAME?` with an error. Some were calculated in part.
- **`Recalculate`** and **`CheckFormulas`** are new.

## Bounds

| | Before | Here |
|---|---|---|
| Cells each waiting for the next | none: the program ends | as many as there are, by parts |
| Names and functions one inside the other, in a cell | none: the program ends | 50000, an error |
| Time of one result | none | 10 seconds, an error |
| Cells of a range or an array | none | about a million, an error |
| Functions inside functions | none | 256 (Excel's is 64) |
| Unzipped size of a file | 16 GB | 1 GB, `Options.UnzipSizeLimit` |
| Parts that unzip to over 100 times their size | none | 128 MB in all, `ErrUnzipRatio` |
| Empty cells made to fill the rows | none | 4 million, or 8 for each cell of the sheet |
| Text of all the results | none | 256 MB; past it, unknown |
| Permissions of a file saved | 0777 | 0644 |

The author of a new file is empty; it was "xuri".
