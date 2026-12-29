# go-spreadsheets: Excel files read, written and calculated in Go
### an AGILira library

go-spreadsheets opens, changes, calculates and saves Excel files (`.xlsx`, `.xlsm`, `.xltx`, `.xltm`, `.xlam`) in pure Go: no Excel, no LibreOffice, no cgo. It is made for programs that change the files of people they do not know: a number that cannot be right is an error, never a guess, and a file cannot end the program.

It began as [Excelize](https://github.com/xuri/excelize) 2.11.0 by Ri Xu and its contributors, whose work on the format it keeps whole. The way formulas are calculated is new, and **its results are not always Excelize's**: see [what differs](./docs/differences.md). It is not affiliated with Excelize, nor endorsed by its authors.

[![CI](https://github.com/agilira/go-spreadsheets/actions/workflows/ci.yml/badge.svg)](https://github.com/agilira/go-spreadsheets/actions/workflows/ci.yml)
[![Security](https://img.shields.io/badge/Security-gosec-brightgreen)](https://github.com/agilira/go-spreadsheets/actions/workflows/ci.yml)
[![pkg.go.dev](https://pkg.go.dev/badge/github.com/agilira/go-spreadsheets.svg)](https://pkg.go.dev/github.com/agilira/go-spreadsheets)

## Live Demo

<div align="center">

A price list changed, its results written with it, and formulas made to end the program ([examples/pricelist](examples/pricelist)):

<img src="assets/demo.gif" alt="go-spreadsheets demo: a price list made, a price changed and the totals with it, the results checked, two hostile formulas answered" width="100%">

</div>

**[Features](#features) • [Quick Start](#quick-start) • [Formulas](#formulas) • [Security](#security) • [What it does not do](#what-it-does-not-do) • [Testing](#testing) • [Documentation](#documentation)**

## Features
- Cells, styles, charts, pictures, pivot tables, data validation, conditional formats, comments, defined names: read and written
- `Recalculate` writes the result of every formula in the file, so that viewers, phones and scripts read the right numbers
- `CheckFormulas` compares the results in a file with those worked out here, before you touch it
- What cannot be calculated is said, cell by cell, and left as it was
- Array formulas, ranges inside formulas, implicit intersection, 15 digits: as Excel
- Bounds on depth, size and time: no formula ends the program

## Quick Start

### Installation

```sh
go get github.com/agilira/go-spreadsheets
```

### Change a file, and its results with it
```go
import "github.com/agilira/go-spreadsheets"

f, err := spreadsheets.OpenFile("prices.xlsx")
if err != nil {
    return err
}
defer f.Close()

// are the numbers in the file those we would get?
issues, err := f.CheckFormulas(ctx)
if err != nil {
    return err
}
if len(issues) > 0 {
    return fmt.Errorf("%s!%s cannot be trusted here", issues[0].Sheet, issues[0].Cell)
}

if err := f.SetCellValue("Sheet1", "B2", 12.5); err != nil {
    return err
}

// the results that need B2, written in the file
if _, err := f.Recalculate(ctx); err != nil {
    return err
}
return f.Save()
```

The rest of the API is Excelize's, with its names: `NewFile`, `SetSheetRow`, `SetCellStyle`, `AddChart`, `StreamWriter`. Code written for it needs the import path and the package name changed.

## Formulas

`CalcCellValue` gives the result of one cell and changes nothing. `Recalculate` does it for the workbook and writes the results. Both know over 450 functions.

| Formula | Excelize 2.11.0 | Here, and in Excel |
|---|---|---|
| `SUMPRODUCT((A1:A3="Rossi")*B1:B3)` | the first row alone | all the rows |
| `NPV(0.1,B1:B3)` | the first value alone | all the values |
| `IF(5,"yes","no")` | no | yes |
| `ROUND(1/0,2)` | 0 | `#DIV/0!` |
| `"Total: "&1500000` | Total: 1.5e+06 | Total: 1500000 |
| `0.1+0.2=0.3` | FALSE | TRUE |

The others are in [what differs](./docs/differences.md).

## Security

A file is not to be trusted. A formula that asks for itself, cells each waiting for the next, a name made of names, an array of a billion cells, a text without end: each is an error of its cell, within bounds of time and memory. `Recalculate` and `CheckFormulas` take a `context.Context` that bounds the whole workbook.

- The advisories published for Excelize up to 2026-12-29 that apply to 2.11.0, `ANCHORARRAY` (CVE-2026-107216) among them, are covered
- A file unzips to 1 GB at most, unless `Options.UnzipSizeLimit` says more (it was 16 GB)
- gosec and govulncheck stop the CI when they find something

To report a vulnerability: [SECURITY.md](./SECURITY.md).

## What it does not do

It says so, in the issues it returns, for: references to a table's columns (`Table1[Price]`), a whole table by its name, ranges met by a space (`A1:B2 B2:C3`), `LET`, `LAMBDA`, `FILTER`, `OFFSET`, other files, and macros, which are kept but not run. Nor does it guess: a date or a number written as a text that each country reads its own way (`29/12/2026`, `1,000`) is left unknown, `2026-12-29` is not. What-if tables, and array formulas that would now spread over more cells or fewer, are left to Excel.

## Compatibility and Support

go-spreadsheets is designed for Go 1.25+ environments. The API may change until v1.0.0.

## Testing

```sh
make test    # the whole suite, about a minute
make fuzz    # formulas nobody would write
make check   # format, vet, linters, security, tests
```

The results are compared with those Excel left in files it saved. A formula that answers otherwise than Excel is the bug we care most about: [tell us](./CONTRIBUTING.md).

## Documentation

- **[What differs from Excelize](./docs/differences.md)** - Every result and behaviour that changed
- **[Changelog](./changelog/)** - Release by release
- **[API Reference](https://pkg.go.dev/github.com/agilira/go-spreadsheets)** - pkg.go.dev

## License

[BSD 3-Clause](./LICENSE.md), as Excelize: copyright of the Excelize authors for what comes from it, of AGILira for the rest.

---

go-spreadsheets • an AGILira library
