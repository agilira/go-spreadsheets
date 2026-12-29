// pricelist: a price list made, changed, checked and recalculated; and a
// file made to stop the program, refused.
//
//	pricelist new       make list.xlsx
//	pricelist show      its cells, as a viewer reads them
//	pricelist set B2 12 change a cell, and the results that need it
//	pricelist check     are the results in the file right?
//	pricelist hostile   a formula that asks for itself
//
// Copyright (c) 2026 AGILira - A. Giordano
// SPDX-License-Identifier: BSD-3-Clause
package main

import (
	"context"
	"fmt"
	"os"
	"strconv"
	"time"

	"github.com/agilira/go-spreadsheets"
)

const (
	file  = "list.xlsx"
	sheet = "Sheet1"
)

func main() {
	if err := run(os.Args[1:]); err != nil {
		fmt.Fprintln(os.Stderr, "error:", err)
		os.Exit(1)
	}
}

func run(args []string) error {
	if len(args) == 0 {
		return fmt.Errorf("new, show, set, check or hostile")
	}
	switch {
	case args[0] == "new":
		return create()
	case args[0] == "hostile":
		return hostile()
	case args[0] == "set" && len(args) != 3:
		return fmt.Errorf("set needs a cell and a number")
	}
	f, err := spreadsheets.OpenFile(file)
	if err != nil {
		return err
	}
	defer func() { _ = f.Close() }()
	switch args[0] {
	case "show":
		return show(f)
	case "set":
		return set(f, args[1], args[2])
	case "check":
		return check(f)
	}
	return fmt.Errorf("unknown command %s", args[0])
}

func create() error {
	f := spreadsheets.NewFile()
	defer func() { _ = f.Close() }()
	for i, row := range [][]any{
		{"Product", "Price", "Pieces", "Total"},
		{"Croissant", 1.5, 200}, {"Cannolo", 2.2, 150}, {"Sacher slice", 3.8, 40},
		{"All"}, {"Over 2 euros"},
	} {
		if err := f.SetSheetRow(sheet, "A"+strconv.Itoa(i+1), &row); err != nil {
			return err
		}
	}
	for cell, formula := range map[string]string{
		"D2": "B2*C2", "D3": "B3*C3", "D4": "B4*C4", "D5": "SUM(D2:D4)", "D6": "SUMPRODUCT((B2:B4>2)*D2:D4)",
	} {
		if err := f.SetCellFormula(sheet, cell, formula); err != nil {
			return err
		}
	}
	return save(f)
}

func set(f *spreadsheets.File, cell, value string) error {
	n, err := strconv.ParseFloat(value, 64)
	if err != nil {
		return err
	}
	if err = f.SetCellValue(sheet, cell, n); err != nil {
		return err
	}
	return save(f)
}

// save writes the file with the results as they are now.
func save(f *spreadsheets.File) error {
	ctx, stop := context.WithTimeout(context.Background(), 30*time.Second)
	defer stop()
	issues, err := f.Recalculate(ctx)
	if err != nil {
		return err
	}
	for _, issue := range issues {
		fmt.Printf("%s: %v\n", issue.Cell, issue.Err)
	}
	return f.SaveAs(file)
}

func show(f *spreadsheets.File) error {
	rows, err := f.GetRows(sheet)
	if err != nil {
		return err
	}
	for _, row := range rows {
		row = append(row, "", "", "")
		fmt.Printf("%-14s %6s %7s %7s\n", row[0], row[1], row[2], row[3])
	}
	return nil
}

func check(f *spreadsheets.File) error {
	issues, err := f.CheckFormulas(context.Background())
	if err != nil {
		return err
	}
	for _, issue := range issues {
		fmt.Printf("%s =%s: the file says %s, it is %s\n", issue.Cell, issue.Formula, issue.Stored, issue.Calculated)
	}
	fmt.Printf("%d results to look at\n", len(issues))
	return nil
}

func hostile() error {
	f, array, ref := spreadsheets.NewFile(), spreadsheets.STCellFormulaTypeArray, "A1:A2"
	defer func() { _ = f.Close() }()
	if err := f.SetCellFormula(sheet, "A1", "_xlfn.ANCHORARRAY(A1)", spreadsheets.FormulaOpts{Type: &array, Ref: &ref}); err != nil {
		return err
	}
	if err := f.SetCellFormula(sheet, "B1", `REPT("x",1E12)`); err != nil {
		return err
	}
	for _, cell := range []string{"A1", "B1"} {
		result, err := f.CalcCellValue(sheet, cell)
		fmt.Printf("%s: %q %v\n", cell, result, err)
	}
	fmt.Println("still running")
	return nil
}
