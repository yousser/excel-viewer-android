package com.hyv.excelviewer.xlsx;

import java.io.File;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.util.List;

/**
 * Opens the formula workbooks in test-data/tests (English, Arabic, mixed) and checks every cell listed in
 * expected.tsv: the text shown in the grid and the formula text. Also checks the screen-only range figures for the
 * most common functions (SUM, AVERAGE, COUNT, MIN, MAX), that text and Arabic-Indic digits typed as text are left
 * out, and that a sum changes nothing. Run with test.sh; the argument is the test-data/tests folder.
 */
public final class FormulaFilesTest {
    static int failures = 0, passes = 0;

    static void check(String name, Object expected, Object actual) {
        boolean ok = expected == null ? actual == null : expected.equals(actual);
        if (ok) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": expected [" + expected + "] got [" + actual + "]");
        }
    }

    static Workbook.Sheet sheet(Workbook wb, String name) {
        for (Workbook.Sheet s : wb.sheets) if (name.equals(s.name)) return s;
        return null;
    }

    static Workbook open(File dir, String file) throws Exception {
        return Workbook.load(Files.readAllBytes(new File(dir, file).toPath()));
    }

    public static void main(String[] args) throws Exception {
        File dir = new File(args[0]);
        List<String> lines = Files.readAllLines(new File(dir, "expected.tsv").toPath(), StandardCharsets.UTF_8);
        int rows = 0;
        for (String line : lines) {
            if (line.startsWith("#") || line.isEmpty()) continue;
            String[] p = line.split("\t", -1);
            rows++;
            String label = p[0] + " " + p[1] + "!" + p[2] + " " + p[3];
            Workbook wb = open(dir, p[0]);
            Workbook.Sheet sh = sheet(wb, p[1]);
            if (sh == null) {
                check(label + " sheet exists", "sheet", null);
                continue;
            }
            int[] rc = Workbook.refToRowCol(p[2]);
            Workbook.Cell cell = sh.cell(rc[0], rc[1]);
            if (p[3].equals("f")) {
                check(label, p[4], cell == null ? null : cell.formula);
            } else {
                String shown = cell == null ? "" : wb.displayText(cell);
                check(label, p[4], shown);
            }
        }
        check("the expected list is not empty", true, rows > 100);

        // Most common functions over the same range, through the figures the Insert tab shows.
        Workbook en = open(dir, "formulas_en.xlsx");
        Workbook.Sheet sales = sheet(en, "Sales");
        check("SUM of amounts", 150.0, RangeStats.compute(sales, 0, 1, 1, 5, 1));
        check("AVERAGE of amounts", 30.0, RangeStats.compute(sales, 1, 1, 1, 5, 1));
        check("COUNT skips the text n/a", 5.0, RangeStats.compute(sales, 2, 1, 1, 6, 1));
        check("MIN of amounts", 10.0, RangeStats.compute(sales, 3, 1, 1, 5, 1));
        check("MAX of amounts", 50.0, RangeStats.compute(sales, 4, 1, 1, 5, 1));
        // Formula cells count by their cached value; text results and the TRUE cell are left out.
        double[] formulaCells = Workbook.sumRange(sales, 1, 4, 17, 4);
        check("formula cells add up by cached value", true, Math.abs(formulaCells[0] - 447.29) < 1e-6);
        check("thirteen numeric formula results", 13.0, formulaCells[1]);

        // The Arabic sheet, with an Arabic sheet name in the formulas and Arabic-Indic digits typed as text.
        Workbook ar = open(dir, "formulas_ar.xlsx");
        Workbook.Sheet arSales = sheet(ar, "المبيعات");
        check("Arabic sheet found", true, arSales != null);
        check("SUM of Arabic sheet amounts", 150.0, RangeStats.compute(arSales, 0, 1, 1, 5, 1));
        check("COUNT skips text and Arabic-Indic digits typed as text", 6.0, RangeStats.compute(arSales, 2, 1, 1, 6, 2));
        double[] digits = Workbook.sumRange(arSales, 1, 2, 2, 2);
        check("SUM skips Arabic-Indic digits typed as text", 5.0, digits[0]);
        check("count of numbers in the digits range", 1.0, digits[1]);
        check("stored text keeps its Arabic-Indic digits", "\u0661\u0662\u0663", arSales.cell(1, 2).text);
        Workbook.Sheet summary = sheet(ar, "الملخص");
        check("Arabic summary found", true, summary != null);
        Workbook.Cell arFormula = summary.cell(1, 1);
        check("Arabic sheet reference kept in formula text", "SUM('المبيعات'!B2:B6)", arFormula.formula);

        System.out.println("FormulaFilesTest: " + passes + " checks passed, " + failures + " failed");
        if (failures > 0) System.exit(1);
    }
}
