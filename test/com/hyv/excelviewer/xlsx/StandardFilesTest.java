package com.hyv.excelviewer.xlsx;

import java.io.File;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.List;
import java.util.Map;

/**
 * Opens every workbook listed in test-data/standard/expected.tsv (written by make_standard.py) and checks the
 * number of non-empty cells on the sheet, and the first and last value in reading order, against the generator.
 * Run with test.sh; the argument is the test-data/standard folder.
 */
public final class StandardFilesTest {
    static int failures = 0, passes = 0;

    static void check(String name, Object expected, Object actual) {
        boolean ok = expected == null ? actual == null : expected.equals(actual);
        if (ok) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": expected [" + expected + "] got [" + actual + "]");
        }
    }

    /** Checks one cell against the generator: kind n is a number, s is text, - means no cell is expected. */
    static void checkCell(String label, Workbook.Sheet sh, String ref, String kind, String value) {
        if ("-".equals(kind)) return;
        int[] rc = Workbook.refToRowCol(ref);
        Workbook.Cell cell = sh.cell(rc[0], rc[1]);
        if (cell == null) {
            check(label + " " + ref + " exists", "a value", null);
            return;
        }
        if ("n".equals(kind)) {
            double want = Double.parseDouble(value);
            boolean ok = cell.type == Workbook.T_NUM && Math.abs(cell.num - want) <= 1e-9 * Math.max(1, Math.abs(want));
            check(label + " " + ref + " number", value, ok ? value : (cell.type == Workbook.T_NUM ? String.valueOf(cell.num) : "text " + cell.text));
        } else {
            check(label + " " + ref + " text", value, cell.type == Workbook.T_STR ? cell.text : "not text");
        }
    }

    public static void main(String[] args) throws IOException {
        File dir = new File(args[0]);
        List<String> lines = Files.readAllLines(new File(dir, "expected.tsv").toPath(), StandardCharsets.UTF_8);
        Map<String, Workbook> books = new HashMap<>();
        int rows = 0;
        for (String line : lines) {
            if (line.isEmpty() || line.startsWith("#")) continue;
            String[] f = line.split("\t", -1);
            if (f.length != 9) {
                failures++;
                System.out.println("FAIL bad expected line: " + line);
                continue;
            }
            rows++;
            String file = f[0];
            int sheetIndex = Integer.parseInt(f[1]);
            int count = Integer.parseInt(f[2]);
            String label = file + " sheet " + sheetIndex;
            Workbook wb = books.get(file);
            if (wb == null) {
                wb = Workbook.load(Files.readAllBytes(new File(dir, file).toPath()));
                books.put(file, wb);
            }
            check(label + " sheet exists", true, sheetIndex < wb.sheets.size());
            if (sheetIndex >= wb.sheets.size()) continue;
            Workbook.Sheet sh = wb.sheets.get(sheetIndex);

            // Count the non-empty cells.
            List<Workbook.Cell> filled = new ArrayList<>();
            for (Workbook.Cell c : sh.cells.values()) if (c.type != Workbook.T_EMPTY) filled.add(c);
            check(label + " cell count", count, filled.size());

            // First and last in reading order (row, then column) must be the generator's refs and values.
            Workbook.Cell first = null, last = null;
            for (Workbook.Cell c : filled) {
                if (first == null || c.row < first.row || (c.row == first.row && c.col < first.col)) first = c;
                if (last == null || c.row > last.row || (c.row == last.row && c.col > last.col)) last = c;
            }
            if (count == 0) {
                check(label + " no first cell", null, first == null ? null : Workbook.colName(first.col) + (first.row + 1));
            } else {
                check(label + " first ref", f[3], Workbook.colName(first.col) + (first.row + 1));
                check(label + " last ref", f[6], Workbook.colName(last.col) + (last.row + 1));
                checkCell(label + " first", sh, f[3], f[4], f[5]);
                checkCell(label + " last", sh, f[6], f[7], f[8]);
            }
        }
        check("expected rows read", true, rows > 0);
        System.out.println("standard files passed " + passes + ", failed " + failures + " (" + rows + " sheets)");
        if (failures > 0) System.exit(1);
    }
}
