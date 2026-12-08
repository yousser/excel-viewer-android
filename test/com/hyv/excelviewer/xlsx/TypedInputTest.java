package com.hyv.excelviewer.xlsx;

import java.nio.file.Files;
import java.nio.file.Paths;

/**
 * Host-JVM tests for typed input: a percent typed into a General cell, Arabic commas and Arabic-Indic digits.
 * Takes the path of sample.xlsx. Run with test.sh.
 */
public final class TypedInputTest {
    static int failures = 0, passes = 0;

    static void check(String name, Object expected, Object actual) {
        boolean ok = expected == null ? actual == null : expected.equals(actual);
        if (ok) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": expected [" + expected + "] got [" + actual + "]");
        }
    }

    static void num(String name, Double expected, String typed) {
        check(name, expected, CellFormat.parseNumber(typed));
    }

    public static void main(String[] args) throws Exception {
        // Arabic-Indic digits, the Arabic decimal comma and the Arabic comma read as numbers, as the context implies.
        num("Arabic-Indic digits", 1250.0, "١٢٥٠");
        num("Arabic decimal comma", 12.5, "١٢٫٥");
        num("Arabic decimal comma ASCII digits", 12.5, "12٫5");
        num("Arabic comma as decimal", 12.5, "12،5");
        num("Arabic comma as thousands", 1234.0, "1،234");
        num("Arabic thousands mark", 1234.0, "١٬٢٣٤");
        num("Arabic comma with two decimals", 3.25, "3،25");
        num("Arabic digits percent", 0.5, "٥٠٪");
        num("Arabic digits with Latin percent", 0.5, "٥٠%");
        num("Arabic comma list stays text", null, "1،2،3");
        num("Latin decimal still works", 12.5, "12.5");
        num("Latin thousands still works", 1234.0, "1,234");

        byte[] data = Files.readAllBytes(Paths.get(args[0]));
        Workbook wb = Workbook.load(data);
        Workbook.Sheet sh = wb.sheets.get(0);
        int r = 300, c = 20;
        check("test cell starts empty", null, sh.cell(r, c));

        // A percent typed into a General cell is stored as the fraction and shown as a percent.
        check("typed 50% accepted", null, wb.setValue(sh, r, c, "50%"));
        check("typed 50% stored as 0.5", 0.5, sh.cell(r, c).num);
        check("typed 50% shows 50%", "50%", wb.displayText(sh.cell(r, c)));
        check("typed 50% edit text is 50%", "50%", wb.editText(sh.cell(r, c)));

        // The percent display survives a save and a reload.
        Workbook re = Workbook.load(wb.toBytes());
        Workbook.Sheet rs = re.sheets.get(0);
        check("saved percent shows 50%", "50%", re.displayText(rs.cell(r, c)));

        // Decimals keep two places; a whole percent does not.
        check("typed 12.5% shows 12.50%", null, wb.setValue(sh, r + 1, c, "12.5%"));
        check("typed 12.5% shows 12.50%", "12.50%", wb.displayText(sh.cell(r + 1, c)));

        // Plain numbers typed into a General cell stay plain.
        check("typed 0.5 stays 0.5", null, wb.setValue(sh, r + 2, c, "0.5"));
        check("typed 0.5 shows 0.5", "0.5", wb.displayText(sh.cell(r + 2, c)));

        // Arabic digits typed into a cell are stored as numbers.
        check("typed Arabic digits accepted", null, wb.setValue(sh, r + 3, c, "١٢٫٥"));
        check("typed Arabic digits stored as 12.5", 12.5, sh.cell(r + 3, c).num);

        System.out.println("typed input passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }
}
