package com.hyv.excelviewer.xlsx;

import java.nio.file.Files;
import java.nio.file.Paths;

/**
 * Host-JVM tests for the view tools: decimal places, border modes, wrap, merge and unmerge, and that the changes
 * survive a save and a reload. Takes the path of sample.xlsx. Run with test.sh.
 */
public final class StyleEditTest {
    static int failures = 0, passes = 0;

    static void check(String name, Object expected, Object actual) {
        boolean ok = expected == null ? actual == null : expected.equals(actual);
        if (ok) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": expected [" + expected + "] got [" + actual + "]");
        }
    }

    public static void main(String[] args) throws Exception {
        check("decimal: General plus", "0.0", Workbook.withDecimal("General", true));
        check("decimal: General minus", null, Workbook.withDecimal("General", false));
        check("decimal: 0.00 minus", "0.0", Workbook.withDecimal("0.00", false));
        check("decimal: 0.0 minus", "0", Workbook.withDecimal("0.0", false));
        check("decimal: 0.0 plus", "0.00", Workbook.withDecimal("0.0", true));
        check("decimal: #,##0 plus", "#,##0.0", Workbook.withDecimal("#,##0", true));
        check("decimal: #,##0 minus", null, Workbook.withDecimal("#,##0", false));
        check("decimal: 0% plus", "0.0%", Workbook.withDecimal("0%", true));
        check("decimal: 0.00% minus", "0.0%", Workbook.withDecimal("0.00%", false));
        check("decimal: currency plus", "$#,##0.000", Workbook.withDecimal("$#,##0.00", true));
        check("decimal: date refused", null, Workbook.withDecimal("dd/mm/yyyy", true));
        check("decimal: text refused", null, Workbook.withDecimal("@", true));
        check("decimal: section kept", "0.00;-0.0", Workbook.withDecimal("0.0;-0.0", true));

        check("border: outline corner", 5, Workbook.borderBits(0, 0, 0, 0, 0, 1, 1, Workbook.BorderMode.OUTLINE));
        check("border: outline inside", 0, Workbook.borderBits(0, 1, 1, 0, 0, 2, 2, Workbook.BorderMode.OUTLINE));
        check("border: all", 15, Workbook.borderBits(2, 1, 1, 0, 0, 2, 2, Workbook.BorderMode.ALL));
        check("border: none", 0, Workbook.borderBits(15, 1, 1, 0, 0, 2, 2, Workbook.BorderMode.NONE));
        check("border: top edge only", 4, Workbook.borderBits(0, 0, 1, 0, 0, 2, 2, Workbook.BorderMode.TOP));
        check("border: top edge skipped", 0, Workbook.borderBits(0, 1, 1, 0, 0, 2, 2, Workbook.BorderMode.TOP));

        byte[] data = Files.readAllBytes(Paths.get(args[0]));
        Workbook wb = Workbook.load(data);
        Workbook.Sheet sh = wb.sheets.get(0);
        // Far from the sample's data, so the merge is not refused by content.
        int r = 300, c = 20;
        check("border on range", true, wb.setBorders(sh, r, c, r + 1, c + 1, Workbook.BorderMode.ALL));
        check("number format on range", true, wb.setNumberFormat(sh, r, c, r + 1, c + 1, "#,##0.00"));
        check("decimal plus on range", true, wb.changeDecimals(sh, r, c, r, c, true));
        check("wrap on range", true, wb.setWrap(sh, r, c, r, c, true));
        check("merge range", true, wb.mergeRange(sh, r, c, r, c + 2));
        check("merge overlap refused", false, wb.mergeRange(sh, r, c + 1, r + 1, c + 3));
        check("merge single cell refused", false, wb.mergeRange(sh, r + 5, c, r + 5, c));

        byte[] saved = wb.toBytes();
        Workbook back = Workbook.load(saved);
        Workbook.Sheet sb = back.sheets.get(0);
        Workbook.Style corner = back.styleAt(sb, r + 1, c + 1);
        check("saved borders", 15, corner.borders);
        Workbook.Style first = back.styleAt(sb, r, c);
        check("saved number format", "#,##0.000", first.numFmtCode);
        check("saved wrap", true, first.wrap);
        int[] m = Workbook.mergeAt(sb, r, c + 2);
        check("saved merge", true, m != null && m[0] == r && m[1] == c && m[3] == c + 2);
        check("unmerge", true, back.unmergeAt(sb, r, c + 1));
        check("unmerge gone", null, Workbook.mergeAt(sb, r, c));

        System.out.println("StyleEditTest: " + passes + " passed, " + failures + " failed");
        if (failures > 0) System.exit(1);
    }
}
