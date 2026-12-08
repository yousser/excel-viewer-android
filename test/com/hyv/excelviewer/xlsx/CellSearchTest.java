package com.hyv.excelviewer.xlsx;

/** Host-JVM tests for the search order, wrap-around, Arabic text and hidden cells. Run with test.sh. */
public final class CellSearchTest {
    static int failures = 0, passes = 0;

    static void check(String name, Object expected, Object actual) {
        boolean ok = expected == null ? actual == null : expected.equals(actual);
        if (ok) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": expected [" + expected + "] got [" + actual + "]");
        }
    }

    static String at(int[] rc) {
        return rc == null ? "none" : rc[0] + "," + rc[1];
    }

    static void text(Workbook.Sheet sh, int r, int c, String s) {
        Workbook.Cell cell = new Workbook.Cell(r, c);
        cell.type = Workbook.T_STR;
        cell.text = s;
        sh.cells.put(Workbook.key(r, c), cell);
    }

    public static void main(String[] args) {
        Workbook wb = new Workbook();
        Workbook.Sheet sh = new Workbook.Sheet();
        sh.name = "Sheet1";
        wb.sheets.add(sh);

        // Empty text finds nothing, and so does a sheet with no match.
        text(sh, 0, 0, "abc");
        check("empty query finds nothing", "none", at(CellSearch.next(wb, sh, 0, 0, "")));
        check("empty query previous finds nothing", "none", at(CellSearch.previous(wb, sh, 0, 0, "")));
        check("no match is null", "none", at(CellSearch.next(wb, sh, 0, 0, "xyz")));
        check("null sheet is null", "none", at(CellSearch.next(wb, null, 0, 0, "a")));

        // Row by row, left to right: a later column in the same row comes before the next row.
        Workbook.Sheet s2 = new Workbook.Sheet();
        s2.name = "S2";
        wb.sheets.add(s2);
        text(s2, 0, 5, "Total");
        text(s2, 1, 0, "total due");
        text(s2, 2, 1, "TOTAL");
        check("next goes left to right then down", "0,5", at(CellSearch.next(wb, s2, 0, 0, "total")));
        check("next from a match goes to the following match", "1,0", at(CellSearch.next(wb, s2, 0, 5, "total")));
        check("next ignores case for Latin", "2,1", at(CellSearch.next(wb, s2, 1, 0, "Total")));

        // Wrap-around: after the last match the search starts again at the first; before the first, at the last.
        check("next wraps to first", "0,5", at(CellSearch.next(wb, s2, 2, 1, "total")));
        check("previous from first goes to last", "2,1", at(CellSearch.previous(wb, s2, 0, 5, "total")));
        check("previous goes to the match before", "1,0", at(CellSearch.previous(wb, s2, 2, 1, "total")));
        check("single match wraps to itself", "1,0", at(CellSearch.next(wb, s2, 1, 0, "due")));

        // Arabic text is matched as typed; a different word that only shares letters does not match.
        Workbook.Sheet ar = new Workbook.Sheet();
        ar.name = "عربي";
        wb.sheets.add(ar);
        text(ar, 0, 0, "مبلغ");
        text(ar, 3, 0, "المبلغ الكلي");
        check("Arabic word found", "3,0", at(CellSearch.next(wb, ar, 0, 0, "المبلغ")));
        check("Arabic word not in a shorter word", "none", at(CellSearch.next(wb, ar, 3, 0, "الكلي الجزئي")));
        check("Arabic partial word found", "3,0", at(CellSearch.next(wb, ar, 0, 0, "الكلي")));

        // A hidden row or column is skipped, both going forward and going back.
        Workbook.Sheet hid = new Workbook.Sheet();
        hid.name = "Hidden";
        wb.sheets.add(hid);
        text(hid, 0, 0, "x");
        text(hid, 1, 0, "x");
        text(hid, 2, 0, "x");
        text(hid, 2, 3, "x");
        hid.hiddenRows.add(1);
        hid.hiddenCols.add(3);
        check("hidden row is skipped going forward", "2,0", at(CellSearch.next(wb, hid, 0, 0, "x")));
        check("hidden column cell is skipped", "0,0", at(CellSearch.next(wb, hid, 2, 0, "x")));
        check("hidden row is skipped going back", "2,0", at(CellSearch.previous(wb, hid, 2, 3, "x")));

        // A number cell is searched by the text it shows.
        Workbook.Sheet num = new Workbook.Sheet();
        num.name = "Numbers";
        wb.sheets.add(num);
        Workbook.Cell n = new Workbook.Cell(4, 2);
        n.type = Workbook.T_NUM;
        n.num = 1250;
        num.cells.put(Workbook.key(4, 2), n);
        check("number cell matched by shown digits", "4,2", at(CellSearch.next(wb, num, 0, 0, "25")));
        check("number cell not matched by other digits", "none", at(CellSearch.next(wb, num, 0, 0, "26")));

        // Arabic letter variants match each other in the search; the text itself is not changed.
        Workbook.Sheet var = new Workbook.Sheet();
        var.name = "Variants";
        wb.sheets.add(var);
        text(var, 0, 0, "إبراهيم");
        text(var, 1, 0, "آمال");
        text(var, 2, 0, "مدرسة");
        text(var, 3, 0, "على");
        text(var, 4, 0, "مستشفى");
        check("hamza below matches alef", "0,0", at(CellSearch.next(wb, var, 4, 0, "ابراهيم")));
        check("madda matches alef", "1,0", at(CellSearch.next(wb, var, 0, 0, "امال")));
        check("alef matches hamza above", "0,0", at(CellSearch.next(wb, var, 4, 0, "أبراهيم")));
        check("alef maksura matches yeh", "4,0", at(CellSearch.next(wb, var, 0, 0, "مستشفي")));
        check("yeh matches alef maksura", "3,0", at(CellSearch.next(wb, var, 0, 0, "علي")));
        check("teh marbuta matches heh", "2,0", at(CellSearch.next(wb, var, 0, 0, "مدرسه")));
        check("heh matches teh marbuta", "2,0", at(CellSearch.next(wb, var, 0, 0, "مدرسة")));
        check("variants do not match other letters", "none", at(CellSearch.next(wb, var, 0, 0, "مدرست")));
        check("stored text unchanged", "إبراهيم", var.cell(0, 0).text);
        check("fold keeps length", 7, CellSearch.foldArabic("إبراهيم").length());

        System.out.println("cell search passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }
}
