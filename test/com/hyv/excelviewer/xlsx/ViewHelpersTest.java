package com.hyv.excelviewer.xlsx;

/** Host-JVM tests for the search helper, the phone view width and the formula line text. Run with test.sh. */
public final class ViewHelpersTest {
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

    static Workbook.Cell text(Workbook.Sheet sh, int r, int c, String s) {
        Workbook.Cell cell = new Workbook.Cell(r, c);
        cell.type = Workbook.T_STR;
        cell.text = s;
        sh.cells.put(Workbook.key(r, c), cell);
        return cell;
    }

    public static void main(String[] args) {
        Workbook wb = new Workbook();
        Workbook.Sheet sh = new Workbook.Sheet();
        sh.name = "Sheet1";
        wb.sheets.add(sh);

        // Matching ignores case and needs the text inside the cell; an empty query matches nothing.
        check("match inside text", true, CellSearch.matches("Total amount", "amount"));
        check("match ignores case", true, CellSearch.matches("Total AMOUNT", "amount"));
        check("match in Arabic", true, CellSearch.matches("المبلغ الكلي", "الكلي"));
        check("no match", false, CellSearch.matches("abc", "xyz"));
        check("empty query matches nothing", false, CellSearch.matches("abc", ""));
        check("null shown text matches nothing", false, CellSearch.matches(null, "a"));

        // No cells or no query: nothing found.
        check("empty sheet finds nothing", null, CellSearch.next(wb, sh, 0, 0, "x"));
        text(sh, 0, 0, "apple");
        check("empty query finds nothing", null, CellSearch.next(wb, sh, 0, 0, ""));
        check("null query finds nothing", null, CellSearch.next(wb, sh, 0, 0, null));

        // Rows are visited in order, then columns. Matches at (1,2), (0,3), (4,0).
        text(sh, 0, 3, "pear one");
        text(sh, 1, 2, "pear two");
        text(sh, 4, 0, "a pear");
        text(sh, 2, 5, "no fruit");
        check("from the top finds the first match", "0,3", at(CellSearch.next(wb, sh, 0, 0, "pear")));
        check("next after first match", "1,2", at(CellSearch.next(wb, sh, 0, 3, "pear")));
        check("next after second match", "4,0", at(CellSearch.next(wb, sh, 1, 2, "pear")));
        check("wraps to the top after the last", "0,3", at(CellSearch.next(wb, sh, 4, 0, "pear")));
        check("match on the same row to the right", "1,2", at(CellSearch.next(wb, sh, 1, 0, "pear")));
        check("start on a later column in row", "4,0", at(CellSearch.next(wb, sh, 1, 3, "pear")));
        check("no match at all", null, CellSearch.next(wb, sh, 0, 0, "grape"));

        // A single match is found again from its own cell (the wrap returns it).
        Workbook.Sheet one = new Workbook.Sheet();
        wb.sheets.add(one);
        text(one, 3, 3, "only");
        check("single match found from itself", "3,3", at(CellSearch.next(wb, one, 3, 3, "only")));

        // Hidden rows and columns are skipped.
        Workbook.Sheet hid = new Workbook.Sheet();
        wb.sheets.add(hid);
        text(hid, 0, 0, "find me");
        text(hid, 1, 0, "find me too");
        hid.hiddenRows.add(0);
        check("hidden row is skipped", "1,0", at(CellSearch.next(wb, hid, 1, 0, "find")));

        // Numbers are searched by the text they show.
        Workbook.Sheet nums = new Workbook.Sheet();
        wb.sheets.add(nums);
        Workbook.Cell n = new Workbook.Cell(2, 1);
        n.type = Workbook.T_NUM;
        n.num = 1234;
        nums.cells.put(Workbook.key(2, 1), n);
        check("number found by shown text", "2,1", at(CellSearch.next(wb, nums, 0, 0, "1234")));

        // Phone view: wide columns are capped, narrow ones and hidden ones are not changed.
        check("phone view off keeps width", 300f, PhoneView.columnWidth(300f, false, 100f));
        check("phone view caps a wide column", 100f, PhoneView.columnWidth(300f, true, 100f));
        check("phone view keeps a narrow column", 60f, PhoneView.columnWidth(60f, true, 100f));
        check("phone view keeps a hidden column at zero", 0f, PhoneView.columnWidth(0f, true, 100f));

        // Formula line: a formula cell shows the formula with an equals sign; other cells show their value.
        Workbook.Cell f = new Workbook.Cell(0, 0);
        f.type = Workbook.T_NUM;
        f.num = 6;
        f.formula = "SUM(A2:A3)";
        check("formula cell shows the formula", "=SUM(A2:A3)", wb.viewText(f));
        Workbook.Cell plain = new Workbook.Cell(0, 1);
        plain.type = Workbook.T_NUM;
        plain.num = 6;
        check("plain number shows its value", "6", wb.viewText(plain));
        check("empty cell shows nothing", "", wb.viewText(null));
        Workbook.Cell word = new Workbook.Cell(0, 2);
        word.type = Workbook.T_STR;
        word.text = "مرحبا";
        check("text cell shows its text", "مرحبا", wb.viewText(word));

        System.out.println("view helpers passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }
}
