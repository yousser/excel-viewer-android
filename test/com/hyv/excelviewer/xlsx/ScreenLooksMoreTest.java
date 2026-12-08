package com.hyv.excelviewer.xlsx;

/**
 * Host-JVM tests for the screen-only look: alignment, fill, wrap, clear, vertical align, the format painter,
 * indent, the range limit, sheets kept apart, and the go-to cell parsing. The file itself is never changed here.
 * Run with test.sh.
 */
public final class ScreenLooksMoreTest {
    static int failures = 0, passes = 0;

    static void check(String name, Object expected, Object actual) {
        boolean ok = expected == null ? actual == null : expected.equals(actual);
        if (ok) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": expected [" + expected + "] got [" + actual + "]");
        }
    }

    static Workbook.Style plain() {
        return new Workbook.Style();
    }

    public static void main(String[] args) {
        // Alignment: the screen shows the change, the file's style stays as it was.
        ScreenLooks looks = new ScreenLooks();
        Workbook.Style base = plain();
        looks.setRange(0, 1, 1, 1, 1, l -> l.halign = "center");
        Workbook.Style shown = ScreenLooks.apply(base, looks.get(0, 1, 1));
        check("alignment shown", "center", shown.halign);
        check("alignment file unchanged", "general", base.halign);

        // Fill and wrap.
        looks.setRange(0, 2, 2, 2, 2, l -> { l.fillColor = 0xFFFFF176; l.wrap = true; });
        Workbook.Style filled = ScreenLooks.apply(base, looks.get(0, 2, 2));
        check("fill shown", 0xFFFFF176, filled.fillColor);
        check("wrap shown", true, filled.wrap);
        check("fill file unchanged", 0, base.fillColor);
        check("wrap file unchanged", false, base.wrap);

        // Vertical align.
        looks.setRange(0, 3, 3, 3, 3, l -> l.valign = "center");
        check("vertical align shown", "center", ScreenLooks.apply(base, looks.get(0, 3, 3)).valign);
        check("vertical align file unchanged", "bottom", base.valign);

        // Indent: shown on the cell, file's indent kept.
        Workbook.Style indented = plain();
        indented.indent = 2;
        looks.setRange(0, 4, 4, 4, 4, l -> l.indent = 5);
        check("indent shown", 5, ScreenLooks.apply(indented, looks.get(0, 4, 4)).indent);
        check("indent file unchanged", 2, indented.indent);
        check("indent copied with Style.copy", 2, indented.copy().indent);
        looks.setRange(0, 5, 5, 5, 5, l -> l.indent = 0);
        check("indent zero shown", 0, ScreenLooks.apply(indented, looks.get(0, 5, 5)).indent);

        // Clear: one range drops its changes, the rest stay.
        check("clear range ok", true, looks.clearRange(0, 1, 1, 1, 1));
        check("cleared cell has no look", null, looks.get(0, 1, 1));
        check("cleared cell shows file", "general", ScreenLooks.apply(base, looks.get(0, 1, 1)).halign);
        check("other cell kept", 0xFFFFF176, ScreenLooks.apply(base, looks.get(0, 2, 2)).fillColor);

        // Format painter: a copied look applies the source's display format to the target cell.
        Workbook.Style src = plain();
        src.bold = true;
        src.fillColor = 0xFF90CAF9;
        src.halign = "right";
        src.valign = "top";
        src.wrap = true;
        src.indent = 3;
        src.fontSize = 14f;
        ScreenLooks.Look target = new ScreenLooks.Look();
        ScreenLooks.copyLook(src, target);
        Workbook.Style painted = ScreenLooks.apply(plain(), target);
        check("painter bold", true, painted.bold);
        check("painter fill", 0xFF90CAF9, painted.fillColor);
        check("painter align", "right", painted.halign);
        check("painter valign", "top", painted.valign);
        check("painter wrap", true, painted.wrap);
        check("painter indent", 3, painted.indent);
        check("painter font size", 14f, painted.fontSize);

        // Range limit: a too big range is refused and changes nothing.
        ScreenLooks big = new ScreenLooks();
        check("range too big refused", false, big.setRange(0, 0, 0, 299, 299, l -> l.bold = true));
        check("refused range left no looks", null, big.get(0, 0, 0));

        // Sheets are kept apart.
        ScreenLooks two = new ScreenLooks();
        two.setRange(1, 0, 0, 0, 0, l -> l.fillColor = 0xFFA5D6A7);
        check("other sheet untouched", null, two.get(0, 0, 0));
        check("own sheet has look", 0xFFA5D6A7, two.get(1, 0, 0).fillColor);

        // Clear everything.
        two.clear();
        check("clear all", null, two.get(1, 0, 0));

        // Go-to parsing: cell references, with dollar signs and lower case, and Arabic digits.
        check("goto B3", "2,1", rc(Workbook.refToRowCol("B3")));
        check("goto lower case", "2,1", rc(Workbook.refToRowCol("b3")));
        check("goto absolute", "9,2", rc(Workbook.refToRowCol("$C$10")));
        check("goto two letters", "0,26", rc(Workbook.refToRowCol("AA1")));
        check("goto no row", null, rc(Workbook.refToRowCol("AB")));
        check("goto no column", null, rc(Workbook.refToRowCol("12")));
        check("goto junk", null, rc(Workbook.refToRowCol("hello world")));
        check("goto arabic digits", "2,1", rc(Workbook.refToRowCol(CellFormat.westernDigits("B٣"))));

        System.out.println("ScreenLooksMoreTest: passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }

    static String rc(int[] v) {
        return v == null ? null : v[0] + "," + v[1];
    }
}
