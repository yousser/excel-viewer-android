package com.hyv.excelviewer;

import com.hyv.excelviewer.xlsx.SheetRules;

/**
 * Host-JVM tests for the on-screen column and row resize rules, and for the sheet protection that stops them.
 * Run with test.sh.
 */
public final class ResizeTest {
    static int failures = 0, passes = 0;

    static void ok(String name, boolean cond) {
        if (cond) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name);
        }
    }

    static void near(String name, double expected, double actual) {
        ok(name + " expected " + expected + " got " + actual, Math.abs(expected - actual) < 1e-9);
    }

    static final String OPEN = "<worksheet><sheetData/>";

    public static void main(String[] args) {
        // Limits: at 8 pixels per character the narrowest is 3 characters and the widest is 60.
        near("clamp low", 3, Resize.clamp(1, 8, 255));
        near("clamp high", 60, Resize.clamp(100, 8, 255));
        near("clamp inside", 20, Resize.clamp(20, 8, 255));
        near("clamp respects file max", 30, Resize.clamp(100, 8, 30));
        near("clamp with no scale", 1, Resize.clamp(0, 0, 255));
        ok("min below max", Resize.MIN_PX < Resize.MAX_PX);

        // Drag: the size follows the finger at the ratio it started with.
        near("drag narrower", 5, Resize.dragged(10, 100, 50, 255));
        near("drag wider", 20, Resize.dragged(10, 100, 200, 255));
        near("drag stops at min px", 2.4, Resize.dragged(10, 100, 5, 255));
        near("drag stops at max px", 48, Resize.dragged(10, 100, 10000, 255));
        near("drag stops at file max", 30, Resize.dragged(10, 100, 10000, 30));
        near("drag with no start size", 10, Resize.dragged(10, 0, 50, 255));
        near("drag rows", 25.5, Resize.dragged(15, 20, 34, 409));

        // Menu step: a fixed step, kept inside the limits.
        near("step wider", 10.43, Resize.stepped(8.43, 1, Resize.STEP_CHARS, 255, 10));
        near("step narrower", 2.4, Resize.stepped(3, -1, Resize.STEP_CHARS, 255, 10));
        near("step at file max", 255, Resize.stepped(254.5, 1, Resize.STEP_CHARS, 255, 1));
        near("row step", 21, Resize.stepped(15, 1, Resize.STEP_POINTS, 409, 1.3333));

        // Touch zone: at least 48 dp across, so 24 dp on each side of the border.
        for (float density : new float[]{1f, 1.5f, 2f, 2.625f, 3f}) {
            int half = Resize.halfTouchPx(density);
            ok("touch zone at " + density + " is at least 48 dp", 2 * half >= 48 * density - 1);
        }
        ok("touch hits border", Resize.nearBorder(100, 100, 24));
        ok("touch inside zone", Resize.nearBorder(120, 100, 24));
        ok("touch outside zone", !Resize.nearBorder(125, 100, 24));
        ok("minimum zone is not a tap", !Resize.dragStarted(5, 8));
        ok("drag right starts", Resize.dragStarted(9, 8));
        ok("drag left starts", Resize.dragStarted(-9, 8));

        // Protection: the file format locks widths and heights when the attribute is missing.
        String locked = OPEN.replace("<sheetData/>", "<sheetData/><sheetProtection sheet=\"1\" objects=\"1\" scenarios=\"1\"/>");
        ok("missing attribute locks widths", SheetRules.locksSize(locked, false));
        ok("missing attribute locks heights", SheetRules.locksSize(locked, true));
        String free = OPEN.replace("<sheetData/>", "<sheetData/><sheetProtection sheet=\"1\" formatColumns=\"0\" formatRows=\"false\"/>");
        ok("formatColumns 0 frees widths", !SheetRules.locksSize(free, false));
        ok("formatRows false frees heights", !SheetRules.locksSize(free, true));
        String onlyRows = OPEN.replace("<sheetData/>", "<sheetData/><sheetProtection sheet=\"1\" formatColumns=\"0\"/>");
        ok("widths free but heights locked", !SheetRules.locksSize(onlyRows, false) && SheetRules.locksSize(onlyRows, true));
        ok("no protection frees both", !SheetRules.locksSize(OPEN, false) && !SheetRules.locksSize(OPEN, true));
        ok("sheet off frees both", !SheetRules.locksSize(
                OPEN.replace("<sheetData/>", "<sheetData/><sheetProtection sheet=\"0\"/>"), false));
        ok("null xml frees both", !SheetRules.locksSize(null, true));

        System.out.println("ResizeTest: " + passes + " passed, " + failures + " failed");
        if (failures > 0) System.exit(1);
    }
}
