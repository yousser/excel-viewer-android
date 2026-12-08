package com.hyv.excelviewer;

/** Host-JVM tests for the redraw rule: every change that can alter the grid asks for a new pass. Run with test.sh. */
public final class RedrawRuleTest {
    static int failures = 0, passes = 0;

    static void check(String name, Object expected, Object actual) {
        boolean ok = expected == null ? actual == null : expected.equals(actual);
        if (ok) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": expected [" + expected + "] got [" + actual + "]");
        }
    }

    public static void main(String[] args) {
        // A mode change, in either direction, must draw the grid again: the grid never keeps the picture of the old mode.
        check("switching to edit redraws", true, RedrawRule.mustRedraw(RedrawRule.Trigger.MODE_CHANGED));
        check("sheet shown or loaded redraws", true, RedrawRule.mustRedraw(RedrawRule.Trigger.SHEET_LOADED));
        check("screen shown with a file redraws", true, RedrawRule.mustRedraw(RedrawRule.Trigger.SCREEN_SHOWN));
        check("size change redraws", true, RedrawRule.mustRedraw(RedrawRule.Trigger.SIZE_CHANGED));
        check("selection change redraws", true, RedrawRule.mustRedraw(RedrawRule.Trigger.SELECTION_CHANGED));
        check("no change asks for nothing", false, RedrawRule.mustRedraw(RedrawRule.Trigger.NONE));

        // The mode rule and the redraw rule together: the first view after a file opens is drawn, and so is the
        // view after leaving edit mode, which is where the blank grid was reported.
        ViewMode m = new ViewMode();
        m.reset();
        check("file opened in view mode is drawn", true, RedrawRule.mustRedraw(RedrawRule.Trigger.SCREEN_SHOWN));
        m.startEdit();
        check("entering edit mode is drawn", true, RedrawRule.mustRedraw(RedrawRule.Trigger.MODE_CHANGED));
        m.stopEdit();
        check("leaving edit mode back to view is drawn", true, RedrawRule.mustRedraw(RedrawRule.Trigger.MODE_CHANGED));
        check("back in view mode", false, m.isEditing());

        System.out.println("redraw rule passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }
}
