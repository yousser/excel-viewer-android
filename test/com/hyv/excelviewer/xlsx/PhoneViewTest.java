package com.hyv.excelviewer.xlsx;

/** Host-JVM tests for the phone view rules: narrower columns and a larger font, on the screen only. Run with test.sh. */
public final class PhoneViewTest {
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
        // Phone view caps a wide column; a narrow column keeps its width.
        check("phone view caps a wide column", 80f, PhoneView.columnWidth(300f, true, 80f));
        check("phone view keeps a narrow column", 50f, PhoneView.columnWidth(50f, true, 80f));
        // Phone view off: every column keeps its file width.
        check("phone view off keeps the wide column", 300f, PhoneView.columnWidth(300f, false, 80f));
        // A hidden column stays hidden (0 px) in both modes.
        check("hidden column stays 0 in phone view", 0f, PhoneView.columnWidth(0f, true, 80f));
        check("hidden column stays 0 normally", 0f, PhoneView.columnWidth(0f, false, 80f));
        // The font is larger in phone view and normal otherwise.
        check("phone view font is larger", true, PhoneView.fontScale(true) > 1f);
        check("normal font is unchanged", 1f, PhoneView.fontScale(false));
        check("phone font scale is the constant", PhoneView.FONT_SCALE, PhoneView.fontScale(true));

        System.out.println("phone view passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }
}
