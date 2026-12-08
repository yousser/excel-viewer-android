package com.hyv.excelviewer;

/** Host-JVM tests for the grey diagnostic line: the app version comes first, then the size and the rows and columns. Run with test.sh. */
public final class ViewInfoTest {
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
        // The version name from the build is shown first, as the member reads it on the phone.
        check("version shown first", "الإصدار 0054 · الشاشة: 1080 × 2000 · الصفوف: 40 · الأعمدة: 12",
                ViewInfo.line("0054", 1080, 2000, 40, 12));
        // No sheet yet: the grid has nothing drawn, so the line shows zeros and never a blank text.
        check("no sheet shows zero rows", "الإصدار 0054 · الشاشة: 0 × 0 · الصفوف: 0 · الأعمدة: 0",
                ViewInfo.line("0054", 0, 0, 0, 0));
        // The version is only text: the line always starts with the same label, whatever the version.
        check("label starts the line", true, ViewInfo.line("0055", 10, 10, 1, 1).startsWith("الإصدار 0055 "));
        check("version is not added twice", 1, countOf(ViewInfo.line("0054", 10, 10, 1, 1), "الإصدار"));

        System.out.println("view info passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }

    private static int countOf(String text, String part) {
        int n = 0, at = 0;
        while ((at = text.indexOf(part, at)) >= 0) {
            n++;
            at += part.length();
        }
        return n;
    }
}
