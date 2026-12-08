package com.hyv.excelviewer.xlsx;

/**
 * Host-JVM test for the subscript and superscript looks. A look changes only the shown style: the file's style keeps
 * its own value, a look with no script keeps the file's, and the format painter copies the script along with the font.
 * Run with test.sh.
 */
public final class ScriptLookTest {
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
        Workbook.Style file = new Workbook.Style();
        check("file style has no script", "none", file.script);

        ScreenLooks.Look sub = new ScreenLooks.Look();
        sub.script = "sub";
        check("sub shows on screen", "sub", ScreenLooks.apply(file, sub).script);
        check("file style untouched by sub", "none", file.script);

        ScreenLooks.Look sup = new ScreenLooks.Look();
        sup.script = "super";
        check("super shows on screen", "super", ScreenLooks.apply(file, sup).script);

        check("no look keeps the file's script", "none", ScreenLooks.apply(file, new ScreenLooks.Look()).script);
        check("null look returns the file style", file, ScreenLooks.apply(file, null));

        Workbook.Style copied = file.copy();
        copied.script = "sub";
        check("copy keeps its own script", "sub", copied.copy().script);

        Workbook.Style src = new Workbook.Style();
        src.script = "super";
        ScreenLooks.Look dst = new ScreenLooks.Look();
        ScreenLooks.copyLook(src, dst);
        check("format painter copies the script", "super", dst.script);
        check("format painter result shows it", "super", ScreenLooks.apply(file, dst).script);

        System.out.println("script look passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }
}
