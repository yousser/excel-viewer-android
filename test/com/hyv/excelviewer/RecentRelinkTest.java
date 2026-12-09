package com.hyv.excelviewer;

/** Host-JVM tests for picking a recent file again: same file replaces the entry, another file only opens. Run with test.sh. */
public final class RecentRelinkTest {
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
        // The same name in the same folder is the same file.
        check("same name and folder", RecentRelink.Choice.REPLACE_ENTRY,
                RecentRelink.onPick("نقاط.xlsx", "Download", "نقاط.xlsx", "Download"));

        // A different name is another file, even in the same folder.
        check("other name", RecentRelink.Choice.OPEN_ONLY,
                RecentRelink.onPick("نقاط.xlsx", "Download", "نقاط 2.xlsx", "Download"));
        check("name case differs", RecentRelink.Choice.OPEN_ONLY,
                RecentRelink.onPick("budget.xlsx", "Download", "Budget.xlsx", "Download"));

        // The same name in another folder is another file.
        check("other folder", RecentRelink.Choice.OPEN_ONLY,
                RecentRelink.onPick("report.xlsx", "Download", "report.xlsx", "Documents"));

        // A provider that gives no folder for the pick still matches by name.
        check("pick without folder", RecentRelink.Choice.REPLACE_ENTRY,
                RecentRelink.onPick("report.xlsx", "Download", "report.xlsx", ""));
        check("listed without folder", RecentRelink.Choice.REPLACE_ENTRY,
                RecentRelink.onPick("report.xlsx", "", "report.xlsx", "Documents"));

        // No name on either side never counts as the same file.
        check("empty listed name", RecentRelink.Choice.OPEN_ONLY, RecentRelink.onPick("", "", "", ""));
        check("null names", RecentRelink.Choice.OPEN_ONLY, RecentRelink.onPick(null, null, null, null));
        check("null picked name", RecentRelink.Choice.OPEN_ONLY, RecentRelink.onPick("a.xlsx", "", null, ""));

        // The button and the note are plain Arabic: no Latin letters and no digits.
        check("button not empty", true, !RecentRelink.BUTTON.isEmpty());
        check("button no Latin letters", false, RecentRelink.BUTTON.matches("(?s).*[A-Za-z0-9].*"));
        check("note no Latin letters", false, RecentRelink.OTHER_FILE_NOTE.matches("(?s).*[A-Za-z0-9].*"));

        System.out.println("recent relink passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }
}
