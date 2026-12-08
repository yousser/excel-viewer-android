package com.hyv.excelviewer;

/** Host-JVM checks for the shared copy's name, its MIME type, and the plain-name rule. Run with test.sh. */
public final class ShareFileTest {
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
        // The name keeps the opened file's name and its .xlsx ending.
        check("share name keeps name", "Budget.xlsx", ShareFile.shareName("Budget.xlsx"));
        check("share name keeps Arabic name", "ميزانية 2026.xlsx", ShareFile.shareName("ميزانية 2026.xlsx"));
        check("share name upper ending", "Budget.xlsx", ShareFile.shareName("Budget.XLSX"));
        check("share name without ending", "notes.xlsx", ShareFile.shareName("notes"));
        check("share name trims spaces", "Budget.xlsx", ShareFile.shareName("  Budget.xlsx  "));
        // Characters a file name cannot hold become dashes.
        check("share name slash", "a-b.xlsx", ShareFile.shareName("a/b.xlsx"));
        check("share name bad chars", "x-y--.xlsx", ShareFile.shareName("x:y*?.xlsx"));
        // No usable name: the default name, still with the ending.
        check("copy name keeps name and adds the date", "Budget-نسخة-2026-12-08.xlsx", ShareFile.copyName("Budget.xlsx", "2026-12-08"));
        check("copy name of Arabic file", "ميزانية 2026-نسخة-2026-12-08.xlsx", ShareFile.copyName("ميزانية 2026.xlsx", "2026-12-08"));
        check("copy name without ending", "notes-نسخة-2026-12-08.xlsx", ShareFile.copyName("notes", "2026-12-08"));
        check("copy name null", ShareFile.DEFAULT_BASE + "-نسخة-2026-12-08.xlsx", ShareFile.copyName(null, "2026-12-08"));
        check("share name null", ShareFile.DEFAULT_BASE + ".xlsx", ShareFile.shareName(null));
        check("share name blank", ShareFile.DEFAULT_BASE + ".xlsx", ShareFile.shareName("   "));
        check("share name dots", ShareFile.DEFAULT_BASE + ".xlsx", ShareFile.shareName(".."));
        check("share name only ending", ShareFile.DEFAULT_BASE + ".xlsx", ShareFile.shareName(".xlsx"));

        // MIME: the spreadsheet type for .xlsx, the generic one otherwise.
        check("mime xlsx", ShareFile.XLSX_MIME, ShareFile.mimeFor("Budget.xlsx"));
        check("mime xlsx upper", ShareFile.XLSX_MIME, ShareFile.mimeFor("BUDGET.XLSX"));
        check("mime spreadsheet text", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", ShareFile.mimeFor("a.xlsx"));
        check("mime pdf generic", ShareFile.OTHER_MIME, ShareFile.mimeFor("a.pdf"));
        check("mime no ending generic", ShareFile.OTHER_MIME, ShareFile.mimeFor("xlsx"));
        check("mime null generic", ShareFile.OTHER_MIME, ShareFile.mimeFor(null));

        // Plain names: one level only, no slash, no dots-only names.
        check("safe name", true, ShareFile.isSafeName("ملف.xlsx"));
        check("safe name empty", false, ShareFile.isSafeName(""));
        check("safe name null", false, ShareFile.isSafeName(null));
        check("safe name dot", false, ShareFile.isSafeName("."));
        check("safe name dotdot", false, ShareFile.isSafeName(".."));
        check("safe name slash", false, ShareFile.isSafeName("a/b"));
        check("safe name backslash", false, ShareFile.isSafeName("a\\b"));
        check("safe name nul", false, ShareFile.isSafeName("a\u0000b"));

        System.out.println("share file passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }
}
