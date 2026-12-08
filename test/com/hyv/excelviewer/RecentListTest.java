package com.hyv.excelviewer;

/** Host-JVM tests for the recent files list: order, favourites, search, storage and folder names. Run with test.sh. */
public final class RecentListTest {
    static int failures = 0, passes = 0;

    static void check(String name, Object expected, Object actual) {
        boolean ok = expected == null ? actual == null : expected.equals(actual);
        if (ok) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": expected [" + expected + "] got [" + actual + "]");
        }
    }

    static String names(RecentList r, String q) {
        StringBuilder sb = new StringBuilder();
        for (RecentList.Entry e : r.filter(q)) sb.append(e.name).append('|');
        return sb.toString();
    }

    public static void main(String[] args) {
        RecentList r = new RecentList();
        check("empty list", 0, r.all().size());

        // Newest first.
        r.opened("content://a/1", "budget.xlsx", "Download");
        r.opened("content://a/2", "نقاط الطلاب.xlsx", "Download/تقارير");
        r.opened("content://a/3", "Sales 2026.xlsx", "");
        check("newest first", "Sales 2026.xlsx|نقاط الطلاب.xlsx|budget.xlsx|", names(r, ""));

        // Opening an old file again moves it to the top and does not duplicate it.
        r.opened("content://a/1", "budget.xlsx", "Download");
        check("reopen moves to top", "budget.xlsx|Sales 2026.xlsx|نقاط الطلاب.xlsx|", names(r, ""));
        check("no duplicate", 3, r.all().size());

        // Favourite is a screen mark: it is set, and it survives a reopen.
        r.toggleFavourite("content://a/2");
        check("favourite set", true, r.all().get(2).favourite);
        r.opened("content://a/2", "نقاط الطلاب.xlsx", "Download/تقارير");
        check("favourite kept on reopen", true, r.all().get(0).favourite);
        r.toggleFavourite("content://a/2");
        check("favourite cleared", false, r.all().get(0).favourite);
        r.toggleFavourite("content://missing");
        check("toggle unknown file does nothing", 3, r.all().size());

        // Search by name: ignores case and spaces around the text, and keeps the order.
        check("search Arabic", "نقاط الطلاب.xlsx|", names(r, " نقاط "));
        check("search ignores case", "Sales 2026.xlsx|", names(r, "sales"));
        check("search no match", "", names(r, "zzz"));
        check("search null is all", 3, r.filter(null).size());
        check("search blank is all", 3, r.filter("   ").size());

        // Removing a file takes it off the list.
        r.remove("content://a/3");
        check("remove", "نقاط الطلاب.xlsx|budget.xlsx|", names(r, ""));

        // Storage round trip keeps tabs, new lines and backslashes in names.
        RecentList odd = new RecentList();
        odd.opened("content://x/1", "a\tb\nc\\d.xlsx", "Folder\\x");
        odd.opened("content://x/2", "plain.xlsx", "");
        odd.toggleFavourite("content://x/1");
        RecentList back = RecentList.fromStored(odd.toStored());
        check("round trip count", 2, back.all().size());
        check("round trip name", "plain.xlsx", back.all().get(0).name);
        check("round trip odd name", "a\tb\nc\\d.xlsx", back.all().get(1).name);
        check("round trip folder", "Folder\\x", back.all().get(1).folder);
        check("round trip favourite", true, back.all().get(1).favourite);
        check("round trip not favourite", false, back.all().get(0).favourite);

        // Broken stored text is skipped, not a crash.
        check("broken lines skipped", 1, RecentList.fromStored("garbage\ncontent://ok\tok.xlsx\t\t0\n").all().size());
        check("null stored", 0, RecentList.fromStored(null).all().size());

        // The list never grows past MAX.
        RecentList many = new RecentList();
        for (int i = 0; i < RecentList.MAX + 5; i++) many.opened("content://m/" + i, "f" + i + ".xlsx", "");
        check("capped at MAX", RecentList.MAX, many.all().size());
        check("newest kept when capped", "f" + (RecentList.MAX + 4) + ".xlsx", many.all().get(0).name);

        // Folder names from the document id.
        check("folder from device id", "Download", RecentList.folderOf("primary:Download/report.xlsx"));
        check("nested folder", "Download/تقارير", RecentList.folderOf("primary:Download/تقارير/x.xlsx"));
        check("file at the top of storage", "", RecentList.folderOf("primary:report.xlsx"));
        check("no colon", "", RecentList.folderOf("report.xlsx"));
        check("null id", "", RecentList.folderOf(null));

        System.out.println("recent list passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }
}
