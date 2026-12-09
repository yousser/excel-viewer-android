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

    static String joinUris(RecentList r) {
        StringBuilder sb = new StringBuilder();
        for (RecentList.Entry e : r.all()) sb.append(e.uri).append('|');
        return sb.toString();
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

        // Replacing the address of a listed file keeps its place, its star and its label.
        RecentList re = new RecentList();
        re.opened("content://r/old", "old.xlsx", "Download");
        re.opened("content://r/second", "second.xlsx", "Download");
        re.opened("content://r/third", "third.xlsx", "Documents");
        re.toggleFavourite("content://r/old");
        re.rename("content://r/old", "ميزانية");
        check("relink found", true, re.relink("content://r/old", "content://r/new", "old.xlsx", "Download"));
        // The newest opened file is at the top, so the old entry is last here.
        check("relink keeps position", "content://r/third|content://r/second|content://r/new|",
                joinUris(re));
        check("relink keeps star", true, re.all().get(2).favourite);
        check("relink keeps label", "ميزانية", re.all().get(2).title());
        check("relink new name and folder", "Download/old.xlsx", re.all().get(2).path());

        // A second listed copy of the new address is dropped, so the address appears once.
        RecentList dup = new RecentList();
        dup.opened("content://d/new", "old.xlsx", "Download");
        dup.opened("content://d/old", "old.xlsx", "Download");
        check("relink to listed address", true, dup.relink("content://d/old", "content://d/new", "old.xlsx", "Download"));
        check("no duplicate after relink", "content://d/new|", joinUris(dup));

        // An address that is not listed changes nothing.
        check("relink unknown", false, re.relink("content://nope", "content://x", "x.xlsx", ""));
        check("relink unknown keeps list", 3, re.all().size());
        check("relink empty new address", false, re.relink("content://r/new", "", "old.xlsx", ""));

        // The replaced entry survives a save and reload.
        RecentList saved = RecentList.fromStored(re.toStored());
        check("relink survives storage", "content://r/new", saved.all().get(2).uri);

        // Private copies: set on open, kept by a plain reopen, a star or a label, replaced by setCopy.
        String c1 = "11111111-aaaa-4bbb-8ccc-000000000001.xlsx";
        String c2 = "22222222-aaaa-4bbb-8ccc-000000000002.xlsx";
        RecentList cp = new RecentList();
        cp.opened("content://c/1", "a.xlsx", "Download", c1);
        check("copy stored on open", c1, cp.copyOf("content://c/1"));
        cp.opened("content://c/1", "a.xlsx", "Download");
        check("plain reopen keeps copy", c1, cp.copyOf("content://c/1"));
        cp.toggleFavourite("content://c/1");
        cp.rename("content://c/1", "Plan");
        check("star and label keep copy", c1, cp.copyOf("content://c/1"));
        check("set copy on listed file", true, cp.setCopy("content://c/1", c2));
        check("set copy replaces", c2, cp.copyOf("content://c/1"));
        check("set copy on unlisted file", false, cp.setCopy("content://nope", c1));
        check("unsafe copy name is set to none", true, cp.setCopy("content://c/1", "../etc/passwd"));
        check("unsafe copy name reads as none", "", cp.copyOf("content://c/1"));
        cp.setCopy("content://c/1", c2);
        cp.opened("content://c/2", "b.xlsx", "", "");
        check("file without copy", "", cp.copyOf("content://c/2"));
        RecentList cpSaved = RecentList.fromStored(cp.toStored());
        check("copy survives storage", c2, cpSaved.copyOf("content://c/1"));
        check("copy survives storage, label too", "Plan", cpSaved.all().get(1).title());
        RecentList old5 = RecentList.fromStored("content://o/1\tx.xlsx\tDownload\t0\tLabel\n");
        check("five column line has no copy", "", old5.copyOf("content://o/1"));
        check("five column line keeps label", "Label", old5.all().get(0).title());
        RecentList bad = RecentList.fromStored("content://b/1\tx.xlsx\t\t0\t\t../../secret\n");
        check("six column line read", "content://b/1", bad.all().get(0).uri);
        check("unsafe stored copy dropped", "", bad.copyOf("content://b/1"));
        // Pick again: the copy stays with the entry until the caller sets the copy of the new pick.
        RecentList rl = new RecentList();
        rl.opened("content://p/old", "p.xlsx", "Download", c1);
        rl.relink("content://p/old", "content://p/new", "p.xlsx", "Download");
        check("relink keeps copy until replaced", c1, rl.copyOf("content://p/new"));
        rl.setCopy("content://p/new", c2);
        check("pick again sets new copy", c2, rl.copyOf("content://p/new"));

        System.out.println("recent list passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }
}
