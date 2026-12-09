package com.hyv.excelviewer;

import java.util.Arrays;
import java.util.Collections;
import java.util.HashMap;
import java.util.List;
import java.util.Map;

/** Host-JVM tests for the private copies of the recent files: names, limit, what to clear and what is obsolete. Run with test.sh. */
public final class RecentCopiesTest {
    static int failures = 0, passes = 0;

    static void check(String name, Object expected, Object actual) {
        boolean ok = expected == null ? actual == null : expected.equals(actual);
        if (ok) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": expected [" + expected + "] got [" + actual + "]");
        }
    }

    static String rep(char ch, int n) {
        StringBuilder sb = new StringBuilder();
        for (int i = 0; i < n; i++) sb.append(ch);
        return sb.toString();
    }

    static RecentList.Entry entry(String uri, String copy) {
        return new RecentList.Entry(uri, uri + ".xlsx", "", false, "", copy);
    }

    static String copies(List<String> names) {
        return String.join(",", names);
    }

    static String uris(RecentCopies.Plan p) {
        return String.join(",", p.clearUris);
    }

    static Map<String, Long> sizes(Object... kv) {
        Map<String, Long> m = new HashMap<>();
        for (int i = 0; i < kv.length; i += 2) m.put((String) kv[i], (Long) kv[i + 1]);
        return m;
    }

    public static void main(String[] args) {
        // The limit and the folder.
        check("limit is 300 MB", 300L * 1024 * 1024, RecentCopies.LIMIT_BYTES);
        check("folder name", "recent-copies", RecentCopies.FOLDER);
        check("too big note is Arabic", true, RecentCopies.TOO_BIG_NOTE.matches("[\\s\\S]*\\p{InArabic}[\\s\\S]*"));
        check("write failed note is Arabic", true, RecentCopies.WRITE_FAILED_NOTE.matches("[\\s\\S]*\\p{InArabic}[\\s\\S]*"));

        // Safe names.
        check("safe name", true, RecentCopies.isSafeName("3f2a9c1e-0b7d-4c55-9a1e-6d2f8b7c1a20.xlsx"));
        check("safe name short ending", true, RecentCopies.isSafeName("abc.bin"));
        check("safe name null", false, RecentCopies.isSafeName(null));
        check("safe name empty", false, RecentCopies.isSafeName(""));
        check("safe name upper case", false, RecentCopies.isSafeName("ABC.xlsx"));
        check("safe name traversal", false, RecentCopies.isSafeName("../abc.xlsx"));
        check("safe name slash", false, RecentCopies.isSafeName("a/b.xlsx"));
        check("safe name no dot", false, RecentCopies.isSafeName("abcxlsx"));
        check("safe name too long id", false, RecentCopies.isSafeName(rep('a', 49) + ".xlsx"));
        check("safe name long ending", false, RecentCopies.isSafeName("abc.toolongend"));

        // New names.
        check("new name lowers id and keeps ending", "abc-123.xlsx", RecentCopies.newName("ABC-123", "Budget.XLSX"));
        check("new name empty id", "copy.bin", RecentCopies.newName("", "x.bin"));
        check("new name null id", "copy.gz", RecentCopies.newName(null, "file.tar.gz"));
        check("new name no ending", "id.bin", RecentCopies.newName("id", "noext"));
        check("new name strips odd characters", "abcd.xls", RecentCopies.newName("a b/c_d", "x.xls"));
        check("new name ending too long", "id.bin", RecentCopies.newName("id", "x.toolongending"));
        check("new name cut to 48", true, RecentCopies.isSafeName(RecentCopies.newName(rep('a', 60), "x.xlsx")));
        check("new name cut length", 48 + ".xlsx".length(), RecentCopies.newName(rep('a', 60), "x.xlsx").length());
        check("new name is safe", true, RecentCopies.isSafeName(RecentCopies.newName("../../x", "../evil.xlsm")));

        // Obsolete copies: those the list no longer holds after the change.
        RecentList.Entry a = entry("content://a", "ca.xlsx");
        RecentList.Entry b = entry("content://b", "cb.xlsx");
        RecentList.Entry c = entry("content://c", "");
        check("removed entry copy is obsolete", "ca.xlsx", copies(RecentCopies.obsolete(Arrays.asList(a, b, c), Arrays.asList(b, c))));
        check("kept entry copy is not obsolete", "", copies(RecentCopies.obsolete(Arrays.asList(a, b), Arrays.asList(a, b))));
        check("no copy means nothing obsolete", "", copies(RecentCopies.obsolete(Arrays.asList(c), Collections.<RecentList.Entry>emptyList())));
        RecentList.Entry a2 = entry("content://a2", "ca.xlsx");
        check("copy moved to another row is kept", "", copies(RecentCopies.obsolete(Arrays.asList(a), Arrays.asList(a2))));
        RecentList.Entry dupA = entry("content://a-dup", "ca.xlsx");
        check("same copy listed twice reported once", "ca.xlsx", copies(RecentCopies.obsolete(Arrays.asList(a, dupA), Collections.<RecentList.Entry>emptyList())));
        RecentList.Entry aCleared = entry("content://a", "");
        check("cleared copy is obsolete", "ca.xlsx", copies(RecentCopies.obsolete(Arrays.asList(a), Arrays.asList(aCleared))));

        // Unreferenced files in the copies folder.
        RecentList.Entry b2 = entry("content://b2", "c2.xlsx");
        check("unreferenced copies", "c1.xlsx,c3.xlsx",
                copies(RecentCopies.unreferenced(Arrays.asList("c1.xlsx", "c2.xlsx", "c3.xlsx"), Arrays.asList(b2))));
        check("nothing unreferenced", "", copies(RecentCopies.unreferenced(Arrays.asList("c2.xlsx"), Arrays.asList(b2))));

        // The budget. The list is newest first: n (the file opened now, no copy), b (100 bytes), c (200 bytes).
        List<RecentList.Entry> list = Arrays.asList(entry("n", ""), entry("b", "cb"), entry("c", "cc"));
        long limit = 1000;
        Map<String, Long> s = sizes("cb", 100L, "cc", 200L);

        RecentCopies.Plan p = RecentCopies.plan(list, "n", s, 500, limit);
        check("fits without clearing", true, p.keep);
        check("fits, nothing cleared", "", uris(p));

        p = RecentCopies.plan(list, "n", s, 800, limit);
        check("oldest cleared first", true, p.keep);
        check("clears only the oldest", "c", uris(p));

        p = RecentCopies.plan(list, "n", s, 950, limit);
        check("clears more when needed", true, p.keep);
        check("clears oldest then next", "c,b", uris(p));

        p = RecentCopies.plan(list, "n", s, 1001, limit);
        check("bigger than limit does not fit", false, p.keep);
        check("bigger than limit clears nothing", "", uris(p));

        p = RecentCopies.plan(list, "n", s, 1000, limit);
        check("exactly the limit fits", true, p.keep);

        p = RecentCopies.plan(list, "n", s, -1, limit);
        check("negative size does not fit", false, p.keep);

        // The file being opened does not count: its old copy is replaced.
        p = RecentCopies.plan(list, "b", s, 900, limit);
        check("own old copy not counted", true, p.keep);
        check("own old copy not cleared", "c", uris(p));

        // A copy whose size is not known counts as nothing.
        p = RecentCopies.plan(list, "n", sizes(), 1000, limit);
        check("unknown sizes count as zero", true, p.keep);
        check("unknown sizes clear nothing", "", uris(p));

        System.out.println("recent copies passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }
}
