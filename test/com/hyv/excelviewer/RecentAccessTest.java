package com.hyv.excelviewer;

import java.io.FileNotFoundException;
import java.io.IOException;
import java.util.Arrays;
import java.util.Collections;
import java.util.List;

/** Host-JVM tests for reopening recent files: which addresses keep access, when a file counts as gone, and what drops off. Run with test.sh. */
public final class RecentAccessTest {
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
        // Only provider addresses can keep access; files from other kinds of address are not kept.
        check("provider can keep", true, RecentAccess.canKeep("content://com.android.providers.downloads/document/1"));
        check("provider upper case can keep", true, RecentAccess.canKeep("CONTENT://x/1"));
        check("file address cannot keep", false, RecentAccess.canKeep("file:///storage/emulated/0/a.xlsx"));
        check("null cannot keep", false, RecentAccess.canKeep(null));
        check("empty cannot keep", false, RecentAccess.canKeep(""));

        // A missing file or a lost permission counts as gone; other failures do not.
        check("not found is gone", true, RecentAccess.isGone(new FileNotFoundException("gone")));
        check("security is gone", true, RecentAccess.isGone(new SecurityException("no grant")));
        check("io failure is not gone", false, RecentAccess.isGone(new IOException("broken")));
        check("other runtime is not gone", false, RecentAccess.isGone(new IllegalStateException()));
        check("null is not gone", false, RecentAccess.isGone(null));

        // The note is plain Arabic: no Latin letters and no digits.
        check("note has no Latin letters", false, RecentAccess.GONE_MESSAGE.matches("(?s).*[A-Za-z0-9].*"));
        check("note is not empty", true, !RecentAccess.GONE_MESSAGE.isEmpty());

        // A recent entry that is gone is offered a new pick; a fresh pick only gets the short note; others keep the general message.
        check("recent gone offers pick", RecentAccess.Failure.PICK_AGAIN,
                RecentAccess.failureFor(true, new SecurityException("no grant")));
        check("recent not found offers pick", RecentAccess.Failure.PICK_AGAIN,
                RecentAccess.failureFor(true, new FileNotFoundException("gone")));
        check("fresh gone is note", RecentAccess.Failure.NOTE,
                RecentAccess.failureFor(false, new FileNotFoundException("gone")));
        check("recent io failure is other", RecentAccess.Failure.OTHER,
                RecentAccess.failureFor(true, new IOException("broken")));
        check("fresh io failure is other", RecentAccess.Failure.OTHER,
                RecentAccess.failureFor(false, new IOException("broken")));
        check("null failure is other", RecentAccess.Failure.OTHER, RecentAccess.failureFor(true, null));

        // The notes are plain Arabic, and the recent note tells the member the entry stays.
        check("fresh note has no Latin letters", false, RecentAccess.FRESH_GONE_MESSAGE.matches("(?s).*[A-Za-z0-9].*"));
        check("recent note says it stays", true, RecentAccess.GONE_MESSAGE.contains("يبقى") || RecentAccess.GONE_MESSAGE.contains("سيبقى"));

        // Addresses that fall off a full list are the ones whose access is given up.
        RecentList full = new RecentList();
        for (int i = 0; i < RecentList.MAX; i++) full.opened("content://f/" + i, "f" + i + ".xlsx", "");
        List<RecentList.Entry> before = full.all();
        full.opened("content://f/new", "new.xlsx", "");
        check("oldest dropped when full", Collections.singletonList("content://f/0"),
                RecentAccess.dropped(before, full.all()));

        // Reopening a listed file drops nothing.
        List<RecentList.Entry> again = full.all();
        full.opened("content://f/3", "f3.xlsx", "");
        check("reopen drops nothing", Collections.emptyList(), RecentAccess.dropped(again, full.all()));

        // A removed entry is reported as dropped.
        List<RecentList.Entry> beforeRemove = full.all();
        full.remove("content://f/3");
        check("removed is dropped", Collections.singletonList("content://f/3"),
                RecentAccess.dropped(beforeRemove, full.all()));

        // Nothing before, nothing dropped.
        check("empty before", Collections.emptyList(), RecentAccess.dropped(Collections.<RecentList.Entry>emptyList(), full.all()));
        check("same lists", Arrays.asList(), RecentAccess.dropped(full.all(), full.all()));

        System.out.println("recent access passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }
}
