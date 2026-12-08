package com.hyv.excelviewer;

import java.util.ArrayList;
import java.util.List;
import java.util.TimeZone;

/**
 * Host-JVM tests for the three-dot menu of a recent file: the order of its entries, the document properties
 * text, the path shown under a file, and the list rules for rename and remove. Run with test.sh.
 */
public final class RecentMenuTest {
    static int failures = 0, passes = 0;

    static void check(String name, Object expected, Object actual) {
        boolean ok = expected == null ? actual == null : expected.equals(actual);
        if (ok) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": expected [" + expected + "] got [" + actual + "]");
        }
    }

    static String labels() {
        StringBuilder sb = new StringBuilder();
        for (RecentMenu.Row r : RecentMenu.items()) sb.append(r.label).append('|');
        return sb.toString();
    }

    public static void main(String[] args) {
        // The menu: the five entries in the order the member asked for, the two rename entries apart.
        check("menu order and labels",
                "تغيير الاسم|مشاركة|خصائص المستند|إزالة من العناصر الحديثة|إعادة التسمية|", labels());
        List<RecentMenu.Action> actions = new ArrayList<>();
        for (RecentMenu.Row r : RecentMenu.items()) actions.add(r.action);
        check("menu actions", "[RENAME, SHARE, PROPERTIES, REMOVE, RENAME_AGAIN]", actions.toString());

        // Document properties: name, path, size and the last change; unknown values say so.
        TimeZone utc = TimeZone.getTimeZone("UTC");
        check("date text", "2026/12/08 16:14", RecentMenu.dateText(1796746440000L, utc));
        check("properties full",
                "الاسم: budget.xlsx\nالمسار: Download/budget.xlsx\nالحجم: 2.0 كيلوبايت\nآخر تعديل: 2026/12/08 16:14",
                RecentMenu.propertiesText("budget.xlsx", "budget.xlsx", "Download/budget.xlsx", 2048, 1796746440000L, utc));
        check("properties renamed shows list name",
                "الاسم: budget.xlsx\nالاسم في القائمة: ميزانية\nالمسار: Download/budget.xlsx\nالحجم: غير معروف\nآخر تعديل: غير معروف",
                RecentMenu.propertiesText("budget.xlsx", "ميزانية", "Download/budget.xlsx", -1, 0, utc));

        // The path shown under a file: folder and name, with empty parts and the main storage root left out.
        check("path with folder", "Download/تقارير/نقاط.xlsx", RecentList.pathOf("Download/تقارير", "نقاط.xlsx"));
        check("path strips storage root", "Download/x.xlsx", RecentList.pathOf("storage/emulated/0/Download", "x.xlsx"));
        check("path strips leading slash and root", "Download/تقارير/نقاط.xlsx",
                RecentList.pathOf("/storage/emulated/0/Download/تقارير", "نقاط.xlsx"));
        check("path drops empty parts", "Download/sub/a.xlsx", RecentList.pathOf("Download//sub/", "a.xlsx"));
        check("path with root only", "a.xlsx", RecentList.pathOf("storage/emulated/0", "a.xlsx"));
        check("path with no folder", "a.xlsx", RecentList.pathOf("", "a.xlsx"));
        check("path with null folder", "a.xlsx", RecentList.pathOf(null, "a.xlsx"));
        check("path keeps similar folder", "storage/emulated/01/x/a.xlsx", RecentList.pathOf("storage/emulated/01/x", "a.xlsx"));
        check("path sdcard root", "Download/a.xlsx", RecentList.pathOf("sdcard/Download", "a.xlsx"));

        // Rename changes the label in the list only; the file name stays.
        RecentList r = new RecentList();
        r.opened("content://a/1", "budget.xlsx", "Download");
        r.opened("content://a/2", "report.docx", "");
        check("rename known file", true, r.rename("content://a/1", "  ميزانية 2026  "));
        RecentList.Entry first = r.all().get(1);
        check("rename shows label", "ميزانية 2026", first.title());
        check("rename keeps file name", "budget.xlsx", first.name);
        check("rename path uses file name", "Download/budget.xlsx", first.path());
        check("rename empty refused", false, r.rename("content://a/1", "   "));
        check("rename null refused", false, r.rename("content://a/1", null));
        check("rename unknown file refused", false, r.rename("content://missing", "x"));
        check("refused rename keeps label", "ميزانية 2026", r.all().get(1).title());
        r.rename("content://a/1", "budget.xlsx");
        check("rename to file name clears label", "budget.xlsx", r.all().get(1).title());
        check("label cleared is empty", "", r.all().get(1).label);
        r.rename("content://a/2", "تقرير جديد");
        check("search finds label", "report.docx|", names(r, "جديد"));
        check("search by label misses other files", "", names(r, "ميزانية"));
        check("search finds file name", "report.docx|", names(r, "report"));

        // The label survives a reopen and a star toggle, and is stored with the list.
        r.rename("content://a/1", "ميزانية");
        r.opened("content://a/1", "budget.xlsx", "Download");
        check("label kept on reopen", "ميزانية", r.all().get(0).title());
        r.toggleFavourite("content://a/1");
        check("label kept on star", "ميزانية", r.all().get(0).title());
        RecentList back = RecentList.fromStored(r.toStored());
        check("label round trip", "ميزانية", back.all().get(0).title());
        check("file name round trip", "budget.xlsx", back.all().get(0).name);
        check("star round trip", true, back.all().get(0).favourite);

        // Lines saved before labels existed still load, with no label.
        RecentList old = RecentList.fromStored("content://old/1\tplan.xlsx\tDownload\t1\n");
        check("old line loads", 1, old.all().size());
        check("old line has no label", "plan.xlsx", old.all().get(0).title());
        check("old line star", true, old.all().get(0).favourite);

        // A long label is cut, and a line break in it becomes a space.
        StringBuilder long200 = new StringBuilder();
        for (int i = 0; i < 200; i++) long200.append('ب');
        RecentList cut = new RecentList();
        cut.opened("content://c/1", "a.xlsx", "");
        cut.rename("content://c/1", long200.toString());
        check("long label cut", RecentList.MAX_LABEL, cut.all().get(0).title().length());
        cut.rename("content://c/1", "سطر\nثان");
        check("line break becomes space", "سطر ثان", cut.all().get(0).title());

        // Remove takes the row off the list only: the list no longer holds it, the other files stay.
        RecentList rm = new RecentList();
        rm.opened("content://d/1", "one.xlsx", "Download");
        rm.opened("content://d/2", "two.xlsx", "Download");
        rm.remove("content://d/1");
        check("remove leaves the others", 1, rm.all().size());
        check("remove keeps the right file", "two.xlsx", rm.all().get(0).name);

        System.out.println("recent menu passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }

    static String names(RecentList r, String q) {
        StringBuilder sb = new StringBuilder();
        for (RecentList.Entry e : r.filter(q)) sb.append(e.name).append('|');
        return sb.toString();
    }
}
