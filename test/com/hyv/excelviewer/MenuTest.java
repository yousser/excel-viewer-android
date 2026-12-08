package com.hyv.excelviewer;

import java.util.Arrays;
import java.util.ArrayList;
import java.util.List;

/** Host-JVM checks for the menu rows, the copy name rule, the size text and the print page. */
public final class MenuTest {
    static int failures = 0, passes = 0;

    static void check(String name, Object expected, Object actual) {
        boolean ok = expected == null ? actual == null : expected.equals(actual);
        if (ok) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": expected [" + expected + "] got [" + actual + "]");
        }
    }

    static int count(String s, String part) {
        int n = 0, at = 0;
        while ((at = s.indexOf(part, at)) >= 0) { n++; at += part.length(); }
        return n;
    }

    public static void main(String[] args) {
        // Quick row: print, share, find and replace, save as. All work.
        List<MenuRows.Row> quick = MenuRows.quickRow();
        check("quick row size", 4, quick.size());
        check("quick actions", Arrays.asList(MenuRows.Action.PRINT, MenuRows.Action.SHARE, MenuRows.Action.FIND, MenuRows.Action.SAVE_AS), actions(quick));
        check("quick labels", Arrays.asList("طباعة", "مشاركة", "بحث واستبدال", "حفظ كنسخة"), labels(quick));
        check("quick all enabled", true, allEnabled(quick));

        // List: rename, then the three not built yet (disabled with the later note), then open and export copy.
        List<MenuRows.Row> list = MenuRows.listRows();
        check("list size", 6, list.size());
        check("list actions", Arrays.asList(MenuRows.Action.RENAME, MenuRows.Action.EXPORT_PDF, MenuRows.Action.EXPORT_IMAGE,
                MenuRows.Action.MERGE_SHEETS, MenuRows.Action.OPEN_OTHER, MenuRows.Action.EXPORT_COPY), actions(list));
        check("rename enabled", true, list.get(0).enabled);
        check("pdf disabled", false, list.get(1).enabled);
        check("image disabled", false, list.get(2).enabled);
        check("merge disabled", false, list.get(3).enabled);
        check("pdf note", "لاحقًا", list.get(1).note);
        check("image note", "لاحقًا", list.get(2).note);
        check("merge note", "لاحقًا", list.get(3).note);
        check("open other enabled", true, list.get(4).enabled);
        check("export copy enabled", true, list.get(5).enabled);
        check("enabled rows have no note", "", list.get(0).note);

        // Copy name rule: no empty name, no slash; the ending is added once.
        check("name plain", "Budget.xlsx", MenuRows.copyFileName("Budget"));
        check("name trimmed", "Budget.xlsx", MenuRows.copyFileName("  Budget  "));
        check("name ending kept once", "Budget.xlsx", MenuRows.copyFileName("Budget.xlsx"));
        check("name ending any case", "Budget.xlsx", MenuRows.copyFileName("Budget.XLSX"));
        check("name digits", "2026.xlsx", MenuRows.copyFileName("2026"));
        check("name arabic", "ميزانية.xlsx", MenuRows.copyFileName("ميزانية"));
        check("name empty", null, MenuRows.copyFileName(""));
        check("name spaces", null, MenuRows.copyFileName("   "));
        check("name only ending", null, MenuRows.copyFileName(".xlsx"));
        check("name null", null, MenuRows.copyFileName(null));
        check("name slash", null, MenuRows.copyFileName("a/b"));
        check("name backslash", null, MenuRows.copyFileName("a\\b"));
        check("name trailing slash", null, MenuRows.copyFileName("abc/"));
        check("base of ending", "Budget", MenuRows.baseOf("Budget.xlsx"));
        check("base of no ending", "notes", MenuRows.baseOf("notes"));
        check("base of null", "", MenuRows.baseOf(null));

        // Size text.
        check("size zero", "0 بايت", MenuRows.sizeText(0));
        check("size bytes", "1023 بايت", MenuRows.sizeText(1023));
        check("size one kilobyte", "1.0 كيلوبايت", MenuRows.sizeText(1024));
        check("size one and a half", "1.5 كيلوبايت", MenuRows.sizeText(1536));
        check("size megabyte", "1.0 ميغابايت", MenuRows.sizeText(1024L * 1024));
        check("size negative", "0 بايت", MenuRows.sizeText(-5));

        // Print page.
        check("escape", "&lt;a &amp; &quot;b&quot; &#39;c&#39;&gt;", PrintHtml.escape("<a & \"b\" 'c'>"));
        check("escape null", "", PrintHtml.escape(null));
        List<String> heads = new ArrayList<>(Arrays.asList("A", "B"));
        List<List<String>> rows = new ArrayList<>();
        rows.add(new ArrayList<>(Arrays.asList("ألف", "")));
        rows.add(new ArrayList<>(Arrays.asList("<x>", "5")));
        String page = PrintHtml.page("ورقة & 1", heads, rows);
        check("page rtl", true, page.contains("<html dir=\"rtl\">"));
        check("page title escaped", true, page.contains("<h3>ورقة &amp; 1</h3>"));
        check("page header cells", true, page.contains("<th>A</th><th>B</th>"));
        check("page empty cell blank", true, page.contains("<td>ألف</td><td>&nbsp;</td>"));
        check("page value escaped", true, page.contains("<td>&lt;x&gt;</td><td>5</td>"));
        check("page row count", 3, count(page, "<tr>"));
        check("page no raw tag from data", false, page.contains("<x>"));

        System.out.println("menu passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }

    static List<MenuRows.Action> actions(List<MenuRows.Row> rows) {
        List<MenuRows.Action> out = new ArrayList<>();
        for (MenuRows.Row r : rows) out.add(r.action);
        return out;
    }

    static List<String> labels(List<MenuRows.Row> rows) {
        List<String> out = new ArrayList<>();
        for (MenuRows.Row r : rows) out.add(r.label);
        return out;
    }

    static boolean allEnabled(List<MenuRows.Row> rows) {
        for (MenuRows.Row r : rows) if (!r.enabled) return false;
        return true;
    }
}
