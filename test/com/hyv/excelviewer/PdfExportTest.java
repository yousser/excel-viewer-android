package com.hyv.excelviewer;

import com.hyv.excelviewer.xlsx.Workbook;

import java.nio.file.Files;
import java.nio.file.Paths;
import java.util.ArrayList;
import java.util.List;

/**
 * Host-JVM checks for the PDF copy of a sheet: the page plan (pages, orientation, column groups, row pages,
 * the page cap and the cut flag), the default file name, and the sheet's own text for the Arabic and English sample.
 * PdfDocument itself needs the phone's Android library, so the PDF bytes (header and end marker) are not checked
 * here; the drawing is compiled by the APK build only. Run with test.sh and give the sample workbook path.
 */
public final class PdfExportTest {
    static int failures = 0, passes = 0;

    static void check(String name, Object expected, Object actual) {
        boolean ok = expected == null ? actual == null : expected.equals(actual);
        if (ok) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": expected [" + expected + "] got [" + actual + "]");
        }
    }

    static float[] fill(int n, float v) {
        float[] a = new float[n];
        java.util.Arrays.fill(a, v);
        return a;
    }

    /** Heights of a sheet of n rows at 15 points each. */
    static float[] rows(int n) { return fill(n, 15f); }

    public static void main(String[] args) throws Exception {
        if (args.length < 1) {
            System.out.println("usage: PdfExportTest <sample.xlsx>");
            System.exit(2);
        }
        Workbook wb = Workbook.load(Files.readAllBytes(Paths.get(args[0])));
        Workbook.Sheet sh = wb.sheets.get(0);

        // A small sample: an Arabic header, Arabic and English text, numbers, and 79 body rows (80 rows in all).
        String[] header = {"الاسم", "Name", "المبلغ", "Amount"};
        for (int c = 0; c < header.length; c++) wb.setValue(sh, 0, c, header[c]);
        for (int r = 1; r <= 79; r++) {
            wb.setValue(sh, r, 0, "بند " + r);
            wb.setValue(sh, r, 1, "Item " + r);
            wb.setValue(sh, r, 2, String.valueOf(1500 + r));
            wb.setValue(sh, r, 3, "Total " + r);
        }
        check("arabic text shows as typed", "الاسم", wb.displayText(sh.cell(0, 0)));
        check("english text shows as typed", "Item 5", wb.displayText(sh.cell(5, 1)));
        check("number shows its value", "1505", wb.displayText(sh.cell(5, 2)));

        // Column and row sizes come from the sheet itself and are all positive.
        // The four sample columns, whatever the sample sheet hides: the sizes are the sheet's own.
        List<Integer> cols = new ArrayList<>();
        for (int c = 0; c < 4; c++) cols.add(c);
        float[] colPts = PdfPages.colPoints(sh, cols);
        check("four columns", 4, colPts.length);
        boolean positive = true;
        for (float w : colPts) positive &= w > 0;
        check("column widths positive", true, positive);

        // Long sheet: 80 rows of 15 points, 4 narrow columns, portrait, two pages.
        PdfPages.Plan long2 = PdfPages.plan(colPts, rows(80));
        check("long sheet is portrait", false, long2.landscape);
        check("long sheet not scaled", true, Math.abs(long2.scale - 1f) < 1e-6);
        check("long sheet needs two pages", 2, long2.pageCount);
        check("long sheet writes two pages", 2, long2.pagesWritten);
        check("long sheet is not cut", false, long2.cut);
        check("two row pages", 2, long2.rowPages.size());
        int[] p0 = PdfPages.pageAt(long2, 0);
        int[] p1 = PdfPages.pageAt(long2, 1);
        check("page one columns", "0-4", p0[0] + "-" + p0[1]);
        check("page two columns", "0-4", p1[0] + "-" + p1[1]);
        check("page one body starts after header", 1, p0[2]);
        check("page two body continues", p0[3], p1[2]);
        check("body rows all covered", 80, p1[3]);
        // The header row is row 0 of the plan and is never a body row, so it is drawn once per page, on top.
        check("header row index", 0, PdfPages.HEADER_PLAN_ROW);
        check("header is not in the body of page one", true, p0[2] > PdfPages.HEADER_PLAN_ROW);
        check("header is not in the body of page two", true, p1[2] > PdfPages.HEADER_PLAN_ROW);

        // A short sheet fits on one page.
        PdfPages.Plan one = PdfPages.plan(colPts, rows(10));
        check("short sheet is one page", 1, one.pageCount);

        // Wide sheet: 12 columns of 20 characters is landscape and fitted to the width.
        float[] wide12 = fill(12, 108.75f);
        PdfPages.Plan w12 = PdfPages.plan(wide12, rows(20));
        check("wide sheet is landscape", true, w12.landscape);
        check("wide sheet fitted", true, w12.scale < 1f && w12.scale >= PdfPages.MIN_FIT_SCALE);
        check("wide sheet one column group", 1, w12.colGroups.size());

        // Very wide sheet: 30 columns of 20 characters cannot be fitted at half size, so columns go on pages side by side.
        float[] wide30 = fill(30, 108.75f);
        PdfPages.Plan w30 = PdfPages.plan(wide30, rows(20));
        check("very wide is landscape", true, w30.landscape);
        check("very wide at half size", true, Math.abs(w30.scale - PdfPages.MIN_FIT_SCALE) < 1e-6);
        check("very wide has several column groups", true, w30.colGroups.size() > 1);
        int covered = 0, next = 0; boolean contiguous = true;
        for (int[] g : w30.colGroups) {
            contiguous &= g[0] == next && g[1] > g[0];
            next = g[1];
            covered += g[1] - g[0];
            float sum = 0;
            for (int c = g[0]; c < g[1]; c++) sum += wide30[c] * w30.scale;
            check("group fits the page width", true, sum <= PdfPages.A4_LONG - 2 * PdfPages.MARGIN + 1e-3);
        }
        check("column groups are contiguous", true, contiguous);
        check("every column is on a page", 30, covered);
        check("pages are groups times row pages", w30.colGroups.size() * w30.rowPages.size(), w30.pageCount);

        // Page cap: 20000 rows needs far more than 200 pages, so the copy stops at 200 and says it was cut.
        PdfPages.Plan huge = PdfPages.plan(colPts, rows(20000));
        check("huge sheet is cut", true, huge.cut);
        check("huge sheet writes 200 pages", 200, huge.pagesWritten);
        check("huge sheet counts more pages", true, huge.pageCount > 200);
        check("last written page is valid", true, PdfPages.pageAt(huge, 199)[3] <= 20000);

        // Nothing to draw: no pages at all.
        check("no columns, no pages", 0, PdfPages.plan(new float[0], rows(5)).pageCount);
        check("no rows, no pages", 0, PdfPages.plan(colPts, new float[0]).pageCount);

        // Default file name: the opened name, the sheet name and the date, with bad characters replaced.
        check("name plain", "Budget-ورقة-ورقة 1-2026-12-09.pdf",
                PdfPages.defaultName("Budget.xlsx", "ورقة 1", "2026-12-09"));
        check("name Arabic file", "ميزانية 2026-ورقة-Sheet1-2026-12-09.pdf",
                PdfPages.defaultName("ميزانية 2026.xlsx", "Sheet1", "2026-12-09"));
        check("name bad sheet characters", "Budget-ورقة-a-b-2026-12-09.pdf",
                PdfPages.defaultName("Budget.xlsx", "a/b", "2026-12-09"));
        check("name without file name", ShareFile.DEFAULT_BASE + "-ورقة-Sheet1-2026-12-09.pdf",
                PdfPages.defaultName(null, "Sheet1", "2026-12-09"));
        check("name empty sheet", "Budget-ورقة-ورقة-2026-12-09.pdf",
                PdfPages.defaultName("Budget.xlsx", " ", "2026-12-09"));
        check("name keeps the pdf ending only once", true,
                PdfPages.defaultName("notes.xlsx", "x", "2026-12-09").endsWith("-2026-12-09.pdf"));

        System.out.println("pdf export passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }
}
