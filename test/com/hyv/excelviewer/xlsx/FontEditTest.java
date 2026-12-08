package com.hyv.excelviewer.xlsx;

import java.nio.file.Files;
import java.nio.file.Paths;

/**
 * Host-JVM tests for the font tools: bold, italic, underline and strike-through, font size and font colour. Each
 * change keeps the number format, the borders and the other font parts (name, family, scheme), and the changes
 * survive a save and a reload. Takes the path of sample.xlsx. Run with test.sh.
 */
public final class FontEditTest {
    static int failures = 0, passes = 0;

    static void check(String name, Object expected, Object actual) {
        boolean ok = expected == null ? actual == null : expected.equals(actual);
        if (ok) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": expected [" + expected + "] got [" + actual + "]");
        }
    }

    static Workbook.Restyle edit() { return new Workbook.Restyle(); }

    public static void main(String[] args) throws Exception {
        String font = "<font><b/><sz val=\"11\"/><color theme=\"1\"/><name val=\"Calibri\"/><family val=\"2\"/>"
                + "<scheme val=\"minor\"/></font>";
        Workbook.Restyle e = edit();
        e.bold = 0;
        e.italic = 1;
        String out = Workbook.fontWith(font, e);
        check("font: bold off", false, out.contains("<b/>"));
        check("font: italic on", true, out.contains("<i/>"));
        check("font: name kept", true, out.contains("<name val=\"Calibri\"/>"));
        check("font: family kept", true, out.contains("<family val=\"2\"/>"));
        check("font: scheme kept", true, out.contains("<scheme val=\"minor\"/>"));
        check("font: size kept", true, out.contains("<sz val=\"11\"/>"));
        check("font: theme colour kept", true, out.contains("<color theme=\"1\"/>"));

        e = edit();
        e.size = 12.5;
        out = Workbook.fontWith(font, e);
        check("font: size replaced", true, out.contains("<sz val=\"12.5\"/>"));
        check("font: old size gone", false, out.contains("<sz val=\"11\"/>"));
        check("font: bold kept with size", true, out.contains("<b/>"));

        e = edit();
        e.size = 14;
        check("font: whole size text", true, Workbook.fontWith(font, e).contains("<sz val=\"14\"/>"));

        e = edit();
        e.color = 0xFFE53935;
        out = Workbook.fontWith(font, e);
        check("font: colour replaced", true, out.contains("<color rgb=\"FFE53935\"/>"));
        check("font: theme colour gone", false, out.contains("theme=\"1\""));

        e = edit();
        e.underline = 1;
        e.strike = 1;
        out = Workbook.fontWith("<font/>", e);
        check("font: self closing gets parts", "<font><u/><strike/></font>", out);

        e = edit();
        e.underline = 0;
        out = Workbook.fontWith("<font><u val=\"single\"/><name val=\"Arial\"/></font>", e);
        check("font: underline off", "<font><name val=\"Arial\"/></font>", out);

        byte[] data = Files.readAllBytes(Paths.get(args[0]));
        Workbook wb = Workbook.load(data);
        Workbook.Sheet sh = wb.sheets.get(0);
        // Far from the sample's data, the same place StyleEditTest uses.
        int r = 320, c = 24;
        check("number format before font", true, wb.setNumberFormat(sh, r, c, r, c, "#,##0.00"));
        check("borders before font", true, wb.setBorders(sh, r, c, r, c, Workbook.BorderMode.ALL));
        check("bold on", true, wb.setFontFlag(sh, r, c, r, c, Workbook.FontFlag.BOLD, true));
        check("bold again is no change", false, wb.setFontFlag(sh, r, c, r, c, Workbook.FontFlag.BOLD, true));
        check("italic on", true, wb.setFontFlag(sh, r, c, r, c, Workbook.FontFlag.ITALIC, true));
        check("size on", true, wb.setFontSize(sh, r, c, r, c, 14));
        check("size same is no change", false, wb.setFontSize(sh, r, c, r, c, 14));
        check("colour on", true, wb.setFontColor(sh, r, c, r, c, 0xFFE53935));
        check("underline on", true, wb.setFontFlag(sh, r, c, r, c, Workbook.FontFlag.UNDERLINE, true));
        check("strike on", true, wb.setFontFlag(sh, r, c, r, c, Workbook.FontFlag.STRIKE, true));

        Workbook.Style now = wb.styleAt(sh, r, c);
        check("after changes: bold", true, now.bold);
        check("after changes: italic", true, now.italic);
        check("after changes: underline", true, now.underline);
        check("after changes: strike", true, now.strike);
        check("after changes: size", 14f, now.fontSize);
        check("after changes: colour", 0xFFE53935, now.fontColor);
        check("after changes: number format kept", "#,##0.00", now.numFmtCode);
        check("after changes: borders kept", 15, now.borders);

        check("bold off", true, wb.setFontFlag(sh, r, c, r, c, Workbook.FontFlag.BOLD, false));
        check("bold off: italic kept", true, wb.styleAt(sh, r, c).italic);
        check("bold off: bold gone", false, wb.styleAt(sh, r, c).bold);

        // A range: every cell takes the change, and the cell outside it does not.
        check("range bold", true, wb.setFontFlag(sh, r + 2, c, r + 3, c + 1, Workbook.FontFlag.BOLD, true));
        check("range: corner bold", true, wb.styleAt(sh, r + 3, c + 1).bold);
        check("range: outside not bold", false, wb.styleAt(sh, r + 4, c).bold);

        byte[] saved = wb.toBytes();
        Workbook back = Workbook.load(saved);
        Workbook.Sheet sb = back.sheets.get(0);
        Workbook.Style s = back.styleAt(sb, r, c);
        check("saved: bold off", false, s.bold);
        check("saved: italic", true, s.italic);
        check("saved: underline", true, s.underline);
        check("saved: strike", true, s.strike);
        check("saved: size", 14f, s.fontSize);
        check("saved: colour", 0xFFE53935, s.fontColor);
        check("saved: number format", "#,##0.00", s.numFmtCode);
        check("saved: borders", 15, s.borders);
        check("saved: range bold", true, back.styleAt(sb, r + 2, c).bold);
        check("saved: range outside", false, back.styleAt(sb, r + 4, c).bold);

        System.out.println("FontEditTest: " + passes + " passed, " + failures + " failed");
        if (failures > 0) System.exit(1);
    }
}
