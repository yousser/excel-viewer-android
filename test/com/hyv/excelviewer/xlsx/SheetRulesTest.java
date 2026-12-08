package com.hyv.excelviewer.xlsx;

import java.io.StringReader;
import javax.xml.parsers.DocumentBuilderFactory;
import org.xml.sax.InputSource;

/**
 * Host-JVM tests for text to columns, list and whole-number rules, and sheet protection on the working copy.
 * Each change is read back from the saved bytes. Run with test.sh.
 */
public final class SheetRulesTest {
    static int failures = 0, passes = 0;

    static void check(String name, Object expected, Object actual) {
        boolean ok = expected == null ? actual == null : expected.equals(actual);
        if (ok) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": expected [" + expected + "] got [" + actual + "]");
        }
    }

    static void ok(String name, boolean cond) {
        check(name, true, cond);
    }

    static String text(Workbook.Sheet sh, int r, int c) {
        Workbook.Cell cell = sh.cell(r, c);
        return cell == null ? null : wbText(cell);
    }

    /** The text a cell shows, as the editor reads it. */
    static String wbText(Workbook.Cell cell) {
        if (cell.type == Workbook.T_STR) return cell.text;
        if (cell.type == Workbook.T_NUM) return String.valueOf((long) cell.num);
        return null;
    }

    static boolean empty(Workbook.Sheet sh, int r, int c) {
        Workbook.Cell cell = sh.cell(r, c);
        return cell == null || (cell.type == Workbook.T_EMPTY && cell.formula == null);
    }

    static String inline(String ref, String s) {
        return "<c r=\"" + ref + "\" t=\"inlineStr\"><is><t>" + s + "</t></is></c>";
    }

    /** Saves the workbook and loads it again, so the checks see the bytes that would be written. */
    static Workbook reload(Workbook wb) throws Exception {
        return Workbook.load(wb.toBytes());
    }

    static boolean wellFormed(String xml) {
        try {
            DocumentBuilderFactory.newInstance().newDocumentBuilder().parse(new InputSource(new StringReader(xml)));
            return true;
        } catch (Exception e) {
            return false;
        }
    }

    static final String SPLIT_BODY = "<dimension ref=\"A1:C5\"/><sheetData>"
            + "<row r=\"1\">" + inline("A1", "a,b,c") + "</row>"
            + "<row r=\"2\">" + inline("A2", "x,y") + "</row>"
            + "<row r=\"3\">" + inline("A3", "solo") + "</row>"
            + "<row r=\"4\"><c r=\"A4\"><v>5</v></c></row>"
            + "<row r=\"5\">" + inline("A5", "7,8") + "</row>"
            + "</sheetData>";

    public static void main(String[] args) throws Exception {
        splitCommaIntoColumns();
        splitRefusesWhenTargetHasData();
        splitRefusesWideRange();
        splitWithoutSeparator();
        splitSpaceCollapses();
        splitRefusesFormula();
        splitRefusesMerged();
        validationList();
        validationWhole();
        validationAppendsAndOrder();
        protectionOnOff();
        protectionWithPasswordRefused();
        System.out.println("SheetRulesTest: " + passes + " passed, " + failures + " failed");
        if (failures > 0) System.exit(1);
    }

    static void splitCommaIntoColumns() throws Exception {
        Workbook wb = SheetMoveTest.build(SPLIT_BODY);
        Workbook.Sheet sh = wb.sheets.get(0);
        String why = SheetRules.splitText(wb, sh, 0, 4, 0, 0, ",");
        check("split comma reason", null, why);
        Workbook saved = reload(wb);
        Workbook.Sheet s = saved.sheets.get(0);
        check("split A1", "a", text(s, 0, 0));
        check("split B1", "b", text(s, 0, 1));
        check("split C1", "c", text(s, 0, 2));
        check("split A2", "x", text(s, 1, 0));
        check("split B2", "y", text(s, 1, 1));
        ok("split solo keeps its cell only", empty(s, 2, 1) && "solo".equals(text(s, 2, 0)));
        check("split number stays", 5.0, s.cell(3, 0).num);
        check("split numbers A5", 7.0, s.cell(4, 0).num);
        check("split numbers B5", 8.0, s.cell(4, 1).num);
        ok("split writes valid xml", wellFormed(s.xml));
    }

    static void splitRefusesWhenTargetHasData() throws Exception {
        String body = "<dimension ref=\"A1:B2\"/><sheetData><row r=\"1\">" + inline("A1", "a,b") + inline("B1", "keep")
                + "</row></sheetData>";
        Workbook wb = SheetMoveTest.build(body);
        Workbook.Sheet sh = wb.sheets.get(0);
        String why = SheetRules.splitText(wb, sh, 0, 1, 0, 0, ",");
        ok("refuses data in target", why != null && why.contains("بيانات"));
        check("target untouched", "keep", text(sh, 0, 1));
        check("source untouched", "a,b", text(sh, 0, 0));
    }

    static void splitRefusesWideRange() throws Exception {
        Workbook wb = SheetMoveTest.build(SPLIT_BODY);
        String why = SheetRules.splitText(wb, wb.sheets.get(0), 0, 4, 0, 1, ",");
        check("wide range refused", "اختر عموداً واحداً فقط للتقسيم", why);
    }

    static void splitWithoutSeparator() throws Exception {
        Workbook wb = SheetMoveTest.build(SPLIT_BODY);
        String why = SheetRules.splitText(wb, wb.sheets.get(0), 2, 2, 0, 0, ",");
        check("no separator reason", "لم يجد التطبيق الفاصل في الخلايا المحددة", why);
    }

    static void splitSpaceCollapses() throws Exception {
        String body = "<dimension ref=\"A1:C1\"/><sheetData><row r=\"1\">" + inline("A1", "one  two three") + "</row></sheetData>";
        Workbook wb = SheetMoveTest.build(body);
        check("space split reason", null, SheetRules.splitText(wb, wb.sheets.get(0), 0, 0, 0, 0, " "));
        Workbook.Sheet s = reload(wb).sheets.get(0);
        check("space A1", "one", text(s, 0, 0));
        check("space B1", "two", text(s, 0, 1));
        check("space C1", "three", text(s, 0, 2));
    }

    static void splitRefusesFormula() throws Exception {
        String body = "<dimension ref=\"A1:B1\"/><sheetData><row r=\"1\"><c r=\"A1\" t=\"str\"><f>\"p,q\"</f><v>p,q</v></c></row>"
                + "</sheetData>";
        Workbook wb = SheetMoveTest.build(body);
        String why = SheetRules.splitText(wb, wb.sheets.get(0), 0, 0, 0, 0, ",");
        ok("formula refused", why != null && why.contains("معادلات"));
    }

    static void splitRefusesMerged() throws Exception {
        String body = "<dimension ref=\"A1:C2\"/><sheetData><row r=\"1\">" + inline("A1", "a,b")
                + "</row></sheetData>"
                + "<mergeCells count=\"1\"><mergeCell ref=\"B1:C1\"/></mergeCells>";
        Workbook wb = SheetMoveTest.build(body);
        String why = SheetRules.splitText(wb, wb.sheets.get(0), 0, 0, 0, 0, ",");
        ok("merged refused", why != null && why.contains("مدموجة"));
    }

    static void validationList() throws Exception {
        Workbook wb = SheetMoveTest.build(PLAIN_BODY);
        Workbook.Sheet sh = wb.sheets.get(0);
        check("list reason", null, SheetRules.addList(sh, 0, 0, 2, 0, "نعم، لا , ربما"));
        Workbook.Sheet s = reload(wb).sheets.get(0);
        ok("list written", s.xml.contains("<dataValidation ") && s.xml.contains("sqref=\"A1:A3\""));
        ok("list formula", s.xml.contains("<formula1>\"نعم,لا,ربما\"</formula1>"));
        ok("list type", s.xml.contains("type=\"list\""));
        ok("list xml valid", wellFormed(s.xml));
        check("list refuses empty", "اكتب قيمة واحدة على الأقل، مفصولة بفاصلة",
                SheetRules.addList(sh, 0, 0, 0, 0, " , "));
    }

    static void validationWhole() throws Exception {
        Workbook wb = SheetMoveTest.build(PLAIN_BODY);
        Workbook.Sheet sh = wb.sheets.get(0);
        check("whole reason", null, SheetRules.addWhole(sh, 0, 1, 1, 1, "1", "10"));
        Workbook.Sheet s = reload(wb).sheets.get(0);
        ok("whole written", s.xml.contains("type=\"whole\" operator=\"between\""));
        ok("whole limits", s.xml.contains("<formula1>1</formula1><formula2>10</formula2>") && s.xml.contains("sqref=\"B1:B2\""));
        ok("whole xml valid", wellFormed(s.xml));
        check("whole min above max", "الحد الأدنى أكبر من الحد الأعلى", SheetRules.addWhole(sh, 0, 1, 1, 1, "9", "2"));
        check("whole not a number", "اكتب رقمين صحيحين، مثل 1 و 10", SheetRules.addWhole(sh, 0, 1, 1, 1, "a", "2"));
    }

    static void validationAppendsAndOrder() throws Exception {
        String body = "<dimension ref=\"A1:B2\"/><sheetData><row r=\"1\"><c r=\"A1\"><v>1</v></c></row></sheetData>"
                + "<mergeCells count=\"1\"><mergeCell ref=\"A2:B2\"/></mergeCells>"
                + "<pageMargins left=\"0.7\" right=\"0.7\" top=\"0.75\" bottom=\"0.75\" header=\"0.3\" footer=\"0.3\"/>";
        Workbook wb = SheetMoveTest.build(body);
        Workbook.Sheet sh = wb.sheets.get(0);
        SheetRules.addList(sh, 0, 0, 0, 0, "a,b");
        SheetRules.addWhole(sh, 0, 1, 0, 1, "0", "5");
        Workbook.Sheet s = reload(wb).sheets.get(0);
        ok("two rules counted", s.xml.contains("<dataValidations count=\"2\">"));
        int merge = s.xml.indexOf("<mergeCells");
        int dv = s.xml.indexOf("<dataValidations");
        int margins = s.xml.indexOf("<pageMargins");
        ok("validation after merges", merge >= 0 && dv > merge);
        ok("validation before margins", dv >= 0 && margins > dv);
        ok("order xml valid", wellFormed(s.xml));
    }

    static final String PLAIN_BODY = "<dimension ref=\"A1:C3\"/><sheetData><row r=\"1\"><c r=\"A1\"><v>1</v></c></row>"
            + "<row r=\"2\"><c r=\"A2\"><v>2</v></c></row></sheetData>";

    static void protectionOnOff() throws Exception {
        String body = "<dimension ref=\"A1:B2\"/><sheetData><row r=\"1\"><c r=\"A1\"><v>1</v></c></row></sheetData>"
                + "<mergeCells count=\"1\"><mergeCell ref=\"A2:B2\"/></mergeCells>";
        Workbook wb = SheetMoveTest.build(body);
        Workbook.Sheet sh = wb.sheets.get(0);
        ok("not protected at start", !SheetRules.isProtected(sh));
        check("protect on", null, SheetRules.protect(sh, true));
        Workbook.Sheet on = reload(wb).sheets.get(0);
        ok("protected after save", SheetRules.isProtected(on));
        ok("protection before merges", on.xml.indexOf("<sheetProtection") > 0
                && on.xml.indexOf("<sheetProtection") < on.xml.indexOf("<mergeCells"));
        ok("protection xml valid", wellFormed(on.xml));
        // A locked sheet is not unprotected here: the change is refused and the protection stays.
        check("protect off refused", SheetRules.LOCKED_SHEET, SheetRules.protect(sh, false));
        Workbook.Sheet off = reload(wb).sheets.get(0);
        ok("still protected after refused change", SheetRules.isProtected(off));
        check("merge kept after refused change", true, off.xml.contains("<mergeCell ref=\"A2:B2\"/>"));
    }

    static void protectionWithPasswordRefused() throws Exception {
        String body = "<dimension ref=\"A1:A1\"/><sheetData><row r=\"1\"><c r=\"A1\"><v>1</v></c></row></sheetData>"
                + "<sheetProtection password=\"ABCD\" sheet=\"1\" objects=\"1\" scenarios=\"1\"/>";
        Workbook wb = SheetMoveTest.build(body);
        Workbook.Sheet sh = wb.sheets.get(0);
        ok("password protection stays", SheetRules.protect(sh, false) != null && sh.xml.contains("password=\"ABCD\""));
    }
}
