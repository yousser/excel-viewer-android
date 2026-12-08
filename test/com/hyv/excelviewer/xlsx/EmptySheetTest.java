package com.hyv.excelviewer.xlsx;

import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.util.LinkedHashMap;
import java.util.Map;
import java.util.zip.ZipEntry;
import java.util.zip.ZipOutputStream;

/**
 * Host-JVM tests for sheets that show empty. Builds small workbooks in memory: a first sheet with no cells, a second
 * sheet with values far down and far right, hidden columns, and the same sheet written with XML name prefixes
 * (x:row, x:c). Run with test.sh.
 */
public final class EmptySheetTest {
    static int failures = 0, passes = 0;

    static void check(String name, Object expected, Object actual) {
        boolean ok = expected == null ? actual == null : expected.equals(actual);
        if (ok) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": expected [" + expected + "] got [" + actual + "]");
        }
    }

    static final String REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    static final String MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    /** Sheet body with values at A3, K24:K38 (1..15) and hidden columns B and C. */
    static String dataSheet(boolean prefixed) {
        String p = prefixed ? "x:" : "";
        StringBuilder sb = new StringBuilder();
        sb.append("<").append(p).append("worksheet xmlns=\"").append(MAIN).append("\" xmlns:x=\"").append(MAIN)
                .append("\" xmlns:r=\"").append(REL).append("\">");
        sb.append("<").append(p).append("cols><").append(p).append("col min=\"2\" max=\"3\" hidden=\"1\" width=\"9\"/></")
                .append(p).append("cols>");
        sb.append("<").append(p).append("sheetData>");
        sb.append("<").append(p).append("row r=\"3\">");
        sb.append("<").append(p).append("c r=\"A3\" t=\"inlineStr\"><").append(p).append("is><").append(p)
                .append("t>Hello</").append(p).append("t></").append(p).append("is></").append(p).append("c>");
        sb.append("</").append(p).append("row>");
        for (int i = 0; i < 15; i++) {
            int r = 24 + i;
            sb.append("<").append(p).append("row r=\"").append(r).append("\">");
            sb.append("<").append(p).append("c r=\"K").append(r).append("\"><").append(p).append("v>")
                    .append(i + 1).append("</").append(p).append("v></").append(p).append("c>");
            sb.append("</").append(p).append("row>");
        }
        sb.append("</").append(p).append("sheetData></").append(p).append("worksheet>");
        return sb.toString();
    }

    static String emptySheet(boolean prefixed) {
        String p = prefixed ? "x:" : "";
        return "<" + p + "worksheet xmlns=\"" + MAIN + "\" xmlns:x=\"" + MAIN + "\"><" + p + "sheetData/></" + p + "worksheet>";
    }

    static String workbookXml(boolean prefixed) {
        String p = prefixed ? "x:" : "";
        return "<" + p + "workbook xmlns=\"" + MAIN + "\" xmlns:x=\"" + MAIN + "\" xmlns:r=\"" + REL + "\"><"
                + p + "sheets><" + p + "sheet name=\"Empty\" sheetId=\"1\" r:id=\"rId1\"/><" + p
                + "sheet name=\"Data\" sheetId=\"2\" r:id=\"rId2\"/></" + p + "sheets></" + p + "workbook>";
    }

    static byte[] zip(Map<String, String> parts) throws IOException {
        ByteArrayOutputStream bo = new ByteArrayOutputStream();
        try (ZipOutputStream z = new ZipOutputStream(bo)) {
            for (Map.Entry<String, String> e : parts.entrySet()) {
                z.putNextEntry(new ZipEntry(e.getKey()));
                z.write(e.getValue().getBytes(StandardCharsets.UTF_8));
                z.closeEntry();
            }
        }
        return bo.toByteArray();
    }

    /** A workbook: first sheet empty, second sheet with data. prefixed=true writes every name with an x: prefix. */
    static byte[] workbook(boolean prefixed) throws IOException {
        Map<String, String> parts = new LinkedHashMap<>();
        parts.put("[Content_Types].xml", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"/>");
        parts.put("xl/workbook.xml", workbookXml(prefixed));
        parts.put("xl/_rels/workbook.xml.rels", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
                + "<Relationship Id=\"rId1\" Type=\"" + REL + "/worksheet\" Target=\"worksheets/sheet1.xml\"/>"
                + "<Relationship Id=\"rId2\" Type=\"" + REL + "/worksheet\" Target=\"worksheets/sheet2.xml\"/></Relationships>");
        parts.put("xl/worksheets/sheet1.xml", emptySheet(prefixed));
        parts.put("xl/worksheets/sheet2.xml", dataSheet(prefixed));
        return zip(parts);
    }

    static void checkSheets(String label, Workbook wb) {
        check(label + " two sheets", 2, wb.sheets.size());
        if (wb.sheets.size() < 2) return;
        Workbook.Sheet empty = wb.sheets.get(0);
        Workbook.Sheet data = wb.sheets.get(1);
        check(label + " first sheet has no cells", 0, empty.cells.size());
        check(label + " first sheet name", "Empty", empty.name);
        check(label + " A3 text", "Hello", wb.displayText(data.cell(2, 0)));
        check(label + " K24 value", "1", wb.displayText(data.cell(23, 10)));
        check(label + " K38 value", "15", wb.displayText(data.cell(37, 10)));
        check(label + " data cell count", 16, data.cells.size());
        check(label + " last used row", 37, data.maxRow);
        check(label + " last used column", 10, data.maxCol);
        check(label + " column B hidden", true, data.isColHidden(1));
        check(label + " column C hidden", true, data.isColHidden(2));
        check(label + " column K shown", false, data.isColHidden(10));
    }

    public static void main(String[] args) throws IOException {
        // Plain XML first, then the same workbook with every name prefixed.
        checkSheets("plain", Workbook.load(workbook(false)));
        checkSheets("prefixed", Workbook.load(workbook(true)));

        // The prefix stripper leaves plain XML alone and removes the prefix from every name.
        String plain = "<a><b/></a>";
        check("plain XML unchanged", true, Workbook.plainXml(plain) == plain);
        check("prefixed names stripped", "<a><b/><c>x</c></a>", Workbook.plainXml("<x:a><x:b/><y:c>x</y:c></x:a>"));
        check("closing tag stripped", "<row r=\"1\"/>", Workbook.plainXml("<x:row r=\"1\"/>"));

        // Cells and rows may leave out their r attribute; the cells then follow on from the one before.
        String noRef = "<worksheet xmlns=\"" + MAIN + "\"><sheetData><row><c t=\"inlineStr\"><is><t>X</t></is></c><c><v>4</v></c></row>"
                + "<row><c><v>9</v></c></row></sheetData></worksheet>";
        Map<String, String> parts = new LinkedHashMap<>();
        parts.put("xl/workbook.xml", "<workbook xmlns=\"" + MAIN + "\" xmlns:r=\"" + REL + "\"><sheets><sheet name=\"NoRef\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>");
        parts.put("xl/_rels/workbook.xml.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
                + "<Relationship Id=\"rId1\" Type=\"" + REL + "/worksheet\" Target=\"worksheets/sheet1.xml\"/></Relationships>");
        parts.put("xl/worksheets/sheet1.xml", noRef);
        Workbook nr = Workbook.load(zip(parts));
        Workbook.Sheet ns = nr.sheets.get(0);
        check("no-ref cell count", 3, ns.cells.size());
        check("no-ref A1 text", "X", nr.displayText(ns.cell(0, 0)));
        check("no-ref B1 value", "4", nr.displayText(ns.cell(0, 1)));
        check("no-ref A2 value", "9", nr.displayText(ns.cell(1, 0)));

        System.out.println("empty sheet passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }
}
