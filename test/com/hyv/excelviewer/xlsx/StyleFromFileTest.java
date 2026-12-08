package com.hyv.excelviewer.xlsx;

import java.io.ByteArrayOutputStream;
import java.nio.charset.StandardCharsets;
import java.util.zip.ZipEntry;
import java.util.zip.ZipOutputStream;

/**
 * Host-JVM tests that the look of header rows comes from the file's own style: grey fill, bold,
 * centred text, a formatted row that covers empty cells, and a bold flag switched off with val="0".
 * Builds a small workbook in memory. Run with test.sh.
 */
public final class StyleFromFileTest {
    static int failures = 0, passes = 0;

    static void check(String name, Object expected, Object actual) {
        boolean ok = expected == null ? actual == null : expected.equals(actual);
        if (ok) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": expected [" + expected + "] got [" + actual + "]");
        }
    }

    static final String STYLES =
            "<styleSheet>"
            + "<fonts count=\"2\"><font><b val=\"0\"/><sz val=\"11\"/></font><font><b/><sz val=\"11\"/></font></fonts>"
            + "<fills count=\"3\"><fill><patternFill patternType=\"none\"/></fill>"
            + "<fill><patternFill patternType=\"gray125\"/></fill>"
            + "<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FFD9D9D9\"/><bgColor indexed=\"64\"/></patternFill></fill></fills>"
            + "<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>"
            + "<cellXfs count=\"3\">"
            + "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/>"
            + "<xf numFmtId=\"0\" fontId=\"1\" fillId=\"2\" borderId=\"0\" applyAlignment=\"1\"><alignment horizontal=\"center\"/></xf>"
            + "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"2\" borderId=\"0\"/>"
            + "</cellXfs></styleSheet>";

    static final String SHEET =
            "<worksheet><sheetData>"
            + "<row r=\"1\" s=\"1\" customFormat=\"1\"><c r=\"A1\" s=\"1\" t=\"inlineStr\"><is><t>Head</t></is></c></row>"
            + "<row r=\"2\"><c r=\"A2\" s=\"0\"><v>1</v></c></row>"
            + "<row r=\"3\" s=\"2\" customFormat=\"1\"/>"
            + "<row r=\"4\" s=\"2\"/>"
            + "</sheetData></worksheet>";

    static byte[] xlsx() throws Exception {
        ByteArrayOutputStream bo = new ByteArrayOutputStream();
        try (ZipOutputStream z = new ZipOutputStream(bo)) {
            put(z, "xl/workbook.xml", "<workbook xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
                    + "<sheets><sheet name=\"S\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>");
            put(z, "xl/_rels/workbook.xml.rels", "<Relationships><Relationship Id=\"rId1\" Target=\"worksheets/sheet1.xml\"/></Relationships>");
            put(z, "xl/styles.xml", STYLES);
            put(z, "xl/worksheets/sheet1.xml", SHEET);
        }
        return bo.toByteArray();
    }

    static void put(ZipOutputStream z, String name, String body) throws Exception {
        z.putNextEntry(new ZipEntry(name));
        z.write(body.getBytes(StandardCharsets.UTF_8));
        z.closeEntry();
    }

    public static void main(String[] args) throws Exception {
        Workbook wb = Workbook.load(xlsx());
        Workbook.Sheet sh = wb.sheets.get(0);

        // The header cell: its own style, grey fill, bold, centred.
        Workbook.Style head = wb.styleAt(sh, 0, 0);
        check("header fill from file", 0xFFD9D9D9, head.fillColor);
        check("header bold from file", true, head.bold);
        check("header centred from file", "center", head.halign);
        check("header text side is centre", 1, CellFormat.alignSideFor(head.halign, false, Workbook.T_STR, false));

        // An empty cell in a formatted row takes the row's look, so the grey band runs the full row.
        Workbook.Style band = wb.styleAt(sh, 0, 7);
        check("empty cell in header row is grey", 0xFFD9D9D9, band.fillColor);
        check("empty cell in header row is bold", true, band.bold);

        // A normal cell is not bold, even though its font carries <b val="0"/>.
        Workbook.Style plain = wb.styleAt(sh, 1, 0);
        check("bold switched off with val 0", false, plain.bold);
        check("plain cell no fill", 0, plain.fillColor);

        // A formatted row with no cells still shows its fill; an unformatted empty cell does not.
        check("empty formatted row fill", 0xFFD9D9D9, wb.styleAt(sh, 2, 3).fillColor);
        check("empty formatted row not bold", false, wb.styleAt(sh, 2, 3).bold);
        check("empty unformatted cell no fill", 0, wb.styleAt(sh, 1, 3).fillColor);

        System.out.println("style from file passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }
}
