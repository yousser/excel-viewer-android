package com.hyv.excelviewer.xlsx;

import java.io.ByteArrayOutputStream;
import java.nio.charset.StandardCharsets;
import java.util.zip.ZipEntry;
import java.util.zip.ZipOutputStream;

/**
 * Host-JVM test for reading notes (legacy comments) and hyperlinks of a sheet, and for hidden sheets. The workbook is
 * built in memory, so no sample file is needed. A link is kept as text only; a broken notes part leaves the sheet open
 * with no notes. Run with test.sh.
 */
public final class NotesLinksTest {
    static int failures = 0, passes = 0;

    static void check(String name, Object expected, Object actual) {
        boolean ok = expected == null ? actual == null : expected.equals(actual);
        if (ok) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": expected [" + expected + "] got [" + actual + "]");
        }
    }

    static final String NS = "xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
            + "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"";
    static final String REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";

    static byte[] zip(String... parts) throws Exception {
        ByteArrayOutputStream bo = new ByteArrayOutputStream();
        try (ZipOutputStream z = new ZipOutputStream(bo)) {
            for (int i = 0; i < parts.length; i += 2) {
                z.putNextEntry(new ZipEntry(parts[i]));
                z.write(parts[i + 1].getBytes(StandardCharsets.UTF_8));
                z.closeEntry();
            }
        }
        return bo.toByteArray();
    }

    /** A workbook with one visible sheet, one hidden sheet, and the given notes and links parts for the visible sheet. */
    static byte[] book(String commentsXml, String sheetRelsExtra, String hyperlinks) throws Exception {
        String wb = "<workbook " + NS + "><sheets>"
                + "<sheet name=\"Main\" sheetId=\"1\" r:id=\"rId1\"/>"
                + "<sheet name=\"Spare\" sheetId=\"2\" state=\"hidden\" r:id=\"rId2\"/>"
                + "</sheets></workbook>";
        String wbRels = "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
                + "<Relationship Id=\"rId1\" Type=\"" + REL + "worksheet\" Target=\"worksheets/sheet1.xml\"/>"
                + "<Relationship Id=\"rId2\" Type=\"" + REL + "worksheet\" Target=\"worksheets/sheet2.xml\"/>"
                + "</Relationships>";
        String sheet1 = "<worksheet " + NS + "><sheetData>"
                + "<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t>أ</t></is></c><c r=\"B1\"><v>5</v></c></row>"
                + "<row r=\"2\"><c r=\"B2\"><v>7</v></c><c r=\"C3\"><v>9</v></c></row>"
                + "</sheetData>" + (hyperlinks == null ? "" : hyperlinks) + "</worksheet>";
        String sheet2 = "<worksheet " + NS + "><sheetData><row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t>ب</t></is></c></row></sheetData></worksheet>";
        String sheetRels = "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
                + (commentsXml == null ? "" : "<Relationship Id=\"rId1\" Type=\"" + REL + "comments\" Target=\"../comments1.xml\"/>")
                + (sheetRelsExtra == null ? "" : sheetRelsExtra)
                + "</Relationships>";
        return zip("xl/workbook.xml", wb, "xl/_rels/workbook.xml.rels", wbRels,
                "xl/worksheets/sheet1.xml", sheet1, "xl/worksheets/sheet2.xml", sheet2,
                "xl/worksheets/_rels/sheet1.xml.rels", sheetRels,
                "xl/comments1.xml", commentsXml == null ? "" : commentsXml);
    }

    static final String COMMENTS = "<comments " + NS + "><authorList><author>Reviewer</author></authorList><commentList>"
            + "<comment ref=\"A1\" authorId=\"0\"><text><r><t>first note</t></r></text></comment>"
            + "<comment ref=\"B2\" authorId=\"0\"><text><t>second note</t></text></comment>"
            + "<comment ref=\"C3\" authorId=\"0\"><text><t>   </t></text></comment>"
            + "</commentList></comments>";

    static final String LINKS = "<hyperlinks>"
            + "<hyperlink ref=\"B1\" r:id=\"rId2\" display=\"report\"/>"
            + "<hyperlink ref=\"A2:A3\" location=\"Spare!A1\"/>"
            + "</hyperlinks>";

    static final String LINK_RELS = "<Relationship Id=\"rId2\" Type=\"" + REL + "hyperlink\" "
            + "Target=\"https://example.com/report\" TargetMode=\"External\"/>";

    public static void main(String[] args) throws Exception {
        // Notes and links of the visible sheet.
        Workbook wb = Workbook.load(book(COMMENTS, LINK_RELS, LINKS));
        check("two sheets listed", 1, wb.sheets.size());
        check("one hidden sheet", 1, wb.hiddenSheets.size());
        Workbook.Sheet main = wb.sheets.get(0);
        check("note A1", "first note", main.notes.get(Workbook.key(0, 0)));
        check("note B2", "second note", main.notes.get(Workbook.key(1, 1)));
        check("blank note ignored", null, main.notes.get(Workbook.key(2, 2)));
        check("no note on empty cell", null, main.notes.get(Workbook.key(4, 4)));
        check("link B1 is the target text", "https://example.com/report", main.links.get(Workbook.key(0, 1)));
        check("link on a range starts at its first cell", "داخل الملف: Spare!A1", main.links.get(Workbook.key(1, 0)));
        check("no link on a cell with none", null, main.links.get(Workbook.key(0, 0)));
        check("cell value untouched by notes", "أ", main.cell(0, 0).text);

        // A visible sheet with no notes or links gets empty lists.
        Workbook plain = Workbook.load(book(null, null, null));
        check("plain sheet has no notes", 0, plain.sheets.get(0).notes.size());
        check("plain sheet has no links", 0, plain.sheets.get(0).links.size());

        // A broken notes part does not stop the file from opening.
        Workbook broken = Workbook.load(book("<comments " + NS + "><commentList><comment ref=\"A1\"", LINK_RELS, LINKS));
        check("broken notes still open", 1, broken.sheets.size());
        check("broken notes leave no notes", 0, broken.sheets.get(0).notes.size());
        check("links still read beside broken notes", "https://example.com/report", broken.sheets.get(0).links.get(Workbook.key(0, 1)));

        // A notes part that declares a DTD is refused, and the file still opens.
        String dtd = "<!DOCTYPE comments [<!ENTITY x \"boom\">]><comments " + NS + "/>";
        Workbook refused = Workbook.load(book(dtd, null, null));
        check("DTD notes refused, file opens", 0, refused.sheets.get(0).notes.size());

        // Long note text is cut and marked.
        StringBuilder longText = new StringBuilder();
        for (int i = 0; i < Workbook.TEXT_LIMIT + 500; i++) longText.append('x');
        String longNote = "<comments " + NS + "><commentList><comment ref=\"D4\"><text><t>" + longText + "</t></text></comment></commentList></comments>";
        Workbook lw = Workbook.load(book(longNote, null, null));
        String got = lw.sheets.get(0).notes.get(Workbook.key(3, 3));
        check("long note cut to the limit plus a mark", Workbook.TEXT_LIMIT + 1, got == null ? -1 : got.length());

        // Hidden sheets: the hidden one is kept apart until it is shown in the app, and the file is not changed.
        int at = wb.revealSheet(0);
        check("reveal returns the new index", 1, at);
        check("reveal moves the sheet to the visible list", 2, wb.sheets.size());
        check("revealed sheet name", "Spare", wb.sheets.get(1).name);
        check("nothing left hidden", 0, wb.hiddenSheets.size());
        check("reveal with no hidden sheet", -1, wb.revealSheet(0));

        System.out.println("notes and links passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }
}
