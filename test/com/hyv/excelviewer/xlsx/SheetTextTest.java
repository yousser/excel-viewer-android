package com.hyv.excelviewer.xlsx;

import java.io.ByteArrayOutputStream;
import java.nio.charset.StandardCharsets;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.zip.ZipEntry;
import java.util.zip.ZipOutputStream;

/**
 * Host-JVM test for the text boxes and shapes with text that a sheet already has: a text box with text is listed as a text
 * box, a shape with text as a shape; a shape with no text, a picture, a chart, a group and a damaged or DTD part are skipped
 * without failing the sheet. Captions, the empty-sheet lines and the length and count caps are checked too. The parts are built
 * in memory, so no sample file is needed. Run with test.sh.
 */
public final class SheetTextTest {
    static int failures = 0, passes = 0;

    static void check(String name, Object expected, Object actual) {
        boolean ok = expected == null ? actual == null : expected.equals(actual);
        if (ok) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": expected [" + expected + "] got [" + actual + "]");
        }
    }

    static final String XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
    static final String A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    static final String R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    static final String REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
    static final String PKG = "http://schemas.openxmlformats.org/package/2006/relationships";
    static final String SHEET_PATH = "xl/worksheets/sheet1.xml";
    static final String DRAWING_PART = "xl/drawings/drawing1.xml";

    static byte[] bytes(String s) { return s.getBytes(StandardCharsets.UTF_8); }

    /** A zip from name and content pairs; the content is a String (UTF-8) or a byte array. */
    static byte[] zip(Object... parts) throws Exception {
        ByteArrayOutputStream bo = new ByteArrayOutputStream();
        try (ZipOutputStream z = new ZipOutputStream(bo)) {
            for (int i = 0; i < parts.length; i += 2) {
                z.putNextEntry(new ZipEntry((String) parts[i]));
                Object v = parts[i + 1];
                z.write(v instanceof byte[] ? (byte[]) v : bytes((String) v));
                z.closeEntry();
            }
        }
        return bo.toByteArray();
    }

    static String rel(String id, String type, String target) {
        return "<Relationship Id=\"" + id + "\" Type=\"" + REL + type + "\" Target=\"" + target + "\"/>";
    }

    static String rels(String... items) {
        StringBuilder sb = new StringBuilder("<Relationships xmlns=\"" + PKG + "\">");
        for (String s : items) sb.append(s);
        return sb.append("</Relationships>").toString();
    }

    static String from(int col, int row) {
        return "<xdr:from><xdr:col>" + col + "</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>" + row
                + "</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>";
    }

    /** A shape with the given text paragraphs; txBox marks it as a text box. Null paragraphs give a shape with no txBody. */
    static String shape(String name, boolean txBox, String... paragraphs) {
        StringBuilder body = new StringBuilder();
        if (paragraphs != null) {
            body.append("<xdr:txBody><a:bodyPr/><a:lstStyle/>");
            for (String p : paragraphs) {
                body.append("<a:p>");
                if (p != null && !p.isEmpty()) body.append("<a:r><a:rPr lang=\"ar-SA\"/><a:t>").append(p).append("</a:t></a:r>");
                body.append("<a:endParaRPr lang=\"ar-SA\"/></a:p>");
            }
            body.append("</xdr:txBody>");
        }
        return "<xdr:sp macro=\"\" textlink=\"\"><xdr:nvSpPr><xdr:cNvPr id=\"2\" name=\"" + name + "\"/><xdr:cNvSpPr"
                + (txBox ? " txBox=\"1\"" : "") + "/></xdr:nvSpPr><xdr:spPr/>" + body + "</xdr:sp>";
    }

    static String anchor(int col, int row, String content) {
        return "<xdr:twoCellAnchor>" + from(col, row) + content + "<xdr:clientData/></xdr:twoCellAnchor>";
    }

    static String drawing(String... anchors) {
        StringBuilder sb = new StringBuilder("<xdr:wsDr xmlns:xdr=\"" + XDR + "\" xmlns:a=\"" + A + "\" xmlns:r=\"" + R + "\">");
        for (String s : anchors) sb.append(s);
        return sb.append("</xdr:wsDr>").toString();
    }

    static final String SHEET = "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
            + "xmlns:r=\"" + R + "\"><sheetData><row r=\"1\"><c r=\"A1\"><v>1</v></c></row></sheetData>"
            + "<drawing r:id=\"rId1\"/></worksheet>";

    static final String SHEET_RELS = rels(rel("rId1", "drawing", "../drawings/drawing1.xml"));

    /** A drawing with a text box at C3, a shape with text at A1, and things that are not text: an empty shape, a picture,
     *  a chart, a group with text inside, and an absolute-position text box at the end. */
    static final String FULL_DRAWING = drawing(
            anchor(2, 2, shape("TextBox 1", true, "نص المربع", "السطر الثاني")),
            anchor(0, 0, shape("Shape 2", false, "شكل فيه كلام")),
            anchor(1, 1, shape("Shape 3", false, (String) null)),
            anchor(3, 3, shape("Shape 4", false, "", "")),
            anchor(4, 4, "<xdr:pic><xdr:nvPicPr><xdr:cNvPr id=\"5\" name=\"Picture\"/><xdr:cNvPicPr/></xdr:nvPicPr>"
                    + "<xdr:blipFill><a:blip r:embed=\"rId9\"/></xdr:blipFill><xdr:spPr/></xdr:pic>"),
            anchor(5, 5, "<xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr><xdr:cNvPr id=\"6\" name=\"Chart\"/>"
                    + "<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/></xdr:graphicFrame>"),
            anchor(6, 6, "<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id=\"7\" name=\"Group\"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>"
                    + "<xdr:grpSpPr/>" + shape("Inside", true, "داخل مجموعة") + "</xdr:grpSp>"),
            "<xdr:absoluteAnchor><xdr:pos x=\"0\" y=\"0\"/><xdr:ext cx=\"1\" cy=\"1\"/>"
                    + shape("TextBox 8", true, "بلا موضع") + "<xdr:clientData/></xdr:absoluteAnchor>");

    static Map<String, byte[]> parts(String drawingXml) {
        Map<String, byte[]> m = new LinkedHashMap<>();
        m.put("xl/worksheets/_rels/sheet1.xml.rels", bytes(SHEET_RELS));
        m.put(SHEET_PATH, bytes(SHEET));
        if (drawingXml != null) m.put(DRAWING_PART, bytes(drawingXml));
        return m;
    }

    static List<SheetText.Item> read(String drawingXml) {
        return SheetText.read(parts(drawingXml), SHEET_PATH);
    }

    public static void main(String[] args) throws Exception {
        // A text box with text, a shape with text, and the skipped things. Reading order: A1 shape, C3 text box, then the
        // position-less text box last.
        List<SheetText.Item> got = read(FULL_DRAWING);
        check("three items with text", 3, got.size());
        if (got.size() == 3) {
            SheetText.Item shape = got.get(0), box = got.get(1), abs = got.get(2);
            check("first is a shape", SheetText.Kind.SHAPE, shape.kind);
            check("shape at A1 row", 0, shape.row);
            check("shape at A1 column", 0, shape.col);
            check("shape text", "شكل فيه كلام", shape.text);
            check("shape drawing part", DRAWING_PART, shape.part);
            check("second is a text box", SheetText.Kind.TEXT_BOX, box.kind);
            check("text box at C3 row", 2, box.row);
            check("text box at C3 column", 2, box.col);
            check("text box keeps its two lines", "نص المربع\nالسطر الثاني", box.text);
            check("text box drawing part", DRAWING_PART, box.part);
            check("third has no cell", -1, abs.row);
            check("third is a text box", SheetText.Kind.TEXT_BOX, abs.kind);
            check("third text", "بلا موضع", abs.text);
        }

        // A text box with text, on its own, is listed as a text box and nothing else.
        List<SheetText.Item> boxOnly = read(drawing(anchor(0, 0, shape("TextBox 1", true, "مربع واحد"))));
        check("text box alone is one item", 1, boxOnly.size());
        check("text box alone kind", SheetText.Kind.TEXT_BOX, boxOnly.get(0).kind);
        check("ofKind text boxes", 2, SheetText.ofKind(got, SheetText.Kind.TEXT_BOX).size());
        check("ofKind shapes", 1, SheetText.ofKind(got, SheetText.Kind.SHAPE).size());

        // A shape with no text is skipped; so are a picture, a chart and a group on their own.
        check("empty shape skipped", 0, read(drawing(anchor(0, 0, shape("Shape", false, (String) null)))).size());
        check("shape with no text body skipped", 0, read(drawing(anchor(0, 0, shape("Bare", false, (String[]) null)))).size());
        check("empty paragraphs skipped", 0, read(drawing(anchor(0, 0, shape("Shape", false, "", "  ")))).size());
        check("group with text skipped as a group", 0,
                read(drawing(anchor(0, 0, "<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id=\"7\" name=\"G\"/><xdr:cNvGrpSpPr/>"
                        + "</xdr:nvGrpSpPr><xdr:grpSpPr/>" + shape("In", true, "داخل") + "</xdr:grpSp>"))).size());
        check("drawing with only a picture gives none", 0,
                read(drawing(anchor(0, 0, "<xdr:pic><xdr:nvPicPr><xdr:cNvPr id=\"5\" name=\"P\"/><xdr:cNvPicPr/></xdr:nvPicPr>"
                        + "<xdr:blipFill><a:blip r:embed=\"rId9\"/></xdr:blipFill><xdr:spPr/></xdr:pic>"))).size());

        // Alternate-content wrapping counts a text box once, from the first branch.
        String wrapped = drawing("<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\">"
                + "<mc:Choice Requires=\"a14\">" + anchor(0, 0, shape("TextBox 1", true, "مرة واحدة")) + "</mc:Choice>"
                + "<mc:Fallback>" + anchor(0, 0, shape("TextBox 1", true, "مرة واحدة")) + "</mc:Fallback>"
                + "</mc:AlternateContent>");
        check("wrapped text box counted once", 1, read(wrapped).size());

        // No sheet relationships, no drawing part, or no drawing relationship: nothing, and no exception.
        Map<String, byte[]> noRels = parts(FULL_DRAWING);
        noRels.remove("xl/worksheets/_rels/sheet1.xml.rels");
        check("sheet with no rels gives none", 0, SheetText.read(noRels, SHEET_PATH).size());
        check("drawing part missing gives none", 0, read(null).size());
        check("null entries give none", 0, SheetText.read(null, SHEET_PATH).size());

        // A damaged drawing is skipped; a DTD in the drawing is refused. Neither throws, and the other sheets are unaffected.
        String truncated = FULL_DRAWING.substring(0, FULL_DRAWING.length() / 2);
        check("truncated drawing gives none", 0, read(truncated).size());
        check("DTD drawing refused", 0, read("<!DOCTYPE wsDr [<!ENTITY x \"boom\">]>" + FULL_DRAWING).size());

        // Caps: at most 100 items per sheet, and at most 2000 characters per item (the cut ends with an ellipsis).
        StringBuilder many = new StringBuilder();
        for (int i = 0; i < SheetText.MAX_ITEMS + 5; i++) many.append(anchor(0, i, shape("TextBox " + i, true, "رقم " + i)));
        check("items capped at 100", SheetText.MAX_ITEMS, read(drawing(many.toString())).size());
        String longText = repeat("ك", SheetText.MAX_CHARS + 500);
        List<SheetText.Item> long1 = read(drawing(anchor(0, 0, shape("TextBox", true, longText))));
        check("long text kept", 1, long1.size());
        if (long1.size() == 1) {
            check("long text cut to the cap plus an ellipsis", SheetText.MAX_CHARS + 1, long1.get(0).text.codePointCount(0, long1.get(0).text.length()));
            check("long text ends with an ellipsis", true, long1.get(0).text.endsWith("…"));
        }
        check("text at the cap is not cut", SheetText.MAX_CHARS,
                SheetText.cleanText(repeat("ك", SheetText.MAX_CHARS)).length());

        // Control characters are dropped, tabs become spaces, and surrounding blanks go.
        check("control characters dropped", "a b c", SheetText.cleanText("\u0007a\tb c\u0000 "));

        // The captions use Modern Standard Arabic digits and the kind's name.
        check("text box caption", "مربع النص ١ من ٢", SheetText.caption(SheetText.Kind.TEXT_BOX, 0, 2));
        check("shape caption", "الشكل ٣ من ١٠", SheetText.caption(SheetText.Kind.SHAPE, 2, 10));
        check("no text box line", "لا توجد مربعات نص في هذه الورقة", SheetText.none(SheetText.Kind.TEXT_BOX));
        check("no shape line", "لا توجد أشكال تحتوي على نص في هذه الورقة", SheetText.none(SheetText.Kind.SHAPE));

        // Through the workbook loader: the sheet opens with its text; a damaged drawing still lets the sheet open.
        Workbook wb = Workbook.load(bookWith(FULL_DRAWING));
        check("text sheet opens", 1, wb.sheets.size());
        check("workbook sheet lists three texts", 3, wb.sheets.get(0).texts.size());
        check("cell still there beside texts", true, wb.sheets.get(0).cell(0, 0) != null);
        Workbook damaged = Workbook.load(bookWith(truncated));
        check("damaged drawing, sheet still opens", 1, damaged.sheets.size());
        check("damaged drawing, no texts", 0, damaged.sheets.get(0).texts.size());
        check("plain sheet has no texts", 0, Workbook.load(bookWith(null)).sheets.get(0).texts.size());

        System.out.println("sheet text passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }

    static String repeat(String s, int n) {
        StringBuilder sb = new StringBuilder();
        for (int i = 0; i < n; i++) sb.append(s);
        return sb.toString();
    }

    /** A one-sheet workbook; the drawing part is written only when given. */
    static byte[] bookWith(String drawingXml) throws Exception {
        String wb = "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"" + R + "\">"
                + "<sheets><sheet name=\"Main\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>";
        String wbRels = rels(rel("rId1", "worksheet", "worksheets/sheet1.xml"));
        java.util.List<Object> all = new java.util.ArrayList<>(java.util.Arrays.asList(
                "xl/workbook.xml", wb,
                "xl/_rels/workbook.xml.rels", wbRels,
                "xl/worksheets/sheet1.xml", SHEET,
                "xl/worksheets/_rels/sheet1.xml.rels", SHEET_RELS));
        if (drawingXml != null) {
            all.add(DRAWING_PART);
            all.add(drawingXml);
        }
        return zip(all.toArray());
    }
}
