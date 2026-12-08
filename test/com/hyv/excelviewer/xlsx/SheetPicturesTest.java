package com.hyv.excelviewer.xlsx;

import java.io.ByteArrayOutputStream;
import java.nio.charset.StandardCharsets;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.zip.ZipEntry;
import java.util.zip.ZipOutputStream;

/**
 * Host-JVM test for the pictures a sheet already has: plain embedded pictures anchored on the sheet are listed in reading
 * order; shapes, charts, groups, linked or missing pictures, and damaged or DTD parts are skipped without failing the
 * sheet. The parts are built in memory, so no sample file is needed. Run with test.sh.
 */
public final class SheetPicturesTest {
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

    static final byte[] PNG = {(byte) 0x89, 'P', 'N', 'G', 0x0D, 0x0A, 0x1A, 0x0A, 1, 2, 3, 4};
    static final byte[] JPEG = {(byte) 0xFF, (byte) 0xD8, (byte) 0xFF, (byte) 0xE0, 0, 16, 'J', 'F', 'I', 'F'};
    static final byte[] GIF = "GIF89a-small".getBytes(StandardCharsets.ISO_8859_1);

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

    static String rel(String id, String type, String target, boolean external) {
        return "<Relationship Id=\"" + id + "\" Type=\"" + REL + type + "\" Target=\"" + target + "\""
                + (external ? " TargetMode=\"External\"" : "") + "/>";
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

    static String pic(String embed) {
        return "<xdr:pic><xdr:nvPicPr><xdr:cNvPr id=\"2\" name=\"Picture\"/><xdr:cNvPicPr/></xdr:nvPicPr>"
                + "<xdr:blipFill><a:blip " + embed + "/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>"
                + "<xdr:spPr/></xdr:pic>";
    }

    static String drawing(String... anchors) {
        StringBuilder sb = new StringBuilder("<xdr:wsDr xmlns:xdr=\"" + XDR + "\" xmlns:a=\"" + A + "\" xmlns:r=\"" + R + "\">");
        for (String s : anchors) sb.append(s);
        return sb.append("</xdr:wsDr>").toString();
    }

    static final String SHEET = "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
            + "xmlns:r=\"" + R + "\"><sheetData><row r=\"1\"><c r=\"A1\"><v>1</v></c></row></sheetData>"
            + "<drawing r:id=\"rId1\"/></worksheet>";

    static final String SHEET_RELS = rels(rel("rId1", "drawing", "../drawings/drawing1.xml", false));

    /** The image relationships of the drawing: rId1 PNG, rId2 JPEG, rId3 missing part, rId4 text, rId5 GIF. */
    static final String DRAWING_RELS = rels(
            rel("rId1", "image", "../media/image1.png", false),
            rel("rId2", "image", "../media/image2.jpeg", false),
            rel("rId3", "image", "../media/missing.png", false),
            rel("rId4", "image", "../media/notes.txt", false),
            rel("rId5", "image", "../media/image3.gif", false));

    /** A drawing with plain pictures, and things that are not plain pictures: a shape, a chart, a group, a linked picture. */
    static final String FULL_DRAWING = drawing(
            // Picture at C3, plain embedded PNG rId1 is at the top of the sheet, JPEG here
            "<xdr:twoCellAnchor>" + from(2, 2) + pic("r:embed=\"rId2\"") + "<xdr:clientData/></xdr:twoCellAnchor>",
            // Picture at A1 (oneCellAnchor), PNG
            "<xdr:oneCellAnchor>" + from(0, 0) + pic("r:embed=\"rId1\"") + "<xdr:clientData/></xdr:oneCellAnchor>",
            // A shape with no picture
            "<xdr:twoCellAnchor>" + from(1, 1) + "<xdr:sp><xdr:nvSpPr><xdr:cNvPr id=\"3\" name=\"Shape\"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>",
            // A chart frame
            "<xdr:twoCellAnchor>" + from(4, 4) + "<xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr><xdr:cNvPr id=\"4\" name=\"Chart\"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>",
            // A group that holds a picture: groups are not plain pictures
            "<xdr:twoCellAnchor>" + from(5, 5) + "<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id=\"5\" name=\"Group\"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr/>" + pic("r:embed=\"rId1\"") + "</xdr:grpSp><xdr:clientData/></xdr:twoCellAnchor>",
            // A linked picture (external link, no embedded id)
            "<xdr:twoCellAnchor>" + from(6, 6) + pic("r:link=\"rId1\"") + "<xdr:clientData/></xdr:twoCellAnchor>",
            // A picture whose relationship points at a missing part
            "<xdr:twoCellAnchor>" + from(7, 7) + pic("r:embed=\"rId3\"") + "<xdr:clientData/></xdr:twoCellAnchor>",
            // A picture whose relationship points at a text file, not an image
            "<xdr:twoCellAnchor>" + from(8, 8) + pic("r:embed=\"rId4\"") + "<xdr:clientData/></xdr:twoCellAnchor>",
            // A position-less picture (absolute anchor), GIF: kept, listed last
            "<xdr:absoluteAnchor><xdr:pos x=\"0\" y=\"0\"/><xdr:ext cx=\"1\" cy=\"1\"/>" + pic("r:embed=\"rId5\"") + "<xdr:clientData/></xdr:absoluteAnchor>");

    static Map<String, byte[]> parts(String drawingXml, String drawingRels, String sheetRels) {
        Map<String, byte[]> m = new LinkedHashMap<>();
        if (sheetRels != null) m.put("xl/worksheets/_rels/sheet1.xml.rels", bytes(sheetRels));
        m.put("xl/worksheets/sheet1.xml", bytes(SHEET));
        if (drawingXml != null) m.put("xl/drawings/drawing1.xml", bytes(drawingXml));
        if (drawingRels != null) m.put("xl/drawings/_rels/drawing1.xml.rels", bytes(drawingRels));
        m.put("xl/media/image1.png", PNG);
        m.put("xl/media/image2.jpeg", JPEG);
        m.put("xl/media/notes.txt", bytes("just some text"));
        m.put("xl/media/image3.gif", GIF);
        return m;
    }

    public static void main(String[] args) throws Exception {
        // Anchor and relationship case: three plain pictures, in reading order, the position-less one last.
        List<SheetPictures.Picture> got = SheetPictures.read(parts(FULL_DRAWING, DRAWING_RELS, SHEET_RELS), "xl/worksheets/sheet1.xml");
        check("three plain pictures", 3, got.size());
        if (got.size() == 3) {
            check("first is A1", 0, got.get(0).row);
            check("first column A", 0, got.get(0).col);
            check("first part PNG", "xl/media/image1.png", got.get(0).part);
            check("first bytes are the stored PNG", true, java.util.Arrays.equals(PNG, got.get(0).bytes));
            check("second is C3", 2, got.get(1).row);
            check("second column C", 2, got.get(1).col);
            check("second part JPEG", "xl/media/image2.jpeg", got.get(1).part);
            check("third has no cell", -1, got.get(2).row);
            check("third part GIF", "xl/media/image3.gif", got.get(2).part);
        }

        // Missing image, non-image part, and a sheet without a drawing or without a drawing part.
        check("sheet with no rels file gives none", 0,
                SheetPictures.read(parts(FULL_DRAWING, DRAWING_RELS, null), "xl/worksheets/sheet1.xml").size());
        check("drawing part missing gives none", 0,
                SheetPictures.read(parts(null, DRAWING_RELS, SHEET_RELS), "xl/worksheets/sheet1.xml").size());
        String onlyMissing = drawing("<xdr:twoCellAnchor>" + from(0, 0) + pic("r:embed=\"rId3\"") + "<xdr:clientData/></xdr:twoCellAnchor>");
        check("only a missing image gives none", 0,
                SheetPictures.read(parts(onlyMissing, DRAWING_RELS, SHEET_RELS), "xl/worksheets/sheet1.xml").size());
        check("empty-sheet line", "لا توجد صور في هذه الورقة", SheetPictures.NONE);

        // A damaged drawing part is skipped; a DTD in a part is refused. Neither throws.
        String truncated = FULL_DRAWING.substring(0, FULL_DRAWING.length() / 2);
        check("truncated drawing gives none", 0,
                SheetPictures.read(parts(truncated, DRAWING_RELS, SHEET_RELS), "xl/worksheets/sheet1.xml").size());
        String dtd = "<!DOCTYPE wsDr [<!ENTITY x \"boom\">]>" + FULL_DRAWING;
        check("DTD drawing refused", 0,
                SheetPictures.read(parts(dtd, DRAWING_RELS, SHEET_RELS), "xl/worksheets/sheet1.xml").size());
        String dtdRels = "<!DOCTYPE Relationships [<!ENTITY x \"boom\">]>" + DRAWING_RELS;
        check("DTD relationships refused", 0,
                SheetPictures.read(parts(FULL_DRAWING, dtdRels, SHEET_RELS), "xl/worksheets/sheet1.xml").size());

        // A damaged picture is skipped on its own: bad bytes, an empty part, and one over the size limit.
        Map<String, byte[]> bad = parts(drawing(
                "<xdr:twoCellAnchor>" + from(0, 0) + pic("r:embed=\"rId4\"") + "<xdr:clientData/></xdr:twoCellAnchor>",
                "<xdr:twoCellAnchor>" + from(1, 0) + pic("r:embed=\"rId1\"") + "<xdr:clientData/></xdr:twoCellAnchor>"),
                DRAWING_RELS, SHEET_RELS);
        bad.put("xl/media/image1.png", new byte[0]);
        check("empty picture skipped", 0, SheetPictures.read(bad, "xl/worksheets/sheet1.xml").size());
        bad.put("xl/media/image1.png", PNG);
        List<SheetPictures.Picture> kept = SheetPictures.read(bad, "xl/worksheets/sheet1.xml");
        check("good picture kept beside a text one", 1, kept.size());
        byte[] big = new byte[SheetPictures.MAX_BYTES + 1];
        System.arraycopy(PNG, 0, big, 0, PNG.length);
        bad.put("xl/media/image1.png", big);
        check("picture over the size limit skipped", 0, SheetPictures.read(bad, "xl/worksheets/sheet1.xml").size());

        // The captions: Modern Standard Arabic digits, the position and the count.
        check("first caption", "الصورة ١ من ٣", SheetPictures.caption(0, 3));
        check("last caption", "الصورة ٣ من ٣", SheetPictures.caption(2, 3));
        check("two-digit caption", "الصورة ١٠ من ١٢", SheetPictures.caption(9, 12));

        // Through the workbook loader: a sheet with pictures opens with them; a damaged drawing still lets the sheet open.
        byte[] book = bookWith(FULL_DRAWING);
        Workbook wb = Workbook.load(book);
        check("picture sheet opens", 1, wb.sheets.size());
        check("workbook sheet lists three pictures", 3, wb.sheets.get(0).pictures.size());
        check("cell still there beside pictures", true, wb.sheets.get(0).cell(0, 0) != null);
        Workbook damaged = Workbook.load(bookWith(truncated));
        check("damaged drawing, sheet still opens", 1, damaged.sheets.size());
        check("damaged drawing, no pictures", 0, damaged.sheets.get(0).pictures.size());
        check("plain sheet has no pictures", 0, Workbook.load(bookWith(null)).sheets.get(0).pictures.size());

        System.out.println("pictures passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }

    /** A one-sheet workbook; the drawing part is written only when given. */
    static byte[] bookWith(String drawingXml) throws Exception {
        String wb = "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"" + R + "\">"
                + "<sheets><sheet name=\"Main\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>";
        String wbRels = rels(rel("rId1", "worksheet", "worksheets/sheet1.xml", false));
        Object[] items = {
                "xl/workbook.xml", wb,
                "xl/_rels/workbook.xml.rels", wbRels,
                "xl/worksheets/sheet1.xml", SHEET,
                "xl/worksheets/_rels/sheet1.xml.rels", SHEET_RELS,
                "xl/drawings/_rels/drawing1.xml.rels", DRAWING_RELS,
                "xl/media/image1.png", PNG,
                "xl/media/image2.jpeg", JPEG,
                "xl/media/notes.txt", "just some text",
                "xl/media/image3.gif", GIF};
        java.util.List<Object> all = new java.util.ArrayList<>(java.util.Arrays.asList(items));
        if (drawingXml != null) {
            all.add("xl/drawings/drawing1.xml");
            all.add(drawingXml);
        }
        return zip(all.toArray());
    }
}
