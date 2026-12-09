package com.hyv.excelviewer.docx;

import com.hyv.excelviewer.docx.DocxReader.Block;
import com.hyv.excelviewer.docx.DocxReader.Content;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.util.LinkedHashMap;
import java.util.Map;
import java.util.zip.ZipEntry;
import java.util.zip.ZipOutputStream;

/** Host checks for the formatting the page view needs: alignment, indents, sizes, lists, breaks, pages, widths, pictures. */
public final class DocxLayoutTest {
    private static int failed = 0;

    private static void check(boolean ok, String what) {
        if (!ok) {
            failed++;
            System.out.println("FAIL: " + what);
        }
    }

    private static final String W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static final String HEAD = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
            + "<w:document xmlns:w=\"" + W + "\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><w:body>";
    private static final String TAIL = "</w:body></w:document>";

    private static byte[] zip(Map<String, byte[]> parts) throws IOException {
        ByteArrayOutputStream bo = new ByteArrayOutputStream();
        try (ZipOutputStream zo = new ZipOutputStream(bo)) {
            for (Map.Entry<String, byte[]> e : parts.entrySet()) {
                zo.putNextEntry(new ZipEntry(e.getKey()));
                zo.write(e.getValue());
                zo.closeEntry();
            }
        }
        return bo.toByteArray();
    }

    private static byte[] utf8(String s) {
        return s.getBytes(StandardCharsets.UTF_8);
    }

    /** A docx with the body markup and optional extra parts (numbering, relations, media). */
    private static byte[] docx(String body, Map<String, byte[]> extra) throws IOException {
        Map<String, byte[]> parts = new LinkedHashMap<>();
        parts.put(DocxReader.DOCUMENT_PART, utf8(HEAD + body + TAIL));
        if (extra != null) parts.putAll(extra);
        return zip(parts);
    }

    private static Content read(String body, Map<String, byte[]> extra) throws IOException {
        return DocxReader.read(docx(body, extra));
    }

    private static Content read(String body) throws IOException {
        return read(body, null);
    }

    private static final String NUMBERING = "<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:numbering xmlns:w=\"" + W + "\">"
            + "<w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%1.\"/></w:lvl>"
            + "<w:lvl w:ilvl=\"1\"><w:numFmt w:val=\"lowerLetter\"/><w:lvlText w:val=\"%2)\"/></w:lvl></w:abstractNum>"
            + "<w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>";

    private static String item(int numId, int level, String text) {
        return "<w:p><w:pPr><w:numPr><w:ilvl w:val=\"" + level + "\"/><w:numId w:val=\"" + numId + "\"/></w:numPr></w:pPr>"
                + "<w:r><w:t>" + text + "</w:t></w:r></w:p>";
    }

    private static String para(String pPr, String text) {
        return "<w:p>" + (pPr == null ? "" : "<w:pPr>" + pPr + "</w:pPr>") + "<w:r><w:t>" + text + "</w:t></w:r></w:p>";
    }

    public static void main(String[] args) throws IOException {
        // Alignment, indent and text size of a paragraph.
        Content a = read(para("<w:jc w:val=\"center\"/><w:ind w:left=\"720\"/>", "Mid")
                + "<w:p><w:pPr><w:jc w:val=\"right\"/></w:pPr><w:r><w:rPr><w:sz w:val=\"28\"/></w:rPr><w:t>Right</w:t></w:r></w:p>"
                + para("<w:jc w:val=\"both\"/>", "Justified"));
        Block mid = a.blocks.get(0);
        check(mid.align == 1 && mid.indentTw == 720 && mid.sizeHalfPt == 0, "centred paragraph with indent");
        Block right = a.blocks.get(1);
        check(right.align == 2 && right.sizeHalfPt == 28, "right paragraph with a 14 pt run");
        check(a.blocks.get(2).align == 3, "justified paragraph");

        // Page size and margins from the last section.
        Content pg = read(para(null, "x")
                + "<w:sectPr><w:pgSz w:w=\"12240\" w:h=\"15840\"/><w:pgMar w:top=\"1080\" w:right=\"1800\" w:bottom=\"1080\" w:left=\"1800\"/></w:sectPr>");
        check(pg.page.widthTw == 12240 && pg.page.heightTw == 15840, "page size from the section");
        check(pg.page.topTw == 1080 && pg.page.leftTw == 1800 && pg.page.rightTw == 1800, "margins from the section");
        Content noPage = read(para(null, "x"));
        check(noPage.page.widthTw == 11906 && noPage.page.leftTw == 1440, "no section gives the standard page");

        // Page breaks: a page break run starts the next block; so does page break before, and a section break.
        Content br = read("<w:p><w:r><w:br w:type=\"page\"/></w:r></w:p>" + para(null, "Second")
                + para("<w:pageBreakBefore/>", "Third") + "<w:p><w:pPr><w:sectPr/></w:pPr></w:p>" + para(null, "Fifth"));
        check(!br.blocks.get(0).pageBreakBefore, "first block does not start a page");
        check(br.blocks.get(1).pageBreakBefore, "block after a page break run starts a page");
        check(!br.blocks.get(1).text.contains("\n"), "a page break is not shown as a line break");
        check(br.blocks.get(2).pageBreakBefore, "pageBreakBefore starts a page");
        check(br.blocks.get(4).pageBreakBefore, "block after a section break starts a page");

        // Lists: decimal items count up, a deeper level has its own letters, a list with no definition shows dots.
        Map<String, byte[]> num = new LinkedHashMap<>();
        num.put("word/numbering.xml", utf8(NUMBERING));
        Content lists = read(item(1, 0, "One") + item(1, 1, "Sub") + item(1, 0, "Two") + item(2, 0, "Dot"), num);
        check("1.".equals(lists.blocks.get(0).listMarker), "first list item is 1.");
        check("a)".equals(lists.blocks.get(1).listMarker), "deeper item is a)");
        check("2.".equals(lists.blocks.get(2).listMarker), "next top item is 2.");
        check(lists.blocks.get(1).indentTw > lists.blocks.get(0).indentTw, "deeper item is indented more");
        check(lists.blocks.get(3).listMarker != null && !lists.blocks.get(3).listMarker.isEmpty(), "undefined list shows a dot");
        check(read(para(null, "plain")).blocks.get(0).listMarker == null, "a plain paragraph is not a list item");

        // Table column widths from the grid.
        Content tbl = read("<w:tbl><w:tblGrid><w:gridCol w:w=\"2880\"/><w:gridCol w:w=\"1440\"/></w:tblGrid>"
                + "<w:tr><w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"
                + "<w:p><w:r><w:br w:type=\"page\"/></w:r></w:p>"
                + "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>C</w:t></w:r></w:p></w:tc></w:tr></w:tbl>");
        Block t = tbl.blocks.get(0);
        check(t.isTable() && t.columnWidthsTw.size() == 2 && t.columnWidthsTw.get(0) == 2880, "table grid widths");
        check(t.rows.get(0).get(1).equals("B"), "table cell text kept");
        check(tbl.blocks.get(2).columnWidthsTw.isEmpty(), "table without a grid has no widths");
        check(tbl.blocks.get(2).pageBreakBefore, "a table after a page break starts a page");

        // A picture keeps its size in EMU, and its media part is read.
        Map<String, byte[]> pic = new LinkedHashMap<>();
        pic.put("word/_rels/document.xml.rels", utf8("<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
                + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
                + "<Relationship Id=\"rId5\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"media/image1.png\"/>"
                + "</Relationships>"));
        byte[] png = new byte[64];
        byte[] sig = {(byte) 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A};
        System.arraycopy(sig, 0, png, 0, sig.length);
        pic.put("word/media/image1.png", png);
        String drawing = "<w:p><w:r><w:drawing><wp:inline xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\""
                + " xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
                + "<wp:extent cx=\"1270000\" cy=\"635000\"/><a:graphic><a:graphicData><a:blip r:embed=\"rId5\"/></a:graphicData></a:graphic>"
                + "</wp:inline></w:drawing></w:r></w:p>";
        Content pics = read(drawing, pic);
        DocxImages.Picture p = pics.blocks.get(0).pictures.get(0);
        check(p.status == DocxImages.Status.SHOW, "picture is shown");
        check(p.cx == 1270000L && p.cy == 635000L, "picture extent is read");

        if (failed > 0) {
            System.out.println("DocxLayoutTest failed " + failed);
            System.exit(1);
        }
        System.out.println("DocxLayoutTest: all checks passed");
    }
}
