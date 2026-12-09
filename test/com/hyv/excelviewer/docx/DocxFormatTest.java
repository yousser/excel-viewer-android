package com.hyv.excelviewer.docx;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.util.LinkedHashMap;
import java.util.Map;
import java.util.zip.ZipEntry;
import java.util.zip.ZipInputStream;
import java.util.zip.ZipOutputStream;

/** Checks the Word editor's tables, page breaks, blank pages and formatting on small synthetic docx files, with undo. */
public final class DocxFormatTest {

    private static int failed = 0;

    private static void check(boolean ok, String what) {
        if (!ok) {
            failed++;
            System.out.println("FAIL: " + what);
        }
    }

    private static final String W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static final String HEAD = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
            + "<w:document xmlns:w=\"" + W + "\"><w:body>";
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

    private static byte[] docx(String bodyXml) throws IOException {
        Map<String, byte[]> parts = new LinkedHashMap<>();
        parts.put(DocxReader.DOCUMENT_PART, (HEAD + bodyXml + TAIL).getBytes(StandardCharsets.UTF_8));
        return zip(parts);
    }

    private static String para(String text) {
        return "<w:p><w:r><w:t>" + text + "</w:t></w:r></w:p>";
    }

    /** A docx with the package parts the notes, headers and footers need, and a section at the end of the body. */
    private static byte[] fullDocx(String bodyXml) throws IOException {
        Map<String, byte[]> parts = new LinkedHashMap<>();
        String sect = "<w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\""
                + " w:left=\"1440\" w:header=\"708\" w:footer=\"708\" w:gutter=\"0\"/></w:sectPr>";
        parts.put(DocxReader.DOCUMENT_PART, (HEAD + bodyXml + sect + TAIL).getBytes(StandardCharsets.UTF_8));
        parts.put("[Content_Types].xml", ("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
                + "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
                + "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
                + "<Default Extension=\"xml\" ContentType=\"application/xml\"/>"
                + "<Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument"
                + ".wordprocessingml.document.main+xml\"/>"
                + "</Types>").getBytes(StandardCharsets.UTF_8));
        parts.put("word/_rels/document.xml.rels", ("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
                + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"></Relationships>")
                .getBytes(StandardCharsets.UTF_8));
        return zip(parts);
    }

    /** The main document part of a docx, as text. */
    private static String documentXml(byte[] data) throws IOException {
        return partXml(data, DocxReader.DOCUMENT_PART);
    }

    /** One part of a docx, as text; empty when the part is not there. */
    private static String partXml(byte[] data, String wanted) throws IOException {
        try (ZipInputStream zin = new ZipInputStream(new ByteArrayInputStream(data))) {
            ZipEntry e;
            while ((e = zin.getNextEntry()) != null) {
                if (!e.getName().equals(wanted)) continue;
                ByteArrayOutputStream bo = new ByteArrayOutputStream();
                byte[] buf = new byte[8192];
                int n;
                while ((n = zin.read(buf)) > 0) bo.write(buf, 0, n);
                return new String(bo.toByteArray(), StandardCharsets.UTF_8);
            }
        }
        return "";
    }

    private static int countOf(String s, String part) {
        int n = 0;
        for (int at = s.indexOf(part); at >= 0; at = s.indexOf(part, at + part.length())) n++;
        return n;
    }

    public static void main(String[] args) throws IOException {
        String base = para("First") + "<w:p><w:r><w:rPr><w:sz w:val=\"24\"/></w:rPr><w:t>Second</w:t></w:r></w:p>"
                + "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/><w:gridCol/></w:tblGrid><w:tr>"
                + "<w:tc><w:p><w:r><w:t>a</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>b</w:t></w:r></w:p></w:tc>"
                + "</w:tr></w:tbl>";
        byte[] original = docx(base);

        // Tables: a new table sits after the block, with empty cells, and a paragraph after it.
        DocxEdit ed = DocxEdit.open(original);
        int t = ed.addTableAfter(0, 2, 3);
        check(t == 1 && ed.isTable(1), "new table is the block after the paragraph");
        check(ed.blockCount() == 5, "table adds a table and one paragraph after it");
        check(ed.tableRows(1).size() == 2 && ed.tableRows(1).get(0).size() == 3, "new table is two rows of three cells");
        check(ed.tableRows(1).get(1).get(2).isEmpty(), "new table cells are empty");
        byte[] withTable = ed.toBytes();
        check(countOf(documentXml(withTable), "<w:tbl>") == 2, "saved copy has both tables");
        check(DocxReader.read(withTable).blocks.size() == 5, "saved copy with the new table re-reads");
        ed.undo();
        check(ed.blockCount() == 3 && !ed.isTable(1), "undo removes the new table and its paragraph");
        check(countOf(documentXml(ed.toBytes()), "<w:tbl>") == 1, "after undo the copy has one table again");

        // Refused sizes.
        try {
            DocxEdit.open(original).addTableAfter(0, 0, 2);
            check(false, "a table with no rows must be refused");
        } catch (DocxEdit.EditException e) {
            check(e.getMessage() != null, "table size refusal has a reason");
        }

        // Page break: its own paragraph with a page break, after the block.
        ed = DocxEdit.open(original);
        int pb = ed.addPageBreakAfter(1);
        check(pb == 2 && ed.blockCount() == 4, "page break paragraph is inserted after block 1");
        check(countOf(documentXml(ed.toBytes()), "<w:br w:type=\"page\"/>") == 1, "saved copy has one page break");
        ed.undo();
        check(ed.blockCount() == 3, "undo removes the page break");

        // Blank page: a page break, an empty paragraph, another page break.
        ed = DocxEdit.open(original);
        int blank = ed.addBlankPageAfter(0);
        check(blank == 2 && ed.blockCount() == 6, "blank page adds two breaks and one empty paragraph");
        check("".equals(ed.paragraphText(blank)), "blank page paragraph is empty");
        check(countOf(documentXml(ed.toBytes()), "<w:br w:type=\"page\"/>") == 2, "blank page saves two page breaks");
        ed.undo();
        check(ed.blockCount() == 3, "undo removes the blank page");

        // Bold on a paragraph: switched on, then off again by the same action, and undo brings it back.
        ed = DocxEdit.open(original);
        ed.applyFormat(0, -1, -1, DocxEdit.Format.BOLD);
        String xml = documentXml(ed.toBytes());
        check(xml.contains("<w:rPr><w:b/></w:rPr><w:t>First</w:t>") || xml.contains("<w:b/>"), "bold is written");
        check("First".equals(ed.paragraphText(0)), "bold keeps the text");
        ed.applyFormat(0, -1, -1, DocxEdit.Format.BOLD);
        check(!documentXml(ed.toBytes()).contains("<w:b/>"), "second bold switches it off");
        ed.undo();
        check(documentXml(ed.toBytes()).contains("<w:b/>"), "undo brings the bold back");
        ed.undo();
        check(!documentXml(ed.toBytes()).contains("<w:b/>"), "second undo removes the bold");

        // Mark order: bold goes before the size inside the run's properties.
        ed = DocxEdit.open(original);
        ed.applyFormat(1, -1, -1, DocxEdit.Format.BOLD);
        check(documentXml(ed.toBytes()).contains("<w:rPr><w:b/><w:sz w:val=\"24\"/></w:rPr>"), "bold placed before size");
        ed.applyFormat(1, -1, -1, DocxEdit.Format.UNDERLINE);
        check(documentXml(ed.toBytes()).contains("<w:u w:val=\"single\"/>"), "underline written with single value");

        // Alignment: one value on the paragraph properties, replaced by the next choice.
        ed = DocxEdit.open(original);
        ed.applyFormat(0, -1, -1, DocxEdit.Format.ALIGN_CENTER);
        check(documentXml(ed.toBytes()).contains("<w:jc w:val=\"center\"/>"), "centre alignment written");
        ed.applyFormat(0, -1, -1, DocxEdit.Format.ALIGN_RIGHT);
        String aligned = documentXml(ed.toBytes());
        check(aligned.contains("<w:jc w:val=\"right\"/>") && !aligned.contains("<w:jc w:val=\"center\"/>"),
                "a second alignment replaces the first");
        check(countOf(aligned, "<w:jc ") == 1, "only one alignment element per paragraph");

        // A cell: the formatting goes to the cell's paragraph and the text stays.
        ed = DocxEdit.open(original);
        ed.applyFormat(2, 0, 1, DocxEdit.Format.ITALIC);
        check("b".equals(ed.tableRows(2).get(0).get(1)), "cell text kept after italic");
        check(documentXml(ed.toBytes()).contains("<w:i/>"), "italic written in the cell");
        ed.undo();
        check(!documentXml(ed.toBytes()).contains("<w:i/>"), "undo removes the cell italic");

        // Inserts of the Word Insert tab, on a copy with the package parts and a section.
        byte[] full = fullDocx(base);

        // Note: a shaded, bordered paragraph after the block. Text box: bordered only.
        ed = DocxEdit.open(full);
        int nb = ed.addNoteAfter(0, "Shaded note");
        check(nb == 1 && ed.blockCount() == 4, "note is a paragraph after block 0");
        String nx = documentXml(ed.toBytes());
        check(nx.contains("w:fill=\"FFF2CC\"") && nx.contains("<w:pBdr>"), "note is shaded and bordered");
        check(nx.contains("Shaded note"), "note text is saved");
        ed.undo();
        check(ed.blockCount() == 3 && !documentXml(ed.toBytes()).contains("Shaded note"), "undo removes the note");

        ed = DocxEdit.open(full);
        ed.addTextBoxAfter(0, "Box");
        String bx = documentXml(ed.toBytes());
        check(bx.contains("<w:pBdr>") && !bx.contains("w:fill=\"FFF2CC\""), "text box is bordered and not shaded");
        ed.undo();
        check(ed.blockCount() == 3, "undo removes the text box");

        // Shapes: a VML oval or rectangle in its own paragraph.
        ed = DocxEdit.open(full);
        check(ed.addShapeAfter(0, true) == 1 && ed.blockCount() == 4, "shape paragraph after block 0");
        check(documentXml(ed.toBytes()).contains("<v:oval"), "ellipse is written as a VML oval");
        ed.undo();
        check(ed.blockCount() == 3, "undo removes the ellipse");
        ed = DocxEdit.open(full);
        ed.addShapeAfter(0, false);
        check(documentXml(ed.toBytes()).contains("<v:rect"), "rectangle is written as a VML rectangle");
        ed.undo();

        // Section break: the paragraph ends the section above; the body section starts a new page.
        ed = DocxEdit.open(full);
        check(ed.addSectionBreakAfter(1) == 2 && ed.blockCount() == 4, "section break paragraph after block 1");
        String sbx = documentXml(ed.toBytes());
        check(countOf(sbx, "<w:sectPr") == 2, "section break saves two section settings");
        check(sbx.contains("<w:type w:val=\"nextPage\"/>"), "section starts on a new page");
        ed.undo();
        check(countOf(documentXml(ed.toBytes()), "<w:sectPr") == 1 && ed.blockCount() == 3, "undo removes the section break");

        // Blank page in a section: landscape swaps the width and height and says so; portrait does not.
        ed = DocxEdit.open(full);
        check(ed.addBlankPageSectionAfter(0, true) == 2 && ed.blockCount() == 5, "blank landscape section adds two paragraphs");
        String lx = documentXml(ed.toBytes());
        check(countOf(lx, "<w:sectPr") == 3, "blank section saves three section settings");
        check(lx.contains("w:orient=\"landscape\"") && lx.contains("w:w=\"16838\"") && lx.contains("w:h=\"11906\""),
                "landscape page swaps width and height");
        ed.undo();
        check(countOf(documentXml(ed.toBytes()), "<w:sectPr") == 1 && ed.blockCount() == 3, "undo removes the blank section");
        ed = DocxEdit.open(full);
        ed.addBlankPageSectionAfter(0, false);
        String px = documentXml(ed.toBytes());
        check(!px.contains("w:orient=\"landscape\"") && px.contains("w:w=\"11906\""), "portrait blank page keeps the page size");
        ed.undo();

        // Footer text and the page number field, both in a footer part that is added when the section has none.
        ed = DocxEdit.open(full);
        ed.setFooterText("Footer text");
        byte[] fb = ed.toBytes();
        check(partXml(fb, "word/footer1.xml").contains("Footer text"), "footer text is saved");
        check(documentXml(fb).contains("<w:footerReference"), "section points to the footer");
        check(partXml(fb, "[Content_Types].xml").contains("footer+xml"), "footer has its content type");
        ed.undo();
        check(partXml(ed.toBytes(), "word/footer1.xml").isEmpty(), "undo removes the footer part");

        ed = DocxEdit.open(full);
        ed.addPageNumber();
        String pn = partXml(ed.toBytes(), "word/footer1.xml");
        check(pn.contains("instrText") && pn.contains(" PAGE ") && pn.contains("fldCharType=\"begin\""), "page number field is in the footer");
        ed.undo();
        check(partXml(ed.toBytes(), "word/footer1.xml").isEmpty(), "undo removes the page number");

        ed = DocxEdit.open(full);
        ed.setHeaderText("Header text");
        check(partXml(ed.toBytes(), "word/header1.xml").contains("Header text"), "header text is saved");
        ed.undo();

        // Footnote and endnote: a raised reference in the paragraph, and the note text in its part.
        ed = DocxEdit.open(full);
        ed.addNoteReference(0, false, "Source note");
        byte[] fn = ed.toBytes();
        check(documentXml(fn).contains("<w:footnoteReference w:id=\"1\"/>"), "footnote reference is in the paragraph");
        String fx = partXml(fn, "word/footnotes1.xml");
        check(fx.contains("w:type=\"separator\"") && fx.contains("footnoteRef") && fx.contains("Source note"),
                "footnote text is saved with its separators");
        check(partXml(fn, "[Content_Types].xml").contains("footnotes+xml"), "footnotes part has its content type");
        ed.undo();
        check(!documentXml(ed.toBytes()).contains("footnoteReference") && partXml(ed.toBytes(), "word/footnotes1.xml").isEmpty(),
                "undo removes the footnote");

        ed = DocxEdit.open(full);
        ed.addNoteReference(0, true, "End note");
        byte[] en = ed.toBytes();
        check(documentXml(en).contains("<w:endnoteReference w:id=\"1\"/>"), "endnote reference is in the paragraph");
        check(partXml(en, "word/endnotes1.xml").contains("End note"), "endnote text is saved");
        ed.undo();

        // The untouched original is not changed by any of this.
        check(DocxReader.read(original).blocks.size() == 3, "original still reads with three blocks");

        if (failed > 0) {
            System.out.println("DocxFormatTest failed: " + failed);
            System.exit(1);
        }
        System.out.println("DocxFormatTest ok");
    }
}
