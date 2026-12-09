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

/** Checks the Word reader on small synthetic docx files built in memory: text, headings, tables and the limits. */
public final class DocxReaderTest {

    private static int failed = 0;

    private static void check(boolean ok, String what) {
        if (!ok) {
            failed++;
            System.out.println("FAIL: " + what);
        }
    }

    private static final String HEAD = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
            + "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body>";
    private static final String TAIL = "</w:body></w:document>";

    private static final String STYLES = "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
            + "<w:styles xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">"
            + "<w:style w:type=\"paragraph\" w:styleId=\"Heading1\"><w:name w:val=\"heading 1\"/></w:style>"
            + "<w:style w:type=\"paragraph\" w:styleId=\"Heading2\"><w:name w:val=\"heading 2\"/></w:style>"
            + "<w:style w:type=\"paragraph\" w:styleId=\"Heading4\"><w:name w:val=\"heading 4\"/></w:style>"
            + "</w:styles>";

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

    /** A docx with the given body markup and, optionally, a styles part. */
    private static byte[] docx(String bodyXml, String styles) throws IOException {
        Map<String, byte[]> parts = new LinkedHashMap<>();
        parts.put(DocxReader.DOCUMENT_PART, utf8(HEAD + bodyXml + TAIL));
        if (styles != null) parts.put("word/styles.xml", utf8(styles));
        return zip(parts);
    }

    private static String run(String text) {
        return "<w:r><w:t xml:space=\"preserve\">" + text + "</w:t></w:r>";
    }

    private static String para(String inner) {
        return "<w:p>" + inner + "</w:p>";
    }

    private static String styledPara(String style, String text) {
        return "<w:p><w:pPr><w:pStyle w:val=\"" + style + "\"/></w:pPr>" + run(text) + "</w:p>";
    }

    /** The message of the refusal, or null when the file was read. */
    private static String refusal(byte[] data) {
        try {
            DocxReader.read(data);
            return null;
        } catch (IOException e) {
            return e.getMessage();
        }
    }

    private static boolean isArabicOnly(String s) {
        boolean arabic = false;
        for (int i = 0; i < s.length(); i++) {
            char c = s.charAt(i);
            if (c >= 0x600 && c <= 0x6FF) arabic = true;
            else if (Character.isLetter(c) && c < 0x600) return false;
        }
        return arabic;
    }

    private static long utf8Size(Content c) {
        long n = 0;
        for (Block b : c.blocks) {
            if (b.text != null) n += b.text.getBytes(StandardCharsets.UTF_8).length;
            if (b.rows != null) {
                for (java.util.List<String> row : b.rows) {
                    for (String cell : row) n += cell.getBytes(StandardCharsets.UTF_8).length;
                }
            }
        }
        return n;
    }

    public static void main(String[] args) throws IOException {
        // Paragraphs with bold and italic flags, in order.
        Content plain = DocxReader.read(docx(
                para(run("Plain")) + para("<w:r><w:rPr><w:b/></w:rPr><w:t>Strong</w:t></w:r>")
                        + para("<w:r><w:rPr><w:i w:val=\"true\"/></w:rPr><w:t>Slanted</w:t></w:r>"), null));
        check(plain.blocks.size() == 3, "three paragraphs read");
        check(!plain.truncated, "small file is not cut");
        check(plain.blocks.get(0).text.equals("Plain") && !plain.blocks.get(0).bold && !plain.blocks.get(0).italic,
                "plain paragraph has no flags");
        check(plain.blocks.get(1).bold && !plain.blocks.get(1).italic && plain.blocks.get(1).text.equals("Strong"),
                "bold paragraph is bold");
        check(plain.blocks.get(2).italic && !plain.blocks.get(2).bold, "italic paragraph is italic");
        check(plain.blocks.get(0).heading == 0 && !plain.blocks.get(0).isTable(), "body text is not a heading");

        // Headings come from the style names; level 4 is not a heading here.
        Content heads = DocxReader.read(docx(styledPara("Heading1", "Top") + styledPara("Heading2", "Sub")
                + styledPara("Heading4", "Deep") + para(run("Body")), STYLES));
        check(heads.blocks.get(0).heading == 1, "Heading1 is level 1");
        check(heads.blocks.get(1).heading == 2, "Heading2 is level 2");
        check(heads.blocks.get(2).heading == 0, "Heading4 is not a heading");
        check(heads.blocks.get(3).heading == 0, "body paragraph is not a heading");

        // A table: rows and cell texts, and a paragraph after it.
        Content table = DocxReader.read(docx("<w:tbl><w:tr><w:tc>" + para(run("A1")) + "</w:tc><w:tc>"
                + para(run("B1")) + "</w:tc></w:tr><w:tr><w:tc>" + para(run("A2")) + "</w:tc><w:tc>"
                + para(run("B2")) + "</w:tc></w:tr></w:tbl>" + para(run("After")), null));
        check(table.blocks.size() == 2, "table and paragraph read");
        check(table.blocks.get(0).isTable(), "first block is a table");
        check(table.blocks.get(0).rows.size() == 2, "table has two rows");
        check(table.blocks.get(0).rows.get(1).get(1).equals("B2"), "table cell text read");
        check(table.blocks.get(1).text.equals("After"), "paragraph after table");

        // Tracked changes: deleted text is left out, inserted text is shown; pictures and headers are ignored.
        Map<String, byte[]> parts = new LinkedHashMap<>();
        parts.put(DocxReader.DOCUMENT_PART, utf8(HEAD
                + para("<w:del><w:r><w:delText>gone</w:delText></w:r></w:del><w:ins>" + run("kept") + "</w:ins>")
                + para("<w:r><w:drawing><w:txbxContent><w:p><w:r><w:t>PICTEXT</w:t></w:r></w:p></w:txbxContent>"
                + "</w:drawing></w:r>" + run("after picture"))
                + TAIL));
        parts.put("word/header1.xml", utf8("<w:hdr xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">"
                + para(run("HEADERTEXT")) + "</w:hdr>"));
        Content marks = DocxReader.read(zip(parts));
        check(marks.blocks.get(0).text.equals("kept"), "deleted text left out, inserted text kept");
        check(marks.blocks.get(1).text.equals("after picture"), "picture text left out");
        for (Block b : marks.blocks) {
            check(b.text == null || !b.text.contains("HEADERTEXT"), "header text is not read");
        }

        // Refusals: DTD in UTF-8 and in both UTF-16 byte orders, each with a plain message.
        String dtd = "<!DOCTYPE w:document [<!ENTITY x \"y\">]>";
        check(DocxReader.MSG_UNSAFE.equals(refusal(zip(single(DocxReader.DOCUMENT_PART,
                utf8(HEAD.replace("<w:document ", dtd + "<w:document ") + TAIL))))), "DTD in UTF-8 is refused");
        byte[] wide = dtd.getBytes(StandardCharsets.UTF_16LE);
        check(DocxReader.MSG_UNSAFE.equals(refusal(zip(single(DocxReader.DOCUMENT_PART, wide)))),
                "DTD in UTF-16 little endian is refused");
        byte[] wideBe = dtd.getBytes(StandardCharsets.UTF_16BE);
        check(DocxReader.MSG_UNSAFE.equals(refusal(zip(single(DocxReader.DOCUMENT_PART, wideBe)))),
                "DTD in UTF-16 big endian is refused");

        // A zip with no document part is refused with the plain unsupported-format message.
        String missing = refusal(zip(single("word/styles.xml", utf8(STYLES))));
        check(DocxReader.MSG_UNSUPPORTED.equals(missing), "missing document part is refused");
        check(isArabicOnly(DocxReader.MSG_UNSUPPORTED) || DocxReader.MSG_UNSUPPORTED.contains("docx"),
                "unsupported message is plain Arabic");

        // Not a zip, and a password-protected file, are refused with plain messages.
        check(DocxReader.MSG_NOT_WORD.equals(refusal(utf8("hello there, not a zip file"))), "non-zip is refused");
        byte[] ole = new byte[1024];
        byte[] magic = {(byte) 0xD0, (byte) 0xCF, 0x11, (byte) 0xE0, (byte) 0xA1, (byte) 0xB1, 0x1A, (byte) 0xE1};
        System.arraycopy(magic, 0, ole, 0, magic.length);
        check(DocxReader.MSG_LOCKED.equals(refusal(ole)), "password-protected file is refused");
        check(isArabicOnly(DocxReader.MSG_LOCKED) && isArabicOnly(DocxReader.MSG_UNSAFE)
                && isArabicOnly(DocxReader.MSG_NOT_WORD) && isArabicOnly(DocxReader.MSG_BROKEN)
                && isArabicOnly(DocxReader.MSG_TOO_BIG) && isArabicOnly(DocxReader.MSG_CUT),
                "refusal messages are plain Arabic");

        // A broken document part gives the plain broken-file message.
        check(DocxReader.MSG_BROKEN.equals(refusal(zip(single(DocxReader.DOCUMENT_PART, utf8("<w:document><w:body>"))))),
                "broken XML is refused");

        // Content detection by zip content, not by name.
        check(DocxReader.isDocx(docx(para(run("x")), null)), "docx content is recognised");
        check(!DocxReader.isDocx(utf8("plain text")), "plain text is not a docx");
        check(!DocxReader.isDocx(zip(single("xl/workbook.xml", utf8("<workbook/>")))), "workbook is not a docx");

        // Paragraph limit: one paragraph more than allowed is cut and reported.
        StringBuilder many = new StringBuilder();
        for (int i = 0; i <= DocxReader.MAX_PARAGRAPHS; i++) many.append(para(run("p")));
        Content manyParas = DocxReader.read(docx(many.toString(), null));
        check(manyParas.blocks.size() == DocxReader.MAX_PARAGRAPHS, "paragraphs stop at the limit");
        check(manyParas.truncated, "paragraph limit is reported");

        // Table row limit.
        StringBuilder rows = new StringBuilder("<w:tbl>");
        for (int i = 0; i <= DocxReader.MAX_TABLE_ROWS; i++) rows.append("<w:tr><w:tc>").append(para(run("r")))
                .append("</w:tc></w:tr>");
        rows.append("</w:tbl>");
        Content bigTable = DocxReader.read(docx(rows.toString(), null));
        check(bigTable.blocks.get(0).rows.size() == DocxReader.MAX_TABLE_ROWS, "table rows stop at the limit");
        check(bigTable.truncated, "row limit is reported");

        // Cells per row limit.
        StringBuilder cells = new StringBuilder("<w:tbl><w:tr>");
        for (int i = 0; i <= DocxReader.MAX_CELLS_PER_ROW; i++) cells.append("<w:tc>").append(para(run("c"))).append("</w:tc>");
        cells.append("</w:tr></w:tbl>");
        Content wide200 = DocxReader.read(docx(cells.toString(), null));
        check(wide200.blocks.get(0).rows.get(0).size() == DocxReader.MAX_CELLS_PER_ROW, "cells stop at the limit");
        check(wide200.truncated, "cell limit is reported");

        // Text limit: about six million characters, more than the five megabytes allowed.
        char[] big = new char[100000];
        java.util.Arrays.fill(big, 'a');
        StringBuilder huge = new StringBuilder();
        for (int i = 0; i < 60; i++) huge.append(para(run(new String(big))));
        Content hugeText = DocxReader.read(docx(huge.toString(), null));
        check(hugeText.truncated, "text limit is reported");
        check(utf8Size(hugeText) <= DocxReader.MAX_TEXT_BYTES, "text stays within the limit");
        check(utf8Size(hugeText) > DocxReader.MAX_TEXT_BYTES - 200000, "text fills up to the limit");

        if (failed > 0) {
            System.out.println(failed + " checks failed");
            System.exit(1);
        }
        System.out.println("DocxReaderTest passed");
    }

    private static Map<String, byte[]> single(String name, byte[] data) {
        Map<String, byte[]> m = new LinkedHashMap<>();
        m.put(name, data);
        return m;
    }
}
