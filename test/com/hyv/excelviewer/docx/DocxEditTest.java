package com.hyv.excelviewer.docx;

import com.hyv.excelviewer.docx.DocxReader.Block;
import com.hyv.excelviewer.docx.DocxReader.Content;
import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.util.Arrays;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.zip.ZipEntry;
import java.util.zip.ZipInputStream;
import java.util.zip.ZipOutputStream;

/** Checks the Word editor on small synthetic docx files built in memory: edits, undo, saving and refusals. */
public final class DocxEditTest {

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

    private static final String STYLES = "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
            + "<w:styles xmlns:w=\"" + W + "\">"
            + "<w:style w:type=\"paragraph\" w:styleId=\"Heading1\"><w:name w:val=\"heading 1\"/></w:style>"
            + "</w:styles>";

    private static final String SETTINGS_OPEN = "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
            + "<w:settings xmlns:w=\"" + W + "\">";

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

    /** A docx with the given body markup and optional extra parts. */
    private static byte[] docx(String bodyXml, Map<String, byte[]> extra) throws IOException {
        Map<String, byte[]> parts = new LinkedHashMap<>();
        parts.put(DocxReader.DOCUMENT_PART, utf8(HEAD + bodyXml + TAIL));
        parts.put("word/styles.xml", utf8(STYLES));
        if (extra != null) parts.putAll(extra);
        return zip(parts);
    }

    private static byte[] docx(String bodyXml) throws IOException {
        return docx(bodyXml, null);
    }

    private static Map<String, byte[]> single(String name, String text) {
        Map<String, byte[]> m = new LinkedHashMap<>();
        m.put(name, utf8(text));
        return m;
    }

    private static String para(String text) {
        return "<w:p><w:r><w:t>" + text + "</w:t></w:r></w:p>";
    }

    private static String headingPara(String text) {
        return "<w:p><w:pPr><w:pStyle w:val=\"Heading1\"/></w:pPr><w:r><w:t>" + text + "</w:t></w:r></w:p>";
    }

    private static String table(String... cells) {
        StringBuilder sb = new StringBuilder("<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/><w:gridCol/></w:tblGrid>");
        for (int r = 0; r < cells.length; r += 2) {
            sb.append("<w:tr>");
            for (int c = 0; c < 2; c++) {
                sb.append("<w:tc><w:p><w:r><w:t>").append(cells[r + c]).append("</w:t></w:r></w:p></w:tc>");
            }
            sb.append("</w:tr>");
        }
        return sb.append("</w:tbl>").toString();
    }

    private static String refusal(byte[] data) {
        try {
            DocxEdit.open(data);
            return null;
        } catch (IOException e) {
            return e.getMessage();
        }
    }

    /** The text of each block of a saved copy, as the reader sees it. */
    private static List<Block> readBack(byte[] data) throws IOException {
        Content c = DocxReader.read(data);
        return c.blocks;
    }

    private static byte[] partOf(byte[] data, String name) throws IOException {
        try (ZipInputStream zin = new ZipInputStream(new ByteArrayInputStream(data))) {
            ZipEntry e;
            while ((e = zin.getNextEntry()) != null) {
                if (!e.getName().equals(name)) continue;
                ByteArrayOutputStream bo = new ByteArrayOutputStream();
                byte[] buf = new byte[8192];
                int n;
                while ((n = zin.read(buf)) > 0) bo.write(buf, 0, n);
                return bo.toByteArray();
            }
        }
        return null;
    }

    private static String texts(byte[] data) throws IOException {
        StringBuilder sb = new StringBuilder();
        for (Block b : readBack(data)) {
            if (b.isTable()) {
                for (List<String> row : b.rows) sb.append(row).append('|');
            } else {
                sb.append('[').append(b.text).append(']');
            }
            sb.append('\n');
        }
        return sb.toString();
    }

    public static void main(String[] args) throws IOException {
        String base = headingPara("Title") + para("First &amp; &lt;second&gt;") + table("a", "b", "c", "d")
                + "<w:sdt><w:sdtContent>" + para("Inside control") + "</w:sdtContent></w:sdt>";
        byte[] original = docx(base);
        byte[] originalCopy = original.clone();

        // Opening: blocks are numbered like the reader does.
        DocxEdit ed = DocxEdit.open(original);
        check(ed.blockCount() == 4, "four blocks: heading, paragraph, table, control paragraph");
        check(!ed.isTable(0) && ed.isTable(2) && !ed.isTable(3), "table positions");
        check("First & <second>".equals(ed.paragraphText(1)), "paragraph text read back");
        check(ed.tableRows(2).get(1).get(0).equals("c"), "table cell read back");

        // Editing keeps style and escapes special characters, including edge spaces.
        ed.setParagraphText(1, "  A & B <c> \"q\" 'x'  ");
        byte[] saved = ed.toBytes();
        check(Arrays.equals(originalCopy, original), "original bytes are not changed");
        List<Block> after = readBack(saved);
        check("  A & B <c> \"q\" 'x'  ".equals(after.get(1).text), "edited text survives save with spaces and symbols");
        check(after.get(0).heading == 1 && "Title".equals(after.get(0).text), "heading style kept");
        check(texts(saved).contains("[Title]") && texts(saved).contains("[  A & B <c> \"q\" 'x'  ]"),
                "copy re-reads as text");

        // Other parts keep their bytes.
        check(Arrays.equals(partOf(saved, "word/styles.xml"), partOf(original, "word/styles.xml")),
                "styles part keeps its bytes");

        // First-run formatting is kept.
        byte[] bold = docx("<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>bold</w:t></w:r><w:r><w:t>plain</w:t></w:r></w:p>");
        DocxEdit bd = DocxEdit.open(bold);
        bd.setParagraphText(0, "new text");
        check(readBack(bd.toBytes()).get(0).bold, "first run bold kept after edit");

        // Cells: line break inside one cell.
        DocxEdit ce = DocxEdit.open(original);
        ce.setCellText(2, 0, 1, "x\ny");
        check("x\ny".equals(ce.tableRows(2).get(0).get(1)), "cell text with line break");
        check("x\ny".equals(((Block) readBack(ce.toBytes()).get(2)).rows.get(0).get(1)), "cell text saved");

        // Add paragraph after, and delete it again.
        DocxEdit add = DocxEdit.open(original);
        int added = add.addParagraphAfter(0);
        check(added == 1 && add.blockCount() == 5, "new paragraph is block 1");
        check(add.paragraphText(1).isEmpty(), "new paragraph is empty");
        check(readBack(add.toBytes()).get(1).heading == 1, "new paragraph copies the style of the paragraph above");
        add.deleteParagraph(1);
        check(add.blockCount() == 4, "added paragraph deleted again");

        // Rows: add one, refuse the last one.
        DocxEdit row = DocxEdit.open(original);
        int newRow = row.addRowAfter(2, 0);
        check(newRow == 1 && row.tableRows(2).size() == 3, "row added");
        check(row.tableRows(2).get(1).get(0).isEmpty(), "new row is empty");
        row.deleteRow(2, 1);
        check(row.tableRows(2).size() == 2, "row deleted");
        check(refusal(original) == null, "original still opens");
        DocxEdit one = DocxEdit.open(docx(table("p", "q")));
        try {
            one.deleteRow(0, 0);
            check(false, "last row must be refused");
        } catch (DocxEdit.EditException e) {
            check(DocxEdit.MSG_LAST_ROW.equals(e.getMessage()), "last row reason");
        }

        // Pictures and links: refused, with a plain reason.
        DocxEdit pic = DocxEdit.open(docx("<w:p><w:r><w:drawing/></w:r><w:r><w:t>caption</w:t></w:r></w:p>"));
        try {
            pic.setParagraphText(0, "changed");
            check(false, "picture paragraph must be refused");
        } catch (DocxEdit.EditException e) {
            check(DocxEdit.MSG_PICTURE.equals(e.getMessage()), "picture reason");
        }
        try {
            pic.deleteParagraph(0);
            check(false, "picture paragraph delete must be refused");
        } catch (DocxEdit.EditException e) {
            check(DocxEdit.MSG_PICTURE.equals(e.getMessage()), "picture delete reason");
        }

        // Undo gives back the original text.
        DocxEdit u = DocxEdit.open(original);
        String originalTexts = texts(original);
        u.setParagraphText(1, "changed");
        u.setCellText(2, 1, 0, "zzz");
        u.addParagraphAfter(0);
        u.addRowAfter(3, 0);
        u.deleteParagraph(4);
        while (u.canUndo()) u.undo();
        check(originalTexts.equals(texts(u.toBytes())), "undo back to the original text");

        // Undo limit: at most 100 steps are kept.
        DocxEdit many = DocxEdit.open(original);
        for (int k = 0; k < 105; k++) many.setParagraphText(1, "step " + k);
        int steps = 0;
        while (many.canUndo()) {
            many.undo();
            steps++;
        }
        check(steps == DocxEdit.UNDO_LIMIT, "undo keeps 100 steps");

        // Characters that XML cannot hold are dropped; line breaks stay.
        DocxEdit ctl = DocxEdit.open(original);
        ctl.setParagraphText(1, "a\u0001b\tc");
        check("ab\tc".equals(ctl.paragraphText(1)), "control character dropped");

        // Protected, read-only and signed files are refused with plain reasons.
        check(DocxEdit.MSG_PROTECTED.equals(refusal(docx(base, single("word/settings.xml",
                SETTINGS_OPEN + "<w:documentProtection w:edit=\"readOnly\" w:enforcement=\"1\"/></w:settings>")))),
                "protected document refused");
        check(DocxEdit.MSG_READ_ONLY.equals(refusal(docx(base, single("word/settings.xml",
                SETTINGS_OPEN + "<w:writeProtection/></w:settings>")))),
                "read-only document refused");
        check(refusal(docx(base, single("word/settings.xml",
                SETTINGS_OPEN + "<w:documentProtection w:enforcement=\"0\"/></w:settings>"))) == null,
                "unprotected settings allow editing");
        check(DocxEdit.MSG_SIGNED.equals(refusal(docx(base, single("_xmlsignatures/sig1.xml", "<x/>")))),
                "signed document refused");
        String dtd = "<?xml version=\"1.0\"?><!DOCTYPE w:document [<!ENTITY e \"x\">]>"
                + "<w:document xmlns:w=\"" + W + "\"><w:body>" + para("a") + "</w:body></w:document>";
        Map<String, byte[]> dtdParts = new LinkedHashMap<>();
        dtdParts.put(DocxReader.DOCUMENT_PART, utf8(dtd));
        check(refusal(zip(dtdParts)) != null, "document with a DTD refused");

        // Cells that hold a nested table are not edited.
        String nested = "<w:tbl><w:tr><w:tc><w:tbl><w:tr><w:tc><w:p><w:r><w:t>in</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"
                + "<w:p/></w:tc></w:tr></w:tbl>";
        try {
            DocxEdit.open(docx(nested)).setCellText(0, 0, 0, "x");
            check(false, "nested table cell must be refused");
        } catch (DocxEdit.EditException e) {
            check(e.getMessage() != null, "nested table reason");
        }

        // The saved copy opens with the reader, and the names of the parts are unchanged.
        Content again = DocxReader.read(saved);
        check(again.blocks.size() == 4, "saved copy re-reads with four blocks");
        check(DocxReader.isDocx(saved), "saved copy is a docx");

        if (failed > 0) {
            System.out.println("DocxEditTest failed: " + failed);
            System.exit(1);
        }
        System.out.println("DocxEditTest ok");
    }
}
