package com.hyv.excelviewer.docx;

import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.util.LinkedHashMap;
import java.util.Map;
import java.util.zip.ZipEntry;
import java.util.zip.ZipOutputStream;

/** Checks the Home-tab edits that work on the whole copy after Select all: marks, styles, lists and indents. */
public final class DocxEditHomeTest {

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

    private static byte[] docx(String bodyXml) throws IOException {
        ByteArrayOutputStream bo = new ByteArrayOutputStream();
        Map<String, byte[]> parts = new LinkedHashMap<>();
        parts.put("[Content_Types].xml", ("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
                + "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"/>").getBytes(StandardCharsets.UTF_8));
        parts.put("word/document.xml", (HEAD + bodyXml + TAIL).getBytes(StandardCharsets.UTF_8));
        try (ZipOutputStream zo = new ZipOutputStream(bo)) {
            for (Map.Entry<String, byte[]> e : parts.entrySet()) {
                zo.putNextEntry(new ZipEntry(e.getKey()));
                zo.write(e.getValue());
                zo.closeEntry();
            }
        }
        return bo.toByteArray();
    }

    private static String para(String text) {
        return "<w:p><w:r><w:t xml:space=\"preserve\">" + text + "</w:t></w:r></w:p>";
    }

    private static String xml(DocxEdit e) throws IOException {
        try (java.util.zip.ZipInputStream zi = new java.util.zip.ZipInputStream(new java.io.ByteArrayInputStream(e.toBytes()))) {
            ZipEntry z;
            while ((z = zi.getNextEntry()) != null) {
                if (z.getName().equals("word/document.xml")) {
                    ByteArrayOutputStream bo = new ByteArrayOutputStream();
                    byte[] buf = new byte[4096];
                    int n;
                    while ((n = zi.read(buf)) > 0) bo.write(buf, 0, n);
                    return new String(bo.toByteArray(), StandardCharsets.UTF_8);
                }
            }
        }
        throw new IOException("no document part");
    }

    private static int count(String hay, String needle) {
        int n = 0;
        for (int i = hay.indexOf(needle); i >= 0; i = hay.indexOf(needle, i + needle.length())) n++;
        return n;
    }

    public static void main(String[] args) throws Exception {
        String two = para("first") + para("second");

        DocxEdit s = DocxEdit.open(docx(two));
        s.setMarkAll(DocxEdit.Mark.STRIKE, null);
        String sx = xml(s);
        check(count(sx, "w:strike") >= 2, "strike reaches both paragraphs of the copy: " + sx);
        check(s.paragraphText(0).equals("first") && s.paragraphText(1).equals("second"), "strike keeps the text");

        DocxEdit h = DocxEdit.open(docx(two));
        h.setMarkAll(DocxEdit.Mark.HIGHLIGHT, "yellow");
        check(count(xml(h), "w:val=\"yellow\"") >= 2, "highlight reaches both paragraphs");

        DocxEdit b = DocxEdit.open(docx(two));
        b.applyFormatAll(DocxEdit.Format.BOLD);
        check(count(xml(b), "<w:b/>") >= 2, "bold for the whole copy reaches both paragraphs");

        DocxEdit st = DocxEdit.open(docx(two));
        st.setStyleAll("Heading1");
        String stx = xml(st);
        check(count(stx, "w:pStyle w:val=\"Heading1\"") >= 2, "heading style reaches both paragraphs");

        DocxEdit ind = DocxEdit.open(docx(two));
        ind.changeIndentAll(true);
        check(count(xml(ind), "w:left=\"720\"") >= 2, "indent in reaches both paragraphs");

        DocxEdit li = DocxEdit.open(docx(two));
        li.setListAll("bullet");
        check(count(xml(li), "w:numPr") >= 2, "bullet list reaches both paragraphs");

        System.out.println("DocxEditHomeTest: " + (failed == 0 ? "all checks passed" : failed + " failed"));
        if (failed > 0) System.exit(1);
    }
}
