package com.hyv.excelviewer.docx;

import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.util.LinkedHashMap;
import java.util.Map;
import java.util.zip.ZipEntry;
import java.util.zip.ZipOutputStream;

/** Checks find and replace in the Word copy: counting, finding from a place, replacing one or all, and undo. */
public final class DocxFindTest {

    private static int failed = 0;

    private static void check(boolean ok, String what) {
        if (!ok) {
            failed++;
            System.out.println("FAIL: " + what);
        }
    }

    private static final String W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    private static byte[] docx(String bodyXml) throws IOException {
        String doc = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
                + "<w:document xmlns:w=\"" + W + "\"><w:body>" + bodyXml + "</w:body></w:document>";
        Map<String, byte[]> parts = new LinkedHashMap<>();
        parts.put(DocxReader.DOCUMENT_PART, doc.getBytes(StandardCharsets.UTF_8));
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

    private static String para(String text) {
        return "<w:p><w:r><w:t>" + text + "</w:t></w:r></w:p>";
    }

    private static String table(String a, String b) {
        return "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/><w:gridCol/></w:tblGrid><w:tr>"
                + "<w:tc><w:p><w:r><w:t>" + a + "</w:t></w:r></w:p></w:tc>"
                + "<w:tc><w:p><w:r><w:t>" + b + "</w:t></w:r></w:p></w:tc>"
                + "</w:tr></w:tbl>";
    }

    public static void main(String[] args) throws Exception {
        // Counting: plain text, ignoring case, in paragraphs and cells. An empty search counts nothing.
        DocxEdit e = DocxEdit.open(docx(para("Hello hello") + table("HELLO there", "no") + para("bye")));
        check(e.countText("hello") == 3, "counts ignoring case in paragraphs and cells");
        check(e.countText("") == 0, "an empty search counts nothing");
        check(e.countText("xyz") == 0, "a missing text counts nothing");
        check(e.countText("a.b") == 0, "the search is plain text, not a pattern");
        DocxEdit dots = DocxEdit.open(docx(para("a.b axb")));
        check(dots.countText("a.b") == 1, "a dot in the search matches only a dot");
        check(dots.countText("A.B") == 1, "a dot search ignores case too");
        DocxEdit ar = DocxEdit.open(docx(para("مرحبا بالعالم مرحبا")));
        check(ar.countText("مرحبا") == 2, "Arabic text is counted");

        // Finding: from a block on, then wrapping; a paragraph gives row and col -1, a cell its place.
        int[] p0 = e.findText(0, "hello");
        check(p0 != null && p0[0] == 0 && p0[1] == -1 && p0[2] == -1, "first match is the paragraph");
        int[] c1 = e.findText(1, "hello");
        check(c1 != null && c1[0] == 1 && c1[1] == 0 && c1[2] == 0, "from the table on, the cell is found");
        int[] wrap = e.findText(2, "hello");
        check(wrap != null && wrap[0] == 0, "the search wraps to the top");
        check(e.findText(0, "nothing here") == null, "no match gives null");
        check(e.findText(0, "") == null, "an empty search finds nothing");

        // Replace one: only the first occurrence in the place.
        DocxEdit r1 = DocxEdit.open(docx(para("one two one")));
        int[] at = r1.findText(0, "one");
        check(r1.replaceFirstAt(at, "one", "1"), "replace one reports a change");
        check("1 two one".equals(r1.paragraphText(0)), "replace one changes only the first match");
        check(!r1.replaceFirstAt(new int[] {0, -1, -1}, "zzz", "q"), "replace one with no match changes nothing");

        // Replace one in a cell.
        DocxEdit rc = DocxEdit.open(docx(table("cat", "dog")));
        check(rc.replaceFirstAt(rc.findText(0, "dog"), "dog", "cat2"), "replace one works in a cell");
        check("cat2".equals(rc.tableRows(0).get(0).get(1)), "the cell holds the new text");

        // Replace all: every place changes, the text is literal (no pattern or $ tricks), and one undo takes all back.
        DocxEdit ra = DocxEdit.open(docx(para("ab ab") + table("ab", "x") + para("none")));
        DocxEdit.Replaced res = ra.replaceAllText("ab", "$1\\");
        check(res.changed == 2 && res.skipped == 0, "replace all changes the paragraph and the cell: " + res.changed);
        check("$1\\ $1\\".equals(ra.paragraphText(0)), "replacement text is literal");
        check("$1\\".equals(ra.tableRows(1).get(0).get(0)), "the cell gets the literal replacement");
        check("none".equals(ra.paragraphText(2)), "a paragraph without the text is left alone");
        ra.undo();
        check("ab ab".equals(ra.paragraphText(0)), "one undo brings back the first paragraph");
        check("ab".equals(ra.tableRows(1).get(0).get(0)), "one undo brings back the cell");
        check(!ra.canUndo(), "replace all was a single undo step");

        // The saved copy carries the change.
        DocxEdit saved = DocxEdit.open(docx(para("color colour")));
        saved.replaceAllText("colo", "tone");
        DocxEdit again = DocxEdit.open(saved.toBytes());
        check("toner toneur".equals(again.paragraphText(0)), "saved copy has the change: " + again.paragraphText(0));
        check(again.countText("colo") == 0, "saved copy no longer has the old text");

        // Nothing to replace: no change and no error.
        DocxEdit none = DocxEdit.open(docx(para("abc")));
        DocxEdit.Replaced nr = none.replaceAllText("zzz", "q");
        check(nr.changed == 0 && nr.skipped == 0, "nothing to replace changes nothing");
        check(!none.canUndo(), "nothing to replace makes no undo step");

        if (failed > 0) {
            System.out.println("DocxFindTest: " + failed + " checks failed");
            System.exit(1);
        }
        System.out.println("DocxFindTest ok");
    }
}
