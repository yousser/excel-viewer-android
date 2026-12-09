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

/** Checks the Word editor's size, fill, border and merge edits on small synthetic docx files, with undo. */
public final class DocxEditStyleTest {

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
        parts.put("word/document.xml", (HEAD + bodyXml + TAIL).getBytes(StandardCharsets.UTF_8));
        return zip(parts);
    }

    private static String para(String text) {
        return "<w:p><w:r><w:t>" + text + "</w:t></w:r></w:p>";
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

    private static String documentXml(byte[] data) throws IOException {
        try (ZipInputStream zin = new ZipInputStream(new ByteArrayInputStream(data))) {
            ZipEntry e;
            while ((e = zin.getNextEntry()) != null) {
                if (!e.getName().equals("word/document.xml")) continue;
                ByteArrayOutputStream bo = new ByteArrayOutputStream();
                byte[] buf = new byte[8192];
                int n;
                while ((n = zin.read(buf)) > 0) bo.write(buf, 0, n);
                return new String(bo.toByteArray(), StandardCharsets.UTF_8);
            }
        }
        return "";
    }

    private static int count(String s, String part) {
        int n = 0;
        for (int at = s.indexOf(part); at >= 0; at = s.indexOf(part, at + part.length())) n++;
        return n;
    }

    private static String texts(byte[] data) throws IOException {
        StringBuilder sb = new StringBuilder();
        DocxReader.Content c = DocxReader.read(data);
        for (DocxReader.Block b : c.blocks) {
            if (b.isTable()) {
                for (java.util.List<String> row : b.rows) sb.append(row).append('|');
            } else {
                sb.append('[').append(b.text).append(']');
            }
            sb.append('\n');
        }
        return sb.toString();
    }

    public static void main(String[] args) throws IOException {
        String base = para("Plain text") + table("a", "b", "", "d");
        byte[] original = docx(base);
        String originalText = texts(original);

        // Size: one step bigger is 2 points more (sz 22 to 26 half points), one step smaller goes back.
        DocxEdit ed = DocxEdit.open(original);
        ed.changeFontSize(0, -1, -1, true, 22);
        String big = documentXml(ed.toBytes());
        check(count(big, "w:val=\"26\"") == 4, "paragraph mark and run both bigger, sz and szCs: " + count(big, "w:val=\"26\""));
        check(count(big, "w:val=\"22\"") == 0, "no old size left after a step up");
        check(originalText.equals(texts(ed.toBytes())), "text not changed by a size step");
        ed.changeFontSize(0, -1, -1, false, 22);
        ed.changeFontSize(0, -1, -1, false, 22);
        String small = documentXml(ed.toBytes());
        check(count(small, "w:val=\"18\"") == 4, "two steps down from 26 give 18: " + count(small, "w:val=\"18\""));

        // Size never goes below the smallest allowed (6 points, 12 half points) or above the largest (72 points).
        for (int k = 0; k < 20; k++) ed.changeFontSize(0, -1, -1, false, 22);
        String floor = documentXml(ed.toBytes());
        check(count(floor, "w:val=\"12\"") >= 4 && count(floor, "w:val=\"8\"") == 0, "size stops at the smallest allowed");
        for (int k = 0; k < 40; k++) ed.changeFontSize(0, -1, -1, true, 22);
        check(count(documentXml(ed.toBytes()), "w:val=\"144\"") >= 4, "size stops at the largest allowed");

        // Undo takes back each size step, one at a time, and ends at the original text with no size marks.
        DocxEdit u = DocxEdit.open(original);
        u.changeFontSize(0, -1, -1, true, 22);
        u.changeFontSize(0, -1, -1, true, 22);
        u.undo();
        check(count(documentXml(u.toBytes()), "w:val=\"26\"") == 4, "one undo leaves the first step");
        u.undo();
        check(count(documentXml(u.toBytes()), "w:val=\"26\"") == 0 && count(documentXml(u.toBytes()), "w:val=\"22\"") == 0 && originalText.equals(texts(u.toBytes())),
                "undo back to the original size");
        check(!u.canUndo(), "no more steps to undo");

        // Size of a cell: every paragraph of the cell (block 1 is the table, row 0, column 0).
        DocxEdit c = DocxEdit.open(original);
        c.changeFontSize(1, 0, 0, true, 22);
        check(count(documentXml(c.toBytes()), "w:val=\"26\"") == 4, "cell text bigger");

        // Fill: a paragraph gets a shade; removing it takes the shade away.
        DocxEdit f = DocxEdit.open(original);
        f.applyFill(0, -1, -1, "FFF176");
        String filled = documentXml(f.toBytes());
        check(filled.contains("w:fill=\"FFF176\"") && filled.contains("w:val=\"clear\""), "paragraph shaded");
        f.applyFill(0, -1, -1, null);
        check(!documentXml(f.toBytes()).contains("w:fill="), "fill removed");
        f.undo();
        check(documentXml(f.toBytes()).contains("w:fill=\"FFF176\""), "undo brings the fill back");
        check(originalText.equals(texts(f.toBytes())), "fill does not change the text");

        // Fill of a cell goes to its cell properties.
        DocxEdit fc = DocxEdit.open(original);
        fc.applyFill(1, 0, 1, "A5D6A7");
        String cellFill = documentXml(fc.toBytes());
        check(cellFill.contains("<w:tcPr>") && cellFill.contains("w:fill=\"A5D6A7\""), "cell shaded");

        // Borders: a paragraph gets a box, a cell gets its four borders.
        DocxEdit bd = DocxEdit.open(original);
        bd.applyBorders(0, -1, -1);
        String boxed = documentXml(bd.toBytes());
        check(boxed.contains("<w:pBdr>") && count(boxed, "w:val=\"single\"") == 4, "paragraph has four lines");
        bd.applyBorders(1, 0, 0);
        check(documentXml(bd.toBytes()).contains("<w:tcBorders>"), "cell has its borders");
        check(originalText.equals(texts(bd.toBytes())), "borders do not change the text");

        // Merge: the empty cell after "a" joins it; the merged cell spans two columns and the row keeps one cell.
        DocxEdit m = DocxEdit.open(docx(para("x") + table("a", "", "c", "d")));
        m.mergeWithNext(1, 0, 0);
        String merged = documentXml(m.toBytes());
        check(merged.contains("<w:gridSpan w:val=\"2\"/>"), "merged cell spans two columns");
        check(m.tableRows(1).get(0).size() == 1 && m.tableRows(1).get(0).get(0).equals("a"), "row keeps one cell");
        check(m.tableRows(1).get(1).size() == 2, "other rows are not touched");
        m.undo();
        check(m.tableRows(1).get(0).size() == 2 && !documentXml(m.toBytes()).contains("gridSpan"), "undo splits the merge back");

        // Merge refusals: a cell with text, and the last cell of a row.
        DocxEdit r = DocxEdit.open(original);
        try {
            r.mergeWithNext(1, 0, 0);
            check(false, "merge into a cell with text is refused");
        } catch (DocxEdit.EditException e) {
            check(DocxEdit.MSG_MERGE_NEXT.equals(e.getMessage()), "text in the next cell gives the reason");
        }
        try {
            r.mergeWithNext(1, 0, 1);
            check(false, "last cell of a row cannot merge");
        } catch (DocxEdit.EditException e) {
            check(DocxEdit.MSG_MERGE_LAST.equals(e.getMessage()), "last cell gives the reason");
        }
        check(!r.canUndo(), "refused merges leave no undo step");

        // Merge refusal for a cell that is merged up and down.
        String vertical = "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/><w:gridCol/></w:tblGrid>"
                + "<w:tr><w:tc><w:tcPr><w:vMerge w:val=\"restart\"/></w:tcPr><w:p/></w:tc><w:tc><w:p/></w:tc></w:tr>"
                + "</w:tbl>";
        try {
            DocxEdit.open(docx(vertical)).mergeWithNext(0, 0, 0);
            check(false, "vertically merged cell is refused");
        } catch (DocxEdit.EditException e) {
            check(DocxEdit.MSG_MERGE_VERTICAL.equals(e.getMessage()), "vertical merge gives the reason");
        }

        System.out.println("DocxEditStyleTest: " + failed + " failed");
        if (failed > 0) System.exit(1);
        System.out.println("DocxEditStyleTest ok");
    }
}
