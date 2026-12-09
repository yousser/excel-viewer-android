package com.hyv.excelviewer.docx;

import com.hyv.excelviewer.docx.DocxReader.Content;
import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.util.Arrays;
import java.util.Base64;
import java.util.LinkedHashMap;
import java.util.Map;
import java.util.zip.ZipEntry;
import java.util.zip.ZipInputStream;
import java.util.zip.ZipOutputStream;

/** Checks picture insertion into a Word copy on synthetic docx files built in memory. */
public final class DocxPictureTest {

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
    private static final String TAIL = "<w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/></w:sectPr></w:body></w:document>";
    private static final String STYLES = "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
            + "<w:styles xmlns:w=\"" + W + "\"></w:styles>";
    private static final String RELS = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
            + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
            + "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\""
            + " Target=\"styles.xml\"/></Relationships>";
    private static final String TYPES = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
            + "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
            + "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
            + "<Default Extension=\"xml\" ContentType=\"application/xml\"/>"
            + "<Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/>"
            + "</Types>";

    /** A valid 1x1 PNG. */
    private static final byte[] PNG = Base64.getDecoder().decode(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==");
    /** A small JPEG header: 3 pixels wide, 2 high. */
    private static final byte[] JPEG = {(byte) 0xFF, (byte) 0xD8, (byte) 0xFF, (byte) 0xC0, 0x00, 0x0B, 0x08,
        0x00, 0x02, 0x00, 0x03, 0x01, (byte) 0xFF, (byte) 0xD9};

    private static byte[] utf8(String s) {
        return s.getBytes(StandardCharsets.UTF_8);
    }

    private static String para(String text) {
        return "<w:p><w:r><w:t>" + text + "</w:t></w:r></w:p>";
    }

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

    private static Map<String, byte[]> unzip(byte[] data) throws IOException {
        Map<String, byte[]> out = new LinkedHashMap<>();
        try (ZipInputStream zin = new ZipInputStream(new ByteArrayInputStream(data))) {
            ZipEntry e;
            while ((e = zin.getNextEntry()) != null) {
                ByteArrayOutputStream bo = new ByteArrayOutputStream();
                byte[] buf = new byte[4096];
                int n;
                while ((n = zin.read(buf)) > 0) bo.write(buf, 0, n);
                out.put(e.getName(), bo.toByteArray());
            }
        }
        return out;
    }

    /** A docx with three paragraphs, a table and the usual package parts. */
    private static byte[] sample() throws IOException {
        String body = para("one") + para("two") + "<w:tbl><w:tr><w:tc>" + para("cell") + "</w:tc></w:tr></w:tbl>"
                + para("three");
        Map<String, byte[]> parts = new LinkedHashMap<>();
        parts.put("[Content_Types].xml", utf8(TYPES));
        parts.put("_rels/.rels", utf8("<Relationships/>"));
        parts.put(DocxReader.DOCUMENT_PART, utf8(HEAD + body + TAIL));
        parts.put("word/_rels/document.xml.rels", utf8(RELS));
        parts.put("word/styles.xml", utf8(STYLES));
        parts.put("docProps/core.xml", utf8("<core/>"));
        return zip(parts);
    }

    private static String refusal(byte[] docx, byte[] img, int block) {
        try {
            DocxEdit.open(docx).insertPicture(block, img);
            return null;
        } catch (DocxEdit.EditException e) {
            return e.getMessage();
        } catch (IOException e) {
            return "io " + e.getMessage();
        }
    }

    public static void main(String[] args) throws Exception {
        byte[] original = sample();
        byte[] originalCopy = original.clone();
        Map<String, byte[]> before = unzip(original);

        // Insert into the second paragraph.
        DocxEdit ed = DocxEdit.open(original);
        int blocksBefore = ed.blockCount();
        int at = ed.insertPicture(1, PNG);
        check(at == 1, "picture goes into the paragraph chosen");
        check(ed.blockCount() == blocksBefore, "a paragraph picture adds no block");
        check(ed.paragraphText(1).equals("two"), "text of the paragraph is kept");
        byte[] copy = ed.toBytes();
        check(Arrays.equals(original, originalCopy), "original bytes unchanged");

        Map<String, byte[]> after = unzip(copy);
        String doc = new String(after.get(DocxReader.DOCUMENT_PART), StandardCharsets.UTF_8);
        check(doc.contains("<wp:inline"), "drawing is an inline picture");
        check(doc.contains("r:embed=\"rId2\""), "drawing points at the new relationship");
        check(doc.contains("<wp:docPr id=\"1\""), "picture has a docPr id");
        check(doc.contains("cx=\"9525\" cy=\"9525\""), "1x1 picture has 9525 EMU sides");
        String rels = new String(after.get("word/_rels/document.xml.rels"), StandardCharsets.UTF_8);
        check(rels.contains("Id=\"rId2\"") && rels.contains("relationships/image")
                && rels.contains("Target=\"media/hyv-picture-1.png\""), "image relationship added");
        check(rels.contains("Id=\"rId1\""), "old relationship kept");
        check(Arrays.equals(after.get("word/media/hyv-picture-1.png"), PNG), "media part holds the picture bytes");
        String types = new String(after.get("[Content_Types].xml"), StandardCharsets.UTF_8);
        check(types.contains("Extension=\"png\"") && types.contains("ContentType=\"image/png\""), "png content type added");

        // Every other part is byte for byte the same.
        for (String name : before.keySet()) {
            if (name.equals(DocxReader.DOCUMENT_PART) || name.equals("word/_rels/document.xml.rels")
                    || name.equals("[Content_Types].xml")) continue;
            check(Arrays.equals(before.get(name), after.get(name)), "part unchanged: " + name);
        }
        check(after.keySet().containsAll(before.keySet()), "no part was lost");

        // The copy opens with the reader and the editor, and keeps the four blocks.
        Content again = DocxReader.read(copy);
        check(again.blocks.size() == 4, "copy re-reads with the same blocks");
        check("two".equals(again.blocks.get(1).text), "copy keeps the paragraph text");
        check(DocxEdit.open(copy).blockCount() == 4, "copy opens in the editor");

        // Undo takes the picture, its relationship, media part and content type back out.
        DocxEdit undone = DocxEdit.open(original);
        undone.insertPicture(1, PNG);
        undone.undo();
        Map<String, byte[]> back = unzip(undone.toBytes());
        check(!back.containsKey("word/media/hyv-picture-1.png"), "undo removes the media part");
        check(Arrays.equals(back.get("word/_rels/document.xml.rels"), before.get("word/_rels/document.xml.rels")),
                "undo restores the relationships");
        check(Arrays.equals(back.get("[Content_Types].xml"), before.get("[Content_Types].xml")),
                "undo restores the content types");
        check(!new String(back.get(DocxReader.DOCUMENT_PART), StandardCharsets.UTF_8).contains("<wp:inline"),
                "undo removes the drawing");

        // No block selected: a new paragraph at the end of the document, before the section properties.
        DocxEdit endEd = DocxEdit.open(original);
        int last = endEd.insertPicture(-1, PNG);
        check(last == 4 && endEd.blockCount() == 5, "end of document gets a new paragraph");
        String endDoc = new String(unzip(endEd.toBytes()).get(DocxReader.DOCUMENT_PART), StandardCharsets.UTF_8);
        check(endDoc.indexOf("<wp:inline") > endDoc.indexOf("three")
                && endDoc.indexOf("<w:sectPr") > endDoc.indexOf("<wp:inline"), "picture after the last paragraph, before section");

        // A second picture gets its own names and ids.
        DocxEdit two = DocxEdit.open(original);
        two.insertPicture(0, PNG);
        two.insertPicture(0, JPEG);
        Map<String, byte[]> twoParts = unzip(two.toBytes());
        check(twoParts.containsKey("word/media/hyv-picture-1.png") && twoParts.containsKey("word/media/hyv-picture-1.jpeg"),
                "second picture gets its own media name");
        String twoDoc = new String(twoParts.get(DocxReader.DOCUMENT_PART), StandardCharsets.UTF_8);
        check(twoDoc.contains("<wp:docPr id=\"1\"") && twoDoc.contains("<wp:docPr id=\"2\""), "docPr ids are unique");
        String twoTypes = new String(twoParts.get("[Content_Types].xml"), StandardCharsets.UTF_8);
        check(twoTypes.contains("Extension=\"jpeg\"") && twoTypes.contains("image/jpeg"), "jpeg content type added");
        check(twoTypes.indexOf("Extension=\"png\"") == twoTypes.lastIndexOf("Extension=\"png\""), "png type added once");

        // Large pictures are scaled to 6 inches wide.
        byte[] wide = PNG.clone();
        wide[16] = 0; wide[17] = 0; wide[18] = 0x2E; wide[19] = (byte) 0xE0; // width 12000
        wide[20] = 0; wide[21] = 0; wide[22] = 0x17; wide[23] = 0x70; // height 6000
        DocxEdit sc = DocxEdit.open(original);
        sc.insertPicture(0, wide);
        String scDoc = new String(unzip(sc.toBytes()).get(DocxReader.DOCUMENT_PART), StandardCharsets.UTF_8);
        check(scDoc.contains("cx=\"5486400\" cy=\"2743200\""), "wide picture scaled to 6 inches");

        // Refusals: size limit, unknown type, not a picture, and nothing changes.
        byte[] big = new byte[(int) DocxEdit.MAX_PICTURE_BYTES + 1];
        System.arraycopy(PNG, 0, big, 0, PNG.length);
        check(DocxEdit.MSG_PICTURE_BIG.equals(refusal(original, big, 0)), "picture over 10 MB refused");
        check(DocxEdit.MSG_PICTURE_TYPE.equals(refusal(original, "GIF89a------".getBytes(StandardCharsets.US_ASCII), 0)),
                "gif refused as unknown type");
        check(DocxEdit.MSG_PICTURE_TYPE.equals(refusal(original, utf8("<svg xmlns=\"x\"/>"), 0)), "svg refused");
        check(DocxEdit.MSG_PICTURE_BROKEN.equals(refusal(original, new byte[0], 0)), "empty picture refused");
        check(DocxEdit.MSG_PICTURE_BROKEN.equals(refusal(original, Arrays.copyOf(PNG, 20), 0)), "cut picture refused");
        check(Arrays.equals(original, originalCopy), "original bytes unchanged after refusals");

        if (failed > 0) {
            System.out.println("DocxPictureTest failed: " + failed);
            System.exit(1);
        }
        System.out.println("DocxPictureTest ok");
    }
}
