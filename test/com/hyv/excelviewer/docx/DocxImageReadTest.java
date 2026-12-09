package com.hyv.excelviewer.docx;

import com.hyv.excelviewer.docx.DocxImages.Picture;
import com.hyv.excelviewer.docx.DocxImages.Status;
import com.hyv.excelviewer.docx.DocxReader.Block;
import com.hyv.excelviewer.docx.DocxReader.Content;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.HashMap;
import java.util.HashSet;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.Set;
import java.util.zip.ZipEntry;
import java.util.zip.ZipOutputStream;

/** Checks how the Word reader gets pictures: references, relations, types, placeholders and limits. */
public final class DocxImageReadTest {

    private static int failed = 0;

    private static void check(boolean ok, String what) {
        if (!ok) {
            failed++;
            System.out.println("FAIL: " + what);
        }
    }

    private static final String W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static final String HEAD = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
            + "<w:document xmlns:w=\"" + W + "\""
            + " xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\""
            + " xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\""
            + " xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\""
            + " xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><w:body>";
    private static final String TAIL = "</w:body></w:document>";

    private static final String REL_HEAD = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
            + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">";
    private static final String REL_TAIL = "</Relationships>";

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

    private static byte[] png(int size) {
        byte[] b = new byte[size];
        byte[] head = {(byte) 0x89, 'P', 'N', 'G', 13, 10, 26, 10};
        System.arraycopy(head, 0, b, 0, Math.min(head.length, size));
        return b;
    }

    /** An inline or anchored picture that points at the given relationship id. */
    private static String drawing(String rId, boolean anchored) {
        String tag = anchored ? "wp:anchor" : "wp:inline";
        return "<w:r><w:drawing><" + tag + "><a:graphic><a:graphicData><pic:pic><pic:blipFill>"
                + "<a:blip r:embed=\"" + rId + "\"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></"
                + tag + "></w:drawing></w:r>";
    }

    private static String run(String text) {
        return "<w:r><w:t xml:space=\"preserve\">" + text + "</w:t></w:r>";
    }

    private static String rel(String id, String target, boolean external) {
        return "<Relationship Id=\"" + id + "\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/"
                + "relationships/image\" Target=\"" + target + "\""
                + (external ? " TargetMode=\"External\"" : "") + "/>";
    }

    /** A docx with the given body markup, relationship markup and media parts. Rels may be null for none. */
    private static byte[] docx(String bodyXml, String relsXml, Map<String, byte[]> media) throws IOException {
        Map<String, byte[]> parts = new LinkedHashMap<>();
        parts.put(DocxReader.DOCUMENT_PART, utf8(HEAD + bodyXml + TAIL));
        if (relsXml != null) parts.put(DocxImages.REL_PART, utf8(REL_HEAD + relsXml + REL_TAIL));
        if (media != null) parts.putAll(media);
        return zip(parts);
    }

    private static Block onlyBlock(Content c) {
        return c.blocks.get(0);
    }

    private static String refusal(byte[] data) {
        try {
            DocxReader.read(data);
            return null;
        } catch (IOException ex) {
            return ex.getMessage();
        }
    }

    public static void main(String[] args) throws IOException {
        // Target resolution: relative to the word folder, absolute from the package root, and folded.
        check("word/media/a.png".equals(DocxImages.resolveTarget("media/a.png")), "relative target resolves under word/");
        check("word/media/a.png".equals(DocxImages.resolveTarget("/word/media/a.png")), "absolute target is from the root");
        check("word/media/a.png".equals(DocxImages.resolveTarget("./media/./a.png")), "dot segments fold");
        check("word/media/a.png".equals(DocxImages.resolveTarget("media\\a.png")), "backslash treated as a slash");
        check("".equals(DocxImages.resolveTarget("../../etc/a.png")), "target leaving the package is empty");
        check("".equals(DocxImages.resolveTarget("")), "empty target is empty");

        // Type sniffing from the bytes, not the name.
        check("png".equals(DocxImages.kindOf(png(20))), "png signature");
        check("jpeg".equals(DocxImages.kindOf(new byte[] {(byte) 0xFF, (byte) 0xD8, (byte) 0xFF, (byte) 0xE0, 0, 0})),
                "jpeg signature");
        check("gif".equals(DocxImages.kindOf(utf8("GIF89a....."))), "gif signature");
        byte[] bmp = new byte[30];
        bmp[0] = 'B';
        bmp[1] = 'M';
        check("bmp".equals(DocxImages.kindOf(bmp)), "bmp signature");
        check(DocxImages.kindOf(utf8("GIF")) == null, "truncated type gives none");
        check(DocxImages.kindOf(utf8("%PDF-1.4 text")) == null, "pdf is not a shown type");
        check(DocxImages.kindOf(null) == null, "null bytes give none");

        // The media budget and the show cap.
        check(DocxImages.keepsMedia(0, DocxImages.MAX_MEDIA_BYTES), "exactly the budget is kept");
        check(!DocxImages.keepsMedia(DocxImages.MAX_MEDIA_BYTES, 1), "past the budget is not kept");
        check(!DocxImages.keepsMedia(0, -1), "negative size is not kept");

        // Inline and anchored pictures in one paragraph, in document order, with the caption text.
        Map<String, byte[]> media = new LinkedHashMap<>();
        media.put("word/media/image1.png", png(64));
        media.put("word/media/image2.png", png(64));
        String body = para(run("Caption ") + drawing("rId1", false) + drawing("rId2", true));
        String rels = rel("rId1", "media/image1.png", false) + rel("rId2", "media/image2.png", false);
        Content c = DocxReader.read(docx(body, rels, media));
        Block b = onlyBlock(c);
        check("Caption ".equals(b.text), "caption text is kept and drawings add no text: [" + b.text + "]");
        check(b.pictures.size() == 2, "two pictures in the paragraph");
        check(b.pictures.size() == 2 && b.pictures.get(0).status == Status.SHOW
                && "png".equals(b.pictures.get(0).kind) && !b.pictures.get(0).anchored,
                "first picture is an inline png");
        check(b.pictures.size() == 2 && b.pictures.get(1).anchored, "second picture is anchored");
        check(b.pictures.size() == 2 && Arrays.equals(png(64), b.pictures.get(1).bytes),
                "anchored picture bytes match the media part");
        check(b.pictures.size() == 2 && "word/media/image2.png".equals(b.pictures.get(1).part),
                "picture names its media part");

        // A paragraph without pictures has an empty list; a table block has none.
        Content plain = DocxReader.read(docx(para(run("Just text")), null, null));
        check(onlyBlock(plain).pictures.isEmpty(), "paragraph without pictures has none");

        // Missing relation, external target, unknown type and a target that leaves the package.
        Map<String, byte[]> odd = new LinkedHashMap<>();
        odd.put("word/media/bad.bin", utf8("this is not an image"));
        String oddBody = para(drawing("rMissing", false) + drawing("rExt", false) + drawing("rBad", false)
                + drawing("rOut", false));
        String oddRels = rel("rExt", "http://example.com/x.png", true) + rel("rBad", "media/bad.bin", false)
                + rel("rOut", "../../x.png", false);
        List<Picture> ps = DocxReader.read(docx(oddBody, oddRels, odd)).blocks.get(0).pictures;
        check(ps.size() == 4, "four references in the odd paragraph");
        check(ps.size() == 4 && ps.get(0).status == Status.MISSING, "absent relation is missing");
        check(ps.size() == 4 && ps.get(1).status == Status.MISSING, "external target is missing and never read");
        check(ps.size() == 4 && ps.get(2).status == Status.UNKNOWN_TYPE, "unknown bytes are unknown type");
        check(ps.size() == 4 && ps.get(3).status == Status.MISSING, "target outside the package is missing");
        check(ps.size() == 4 && DocxImages.MSG_MISSING.equals(ps.get(0).note()), "missing note is the plain placeholder");
        check(ps.size() == 4 && ps.get(0).bytes == null && ps.get(2).bytes == null, "no bytes for unshown pictures");
        check(ps.size() == 4 && DocxImages.MSG_MISSING.equals(ps.get(2).note()), "unknown type uses the same note");

        // Too big for the show cap but present, and too big for the budget (skipped), each says too big.
        Map<String, byte[]> big = new LinkedHashMap<>();
        big.put("word/media/huge.png", png((int) DocxImages.MAX_SHOW_BYTES + 1));
        String bigBody = para(drawing("rHuge", false));
        String bigRels = rel("rHuge", "media/huge.png", false);
        Picture huge = DocxReader.read(docx(bigBody, bigRels, big)).blocks.get(0).pictures.get(0);
        check(huge.status == Status.TOO_BIG && DocxImages.MSG_TOO_BIG.equals(huge.note()),
                "picture over the show cap is too big");

        Set<String> skipped = new HashSet<>(Arrays.asList("word/media/over.png"));
        Map<String, String> rmap = new HashMap<>();
        rmap.put("rOver", "word/media/over.png");
        List<DocxImages.Ref> one = new ArrayList<>();
        one.add(new DocxImages.Ref("rOver", false));
        Picture budget = DocxImages.resolve(one.get(0), rmap, new HashMap<String, byte[]>(), skipped, new int[] {0});
        check(budget.status == Status.TOO_BIG, "media skipped for the budget is too big");

        // The count limit: references past the limit say so; each one still counts toward the limit.
        StringBuilder many = new StringBuilder();
        for (int i = 0; i <= DocxImages.MAX_SHOWN; i++) many.append(drawing("rNone", false));
        List<Picture> over = DocxReader.read(docx(para(many.toString()), null, null)).blocks.get(0).pictures;
        check(over.size() == DocxImages.MAX_SHOWN + 1, "all references are listed");
        check(over.size() == DocxImages.MAX_SHOWN + 1 && over.get(DocxImages.MAX_SHOWN - 1).status == Status.MISSING,
                "the last one within the limit is still resolved");
        check(over.size() == DocxImages.MAX_SHOWN + 1 && over.get(DocxImages.MAX_SHOWN).status == Status.OVER_LIMIT
                && DocxImages.MSG_OVER_LIMIT.equals(over.get(DocxImages.MAX_SHOWN).note()),
                "the reference past the limit is over the limit");

        // A damaged relationship part loses its pictures but not the text; a risky one refuses the file.
        Map<String, byte[]> broken = new LinkedHashMap<>();
        broken.put(DocxReader.DOCUMENT_PART, utf8(HEAD + para(run("Still here") + drawing("rId1", false)) + TAIL));
        broken.put(DocxImages.REL_PART, utf8("this is not xml"));
        Content still = DocxReader.read(zip(broken));
        check("Still here".equals(still.blocks.get(0).text), "text survives a damaged relationship part");
        check(still.blocks.get(0).pictures.size() == 1
                && still.blocks.get(0).pictures.get(0).status == Status.MISSING,
                "a damaged relationship part leaves the picture missing");

        String risky = refusal(docx(para(run("x")), "<!DOCTYPE Relationships [<!ENTITY e \"x\">]>"
                + rel("rId1", "media/a.png", false), null));
        check(DocxReader.MSG_UNSAFE.equals(risky), "a DTD in the relationship part refuses the file");

        // Pictures are only read from top-level paragraphs; a table cell keeps its text and no pictures.
        String tbl = "<w:tbl><w:tr><w:tc><w:p>" + run("cell") + drawing("rId1", false) + "</w:p></w:tc></w:tr></w:tbl>";
        Content t = DocxReader.read(docx(tbl, rel("rId1", "media/image1.png", false), media));
        check(t.blocks.size() == 1 && t.blocks.get(0).isTable() && t.blocks.get(0).pictures.isEmpty(),
                "a table block carries no pictures");

        // Every picture has the same plain note rule, and shown pictures have none.
        check(DocxImages.noteFor(Status.SHOW) == null, "a shown picture has no note");

        if (failed > 0) {
            System.out.println("DocxImageReadTest: " + failed + " check(s) failed");
            System.exit(1);
        }
        System.out.println("DocxImageReadTest: all checks passed");
    }

    private static String para(String inner) {
        return "<w:p>" + inner + "</w:p>";
    }
}
