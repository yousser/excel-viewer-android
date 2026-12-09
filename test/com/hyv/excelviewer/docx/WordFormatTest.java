package com.hyv.excelviewer.docx;

import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.Collections;
import java.util.HashMap;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.zip.ZipEntry;
import java.util.zip.ZipOutputStream;

/** Host checks for the formatting rules: style inheritance, alignment, colours, fonts, spacing and the page. */
public final class WordFormatTest {
    private static int failed = 0;

    private static void check(boolean ok, String what) {
        if (!ok) {
            failed++;
            System.out.println("FAIL: " + what);
        }
    }

    private static Map<String, String> map(String... kv) {
        Map<String, String> m = new HashMap<>();
        for (int i = 0; i < kv.length; i += 2) m.put(kv[i], kv[i + 1]);
        return m;
    }

    private static WordStyles.Style style(String id, String type, String basedOn, boolean def,
            Map<String, String> para, Map<String, String> run) {
        return new WordStyles.Style(id, type, basedOn, def, para, run);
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

    private static byte[] utf8(String s) {
        return s.getBytes(StandardCharsets.UTF_8);
    }

    private static final String W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";

    private static final String STYLES = "<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:styles " + W + ">"
            + "<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii=\"Times New Roman\"/><w:sz w:val=\"24\"/>"
            + "</w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after=\"160\" w:line=\"259\""
            + " w:lineRule=\"auto\"/></w:pPr></w:pPrDefault></w:docDefaults>"
            + "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/>"
            + "<w:pPr><w:jc w:val=\"both\"/></w:pPr></w:style>"
            + "<w:style w:type=\"paragraph\" w:styleId=\"Heading1\"><w:name w:val=\"heading 1\"/>"
            + "<w:basedOn w:val=\"Normal\"/><w:pPr><w:spacing w:before=\"240\"/><w:outlineLvl w:val=\"0\"/></w:pPr>"
            + "<w:rPr><w:b/><w:color w:val=\"2E74B5\"/><w:sz w:val=\"32\"/></w:rPr></w:style>"
            + "<w:style w:type=\"character\" w:styleId=\"Mark\"><w:rPr><w:highlight w:val=\"yellow\"/>"
            + "<w:u w:val=\"single\"/></w:rPr></w:style>"
            + "</w:styles>";

    private static String body(String inner) {
        return "<w:body>" + inner + "</w:body>";
    }

    private static String run(String text) {
        return "<w:r><w:t xml:space=\"preserve\">" + text + "</w:t></w:r>";
    }

    private static String styled(String text, String rPr) {
        return "<w:r><w:rPr>" + rPr + "</w:rPr><w:t xml:space=\"preserve\">" + text + "</w:t></w:r>";
    }

    private static byte[] docx(String document, String styles) throws IOException {
        Map<String, byte[]> parts = new LinkedHashMap<>();
        parts.put(DocxReader.DOCUMENT_PART, utf8("<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:document " + W
                + ">" + document + "</w:document>"));
        if (styles != null) parts.put("word/styles.xml", utf8(styles));
        return zip(parts);
    }

    public static void main(String[] args) throws Exception {
        // Style inheritance: document defaults, the default paragraph style, based-on chains and direct formatting.
        Map<String, String> docPara = map("before", "0", "after", "160");
        Map<String, String> docRun = map("font", "serif", "sz", "24");
        List<WordStyles.Style> list = Arrays.asList(
                style("Normal", "paragraph", null, true, map("jc", "both"), map("sz", "22")),
                style("H", "paragraph", "Normal", false, map("before", "240"), map("b", "1", "sz", "32")),
                style("C", "character", null, false, null, map("color", "FF0000", "sz", "28")));
        WordStyles ws = new WordStyles(docPara, docRun, list);
        Map<String, String> p0 = ws.paragraph(null);
        check("both".equals(p0.get("jc")) && "0".equals(p0.get("before")), "no style takes the default paragraph style");
        Map<String, String> ph = ws.paragraph("H");
        check("both".equals(ph.get("jc")) && "240".equals(ph.get("before")) && "160".equals(ph.get("after")),
                "based-on chain adds the base formatting and keeps the defaults");
        Map<String, String> rh = ws.run("H", null, Collections.<String, String>emptyMap());
        check("1".equals(rh.get("b")) && "32".equals(rh.get("sz")) && "serif".equals(rh.get("font")),
                "heading run takes its style, then the defaults");
        Map<String, String> rd = ws.run(null, null, map("sz", "40"));
        check("40".equals(rd.get("sz")), "direct size wins over the default paragraph style");
        Map<String, String> rc = ws.run("H", "C", Collections.<String, String>emptyMap());
        check("28".equals(rc.get("sz")) && "FF0000".equals(rc.get("color")) && "1".equals(rc.get("b")),
                "character style is stronger than the paragraph style");
        Map<String, String> loop = new WordStyles(docPara, docRun, Arrays.asList(
                style("A", "paragraph", "B", false, map("jc", "center"), null),
                style("B", "paragraph", "A", false, map("before", "60"), null))).paragraph("A");
        check("center".equals(loop.get("jc")) && "60".equals(loop.get("before")),
                "a looping chain of styles stops without a hang");
        Map<String, String> missing = new WordStyles(docPara, docRun, list).paragraph("Nope");
        check("both".equals(missing.get("jc")) && "0".equals(missing.get("before")),
                "an unknown style id uses the default paragraph style");

        // Alignment: left and right are literal; start and end follow the reading direction.
        check(WordFormat.align(null) == WordFormat.LEFT, "no alignment is left");
        check(WordFormat.align(map("jc", "center")) == WordFormat.CENTER, "centre");
        check(WordFormat.align(map("jc", "both")) == WordFormat.JUSTIFY, "both is justified");
        check(WordFormat.align(map("jc", "right")) == WordFormat.RIGHT, "right is literal");
        check(WordFormat.align(map("jc", "end")) == WordFormat.RIGHT, "end in a left-to-right paragraph is right");
        check(WordFormat.align(map("jc", "start", "bidi", "1")) == WordFormat.RIGHT,
                "start in a right-to-left paragraph is right");
        check(WordFormat.align(map("jc", "end", "bidi", "1")) == WordFormat.LEFT,
                "end in a right-to-left paragraph is left");
        check(WordFormat.align(map("bidi", "1")) == WordFormat.RIGHT, "a right-to-left paragraph starts on the right");
        check(WordFormat.align(map("jc", "left", "bidi", "1")) == WordFormat.RIGHT,
                "left in a right-to-left paragraph is the start edge, on the right");

        // Colours, highlight, fonts and line spacing.
        check("FF00AA".equals(WordFormat.hex("ff00aa")), "hex colour is upper case");
        check(WordFormat.hex("auto") == null && WordFormat.hex("12345") == null && WordFormat.hex("GG0000") == null,
                "auto and bad colours are none");
        check("FFFF00".equals(WordFormat.highlight("yellow")) && WordFormat.highlight("none") == null,
                "highlight names");
        check("mono".equals(WordFormat.family("Courier New")) && "serif".equals(WordFormat.family("Times New Roman"))
                && "sans".equals(WordFormat.family("Arial")) && "sans".equals(WordFormat.family("Arial sans-serif"))
                && WordFormat.family("  ") == null, "font groups");
        check(Math.abs(WordFormat.lineMultiple(360, "auto", 22) - 1.5f) < 0.001f, "auto line spacing is a multiple");
        check(WordFormat.lineMultiple(0, "auto", 22) == 1f && WordFormat.lineMultiple(100000, "auto", 0) == 4f,
                "line spacing is kept between the bounds");

        // The reader: formatting resolved per paragraph and per run, the page background and the page borders.
        String doc = body(
                "<w:p><w:pPr><w:pStyle w:val=\"Heading1\"/></w:pPr>" + run("Title") + "</w:p>"
                + "<w:p>" + run("plain ")
                + "<w:r><w:rPr><w:rStyle w:val=\"Mark\"/><w:color w:val=\"FF0000\"/></w:rPr>"
                + "<w:t xml:space=\"preserve\">mark</w:t></w:r>"
                + styled(" code", "<w:rFonts w:ascii=\"Courier New\"/><w:i/>") + "</w:p>"
                + "<w:p><w:pPr><w:ind w:left=\"720\" w:hanging=\"360\"/><w:shd w:val=\"clear\" w:color=\"auto\""
                + " w:fill=\"E7E6E6\"/></w:pPr>" + run("hang") + "</w:p>"
                + "<w:p><w:pPr><w:bidi/><w:ind w:start=\"720\"/><w:spacing w:before=\"120\" w:after=\"0\""
                + " w:line=\"360\" w:lineRule=\"exact\"/></w:pPr>" + run("مرحبا") + "</w:p>"
                + "<w:sectPr><w:pgBorders><w:top w:val=\"single\" w:sz=\"12\" w:color=\"1F4E79\"/></w:pgBorders>"
                + "</w:sectPr>");
        String document = "<w:background w:color=\"FFF8E1\"/>" + doc;
        DocxReader.Content c = DocxReader.read(docx(document, STYLES));
        List<DocxReader.Block> b = c.blocks;
        check(b.size() == 4, "four paragraphs read, got " + b.size());
        if (b.size() < 4) {
            finish();
            return;
        }
        DocxReader.Block title = b.get(0);
        check(title.heading == 1, "heading from its style");
        check(title.bold && title.sizeHalfPt == 32, "heading bold and size from its style");
        check(title.align == WordFormat.JUSTIFY, "heading takes the justified default through its base style");
        check("240".equals(title.para.get("before")) && "160".equals(title.para.get("after"))
                && "259".equals(title.para.get("line")) && "auto".equals(title.para.get("lineRule")),
                "spacing from the defaults and the style");
        check(title.spans.size() == 1 && "2E74B5".equals(title.spans.get(0).format.get("color")),
                "heading run colour");

        DocxReader.Block mix = b.get(1);
        check("plain mark code".equals(mix.text), "runs join into the paragraph text");
        check(mix.spans.size() == 3, "three spans, got " + mix.spans.size());
        if (mix.spans.size() == 3) {
            DocxReader.Span plain = mix.spans.get(0);
            DocxReader.Span mark = mix.spans.get(1);
            DocxReader.Span code = mix.spans.get(2);
            check(plain.start == 0 && plain.end == 6 && !plain.format.containsKey("hl"), "plain span");
            check(mark.start == 6 && mark.end == 10 && "FFFF00".equals(mark.format.get("hl"))
                    && "FF0000".equals(mark.format.get("color")) && "1".equals(mark.format.get("u")),
                    "character style highlight and underline with a direct colour");
            check("mono".equals(code.format.get("font")) && "1".equals(code.format.get("i")), "monospace italic run");
        }

        DocxReader.Block hang = b.get(2);
        check("720".equals(hang.para.get("indLeft")) && "-360".equals(hang.para.get("indFirst")),
                "hanging indent is a negative first line indent");
        check(hang.indentTw == 720, "left indent kept for the list fallback");
        check("E7E6E6".equals(hang.para.get("shade")), "paragraph shading");

        DocxReader.Block rtl = b.get(3);
        check(rtl.align == WordFormat.JUSTIFY, "right-to-left paragraph keeps the inherited justification");
        check("720".equals(rtl.para.get("indRight")) && rtl.para.get("indLeft") == null,
                "start indent of a right-to-left paragraph is on the right");
        check("120".equals(rtl.para.get("before")) && "0".equals(rtl.para.get("after"))
                && "360".equals(rtl.para.get("line")) && "exact".equals(rtl.para.get("lineRule")),
                "direct spacing and exact line spacing");

        DocxReader.Page page = c.page;
        check("FFF8E1".equals(page.background), "page background from the file");
        check("1F4E79".equals(page.borderColour) && page.borderEighthPt == 12, "page border colour and width");

        // Without a background or borders the sheet keeps its plain values.
        DocxReader.Content plain = DocxReader.read(docx(body(
                "<w:p>" + run("x") + "</w:p>"), null));
        check(plain.page.background == null && plain.page.borderColour == null && plain.page.borderEighthPt == 0,
                "no background or border when the file has none");
        check(plain.blocks.get(0).spans.size() == 1 && plain.blocks.get(0).align == WordFormat.LEFT,
                "a file with no styles part still reads");

        finish();
    }

    private static void finish() {
        if (failed > 0) {
            System.out.println("WordFormatTest failed " + failed);
            System.exit(1);
        }
        System.out.println("WordFormatTest: all checks passed");
    }
}
