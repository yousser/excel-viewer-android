package com.hyv.excelviewer.docx;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.EOFException;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.util.ArrayList;
import java.util.Collections;
import java.util.HashMap;
import java.util.HashSet;
import java.util.List;
import java.util.Map;
import java.util.Set;
import java.util.zip.ZipEntry;
import java.util.zip.ZipException;
import java.util.zip.ZipInputStream;
import javax.xml.XMLConstants;
import javax.xml.parsers.DocumentBuilderFactory;
import org.w3c.dom.Document;
import org.w3c.dom.Element;
import org.w3c.dom.NamedNodeMap;
import org.w3c.dom.Node;

/**
 * Reads the text of a Word file (docx) for a read-only view: paragraphs with their heading level and bold or italic
 * flags, and tables as rows of cell texts. Only the main text part is read. Pictures in top-level paragraphs are read
 * with their paragraph, within a media budget; pictures inside tables, headers, footers and comments are left out.
 * Tracked deletions are dropped while insertions are shown as ordinary text.
 *
 * The file is never changed. It is read with the same safety rules as the spreadsheet reader: a DTD is refused in
 * UTF-8 and both UTF-16 byte orders, parts and total size are capped, and the parser does not expand entities.
 * Pure logic, so the host tests check it without an Android device.
 */
public final class DocxReader {
    private DocxReader() {
    }

    /** The most top-level paragraphs read from one file. */
    public static final int MAX_PARAGRAPHS = 20000;

    /** The most table rows read from one table. */
    public static final int MAX_TABLE_ROWS = 2000;

    /** The most cells read from one row. */
    public static final int MAX_CELLS_PER_ROW = 200;

    /** The most UTF-8 bytes of text read from the whole file. */
    public static final long MAX_TEXT_BYTES = 5L * 1024 * 1024;

    static final int MAX_PART_BYTES = 25 * 1024 * 1024;
    static final long MAX_TOTAL_BYTES = 100L * 1024 * 1024;
    static final int MAX_PARTS = 2000;

    /** The part of the zip file that holds the text of the document. */
    public static final String DOCUMENT_PART = "word/document.xml";
    private static final String STYLES_PART = "word/styles.xml";
    private static final String WORKBOOK_PART = "xl/workbook.xml";
    private static final String NUMBERING_PART = "word/numbering.xml";
    /** The indent keys a list level can set. A paragraph's own indents win over them. */
    private static final String[] LIST_INDENTS = {WordFormat.IND_LEFT, WordFormat.IND_RIGHT, WordFormat.IND_FIRST};

    /** Plain messages for the member. They are read out loud, so they stay in Arabic. */
    public static final String MSG_UNSUPPORTED = "هذه الصيغة غير مدعومة، جرّب ملف docx.";
    public static final String MSG_NOT_WORD = "هذا الملف ليس ملف وورد صالحا.";
    public static final String MSG_LOCKED = "هذا الملف مقفل بكلمة سر أو محمي، لا يمكن فتحه هنا.";
    public static final String MSG_UNSAFE = "هذا الملف يحتوي على تعليمات غير آمنة، لن يُفتح.";
    public static final String MSG_BROKEN = "تعذّر قراءة نص هذا الملف.";
    public static final String MSG_TOO_BIG = "هذا الملف كبير جدا.";
    public static final String MSG_CUT = "لم يتسع الملف للعرض كاملا، عُرض الجزء الذي يتسع فقط.";

    /** One block of the text: a paragraph (rows is null) or a table (text is null). */
    public static final class Block {
        /** The paragraph text, with tabs as tab characters and line breaks as new lines. Null for a table. */
        public final String text;
        /** 0 for body text, 1 to 3 for a heading taken from its style. */
        public final int heading;
        public final boolean bold;
        public final boolean italic;
        /** The table rows, each a list of cell texts. Null for a paragraph. */
        public final List<List<String>> rows;
        /** The pictures in this paragraph, in order. Empty for a table and for a paragraph without pictures. */
        public final List<DocxImages.Picture> pictures;
        /** 0 left, 1 centred, 2 right, 3 justified. Paragraphs only. */
        public final int align;
        /** Left indent in twips (1/20 of a point), 0 when none. */
        public final int indentTw;
        /** Text size of the first sized run in half points, 0 when the file does not give one. */
        public final int sizeHalfPt;
        /** The marker of a list item ("•", "1.", "b)"), "" for a numbered item with no marker, null when not a list item. */
        public final String listMarker;
        /** True when the paragraph starts a new page: a page break or section break before it, or "page break before". */
        public final boolean pageBreakBefore;
        /** Table column widths in twips. Empty for a paragraph or when the file gives no grid. */
        public final List<Integer> columnWidthsTw;
        /** The resolved paragraph formatting under the keys of WordFormat. Empty for a table. */
        public final Map<String, String> para;
        /** The runs of the paragraph with their own formatting, in order. Empty for a table. */
        public final List<Span> spans;
        /**
         * For each row, the number of grid columns each cell spans, one entry per child cell in the same order as the
         * row. Empty for a paragraph, and for a table read without spans.
         */
        public final List<List<Integer>> cellSpans;

        private Block(String text, int heading, boolean bold, boolean italic, List<List<String>> rows,
                List<DocxImages.Picture> pictures, int align, int indentTw, int sizeHalfPt, String listMarker,
                boolean pageBreakBefore, List<Integer> columnWidthsTw, Map<String, String> para, List<Span> spans,
                List<List<Integer>> cellSpans) {
            this.text = text;
            this.heading = heading;
            this.bold = bold;
            this.italic = italic;
            this.rows = rows;
            this.pictures = pictures;
            this.align = align;
            this.indentTw = indentTw;
            this.sizeHalfPt = sizeHalfPt;
            this.listMarker = listMarker;
            this.pageBreakBefore = pageBreakBefore;
            this.columnWidthsTw = columnWidthsTw;
            this.para = para;
            this.spans = spans;
            this.cellSpans = cellSpans;
        }

        static Block paragraph(String text, int heading, boolean bold, boolean italic) {
            return paragraph(text, heading, bold, italic, Collections.<DocxImages.Picture>emptyList());
        }

        static Block paragraph(String text, int heading, boolean bold, boolean italic,
                List<DocxImages.Picture> pictures) {
            return paragraph(text, heading, bold, italic, pictures, 0, 0, 0, null, false);
        }

        static Block paragraph(String text, int heading, boolean bold, boolean italic,
                List<DocxImages.Picture> pictures, int align, int indentTw, int sizeHalfPt, String listMarker,
                boolean pageBreakBefore) {
            return paragraph(text, heading, bold, italic, pictures, align, indentTw, sizeHalfPt, listMarker,
                    pageBreakBefore, Collections.<String, String>emptyMap(), Collections.<Span>emptyList());
        }

        static Block paragraph(String text, int heading, boolean bold, boolean italic,
                List<DocxImages.Picture> pictures, int align, int indentTw, int sizeHalfPt, String listMarker,
                boolean pageBreakBefore, Map<String, String> para, List<Span> spans) {
            return new Block(text, heading, bold, italic, null, Collections.unmodifiableList(pictures), align,
                    indentTw, sizeHalfPt, listMarker, pageBreakBefore, Collections.<Integer>emptyList(),
                    Collections.unmodifiableMap(para), Collections.unmodifiableList(spans),
                    Collections.<List<Integer>>emptyList());
        }

        static Block table(List<List<String>> rows) {
            return table(rows, Collections.<Integer>emptyList(), false);
        }

        static Block table(List<List<String>> rows, List<Integer> widths, boolean pageBreakBefore) {
            return table(rows, widths, pageBreakBefore, Collections.<List<Integer>>emptyList());
        }

        static Block table(List<List<String>> rows, List<Integer> widths, boolean pageBreakBefore,
                List<List<Integer>> cellSpans) {
            return new Block(null, 0, false, false, Collections.unmodifiableList(rows),
                    Collections.<DocxImages.Picture>emptyList(), 0, 0, 0, null, pageBreakBefore,
                    Collections.unmodifiableList(widths), Collections.<String, String>emptyMap(),
                    Collections.<Span>emptyList(), Collections.unmodifiableList(cellSpans));
        }

        public boolean isTable() {
            return rows != null;
        }
    }

    /** A run of a paragraph with its own formatting. Start and end are offsets in the paragraph text. */
    public static final class Span {
        public final int start;
        public final int end;
        /** The resolved run formatting under the keys of WordFormat. */
        public final Map<String, String> format;

        Span(int start, int end, Map<String, String> format) {
            this.start = start;
            this.end = end;
            this.format = Collections.unmodifiableMap(format);
        }
    }

    /**
     * The size and margins of the page, in twips (1/20 of a point). Defaults are A4 with 2.5 cm margins. The
     * background is the page colour of the file, as six hex digits, or null for none. The border colour and width
     * (in eighths of a point) are from the page borders of the file; the width is 0 when there is no border.
     */
    public static final class Page {
        public final int widthTw;
        public final int heightTw;
        public final int topTw;
        public final int bottomTw;
        public final int leftTw;
        public final int rightTw;
        public final String background;
        public final String borderColour;
        public final int borderEighthPt;

        Page(int widthTw, int heightTw, int topTw, int bottomTw, int leftTw, int rightTw, String background,
                String borderColour, int borderEighthPt) {
            this.widthTw = widthTw;
            this.heightTw = heightTw;
            this.topTw = topTw;
            this.bottomTw = bottomTw;
            this.leftTw = leftTw;
            this.rightTw = rightTw;
            this.background = background;
            this.borderColour = borderColour;
            this.borderEighthPt = borderEighthPt;
        }

        /** The page the reader uses when the file gives no size. */
        public static Page standard() {
            return new Page(11906, 16838, 1440, 1440, 1440, 1440, null, null, 0);
        }
    }

    /** The blocks of the document in reading order. Truncated is true when a limit cut the text short. */
    public static final class Content {
        public final List<Block> blocks;
        public final boolean truncated;
        public final Page page;

        private Content(List<Block> blocks, boolean truncated, Page page) {
            this.blocks = Collections.unmodifiableList(blocks);
            this.truncated = truncated;
            this.page = page;
        }
    }

    /**
     * True when the bytes are a zip file with a Word text part and no spreadsheet part. Used to recognise a Word file
     * by its content, not only by its name.
     */
    public static boolean isDocx(byte[] data) {
        if (data == null || isOle(data)) return false;
        boolean word = false;
        try (ZipInputStream zin = new ZipInputStream(new ByteArrayInputStream(data))) {
            ZipEntry e;
            int count = 0;
            while ((e = zin.getNextEntry()) != null && count++ < MAX_PARTS) {
                String name = e.getName();
                if (WORKBOOK_PART.equals(name)) return false;
                if (DOCUMENT_PART.equals(name)) word = true;
            }
        } catch (IOException ex) {
            return false;
        }
        return word;
    }

    /** Reads the text of a docx file. Throws an IOException whose message is a plain Arabic sentence when it cannot. */
    public static Content read(byte[] data) throws IOException {
        if (data == null || data.length < 4) throw new IOException(MSG_NOT_WORD);
        if (isOle(data)) throw new IOException(MSG_LOCKED);
        Map<String, byte[]> parts = new HashMap<>();
        Map<String, byte[]> media = new HashMap<>();
        Set<String> skipped = new HashSet<>();
        long total = 0;
        long mediaBytes = 0;
        int count = 0;
        try (ZipInputStream zin = new ZipInputStream(new ByteArrayInputStream(data))) {
            ZipEntry e;
            while ((e = zin.getNextEntry()) != null) {
                if (++count > MAX_PARTS) throw new IOException(MSG_TOO_BIG);
                if (e.isDirectory()) continue;
                ByteArrayOutputStream bo = new ByteArrayOutputStream();
                byte[] buf = new byte[8192];
                int n;
                while ((n = zin.read(buf)) > 0) {
                    if (bo.size() + n > MAX_PART_BYTES || total + bo.size() + n > MAX_TOTAL_BYTES) {
                        throw new IOException(MSG_TOO_BIG);
                    }
                    bo.write(buf, 0, n);
                }
                total += bo.size();
                String name = e.getName();
                if (DOCUMENT_PART.equals(name) || STYLES_PART.equals(name) || DocxImages.REL_PART.equals(name)
                        || NUMBERING_PART.equals(name)) {
                    parts.put(name, bo.toByteArray());
                } else if (name.startsWith(DocxImages.MEDIA_PREFIX)) {
                    // Media is kept in zip order until the budget is spent; the rest only lets their pictures say so.
                    if (DocxImages.keepsMedia(mediaBytes, bo.size())) {
                        media.put(name, bo.toByteArray());
                        mediaBytes += bo.size();
                    } else {
                        skipped.add(name);
                    }
                }
            }
        } catch (ZipException | EOFException ex) {
            throw new IOException(MSG_NOT_WORD, ex);
        }
        // Bytes that are not a zip file give no entries at all.
        if (count == 0) throw new IOException(MSG_NOT_WORD);
        byte[] doc = parts.get(DOCUMENT_PART);
        if (doc == null) throw new IOException(MSG_UNSUPPORTED);
        Map<String, Integer> levels = styleLevels(parts.get(STYLES_PART));
        WordStyles formats = styleFormats(parts.get(STYLES_PART));
        ListNumbers numbers = new ListNumbers(numberings(parts.get(NUMBERING_PART)));
        Map<String, String> rels;
        try {
            rels = DocxImages.relations(parts.get(DocxImages.REL_PART));
        } catch (IOException ex) {
            // A risky relationship part refuses the file; a damaged one only loses its pictures.
            if (MSG_UNSAFE.equals(ex.getMessage())) throw ex;
            rels = new HashMap<>();
        }
        Element body;
        Element root;
        try {
            Document xml = parseXml(doc);
            root = xml.getDocumentElement();
            body = firstNamed(root, "body");
        } catch (RuntimeException ex) {
            throw new IOException(MSG_BROKEN, ex);
        }
        if (body == null) throw new IOException(MSG_BROKEN);
        Walker w = new Walker(levels, formats, rels, media, skipped, numbers);
        try {
            w.body(body);
        } catch (RuntimeException ex) {
            throw new IOException(MSG_BROKEN, ex);
        }
        return new Content(w.blocks, w.truncated, pageOf(body, root));
    }

    // ---- Reading the parts -------------------------------------------------------------------------------

    /** Heading level by style id, from the style names and the style ids in the styles part. */
    private static Map<String, Integer> styleLevels(byte[] styles) throws IOException {
        Map<String, Integer> levels = new HashMap<>();
        if (styles == null) return levels;
        Document sd;
        try {
            sd = parseXml(styles);
        } catch (IOException ex) {
            if (MSG_UNSAFE.equals(ex.getMessage())) throw ex;
            return levels; // a damaged styles part leaves every paragraph as body text
        }
        org.w3c.dom.NodeList list = sd.getElementsByTagNameNS("*", "style");
        for (int i = 0; i < list.getLength(); i++) {
            Element s = (Element) list.item(i);
            String id = attr(s, "styleId");
            Element nameEl = firstNamed(s, "name");
            String name = nameEl == null ? "" : attr(nameEl, "val").trim().toLowerCase(java.util.Locale.ROOT);
            if (id == null) continue;
            int level = levelOf(name);
            if (level == 0) level = levelOf(id.trim().toLowerCase(java.util.Locale.ROOT));
            if (level > 0) levels.put(id, level);
        }
        return levels;
    }

    /** The list levels by number id, from the numbering part. A damaged part leaves every list with bullets. */
    private static Map<String, ListNumbers.Level[]> numberings(byte[] part) throws IOException {
        Map<String, ListNumbers.Level[]> out = new HashMap<>();
        if (part == null) return out;
        Document nd;
        try {
            nd = parseXml(part);
        } catch (IOException ex) {
            if (MSG_UNSAFE.equals(ex.getMessage())) throw ex;
            return out;
        }
        Map<String, String> numToAbstract = new HashMap<>();
        org.w3c.dom.NodeList nums = nd.getElementsByTagNameNS("*", "num");
        for (int i = 0; i < nums.getLength(); i++) {
            Element num = (Element) nums.item(i);
            Element abs = firstNamed(num, "abstractNumId");
            String id = attr(num, "numId");
            if (id != null && abs != null && attr(abs, "val") != null) numToAbstract.put(id, attr(abs, "val"));
        }
        Map<String, ListNumbers.Level[]> abstracts = new HashMap<>();
        org.w3c.dom.NodeList defs = nd.getElementsByTagNameNS("*", "abstractNum");
        for (int i = 0; i < defs.getLength(); i++) {
            Element an = (Element) defs.item(i);
            String id = attr(an, "abstractNumId");
            if (id == null) continue;
            ListNumbers.Level[] levels = new ListNumbers.Level[ListNumbers.LEVELS];
            for (Element lvl : children(an)) {
                if (!"lvl".equals(lvl.getLocalName())) continue;
                int ilvl = intOf(attr(lvl, "ilvl"), 0, ListNumbers.LEVELS - 1, -1);
                if (ilvl < 0) continue;
                Element fmt = firstNamed(lvl, "numFmt");
                Element text = firstNamed(lvl, "lvlText");
                levels[ilvl] = new ListNumbers.Level(fmt == null ? null : attr(fmt, "val"),
                        text == null ? null : attr(text, "val"), paraProps(firstNamed(lvl, "pPr")));
            }
            abstracts.put(id, levels);
        }
        for (Map.Entry<String, String> e : numToAbstract.entrySet()) {
            ListNumbers.Level[] levels = abstracts.get(e.getValue());
            if (levels != null) out.put(e.getKey(), levels);
        }
        return out;
    }

    /** The page size and margins. Missing or wrong values keep the standard page. */
    private static Page pageOf(Element body, Element root) {
        Page d = Page.standard();
        Element bg = root == null ? null : firstNamed(root, "background");
        String background = bg == null ? null : WordFormat.hex(attr(bg, "color"));
        Element sect = firstNamed(body, "sectPr");
        if (sect == null) return new Page(d.widthTw, d.heightTw, d.topTw, d.bottomTw, d.leftTw, d.rightTw,
                background, null, 0);
        String borderColour = null;
        int borderEighths = 0;
        Element borders = firstNamed(sect, "pgBorders");
        if (borders != null) {
            for (String side : new String[] {"top", "left", "bottom", "right"}) {
                Element b = firstNamed(borders, side);
                if (b == null || attr(b, "val") == null || "none".equals(attr(b, "val"))) continue;
                String c = WordFormat.hex(attr(b, "color"));
                borderColour = c != null ? c : "000000";
                borderEighths = intOf(attr(b, "sz"), 2, 96, 4);
                break;
            }
        }
        int w = d.widthTw;
        int h = d.heightTw;
        Element size = firstNamed(sect, "pgSz");
        if (size != null) {
            w = intOf(attr(size, "w"), 2000, 30000, w);
            h = intOf(attr(size, "h"), 2000, 30000, h);
        }
        int t = d.topTw;
        int b = d.bottomTw;
        int l = d.leftTw;
        int r = d.rightTw;
        Element m = firstNamed(sect, "pgMar");
        if (m != null) {
            t = intOf(attr(m, "top"), 0, 5000, t);
            b = intOf(attr(m, "bottom"), 0, 5000, b);
            l = intOf(attr(m, "left"), 0, 5000, l);
            r = intOf(attr(m, "right"), 0, 5000, r);
        }
        return new Page(w, h, t, b, l, r, background, borderColour, borderEighths);
    }

    /**
     * The resolved formatting rules of the styles part: the document defaults, and each paragraph and character style
     * with the formatting it sets. A damaged part leaves the defaults empty, so the text keeps its plain form.
     */
    private static WordStyles styleFormats(byte[] styles) throws IOException {
        Map<String, String> docPara = new HashMap<>();
        Map<String, String> docRun = new HashMap<>();
        List<WordStyles.Style> list = new ArrayList<>();
        if (styles == null) return new WordStyles(docPara, docRun, list);
        Document sd;
        try {
            sd = parseXml(styles);
        } catch (IOException ex) {
            if (MSG_UNSAFE.equals(ex.getMessage())) throw ex;
            return new WordStyles(docPara, docRun, list);
        }
        Element root = sd.getDocumentElement();
        Element defaults = root == null ? null : firstNamed(root, "docDefaults");
        if (defaults != null) {
            Element ppd = firstNamed(defaults, "pPrDefault");
            docPara = paraProps(ppd == null ? null : firstNamed(ppd, "pPr"));
            Element rpd = firstNamed(defaults, "rPrDefault");
            docRun = runProps(rpd == null ? null : firstNamed(rpd, "rPr"));
        }
        org.w3c.dom.NodeList all = sd.getElementsByTagNameNS("*", "style");
        for (int i = 0; i < all.getLength(); i++) {
            Element s = (Element) all.item(i);
            String id = attr(s, "styleId");
            if (id == null) continue;
            String type = attr(s, "type");
            if (type == null) type = "paragraph";
            Element based = firstNamed(s, "basedOn");
            String basedOn = based == null ? null : attr(based, "val");
            boolean isDefault = "1".equals(attr(s, "default")) || "true".equals(attr(s, "default"));
            list.add(new WordStyles.Style(id, type, basedOn, isDefault, paraProps(firstNamed(s, "pPr")),
                    runProps(firstNamed(s, "rPr"))));
        }
        return new WordStyles(docPara, docRun, list);
    }

    /** The paragraph formatting written in a paragraph properties element, under the keys of WordFormat. */
    static Map<String, String> paraProps(Element pPr) {
        Map<String, String> m = new HashMap<>();
        if (pPr == null) return m;
        boolean bidi = flagOn(pPr, "bidi");
        if (firstNamed(pPr, "bidi") != null) m.put(WordFormat.BIDI, bidi ? WordFormat.ON : "0");
        Element jc = firstNamed(pPr, "jc");
        if (jc != null && attr(jc, "val") != null) m.put(WordFormat.JC, attr(jc, "val"));
        Element sp = firstNamed(pPr, "spacing");
        if (sp != null) {
            putNum(m, WordFormat.BEFORE, attr(sp, "before"), 0, 20000);
            putNum(m, WordFormat.AFTER, attr(sp, "after"), 0, 20000);
            putNum(m, WordFormat.LINE, attr(sp, "line"), 0, 10000);
            String rule = attr(sp, "lineRule");
            if (rule != null) m.put(WordFormat.LINE_RULE, rule);
        }
        Element ind = firstNamed(pPr, "ind");
        if (ind != null) {
            // In a right-to-left paragraph "start" is the right side and "end" the left side.
            String start = attr(ind, "start");
            String end = attr(ind, "end");
            String left = attr(ind, "left");
            String right = attr(ind, "right");
            if (left == null) left = bidi ? end : start;
            if (right == null) right = bidi ? start : end;
            putNum(m, WordFormat.IND_LEFT, left, 0, 4000);
            putNum(m, WordFormat.IND_RIGHT, right, 0, 4000);
            Integer hang = num(attr(ind, "hanging"), 0, 4000);
            Integer first = num(attr(ind, "firstLine"), 0, 4000);
            if (hang != null) {
                m.put(WordFormat.IND_FIRST, Integer.toString(-hang));
            } else if (first != null) {
                m.put(WordFormat.IND_FIRST, Integer.toString(first));
            }
        }
        Element shd = firstNamed(pPr, "shd");
        String fill = shd == null ? null : WordFormat.hex(attr(shd, "fill"));
        if (fill != null) m.put(WordFormat.SHADE, fill);
        // The list number and level, direct or from a style. A numId of 0 turns the list off.
        Element numPr = firstNamed(pPr, "numPr");
        if (numPr != null) {
            Element numEl = firstNamed(numPr, "numId");
            String id = numEl == null ? null : attr(numEl, "val");
            if (id != null && !id.trim().isEmpty()) m.put(WordFormat.NUM_ID, id.trim());
            Element ilvl = firstNamed(numPr, "ilvl");
            String lvl = ilvl == null ? null : attr(ilvl, "val");
            if (lvl != null && !lvl.trim().isEmpty()) m.put(WordFormat.NUM_LVL, lvl.trim());
        }
        return m;
    }

    /** The run formatting written in a run properties element, under the keys of WordFormat. */
    static Map<String, String> runProps(Element rPr) {
        Map<String, String> m = new HashMap<>();
        if (rPr == null) return m;
        flagInto(m, WordFormat.BOLD, rPr, "b");
        flagInto(m, WordFormat.ITALIC, rPr, "i");
        flagInto(m, WordFormat.STRIKE, rPr, "strike");
        Element va = firstNamed(rPr, "vertAlign");
        String vert = va == null ? null : attr(va, "val");
        if ("superscript".equals(vert) || "subscript".equals(vert)) m.put(WordFormat.VERT, vert);
        Element u = firstNamed(rPr, "u");
        if (u != null) {
            String v = attr(u, "val");
            m.put(WordFormat.UNDERLINE, "none".equals(v) ? "0" : WordFormat.ON);
        }
        Element c = firstNamed(rPr, "color");
        String colour = c == null ? null : WordFormat.hex(attr(c, "val"));
        if (colour != null) m.put(WordFormat.COLOR, colour);
        Element hl = firstNamed(rPr, "highlight");
        String high = hl == null ? null : WordFormat.highlight(attr(hl, "val"));
        if (high != null) m.put(WordFormat.HIGHLIGHT, high);
        Element shd = firstNamed(rPr, "shd");
        String fill = shd == null ? null : WordFormat.hex(attr(shd, "fill"));
        if (fill != null) m.put(WordFormat.RUN_SHADE, fill);
        Element sz = firstNamed(rPr, "sz");
        if (sz != null) putNum(m, WordFormat.SIZE, attr(sz, "val"), 8, 144);
        Element fonts = firstNamed(rPr, "rFonts");
        if (fonts != null) {
            String name = attr(fonts, "ascii");
            if (name == null) name = attr(fonts, "hAnsi");
            if (name == null) name = attr(fonts, "cs");
            String family = WordFormat.family(name);
            if (family != null) m.put(WordFormat.FONT, family);
        }
        return m;
    }

    /** A flag written in run or paragraph properties: on when present without "0", off when written as "0". */
    private static void flagInto(Map<String, String> m, String key, Element props, String name) {
        if (firstNamed(props, name) != null) m.put(key, flagOn(props, name) ? WordFormat.ON : "0");
    }

    private static void putNum(Map<String, String> m, String key, String v, int min, int max) {
        Integer n = num(v, min, max);
        if (n != null) m.put(key, Integer.toString(n));
    }

    /** The whole number of a text in the range, or null when it is missing, not a number or out of range. */
    private static Integer num(String v, int min, int max) {
        if (v == null) return null;
        try {
            int n = Integer.parseInt(v.trim());
            return n < min || n > max ? null : n;
        } catch (NumberFormatException ex) {
            return null;
        }
    }

    /** A whole number in a range, or the fallback when the text is missing, not a number or out of range. */
    static int intOf(String v, int min, int max, int fallback) {
        if (v == null) return fallback;
        try {
            int n = Integer.parseInt(v.trim());
            return n < min || n > max ? fallback : n;
        } catch (NumberFormatException ex) {
            return fallback;
        }
    }

    /** 1 to 3 for "heading 1" to "heading 3" and for "title", otherwise 0. Input is lower case. */
    private static int levelOf(String s) {
        if (s.equals("title")) return 1;
        if (s.startsWith("heading ")) return digitLevel(s.substring(8).trim());
        if (s.startsWith("heading")) return digitLevel(s.substring(7).trim());
        return 0;
    }

    private static int digitLevel(String d) {
        if (d.equals("1")) return 1;
        if (d.equals("2")) return 2;
        if (d.equals("3")) return 3;
        return 0;
    }

    /** The parser used for every part: no DTD, no entity expansion, secure mode where the parser allows it. */
    static Document parseXml(byte[] b) throws IOException {
        String text = new String(b, StandardCharsets.UTF_8);
        // A DTD can hide entity tricks in any of the three encodings, so each one is checked.
        if (declaresDtd(text) || declaresDtd(new String(b, StandardCharsets.UTF_16LE))
                || declaresDtd(new String(b, StandardCharsets.UTF_16BE))) {
            throw new IOException(MSG_UNSAFE);
        }
        DocumentBuilderFactory f = DocumentBuilderFactory.newInstance();
        f.setNamespaceAware(true);
        try {
            f.setFeature("http://apache.org/xml/features/disallow-doctype-decl", true);
        } catch (Exception ignored) {
            // This parser does not support the switch. The check above already refuses the risky files.
        }
        try {
            f.setFeature(XMLConstants.FEATURE_SECURE_PROCESSING, true);
        } catch (Exception ignored) {
            // This parser does not support the switch. The check above already refuses the risky files.
        }
        f.setExpandEntityReferences(false);
        try {
            javax.xml.parsers.DocumentBuilder builder = f.newDocumentBuilder();
            builder.setErrorHandler(new org.xml.sax.helpers.DefaultHandler() {
                @Override
                public void error(org.xml.sax.SAXParseException e) {
                    // Silent: the caller gets the plain message, not the parser's text.
                }

                @Override
                public void fatalError(org.xml.sax.SAXParseException e) throws org.xml.sax.SAXException {
                    throw e;
                }
            });
            return builder.parse(new ByteArrayInputStream(b));
        } catch (Exception ex) {
            throw new IOException(MSG_BROKEN, ex);
        }
    }

    private static boolean declaresDtd(String text) {
        return text.contains("<!DOCTYPE") || text.contains("<!ENTITY");
    }

    private static boolean isOle(byte[] data) {
        final byte[] magic = {(byte) 0xD0, (byte) 0xCF, 0x11, (byte) 0xE0, (byte) 0xA1, (byte) 0xB1, 0x1A, (byte) 0xE1};
        if (data.length < magic.length) return false;
        for (int i = 0; i < magic.length; i++) {
            if (data[i] != magic[i]) return false;
        }
        return true;
    }

    // ---- Walking the body --------------------------------------------------------------------------------

    private static final class Acc {
        final StringBuilder text = new StringBuilder();
        int runs;
        int boldRuns;
        int italicRuns;
        int sizeHalfPt;
        boolean pageBreak;
        final List<Span> spans = new ArrayList<>();

        boolean bold() {
            return runs > 0 && boldRuns == runs;
        }

        boolean italic() {
            return runs > 0 && italicRuns == runs;
        }
    }

    private static final class Walker {
        private final Map<String, Integer> levels;
        private final Map<String, String> rels;
        private final Map<String, byte[]> media;
        private final Set<String> skipped;
        private final ListNumbers numbers;
        private final int[] shown = {0};
        final List<Block> blocks = new ArrayList<>();
        private long textBytes = 0;
        private int paragraphs = 0;
        boolean truncated = false;
        private boolean stop = false;
        /** True when the next block starts a new page, after a page or section break. */
        private boolean breakNext = false;

        /** The style id of the paragraph being read, for the runs in it. Null when it names none. */
        private String paraStyle;
        private final WordStyles formats;

        Walker(Map<String, Integer> levels, WordStyles formats, Map<String, String> rels,
                Map<String, byte[]> media, Set<String> skipped, ListNumbers numbers) {
            this.levels = levels;
            this.formats = formats;
            this.rels = rels;
            this.media = media;
            this.skipped = skipped;
            this.numbers = numbers;
        }

        void body(Element container) {
            for (Element c : children(container)) {
                if (stop) return;
                String n = c.getLocalName();
                if ("p".equals(n)) {
                    paragraph(c);
                } else if ("tbl".equals(n)) {
                    table(c);
                } else if ("sdt".equals(n)) {
                    Element content = firstNamed(c, "sdtContent");
                    if (content != null) body(content);
                }
            }
        }

        private void paragraph(Element p) {
            if (paragraphs >= MAX_PARAGRAPHS) {
                cut();
                return;
            }
            paragraphs++;
            Element pPr = firstNamed(p, "pPr");
            paraStyle = styleIdOf(pPr);
            Acc acc = new Acc();
            collect(p, acc);
            String text = take(acc.text.toString());
            Map<String, String> direct = paraProps(pPr);
            Map<String, String> para = new HashMap<>(formats.paragraph(paraStyle));
            para.putAll(direct);
            boolean brk = breakNext || (pPr != null && flagOn(pPr, "pageBreakBefore"));
            breakNext = acc.pageBreak || sectionBreak(pPr);
            String marker = null;
            int level = 0;
            // The list comes from the paragraph, or from its style when the paragraph names none.
            String numId = para.get(WordFormat.NUM_ID);
            if (numId != null && !"0".equals(numId)) {
                level = intOf(para.get(WordFormat.NUM_LVL), 0, ListNumbers.LEVELS - 1, 0);
                marker = numbers.next(numId, level);
                // The list level's indents apply unless the paragraph sets its own.
                Map<String, String> lv = numbers.paragraph(numId, level);
                for (String key : LIST_INDENTS) {
                    if (!direct.containsKey(key) && lv.containsKey(key)) para.put(key, lv.get(key));
                }
            }
            int align = WordFormat.align(para);
            int indent = WordFormat.twips(para, WordFormat.IND_LEFT, 0, 4000, -1);
            if (marker != null && indent < 0) indent = 720 * (level + 1);
            blocks.add(Block.paragraph(text, headingOf(p), acc.bold(), acc.italic(), pictures(p), align,
                    Math.max(0, indent), acc.sizeHalfPt, marker, brk, para, clip(acc.spans, text.length())));
        }

        /** The runs cut to the text that was kept, with neighbouring runs of the same formatting joined. */
        private List<Span> clip(List<Span> spans, int length) {
            List<Span> out = new ArrayList<>();
            for (Span s : spans) {
                int end = Math.min(s.end, length);
                if (s.start >= end) continue;
                int last = out.size() - 1;
                if (last >= 0 && out.get(last).end == s.start && out.get(last).format.equals(s.format)) {
                    out.set(last, new Span(out.get(last).start, end, s.format));
                } else {
                    out.add(new Span(s.start, end, s.format));
                }
            }
            return out;
        }

        private String styleIdOf(Element pPr) {
            Element st = pPr == null ? null : firstNamed(pPr, "pStyle");
            return st == null ? null : attr(st, "val");
        }

        /** The pictures of a paragraph in order, each resolved to its media part or to a plain note. */
        private List<DocxImages.Picture> pictures(Element p) {
            List<DocxImages.Ref> refs = DocxImages.refs(p);
            if (refs.isEmpty()) return Collections.emptyList();
            List<DocxImages.Picture> out = new ArrayList<>();
            for (DocxImages.Ref r : refs) {
                out.add(DocxImages.resolve(r, rels, media, skipped, shown));
            }
            return out;
        }

        private void table(Element tbl) {
            boolean brk = breakNext;
            breakNext = false;
            List<Integer> widths = new ArrayList<>();
            Element grid = firstNamed(tbl, "tblGrid");
            if (grid != null) {
                for (Element gc : children(grid)) {
                    if (!"gridCol".equals(gc.getLocalName()) || widths.size() >= MAX_CELLS_PER_ROW) continue;
                    widths.add(intOf(attr(gc, "w"), 0, 30000, 0));
                }
            }
            List<List<String>> rows = new ArrayList<>();
            List<List<Integer>> spans = new ArrayList<>();
            for (Element tr : children(tbl)) {
                if (stop) break;
                if (!"tr".equals(tr.getLocalName())) continue;
                if (rows.size() >= MAX_TABLE_ROWS) {
                    cut();
                    break;
                }
                List<String> cells = new ArrayList<>();
                List<Integer> rowSpans = new ArrayList<>();
                for (Element tc : children(tr)) {
                    if (!"tc".equals(tc.getLocalName())) continue;
                    if (cells.size() >= MAX_CELLS_PER_ROW) {
                        truncated = true;
                        break;
                    }
                    List<String> parts = new ArrayList<>();
                    cellParts(tc, parts);
                    StringBuilder joined = new StringBuilder();
                    for (int i = 0; i < parts.size(); i++) {
                        if (i > 0) joined.append('\n');
                        joined.append(parts.get(i));
                    }
                    cells.add(stop ? "" : take(joined.toString()));
                    rowSpans.add(gridSpan(tc));
                }
                rows.add(cells);
                spans.add(rowSpans);
            }
            if (!rows.isEmpty()) blocks.add(Block.table(rows, widths, brk, spans));
        }

        /** The number of grid columns a cell spans, from its properties. 1 when it spans none. */
        private int gridSpan(Element tc) {
            Element tcPr = firstNamed(tc, "tcPr");
            Element gs = tcPr == null ? null : firstNamed(tcPr, "gridSpan");
            return intOf(gs == null ? null : attr(gs, "val"), 1, MAX_CELLS_PER_ROW, 1);
        }

        /** The paragraph texts of a cell, nested tables included, in reading order. */
        private void cellParts(Element container, List<String> out) {
            for (Element c : children(container)) {
                String n = c.getLocalName();
                if ("p".equals(n)) {
                    Acc acc = new Acc();
                    collect(c, acc);
                    out.add(acc.text.toString());
                } else if ("tbl".equals(n)) {
                    for (Element tr : children(c)) {
                        if (!"tr".equals(tr.getLocalName())) continue;
                        for (Element tc : children(tr)) {
                            if ("tc".equals(tc.getLocalName())) cellParts(tc, out);
                        }
                    }
                } else if ("sdt".equals(n)) {
                    Element content = firstNamed(c, "sdtContent");
                    if (content != null) cellParts(content, out);
                }
            }
        }

        private void cut() {
            truncated = true;
            stop = true;
        }

        /** The part of the text that still fits in the text budget. Cuts the file short when it does not fit. */
        private String take(String s) {
            long left = MAX_TEXT_BYTES - textBytes;
            long bytes = 0;
            int i = 0;
            while (i < s.length()) {
                int cp = s.codePointAt(i);
                int len = utf8Length(cp);
                if (bytes + len > left) {
                    truncated = true;
                    stop = true;
                    break;
                }
                bytes += len;
                i += Character.charCount(cp);
            }
            textBytes += bytes;
            return s.substring(0, i);
        }

        private int headingOf(Element p) {
            Element pPr = firstNamed(p, "pPr");
            if (pPr == null) return 0;
            Element style = firstNamed(pPr, "pStyle");
            if (style != null) {
                Integer level = levels.get(attr(style, "val"));
                if (level != null) return level;
            }
            Element outline = firstNamed(pPr, "outlineLvl");
            if (outline != null) {
                String v = attr(outline, "val");
                if ("0".equals(v)) return 1;
                if ("1".equals(v)) return 2;
                if ("2".equals(v)) return 3;
            }
            return 0;
        }

        /** Collects the text of a paragraph or run. Pictures, drawings, deleted text and field codes are left out. */
        private void collect(Node container, Acc acc) {
            for (Node c = container.getFirstChild(); c != null; c = c.getNextSibling()) {
                if (!(c instanceof Element)) continue;
                Element e = (Element) c;
                String n = e.getLocalName();
                if (n == null) continue;
                switch (n) {
                    case "pPr":
                    case "rPr":
                    case "sdtPr":
                    case "tblPr":
                    case "trPr":
                    case "tcPr":
                    case "sectPr":
                    case "delText":
                    case "moveFrom":
                    case "del":
                    case "instrText":
                    case "drawing":
                    case "pict":
                    case "object":
                        break;
                    case "r":
                        run(e, acc);
                        break;
                    case "t":
                        acc.text.append(e.getTextContent());
                        break;
                    case "tab":
                        acc.text.append('\t');
                        break;
                    case "br":
                        if ("page".equals(attr(e, "type"))) {
                            acc.pageBreak = true;
                        } else {
                            acc.text.append('\n');
                        }
                        break;
                    case "cr":
                        acc.text.append('\n');
                        break;
                    case "noBreakHyphen":
                        acc.text.append('-');
                        break;
                    default:
                        collect(e, acc);
                        break;
                }
            }
        }

        private void run(Element r, Acc acc) {
            Acc inner = new Acc();
            collect(r, inner);
            if (inner.pageBreak) acc.pageBreak = true;
            if (inner.text.length() == 0) return;
            Element rPr = firstNamed(r, "rPr");
            Element rs = rPr == null ? null : firstNamed(rPr, "rStyle");
            Map<String, String> fmt = formats.run(paraStyle, rs == null ? null : attr(rs, "val"), runProps(rPr));
            int start = acc.text.length();
            acc.text.append(inner.text);
            acc.spans.add(new Span(start, acc.text.length(), fmt));
            acc.runs++;
            if (acc.sizeHalfPt == 0) acc.sizeHalfPt = WordFormat.twips(fmt, WordFormat.SIZE, 8, 144, 0);
            if (WordFormat.flag(fmt, WordFormat.BOLD)) acc.boldRuns++;
            if (WordFormat.flag(fmt, WordFormat.ITALIC)) acc.italicRuns++;
        }
    }

    /** True when the paragraph ends a section that starts a new page (a section that is not continuous). */
    private static boolean sectionBreak(Element pPr) {
        Element sect = pPr == null ? null : firstNamed(pPr, "sectPr");
        if (sect == null) return false;
        Element type = firstNamed(sect, "type");
        return type == null || !"continuous".equals(attr(type, "val"));
    }

    private static boolean flagOn(Element rPr, String name) {
        if (rPr == null) return false;
        Element f = firstNamed(rPr, name);
        if (f == null) return false;
        String v = attr(f, "val");
        return v == null || !(v.equals("0") || v.equals("false") || v.equals("off"));
    }

    private static int utf8Length(int cp) {
        if (cp < 0x80) return 1;
        if (cp < 0x800) return 2;
        if (cp < 0x10000) return 3;
        return 4;
    }

    // ---- Small DOM helpers -------------------------------------------------------------------------------

    private static List<Element> children(Element e) {
        List<Element> out = new ArrayList<>();
        for (Node c = e.getFirstChild(); c != null; c = c.getNextSibling()) {
            if (c instanceof Element) out.add((Element) c);
        }
        return out;
    }

    private static Element firstNamed(Element e, String localName) {
        for (Element c : children(e)) {
            if (localName.equals(c.getLocalName())) return c;
        }
        return null;
    }

    /** An attribute by its local name, whatever the prefix. Null when absent. */
    private static String attr(Element e, String localName) {
        NamedNodeMap map = e.getAttributes();
        for (int i = 0; i < map.getLength(); i++) {
            Node a = map.item(i);
            String n = a.getLocalName() != null ? a.getLocalName() : a.getNodeName();
            if (n.equals(localName) || n.endsWith(":" + localName)) return a.getNodeValue();
        }
        return null;
    }
}
