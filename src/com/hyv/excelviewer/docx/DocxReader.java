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

        private Block(String text, int heading, boolean bold, boolean italic, List<List<String>> rows,
                List<DocxImages.Picture> pictures, int align, int indentTw, int sizeHalfPt, String listMarker,
                boolean pageBreakBefore, List<Integer> columnWidthsTw) {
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
            return new Block(text, heading, bold, italic, null, Collections.unmodifiableList(pictures), align,
                    indentTw, sizeHalfPt, listMarker, pageBreakBefore, Collections.<Integer>emptyList());
        }

        static Block table(List<List<String>> rows) {
            return table(rows, Collections.<Integer>emptyList(), false);
        }

        static Block table(List<List<String>> rows, List<Integer> widths, boolean pageBreakBefore) {
            return new Block(null, 0, false, false, Collections.unmodifiableList(rows),
                    Collections.<DocxImages.Picture>emptyList(), 0, 0, 0, null, pageBreakBefore,
                    Collections.unmodifiableList(widths));
        }

        public boolean isTable() {
            return rows != null;
        }
    }

    /** The size and margins of the page, in twips (1/20 of a point). Defaults are A4 with 2.5 cm margins. */
    public static final class Page {
        public final int widthTw;
        public final int heightTw;
        public final int topTw;
        public final int bottomTw;
        public final int leftTw;
        public final int rightTw;

        Page(int widthTw, int heightTw, int topTw, int bottomTw, int leftTw, int rightTw) {
            this.widthTw = widthTw;
            this.heightTw = heightTw;
            this.topTw = topTw;
            this.bottomTw = bottomTw;
            this.leftTw = leftTw;
            this.rightTw = rightTw;
        }

        /** The page the reader uses when the file gives no size. */
        public static Page standard() {
            return new Page(11906, 16838, 1440, 1440, 1440, 1440);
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
        try {
            Document xml = parseXml(doc);
            body = firstNamed(xml.getDocumentElement(), "body");
        } catch (RuntimeException ex) {
            throw new IOException(MSG_BROKEN, ex);
        }
        if (body == null) throw new IOException(MSG_BROKEN);
        Walker w = new Walker(levels, rels, media, skipped, numbers);
        try {
            w.body(body);
        } catch (RuntimeException ex) {
            throw new IOException(MSG_BROKEN, ex);
        }
        return new Content(w.blocks, w.truncated, pageOf(body));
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
                        text == null ? null : attr(text, "val"));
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
    private static Page pageOf(Element body) {
        Page d = Page.standard();
        Element sect = firstNamed(body, "sectPr");
        if (sect == null) return d;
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
        return new Page(w, h, t, b, l, r);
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

        Walker(Map<String, Integer> levels, Map<String, String> rels, Map<String, byte[]> media,
                Set<String> skipped, ListNumbers numbers) {
            this.levels = levels;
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
            Acc acc = new Acc();
            collect(p, acc);
            String text = take(acc.text.toString());
            Element pPr = firstNamed(p, "pPr");
            boolean brk = breakNext || (pPr != null && flagOn(pPr, "pageBreakBefore"));
            breakNext = acc.pageBreak || sectionBreak(pPr);
            int align = alignOf(pPr);
            int indent = intOf(indentAttr(pPr), 0, 4000, -1);
            String marker = null;
            Element numPr = pPr == null ? null : firstNamed(pPr, "numPr");
            Element numEl = numPr == null ? null : firstNamed(numPr, "numId");
            String numId = numEl == null ? null : attr(numEl, "val");
            if (numId != null && !"0".equals(numId)) {
                Element ilvl = firstNamed(numPr, "ilvl");
                int level = intOf(ilvl == null ? null : attr(ilvl, "val"), 0, ListNumbers.LEVELS - 1, 0);
                marker = numbers.next(numId, level);
                if (indent < 0) indent = 720 * (level + 1);
            }
            blocks.add(Block.paragraph(text, headingOf(p), acc.bold(), acc.italic(), pictures(p), align,
                    Math.max(0, indent), acc.sizeHalfPt, marker, brk));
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
            for (Element tr : children(tbl)) {
                if (stop) break;
                if (!"tr".equals(tr.getLocalName())) continue;
                if (rows.size() >= MAX_TABLE_ROWS) {
                    cut();
                    break;
                }
                List<String> cells = new ArrayList<>();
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
                }
                rows.add(cells);
            }
            if (!rows.isEmpty()) blocks.add(Block.table(rows, widths, brk));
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
            acc.text.append(inner.text);
            acc.runs++;
            Element rPr = firstNamed(r, "rPr");
            if (acc.sizeHalfPt == 0 && rPr != null) {
                Element sz = firstNamed(rPr, "sz");
                if (sz != null) acc.sizeHalfPt = intOf(attr(sz, "val"), 8, 144, 0);
            }
            if (flagOn(rPr, "b")) acc.boldRuns++;
            if (flagOn(rPr, "i")) acc.italicRuns++;
        }
    }

    /** 0 left, 1 centred, 2 right, 3 justified, from the justification of a paragraph. */
    private static int alignOf(Element pPr) {
        Element jc = pPr == null ? null : firstNamed(pPr, "jc");
        String v = jc == null ? null : attr(jc, "val");
        if (v == null) return 0;
        if (v.equals("center")) return 1;
        if (v.equals("right") || v.equals("end")) return 2;
        if (v.equals("both") || v.equals("distribute")) return 3;
        return 0;
    }

    /** The left indent text of a paragraph, from its indent element. Null when the file gives none. */
    private static String indentAttr(Element pPr) {
        Element ind = pPr == null ? null : firstNamed(pPr, "ind");
        if (ind == null) return null;
        String v = attr(ind, "left");
        return v != null ? v : attr(ind, "start");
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
