package com.hyv.excelviewer.xlsx;

import java.io.ByteArrayOutputStream;
import java.io.ByteArrayInputStream;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.HashSet;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.Set;
import java.util.regex.Matcher;
import java.util.regex.Pattern;
import java.util.zip.ZipEntry;
import java.util.zip.ZipInputStream;
import java.util.zip.ZipOutputStream;

import javax.xml.parsers.DocumentBuilderFactory;

import org.w3c.dom.Document;
import org.w3c.dom.Element;
import org.w3c.dom.NamedNodeMap;
import org.w3c.dom.Node;
import org.w3c.dom.NodeList;

/**
 * Reads an .xlsx file into memory and writes it back. Values, styles, merges, widths and
 * heights are read. Only values are edited: the sheet XML is changed in place, so formulas,
 * other sheets and everything else stay as they were.
 */
public final class Workbook {

    public static final int T_NUM = 0, T_STR = 1, T_BOOL = 2, T_ERR = 3, T_EMPTY = 4;

    public static final class Style {
        public String numFmtCode = "General";
        public boolean bold, italic, wrap;
        public float fontSize = 11f;
        public int fontColor = 0xFF000000;
        public int fillColor = 0; // 0 means no fill
        public String halign = "general";
        public String valign = "bottom";
        public int readingOrder = 0;
        public int borders = 0; // bit 1 left, 2 right, 4 top, 8 bottom

        public boolean isDate() { return CellFormat.isDateCode(numFmtCode); }

        /** A copy with the same values, so a screen-only change never touches the stored style. */
        public Style copy() {
            Style s = new Style();
            s.numFmtCode = numFmtCode;
            s.bold = bold;
            s.italic = italic;
            s.wrap = wrap;
            s.fontSize = fontSize;
            s.fontColor = fontColor;
            s.fillColor = fillColor;
            s.halign = halign;
            s.valign = valign;
            s.readingOrder = readingOrder;
            s.borders = borders;
            return s;
        }
    }

    public static final class Cell {
        public final int row, col; // 0-based
        public int styleIdx;
        public int type = T_EMPTY;
        public double num;
        public String text;
        public String formula; // null when the cell has no formula

        Cell(int row, int col) { this.row = row; this.col = col; }
    }

    public static final class Sheet {
        public String name;
        public String path;
        public boolean rtl, showGrid = true;
        public final Map<Long, Cell> cells = new HashMap<>();
        public final Map<Integer, Double> colWidths = new HashMap<>(); // in characters
        public final Map<Integer, Double> rowHeights = new HashMap<>(); // in points
        public final List<int[]> merges = new ArrayList<>(); // r1, c1, r2, c2 (0-based)
        public final Set<Integer> hiddenCols = new HashSet<>(); // marked hidden in the file (0-based)
        public final Set<Integer> hiddenRows = new HashSet<>();
        // Rows the file lists in its row list; with zeroHeight set, every other row is hidden by default.
        public final Set<Integer> definedRows = new HashSet<>();
        public boolean zeroHeight;
        public final Map<Integer, Integer> rowStyles = new HashMap<>(); // row formatting (0-based row -> style index)
        public double defaultColWidth = 8.43;
        public double defaultRowHeight = 15;
        public int maxRow = 0, maxCol = 0; // extent of used cells, 0-based last index
        public boolean dirty;
        String xml;

        public Cell cell(int r, int c) { return cells.get(key(r, c)); }

        /** A column is not shown when it is marked hidden or has zero width. */
        public boolean isColHidden(int c) {
            Double w = colWidths.get(c);
            return hiddenCols.contains(c) || (w != null && w <= 0);
        }

        /** A row is not shown when it is marked hidden or has zero height. */
        public boolean isRowHidden(int r) {
            if (hiddenRows.contains(r)) return true;
            Double h = rowHeights.get(r);
            if (h != null) return h <= 0;
            return zeroHeight && !definedRows.contains(r);
        }

        /** Column indexes below count that are shown, in order. */
        public List<Integer> visibleCols(int count) {
            List<Integer> out = new ArrayList<>();
            for (int c = 0; c < count; c++) if (!isColHidden(c)) out.add(c);
            return out;
        }
    }

    private final Map<String, byte[]> entries = new LinkedHashMap<>();
    private final List<String> sst = new ArrayList<>();
    private final List<Style> styles = new ArrayList<>();
    private int[] theme = DEFAULT_THEME;
    public final List<Sheet> sheets = new ArrayList<>();
    public boolean date1904;
    // Size in bytes of the file as it was read (the menu shows it).
    public int sourceSize;

    public static long key(int r, int c) { return ((long) r << 14) | c; }

    public static Workbook load(byte[] data) throws IOException {
        Workbook wb = new Workbook();
        wb.sourceSize = data.length;
        try (ZipInputStream zin = new ZipInputStream(new ByteArrayInputStream(data))) {
            ZipEntry e;
            while ((e = zin.getNextEntry()) != null) {
                if (e.isDirectory()) continue;
                ByteArrayOutputStream bo = new ByteArrayOutputStream();
                byte[] buf = new byte[65536];
                int n;
                while ((n = zin.read(buf)) > 0) bo.write(buf, 0, n);
                wb.entries.put(e.getName(), bo.toByteArray());
            }
        }
        try {
            wb.parseAll();
        } catch (Exception ex) {
            throw new IOException("bad workbook", ex);
        }
        return wb;
    }

    private void parseAll() throws Exception {
        byte[] sstBytes = entries.get("xl/sharedStrings.xml");
        if (sstBytes != null) {
            Document d = parseXml(sstBytes);
            NodeList si = d.getElementsByTagName("si");
            for (int i = 0; i < si.getLength(); i++) sst.add(textOf((Element) si.item(i)));
        }
        byte[] thBytes = entries.get("xl/theme/theme1.xml");
        if (thBytes != null) theme = parseTheme(thBytes);
        byte[] stBytes = entries.get("xl/styles.xml");
        if (stBytes != null) parseStyles(parseXml(stBytes));

        Document wbDoc = parseXml(need("xl/workbook.xml"));
        Element wbEl = (Element) wbDoc.getElementsByTagName("workbook").item(0);
        NodeList pr = wbDoc.getElementsByTagName("workbookPr");
        if (pr.getLength() > 0) date1904 = "1".equals(((Element) pr.item(0)).getAttribute("date1904"))
                || "true".equals(((Element) pr.item(0)).getAttribute("date1904"));
        Map<String, String> rels = new HashMap<>();
        Document rd = parseXml(need("xl/_rels/workbook.xml.rels"));
        NodeList rl = rd.getElementsByTagName("Relationship");
        for (int i = 0; i < rl.getLength(); i++) {
            Element r = (Element) rl.item(i);
            rels.put(r.getAttribute("Id"), r.getAttribute("Target"));
        }
        NodeList sl = wbDoc.getElementsByTagName("sheet");
        for (int i = 0; i < sl.getLength(); i++) {
            Element s = (Element) sl.item(i);
            String target = rels.get(relId(s));
            if (target == null) continue;
            String path = target.startsWith("/") ? target.substring(1) : "xl/" + target;
            byte[] sb = entries.get(path);
            if (sb == null) continue;
            Sheet sh = new Sheet();
            sh.name = s.getAttribute("name");
            sh.path = path;
            sh.xml = plainXml(new String(sb, StandardCharsets.UTF_8));
            parseSheet(sh, parseXml(sb));
            sheets.add(sh);
        }
        if (sheets.isEmpty()) throw new IOException("no sheets");
    }

    private byte[] need(String name) throws IOException {
        byte[] b = entries.get(name);
        if (b == null) throw new IOException("missing part");
        return b;
    }

    private static Document parseXml(byte[] b) throws Exception {
        DocumentBuilderFactory f = DocumentBuilderFactory.newInstance();
        try {
            f.setFeature("http://apache.org/xml/features/disallow-doctype-decl", true);
        } catch (Exception ignored) {
        }
        String text = new String(b, StandardCharsets.UTF_8);
        String plain = plainXml(text);
        byte[] src = plain == text ? b : plain.getBytes(StandardCharsets.UTF_8);
        return f.newDocumentBuilder().parse(new ByteArrayInputStream(src));
    }

    private static final String MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static final Pattern PREFIXED_NAME = Pattern.compile("<(/?)[A-Za-z_][\\w.-]*:(?=[A-Za-z_])");
    private static final Pattern MAIN_PREFIX_DECL = Pattern.compile(
            "xmlns:[A-Za-z_][\\w.-]*=\"" + Pattern.quote(MAIN_NS) + "\"");

    /**
     * Some writers put a prefix on every element name (x:row, x:c). The reader looks for plain names, so the
     * prefix is dropped, and the main namespace becomes the default one so the rewritten part stays valid.
     * Text without prefixed names comes back as the same object.
     */
    static String plainXml(String s) {
        if (!PREFIXED_NAME.matcher(s).find()) return s;
        String out = PREFIXED_NAME.matcher(s).replaceAll("<$1");
        if (!out.contains("xmlns=\"")) out = MAIN_PREFIX_DECL.matcher(out).replaceFirst("xmlns=\"" + MAIN_NS + "\"");
        return out;
    }

    /** The r:id of a sheet entry. The prefix of the relationship namespace can differ, so any prefix ending in id counts. */
    static String relId(Element e) {
        if (e.hasAttribute("r:id")) return e.getAttribute("r:id");
        NamedNodeMap at = e.getAttributes();
        for (int i = 0; i < at.getLength(); i++) {
            String n = at.item(i).getNodeName();
            if (n.endsWith(":id")) return at.item(i).getNodeValue();
        }
        return "";
    }

    private static String textOf(Element el) {
        StringBuilder sb = new StringBuilder();
        NodeList tl = el.getElementsByTagName("t");
        for (int i = 0; i < tl.getLength(); i++) sb.append(tl.item(i).getTextContent());
        return sb.toString();
    }

    private void parseStyles(Document d) {
        int[] palette = parsePalette(d);
        Map<Integer, String> fmts = new HashMap<>();
        NodeList nf = d.getElementsByTagName("numFmt");
        for (int i = 0; i < nf.getLength(); i++) {
            Element e = (Element) nf.item(i);
            fmts.put(Integer.parseInt(e.getAttribute("numFmtId")), e.getAttribute("formatCode"));
        }
        List<Element> fonts = children(d, "fonts", "font");
        List<Element> fills = children(d, "fills", "fill");
        List<Element> borders = children(d, "borders", "border");
        List<Element> xfs = children(d, "cellXfs", "xf");
        for (Element xf : xfs) {
            Style st = new Style();
            int fmtId = intAttr(xf, "numFmtId", 0);
            st.numFmtCode = fmts.containsKey(fmtId) ? fmts.get(fmtId) : CellFormat.builtinCode(fmtId);
            int fontId = intAttr(xf, "fontId", 0);
            if (fontId < fonts.size()) readFont(st, fonts.get(fontId), theme, palette);
            int fillId = intAttr(xf, "fillId", 0);
            if (fillId < fills.size()) st.fillColor = readFill(fills.get(fillId), theme, palette);
            int borderId = intAttr(xf, "borderId", 0);
            if (borderId < borders.size()) st.borders = readBorder(borders.get(borderId));
            NodeList al = xf.getElementsByTagName("alignment");
            if (al.getLength() > 0) {
                Element a = (Element) al.item(0);
                if (a.hasAttribute("horizontal")) st.halign = a.getAttribute("horizontal");
                if (a.hasAttribute("vertical")) st.valign = a.getAttribute("vertical");
                st.wrap = "1".equals(a.getAttribute("wrapText")) || "true".equals(a.getAttribute("wrapText"));
                st.readingOrder = intAttr(a, "readingOrder", 0);
            }
            styles.add(st);
        }
    }

    private static List<Element> children(Document d, String parentTag, String childTag) {
        List<Element> out = new ArrayList<>();
        NodeList p = d.getElementsByTagName(parentTag);
        if (p.getLength() == 0) return out;
        NodeList c = ((Element) p.item(0)).getElementsByTagName(childTag);
        for (int i = 0; i < c.getLength(); i++) out.add((Element) c.item(i));
        return out;
    }

    private static int intAttr(Element e, String name, int def) {
        try {
            return e.hasAttribute(name) ? Integer.parseInt(e.getAttribute(name)) : def;
        } catch (NumberFormatException ex) {
            return def;
        }
    }

    /** A font flag such as bold: present, and not switched off with val="0" or "false". */
    private static boolean onElement(Element f, String tag) {
        NodeList l = f.getElementsByTagName(tag);
        if (l.getLength() == 0) return false;
        String v = ((Element) l.item(0)).getAttribute("val");
        return !("0".equals(v) || "false".equals(v));
    }

    private static void readFont(Style st, Element f, int[] theme, int[] palette) {
        st.bold = onElement(f, "b");
        st.italic = onElement(f, "i");
        NodeList sz = f.getElementsByTagName("sz");
        if (sz.getLength() > 0) {
            try { st.fontSize = Float.parseFloat(((Element) sz.item(0)).getAttribute("val")); } catch (NumberFormatException ignored) { }
        }
        NodeList col = f.getElementsByTagName("color");
        if (col.getLength() > 0) {
            Element c = (Element) col.item(0);
            if (c.hasAttribute("rgb")) st.fontColor = argb(c.getAttribute("rgb"), 0xFF000000);
            else if (c.hasAttribute("indexed")) st.fontColor = indexedColor(intAttr(c, "indexed", 0), palette);
            else if (c.hasAttribute("theme")) st.fontColor = themeColor(theme, intAttr(c, "theme", 1), tintOf(c));
        }
    }

    private static int readFill(Element f, int[] theme, int[] palette) {
        NodeList pf = f.getElementsByTagName("patternFill");
        if (pf.getLength() == 0) return 0;
        Element p = (Element) pf.item(0);
        String type = p.getAttribute("patternType");
        if (type.isEmpty() || "none".equals(type) || "gray125".equals(type)) return 0;
        NodeList fg = p.getElementsByTagName("fgColor");
        if (fg.getLength() == 0) return 0xFFFFFFFF;
        Element c = (Element) fg.item(0);
        if (c.hasAttribute("rgb")) return argb(c.getAttribute("rgb"), 0xFFFFFFFF);
        if (c.hasAttribute("indexed")) return indexedColor(intAttr(c, "indexed", 0), palette);
        if (c.hasAttribute("theme")) return themeColor(theme, intAttr(c, "theme", 0), tintOf(c));
        return 0xFFFFFFFF;
    }

    /** Legacy indexed palette, indexes 0 to 63 (SpreadsheetML default). 64 and 65 are system colours. */
    private static final String[] INDEXED_HEX = {
            "000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF",
            "000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF",
            "800000", "008000", "000080", "808000", "800080", "008080", "C0C0C0", "808080",
            "9999FF", "993366", "FFFFCC", "CCFFFF", "660066", "FF8080", "0066CC", "CCCCFF",
            "000080", "FF00FF", "FFFF00", "00FFFF", "800080", "800000", "008080", "0000FF",
            "00CCFF", "CCFFFF", "CCFFCC", "FFFF99", "99CCFF", "FF99CC", "CC99FF", "FFCC99",
            "3366FF", "33CCCC", "99CC00", "FFCC00", "FF9900", "FF6600", "666699", "969696",
            "003366", "339966", "003300", "333300", "993300", "993366", "333399", "333333"};

    /** Custom palette from the styles part (colors/indexedColors), or null when the file has none. */
    static int[] parsePalette(Document d) {
        List<Element> cs = children(d, "indexedColors", "rgbColor");
        if (cs.isEmpty()) return null;
        int[] out = new int[cs.size()];
        for (int i = 0; i < out.length; i++) out[i] = argb(cs.get(i).getAttribute("rgb"), 0xFF000000);
        return out;
    }

    /** Test helper: the custom palette of a styles part given as XML bytes, or null. */
    static int[] parsePalette(byte[] styleXml) {
        try {
            return parsePalette(parseXml(styleXml));
        } catch (Exception e) {
            return null;
        }
    }

    /**
     * ARGB of an indexed colour. A custom palette in the file replaces the legacy one for the indexes it holds;
     * 64 is the system foreground (black) and 65 the system background (white).
     */
    static int indexedColor(int idx, int[] custom) {
        if (custom != null && idx >= 0 && idx < custom.length) return custom[idx];
        if (idx == 64) return 0xFF000000;
        if (idx == 65) return 0xFFFFFFFF;
        if (idx >= 0 && idx < INDEXED_HEX.length) return 0xFF000000 | Integer.parseInt(INDEXED_HEX[idx], 16);
        return 0xFF000000;
    }

    private static double tintOf(Element c) {
        try {
            return c.hasAttribute("tint") ? Double.parseDouble(c.getAttribute("tint")) : 0;
        } catch (NumberFormatException ex) {
            return 0;
        }
    }

    private static int readBorder(Element b) {
        int bits = 0;
        if (hasBorder(b, "left")) bits |= 1;
        if (hasBorder(b, "right")) bits |= 2;
        if (hasBorder(b, "top")) bits |= 4;
        if (hasBorder(b, "bottom")) bits |= 8;
        return bits;
    }

    private static boolean hasBorder(Element b, String side) {
        NodeList l = b.getElementsByTagName(side);
        if (l.getLength() == 0) return false;
        Element e = (Element) l.item(0);
        return e.hasAttribute("style") && !e.getAttribute("style").isEmpty();
    }

    /** ARGB from an 8-digit AARRGGBB (or 6-digit RRGGBB) string. */
    static int argb(String s, int def) {
        try {
            // Excel ignores the alpha byte in cell colours (writers often put 00 there), so force opaque.
            if (s.length() == 8) return 0xFF000000 | (int) Long.parseLong(s, 16);
            if (s.length() == 6) return 0xFF000000 | (int) Long.parseLong(s, 16);
        } catch (NumberFormatException ignored) {
        }
        return def;
    }

    // Office default palette, used when the file has no usable theme part.
    // Index order is SpreadsheetML's: lt1, dk1, lt2, dk2, accent1..accent6.
    private static final int[] DEFAULT_THEME = {
            0xFFFFFFFF, 0xFF000000, 0xFFE7E6E6, 0xFF44546A, 0xFF4472C4,
            0xFFED7D31, 0xFFA5A5A5, 0xFFFFC000, 0xFF5B9BD5, 0xFF70AD47};
    private static final String[] THEME_SLOTS = {
            "lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6"};

    /** Colours of the file's theme part in index order, or the default palette when it has none. */
    static int[] parseTheme(byte[] xml) {
        try {
            Element scheme = firstNamed(parseXml(xml), "clrScheme");
            if (scheme == null) return DEFAULT_THEME;
            int[] out = new int[THEME_SLOTS.length];
            for (int i = 0; i < THEME_SLOTS.length; i++) {
                out[i] = DEFAULT_THEME[i];
                Element slot = firstNamed(scheme, THEME_SLOTS[i]);
                if (slot == null) continue;
                Element srgb = firstNamed(slot, "srgbClr");
                Element sys = firstNamed(slot, "sysClr");
                if (srgb != null) out[i] = argb(srgb.getAttribute("val"), out[i]);
                else if (sys != null) out[i] = argb(sys.getAttribute("lastClr"), out[i]);
            }
            return out;
        } catch (Exception ex) {
            return DEFAULT_THEME;
        }
    }

    /** First element below node with this name, ignoring any namespace prefix (theme parts use "a:"). */
    private static Element firstNamed(Node node, String local) {
        Element root = node instanceof Document ? ((Document) node).getDocumentElement() : (Element) node;
        List<Element> all = new ArrayList<>();
        all.add(root);
        NodeList desc = root.getElementsByTagName("*");
        for (int i = 0; i < desc.getLength(); i++) all.add((Element) desc.item(i));
        for (Element e : all) {
            String n = e.getNodeName();
            if (n.substring(n.indexOf(':') + 1).equals(local)) return e;
        }
        return null;
    }

    static int themeColor(int[] theme, int idx, double tint) {
        int base = idx >= 0 && idx < theme.length ? theme[idx] : 0xFF000000;
        return applyTint(base, tint);
    }

    /**
     * Excel's theme tint: the colour's lightness in HLS is scaled down for a negative tint
     * and moved towards white for a positive one. Hue and saturation stay the same.
     */
    static int applyTint(int argb, double tint) {
        if (tint == 0 || Double.isNaN(tint)) return argb;
        double r = ((argb >> 16) & 0xFF) / 255.0, g = ((argb >> 8) & 0xFF) / 255.0, b = (argb & 0xFF) / 255.0;
        double max = Math.max(r, Math.max(g, b)), min = Math.min(r, Math.min(g, b));
        double l = (max + min) / 2, s = 0, h = 0;
        if (max != min) {
            double d = max - min;
            s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
            if (max == r) h = (g - b) / d + (g < b ? 6 : 0);
            else if (max == g) h = (b - r) / d + 2;
            else h = (r - g) / d + 4;
            h /= 6;
        }
        l = tint < 0 ? l * (1 + tint) : l * (1 - tint) + tint;
        double nr, ng, nb;
        if (s == 0) {
            nr = ng = nb = l;
        } else {
            double q = l < 0.5 ? l * (1 + s) : l + s - l * s;
            double p = 2 * l - q;
            nr = hueToRgb(p, q, h + 1.0 / 3);
            ng = hueToRgb(p, q, h);
            nb = hueToRgb(p, q, h - 1.0 / 3);
        }
        return 0xFF000000 | (channel(nr) << 16) | (channel(ng) << 8) | channel(nb);
    }

    private static double hueToRgb(double p, double q, double t) {
        if (t < 0) t += 1;
        if (t > 1) t -= 1;
        if (t < 1.0 / 6) return p + (q - p) * 6 * t;
        if (t < 0.5) return q;
        if (t < 2.0 / 3) return p + (q - p) * (2.0 / 3 - t) * 6;
        return p;
    }

    private static int channel(double v) {
        return (int) Math.max(0, Math.min(255, Math.round(v * 255)));
    }

    /**
     * Width in screen pixels of a column whose width (in characters, padding included, as the file
     * stores it) is given. Uses Excel's rule with a maximum digit width of 7 px (default font).
     */
    /** A number from the file, or def when the text is not a finite number. */
    static double finiteOr(String text, double def) {
        try {
            double d = Double.parseDouble(text.trim());
            return Double.isNaN(d) || Double.isInfinite(d) ? def : d;
        } catch (NumberFormatException | NullPointerException e) {
            return def;
        }
    }

    /** A default size from the file: a finite positive number, else def. Zero would draw every row or column at nothing. */
    static double usableOr(String text, double def) {
        double d = finiteOr(text, def);
        return d > 0 ? d : def;
    }

    public static int columnPixels(double width) {
        return columnPixels(width, 7);
    }

    static int columnPixels(double width, int maxDigitWidth) {
        if (!(width > 0) || Double.isInfinite(width)) return 0;
        return (int) Math.floor(((256 * width + 128 / maxDigitWidth) / 256) * maxDigitWidth);
    }

    private void parseSheet(Sheet sh, Document d) {
        NodeList sv = d.getElementsByTagName("sheetView");
        if (sv.getLength() > 0) {
            Element e = (Element) sv.item(0);
            sh.rtl = "1".equals(e.getAttribute("rightToLeft")) || "true".equals(e.getAttribute("rightToLeft"));
            if (e.hasAttribute("showGridLines")) sh.showGrid = !"0".equals(e.getAttribute("showGridLines"))
                    && !"false".equals(e.getAttribute("showGridLines"));
        }
        NodeList fp = d.getElementsByTagName("sheetFormatPr");
        if (fp.getLength() > 0) {
            Element e = (Element) fp.item(0);
            sh.zeroHeight = flag(e.getAttribute("zeroHeight"));
            if (e.hasAttribute("defaultColWidth")) sh.defaultColWidth = usableOr(e.getAttribute("defaultColWidth"), 8.43);
            else if (e.hasAttribute("baseColWidth")) sh.defaultColWidth = intAttr(e, "baseColWidth", 8) + 0.71;
            if (e.hasAttribute("defaultRowHeight")) sh.defaultRowHeight = usableOr(e.getAttribute("defaultRowHeight"), 15);
        }
        NodeList cols = d.getElementsByTagName("col");
        for (int i = 0; i < cols.getLength(); i++) {
            Element e = (Element) cols.item(i);
            int min = intAttr(e, "min", 1), max = Math.min(intAttr(e, "max", min), 16384);
            if (e.hasAttribute("width")) {
                double w = finiteOr(e.getAttribute("width"), -1);
                if (w >= 0) for (int c = min; c <= max; c++) sh.colWidths.put(c - 1, w);
            }
            if (flag(e.getAttribute("hidden"))) for (int c = min; c <= max; c++) sh.hiddenCols.add(c - 1);
        }
        NodeList rows = d.getElementsByTagName("row");
        int prevRow = -1;
        for (int i = 0; i < rows.getLength(); i++) {
            Element re = (Element) rows.item(i);
            // A row without r comes right after the row before it, and its cells without r follow on from column A.
            int r = re.getAttribute("r").isEmpty() ? prevRow + 1 : intAttr(re, "r", prevRow + 2) - 1;
            prevRow = r;
            sh.definedRows.add(r);
            int nextCol = 0;
            if (re.hasAttribute("ht")) {
                double ht = finiteOr(re.getAttribute("ht"), -1);
                if (ht >= 0) sh.rowHeights.put(r, ht);
            }
            if (flag(re.getAttribute("hidden"))) sh.hiddenRows.add(r);
            // A formatted row gives its style to the empty cells of that row, as Excel draws them.
            if (flag(re.getAttribute("customFormat")) && re.hasAttribute("s")) sh.rowStyles.put(r, intAttr(re, "s", 0));
            NodeList cs = re.getElementsByTagName("c");
            for (int j = 0; j < cs.getLength(); j++) {
                Element ce = (Element) cs.item(j);
                int[] rc = ce.getAttribute("r").isEmpty() ? new int[]{r, nextCol} : refToRowCol(ce.getAttribute("r"));
                if (rc == null) continue;
                nextCol = rc[1] + 1;
                Cell cell = new Cell(rc[0], rc[1]);
                cell.styleIdx = intAttr(ce, "s", 0);
                readCellValue(cell, ce, sh);
                sh.cells.put(key(rc[0], rc[1]), cell);
                sh.maxRow = Math.max(sh.maxRow, rc[0]);
                sh.maxCol = Math.max(sh.maxCol, rc[1]);
            }
        }
        NodeList mc = d.getElementsByTagName("mergeCell");
        for (int i = 0; i < mc.getLength(); i++) {
            String ref = ((Element) mc.item(i)).getAttribute("ref");
            String[] parts = ref.split(":");
            int[] a = refToRowCol(parts[0]);
            int[] b = parts.length > 1 ? refToRowCol(parts[1]) : a;
            if (a != null && b != null) sh.merges.add(new int[]{a[0], a[1], b[0], b[1]});
        }
    }

    /** XML boolean attribute: "1" or "true". */
    private static boolean flag(String v) {
        return "1".equals(v) || "true".equals(v);
    }

    private void readCellValue(Cell cell, Element ce, Sheet sh) {
        String t = ce.getAttribute("t");
        NodeList fl = ce.getElementsByTagName("f");
        if (fl.getLength() > 0) cell.formula = fl.item(0).getTextContent();
        NodeList vl = ce.getElementsByTagName("v");
        String v = vl.getLength() > 0 ? vl.item(0).getTextContent() : null;
        switch (t) {
            case "s":
                cell.type = T_STR;
                int idx = v == null ? -1 : Integer.parseInt(v.trim());
                cell.text = idx >= 0 && idx < sst.size() ? sst.get(idx) : "";
                break;
            case "inlineStr": {
                cell.type = T_STR;
                NodeList is = ce.getElementsByTagName("is");
                cell.text = is.getLength() > 0 ? textOf((Element) is.item(0)) : "";
                break;
            }
            case "str":
                cell.type = T_STR;
                cell.text = v == null ? "" : v;
                break;
            case "b":
                cell.type = T_BOOL;
                cell.num = v != null && v.trim().equals("1") ? 1 : 0;
                break;
            case "d": {
                // ISO 8601 date (written by some tools): stored as the serial number that Excel keeps for it.
                Double serial = v == null ? null : isoSerial(v, date1904);
                if (serial != null) {
                    cell.type = T_NUM;
                    cell.num = serial;
                } else {
                    cell.type = T_STR;
                    cell.text = v == null ? "" : v;
                }
                break;
            }
            case "e":
                cell.type = T_ERR;
                cell.text = v == null ? "#N/A" : v;
                break;
            default:
                if (v == null || v.trim().isEmpty()) {
                    cell.type = T_EMPTY;
                } else {
                    cell.type = T_NUM;
                    try {
                        cell.num = Double.parseDouble(v.trim());
                    } catch (NumberFormatException ex) {
                        cell.type = T_STR;
                        cell.text = v;
                    }
                }
        }
    }

    private static final Pattern ISO_DATE = Pattern.compile(
            "(\\d{4})-(\\d{2})-(\\d{2})(?:T(\\d{2}):(\\d{2})(?::(\\d{2})(?:\\.\\d+)?)?)?Z?");

    /**
     * The Excel serial number of an ISO 8601 date or date and time, in the 1900 or the 1904 system; null when the
     * text is not such a date. Plain calendar arithmetic in UTC, so it runs on every Android version the app supports.
     */
    static Double isoSerial(String text, boolean is1904) {
        Matcher m = ISO_DATE.matcher(text.trim());
        if (!m.matches()) return null;
        int y = Integer.parseInt(m.group(1)), mo = Integer.parseInt(m.group(2)), d = Integer.parseInt(m.group(3));
        if (mo < 1 || mo > 12 || d < 1 || d > 31) return null;
        int h = m.group(4) == null ? 0 : Integer.parseInt(m.group(4));
        int mi = m.group(5) == null ? 0 : Integer.parseInt(m.group(5));
        int sec = m.group(6) == null ? 0 : Integer.parseInt(m.group(6));
        if (h > 23 || mi > 59 || sec > 59) return null;
        java.util.GregorianCalendar cal = new java.util.GregorianCalendar(java.util.TimeZone.getTimeZone("UTC"));
        cal.clear();
        cal.set(y, mo - 1, d);
        java.util.GregorianCalendar base = new java.util.GregorianCalendar(java.util.TimeZone.getTimeZone("UTC"));
        base.clear();
        if (is1904) base.set(1904, 0, 1);
        else base.set(1899, 11, 30);
        long days = (cal.getTimeInMillis() - base.getTimeInMillis()) / 86400000L;
        return days + (h * 3600 + mi * 60 + sec) / 86400.0;
    }

    public Style styleOf(Cell c) {
        if (c == null || c.styleIdx < 0 || c.styleIdx >= styles.size()) return new Style();
        return styles.get(c.styleIdx);
    }

    /** The style a grid position is drawn with: the cell's own style, else the style of its formatted row. */
    public Style styleAt(Sheet sh, int r, int c) {
        Cell cell = sh.cell(r, c);
        if (cell != null) return styleOf(cell);
        Integer rs = sh.rowStyles.get(r);
        if (rs == null || rs < 0 || rs >= styles.size()) return new Style();
        return styles.get(rs);
    }

    /** Text as it should be shown in the grid. */
    public String displayText(Cell c) {
        if (c == null) return "";
        switch (c.type) {
            case T_NUM: return CellFormat.westernDigits(CellFormat.formatNumber(c.num, styleOf(c).numFmtCode, date1904));
            case T_STR:
            case T_ERR: return c.text == null ? "" : CellFormat.westernDigits(c.text);
            case T_BOOL: return c.num != 0 ? "TRUE" : "FALSE";
            default: return "";
        }
    }

    /**
     * Text to put in the editor: plain numbers, dates in the cell's own format, text as is.
     * Percent and currency cells show the formatted text, as the grid does, when that text reads back as a number.
     */
    public String editText(Cell c) {
        if (c == null) return "";
        if (c.type == T_NUM) {
            String code = styleOf(c).numFmtCode;
            if (styleOf(c).isDate()) return displayText(c);
            if (isPercentOrCurrency(code)) {
                String shown = displayText(c);
                if (CellFormat.parseNumber(shown) != null) return shown;
            }
            return CellFormat.plainNumber(c.num);
        }
        // Text is edited as stored, so an unchanged text is not rewritten with other digits.
        if (c.type == T_STR) return c.text == null ? "" : c.text;
        return displayText(c);
    }

    /**
     * Text for the formula line: a formula cell shows its formula with the equals sign, read-only;
     * every other cell shows what editText gives.
     */
    public String viewText(Cell c) {
        if (c != null && c.formula != null && !c.formula.isEmpty()) return "=" + c.formula;
        return CellFormat.westernDigits(editText(c));
    }

    /** True when a number format shows a percent sign or a currency. */
    static boolean isPercentOrCurrency(String code) {
        return code != null && (code.contains("%") || hasCurrencyFormat(code));
    }

    /** True when the typed text differs from what the cell shows, so it has to be stored. */
    public boolean needsSave(Sheet sh, int r, int c, String typed) {
        return !typed.equals(editText(sh.cell(r, c)));
    }

    /**
     * Sets a value typed by the user. Returns null on success, or a short reason on failure.
     * Formula cells are read-only in this version.
     */
    public String setValue(Sheet sh, int r, int c, String input) {
        Cell existing = sh.cell(r, c);
        if (existing != null && existing.formula != null) return "formula";
        String t = input == null ? "" : input.trim();
        int style = existing == null ? 0 : existing.styleIdx;
        if (t.isEmpty()) {
            writeCell(sh, r, c, style, T_EMPTY, 0, null);
            return null;
        }
        // A cell that holds text keeps being text, so digits typed into it (codes, leading zeros) stay as typed.
        // A cell formatted as Text (@) keeps what is typed as text too, as Excel does.
        Cell probe = new Cell(r, c);
        probe.styleIdx = style;
        String code = styleOf(probe).numFmtCode;
        boolean wasText = existing != null && existing.type == T_STR;
        boolean textCell = wasText || "@".equals(code.trim());
        Double num = textCell ? null : CellFormat.parseNumber(t);
        // Accounting form typed as (100) is -100, as Excel reads it.
        if (num == null && !textCell && t.matches("\\(\\s*[^()]+\\s*\\)")) {
            Double inside = CellFormat.parseNumber(t.substring(1, t.length() - 1).trim());
            if (inside != null) num = -inside;
        }
        // A currency sign typed into a cell whose format has no currency keeps the text as typed.
        if (num != null && CellFormat.hasCurrencyMark(t) && !hasCurrencyFormat(code)) num = null;
        // Percent cells: a typed 10 means 10% (as Excel), a typed 0.1 is already 10%; a typed 50% is always 50%.
        if (num != null && code.contains("%") && !t.contains("%") && Math.abs(num) >= 1) num = num / 100.0;
        // A percent typed into a General cell is stored as the fraction and shown as a percent, as Excel does.
        if (num != null && t.contains("%") && "General".equals(code.trim())) {
            double p = num * 100;
            style = percentStyle(style, Math.abs(p - Math.rint(p)) > 1e-9);
        }
        if (num == null && !textCell && styleOf(probe).isDate()) {
            num = CellFormat.parseDate(t, date1904);
        }
        // TRUE or FALSE typed into a cell that is not text becomes a boolean, as Excel does.
        if (num == null && !textCell && (t.equalsIgnoreCase("TRUE") || t.equalsIgnoreCase("FALSE"))) {
            writeCell(sh, r, c, style, T_BOOL, t.equalsIgnoreCase("TRUE") ? 1 : 0, null);
            return null;
        }
        if (num != null) {
            writeCell(sh, r, c, style, T_NUM, num, null);
        } else {
            writeCell(sh, r, c, style, T_STR, 0, input);
        }
        return null;
    }

    private final Map<Integer, Integer> percentStyles = new HashMap<>();

    /**
     * The style index of a copy of the given style that shows a percent: 0% or, with decimals, 0.00%.
     * The copy is added to the styles of the saved file, so the percent survives a save. When the styles
     * part cannot be extended, the style is returned as it was.
     */
    private int percentStyle(int style, boolean decimals) {
        int fmtId = decimals ? 10 : 9;
        Integer known = percentStyles.get(style * 2 + (decimals ? 1 : 0));
        if (known != null) return known;
        byte[] stylesXml = entries.get("xl/styles.xml");
        if (stylesXml == null || style < 0 || style >= styles.size()) return style;
        String xml = new String(stylesXml, StandardCharsets.UTF_8);
        Matcher block = Pattern.compile("<cellXfs count=\"(\\d+)\"[^>]*>(.*?)</cellXfs>", Pattern.DOTALL).matcher(xml);
        if (!block.find()) return style;
        Matcher xfm = Pattern.compile("<xf\\b[^>]*?/>|<xf\\b[^>]*?>.*?</xf>", Pattern.DOTALL).matcher(block.group(2));
        List<String> xfs = new ArrayList<>();
        while (xfm.find()) xfs.add(xfm.group());
        if (xfs.size() != styles.size() || Integer.parseInt(block.group(1)) != xfs.size()) return style;
        String src = xfs.get(style);
        int gt = src.indexOf('>');
        String head = src.substring(0, gt).replaceAll("\\s+(numFmtId|applyNumberFormat)=\"[^\"]*\"", "");
        String added = head.replaceFirst("<xf", "<xf numFmtId=\"" + fmtId + "\" applyNumberFormat=\"1\"") + src.substring(gt);
        int newIdx = xfs.size();
        String updated = xml.replace(block.group(0), block.group(0)
                .replaceFirst("<cellXfs count=\"\\d+\"", "<cellXfs count=\"" + (newIdx + 1) + "\"")
                .replace("</cellXfs>", added + "</cellXfs>"));
        entries.put("xl/styles.xml", updated.getBytes(StandardCharsets.UTF_8));
        Style copy = styles.get(style).copy();
        copy.numFmtCode = decimals ? "0.00%" : "0%";
        styles.add(copy);
        percentStyles.put(style * 2 + (decimals ? 1 : 0), newIdx);
        return newIdx;
    }

    /** True when a number format shows a currency: a [$...] block or a currency sign in the code. */
    static boolean hasCurrencyFormat(String code) {
        return code.contains("[$") || code.contains("$") || code.contains("€") || code.contains("£")
                || code.contains("¥") || code.contains("₹") || code.contains("₩") || code.contains("₺")
                || code.contains("₽") || code.contains("ر.س") || code.contains("د.") || code.contains("ج.م")
                || code.contains("ل.ل") || code.contains("ريال") || code.contains("دولار") || code.contains("درهم")
                || code.contains("دينار") || code.contains("جنيه") || code.contains("يورو");
    }

    private void writeCell(Sheet sh, int r, int c, int style, int type, double num, String text) {
        String ref = colName(c) + (r + 1);
        String attrs = style != 0 ? " s=\"" + style + "\"" : "";
        String cellXml;
        if (type == T_EMPTY) cellXml = "<c r=\"" + ref + "\"" + attrs + "/>";
        else if (type == T_NUM) cellXml = "<c r=\"" + ref + "\"" + attrs + "><v>" + CellFormat.plainNumber(num) + "</v></c>";
        else if (type == T_BOOL) cellXml = "<c r=\"" + ref + "\"" + attrs + " t=\"b\"><v>" + (num != 0 ? 1 : 0) + "</v></c>";
        else cellXml = "<c r=\"" + ref + "\"" + attrs + " t=\"inlineStr\"><is><t xml:space=\"preserve\">" + escape(text) + "</t></is></c>";

        Pattern p = Pattern.compile("<c\\s+r=\"" + ref + "\"(?=[\\s/>])[^>]*?(?:/>|>.*?</c>)", Pattern.DOTALL);
        Matcher m = p.matcher(sh.xml);
        if (m.find()) {
            sh.xml = sh.xml.substring(0, m.start()) + cellXml + sh.xml.substring(m.end());
        } else {
            sh.xml = insertCell(sh.xml, r, c, cellXml);
        }
        Cell cell = new Cell(r, c);
        cell.styleIdx = style;
        cell.type = type == T_EMPTY ? T_EMPTY : type == T_NUM ? T_NUM : type == T_BOOL ? T_BOOL : T_STR;
        cell.num = num;
        cell.text = text;
        sh.cells.put(key(r, c), cell);
        sh.maxRow = Math.max(sh.maxRow, r);
        sh.maxCol = Math.max(sh.maxCol, c);
        sh.dirty = true;
    }

    private static String insertCell(String xml, int r, int c, String cellXml) {
        Pattern rowP = Pattern.compile("<row\\s+r=\"" + (r + 1) + "\"(?=[\\s/>])([^>]*?)(?:/>|>(.*?)</row>)", Pattern.DOTALL);
        Matcher rm = rowP.matcher(xml);
        if (rm.find()) {
            String attrs = rm.group(1);
            String inner = rm.group(2) == null ? "" : rm.group(2);
            int pos = inner.length();
            Matcher cm = Pattern.compile("<c\\s+r=\"([A-Z]+)\\d+\"").matcher(inner);
            while (cm.find()) {
                if (colIndex(cm.group(1)) > c) { pos = cm.start(); break; }
            }
            String newInner = inner.substring(0, pos) + cellXml + inner.substring(pos);
            return xml.substring(0, rm.start()) + "<row r=\"" + (r + 1) + "\"" + attrs + ">" + newInner + "</row>" + xml.substring(rm.end());
        }
        String newRow = "<row r=\"" + (r + 1) + "\">" + cellXml + "</row>";
        Matcher allRows = Pattern.compile("<row\\s+r=\"(\\d+)\"").matcher(xml);
        while (allRows.find()) {
            if (Integer.parseInt(allRows.group(1)) > r + 1) {
                return xml.substring(0, allRows.start()) + newRow + xml.substring(allRows.start());
            }
        }
        if (xml.contains("<sheetData/>")) return xml.replace("<sheetData/>", "<sheetData>" + newRow + "</sheetData>");
        int end = xml.indexOf("</sheetData>");
        if (end < 0) return xml;
        return xml.substring(0, end) + newRow + xml.substring(end);
    }

    /** Writes the workbook back to .xlsx bytes. Untouched parts are copied as they were. */
    public byte[] toBytes() throws IOException {
        Map<String, byte[]> out = new LinkedHashMap<>(entries);
        for (Sheet sh : sheets) {
            if (sh.dirty) out.put(sh.path, sh.xml.getBytes(StandardCharsets.UTF_8));
        }
        ByteArrayOutputStream bo = new ByteArrayOutputStream();
        try (ZipOutputStream zos = new ZipOutputStream(bo)) {
            for (Map.Entry<String, byte[]> e : out.entrySet()) {
                zos.putNextEntry(new ZipEntry(e.getKey()));
                zos.write(e.getValue());
                zos.closeEntry();
            }
        }
        return bo.toByteArray();
    }

    public boolean isDirty() {
        for (Sheet s : sheets) if (s.dirty) return true;
        return false;
    }

    static String escape(String s) {
        StringBuilder sb = new StringBuilder(s.length());
        for (int i = 0; i < s.length(); i++) {
            char ch = s.charAt(i);
            switch (ch) {
                case '&': sb.append("&amp;"); break;
                case '<': sb.append("&lt;"); break;
                case '>': sb.append("&gt;"); break;
                case '"': sb.append("&quot;"); break;
                default:
                    if (ch < 0x20 && ch != '\t' && ch != '\n' && ch != '\r') sb.append(' ');
                    else sb.append(ch);
            }
        }
        return sb.toString();
    }

    public static String colName(int c) {
        StringBuilder sb = new StringBuilder();
        int n = c + 1;
        while (n > 0) {
            int m = (n - 1) % 26;
            sb.insert(0, (char) ('A' + m));
            n = (n - m - 1) / 26;
        }
        return sb.toString();
    }

    static int colIndex(String letters) {
        int n = 0;
        for (int i = 0; i < letters.length(); i++) n = n * 26 + (letters.charAt(i) - 'A' + 1);
        return n - 1;
    }

    /** "B3" to {row 2, col 1} (0-based), or null. */
    public static int[] refToRowCol(String ref) {
        Matcher m = Pattern.compile("\\$?([A-Za-z]+)\\$?(\\d+)").matcher(ref);
        if (!m.matches()) return null;
        return new int[]{Integer.parseInt(m.group(2)) - 1, colIndex(m.group(1).toUpperCase())};
    }
}
