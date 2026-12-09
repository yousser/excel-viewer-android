package com.hyv.excelviewer.docx;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.EOFException;
import java.io.IOException;
import java.util.ArrayDeque;
import java.util.ArrayList;
import java.util.Deque;
import java.util.HashSet;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.Set;
import java.util.zip.ZipEntry;
import java.util.zip.ZipException;
import java.util.zip.ZipInputStream;
import java.util.zip.ZipOutputStream;
import javax.xml.transform.OutputKeys;
import javax.xml.transform.Transformer;
import javax.xml.transform.TransformerFactory;
import javax.xml.transform.dom.DOMSource;
import javax.xml.transform.stream.StreamResult;
import org.w3c.dom.Document;
import org.w3c.dom.Element;
import org.w3c.dom.Node;

/**
 * A working copy of a docx file that can be edited in memory. The original bytes are never written: toBytes gives
 * a new docx file where only word/document.xml differs. Every other zip part is written with the same content.
 *
 * Blocks are numbered the way DocxReader numbers them: each body paragraph (also inside content controls) and each
 * table with at least one row is one block.
 */
public final class DocxEdit {
    static final String W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static final String XML_NS = "http://www.w3.org/XML/1998/namespace";
    private static final String SETTINGS_PART = "word/settings.xml";
    private static final String SIGNATURE_PREFIX = "_xmlsignatures/";
    public static final int UNDO_LIMIT = 100;

    public static final String MSG_PROTECTED = "هذا الملف محمي من التعديل، لا يمكن تعديله هنا.";
    public static final String MSG_READ_ONLY = "هذا الملف مفتوح للقراءة فقط، لا يمكن تعديله هنا.";
    public static final String MSG_SIGNED = "هذا الملف عليه توقيع رقمي، والتعديل يُلغيه، لذلك لا يُعدَّل هنا.";
    public static final String MSG_NO_EDIT_HERE = "لا يمكن تعديل هذا العنصر هنا.";
    public static final String MSG_PICTURE = "هذه الفقرة أو الخلية فيها صورة أو شكل، لا يمكن تعديل نصها هنا.";
    public static final String MSG_SPECIAL = "هذه الفقرة أو الخلية فيها رابط أو حقل أو تعديل متتبع، لا يمكن تعديل نصها هنا.";
    public static final String MSG_SECTION = "هذه الفقرة تنهي قسما في المستند، لا يمكن حذفها هنا.";
    public static final String MSG_MERGED = "هذا الصف فيه خلايا مدمجة عموديا، لا يمكن تغيير صفوف هذا الجدول هنا.";
    public static final String MSG_LAST_ROW = "لا يمكن حذف آخر صف في الجدول.";

    /** Elements that a plain text edit would lose: a paragraph or cell that holds one of these is not edited. */
    private static final Set<String> SPECIAL = new HashSet<>(java.util.Arrays.asList(
            "ins", "del", "moveFrom", "moveTo", "fldChar", "fldSimple", "hyperlink", "sdt", "tbl"));

    /** A refused change, with a plain Arabic reason that can be shown as it is. */
    public static final class EditException extends IOException {
        public EditException(String message) {
            super(message);
        }
    }

    private final List<String> names;
    private final Map<String, byte[]> parts;
    private final Document doc;
    private final Element body;
    private final String prefix;
    private final List<Element> blocks = new ArrayList<>();
    private final Deque<Runnable> undoSteps = new ArrayDeque<>();

    private DocxEdit(List<String> names, Map<String, byte[]> parts, Document doc, Element body) {
        this.names = names;
        this.parts = parts;
        this.doc = doc;
        this.body = body;
        this.prefix = body.getPrefix() != null ? body.getPrefix() : "w";
    }

    /**
     * Opens a working copy. Throws an IOException whose message is a plain Arabic sentence when the file cannot be
     * edited: unreadable, too big, protected, read-only or signed.
     */
    public static DocxEdit open(byte[] data) throws IOException {
        DocxReader.Content content = DocxReader.read(data);
        if (content.truncated) throw new IOException(DocxReader.MSG_TOO_BIG);
        List<String> names = new ArrayList<>();
        Map<String, byte[]> parts = readParts(data, names);
        for (String name : names) {
            if (name.startsWith(SIGNATURE_PREFIX)) throw new IOException(MSG_SIGNED);
        }
        byte[] settings = parts.get(SETTINGS_PART);
        if (settings != null) {
            String lock = lockIn(DocxReader.parseXml(settings).getDocumentElement());
            if (lock != null) throw new IOException(lock);
        }
        Document doc = DocxReader.parseXml(parts.get(DocxReader.DOCUMENT_PART));
        Element body = childNamedIn(doc.getDocumentElement(), "body");
        if (body == null) throw new IOException(DocxReader.MSG_BROKEN);
        DocxEdit edit = new DocxEdit(names, parts, doc, body);
        edit.rebuildBlocks();
        if (edit.blocks.size() != content.blocks.size()) throw new IOException(DocxReader.MSG_BROKEN);
        for (int i = 0; i < content.blocks.size(); i++) {
            if (content.blocks.get(i).isTable() != edit.isTable(i)) throw new IOException(DocxReader.MSG_BROKEN);
        }
        return edit;
    }

    private static Map<String, byte[]> readParts(byte[] data, List<String> names) throws IOException {
        Map<String, byte[]> parts = new LinkedHashMap<>();
        long total = 0;
        int count = 0;
        try (ZipInputStream zin = new ZipInputStream(new ByteArrayInputStream(data))) {
            ZipEntry e;
            while ((e = zin.getNextEntry()) != null) {
                if (++count > DocxReader.MAX_PARTS) throw new IOException(DocxReader.MSG_TOO_BIG);
                if (e.isDirectory()) continue;
                ByteArrayOutputStream bo = new ByteArrayOutputStream();
                byte[] buf = new byte[8192];
                int n;
                while ((n = zin.read(buf)) > 0) {
                    if (bo.size() + n > DocxReader.MAX_PART_BYTES
                            || total + bo.size() + n > DocxReader.MAX_TOTAL_BYTES) {
                        throw new IOException(DocxReader.MSG_TOO_BIG);
                    }
                    bo.write(buf, 0, n);
                }
                total += bo.size();
                String name = e.getName();
                if (parts.containsKey(name)) throw new IOException(DocxReader.MSG_BROKEN);
                names.add(name);
                parts.put(name, bo.toByteArray());
            }
        } catch (ZipException | EOFException ex) {
            throw new IOException(DocxReader.MSG_NOT_WORD, ex);
        }
        return parts;
    }

    /** The plain sentence for a protected or read-only document, or null when the settings allow editing. */
    private static String lockIn(Element e) {
        String n = e.getLocalName();
        if ("writeProtection".equals(n)) return MSG_READ_ONLY;
        if ("documentProtection".equals(n)) {
            String enforced = e.getAttributeNS(W_NS, "enforcement");
            if ("1".equals(enforced) || "true".equals(enforced) || "on".equals(enforced)) return MSG_PROTECTED;
        }
        for (Element c : childElements(e)) {
            String r = lockIn(c);
            if (r != null) return r;
        }
        return null;
    }

    // ---- Blocks ------------------------------------------------------------------------------------------

    private void rebuildBlocks() {
        blocks.clear();
        collectBlocks(body, blocks);
    }

    private static void collectBlocks(Element container, List<Element> out) {
        for (Element c : childElements(container)) {
            String n = c.getLocalName();
            if ("p".equals(n)) {
                out.add(c);
            } else if ("tbl".equals(n)) {
                if (!childrenNamed(c, "tr").isEmpty()) out.add(c);
            } else if ("sdt".equals(n)) {
                Element content = childNamedIn(c, "sdtContent");
                if (content != null) collectBlocks(content, out);
            }
        }
    }

    public int blockCount() {
        return blocks.size();
    }

    public boolean isTable(int i) {
        return i >= 0 && i < blocks.size() && "tbl".equals(blocks.get(i).getLocalName());
    }

    public String paragraphText(int i) throws EditException {
        return textOf(paragraph(i));
    }

    /** The cell texts of a table block, row by row. Paragraphs inside a cell are joined with a line break. */
    public List<List<String>> tableRows(int i) throws EditException {
        Element tbl = table(i);
        List<List<String>> rows = new ArrayList<>();
        for (Element tr : childrenNamed(tbl, "tr")) {
            List<String> cells = new ArrayList<>();
            for (Element tc : childrenNamed(tr, "tc")) {
                List<String> parts = new ArrayList<>();
                cellParts(tc, parts);
                StringBuilder joined = new StringBuilder();
                for (int k = 0; k < parts.size(); k++) {
                    if (k > 0) joined.append('\n');
                    joined.append(parts.get(k));
                }
                cells.add(joined.toString());
            }
            rows.add(cells);
        }
        return rows;
    }

    private static void cellParts(Element container, List<String> out) {
        for (Element c : childElements(container)) {
            String n = c.getLocalName();
            if ("p".equals(n)) {
                out.add(textOf(c));
            } else if ("tbl".equals(n)) {
                for (Element tr : childrenNamed(c, "tr")) {
                    for (Element tc : childrenNamed(tr, "tc")) cellParts(tc, out);
                }
            } else if ("sdt".equals(n)) {
                Element content = childNamedIn(c, "sdtContent");
                if (content != null) cellParts(content, out);
            }
        }
    }

    // ---- Edits -------------------------------------------------------------------------------------------

    /**
     * Replaces the text of a paragraph. The paragraph style and the formatting of its first run are kept. Other runs
     * in the paragraph are replaced by this text, so the formatting of later runs is not kept.
     */
    public void setParagraphText(int i, String text) throws EditException {
        Element p = paragraph(i);
        String why = blockedIn(p);
        if (why != null) throw new EditException(why);
        Element pPr = childNamedIn(p, "pPr");
        Element rPr = firstRunPr(p);
        List<Node> old = takeChildren(p);
        fillParagraph(p, pPr, rPr, sanitize(text));
        push(() -> {
            takeChildren(p);
            putChildren(p, old);
        });
        rebuildBlocks();
    }

    /** Replaces the text of one cell. Line breaks in the text become line breaks inside one paragraph. */
    public void setCellText(int t, int row, int col, String text) throws EditException {
        Element tc = cell(t, row, col);
        String why = blockedIn(tc);
        if (why != null) throw new EditException(why);
        Element firstP = childNamedIn(tc, "p");
        Element pPr = firstP == null ? null : childNamedIn(firstP, "pPr");
        Element rPr = firstP == null ? null : firstRunPr(firstP);
        Element tcPr = childNamedIn(tc, "tcPr");
        List<Node> old = takeChildren(tc);
        if (tcPr != null) tc.appendChild(tcPr.cloneNode(true));
        Element np = element("p");
        fillParagraph(np, pPr, rPr, sanitize(text));
        tc.appendChild(np);
        push(() -> {
            takeChildren(tc);
            putChildren(tc, old);
        });
        rebuildBlocks();
    }

    /** Adds an empty paragraph right after the paragraph at block i. Returns the block number of the new paragraph. */
    public int addParagraphAfter(int i) throws EditException {
        Element p = paragraph(i);
        Element np = element("p");
        fillParagraph(np, childNamedIn(p, "pPr"), null, "");
        Element npPr = childNamedIn(np, "pPr");
        if (npPr != null) removeChildrenNamed(npPr, "sectPr");
        Node parent = p.getParentNode();
        parent.insertBefore(np, p.getNextSibling());
        push(() -> parent.removeChild(np));
        rebuildBlocks();
        return i + 1;
    }

    /** Deletes a plain paragraph: one without a picture, a field, a link or a section break. */
    public void deleteParagraph(int i) throws EditException {
        Element p = paragraph(i);
        if (childNamedIn(p, "pPr") != null && childNamedIn(childNamedIn(p, "pPr"), "sectPr") != null) {
            throw new EditException(MSG_SECTION);
        }
        String why = blockedIn(p);
        if (why != null) throw new EditException(why);
        Node parent = p.getParentNode();
        Node next = p.getNextSibling();
        parent.removeChild(p);
        push(() -> parent.insertBefore(p, next));
        rebuildBlocks();
    }

    /** Adds an empty row right after row r of the table at block t. Returns the index of the new row. */
    public int addRowAfter(int t, int r) throws EditException {
        Element tbl = table(t);
        Element tr = row(tbl, r);
        if (containsNamed(tr, "vMerge")) throw new EditException(MSG_MERGED);
        Element nr = (Element) tr.cloneNode(true);
        for (Element tc : childrenNamed(nr, "tc")) resetCell(tc);
        Node parent = tr.getParentNode();
        parent.insertBefore(nr, tr.getNextSibling());
        push(() -> parent.removeChild(nr));
        rebuildBlocks();
        return r + 1;
    }

    /** Deletes row r of the table at block t. A table keeps at least one row. */
    public void deleteRow(int t, int r) throws EditException {
        Element tbl = table(t);
        List<Element> rows = childrenNamed(tbl, "tr");
        if (rows.size() <= 1) throw new EditException(MSG_LAST_ROW);
        Element tr = row(tbl, r);
        if (containsNamed(tr, "vMerge")) throw new EditException(MSG_MERGED);
        Node parent = tr.getParentNode();
        Node next = tr.getNextSibling();
        parent.removeChild(tr);
        push(() -> parent.insertBefore(tr, next));
        rebuildBlocks();
    }

    public boolean canUndo() {
        return !undoSteps.isEmpty();
    }

    /** Takes back the last change. Does nothing when there is none left. */
    public void undo() {
        Runnable step = undoSteps.pollLast();
        if (step == null) return;
        step.run();
        rebuildBlocks();
    }

    // ---- Writing -----------------------------------------------------------------------------------------

    /** The docx bytes of the working copy. Every zip part except word/document.xml has the same content as before. */
    public byte[] toBytes() throws IOException {
        byte[] xml = serialize();
        ByteArrayOutputStream bo = new ByteArrayOutputStream();
        try (ZipOutputStream zout = new ZipOutputStream(bo)) {
            for (String name : names) {
                zout.putNextEntry(new ZipEntry(name));
                zout.write(DocxReader.DOCUMENT_PART.equals(name) ? xml : parts.get(name));
                zout.closeEntry();
            }
        }
        return bo.toByteArray();
    }

    private byte[] serialize() throws IOException {
        try {
            Transformer t = TransformerFactory.newInstance().newTransformer();
            t.setOutputProperty(OutputKeys.ENCODING, "UTF-8");
            t.setOutputProperty(OutputKeys.STANDALONE, "yes");
            ByteArrayOutputStream bo = new ByteArrayOutputStream();
            t.transform(new DOMSource(doc), new StreamResult(bo));
            return bo.toByteArray();
        } catch (javax.xml.transform.TransformerException | RuntimeException e) {
            throw new IOException(DocxReader.MSG_BROKEN, e);
        }
    }

    // ---- Helpers -----------------------------------------------------------------------------------------

    private Element block(int i) throws EditException {
        if (i < 0 || i >= blocks.size()) throw new EditException(MSG_NO_EDIT_HERE);
        return blocks.get(i);
    }

    private Element paragraph(int i) throws EditException {
        Element e = block(i);
        if ("tbl".equals(e.getLocalName())) throw new EditException(MSG_NO_EDIT_HERE);
        return e;
    }

    private Element table(int i) throws EditException {
        Element e = block(i);
        if (!"tbl".equals(e.getLocalName())) throw new EditException(MSG_NO_EDIT_HERE);
        return e;
    }

    private static Element row(Element tbl, int r) throws EditException {
        List<Element> rows = childrenNamed(tbl, "tr");
        if (r < 0 || r >= rows.size()) throw new EditException(MSG_NO_EDIT_HERE);
        return rows.get(r);
    }

    private Element cell(int t, int r, int c) throws EditException {
        List<Element> cells = childrenNamed(row(table(t), r), "tc");
        if (c < 0 || c >= cells.size()) throw new EditException(MSG_NO_EDIT_HERE);
        return cells.get(c);
    }

    /** Puts the paragraph properties, then the first-run properties and the text, into an empty paragraph. */
    private void fillParagraph(Element target, Element pPr, Element rPr, String text) {
        if (pPr != null) target.appendChild(pPr.cloneNode(true));
        if (text.isEmpty()) return;
        Element run = element("r");
        if (rPr != null) run.appendChild(rPr.cloneNode(true));
        StringBuilder buf = new StringBuilder();
        for (int k = 0; k < text.length(); k++) {
            char ch = text.charAt(k);
            if (ch == '\t' || ch == '\n') {
                flushText(run, buf);
                run.appendChild(element(ch == '\t' ? "tab" : "br"));
            } else {
                buf.append(ch);
            }
        }
        flushText(run, buf);
        target.appendChild(run);
    }

    private void flushText(Element run, StringBuilder buf) {
        if (buf.length() == 0) return;
        String s = buf.toString();
        buf.setLength(0);
        Element t = element("t");
        t.setTextContent(s);
        if (s.charAt(0) == ' ' || s.charAt(s.length() - 1) == ' ') {
            t.setAttributeNS(XML_NS, "xml:space", "preserve");
        }
        run.appendChild(t);
    }

    /** An empty cell keeps its cell properties and gets one empty paragraph with the first paragraph's style. */
    private void resetCell(Element tc) {
        Element firstP = childNamedIn(tc, "p");
        Element pPr = firstP == null ? null : childNamedIn(firstP, "pPr");
        Element tcPr = childNamedIn(tc, "tcPr");
        takeChildren(tc);
        if (tcPr != null) tc.appendChild(tcPr);
        Element np = element("p");
        fillParagraph(np, pPr, null, "");
        tc.appendChild(np);
    }

    private Element element(String local) {
        return doc.createElementNS(W_NS, prefix + ":" + local);
    }

    private void push(Runnable undo) {
        undoSteps.addLast(undo);
        while (undoSteps.size() > UNDO_LIMIT) undoSteps.pollFirst();
    }

    /** The plain sentence for an element whose content a text edit would lose, or null when it can be edited. */
    private static String blockedIn(Element e) {
        for (Element c : childElements(e)) {
            String n = c.getLocalName();
            if ("drawing".equals(n) || "pict".equals(n) || "object".equals(n)) return MSG_PICTURE;
            if (SPECIAL.contains(n)) return MSG_SPECIAL;
            String inner = blockedIn(c);
            if (inner != null) return inner;
        }
        return null;
    }

    private static boolean containsNamed(Element e, String local) {
        for (Element c : childElements(e)) {
            if (local.equals(c.getLocalName()) || containsNamed(c, local)) return true;
        }
        return false;
    }

    private static Element firstRunPr(Element p) {
        for (Element c : childElements(p)) {
            if ("r".equals(c.getLocalName())) return childNamedIn(c, "rPr");
        }
        return null;
    }

    private static List<Node> takeChildren(Element e) {
        List<Node> out = new ArrayList<>();
        while (e.getFirstChild() != null) out.add(e.removeChild(e.getFirstChild()));
        return out;
    }

    private static void putChildren(Element e, List<Node> nodes) {
        for (Node n : nodes) e.appendChild(n);
    }

    private static void removeChildrenNamed(Element e, String local) {
        for (Element c : childrenNamed(e, local)) e.removeChild(c);
    }

    static String textOf(Node container) {
        StringBuilder sb = new StringBuilder();
        appendText(container, sb);
        return sb.toString();
    }

    private static void appendText(Node container, StringBuilder sb) {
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
                case "t":
                    sb.append(e.getTextContent());
                    break;
                case "tab":
                    sb.append('\t');
                    break;
                case "br":
                case "cr":
                    sb.append('\n');
                    break;
                case "noBreakHyphen":
                    sb.append('-');
                    break;
                default:
                    appendText(e, sb);
                    break;
            }
        }
    }

    /** Drops the characters XML 1.0 cannot hold and turns carriage returns into line breaks. */
    static String sanitize(String text) {
        String s = text.replace("\r\n", "\n").replace('\r', '\n');
        StringBuilder sb = new StringBuilder(s.length());
        for (int i = 0; i < s.length(); i++) {
            char ch = s.charAt(i);
            if (ch == '\n' || ch == '\t') {
                sb.append(ch);
            } else if (Character.isHighSurrogate(ch) && i + 1 < s.length() && Character.isLowSurrogate(s.charAt(i + 1))) {
                sb.append(ch).append(s.charAt(i + 1));
                i++;
            } else if (ch >= 0x20 && !Character.isSurrogate(ch) && ch != 0xFFFE && ch != 0xFFFF) {
                sb.append(ch);
            }
        }
        return sb.toString();
    }

    private static List<Element> childElements(Element e) {
        List<Element> out = new ArrayList<>();
        for (Node c = e.getFirstChild(); c != null; c = c.getNextSibling()) {
            if (c instanceof Element) out.add((Element) c);
        }
        return out;
    }

    private static List<Element> childrenNamed(Element e, String local) {
        List<Element> out = new ArrayList<>();
        for (Element c : childElements(e)) {
            if (local.equals(c.getLocalName())) out.add(c);
        }
        return out;
    }

    private static Element childNamedIn(Element e, String local) {
        for (Element c : childElements(e)) {
            if (local.equals(c.getLocalName())) return c;
        }
        return null;
    }
}
