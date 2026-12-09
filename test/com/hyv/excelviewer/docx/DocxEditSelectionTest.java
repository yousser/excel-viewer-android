package com.hyv.excelviewer.docx;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.util.ArrayList;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.zip.ZipEntry;
import java.util.zip.ZipOutputStream;
import javax.xml.parsers.DocumentBuilderFactory;
import org.w3c.dom.Document;
import org.w3c.dom.Element;
import org.w3c.dom.NodeList;

/** Checks the Word editor's bold, italic, underline and font size edits on a selected part of a paragraph or cell. */
public final class DocxEditSelectionTest {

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

    private static String run(String text, String props) {
        return "<w:r>" + (props.isEmpty() ? "" : "<w:rPr>" + props + "</w:rPr>")
                + "<w:t xml:space=\"preserve\">" + text + "</w:t></w:r>";
    }

    /** The runs of the Nth paragraph in the file, each as its text and its marks, for example "brave[b,i]". */
    private static List<String> runsOf(byte[] data, int paragraph) throws Exception {
        Document doc = parse(data);
        NodeList ps = doc.getElementsByTagNameNS(W, "p");
        Element p = (Element) ps.item(paragraph);
        List<String> out = new ArrayList<>();
        NodeList kids = p.getChildNodes();
        for (int i = 0; i < kids.getLength(); i++) {
            if (!(kids.item(i) instanceof Element)) continue;
            Element r = (Element) kids.item(i);
            if (!"r".equals(r.getLocalName())) continue;
            StringBuilder text = new StringBuilder();
            NodeList ts = r.getElementsByTagNameNS(W, "t");
            for (int k = 0; k < ts.getLength(); k++) text.append(ts.item(k).getTextContent());
            StringBuilder marks = new StringBuilder();
            Element rPr = firstNamed(r, "rPr");
            if (rPr != null) {
                if (firstNamed(rPr, "b") != null) marks.append("b");
                if (firstNamed(rPr, "i") != null) marks.append("i");
                if (firstNamed(rPr, "u") != null) marks.append("u");
                Element sz = firstNamed(rPr, "sz");
                if (sz != null) marks.append("sz").append(sz.getAttributeNS(W, "val"));
            }
            out.add(text + "[" + marks + "]");
        }
        return out;
    }

    private static Document parse(byte[] data) throws Exception {
        DocumentBuilderFactory f = DocumentBuilderFactory.newInstance();
        f.setNamespaceAware(true);
        try (java.util.zip.ZipInputStream zin = new java.util.zip.ZipInputStream(new ByteArrayInputStream(data))) {
            ZipEntry e;
            while ((e = zin.getNextEntry()) != null) {
                if (!e.getName().equals("word/document.xml")) continue;
                return f.newDocumentBuilder().parse(zin);
            }
        }
        throw new IOException("no document part");
    }

    private static Element firstNamed(Element e, String local) {
        for (int i = 0; i < e.getChildNodes().getLength(); i++) {
            if (e.getChildNodes().item(i) instanceof Element) {
                Element c = (Element) e.getChildNodes().item(i);
                if (local.equals(c.getLocalName())) return c;
            }
        }
        return null;
    }

    /** True when the characters from `from` to `to` of the block are all in spans with the bold mark (and there is at least one). */
    private static boolean boldAt(DocxReader.Block b, int from, int to) {
        int seen = 0;
        for (int i = from; i < to; i++) {
            boolean found = false;
            for (DocxReader.Span s : b.spans) {
                if (i >= s.start && i < s.end) {
                    found = true;
                    if (!WordFormat.flag(s.format, WordFormat.BOLD)) return false;
                }
            }
            if (!found) return false;
            seen++;
        }
        return seen > 0;
    }

    public static void main(String[] args) throws Exception {
        String plain = "<w:p>" + run("Hello brave world", "") + "</w:p>";

        // Bold on the middle word: the text around it keeps no mark, and the text is unchanged.
        DocxEdit e = DocxEdit.open(docx(plain));
        e.applyFormatSelection(0, -1, -1, 6, 11, DocxEdit.Format.BOLD);
        List<String> runs = runsOf(e.toBytes(), 0);
        check(runs.equals(java.util.Arrays.asList("Hello []", "brave[b]", " world[]")), "bold splits the runs around the word: " + runs);
        check("Hello brave world".equals(e.paragraphText(0)), "text is unchanged after bold");

        // Undo is one step and puts the paragraph back as it was.
        check(e.canUndo(), "bold on a selection can be undone");
        e.undo();
        check(runsOf(e.toBytes(), 0).equals(java.util.Collections.singletonList("Hello brave world[]")), "undo restores one plain run");
        check(!e.canUndo(), "one undo step only");

        // The same selection again switches bold off.
        e.applyFormatSelection(0, -1, -1, 6, 11, DocxEdit.Format.BOLD);
        e.applyFormatSelection(0, -1, -1, 6, 11, DocxEdit.Format.BOLD);
        check(runsOf(e.toBytes(), 0).contains("brave[]"), "second bold on the same selection switches it off");

        // Italic and underline across two runs with different marks.
        String two = "<w:p>" + run("Hello ", "<w:b/>") + run("world", "") + "</w:p>";
        DocxEdit t = DocxEdit.open(docx(two));
        t.applyFormatSelection(0, -1, -1, 3, 8, DocxEdit.Format.ITALIC);
        List<String> r2 = runsOf(t.toBytes(), 0);
        check(r2.equals(java.util.Arrays.asList("Hel[b]", "lo [bi]", "wo[i]", "rld[]")), "italic across two runs: " + r2);
        check("Hello world".equals(t.paragraphText(0)), "text unchanged after italic across runs");
        t.applyFormatSelection(0, -1, -1, 3, 8, DocxEdit.Format.UNDERLINE);
        List<String> r3 = runsOf(t.toBytes(), 0);
        check(r3.equals(java.util.Arrays.asList("Hel[b]", "lo [biu]", "wo[iu]", "rld[]")), "underline keeps the other marks: " + r3);

        // Font size: the selected word gets one step bigger than the size the view shows (11 points = 22 half points).
        DocxEdit s = DocxEdit.open(docx(plain));
        s.changeFontSizeSelection(0, -1, -1, 6, 11, true, 22);
        List<String> rs = runsOf(s.toBytes(), 0);
        check(rs.equals(java.util.Arrays.asList("Hello []", "brave[sz26]", " world[]")), "font size applies to the selected word: " + rs);
        s.undo();
        check(runsOf(s.toBytes(), 0).equals(java.util.Collections.singletonList("Hello brave world[]")), "undo restores the size");

        // A selection in a cell works on the cell's paragraphs, joined by line breaks.
        String cell = "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/></w:tblGrid><w:tr><w:tc>"
                + "<w:p>" + run("ab", "") + "</w:p><w:p></w:p><w:p>" + run("cd", "") + "</w:p>"
                + "</w:tc></w:tr></w:tbl>";
        DocxEdit c = DocxEdit.open(docx(cell));
        // The cell reads "ab" and "cd" joined by a line break: offsets 1 to 4 are "b", the break and "c".
        c.applyFormatSelection(0, 0, 0, 1, 4, DocxEdit.Format.BOLD);
        byte[] cb = c.toBytes();
        check(runsOf(cb, 0).equals(java.util.Arrays.asList("a[]", "b[b]")), "cell first paragraph: " + runsOf(cb, 0));
        check(runsOf(cb, 2).equals(java.util.Arrays.asList("c[b]", "d[]")), "cell last paragraph: " + runsOf(cb, 2));

        // Refusals leave the file and the undo steps alone.
        DocxEdit z = DocxEdit.open(docx(plain));
        try {
            z.applyFormatSelection(0, -1, -1, 5, 5, DocxEdit.Format.BOLD);
            check(false, "an empty selection is refused");
        } catch (DocxEdit.EditException ex) {
            check(DocxEdit.MSG_NO_EDIT_HERE.equals(ex.getMessage()), "empty selection gives the reason");
        }
        try {
            z.changeFontSizeSelection(0, -1, -1, 6, 99, true, 22);
            check(false, "a selection past the text is refused");
        } catch (DocxEdit.EditException ex) {
            check(DocxEdit.MSG_NO_EDIT_HERE.equals(ex.getMessage()), "a selection past the text gives the reason");
        }
        check(!z.canUndo(), "refused selections leave no undo step");
        check(runsOf(z.toBytes(), 0).equals(java.util.Collections.singletonList("Hello brave world[]")), "refused selections leave the text as it was");

        // Read back with the reader, as the Word view draws it: the bold word is a span with the bold mark, and the
        // rest of the paragraph is not. The view draws the file as read, so this is what the member sees after a redraw.
        DocxEdit rb = DocxEdit.open(docx(plain));
        rb.applyFormatSelection(0, -1, -1, 6, 11, DocxEdit.Format.BOLD);
        DocxReader.Content shown = DocxReader.read(rb.toBytes());
        DocxReader.Block sb = shown.blocks.get(0);
        check("Hello brave world".equals(sb.text), "reader reads the same text: " + sb.text);
        check(boldAt(sb, 6, 11), "the selected word reads back bold");
        check(!boldAt(sb, 0, 5) && !boldAt(sb, 11, 17), "the text around the word reads back plain");
        check(!sb.bold, "the paragraph as a whole is not bold");

        // A selection inside a run that already has a size and colour keeps them, and gains the bold.
        String sized = "<w:p>" + run("Hello brave world", "<w:color w:val=\"FF0000\"/><w:sz w:val=\"28\"/>") + "</w:p>";
        DocxEdit rs2 = DocxEdit.open(docx(sized));
        rs2.applyFormatSelection(0, -1, -1, 6, 11, DocxEdit.Format.BOLD);
        DocxReader.Block sb2 = DocxReader.read(rs2.toBytes()).blocks.get(0);
        check(boldAt(sb2, 6, 11), "bold on a coloured, sized run reads back bold");
        check(sb2.spans != null && sb2.spans.size() == 3, "the run splits into three spans: " + (sb2.spans == null ? -1 : sb2.spans.size()));
        check(sb2.spans.get(1).format.get(WordFormat.COLOR) != null, "the selected word keeps its colour");

        System.out.println("DocxEditSelectionTest: " + failed + " failed");
        if (failed > 0) System.exit(1);
        System.out.println("DocxEditSelectionTest ok");
    }
}
