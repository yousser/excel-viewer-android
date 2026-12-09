package com.hyv.excelviewer;

import org.w3c.dom.Element;
import org.w3c.dom.NodeList;

import javax.xml.parsers.DocumentBuilderFactory;
import java.io.File;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.util.ArrayList;
import java.util.List;

/**
 * Host-JVM check of the file types the app opens. Only xlsx and docx are supported; the old binary Word
 * format (doc, application/msword) must be absent from the manifest, the in-app open picker and the file kind.
 * docx and xlsx must be present in the share (SEND) and open-with (VIEW) filters of the manifest and in the picker.
 * Usage: OfficeFormatsTest [project folder], default ".". Run with test.sh.
 */
public final class OfficeFormatsTest {
    static int failures = 0, passes = 0;
    static final String ANDROID_NS = "http://schemas.android.com/apk/res/android";
    static final String XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
    static final String DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
    static final String DOC = "application/msword";

    static void check(String name, boolean ok, String detail) {
        if (ok) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": " + detail);
        }
    }

    /** Pattern text with its escaping backslashes removed, so ".*\\.doc" reads as ".*.doc". */
    static String plain(String pattern) {
        return pattern == null ? "" : pattern.replace("\\", "");
    }

    public static void main(String[] args) throws Exception {
        File root = new File(args.length > 0 ? args[0] : ".");
        File manifest = new File(root, "AndroidManifest.xml");
        String xml = new String(Files.readAllBytes(manifest.toPath()), StandardCharsets.UTF_8);

        // The old Word format is not in the manifest in any form.
        check("manifest has no msword type", !xml.contains(DOC), "found " + DOC);
        check("manifest has no doc ending", !xml.contains(".doc\""), "a .doc pattern is declared");

        DocumentBuilderFactory f = DocumentBuilderFactory.newInstance();
        f.setNamespaceAware(true);
        org.w3c.dom.Document doc = f.newDocumentBuilder().parse(manifest);
        NodeList filters = doc.getElementsByTagName("intent-filter");
        List<String> sendTypes = new ArrayList<>(), viewTypes = new ArrayList<>(), patterns = new ArrayList<>();
        for (int i = 0; i < filters.getLength(); i++) {
            Element filter = (Element) filters.item(i);
            NodeList actions = filter.getElementsByTagName("action");
            String action = actions.getLength() == 0 ? "" : ((Element) actions.item(0)).getAttributeNS(ANDROID_NS, "name");
            NodeList data = filter.getElementsByTagName("data");
            for (int j = 0; j < data.getLength(); j++) {
                Element d = (Element) data.item(j);
                String mime = d.getAttributeNS(ANDROID_NS, "mimeType");
                String path = d.getAttributeNS(ANDROID_NS, "pathPattern");
                if (!path.isEmpty()) patterns.add(path);
                if (action.endsWith("SEND") && !mime.isEmpty()) sendTypes.add(mime);
                if (action.endsWith("VIEW") && !mime.isEmpty()) viewTypes.add(mime);
            }
        }
        check("share accepts xlsx", sendTypes.contains(XLSX), "SEND types " + sendTypes);
        check("share accepts docx", sendTypes.contains(DOCX), "SEND types " + sendTypes);
        check("open with accepts xlsx", viewTypes.contains(XLSX), "VIEW types " + viewTypes);
        check("open with accepts docx", viewTypes.contains(DOCX), "VIEW types " + viewTypes);
        check("share has no doc type", !sendTypes.contains(DOC), "SEND types " + sendTypes);
        check("open with has no doc type", !viewTypes.contains(DOC), "VIEW types " + viewTypes);
        boolean docxPattern = false, docPattern = false;
        for (String p : patterns) {
            String q = plain(p);
            if (q.endsWith(".docx")) docxPattern = true;
            if (q.endsWith(".doc")) docPattern = true;
        }
        check("file name ending docx is accepted", docxPattern, "no docx pathPattern");
        check("file name ending doc is not accepted", !docPattern, "a doc pathPattern is declared");

        // The in-app open picker offers xlsx and docx only.
        String main = new String(Files.readAllBytes(new File(root, "src/com/hyv/excelviewer/MainActivity.java").toPath()), StandardCharsets.UTF_8);
        check("picker lists xlsx and docx", main.contains("new String[]{XLSX_MIME, DOCX_MIME}"), "picker list not found");
        check("picker has no doc type", !main.contains(DOC) && !main.contains("DOC_MIME"), "a doc type is in the source");
        check("docx MIME constant", main.contains("DOCX_MIME = \"" + DOCX + "\""), "docx constant differs");
        check("xlsx MIME constant", main.contains("XLSX_MIME = \"" + XLSX + "\""), "xlsx constant differs");
        check("no doc ending check in the activity", !main.contains(".doc\")"), "an endsWith(.doc) check is left");

        // The file kind: docx is Word, an old doc name is not.
        check("docx kind is word", FileKind.of("letter.docx") == FileKind.WORD, "not word");
        check("xlsx kind is excel", FileKind.of("budget.xlsx") == FileKind.EXCEL, "not excel");
        check("doc kind is not word", FileKind.of("letter.doc") != FileKind.WORD, "doc counted as word");

        System.out.println("office formats passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }
}
