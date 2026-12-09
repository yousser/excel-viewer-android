package com.hyv.excelviewer;

import org.w3c.dom.Document;
import org.w3c.dom.Element;
import org.w3c.dom.NodeList;

import javax.xml.parsers.DocumentBuilderFactory;
import java.io.File;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.util.ArrayList;
import java.util.List;
import java.util.Set;
import java.util.TreeSet;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

/**
 * Host-JVM test for the Tabler outline icons. Every R.drawable name used in the Java code must have a file in
 * res/drawable/, and every tb_ drawable must be a 24-unit outline: viewport 24, strokes only, no fill.
 * Run with test.sh; the argument is the project folder.
 */
public final class IconsTest {
    static int failures = 0, passes = 0;
    static final String ANDROID_NS = "http://schemas.android.com/apk/res/android";

    static void check(String name, boolean ok, String detail) {
        if (ok) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": " + detail);
        }
    }

    public static void main(String[] args) throws Exception {
        File root = new File(args.length > 0 ? args[0] : ".");
        File drawables = new File(root, "res/drawable");
        File src = new File(root, "src");

        // Every icon name used in code has a drawable file.
        Set<String> used = new TreeSet<>();
        Pattern ref = Pattern.compile("R\\.drawable\\.(\\w+)");
        for (File f : javaFiles(src)) {
            String text = new String(Files.readAllBytes(f.toPath()), StandardCharsets.UTF_8);
            Matcher m = ref.matcher(text);
            while (m.find()) used.add(m.group(1));
        }
        check("code uses icons", used.size() >= 15, "only " + used.size() + " icon names found in code");
        for (String name : used) {
            check("drawable for " + name, new File(drawables, name + ".xml").isFile() || hasPicture(root, name),
                    "missing res/drawable/" + name + ".xml or a drawable-*/" + name + ".png");
        }

        // Every tb_ drawable is a Tabler outline: viewport 24, stroke 2 with round caps and joins, no fill.
        List<File> icons = new ArrayList<>();
        File[] all = drawables.listFiles();
        if (all != null) for (File f : all) if (f.getName().startsWith("tb_") && f.getName().endsWith(".xml")) icons.add(f);
        check("icon drawables present", icons.size() >= 15, "only " + icons.size() + " tb_ drawables");
        for (File f : icons) {
            String n = f.getName();
            check(n + " is used in code", used.contains(n.replace(".xml", "")), "no code uses it");
            Element root2 = parse(f);
            check(n + " root is vector", "vector".equals(root2.getTagName()), "root is " + root2.getTagName());
            check(n + " viewport 24", "24".equals(root2.getAttributeNS(ANDROID_NS, "viewportWidth"))
                    && "24".equals(root2.getAttributeNS(ANDROID_NS, "viewportHeight")), "viewport is not 24 x 24");
            check(n + " no root fill", !root2.hasAttributeNS(ANDROID_NS, "fillColor"), "root has a fill");
            NodeList paths = root2.getElementsByTagName("path");
            check(n + " has paths", paths.getLength() > 0, "no path");
            for (int i = 0; i < paths.getLength(); i++) {
                Element p = (Element) paths.item(i);
                String fill = p.getAttributeNS(ANDROID_NS, "fillColor");
                check(n + " path " + i + " has no fill", fill.isEmpty() || "#00000000".equals(fill), "fill " + fill);
                check(n + " path " + i + " stroke 2", "2".equals(p.getAttributeNS(ANDROID_NS, "strokeWidth")), "strokeWidth not 2");
                check(n + " path " + i + " stroke colour", !p.getAttributeNS(ANDROID_NS, "strokeColor").isEmpty(), "no strokeColor");
                check(n + " path " + i + " round caps", "round".equals(p.getAttributeNS(ANDROID_NS, "strokeLineCap")), "cap not round");
                check(n + " path " + i + " round joins", "round".equals(p.getAttributeNS(ANDROID_NS, "strokeLineJoin")), "join not round");
                check(n + " path " + i + " has data", !p.getAttributeNS(ANDROID_NS, "pathData").isEmpty(), "empty pathData");
            }
        }

        // The licence notice for the icons ships with the source.
        File notice = new File(root, "NOTICE");
        String noticeText = notice.isFile() ? new String(Files.readAllBytes(notice.toPath()), StandardCharsets.UTF_8) : "";
        check("NOTICE names Tabler Icons", noticeText.contains("Tabler Icons"), "NOTICE missing or not about Tabler");
        check("NOTICE has MIT licence text", noticeText.contains("MIT License"), "NOTICE has no MIT licence text");

        System.out.println("icons passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }

    // A picture icon (PNG) is kept in one of the density folders, such as res/drawable-xhdpi/name.png.
    static boolean hasPicture(File root, String name) {
        File[] dirs = new File(root, "res").listFiles();
        if (dirs == null) return false;
        for (File d : dirs) {
            if (d.getName().startsWith("drawable-") && new File(d, name + ".png").isFile()) return true;
        }
        return false;
    }

    static Element parse(File f) throws Exception {
        DocumentBuilderFactory dbf = DocumentBuilderFactory.newInstance();
        dbf.setNamespaceAware(true);
        Document doc = dbf.newDocumentBuilder().parse(f);
        return doc.getDocumentElement();
    }

    static List<File> javaFiles(File dir) {
        List<File> out = new ArrayList<>();
        File[] kids = dir.listFiles();
        if (kids == null) return out;
        for (File k : kids) {
            if (k.isDirectory()) out.addAll(javaFiles(k));
            else if (k.getName().endsWith(".java")) out.add(k);
        }
        return out;
    }
}
