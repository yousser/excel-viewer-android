package com.hyv.excelviewer;

import java.awt.image.BufferedImage;
import java.io.File;

import javax.imageio.ImageIO;

/**
 * Host-JVM checks for the picture chosen for each start-screen row, and for the picture files themselves:
 * each density has the expected size, has an alpha channel, and is transparent at the corners.
 * Run with test.sh; the argument is the project folder.
 */
public final class TypeIconTest {
    static int failures = 0, passes = 0;

    static void check(String name, Object expected, Object actual) {
        boolean ok = expected == null ? actual == null : expected.equals(actual);
        if (ok) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": expected [" + expected + "] got [" + actual + "]");
        }
    }

    static void checkTrue(String name, boolean ok, String detail) {
        if (ok) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": " + detail);
        }
    }

    public static void main(String[] args) throws Exception {
        // Excel picture for xlsx, Word picture for docx, any case and spaces around the name.
        check("xlsx is Excel picture", TypeIcon.Pick.EXCEL_PICTURE, TypeIcon.of("Budget.xlsx"));
        check("xlsx upper case", TypeIcon.Pick.EXCEL_PICTURE, TypeIcon.of("  SHEET .XLSX "));
        check("docx is Word picture", TypeIcon.Pick.WORD_PICTURE, TypeIcon.of("طلب رخصة التغيب.docx"));
        check("docx upper case", TypeIcon.Pick.WORD_PICTURE, TypeIcon.of("REPORT.DOCX"));

        // Anything else keeps the old look: old Word, presentations, no ending, a name that only contains the ending.
        check("doc keeps old look", TypeIcon.Pick.OLD_LOOK, TypeIcon.of("letter.doc"));
        check("pptx keeps old look", TypeIcon.Pick.OLD_LOOK, TypeIcon.of("Presentation.pptx"));
        check("ppt keeps old look", TypeIcon.Pick.OLD_LOOK, TypeIcon.of("deck.ppt"));
        check("no ending keeps old look", TypeIcon.Pick.OLD_LOOK, TypeIcon.of("export_notes"));
        check("ending inside name", TypeIcon.Pick.OLD_LOOK, TypeIcon.of("report.xlsx.pdf"));
        check("xlsx word in name only", TypeIcon.Pick.OLD_LOOK, TypeIcon.of("xlsx"));
        check("empty name keeps old look", TypeIcon.Pick.OLD_LOOK, TypeIcon.of(""));
        check("null keeps old look", TypeIcon.Pick.OLD_LOOK, TypeIcon.of(null));
        check("docs folder name", TypeIcon.Pick.EXCEL_PICTURE, TypeIcon.of("docx-notes.xlsx"));

        // The picture files: sizes per density, an alpha channel, and transparent corners.
        File root = new File(args.length > 0 ? args[0] : ".");
        String[][] densities = {{"mdpi", "48"}, {"hdpi", "72"}, {"xhdpi", "96"}, {"xxhdpi", "144"}};
        String[] names = {"ic_type_excel", "ic_type_word", "ic_type_presentation"};
        for (String[] d : densities) {
            int px = Integer.parseInt(d[1]);
            for (String n : names) {
                File f = new File(root, "res/drawable-" + d[0] + "/" + n + ".png");
                checkTrue(n + " in " + d[0] + " exists", f.isFile(), "missing " + f.getPath());
                if (!f.isFile()) continue;
                BufferedImage img = ImageIO.read(f);
                checkTrue(n + " in " + d[0] + " readable", img != null, "not a PNG image");
                if (img == null) continue;
                check(n + " in " + d[0] + " width", px, img.getWidth());
                check(n + " in " + d[0] + " height", px, img.getHeight());
                checkTrue(n + " in " + d[0] + " has alpha", img.getColorModel().hasAlpha(), "no alpha channel");
                int last = px - 1;
                int[] corners = {img.getRGB(0, 0), img.getRGB(last, 0), img.getRGB(0, last), img.getRGB(last, last)};
                for (int c : corners) {
                    checkTrue(n + " in " + d[0] + " transparent corner", (c >>> 24) == 0,
                            "corner alpha " + (c >>> 24));
                }
                checkTrue(n + " in " + d[0] + " solid centre", (img.getRGB(px / 2, px / 2) >>> 24) == 255,
                        "centre is not opaque");
            }
        }

        System.out.println("type icon passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }
}
