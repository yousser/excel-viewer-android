package com.hyv.excelviewer;

/** Host-JVM checks for the file kind shown on each start-screen row. Run with test.sh. */
public final class FileKindTest {
    static int failures = 0, passes = 0;

    static void check(String name, Object expected, Object actual) {
        boolean ok = expected == null ? actual == null : expected.equals(actual);
        if (ok) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": expected [" + expected + "] got [" + actual + "]");
        }
    }

    public static void main(String[] args) {
        // Word: both endings, any case.
        // The old binary Word format (.doc) is not supported: it has no known ending here.
        check("doc is not word", FileKind.EXCEL, FileKind.of("letter.doc"));
        check("docx is word", FileKind.WORD, FileKind.of("طلب رخصة التغيب.docx"));
        check("docx upper case", FileKind.WORD, FileKind.of("REPORT.DOCX"));

        // PowerPoint: both endings.
        check("ppt is powerpoint", FileKind.POWERPOINT, FileKind.of("deck.ppt"));
        check("pptx is powerpoint", FileKind.POWERPOINT, FileKind.of("Presentation.pptx"));

        // Excel: the endings this app opens, and a name with no known ending.
        check("xlsx is excel", FileKind.EXCEL, FileKind.of("Budget.xlsx"));
        check("xlsx with spaces", FileKind.EXCEL, FileKind.of("  sheet .XLSX "));
        check("no ending is excel", FileKind.EXCEL, FileKind.of("export_notes"));
        check("null is excel", FileKind.EXCEL, FileKind.of(null));

        // A word in the middle of the name does not make it another kind.
        check("doc in name is excel", FileKind.EXCEL, FileKind.of("doc.xlsx"));
        check("docs folder name", FileKind.EXCEL, FileKind.of("docx-notes.xlsx"));

        // Descriptions for the screen reader.
        check("word description", "ملف وورد", FileKind.WORD.description());
        check("excel description", "ملف إكسل", FileKind.EXCEL.description());
        check("powerpoint description", "ملف باوربوينت", FileKind.POWERPOINT.description());

        System.out.println("file kind passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }
}
