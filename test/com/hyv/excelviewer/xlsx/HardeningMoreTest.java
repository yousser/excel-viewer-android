package com.hyv.excelviewer.xlsx;

import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Paths;
import java.util.Map;
import java.util.zip.ZipEntry;
import java.util.zip.ZipOutputStream;

/**
 * Host-JVM tests for the second round of file checks: the part count, DTDs saved in UTF-16, the style count,
 * and cell references outside Excel's grid. Run with test.sh, with the sample workbook as argument.
 */
public final class HardeningMoreTest {
    static int failures = 0, passes = 0;

    static void check(String name, Object expected, Object actual) {
        boolean ok = expected == null ? actual == null : expected.equals(actual);
        if (ok) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": expected [" + expected + "] got [" + actual + "]");
        }
    }

    /** A copy of the workbook with one part replaced by the given bytes. */
    static byte[] withPart(byte[] xlsx, String part, byte[] content) throws IOException {
        Map<String, byte[]> parts = HardeningTest.unzip(xlsx);
        parts.put(part, content);
        return HardeningTest.zip(parts);
    }

    /** A copy of the workbook where one part is replaced by text in the given encoding. */
    static byte[] withText(byte[] xlsx, String part, String text, java.nio.charset.Charset cs) throws IOException {
        return withPart(xlsx, part, text.getBytes(cs));
    }

    static String partText(byte[] xlsx, String part) throws IOException {
        return new String(HardeningTest.unzip(xlsx).get(part), StandardCharsets.UTF_8);
    }

    static boolean loads(byte[] data) {
        try {
            Workbook.load(data);
            return true;
        } catch (IOException e) {
            return false;
        }
    }

    public static void main(String[] args) throws Exception {
        byte[] sample = Files.readAllBytes(Paths.get(args[0]));
        check("sample loads", true, loads(sample));

        // A zip with more parts than any workbook has is refused, however small the parts are.
        Map<String, byte[]> many = HardeningTest.unzip(sample);
        ByteArrayOutputStream out = new ByteArrayOutputStream();
        try (ZipOutputStream zos = new ZipOutputStream(out)) {
            for (Map.Entry<String, byte[]> p : many.entrySet()) {
                zos.putNextEntry(new ZipEntry(p.getKey()));
                zos.write(p.getValue());
                zos.closeEntry();
            }
            for (int i = 0; i < Workbook.MAX_PARTS; i++) {
                zos.putNextEntry(new ZipEntry("extra/" + i + ".txt"));
                zos.closeEntry();
            }
        }
        check("too many parts refused", true, !loads(out.toByteArray()));

        // A DTD saved in UTF-16 is refused, because the check reads the part in that encoding too.
        String dtd = "<!DOCTYPE workbook [<!ENTITY e \"x\">]>";
        String wb = partText(sample, "xl/workbook.xml");
        check("workbook.xml is plain text", true, wb.contains("<workbook "));
        byte[] utf16Dtd = withText(sample, "xl/workbook.xml", wb.replace("<workbook ", dtd + "<workbook "),
                StandardCharsets.UTF_16LE);
        check("UTF-16LE doctype refused", false, loads(utf16Dtd));
        byte[] utf16BeDtd = withText(sample, "xl/workbook.xml", wb.replace("<workbook ", dtd + "<workbook "),
                StandardCharsets.UTF_16BE);
        check("UTF-16BE doctype refused", false, loads(utf16BeDtd));
        byte[] utf16Entity = withText(sample, "xl/workbook.xml",
                wb.replace("<workbook ", "<!ENTITY e \"x\"><workbook "), StandardCharsets.UTF_16LE);
        check("UTF-16 entity refused", false, loads(utf16Entity));

        // A styles part with more cell formats than Excel allows is refused.
        String styles = partText(sample, "xl/styles.xml");
        int at = styles.indexOf("<cellXfs");
        check("styles has cellXfs", true, at >= 0);
        int close = styles.indexOf('>', at);
        StringBuilder xfs = new StringBuilder();
        for (int i = 0; i <= Workbook.MAX_XFS; i++) xfs.append("<xf/>");
        String bigStyles = styles.substring(0, close + 1) + xfs + styles.substring(close + 1);
        check("too many cell formats refused", false,
                loads(withText(sample, "xl/styles.xml", bigStyles, StandardCharsets.UTF_8)));

        // Cell references outside Excel's grid give no cell, and a row past the last row is skipped.
        check("column past the last refused", null, Workbook.refToRowCol("XFE1"));
        check("last column kept", "0,16383", rc(Workbook.refToRowCol("XFD1")));
        check("row past the last refused", null, Workbook.refToRowCol("A1048577"));
        check("last row kept", "1048575,0", rc(Workbook.refToRowCol("A1048576")));
        check("row number too long refused", null, Workbook.refToRowCol("A99999999999999999999"));
        check("column letters too long refused", null, Workbook.refToRowCol("ZZZZZZZZZZZZZZZZZZZZZZ1"));
        check("row zero refused", null, Workbook.refToRowCol("A0"));

        String sheet = partText(sample, "xl/worksheets/sheet1.xml");
        String extra = "<row r=\"99999999\"><c r=\"A1\"><v>1</v></c></row>"
                + "<row r=\"2\"><c r=\"XFE2\"><v>5</v></c><c r=\"A3\"><v>7</v></c></row></sheetData>";
        byte[] odd = withText(sample, "xl/worksheets/sheet1.xml", sheet.replace("</sheetData>", extra),
                StandardCharsets.UTF_8);
        Workbook w = Workbook.load(odd);
        check("odd references load", 2, w.sheets.size());
        // Keys pack the column into 14 bits, so a column past the grid would alias the next row: none may be stored.
        boolean outside = false;
        for (Workbook.Cell c : w.sheets.get(0).cells.values()) {
            if (c.col >= 16384 || c.row >= 1048576) outside = true;
        }
        check("no cell outside the grid stored", false, outside);
        check("cell in a row past the last row skipped", null, w.sheets.get(0).cell(99999998, 0));

        System.out.println("HardeningMoreTest: " + passes + " passed, " + failures + " failed");
        if (failures > 0) System.exit(1);
    }

    static String rc(int[] rc) {
        return rc == null ? null : rc[0] + "," + rc[1];
    }
}
