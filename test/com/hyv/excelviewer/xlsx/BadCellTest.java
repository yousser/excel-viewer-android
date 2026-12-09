package com.hyv.excelviewer.xlsx;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Paths;
import java.util.LinkedHashMap;
import java.util.Map;
import java.util.zip.ZipEntry;
import java.util.zip.ZipInputStream;
import java.util.zip.ZipOutputStream;

/**
 * Host-JVM checks for a bad cell value: one bad value shows as an error in its own cell and the workbook still opens.
 * Run with test.sh, with the sample workbook as argument.
 */
public final class BadCellTest {
    static int failures = 0, passes = 0;

    static void check(String name, Object expected, Object actual) {
        boolean ok = expected == null ? actual == null : expected.equals(actual);
        if (ok) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": expected [" + expected + "] got [" + actual + "]");
        }
    }

    static Map<String, byte[]> unzip(byte[] data) throws IOException {
        Map<String, byte[]> parts = new LinkedHashMap<>();
        try (ZipInputStream zin = new ZipInputStream(new ByteArrayInputStream(data))) {
            ZipEntry e;
            while ((e = zin.getNextEntry()) != null) {
                ByteArrayOutputStream bo = new ByteArrayOutputStream();
                byte[] buf = new byte[8192];
                int n;
                while ((n = zin.read(buf)) > 0) bo.write(buf, 0, n);
                parts.put(e.getName(), bo.toByteArray());
            }
        }
        return parts;
    }

    static byte[] zip(Map<String, byte[]> parts) throws IOException {
        ByteArrayOutputStream out = new ByteArrayOutputStream();
        try (ZipOutputStream zos = new ZipOutputStream(out)) {
            for (Map.Entry<String, byte[]> p : parts.entrySet()) {
                zos.putNextEntry(new ZipEntry(p.getKey()));
                zos.write(p.getValue());
                zos.closeEntry();
            }
        }
        return out.toByteArray();
    }

    /** A copy of the workbook with one piece of text in the first sheet replaced. */
    static byte[] editSheet(byte[] xlsx, String from, String to) throws IOException {
        Map<String, byte[]> parts = unzip(xlsx);
        String text = new String(parts.get("xl/worksheets/sheet1.xml"), StandardCharsets.UTF_8);
        if (!text.contains(from)) throw new IOException("test text not found in the first sheet");
        parts.put("xl/worksheets/sheet1.xml", text.replace(from, to).getBytes(StandardCharsets.UTF_8));
        return zip(parts);
    }

    public static void main(String[] args) throws Exception {
        byte[] sample = Files.readAllBytes(Paths.get(args[0]));

        // A shared-string index that is not a number: the workbook opens, and only that cell shows the error.
        byte[] badIndex = editSheet(sample, "<c r=\"B1\" t=\"inlineStr\"><is><t>Hello</t></is></c>",
                "<c r=\"B1\" t=\"s\"><v>abc</v></c>");
        Workbook wb = Workbook.load(badIndex);
        check("bad index: workbook still opens", 2, wb.sheets.size());
        Workbook.Cell bad = wb.sheets.get(0).cell(0, 1);
        check("bad index: cell is an error", Workbook.T_ERR, bad.type);
        check("bad index: cell shows #VALUE!", "#VALUE!", wb.displayText(bad));
        check("bad index: text cell beside it kept", Workbook.T_STR, wb.sheets.get(0).cell(0, 0).type);
        check("bad index: number cell kept", 12.5, wb.sheets.get(0).cell(1, 0).num);

        // A number that is not finite (NaN, Infinity, or text too big for a double) shows #NUM! in its own cell only.
        byte[] nan = editSheet(sample, "<c r=\"A2\" t=\"n\"><v>12.5</v></c>", "<c r=\"A2\" t=\"n\"><v>NaN</v></c>");
        Workbook w1 = Workbook.load(nan);
        check("NaN: cell is an error", Workbook.T_ERR, w1.sheets.get(0).cell(1, 0).type);
        check("NaN: shows #NUM!", "#NUM!", w1.displayText(w1.sheets.get(0).cell(1, 0)));
        check("NaN: other number kept", 1234567.0, w1.sheets.get(0).cell(1, 1).num);

        byte[] inf = editSheet(sample, "<c r=\"B2\" t=\"n\"><v>1234567</v></c>", "<c r=\"B2\" t=\"n\"><v>Infinity</v></c>");
        Workbook w2 = Workbook.load(inf);
        check("Infinity: shows #NUM!", "#NUM!", w2.displayText(w2.sheets.get(0).cell(1, 1)));

        byte[] huge = editSheet(sample, "<c r=\"B2\" t=\"n\"><v>1234567</v></c>", "<c r=\"B2\" t=\"n\"><v>1e999</v></c>");
        Workbook w3 = Workbook.load(huge);
        check("overflow number: shows #NUM!", "#NUM!", w3.displayText(w3.sheets.get(0).cell(1, 1)));
        check("overflow number: first cell kept", 12.5, w3.sheets.get(0).cell(1, 0).num);

        System.out.println("bad cell passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }
}
