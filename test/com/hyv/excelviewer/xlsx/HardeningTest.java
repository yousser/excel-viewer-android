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

import javax.xml.parsers.DocumentBuilderFactory;

import org.w3c.dom.Element;

/**
 * Host-JVM tests for the file checks: DTD refusal, size limits, part paths, hidden sheets, phonetic text,
 * the room in the look keys, and the replace pattern. Run with test.sh, with the sample workbook as argument.
 */
public final class HardeningTest {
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

    /** A copy of the workbook with every "from" in one part replaced by "to". */
    static byte[] editPart(byte[] xlsx, String part, String from, String to) throws IOException {
        Map<String, byte[]> parts = unzip(xlsx);
        String text = new String(parts.get(part), StandardCharsets.UTF_8);
        if (!text.contains(from)) throw new IOException("test text not found in " + part);
        parts.put(part, text.replace(from, to).getBytes(StandardCharsets.UTF_8));
        return zip(parts);
    }

    static boolean refuses(byte[] data, int partLimit, long totalLimit) {
        try {
            Workbook.load(data, partLimit, totalLimit);
            return false;
        } catch (IOException e) {
            return true;
        }
    }

    public static void main(String[] args) throws Exception {
        byte[] sample = Files.readAllBytes(Paths.get(args[0]));
        Workbook base = Workbook.load(sample);
        check("sample loads with two sheets", 2, base.sheets.size());

        // Sheet targets: relative ones are read from xl/, absolute ones from the root, and dots are resolved.
        check("relative target", "xl/worksheets/sheet1.xml", Workbook.partPath("worksheets/sheet1.xml"));
        check("dot in target", "xl/worksheets/sheet1.xml", Workbook.partPath("./worksheets/sheet1.xml"));
        check("parent step in target", "xl/worksheets/sheet1.xml", Workbook.partPath("../xl/worksheets/sheet1.xml"));
        check("absolute target", "xl/worksheets/sheet1.xml", Workbook.partPath("/xl/worksheets/sheet1.xml"));

        // A DTD is refused, so no entity can be expanded.
        byte[] withDtd = editPart(sample, "xl/workbook.xml", "<workbook ",
                "<!DOCTYPE workbook [<!ENTITY e \"x\">]><workbook ");
        check("doctype refused", true, refuses(withDtd, Workbook.MAX_PART_BYTES, Workbook.MAX_TOTAL_BYTES));

        // Size limits: one big part, or a file that is too big in total, is refused.
        check("part over its limit refused", true, refuses(sample, 1000, Workbook.MAX_TOTAL_BYTES));
        check("file over its total limit refused", true, refuses(sample, Workbook.MAX_PART_BYTES, 1000));
        check("normal file within limits", 2,
                Workbook.load(sample, Workbook.MAX_PART_BYTES, Workbook.MAX_TOTAL_BYTES).sheets.size());

        // Hidden sheets: a hidden first sheet is not listed while a visible one exists; all hidden stays listed.
        byte[] firstHidden = editPart(sample, "xl/workbook.xml", "state=\"visible\" r:id=\"rId1\"",
                "state=\"hidden\" r:id=\"rId1\"");
        Workbook one = Workbook.load(firstHidden);
        check("hidden sheet not listed", 1, one.sheets.size());
        check("visible sheet kept", "Sheet2", one.sheets.get(0).name);
        byte[] allHidden = editPart(sample, "xl/workbook.xml", "state=\"visible\"", "state=\"hidden\"");
        check("all hidden sheets stay", 2, Workbook.load(allHidden).sheets.size());

        // Phonetic hints are left out of the text; runs and plain text stay.
        String si = "<si><r><t>Hi </t></r><rPh sb=\"0\" eb=\"1\"><t>XX</t></rPh><t>there</t></si>";
        Element el = DocumentBuilderFactory.newInstance().newDocumentBuilder()
                .parse(new ByteArrayInputStream(si.getBytes(StandardCharsets.UTF_8))).getDocumentElement();
        check("phonetic hints left out", "Hi there", Workbook.textOf(el));

        // The look key has room for every row Excel has, so a row of one sheet never meets another sheet.
        check("last row of sheet 0 apart from sheet 1",
                true, ScreenLooks.key(0, 1048575, 16383) != ScreenLooks.key(1, 0, 0));
        check("row 2^18 of sheet 0 apart from sheet 1",
                true, ScreenLooks.key(0, 262144, 0) != ScreenLooks.key(1, 0, 0));

        // The pattern built once gives the same text as the one built for each call.
        check("replace text with one pattern", "q q", CellReplace.replaceText("zz zz", "zz", "q"));
        check("replace with a pattern built once", "q q",
                CellReplace.replaceWith("zz zz", CellReplace.patternFor("zz"), "q"));
        check("no match leaves text as it is", "hello",
                CellReplace.replaceWith("hello", CellReplace.patternFor("zz"), "q"));

        System.out.println("hardening passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }
}
