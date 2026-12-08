package com.hyv.excelviewer.xlsx;

import java.io.File;
import java.nio.file.Files;

/**
 * Host-JVM test for date cells. A cell typed as a date in the sheet XML (type d, ISO text) reads as the same
 * serial number as the numeric cell, and shows in the cell's own format. Run with test.sh; the argument is the
 * test-data/standard folder.
 */
public final class DateCellsTest {
    static int failures = 0, passes = 0;

    static void check(String name, Object expected, Object actual) {
        boolean ok = expected == null ? actual == null : expected.equals(actual);
        if (ok) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": expected [" + expected + "] got [" + actual + "]");
        }
    }

    static Workbook open(File dir, String name) throws Exception {
        return Workbook.load(Files.readAllBytes(new File(dir, name).toPath()));
    }

    public static void main(String[] args) throws Exception {
        File dir = new File(args.length > 0 ? args[0] : "test-data/standard");

        // The ISO text becomes the same serial numbers as the numeric dates file.
        Workbook iso = open(dir, "dates_iso.xlsx");
        Workbook.Sheet sh = iso.sheets.get(0);
        Workbook.Cell a1 = sh.cell(0, 0), b1 = sh.cell(0, 1), c1 = sh.cell(0, 2);
        check("A1 is a number", Workbook.T_NUM, a1.type);
        check("A1 serial", 46363.0, a1.num);
        check("A1 shows in its format", "07/12/2026", iso.displayText(a1));
        check("B1 serial (1999-01-31 is 36191)", 36191.0, b1.num);
        check("B1 shows in its format", "1999-01-31", iso.displayText(b1));
        check("C1 serial with time", 45351.5, c1.num);
        check("C1 shows date and time", "29/02/2024 12:00", iso.displayText(c1));
        check("edit text is the shown date", "07/12/2026", iso.editText(a1));

        // The same dates from the numeric file show the same text.
        Workbook num = open(dir, "dates.xlsx");
        check("numeric file shows the same A1", iso.displayText(a1), num.displayText(num.sheets.get(0).cell(0, 0)));
        check("numeric file shows the same C1", iso.displayText(c1), num.displayText(num.sheets.get(0).cell(0, 2)));

        // Serial arithmetic for the two systems and for text that is not a date.
        check("1900-03-01 is 61", 61.0, Workbook.isoSerial("1900-03-01", false));
        check("1904 system starts at 0", 0.0, Workbook.isoSerial("1904-01-01", true));
        check("1904 system next day is 1", 1.0, Workbook.isoSerial("1904-01-02", true));
        check("time of day is a fraction", 0.5, Workbook.isoSerial("2000-01-01T12:00:00", false) - 36526.0);
        check("text is not a date", null, Workbook.isoSerial("ليس تاريخا", false));
        check("month 13 is not a date", null, Workbook.isoSerial("2026-13-01", false));

        System.out.println("date cells passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }
}
