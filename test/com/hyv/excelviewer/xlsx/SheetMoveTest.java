package com.hyv.excelviewer.xlsx;

import java.io.ByteArrayOutputStream;
import java.nio.charset.StandardCharsets;
import java.util.zip.ZipEntry;
import java.util.zip.ZipOutputStream;

/** Host-JVM tests for inserting and deleting rows, columns and cells on the working copy. Run with test.sh. */
public final class SheetMoveTest {
    static int failures = 0, passes = 0;

    static void check(String name, Object expected, Object actual) {
        boolean ok = expected == null ? actual == null : expected.equals(actual);
        if (ok) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": expected [" + expected + "] got [" + actual + "]");
        }
    }

    static final String NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    /** A small workbook with one sheet named Data, holding the given worksheet body. */
    static Workbook build(String sheetBody) throws Exception {
        ByteArrayOutputStream bo = new ByteArrayOutputStream();
        try (ZipOutputStream z = new ZipOutputStream(bo)) {
            put(z, "xl/workbook.xml", "<workbook xmlns=\"" + NS + "\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
                    + "<sheets><sheet name=\"Data\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>");
            put(z, "xl/_rels/workbook.xml.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
                    + "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>"
                    + "</Relationships>");
            put(z, "xl/worksheets/sheet1.xml", "<worksheet xmlns=\"" + NS + "\">" + sheetBody + "</worksheet>");
        }
        return Workbook.load(bo.toByteArray());
    }

    static void put(ZipOutputStream z, String name, String body) throws Exception {
        z.putNextEntry(new ZipEntry(name));
        z.write(body.getBytes(StandardCharsets.UTF_8));
        z.closeEntry();
    }

    /** Sheet with merges and row heights: rows 1 to 4, a merge A4:B4 and a column C width. */
    static final String MERGED = "<dimension ref=\"A1:C4\"/><cols><col min=\"2\" max=\"3\" width=\"20\" customWidth=\"1\"/></cols><sheetData>"
            + "<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t>a</t></is></c><c r=\"C1\" t=\"inlineStr\"><is><t>c</t></is></c></row>"
            + "<row r=\"2\" ht=\"30\" customHeight=\"1\"><c r=\"A2\"><v>2</v></c><c r=\"B2\"><v>5</v></c></row>"
            + "<row r=\"3\"><c r=\"A3\"><v>3</v></c></row>"
            + "<row r=\"4\"><c r=\"B4\" t=\"inlineStr\"><is><t>b4</t></is></c></row>"
            + "</sheetData><mergeCells count=\"1\"><mergeCell ref=\"A4:B4\"/></mergeCells>";

    /** Sheet with no merges: values in A1 to C2 and a styled cell at A3. */
    static final String PLAIN = "<dimension ref=\"A1:C3\"/><sheetData>"
            + "<row r=\"1\"><c r=\"A1\"><v>1</v></c><c r=\"B1\"><v>10</v></c></row>"
            + "<row r=\"2\"><c r=\"A2\"><v>2</v></c><c r=\"B2\"><v>20</v></c><c r=\"C2\"><v>30</v></c></row>"
            + "<row r=\"3\"><c r=\"A3\" s=\"1\"><v>3</v></c></row>"
            + "</sheetData>";

    static double num(Workbook.Sheet sh, int r, int c) {
        Workbook.Cell cell = sh.cell(r, c);
        return cell == null ? -1 : cell.num;
    }

    static boolean empty(Workbook.Sheet sh, int r, int c) {
        return sh.cell(r, c) == null;
    }

    public static void main(String[] args) throws Exception {
        // Row insert pushes rows down with their heights and their merge.
        Workbook wb = build(MERGED);
        Workbook.Sheet sh = wb.sheets.get(0);
        check("row insert works", null, SheetMove.move(wb, sh, SheetMove.ROWS_INSERT, 1, 1, 0, SheetMove.MAX_COLS - 1));
        check("row insert: A2 moved to A3", 2.0, num(sh, 2, 0));
        check("row insert: old A3 now row 4", 3.0, num(sh, 3, 0));
        check("row insert: gap is empty", true, empty(sh, 1, 0));
        check("row insert: height moved", 30.0, sh.rowHeights.get(2));
        check("row insert: merge moved", 1, sh.merges.size());
        check("row insert: merge row", 4, sh.merges.get(0)[0]);
        check("row insert: column width kept", 20.0, sh.colWidths.get(1));
        Workbook back = Workbook.load(wb.toBytes());
        Workbook.Sheet sb = back.sheets.get(0);
        check("row insert survives save: value", 2.0, num(sb, 2, 0));
        check("row insert survives save: merge", 4, sb.merges.get(0)[0]);

        // Row delete removes the row and its merge when the merge is inside it.
        wb = build(MERGED);
        sh = wb.sheets.get(0);
        check("row delete of merged row works", null, SheetMove.move(wb, sh, SheetMove.ROWS_DELETE, 3, 3, 0, SheetMove.MAX_COLS - 1));
        check("row delete: merge dropped", 0, sh.merges.size());
        check("row delete: cell in row gone", true, empty(sh, 3, 1));
        check("row delete: row above kept", 3.0, num(sh, 2, 0));

        // A merge that is cut by a row delete is refused and nothing changes.
        wb = build("<dimension ref=\"A1:B3\"/><sheetData><row r=\"2\"><c r=\"A2\"><v>1</v></c></row><row r=\"3\"><c r=\"A3\"><v>2</v></c></row></sheetData>"
                + "<mergeCells count=\"1\"><mergeCell ref=\"A2:B3\"/></mergeCells>");
        sh = wb.sheets.get(0);
        String before = sh.xml;
        check("row delete cutting a merge refused", SheetMove.MERGED_ROWS, SheetMove.move(wb, sh, SheetMove.ROWS_DELETE, 2, 2, 0, SheetMove.MAX_COLS - 1));
        check("refused row delete changes nothing", before, sh.xml);
        check("refused row delete keeps value", 1.0, num(sh, 1, 0));

        // Column delete of a column that holds no merge, and the width moves with the columns after it.
        wb = build(MERGED);
        sh = wb.sheets.get(0);
        check("column delete works", null, SheetMove.move(wb, sh, SheetMove.COLS_DELETE, 0, SheetMove.MAX_ROWS - 1, 2, 2));
        check("column delete: C1 gone", true, empty(sh, 0, 2));
        check("column delete: B2 kept", 5.0, num(sh, 1, 1));
        check("column delete: width kept on B", 20.0, sh.colWidths.get(1));
        check("column delete: no width after", null, sh.colWidths.get(2));
        check("column delete: no column past end", null, sh.colWidths.get(3));

        // Column delete that cuts the merge A4:B4 is refused.
        wb = build(MERGED);
        sh = wb.sheets.get(0);
        check("column delete cutting a merge refused", SheetMove.MERGED_COLS, SheetMove.move(wb, sh, SheetMove.COLS_DELETE, 0, SheetMove.MAX_ROWS - 1, 1, 1));

        // Column insert moves the values right and keeps the merge.
        wb = build(PLAIN);
        sh = wb.sheets.get(0);
        check("column insert works", null, SheetMove.move(wb, sh, SheetMove.COLS_INSERT, 0, SheetMove.MAX_ROWS - 1, 0, 0));
        check("column insert: A1 now B1", 1.0, num(sh, 0, 1));
        check("column insert: C2 now D2", 30.0, num(sh, 1, 3));
        check("column insert: A is empty", true, empty(sh, 0, 0));

        // Cell insert pushes the cells below down, in the columns of the block only.
        wb = build(PLAIN);
        sh = wb.sheets.get(0);
        check("insert cells down works", null, SheetMove.move(wb, sh, SheetMove.MOVE_DOWN, 1, 1, 1, 1));
        check("insert cells down: B2 moved to B3", 20.0, num(sh, 2, 1));
        check("insert cells down: gap empty", true, empty(sh, 1, 1));
        check("insert cells down: A2 stays", 2.0, num(sh, 1, 0));
        check("insert cells down: C2 stays", 30.0, num(sh, 1, 2));

        // Cell insert to the right, on the row of the block only.
        wb = build(PLAIN);
        sh = wb.sheets.get(0);
        check("insert cells right works", null, SheetMove.move(wb, sh, SheetMove.MOVE_RIGHT, 1, 1, 0, 1));
        check("insert cells right: A2 moved to C2", 2.0, num(sh, 1, 2));
        check("insert cells right: C2 moved to E2", 30.0, num(sh, 1, 4));
        check("insert cells right: row 1 stays", 1.0, num(sh, 0, 0));

        // Cell delete pulls the cells below up.
        wb = build(PLAIN);
        sh = wb.sheets.get(0);
        check("delete cells up works", null, SheetMove.move(wb, sh, SheetMove.MOVE_UP, 1, 1, 0, 0));
        check("delete cells up: A3 moved up into A2", 3.0, num(sh, 1, 0));
        check("delete cells up: A3 is now empty", true, empty(sh, 2, 0));
        check("delete cells up: style kept", 1, sh.cell(1, 0).styleIdx);
        check("delete cells up: B2 stays", 20.0, num(sh, 1, 1));

        // Cell delete pulls the cells to the right to the left, on the row of the block only.
        wb = build(PLAIN);
        sh = wb.sheets.get(0);
        check("delete cells left works", null, SheetMove.move(wb, sh, SheetMove.MOVE_LEFT, 0, 0, 1, 1));
        check("delete cells left: B1 gone", true, empty(sh, 0, 1));
        check("delete cells left: A1 stays", 1.0, num(sh, 0, 0));
        check("delete cells left: row 2 stays", 30.0, num(sh, 1, 2));

        // Row delete removes the row and moves the rows under it up.
        wb = build(PLAIN);
        sh = wb.sheets.get(0);
        check("row delete works", null, SheetMove.move(wb, sh, SheetMove.ROWS_DELETE, 1, 1, 0, SheetMove.MAX_COLS - 1));
        check("row delete: row 3 now row 2", 3.0, num(sh, 1, 0));
        check("row delete: last row empty", true, empty(sh, 2, 0));
        Workbook saved = Workbook.load(wb.toBytes());
        check("row delete survives save", 3.0, num(saved.sheets.get(0), 1, 0));

        // Column insert with the last column in use is refused, and nothing changes.
        wb = build("<dimension ref=\"A1\"/><sheetData><row r=\"1\"><c r=\"" + Workbook.colName(SheetMove.MAX_COLS - 1) + "1\"><v>1</v></c></row></sheetData>");
        sh = wb.sheets.get(0);
        before = sh.xml;
        check("column insert past the last column refused", SheetMove.NO_ROOM, SheetMove.move(wb, sh, SheetMove.COLS_INSERT, 0, SheetMove.MAX_ROWS - 1, 0, 0));
        check("refused column insert changes nothing", before, sh.xml);

        // A formula anywhere in the file is refused.
        wb = build("<dimension ref=\"A1:B1\"/><sheetData><row r=\"1\"><c r=\"A1\"><v>1</v></c><c r=\"B1\"><f>A1+1</f><v>2</v></c></row></sheetData>");
        sh = wb.sheets.get(0);
        before = sh.xml;
        check("formula refused", SheetMove.FORMULA, SheetMove.move(wb, sh, SheetMove.ROWS_INSERT, 0, 0, 0, SheetMove.MAX_COLS - 1));
        check("refused formula changes nothing", before, sh.xml);

        // Rules and filters on the sheet are refused.
        wb = build("<dimension ref=\"A1\"/><sheetData><row r=\"1\"><c r=\"A1\"><v>1</v></c></row></sheetData><autoFilter ref=\"A1:A1\"/>");
        check("filter refused", SheetMove.RULES, SheetMove.move(wb, wb.sheets.get(0), SheetMove.ROWS_INSERT, 0, 0, 0, SheetMove.MAX_COLS - 1));

        // Insert at the bottom when the last row is in use is refused.
        wb = build("<dimension ref=\"A1\"/><sheetData><row r=\"" + SheetMove.MAX_ROWS + "\"><c r=\"A" + SheetMove.MAX_ROWS + "\"><v>1</v></c></row></sheetData>");
        sh = wb.sheets.get(0);
        check("insert below the last row refused", SheetMove.NO_ROOM, SheetMove.move(wb, sh, SheetMove.ROWS_INSERT, 0, 0, 0, SheetMove.MAX_COLS - 1));

        // Out-of-range input is refused.
        wb = build(PLAIN);
        check("bad range refused", SheetMove.BAD_RANGE, SheetMove.move(wb, wb.sheets.get(0), SheetMove.MOVE_DOWN, 3, 1, 0, 0));

        System.out.println("SheetMoveTest: " + passes + " passed, " + failures + " failed");
        if (failures > 0) System.exit(1);
    }
}
