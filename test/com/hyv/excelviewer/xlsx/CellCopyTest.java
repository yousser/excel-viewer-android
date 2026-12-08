package com.hyv.excelviewer.xlsx;

/** Host-JVM tests for taking a cell's content as a snapshot and putting it back (copy, paste and undo). Run with test.sh. */
public final class CellCopyTest {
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
        Workbook wb = new Workbook();
        Workbook.Sheet sh = new Workbook.Sheet();
        sh.name = "Sheet1";
        sh.xml = "<worksheet><sheetData/></worksheet>";
        wb.sheets.add(sh);

        // A snapshot of an empty cell is empty; a snapshot of a number, text, or boolean keeps its type.
        check("empty snapshot", Workbook.T_EMPTY, wb.snapshot(sh, 9, 9).type);
        wb.setValue(sh, 0, 0, "5");
        Workbook.CellValue num = wb.snapshot(sh, 0, 0);
        check("number snapshot type", Workbook.T_NUM, num.type);
        check("number snapshot value", 5.0, num.num);
        wb.setValue(sh, 0, 1, "abc");
        check("text snapshot", "abc", wb.snapshot(sh, 0, 1).text);
        wb.setValue(sh, 0, 2, "TRUE");
        check("boolean snapshot type", Workbook.T_BOOL, wb.snapshot(sh, 0, 2).type);

        // Restoring puts the same content in another cell, with the same display.
        check("restore number", true, wb.restore(sh, 1, 0, num));
        check("restored number shows", "5", wb.displayText(sh.cell(1, 0)));
        check("restore text", true, wb.restore(sh, 1, 1, wb.snapshot(sh, 0, 1)));
        check("restored text shows", "abc", wb.displayText(sh.cell(1, 1)));
        check("restore boolean", true, wb.restore(sh, 1, 2, wb.snapshot(sh, 0, 2)));
        check("restored boolean shows", "TRUE", wb.displayText(sh.cell(1, 2)));

        // Text that holds markup characters is written escaped and reads back as it was.
        Workbook.CellValue markup = new Workbook.CellValue(Workbook.T_STR, 0, "a<b & \"c\"", null, false);
        check("restore markup text", true, wb.restore(sh, 2, 0, markup));
        check("markup text reads back", "a<b & \"c\"", wb.displayText(sh.cell(2, 0)));

        // An error value is put back as an error, not as text.
        check("restore error", true, wb.restore(sh, 3, 0, new Workbook.CellValue(Workbook.T_ERR, 0, "#DIV/0!", null, false)));
        check("error stays an error", Workbook.T_ERR, sh.cell(3, 0).type);
        check("error shows its text", "#DIV/0!", wb.displayText(sh.cell(3, 0)));

        // Restoring an empty snapshot clears the cell.
        check("restore empty", true, wb.restore(sh, 1, 0, Workbook.CellValue.EMPTY));
        check("cleared cell shows nothing", "", wb.displayText(sh.cell(1, 0)));

        // A plain formula is written as a formula with no saved result, and its text is kept.
        Workbook.CellValue f = new Workbook.CellValue(Workbook.T_EMPTY, 0, null, "A1*2", true);
        check("restore formula", true, wb.restore(sh, 4, 0, f));
        check("formula cell keeps its text", "A1*2", sh.cell(4, 0).formula);
        check("formula cell is plain", true, sh.cell(4, 0).formulaPlain);
        check("formula is written without a value", true, sh.xml.contains("<c r=\"A5\"><f>A1*2</f></c>"));
        check("formula snapshot keeps its text", "A1*2", wb.snapshot(sh, 4, 0).formula);

        // Calculation on load is set on an existing calcPr, or added before the end of the workbook part.
        check("calc on load on an existing calcPr", "<workbook><sheets/><calcPr fullCalcOnLoad=\"1\" calcId=\"191029\"/></workbook>",
                Workbook.withFullCalcOnLoad("<workbook><sheets/><calcPr calcId=\"191029\"/></workbook>"));
        check("calc on load replaces a zero", "<workbook><calcPr fullCalcOnLoad=\"1\"/></workbook>",
                Workbook.withFullCalcOnLoad("<workbook><calcPr fullCalcOnLoad=\"0\"/></workbook>"));
        check("calc on load added when missing", "<workbook><sheets/><calcPr fullCalcOnLoad=\"1\"/></workbook>",
                Workbook.withFullCalcOnLoad("<workbook><sheets/></workbook>"));
        check("calc on load goes before extLst", "<workbook><calcPr fullCalcOnLoad=\"1\"/><extLst/></workbook>",
                Workbook.withFullCalcOnLoad("<workbook><extLst/></workbook>"));
        check("calc on load already set is unchanged", "<workbook><calcPr fullCalcOnLoad=\"1\"/></workbook>",
                Workbook.withFullCalcOnLoad("<workbook><calcPr fullCalcOnLoad=\"1\"/></workbook>"));
        check("calc on load with no workbook end is refused", null, Workbook.withFullCalcOnLoad("<sheets/>"));

        // Formula text with markup characters is escaped in the sheet.
        wb.restore(sh, 6, 0, new Workbook.CellValue(Workbook.T_EMPTY, 0, null, "IF(A1<2,\"x&y\",B1)", true));
        check("formula markup is escaped", true, sh.xml.contains("<f>IF(A1&lt;2,&quot;x&amp;y&quot;,B1)</f>"));

        // A formula that is not plain (shared or array form) is refused and nothing is written.
        Workbook.CellValue shared = new Workbook.CellValue(Workbook.T_NUM, 2, null, "A1", false);
        check("shared formula refused", false, wb.restore(sh, 7, 0, shared));
        check("refused formula writes nothing", null, sh.cell(7, 0));

        System.out.println("CellCopyTest: " + passes + " passed, " + failures + " failed");
        if (failures > 0) System.exit(1);
    }
}
