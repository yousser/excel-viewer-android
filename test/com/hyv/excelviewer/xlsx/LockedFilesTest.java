package com.hyv.excelviewer.xlsx;

import java.io.File;
import java.nio.file.Files;

/**
 * Locked files and locked cells. An encrypted file gives one plain message and never crashes. A protected sheet
 * still opens and shows its values, and every structural change or protection change is refused with a reason,
 * leaving the sheet's XML exactly as it was. Run with test.sh; the argument is the test-data/tests folder.
 */
public final class LockedFilesTest {
    static int failures = 0, passes = 0;

    static void check(String name, Object expected, Object actual) {
        boolean ok = expected == null ? actual == null : expected.equals(actual);
        if (ok) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": expected [" + expected + "] got [" + actual + "]");
        }
    }

    static void ok(String name, boolean cond) {
        check(name, true, cond);
    }

    static Workbook open(File dir, String file) throws Exception {
        return Workbook.load(Files.readAllBytes(new File(dir, file).toPath()));
    }

    static Workbook.Sheet first(Workbook wb) {
        return wb.sheets.get(0);
    }

    public static void main(String[] args) throws Exception {
        File dir = new File(args[0]);

        // An encrypted file: one plain message, no crash, no password offer.
        String lockedMessage = null;
        try {
            open(dir, "encrypted.xlsx");
            check("encrypted file is refused", "refused", "opened");
        } catch (Workbook.LockedFileException e) {
            lockedMessage = e.getMessage();
        } catch (Exception e) {
            check("encrypted file gives the locked message, not another error", "LockedFileException", e.getClass().getSimpleName());
        }
        check("encrypted file message", Workbook.LOCKED_MESSAGE, lockedMessage);
        ok("message is one line without a password offer", lockedMessage != null && !lockedMessage.contains("\n")
                && !lockedMessage.contains("كلمة") && !lockedMessage.contains("؟"));

        // A password-protected sheet: opens, shows values, and the protection is left alone.
        Workbook pw = open(dir, "locked_password.xlsx");
        Workbook.Sheet pwSheet = first(pw);
        check("password sheet shows its value", "9", pw.displayText(pwSheet.cell(0, 1)));
        check("password sheet shows its formula result", "10", pw.displayText(pwSheet.cell(0, 2)));
        ok("password sheet is protected", SheetRules.isProtected(pwSheet));
        ok("password protection is not removed", SheetRules.protect(pwSheet, false) != null
                && pwSheet.xml.contains("password=\"CC1A\""));

        // A protected sheet without a password: opens, shows values and formulas.
        Workbook wb = open(dir, "locked_sheet.xlsx");
        Workbook.Sheet sh = first(wb);
        ok("locked sheet is protected", SheetRules.isProtected(sh));
        check("locked sheet shows its text", "Name / الاسم", wb.displayText(sh.cell(0, 0)));
        check("locked sheet shows its number", "5", wb.displayText(sh.cell(0, 1)));
        check("locked sheet shows an unlocked input", "7", wb.displayText(sh.cell(0, 2)));
        check("locked sheet shows a formula result", "10", wb.displayText(sh.cell(0, 3)));
        check("locked sheet keeps the formula text", "B1*2", sh.cell(0, 3).formula);
        check("locked sheet second formula", "12", wb.displayText(sh.cell(1, 3)));

        // Every change is refused with the same plain reason, and the sheet XML is not touched.
        String before = sh.xml;
        String[] modes = {"rows insert", "rows delete", "columns insert", "columns delete", "move down", "move up"};
        int[] codes = {SheetMove.ROWS_INSERT, SheetMove.ROWS_DELETE, SheetMove.COLS_INSERT, SheetMove.COLS_DELETE,
                SheetMove.MOVE_DOWN, SheetMove.MOVE_UP};
        for (int i = 0; i < codes.length; i++) {
            check("refused: " + modes[i], SheetRules.LOCKED_SHEET, SheetMove.move(wb, sh, codes[i], 0, 0, 0, 0));
        }
        check("refused: add list", SheetRules.LOCKED_SHEET, SheetRules.addList(sh, 1, 0, 3, 0, "a,b"));
        check("refused: whole numbers", SheetRules.LOCKED_SHEET, SheetRules.addWhole(sh, 1, 0, 3, 0, "1", "9"));
        check("refused: text to columns", SheetRules.LOCKED_SHEET, SheetRules.splitText(wb, sh, 1, 2, 0, 0, ","));
        check("refused: unprotect", SheetRules.LOCKED_SHEET, SheetRules.protect(sh, false));
        ok("still protected after refusals", SheetRules.isProtected(sh));
        check("sheet XML unchanged after refusals", before, sh.xml);
        check("values unchanged after refusals", "5", wb.displayText(sh.cell(0, 1)));
        check("sheet count unchanged", 1, wb.sheets.size());

        // Protecting a sheet that is already protected does nothing and is not an error.
        check("protect on an already locked sheet", null, SheetRules.protect(sh, true));
        check("XML still unchanged", before, sh.xml);

        System.out.println("LockedFilesTest: " + passes + " checks passed, " + failures + " failed");
        if (failures > 0) System.exit(1);
    }
}
