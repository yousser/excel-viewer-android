package com.hyv.excelviewer.xlsx;

/**
 * Checks the screen-only font face, the ready-made cell styles and the overlay of one look on another.
 * The file's own style is never changed here. Run with test.sh.
 */
public final class ScreenPresetTest {

    private static int failed = 0;

    private static void check(boolean ok, String what) {
        if (!ok) {
            failed++;
            System.out.println("FAIL: " + what);
        }
    }

    public static void main(String[] args) {
        check(ScreenLooks.FONT_FACES.length == ScreenLooks.FONT_FACE_NAMES.length, "every font face has a name");
        check(ScreenLooks.FONT_FACES[0].isEmpty(), "the first face is the device default");
        for (String name : ScreenLooks.FONT_FACE_NAMES) {
            check(name.matches("[\\u0600-\\u06FF ]+"), "font name is Arabic only: " + name);
        }
        check(ScreenLooks.PRESET_NAMES.length == 5, "five ready-made styles");
        for (String name : ScreenLooks.PRESET_NAMES) {
            check(name.matches("[\\u0600-\\u06FF ]+"), "style name is Arabic only: " + name);
        }

        // A face set on the look reaches the style the grid draws with, and the file's style is left alone.
        Workbook.Style file = new Workbook.Style();
        file.bold = false;
        ScreenLooks.Look face = new ScreenLooks.Look();
        face.fontFace = "serif";
        Workbook.Style shown = ScreenLooks.apply(file, face);
        check("serif".equals(shown.fontFace), "the screen shows the chosen face");
        check(file.fontFace == null, "the file's style has no face");

        Workbook.Style copy = shown.copy();
        check("serif".equals(copy.fontFace), "copy keeps the screen face");

        // The device default is stored as an empty name, so it can be chosen again after another face.
        ScreenLooks.Look back = new ScreenLooks.Look();
        back.fontFace = ScreenLooks.FONT_FACES[0];
        check(ScreenLooks.apply(shown, back).fontFace.isEmpty(), "the device default can be chosen again");

        // Presets: the title is bold and bigger, the warning is red on pink, the note is grey italic.
        ScreenLooks.Look title = ScreenLooks.preset(0);
        check(Boolean.TRUE.equals(title.bold) && title.fontSize == 18f, "title is bold and 18 points");
        check(title.fillColor == null, "title keeps the file's fill");
        ScreenLooks.Look warn = ScreenLooks.preset(4);
        check(warn.fontColor == 0xFFE53935 && warn.fillColor == 0xFFEF9A9A, "warning colours");
        ScreenLooks.Look note = ScreenLooks.preset(3);
        check(Boolean.TRUE.equals(note.italic) && note.fontColor == 0xFF757575, "note is grey italic");
        check(ScreenLooks.preset(99).bold == null && ScreenLooks.preset(99).fillColor == null, "unknown style changes nothing");

        // Overlay: the preset sets only what it names, and keeps the rest of the target.
        ScreenLooks.Look target = new ScreenLooks.Look();
        target.italic = true;
        target.halign = "center";
        ScreenLooks.overlay(ScreenLooks.preset(2), target);
        check(target.fillColor == 0xFFFFF176, "yellow fill applied");
        check(Boolean.TRUE.equals(target.italic) && "center".equals(target.halign), "other fields are kept");
        check(target.bold == null, "a field the preset does not name stays unset");

        ScreenLooks.Look empty = new ScreenLooks.Look();
        ScreenLooks.overlay(new ScreenLooks.Look(), empty);
        check(empty.bold == null && empty.fontFace == null && empty.fillColor == null, "an empty overlay changes nothing");

        // A preset applied to a file style shows on screen without changing the file.
        Workbook.Style shownTitle = ScreenLooks.apply(file, ScreenLooks.preset(0));
        check(Boolean.TRUE.equals(shownTitle.bold) && shownTitle.fontSize == 18f, "title shows bold on screen");
        check(file.fontSize != 18f && file.bold == false, "the file's size and bold are not changed");

        System.out.println("ScreenPresetTest: " + failed + " failed");
        if (failed > 0) System.exit(1);
    }
}
