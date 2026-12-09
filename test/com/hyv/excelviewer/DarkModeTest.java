package com.hyv.excelviewer;

import java.util.HashSet;
import java.util.Set;

/** Checks the dark look: the colour table, the text contrast rules, the member's choice, and cell text readability. */
public final class DarkModeTest {

    private static int failed = 0;

    private static void check(boolean ok, String what) {
        if (!ok) {
            failed++;
            System.out.println("FAIL: " + what);
        }
    }

    // The surfaces a text colour may sit on in the dark look.
    private static final int[] DARK_SURFACES = {0xFF121212, 0xFF1E1E1E, 0xFF2A2A2A, 0xFF2C2C2C, 0xFF1A1A1A};

    public static void main(String[] args) {
        // The table: at least a few dozen pairs, and each light colour appears once.
        check(DarkMode.pairCount() >= 20, "table has the surfaces, text and selection colours");
        Set<Integer> lights = new HashSet<>();
        for (int i = 0; i < DarkMode.pairCount(); i++) {
            check(lights.add(DarkMode.lightAt(i)), "light colour listed once: " + Integer.toHexString(DarkMode.lightAt(i)));
        }

        // Light look: every colour is unchanged. Dark look: every listed colour maps to its partner.
        for (int i = 0; i < DarkMode.pairCount(); i++) {
            int light = DarkMode.lightAt(i), dark = DarkMode.darkAt(i);
            check(DarkMode.tone(light, false) == light, "light look keeps " + Integer.toHexString(light));
            check(DarkMode.tone(light, true) == dark, "dark look maps " + Integer.toHexString(light));
        }
        // A colour that is not listed (an accent, a file colour, transparent) keeps its value in both looks.
        check(DarkMode.tone(0xFF9E9E9E, true) == 0xFF9E9E9E, "unlisted grey kept");
        check(DarkMode.tone(0x00000000, true) == 0x00000000, "transparent kept");
        check(DarkMode.tone(0xFFF9A825, true) == 0xFFF9A825, "star colour kept");

        // Text and icon colours read on every dark surface (4.5 to 1 or more).
        int[] textLights = {0xFF222222, 0xFF444444, 0xFF666666, 0xFFA0A0A0, 0xFF1B5E20, 0xFF1A73E8, 0xFF2E7D32, 0xFF217346};
        for (int light : textLights) {
            int text = DarkMode.tone(light, true);
            for (int bg : DARK_SURFACES) {
                check(DarkMode.contrast(text, bg) >= DarkMode.MIN_TEXT_CONTRAST,
                        "text " + Integer.toHexString(text) + " readable on " + Integer.toHexString(bg));
            }
        }
        // The green pill behind the save and done buttons.
        check(DarkMode.contrast(DarkMode.tone(0xFF2E7D32, true), DarkMode.tone(0xFFE8F5E9, true)) >= DarkMode.MIN_TEXT_CONTRAST,
                "green button readable on its pill");
        // The greyed controls are dimmed on purpose; they must still show against the panel.
        check(DarkMode.contrast(DarkMode.tone(0xFFB5B5B5, true), DarkMode.tone(0xFFEFEFEF, true)) >= 3.0,
                "greyed control still visible on the panel");
        // The selection blue reads on the grid background.
        check(DarkMode.contrast(DarkMode.tone(0xFF1A73E8, true), 0xFF121212) >= DarkMode.MIN_TEXT_CONTRAST,
                "selection blue readable on dark grid");
        // The grid lines are visible but quiet, and differ from the grid background.
        check(DarkMode.contrast(DarkMode.tone(0xFFD9D9D9, true), 0xFF121212) >= 1.3, "grid lines differ from the background");

        // The member's choice: the saved value wins; no value (or a wrong one) follows the phone.
        check(DarkMode.followsSystem(null) && DarkMode.followsSystem("maybe"), "no saved pick follows the phone");
        check(!DarkMode.followsSystem(DarkMode.ON) && !DarkMode.followsSystem(DarkMode.OFF), "a saved pick is not following");
        check(DarkMode.decide(null, true) && !DarkMode.decide(null, false), "no pick: phone night setting decides");
        check(DarkMode.decide(DarkMode.ON, false) && !DarkMode.decide(DarkMode.OFF, true), "pick beats the phone setting");
        check(DarkMode.decide("maybe", true) && !DarkMode.decide("maybe", false), "a wrong saved value follows the phone");
        check(DarkMode.stored(true).equals(DarkMode.ON) && DarkMode.stored(false).equals(DarkMode.OFF), "stored values");

        // Readable text: the file's colour is kept when it reads; otherwise black or white takes over.
        check(DarkMode.readable(0xFF1A73E8, 0xFFFFFFFF) == 0xFF1A73E8, "blue kept on white");
        check(DarkMode.readable(0xFF000000, 0xFF121212) == 0xFFFFFFFF, "black text turns white on a dark cell");
        check(DarkMode.readable(0xFFFFFFFF, 0xFFFFFFFF) == 0xFF000000, "white text turns black on a white cell");
        check(DarkMode.readable(0xFF444444, 0xFF121212) == 0xFFFFFFFF || DarkMode.contrast(DarkMode.readable(0xFF444444, 0xFF121212), 0xFF121212) >= 4.5,
                "dark grey text readable on a dark cell");
        int[] backgrounds = {0xFF121212, 0xFF777777, 0xFF888888, 0xFFFF9800, 0xFF1E88E5, 0xFFEF9A9A, 0xFFFFFF00, 0xFF2E7D32};
        int[] texts = {0xFF000000, 0xFFFFFFFF, 0xFF444444, 0xFFE53935, 0xFF1B5E20};
        for (int bg : backgrounds) {
            for (int t : texts) {
                check(DarkMode.contrast(DarkMode.readable(t, bg), bg) >= DarkMode.MIN_TEXT_CONTRAST,
                        "cell text " + Integer.toHexString(t) + " readable on " + Integer.toHexString(bg));
            }
        }

        // Contrast basics: black on white is the top of the scale.
        check(Math.abs(DarkMode.contrast(0xFF000000, 0xFFFFFFFF) - 21.0) < 0.01, "black on white is 21 to 1");

        System.out.println("DarkModeTest: " + failed + " failed");
        if (failed > 0) System.exit(1);
    }
}
