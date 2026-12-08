package com.hyv.excelviewer;

import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.util.ArrayList;
import java.util.List;
import java.util.regex.Matcher;
import java.util.regex.Pattern;
import java.util.stream.Collectors;
import java.util.stream.Stream;

/**
 * Host-JVM check that the app's own Arabic text is Modern Standard Arabic (Fusha), not Darija.
 *
 * It reads every string literal in the app sources (src/com/hyv/excelviewer, recursively) and fails
 * if one of the Darija markers below appears in it. Usage: FushaScanTest [repo root], default ".".
 *
 * Darija markers (each is a spoken-Arabic word or form that must not appear in the app's text):
 *   غادي, دابا, بزاف, ماشي, كاين, واش, ما يتكتبش
 * "راه" is deliberately not on the list: it sits inside names such as "إبراهيم".
 *
 * Only literals are scanned, so comments and file names do not trigger it. Test data
 * (names, cities, digits, sheet names) lives under test/ and is not scanned.
 */
public final class FushaScanTest {
    static final String[] DARIJA_MARKERS = {"غادي", "دابا", "بزاف", "ماشي", "كاين", "واش", "ما يتكتبش"};

    static final Pattern LITERAL = Pattern.compile("\"((?:[^\"\\\\]|\\\\.)*)\"");

    public static void main(String[] args) throws IOException {
        Path root = Paths.get(args.length > 0 ? args[0] : ".");
        Path src = root.resolve("src/com/hyv/excelviewer");
        List<Path> files;
        try (Stream<Path> walk = Files.walk(src)) {
            files = walk.filter(p -> p.toString().endsWith(".java")).sorted().collect(Collectors.toList());
        }
        int literals = 0, arabic = 0, failures = 0;
        for (Path file : files) {
            List<String> lines = Files.readAllLines(file, StandardCharsets.UTF_8);
            for (String line : lines) {
                Matcher m = LITERAL.matcher(line);
                while (m.find()) {
                    String text = m.group(1);
                    literals++;
                    if (!hasArabic(text)) continue;
                    arabic++;
                    for (String marker : DARIJA_MARKERS) {
                        if (text.contains(marker)) {
                            failures++;
                            System.out.println("FAIL Darija marker [" + marker + "] in "
                                    + src.relativize(file) + ": [" + text + "]");
                        }
                    }
                }
            }
        }
        // Guard against an empty scan passing by accident.
        if (files.isEmpty() || arabic < 100) {
            failures++;
            System.out.println("FAIL scan too small: files=" + files.size() + " arabic literals=" + arabic);
        }
        if (failures == 0) {
            System.out.println("passed: FushaScanTest (" + files.size() + " files, " + arabic
                    + " Arabic strings of " + literals + " literals, markers " + DARIJA_MARKERS.length + ")");
        } else {
            System.out.println("failed: FushaScanTest " + failures);
            System.exit(1);
        }
    }

    static boolean hasArabic(String s) {
        for (int i = 0; i < s.length(); i++) {
            char c = s.charAt(i);
            if (c >= '؀' && c <= 'ۿ') return true;
        }
        return false;
    }
}
