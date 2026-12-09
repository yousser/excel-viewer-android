package com.hyv.excelviewer;

import java.io.File;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;

/** Host-JVM checks for the safe save: a new file, an old file replaced, and a failed save that leaves no copy. Run with test.sh. */
public final class SafeWriteTest {
    static int failures = 0, passes = 0;

    static void check(String name, Object expected, Object actual) {
        boolean ok = expected == null ? actual == null : expected.equals(actual);
        if (ok) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": expected [" + expected + "] got [" + actual + "]");
        }
    }

    static String read(File f) throws IOException {
        return new String(Files.readAllBytes(f.toPath()), StandardCharsets.UTF_8);
    }

    /** Number of leftover copies (named like the ones SafeWrite makes) in a folder. */
    static int leftovers(File dir) {
        File[] left = dir.listFiles((d, name) -> name.startsWith(".save-") && name.endsWith(".part"));
        return left == null ? 0 : left.length;
    }

    static void deleteTree(File f) {
        File[] inner = f.listFiles();
        if (inner != null) for (File g : inner) deleteTree(g);
        f.delete();
    }

    public static void main(String[] args) throws Exception {
        File dir = Files.createTempDirectory("safewrite").toFile();
        try {
            File fresh = new File(dir, "new.xlsx");
            SafeWrite.replace(fresh, "first".getBytes(StandardCharsets.UTF_8));
            check("new file gets the bytes", "first", read(fresh));
            check("no copy left after a new file", 0, leftovers(dir));

            SafeWrite.replace(fresh, "second version".getBytes(StandardCharsets.UTF_8));
            check("old file replaced", "second version", read(fresh));
            check("no copy left after a replace", 0, leftovers(dir));

            SafeWrite.replace(fresh, new byte[0]);
            check("empty content written", 0L, fresh.length());

            // A target that cannot be replaced (a folder with something in it) fails, and nothing is left behind.
            File busy = new File(dir, "busy");
            Files.createDirectories(new File(busy, "inside").toPath());
            boolean threw = false;
            try {
                SafeWrite.replace(busy, "data".getBytes(StandardCharsets.UTF_8));
            } catch (IOException e) {
                threw = true;
            }
            check("failed replace throws", true, threw);
            check("folder target still a folder", true, busy.isDirectory());
            check("no copy left after a failed replace", 0, leftovers(dir));
        } finally {
            deleteTree(dir);
        }

        System.out.println("safe write passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }
}
