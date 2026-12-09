package com.hyv.excelviewer;

import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;

/**
 * Writes a file so that a failed save cannot damage the file it replaces. The bytes go to a new copy in the same
 * folder first; only a complete copy takes the target's place, and the copy is removed when anything fails.
 */
public final class SafeWrite {
    private SafeWrite() { }

    /** Puts bytes into target. On failure it throws, and an existing target keeps its old content. */
    public static void replace(File target, byte[] bytes) throws IOException {
        File dir = target.getAbsoluteFile().getParentFile();
        File copy = File.createTempFile(".save-", ".part", dir);
        boolean replaced = false;
        try {
            try (FileOutputStream out = new FileOutputStream(copy)) {
                out.write(bytes);
                out.getFD().sync();
            }
            if (copy.length() != bytes.length) throw new IOException("short write");
            if (!copy.renameTo(target)) throw new IOException("replace failed");
            replaced = true;
        } finally {
            if (!replaced) copy.delete();
        }
    }
}
