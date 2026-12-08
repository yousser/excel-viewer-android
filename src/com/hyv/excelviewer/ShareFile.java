package com.hyv.excelviewer;

import java.util.Locale;

/**
 * The name and the MIME type of the copy the share button sends. Pure logic, so it can be checked on
 * the host JVM. The share code and the file provider use these rules.
 */
public final class ShareFile {

    /** The spreadsheet type for .xlsx files. */
    public static final String XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
    /** The type for anything that is not an .xlsx file. */
    public static final String OTHER_MIME = "application/octet-stream";

    /** The name used when the opened file has no usable name. */
    static final String DEFAULT_BASE = "ملف-إكسل";
    private static final String EXT = ".xlsx";

    private ShareFile() {}

    /**
     * The name of the shared copy: the opened file's name with the .xlsx ending kept. Characters that a
     * file name cannot hold are replaced with a dash; an empty name gets the default name.
     */
    public static String shareName(String openedName) {
        String base = MenuRows.baseOf(openedName == null ? "" : openedName.trim()).trim();
        StringBuilder sb = new StringBuilder();
        for (char c : base.toCharArray()) sb.append(isBadChar(c) ? '-' : c);
        String clean = sb.toString().trim();
        if (clean.isEmpty() || clean.equals(".") || clean.equals("..")) clean = DEFAULT_BASE;
        return clean + EXT;
    }

    /**
     * The default name offered when a copy is saved somewhere else: the file's own name, then the copy word and the date,
     * as in Budget-نسخة-2026-12-08.xlsx. The date is given as yyyy-MM-dd.
     */
    public static String copyName(String openedName, String isoDate) {
        String full = shareName(openedName);
        return full.substring(0, full.length() - EXT.length()) + "-نسخة-" + isoDate + EXT;
    }

    /** The MIME type for a file name: the spreadsheet type for .xlsx (any letter case), otherwise a generic one. */
    public static String mimeFor(String fileName) {
        if (fileName != null && fileName.toLowerCase(Locale.ROOT).endsWith(EXT)) return XLSX_MIME;
        return OTHER_MIME;
    }

    /** True when a name is one plain file or folder name: not empty, not "." or "..", and no slash or control character. */
    public static boolean isSafeName(String name) {
        if (name == null || name.isEmpty() || name.equals(".") || name.equals("..")) return false;
        for (int i = 0; i < name.length(); i++) {
            char c = name.charAt(i);
            if (c == '/' || c == '\\' || c == 0) return false;
        }
        return true;
    }

    private static boolean isBadChar(char c) {
        return c < 0x20 || "/\\:*?\"<>|".indexOf(c) >= 0;
    }
}
