package com.hyv.excelviewer;

import java.util.Locale;

/**
 * Which picture a recent file gets on the start screen: the Excel picture for xlsx, the Word picture for docx,
 * and the old small icon for anything else. Presentations have no picture yet, because the app does not open
 * them. Pure logic, so it is checked on the host JVM.
 */
public final class TypeIcon {

    /** The picture for a row: Excel, Word, or the old look (the vector icon of FileKind). */
    public enum Pick { EXCEL_PICTURE, WORD_PICTURE, OLD_LOOK }

    private TypeIcon() {}

    /** The picture for a file from its name ending, ignoring case and spaces around the name. Null gives the old look. */
    public static Pick of(String fileName) {
        if (fileName == null) return Pick.OLD_LOOK;
        String n = fileName.trim().toLowerCase(Locale.ROOT);
        if (n.endsWith(".xlsx")) return Pick.EXCEL_PICTURE;
        if (n.endsWith(".docx")) return Pick.WORD_PICTURE;
        return Pick.OLD_LOOK;
    }
}
