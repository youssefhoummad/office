package com.hyv.excelviewer;

import java.util.Locale;

/**
 * The rule for a copy's name, which the save-copy box still asks for. The menu rows this class used to carry went with
 * the file menu, which is off the screen: the search button took the hamburger's place.
 */
public final class MenuRows {

    private static final String COPY_EXT = ".xlsx";

    private MenuRows() {}

    /**
     * The file name a typed name gives, with the .xlsx ending. Returns null when the name is not allowed:
     * an empty name (or only the ending), or a name with a slash in it.
     */
    public static String copyFileName(String typed) {
        if (typed == null) return null;
        String base = typed.trim();
        if (base.toLowerCase(Locale.ROOT).endsWith(COPY_EXT)) base = base.substring(0, base.length() - COPY_EXT.length()).trim();
        if (base.isEmpty()) return null;
        if (base.indexOf('/') >= 0 || base.indexOf('\\') >= 0) return null;
        return base + COPY_EXT;
    }

    /** The size line under the file name: bytes, kilobytes or megabytes. */
    public static String sizeText(long bytes) {
        if (bytes < 0) bytes = 0;
        if (bytes < 1024) return bytes + " \u0628\u0627\u064a\u062a";
        if (bytes < 1024L * 1024) return String.format(Locale.US, "%.1f", bytes / 1024.0) + " \u0643\u064a\u0644\u0648\u0628\u0627\u064a\u062a";
        return String.format(Locale.US, "%.1f", bytes / (1024.0 * 1024.0)) + " \u0645\u064a\u063a\u0627\u0628\u0627\u064a\u062a";
    }

    /** The name without its ending, for putting in the rename box. */
    public static String baseOf(String fileName) {
        if (fileName == null) return "";
        String s = fileName;
        if (s.toLowerCase(Locale.ROOT).endsWith(COPY_EXT)) s = s.substring(0, s.length() - COPY_EXT.length());
        return s;
    }
}
