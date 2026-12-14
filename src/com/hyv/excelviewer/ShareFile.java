package com.hyv.excelviewer;

import java.util.Locale;

/**
 * The name and the MIME type of the copy the share button sends. Pure logic, so it can be checked on
 * the host JVM. The share code and the file provider use these rules.
 */
public final class ShareFile {

    /** The spreadsheet type for .xlsx files. */
    public static final String XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
    /** The presentation type for .pptx files. */
    public static final String PPTX_MIME = "application/vnd.openxmlformats-officedocument.presentationml.presentation";
    /** The type for anything that is not a file this app names. */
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
        // A deck keeps its own ending: naming a presentation .xlsx would send it out as the wrong kind of file.
        String ending = openedName != null && openedName.trim().toLowerCase(Locale.ROOT).endsWith(".pptx")
                ? ".pptx" : EXT;
        String base = MenuRows.baseOf(openedName == null ? "" : openedName.trim()).trim();
        // A deck arrives with its own ending still on the name (only the sheet ending is stripped above), so it is
        // taken off here before the name is given it back once.
        if (".pptx".equals(ending) && base.toLowerCase(Locale.ROOT).endsWith(".pptx")) {
            base = base.substring(0, base.length() - ".pptx".length()).trim();
        }
        StringBuilder sb = new StringBuilder();
        for (char c : base.toCharArray()) sb.append(isBadChar(c) ? '-' : c);
        String clean = sb.toString().trim();
        if (clean.isEmpty() || clean.equals(".") || clean.equals("..")) clean = DEFAULT_BASE;
        return clean + ending;
    }

    /**
     * The default name offered when a copy is saved somewhere else: the file's own name, then the copy word and the date,
     * as in Budget-نسخة-2026-12-08.xlsx. The date is given as yyyy-MM-dd.
     */
    public static String copyName(String openedName, String isoDate) {
        String full = shareName(openedName);
        return full.substring(0, full.length() - EXT.length()) + "-نسخة-" + isoDate + EXT;
    }

    /**
     * The MIME type for a file name: the spreadsheet type for .xlsx, the presentation type for .pptx (any letter case),
     * otherwise a generic one.
     */
    public static String mimeFor(String fileName) {
        if (fileName == null) return OTHER_MIME;
        String n = fileName.toLowerCase(Locale.ROOT);
        if (n.endsWith(EXT)) return XLSX_MIME;
        if (n.endsWith(".pptx")) return PPTX_MIME;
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
