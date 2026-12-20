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
    /** The document type for .docx files. */
    public static final String DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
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
        // A deck or a document keeps its own ending: naming it .xlsx would send it out as the wrong kind of file.
        String lowName = openedName == null ? "" : openedName.trim().toLowerCase(Locale.ROOT);
        String ending = lowName.endsWith(".pptx") ? ".pptx" : lowName.endsWith(".docx") ? ".docx" : EXT;
        String base = MenuRows.baseOf(openedName == null ? "" : openedName.trim()).trim();
        // The ending may still be on the name (only the sheet ending is stripped above), so it is taken off here
        // before the name is given it back once.
        if (base.toLowerCase(Locale.ROOT).endsWith(ending)) {
            base = base.substring(0, base.length() - ending.length()).trim();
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
        int dot = full.lastIndexOf('.');
        return full.substring(0, dot) + "-نسخة-" + isoDate + full.substring(dot);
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
        if (n.endsWith(".docx")) return DOCX_MIME;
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
