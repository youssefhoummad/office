package com.hyv.excelviewer;

import java.util.Locale;

/**
 * The kind of a file on the start screen, from its name ending: Word (docx only), Excel or PowerPoint. The start screen
 * shows one small icon per kind, and its description for the screen reader. Pure logic, so it is checked on
 * the host JVM. A name with no known ending counts as Excel, because this app only opens Excel files.
 */
public enum FileKind {
    WORD("ملف وورد"),
    EXCEL("ملف إكسل"),
    POWERPOINT("ملف باوربوينت"),
    THEME("ملف ثيم");

    private final String description;

    FileKind(String description) {
        this.description = description;
    }

    /** The Arabic description read by the screen reader for this kind. */
    public String description() {
        return description;
    }

    /** The kind of a file from its name, ignoring case. Null or an unknown ending gives EXCEL. */
    public static FileKind of(String fileName) {
        if (fileName == null) return EXCEL;
        String n = fileName.trim().toLowerCase(Locale.ROOT);
        if (n.endsWith(".docx")) return WORD;
        if (n.endsWith(".ppt") || n.endsWith(".pptx")) return POWERPOINT;
        if (n.endsWith(".thmx")) return THEME;
        return EXCEL;
    }
}
