package com.hyv.excelviewer;

import java.util.ArrayList;
import java.util.Arrays;
import java.util.List;
import java.util.Locale;

/**
 * The rows of the menu bottom sheet, the rule for a copy's name, and the file size text. Pure logic, so it
 * can be checked on the host JVM. The screen builds its views from these rows and asks here what a typed name means.
 */
public final class MenuRows {

    /** What a row does when it is tapped. */
    public enum Action { PRINT, SHARE, FIND, SAVE_AS, RENAME, EXPORT_PDF, EXPORT_IMAGE, MERGE_SHEETS, OPEN_OTHER, EXPORT_COPY }

    /** One row: its action, its label, whether it can be tapped, and a short note (empty when none). */
    public static final class Row {
        public final Action action;
        public final String label;
        public final boolean enabled;
        public final String note;

        Row(Action action, String label, boolean enabled, String note) {
            this.action = action;
            this.label = label;
            this.enabled = enabled;
            this.note = note;
        }
    }

    /** The note shown on rows that are not built yet. */
    public static final String LATER = "لاحقًا";

    private static final String COPY_EXT = ".xlsx";

    private MenuRows() {}

    /** The quick row at the top: print, share, find and replace, and save as. */
    public static List<Row> quickRow() {
        return new ArrayList<>(Arrays.asList(
                new Row(Action.PRINT, "طباعة", true, ""),
                new Row(Action.SHARE, "مشاركة", true, ""),
                new Row(Action.FIND, "بحث واستبدال", true, ""),
                new Row(Action.SAVE_AS, "حفظ كنسخة", true, "")));
    }

    /** The list under the quick row, in the order the member sees it. */
    public static List<Row> listRows() {
        return new ArrayList<>(Arrays.asList(
                new Row(Action.RENAME, "تغيير اسم النسخة", true, ""),
                new Row(Action.EXPORT_PDF, "تصدير PDF", false, LATER),
                new Row(Action.EXPORT_IMAGE, "تصدير صورة", false, LATER),
                new Row(Action.MERGE_SHEETS, "دمج الأوراق", false, LATER),
                new Row(Action.OPEN_OTHER, "فتح ملف آخر", true, ""),
                new Row(Action.EXPORT_COPY, "تصدير نسخة", true, "")));
    }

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

    /** The name without its ending, for putting in the rename box. */
    public static String baseOf(String fileName) {
        if (fileName == null) return "";
        String s = fileName;
        if (s.toLowerCase(Locale.ROOT).endsWith(COPY_EXT)) s = s.substring(0, s.length() - COPY_EXT.length());
        return s;
    }

    /** The size line under the file name: bytes, kilobytes or megabytes. */
    public static String sizeText(long bytes) {
        if (bytes < 0) bytes = 0;
        if (bytes < 1024) return bytes + " بايت";
        if (bytes < 1024L * 1024) return String.format(Locale.US, "%.1f", bytes / 1024.0) + " كيلوبايت";
        return String.format(Locale.US, "%.1f", bytes / (1024.0 * 1024.0)) + " ميغابايت";
    }
}
