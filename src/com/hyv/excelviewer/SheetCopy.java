package com.hyv.excelviewer;

/**
 * Which copy of a spreadsheet he is looking at, and the one line that says so. When a sheet has been edited, the app
 * keeps its own copy under the file's name and never writes the file itself; opening that copy is what he asked for,
 * and the line above the sheet is what keeps it from being silent.
 */
public final class SheetCopy {

    private SheetCopy() {}

    /** How the app's copy stands against the file he picked. */
    public enum Standing { FRESH, OLDER, UNKNOWN }

    /**
     * Fresh when the copy is at least as new as the file, older when the file has been changed since the copy was
     * made (downloaded again, or sent to him anew), unknown when either side does not give a time.
     */
    public static Standing standing(long copyTime, long fileTime) {
        if (copyTime <= 0 || fileTime <= 0) return Standing.UNKNOWN;
        return fileTime > copyTime ? Standing.OLDER : Standing.FRESH;
    }

    /** The line at the top when the app's copy is what is on screen. Never says the copy is the file. */
    public static String line(Standing standing, String savedAt) {
        switch (standing) {
            case FRESH:
                return "هذه نسخة التطبيق، فيها تعديلاتك المحفوظة، آخر حفظ " + savedAt;
            case OLDER:
                return "هذه نسخة التطبيق، والملف أحدث منها. اضغط هنا لفتح الملف";
            default:
                return "هذه نسخة التطبيق، فيها تعديلاتك المحفوظة";
        }
    }

}
