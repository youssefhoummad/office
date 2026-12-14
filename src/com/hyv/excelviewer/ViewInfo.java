package com.hyv.excelviewer;

/**
 * The grey diagnostic line above the sheet: the app version, the grid's size in pixels and how many rows and columns
 * it draws. The app no longer shows this line on screen; the class stays for the host JVM tests.
 */
public final class ViewInfo {

    private ViewInfo() {}

    /** The line in Darija, with plain digits: version, screen width x height, rows and columns drawn. */
    public static String line(String version, int widthPx, int heightPx, int rows, int cols) {
        return "الإصدار " + version
                + " · الشاشة: " + widthPx + " × " + heightPx
                + " · الصفوف: " + rows
                + " · الأعمدة: " + cols;
    }
}
