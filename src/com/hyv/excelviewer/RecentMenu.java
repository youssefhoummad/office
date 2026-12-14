package com.hyv.excelviewer;

import java.text.SimpleDateFormat;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.Date;
import java.util.List;
import java.util.Locale;
import java.util.TimeZone;

/**
 * The three-dot menu of a recent file on the start screen: its entries in order, and the text of the
 * document properties. Pure logic, so it is checked on the host JVM. The screen builds the menu from these rows.
 */
public final class RecentMenu {

    /**
     * What an entry does. RENAME changes the label in the recent list only; it never touches the file.
     */
    public enum Action { FAVOURITE, RENAME, SHARE, PROPERTIES, REMOVE }

    /** One entry: its action and its label. */
    public static final class Row {
        public final Action action;
        public final String label;

        Row(Action action, String label) {
            this.action = action;
            this.label = label;
        }
    }

    /** The text shown when a value is not known. */
    public static final String UNKNOWN = "غير معروف";

    private static final String DATE_PATTERN = "yyyy/MM/dd HH:mm";

    private RecentMenu() {}

    /** The entries in the order the member sees them, for a file that is not a favourite. */
    public static List<Row> items() {
        return items(false);
    }

    /**
     * The entries for one file. The star that used to sit on the row is a row in this menu now, on his word, and its
     * word says which way the tap goes.
     */
    public static List<Row> items(boolean favourite) {
        return new ArrayList<>(Arrays.asList(
                new Row(Action.FAVOURITE, favourite ? "إزالة من المفضلة" : "إضافة إلى المفضلة"),
                new Row(Action.RENAME, "تغيير الاسم"),
                new Row(Action.SHARE, "مشاركة"),
                new Row(Action.PROPERTIES, "خصائص المستند"),
                new Row(Action.REMOVE, "إزالة من العناصر الحديثة")));
    }

    /**
     * The lines of the document properties dialog: the file's name (and the label in the list when it differs),
     * the path, the size, and the last change. A size below 0 or a date of 0 shows as unknown.
     */
    public static String propertiesText(String name, String title, String path, long sizeBytes, long modifiedMillis) {
        return propertiesText(name, title, path, sizeBytes, modifiedMillis, TimeZone.getDefault());
    }

    static String propertiesText(String name, String title, String path, long sizeBytes, long modifiedMillis,
                                 TimeZone zone) {
        StringBuilder sb = new StringBuilder();
        sb.append("الاسم: ").append(name).append('\n');
        if (title != null && !title.equals(name)) sb.append("الاسم في القائمة: ").append(title).append('\n');
        sb.append("المسار: ").append(path).append('\n');
        sb.append("الحجم: ").append(sizeBytes < 0 ? UNKNOWN : MenuRows.sizeText(sizeBytes)).append('\n');
        sb.append("آخر تعديل: ").append(modifiedMillis <= 0 ? UNKNOWN : dateText(modifiedMillis, zone));
        return sb.toString();
    }

    /** A date and time such as 2026/12/08 16:14, in the given time zone, with Western digits. */
    static String dateText(long millis, TimeZone zone) {
        SimpleDateFormat f = new SimpleDateFormat(DATE_PATTERN, Locale.US);
        f.setTimeZone(zone);
        return f.format(new Date(millis));
    }
}
