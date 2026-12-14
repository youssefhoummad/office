package com.hyv.excelviewer;

/**
 * The bubbles on the start page: which files the list shows. الكل, then the three kinds he named, then his favourites.
 * Pure logic, so the words and the rule can be checked on the host JVM.
 */
public final class RecentFilter {

    private RecentFilter() {}

    /** The bubble that is chosen. */
    public enum Kind { ALL, DOCS, DECKS, SHEETS, FAVOURITE }

    /** The bubbles, in the order he reads them right to left. */
    public static Kind[] kinds() {
        return new Kind[]{Kind.ALL, Kind.DOCS, Kind.DECKS, Kind.SHEETS, Kind.FAVOURITE};
    }

    /** The word on the bubble. */
    public static String label(Kind kind) {
        switch (kind) {
            case DOCS: return "مستندات";
            case DECKS: return "عروض";
            case SHEETS: return "جداول";
            case FAVOURITE: return "المفضلة";
            default: return "الكل";
        }
    }

    /** The bubble stored in the settings, by its name, or ALL when nothing usable was stored. */
    public static Kind fromName(String name) {
        if (name != null) {
            for (Kind k : Kind.values()) if (k.name().equals(name)) return k;
        }
        return Kind.ALL;
    }

    /** True when the file belongs under this bubble. */
    public static boolean matches(RecentList.Entry e, Kind kind) {
        if (e == null) return false;
        switch (kind) {
            case DOCS: return endsWith(e.name, ".docx");
            case DECKS: return endsWith(e.name, ".pptx");
            case SHEETS: return endsWith(e.name, ".xlsx") || endsWith(e.name, ".xls");
            case FAVOURITE: return e.favourite;
            default: return true;
        }
    }

    private static boolean endsWith(String name, String tail) {
        return name != null && name.toLowerCase(java.util.Locale.ROOT).endsWith(tail);
    }
}
