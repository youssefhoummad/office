package com.hyv.excelviewer;

/**
 * The edit buttons of the Word bar, for an editable copy: edit the text of the paragraph or table cell the cursor is in.
 * The bar also has the fit and the find and replace buttons, whose words are kept here. The chosen block is the one the
 * member last placed the cursor in, and a tap in the preview never opens anything. Pure logic, so the host tests check
 * the labels and the rules.
 */
public final class WordBar {

    /** The edit buttons, left to right. */
    public enum Action { EDIT }

    /** The words under the fit button, the find and replace button and the tools button of the Word bar. */
    public static final String FIT_LABEL = "ملائمة الشاشة";
    public static final String SEARCH_LABEL = "بحث واستبدال";
    public static final String TOOLS_LABEL = "أدوات";

    /**
     * The four buttons of the Word bar, in the order he reads them right to left: edit, fit, search and replace, tools.
     * The same four the sheet bar carries and in the same order; حفظ نسخة is not one of them any more.
     */
    public static String[] row() {
        return new String[]{label(Action.EDIT, false), FIT_LABEL, SEARCH_LABEL, TOOLS_LABEL};
    }

    /** Shown when an edit button is pressed before a paragraph or a cell is chosen. */
    public static final String PICK_FIRST = "اضغط على فقرة أو خلية أولا، ثم اختر ما تريد";

    private WordBar() {}

    /** The label under the icon. */
    public static String label(Action a, boolean cell) {
        switch (a) {
            case EDIT: return "تعديل";
            default: return "";
        }
    }

    /** True when the cursor is on a paragraph or a cell, so the edit buttons have something to act on. */
    public static boolean hasTarget(WordCursor c) {
        return c != null && c.block() >= 0;
    }

    /** True when the chosen block is a table cell: the cursor carries a row and a column. */
    public static boolean isCell(WordCursor c) {
        return hasTarget(c) && c.row() >= 0 && c.col() >= 0;
    }

    /** How much a button shows: full when there is a target, faded otherwise. */
    public static float alpha(boolean hasTarget) {
        return hasTarget ? 1f : 0.35f;
    }
}
