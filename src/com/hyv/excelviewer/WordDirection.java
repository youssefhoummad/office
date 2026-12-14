package com.hyv.excelviewer;

import com.hyv.excelviewer.docx.WordFormat;
import java.util.Map;

/**
 * The reading direction of a paragraph of a Word file, and the sides its indents take. A paragraph marked as
 * right-to-left starts on the right; a left-to-right one starts on the left. A paragraph the file does not describe
 * (no paragraph formatting known) takes its direction from its first strong letter. Pure logic, so the host tests
 * check it without an Android device.
 */
public final class WordDirection {
    /** The direction is taken from the text: the first letter with a direction decides. */
    public static final int AUTO = 0;
    public static final int RTL = 1;
    public static final int LTR = 2;

    private WordDirection() {
    }

    /**
     * The direction of a paragraph. known is false when the paragraph has no formatting from the file; then the
     * direction is taken from the text. Otherwise the file's bidi flag decides.
     */
    public static int direction(Map<String, String> para, boolean known) {
        if (!known) return AUTO;
        return rtl(para) ? RTL : LTR;
    }

    /** True when the file marks the paragraph as right-to-left. Absent means left-to-right. */
    public static boolean rtl(Map<String, String> para) {
        return WordFormat.flag(para, WordFormat.BIDI);
    }

    /**
     * The left and right values, in the order the view takes them (left first), for a lead indent and a trail
     * indent. In a right-to-left paragraph the lead side is the right, so the values swap places.
     */
    public static int[] physical(boolean rtl, int lead, int trail) {
        return rtl ? new int[]{trail, lead} : new int[]{lead, trail};
    }
}
