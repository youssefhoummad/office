package com.hyv.excelviewer;

import java.util.ArrayList;
import java.util.List;

/**
 * The dropdown that a selection in the Word preview opens: copy, paste and select all, in that order. Paste is left
 * out of the read-only view, and greyed out while the clipboard holds no text. Pure logic, so the host tests check
 * the items and their rules without an Android device.
 */
public final class WordMenu {

    /** The things the dropdown can do. */
    public enum Action { COPY, PASTE, SELECT_ALL, OPEN_LINK }

    /** The words of the dropdown, in their order. */
    public static final String COPY_LABEL = "نسخ";
    public static final String PASTE_LABEL = "لصق";
    public static final String SELECT_ALL_LABEL = "تحديد الكل";
    public static final String OPEN_LINK_LABEL = "فتح الرابط";

    /** Shown after the actions of the dropdown. */
    public static final String NOTHING_SELECTED = "لا يوجد نص محدد";
    public static final String COPIED = "تم نسخ النص المحدد";
    public static final String CLIPBOARD_EMPTY = "الحافظة لا تحتوي على نص";
    public static final String PASTED = "تم لصق النص";

    /** One line of the dropdown: what it does, its words, and whether it can be picked. */
    public static final class Item {
        public final Action action;
        public final String label;
        public final boolean enabled;

        Item(Action action, String label, boolean enabled) {
            this.action = action;
            this.label = label;
            this.enabled = enabled;
        }
    }

    private WordMenu() {}

    /**
     * The items for a selection. Paste is there only in the editable copy, and is greyed out when the clipboard has
     * no text. Copy and select all are always there.
     */
    public static List<Item> items(boolean editable, boolean clipboardHasText) {
        return items(editable, clipboardHasText, false);
    }

    /**
     * The items for a selection. Paste is there only in the editable copy, and is greyed out when the clipboard has
     * no text. Open link shows only when the selection sits on a link. Copy and select all are always there.
     */
    public static List<Item> items(boolean editable, boolean clipboardHasText, boolean hasLink) {
        List<Item> out = new ArrayList<>();
        out.add(new Item(Action.COPY, COPY_LABEL, true));
        if (editable) out.add(new Item(Action.PASTE, PASTE_LABEL, clipboardHasText));
        out.add(new Item(Action.SELECT_ALL, SELECT_ALL_LABEL, true));
        if (hasLink) out.add(new Item(Action.OPEN_LINK, OPEN_LINK_LABEL, true));
        return out;
    }
}
