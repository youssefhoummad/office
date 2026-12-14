package com.hyv.excelviewer;

import java.util.ArrayList;
import java.util.Arrays;
import java.util.List;

/**
 * The buttons of the floating bar at the bottom, in the order the member sees them, with the label and the icon
 * name of each. Pure logic, so the lists and the icon files can be checked on the host JVM. The screen builds
 * its views from these lists.
 */
public final class BarButtons {

    /** Every button the bar can show. */
    public enum Item {
        EDIT, FIT, SEARCH, TOOLS,
        KEYBOARD, MERGE, FILL_COLOUR, FONT_COLOUR, BOLD, DONE
    }

    private BarButtons() {}

    /**
     * View mode, left to right: edit, fit to screen, search and replace, tools. The words here are the ones all three
     * views show - the sheet, the Word file and the presentation - so a change to a word is a change in one place.
     */
    public static List<Item> viewRow() {
        return new ArrayList<>(Arrays.asList(Item.EDIT, Item.FIT, Item.SEARCH, Item.TOOLS));
    }

    /**
     * The bar a presentation gets, left to right. Its own list, not the sheet's: the sheet buttons do not apply to a
     * deck, and which buttons it carries is the member's call, so this is the one line to change when he says.
     */
    public static List<Item> deckRow() {
        return new ArrayList<>(Arrays.asList(Item.TOOLS));
    }

    /** Edit mode, left to right: keyboard, merge (off), fill colour, font colour, bold, done. */
    public static List<Item> editRow() {
        return new ArrayList<>(Arrays.asList(Item.KEYBOARD, Item.MERGE, Item.FILL_COLOUR, Item.FONT_COLOUR, Item.BOLD, Item.DONE));
    }

    /** The label under the icon. */
    public static String label(Item item) {
        switch (item) {
            case EDIT: return "تعديل";
            case FIT: return "ملائمة الشاشة";
            case SEARCH: return "بحث واستبدال";
            case TOOLS: return "أدوات";
            case KEYBOARD: return "لوحة المفاتيح";
            case MERGE: return "دمج الخلايا";
            case FILL_COLOUR: return "لون التعبئة";
            case FONT_COLOUR: return "لون الخط";
            case BOLD: return "غامق";
            case DONE: return "تم";
            default: return "";
        }
    }

    /** The name of the icon file in res/drawable, without the .xml ending. */
    public static String iconName(Item item) {
        switch (item) {
            case EDIT: return "tb_pencil";
            case FIT: return "tb_arrow_autofit_width";
            case SEARCH: return "tb_search";
            case TOOLS: return "tb_layout_grid";
            case KEYBOARD: return "tb_keyboard";
            case MERGE: return "tb_arrows_join";
            case FILL_COLOUR: return "tb_color_swatch";
            case FONT_COLOUR: return "tb_letter_a";
            case BOLD: return "tb_bold";
            case DONE: return "tb_check";
            default: return "";
        }
    }
}
