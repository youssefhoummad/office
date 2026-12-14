package com.hyv.excelviewer;

/**
 * The rules of the tools panel in view mode, kept apart from the views so the host tests can check them:
 * how tall the panel may be, which tabs and sections it shows, and which controls the app can already do.
 * A control that is not supported is shown greyed out, in the same place, and tapping it says it is not yet supported.
 */
public final class ToolsPanel {

    private ToolsPanel() {}

    /** The text shown when a greyed control is tapped. */
    public static final String NOT_YET = "غير مدعوم بعد";

    /** The panel is never taller than this share of the screen height, so the sheet stays visible above it. */
    public static final int MAX_PERCENT = 45;

    /** The tabs from left to right, as in the reference; the Home tab is the last one, at the right end. */
    public static final String[] TABS = {"البيانات", "إدراج", "عرض", "الصفحة الرئيسية"};
    public static final int DATA_TAB = 0, INSERT_TAB = 1, VIEW_TAB = 2, HOME_TAB = 3;

    /** The sections of the Home tab, top to bottom, as in the reference. */
    public static final String[] SECTIONS = {
            "تنسيق الخط", "نسخ التنسيق", "لون التعبئة", "محاذاة النص", "حدود",
            "تنسيقات الأرقام", "تنسيق الخلايا", "ضبط الصف والعمود"};

    /** Every control on the panel. */
    public enum Control {
        SUBSCRIPT, SUPERSCRIPT, BOLD, ITALIC, UNDERLINE, STRIKE,
        FONT_NAME, FONT_SIZE_UP, FONT_SIZE_DOWN,
        COLOUR_MORE, COLOUR_BLUE, COLOUR_GREEN, COLOUR_ORANGE, COLOUR_YELLOW, COLOUR_RED, COLOUR_BLACK,
        FORMAT_PAINTER, FILL_COLOUR,
        ALIGN_LEFT, ALIGN_CENTER, ALIGN_RIGHT, ALIGN_TOP, ALIGN_MIDDLE, ALIGN_BOTTOM, INDENT_LESS, INDENT_MORE,
        BORDER_NONE, BORDER_ALL, BORDER_OUTER, BORDER_MORE,
        NUMBER_CURRENCY, NUMBER_PERCENT, NUMBER_COMMA, DECIMAL_LESS, DECIMAL_MORE, NUMBER_MORE,
        CELL_FORMAT_MORE, WRAP, MERGE,
        DELETE_CELL, CELL_STYLE, CELL_CLEAR, CELL_PROTECT, COPY_CELL, PASTE_CELL,
        ROW_ADD, ROW_DELETE, COLUMN_ADD, COLUMN_DELETE,
        // On the screen only: a column wider or narrower, a row taller or shorter, by a fixed step.
        COLUMN_WIDER, COLUMN_NARROWER, ROW_TALLER, ROW_SHORTER,
        TABLE_FILTER,
        KEYBOARD, CLOSE, TAB_HOME, RANGE_MARK, RANGE_CLEAR,
        // View tab
        VIEW_FULL_SCREEN, VIEW_ROTATE, VIEW_FILTER, VIEW_SEARCH, VIEW_TOTALS, VIEW_GO_TO, VIEW_HIGHLIGHT,
        VIEW_FREEZE, VIEW_HIDE_GRID, VIEW_HIDE_HEADINGS, VIEW_SHOW_SHEET, VIEW_DARK_MODE,
        // Insert tab
        INSERT_CELL, INSERT_PICTURE_CELL, INSERT_PICTURE_OVER, INSERT_SHAPE, INSERT_TEXTBOX, INSERT_CHART,
        INSERT_NOTE, INSERT_FUNCTION, INSERT_PIVOT, INSERT_HYPERLINK,
        // Insert tab of a Word file: every item works except the scan, which needs the camera
        WORD_PICTURE, WORD_TABLE, WORD_BLANK_PAGE, WORD_BLANK_PORTRAIT, WORD_BLANK_LANDSCAPE, WORD_NOTE, WORD_TEXTBOX,
        WORD_SHAPE, WORD_SCAN, WORD_BREAKS, WORD_PAGE_NUMBER, WORD_HEADER_FOOTER, WORD_FOOTNOTE, WORD_ENDNOTE,
        // Home tab of a Word file: no fill, which the Word copy cannot take yet, so greyed
        WORD_FILL_NONE,
        // Home tab of a Word file, the new sections: each is greyed for now, with its own reason, and enabled one at a time
        WORD_SCRIPT_MORE, WORD_FONT_MORE, WORD_STYLE_MORE, WORD_STYLE_NORMAL, WORD_STYLE_HEADING3, WORD_STYLE_HEADING2, WORD_STYLE_HEADING1,
        WORD_HIGHLIGHT_MORE, WORD_HIGHLIGHT_NONE, WORD_HIGHLIGHT_YELLOW, WORD_HIGHLIGHT_GREEN, WORD_HIGHLIGHT_CYAN,
        WORD_HIGHLIGHT_MAGENTA,
        WORD_TEXT_DIRECTION, WORD_ALIGN_JUSTIFY, WORD_LINE_SPACING,
        WORD_DIR_RTL, WORD_DIR_LTR,
        WORD_LIST_NONE, WORD_LIST_BULLET, WORD_LIST_HOLLOW, WORD_LIST_NUMBER, WORD_LIST_MORE, WORD_LIST_DECREASE,
        WORD_LIST_INCREASE,
        // View tab of a Word file, as in its reference: the eye protection, the reading progress, the page background,
        // the page turn with the volume buttons, and the three document items (bookmarks, outline, thumbnails).
        // Search, night mode, rotation and the no-colour background work; the rest are greyed with their own reasons.
        WORD_VIEW_EYE, WORD_PAGE_PROGRESS, WORD_BG_MORE, WORD_BG_PEACH, WORD_BG_BLUE, WORD_BG_GREY, WORD_BG_BLACK, WORD_BG_NONE,
        WORD_PAGE_TURN, WORD_BOOKMARK, WORD_OUTLINE, WORD_THUMBNAILS,
        // Data tab
        SORT_ASC, SORT_DESC, DUPLICATES, CONDITIONAL_FORMAT, TEXT_TO_COLUMNS, VALIDATION, AUTO_SUM, DATA_RECALC, DATA_NAME, EXPORT_PDF
    }

    /** The panel height for a screen: the share allowed by the rule, never more. */
    public static int heightPx(int screenHeightPx) {
        if (screenHeightPx <= 0) return 0;
        return screenHeightPx * MAX_PERCENT / 100;
    }

    /**
     * The one plain line shown when a greyed control is tapped: why it does not work here yet.
     * Every control that is not supported has a reason; a supported control has none.
     */
    public static String reason(Control c) {
        if (supported(c)) return "";
        switch (c) {
            case CELL_FORMAT_MORE: return "خيارات تنسيق الخلية الكاملة غير متاحة هنا بعد";
            case DATA_RECALC: return "إعادة الحساب تحتاج محرك حساب، وهي غير مدعومة الآن";
            case WORD_SCAN: return WORD_SCAN_REASON;
            case COLOUR_YELLOW: return "اللون الأصفر للخط غير متاح بعد";
            default: return NOT_YET;
        }
    }

    /** True when the app can do the control now. */
    public static boolean supported(Control c) {
        switch (c) {
            case BOLD: case ITALIC: case UNDERLINE: case STRIKE:
            case ALIGN_TOP: case ALIGN_MIDDLE: case ALIGN_BOTTOM: case FORMAT_PAINTER:
            case FONT_SIZE_UP: case FONT_SIZE_DOWN:
            case COLOUR_MORE: case COLOUR_BLUE: case COLOUR_GREEN: case COLOUR_ORANGE: case COLOUR_RED: case COLOUR_BLACK:
            case BORDER_NONE: case BORDER_ALL: case BORDER_OUTER: case BORDER_MORE:
            case NUMBER_CURRENCY: case NUMBER_PERCENT: case NUMBER_COMMA: case DECIMAL_LESS: case DECIMAL_MORE: case NUMBER_MORE:
            case WRAP: case MERGE:
            case FILL_COLOUR: case ALIGN_LEFT: case ALIGN_CENTER: case ALIGN_RIGHT: case CELL_CLEAR: case INDENT_LESS: case INDENT_MORE:
            case KEYBOARD: case CLOSE: case TAB_HOME: case RANGE_MARK: case RANGE_CLEAR:
            case VIEW_FULL_SCREEN: case VIEW_ROTATE: case VIEW_SEARCH: case VIEW_GO_TO: case VIEW_HIGHLIGHT: case VIEW_HIDE_GRID:
            case SORT_ASC: case SORT_DESC:
            case VIEW_TOTALS: case VIEW_HIDE_HEADINGS: case AUTO_SUM: case VIEW_FREEZE:
            case VIEW_FILTER: case TABLE_FILTER: case DATA_NAME: case VIEW_SHOW_SHEET: case DUPLICATES: case VIEW_DARK_MODE:
            case SUBSCRIPT: case SUPERSCRIPT:
            case INSERT_NOTE: case INSERT_HYPERLINK: case INSERT_PICTURE_CELL: case INSERT_PICTURE_OVER:
            case INSERT_SHAPE: case INSERT_TEXTBOX:
            case FONT_NAME: case CELL_STYLE: case INSERT_CHART: case INSERT_FUNCTION: case CONDITIONAL_FORMAT:
            case ROW_ADD: case ROW_DELETE: case COLUMN_ADD: case COLUMN_DELETE: case DELETE_CELL: case INSERT_CELL:
            case TEXT_TO_COLUMNS: case VALIDATION: case CELL_PROTECT:
            case INSERT_PIVOT: case EXPORT_PDF:
            case COPY_CELL: case PASTE_CELL:
            case COLUMN_WIDER: case COLUMN_NARROWER: case ROW_TALLER: case ROW_SHORTER:
                return true;
            default:
                return false;
        }
    }

    /**
     * True when a tap on the control closes the panel. A pick keeps the panel open on every tab, a greyed control included,
     * except the two picks that need the whole screen: the keyboard (the typing box would sit under the panel) and the
     * screen rotation (the panel's height is set for the screen it opened on, so it must close before the turn).
     * Nothing else closes it; the close icon and the tab strip still do.
     */
    public static boolean closesOnPick(Control c) {
        return supported(c) && (c == Control.KEYBOARD || c == Control.VIEW_ROTATE);
    }

    /** The line shown when a control is greyed because the open file is a Word file, read only. */
    public static final String WORD_REASON = "هذا الأمر لا يعمل مع ملف وورد، والتعديل يقتصر على النص والجداول";

    /** The line shown for the scan item of a Word file, which needs the camera the app does not use yet. */
    public static final String WORD_SCAN_REASON = "مسح النص يحتاج الكاميرا، وهذه الميزة غير متاحة في التطبيق بعد";

    /**
     * True when the app can do the control for the open file. For a Word file the controls the Word copy can take
     * work (every Insert item except the scan, the Home tab's font, colour, highlight, style, paragraph and list items,
     * fill, borders, merge, search, go to a paragraph, full screen, dark mode, rotation, the page background), plus closing;
     * every other control is greyed out there, whatever the sheet rules say.
     */
    public static boolean supportedFor(Control c, boolean word) {
        if (!word) return supported(c);
        switch (c) {
            case CLOSE: case TAB_HOME: case WORD_PICTURE: case WORD_TABLE: case WORD_BLANK_PAGE:
            case WORD_BLANK_PORTRAIT: case WORD_BLANK_LANDSCAPE: case WORD_NOTE: case WORD_TEXTBOX: case WORD_SHAPE:
            case WORD_BREAKS: case WORD_PAGE_NUMBER: case WORD_HEADER_FOOTER: case WORD_FOOTNOTE: case WORD_ENDNOTE:
            case BOLD: case ITALIC: case UNDERLINE: case ALIGN_LEFT: case ALIGN_CENTER: case ALIGN_RIGHT:
            case FONT_SIZE_UP: case FONT_SIZE_DOWN: case FILL_COLOUR: case BORDER_ALL: case MERGE:
            case VIEW_SEARCH: case VIEW_GO_TO: case VIEW_DARK_MODE: case VIEW_ROTATE:
            case VIEW_FULL_SCREEN:
            case WORD_PAGE_PROGRESS: case WORD_BG_PEACH: case WORD_BG_BLUE: case WORD_BG_GREY: case WORD_BG_BLACK:
            case WORD_BG_NONE: case WORD_OUTLINE: case WORD_BOOKMARK:
            // A Word file exports to PDF from its own pages, the same way a workbook does.
            case EXPORT_PDF:
            // The Home tab of a Word file: strike-through, super and subscript, font, colours, highlight, styles,
            // justify, direction, line spacing, and the list kinds and indents, all on the selection or the whole copy
            case STRIKE: case SUPERSCRIPT: case SUBSCRIPT: case WORD_SCRIPT_MORE: case FONT_NAME: case WORD_FONT_MORE:
            case COLOUR_MORE: case COLOUR_BLUE: case COLOUR_GREEN: case COLOUR_ORANGE: case COLOUR_YELLOW: case COLOUR_RED:
            case COLOUR_BLACK: case WORD_HIGHLIGHT_MORE: case WORD_HIGHLIGHT_NONE: case WORD_HIGHLIGHT_YELLOW:
            case WORD_HIGHLIGHT_GREEN: case WORD_HIGHLIGHT_CYAN: case WORD_HIGHLIGHT_MAGENTA:
            case WORD_STYLE_MORE: case WORD_STYLE_NORMAL: case WORD_STYLE_HEADING1: case WORD_STYLE_HEADING2: case WORD_STYLE_HEADING3:
            case WORD_ALIGN_JUSTIFY: case WORD_TEXT_DIRECTION: case WORD_DIR_LTR: case WORD_DIR_RTL: case WORD_LINE_SPACING:
            case WORD_LIST_NONE: case WORD_LIST_BULLET: case WORD_LIST_HOLLOW: case WORD_LIST_NUMBER: case WORD_LIST_MORE:
            case WORD_LIST_DECREASE: case WORD_LIST_INCREASE:
                return true;
            default:
                return false;
        }
    }

    /** The reasons for the greyed items of the View tab of a Word file, one line each. */
    public static final String WORD_EYE_REASON = "حماية العين في ملف وورد غير متاحة بعد";
    public static final String WORD_BG_REASON = "لون خلفية الصفحة في ملف وورد غير متاح بعد";
    public static final String WORD_PAGE_TURN_REASON = "تقليب الصفحات بأزرار مستوى الصوت غير متاح بعد";
    public static final String WORD_THUMBNAILS_REASON = "معاينة الصفحات المصغرة في ملف وورد غير متاحة بعد";

    /** The line shown for a sheet-only View or Home item greyed for a Word file, with its own reason. */
    public static final String WORD_WRAP_REASON = "ملفات وورد تلتف فيها الكلمات والأسطر تلقائيا، فلا حاجة لهذا الأمر";
    public static final String WORD_SHEET_REASON = "هذا الأمر خاص بجداول البيانات، ولا يعمل في ملفات وورد";

    /** The reasons for the greyed Home items of a Word file, by group: each says why that group does not work yet. */
    public static final String WORD_SCRIPT_REASON = "الأحرف العليا والسفلى والمشطوب لا تعمل في ملف وورد بعد";
    public static final String WORD_FONT_REASON = "تغيير نوع الخط أو المزيد من خياراته في ملف وورد غير متاح بعد";
    public static final String WORD_COLOUR_REASON = "تغيير لون الخط في ملف وورد غير متاح بعد";
    public static final String WORD_STYLE_REASON = "أنماط العناوين في ملف وورد غير متاحة بعد";
    public static final String WORD_PAINTER_REASON = "نسخ التنسيق ولصقه في ملف وورد غير متاح بعد";
    public static final String WORD_HIGHLIGHT_REASON = "تمييز النص بالألوان في ملف وورد غير متاح بعد";
    public static final String WORD_PARAGRAPH_REASON = "تنسيق الفقرات واتجاهها في ملف وورد غير متاح بعد";
    public static final String WORD_LIST_REASON = "القوائم والترقيم في ملف وورد غير متاحة بعد";

    /** The reason for a greyed Home item of a Word file in one of the groups above, or null for the generic line. */
    private static String wordGroupReason(Control c) {
        switch (c) {
            case SUPERSCRIPT: case SUBSCRIPT: case STRIKE: case WORD_SCRIPT_MORE:
                return WORD_SCRIPT_REASON;
            case FONT_NAME: case WORD_FONT_MORE:
                return WORD_FONT_REASON;
            case COLOUR_MORE: case COLOUR_BLUE: case COLOUR_GREEN: case COLOUR_ORANGE: case COLOUR_YELLOW: case COLOUR_RED: case COLOUR_BLACK:
                return WORD_COLOUR_REASON;
            case WORD_STYLE_MORE: case WORD_STYLE_NORMAL: case WORD_STYLE_HEADING1: case WORD_STYLE_HEADING2:
            case WORD_STYLE_HEADING3:
                return WORD_STYLE_REASON;
            case FORMAT_PAINTER:
                return WORD_PAINTER_REASON;
            case WORD_HIGHLIGHT_MORE: case WORD_HIGHLIGHT_NONE: case WORD_HIGHLIGHT_YELLOW: case WORD_HIGHLIGHT_GREEN:
            case WORD_HIGHLIGHT_CYAN: case WORD_HIGHLIGHT_MAGENTA:
                return WORD_HIGHLIGHT_REASON;
            case WORD_TEXT_DIRECTION: case WORD_ALIGN_JUSTIFY: case WORD_LINE_SPACING: case WORD_DIR_RTL: case WORD_DIR_LTR:
                return WORD_PARAGRAPH_REASON;
            case WORD_LIST_NONE: case WORD_LIST_BULLET: case WORD_LIST_HOLLOW: case WORD_LIST_NUMBER: case WORD_LIST_MORE:
            case WORD_LIST_DECREASE: case WORD_LIST_INCREASE:
                return WORD_LIST_REASON;
            case WORD_VIEW_EYE: return WORD_EYE_REASON;
            case WORD_BG_MORE:
                return WORD_BG_REASON;
            case WORD_PAGE_TURN: return WORD_PAGE_TURN_REASON;
            case WORD_THUMBNAILS: return WORD_THUMBNAILS_REASON;
            default:
                return null;
        }
    }

    /** The line shown when a greyed control is tapped, for the open file: the Word reason for a Word file. */
    public static String reasonFor(Control c, boolean word) {
        if (supportedFor(c, word)) return "";
        if (word) {
            if (c == Control.WORD_SCAN) return WORD_SCAN_REASON;
            if (c == Control.WRAP) return WORD_WRAP_REASON;
            if (c == Control.VIEW_FREEZE || c == Control.VIEW_HIDE_GRID || c == Control.VIEW_HIDE_HEADINGS) return WORD_SHEET_REASON;
            String group = wordGroupReason(c);
            return group != null ? group : WORD_REASON;
        }
        return reason(c);
    }

    /** True when a tap closes the panel for the open file: only a supported keyboard or rotation pick does. */
    public static boolean closesOnPickFor(Control c, boolean word) {
        if (word) {
            return supportedFor(c, word) && (c == Control.VIEW_ROTATE || c == Control.EXPORT_PDF || c == Control.WORD_BG_PEACH
                    || c == Control.WORD_BG_BLUE || c == Control.WORD_BG_GREY || c == Control.WORD_BG_BLACK
                    || c == Control.WORD_BG_NONE);
        }
        return supportedFor(c, word) && (c == Control.KEYBOARD || c == Control.VIEW_ROTATE);
    }

    /** True when a tab can be opened: all four tabs open, the Home tab first. */
    public static boolean tabSupported(int index) {
        return index >= 0 && index < TABS.length;
    }

    /** The first tab of a Word file: the review tab, shown greyed because the Word copy has no review tools yet. */
    public static final String WORD_REVIEW_TAB = "مراجعة";

    /** The line shown when the greyed review tab of a Word file is tapped. */
    public static final String WORD_REVIEW_REASON = "تبويب المراجعة غير متاح لملفات وورد بعد";

    /** The label of a tab for the open file: a Word file shows the review tab where the data tab is. */
    public static String tabLabel(int index, boolean word) {
        return word && index == DATA_TAB ? WORD_REVIEW_TAB : TABS[index];
    }

    /** True when a tab can be opened for the open file: the review tab of a Word file cannot. */
    public static boolean tabSupportedFor(int index, boolean word) {
        return tabSupported(index) && !(word && index == DATA_TAB);
    }
}
