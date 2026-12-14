package com.hyv.excelviewer.xlsx;

import java.util.HashMap;
import java.util.Map;

/**
 * Bold, font colour and fill colour that the member sets on the screen only. They are shown in the grid
 * and never written into the file. Pure Java, so it can be checked on the host JVM.
 */
public final class ScreenLooks {

    /** Fill colours to pick from. 0 means no fill. */
    public static final int[] FILL_COLOURS = {0, 0xFFFFF176, 0xFFFFCC80, 0xFFA5D6A7, 0xFF90CAF9, 0xFFCE93D8, 0xFFEF9A9A, 0xFFBDBDBD};
    public static final String[] FILL_NAMES = {"بدون لون", "أصفر", "برتقالي", "أخضر", "أزرق", "بنفسجي", "أحمر", "رمادي"};

    /** Font colours to pick from. */
    public static final int[] FONT_COLOURS = {0xFF000000, 0xFFE53935, 0xFF43A047, 0xFF1E88E5, 0xFFFB8C00, 0xFF8E24AA, 0xFF757575, 0xFFFFFFFF};
    public static final String[] FONT_NAMES = {"أسود", "أحمر", "أخضر", "أزرق", "برتقالي", "بنفسجي", "رمادي", "أبيض"};

    /** The screen-only changes for one cell. A null field means the file's own value is shown. */
    public static final class Look {
        public Boolean bold;
        public Integer fontColor;
        public Integer fillColor;
        public Boolean wrap;
        /** "left", "center" or "right"; null keeps the file's alignment. */
        public String halign;
        public Boolean italic, underline, strike;
        /** "top", "center" or "bottom"; null keeps the file's vertical alignment. */
        public String valign;
        /** Font size in points; null keeps the file's size. */
        public Float fontSize;
        /** Indent level 0 to 15 for left or right aligned text; null keeps the file's indent. */
        public Integer indent;
        /** "sub", "super" or "none" on screen only; null keeps the file's (always none). */
        public String script;
        /** A device font family from FONT_FACES; null keeps the file's default face. */
        public String fontFace;
    }

    /** Device font families the screen can show. The first entry ("") is the device default. */
    public static final String[] FONT_FACES = {"", "sans-serif", "serif", "monospace", "sans-serif-condensed"};
    public static final String[] FONT_FACE_NAMES = {"خط الجهاز", "خط بسيط", "خط بأطراف", "خط بعرض ثابت", "خط مضغوط"};

    /** Ready-made looks for the Cell style list. Each one changes only the fields it names. */
    public static final String[] PRESET_NAMES = {"عنوان", "عنوان فرعي", "تمييز بالأصفر", "ملاحظة", "تحذير"};

    public static Look preset(int index) {
        Look p = new Look();
        switch (index) {
            case 0: p.bold = true; p.fontSize = 18f; break;
            case 1: p.bold = true; p.fontSize = 13f; p.fontColor = 0xFF1E88E5; break;
            case 2: p.fillColor = 0xFFFFF176; break;
            case 3: p.italic = true; p.fontColor = 0xFF757575; break;
            case 4: p.bold = true; p.fontColor = 0xFFE53935; p.fillColor = 0xFFEF9A9A; break;
            default: break;
        }
        return p;
    }

    /** Copies every field the source sets into the target. Used for presets and the cell style list. */
    public static void overlay(Look from, Look into) {
        if (from.bold != null) into.bold = from.bold;
        if (from.fontColor != null) into.fontColor = from.fontColor;
        if (from.fillColor != null) into.fillColor = from.fillColor;
        if (from.wrap != null) into.wrap = from.wrap;
        if (from.halign != null) into.halign = from.halign;
        if (from.italic != null) into.italic = from.italic;
        if (from.underline != null) into.underline = from.underline;
        if (from.strike != null) into.strike = from.strike;
        if (from.valign != null) into.valign = from.valign;
        if (from.fontSize != null) into.fontSize = from.fontSize;
        if (from.indent != null) into.indent = from.indent;
        if (from.script != null) into.script = from.script;
        if (from.fontFace != null) into.fontFace = from.fontFace;
    }

    /** The most cells one range change may touch. Bigger ranges are refused, as the workbook refuses them. */
    public static final int MAX_RANGE_CELLS = 20000;

    private final Map<Long, Look> looks = new HashMap<>();

    // Workbook.key takes up to 34 bits (rows go to 2^20, columns to 2^14), so the sheet starts above bit 40.
    static long key(int sheet, int r, int c) {
        return ((long) sheet << 40) | Workbook.key(r, c);
    }

    /** The changes for a cell, or null when there are none. */
    public Look get(int sheet, int r, int c) {
        return looks.get(key(sheet, r, c));
    }

    private Look make(int sheet, int r, int c) {
        return looks.computeIfAbsent(key(sheet, r, c), k -> new Look());
    }

    public void clear() {
        looks.clear();
    }

    /** Bold as shown: the change when there is one, else the file's own bold. */
    public boolean isBold(int sheet, int r, int c, boolean fileBold) {
        Look l = get(sheet, r, c);
        return l != null && l.bold != null ? l.bold : fileBold;
    }

    /** Flips bold for a cell and returns the new state. fileBold is the state shown before the flip. */
    public boolean toggleBold(int sheet, int r, int c, boolean fileBold) {
        boolean now = !isBold(sheet, r, c, fileBold);
        make(sheet, r, c).bold = now;
        return now;
    }

    public void setFontColour(int sheet, int r, int c, int colour) {
        make(sheet, r, c).fontColor = colour;
    }

    /** Sets the fill; 0 means no fill. */
    public void setFillColour(int sheet, int r, int c, int colour) {
        make(sheet, r, c).fillColor = colour;
    }

    /**
     * Applies one change to every cell of a rectangle (corners in any order). Returns false, and changes nothing,
     * when the rectangle is larger than MAX_RANGE_CELLS.
     */
    public boolean setRange(int sheet, int ra, int ca, int rb, int cb, java.util.function.Consumer<Look> change) {
        int r1 = Math.min(ra, rb), r2 = Math.max(ra, rb), c1 = Math.min(ca, cb), c2 = Math.max(ca, cb);
        if ((long) (r2 - r1 + 1) * (c2 - c1 + 1) > MAX_RANGE_CELLS) return false;
        for (int r = r1; r <= r2; r++)
            for (int c = c1; c <= c2; c++) change.accept(make(sheet, r, c));
        return true;
    }

    /** Drops every screen change in a rectangle, so the file's own look shows again. False when the range is too big. */
    public boolean clearRange(int sheet, int ra, int ca, int rb, int cb) {
        int r1 = Math.min(ra, rb), r2 = Math.max(ra, rb), c1 = Math.min(ca, cb), c2 = Math.max(ca, cb);
        if ((long) (r2 - r1 + 1) * (c2 - c1 + 1) > MAX_RANGE_CELLS) return false;
        for (int r = r1; r <= r2; r++)
            for (int c = c1; c <= c2; c++) looks.remove(key(sheet, r, c));
        return true;
    }

    /** The style as shown on screen: the file's style with the changes for this cell applied. Never changes the original. */
    public static Workbook.Style apply(Workbook.Style base, Look look) {
        if (look == null) return base;
        Workbook.Style s = base.copy();
        if (look.bold != null) s.bold = look.bold;
        if (look.fontColor != null) s.fontColor = look.fontColor;
        if (look.fillColor != null) s.fillColor = look.fillColor;
        if (look.wrap != null) s.wrap = look.wrap;
        if (look.halign != null) s.halign = look.halign;
        if (look.italic != null) s.italic = look.italic;
        if (look.underline != null) s.underline = look.underline;
        if (look.strike != null) s.strike = look.strike;
        if (look.valign != null) s.valign = look.valign;
        if (look.fontSize != null) s.fontSize = look.fontSize;
        if (look.indent != null) s.indent = look.indent;
        if (look.script != null) s.script = look.script;
        if (look.fontFace != null) s.fontFace = look.fontFace;
        return s;
    }

    /**
     * Sets a look to the display format of a source cell (font, fill, alignment, wrap), for the format painter.
     * Number formats and borders are not shown on screen, so they are not copied.
     */
    public static void copyLook(Workbook.Style src, Look dst) {
        dst.bold = src.bold;
        dst.italic = src.italic;
        dst.underline = src.underline;
        dst.strike = src.strike;
        dst.fontColor = src.fontColor;
        dst.fillColor = src.fillColor;
        dst.wrap = src.wrap;
        dst.halign = src.halign;
        dst.valign = src.valign;
        dst.fontSize = src.fontSize;
        dst.indent = src.indent;
        dst.script = src.script;
    }
}
