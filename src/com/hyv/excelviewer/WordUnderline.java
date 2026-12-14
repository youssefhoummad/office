package com.hyv.excelviewer;

import android.text.TextPaint;
import android.text.style.CharacterStyle;

/**
 * One run's underline: the style the file gives it and, when the file gives one, its own colour. Android's own
 * underline is a single line and nothing else, so every w:u value - double, dotted, wave, words only - came out as the
 * same plain line. This span carries the style instead and draws nothing itself: the reading view paints it under the
 * run's own glyphs, in either direction, from the line positions the layout already has.
 */
public final class WordUnderline extends CharacterStyle {

    /** The styles a run can ask for, as the names the file writes after w:u. */
    public static final String SINGLE = "single";
    public static final String WORDS = "words";
    public static final String DOUBLE = "double";
    public static final String THICK = "thick";
    public static final String DOTTED = "dotted";
    public static final String DASH = "dash";
    public static final String DOT_DASH = "dotDash";
    public static final String DOT_DOT_DASH = "dotDotDash";
    public static final String WAVE = "wave";
    public static final String WAVY_DOUBLE = "wavyDouble";
    public static final String DASH_LONG = "dashLong";

    public final String style;
    /** The run's own underline colour, or null to use the colour of the text it sits under. */
    public final Integer colour;

    public WordUnderline(String style, Integer colour) {
        this.style = style == null ? SINGLE : style;
        this.colour = colour;
    }

    /** The style a w:u value asks for. "none" is no underline at all, which the caller checks before making a span. */
    public static String of(String value) {
        if (value == null || value.isEmpty()) return SINGLE;
        if (value.equals(WORDS) || value.equals(DOUBLE) || value.equals(THICK) || value.equals(DOTTED)
                || value.equals(DASH) || value.equals(DOT_DASH) || value.equals(DOT_DOT_DASH)
                || value.equals(WAVE) || value.equals(WAVY_DOUBLE) || value.equals(DASH_LONG)) {
            return value;
        }
        // Every other value the format allows - dashDotHeavy, dashDotDotHeavy, dashLongHeavy, waveHeavy,
        // wavyHeavy - is a heavier form of one of the above: it draws as that style rather than as nothing.
        if (value.startsWith("dashDotDot")) return DOT_DOT_DASH;
        if (value.startsWith("dashDot")) return DOT_DASH;
        if (value.startsWith("dashLong")) return DASH_LONG;
        if (value.startsWith("dash")) return DASH;
        if (value.startsWith("dot")) return DOTTED;
        if (value.startsWith("wavyDouble") || value.startsWith("wavyHeavy")) return WAVY_DOUBLE;
        if (value.startsWith("wave")) return WAVE;
        if (value.startsWith("thick")) return THICK;
        if (value.startsWith("double")) return DOUBLE;
        return SINGLE;
    }

    @Override
    public void updateDrawState(TextPaint tp) {
        // The view draws the line itself: letting Android also draw its single line would put two under one run.
    }
}
