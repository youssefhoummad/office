package com.hyv.excelviewer;

import android.text.TextPaint;
import android.text.style.MetricAffectingSpan;

/**
 * The run properties Android does not read for you: the letter spacing a run asks for, and a run raised or lowered off
 * the line at its own size. Both change how the run measures, so both are metric affecting spans, and both leave the
 * paint as they found it when the run ends.
 */
public final class WordRunSpans {

    private WordRunSpans() {
    }

    /** Extra space between the letters of a run, in pixels: w:spacing at the view's zoom and the phone's density. */
    public static final class LetterSpacing extends MetricAffectingSpan {
        private final float px;

        public LetterSpacing(float px) {
            this.px = px;
        }

        @Override
        public void updateMeasureState(TextPaint p) {
            apply(p);
        }

        @Override
        public void updateDrawState(TextPaint p) {
            apply(p);
        }

        private void apply(TextPaint p) {
            if (p == null) return;
            p.setLetterSpacing(px / Math.max(1f, p.getTextSize()));
        }
    }

    /** A run lifted off the line (positive) or dropped below it (negative), in pixels, at its own size. */
    public static final class Baseline extends MetricAffectingSpan {
        private final float px;

        public Baseline(float px) {
            this.px = px;
        }

        @Override
        public void updateMeasureState(TextPaint p) {
            apply(p);
        }

        @Override
        public void updateDrawState(TextPaint p) {
            apply(p);
        }

        private void apply(TextPaint p) {
            if (p == null) return;
            p.baselineShift += Math.round(px);
        }
    }
}
