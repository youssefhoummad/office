package com.hyv.excelviewer;

import android.content.Context;
import android.graphics.Canvas;
import android.graphics.Paint;
import android.view.View;

/**
 * The slide layouts his page offers, and the small picture drawn for each one: a 16:9 white card with grey placeholder
 * lines in the places that layout puts its text. The pictures are ours, drawn from the arrangement his app shows, not
 * his app's own artwork.
 *
 * <p>Design only: tapping one says the honest line, because a slide cannot be created yet.
 */
public final class SlideLayouts {

    private SlideLayouts() {}

    /** The page's own words, in his wording. */
    public static final String TITLE = "التخطيط";
    public static final String SECTION = "الشريحة الرئيسية 1";
    public static final String NOTE = "لا يمكن إنشاء شريحة جديدة بعد، فهذه الصفحة للتصميم فقط";

    // What each card puts on the slide.
    static final int TITLE_SLIDE = 0;
    static final int TITLE_AND_CONTENT = 1;
    static final int SECTION_HEADER = 2;
    static final int TWO_CONTENT = 3;
    static final int COMPARISON = 4;
    static final int TITLE_ONLY = 5;
    static final int PICTURE_AND_TEXT = 6;
    static final int CHART_AND_TEXT = 7;

    /** The layouts his picture names, in his order, right to left across each pair. */
    public static final String[] CAPTIONS = {
            "شريحة العنوان",
            "العنوان والمحتوى",
            "عنوان القسم",
            "محتويان",
            "العنوان فقط",
            "مقارنة",
            "صورة مع نص",
            "مخطط مع نص",
    };

    static final int[] KINDS = {
            TITLE_SLIDE, TITLE_AND_CONTENT, SECTION_HEADER, TWO_CONTENT, TITLE_ONLY, COMPARISON,
            PICTURE_AND_TEXT, CHART_AND_TEXT,
    };

    /** One card: a white 16:9 rectangle with its border, and the grey lines of its layout inside it. */
    public static final class Thumb extends View {

        private final int kind;
        private final Paint card = new Paint(Paint.ANTI_ALIAS_FLAG);
        private final Paint border = new Paint(Paint.ANTI_ALIAS_FLAG);
        private final Paint line = new Paint(Paint.ANTI_ALIAS_FLAG);
        private final Paint strong = new Paint(Paint.ANTI_ALIAS_FLAG);
        private final float density;

        public Thumb(Context context, int kind, int cardColour, int borderColour, int lineColour, int strongColour) {
            super(context);
            this.kind = kind;
            density = context.getResources().getDisplayMetrics().density;
            card.setColor(cardColour);
            border.setColor(borderColour);
            border.setStyle(Paint.Style.STROKE);
            border.setStrokeWidth(Math.max(1f, density));
            line.setColor(lineColour);
            line.setStrokeCap(Paint.Cap.ROUND);
            strong.setColor(strongColour);
            strong.setStrokeCap(Paint.Cap.ROUND);
        }

        @Override
        protected void onMeasure(int widthSpec, int heightSpec) {
            int width = MeasureSpec.getSize(widthSpec);
            if (MeasureSpec.getMode(widthSpec) == MeasureSpec.UNSPECIFIED) width = (int) (120 * density);
            int height = Math.round(width * 9f / 16f);
            setMeasuredDimension(width, height);
        }

        @Override
        protected void onDraw(Canvas canvas) {
            float w = getWidth();
            float h = getHeight();
            float radius = 6 * density;
            canvas.drawRoundRect(0, 0, w, h, radius, radius, card);
            float inset = Math.max(1f, density) / 2f;
            canvas.drawRoundRect(inset, inset, w - inset, h - inset, radius, radius, border);

            float pad = w * 0.075f;
            float innerWidth = w - pad * 2;
            float right = w - pad;
            float left = pad;
            float thin = Math.max(1.2f, h * 0.014f);
            float thick = thin * 1.6f;
            line.setStrokeWidth(thin);
            strong.setStrokeWidth(thick);

            switch (kind) {
                case TITLE_SLIDE:
                    float centre = w / 2f;
                    bar(canvas, centre - innerWidth * 0.31f, centre + innerWidth * 0.31f, h * 0.44f, true);
                    bar(canvas, centre - innerWidth * 0.20f, centre + innerWidth * 0.20f, h * 0.60f, false);
                    break;
                case TITLE_AND_CONTENT:
                    bar(canvas, right - innerWidth * 0.50f, right, h * 0.17f, true);
                    for (int i = 0; i < 6; i++) {
                        float width = innerWidth * (i == 2 || i == 5 ? 0.72f : 0.88f);
                        bar(canvas, right - width, right, h * (0.34f + i * 0.105f), false);
                    }
                    break;
                case SECTION_HEADER:
                    bar(canvas, right - innerWidth * 0.45f, right, h * 0.36f, true);
                    bar(canvas, right - innerWidth * 0.62f, right, h * 0.50f, false);
                    bar(canvas, right - innerWidth * 0.50f, right, h * 0.62f, false);
                    break;
                case TWO_CONTENT: {
                    bar(canvas, right - innerWidth * 0.45f, right, h * 0.15f, true);
                    float gap = innerWidth * 0.08f;
                    float column = (innerWidth - gap) / 2f;
                    columnOf(canvas, right, column, 5, h * 0.34f, h * 0.105f, thin);
                    columnOf(canvas, right - column - gap, column, 5, h * 0.34f, h * 0.105f, thin);
                    break;
                }
                case COMPARISON: {
                    bar(canvas, right - innerWidth * 0.45f, right, h * 0.13f, true);
                    float gap = innerWidth * 0.08f;
                    float column = (innerWidth - gap) / 2f;
                    for (int c = 0; c < 2; c++) {
                        float edge = c == 0 ? right : right - column - gap;
                        bar(canvas, edge - column * 0.75f, edge, h * 0.30f, true);
                        for (int i = 0; i < 4; i++) {
                            bar(canvas, edge - column * (i == 3 ? 0.55f : 0.95f), edge,
                                    h * (0.44f + i * 0.11f), false);
                        }
                    }
                    break;
                }
                case PICTURE_AND_TEXT: {
                    bar(canvas, right - innerWidth * 0.45f, right, h * 0.15f, true);
                    // The picture sits on the right, its text beside it on the left, as his card has it.
                    float blockLeft = right - innerWidth * 0.40f;
                    canvas.drawRoundRect(blockLeft, h * 0.30f, right, h * 0.86f, 3 * density, 3 * density, line);
                    pictureMark(canvas, blockLeft, h * 0.30f, right, h * 0.86f);
                    float textWidth = innerWidth * 0.48f;
                    for (int i = 0; i < 5; i++) {
                        float width = textWidth * (i == 4 ? 0.6f : 0.95f);
                        bar(canvas, left, left + width, h * (0.34f + i * 0.11f), false);
                    }
                    break;
                }
                case CHART_AND_TEXT: {
                    bar(canvas, right - innerWidth * 0.45f, right, h * 0.15f, true);
                    // The chart sits on the right, its text beside it on the left, as his card has it.
                    float blockLeft = right - innerWidth * 0.40f;
                    float top = h * 0.30f;
                    float bottom = h * 0.86f;
                    canvas.drawRoundRect(blockLeft, top, right, bottom, 3 * density, 3 * density, line);
                    float[] heights = {0.40f, 0.72f, 0.55f, 0.88f};
                    float slot = (right - blockLeft) / (heights.length + 1f);
                    for (int i = 0; i < heights.length; i++) {
                        float barLeft = blockLeft + slot * (i + 0.55f);
                        float barTop = bottom - (bottom - top) * 0.12f - (bottom - top) * 0.72f * heights[i];
                        canvas.drawRect(barLeft, barTop, barLeft + slot * 0.6f, bottom - (bottom - top) * 0.1f, strong);
                    }
                    float textWidth = innerWidth * 0.48f;
                    for (int i = 0; i < 5; i++) {
                        float width = textWidth * (i == 4 ? 0.6f : 0.95f);
                        bar(canvas, left, left + width, h * (0.34f + i * 0.11f), false);
                    }
                    break;
                }
                case TITLE_ONLY:
                default:
                    bar(canvas, right - innerWidth * 0.45f, right, h * 0.15f, true);
                    break;
            }
        }

        private void columnOf(Canvas canvas, float edge, float column, int count, float top, float step,
                              float width) {
            for (int i = 0; i < count; i++) {
                bar(canvas, edge - column * (i == count - 1 ? 0.6f : 0.95f), edge, top + i * step, false);
            }
        }

        /** The little sun-and-hills mark inside a picture block, so the card reads as a picture at a glance. */
        private void pictureMark(Canvas canvas, float fromX, float fromY, float toX, float toY) {
            float w = toX - fromX;
            float h = toY - fromY;
            Paint mark = new Paint(Paint.ANTI_ALIAS_FLAG);
            mark.setColor(strong.getColor());
            mark.setStyle(Paint.Style.STROKE);
            mark.setStrokeWidth(Math.max(1.2f, h * 0.02f));
            canvas.drawCircle(fromX + w * 0.70f, fromY + h * 0.30f, w * 0.09f, mark);
            android.graphics.Path hills = new android.graphics.Path();
            hills.moveTo(fromX + w * 0.12f, fromY + h * 0.78f);
            hills.lineTo(fromX + w * 0.40f, fromY + h * 0.44f);
            hills.lineTo(fromX + w * 0.62f, fromY + h * 0.78f);
            hills.moveTo(fromX + w * 0.52f, fromY + h * 0.62f);
            hills.lineTo(fromX + w * 0.72f, fromY + h * 0.40f);
            hills.lineTo(fromX + w * 0.88f, fromY + h * 0.62f);
            canvas.drawPath(hills, mark);
        }

        /** One placeholder line, drawn with a rounded cap, thick for a title and thin for body text. */
        private void bar(Canvas canvas, float from, float to, float y, boolean isTitle) {
            canvas.drawLine(from, y, to, y, isTitle ? strong : line);
        }
    }
}
