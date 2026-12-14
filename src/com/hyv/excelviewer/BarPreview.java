package com.hyv.excelviewer;

import android.content.Context;
import android.graphics.Canvas;
import android.graphics.Paint;
import android.view.View;

/**
 * A bar picture of one column of numbers, one bar per row. Positive values rise above the zero line and negative
 * values fall below it, scaled to the largest value. It is drawn on screen only and never saved.
 */
final class BarPreview extends View {
    private static final int BAR = 0xFF217346;
    private static final int AXIS = 0xFF666666;

    private final double[] values;
    private final Paint bar = new Paint(Paint.ANTI_ALIAS_FLAG);
    private final Paint axis = new Paint(Paint.ANTI_ALIAS_FLAG);

    BarPreview(Context context, double[] values) {
        super(context);
        this.values = values.clone();
        bar.setColor(BAR);
        axis.setColor(AXIS);
        axis.setStrokeWidth(2f);
        setMinimumHeight((int) (200 * context.getResources().getDisplayMetrics().density));
        setMinimumWidth((int) (280 * context.getResources().getDisplayMetrics().density));
    }

    @Override
    protected void onDraw(Canvas canvas) {
        super.onDraw(canvas);
        int n = values.length;
        float w = getWidth(), h = getHeight();
        double largest = 0;
        for (double v : values) {
            if (!Double.isNaN(v)) largest = Math.max(largest, Math.abs(v));
        }
        float mid = h / 2f;
        canvas.drawLine(0, mid, w, mid, axis);
        if (n == 0 || largest == 0) return;
        float slot = w / n;
        float barW = slot * 0.7f;
        float half = mid - 6f;
        for (int i = 0; i < n; i++) {
            double v = values[i];
            if (Double.isNaN(v)) continue;
            float len = (float) (Math.abs(v) / largest * half);
            float left = i * slot + (slot - barW) / 2f;
            if (v >= 0) canvas.drawRect(left, mid - len, left + barW, mid, bar);
            else canvas.drawRect(left, mid, left + barW, mid + len, bar);
        }
    }
}
