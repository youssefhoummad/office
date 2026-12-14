package com.hyv.excelviewer;

import android.graphics.Canvas;
import android.graphics.ColorFilter;
import android.graphics.Paint;
import android.graphics.PixelFormat;
import android.graphics.Rect;
import android.graphics.drawable.Drawable;

/** A centered circle. The row may stretch its touch target but not the painted circle. */
final class ColourSwatch extends Drawable {
    private final Paint paint = new Paint(Paint.ANTI_ALIAS_FLAG);
    private final int diameter;
    private final int stroke;

    ColourSwatch(int colour, int diameter, int stroke) {
        this.diameter = diameter;
        this.stroke = stroke;
        paint.setColor(colour);
        if (stroke > 0) {
            paint.setStyle(Paint.Style.STROKE);
            paint.setStrokeWidth(stroke);
        }
    }

    @Override public void draw(Canvas canvas) {
        Rect box = getBounds();
        float size = Math.min(diameter, Math.min(box.width(), box.height()));
        if (size > stroke) canvas.drawCircle(box.exactCenterX(), box.exactCenterY(), (size - stroke) / 2, paint);
    }

    @Override public void setAlpha(int alpha) { paint.setAlpha(alpha); invalidateSelf(); }
    @Override public void setColorFilter(ColorFilter filter) { paint.setColorFilter(filter); invalidateSelf(); }
    @Override public int getOpacity() { return PixelFormat.TRANSLUCENT; }
}
