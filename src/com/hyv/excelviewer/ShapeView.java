package com.hyv.excelviewer;

import android.content.Context;
import android.graphics.Bitmap;
import android.graphics.Canvas;
import android.graphics.Color;
import android.graphics.Paint;
import android.graphics.Path;
import android.graphics.RectF;
import android.text.Layout;
import android.text.StaticLayout;
import android.text.TextDirectionHeuristics;
import android.text.TextPaint;
import android.view.View;
import com.hyv.excelviewer.docx.DocxShapes;

/**
 * A drawn shape or text box of a Word file: the preset form with its fill and outline, rotation, and the text inside
 * it. A group draws its shapes at their places. Only drawn; nothing is written to the file.
 */
public final class ShapeView extends View {
    private final DocxShapes.Shape shape;
    /** Pixels per point of the file, including the view's zoom and any shrink to fit the page. */
    private final float scale;
    /** The text colour for text of automatic colour on the page itself. */
    private final int ink;
    private final Paint fillPaint = new Paint(Paint.ANTI_ALIAS_FLAG);
    private final Paint linePaint = new Paint(Paint.ANTI_ALIAS_FLAG);
    private final java.util.Map<DocxShapes.Shape, java.util.List<DrawingGeometry.Layer>> paths = new java.util.IdentityHashMap<>();
    private float drawW;
    private float drawH;

    public ShapeView(Context context, DocxShapes.Shape shape, float scale, int ink) {
        super(context);
        this.shape = shape;
        this.scale = scale;
        this.ink = ink;
        fillPaint.setStyle(Paint.Style.FILL);
        linePaint.setStyle(Paint.Style.STROKE);
        // Word's own join: round unless the file names miter or bevel. A round join is what turns a star's ten sharp
        // points into the scallop his books show.
        linePaint.setStrokeJoin(shape.join == 1 ? Paint.Join.MITER
                : shape.join == 2 ? Paint.Join.BEVEL : Paint.Join.ROUND);
        linePaint.setStrokeCap(Paint.Cap.ROUND);
        // The shape grows to hold its text, as a Word text box set to fit does.
        drawW = Math.max(2, shape.w * scale);
        drawH = Math.max(2, shape.h * scale);
        if (!"group".equals(shape.kind) && shape.hasText()) {
            Layout l = textLayout(shape, drawW);
            if (l != null) drawH = Math.max(drawH, l.getHeight() + (shape.insetT + shape.insetB) * scale);
        }
    }

    private float inset(float unused, float pt) {
        return pt * scale;
    }

    /** The bounding size of the rotated shape. */
    private int[] bounds() {
        double r = Math.toRadians(shape.rot);
        double c = Math.abs(Math.cos(r)), s = Math.abs(Math.sin(r));
        int bw = (int) Math.ceil(drawW * c + drawH * s) + 4;
        int bh = (int) Math.ceil(drawW * s + drawH * c) + 4;
        return new int[] {Math.max(4, bw), Math.max(4, bh)};
    }

    @Override
    protected void onMeasure(int widthSpec, int heightSpec) {
        int[] b = bounds();
        setMeasuredDimension(b[0], b[1]);
    }

    @Override
    protected void onDraw(Canvas canvas) {
        int[] b = bounds();
        canvas.save();
        canvas.translate(b[0] / 2f, b[1] / 2f);
        if (shape.rot != 0) canvas.rotate(shape.rot);
        canvas.translate(-drawW / 2f, -drawH / 2f);
        drawShape(canvas, shape, 0, 0, drawW, drawH, true);
        canvas.restore();
    }

    private final com.hyv.excelviewer.chart.ChartRenderer chartRenderer =
            new com.hyv.excelviewer.chart.ChartRenderer();

    private void drawShape(Canvas canvas, DocxShapes.Shape s, float x, float y, float w, float h, boolean top) {
        if (s.chart != null) {
            // A chart in a page is drawn by the same renderer as a chart in a slide or a sheet.
            canvas.save();
            canvas.translate(x, y);
            chartRenderer.draw(canvas, s.chart, new RectF(0, 0, Math.max(1f, w), Math.max(1f, h)),
                    Math.max(4f, 8f * scale));
            canvas.restore();
            return;
        }
        if ("group".equals(s.kind)) {
            // Each child sits at its own place inside the group, scaled with it.
            for (DocxShapes.Shape c : s.children) {
                float cx = x + c.x * scale, cy = y + c.y * scale, cw = Math.max(1, c.w * scale), ch = Math.max(1, c.h * scale);
                canvas.save();
                if (c.rot != 0) canvas.rotate(c.rot, cx + cw / 2, cy + ch / 2);
                drawShape(canvas, c, cx, cy, cw, ch, false);
                canvas.restore();
            }
            return;
        }
        canvas.save();
        canvas.translate(x, y);
        // A picture that lives inside a group is drawn at its own box inside the group, as Word draws it.
        if ("picture".equals(s.kind) && s.picture != null) {
            Bitmap b = WordPageItems.decodePicture(s.picture, (int) Math.max(4f, Math.max(w, h)));
            if (b != null) {
                fillPaint.setFilterBitmap(true);
                canvas.drawBitmap(b, null, new RectF(0, 0, Math.max(1f, w), Math.max(1f, h)), fillPaint);
            }
            canvas.restore();
            return;
        }
        float stroke = Math.max(1f, s.strokePt * scale);
        linePaint.setStrokeWidth(stroke);
        linePaint.setStrokeJoin(s.join == 1 ? Paint.Join.MITER : s.join == 2 ? Paint.Join.BEVEL : Paint.Join.ROUND);
        // Keep the outline inside the box.
        float pad = s.stroke != null ? stroke / 2f : 0;
        RectF box = new RectF(pad, pad, Math.max(pad + 1, w - pad), Math.max(pad + 1, h - pad));
        if (s.isLine() && (s.presetElement == null || s.arrowStart || s.arrowEnd)) {
            drawLine(canvas, s, box);
        } else {
            Paint fill = s.fill == null ? null : fillPaint;
            Paint line = s.stroke == null ? null : linePaint;
            if (fill != null) fill.setColor(colour(s.fill));
            if (line != null) line.setColor(colour(s.stroke));
            int save = canvas.save();
            if (s.flipH || s.flipV) canvas.scale(s.flipH ? -1 : 1, s.flipV ? -1 : 1, box.centerX(), box.centerY());
            java.util.List<DrawingGeometry.Layer> layers = paths.get(s);
            if (layers == null && s.poly == null) {
                DrawingGeometry geom = s.customElement == null ? DrawingGeometry.preset(getContext(), s.kind)
                        : DrawingGeometry.custom(s.customElement);
                if (geom != null) {
                    java.util.Map<String,String> adjustment = DrawingGeometry.adjustments(s.presetElement);
                    if (!Double.isNaN(s.adj) && !adjustment.containsKey("adj")) adjustment.put("adj", "val " + s.adj);
                    layers = geom.paths(box, adjustment);
                    paths.put(s,layers);
                }
            }
            if (layers != null) DrawingGeometry.draw(canvas,layers,fill,line);
            else {
                Path p = s.poly != null ? polyPath(s.poly, box) : new Path();
                if (s.poly == null) p.addRect(box, Path.Direction.CW);
                if (fill != null) canvas.drawPath(p,fill);
                if (line != null) canvas.drawPath(p,line);
            }
            canvas.restoreToCount(save);
        }
        if (s.hasText()) drawText(canvas, s, w, h);
        canvas.restore();
    }

    /** The outline a pict shape carries itself: its own vertices, scaled into the box. */
    private static Path polyPath(float[] pts, RectF b) {
        Path p = new Path();
        for (int i = 0; i + 1 < pts.length; i += 2) {
            float x = b.left + pts[i] * b.width();
            float y = b.top + pts[i + 1] * b.height();
            if (i == 0) p.moveTo(x, y);
            else p.lineTo(x, y);
        }
        p.close();
        return p;
    }

    private static int colour(String hex) {
        try {
            return Color.parseColor("#" + hex);
        } catch (IllegalArgumentException e) {
            return Color.GRAY;
        }
    }

    private void drawLine(Canvas canvas, DocxShapes.Shape s, RectF b) {
        float x1 = s.flipH ? b.right : b.left, x2 = s.flipH ? b.left : b.right;
        float y1 = s.flipV ? b.bottom : b.top, y2 = s.flipV ? b.top : b.bottom;
        linePaint.setColor(colour(s.stroke == null ? "000000" : s.stroke));
        canvas.drawLine(x1, y1, x2, y2, linePaint);
        if (s.arrowEnd) arrow(canvas, x1, y1, x2, y2);
        if (s.arrowStart) arrow(canvas, x2, y2, x1, y1);
    }

    /** A filled arrowhead at (x2, y2), for a line coming from (x1, y1). */
    private void arrow(Canvas canvas, float x1, float y1, float x2, float y2) {
        double a = Math.atan2(y2 - y1, x2 - x1);
        float len = Math.max(8f * scale, linePaint.getStrokeWidth() * 4f);
        Path p = new Path();
        p.moveTo(x2, y2);
        p.lineTo((float) (x2 - len * Math.cos(a - 0.45)), (float) (y2 - len * Math.sin(a - 0.45)));
        p.lineTo((float) (x2 - len * Math.cos(a + 0.45)), (float) (y2 - len * Math.sin(a + 0.45)));
        p.close();
        fillPaint.setColor(linePaint.getColor());
        canvas.drawPath(p, fillPaint);
    }

    /** The page this box is drawn on, and the page count, for the page fields inside it. */
    private int pageNo;
    private int pageCount;

    private Layout textLayout(DocxShapes.Shape s, float widthPx) {
        int w = Math.max(10, Math.round(widthPx - (s.insetL + s.insetR) * scale));
        boolean byRun = !s.runs.isEmpty() && s.runs.size() == s.text.size();
        CharSequence sb = byRun ? runsOf(s) : plainOf(s);
        TextPaint tp = new TextPaint(Paint.ANTI_ALIAS_FLAG);
        tp.setTextSize(Math.max(6f, s.sizePt * scale));
        tp.setFakeBoldText(s.bold);
        Layout.Alignment al = s.align == 1 ? Layout.Alignment.ALIGN_CENTER
                : s.align == 2 ? Layout.Alignment.ALIGN_OPPOSITE : Layout.Alignment.ALIGN_NORMAL;
        return StaticLayout.Builder.obtain(sb, 0, sb.length(), tp, w)
                .setAlignment(al)
                .setTextDirection(s.rtl ? TextDirectionHeuristics.RTL : TextDirectionHeuristics.FIRSTSTRONG_LTR)
                .build();
    }

    /** The shape's paragraphs as plain words, with a box's page fields filled in. */
    private CharSequence plainOf(DocxShapes.Shape s) {
        StringBuilder sb = new StringBuilder();
        for (int i = 0; i < s.text.size(); i++) {
            if (i > 0) sb.append('\n');
            sb.append(fill(s.text.get(i)));
        }
        return sb;
    }

    /**
     * The shape's paragraphs as runs, each keeping the colour, weight and size the file gives it: a word set in red
     * inside a line of white stays red instead of taking the shape's colour.
     */
    private CharSequence runsOf(DocxShapes.Shape s) {
        android.text.SpannableStringBuilder sb = new android.text.SpannableStringBuilder();
        for (int i = 0; i < s.text.size(); i++) {
            if (i > 0) sb.append('\n');
            for (DocxShapes.Shape.Run r : s.runs.get(i)) {
                int start = sb.length();
                sb.append(r.text);
                int end = sb.length();
                if (end <= start) continue;
                if (r.hex != null) {
                    sb.setSpan(new android.text.style.ForegroundColorSpan(colour(r.hex)), start, end,
                            android.text.Spanned.SPAN_EXCLUSIVE_EXCLUSIVE);
                }
                if (r.bold) {
                    sb.setSpan(new android.text.style.StyleSpan(android.graphics.Typeface.BOLD), start, end,
                            android.text.Spanned.SPAN_EXCLUSIVE_EXCLUSIVE);
                }
                if (r.sizePt > 0f && s.sizePt > 0f && Math.abs(r.sizePt - s.sizePt) > 0.01f) {
                    sb.setSpan(new android.text.style.RelativeSizeSpan(r.sizePt / s.sizePt), start, end,
                            android.text.Spanned.SPAN_EXCLUSIVE_EXCLUSIVE);
                }
            }
        }
        return sb;
    }

    /**
     * The words of a box with its page fields filled in: the page's own number, not the one the file cached, and the
     * number of pages. The digits are the plain ones the file's field asks for, which is what its own cached result
     * holds.
     */
    private String fill(String text) {
        if (text.indexOf(DocxShapes.Shape.PAGE_MARK) < 0 && text.indexOf(DocxShapes.Shape.NUMPAGES_MARK) < 0) return text;
        StringBuilder sb = new StringBuilder(text.length() + 4);
        for (int i = 0; i < text.length(); i++) {
            char ch = text.charAt(i);
            if (ch == DocxShapes.Shape.PAGE_MARK) sb.append(pageNo > 0 ? Integer.toString(pageNo) : "");
            else if (ch == DocxShapes.Shape.NUMPAGES_MARK) sb.append(pageCount > 0 ? Integer.toString(pageCount) : "");
            else sb.append(ch);
        }
        return sb.toString();
    }

    /** The page this box is drawn on and how many pages the file has, for the page fields inside it. */
    public void setPageNumbers(int page, int pages) {
        pageNo = page;
        pageCount = pages;
    }

    private void drawText(Canvas canvas, DocxShapes.Shape s, float w, float h) {
        Layout l = textLayout(s, w);
        if (l == null) return;
        int c;
        if (s.textHex != null) c = colour(s.textHex);
        else if (s.fill != null) c = WordPaper.textOn(colour(s.fill) | 0xFF000000);
        else c = ink;
        l.getPaint().setColor(c);
        canvas.save();
        float dx = s.insetL * scale;
        // The text sits where the box's own anchor puts it: at the top edge unless the box says centre or bottom.
        float dy;
        if (s.vAnchor == 1) dy = Math.max(s.insetT * scale, (h - l.getHeight()) / 2f);
        else if (s.vAnchor == 2) dy = Math.max(s.insetT * scale, h - s.insetB * scale - l.getHeight());
        else dy = s.insetT * scale;
        canvas.translate(dx, dy);
        l.draw(canvas);
        canvas.restore();
    }
}
