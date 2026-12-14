package com.hyv.excelviewer.pptx;

import android.content.Context;
import android.graphics.Bitmap;
import android.graphics.BitmapFactory;
import android.graphics.Canvas;
import android.graphics.Color;
import android.graphics.LinearGradient;
import android.graphics.Paint;
import android.graphics.Path;
import android.graphics.RadialGradient;
import android.graphics.RectF;
import android.graphics.Shader;
import android.graphics.Typeface;
import android.text.Layout;
import android.text.SpannableString;
import android.text.Spanned;
import android.text.StaticLayout;
import android.text.TextDirectionHeuristics;
import android.text.TextPaint;
import android.text.style.AbsoluteSizeSpan;
import android.text.style.ForegroundColorSpan;
import android.text.style.MetricAffectingSpan;
import android.text.style.StrikethroughSpan;
import android.text.style.StyleSpan;
import android.text.style.SubscriptSpan;
import android.text.style.SuperscriptSpan;
import android.text.style.UnderlineSpan;
import android.view.View;
import com.hyv.excelviewer.FaceCache;
import com.hyv.excelviewer.DrawingGeometry;
import com.hyv.excelviewer.DrawingStroke;
import com.hyv.excelviewer.FindHits;

/**
 * One slide, drawn the way the phone draws it: the slide's own size, its boxes at their own places, its words in the
 * phone's fonts at the size the file gives them.
 *
 * <p>Nothing is shrunk or widened to fit. A line that does not fit its box is cut at the box's edge, as PowerPoint cuts
 * it, and a face the phone does not have falls back to the phone's own default rather than to a font shipped with the
 * app: the app carries no font of its own.
 */
public final class SlideView extends View {

    private final PptxReader.Slide slide;
    /** Pixels per point. Not final: a pinch on the deck changes it, and every drawing below reads it. */
    private float scale;
    /** How much the deck is zoomed over that scale while drawing, so pictures are drawn sharp at the size shown. */
    private float drawZoom = 1f;
    private final TextPaint textPaint = new TextPaint(TextPaint.ANTI_ALIAS_FLAG);
    private final android.graphics.Paint pictureNotePaint = new android.graphics.Paint(android.graphics.Paint.ANTI_ALIAS_FLAG);
    private final Paint boxPaint = new Paint(Paint.ANTI_ALIAS_FLAG);
    private final Paint linePaint = new Paint(Paint.ANTI_ALIAS_FLAG);
    private Bitmap[] bitmaps;
    /** The width a cached vector picture was drawn at, so a zoomed slide redraws it sharp instead of stretched. */
    private int[] bitmapPx;
    private Bitmap background;

    /**
     * Draws the slide at a new scale: the words, the frames and the pictures all read this one number, so the whole
     * slide grows or shrinks together. The view asks for a new layout as well, because its height follows the scale,
     * and the column that holds it sets that height. Pictures already drawn smaller are drawn again at the new size,
     * so a zoomed slide stays sharp instead of stretched.
     */
    public void setScale(float scale) {
        if (!(scale > 0) || scale == this.scale) return;
        this.scale = scale;
        requestLayout();
        invalidate();
    }

    /** The pixels per point this slide is drawn at, for the harness. */
    public float scaleForTest() {
        return scale;
    }

    /** The zoom the deck is drawn at, so a picture is rendered at the size it is actually shown at. */
    public void setDrawZoom(float z) {
        if (z > 0) drawZoom = z;
    }

    /** Forgets the pictures drawn so far, so the next draw makes them again at the new size. */
    public void clearPictureCache() {
        if (bitmaps != null) java.util.Arrays.fill(bitmaps, null);
        if (bitmapPx != null) java.util.Arrays.fill(bitmapPx, 0);
        invalidate();
    }

    public SlideView(Context context, PptxReader.Slide slide, float scale) {
        super(context);
        this.slide = slide;
        this.scale = scale;
        boxPaint.setStyle(Paint.Style.FILL);
        linePaint.setStyle(Paint.Style.STROKE);
        linePaint.setStrokeJoin(Paint.Join.ROUND);
        linePaint.setStrokeCap(Paint.Cap.ROUND);
        setBackgroundColor(Color.WHITE);
        StringBuilder descriptions=new StringBuilder();
        for(PptxReader.Box box:slide.boxes) if(box.altText!=null&&!box.altText.isEmpty()) {
            if(descriptions.length()>0)descriptions.append('\n');
            if(box.name!=null&&!box.name.isEmpty())descriptions.append(box.name).append(": ");
            descriptions.append(box.altText);
        }
        if(descriptions.length()>0)setContentDescription(descriptions);
    }


    /** Which placeholder is being typed into, or -1. */
    private int selectedPlaceholder = -1;

    /** The colour his own selection frame uses in the rest of the app. */
    private static final int SELECTION_ORANGE = 0xFFD2691E;

    /** The screen's own density, for a frame that is the same thickness on every phone. */
    private final float density = getResources().getDisplayMetrics().density;

    /** The object he has selected, as its position in the slide's shapes, or -1. */
    private int selectedBox = -1;

    /** The angle the object is being turned to, in degrees, while the rotate grip is held. */
    private float previewRot;
    private boolean rotating;

    /** The rotate grip's radius in pixels: the same round grip the frame draws above the top edge. */
    private float gripRadius() {
        return Math.max(6f, 6f * density);
    }

    /** Where the rotate grip sits for the selected object, or null. */
    public float[] rotateGrip() {
        if (slide == null || selectedBox < 0 || selectedBox >= slide.boxes.size()) return null;
        PptxReader.Box box = slide.boxes.get(selectedBox);
        float cx = (box.xPt + box.wPt / 2f) * scale;
        float top = box.yPt * scale - Math.max(12f, 18f * density);
        return new float[]{cx, top};
    }

    /** True when a point is on the rotate grip of the selected object. */
    public boolean onRotateGrip(float x, float y) {
        float[] grip = rotateGrip();
        if (grip == null) return false;
        float r = gripRadius() + Math.max(4f, 6f * density);
        return Math.hypot(x - grip[0], y - grip[1]) <= r;
    }

    /** Turns the selected object to this angle while the finger is on the grip. */
    public void setRotatePreview(float degrees) {
        rotating = true;
        previewRot = degrees;
        invalidate();
    }

    /** The angle the object has been turned to, and whether a turn is in flight. */
    public float rotatePreview() {
        return previewRot;
    }

    public void clearRotatePreview() {
        rotating = false;
        previewRot = 0f;
        invalidate();
    }

    /** The box the corner drag is drawing, in points: {x, y, width, height}, or null when no corner is held. */
    private float[] resizeBox;

    /** Which corner of the frame a point is on, in the order the frame draws them, or -1 when it is on none. */
    public int onCornerHandle(float x, float y) {
        if (slide == null || selectedBox < 0 || selectedBox >= slide.boxes.size()) return -1;
        PptxReader.Box box = slide.boxes.get(selectedBox);
        float left = (box.xPt + dragDxPt) * scale, top = (box.yPt + dragDyPt) * scale;
        float right = left + box.wPt * scale, bottom = top + box.hPt * scale;
        float r = Math.max(8f, 10f * density);
        float[][] corners = {{left, top}, {right, top}, {left, bottom}, {right, bottom}};
        for (int i = 0; i < 4; i++) {
            if (Math.hypot(x - corners[i][0], y - corners[i][1]) <= r) return i;
        }
        return -1;
    }

    /** Draws the box the corner drag is making, before anything is written to the file. */
    public void setResizePreview(float x, float y, float w, float h) {
        resizeBox = new float[]{x, y, w, h};
        invalidate();
    }

    /** The box the corner drag is making, or null. */
    public float[] resizePreview() {
        return resizeBox;
    }

    public void clearResizePreview() {
        resizeBox = null;
        invalidate();
    }

    /** The drag in flight, in points, so the object follows the finger before anything is written to the file. */
    private float dragDxPt, dragDyPt;

    /** How far the selected object has been dragged, in points. */
    public void setDragOffset(float dxPt, float dyPt) {
        dragDxPt = dxPt;
        dragDyPt = dyPt;
        invalidate();
    }

    public float dragDx() {
        return dragDxPt;
    }

    public float dragDy() {
        return dragDyPt;
    }

    /** Ends a drag without keeping it: what the screen does when a gesture is cancelled. */
    public void clearDragOffset() {
        dragDxPt = 0;
        dragDyPt = 0;
        invalidate();
    }

    /** His selection: the object, its frame, the eight handles and the rotate handle above it. */
    public void setSelectedBox(int index) {
        selectedBox = index;
        invalidate();
    }

    /** The object he has selected, for the harness. */
    public int selectedBoxForTest() {
        return selectedBox;
    }

    /** The box under a point, whatever kind it is, or -1: the topmost shape wins, as it does when drawn. */
    public int boxIndexAt(float x, float y) {
        if (slide == null) return -1;
        for (int i = slide.boxes.size() - 1; i >= 0; i--) {
            PptxReader.Box box = slide.boxes.get(i);
            float left = box.xPt * scale, top = box.yPt * scale;
            if (x >= left && x <= left + box.wPt * scale && y >= top && y <= top + box.hPt * scale) return i;
        }
        return -1;
    }

    /** The address a tap at this point opens: the topmost shape there that carries a link, or null. */
    public String linkAt(float x, float y) {
        if (slide == null) return null;
        for (int i = slide.boxes.size() - 1; i >= 0; i--) {
            PptxReader.Box box = slide.boxes.get(i);
            if (box.link == null) continue;
            float left = box.xPt * scale, top = box.yPt * scale;
            if (x >= left && x <= left + box.wPt * scale && y >= top && y <= top + box.hPt * scale) return box.link;
        }
        return null;
    }

    /** The placeholder under a point in this view, by the index the file gives it, or -1. */
    public int placeholderAt(float x, float y) {
        if (slide == null) return -1;
        for (PptxReader.Box box : slide.boxes) {
            if (box.phIdx < 0) continue;
            float left = box.xPt * scale;
            float top = box.yPt * scale;
            if (x >= left && x <= left + box.wPt * scale && y >= top && y <= top + box.hPt * scale) {
                return box.phIdx;
            }
        }
        return -1;
    }

    /** What a placeholder says now, as one line, so the field that edits it starts from its own words. */
    public String placeholderText(int index) {
        if (slide == null) return "";
        StringBuilder out = new StringBuilder();
        for (PptxReader.Box box : slide.boxes) {
            if (box.phIdx != index) continue;
            for (PptxReader.Para para : box.paras) {
                for (PptxReader.Run run : para.runs) {
                    if (out.length() > 0) out.append(' ');
                    out.append(run.text);
                }
            }
        }
        return out.toString();
    }

    /** Marks one placeholder as the one being typed into, and draws it, so the box he picked is the box he sees. */
    public void setSelectedPlaceholder(int index) {
        selectedPlaceholder = index;
        invalidate();
    }

    /** The index of the placeholder marked as being typed into, for the harness. */
    public int selectedPlaceholderForTest() {
        return selectedPlaceholder;
    }

    /** The slide's width in pixels at this scale. */
    public int slideWidthPx(PptxReader.Deck deck) {
        return Math.max(1, Math.round(deck.widthPt * scale));
    }

    /** The slide's height in pixels at this scale. */
    public int slideHeightPx(PptxReader.Deck deck) {
        return Math.max(1, Math.round(deck.heightPt * scale));
    }

    @Override
    protected void onDraw(Canvas canvas) {
        int w = getWidth(), h = getHeight();
        int backgroundColour = slide.background != null ? colour(slide.background) : Color.WHITE;
        canvas.drawColor(backgroundColour);
        if (slide.background2 != null) {
            // A gradient background runs the way the file's own angle says, across the whole slide, or out from its
            // middle when the file draws it as a circle.
            RectF whole = new RectF(0, 0, w, h);
            boxPaint.setShader(slide.backgroundRadial
                    ? radialShader(whole, slide, backgroundColour)
                    : gradientShader(whole, slide, backgroundColour));
            canvas.drawRect(0, 0, w, h, boxPaint);
            boxPaint.setShader(null);
        }
        if (slide.backgroundImage != null) {
            Bitmap bg = background();
            if (bg != null) {
                boxPaint.setFilterBitmap(true);
                canvas.drawBitmap(bg, null, new RectF(0, 0, w, h), boxPaint);
            }
        }
        for (int i = 0; i < slide.boxes.size(); i++) {
            PptxReader.Box box = slide.boxes.get(i);
            if (i == selectedBox && rotating) {
                canvas.save();
                canvas.rotate(previewRot, (box.xPt + box.wPt / 2f) * scale, (box.yPt + box.hPt / 2f) * scale);
                drawBox(canvas, box, i, w, h);
                canvas.restore();
            } else if (i == selectedBox && (dragDxPt != 0f || dragDyPt != 0f)) {
                // The object he is dragging is drawn where his finger is, not where the file still says it is.
                canvas.save();
                canvas.translate(dragDxPt * scale, dragDyPt * scale);
                drawBox(canvas, box, i, w, h);
                canvas.restore();
            } else {
                drawBox(canvas, box, i, w, h);
            }
        }
        if (selectedBox >= 0 && selectedBox < slide.boxes.size()) {
            drawSelection(canvas, slide.boxes.get(selectedBox));
        }
    }

    /** The frame he sees on the object he selected: its outline, eight handles, and the rotate handle above it. */
    private void drawSelection(Canvas canvas, PptxReader.Box box) {
        float bx = box.xPt + dragDxPt, by = box.yPt + dragDyPt, bw = box.wPt, bh = box.hPt;
        if (resizeBox != null) {
            bx = resizeBox[0];
            by = resizeBox[1];
            bw = resizeBox[2];
            bh = resizeBox[3];
        }
        RectF rect = new RectF(bx * scale, by * scale, (bx + bw) * scale, (by + bh) * scale);
        Paint frame = new Paint(Paint.ANTI_ALIAS_FLAG);
        frame.setStyle(Paint.Style.STROKE);
        frame.setStrokeWidth(Math.max(1f, 1.5f * density));
        frame.setColor(SELECTION_ORANGE);
        canvas.drawRect(rect, frame);

        Paint handleFill = new Paint(Paint.ANTI_ALIAS_FLAG);
        handleFill.setStyle(Paint.Style.FILL);
        handleFill.setColor(Color.WHITE);
        Paint handleEdge = new Paint(Paint.ANTI_ALIAS_FLAG);
        handleEdge.setStyle(Paint.Style.STROKE);
        handleEdge.setStrokeWidth(Math.max(1f, 1.5f * density));
        handleEdge.setColor(SELECTION_ORANGE);
        float half = Math.max(4f, 5f * density);
        float[] xs = {rect.left, rect.centerX(), rect.right};
        float[] ys = {rect.top, rect.centerY(), rect.bottom};
        for (float hx : xs) {
            for (float hy : ys) {
                if (hx == rect.centerX() && hy == rect.centerY()) continue;
                RectF handle = new RectF(hx - half, hy - half, hx + half, hy + half);
                canvas.drawRect(handle, handleFill);
                canvas.drawRect(handle, handleEdge);
            }
        }
        // The rotate handle: a short stem up from the top edge to a round grip, as every editor draws it.
        float stem = Math.max(12f, 18f * density);
        float cx = rect.centerX(), top = rect.top - stem;
        canvas.drawLine(cx, rect.top, cx, top, handleEdge);
        canvas.drawCircle(cx, top, half, handleFill);
        canvas.drawCircle(cx, top, half, handleEdge);
    }

    private void drawBox(Canvas canvas, PptxReader.Box box, int index, int w, int h) {
        float l = box.xPt * scale, t = box.yPt * scale;
        float bw = box.wPt * scale, bh = box.hPt * scale;
        boolean flipH=box.flipH,flipV=box.flipV;
        if (selectedBox>=0 && (dragDxPt!=0 || dragDyPt!=0) && (box.fromId!=null || box.toId!=null)) {
            PptxReader.Box moved=slide.boxes.get(selectedBox);
            float x1=l+(flipH?bw:0),y1=t+(flipV?bh:0),x2=l+(flipH?0:bw),y2=t+(flipV?0:bh);
            if(box.fromId!=null&&box.fromId.equals(moved.shapeId)) {x1+=dragDxPt*scale;y1+=dragDyPt*scale;}
            if(box.toId!=null&&box.toId.equals(moved.shapeId)) {x2+=dragDxPt*scale;y2+=dragDyPt*scale;}
            l=Math.min(x1,x2);t=Math.min(y1,y2);bw=Math.abs(x2-x1);bh=Math.abs(y2-y1);flipH=x2<x1;flipV=y2<y1;
        }
        if (box.autoFit && box.vertical == 0 && !box.paras.isEmpty()) {
            // a:spAutoFit: the box grows to hold its words. A 28pt title in a 0.57in box wraps to two lines, and the
            // second line was being clipped away, which lost words the file shows.
            float needWidth = Math.max(8, bw - (box.insetL + box.insetR) * scale);
            float total = 0;
            for (int i = 0; i < box.paras.size(); i++) {
                Layout lay = layout(box.paras.get(i), needWidth, null, false, box.noWrap);
                if (lay != null) total += lay.getHeight();
            }
            float need = total + (box.insetT + box.insetB) * scale;
            if (need > bh) bh = need;
        }
        RectF rect = new RectF(l, t, l + Math.max(1, bw), t + Math.max(1, bh));
        int saved = 0;
        if (box.rot != 0 || flipH || flipV) {
            // The file's own rotation, about the middle of the box, the way PowerPoint turns a shape.
            saved = canvas.save();
            canvas.rotate(box.rot, rect.centerX(), rect.centerY());
            canvas.scale(flipH ? -1 : 1, flipV ? -1 : 1, rect.centerX(), rect.centerY());
        }
        canvas.save(); canvas.translate(l,t);
        drawBoxAt(canvas,box,index,new RectF(0,0,rect.width(),rect.height()));
        canvas.restore();
        if (box.rot != 0 || flipH || flipV) canvas.restoreToCount(saved);
    }

    private static final class CachedPaths {
        final float width,height;
        final java.util.List<DrawingGeometry.Layer> paths;
        final RectF text;
        CachedPaths(RectF box,java.util.List<DrawingGeometry.Layer> paths,RectF text) {
            width=box.width();height=box.height();this.paths=paths;this.text=text;
        }
    }
    private final java.util.Map<PptxReader.Box,CachedPaths> geometryCache =
            new java.util.LinkedHashMap<PptxReader.Box,CachedPaths>(64,.75f,true) {
                @Override protected boolean removeEldestEntry(java.util.Map.Entry<PptxReader.Box,CachedPaths> e) {return size()>256;}
            };

    private java.util.List<DrawingGeometry.Layer> geometry(PptxReader.Box box, RectF rect) {
        CachedPaths cached = geometryCache.get(box);
        if (cached != null && cached.width==rect.width() && cached.height==rect.height()) return cached.paths;
        DrawingGeometry geometry = box.customElement == null ? DrawingGeometry.preset(getContext(), box.kind)
                : DrawingGeometry.custom(box.customElement);
        if (geometry == null) geometry = DrawingGeometry.preset(getContext(), "rect");
        if (geometry == null) return java.util.Collections.emptyList();
        java.util.List<DrawingGeometry.Layer> result=geometry.paths(rect, box.adjustments);
        geometryCache.put(box,new CachedPaths(rect,result,geometry.textBounds(rect,box.adjustments)));
        return result;
    }

    /** Draws a DrawingML box at a caller-owned anchor without changing view, cell, or selection state. */
    public void drawAnchored(Canvas canvas,PptxReader.Box box,RectF pixels) {
        int save=canvas.save();
        canvas.translate(pixels.left,pixels.top);
        RectF local=new RectF(0,0,pixels.width(),pixels.height());
        canvas.rotate(box.rot,local.centerX(),local.centerY());
        canvas.scale(box.flipH?-1:1,box.flipV?-1:1,local.centerX(),local.centerY());
        drawBoxAt(canvas,box,-1,local);
        canvas.restoreToCount(save);
    }


    /** The one line a picture says when this phone cannot decode it. */
    static final String MSG_PICTURE_UNREADABLE = "تعذّر عرض هذه الصورة.";

    /** The one line a SmartArt frame says when the file carries no layout of it that this app can draw. */
    static final String MSG_DIAGRAM_UNREADABLE = "تعذّر عرض رسم SmartArt هنا.";

    private final RectF noteShown = new RectF();
    private final android.graphics.Rect noteClip = new android.graphics.Rect();
    private final android.graphics.Matrix noteMatrix = new android.graphics.Matrix();
    private final android.graphics.Matrix noteInverse = new android.graphics.Matrix();

    /** Writes one line of a box's own note inside its frame, inside the part of the frame the phone shows. */
    private void drawBoxNote(Canvas canvas, RectF rect, String words) {
        float size = Math.max(7f, Math.min(14f, rect.height() * 0.07f));
        pictureNotePaint.setAntiAlias(true);
        pictureNotePaint.setColor(0xFF6B6B6B);
        pictureNotePaint.setTextSize(size);
        pictureNotePaint.setTextAlign(Paint.Align.CENTER);
        // A frame wider than the screen is cut at its edge. A line centred in the whole frame would then sit off
        // screen and read as no line at all, so it is centred in the part of the frame that is actually on screen.
        noteShown.set(canvas.getClipBounds(noteClip) ? noteClip : null);
        noteMatrix.reset();
        canvas.getMatrix(noteMatrix);
        if (noteMatrix.invert(noteInverse)) noteInverse.mapRect(noteShown);
        if (!noteShown.intersect(rect)) noteShown.set(rect);
        float half = pictureNotePaint.measureText(words) / 2f;
        float left = noteShown.left + half + 4f, right = noteShown.right - half - 4f;
        float x = left <= right ? Math.max(left, Math.min(right, rect.centerX())) : noteShown.centerX();
        float top = noteShown.top + size, bottom = noteShown.bottom - 2f;
        float y = top <= bottom ? Math.max(top, Math.min(bottom, rect.centerY() + size * 0.35f)) : noteShown.centerY();
        int save = canvas.save();
        canvas.clipRect(rect);
        canvas.drawText(words, x, y, pictureNotePaint);
        canvas.restoreToCount(save);
    }

    /** Writes that line inside the picture's own frame, small enough to stay in it. */
    private void drawPictureNote(Canvas canvas, RectF rect) {
        drawBoxNote(canvas, rect, MSG_PICTURE_UNREADABLE);
    }


    private final android.graphics.Paint picPaint = new android.graphics.Paint(android.graphics.Paint.ANTI_ALIAS_FLAG);
    private final android.graphics.ColorMatrix picMatrix = new android.graphics.ColorMatrix();
    private final android.graphics.ColorMatrix picStep = new android.graphics.ColorMatrix();

    /**
     * The paint a picture is drawn with when the file asks for a colour change: brightness and contrast, greyscale, a
     * black and white threshold, a two-colour map, and transparency. No change means the plain paint, so a file that
     * asks for nothing draws exactly as it did before.
     */


    /**
     * The picture with one colour made see-through: the file names a colour that stands for the background, and every
     * pixel close to it loses its alpha. A tolerance covers the halo a JPEG leaves round a face, which is why the same
     * colour arrives with small differences instead of exactly.
     */
    private static Bitmap knockOut(Bitmap src, int colour) {
        int fr = (colour >> 16) & 0xFF, fg = (colour >> 8) & 0xFF, fb = colour & 0xFF;
        int w = src.getWidth(), h = src.getHeight();
        // A fresh bitmap, not a copy of the source: a copy of a JPEG keeps its own config, which has no alpha channel,
        // so the cleared pixels came out black instead of see-through. This one always carries alpha.
        Bitmap out = Bitmap.createBitmap(w, h, Bitmap.Config.ARGB_8888);
        Canvas onto = new Canvas(out);
        onto.drawBitmap(src, 0f, 0f, null);
        int[] px = new int[w * h];
        out.getPixels(px, 0, w, 0, 0, w, h);
        for (int i = 0; i < px.length; i++) {
            int c = px[i];
            int r = (c >> 16) & 0xFF, g = (c >> 8) & 0xFF, bl = c & 0xFF;
            if (Math.abs(r - fr) <= 40 && Math.abs(g - fg) <= 40 && Math.abs(bl - fb) <= 40) px[i] = c & 0x00FFFFFF;
        }
        out.setPixels(px, 0, w, 0, 0, w, h);
        return out;
    }

    private final android.graphics.Paint effectPaint = new android.graphics.Paint(android.graphics.Paint.ANTI_ALIAS_FLAG);

    /** Draws the picture as one flat colour, blurred and moved, which is what a shadow or a glow around it is. */

    private final android.graphics.Paint fadePaint = new android.graphics.Paint(android.graphics.Paint.ANTI_ALIAS_FLAG);
    private final java.util.HashMap<String, Bitmap> softCache = new java.util.HashMap<>();

    /**
     * The picture with its own edge softened: the alpha channel is blurred by radius pixels with two running box
     * passes, one across and one down, so every edge inside the picture softens and the colours stay as they are.
     */
    private Bitmap softEdges(Bitmap src, int radius) {
        String key = System.identityHashCode(src) + "r" + radius;
        Bitmap cached = softCache.get(key);
        if (cached != null) return cached;
        int w = src.getWidth(), h = src.getHeight();
        int[] px = new int[w * h];
        src.getPixels(px, 0, w, 0, 0, w, h);
        int[] a = new int[w * h];
        for (int i = 0; i < px.length; i++) a[i] = (px[i] >>> 24);
        int[] tmp = new int[w * h];
        int span = radius * 2 + 1;
        for (int y = 0; y < h; y++) {
            int sum = 0, row = y * w;
            for (int x = -radius; x <= radius; x++) sum += a[row + Math.max(0, Math.min(w - 1, x))];
            for (int x = 0; x < w; x++) {
                tmp[row + x] = sum / span;
                sum -= a[row + Math.max(0, Math.min(w - 1, x - radius))];
                sum += a[row + Math.max(0, Math.min(w - 1, x + radius + 1))];
            }
        }
        for (int x = 0; x < w; x++) {
            int sum = 0;
            for (int y = -radius; y <= radius; y++) sum += tmp[Math.max(0, Math.min(h - 1, y)) * w + x];
            for (int y = 0; y < h; y++) {
                a[y * w + x] = sum / span;
                sum -= tmp[Math.max(0, Math.min(h - 1, y - radius)) * w + x];
                sum += tmp[Math.max(0, Math.min(h - 1, y + radius + 1)) * w + x];
            }
        }
        Bitmap out = Bitmap.createBitmap(w, h, Bitmap.Config.ARGB_8888);
        int[] outPx = new int[px.length];
        for (int i = 0; i < px.length; i++) outPx[i] = (a[i] << 24) | (px[i] & 0x00FFFFFF);
        out.setPixels(outPx, 0, w, 0, 0, w, h);
        if (softCache.size() > 6) softCache.clear();
        softCache.put(key, out);
        return out;
    }

    /**
     * Fades the picture's frame inside the layer it was drawn in: a mask solid in the middle and down to nothing over
     * the last radius points, painted with DST_IN so only the picture's own alpha is cut.
     */
    private void fadeFrame(Canvas canvas, RectF rect, float radius) {
        int w = Math.max(1, Math.round(rect.width())), h = Math.max(1, Math.round(rect.height()));
        int r = Math.max(1, Math.min(Math.round(radius), Math.min(w, h) / 2));
        String key = w + "x" + h + "r" + r;
        Bitmap mask = softCache.get("frame" + key);
        if (mask == null) {
            mask = Bitmap.createBitmap(w, h, Bitmap.Config.ARGB_8888);
            int[] px = new int[w * h];
            for (int y = 0; y < h; y++) {
                int dy = Math.min(y, h - 1 - y);
                for (int x = 0; x < w; x++) {
                    int dx = Math.min(x, w - 1 - x);
                    int d = Math.min(dx, dy);
                    px[y * w + x] = (d >= r ? 255 : Math.round(255f * d / (float) r)) << 24;
                }
            }
            mask.setPixels(px, 0, w, 0, 0, w, h);
            softCache.put("frame" + key, mask);
        }
        fadePaint.setColorFilter(null);
        fadePaint.setAlpha(255);
        fadePaint.setShader(null);
        fadePaint.setXfermode(new android.graphics.PorterDuffXfermode(android.graphics.PorterDuff.Mode.DST_IN));
        canvas.drawBitmap(mask, null, rect, fadePaint);
        fadePaint.setXfermode(null);
    }

    /**
     * The reflection the file asks for: the picture mirrored under itself and faded out over its own length. Drawn
     * before the picture, so the picture sits on top of it as it does on the slide.
     */
    private void drawReflection(Canvas canvas, Bitmap b, android.graphics.Rect src, RectF rect,
            android.graphics.Paint pic, PptxReader.Box box) {
        float length = rect.height() * Math.max(0.1f, Math.min(1f, box.reflEndPos));
        int save = canvas.saveLayer(rect.left, rect.bottom, rect.right, rect.bottom + length, null);
        canvas.save();
        canvas.scale(1f, -1f, 0f, rect.bottom);
        canvas.drawBitmap(b, src, rect, pic);
        canvas.restore();
        float top = Math.max(0f, Math.min(1f, box.reflStartAlpha));
        android.graphics.LinearGradient fade = new android.graphics.LinearGradient(0f, rect.bottom, 0f,
                rect.bottom + length, Math.round(top * 255f) << 24, 0x00000000,
                android.graphics.Shader.TileMode.CLAMP);
        fadePaint.setXfermode(new android.graphics.PorterDuffXfermode(android.graphics.PorterDuff.Mode.DST_IN));
        fadePaint.setShader(fade);
        canvas.drawRect(rect.left, rect.bottom, rect.right, rect.bottom + length, fadePaint);
        fadePaint.setShader(null);
        fadePaint.setXfermode(null);
        canvas.restoreToCount(save);
    }

    private void drawSilhouette(Canvas canvas, Bitmap b, android.graphics.Rect src, RectF rect, int colour,
            float blurPx, float dx, float dy) {
        effectPaint.reset();
        effectPaint.setAntiAlias(true);
        effectPaint.setFilterBitmap(true);
        effectPaint.setColorFilter(new android.graphics.PorterDuffColorFilter(colour,
                android.graphics.PorterDuff.Mode.SRC_IN));
        if (blurPx > 0.4f) {
            effectPaint.setMaskFilter(new android.graphics.BlurMaskFilter(blurPx,
                    android.graphics.BlurMaskFilter.Blur.NORMAL));
        }
        canvas.save();
        canvas.translate(dx, dy);
        canvas.drawBitmap(b, src, rect, effectPaint);
        canvas.restore();
    }

    private android.graphics.Paint picturePaint(PptxReader.Box box) {
        picPaint.setFilterBitmap(true);
        boolean colour = box.picBright != 0f || box.picContrast != 0f || box.picGrey || box.picBilevel > 0f
                || (box.picDuoDark != 0 && box.picDuoLight != 0);
        if (!colour) {
            picPaint.setColorFilter(null);
        } else {
            picMatrix.reset();
            if (box.picBright != 0f || box.picContrast != 0f) {
                float k = 1f + box.picContrast;
                float t = box.picBright * 255f + 128f - 128f * k;
                picStep.set(new float[] {
                        k, 0, 0, 0, t,
                        0, k, 0, 0, t,
                        0, 0, k, 0, t,
                        0, 0, 0, 1, 0});
                picMatrix.postConcat(picStep);
            }
            if (box.picGrey) {
                picStep.setSaturation(0f);
                picMatrix.postConcat(picStep);
            }
            if (box.picBilevel > 0f) {
                // Black and white only: the threshold lands on the picture's brightness, so the greys go first and the
                // two ends are pure black and pure white. Thresholded per channel instead, the four quarters came out
                // as saturated red, green, blue and yellow, which is not what the file asks for.
                picStep.setSaturation(0f);
                picMatrix.postConcat(picStep);
                float k = 64f, t = box.picBilevel * 255f;
                picStep.set(new float[] {
                        k, 0, 0, 0, -k * t + 127.5f,
                        0, k, 0, 0, -k * t + 127.5f,
                        0, 0, k, 0, -k * t + 127.5f,
                        0, 0, 0, 1, 0});
                picMatrix.postConcat(picStep);
            }
            if (box.picDuoDark != 0 && box.picDuoLight != 0) {
                float[] dark = channels(box.picDuoDark), light = channels(box.picDuoLight);
                float[] m = new float[20];
                for (int c = 0; c < 3; c++) {
                    float d = light[c] - dark[c];
                    m[c * 5] = d * 0.2126f;
                    m[c * 5 + 1] = d * 0.7152f;
                    m[c * 5 + 2] = d * 0.0722f;
                    m[c * 5 + 3] = 0f;
                    m[c * 5 + 4] = dark[c] * 255f;
                }
                m[15] = 0f; m[16] = 0f; m[17] = 0f; m[18] = 1f; m[19] = 0f;
                picStep.set(m);
                picMatrix.postConcat(picStep);
            }
            picPaint.setColorFilter(new android.graphics.ColorMatrixColorFilter(picMatrix));
        }
        picPaint.setAlpha(Math.round(Math.max(0f, Math.min(1f, box.picAlpha)) * 255f));
        return picPaint;
    }

    /** A colour's three channels as 0..1. */
    private static float[] channels(int argb) {
        return new float[] {
                ((argb >> 16) & 0xFF) / 255f, ((argb >> 8) & 0xFF) / 255f, (argb & 0xFF) / 255f};
    }

    private void drawBoxAt(Canvas canvas, PptxReader.Box box, int index, RectF rect) {
        if (box.note != null) {
            drawBoxNote(canvas, rect, box.note);
            return;
        }
        if (box.chart != null || box.chartType != null) {
            drawChart(canvas, box, rect);
            return;
        }
        if (box.picture != null || box.pictureSvg != null) {
            Bitmap b = bitmap(index, box, rect);
            if (b == null) {
                // The file carries a picture this phone cannot decode (TIFF, SVG, EMF, WMF, or damaged bytes). It says
                // so in one line instead of leaving an empty frame, which reads as a blank picture.
                drawPictureNote(canvas, rect);
                return;
            }
            if (b != null) {
                boxPaint.setFilterBitmap(true);
                android.graphics.Paint pic = picturePaint(box);
                // The part of the picture the file shows: a:srcRect cuts a fraction off each side.
                android.graphics.Rect src = new android.graphics.Rect(
                        Math.round(b.getWidth() * box.cropL), Math.round(b.getHeight() * box.cropT),
                        Math.round(b.getWidth() * (1 - box.cropR)), Math.round(b.getHeight() * (1 - box.cropB)));
                if (src.width() < 1 || src.height() < 1) src = new android.graphics.Rect(0, 0, b.getWidth(), b.getHeight());
                // A picture that fills a shape is cut to that shape: the ellipse, the rounded rectangle or whatever the
                // file's geometry is, not the box around it. The outline is then drawn over the picture, never instead.
                Path clip = DrawingGeometry.silhouette(geometry(box,rect));
                // A shadow and a glow sit behind the picture, in its own frame, so the shape that casts them is the
                // picture's own silhouette and not the box around it.
                if (box.shdwColour != 0) {
                    float d = box.shdwDistPt * scale;
                    double a = Math.toRadians(box.shdwDirDeg);
                    drawSilhouette(canvas, b, src, rect, box.shdwColour,
                            box.shdwBlurPt * scale * 0.5f, (float) (Math.cos(a) * d), (float) (Math.sin(a) * d));
                }
                if (box.glowColour != 0 && box.glowRadPt > 0f) {
                    float r = Math.max(1f, box.glowRadPt * scale * 0.5f);
                    for (int pass = 0; pass < 3; pass++) {
                        int alpha = ((box.glowColour >>> 24) & 0xFF) / 3;
                        int c = (alpha << 24) | (box.glowColour & 0x00FFFFFF);
                        drawSilhouette(canvas, b, src, rect, c, r * (1f + pass * 0.6f), 0f, 0f);
                    }
                }
                pic.setMaskFilter(null);
                if (box.reflEndPos > 0f) {
                    drawReflection(canvas, b, src, rect, pic, box);
                }
                if (box.softEdgePt > 0f) {
                    // A soft edge is built here, not asked of the platform's blur, which drew nothing at all. Two
                    // things are softened, because a picture can put its edge either place: its own alpha channel,
                    // blurred so an edge drawn inside the picture softens too, and its frame, faded so a picture that
                    // fills its frame edge to edge gets the same soft edge as the file asks for.
                    Bitmap soft = softEdges(b, Math.max(1, Math.round(box.softEdgePt * scale)));
                    int save = canvas.saveLayer(rect.left, rect.top, rect.right, rect.bottom, null);
                    canvas.save();
                    canvas.clipPath(clip);
                    canvas.drawBitmap(soft, src, rect, pic);
                    canvas.restore();
                    fadeFrame(canvas, rect, box.softEdgePt * scale);
                    canvas.restoreToCount(save);
                } else {
                    canvas.save();
                    canvas.clipPath(clip);
                    canvas.drawBitmap(b, src, rect, pic);
                    canvas.restore();
                }
                // A picture keeps the outline the file gives it, on any shape: a red frame round a rectangle, a blue
                // one round an ellipse. Before this the outline was drawn only for the non-rectangular shapes, so a
                // bordered picture looked unbordered.
                if (box.stroke != null) {
                    android.graphics.Paint.Style was = linePaint.getStyle();
                    linePaint.setStyle(android.graphics.Paint.Style.STROKE);
                    linePaint.setStrokeWidth(Math.max(1f, box.strokePt * scale));
                    linePaint.setColor(colour(box.stroke));
                    canvas.drawPath(clip, linePaint);
                    linePaint.setStyle(was);
                }
            }
            return;
        }
        if (box.fill != null || box.stroke != null || box.line) {
            Paint fill = box.fill == null || box.line ? null : boxPaint;
            Paint line = box.stroke == null && !box.line ? null : linePaint;
            if (fill != null) {
                fill.setColor(colour(box.fill));
                fill.setAlpha(Math.round(255*box.fillAlpha));
                if (box.fill2 != null) {
                    int c1=colour(box.fill),c2=colour(box.fill2);
                    fill.setShader(box.radial ? new RadialGradient(rect.centerX(),rect.centerY(),Math.max(1,(float)Math.hypot(rect.width()/2,rect.height()/2)),c1,c2,Shader.TileMode.CLAMP)
                            : gradientShader(rect,c1,c2,box.gradientAngle));
                } else if (box.pattern != null) fill.setShader(pattern(box));
            }
            if (line != null) {
                DrawingStroke.apply(line,box.dash,box.cap,box.join,Math.max(.5f,box.strokePt * scale));
                line.setColor(box.stroke == null ? Color.BLACK : colour(box.stroke));
            }
            java.util.List<DrawingGeometry.Layer> layers=geometry(box,rect);
            if (box.reflectionExtent > 0 && fill != null && rect.width() * rect.height() < 4000000) {
                float top = rect.bottom + box.reflectionDistance*scale;
                float end = top + rect.height()*box.reflectionExtent;
                int mirror = canvas.saveLayer(rect.left,top,rect.right,end,null);
                int transform=canvas.save();
                canvas.translate(0,2*rect.bottom+box.reflectionDistance*scale);
                canvas.scale(1,-1);
                DrawingGeometry.draw(canvas,layers,fill,line);
                canvas.restoreToCount(transform);
                Paint mask=new Paint();
                mask.setShader(new LinearGradient(0,top,0,end,
                        Color.argb(Math.round(255*box.reflectionStartAlpha),0,0,0),
                        Color.argb(Math.round(255*box.reflectionEndAlpha),0,0,0),Shader.TileMode.CLAMP));
                mask.setXfermode(new android.graphics.PorterDuffXfermode(android.graphics.PorterDuff.Mode.DST_IN));
                canvas.drawRect(rect.left,top,rect.right,end,mask);
                canvas.restoreToCount(mirror);
            }
            if(box.shadow!=null || box.glow!=null) {
                Path silhouette=DrawingGeometry.silhouette(layers);
                Paint effect=new Paint(Paint.ANTI_ALIAS_FLAG);
                if(box.shadow!=null) {
                    effect.setColor(colour(box.shadow));effect.setAlpha(box.shadowAlpha);
                    if(box.shadowBlur>0)effect.setMaskFilter(new android.graphics.BlurMaskFilter(Math.max(.5f,box.shadowBlur*scale/2),android.graphics.BlurMaskFilter.Blur.NORMAL));
                    canvas.save();canvas.translate(box.shadowX*scale,box.shadowY*scale);
                    canvas.drawPath(silhouette,effect);canvas.restore();
                }
                if(box.glow!=null&&box.glowBlur>0) {
                    effect.setColor(colour(box.glow));effect.setAlpha(box.glowAlpha);
                    effect.setStyle(Paint.Style.FILL_AND_STROKE);effect.setStrokeWidth(box.glowBlur*scale*.55f);
                    effect.setMaskFilter(new android.graphics.BlurMaskFilter(Math.max(.5f,box.glowBlur*scale/2),android.graphics.BlurMaskFilter.Blur.NORMAL));
                    canvas.drawPath(silhouette,effect);
                }
            }
            if(fill!=null&&box.softBlur>0)fill.setMaskFilter(new android.graphics.BlurMaskFilter(Math.max(.5f,box.softBlur*scale/2),android.graphics.BlurMaskFilter.Blur.NORMAL));
            if(line!=null&&box.softBlur>0)line.setMaskFilter(new android.graphics.BlurMaskFilter(Math.max(.5f,box.softBlur*scale/2),android.graphics.BlurMaskFilter.Blur.NORMAL));
            if (line != null && "dbl".equals(box.compound)) {
                canvas.saveLayer(rect.left-2*line.getStrokeWidth(),rect.top-2*line.getStrokeWidth(),rect.right+2*line.getStrokeWidth(),rect.bottom+2*line.getStrokeWidth(),null);
                DrawingGeometry.draw(canvas,layers,null,line);
                Paint gap=new Paint(line); gap.setStrokeWidth(line.getStrokeWidth()/3);
                gap.setXfermode(new android.graphics.PorterDuffXfermode(android.graphics.PorterDuff.Mode.DST_OUT));
                DrawingGeometry.draw(canvas,layers,null,gap); canvas.restore();
                DrawingGeometry.draw(canvas,layers,fill,null);
                // Paint the center separately only for no-fill outlines; filled compound styles need inset clipping.
            } else DrawingGeometry.draw(canvas,layers,fill,line);
            if (line != null) {
                DrawingStroke.markers(canvas,DrawingGeometry.silhouette(layers),line,box.head,box.tail);
                line.setPathEffect(null);line.setMaskFilter(null);
            }
            if (fill != null) {fill.setShader(null);fill.setMaskFilter(null);}
        }
        if (box.phIdx >= 0 && box.phIdx == selectedPlaceholder) {
            Paint mark = new Paint(Paint.ANTI_ALIAS_FLAG);
            mark.setStyle(Paint.Style.STROKE);
            mark.setStrokeWidth(Math.max(2f, 2 * scale));
            mark.setColor(0xFFFF8A00);
            canvas.drawRect(rect, mark);
        }
        if (!box.paras.isEmpty()) {
            CachedPaths cached=geometryCache.get(box);
            RectF textBounds=cached==null?rect:cached.text;
            drawWords(canvas,box,textBounds,index);
        }
        else if (box.phType != null) drawPlaceholderPrompt(canvas, box, rect);
    }

    /**
     * The outline of a preset shape inside its box. The presets a document actually uses are drawn here; a name not known
     * falls back to the rectangle, which is the box the file gives anyway.
     */
    /**
     * A slide's radial background: it starts where the file puts the centre, which the theme can place outside the
     * slide, and runs out to the farthest corner the way PowerPoint draws a circle gradient.
     */

    /**
     * An empty placeholder, drawn the way PowerPoint draws it before anything is typed: the box, faint, and the line
     * that names what goes in it. The words are not in the file - a file records the placeholder's kind, and every
     * program words the line itself - so the kind picks the line here too, which is what makes two layouts look
     * different the moment a slide appears.
     */
    private void drawPlaceholderPrompt(Canvas canvas, PptxReader.Box box, RectF rect) {
        if (rect.width() < 8 * scale || rect.height() < 6 * scale) return;
        Paint box2 = new Paint(Paint.ANTI_ALIAS_FLAG);
        box2.setStyle(Paint.Style.STROKE);
        box2.setStrokeWidth(Math.max(1f, scale));
        // Dashed, as his own edit screen draws an empty placeholder, and a mid grey that reads on a dark slide and on
        // a light one, so the prompt never disappears into the background.
        box2.setColor(0xAA9A9A9A);
        box2.setPathEffect(new android.graphics.DashPathEffect(new float[]{4 * scale, 3 * scale}, 0));
        canvas.drawRect(rect, box2);
        String line = promptFor(box.phType);
        if (line == null) return;
        Paint paint = new Paint(Paint.ANTI_ALIAS_FLAG);
        paint.setTextSize(Math.max(9f, Math.min(16f, rect.height() * 0.16f) * scale));
        paint.setColor(0xCC9A9A9A);
        // A title's line sits in the middle of its box; a content box puts it at the top, on the right, with the mark
        // of a first-level bullet, which is how his own edit screen draws an empty placeholder.
        boolean content = "body".equals(box.phType) || "obj".equals(box.phType);
        if (content) {
            paint.setTextAlign(Paint.Align.RIGHT);
            float x = rect.right - 8 * scale;
            float y = rect.top + paint.getTextSize() * 1.4f;
            canvas.drawText("• " + line, x, y, paint);
        } else {
            paint.setTextAlign(Paint.Align.CENTER);
            canvas.drawText(line, rect.centerX(), rect.centerY() + paint.getTextSize() * 0.35f, paint);
        }
    }

    /** The line a placeholder kind carries, in the words PowerPoint uses for it. */
    private static String promptFor(String type) {
        if (type == null) return null;
        switch (type) {
            case "title":
            case "ctrTitle":
                return "انقر نقراً مزدوجاً لإضافة عنوان";
            case "subTitle":
                return "انقر نقراً مزدوجاً لإضافة عنوان فرعي";
            case "body":
            case "obj":
                return "انقر نقراً مزدوجاً لإضافة نص";
            case "pic":
                return "انقر نقراً مزدوجاً لإضافة صورة";
            case "chart":
                return "انقر نقراً مزدوجاً لإضافة مخطط";
            case "tbl":
                return "انقر نقراً مزدوجاً لإضافة جدول";
            case "dgm":
                return "انقر نقراً مزدوجاً لإضافة رسم SmartArt";
            case "media":
            case "clipArt":
                return "انقر نقراً مزدوجاً لإضافة وسائط";
            default:
                return null;
        }
    }

    /** A run's own face, applied to the paint as a face rather than as a family name. */
    private static final class Face extends MetricAffectingSpan {
        private final Typeface face;

        Face(Typeface face) {
            this.face = face;
        }

        @Override
        public void updateDrawState(TextPaint paint) {
            paint.setTypeface(face);
        }

        @Override
        public void updateMeasureState(TextPaint paint) {
            paint.setTypeface(face);
        }
    }

    private static Shader radialShader(RectF rect, PptxReader.Slide slide, int first) {
        float cx = rect.left + slide.backgroundCentreX * rect.width();
        float cy = rect.top + slide.backgroundCentreY * rect.height();
        float radius = 1f;
        for (float x : new float[] { rect.left, rect.right }) {
            for (float y : new float[] { rect.top, rect.bottom }) {
                radius = Math.max(radius, (float) Math.hypot(x - cx, y - cy));
            }
        }
        return new RadialGradient(cx, cy, radius, first, colour(slide.background2), Shader.TileMode.CLAMP);
    }

    /** A slide's gradient background, from every stop the file gives, along the angle the file gives. */
    private static Shader gradientShader(RectF rect, PptxReader.Slide slide, int first) {
        int count = slide.backgroundStops.size();
        if (count < 2 || count != slide.backgroundStopPositions.size()) {
            return gradientShader(rect, first, colour(slide.background2), slide.backgroundAngle);
        }
        int[] colours = new int[count];
        float[] positions = new float[count];
        for (int i = 0; i < count; i++) {
            colours[i] = colour(slide.backgroundStops.get(i));
            positions[i] = slide.backgroundStopPositions.get(i);
        }
        // Android wants positions that rise from 0 to 1; a file that writes them out of order keeps its first and last.
        positions[0] = 0f;
        positions[count - 1] = 1f;
        for (int i = 1; i < count - 1; i++) {
            if (positions[i] < positions[i - 1]) positions[i] = positions[i - 1];
            if (positions[i] > 1f) positions[i] = 1f;
        }
        double rad = Math.toRadians(slide.backgroundAngle);
        float dx = (float) Math.cos(rad), dy = (float) Math.sin(rad);
        float half = Math.abs(rect.width() * dx) / 2f + Math.abs(rect.height() * dy) / 2f;
        if (half < 0.5f) half = 0.5f;
        float cx = rect.centerX(), cy = rect.centerY();
        return new LinearGradient(cx - dx * half, cy - dy * half, cx + dx * half, cy + dy * half,
                colours, positions, Shader.TileMode.CLAMP);
    }

    /** A linear gradient across a box at the file's own angle, in degrees clockwise from the x axis. */
    private static Shader gradientShader(RectF rect, int from, int to, float angleDeg) {
        double rad = Math.toRadians(angleDeg);
        float dx = (float) Math.cos(rad), dy = (float) Math.sin(rad);
        float half = Math.abs(rect.width() * dx) / 2f + Math.abs(rect.height() * dy) / 2f;
        if (half < 0.5f) half = 0.5f;
        float cx = rect.centerX(), cy = rect.centerY();
        return new LinearGradient(cx - dx * half, cy - dy * half, cx + dx * half, cy + dy * half,
                from, to, Shader.TileMode.CLAMP);
    }

    /** The colour a chart's series or slice takes: its own, then the deck's theme accents, then a plain blue. */
    private int seriesColour(PptxReader.Box box, int index) {
        if (index < box.chartSeriesColours.size()) {
            String hex = box.chartSeriesColours.get(index);
            if (hex != null) return colour(hex);
        }
        if (!box.chartPalette.isEmpty()) {
            return colour(box.chartPalette.get(index % box.chartPalette.size()));
        }
        return 0xFF4E79A7;
    }

    /** The colour of one pie slice: the point's own, else the series' colour stepped through the theme accents. */
    private int pointColour(PptxReader.Box box, int index) {
        if (index < box.chartPointColours.size()) {
            String hex = box.chartPointColours.get(index);
            if (hex != null) return colour(hex);
        }
        // A pie colours its slices from the theme's accents in order, not from one series colour.
        if (!box.chartPalette.isEmpty()) return colour(box.chartPalette.get(index % box.chartPalette.size()));
        return seriesColour(box, index);
    }

    /** The step PowerPoint would pick for a value axis: 1, 2, 2.5 or 5 times a power of ten. */
    private static float axisStep(float max) {
        if (max <= 0) return 1;
        double raw = max / 5.0;
        double magnitude = Math.pow(10, Math.floor(Math.log10(raw)));
        double scaled = raw / magnitude;
        double step = scaled <= 1 ? 1 : scaled <= 2 ? 2 : scaled <= 2.5 ? 2.5 : scaled <= 5 ? 5 : 10;
        return (float) (step * magnitude);
    }

    /**
     * A chart drawn from the values the file caches: bars, a line, or a pie, with the value axis, the category labels and
     * a legend. The frame is the box the slide gives the chart, so it sits where the slide puts it.
     */
    private final com.hyv.excelviewer.chart.ChartRenderer chartRenderer =
            new com.hyv.excelviewer.chart.ChartRenderer();

    /** A chart, drawn by the one shared renderer every view uses. */
    private void drawChart(Canvas canvas, PptxReader.Box box, RectF rect) {
        if (box.chart == null) return;
        chartRenderer.draw(canvas, box.chart, rect, Math.max(5f, 8f * scale));
    }


    /** A value as a label: whole numbers bare, fractions to one place. */
    private static String fmt(float value) {
        if (Math.abs(value - Math.round(value)) < 0.001f) return String.valueOf(Math.round(value));
        return String.format(java.util.Locale.ROOT, "%.1f", value);
    }

    private java.util.Map<Integer, java.util.Map<Integer, java.util.List<FindHits.Hit>>> findMarks;
    private int findBoxAt = -1, findParaAt = -1, findHitAt = -1;

    /** Sets the marks of this slide, or clears them when marks is null. */
    public void setFindMarks(java.util.Map<Integer, java.util.Map<Integer, java.util.List<FindHits.Hit>>> marks,
                             int box, int para, int hit) {
        findMarks = marks;
        findBoxAt = box;
        findParaAt = para;
        findHitAt = hit;
        invalidate();
    }

    /** True when this view carries search marks, for the harness. */
    public boolean hasFindMarks() {
        return findMarks != null && !findMarks.isEmpty();
    }

    /** Background spans follow the same visual runs that draw the glyphs, even at bidi and line boundaries. */
    private void applyFindMarks(SpannableString text, PptxReader.Para para, java.util.List<FindHits.Hit> hits,
                                boolean current) {
        if (hits == null) return;
        for (int k = 0; k < hits.size(); k++) {
            FindHits.Hit hit = hits.get(k);
            int start = layoutOffset(para, hit.start, false);
            int end = layoutOffset(para, hit.end, true);
            if (start < 0 || end <= start || end > text.length()) continue;
            int colour = current && k == findHitAt ? 0xFFFFC400 : 0xFFFFF3A3;
            text.setSpan(new android.text.style.BackgroundColorSpan(colour), start, end,
                    Spanned.SPAN_EXCLUSIVE_EXCLUSIVE);
        }
    }

    private final java.util.Map<String,Shader> patterns=new java.util.HashMap<>();
    private Shader pattern(PptxReader.Box box) {
        if (!"wdUpDiag".equals(box.pattern) && !"ltUpDiag".equals(box.pattern) && !"dkUpDiag".equals(box.pattern)) return null;
        String key=box.pattern+box.fill+box.patternBackground;
        Shader previous=patterns.get(key);
        if(previous!=null)return previous;
        int size=Math.max(3,Math.round(scale*2));
        Bitmap tile=Bitmap.createBitmap(size,size,Bitmap.Config.ARGB_8888);
        Canvas canvas=new Canvas(tile); canvas.drawColor(box.patternBackground==null?Color.WHITE:colour(box.patternBackground));
        Paint ink=new Paint(Paint.ANTI_ALIAS_FLAG);ink.setColor(colour(box.fill));ink.setStrokeWidth(Math.max(.6f,scale*.4f));
        canvas.drawLine(0,size,size,0,ink); canvas.drawLine(-1,1,1,-1,ink);canvas.drawLine(size-1,size+1,size+1,size-1,ink);
        Shader shader=new android.graphics.BitmapShader(tile,Shader.TileMode.REPEAT,Shader.TileMode.REPEAT);
        if (patterns.size()<64) patterns.put(key,shader);
        return shader;
    }

    private void drawWords(Canvas canvas, PptxReader.Box box, RectF rect, int index) {
        int corner = canvas.save();
        if (box.vertical != 0) {
            canvas.rotate(box.vertical,rect.centerX(),rect.centerY());
            rect=new RectF(rect.centerX()-rect.height()/2,rect.centerY()-rect.width()/2,
                    rect.centerX()+rect.height()/2,rect.centerY()+rect.width()/2);
        }
        float insetL = box.insetL * scale, insetR = box.insetR * scale;
        float insetT = box.insetT * scale, insetB = box.insetB * scale;
        float width = Math.max(8, rect.width() - insetL - insetR);
        float total = 0;
        Layout[] layouts = new Layout[box.paras.size()];
        java.util.Map<Integer, java.util.List<FindHits.Hit>> byPara = findMarks == null ? null : findMarks.get(index);
        for (int i = 0; i < box.paras.size(); i++) {
            layouts[i] = layout(box.paras.get(i), width, byPara == null ? null : byPara.get(i),
                    index == findBoxAt && i == findParaAt,box.noWrap);
            if (layouts[i] != null) total += layouts[i].getHeight();
        }
        float y = rect.top + insetT;
        float room = rect.height() - insetT - insetB;
        if (box.anchor == 1) y = rect.top + Math.max(insetT, (rect.height() - total) / 2f);
        else if (box.anchor == 2) y = rect.top + Math.max(insetT, room - total + insetT);
        int upright = canvas.save();
        if (box.flipH || box.flipV) {
            // PowerPoint flips a shape's geometry and keeps its words upright: the canvas has already been turned
            // over for the fill, so the text is counter-flipped about the box's own middle. Without this a flipped
            // box shows its Arabic upside down.
            canvas.scale(box.flipH ? -1 : 1, box.flipV ? -1 : 1, rect.centerX(), rect.centerY());
        }
        canvas.save();
        if (!box.noWrap) canvas.clipRect(rect);
        for (int i = 0; i < layouts.length; i++) {
            Layout l = layouts[i];
            if (l == null) continue;
            canvas.save();
            canvas.translate(rect.left + insetL, y);
            l.draw(canvas);
            if (i < box.paras.size()) drawPaintedUnderlines(canvas, box.paras.get(i), l);
            canvas.restore();
            y += l.getHeight();
        }
        canvas.restoreToCount(upright);
        canvas.restoreToCount(corner);
    }

    /** True for the underline kinds the text layout cannot draw and that are painted here instead. */
    private static boolean isPaintedUnderline(String style) {
        if (style == null) return false;
        return style.startsWith("wavy") || "dbl".equals(style) || "dottedHeavy".equals(style)
                || "dashHeavy".equals(style) || "dashLongHeavy".equals(style) || "dotDashHeavy".equals(style)
                || "dotDotDashHeavy".equals(style);
    }

    /**
     * The wavy and double lines under a run, drawn line by line: the text layout knows only one straight underline, so
     * the kinds the file asks for are painted under the words themselves, following the run's own start and end on each
     * line of the paragraph.
     */
    private void drawPaintedUnderlines(Canvas canvas, PptxReader.Para para, Layout layout) {
        int at = bulletLength(para);
        for (PptxReader.Run run : para.runs) {
            int start = at;
            at += writtenLength(run);
            if (!run.underline || !isPaintedUnderline(run.underlineStyle)) continue;
            for (int line = 0; line < layout.getLineCount(); line++) {
                int from = Math.max(start, layout.getLineStart(line));
                int to = Math.min(at, layout.getLineEnd(line));
                if (to <= from) continue;
                float x1 = Math.min(layout.getPrimaryHorizontal(from), layout.getPrimaryHorizontal(to));
                float x2 = Math.max(layout.getPrimaryHorizontal(from), layout.getPrimaryHorizontal(to));
                if (x2 - x1 < 1) continue;
                float y = layout.getLineBaseline(line) + 2.5f * scale;
                linePaint.setColor(textPaint.getColor());
                linePaint.setStrokeWidth(Math.max(1f, 1.1f * scale));
                linePaint.setStrokeCap(Paint.Cap.BUTT);
                if ("dbl".equals(run.underlineStyle)) {
                    canvas.drawLine(x1, y, x2, y, linePaint);
                    canvas.drawLine(x1, y + 2.4f * scale, x2, y + 2.4f * scale, linePaint);
                } else {
                    Path wave = new Path();
                    float step = Math.max(2f, 2.2f * scale);
                    wave.moveTo(x1, y);
                    boolean up = true;
                    for (float x = x1; x < x2; x += step) {
                        float nx = Math.min(x2, x + step);
                        wave.quadTo(x + (nx - x) / 2f, up ? y - 1.6f * scale : y + 1.6f * scale, nx, y);
                        up = !up;
                    }
                    canvas.drawPath(wave, linePaint);
                }
            }
        }
    }

    /** One paragraph laid out at the box's own width: its runs keep their sizes, weights and colours. */
    Layout layout(PptxReader.Para para, float width, java.util.List<FindHits.Hit> hits, boolean current) {
        return layout(para,width,hits,current,false);
    }
    private Layout layout(PptxReader.Para para, float width, java.util.List<FindHits.Hit> hits, boolean current,boolean noWrap) {
        SpannableString text = new SpannableString(spanned(para));
        applyFindMarks(text, para, hits, current);
        float biggest = 0;
        // The first run's colour and size are the paragraph's own look: they colour the bullet and anything a run does
        // not cover, so they are read before the spans are placed.
        String first = null;
        float firstSize = 0;
        for (PptxReader.Run run : para.runs) {
            if (run.text == null || run.text.isEmpty()) continue;
            first = run.colour;
            firstSize = run.sizePt;
            break;
        }
        // The bullet is written into the paragraph's own string, so a run's characters start after it. Counting from
        // zero instead puts every span two characters early: the first words take the next run's look and the last words
        // of the paragraph take none at all, which on a bulleted slide means the wrong size, weight and colour.
        int at = bulletLength(para);
        int bullet = at;
        if (bullet > 0 && para.marginLeftPt > 0 && para.indentPt < 0) {
            int margin=Math.round(para.marginLeftPt*scale), firstMargin=Math.max(0,Math.round((para.marginLeftPt+para.indentPt)*scale));
            text.setSpan(new android.text.style.LeadingMarginSpan.Standard(firstMargin,margin),0,text.length(),Spanned.SPAN_EXCLUSIVE_EXCLUSIVE);
            text.setSpan(new android.text.style.TabStopSpan.Standard(Math.max(1,margin-firstMargin)),0,text.length(),Spanned.SPAN_EXCLUSIVE_EXCLUSIVE);
        }
        if (bullet > 0) {
            // The bullet and its gap carry the first run's colour and size, so the mark sits with the words it marks.
            if (first != null) {
                text.setSpan(new ForegroundColorSpan(colour(first)), 0, bullet, Spanned.SPAN_EXCLUSIVE_EXCLUSIVE);
            }
            if (firstSize > 0) {
                text.setSpan(new AbsoluteSizeSpan(Math.round(firstSize * scale), false), 0, bullet,
                        Spanned.SPAN_EXCLUSIVE_EXCLUSIVE);
            }
        }
        for (PptxReader.Run run : para.runs) {
            int start = at;
            at += writtenLength(run);
            if (at <= start) continue;
            float size = run.capsSmall ? run.sizePt * 0.8f : run.sizePt;
            text.setSpan(new AbsoluteSizeSpan(Math.max(1,Math.round(size * scale)), false), start, at,
                    Spanned.SPAN_EXCLUSIVE_EXCLUSIVE);
            if (run.strike > 0) text.setSpan(new StrikethroughSpan(), start, at, Spanned.SPAN_EXCLUSIVE_EXCLUSIVE);
            if (run.baseline > 0) text.setSpan(new SuperscriptSpan(), start, at, Spanned.SPAN_EXCLUSIVE_EXCLUSIVE);
            if (run.baseline < 0) text.setSpan(new SubscriptSpan(), start, at, Spanned.SPAN_EXCLUSIVE_EXCLUSIVE);
            int style = (run.bold ? Typeface.BOLD : 0) | (run.italic ? Typeface.ITALIC : 0);
            if (style != 0) text.setSpan(new StyleSpan(style), start, at, Spanned.SPAN_EXCLUSIVE_EXCLUSIVE);
            if (run.underline && !isPaintedUnderline(run.underlineStyle)) {
                text.setSpan(new UnderlineSpan(), start, at, Spanned.SPAN_EXCLUSIVE_EXCLUSIVE);
            }
            if (run.colour != null) {
                text.setSpan(new ForegroundColorSpan(colour(run.colour)), start, at,
                        Spanned.SPAN_EXCLUSIVE_EXCLUSIVE);
            }
            if (run.math != null) {
                // The same adapter the Word page uses: the equation takes the place of its own characters, at the
                // run's size, in the run's colour or the colour the equation's own runs set.
                int ink = run.colour != null ? colour(run.colour)
                        : com.hyv.excelviewer.math.Omml.ink(run.math);
                com.hyv.excelviewer.MathSpan span =
                        com.hyv.excelviewer.MathSpan.of(run.math, Math.max(1f, size * scale), ink);
                if (span != null) text.setSpan(span, start, at, Spanned.SPAN_EXCLUSIVE_EXCLUSIVE);
            }
            if (run.font != null) {
                // The face itself, resolved once for the whole process, not a family-name span: a TypefaceSpan built
                // from a name resolves the face through Typeface.create on every apply, and on this phone that reloads
                // MIUI's font settings on the drawing thread.
                text.setSpan(new Face(FaceCache.of(run.font, style)), start, at, Spanned.SPAN_EXCLUSIVE_EXCLUSIVE);
            }
            biggest = Math.max(biggest, run.sizePt);
        }
        textPaint.setTextSize(Math.max(6f, (biggest <= 0 ? 18 : biggest) * scale));
        // The paint is the colour of anything the runs do not cover, which is the bullet: a paragraph's mark takes the
        // look of its first run, not a fixed black, or a bulleted list on a dark slide loses its marks.
        textPaint.setColor(first == null ? Color.BLACK : colour(first));
        // Paragraph direction is independent of the app locale and the shape's column order.
        boolean rtl = para.rtlExplicit || para.rtl ? para.rtl
                : TextDirectionHeuristics.FIRSTSTRONG_LTR.isRtl(text, bullet, text.length() - bullet);
        // The file's alignment is a side of the slide, not a side of the line: ALIGN_NORMAL follows the paragraph's own
        // direction, so "right" on an Arabic paragraph is NORMAL and "left" is OPPOSITE.
        Layout.Alignment align;
        if (para.align == 1) align = Layout.Alignment.ALIGN_CENTER;
        else if (para.align == 0) align = rtl ? Layout.Alignment.ALIGN_OPPOSITE : Layout.Alignment.ALIGN_NORMAL;
        else if (para.align == 2) align = rtl ? Layout.Alignment.ALIGN_NORMAL : Layout.Alignment.ALIGN_OPPOSITE;
        else align = Layout.Alignment.ALIGN_NORMAL;
        int start = (int) Math.max(0, para.level * 18 * scale);
        if(noWrap) width=Math.max(width,Math.min(100000,(float)Math.ceil(Layout.getDesiredWidth(text,textPaint))));
        Layout built = StaticLayout.Builder.obtain(text, 0, text.length(), textPaint, (int) Math.max(8, width - start))
                .setAlignment(align)
                .setIncludePad(false)
                .setTextDirection(rtl ? TextDirectionHeuristics.RTL : TextDirectionHeuristics.LTR)
                .setLineSpacing(0, 1.05f)
                .build();
        return built;
    }

    /**
     * The paragraph's words as one string, with each run's own letter case and letter spacing applied: the file asks for
     * capitals and for space between letters, and neither is a span the layout understands, so they are written into the
     * text itself.
     */
    private static String spanned(PptxReader.Para para) {
        StringBuilder sb = new StringBuilder();
        if (para.bullet != null) sb.append(para.bullet).append(para.marginLeftPt>0&&para.indentPt<0?'\t':'\u00A0');
        for (PptxReader.Run run : para.runs) {
            String text = run.text;
            if (run.capsAll) text = text.toUpperCase(java.util.Locale.ROOT);
            if (run.capsSmall) {
                // Small capitals: the letters go up, and the ones that were lower case are drawn smaller.
                text = text.toUpperCase(java.util.Locale.ROOT);
            }
            if (run.spacingPt > 0 && text.length() > 1) {
                StringBuilder spaced = new StringBuilder();
                for (int i = 0; i < text.length(); i++) {
                    if (i > 0) spaced.append('\u2009');
                    spaced.append(text.charAt(i));
                }
                text = spaced.toString();
            }
            sb.append(text);
        }
        return sb.toString();
    }

    /** The characters a paragraph's bullet and its gap take at the front of the paragraph's string. */
    private static int bulletLength(PptxReader.Para para) {
        return para.bullet == null ? 0 : para.bullet.length() + 1;
    }

    /** How many characters a run contributes after its case and spacing were written into it. */
    private static int writtenLength(PptxReader.Run run) {
        String text = run.text;
        if (run.capsAll || run.capsSmall) text = text.toUpperCase(java.util.Locale.ROOT);
        if (run.spacingPt > 0 && text.length() > 1) return text.length() * 2 - 1;
        return text.length();
    }

    /** Map a match boundary in the plain runs onto the styled layout, excluding edge letter gaps. */
    static int layoutOffset(PptxReader.Para para, int offset, boolean end) {
        if (offset < 0) return -1;
        int at = bulletLength(para);
        int left = offset;
        for (PptxReader.Run run : para.runs) {
            int plain = run.text.length();
            if (plain == 0) continue;
            if (left < plain || (end && left == plain)) {
                int written = left;
                if (run.capsAll || run.capsSmall) {
                    written = run.text.substring(0, left).toUpperCase(java.util.Locale.ROOT).length();
                }
                if (run.spacingPt > 0 && written > 0) written = written * 2 - (end ? 1 : 0);
                return at + written;
            }
            left -= plain;
            at += writtenLength(run);
        }
        return left == 0 ? at : -1;
    }

    /** The slide's background picture, decoded once. */
    private Bitmap background() {
        if (background == null && slide.backgroundImage != null) {
            try {
                background = BitmapFactory.decodeByteArray(slide.backgroundImage, 0, slide.backgroundImage.length);
            } catch (OutOfMemoryError e) {
                background = null;
            }
        }
        return background;
    }

    private Bitmap bitmap(int index, PptxReader.Box box, RectF rect) {
        if (bitmaps == null) {
            bitmaps = new Bitmap[slide.boxes.size()];
            bitmapPx = new int[slide.boxes.size()];
        }
        // A vector picture is drawn at the size it lands on the page, so it is sharp at any zoom; when the slide is
        // zoomed past the copy already drawn, it is drawn again rather than stretched.
        int want = box.pictureSvg == null ? 0
                : Math.round(Math.max(rect.width(), rect.height()) * 1.5f * drawZoom);
        boolean cached = index >= 0 && index < bitmaps.length && bitmaps[index] != null
                && (want == 0 || bitmapPx[index] >= want);
        if (cached) return bitmaps[index];
        try {
            Bitmap b = null;
            if (want > 0) {
                b = SvgPicture.render(box.pictureSvg, want);
                if (b != null) bitmapPx[index] = want;
            }
            if (b == null && box.picture != null) {
                b = BitmapFactory.decodeByteArray(box.picture, 0, box.picture.length);
            }
            if (b != null && box.clrToTransparent && box.clrFrom != 0) b = knockOut(b, box.clrFrom);
            if (index >= 0 && index < bitmaps.length) bitmaps[index] = b;
            return b;
        } catch (OutOfMemoryError e) {
            return null;
        }
    }

    private static int colour(String hex) {
        try {
            return Color.parseColor("#" + hex);
        } catch (IllegalArgumentException e) {
            return Color.BLACK;
        }
    }
}
