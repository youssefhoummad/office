package com.hyv.excelviewer;

import android.content.Context;
import android.graphics.Bitmap;
import android.graphics.Canvas;
import android.graphics.Paint;
import android.graphics.Typeface;
import android.text.Layout;
import android.text.Spanned;
import android.text.StaticLayout;
import android.text.TextPaint;
import android.view.View;
import com.hyv.excelviewer.docx.DocxImages;
import com.hyv.excelviewer.docx.DocxReader;
import com.hyv.excelviewer.docx.WordFormat;
import java.util.ArrayList;
import java.util.List;

/**
 * One page of the Word view drawn as a single view, instead of one view per paragraph.
 *
 * A page holds a list of entries: a layout built once at the page's text width with the place it starts at, or a picture
 * with its rectangle. onDraw walks the list, translates and draws, so a page costs one measure and one draw rather than
 * one measure and one layout per paragraph, which is what made the first frame of a page slow on a phone.
 *
 * The entries are plain data plus Layout objects, which can be built off the main thread, so the same class serves a
 * prepare queue later without changing the renderer.
 */
public final class WordPageCanvas extends View {
    /** A paragraph on the page: its layout, where it starts, and the room it has. */
    public static final class Text {
        public final Layout layout;
        public final int top;
        public final int left;
        public final int right;
        /** The paragraph's spacing above and below its text: the page's height includes both, as the sheet's does. */
        public final int before, after;
        /** The room the paragraph takes on the page: its text, or the least height a drawn shape gives it. */
        public final int height;

        public Text(Layout layout, int top, int left, int right) {
            this(layout, top, left, right, 0, 0, layout == null ? 0 : layout.getHeight());
        }

        public Text(Layout layout, int top, int left, int right, int before, int after) {
            this(layout, top, left, right, before, after, layout == null ? 0 : layout.getHeight());
        }

        public Text(Layout layout, int top, int left, int right, int before, int after, int height) {
            this.layout = layout;
            this.top = top;
            this.left = left;
            this.right = right;
            this.before = before;
            this.after = after;
            this.height = height;
        }
    }

    /** A picture on the page: its bitmap and the rectangle it fills. A null bitmap draws nothing yet. */
    public static final class Picture {
        public final Bitmap bitmap;
        public final int left, top, width, height;

        public Picture(Bitmap bitmap, int left, int top, int width, int height) {
            this.bitmap = bitmap;
            this.left = left;
            this.top = top;
            this.width = width;
            this.height = height;
        }
    }

    private final List<Text> texts = new ArrayList<Text>();
    /** The view to draw for an entry, when the entry is a picture or a shape: the sheet's own view, drawn as it is. */
    private final List<android.view.View> children = new ArrayList<android.view.View>();
    private final List<Picture> pictures = new ArrayList<Picture>();
    private final Paint picturePaint = new Paint(Paint.FILTER_BITMAP_FLAG);
    private int pageHeight;
    private int pageWidth;

    public WordPageCanvas(Context ctx) {
        super(ctx);
        setWillNotDraw(false);
    }

    /** Sets the page's content in one go: the entries replace whatever the view held before. */
    public void setPage(int width, int height, List<Text> pageTexts, List<Picture> pagePictures) {
        pageWidth = width;
        pageHeight = height;
        texts.clear();
        pictures.clear();
        if (pageTexts != null) texts.addAll(pageTexts);
        if (pagePictures != null) pictures.addAll(pagePictures);
        requestLayout();
        invalidate();
    }

    /**
     * The entries of one page: every block the pagination puts on it, laid out at the page's text width, in the order
     * they are read, with the indent and the alignment each block carries. Pictures are reported separately.
     */
    public static List<Text> entries(DocxReader.Content c, List<int[]> segs, int textWidthPx,
            WordPageText.Host host, android.content.Context ctx) {
        List<Text> out = new ArrayList<Text>();
        if (c == null || segs == null || host == null) return out;
        float zoom = host.zoom();
        float density = ctx.getResources().getDisplayMetrics().density;
        Typeface face = host.face();
        int ink = host.ink();
        int y = 0;
        for (int si = 0; si < segs.size(); si++) {
            int[] seg = segs.get(si);
            int block = seg[0];
            if (block < 0 || block >= c.blocks.size()) continue;
            DocxReader.Block b = c.blocks.get(block);
            String text = b.text == null ? "" : b.text;
            boolean whole = true;
            if (seg[1] != 0 || seg[2] != Integer.MAX_VALUE) {
                int from = Math.max(0, seg[1]);
                int to = Math.min(seg[2], text.length());
                if (from >= to) continue;
                text = text.substring(from, to);
                whole = from == 0 && to == (b.text == null ? 0 : b.text.length());
            }
            java.util.Map<String, String> para = b.para == null
                    ? java.util.Collections.<String, String>emptyMap() : b.para;
            TextPaint tp = new TextPaint(Paint.ANTI_ALIAS_FLAG);
            float sizePt = b.sizeHalfPt > 0 ? b.sizeHalfPt / 2f
                    : b.heading == 1 ? 24 : b.heading == 2 ? 20 : b.heading == 3 ? 18 : 16f;
            tp.setTextSize(sizePt * zoom * density);
            tp.setColor(ink);
            tp.setTypeface(face == null ? Typeface.DEFAULT : face);
            float scale = com.hyv.excelviewer.docx.WordFaceWidth.ratio(para.get(WordFormat.FACE));
            if (scale != 1f) tp.setTextScaleX(scale);
            boolean rtl = WordDirection.direction(para, b != null) == WordDirection.RTL;
            int leftTw = WordFormat.twips(para, WordFormat.IND_LEFT, 0, 4000, 0);
            int rightTw = WordFormat.twips(para, WordFormat.IND_RIGHT, 0, 4000, 0);
            int firstTw = WordFormat.twips(para, WordFormat.IND_FIRST, -4000, 4000, 0);
            int leadPx = Math.round(WordLayout.twipsToDp(rtl ? rightTw : leftTw, 0, 240) * zoom * density);
            int trailPx = Math.round(WordLayout.twipsToDp(rtl ? leftTw : rightTw, 0, 240) * zoom * density);
            int leftPx = leadPx;
            int width = Math.max(1, textWidthPx - leadPx - trailPx);
            Layout.Alignment align = b.align == WordFormat.CENTER ? Layout.Alignment.ALIGN_CENTER
                    : b.align == WordFormat.RIGHT ? Layout.Alignment.ALIGN_OPPOSITE : Layout.Alignment.ALIGN_NORMAL;
            if (text.isEmpty()) {
                float targetPx = 1.15f * sizePt * zoom * density;
                Paint.FontMetrics fm = tp.getFontMetrics();
                float boxPx = fm.descent - fm.ascent;
                if (boxPx > targetPx && boxPx > 0f) tp.setTextSize(tp.getTextSize() * targetPx / boxPx);
            }
            int lineTw = WordFormat.twips(para, WordFormat.LINE, 0, 10000, 0);
            String lineRule = para.get(WordFormat.LINE_RULE);
            float lineMult = WordFormat.lineMultiple(lineTw, lineRule, b.sizeHalfPt);
            float extraPx = lineRule != null && !"auto".equals(lineRule)
                    ? WordFormat.lineExtraDp(lineTw, lineRule, b.sizeHalfPt, zoom) * density : 0f;
            int beforeTw = WordFormat.twips(para, WordFormat.BEFORE, 0, 20000, -1);
            int afterTw = WordFormat.twips(para, WordFormat.AFTER, 0, 20000, -1);
            int beforePx = beforeTw < 0 ? 0 : Math.round(WordLayout.twipsToDp(beforeTw, 0, 240) * zoom * density);
            int afterPx = afterTw < 0 ? 0 : Math.round(WordLayout.twipsToDp(afterTw, 0, 240) * zoom * density);
            // The runs: the same spans the sheet sets, so a run of another size makes the line it makes there.
            android.text.SpannableString sp = new android.text.SpannableString(text);
            if (whole && b.spans != null) {
                for (DocxReader.Span run : b.spans) WordPageText.addRunSpans(host, sp, 0, run, sizePt);
            }
            if (firstTw > 0) {
                int firstPx = Math.round(WordLayout.twipsToDp(firstTw, 0, 240) * zoom * density);
                sp.setSpan(new android.text.style.LeadingMarginSpan.Standard(firstPx), 0, sp.length(),
                        android.text.Spanned.SPAN_INCLUSIVE_INCLUSIVE);
            }
            if (text.indexOf('\t') >= 0) tabGaps(host, ctx, tp, sp, para, rtl ? rightTw : leftTw);
            StaticLayout lay = StaticLayout.Builder.obtain(sp, 0, sp.length(), tp, width)
                    .setAlignment(align)
                    .setIncludePad(true)
                    .setLineSpacing(extraPx, lineMult)
                    .build();
            int hPx = lay.getHeight();
            String shape = para.get(WordFormat.SHAPE);
            if (shape != null) {
                // A drawn shape sets the least height of its paragraph, as the sheet's minimum does.
                int minH = Math.round(host.pt(para.get(WordFormat.SHAPE_H), 90) * zoom * density);
                if (minH > hPx) hPx = minH;
            }
            // A paragraph's spacing belongs to the paragraph, not to each piece of it: a block the pagination splits
            // across pages keeps its space above on its first piece and its space below on its last, once.
            boolean firstOfBlock = si == 0 || segs.get(si - 1)[0] != block;
            boolean lastOfBlock = si == segs.size() - 1 || segs.get(si + 1)[0] != block;
            int bPx = firstOfBlock ? beforePx : 0;
            // The page's first block starts at the text: Word drops a paragraph's space before at the top of a page,
            // and the sheet does the same to the view it puts there (MainActivity.dropTopSpacing), so the model that
            // measures a page has to drop it too or every page's first block reads one gap low. A file whose own
            // settings keep that space is drawn with it, and then it stays.
            if (si == 0 && !c.keepTopSpacing) bPx = 0;
            int aPx = lastOfBlock ? afterPx : 0;
            out.add(new Text(lay, y + bPx, leftPx, textWidthPx, bPx, aPx, hPx));
            y += bPx + hPx + aPx;
        }
        return out;
    }

    /** Tabs: the room Word gives each stop, so the line breaks where the sheet's line breaks. */
    private static void tabGaps(WordPageText.Host host, android.content.Context ctx, TextPaint paint,
            android.text.SpannableString s, java.util.Map<String, String> para, int leadTw) {
        java.util.List<WordTabs.Stop> own =
                WordTabs.parse(para.get(WordFormat.TABS));
        int step = host.tabStep() > 0 ? host.tabStep() : WordTabs.DEFAULT_TWIPS;
        java.util.List<WordTabs.Stop> stops =
                WordTabs.resolved(own, step, leadTw, 20000);
        final CharSequence text = s;
        final TextPaint p = paint;
        float twipsToPx = host.zoom() * ctx.getResources().getDisplayMetrics().density / 20f;
        WordTabs.Gap[] gaps = WordTabs.gaps(text, stops, step,
                twipsToPx, new WordTabs.Widths() {
                    @Override public float of(int start, int end) { return p.measureText(text, start, end); }
                });
        int g = 0;
        for (int i = 0; i < s.length() && g < gaps.length; i++) {
            if (s.charAt(i) != '\t') continue;
            s.setSpan(new WordPageText.TabGapSpan(gaps[g].width, gaps[g].leader), i, i + 1,
                    android.text.Spanned.SPAN_EXCLUSIVE_EXCLUSIVE);
            g++;
        }
    }

    /**
     * The pictures of one page, in the order they are read, with the rectangle each one is drawn in: the size the file
     * gives, scaled by the zoom and held to the page width, on the side its paragraph is aligned to, under its text.
     * A picture the file floats on the page is not here: it belongs to the page layer, as the sheet puts it.
     */
    public static List<Picture> pictures(DocxReader.Content c, List<int[]> segs, List<Text> entries, int textWidthPx,
            int contentDp, WordPageMedia.Host host) {
        List<Picture> out = new ArrayList<Picture>();
        if (c == null || segs == null || host == null) return out;
        float zoom = host.zoom();
        int e = 0;
        for (int[] seg : segs) {
            int block = seg[0];
            if (block < 0 || block >= c.blocks.size()) continue;
            DocxReader.Block b = c.blocks.get(block);
            String text = b.text == null ? "" : b.text;
            if (seg[1] != 0 || seg[2] != Integer.MAX_VALUE) {
                int from = Math.max(0, seg[1]);
                int to = Math.min(seg[2], text.length());
                if (from >= to) continue;
            }
            Text entry = e < entries.size() ? entries.get(e) : null;
            e++;
            if (entry == null || b.pictures == null || b.pictures.isEmpty()) continue;
            int top = entry.top + entry.height;
            for (DocxImages.Picture p : b.pictures) {
                if (p.anchored) continue;
                int[] size = WordLayout.pictureDp(p.cx, p.cy, Math.round(contentDp / zoom),
                        Math.round(host.maxPictureDp() / zoom));
                if (size == null) continue;
                int wPx = Math.max(1, Math.round(size[0] * zoom));
                int hPx = Math.max(1, Math.round(size[1] * zoom));
                int left;
                if (b.align == WordFormat.CENTER) left = Math.max(0, (textWidthPx - wPx) / 2);
                else if (b.align == WordFormat.RIGHT) left = Math.max(0, textWidthPx - wPx);
                else left = entry.left;
                out.add(new Picture(null, left, top, wPx, hPx));
                top += hPx + Math.round(6 * 2 * zoom);
            }
        }
        return out;
    }


    /**
     * The drawn shapes of one page that run into the text, with the rectangle each fills: the size the shape view
     * measures to, held to the page width, on the side its paragraph is aligned to, under its text. A shape the file
     * floats on the page belongs to the page layer and is not here.
     */
    public static List<Picture> shapes(DocxReader.Content c, List<int[]> segs, List<Text> entries, int textWidthPx,
            int contentDp, WordPageMedia.Host host) {
        List<Picture> out = new ArrayList<Picture>();
        if (c == null || segs == null || host == null) return out;
        float density = host.context().getResources().getDisplayMetrics().density;
        float zoom = host.zoom();
        int e = 0;
        for (int[] seg : segs) {
            int block = seg[0];
            if (block < 0 || block >= c.blocks.size()) continue;
            DocxReader.Block b = c.blocks.get(block);
            String text = b.text == null ? "" : b.text;
            if (seg[1] != 0 || seg[2] != Integer.MAX_VALUE) {
                int from = Math.max(0, seg[1]);
                int to = Math.min(seg[2], text.length());
                if (from >= to) continue;
            }
            Text entry = e < entries.size() ? entries.get(e) : null;
            e++;
            if (entry == null || b.shapes == null || b.shapes.isEmpty()) continue;
            int top = entry.top + entry.height + entry.after;
            for (com.hyv.excelviewer.docx.DocxShapes.Shape sh : b.shapes) {
                if (sh.anchored) continue;
                float scale = density * zoom;
                float widest = Math.max(1f, sh.w) * scale;
                float room = contentDp * density;
                if (widest > room && room > 0) scale *= room / widest;
                ShapeView v = new ShapeView(host.context(), sh, scale, host.ink());
                v.measure(android.view.View.MeasureSpec.UNSPECIFIED, android.view.View.MeasureSpec.UNSPECIFIED);
                int wPx = Math.max(1, v.getMeasuredWidth());
                int hPx = Math.max(1, v.getMeasuredHeight());
                int left;
                if (b.align == WordFormat.CENTER) left = Math.max(0, (textWidthPx - wPx) / 2);
                else if (b.align == WordFormat.RIGHT) left = Math.max(0, textWidthPx - wPx);
                else left = entry.left;
                // The sheet gives every shape a small gap above and below and the file's own offset inside it, so the
                // room a shape takes on the page is its own height plus those gaps, not the shape alone.
                int gap = Math.round(4 * density);
                int offset = Math.round(sh.posY * scale);
                out.add(new Picture(null, left, top + gap + offset, wPx, hPx + 2 * gap));
                top += hPx + 2 * gap + offset;
            }
        }
        return out;
    }

    /**
     * Fills the page from the views the existing path already measured, in the order the sheet stacks them: each one is
     * drawn at the offset it would have had in the sheet, clipped to the box the sheet gave it. Pagination does not
     * change, because the boxes come from the same measurement the pages were made from.
     *
     * @return true when the page was filled; false when there is nothing to draw, so the caller keeps the old path.
     */
    public boolean setPageFromViews(List<android.view.View> views, int pageWidth, int pageHeight) {
        texts.clear();
        pictures.clear();
        children.clear();
        if (views == null || views.isEmpty()) return false;
        int y = 0;
        for (android.view.View v : views) {
            if (v == null) continue;
            int h = v.getMeasuredHeight();
            if (h <= 0) {
                v.measure(android.view.View.MeasureSpec.makeMeasureSpec(pageWidth, android.view.View.MeasureSpec.EXACTLY),
                        android.view.View.MeasureSpec.makeMeasureSpec(0, android.view.View.MeasureSpec.UNSPECIFIED));
                h = v.getMeasuredHeight();
            }
            if (h <= 0) continue;
            // The box the sheet gave the paragraph, drawn by the paragraph's own view: the pixels are the sheet's,
            // the shading and the borders included, and the page is still one surface.
            v.layout(0, y, Math.max(1, pageWidth), y + h);
            pictures.add(new Picture(null, 0, y, Math.max(1, pageWidth), h));
            children.add(v);
            y += h;
        }
        pageWidthPx = pageWidth;
        pageHeightPx = pageHeight;
        requestLayout();
        invalidate();
        return !texts.isEmpty() || !children.isEmpty();
    }

    private int pageWidthPx, pageHeightPx;
    @Override
    protected void onMeasure(int widthSpec, int heightSpec) {
        int w = pageWidthPx > 0 ? pageWidthPx : pageWidth > 0 ? pageWidth : MeasureSpec.getSize(widthSpec);
        int h = pageHeightPx > 0 ? pageHeightPx : pageHeight > 0 ? pageHeight : MeasureSpec.getSize(heightSpec);
        setMeasuredDimension(w, h);
    }

    @Override
    protected void onDraw(Canvas canvas) {
        super.onDraw(canvas);
        for (Picture p : pictures) {
            if (p.bitmap == null || p.width <= 0 || p.height <= 0) continue;
            android.graphics.Rect dst = new android.graphics.Rect(p.left, p.top, p.left + p.width, p.top + p.height);
            canvas.drawBitmap(p.bitmap, null, dst, picturePaint);
        }
        for (int i = 0; i < children.size(); i++) {
            android.view.View child = children.get(i);
            if (child != null) {
                Picture box = i < pictures.size() ? pictures.get(i) : null;
                int top = box == null ? 0 : box.top;
                canvas.save();
                canvas.clipRect(0, top, Math.max(1, getWidth()), top + Math.max(1, box == null ? 0 : box.height));
                canvas.translate(0, top);
                child.draw(canvas);
                canvas.restore();
            }
        }
        for (int i = 0; i < texts.size(); i++) {
            Text t = texts.get(i);
            if (t.layout == null) continue;
            canvas.save();
            // The box the sheet gave this paragraph is the frame: a layout a little taller than its box is clipped to
            // it, and one a little shorter leaves the rest of the box empty, so the page's geometry is the sheet's.
            // The clip is the paragraph's box, but a box measured before its text was laid out can be shorter than the
            // text: a formula raises its line above the height the flat characters asked for, and a clip to the old
            // height cuts the top of the formula off. The taller of the two wins, so nothing is drawn outside the
            // paragraph's own text and nothing of the text is cut.
            int clipH = Math.max(t.height, t.layout.getHeight());
            if (System.getProperty("eq.probe") != null && clipH != t.height) {
                System.out.println("EQPROBE | clip | box " + t.height + " | layout " + t.layout.getHeight()
                        + " | top " + t.top);
            }
            int grow = 0;
            CharSequence lt = t.layout.getText();
            if (lt instanceof android.text.Spanned) {
                android.text.Spanned sp = (android.text.Spanned) lt;
                if (sp.getSpans(0, sp.length(), MathSpan.class).length > 0) {
                    // EXPERIMENT: let the formula's ink out above its box to see whether the top was clipped.
                    grow = t.height;
                    if (System.getProperty("eq.probe") != null)
                        System.out.println("EQPROBE | grow | box " + t.height + " | layout " + t.layout.getHeight()
                                + " | lineAsc " + t.layout.getLineAscent(0) + " | top " + t.top);
                }
            }
            canvas.clipRect(t.left, t.top - grow, Math.max(t.left + 1, t.right),
                    t.top + Math.max(1, clipH) + grow);
            canvas.translate(t.left, t.top);
            t.layout.draw(canvas);
            canvas.restore();
        }
    }
}
