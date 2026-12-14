package com.hyv.excelviewer;

import android.graphics.Bitmap;
import android.util.TypedValue;
import android.view.Gravity;
import android.view.View;
import android.view.ViewGroup;
import android.widget.FrameLayout;
import android.widget.ImageView;
import android.widget.LinearLayout;
import android.widget.TextView;
import com.hyv.excelviewer.docx.DocxImages;
import com.hyv.excelviewer.docx.DocxShapes;
import com.hyv.excelviewer.docx.WordFormat;
import java.util.List;

/**
 * The pictures and shapes of a Word page, built as views. They live outside the activity so the harness can draw the
 * page the app draws, including the items the file floats on the page instead of running them into the text.
 */
public final class WordPageMedia {

    /** What the items need from the screen they are drawn on. */
    public interface Host {
        android.content.Context context();
        float zoom();
        int dp(int value);
        int ink();
        int noteColour();
        /** Pixels of picture this page may still decode. One budget per sheet: a budget carried over from the last
         *  sheet is how a page silently loses its pictures. */
        long budget();
        void spend(long pixels);
        int maxPictureDp();
        int maxPreviewSide();
        float leftMarginTw();
        /** A picture or shape the file floats on the page: it goes to the page layer, not into the text flow. */
        void anchored(WordPageItems.PageShape shape);
    }

    private WordPageMedia() {
    }

    /** Where a picture sits across its paragraph's line: the side the paragraph is aligned to, the start side otherwise. */
    static int pictureGravity(int align) {
        if (align == WordFormat.CENTER) return Gravity.CENTER_HORIZONTAL;
        if (align == WordFormat.RIGHT) return Gravity.RIGHT;
        if (align == WordFormat.LEFT) return Gravity.LEFT;
        return Gravity.START;
    }

    /**
     * Adds the drawn shapes and text boxes of a paragraph under its text, as pictures are: each at its own size scaled
     * by the zoom and down to the page width, on the side its paragraph is aligned to.
     */
    public static void addShapes(LinearLayout box, List<DocxShapes.Shape> shapes, int contentDp, int align, int block, Host host) {
        if (shapes == null) return;
        float density = host.context().getResources().getDisplayMetrics().density;
        for (DocxShapes.Shape sh : shapes) {
            float scale = density * host.zoom();
            float widest = Math.max(1f, sh.w) * scale;
            float room = contentDp * density;
            // A shape the file floats on the page is drawn at the size the file gives it: the text column is not its
            // frame, and holding a full-page shape down to the column shrank a cover to seventy per cent of itself.
            if (!sh.anchored && widest > room && room > 0) scale *= room / widest;
            ShapeView v = new ShapeView(host.context(), sh, scale, host.ink());
            if (block >= 0 && sh.anchored) {
                // The file places the shape by the page, from its edge or from the top margin: it is drawn over the
                // page at that place, as Word shows it, instead of under its paragraph in the text flow.
                WordPageItems.PageShape ps = new WordPageItems.PageShape();
                ps.view = v;
                ps.place = sh;
                ps.block = block;
                v.measure(View.MeasureSpec.UNSPECIFIED, View.MeasureSpec.UNSPECIFIED);
                ps.w = v.getMeasuredWidth();
                ps.h = v.getMeasuredHeight();
                host.anchored(ps);
                continue;
            }
            LinearLayout.LayoutParams lp = new LinearLayout.LayoutParams(ViewGroup.LayoutParams.WRAP_CONTENT,
                    ViewGroup.LayoutParams.WRAP_CONTENT);
            lp.topMargin = host.dp(4) + Math.round(sh.posY * scale);
            lp.bottomMargin = host.dp(4);
            lp.gravity = pictureGravity(align);
            if (sh.hAlign >= 0) {
                lp.gravity = sh.hAlign == 1 ? Gravity.CENTER_HORIZONTAL : sh.hAlign == 2 ? Gravity.RIGHT : Gravity.LEFT;
            } else if (!Float.isNaN(sh.posX)) {
                // The file's own place across the page: from the text margin, or from the page edge less the margin.
                float x = sh.posX;
                if (sh.posFromPage) x -= host.leftMarginTw();
                v.measure(View.MeasureSpec.UNSPECIFIED, View.MeasureSpec.UNSPECIFIED);
                float maxX = Math.max(0, room - v.getMeasuredWidth());
                lp.gravity = Gravity.LEFT;
                lp.leftMargin = Math.round(Math.max(0, Math.min(maxX, x * scale)));
            }
            box.addView(v, lp);
        }
    }


    /**
     * Adds the pictures of a paragraph under its text, in order. A picture that cannot be shown gets its plain note
     * instead. Decoding stops once the view's pixel budget is spent, so many large pictures cannot exhaust memory.
     */
    public static void addPictures(LinearLayout box, List<DocxImages.Picture> pics, int contentDp, int align, int block, Host host) {
        for (DocxImages.Picture p : pics) {
            Bitmap bm = null;
            String note = p.note();
            if (p.status == DocxImages.Status.SHOW) {
                if (host.budget() <= 0) {
                    note = DocxImages.MSG_TOO_BIG;
                } else {
                    bm = WordPageItems.decodePicture(p.bytes, host.maxPreviewSide());
                    if (bm == null) {
                        note = DocxImages.MSG_MISSING;
                    } else {
                        long px = (long) bm.getWidth() * bm.getHeight();
                        if (px > host.budget()) {
                            bm.recycle();
                            bm = null;
                            note = DocxImages.MSG_TOO_BIG;
                        } else {
                            host.spend(px);
                        }
                    }
                }
            }
            if (bm != null) {
                ImageView image = new ImageView(host.context());
                image.setScaleType(ImageView.ScaleType.FIT_CENTER);
                image.setImageBitmap(bm);
                image.setPadding(0, host.dp(6), 0, host.dp(6));
                // The size the file gives, scaled by the view's zoom and down to the page width; without a size the
                // picture keeps its own. The picture sits on the side its paragraph is aligned to.
                // A floated picture is measured against the page, not the column, for the same reason.
                int[] size = p.anchored
                        ? new int[] {Math.max(1, Math.round(p.cx / 12700f)), Math.max(1, Math.round(p.cy / 12700f))}
                        : WordLayout.pictureDp(p.cx, p.cy, Math.round(contentDp / host.zoom()),
                                Math.round(host.maxPictureDp() / host.zoom()));
                if (size != null) {
                    size = new int[] {Math.max(1, Math.round(size[0] * host.zoom())),
                            Math.max(1, Math.round(size[1] * host.zoom()))};
                }
                if (block >= 0 && p.place != null && p.anchored) {
                    // The file floats the picture at a place of its own: it goes on the page layer with the shapes,
                    // not in the text flow, so it lands where the desktop puts it.
                    int wPx = size != null ? host.dp(size[0]) : image.getDrawable() == null ? 0 : image.getDrawable().getIntrinsicWidth();
                    int hPx = size != null ? host.dp(size[1]) : image.getDrawable() == null ? 0 : image.getDrawable().getIntrinsicHeight();
                    if (wPx <= 0 || hPx <= 0) { wPx = Math.max(1, wPx); hPx = Math.max(1, hPx); }
                    // The place is measured in the file's points, so it carries the size the picture is drawn at: a
                    // centred picture is centred by its own width, even when it is held down to the page width.
                    if (size != null && host.zoom() > 0) {
                        p.place.w = size[0] / host.zoom();
                        p.place.h = size[1] / host.zoom();
                    }
                    image.setPadding(0, 0, 0, 0);
                    FrameLayout.LayoutParams plp = new FrameLayout.LayoutParams(wPx, hPx);
                    plp.gravity = Gravity.TOP | Gravity.LEFT;
                    image.setLayoutParams(plp);
                    WordPageItems.PageShape ps = new WordPageItems.PageShape();
                    ps.view = image;
                    ps.place = p.place;
                    ps.block = block;
                    ps.w = wPx;
                    ps.h = hPx;
                    host.anchored(ps);
                    continue;
                }
                LinearLayout.LayoutParams ilp;
                if (size != null) {
                    ilp = new LinearLayout.LayoutParams(host.dp(size[0]), host.dp(size[1]) + host.dp(12));
                } else {
                    image.setAdjustViewBounds(true);
                    ilp = new LinearLayout.LayoutParams(ViewGroup.LayoutParams.MATCH_PARENT,
                            ViewGroup.LayoutParams.WRAP_CONTENT);
                }
                ilp.gravity = pictureGravity(align);
                if (p.place != null && p.anchored) {
                    // The file floats this picture, but it sits where the page layer cannot reach it, inside a table
                    // cell: it is drawn in the cell at the offset the file gives, from the cell's own edge.
                    float dx = Float.isNaN(p.place.posX) ? 0f : p.place.posX;
                    ilp.gravity = Gravity.LEFT;
                    ilp.leftMargin = host.dp(Math.max(0, Math.round(dx * host.zoom())));
                    ilp.topMargin = host.dp(Math.max(0, Math.round(p.place.posY * host.zoom())));
                }
                box.addView(image, ilp);
            } else if (note != null) {
                TextView t = new TextView(host.context());
                t.setText(note);
                t.setTextSize(TypedValue.COMPLEX_UNIT_SP, 14);
                t.setTextColor(host.noteColour());
                t.setPadding(0, host.dp(6), 0, host.dp(6));
                box.addView(t);
            }
        }
    }
}
