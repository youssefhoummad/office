package com.hyv.excelviewer;

import android.graphics.Bitmap;
import android.graphics.BitmapFactory;
import android.view.View;
import com.hyv.excelviewer.docx.Placement;

/**
 * The items a Word page carries outside its text flow: a picture or a shape the file places by the page, and the
 * decode the picture needs. They live here, away from the activity, so the harness can draw the page the app draws.
 */
public final class WordPageItems {

    private WordPageItems() {
    }

    /** A shape the file places by the page: drawn over the page at the place it asks for, not in the text flow. */
    public static final class PageShape {
        public View view;
        public Placement place;
        /** The block holding the anchor; its page is the page the shape shows on. */
        public int block;
        /**
         * The page the shape shows on when the file names it instead of a block: a header or a footer draws the same
         * frame on every page, so it carries the page number and no block. Zero means the block decides.
         */
        public int page;
        /** True for a drawing of a header or a footer, which a sheet rebuild replaces rather than adds to. */
        public boolean edge;
        /**
         * Which drawing of its page's header or footer this is: a sheet that is rebuilt replaces the drawing with the
         * same key, and never the other drawings of the same page.
         */
        public int edgeKey;

        /**
         * Drops the edge drawing of this page that has this key, and only that one: the other drawings of the same
         * page stay. A sheet that is rebuilt replaces its own drawing; it must not take the page's other drawings with
         * it, which is what left a header with one of its three shapes and no number in it.
         */
        public static void dropEdge(java.util.List<PageShape> list, int page, int key,
                java.util.function.Consumer<View> detach) {
            for (int i = list.size() - 1; i >= 0; i--) {
                PageShape old = list.get(i);
                if (old == null || !old.edge || old.page != page || old.edgeKey != key) continue;
                if (detach != null) detach.accept(old.view);
                list.remove(i);
            }
        }
        public int w, h;
    }

    /** Decodes a stored picture for display, scaled down when it is very large. Null when it cannot be shown. */
    public static Bitmap decodePicture(byte[] bytes, int maxSide) {
        try {
            BitmapFactory.Options o = new BitmapFactory.Options();
            o.inJustDecodeBounds = true;
            BitmapFactory.decodeByteArray(bytes, 0, bytes.length, o);
            if (o.outWidth <= 0 || o.outHeight <= 0) return null;
            int side = Math.max(o.outWidth, o.outHeight), s = 1;
            while (side / s > maxSide) s *= 2;
            o.inJustDecodeBounds = false;
            o.inSampleSize = s;
            return BitmapFactory.decodeByteArray(bytes, 0, bytes.length, o);
        } catch (Throwable t) {
            return null;
        }
    }
}
