package com.hyv.excelviewer;

import android.content.Context;
import android.view.Gravity;
import android.view.View;
import android.widget.TextView;
import com.hyv.excelviewer.docx.DocxReader;

/**
 * The view a footnote is drawn in: its words at the note's own size and colour, the note's own direction and alignment,
 * in a box as wide as the page's text column. One builder for the app and for the harness, so a test measures the same
 * view the phone draws rather than a copy of it.
 */
public final class WordNoteViews {

    private WordNoteViews() {
    }

    /**
     * The view for one note, measured. {@code contentDp} is the page's text column in dp at the current zoom; the view
     * is exactly that wide, so the alignment inside it puts the words where the file puts them. Measured narrower (in
     * pixels rather than dp, or at most the words' own width) the box was only as wide as the text and every note came
     * out at the left edge whatever its alignment said.
     */
    public static TextView build(Context ctx, DocxReader.Content content, String label, float zoom, float density,
            int contentDp, int ink) {
        return build(ctx, content, label, zoom, density, contentDp, ink, 0);
    }

    /**
     * The same view, with the note's own first-line indent in twips ({@code firstTw}): Word draws the note that far in
     * from the start edge of the column, so a note that inherits the body style's first-line indent sits inside the
     * column rather than on its edge. The indent goes on the start side, which is the right for a note that reads
     * right to left.
     */
    public static TextView build(Context ctx, DocxReader.Content content, String label, float zoom, float density,
            int contentDp, int ink, int firstTw) {
        if (content == null) return null;
        int index;
        try {
            index = Integer.parseInt(label) - 1;
        } catch (NumberFormatException ex) {
            return null;
        }
        if (index < 0 || index >= content.footnotes.size()) return null;
        float sizePt = index < content.footnoteSizes.size() && content.footnoteSizes.get(index) > 0
                ? content.footnoteSizes.get(index) : 10f;
        boolean rtl = index < content.footnoteRtl.size() && Boolean.TRUE.equals(content.footnoteRtl.get(index));
        int align = index < content.footnoteAligns.size() ? content.footnoteAligns.get(index) : (rtl ? 2 : 0);
        // The file writes the note's own mark into the note's text as a pair of brackets round its reference, so the
        // label the app adds is the only one drawn: the brackets the text starts with are dropped, not doubled.
        String words = content.footnotes.get(index);
        int skip = 0;
        while (skip < words.length() && (words.charAt(skip) == '(' || words.charAt(skip) == ')')) skip++;
        if (skip > 0) words = words.substring(skip);
        TextView v = new TextView(ctx);
        v.setText("(" + label + ")" + (words.startsWith(":") ? "" : " ") + words);
        v.setTextSize(android.util.TypedValue.COMPLEX_UNIT_PX, sizePt * zoom * density);
        v.setTextColor(ink);
        v.setTextDirection(rtl ? View.TEXT_DIRECTION_RTL : View.TEXT_DIRECTION_LTR);
        v.setGravity((align == 1 ? Gravity.CENTER_HORIZONTAL : align == 2 ? Gravity.RIGHT : Gravity.LEFT)
                | Gravity.TOP);
        if (firstTw > 0) {
            int pad = Math.max(0, Math.round(firstTw / 20f * zoom * density));
            v.setPadding(rtl ? 0 : pad, 0, rtl ? pad : 0, 0);
        }
        v.measure(View.MeasureSpec.makeMeasureSpec(Math.max(1, Math.round(contentDp * density)),
                View.MeasureSpec.EXACTLY), View.MeasureSpec.makeMeasureSpec(0, View.MeasureSpec.UNSPECIFIED));
        v.layout(0, 0, v.getMeasuredWidth(), v.getMeasuredHeight());
        return v;
    }

    /** One note's height in dp at the zoom, as the view measured it. */
    public static float heightDp(TextView v, float density) {
        return v == null ? 0f : v.getMeasuredHeight() / density;
    }
}
