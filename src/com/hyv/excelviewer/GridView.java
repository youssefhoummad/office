package com.hyv.excelviewer;

import android.content.Context;
import android.graphics.Canvas;
import android.graphics.Color;
import android.graphics.Paint;
import android.graphics.Rect;
import android.graphics.Typeface;
import android.text.Layout;
import android.text.StaticLayout;
import android.text.TextDirectionHeuristics;
import android.text.TextPaint;
import android.view.GestureDetector;
import android.view.MotionEvent;
import android.view.ScaleGestureDetector;
import android.view.View;
import android.view.ViewConfiguration;
import android.widget.OverScroller;
import com.hyv.excelviewer.xlsx.CellFormat;
import com.hyv.excelviewer.xlsx.ColumnFilter;
import com.hyv.excelviewer.xlsx.FitView;
import com.hyv.excelviewer.xlsx.ScreenLooks;
import com.hyv.excelviewer.xlsx.Workbook;
import java.util.HashMap;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;

/**
 * Two-way scrolling grid. Columns and rows are laid out in px from the sheet's widths and
 * heights. In right-to-left sheets the columns run from the right edge and the row headers
 * sit on the right.
 */
public class GridView extends View {

    public interface Listener {
        void onSelectionChanged(int row, int col);
        /**
         * A range picked by a long press and drag, or by a row or column heading. The range runs from the anchor
         * corner to the active cell (selRow, selCol). on is false when the range is cleared by a tap.
         */
        void onRangeChanged(boolean on, int anchorRow, int anchorCol);
        /** The fill handle was released: sel is the selected rectangle {r1, c1, r2, c2}; the rows below it fill down to targetRow. */
        void onFillDown(int[] sel, int targetRow);
        /** True when the sheet's protection stops its width (rows false) or its height (rows true) from changing. */
        boolean sizeLocked(boolean rows);
        /** A border drag was refused because the sheet is protected. */
        void onSizeRefused();
    }

    private static final int GRID_COLOR = 0xFFD9D9D9;
    private static final int HEADER_BG = 0xFFF3F3F3;
    private static final int HEADER_TEXT = 0xFF444444;
    private static final int SEL_COLOR = 0xFF1A73E8;
    // A light tint over the selected row and column, under the text.
    private static final int BAND_TINT = 0x1A1A73E8;
    private static final int PICK_TINT = 0x331A73E8;
    private static final int MARK_TINT = 0x66F9A825;
    private static final int RANGE_TINT = 0x331A73E8;
    private static final int FILL_TINT = 0x221A73E8;
    private static final int MODE_NONE = 0, MODE_SELECT = 1, MODE_FILL = 2, MODE_RESIZE = 3, MODE_HOLD = 4;
    // The drag or heading range: anchor corner plus the active cell (selRow, selCol) as the other corner.
    private boolean gestureOn;
    private int anchorR = -1, anchorC = -1;
    // What the current touch does: pick cells by dragging after a long press, or drag the fill handle.
    private int mode = MODE_NONE;
    // The row the fill handle reached (-1 when the fill would add nothing).
    private int fillTarget = -1;
    // A header border under the touch that began there (borderCol or borderRow, -1 when none). It becomes a drag only
    // once the finger moves past the touch slop along the border's axis; a touch that stays still is a tap.
    private int borderCol = -1, borderRow = -1;
    private float borderDownX, borderDownY, borderStartPx, borderStartValue;
    // Screen-only column widths (characters) and row heights (points) set by dragging or the menu. Cleared with the sheet.
    private final Map<Integer, Double> shownCols = new HashMap<>(), shownRows = new HashMap<>();
    private final float touchSlop;

    private final float density;
    // The pinch zoom as a multiple of the normal size (kept within GridZoom.MIN and MAX); zoom is the pixel scale.
    private float userZoom = GridZoom.START;
    private float zoom;
    private final ScaleGestureDetector scaler;
    // Set once a second finger touches; the rest of that touch is not a scroll, tap or selection.
    private boolean pinched;
    // The header sizes when the headings show; headerW and headerH drop to 0 when they are hidden.
    private final float fullHeaderW, fullHeaderH, pad;
    private float headerW, headerH;
    private boolean headingsShown = true;

    private Workbook wb;
    private java.util.List<com.hyv.excelviewer.pptx.PptxReader.GridDrawing> drawings=java.util.Collections.emptyList();
    private com.hyv.excelviewer.pptx.SlideView drawingRenderer;
    private final java.util.List<SheetOverlay> overlays=new java.util.ArrayList<>();
    private static final class SheetOverlay {
        final com.hyv.excelviewer.pptx.PptxReader.Box box;
        final android.graphics.RectF bounds;
        final float margin;
        SheetOverlay(com.hyv.excelviewer.pptx.PptxReader.Box box,float x,float y,float w,float h,float margin) {
            this.box=box;this.bounds=new android.graphics.RectF(x,y,x+w,y+h);this.margin=margin;
        }
    }
    private Workbook.Sheet sheet;
    private int rows, cols;
    private float[] colX, colW, rowY, rowH;
    private boolean[] colHidden, rowHidden; // hidden columns and rows take no space
    private float contentW, contentH;
    private final Map<Long, int[]> mergeOf = new HashMap<>();

    private int selRow, selCol;
    private float scrollX, scrollY;
    // Freeze panes: the top row and the first column stay in place while the rest scrolls.
    private boolean frozen;
    private Listener listener;
    // One-column filter on screen: the header row stays, data rows show only when their cell shows filterValue.
    // Hidden rows come from ColumnFilter and are folded into rowHidden, so the file is never changed by it.
    private int filterCol = -1;
    private String filterValue;
    // Screen-only bold and colours for the sheet shown; the file itself is never changed by them.
    private ScreenLooks looks;
    private int sheetIdx;

    private final Paint fillP = new Paint();
    private final Paint linesP = new Paint();
    private final Paint blackP = new Paint();
    private final Paint selP = new Paint();
    private final Paint hdrP = new Paint();
    private final Paint hdrTextP = new Paint(Paint.ANTI_ALIAS_FLAG);

    private final OverScroller scroller;
    private final GestureDetector gestures;

    private final LinkedHashMap<String, StaticLayout> cache =
            new LinkedHashMap<String, StaticLayout>(64, 0.75f, true) {
                @Override
                protected boolean removeEldestEntry(Map.Entry<String, StaticLayout> eldest) {
                    // A screen's worth of cells, not a scroll's: 500 thrashed as soon as a wide sheet moved.
                    return size() > 2500;
                }
            };

    public GridView(Context ctx) {
        super(ctx);
        density = ctx.getResources().getDisplayMetrics().density;
        touchSlop = ViewConfiguration.get(ctx).getScaledTouchSlop();
        zoom = density * 0.9f * userZoom;
        fullHeaderW = 40 * density;
        fullHeaderH = 24 * density;
        headerW = fullHeaderW;
        headerH = fullHeaderH;
        pad = 4 * density;
        fillP.setStyle(Paint.Style.FILL);
        applyColours();
        linesP.setStrokeWidth(Math.max(1f, density * 0.5f));
        blackP.setStrokeWidth(Math.max(1.5f, density));
        selP.setStyle(Paint.Style.STROKE);
        selP.setStrokeWidth(2 * density);
        hdrTextP.setTextSize(12 * density);
        hdrTextP.setTextAlign(Paint.Align.CENTER);
        scroller = new OverScroller(ctx);
        scaler = new ScaleGestureDetector(ctx, new ScaleGestureDetector.SimpleOnScaleGestureListener() {
            @Override
            public boolean onScale(ScaleGestureDetector d) {
                if (sheet == null) return false;
                float next = GridZoom.clamp(userZoom * d.getScaleFactor());
                if (next == userZoom) return true;
                // The grid point under the pinch point stays put: fx and fy measure it from the scrolling area.
                float fx = sheetRtl() ? getWidth() - headerW - d.getFocusX() : d.getFocusX() - headerW;
                float fy = d.getFocusY() - headerH;
                applyZoom(next, fx, fy);
                return true;
            }
        });
        gestures = new GestureDetector(ctx, new GestureDetector.SimpleOnGestureListener() {
            @Override
            public boolean onDown(MotionEvent e) {
                scroller.forceFinished(true);
                return true;
            }

            @Override
            public boolean onSingleTapUp(MotionEvent e) {
                if (sheet == null) return true;
                float x = e.getX(), y = e.getY();
                boolean inHeaderCol = sheetRtl() ? x > getWidth() - headerW : x < headerW;
                // A tap on a column heading selects that whole column; on a row heading, that whole row.
                if (y < headerH && !inHeaderCol) {
                    int[] rc = hitTest(x, headerH + 1);
                    if (rc != null) {
                        applyGestureRange(rows - 1, rc[1], 0, rc[1]);
                        performClick();
                    }
                    return true;
                }
                if (inHeaderCol && y >= headerH && headerW > 0) {
                    float px = sheetRtl() ? getWidth() - headerW - 1 : headerW + 1;
                    int[] rc = hitTest(px, y);
                    if (rc != null) {
                        applyGestureRange(rc[0], cols - 1, rc[0], 0);
                        performClick();
                    }
                    return true;
                }
                int[] rc = hitTest(x, y);
                if (rc != null) {
                    // A tap on a cell ends a drag or heading selection.
                    clearGestureRange();
                    setSelection(rc[0], rc[1]);
                    performClick();
                }
                return true;
            }

            @Override
            public void onLongPress(MotionEvent e) {
                if (sheet == null) return;
                int[] rc = hitTest(e.getX(), e.getY());
                if (rc == null) return;
                // A long press on a cell starts a range; the finger then drags it (a plain drag still scrolls).
                mode = MODE_SELECT;
                askParentKeepTouch();
                applyGestureRange(rc[0], rc[1], rc[0], rc[1]);
            }

            @Override
            public boolean onScroll(MotionEvent e1, MotionEvent e2, float dx, float dy) {
                scrollX = clamp(scrollX + (sheetRtl() ? -dx : dx), 0, maxScrollX());
                scrollY = clamp(scrollY + dy, 0, maxScrollY());
                invalidate();
                return true;
            }

            @Override
            public boolean onFling(MotionEvent e1, MotionEvent e2, float vx, float vy) {
                float sx = sheetRtl() ? vx : -vx;
                scroller.fling(Math.round(scrollX), Math.round(scrollY), Math.round(sx), Math.round(-vy),
                        0, Math.round(maxScrollX()), 0, Math.round(maxScrollY()));
                postInvalidateOnAnimation();
                return true;
            }
        });
    }

    public void setListener(Listener l) { listener = l; }

    // The dark look of the app's own screens. The file's own cell colours are never changed.
    private boolean dark;

    /** True when the dark look is on, for the harness. */
    public boolean isDarkForTest() {
        return dark;
    }

    /** Turns the dark look on or off and draws the sheet again. The file is not changed. */
    public void setDark(boolean on) {
        dark = on;
        applyColours();
        cache.clear();
        invalidate();
    }

    /** The colour to use now: its dark partner in the dark look (see DarkMode), otherwise the same colour. */
    private int tone(int light) {
        return DarkMode.tone(light, dark);
    }

    private void applyColours() {
        linesP.setColor(tone(GRID_COLOR));
        blackP.setColor(dark ? tone(0xFF222222) : Color.BLACK);
        selP.setColor(tone(SEL_COLOR));
        hdrP.setColor(tone(HEADER_BG));
        hdrTextP.setColor(tone(HEADER_TEXT));
    }

    /** The screen-only looks for the sheet at this index. Call refresh() after changing them. */
    public void setLooks(ScreenLooks l, int sheetIndex) {
        looks = l;
        sheetIdx = sheetIndex;
    }

    public void setSheet(Workbook wb, Workbook.Sheet sh) {
        clearGestureRange();
        mode = MODE_NONE;
        fillTarget = -1;
        this.wb = wb;
        this.sheet = sh;
        drawingRenderer=null;
        drawings=java.util.Collections.emptyList();
        if (!sh.drawingParts.isEmpty()) {
            drawings=new java.util.ArrayList<>();
            int remaining=512;
            for (com.hyv.excelviewer.xlsx.SheetDrawings.Part part : sh.drawingParts) {
                if (remaining<=0) break;
                com.hyv.excelviewer.chart.ChartReader.Values chartValues =
                        wb == null ? null : new com.hyv.excelviewer.xlsx.SheetValues(wb);
                for (com.hyv.excelviewer.pptx.PptxReader.GridDrawing item : com.hyv.excelviewer.pptx.PptxReader.worksheetDrawings(part.packageParts,part.path,remaining,chartValues)) {
                    drawings.add(item);remaining-=item.boxes.size();
                }
            }
        }
        shownCols.clear();
        shownRows.clear();
        borderCol = -1;
        borderRow = -1;
        filterCol = -1;
        filterValue = null;
        pickR1 = -1;
        markCol = -1;
        markRows = null;
        layout();
        selRow = shownNear(rowHidden, 0, 1);
        selCol = shownNear(colHidden, 0, 1);
        scrollX = 0;
        scrollY = 0;
        cache.clear();
        if (listener != null) listener.onSelectionChanged(selRow, selCol);
        invalidate();
    }

    /** Call after the sheet data changed. */
    public void refresh() {
        cache.clear();
        layout();
        // An edit can hide the selected row; move the selection to a row that shows.
        if (rowHidden != null && selRow < rowHidden.length && rowHidden[selRow]) {
            selRow = shownNear(rowHidden, selRow, 1);
            if (listener != null) listener.onSelectionChanged(selRow, selCol);
        }
        invalidate();
    }

    /** The column the filter uses, or -1 when no filter is on. */
    public int filterColumn() { return filterCol; }

    /** The text the filter keeps, or null when no filter is on. */
    public String filterValue() { return filterValue; }

    /** Shows only the data rows whose cell in column col shows value; a null value turns the filter off. */
    public void setRowFilter(int col, String value) {
        filterCol = value == null ? -1 : col;
        filterValue = value;
        if (sheet == null) return;
        layout();
        clampScroll();
        selRow = shownNear(rowHidden, selRow, 1);
        ensureVisible();
        if (listener != null) listener.onSelectionChanged(selRow, selCol);
        cache.clear();
        invalidate();
    }

    /** How many data rows (below the header) show now. With the filter on, these are the rows it kept. */
    public int shownDataRows() { return ColumnFilter.countShownDataRows(rowHidden); }

    /** True while the row and column headings show. */
    public boolean headingsShown() { return headingsShown; }

    /** Shows or hides the row and column headings; the cells keep their place in the sheet. */
    public void setHeadingsShown(boolean on) {
        headingsShown = on;
        headerW = on ? fullHeaderW : 0;
        headerH = on ? fullHeaderH : 0;
        refresh();
    }

    public int selRow() { return selRow; }
    public int selCol() { return selCol; }

    /** True when the grid has a row r and a column c to put the selection on. */
    public boolean canSelect(int r, int c) { return r >= 0 && c >= 0 && r < rows && c < cols; }

    /** True once a sheet is set; the grid has rows to draw only then. */
    public boolean hasSheet() { return sheet != null; }

    /** Fit to screen: columns on screen are scaled so the sheet fills the view width. The file is not changed. */
    private boolean fitScreen;

    /** Shades the selected row and column header; the Tools panel can switch it off. */
    public boolean highlightSelection = true;

    // The rectangle the user picked on this sheet (-1 when none).
    private int pickR1 = -1, pickC1, pickR2, pickC2;
    // Rows marked as repeated values in one column (null when none).
    private int markCol = -1;
    private boolean[] markRows;

    public void setFitScreen(boolean on) {
        fitScreen = on;
        layout();
        cache.clear();
        invalidate();
    }

    public boolean isFitScreen() { return fitScreen; }

    // Set once the grid has had a real size (above 0 both ways); the first real size asks for one more layout and draw.
    private boolean firstSizeSeen;

    @Override
    protected void onSizeChanged(int w, int h, int oldw, int oldh) {
        super.onSizeChanged(w, h, oldw, oldh);
        if (!firstSizeSeen && w > 0 && h > 0) {
            firstSizeSeen = true;
            invalidate();
            requestLayout();
        }
        // The fit scale depends on the view width, so it is worked out again when the width is known or changes.
        // Any size change (the keyboard, the bars, the mode switch) also lays the sheet out again and draws it.
        if (sheet != null) {
            layout();
            cache.clear();
            clampScroll();
            invalidate();
        }
    }

    /**
     * Lays the sheet out again and draws it. The screen calls this after every mode change, after a sheet is shown or
     * loaded, and when the screen is shown with a file, so the grid never stays on an old picture or stays blank.
     */
    public void redraw() {
        if (sheet != null) {
            layout();
            clampScroll();
        }
        invalidate();
    }

    private void clampScroll() {
        scrollX = clamp(scrollX, 0, maxScrollX());
        scrollY = clamp(scrollY, 0, maxScrollY());
    }

    /** Rows drawn at the current scroll and size (for the diagnostic line). 0 when no sheet is set. */
    public int shownRows() {
        if (sheet == null || rowY == null) return 0;
        float fromY = scrollY + frozenH();
        int r0 = rowAt(Math.max(0, fromY));
        int r1 = r0;
        while (r1 < rows - 1 && rowY[r1] < fromY + viewH()) r1++;
        return r1 - r0 + 1;
    }

    /** Columns drawn at the current scroll and size (for the diagnostic line). 0 when no sheet is set. */
    public int shownCols() {
        if (sheet == null || colX == null) return 0;
        float fromX = scrollX + frozenW();
        int c0 = colAt(Math.max(0, fromX));
        int c1 = c0;
        while (c1 < cols - 1 && colX[c1] < fromX + viewW()) c1++;
        return c1 - c0 + 1;
    }

    public void setSelection(int r, int c) {
        clearGestureRange();
        selRow = shownNear(rowHidden, clamp(r, 0, rows - 1), r >= selRow ? 1 : -1);
        selCol = shownNear(colHidden, clamp(c, 0, cols - 1), c >= selCol ? 1 : -1);
        ensureVisible();
        if (listener != null) listener.onSelectionChanged(selRow, selCol);
        invalidate();
    }

    private boolean sheetRtl() { return sheet != null && sheet.rtl; }

    // The size the sheet was last laid out for; a different size lays it out again before it is drawn.
    private int laidW = -1, laidH = -1;

    private void layout() {
        if (sheet == null) return;
        laidW = getWidth();
        laidH = getHeight();
        int maxR = sheet.maxRow, maxC = sheet.maxCol;
        mergeOf.clear();
        for (int[] m : sheet.merges) {
            maxR = Math.max(maxR, m[2]);
            maxC = Math.max(maxC, m[3]);
            if ((long) (m[2] - m[0] + 1) * (m[3] - m[1] + 1) > 20000) continue;
            for (int r = m[0]; r <= m[2]; r++)
                for (int c = m[1]; c <= m[3]; c++) mergeOf.put(Workbook.key(r, c), m);
        }
        rows = Math.max(maxR + 1, 100);
        cols = Math.max(maxC + 1, 26);
        colX = new float[cols + 1];
        colW = new float[cols];
        colHidden = new boolean[cols];
        float[] natural = new float[cols];
        float naturalW = 0;
        for (int c = 0; c < cols; c++) {
            double chars = colChars(c);
            colHidden[c] = sheet.isColHidden(c);
            natural[c] = colHidden[c] ? 0 : (float) (Workbook.columnPixels(chars) * zoom);
            if (c <= maxC) naturalW += natural[c];
        }
        float scale = fitScreen ? FitView.scale(naturalW, getWidth() - headerW) : 1f;
        float x = 0;
        for (int c = 0; c < cols; c++) {
            colW[c] = natural[c] * scale;
            colX[c] = x;
            x += colW[c];
        }
        colX[cols] = x;
        contentW = x;
        rowY = new float[rows + 1];
        rowH = new float[rows];
        rowHidden = new boolean[rows];
        boolean[] byFilter = filterCol >= 0 ? ColumnFilter.hiddenRows(wb, sheet, filterCol, filterValue, rows) : null;
        float y = 0;
        for (int r = 0; r < rows; r++) {
            double pt = rowPoints(r);
            rowHidden[r] = sheet.isRowHidden(r) || (byFilter != null && byFilter[r]);
            rowH[r] = rowHidden[r] ? 0 : (float) (pt * 4.0 / 3.0 * zoom);
            rowY[r] = y;
            y += rowH[r];
        }
        rowY[rows] = y;
        contentH = y;
        layoutShapes(scale);
    }

    private void layoutShapes(float colScale) {
        overlays.clear();
        if (drawings.isEmpty()) return;
        float px=zoom*4f/3f;
        drawingRenderer=new com.hyv.excelviewer.pptx.SlideView(getContext(),new com.hyv.excelviewer.pptx.PptxReader.Slide(),px);
        for(com.hyv.excelviewer.pptx.PptxReader.GridDrawing anchor:drawings) {
            if(anchor.col>=cols||anchor.row>=rows)continue;
            float x=(anchor.col<0?0:colX[anchor.col])+anchor.x*px*colScale;
            float y=(anchor.row<0?0:rowY[anchor.row])+anchor.y*px;
            float w=anchor.toCol<0?anchor.w*px*colScale:anchor.toCol>cols?0:colX[anchor.toCol]+anchor.toX*px*colScale-x;
            float h=anchor.toRow<0?anchor.h*px:anchor.toRow>rows?0:rowY[anchor.toRow]+anchor.toY*px-y;
            if(w<0||h<0||(w==0&&h==0))continue;
            for(com.hyv.excelviewer.pptx.PptxReader.Box box:anchor.boxes) {
                boolean group=anchor.boxes.size()>1;
                float bx=group?x+(box.xPt-anchor.baseX)*w/anchor.baseW:x;
                float by=group?y+(box.yPt-anchor.baseY)*h/anchor.baseH:y;
                float bw=group?box.wPt*w/anchor.baseW:w;
                float bh=group?box.hPt*h/anchor.baseH:h;
                double radians=Math.toRadians(box.rot);
                float grow=box.rot==0?0:(float)(Math.abs(Math.sin(radians))*Math.max(bw,bh)/2);
                overlays.add(new SheetOverlay(box,bx,by,Math.max(.5f,bw),Math.max(.5f,bh),grow+Math.max(2,box.strokePt*px)));
            }
        }
    }

    private final android.graphics.RectF shapeRect=new android.graphics.RectF();
    private void drawShapes(Canvas canvas,Rect area,float dx,float dy) {
        if (overlays.isEmpty())return;
        boolean rtl=sheetRtl();
        float x0=(rtl?getWidth()-headerW+scrollX:headerW-scrollX)+dx,y0=headerH-scrollY+dy;
        canvas.save();canvas.clipRect(area);
        for (SheetOverlay overlay:overlays) {
            android.graphics.RectF b=overlay.bounds;
            float left=rtl?x0-b.right:x0+b.left, right=rtl?x0-b.left:x0+b.right;
            float top=y0+b.top,bottom=y0+b.bottom,margin=overlay.margin;
            if (left-margin>=area.right||right+margin<=area.left||top-margin>=area.bottom||bottom+margin<=area.top) continue;
            shapeRect.set(left,top,right,bottom);
            drawingRenderer.drawAnchored(canvas,overlay.box,shapeRect);
        }
        canvas.restore();
    }

    /** Width of the frozen first column on screen; 0 when panes are not frozen, or the column is hidden or not laid out. */
    private float frozenW() { return frozen && colW != null && !colHidden[0] ? colW[0] : 0; }
    /** Height of the frozen top row on screen; 0 when panes are not frozen, or the row is hidden or not laid out. */
    private float frozenH() { return frozen && rowH != null && !rowHidden[0] ? rowH[0] : 0; }
    /** The part of the view the scrolling cells fill, beside and below the frozen parts. */
    private float viewW() { return getWidth() - headerW - frozenW(); }
    private float viewH() { return getHeight() - headerH - frozenH(); }
    // The search's marks: the hits of each cell, and the cell and hit the arrows are on. A match is drawn where it sits
    // in the cell, in the same mark the Word page and a slide use.
    private java.util.Map<Long, java.util.List<FindHits.Hit>> findMarks;
    private long findMarkKey = Long.MIN_VALUE;
    private int findMarkHit = -1;

    /** Sets the search's marks, or clears them when marks is null. */
    public void setFindMarks(java.util.Map<Long, java.util.List<FindHits.Hit>> marks, long currentKey, int currentHit) {
        findMarks = marks;
        findMarkKey = currentKey;
        findMarkHit = currentHit;
        invalidate();
    }

    /**
     * The room the floating bar takes at the bottom of the screen. The grid is drawn to the last pixel, so nothing
     * paints a strip behind the bar; the room only goes into the scroll range, so the last row can still be brought
     * above the bar instead of staying under it.
     */
    private float bottomRoom;

    /** Scrolls to the very last row and column, for the harness: the same clamp the gestures end at. */
    public void scrollToEndForTest() {
        scrollY = maxScrollY();
        scrollX = maxScrollX();
        invalidate();
    }

    /** Scrolls so this row sits at the top of the view, for the harness: the same clamp a drag ends at. */
    public void scrollToRowForTest(int row) {
        if (rowH == null || row < 0 || row >= rowH.length) return;
        float y = 0;
        for (int r = 0; r < row; r++) y += rowH[r];
        scrollY = Math.max(0, Math.min(maxScrollY(), y));
        invalidate();
    }

    /** Scrolls so this column sits at the left of the view, for the harness. */
    public void scrollToColForTest(int col) {
        if (colW == null || col < 0 || col >= colW.length) return;
        float x = 0;
        for (int c = 0; c < col; c++) x += colW[c];
        scrollX = Math.max(0, Math.min(maxScrollX(), x));
        invalidate();
    }

    /** Sets the room the floating bar takes, so the last row can scroll clear of it. */
    public void setBottomRoom(float px) {
        if (bottomRoom == px) return;
        bottomRoom = px;
        clampScroll();
        invalidate();
    }
    private float maxScrollX() { return Math.max(0, contentW - frozenW() - viewW()); }
    private float maxScrollY() { return Math.max(0, contentH - frozenH() - Math.max(0, viewH() - bottomRoom)); }

    /** Freezes the top row and the first column, or unfreezes them. The file is not changed. */
    public void setFrozen(boolean on) {
        frozen = on;
        clampScroll();
        invalidate();
    }

    public boolean isFrozen() { return frozen; }

    private static float clamp(float v, float lo, float hi) { return Math.max(lo, Math.min(hi, v)); }
    private static int clamp(int v, int lo, int hi) { return Math.max(lo, Math.min(hi, v)); }

    /** Screen left and right of a column span [c1, c2]. */
    private float spanLeft(int c1, int c2) {
        if (sheetRtl()) return getWidth() - headerW + scrollX - colX[c2 + 1];
        return headerW + colX[c1] - scrollX;
    }

    private float spanRight(int c1, int c2) {
        if (sheetRtl()) return getWidth() - headerW + scrollX - colX[c1];
        return headerW + colX[c2 + 1] - scrollX;
    }

    private float rowTop(int r) { return headerH + rowY[r] - scrollY; }
    private float rowBottom(int r) { return headerH + rowY[r + 1] - scrollY; }

    private int colAt(float cx) {
        return shownNear(colHidden, GridZoom.indexAt(colX, cols, cx), -1);
    }

    private int rowAt(float cy) {
        return shownNear(rowHidden, GridZoom.indexAt(rowY, rows, cy), -1);
    }

    /** Sets the zoom and keeps the grid point at (fx, fy) under the pinch. The cells are laid out again. */
    private void applyZoom(float next, float fx, float fy) {
        float ratio = next / userZoom;
        userZoom = next;
        zoom = density * 0.9f * userZoom;
        scrollX = GridZoom.scrollFor(scrollX, fx, ratio);
        scrollY = GridZoom.scrollFor(scrollY, fy, ratio);
        layout();
        cache.clear();
        clampScroll();
        invalidate();
    }

    /** The shown index nearest to i, searching in direction step first. i itself when none is shown. */
    private static int shownNear(boolean[] hidden, int i, int step) {
        for (int k = i; k >= 0 && k < hidden.length; k += step) if (!hidden[k]) return k;
        for (int k = i; k >= 0 && k < hidden.length; k -= step) if (!hidden[k]) return k;
        return i;
    }

    /** Cell under a screen point, or null when on a header. */
    private int[] hitTest(float x, float y) {
        if (sheet == null) return null;
        boolean inHeaderCol = sheetRtl() ? x > getWidth() - headerW : x < headerW;
        if (inHeaderCol || y < headerH) return null;
        // A frozen column or row does not move with the scroll, so points on it are worked out without the scroll.
        float fw = frozenW(), fh = frozenH();
        boolean inFrozenCol = fw > 0 && (sheetRtl() ? x > getWidth() - headerW - fw : x < headerW + fw);
        boolean inFrozenRow = fh > 0 && y < headerH + fh;
        float sx = inFrozenCol ? 0 : scrollX, sy = inFrozenRow ? 0 : scrollY;
        float cx = sheetRtl() ? getWidth() - headerW + sx - x : x - headerW + sx;
        float cy = y - headerH + sy;
        int r = rowAt(cy), c = colAt(cx);
        int[] m = mergeOf.get(Workbook.key(r, c));
        if (m != null) { r = m[0]; c = m[1]; }
        return new int[]{r, c};
    }

    private void ensureVisible() {
        float fw = frozenW(), fh = frozenH();
        float cw = viewW(), ch = viewH();
        float left = colX[selCol], right = colX[selCol] + colW[selCol];
        if (left < scrollX + fw) scrollX = left - fw;
        if (right > scrollX + fw + cw) scrollX = right - fw - cw;
        float top = rowY[selRow], bottom = rowY[selRow] + rowH[selRow];
        if (top < scrollY + fh) scrollY = top - fh;
        if (bottom > scrollY + fh + ch) scrollY = bottom - fh - ch;
        scrollX = clamp(scrollX, 0, maxScrollX());
        scrollY = clamp(scrollY, 0, maxScrollY());
    }

    @Override
    public void computeScroll() {
        if (scroller.computeScrollOffset()) {
            scrollX = scroller.getCurrX();
            scrollY = scroller.getCurrY();
            postInvalidateOnAnimation();
        }
    }

    @Override
    public boolean onTouchEvent(MotionEvent e) {
        if (sheet != null) scaler.onTouchEvent(e);
        if (e.getActionMasked() == MotionEvent.ACTION_DOWN) {
            mode = MODE_NONE;
            fillTarget = -1;
            pinched = false;
            clearBorder();
            if (onHandle(e.getX(), e.getY())) {
                mode = MODE_FILL;
                scroller.forceFinished(true);
                askParentKeepTouch();
                invalidate();
                return true;
            }
            findBorder(e.getX(), e.getY());
            // The point the border drag measures from is the point the touch began: left unset, the first move measured
            // against a stale value and started a resize without passing the touch slop.
            borderDownX = e.getX();
            borderDownY = e.getY();
        }
        // Two fingers zoom. From the second finger on, this touch is not a scroll, tap, selection or fill.
        if (e.getPointerCount() > 1 && !pinched) {
            pinched = true;
            mode = MODE_NONE;
            // The fill tint is drawn only while the fill is the mode, so leaving the target behind left a tint on the
            // screen with nothing to redraw it away.
            fillTarget = -1;
            clearBorder();
            cancelGestures(e);
            invalidate();
        }
        if (pinched) {
            if (e.getActionMasked() == MotionEvent.ACTION_UP || e.getActionMasked() == MotionEvent.ACTION_CANCEL) pinched = false;
            return true;
        }
        // A refused border drag ignores the rest of its touch.
        if (mode == MODE_HOLD) {
            if (e.getActionMasked() == MotionEvent.ACTION_UP || e.getActionMasked() == MotionEvent.ACTION_CANCEL) mode = MODE_NONE;
            return true;
        }
        if (mode == MODE_RESIZE) return resizeTouch(e);
        if (e.getActionMasked() != MotionEvent.ACTION_DOWN && (borderCol >= 0 || borderRow >= 0)) {
            if (borderTouch(e)) return true;
        }
        // While a range is being dragged or the fill handle is held, the touch is not a scroll or a tap.
        if (mode == MODE_FILL) return fillTouch(e);
        if (mode == MODE_SELECT) return selectTouch(e);
        gestures.onTouchEvent(e);
        return true;
    }

    /** Cancels the gesture detector's view of this touch, so it cannot scroll or tap on what is now a border drag. */
    private void cancelGestures(MotionEvent e) {
        MotionEvent cancel = MotionEvent.obtain(e);
        cancel.setAction(MotionEvent.ACTION_CANCEL);
        gestures.onTouchEvent(cancel);
        cancel.recycle();
    }

    private void clearBorder() {
        borderCol = -1;
        borderRow = -1;
    }

    /** Width in characters of a column as shown: the size set on screen, else the file's, else the default. */
    private double colChars(int c) {
        Double w = shownCols.get(c);
        if (w == null) w = sheet.colWidths.get(c);
        return w != null ? w : sheet.defaultColWidth;
    }

    /** Height in points of a row as shown: the size set on screen, else the file's, else the default. */
    private double rowPoints(int r) {
        Double h = shownRows.get(r);
        if (h == null) h = sheet.rowHeights.get(r);
        return h != null ? h : sheet.defaultRowHeight;
    }

    /** Screen x of a column's trailing border: its right edge, or its left edge on a right-to-left sheet. */
    private float colBorder(int c) {
        float sx = frozenW() > 0 && c == 0 ? 0 : scrollX;
        return sheetRtl() ? getWidth() - headerW + sx - colX[c + 1] : headerW + colX[c + 1] - sx;
    }

    /** Screen y of a row's bottom border. */
    private float rowBorder(int r) {
        float sy = frozenH() > 0 && r == 0 ? 0 : scrollY;
        return headerH + rowY[r + 1] - sy;
    }

    /** Finds the nearest header border within the touch zone of a touch that began on a header strip. */
    private void findBorder(float x, float y) {
        clearBorder();
        if (sheet == null || colX == null || rowY == null) return;
        float half = Resize.halfTouchPx(density);
        boolean rtl = sheetRtl();
        boolean inRowStrip = headerW > 0 && (rtl ? x > getWidth() - headerW : x < headerW);
        if (inRowStrip && y >= headerH) {
            float sy = frozenH() > 0 && y < headerH + frozenH() ? 0 : scrollY;
            int near = clamp(rowAt(y - headerH + sy), 0, rows - 1);
            float best = Float.MAX_VALUE;
            for (int r = Math.max(0, near - 3); r <= Math.min(rows - 1, near + 3); r++) {
                if (rowHidden[r]) continue;
                float b = rowBorder(r);
                if (Resize.nearBorder(y, b, half) && Math.abs(y - b) < best) {
                    best = Math.abs(y - b);
                    borderRow = r;
                }
            }
        } else if (headerH > 0 && y < headerH && !inRowStrip) {
            boolean inFrozenCol = frozenW() > 0 && (rtl ? x > getWidth() - headerW - frozenW() : x < headerW + frozenW());
            float sx = inFrozenCol ? 0 : scrollX;
            float cx = rtl ? getWidth() - headerW + sx - x : x - headerW + sx;
            int near = clamp(colAt(cx), 0, cols - 1);
            float best = Float.MAX_VALUE;
            for (int c = Math.max(0, near - 3); c <= Math.min(cols - 1, near + 3); c++) {
                if (colHidden[c]) continue;
                float b = colBorder(c);
                if (Resize.nearBorder(x, b, half) && Math.abs(x - b) < best) {
                    best = Math.abs(x - b);
                    borderCol = c;
                }
            }
        }
    }

    /**
     * A touch that began on a border stays a tap until the finger moves past the touch slop along the border's axis.
     * Returns true when this event is taken here, false when it goes on to the normal tap and scroll handling.
     */
    private boolean borderTouch(MotionEvent e) {
        boolean isRow = borderRow >= 0;
        if (e.getActionMasked() != MotionEvent.ACTION_MOVE) {
            clearBorder();
            return false;
        }
        float along = isRow ? e.getY() - borderDownY : e.getX() - borderDownX;
        float across = isRow ? e.getX() - borderDownX : e.getY() - borderDownY;
        if (!Resize.dragStarted(along, touchSlop)) {
            // A move across the strip is a scroll, not a drag of the border.
            if (Math.abs(across) > touchSlop) {
                clearBorder();
                return false;
            }
            return true;
        }
        if (listener != null && listener.sizeLocked(isRow)) {
            cancelGestures(e);
            clearBorder();
            mode = MODE_HOLD;
            listener.onSizeRefused();
            return true;
        }
        float startPx = isRow ? rowH[borderRow] : colW[borderCol];
        float startValue = isRow ? (float) rowPoints(borderRow) : (float) colChars(borderCol);
        if (!(startPx > 0) || !(startValue > 0)) {
            clearBorder();
            return false;
        }
        // The border follows the finger from the point where the drag was recognised, so there is no jump.
        borderDownX = e.getX();
        borderDownY = e.getY();
        borderStartPx = startPx;
        borderStartValue = startValue;
        mode = MODE_RESIZE;
        cancelGestures(e);
        askParentKeepTouch();
        return resizeTouch(e);
    }

    /** Drags a border: the size follows the finger within the limits. Screen only; the file is not changed. */
    private boolean resizeTouch(MotionEvent e) {
        switch (e.getActionMasked()) {
            case MotionEvent.ACTION_MOVE:
                if (borderRow >= 0) {
                    float d = e.getY() - borderDownY;
                    shownRows.put(borderRow, Resize.dragged(borderStartValue, borderStartPx, borderStartPx + d, Resize.MAX_POINTS));
                } else {
                    // On a right-to-left sheet the column's edge is on the left, so dragging left widens it.
                    float d = sheetRtl() ? borderDownX - e.getX() : e.getX() - borderDownX;
                    shownCols.put(borderCol, Resize.dragged(borderStartValue, borderStartPx, borderStartPx + d, Resize.MAX_CHARS));
                }
                relayout();
                break;
            case MotionEvent.ACTION_UP:
            case MotionEvent.ACTION_CANCEL:
                mode = MODE_NONE;
                clearBorder();
                invalidate();
                break;
            default:
                break;
        }
        return true;
    }

    /** Lays the sheet out again after a size changed on screen, and redraws. */
    private void relayout() {
        layout();
        cache.clear();
        clampScroll();
        invalidate();
    }

    /**
     * Makes the selected column wider or narrower (dir above 0 or below 0), or the selected row taller or shorter,
     * by one fixed step on the screen. False when the line is hidden or already at its limit. The file is not changed.
     */
    public boolean stepSize(boolean column, int dir) {
        if (sheet == null || colW == null || rowH == null || colHidden == null || rowHidden == null) return false;
        if (column) {
            int c = selCol;
            if (colHidden[c]) return false;
            double v = colChars(c);
            double next = Resize.stepped(v, dir, Resize.STEP_CHARS, Resize.MAX_CHARS, v > 0 ? colW[c] / v : 0);
            if (next == v) return false;
            shownCols.put(c, next);
        } else {
            int r = selRow;
            if (rowHidden[r]) return false;
            double v = rowPoints(r);
            double next = Resize.stepped(v, dir, Resize.STEP_POINTS, Resize.MAX_POINTS, v > 0 ? rowH[r] / v : 0);
            if (next == v) return false;
            shownRows.put(r, next);
        }
        relayout();
        return true;
    }

    private void askParentKeepTouch() {
        if (getParent() != null) getParent().requestDisallowInterceptTouchEvent(true);
    }

    private boolean selectTouch(MotionEvent e) {
        switch (e.getActionMasked()) {
            case MotionEvent.ACTION_MOVE: {
                edgeScroll(e.getY());
                int[] rc = cellNear(e.getX(), e.getY());
                if (rc != null && (rc[0] != selRow || rc[1] != selCol)) applyGestureRange(anchorR, anchorC, rc[0], rc[1]);
                break;
            }
            case MotionEvent.ACTION_UP:
            case MotionEvent.ACTION_CANCEL:
                mode = MODE_NONE;
                break;
            default:
                break;
        }
        return true;
    }

    private boolean fillTouch(MotionEvent e) {
        switch (e.getActionMasked()) {
            case MotionEvent.ACTION_MOVE: {
                edgeScroll(e.getY());
                int[] rc = cellNear(e.getX(), e.getY());
                int[] sel = selectedRect();
                int next = rc != null && rc[0] > sel[2] ? rc[0] : -1;
                if (next != fillTarget) {
                    fillTarget = next;
                    invalidate();
                }
                break;
            }
            case MotionEvent.ACTION_UP: {
                int[] sel = selectedRect();
                int target = fillTarget;
                mode = MODE_NONE;
                fillTarget = -1;
                invalidate();
                if (target >= 0 && listener != null) listener.onFillDown(sel, target);
                break;
            }
            case MotionEvent.ACTION_CANCEL:
                mode = MODE_NONE;
                fillTarget = -1;
                invalidate();
                break;
            default:
                break;
        }
        return true;
    }

    /** The cell under a point, with the point first moved inside the cells, so a finger off the grid still picks a cell. */
    private int[] cellNear(float x, float y) {
        if (sheet == null) return null;
        float lo = sheetRtl() ? 0 : headerW + 1;
        float hi = sheetRtl() ? getWidth() - headerW - 1 : getWidth() - 1;
        float low = headerH + 1, high = getHeight() - 1;
        return hitTest(clamp(x, lo, Math.max(lo, hi)), clamp(y, low, Math.max(low, high)));
    }

    /** Scrolls while the finger is held in the top or bottom band of the grid, so a drag can reach rows off the screen. */
    private void edgeScroll(float y) {
        float band = PhoneFit.TOUCH_DP * density, step = 16 * density;
        float before = scrollY;
        if (y > getHeight() - band) scrollY = clamp(scrollY + step, 0, maxScrollY());
        else if (y < headerH + band) scrollY = clamp(scrollY - step, 0, maxScrollY());
        if (scrollY != before) invalidate();
    }

    /** True when a touch point lands on the fill handle at the bottom-end corner of the selection. */
    private boolean onHandle(float x, float y) {
        if (sheet == null || y < headerH) return false;
        if (sheetRtl() ? x > getWidth() - headerW : x < headerW) return false;
        int[] sel = selectedRect();
        Rect b = bounds(sel[2], sel[3], sel[2], sel[3]);
        float hx = sheetRtl() ? b.left : b.right, hy = b.bottom;
        float half = PhoneFit.TOUCH_DP * density / 2f;
        return Math.abs(x - hx) <= half && Math.abs(y - hy) <= half;
    }

    /** The selected rectangle {r1, c1, r2, c2}: the range when one is on, otherwise the active cell. */
    public int[] selectedRect() {
        if (!gestureOn) return new int[]{selRow, selCol, selRow, selCol};
        return SelectionEdit.rect(anchorR, anchorC, selRow, selCol);
    }

    /** True while a drag or heading range is on. */
    public boolean rangeOn() { return gestureOn; }

    /** Selects a rectangle with the top-left corner first; the active cell is the bottom-right one. */
    public void selectRect(int r1, int c1, int r2, int c2) {
        if (sheet == null) return;
        applyGestureRange(r1, c1, r2, c2);
    }

    private void applyGestureRange(int ar, int ac, int fr, int fc) {
        gestureOn = true;
        anchorR = clamp(ar, 0, rows - 1);
        anchorC = clamp(ac, 0, cols - 1);
        selRow = shownNear(rowHidden, clamp(fr, 0, rows - 1), fr >= anchorR ? 1 : -1);
        selCol = shownNear(colHidden, clamp(fc, 0, cols - 1), fc >= anchorC ? 1 : -1);
        if (listener != null) {
            listener.onSelectionChanged(selRow, selCol);
            listener.onRangeChanged(true, anchorR, anchorC);
        }
        invalidate();
    }

    private void clearGestureRange() {
        if (!gestureOn) return;
        gestureOn = false;
        if (listener != null) listener.onRangeChanged(false, selRow, selCol);
        invalidate();
    }

    @Override
    protected void onDraw(Canvas canvas) {
        canvas.drawColor(tone(Color.WHITE));
        // A layout made while the grid had no size (or another size) is replaced before anything is drawn.
        if (GridSize.needsLayout(laidW, laidH, getWidth(), getHeight(), sheet != null)) {
            layout();
            clampScroll();
        }
        if (sheet == null || colX == null) return;
        int w = getWidth(), h = getHeight();
        boolean rtl = sheetRtl();
        float fw = frozenW(), fh = frozenH();
        float cw = viewW(), ch = viewH();

        // Visible ranges of the scrolling part, in content coordinates; a frozen column or row sits before them.
        float fromX = scrollX + fw, fromY = scrollY + fh;
        int r0 = rowAt(Math.max(0, fromY));
        int r1 = r0;
        while (r1 < rows - 1 && rowY[r1] < fromY + ch) r1++;
        int c0 = colAt(Math.max(0, fromX));
        int c1 = c0;
        while (c1 < cols - 1 && colX[c1] < fromX + cw) c1++;

        // Screen areas: the scrolling body, the frozen column on the sheet's first side, and the frozen row on top.
        float bodyL = rtl ? 0 : headerW + fw, bodyR = rtl ? w - headerW - fw : w;
        float frozenL = rtl ? w - headerW - fw : headerW, frozenR = rtl ? w - headerW : headerW + fw;
        float sideL = rtl ? w - headerW : 0, sideR = rtl ? w : headerW;
        float topB = headerH + fh;
        // Moves that hold a frozen part still while the rest scrolls.
        float holdX = rtl ? -scrollX : scrollX, holdY = scrollY;

        // Cells: the body, then the frozen column, the frozen row and the corner, each clipped to its own area.
        drawPane(canvas, new Rect((int) bodyL, (int) topB, (int) bodyR, h), 0, 0, r0, r1, c0, c1);
        if (fw > 0) drawPane(canvas, new Rect((int) frozenL, (int) topB, (int) frozenR, h), holdX, 0, r0, r1, 0, 0);
        if (fh > 0) drawPane(canvas, new Rect((int) bodyL, (int) headerH, (int) bodyR, (int) topB), 0, holdY, 0, 0, c0, c1);
        if (fw > 0 && fh > 0) {
            drawPane(canvas, new Rect((int) frozenL, (int) headerH, (int) frozenR, (int) topB), holdX, holdY, 0, 0, 0, 0);
        }

        // Headers on top: the scrolling labels first, then the frozen labels, which hold still.
        float hx = rtl ? w - headerW : 0;
        canvas.drawRect(hx, headerH, hx + headerW, h, hdrP);
        canvas.drawRect(0, 0, w, headerH, hdrP);
        canvas.save();
        canvas.clipRect(bodyL, 0, bodyR, headerH);
        drawColumnLabels(canvas, c0, c1);
        canvas.restore();
        if (fw > 0) {
            canvas.save();
            canvas.clipRect(frozenL, 0, frozenR, headerH);
            canvas.translate(holdX, 0);
            drawColumnLabels(canvas, 0, 0);
            canvas.restore();
        }
        canvas.save();
        canvas.clipRect(sideL, topB, sideR, h);
        drawRowLabels(canvas, r0, r1);
        canvas.restore();
        if (fh > 0) {
            canvas.save();
            canvas.clipRect(sideL, headerH, sideR, topB);
            canvas.translate(0, holdY);
            drawRowLabels(canvas, 0, 0);
            canvas.restore();
        }
        float cornerX = rtl ? w - headerW : 0;
        canvas.drawRect(cornerX, 0, cornerX + headerW, headerH, hdrP);

        // A thin line marks where the frozen part ends.
        if (fw > 0 || fh > 0) {
            fillP.setColor(tone(HEADER_TEXT));
            if (fw > 0) {
                float dv = rtl ? frozenL : frozenR;
                canvas.drawRect(dv - 1, headerH, dv + 1, h, fillP);
            }
            if (fh > 0) canvas.drawRect(bodyL, topB - 1, bodyR, topB + 1, fillP);
        }
        drawFillHandle(canvas, w, h);
        selP.setStrokeWidth(2 * density);
    }

    /** The fill handle at the bottom-end corner of the selection, and the rows a fill would add while it is held. */
    private void drawFillHandle(Canvas canvas, int w, int h) {
        int[] sel = selectedRect();
        canvas.save();
        canvas.clipRect(0, headerH, w, h);
        if (mode == MODE_FILL && fillTarget > sel[2]) {
            fillP.setColor(tone(FILL_TINT));
            canvas.drawRect(bounds(sel[2] + 1, sel[1], fillTarget, sel[3]), fillP);
        }
        Rect b = bounds(sel[2], sel[3], sel[2], sel[3]);
        float hx = sheetRtl() ? b.left : b.right, hy = b.bottom;
        float half = 5 * density;
        fillP.setColor(tone(SEL_COLOR));
        canvas.drawRect(hx - half, hy - half, hx + half, hy + half, fillP);
        canvas.restore();
    }

    /** Draws cells and the selection in a range of rows and columns, clipped to one area and moved by (dx, dy). */
    private void drawPane(Canvas canvas, Rect area, float dx, float dy, int r0, int r1, int c0, int c1) {
        canvas.save();
        canvas.clipRect(area);
        canvas.translate(dx, dy);
        drawBackgrounds(canvas, r0, r1, c0, c1);
        drawPicked(canvas);
        drawMarked(canvas, r0, r1, c0, c1);
        if (highlightSelection) drawSelectionBands(canvas, r0, r1, c0, c1);
        if (gestureOn) {
            int[] g = selectedRect();
            fillP.setColor(tone(RANGE_TINT));
            canvas.drawRect(bounds(g[0], g[1], g[2], g[3]), fillP);
        }
        drawCellText(canvas, r0, r1, c0, c1);
        if (!overlays.isEmpty()) {
            canvas.translate(-dx,-dy);
            drawShapes(canvas,area,dx,dy);
            canvas.translate(dx,dy);
        }
        drawSelection(canvas);
        canvas.restore();
    }

    private void drawBackgrounds(Canvas canvas, int r0, int r1, int c0, int c1) {
        for (int r = r0; r <= r1; r++) {
            for (int c = c0; c <= c1; c++) {
                if (rowHidden[r] || colHidden[c]) continue;
                if (mergeOf.containsKey(Workbook.key(r, c)) && !isAnchor(r, c)) continue;
                int[] m = mergeOf.get(Workbook.key(r, c));
                int ar = m != null ? m[0] : r, ac = m != null ? m[1] : c;
                int br = m != null ? m[2] : r, bc = m != null ? m[3] : c;
                if (ar != r || ac != c) continue;
                Rect bounds = bounds(ar, ac, br, bc);
                Workbook.Style st = styleAt(ar, ac, sheet.cell(ar, ac));
                int cellFill = DarkMode.fillFor(st.fillColor, dark);
                if (cellFill != 0) {
                    fillP.setColor(cellFill);
                    canvas.drawRect(bounds, fillP);
                }
                if (sheet.showGrid) {
                    canvas.drawLine(bounds.left, bounds.bottom - 0.5f, bounds.right, bounds.bottom - 0.5f, linesP);
                    canvas.drawLine(bounds.right - 0.5f, bounds.top, bounds.right - 0.5f, bounds.bottom, linesP);
                }
                if ((st.borders & 1) != 0) canvas.drawLine(bounds.left, bounds.top, bounds.left, bounds.bottom, blackP);
                if ((st.borders & 2) != 0) canvas.drawLine(bounds.right, bounds.top, bounds.right, bounds.bottom, blackP);
                if ((st.borders & 4) != 0) canvas.drawLine(bounds.left, bounds.top, bounds.right, bounds.top, blackP);
                if ((st.borders & 8) != 0) canvas.drawLine(bounds.left, bounds.bottom, bounds.right, bounds.bottom, blackP);
            }
        }
    }

    /** A light tint over the selected row and column inside the part drawn, so the member sees where the selected cell sits. */
    /** Tints a rectangle the user picked (a named range); the tint is cleared by clearPickedArea or a new sheet. */
    private void drawPicked(Canvas canvas) {
        if (pickR1 < 0) return;
        fillP.setColor(tone(PICK_TINT));
        canvas.drawRect(bounds(pickR1, pickC1, pickR2, pickC2), fillP);
    }

    /** Tints one column's cells on the rows marked true (repeated values); the marks never change the file. */
    private void drawMarked(Canvas canvas, int r0, int r1, int c0, int c1) {
        if (markRows == null || markCol < c0 || markCol > c1 || colHidden[markCol]) return;
        fillP.setColor(tone(MARK_TINT));
        for (int r = r0; r <= r1 && r < markRows.length; r++) {
            if (markRows[r] && !rowHidden[r]) canvas.drawRect(bounds(r, markCol, r, markCol), fillP);
        }
    }

    /** Marks the rows in one column; rows past the end of the array are not marked. */
    public void setMarkedRows(int col, boolean[] marks) {
        markCol = col;
        markRows = marks;
        invalidate();
    }

    public void clearMarkedRows() {
        if (markRows == null) return;
        markCol = -1;
        markRows = null;
        invalidate();
    }

    public boolean hasMarkedRows() { return markRows != null; }

    public void setPickedArea(int r1, int c1, int r2, int c2) {
        pickR1 = clamp(Math.min(r1, r2), 0, rows - 1);
        pickC1 = clamp(Math.min(c1, c2), 0, cols - 1);
        pickR2 = clamp(Math.max(r1, r2), 0, rows - 1);
        pickC2 = clamp(Math.max(c1, c2), 0, cols - 1);
        invalidate();
    }

    public void clearPickedArea() {
        if (pickR1 < 0) return;
        pickR1 = -1;
        invalidate();
    }

    private void drawSelectionBands(Canvas canvas, int r0, int r1, int c0, int c1) {
        fillP.setColor(tone(BAND_TINT));
        if (selRow >= r0 && selRow <= r1 && !rowHidden[selRow]) canvas.drawRect(bounds(selRow, c0, selRow, c1), fillP);
        if (selCol >= c0 && selCol <= c1 && !colHidden[selCol]) canvas.drawRect(bounds(r0, selCol, r1, selCol), fillP);
    }

    private void drawCellText(Canvas canvas, int r0, int r1, int c0, int c1) {
        for (int r = r0; r <= r1; r++) {
            for (int c = c0; c <= c1; c++) {
                if (rowHidden[r] || colHidden[c]) continue;
                int[] m = mergeOf.get(Workbook.key(r, c));
                if (m != null && (m[0] != r || m[1] != c)) continue;
                Workbook.Cell cell = sheet.cell(r, c);
                if (cell == null) continue;
                String s = wb.displayText(cell);
                if (s.isEmpty()) continue;
                int br = m != null ? m[2] : r, bc = m != null ? m[3] : c;
                Rect b = bounds(r, c, br, bc);
                drawText(canvas, cell, s, b);
            }
        }
    }

    private void drawSelection(Canvas canvas) {
        int[] sm = mergeOf.get(Workbook.key(selRow, selCol));
        int sr2 = sm != null ? sm[2] : selRow, sc2 = sm != null ? sm[3] : selCol;
        Rect sb = bounds(selRow, selCol, sr2, sc2);
        canvas.drawRect(sb.left + 1, sb.top + 1, sb.right - 1, sb.bottom - 1, selP);
    }

    /** Column letters for a range, with the highlight of the selected column. Drawn inside the top band only. */
    private void drawColumnLabels(Canvas canvas, int c0, int c1) {
        for (int c = c0; c <= c1; c++) {
            if (colHidden[c]) continue;
            Rect b = bounds(0, c, 0, c);
            float cxm = (b.left + b.right) / 2f;
            canvas.drawText(colName(c), cxm, headerH - 6 * density, hdrTextP);
            canvas.drawLine(b.left, 0, b.left, headerH, linesP);
        }
        if (highlightSelection && selCol >= c0 && selCol <= c1) {
            Rect hb = bounds(0, selCol, 0, selCol);
            fillP.setColor(tone(0x331A73E8));
            canvas.drawRect(hb.left, 0, hb.right, headerH, fillP);
        }
    }

    /** Row numbers for a range, with the highlight of the selected row. Drawn inside the side band only. */
    private void drawRowLabels(Canvas canvas, int r0, int r1) {
        float left = sheetRtl() ? getWidth() - headerW : 0;
        for (int r = r0; r <= r1; r++) {
            if (rowHidden[r]) continue;
            float top = rowTop(r), bot = rowBottom(r);
            canvas.drawLine(left, bot - 0.5f, left + headerW, bot - 0.5f, linesP);
            hdrTextP.setTextAlign(Paint.Align.CENTER);
            float ty = (top + bot) / 2f - (hdrTextP.descent() + hdrTextP.ascent()) / 2f;
            canvas.drawText(CellFormat.headerNumber(r + 1), left + headerW / 2f, ty, hdrTextP);
        }
        if (highlightSelection && selRow >= r0 && selRow <= r1) {
            fillP.setColor(tone(0x331A73E8));
            canvas.drawRect(left, rowTop(selRow), left + headerW, rowBottom(selRow), fillP);
        }
    }

    private boolean isAnchor(int r, int c) {
        int[] m = mergeOf.get(Workbook.key(r, c));
        return m != null && m[0] == r && m[1] == c;
    }

    private Rect bounds(int r1, int c1, int r2, int c2) {
        float l = spanLeft(c1, c2), rr = spanRight(c1, c2);
        float t = rowTop(r1), b = rowBottom(r2);
        return new Rect(Math.round(l), Math.round(t), Math.round(rr), Math.round(b));
    }

    private static String colName(int c) { return Workbook.colName(c); }

    private void drawText(Canvas canvas, Workbook.Cell cell, String s, Rect b) {
        Workbook.Style st = styleAt(cell.row, cell.col, cell);
        boolean numeric = cell.type == Workbook.T_NUM || cell.type == Workbook.T_BOOL;
        boolean textRtl = !numeric && isRtlText(s);
        if (cell.type == Workbook.T_NUM) textRtl = false;
        // Indent: left- and right-aligned text starts one step in per level, on its start side.
        float indentPx = ("left".equals(st.halign) || "right".equals(st.halign)) ? st.indent * 9 * density : 0;
        float avail = b.width() - 2 * pad - indentPx;
        if (avail < 1) return;
        TextPaint tp = textPaintInto(drawPaint, st);
        // A number that does not fit shows number signs, never a clipped part of it, as Excel does.
        if (cell.type == Workbook.T_NUM) s = CellFormat.fitOrHashes(s, t -> tp.measureText(t), avail);
        if (!st.wrap && "distributed".equals(st.halign)) {
            drawDistributed(canvas, tp, s, b, textRtl, avail, st.valign);
            return;
        }
        // Fill: the content is repeated across the cell width before it is laid out.
        if ("fill".equals(st.halign)) s = CellFormat.fillText(s, t -> tp.measureText(t), avail);
        // The colour and weight are part of the key too: a look change must never reuse a layout drawn in another colour.
        String key = CellFormat.layoutKey(cell.row, cell.col, s, b.width(), st.wrap) + "|" + st.fontColor + "|" + st.bold + "|" + st.fontSize + "|" + st.halign + "|" + st.italic + "|" + st.script + "|" + indentPx;
        int side = CellFormat.alignSideFor(st.halign, sheetRtl(), cell.type, textRtl);
        java.util.List<FindHits.Hit> hits = findMarks == null ? null : findMarks.get(Workbook.key(cell.row, cell.col));
        StaticLayout lay;
        if (FindMarks.any(hits)) {
            // A marked cell is laid out from the marked text itself, so the match shows where it sits in the cell. Its
            // layout is not kept in the cache, because the mark moves with the arrows.
            int mark = findMarkKey == Workbook.key(cell.row, cell.col) ? findMarkHit : -1;
            CharSequence marked = FindMarks.mark(s, hits, mark, tone(0xFFFFF3A3), tone(0xFFFFC400));
            lay = buildLayout(marked, st, numeric, textRtl, side, avail);
        } else {
            lay = cache.get(key);
            if (lay == null || lay.getWidth() < 1) {
                lay = buildLayout(s, st, numeric, textRtl, side, avail);
                cache.put(key, lay);
            }
        }
        if (st.wrap && ("justify".equals(st.halign) || "distributed".equals(st.halign)) && !numeric) {
            drawJustified(canvas, tp, s, lay, b, textRtl, avail, st.valign, "distributed".equals(st.halign));
            return;
        }
        float textH = lay.getHeight();
        float x;
        // Horizontal placement on the screen.
        float lw = lay.getWidth();
        if (side == 0) x = b.left + pad + indentPx;
        else if (side == 2) x = b.right - pad - indentPx - lw;
        else x = b.left + pad + (avail - lw) / 2f;
        if (lw <= avail && side == 2) x = b.right - pad - indentPx - lw;
        float y;
        if (st.valign.equals("center")) y = b.top + (b.height() - textH) / 2f;
        else if (st.valign.equals("top")) y = b.top + 2 * density;
        else y = b.bottom - textH - 2 * density;
        // A subscript sits lower and a superscript higher, by a share of the full size, and stays inside the cell.
        if ("sub".equals(st.script) || "super".equals(st.script)) {
            float shift = st.fontSize * 4f / 3f * zoom * 0.3f;
            y += "sub".equals(st.script) ? shift : -shift;
            y = Math.max(b.top, Math.min(y, b.bottom - textH));
        }
        canvas.save();
        canvas.clipRect(b);
        canvas.translate(x, y);
        lay.draw(canvas);
        canvas.restore();
    }

    /** The style as shown on screen: the file's style with the screen-only looks of this cell applied. */
    private Workbook.Style styleAt(int r, int c, Workbook.Cell cell) {
        Workbook.Style st = wb.styleAt(sheet, r, c);
        return looks == null ? st : ScreenLooks.apply(st, looks.get(sheetIdx, r, c));
    }

    /** Size factor of a subscript or superscript; 1 for normal text. */
    static float scriptScale(Workbook.Style st) {
        return "sub".equals(st.script) || "super".equals(st.script) ? 0.65f : 1f;
    }

    /** One paint for the drawing path: configured per cell and used at once, never kept. */
    private final TextPaint drawPaint = new TextPaint(Paint.ANTI_ALIAS_FLAG);

    /**
     * One paint per cell format, made once and never changed afterwards. A layout keeps the paint it was built with, so
     * a paint that is reconfigured for the next cell would redraw every cached cell in the wrong colour; a paint per
     * format cannot do that, and the construction and the Typeface lookup stop happening for every cell.
     */
    private final LinkedHashMap<String, TextPaint> paintsByFormat =
            new LinkedHashMap<String, TextPaint>(64, 0.75f, true) {
                @Override
                protected boolean removeEldestEntry(Map.Entry<String, TextPaint> eldest) {
                    return size() > 256;
                }
            };

    private TextPaint textPaint(Workbook.Style st) {
        String key = st.fontColor + "|" + st.fontSize + "|" + st.bold + "|" + st.italic + "|" + st.underline
                + "|" + st.strike + "|" + st.script + "|" + st.fontFace + "|" + st.themeFace + "|" + dark + "|" + zoom;
        TextPaint cached = paintsByFormat.get(key);
        if (cached != null) return cached;
        TextPaint made = textPaintInto(new TextPaint(Paint.ANTI_ALIAS_FLAG), st);
        paintsByFormat.put(key, made);
        return made;
    }

    /** Configures a paint for a style. A layout keeps the paint it was built with, so building gets its own. */
    private TextPaint textPaintInto(TextPaint tp, Workbook.Style st) {
        if (dark) {
            // In the dark look the text must read on the cell: its own fill, or the dark page where there is none.
            int under = DarkMode.fillFor(st.fillColor, dark);
            if (under == 0) under = tone(Color.WHITE);
            tp.setColor(DarkMode.readable(st.fontColor, under));
        } else {
            tp.setColor(st.fontColor);
        }
        // A subscript or superscript is drawn smaller; the baseline shift is in drawText.
        tp.setTextSize(st.fontSize * 4f / 3f * zoom * scriptScale(st));
        int style = (st.bold ? Typeface.BOLD : 0) | (st.italic ? Typeface.ITALIC : 0);
        // The family is resolved once for the whole process: Typeface.create(String, int) reaches MIUI's font settings
        // and blocks the calling thread while it reloads them, so a face must never be made again for a second cell.
        // The file's own face first, then a screen-only family, then the device default.
        tp.setTypeface(FaceCache.of(st.themeFace != null ? st.themeFace : st.fontFace, style));
        tp.setUnderlineText(st.underline);
        tp.setStrikeThruText(st.strike);
        return tp;
    }

    /** Distributed: words, or characters, spread evenly across the cell on one line. */
    private void drawDistributed(Canvas canvas, TextPaint tp, String s, Rect b, boolean rtlText, float avail, String valign) {
        List<String> units = CellFormat.distributedUnits(s);
        if (units.isEmpty()) return;
        double[] w = new double[units.size()];
        for (int i = 0; i < w.length; i++) w[i] = tp.measureText(units.get(i));
        double[] starts = CellFormat.distributedStarts(w, avail);
        Paint.FontMetrics fm = tp.getFontMetrics();
        float textH = fm.bottom - fm.top;
        float top;
        if ("center".equals(valign)) top = b.top + (b.height() - textH) / 2f;
        else if ("top".equals(valign)) top = b.top + 2 * density;
        else top = b.bottom - textH - 2 * density;
        float baseline = top - fm.top;
        canvas.save();
        canvas.clipRect(b);
        for (int i = 0; i < w.length; i++) {
            float x = rtlText ? (float) (b.right - pad - starts[i] - w[i]) : (float) (b.left + pad + starts[i]);
            canvas.drawText(units.get(i), x, baseline, tp);
        }
        canvas.restore();
    }

    /**
     * Justified wrapped text: each line but the last spreads its words across the full cell width.
     * The last line and a line that ends a paragraph stay at the start edge, as Excel draws them.
     * The line breaks come from the layout, so the wrapping is the same as for other wrapped text.
     */
    private void drawJustified(Canvas canvas, TextPaint tp, String s, StaticLayout lay, Rect b,
                               boolean rtlText, float avail, String valign, boolean distributed) {
        float textH = lay.getHeight();
        float top;
        if ("center".equals(valign)) top = b.top + (b.height() - textH) / 2f;
        else if ("top".equals(valign)) top = b.top + 2 * density;
        else top = b.bottom - textH - 2 * density;
        float edge = rtlText ? b.right - pad : b.left + pad;
        int last = lay.getLineCount() - 1;
        canvas.save();
        canvas.clipRect(b);
        for (int i = 0; i <= last; i++) {
            String line = s.substring(lay.getLineStart(i), lay.getLineEnd(i));
            float baseline = top + lay.getLineBaseline(i);
            boolean paraEnd = line.endsWith("\n");
            List<CellFormat.Piece> pieces = CellFormat.wrappedLinePieces(line, i == last, paraEnd, distributed,
                    avail, t -> tp.measureText(t));
            for (CellFormat.Piece p : pieces) {
                float w = tp.measureText(p.text);
                float x = rtlText ? (float) (edge - p.start - w) : (float) (edge + p.start);
                canvas.drawText(p.text, x, baseline, tp);
            }
        }
        canvas.restore();
    }

    /** side: 0 = left, 1 = center, 2 = right, on screen. */
    private StaticLayout buildLayout(CharSequence s, Workbook.Style st, boolean numeric, boolean rtlText, int side, float avail) {
        TextPaint tp = textPaint(st);
        boolean para = numeric ? false : rtlText;
        Layout.Alignment align = Layout.Alignment.ALIGN_NORMAL;
        boolean paraRtl = para;
        if (side == 2) align = paraRtl ? Layout.Alignment.ALIGN_NORMAL : Layout.Alignment.ALIGN_OPPOSITE;
        else if (side == 0) align = paraRtl ? Layout.Alignment.ALIGN_OPPOSITE : Layout.Alignment.ALIGN_NORMAL;
        else align = Layout.Alignment.ALIGN_CENTER;
        if (st.halign.equals("justify") || st.halign.equals("distributed")) align = Layout.Alignment.ALIGN_NORMAL;
        android.text.TextDirectionHeuristic dir = para ? TextDirectionHeuristics.RTL : TextDirectionHeuristics.LTR;
        if (st.wrap) {
            // Excel never splits a word with a hyphen. The platform default can, so the break strategy is
            // simple and hyphenation is off. These are Android layout settings with no host stand-in, so the
            // line breaks need a check on a phone: a long English word in a wrapped cell must move whole to the next line.
            return StaticLayout.Builder.obtain(s, 0, s.length(), tp, Math.max(1, (int) avail))
                    .setAlignment(align)
                    .setTextDirection(dir)
                    .setIncludePad(false)
                    .setBreakStrategy(Layout.BREAK_STRATEGY_SIMPLE)
                    .setHyphenationFrequency(Layout.HYPHENATION_FREQUENCY_NONE)
                    .build();
        }
        // One line: the newlines of a cell are drawn as spaces. The text itself is kept as it is handed in, so a search
        // mark on it is not lost on the way to the layout.
        CharSequence one = s;
        String flat = s.toString();
        if (flat.indexOf('\n') >= 0 || flat.indexOf('\r') >= 0) one = flat.replace('\n', ' ').replace('\r', ' ');
        // Natural width first, then a layout exactly that wide so alignment can be applied. The width is measured
        // directly: a probe layout a million pixels wide laid out every cell twice, and the measure says the same thing.
        float natural = tp.measureText(one, 0, one.length());
        int width = (int) Math.ceil(Math.max(1, natural)) + 1;
        return StaticLayout.Builder.obtain(one, 0, one.length(), tp, width)
                .setAlignment(Layout.Alignment.ALIGN_NORMAL)
                .setTextDirection(dir)
                .setIncludePad(false)
                .setEllipsize(null)
                .build();
    }

    static boolean isRtlText(String s) {
        for (int i = 0; i < s.length(); i++) {
            byte d = Character.getDirectionality(s.charAt(i));
            if (d == Character.DIRECTIONALITY_RIGHT_TO_LEFT || d == Character.DIRECTIONALITY_RIGHT_TO_LEFT_ARABIC) return true;
            if (d == Character.DIRECTIONALITY_LEFT_TO_RIGHT) return false;
        }
        return false;
    }
}
