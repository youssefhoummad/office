package com.hyv.excelviewer;

import android.graphics.Canvas;
import android.graphics.Color;
import android.graphics.Paint;
import android.graphics.Typeface;
import android.graphics.pdf.PdfDocument;
import com.hyv.excelviewer.xlsx.CellFormat;
import com.hyv.excelviewer.xlsx.ScreenLooks;
import com.hyv.excelviewer.xlsx.Workbook;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.util.ArrayList;
import java.util.Collections;
import java.util.List;

/**
 * Draws the current sheet of the working copy into a PDF on A4 pages. The page plan (PdfPages) decides the pages;
 * this class only draws. It shows the text the grid shows (display text, never formulas), the fills and bold the
 * screen shows, and the cell borders from the file. Grid lines are thin. Only the Android library draws here, so
 * this class is compiled by the APK build and not by the host tests. The working copy is never written.
 */
final class PdfExport {
    private PdfExport() {}

    /** The PDF bytes, the page count written, and whether the sheet was cut at the page cap. */
    static final class Result {
        final byte[] bytes;
        final int pages;
        final boolean cut;

        Result(byte[] bytes, int pages, boolean cut) {
            this.bytes = bytes;
            this.pages = pages;
            this.cut = cut;
        }
    }

    /** Space between a cell's edge and its text, in points at full size. */
    private static final float PAD = 3f;
    private static final float INDENT_STEP = 9f;

    /** The PDF of one sheet, or null when the sheet has nothing to show. */
    static Result render(Workbook wb, int sheetIndex, ScreenLooks looks) throws IOException {
        Workbook.Sheet sh = wb.sheets.get(sheetIndex);
        int maxR = -1, maxC = -1;
        for (long k : sh.cells.keySet()) {
            maxR = Math.max(maxR, (int) (k >> 14));
            maxC = Math.max(maxC, (int) (k & 0x3FFF));
        }
        if (maxR < 0) return null;
        List<Integer> cols = sh.visibleCols(maxC + 1);
        List<Integer> rows = new ArrayList<>();
        for (int r = 0; r <= maxR; r++) if (!sh.isRowHidden(r)) rows.add(r);
        if (cols.isEmpty() || rows.isEmpty()) return null;

        float[] colPts = PdfPages.colPoints(sh, cols);
        float[] rowPts = PdfPages.rowPoints(sh, rows);
        PdfPages.Plan plan = PdfPages.plan(colPts, rowPts);
        if (plan.pagesWritten == 0) return null;

        Paints paints = new Paints();
        PdfDocument doc = new PdfDocument();
        try {
            for (int i = 0; i < plan.pagesWritten; i++) {
                drawPage(doc, new Sheet(wb, sh, sheetIndex, looks, cols, rows, colPts, rowPts, plan.scale), plan, i, paints);
            }
            ByteArrayOutputStream out = new ByteArrayOutputStream();
            doc.writeTo(out);
            return new Result(out.toByteArray(), plan.pagesWritten, plan.cut);
        } finally {
            doc.close();
        }
    }

    /** What the pages draw from: the copy, its visible rows and columns, and their sizes. */
    private static final class Sheet {
        final Workbook wb;
        final Workbook.Sheet sh;
        final int sheetIndex;
        final ScreenLooks looks;
        final List<Integer> cols, rows;
        final float[] colPts, rowPts;
        final float s;

        Sheet(Workbook wb, Workbook.Sheet sh, int sheetIndex, ScreenLooks looks, List<Integer> cols, List<Integer> rows,
              float[] colPts, float[] rowPts, float s) {
            this.wb = wb;
            this.sh = sh;
            this.sheetIndex = sheetIndex;
            this.looks = looks;
            this.cols = cols;
            this.rows = rows;
            this.colPts = colPts;
            this.rowPts = rowPts;
            this.s = s;
        }
    }

    /** The paints for one document, made once. */
    private static final class Paints {
        final Paint fill = new Paint();
        final Paint grid = new Paint();
        final Paint edge = new Paint();
        final Paint text = new Paint(Paint.ANTI_ALIAS_FLAG);

        Paints() {
            fill.setStyle(Paint.Style.FILL);
            grid.setStyle(Paint.Style.STROKE);
            grid.setStrokeWidth(0.5f);
            grid.setColor(0xFFBDBDBD);
            edge.setStyle(Paint.Style.STROKE);
            edge.setStrokeWidth(0.9f);
            edge.setColor(Color.BLACK);
            text.setTypeface(Typeface.DEFAULT);
        }
    }

    private static void drawPage(PdfDocument doc, Sheet ctx, PdfPages.Plan plan, int index, Paints p) {
        int[] pg = PdfPages.pageAt(plan, index);
        PdfDocument.PageInfo info = new PdfDocument.PageInfo.Builder((int) plan.pageW, (int) plan.pageH, index + 1).create();
        PdfDocument.Page page = doc.startPage(info);
        Canvas canvas = page.getCanvas();
        float s = ctx.s;

        // Column positions for this page's group, in reading order: mirrored on a right-to-left sheet.
        List<Integer> order = new ArrayList<>();
        for (int j = pg[0]; j < pg[1]; j++) order.add(j);
        if (ctx.sh.rtl) Collections.reverse(order);
        float[] x = new float[ctx.cols.size()];
        float cx = PdfPages.MARGIN;
        for (int j : order) {
            x[j] = cx;
            cx += ctx.colPts[j] * s;
        }

        // The header row first, on every page; then this page's body rows.
        float y = PdfPages.MARGIN;
        drawRow(canvas, ctx, order, x, ctx.rows.get(PdfPages.HEADER_PLAN_ROW), y, ctx.rowPts[PdfPages.HEADER_PLAN_ROW] * s, p);
        y += ctx.rowPts[PdfPages.HEADER_PLAN_ROW] * s;
        for (int k = pg[2]; k < pg[3]; k++) {
            float h = ctx.rowPts[k] * s;
            drawRow(canvas, ctx, order, x, ctx.rows.get(k), y, h, p);
            y += h;
        }

        // Page number at the bottom, in the margin.
        p.text.setTypeface(Typeface.DEFAULT);
        p.text.setTextSize(9f);
        p.text.setColor(Color.DKGRAY);
        p.text.setTextAlign(Paint.Align.CENTER);
        p.text.setUnderlineText(false);
        p.text.setStrikeThruText(false);
        canvas.drawText("صفحة " + (index + 1) + " من " + plan.pagesWritten, plan.pageW / 2f,
                plan.pageH - PdfPages.MARGIN / 2f, p.text);

        doc.finishPage(page);
    }

    private static void drawRow(Canvas canvas, Sheet ctx, List<Integer> order, float[] x, int r, float top, float h, Paints p) {
        for (int j : order) {
            int c = ctx.cols.get(j);
            float left = x[j];
            float w = ctx.colPts[j] * ctx.s;
            Workbook.Cell cell = ctx.sh.cell(r, c);
            ScreenLooks.Look look = ctx.looks == null ? null : ctx.looks.get(ctx.sheetIndex, r, c);
            Workbook.Style st = ScreenLooks.apply(ctx.wb.styleAt(ctx.sh, r, c), look);

            if (st.fillColor != 0) {
                p.fill.setColor(st.fillColor);
                canvas.drawRect(left, top, left + w, top + h, p.fill);
            }
            canvas.drawRect(left, top, left + w, top + h, p.grid);

            String s = ctx.wb.displayText(cell);
            if (!s.isEmpty()) drawText(canvas, s, cell, st, left, top, w, h, ctx, p);

            if ((st.borders & 1) != 0) canvas.drawLine(left, top, left, top + h, p.edge);
            if ((st.borders & 2) != 0) canvas.drawLine(left + w, top, left + w, top + h, p.edge);
            if ((st.borders & 4) != 0) canvas.drawLine(left, top, left + w, top, p.edge);
            if ((st.borders & 8) != 0) canvas.drawLine(left, top + h, left + w, top + h, p.edge);
        }
    }

    private static void drawText(Canvas canvas, String s, Workbook.Cell cell, Workbook.Style st,
                                 float left, float top, float w, float h, Sheet ctx, Paints p) {
        float size = st.fontSize * ctx.s;
        if (size < 1f) size = 1f;
        boolean numeric = cell != null && cell.type == Workbook.T_NUM;
        boolean rtlText = !numeric && GridView.isRtlText(s);
        int side = CellFormat.alignSideFor(st.halign, ctx.sh.rtl, cell == null ? Workbook.T_EMPTY : cell.type, rtlText);

        int style = (st.bold ? Typeface.BOLD : Typeface.NORMAL) | (st.italic ? Typeface.ITALIC : Typeface.NORMAL);
        p.text.setTypeface(Typeface.create(Typeface.DEFAULT, style));
        p.text.setTextSize(size);
        p.text.setColor(st.fontColor);
        p.text.setUnderlineText(st.underline);
        p.text.setStrikeThruText(st.strike);
        boolean sideAligned = "left".equals(st.halign) || "right".equals(st.halign);
        float indent = sideAligned ? st.indent * INDENT_STEP * ctx.s : 0f;

        float tx;
        if (side == 2) {
            p.text.setTextAlign(Paint.Align.RIGHT);
            tx = left + w - PAD * ctx.s - indent;
        } else if (side == 1) {
            p.text.setTextAlign(Paint.Align.CENTER);
            tx = left + w / 2f;
        } else {
            p.text.setTextAlign(Paint.Align.LEFT);
            tx = left + PAD * ctx.s + indent;
        }

        Paint.FontMetrics fm = p.text.getFontMetrics();
        float pad = PAD * ctx.s;
        float ty;
        if ("top".equals(st.valign)) ty = top + pad - fm.ascent;
        else if ("center".equals(st.valign) || "middle".equals(st.valign)) ty = top + h / 2f - (fm.ascent + fm.descent) / 2f;
        else ty = top + h - pad - fm.descent;

        canvas.save();
        canvas.clipRect(left, top, left + w, top + h);
        canvas.drawText(s, tx, ty, p.text);
        canvas.restore();
    }
}
