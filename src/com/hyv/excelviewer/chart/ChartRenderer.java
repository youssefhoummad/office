package com.hyv.excelviewer.chart;

import android.graphics.Canvas;
import android.graphics.Color;
import android.graphics.Paint;
import android.graphics.Path;
import android.graphics.RectF;
import java.util.Locale;

/**
 * Draws a ChartModel into a rectangle. Every view calls this and nothing else: a chart looks the same in a slide, a
 * page and a sheet because there is one renderer, not three.
 */
public final class ChartRenderer {
    private final Paint fill = new Paint(Paint.ANTI_ALIAS_FLAG);
    private final Paint line = new Paint(Paint.ANTI_ALIAS_FLAG);
    private final Paint text = new Paint(Paint.ANTI_ALIAS_FLAG);
    private final Paint font = new Paint(Paint.ANTI_ALIAS_FLAG);
    private final Path path = new Path();
    private final RectF arc = new RectF();

    /** What a chart of a kind this build does not draw yet says, instead of drawing a wrong guess. */
    public static String notDrawnLine(String typeName) {
        String name = typeName == null || typeName.isEmpty() ? "هذا المخطط" : "مخطط " + typeName;
        return name + " لم يُرسم بعد";
    }

    public void draw(Canvas canvas, ChartModel chart, RectF bounds, float baseTextPx) {
        if (chart == null) return;
        float unit = Math.max(5f, baseTextPx);
        line.setStyle(Paint.Style.STROKE);
        fill.setStyle(Paint.Style.FILL);
        text.setColor(0xFF404040);
        text.setTextSize(unit);
        if (chart.chartAreaFill != null) {
            fill.setColor(colour(chart.chartAreaFill, Color.WHITE));
            canvas.drawRect(bounds, fill);
        }
        if (chart.kind == ChartModel.Kind.UNSUPPORTED) {
            fill.setColor(0xFFF4F4F4);
            canvas.drawRect(bounds, fill);
            line.setColor(0xFFC9C9C9);
            line.setStrokeWidth(Math.max(1f, unit * 0.12f));
            canvas.drawRect(bounds, line);
            text.setColor(0xFF808080);
            text.setTextSize(unit);
            text.setTextAlign(Paint.Align.CENTER);
            canvas.drawText(notDrawnLine(chart.typeName), bounds.centerX(), bounds.centerY(), text);
            text.setTextAlign(Paint.Align.LEFT);
            return;
        }
        RectF plot = new RectF(bounds);
        if (chart.title != null) {
            text.setColor(0xFF262626);
            text.setTextSize(unit * 1.45f);
            text.setTextAlign(Paint.Align.CENTER);
            // A title that mixes Arabic and a number keeps the number's own order, and wraps rather than
            // running off the frame, the way a spreadsheet draws it.
            java.util.List<String> lines = wrapTitle(isolateNumbers(chart.title), text, bounds.width() - unit * 2, 2);
            float y = bounds.top + unit * 1.45f;
            for (String line : lines) {
                canvas.drawText(line, bounds.centerX(), y, text);
                y += unit * 1.75f;
            }
            text.setTextAlign(Paint.Align.LEFT);
            text.setTextSize(unit);
            plot.top += unit * (1.2f + lines.size() * 1.75f);
        }
        if (chart.kind == ChartModel.Kind.PIE || chart.kind == ChartModel.Kind.DOUGHNUT) {
            drawPie(canvas, chart, plot, unit);
            return;
        }
        float legendWidth = chart.legend ? legendWidth(chart, unit) : 0;
        if (chart.legend && "b".equals(chart.legendPosition)) {
            plot.bottom -= unit * (chart.series.size() * 1.35f + 0.4f);
        } else if (chart.legend && "t".equals(chart.legendPosition)) {
            plot.top += unit * (chart.series.size() * 1.35f + 0.4f);
        } else if (chart.legend && "l".equals(chart.legendPosition)) {
            plot.left += legendWidth;
        } else {
            plot.right -= legendWidth;
        }
        float[] scale = scaleOf(chart);
        float min = scale[0], max = scale[1], step = scale[2];
        float[] tickValues = tickValues(chart, min, max, step);
        int ticks = tickValues.length - 1;
        boolean horizontalBars = chart.kind == ChartModel.Kind.BAR;
        boolean radar = chart.kind == ChartModel.Kind.RADAR;
        String widest = "";
        for (int i = 0; i <= ticks; i++) {
            String label = number(tickValues[i], formatOf(chart));
            if (text.measureText(label) > text.measureText(widest)) widest = label;
        }
        float labelRoom = text.measureText(widest) + unit * 0.8f;
        if (horizontalBars) plot.bottom -= unit * 1.6f;
        else if (radar) plot.inset(unit * 2.4f, unit * 2.4f);
        else plot.left += labelRoom;
        plot.bottom -= horizontalBars ? 0 : unit * 1.6f;
        plot.inset(unit * 0.2f, unit * 0.2f);
        if (plot.width() < unit * 3 || plot.height() < unit * 3) return;
        if (chart.plotAreaFill != null) {
            fill.setColor(colour(chart.plotAreaFill, Color.WHITE));
            canvas.drawRect(plot, fill);
        }
        line.setStrokeWidth(Math.max(1f, unit * 0.09f));
        int points = Math.max(1, chart.pointCount());
        float slot = (horizontalBars ? plot.height() : plot.width()) / points;
        if (!radar) {
        // Gridlines and the value axis labels.
        for (int i = 0; i <= ticks; i++) {
            float value = tickValues[i];
            float fraction = fraction(chart, value, min, max);
            float at = horizontalBars ? plot.left + plot.width() * fraction : plot.bottom - plot.height() * fraction;
            if (chart.minorGridlines && i > 0) {
                line.setColor(0xFFEDEDED);
                for (int sub = 1; sub < 5; sub++) {
                    float between = min + (value - min) * sub / 5f;
                    float subFraction = fraction(chart, between, min, max);
                    float subAt = horizontalBars ? plot.left + plot.width() * subFraction
                            : plot.bottom - plot.height() * subFraction;
                    if (horizontalBars) canvas.drawLine(subAt, plot.top, subAt, plot.bottom, line);
                    else canvas.drawLine(plot.left, subAt, plot.right, subAt, line);
                }
            }
            if (chart.valueGridlines && i > 0) {
                line.setColor(0xFFD9D9D9);
                if (horizontalBars) canvas.drawLine(at, plot.top, at, plot.bottom, line);
                else canvas.drawLine(plot.left, at, plot.right, at, line);
            }
            String label = number(value, formatOf(chart));
            text.setColor(0xFF595959);
            if (horizontalBars) {
                text.setTextAlign(Paint.Align.CENTER);
                canvas.drawText(label, at, plot.bottom + unit * 1.25f, text);
            } else {
                text.setTextAlign(Paint.Align.RIGHT);
                canvas.drawText(label, plot.left - unit * 0.3f, at + unit * 0.35f, text);
            }
        }
        text.setTextAlign(Paint.Align.LEFT);
        line.setColor(0xFFA6A6A6);
        canvas.drawLine(plot.left, plot.bottom, plot.right, plot.bottom, line);
        canvas.drawLine(plot.left, plot.top, plot.left, plot.bottom, line);
        // Category labels under the axis.
        text.setColor(0xFF595959);
        text.setTextSize(unit * 0.95f);
        for (int i = 0; i < points; i++) {
            if (chart.kind == ChartModel.Kind.SCATTER || chart.kind == ChartModel.Kind.BUBBLE) break;
            int at = position(chart, i, points);
            String label = i < chart.categories.size() ? chart.categories.get(i) : String.valueOf(i + 1);
            String shown = clip(label, text, slot * 0.95f);
            if (horizontalBars) {
                text.setTextAlign(Paint.Align.RIGHT);
                canvas.drawText(shown, plot.left - unit * 0.3f, plot.bottom - slot * (at + 0.5f) + unit * 0.3f, text);
            } else {
                text.setTextAlign(Paint.Align.CENTER);
                canvas.drawText(shown, plot.left + slot * (at + 0.5f), plot.bottom + unit * 1.35f, text);
            }
        }
        }
        text.setTextAlign(Paint.Align.LEFT);
        text.setTextSize(unit);
        if (chart.kind == ChartModel.Kind.LINE) {
            drawLines(canvas, chart, plot, min, max, unit, points, slot);
        } else if (chart.kind == ChartModel.Kind.AREA) {
            drawArea(canvas, chart, plot, min, max, unit, points, slot);
        } else if (chart.kind == ChartModel.Kind.SCATTER || chart.kind == ChartModel.Kind.BUBBLE) {
            drawScatter(canvas, chart, plot, min, max, unit);
        } else if (chart.kind == ChartModel.Kind.RADAR) {
            drawRadar(canvas, chart, plot, max, unit, points);
        } else {
            drawBars(canvas, chart, plot, min, max, unit, points, slot, horizontalBars);
        }
        if (chart.legend) drawLegend(canvas, chart, bounds, plot, unit, legendWidth);
    }

    private void drawBars(Canvas canvas, ChartModel chart, RectF plot, float min, float max, float unit, int points,
                          float slot, boolean horizontal) {
        int count = Math.max(1, chart.series.size());
        boolean stacked = chart.stacked();
        float group = slot * 0.78f;
        float bar = stacked ? group : group / count;
        float[] running = new float[points];
        for (int s = 0; s < chart.series.size(); s++) {
            ChartModel.Series series = chart.series.get(s);
            fill.setColor(colour(series.colour, 0xFF4472C4));
            for (int i = 0; i < points && i < series.values.length; i++) {
                float value = Math.max(0, series.values[i]);
                if (chart.grouping == ChartModel.Grouping.PERCENT) {
                    float total = chart.totalAt(i);
                    value = total <= 0 ? 0 : value / total * max;
                }
                float zero = chart.logScale ? 0f : fraction(chart, 0, min, max);
                float span = fraction(chart, value, min, max) - zero;
                int at = position(chart, i, points);
                if (horizontal) {
                    float length = plot.width() * span;
                    float top = plot.bottom - slot * (at + 1) + (slot - group) / 2f + (stacked ? 0 : bar * s);
                    float base = plot.left + plot.width() * (stacked
                            ? fraction(chart, running[i], min, max) : zero);
                    canvas.drawRect(Math.min(base, base + length), top, Math.max(base, base + length),
                            top + (stacked ? group : bar), fill);
                    if (chart.dataLabels && chart.labelValue) {
                        text.setColor(0xFF404040);
                        text.setTextSize(unit * 0.9f);
                        text.setTextAlign(Paint.Align.LEFT);
                        canvas.drawText(label(chart, value), Math.max(base, base + length) + unit * 0.25f,
                                top + (stacked ? group : bar) * 0.7f, text);
                        text.setTextSize(unit);
                    }
                } else {
                    float height = plot.height() * span;
                    float left = plot.left + slot * at + (slot - group) / 2f + (stacked ? 0 : bar * s);
                    float base = plot.bottom - plot.height() * (stacked
                            ? fraction(chart, running[i], min, max) : zero);
                    canvas.drawRect(left, Math.min(base, base - height), left + (stacked ? group : bar),
                            Math.max(base, base - height), fill);
                    if (chart.dataLabels && chart.labelValue) {
                        text.setColor(0xFF404040);
                        text.setTextSize(unit * 0.9f);
                        text.setTextAlign(Paint.Align.CENTER);
                        canvas.drawText(label(chart, value), left + (stacked ? group : bar) / 2f,
                                Math.min(base, base - height) - unit * 0.3f, text);
                        text.setTextSize(unit);
                        text.setTextAlign(Paint.Align.LEFT);
                    }
                }
                running[i] += value;
            }
        }
    }

    private void drawLines(Canvas canvas, ChartModel chart, RectF plot, float min, float max, float unit,
                           int points, float slot) {
        float[] running = new float[points];
        float[] lineTops = new float[points];
        for (int s = 0; s < chart.series.size(); s++) {
            ChartModel.Series series = chart.series.get(s);
            int colour = colour(series.colour, 0xFF4472C4);
            line.setColor(colour);
            line.setStrokeWidth(Math.max(1.4f, unit * 0.18f));
            line.setStrokeJoin(Paint.Join.ROUND);
            path.reset();
            float[] curveX = new float[points], curveY = new float[points];
            int curveCount = 0;
            boolean started = false;
            for (int i = 0; i < points && i < series.values.length; i++) {
                float value = Math.max(0, series.values[i]);
                if (chart.grouping == ChartModel.Grouping.PERCENT) {
                    float total = chart.totalAt(i);
                    value = total <= 0 ? 0 : value / total * max;
                }
                float base = chart.stacked() ? running[i] : 0;
                running[i] += value;
                float x = plot.left + slot * (position(chart, i, points) + 0.5f);
                float y = plot.bottom - plot.height() * fraction(chart, base + value, min, max);
                if (i < lineTops.length) lineTops[i] = y;
                if (curveCount < curveX.length) {
                    curveX[curveCount] = x;
                    curveY[curveCount] = y;
                    curveCount++;
                }
                if (!started) {
                    path.moveTo(x, y);
                    started = true;
                } else path.lineTo(x, y);
            }
            if (started) {
                if (series.smooth) smoothPath(path, curveX, curveY, curveCount);
                canvas.drawPath(path, line);
            }
            if (series.markers) {
                fill.setColor(colour);
                for (int i = 0; i < points && i < lineTops.length; i++) {
                    float x = plot.left + slot * (position(chart, i, points) + 0.5f);
                    canvas.drawCircle(x, lineTops[i], Math.max(2f, unit * 0.26f), fill);
                }
            }
            if (chart.dataLabels && chart.labelValue) {
                text.setColor(0xFF404040);
                text.setTextSize(unit * 0.9f);
                text.setTextAlign(Paint.Align.CENTER);
                for (int i = 0; i < points && i < series.values.length; i++) {
                    float x = plot.left + slot * (position(chart, i, points) + 0.5f);
                    float shown = Math.max(0, series.values[i]);
                    if (chart.stacked()) {
                        for (int k = 0; k < s && k < chart.series.size(); k++) {
                            float[] other = chart.series.get(k).values;
                            if (i < other.length) shown += Math.max(0, other[i]);
                        }
                    }
                    canvas.drawText(label(chart, shown), x, lineTops[i] - unit * 0.45f, text);
                }
                text.setTextSize(unit);
                text.setTextAlign(Paint.Align.LEFT);
            }
        }
    }

    /** A curve through the points the file calls smooth: cubic pieces whose handles follow their neighbours. */
    private void smoothPath(Path path, float[] xs, float[] ys, int count) {
        path.reset();
        if (count <= 0) return;
        path.moveTo(xs[0], ys[0]);
        for (int i = 0; i < count - 1; i++) {
            float x0 = i > 0 ? xs[i - 1] : xs[i], y0 = i > 0 ? ys[i - 1] : ys[i];
            float x1 = xs[i], y1 = ys[i];
            float x2 = xs[i + 1], y2 = ys[i + 1];
            float x3 = i + 2 < count ? xs[i + 2] : x2, y3 = i + 2 < count ? ys[i + 2] : y2;
            path.cubicTo(x1 + (x2 - x0) / 6f, y1 + (y2 - y0) / 6f,
                    x2 - (x3 - x1) / 6f, y2 - (y3 - y1) / 6f, x2, y2);
        }
    }

    /** An area plot: the line, closed to the axis and filled; stacked areas add up as the bars do. */
    private void drawArea(Canvas canvas, ChartModel chart, RectF plot, float min, float max, float unit,
                          int points, float slot) {
        float[] running = new float[points];
        for (ChartModel.Series series : chart.series) {
            int colour = colour(series.colour, 0xFF4472C4);
            Path shape = new Path();
            boolean started = false;
            float[] tops = new float[points];
            for (int i = 0; i < points; i++) {
                float value = i < series.values.length ? Math.max(0, series.values[i]) : 0;
                if (chart.grouping == ChartModel.Grouping.PERCENT) {
                    float total = chart.totalAt(i);
                    value = total <= 0 ? 0 : value / total * max;
                }
                float base = chart.stacked() ? running[i] : 0;
                running[i] += value;
                float y = plot.bottom - plot.height() * fraction(chart, base + value, min, max);
                tops[i] = y;
                float x = plot.left + slot * (position(chart, i, points) + 0.5f);
                if (!started) {
                    shape.moveTo(x, y);
                    started = true;
                } else shape.lineTo(x, y);
            }
            if (!started) continue;
            // Close the area down to the axis, so the fill reads as an area and not as a ribbon.
            shape.lineTo(plot.left + slot * (position(chart, points - 1, points) + 0.5f), plot.bottom);
            shape.lineTo(plot.left + slot * (position(chart, 0, points) + 0.5f), plot.bottom);
            shape.close();
            fill.setColor(colour);
            fill.setAlpha(200);
            canvas.drawPath(shape, fill);
            fill.setAlpha(255);
            line.setColor(colour);
            line.setStrokeWidth(Math.max(1.2f, unit * 0.15f));
            path.reset();
            for (int i = 0; i < points; i++) {
                float x = plot.left + slot * (position(chart, i, points) + 0.5f);
                if (i == 0) path.moveTo(x, tops[i]);
                else path.lineTo(x, tops[i]);
            }
            canvas.drawPath(path, line);
        }
    }

    /** A scatter or bubble plot: numeric x and y, with markers, a line when the file asks for one. */
    private void drawScatter(Canvas canvas, ChartModel chart, RectF plot, float min, float max, float unit) {
        float maxX = Float.NaN, minX = Float.NaN;
        for (ChartModel.Series series : chart.series) {
            for (float x : series.xValues == null ? new float[0] : series.xValues) {
                maxX = Float.isNaN(maxX) ? x : Math.max(maxX, x);
                minX = Float.isNaN(minX) ? x : Math.min(minX, x);
            }
        }
        if (Float.isNaN(maxX) || maxX <= minX) {
            minX = 0;
            maxX = Math.max(1, chart.pointCount());
        }
        float xSpan = maxX - minX;
        float maxSize = 0;
        for (ChartModel.Series series : chart.series) {
            for (float size : series.sizes == null ? new float[0] : series.sizes) maxSize = Math.max(maxSize, size);
        }
        for (ChartModel.Series series : chart.series) {
            int colour = colour(series.colour, 0xFF4472C4);
            float[] xs = series.xValues == null ? new float[0] : series.xValues;
            if (chart.scatterLines && !series.noLine) {
                line.setColor(colour);
                line.setStrokeWidth(Math.max(1.2f, unit * 0.16f));
                path.reset();
                float[] curveX = new float[xs.length], curveY = new float[xs.length];
                int curveCount = 0;
                boolean begun = false;
                for (int i = 0; i < xs.length && i < series.values.length; i++) {
                    float px = plot.left + plot.width() * ((xs[i] - minX) / xSpan);
                    float py = plot.bottom - plot.height() * fraction(chart, series.values[i], min, max);
                    curveX[curveCount] = px;
                    curveY[curveCount] = py;
                    curveCount++;
                    if (!begun) {
                        path.moveTo(px, py);
                        begun = true;
                    } else path.lineTo(px, py);
                }
                if (begun) {
                    if (series.smooth) smoothPath(path, curveX, curveY, curveCount);
                    canvas.drawPath(path, line);
                }
            }
            if (series.markers || series.smooth || chart.kind == ChartModel.Kind.SCATTER
                    || chart.kind == ChartModel.Kind.BUBBLE) {
                fill.setColor(colour);
                for (int i = 0; i < xs.length && i < series.values.length; i++) {
                    float px = plot.left + plot.width() * ((xs[i] - minX) / xSpan);
                    float py = plot.bottom - plot.height() * fraction(chart, series.values[i], min, max);
                    float radius = Math.max(2f, unit * 0.28f);
                    if (chart.kind == ChartModel.Kind.BUBBLE && maxSize > 0 && series.sizes != null
                            && i < series.sizes.length) {
                        radius = Math.max(2f, (float) Math.sqrt(series.sizes[i] / maxSize) * Math.min(plot.width(), plot.height()) * 0.09f);
                    }
                    fill.setAlpha(chart.kind == ChartModel.Kind.BUBBLE ? 150 : 255);
                    canvas.drawCircle(px, py, radius, fill);
                }
                fill.setAlpha(255);
            }
        }
        // The numbers the x axis carries, since a scatter has no categories to name.
        text.setColor(0xFF595959);
        text.setTextSize(unit * 0.95f);
        text.setTextAlign(Paint.Align.CENTER);
        for (int i = 0; i <= 4; i++) {
            float value = minX + xSpan * i / 4f;
            canvas.drawText(number(value, null), plot.left + plot.width() * i / 4f, plot.bottom + unit * 1.35f, text);
        }
        text.setTextSize(unit);
        text.setTextAlign(Paint.Align.LEFT);
    }

    /** A radar plot: rings and spokes, one closed line per series, filled only when the file fills it. */
    private void drawRadar(Canvas canvas, ChartModel chart, RectF plot, float max, float unit, int points) {
        float cx = plot.centerX(), cy = plot.centerY();
        float radius = Math.max(1f, Math.min(plot.width(), plot.height()) * 0.5f);
        int n = Math.max(3, points);
        line.setColor(0xFFD9D9D9);
        line.setStrokeWidth(Math.max(1f, unit * 0.08f));
        for (int ring = 1; ring <= 3; ring++) {
            Path web = new Path();
            for (int i = 0; i < n; i++) {
                double angle = -Math.PI / 2 + i * 2 * Math.PI / n;
                float r = radius * ring / 3f;
                float x = cx + (float) (Math.cos(angle) * r), y = cy + (float) (Math.sin(angle) * r);
                if (i == 0) web.moveTo(x, y); else web.lineTo(x, y);
            }
            web.close();
            canvas.drawPath(web, line);
        }
        for (int i = 0; i < n; i++) {
            double angle = -Math.PI / 2 + i * 2 * Math.PI / n;
            canvas.drawLine(cx, cy, cx + (float) (Math.cos(angle) * radius), cy + (float) (Math.sin(angle) * radius), line);
        }
        // Each category name sits outside its own spoke, and the scale runs up the top spoke.
        text.setColor(0xFF595959);
        text.setTextSize(unit * 0.95f);
        for (int i = 0; i < n; i++) {
            String label = i < chart.categories.size() ? chart.categories.get(i) : String.valueOf(i + 1);
            double angle = -Math.PI / 2 + i * 2 * Math.PI / n;
            float x = cx + (float) (Math.cos(angle) * (radius + unit * 0.9f));
            float y = cy + (float) (Math.sin(angle) * (radius + unit * 0.9f)) + unit * 0.35f;
            float cos = (float) Math.cos(angle);
            if (Math.abs(cos) < 0.3f) text.setTextAlign(Paint.Align.CENTER);
            else text.setTextAlign(cos > 0 ? Paint.Align.LEFT : Paint.Align.RIGHT);
            canvas.drawText(clip(label, text, unit * 5), x, y, text);
        }
        text.setTextAlign(Paint.Align.LEFT);
        for (int i = 1; i <= 3; i++) {
            canvas.drawText(number(max * i / 3f, chart.valueFormat), cx + unit * 0.3f,
                    cy - radius * i / 3f + unit * 0.35f, text);
        }
        text.setTextSize(unit);
        for (ChartModel.Series series : chart.series) {
            int colour = colour(series.colour, 0xFF4472C4);
            Path ring = new Path();
            for (int i = 0; i < n; i++) {
                float value = i < series.values.length ? Math.max(0, series.values[i]) : 0;
                double angle = -Math.PI / 2 + i * 2 * Math.PI / n;
                float r = radius * (max <= 0 ? 0 : Math.min(1f, value / max));
                float x = cx + (float) (Math.cos(angle) * r), y = cy + (float) (Math.sin(angle) * r);
                if (i == 0) ring.moveTo(x, y); else ring.lineTo(x, y);
            }
            ring.close();
            if (chart.radarFilled) {
                fill.setColor(colour);
                fill.setAlpha(110);
                canvas.drawPath(ring, fill);
                fill.setAlpha(255);
            }
            line.setColor(colour);
            line.setStrokeWidth(Math.max(1.2f, unit * 0.16f));
            canvas.drawPath(ring, line);
            if (series.markers) {
                fill.setColor(colour);
                for (int i = 0; i < n; i++) {
                    float value = i < series.values.length ? Math.max(0, series.values[i]) : 0;
                    double angle = -Math.PI / 2 + i * 2 * Math.PI / n;
                    float r = radius * (max <= 0 ? 0 : Math.min(1f, value / max));
                    canvas.drawCircle(cx + (float) (Math.cos(angle) * r), cy + (float) (Math.sin(angle) * r),
                            Math.max(2f, unit * 0.24f), fill);
                }
            }
        }
    }

    private void drawPie(Canvas canvas, ChartModel chart, RectF plot, float unit) {
        if (chart.series.isEmpty()) return;
        ChartModel.Series series = chart.series.get(0);
        float total = 0;
        for (float v : series.values) total += Math.max(0, v);
        if (total <= 0) return;
        float legendRoom = chart.legend ? legendWidth(chart, unit) : 0;
        RectF room = new RectF(plot.left, plot.top, plot.right - legendRoom, plot.bottom);
        boolean labels = chart.dataLabels && (chart.labelCategory || chart.labelPercent || chart.labelValue);
        float radius = Math.max(1f, Math.min(room.width(), room.height()) * (labels ? 0.34f : 0.44f));
        float cx = room.centerX(), cy = room.centerY();
        float inner = chart.kind == ChartModel.Kind.DOUGHNUT ? radius * chart.holeSize : 0;
        float start = -90;
        for (int i = 0; i < series.values.length; i++) {
            float sweep = Math.max(0, series.values[i]) / total * 360f;
            String own = i < series.pointColours.size() ? series.pointColours.get(i) : null;
            if (own == null && chart.varyColors && chart.palette != null && chart.palette.length > 0) {
                own = chart.palette[i % chart.palette.length];
            }
            fill.setColor(colour(own != null ? own : series.colour, 0xFF4472C4));
            // A slice the file pulls out sits a little further from the centre, along its own middle.
            double mid = Math.toRadians(start + sweep / 2);
            float ox = (float) (Math.cos(mid) * radius * series.explosion);
            float oy = (float) (Math.sin(mid) * radius * series.explosion);
            float sx = cx + ox, sy = cy + oy;
            arc.set(sx - radius, sy - radius, sx + radius, sy + radius);
            if (inner <= 0) canvas.drawArc(arc, start, sweep, true, fill);
            else {
                Path slice = new Path();
                slice.arcTo(arc, start, sweep, true);
                RectF hole = new RectF(sx - inner, sy - inner, sx + inner, sy + inner);
                slice.arcTo(hole, start + sweep, -sweep, false);
                slice.close();
                canvas.drawPath(slice, fill);
            }
            start += sweep;
        }
        if (labels) {
            text.setColor(0xFF404040);
            text.setTextSize(unit * 0.9f);
            text.setTextAlign(Paint.Align.CENTER);
            float at = -90;
            for (int i = 0; i < series.values.length; i++) {
                float sweep = Math.max(0, series.values[i]) / total * 360f;
                double mid = Math.toRadians(at + sweep / 2);
                float lx = cx + (float) (Math.cos(mid) * (radius + unit * 1.3f));
                float ly = cy + (float) (Math.sin(mid) * (radius + unit * 1.3f));
                String category = i < chart.categories.size() ? chart.categories.get(i) : "";
                String percent = chart.labelFormat != null && chart.labelFormat.contains("%")
                        ? number(series.values[i] / total, chart.labelFormat)
                        : Math.round(series.values[i] / total * 100) + "%";
                String amount = label(chart, series.values[i]);
                if (chart.labelCategory) {
                    canvas.drawText(category, lx, chart.labelPercent ? ly - unit * 0.3f : ly, text);
                    if (chart.labelPercent) canvas.drawText(percent, lx, ly + unit * 1.1f, text);
                } else if (chart.labelPercent) {
                    canvas.drawText(percent, lx, ly, text);
                } else if (chart.labelValue) {
                    canvas.drawText(amount, lx, ly, text);
                }
                at += sweep;
            }
            text.setTextSize(unit);
            text.setTextAlign(Paint.Align.LEFT);
        }
        if (chart.legend) drawPieLegend(canvas, chart, plot, unit, legendRoom);
    }

    private void drawPieLegend(Canvas canvas, ChartModel chart, RectF plot, float unit, float legendRoom) {
        float x = plot.right - legendRoom + unit * 0.5f;
        float y = plot.top + unit;
        ChartModel.Series series = chart.series.isEmpty() ? null : chart.series.get(0);
        int items = Math.max(chart.categories.size(), series == null ? 0 : series.values.length);
        for (int i = 0; i < items && i < 40; i++) {
            String own = series != null && i < series.pointColours.size() ? series.pointColours.get(i) : null;
            if (own == null && chart.varyColors && chart.palette != null && chart.palette.length > 0) {
                own = chart.palette[i % chart.palette.length];
            }
            fill.setColor(colour(own != null ? own : series == null ? null : series.colour, 0xFF4472C4));
            canvas.drawRect(x, y - unit * 0.7f, x + unit, y + unit * 0.3f, fill);
            text.setColor(0xFF404040);
            text.setTextSize(unit * 0.95f);
            String label = i < chart.categories.size() ? chart.categories.get(i) : "الفئة " + (i + 1);
            canvas.drawText(clip(label, text, legendRoom - unit * 2), x + unit * 1.4f, y, text);
            y += unit * 1.35f;
        }
        text.setTextSize(unit);
    }

    private void drawLegend(Canvas canvas, ChartModel chart, RectF bounds, RectF plot, float unit,
                            float legendWidth) {
        float x = plot.right + unit * 0.6f;
        float y = plot.top + unit;
        if ("b".equals(chart.legendPosition)) {
            x = plot.left;
            y = plot.bottom + unit * 2.6f;
        } else if ("t".equals(chart.legendPosition)) {
            x = plot.left;
            y = plot.top - unit * (chart.series.size() * 1.35f);
        } else if ("l".equals(chart.legendPosition)) {
            x = bounds.left + unit * 0.2f;
            y = plot.top + unit;
        }
        for (ChartModel.Series series : chart.series) {
            fill.setColor(colour(series.colour, 0xFF4472C4));
            canvas.drawRect(x, y - unit * 0.7f, x + unit, y + unit * 0.3f, fill);
            text.setColor(0xFF404040);
            text.setTextSize(unit * 0.95f);
            String name = series.name == null || series.name.isEmpty() ? "السلسلة" : series.name;
            canvas.drawText(clip(name, text, Math.max(unit * 4, legendWidth - unit * 2)), x + unit * 1.4f, y, text);
            y += unit * 1.35f;
        }
        text.setTextSize(unit);
    }

    private float legendWidth(ChartModel chart, float unit) {
        float widest = 0;
        for (ChartModel.Series series : chart.series) {
            String name = series.name == null || series.name.isEmpty() ? "السلسلة" : series.name;
            widest = Math.max(widest, text.measureText(name));
        }
        for (String category : chart.categories) widest = Math.max(widest, text.measureText(category));
        return Math.min(widest + unit * 2.4f, unit * 14);
    }

    /** The axis top and the step between its lines: round numbers, as a spreadsheet would choose them. */
    /** The plot's minimum, maximum and step: the file's own when it fixes them, else round numbers. */
    /** The format the value axis writes: a percent plot says percentages even when the file gives no format. */
    static String formatOf(ChartModel chart) {
        if (chart.valueFormat != null && !chart.valueFormat.isEmpty()
                && !"General".equals(chart.valueFormat)) {
            return chart.valueFormat;
        }
        return chart.grouping == ChartModel.Grouping.PERCENT ? "0%" : null;
    }

    /** A value's place on the axis, from 0 at its foot to 1 at its top; a log axis spaces by decade. */
    static float fraction(ChartModel chart, float value, float min, float max) {
        if (chart.logScale && min > 0 && max > min) {
            double low = Math.log10(min), high = Math.log10(max);
            double at = Math.log10(Math.max(value, min));
            return (float) ((at - low) / (high - low));
        }
        return max <= min ? 0 : (value - min) / (max - min);
    }

    /** Where a category sits along its axis: its own place, or the mirrored one when the file reverses it. */
    static int position(ChartModel chart, int index, int points) {
        return chart.axisReversed ? points - 1 - index : index;
    }

    /** The ticks the value axis draws: round steps, or one per decade on a log axis. */
    static float[] tickValues(ChartModel chart, float min, float max, float step) {
        if (chart.logScale && min > 0 && max > min) {
            int low = (int) Math.floor(Math.log10(min) + 0.0001);
            int high = (int) Math.ceil(Math.log10(max) - 0.0001);
            float[] values = new float[Math.max(2, high - low + 1)];
            for (int i = 0; i < values.length; i++) values[i] = (float) Math.pow(10, low + i);
            return values;
        }
        int count = Math.max(1, Math.round((max - min) / step));
        float[] values = new float[count + 1];
        for (int i = 0; i <= count; i++) values[i] = min + step * i;
        return values;
    }

    /** A data label in the format the chart asks for its labels. */
    static String label(ChartModel chart, float value) {
        return number(value, chart.labelFormat != null && !chart.labelFormat.isEmpty()
                ? chart.labelFormat : formatOf(chart));
    }

    static float[] scaleOf(ChartModel chart) {
        if (chart.logScale) {
            float smallest = Float.MAX_VALUE;
            for (ChartModel.Series series : chart.series) {
                for (float value : series.values) if (value > 0) smallest = Math.min(smallest, value);
            }
            float low = !Float.isNaN(chart.axisMin) ? chart.axisMin
                    : smallest == Float.MAX_VALUE ? 1f : smallest;
            float high = !Float.isNaN(chart.axisMax) ? chart.axisMax : chart.axisMaximum();
            if (high <= low) high = low * 10f;
            return new float[] {low, high, 0f};
        }
        if (chart.grouping == ChartModel.Grouping.PERCENT && Float.isNaN(chart.axisMax)) {
            // A percent plot always runs from 0 to 100%, whatever the raw values are.
            return new float[] {0f, 1f, 0.2f};
        }
        float low = chart.axisMinimum();
        float high = chart.axisMaximum();
        if (!Float.isNaN(chart.axisMin)) low = chart.axisMin;
        if (!Float.isNaN(chart.axisMax)) high = chart.axisMax;
        if (high <= low) high = low + 1;
        float step = chart.axisStep;
        if (Float.isNaN(step) || step <= 0) {
            float[] nice = niceScale(chart);
            if (Float.isNaN(chart.axisMax)) high = Math.max(high, nice[0]);
            step = nice[1];
        }
        return new float[] {low, high, step};
    }

    static float[] niceScale(ChartModel chart) {
        float max = chart.axisMaximum();
        if (max <= 0) return new float[] {1f, 0.2f};
        double rough = max / 4.0;
        double power = Math.pow(10, Math.floor(Math.log10(rough)));
        double fraction = rough / power;
        double nice = fraction <= 1 ? 1 : fraction <= 2 ? 2 : fraction <= 5 ? 5 : 10;
        float step = (float) (nice * power);
        float top = (float) (Math.ceil(max / step) * step);
        return new float[] {top <= 0 ? 1f : top, step <= 0 ? 1f : step};
    }

    /** A value as the chart's own number format asks: decimals, thousands, and a percent when it says so. */
    static String number(float value, String format) {
        String code = format == null ? "" : format;
        // A percent sign in quotes is a literal to print, not a multiplier: 0"%" means ten, not a thousand percent.
        boolean percent = code.replaceAll("\"[^\"]*\"", "").contains("%");
        float shown = percent ? value * 100f : value;
        int decimals = 0;
        int dot = code.indexOf('.');
        if (dot >= 0) for (int i = dot + 1; i < code.length() && (code.charAt(i) == '0' || code.charAt(i) == '#'); i++) {
            decimals++;
        }
        boolean thousands = code.contains("#,##");
        StringBuilder out = new StringBuilder();
        if (thousands) out.append(String.format(Locale.ROOT, "%,." + decimals + "f", shown));
        else out.append(String.format(Locale.ROOT, "%." + decimals + "f", shown));
        // A currency sign or a quoted suffix belongs in the label too, as the file writes it.
        String prefix = "";
        int firstDigit = -1;
        for (int i = 0; i < code.length(); i++) {
            char c = code.charAt(i);
            if (c == '0' || c == '#' || c == '?' || c == '.' || c == ',' || c == '%') {
                firstDigit = i;
                break;
            }
        }
        if (firstDigit > 0) prefix = code.substring(0, firstDigit).replace("\"", "");
        String suffix = "";
        int lastDigit = -1;
        for (int i = code.length() - 1; i >= 0; i--) {
            char c = code.charAt(i);
            if (c == '0' || c == '#' || c == '?' || c == '%') {
                lastDigit = i;
                break;
            }
        }
        if (lastDigit >= 0 && lastDigit < code.length() - 1) suffix = code.substring(lastDigit + 1).replace("\"", "");
        if (percent && !suffix.contains("%")) suffix = suffix + "%";
        return prefix + out + suffix;
    }

    /** Wraps a number run in an isolate, so a percent or a date keeps its own left-to-right order in Arabic. */
    static String isolateNumbers(String title) {
        StringBuilder out = new StringBuilder();
        int i = 0;
        while (i < title.length()) {
            char c = title.charAt(i);
            if (c >= '0' && c <= '9') {
                int end = i;
                while (end < title.length()) {
                    char d = title.charAt(end);
                    if ((d >= '0' && d <= '9') || d == '%' || d == '.' || d == ',') end++;
                    else break;
                }
                out.append('\u2068').append(title, i, end).append('\u2069');
                i = end;
            } else {
                out.append(c);
                i++;
            }
        }
        return out.toString();
    }

    /** Breaks a title into at most a few lines that fit the frame, so a long one is not cut off. */
    static java.util.List<String> wrapTitle(String title, Paint paint, float room, int maxLines) {
        java.util.List<String> lines = new java.util.ArrayList<>();
        if (room <= 0 || paint.measureText(title) <= room) {
            lines.add(title);
            return lines;
        }
        String[] words = title.split(" ");
        StringBuilder line = new StringBuilder();
        for (int i = 0; i < words.length; i++) {
            String next = line.length() == 0 ? words[i] : line + " " + words[i];
            if (paint.measureText(next) <= room || line.length() == 0) {
                line.setLength(0);
                line.append(next);
            } else {
                lines.add(line.toString());
                line.setLength(0);
                line.append(words[i]);
                if (lines.size() == maxLines - 1) {
                    for (int k = i + 1; k < words.length; k++) line.append(' ').append(words[k]);
                    lines.add(clip(line.toString(), paint, room));
                    return lines;
                }
            }
        }
        if (line.length() > 0) lines.add(clip(line.toString(), paint, room));
        return lines;
    }

    private static String clip(String text, Paint paint, float room) {
        if (text == null) return "";
        if (room <= 0 || paint.measureText(text) <= room) return text;
        int end = text.length();
        while (end > 1 && paint.measureText(text.substring(0, end) + "…") > room) end--;
        return text.substring(0, end) + "…";
    }

    private static int colour(String hex, int fallback) {
        if (hex == null) return fallback;
        try {
            return Color.parseColor("#" + hex);
        } catch (IllegalArgumentException bad) {
            return fallback;
        }
    }
}
