package com.hyv.excelviewer.chart;

import java.util.ArrayList;
import java.util.List;

/** One chart, read from a file and drawn by the one renderer every view uses. */
public final class ChartModel {
    public enum Kind { COLUMN, BAR, LINE, AREA, PIE, DOUGHNUT, RADAR, SCATTER, BUBBLE, UNSUPPORTED }
    public enum Grouping { CLUSTERED, STACKED, PERCENT }

    public Kind kind = Kind.UNSUPPORTED;
    public Grouping grouping = Grouping.CLUSTERED;
    /** The chart's own title, or null when the file gives none. */
    public String title;
    /** What the file calls the chart type, kept so a type that is not drawn yet can say so by name. */
    public String typeName = "";
    public final List<String> categories = new ArrayList<>();
    public final List<Series> series = new ArrayList<>();
    public boolean legend = true;
    public String legendPosition = "r";
    public boolean valueGridlines = true;
    public boolean categoryGridlines;
    public String valueFormat;
    public String chartAreaFill;
    public String plotAreaFill;
    public float holeSize = 0.5f;
    public String categoryAxisTitle;
    /** A fixed axis the file gives, or NaN when it leaves the scale to the view. */
    public float axisMin = Float.NaN, axisMax = Float.NaN, axisStep = Float.NaN;
    public boolean axisReversed, logScale, minorGridlines;
    /** True when the file colours each point of the first series separately, as a pie usually does. */
    public boolean varyColors;
    /** True when a scatter series is joined by lines, from the plot's own scatter style. */
    public boolean scatterLines;
    /** True when the file fills the radar polygons, from the plot's own radar style. */
    public boolean radarFilled;
    /** The data labels the file asks for: a value, the category, the percent, in its own format. */
    public boolean dataLabels, labelValue, labelCategory, labelPercent;
    public String labelFormat, labelPosition;
    /** The colours this chart falls back to, in order: its theme's accents. */
    public String[] palette = { "4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47" };
    public String valueAxisTitle;

    public static final class Series {
        public String name = "";
        public float[] values = new float[0];
        public String colour;
        public final List<String> pointColours = new ArrayList<>();
        public boolean markers;
        /** A scatter or bubble series' own x values, when the file gives numbers rather than categories. */
        public float[] xValues;
        /** A bubble series' sizes, one per point. */
        public float[] sizes;
        public boolean smooth;
        /** True when the file gives this series no line at all, as a scatter of bare points does. */
        public boolean noLine;
        /** How far the file pulls each pie slice away from the centre, as a fraction of the radius. */
        public float explosion;
    }

    public boolean stacked() { return grouping != Grouping.CLUSTERED; }

    /** The sum of every series at one category, for stacked and percent plots. */
    public float totalAt(int category) {
        float total = 0;
        for (Series s : series) if (category < s.values.length) total += Math.max(0, s.values[category]);
        return total;
    }

    /** The smallest value the plot draws, never above zero unless the file fixes a higher minimum. */
    public float axisMinimum() {
        if (!Float.isNaN(axisMin)) return axisMin;
        float min = 0;
        for (Series s : series) for (float v : s.values) min = Math.min(min, v);
        return min;
    }

    /** The largest single value, or the largest stack, whichever this plot's grouping draws tallest. */
    public float axisMaximum() {
        float max = 0;
        if (stacked()) {
            for (int i = 0; i < categories.size(); i++) max = Math.max(max, totalAt(i));
            return max <= 0 ? 1 : max;
        }
        for (Series s : series) for (float v : s.values) max = Math.max(max, v);
        return max <= 0 ? 1 : max;
    }

    public int pointCount() {
        if (!categories.isEmpty()) return categories.size();
        int n = 0;
        for (Series s : series) n = Math.max(n, s.values.length);
        return n;
    }
}
