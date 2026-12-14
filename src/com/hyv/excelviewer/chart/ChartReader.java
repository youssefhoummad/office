package com.hyv.excelviewer.chart;

import java.util.ArrayList;
import java.util.List;
import java.util.Map;
import org.w3c.dom.Element;
import org.w3c.dom.Node;

/**
 * Reads a DrawingML chart part (c:chartSpace) the same way for a presentation, a document and a workbook. Only the
 * kinds the renderer draws are given a kind; anything else keeps its name and stays UNSUPPORTED, so the view can say
 * what it did not draw instead of guessing at it.
 */
public final class ChartReader {
    private ChartReader() { }

    /** The colours a chart falls back to when it names none of its own: Office's accent order. */
    public static final String[] DEFAULT_PALETTE = {
            "4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47" };

    public static String[] palette(Map<String, String> themeColours) {
        if (themeColours == null || themeColours.isEmpty()) return DEFAULT_PALETTE;
        String[] out = new String[6];
        boolean any = false;
        for (int i = 0; i < 6; i++) {
            String hex = themeColours.get("accent" + (i + 1));
            out[i] = hex == null || hex.isEmpty() ? DEFAULT_PALETTE[i] : hex;
            if (hex != null && !hex.isEmpty()) any = true;
        }
        return any ? out : DEFAULT_PALETTE;
    }

    /** The cells behind a chart's formulas, for a file whose chart part carries no cached values. */
    public interface Values {
        float[] numbers(String formula);
        String[] strings(String formula);
    }

    public static ChartModel read(Element chartSpace, Map<String, String> themeColours) {
        return read(chartSpace, themeColours, null);
    }

    public static ChartModel read(Element chartSpace, Map<String, String> themeColours, Values values) {
        ChartModel chart = new ChartModel();
        if (chartSpace == null) return chart;
        String[] palette = palette(themeColours);
        chart.palette = palette;
        Element root = chartSpace;
        Element chartEl = child(root, "chart");
        if (chartEl == null) chartEl = root;
        chart.title = textOf(child(chartEl, "title"));
        Element plot = child(chartEl, "plotArea");
        Element legend = child(chartEl, "legend");
        if (legend != null) {
            chart.legend = !"0".equals(legend.getAttribute("delete")) && !"false".equals(legend.getAttribute("delete"));
            Element pos = child(legend, "legendPos");
            if (pos != null && !pos.getAttribute("val").isEmpty()) chart.legendPosition = pos.getAttribute("val");
        }
        Element area = child(chartEl, "spPr");
        chart.chartAreaFill = solid(area);
        if (plot == null) return chart;
        int groups = 0;
        for (Element c : children(plot)) {
            String n = c.getLocalName();
            if (n != null && n.endsWith("Chart")) groups++;
        }
        if (groups > 1) {
            chart.typeName = "مركب";
            return chart;
        }
        Element plotSpPr = child(plot, "spPr");
        chart.plotAreaFill = solid(plotSpPr);
        Element bar = child(plot, "barChart");
        Element line = child(plot, "lineChart");
        Element pie = child(plot, "pieChart");
        Element doughnut = child(plot, "doughnutChart");
        Element areaChart = child(plot, "areaChart");
        Element scatter = child(plot, "scatterChart");
        Element radar = child(plot, "radarChart");
        Element bubble = child(plot, "bubbleChart");
        Element radarEl = child(plot, "radarChart");
        Element plotGroup = null;
        if (bar != null) {
            plotGroup = bar;
            chart.kind = "bar".equals(child(bar, "barDir").getAttribute("val")) ? ChartModel.Kind.BAR
                    : ChartModel.Kind.COLUMN;
            chart.typeName = chart.kind == ChartModel.Kind.BAR ? "شريطي" : "أعمدة";
        } else if (line != null) {
            plotGroup = line;
            chart.kind = ChartModel.Kind.LINE;
            chart.typeName = "خطي";
        } else if (pie != null) {
            plotGroup = pie;
            chart.kind = ChartModel.Kind.PIE;
            chart.typeName = "دائري";
        } else if (doughnut != null) {
            plotGroup = doughnut;
            chart.kind = ChartModel.Kind.DOUGHNUT;
            chart.typeName = "حلقي";
            Element hole = child(doughnut, "holeSize");
            if (hole != null) {
                try {
                    chart.holeSize = Math.max(0.1f, Math.min(0.9f, Float.parseFloat(hole.getAttribute("val")) / 100f));
                } catch (NumberFormatException ignored) {
                    chart.holeSize = 0.5f;
                }
            }
        } else if (areaChart != null) {
            plotGroup = areaChart;
            chart.kind = ChartModel.Kind.AREA;
            chart.typeName = "مساحي";
        } else if (radar != null || radarEl != null) {
            plotGroup = radar != null ? radar : radarEl;
            chart.kind = ChartModel.Kind.RADAR;
            chart.typeName = "راداري";
        } else if (scatter != null) {
            plotGroup = scatter;
            chart.kind = ChartModel.Kind.SCATTER;
            chart.typeName = "مبعثر";
        } else if (bubble != null) {
            plotGroup = bubble;
            chart.kind = ChartModel.Kind.BUBBLE;
            chart.typeName = "فقاعي";
        } else {
            chart.typeName = nameOfUnsupported(plot);
            return chart;
        }
        if (plotGroup != null) {
            Element groupingEl = child(plotGroup, "grouping");
            String grouping = groupingEl != null ? groupingEl.getAttribute("val") : plotGroup.getAttribute("grouping");
            Element vary = child(plotGroup, "varyColors");
            // <c:varyColors/> with no val is the schema default, which is true: that is how a pie asks for one theme
            // accent per sector. Reading only val="1" left every sector the series colour, so the pie came out one red.
            String varyVal = vary == null ? null : vary.getAttribute("val");
            chart.varyColors = vary != null && (varyVal == null || varyVal.isEmpty() || "1".equals(varyVal));
            Element dLbls = child(plotGroup, "dLbls");
            if (dLbls != null) {
                chart.dataLabels = true;
                chart.labelValue = flag(dLbls, "showVal", true);
                chart.labelCategory = flag(dLbls, "showCatName", false);
                chart.labelPercent = flag(dLbls, "showPercent", false);
                Element labelFmt = child(dLbls, "numFmt");
                if (labelFmt != null) chart.labelFormat = labelFmt.getAttribute("formatCode");
                Element labelPos = child(dLbls, "dLblPos");
                if (labelPos != null) chart.labelPosition = labelPos.getAttribute("val");
            }
            Element radarStyle = child(plotGroup, "radarStyle");
            if (radarStyle != null) chart.radarFilled = "filled".equals(radarStyle.getAttribute("val"));
            Element scatterStyle = child(plotGroup, "scatterStyle");
            if (scatterStyle != null) {
                String styleName = scatterStyle.getAttribute("val").toLowerCase(java.util.Locale.ROOT);
                chart.scatterLines = styleName.contains("line") || styleName.contains("smooth");
            }
            chart.grouping = "stacked".equals(grouping) ? ChartModel.Grouping.STACKED
                    : "percentStacked".equals(grouping) ? ChartModel.Grouping.PERCENT : ChartModel.Grouping.CLUSTERED;
            for (Element ax : children(plot)) {
                String n = ax.getLocalName();
                if ("valAx".equals(n)) {
                    chart.valueGridlines = child(ax, "majorGridlines") != null;
                    chart.minorGridlines = child(ax, "minorGridlines") != null;
                    Element scaling = child(ax, "scaling");
                    if (scaling != null) {
                        chart.axisMin = number(scaling, "min");
                        chart.axisMax = number(scaling, "max");
                        Element orientation = child(scaling, "orientation");
                        if (orientation != null) {
                            chart.axisReversed = "maxMin".equals(orientation.getAttribute("val"));
                        }
                        Element log = child(scaling, "logBase");
                        chart.logScale = log != null && !log.getAttribute("val").isEmpty();
                    }
                    Element unit = child(ax, "majorUnit");
                    if (unit != null && !unit.getAttribute("val").isEmpty()) {
                        try {
                            chart.axisStep = Float.parseFloat(unit.getAttribute("val"));
                        } catch (NumberFormatException ignored) {
                            chart.axisStep = Float.NaN;
                        }
                    }
                    Element numFmt = child(ax, "numFmt");
                    if (numFmt != null && !numFmt.getAttribute("formatCode").isEmpty()) {
                        chart.valueFormat = numFmt.getAttribute("formatCode");
                    }
                    chart.valueAxisTitle = textOf(child(ax, "title"));
                } else if ("catAx".equals(n)) {
                    chart.categoryGridlines = child(ax, "majorGridlines") != null;
                    chart.categoryAxisTitle = textOf(child(ax, "title"));
                    // A reversed category axis is the file's maxMin orientation on the category axis.
                    Element scaling = child(ax, "scaling");
                    if (scaling != null) {
                        Element orientation = child(scaling, "orientation");
                        if (orientation != null && "maxMin".equals(orientation.getAttribute("val"))) {
                            chart.axisReversed = true;
                        }
                    }
                }
            }
            int index = 0;
            for (Element ser : children(plotGroup)) {
                if (!"ser".equals(ser.getLocalName())) continue;
                ChartModel.Series series = new ChartModel.Series();
                series.name = seriesName(ser);
                series.values = numbers(child(ser, "val"), values);
                if (chart.kind == ChartModel.Kind.SCATTER || chart.kind == ChartModel.Kind.BUBBLE) {
                    // A scatter or bubble series keeps its y values in yVal, not val.
                    if (series.values.length == 0) series.values = numbers(child(ser, "yVal"), values);
                    series.xValues = numbers(child(ser, "xVal"), values);
                    series.sizes = numbers(child(ser, "bubbleSize"), values);
                    Element smooth = child(ser, "smooth");
                    series.smooth = smooth != null && "1".equals(smooth.getAttribute("val"));
                }
                if (chart.categories.isEmpty()) {
                    List<String> cats = strings(child(ser, "cat"), values);
                    chart.categories.addAll(cats);
                }
                Element explosion = child(ser, "explosion");
                if (explosion != null) {
                    try {
                        series.explosion = Math.max(0f, Math.min(0.5f,
                                Float.parseFloat(explosion.getAttribute("val")) / 100f));
                    } catch (NumberFormatException notANumber) {
                        series.explosion = 0f;
                    }
                }
                Element seriesPr = child(ser, "spPr");
                series.colour = solid(seriesPr);
                Element seriesLine = child(seriesPr, "ln");
                series.noLine = seriesLine != null && child(seriesLine, "noFill") != null;
                if (series.colour == null) series.colour = palette[index % palette.length];
                for (Element point : children(ser)) {
                    if (!"dPt".equals(point.getLocalName())) continue;
                    String hex = solid(child(point, "spPr"));
                    int at = indexOf(child(point, "idx"));
                    if (hex == null || at < 0 || at > 512) continue;
                    while (series.pointColours.size() <= at) series.pointColours.add(null);
                    series.pointColours.set(at, hex);
                }
                Element marker = child(ser, "marker");
                series.markers = marker == null;
                if (marker != null) {
                    Element symbol = child(marker, "symbol");
                    series.markers = symbol == null || !"none".equals(symbol.getAttribute("val"));
                }
                chart.series.add(series);
                index++;
            }
        }
        return chart;
    }

    /** The name of a chart kind this build does not draw, so the view can say which one it is. */
    private static String nameOfUnsupported(Element plot) {
        if (child(plot, "bar3DChart") != null) return "ثلاثي الأبعاد";
        if (child(plot, "pie3DChart") != null) return "دائري ثلاثي الأبعاد";
        if (child(plot, "line3DChart") != null) return "خطي ثلاثي الأبعاد";
        if (child(plot, "area3DChart") != null) return "مساحي ثلاثي الأبعاد";
        if (child(plot, "ofPieChart") != null) return "دائري من دائري";
        if (child(plot, "surfaceChart") != null) return "سطحي";
        if (child(plot, "surface3DChart") != null) return "سطحي ثلاثي الأبعاد";
        if (child(plot, "stockChart") != null) return "أسهم";
        return "غير معروف";
    }

    private static String seriesName(Element ser) {
        Element tx = child(ser, "tx");
        if (tx == null) return "";
        Element v = child(tx, "v");
        if (v != null) return v.getTextContent();
        Element str = deep(tx, "strCache");
        if (str != null) {
            Element pt = child(str, "pt");
            if (pt != null && child(pt, "v") != null) return child(pt, "v").getTextContent();
        }
        return "";
    }

    /** The values a reference carries, or the cells it names when the file left the copy out. */
    private static float[] numbers(Element ref, Values values) {
        float[] cached = numbers(ref);
        if (cached.length > 0 || values == null) return cached;
        String formula = formulaOf(ref);
        return formula == null ? cached : values.numbers(formula);
    }

    /** The labels a reference carries, or the cells it names when the file left the copy out. */
    private static List<String> strings(Element ref, Values values) {
        List<String> cached = strings(ref);
        if (!cached.isEmpty() || values == null) return cached;
        String formula = formulaOf(ref);
        if (formula == null) return cached;
        List<String> out = new ArrayList<>();
        for (String item : values.strings(formula)) out.add(item == null ? "" : item);
        return out;
    }

    /** The range a chart reference points at, as the file writes it. */
    private static String formulaOf(Element ref) {
        if (ref == null) return null;
        Element f = deep(ref, "f");
        if (f == null) return null;
        String formula = f.getTextContent();
        return formula == null || formula.trim().isEmpty() ? null : formula.trim();
    }

    private static List<String> strings(Element cat) {
        List<String> out = new ArrayList<>();
        if (cat == null) return out;
        Element cache = deep(cat, "strCache");
        if (cache == null) cache = deep(cat, "strLit");
        if (cache == null) {
            Element num = deep(cat, "numCache");
            if (num == null) num = deep(cat, "numLit");
            if (num != null) for (Element pt : children(num)) if ("pt".equals(pt.getLocalName())) {
                Element v = child(pt, "v");
                out.add(v == null ? "" : v.getTextContent());
            }
            return out;
        }
        for (Element pt : children(cache)) {
            if (!"pt".equals(pt.getLocalName())) continue;
            Element v = child(pt, "v");
            out.add(v == null ? "" : v.getTextContent());
        }
        return out;
    }

    /** A fixed number the file writes as an element of its own, or NaN when it writes none. */
    private static float number(Element holder, String name) {
        Element e = child(holder, name);
        if (e == null) return Float.NaN;
        try {
            return Float.parseFloat(e.getAttribute("val").trim());
        } catch (RuntimeException bad) {
            return Float.NaN;
        }
    }

    /** A yes/no switch in the chart's own XML: absent means the caller's default. */
    private static boolean flag(Element holder, String name, boolean whenAbsent) {
        Element el = child(holder, name);
        if (el == null) return whenAbsent;
        return "1".equals(el.getAttribute("val")) || "true".equals(el.getAttribute("val"));
    }

    private static float[] numbers(Element val) {
        if (val == null) return new float[0];
        Element cache = deep(val, "numCache");
        if (cache == null) cache = deep(val, "numLit");
        if (cache == null) return new float[0];
        List<Float> values = new ArrayList<>();
        for (Element pt : children(cache)) {
            if (!"pt".equals(pt.getLocalName())) continue;
            Element v = child(pt, "v");
            try {
                values.add(v == null ? 0 : Float.parseFloat(v.getTextContent().trim()));
            } catch (NumberFormatException bad) {
                values.add(0f);
            }
        }
        float[] out = new float[values.size()];
        for (int i = 0; i < out.length; i++) out[i] = values.get(i);
        return out;
    }

    private static int indexOf(Element idx) {
        if (idx == null) return -1;
        try {
            return Integer.parseInt(idx.getAttribute("val").trim());
        } catch (RuntimeException bad) {
            return -1;
        }
    }

    private static String solid(Element holder) {
        if (holder == null) return null;
        Element fill = child(holder, "solidFill");
        if (fill == null) return null;
        for (Element c : children(fill)) {
            String hex = c.getAttribute("val");
            if ("srgbClr".equals(c.getLocalName()) && !hex.isEmpty()) return hex.toUpperCase(java.util.Locale.ROOT);
        }
        return null;
    }

    private static String textOf(Element holder) {
        if (holder == null) return null;
        for (Element t : descendants(holder, "t")) {
            String text = t.getTextContent();
            if (text != null && !text.trim().isEmpty()) return text.trim();
        }
        return null;
    }

    /** The first element with this local name at any depth: a cache lives inside a reference, not beside it. */
    private static Element deep(Element parent, String local) {
        if (parent == null) return null;
        for (Element e : children(parent)) {
            if (local.equals(e.getLocalName())) return e;
            Element found = deep(e, local);
            if (found != null) return found;
        }
        return null;
    }

    private static Element child(Element parent, String local) {
        if (parent == null) return null;
        for (Node n = parent.getFirstChild(); n != null; n = n.getNextSibling()) {
            if (n instanceof Element && local.equals(n.getLocalName())) return (Element) n;
        }
        return null;
    }

    private static List<Element> children(Element parent) {
        List<Element> out = new ArrayList<>();
        if (parent == null) return out;
        for (Node n = parent.getFirstChild(); n != null; n = n.getNextSibling()) {
            if (n instanceof Element) out.add((Element) n);
        }
        return out;
    }

    private static List<Element> descendants(Element parent, String local) {
        List<Element> out = new ArrayList<>();
        for (Element e : children(parent)) {
            if (local.equals(e.getLocalName())) out.add(e);
            out.addAll(descendants(e, local));
            if (out.size() > 512) break;
        }
        return out;
    }
}
