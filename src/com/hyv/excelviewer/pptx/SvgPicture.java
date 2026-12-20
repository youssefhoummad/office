package com.hyv.excelviewer.pptx;

import android.graphics.Bitmap;
import android.graphics.Canvas;
import android.graphics.Color;
import android.graphics.LinearGradient;
import android.graphics.Matrix;
import android.graphics.Paint;
import android.graphics.Path;
import android.graphics.RadialGradient;
import android.graphics.RectF;
import android.graphics.Shader;
import android.graphics.Typeface;

import org.w3c.dom.Document;
import org.w3c.dom.Element;
import org.w3c.dom.Node;
import org.w3c.dom.NodeList;

import java.io.ByteArrayInputStream;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.List;
import java.util.Map;

import javax.xml.parsers.DocumentBuilderFactory;

/**
 * Draws the vector pictures a deck can carry: an SVG icon drawn as the shapes it is made of, at whatever size the slide
 * gives it, instead of the coarse PNG copy the same picture carries for readers that cannot open a vector.
 *
 * <p>It covers what an icon file is made of: groups with transforms and opacity, rectangles (round corners included),
 * circles, ellipses, lines, polygons, polylines, paths with straight lines, cubic and quadratic curves, flat fills and
 * strokes, one linear or radial gradient, and one line of text. Anything outside that set is not drawn approximately:
 * the file is refused and the caller shows the PNG copy the picture carries, or its one line saying the picture cannot
 * be shown. A half-drawn icon reads as a broken icon, which is worse than the coarse copy.
 */
public final class SvgPicture {

    /** A construct this renderer does not draw. Thrown out of the walk and turned into "cannot draw this file". */
    private static final class Refused extends RuntimeException {
        Refused() {
            super(null, null, false, false);
        }
    }

    private SvgPicture() {
    }

    /**
     * The file as a picture {@code targetPx} points across its longer side, or null when it holds something this
     * renderer does not draw or is not an SVG at all.
     */
    public static Bitmap render(byte[] bytes, int targetPx) {
        if (bytes == null || bytes.length == 0) return null;
        Document doc;
        // An SVG comes from inside the deck, so it is not trusted: one that declares a DTD or an entity is not drawn.
        if (com.hyv.excelviewer.FileGuard.declaresDtdAnyEncoding(bytes)) return null;
        try {
            DocumentBuilderFactory factory = DocumentBuilderFactory.newInstance();
            factory.setNamespaceAware(true);
            factory.setExpandEntityReferences(false);
            try {
                factory.setFeature("http://apache.org/xml/features/nonvalidating/load-external-dtd", false);
            } catch (Exception ignored) {
                // An older parser without that feature still reads a plain SVG: no icon file has a doctype.
            }
            doc = factory.newDocumentBuilder().parse(new ByteArrayInputStream(bytes));
        } catch (Exception e) {
            return null;
        }
        Element root = doc.getDocumentElement();
        if (root == null || !"svg".equals(local(root))) return null;
        float[] box = viewBox(root);
        if (box == null || box[2] <= 0f || box[3] <= 0f) return null;
        int px = Math.max(16, Math.min(1024, targetPx));
        float scale = px / Math.max(box[2], box[3]);
        int width = Math.max(1, Math.round(box[2] * scale));
        int height = Math.max(1, Math.round(box[3] * scale));
        Bitmap out;
        try {
            out = Bitmap.createBitmap(width, height, Bitmap.Config.ARGB_8888);
        } catch (OutOfMemoryError e) {
            return null;
        }
        Canvas canvas = new Canvas(out);
        canvas.scale(scale, scale);
        canvas.translate(-box[0], -box[1]);
        Style style = new Style();
        try {
            drawChildren(canvas, root, style, new Gradients(root));
        } catch (Refused e) {
            out.recycle();
            return null;
        } catch (RuntimeException e) {
            out.recycle();
            return null;
        }
        return out;
    }

    /** The area the file draws in: its viewBox, or its own width and height when it gives no viewBox. */
    private static float[] viewBox(Element root) {
        String vb = attr(root, "viewBox");
        if (vb != null) {
            float[] n = numbers(vb);
            if (n.length >= 4) return new float[] {n[0], n[1], n[2], n[3]};
        }
        float w = length(attr(root, "width"), 0f);
        float h = length(attr(root, "height"), 0f);
        if (w <= 0f || h <= 0f) return null;
        return new float[] {0f, 0f, w, h};
    }

    // ---------------------------------------------------------------- the walk

    private static void drawChildren(Canvas canvas, Element parent, Style parentStyle, Gradients gradients) {
        for (Element child : kids(parent)) {
            String name = local(child);
            if ("g".equals(name) || "svg".equals(name) || "a".equals(name)) {
                int save = canvas.save();
                transform(canvas, attr(child, "transform"));
                drawChildren(canvas, child, styleFor(parentStyle, child), gradients);
                canvas.restoreToCount(save);
            } else if ("defs".equals(name) || "title".equals(name) || "desc".equals(name)
                    || "metadata".equals(name) || "style".equals(name) || "linearGradient".equals(name)
                    || "radialGradient".equals(name) || "clipPath".equals(name) || "mask".equals(name)) {
                // Not drawn where it stands: a gradient is looked up by id when a shape fills with it.
            } else {
                Style style = styleFor(parentStyle, child);
                int save = canvas.save();
                transform(canvas, attr(child, "transform"));
                if ("rect".equals(name)) {
                    drawRect(canvas, child, style, gradients);
                } else if ("circle".equals(name)) {
                    float cx = length(attr(child, "cx"), 0f);
                    float cy = length(attr(child, "cy"), 0f);
                    float r = length(attr(child, "r"), 0f);
                    Path path = new Path();
                    path.addCircle(cx, cy, r, Path.Direction.CW);
                    paint(canvas, path, style, gradients);
                } else if ("ellipse".equals(name)) {
                    float cx = length(attr(child, "cx"), 0f);
                    float cy = length(attr(child, "cy"), 0f);
                    float rx = length(attr(child, "rx"), 0f);
                    float ry = length(attr(child, "ry"), 0f);
                    Path path = new Path();
                    path.addOval(new RectF(cx - rx, cy - ry, cx + rx, cy + ry), Path.Direction.CW);
                    paint(canvas, path, style, gradients);
                } else if ("line".equals(name)) {
                    Path path = new Path();
                    path.moveTo(length(attr(child, "x1"), 0f), length(attr(child, "y1"), 0f));
                    path.lineTo(length(attr(child, "x2"), 0f), length(attr(child, "y2"), 0f));
                    Style strokeOnly = new Style(style);
                    strokeOnly.fill = "none";
                    paint(canvas, path, strokeOnly, gradients);
                } else if ("polygon".equals(name) || "polyline".equals(name)) {
                    Path path = polygon(attr(child, "points"), "polygon".equals(name));
                    paint(canvas, path, style, gradients);
                } else if ("path".equals(name)) {
                    Path path = new Path();
                    readPath(attr(child, "d"), path);
                    paint(canvas, path, style, gradients);
                } else if ("text".equals(name)) {
                    drawText(canvas, child, style);
                } else {
                    throw new Refused();
                }
                canvas.restoreToCount(save);
            }
        }
    }

    private static void drawRect(Canvas canvas, Element e, Style style, Gradients gradients) {
        float x = length(attr(e, "x"), 0f);
        float y = length(attr(e, "y"), 0f);
        float w = length(attr(e, "width"), 0f);
        float h = length(attr(e, "height"), 0f);
        float rx = length(attr(e, "rx"), -1f);
        float ry = length(attr(e, "ry"), -1f);
        if (rx < 0f) rx = Math.max(0f, ry);
        if (ry < 0f) ry = rx;
        Path path = new Path();
        if (rx > 0f || ry > 0f) {
            path.addRoundRect(new RectF(x, y, x + w, y + h), rx, ry, Path.Direction.CW);
        } else {
            path.addRect(x, y, x + w, y + h, Path.Direction.CW);
        }
        paint(canvas, path, style, gradients);
    }

    private static Path polygon(String points, boolean close) {
        float[] n = numbers(points == null ? "" : points);
        if (n.length < 4) throw new Refused();
        Path path = new Path();
        path.moveTo(n[0], n[1]);
        for (int i = 2; i + 1 < n.length; i += 2) path.lineTo(n[i], n[i + 1]);
        if (close) path.close();
        return path;
    }

    private static void drawText(Canvas canvas, Element e, Style style) {
        StringBuilder text = new StringBuilder();
        NodeList nodes = e.getChildNodes();
        for (int i = 0; i < nodes.getLength(); i++) {
            Node n = nodes.item(i);
            if (n.getNodeType() == Node.TEXT_NODE) text.append(n.getNodeValue());
            else if (n.getNodeType() == Node.ELEMENT_NODE) {
                // A tspan carries its own position and size; a line of text with one is drawn as its own text.
                Element span = (Element) n;
                if (!"tspan".equals(local(span))) throw new Refused();
                drawText(canvas, span, styleFor(style, span));
            }
        }
        String words = text.toString().trim();
        if (words.isEmpty()) return;
        Paint paint = new Paint(Paint.ANTI_ALIAS_FLAG);
        paint.setTypeface(style.bold ? Typeface.DEFAULT_BOLD : Typeface.DEFAULT);
        paint.setTextSize(style.fontSize);
        paint.setTextAlign("middle".equals(style.anchor) ? Paint.Align.CENTER
                : "end".equals(style.anchor) ? Paint.Align.RIGHT : Paint.Align.LEFT);
        paint.setColor(colour(style.fill, 0xFF000000));
        paint.setAlpha(Math.round(255f * clamp(style.opacity * style.fillOpacity)));
        float x = length(attr(e, "x"), 0f);
        float y = length(attr(e, "y"), 0f);
        canvas.drawText(words, x, y, paint);
    }

    /** Fills and strokes one shape's path, in that order, which is the order the file asks for. */
    private static void paint(Canvas canvas, Path path, Style style, Gradients gradients) {
        RectF bounds = new RectF();
        path.computeBounds(bounds, true);
        float alpha = clamp(style.opacity);
        if (!"none".equals(style.fill)) {
            Paint fill = new Paint(Paint.ANTI_ALIAS_FLAG);
            fill.setStyle(Paint.Style.FILL);
            Shader shader = gradients.shader(style.fill, bounds);
            if (shader != null) {
                fill.setShader(shader);
                fill.setAlpha(Math.round(255f * alpha));
            } else {
                fill.setColor(colour(style.fill, 0xFF000000));
                fill.setAlpha(Math.round(255f * alpha * clamp(style.fillOpacity)));
            }
            canvas.drawPath(path, fill);
        }
        if (!"none".equals(style.stroke) && style.strokeWidth > 0f) {
            Paint stroke = new Paint(Paint.ANTI_ALIAS_FLAG);
            stroke.setStyle(Paint.Style.STROKE);
            stroke.setStrokeWidth(style.strokeWidth);
            stroke.setStrokeCap("round".equals(style.cap) ? Paint.Cap.ROUND
                    : "square".equals(style.cap) ? Paint.Cap.SQUARE : Paint.Cap.BUTT);
            stroke.setStrokeJoin("round".equals(style.join) ? Paint.Join.ROUND
                    : "bevel".equals(style.join) ? Paint.Join.BEVEL : Paint.Join.MITER);
            Shader shader = gradients.shader(style.stroke, bounds);
            if (shader != null) {
                stroke.setShader(shader);
                stroke.setAlpha(Math.round(255f * alpha));
            } else {
                stroke.setColor(colour(style.stroke, 0xFF000000));
                stroke.setAlpha(Math.round(255f * alpha * clamp(style.strokeOpacity)));
            }
            canvas.drawPath(path, stroke);
        }
    }

    // ---------------------------------------------------------------- the file's style

    /** What a shape is drawn with, carried down from its group and overridden by its own attributes. */
    private static final class Style {
        String fill = "#000000";
        String stroke = "none";
        float strokeWidth = 1f;
        float fillOpacity = 1f;
        float strokeOpacity = 1f;
        float opacity = 1f;
        float fontSize = 12f;
        boolean bold;
        String anchor = "start";
        String cap = "butt";
        String join = "miter";

        Style() {
        }

        Style(Style other) {
            fill = other.fill;
            stroke = other.stroke;
            strokeWidth = other.strokeWidth;
            fillOpacity = other.fillOpacity;
            strokeOpacity = other.strokeOpacity;
            opacity = other.opacity;
            fontSize = other.fontSize;
            bold = other.bold;
            anchor = other.anchor;
            cap = other.cap;
            join = other.join;
        }
    }

    private static Style styleFor(Style parent, Element e) {
        Style s = new Style(parent);
        String own = attr(e, "fill");
        if (own != null) s.fill = own;
        own = attr(e, "stroke");
        if (own != null) s.stroke = own;
        own = attr(e, "stroke-width");
        if (own != null) s.strokeWidth = length(own, s.strokeWidth);
        own = attr(e, "fill-opacity");
        if (own != null) s.fillOpacity = number(own, s.fillOpacity);
        own = attr(e, "stroke-opacity");
        if (own != null) s.strokeOpacity = number(own, s.strokeOpacity);
        own = attr(e, "opacity");
        if (own != null) s.opacity = parent.opacity * clamp(number(own, 1f));
        own = attr(e, "stroke-linecap");
        if (own != null) s.cap = own;
        own = attr(e, "stroke-linejoin");
        if (own != null) s.join = own;
        own = attr(e, "font-size");
        if (own != null) s.fontSize = length(own, s.fontSize);
        own = attr(e, "font-weight");
        if (own != null) s.bold = "bold".equals(own) || "600".equals(own) || "700".equals(own) || "800".equals(own) || "900".equals(own);
        own = attr(e, "text-anchor");
        if (own != null) s.anchor = own;
        own = attr(e, "style");
        if (own != null) applyStyleAttribute(own, s);
        return s;
    }

    /** A style="fill:red;stroke:none" attribute, which some editors write instead of presentation attributes. */
    private static void applyStyleAttribute(String value, Style s) {
        for (String part : value.split(";")) {
            int colon = part.indexOf(':');
            if (colon < 0) continue;
            String key = part.substring(0, colon).trim();
            String v = part.substring(colon + 1).trim();
            if (v.isEmpty()) continue;
            if ("fill".equals(key)) s.fill = v;
            else if ("stroke".equals(key)) s.stroke = v;
            else if ("stroke-width".equals(key)) s.strokeWidth = length(v, s.strokeWidth);
            else if ("opacity".equals(key)) s.opacity *= clamp(number(v, 1f));
            else if ("fill-opacity".equals(key)) s.fillOpacity = number(v, s.fillOpacity);
            else if ("stroke-opacity".equals(key)) s.strokeOpacity = number(v, s.strokeOpacity);
            else if ("font-size".equals(key)) s.fontSize = length(v, s.fontSize);
            else if ("font-weight".equals(key)) s.bold = "bold".equals(v) || "700".equals(v);
            else if ("text-anchor".equals(key)) s.anchor = v;
        }
    }

    // ---------------------------------------------------------------- transforms

    private static void transform(Canvas canvas, String value) {
        if (value == null || value.trim().isEmpty()) return;
        int i = 0;
        int n = value.length();
        while (i < n) {
            int open = value.indexOf('(', i);
            if (open < 0) return;
            String name = value.substring(i, open).trim().replace(",", "");
            int close = value.indexOf(')', open);
            if (close < 0) throw new Refused();
            float[] a = numbers(value.substring(open + 1, close));
            i = close + 1;
            if ("matrix".equals(name) && a.length == 6) {
                Matrix m = new Matrix();
                m.setValues(new float[] {a[0], a[2], a[4], a[1], a[3], a[5], 0f, 0f, 1f});
                canvas.concat(m);
            } else if ("translate".equals(name) && a.length >= 1) {
                canvas.translate(a[0], a.length > 1 ? a[1] : 0f);
            } else if ("scale".equals(name) && a.length >= 1) {
                canvas.scale(a[0], a.length > 1 ? a[1] : a[0]);
            } else if ("rotate".equals(name) && a.length >= 1) {
                if (a.length >= 3) canvas.rotate(a[0], a[1], a[2]);
                else canvas.rotate(a[0]);
            } else {
                throw new Refused();
            }
        }
    }

    // ---------------------------------------------------------------- gradients

    /** The gradients the file defines, by the id a shape's fill names. */
    private static final class Gradients {
        private final Map<String, Grad> byId = new HashMap<>();

        Gradients(Element root) {
            NodeList all = root.getElementsByTagNameNS("*", "linearGradient");
            for (int i = 0; i < all.getLength(); i++) add((Element) all.item(i), true);
            all = root.getElementsByTagNameNS("*", "radialGradient");
            for (int i = 0; i < all.getLength(); i++) add((Element) all.item(i), false);
        }

        private void add(Element e, boolean linear) {
            String id = attr(e, "id");
            if (id == null) return;
            Grad g = new Grad();
            g.linear = linear;
            g.userSpace = "userSpaceOnUse".equals(attr(e, "gradientUnits"));
            g.x1 = number(attr(e, "x1"), 0f);
            g.y1 = number(attr(e, "y1"), 0f);
            g.x2 = number(attr(e, "x2"), 1f);
            g.y2 = number(attr(e, "y2"), 0f);
            g.cx = number(attr(e, "cx"), 0.5f);
            g.cy = number(attr(e, "cy"), 0.5f);
            g.r = number(attr(e, "r"), 0.5f);
            List<Float> offsets = new ArrayList<>();
            List<Integer> colors = new ArrayList<>();
            for (Element stop : kids(e)) {
                if (!"stop".equals(local(stop))) continue;
                float offset = number(attr(stop, "offset"), 0f);
                if (attr(stop, "offset") != null && attr(stop, "offset").trim().endsWith("%")) offset /= 100f;
                int argb = colour(attr(stop, "stop-color"), 0xFF000000);
                float alpha = number(attr(stop, "stop-opacity"), 1f);
                argb = (Math.round(255f * clamp(alpha)) << 24) | (argb & 0x00FFFFFF);
                offsets.add(clamp(offset));
                colors.add(argb);
            }
            if (colors.size() < 2) return;
            g.offsets = new float[offsets.size()];
            for (int i = 0; i < g.offsets.length; i++) g.offsets[i] = offsets.get(i);
            g.colors = new int[colors.size()];
            for (int i = 0; i < g.colors.length; i++) g.colors[i] = colors.get(i);
            byId.put(id, g);
        }

        /** The shader a fill names, or null when the fill is a plain colour or a gradient this file never defined. */
        Shader shader(String spec, RectF bounds) {
            if (spec == null || !spec.startsWith("url(")) return null;
            int hash = spec.indexOf('#');
            int close = spec.indexOf(')', hash);
            if (hash < 0 || close < 0) return null;
            Grad g = byId.get(spec.substring(hash + 1, close).trim());
            if (g == null) return null;
            float w = Math.max(1f, bounds.width());
            float h = Math.max(1f, bounds.height());
            if (g.linear) {
                float x1 = g.userSpace ? g.x1 : bounds.left + g.x1 * w;
                float y1 = g.userSpace ? g.y1 : bounds.top + g.y1 * h;
                float x2 = g.userSpace ? g.x2 : bounds.left + g.x2 * w;
                float y2 = g.userSpace ? g.y2 : bounds.top + g.y2 * h;
                return new LinearGradient(x1, y1, x2, y2, g.colors, g.offsets, Shader.TileMode.CLAMP);
            }
            float cx = g.userSpace ? g.cx : bounds.left + g.cx * w;
            float cy = g.userSpace ? g.cy : bounds.top + g.cy * h;
            float r = g.userSpace ? g.r : g.r * Math.max(w, h);
            return new RadialGradient(cx, cy, Math.max(1f, r), g.colors, g.offsets, Shader.TileMode.CLAMP);
        }
    }

    private static final class Grad {
        boolean linear;
        boolean userSpace;
        float x1, y1, x2, y2;
        float cx, cy, r;
        float[] offsets;
        int[] colors;
    }

    // ---------------------------------------------------------------- paths

    /** Straight lines, cubic and quadratic curves, and closepath. An arc is not drawn here: the file is refused. */
    private static void readPath(String d, Path path) {
        if (d == null) return;
        List<Object> tokens = tokenize(d);
        int k = 0;
        char cmd = 0;
        float cx = 0f, cy = 0f, startX = 0f, startY = 0f;
        float lastCtrlX = 0f, lastCtrlY = 0f;
        char last = 0;
        while (k < tokens.size()) {
            Object token = tokens.get(k);
            if (token instanceof Character) {
                cmd = (Character) token;
                k++;
                if (cmd == 'Z' || cmd == 'z') {
                    path.close();
                    cx = startX;
                    cy = startY;
                    last = 'Z';
                }
                continue;
            }
            if (cmd == 0) throw new Refused();
            boolean rel = Character.isLowerCase(cmd);
            char c = Character.toUpperCase(cmd);
            switch (c) {
                case 'M': {
                    float x = num(tokens, k++);
                    float y = num(tokens, k++);
                    if (rel) {
                        x += cx;
                        y += cy;
                    }
                    path.moveTo(x, y);
                    cx = x;
                    cy = y;
                    startX = x;
                    startY = y;
                    cmd = rel ? 'l' : 'L';
                    last = 'M';
                    break;
                }
                case 'L': {
                    float x = num(tokens, k++);
                    float y = num(tokens, k++);
                    if (rel) {
                        x += cx;
                        y += cy;
                    }
                    path.lineTo(x, y);
                    cx = x;
                    cy = y;
                    last = 'L';
                    break;
                }
                case 'H': {
                    float x = num(tokens, k++);
                    if (rel) x += cx;
                    path.lineTo(x, cy);
                    cx = x;
                    last = 'H';
                    break;
                }
                case 'V': {
                    float y = num(tokens, k++);
                    if (rel) y += cy;
                    path.lineTo(cx, y);
                    cy = y;
                    last = 'V';
                    break;
                }
                case 'C': {
                    float x1 = num(tokens, k++);
                    float y1 = num(tokens, k++);
                    float x2 = num(tokens, k++);
                    float y2 = num(tokens, k++);
                    float x = num(tokens, k++);
                    float y = num(tokens, k++);
                    if (rel) {
                        x1 += cx;
                        y1 += cy;
                        x2 += cx;
                        y2 += cy;
                        x += cx;
                        y += cy;
                    }
                    path.cubicTo(x1, y1, x2, y2, x, y);
                    lastCtrlX = x2;
                    lastCtrlY = y2;
                    cx = x;
                    cy = y;
                    last = 'C';
                    break;
                }
                case 'S': {
                    float x2 = num(tokens, k++);
                    float y2 = num(tokens, k++);
                    float x = num(tokens, k++);
                    float y = num(tokens, k++);
                    if (rel) {
                        x2 += cx;
                        y2 += cy;
                        x += cx;
                        y += cy;
                    }
                    float x1 = (last == 'C' || last == 'S') ? 2f * cx - lastCtrlX : cx;
                    float y1 = (last == 'C' || last == 'S') ? 2f * cy - lastCtrlY : cy;
                    path.cubicTo(x1, y1, x2, y2, x, y);
                    lastCtrlX = x2;
                    lastCtrlY = y2;
                    cx = x;
                    cy = y;
                    last = 'S';
                    break;
                }
                case 'Q': {
                    float x1 = num(tokens, k++);
                    float y1 = num(tokens, k++);
                    float x = num(tokens, k++);
                    float y = num(tokens, k++);
                    if (rel) {
                        x1 += cx;
                        y1 += cy;
                        x += cx;
                        y += cy;
                    }
                    path.quadTo(x1, y1, x, y);
                    lastCtrlX = x1;
                    lastCtrlY = y1;
                    cx = x;
                    cy = y;
                    last = 'Q';
                    break;
                }
                case 'T': {
                    float x = num(tokens, k++);
                    float y = num(tokens, k++);
                    if (rel) {
                        x += cx;
                        y += cy;
                    }
                    float x1 = (last == 'Q' || last == 'T') ? 2f * cx - lastCtrlX : cx;
                    float y1 = (last == 'Q' || last == 'T') ? 2f * cy - lastCtrlY : cy;
                    path.quadTo(x1, y1, x, y);
                    lastCtrlX = x1;
                    lastCtrlY = y1;
                    cx = x;
                    cy = y;
                    last = 'T';
                    break;
                }
                default:
                    throw new Refused();
            }
        }
    }

    private static float num(List<Object> tokens, int at) {
        if (at >= tokens.size()) throw new Refused();
        Object token = tokens.get(at);
        if (!(token instanceof Float)) throw new Refused();
        return (Float) token;
    }

    /** A path's data as its commands and its numbers, so a command can repeat without its letter. */
    private static List<Object> tokenize(String d) {
        List<Object> out = new ArrayList<>();
        int i = 0;
        int n = d.length();
        while (i < n) {
            char ch = d.charAt(i);
            if (ch == ',' || Character.isWhitespace(ch)) {
                i++;
                continue;
            }
            if (Character.isLetter(ch)) {
                out.add(ch);
                i++;
                continue;
            }
            int start = i;
            if (ch == '-' || ch == '+') i++;
            boolean dot = false;
            boolean exponent = false;
            while (i < n) {
                char c = d.charAt(i);
                if (Character.isDigit(c)) {
                    i++;
                } else if (c == '.' && !dot && !exponent) {
                    dot = true;
                    i++;
                } else if ((c == 'e' || c == 'E') && !exponent && i > start) {
                    exponent = true;
                    i++;
                    if (i < n && (d.charAt(i) == '-' || d.charAt(i) == '+')) i++;
                } else {
                    break;
                }
            }
            if (i == start) throw new Refused();
            out.add(Float.parseFloat(d.substring(start, i)));
        }
        return out;
    }

    // ---------------------------------------------------------------- small reads

    /** Every number in a string: a point list, a viewBox, a transform's arguments. */
    private static float[] numbers(String value) {
        List<Float> out = new ArrayList<>();
        int i = 0;
        int n = value.length();
        while (i < n) {
            char ch = value.charAt(i);
            if (ch == '-' || ch == '+' || ch == '.' || Character.isDigit(ch)) {
                int start = i;
                if (ch == '-' || ch == '+') i++;
                boolean dot = false;
                while (i < n) {
                    char c = value.charAt(i);
                    if (Character.isDigit(c)) {
                        i++;
                    } else if (c == '.' && !dot) {
                        dot = true;
                        i++;
                    } else if ((c == 'e' || c == 'E') && i > start) {
                        i++;
                        if (i < n && (value.charAt(i) == '-' || value.charAt(i) == '+')) i++;
                    } else {
                        break;
                    }
                }
                try {
                    out.add(Float.parseFloat(value.substring(start, i)));
                } catch (NumberFormatException e) {
                    return new float[0];
                }
            } else {
                i++;
            }
        }
        float[] result = new float[out.size()];
        for (int i2 = 0; i2 < result.length; i2++) result[i2] = out.get(i2);
        return result;
    }

    private static float number(String value, float fallback) {
        if (value == null) return fallback;
        float[] n = numbers(value);
        return n.length > 0 ? n[0] : fallback;
    }

    /** A length in the file's own units: "96", "96px", "1.3cm" and "50%" (of the viewBox, which is what a picture has). */
    private static float length(String value, float fallback) {
        if (value == null) return fallback;
        String v = value.trim();
        float n = number(v, fallback);
        if (v.endsWith("cm")) return n * 96f / 2.54f;
        if (v.endsWith("mm")) return n * 96f / 25.4f;
        if (v.endsWith("pt")) return n * 96f / 72f;
        if (v.endsWith("in")) return n * 96f;
        return n;
    }

    private static float clamp(float v) {
        return v < 0f ? 0f : v > 1f ? 1f : v;
    }

    /** A colour the way SVG writes it: #rgb, #rrggbb, rgb(), a plain name, or none. */
    private static int colour(String value, int fallback) {
        if (value == null) return fallback;
        String v = value.trim().toLowerCase(java.util.Locale.ROOT);
        if (v.isEmpty()) return fallback;
        if ("none".equals(v) || "transparent".equals(v)) return 0;
        if (v.startsWith("#")) {
            String hex = v.substring(1);
            try {
                if (hex.length() == 3) {
                    int r = Integer.parseInt(hex.substring(0, 1), 16) * 17;
                    int g = Integer.parseInt(hex.substring(1, 2), 16) * 17;
                    int b = Integer.parseInt(hex.substring(2, 3), 16) * 17;
                    return 0xFF000000 | (r << 16) | (g << 8) | b;
                }
                if (hex.length() == 6) return 0xFF000000 | Integer.parseInt(hex, 16);
                if (hex.length() == 8) return (int) Long.parseLong(hex, 16);
            } catch (NumberFormatException e) {
                return fallback;
            }
            return fallback;
        }
        if (v.startsWith("rgb")) {
            float[] n = numbers(v);
            if (n.length >= 3) {
                int a = n.length >= 4 ? Math.round(clamp(n[3]) * 255f) : 255;
                return (a << 24) | (Math.round(clamp(n[0] / 255f) * 255f) << 16)
                        | (Math.round(clamp(n[1] / 255f) * 255f) << 8) | Math.round(clamp(n[2] / 255f) * 255f);
            }
            return fallback;
        }
        Integer named = NAMES.get(v);
        return named != null ? named : fallback;
    }

    private static final Map<String, Integer> NAMES = new HashMap<>();

    static {
        NAMES.put("black", 0xFF000000);
        NAMES.put("white", 0xFFFFFFFF);
        NAMES.put("red", 0xFFFF0000);
        NAMES.put("green", 0xFF008000);
        NAMES.put("blue", 0xFF0000FF);
        NAMES.put("yellow", 0xFFFFFF00);
        NAMES.put("orange", 0xFFFFA500);
        NAMES.put("purple", 0xFF800080);
        NAMES.put("grey", 0xFF808080);
        NAMES.put("gray", 0xFF808080);
        NAMES.put("silver", 0xFFC0C0C0);
        NAMES.put("maroon", 0xFF800000);
        NAMES.put("navy", 0xFF000080);
        NAMES.put("teal", 0xFF008080);
        NAMES.put("olive", 0xFF808000);
        NAMES.put("lime", 0xFF00FF00);
        NAMES.put("aqua", 0xFF00FFFF);
        NAMES.put("cyan", 0xFF00FFFF);
        NAMES.put("fuchsia", 0xFFFF00FF);
        NAMES.put("magenta", 0xFFFF00FF);
    }

    private static String local(Element e) {
        String name = e.getLocalName();
        if (name != null) return name;
        name = e.getNodeName();
        int colon = name.indexOf(':');
        return colon < 0 ? name : name.substring(colon + 1);
    }

    private static List<Element> kids(Element parent) {
        List<Element> out = new ArrayList<>();
        if (parent == null) return out;
        NodeList list = parent.getChildNodes();
        for (int i = 0; i < list.getLength(); i++) {
            Node n = list.item(i);
            if (n instanceof Element) out.add((Element) n);
        }
        return out;
    }

    private static String attr(Element e, String name) {
        if (e == null) return null;
        if (!e.hasAttribute(name)) return null;
        String v = e.getAttribute(name);
        return v == null || v.isEmpty() ? null : v;
    }
}
