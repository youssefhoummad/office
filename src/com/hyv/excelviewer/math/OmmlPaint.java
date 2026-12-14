package com.hyv.excelviewer.math;

import android.graphics.Canvas;
import android.graphics.Paint;
import android.graphics.Rect;
import android.graphics.RectF;
import android.graphics.Typeface;

import java.util.ArrayList;
import java.util.List;

/**
 * Draws an OMML tree as a two dimensional formula: fractions stacked with their bar, radicals with the bar and the
 * degree, scripts above and below, big operators with their limits, delimiters that grow to their contents, matrices,
 * equation arrays, accents, bars, group characters, boxes and nested fractions that shrink as they go deeper.
 *
 * Everything is measured first and painted second from the same numbers, so a formula occupies exactly the space it
 * was given. A construct the painter does not know is drawn as its own characters, never as a blank.
 */
public final class OmmlPaint {

    /** The smallest a script is allowed to get, as a share of the size it hangs from. */
    private static final float SCRIPT = 0.74f;
    private static final float SCRIPT_MIN = 0.62f;
    private static final float FRAC_SHARE = 0.92f;

    /** A formula laid out: how far it reaches, and how to draw it at a given baseline. */
    public static final class Placed {
        public float width, ascent, descent;
        private final Omml.Node node;
        private final float size;
        private final Placed[] parts;
        private final float[] atX, atBaseline;
        private final float barY, barFrom, barTo;
        private final String glyph;
        private final float glyphSize, glyphX, glyphBaseline;
        private boolean italic, bold;
        /** A run's own colour from w:color, 0 when it takes the colour the paragraph paints it with. */
        private int colour;
        /** How far above its baseline this box's axis sits: a fraction's bar is drawn there. */
        private float axis;
        private final RectF frame;
        /** A brace drawn as two curves: width, its line's offset from the baseline, its depth (signed) and its side. */
        private float[] brace;

        private Placed(Omml.Node node, float size, float width, float ascent, float descent,
                       Placed[] parts, float[] atX, float[] atBaseline,
                       float barY, float barFrom, float barTo,
                       String glyph, float glyphSize, float glyphX, float glyphBaseline,
                       RectF frame) {
            this.node = node;
            this.size = size;
            this.width = width;
            this.ascent = ascent;
            this.descent = descent;
            this.parts = parts;
            this.atX = atX;
            this.atBaseline = atBaseline;
            this.barY = barY;
            this.barFrom = barFrom;
            this.barTo = barTo;
            this.glyph = glyph;
            this.glyphSize = glyphSize;
            this.glyphX = glyphX;
            this.glyphBaseline = glyphBaseline;
            this.frame = frame;
        }

        public float height() {
            return ascent + descent;
        }

        /** Draws this box's brace as two curves instead of a character, for a font that has no brace glyph. */
        Placed withBrace(float start, float width, float line, float depth) {
            this.brace = new float[]{start, width, line, depth};
            return this;
        }

        /** How many children this box paints, so a page can say whether it paints the whole tree. */
        public int childCount() {
            return parts == null ? 0 : parts.length;
        }

        private int style() {
            return (italic ? Typeface.ITALIC : 0) | (bold ? Typeface.BOLD : 0);
        }

        public void draw(Canvas c, float x, float baseline, Paint p, int colour) {
            int was = p.getColor();
            float wasSize = p.getTextSize();
            if (colour != 0) p.setColor(colour);
            // A run's own w:color wins over the colour the span paints with: Word colours a run inside the equation,
            // and the paragraph around it can be plain black.
            if (this.colour != 0) p.setColor(this.colour);
            Typeface wasFace = p.getTypeface();
            if (glyph != null && !glyph.isEmpty()) {
                p.setTextSize(glyphSize);
                // The glyph is drawn in a face built from the tree alone, never from the paint's own weight: the paint
                // arrives bold for a bold paragraph and upright when the box is measured, and a sign measured in one
                // face and drawn in another no longer meets its own bar.
                p.setTypeface(Typeface.create(wasFace, style()));
                c.drawText(glyph, x + glyphX, baseline + glyphBaseline, p);
                p.setTypeface(wasFace);
            }
            if (barTo > barFrom) {
                p.setStrokeWidth(Math.max(1f, size * 0.05f));
                c.drawLine(x + barFrom, baseline + barY, x + barTo, baseline + barY, p);
            }
            if (frame != null) {
                p.setStyle(Paint.Style.STROKE);
                p.setStrokeWidth(Math.max(1f, size * 0.05f));
                c.drawRect(new RectF(x + frame.left, baseline + frame.top, x + frame.right, baseline + frame.bottom), p);
                p.setStyle(Paint.Style.FILL);
            }
            if (brace != null) {
                // An under- or over-brace as two curves: the phone's font carries no U+23DF, so the character Word
                // writes drew nothing at all and the group character was simply missing from the formula.
                p.setStyle(Paint.Style.STROKE);
                p.setStrokeWidth(Math.max(1f, size * 0.045f));
                float left = x + brace[0], w = brace[1], line = brace[2], depth = brace[3];
                // Two arms that meet at a point in the middle: a brace, not a line under the words.
                android.graphics.Path path = new android.graphics.Path();
                path.moveTo(left, baseline + line);
                path.quadTo(left + w * 0.28f, baseline + line, left + w * 0.5f, baseline + line + depth);
                path.quadTo(left + w * 0.72f, baseline + line, left + w, baseline + line);
                c.drawPath(path, p);
                p.setStyle(Paint.Style.FILL);
            }
            if (parts != null) {
                for (int i = 0; i < parts.length; i++) {
                    if (parts[i] != null) parts[i].draw(c, x + atX[i], baseline + atBaseline[i], p, colour);
                }
            }
            p.setTextSize(wasSize);
            p.setColor(was);
            p.setTypeface(wasFace);
        }
    }

    private OmmlPaint() {
    }

    /** Lays a tree out at a text size in pixels. */
    public static Placed layout(Omml.Node n, float sizePx, Paint p) {
        if (n == null) return empty(sizePx);
        switch (n.kind) {
            case RUN:
                return run(n, sizePx, p);
            case GROUP: {
                if (n.items.isEmpty()) return empty(sizePx);
                Placed[] parts = new Placed[n.items.size()];
                float[] xs = new float[n.items.size()];
                float[] bs = new float[n.items.size()];
                float x = 0, ascent = 0, descent = 0;
                for (int i = 0; i < n.items.size(); i++) {
                    parts[i] = layout(n.items.get(i), sizePx, p);
                    xs[i] = x;
                    bs[i] = 0;
                    x += parts[i].width;
                    ascent = Math.max(ascent, parts[i].ascent);
                    descent = Math.max(descent, parts[i].descent);
                }
                float groupAxis = 0;
                for (Placed part : parts) groupAxis = Math.max(groupAxis, part.axis);
                for (int i = 0; i < parts.length; i++) {
                    // Everything on a formula line shares the line's baseline: a run sits on it, and a part with an
                    // axis of its own (a fraction's bar) is shifted so its axis lands on the group's axis. Aligning
                    // tops instead put the "=" and the fraction after a sum a whole line lower than the sum.
                    if (parts[i].axis > 0 && groupAxis > 0) {
                        bs[i] = groupAxis - parts[i].axis;
                    } else if (parts[i].axis > 0) {
                        bs[i] = ascent - parts[i].ascent;
                    } else {
                        bs[i] = 0;
                    }
                }
                return new Placed(n, sizePx, x, ascent, descent, parts, xs, bs, 0, 0, 0, null, 0, 0, 0, null);
            }
            case FRAC:
                return frac(n, sizePx, p);
            case SUP:
            case SUB:
            case SUBSUP:
                return scripts(n, sizePx, p);
            case PRESUP:
                return preScripts(n, sizePx, p);
            case RAD:
                return rad(n, sizePx, p);
            case NARY:
                return nary(n, sizePx, p);
            case DELIM:
                return delim(n, sizePx, p);
            case MATRIX:
            case EQARR:
                return grid(n, sizePx, p);
            case ACC:
                return accent(n, sizePx, p);
            case BAR:
                return bar(n, sizePx, p);
            case GROUPCHR:
                return groupChr(n, sizePx, p);
            case BOX:
                return box(n, sizePx, p);
            case LIMLOW:
                return limLow(n, sizePx, p);
            case FUNC: {
                Placed name = layout(n.items.get(0), sizePx, p);
                Placed body = n.items.size() > 1 ? layout(n.items.get(1), sizePx, p) : empty(sizePx);
                Placed[] parts = {name, body};
                float[] xs = {0, name.width + sizePx * 0.08f};
                float ascent = Math.max(name.ascent, body.ascent), descent = Math.max(name.descent, body.descent);
                float[] bs = {ascent - name.ascent, ascent - body.ascent};
                return new Placed(n, sizePx, xs[1] + body.width, ascent, descent, parts, xs, bs, 0, 0, 0, null, 0, 0, 0, null);
            }
            default:
                return empty(sizePx);
        }
    }

    private static Placed empty(float size) {
        return new Placed(null, size, 0, size * 0.7f, size * 0.2f, null, null, null, 0, 0, 0, null, 0, 0, 0, null);
    }

    private static Placed run(Omml.Node n, float sizePx, Paint p) {
        String words = n.text == null ? "" : n.text;
        if (words.isEmpty()) return empty(sizePx);
        float use = n.sizePt > 0 ? n.sizePt * (sizePx / 10f) * 1.0f : sizePx;
        if (n.sizePt > 0) use = Math.max(4f, n.sizePt * sizePx / 10f);
        p.setTextSize(use);
        Paint.FontMetrics fm = p.getFontMetrics();
        float w = p.measureText(words);
        float ascent = -fm.ascent, descent = fm.descent;
        Placed placed = new Placed(n, use, w, ascent, descent, null, null, null, 0, 0, 0, words, use, 0, 0, null);
        placed.italic = n.italic;
        placed.bold = n.bold;
        placed.colour = n.colour;
        if (System.getProperty("eq.probe") != null)
            System.out.println("EQRUN '" + words + "' colour " + Integer.toHexString(n.colour) + " bold " + n.bold);
        return placed;
    }

    private static Placed frac(Omml.Node n, float sizePx, Paint p) {
        float inner = Math.max(6f, sizePx * FRAC_SHARE);
        Placed num = layout(n.items.get(0), inner, p);
        Placed den = layout(n.items.get(1), inner, p);
        float gap = sizePx * 0.2f;
        float axis = sizePx * 0.26f;          // the bar sits on the line a minus sign is drawn on
        float pad = sizePx * 0.18f;
        float w = Math.max(num.width, den.width) + pad * 2;
        float numBaseline = -axis - gap - num.descent;
        float denBaseline = -axis + gap + den.ascent;
        float ascent = -numBaseline + num.ascent;
        // (the axis is set on the box below, so a group of fractions lines all their bars up)
        float descent = denBaseline + den.descent;
        Placed[] parts = {num, den};
        float[] xs = {(w - num.width) / 2f, (w - den.width) / 2f};
        float[] bs = {numBaseline, denBaseline};
        Placed placed = new Placed(n, sizePx, w, ascent, descent, parts, xs, bs,
                n.barless ? 0 : -axis, n.barless ? 0 : pad * 0.4f, n.barless ? 0 : w - pad * 0.4f,
                null, 0, 0, 0, null);
        placed.axis = axis;
        return placed;
    }

    private static Placed scripts(Omml.Node n, float sizePx, Paint p) {
        float script = Math.max(sizePx * SCRIPT_MIN, sizePx * SCRIPT);
        Placed base = layout(n.items.get(0), sizePx, p);
        boolean hasSub = n.kind == Omml.Kind.SUB || n.kind == Omml.Kind.SUBSUP;
        boolean hasSup = n.kind == Omml.Kind.SUP || n.kind == Omml.Kind.SUBSUP;
        Placed sup = hasSup && n.items.size() > (hasSub ? 2 : 1) ? layout(n.items.get(hasSub ? 2 : 1), script, p) : null;
        Placed sub = hasSub && n.items.size() > 1 ? layout(n.items.get(1), script, p) : null;
        float supLift = sizePx * 0.44f;
        float subDrop = sizePx * 0.16f;
        float ascent = base.ascent;
        if (sup != null) ascent = Math.max(ascent, supLift + sup.ascent);
        float descent = base.descent;
        if (sub != null) descent = Math.max(descent, subDrop + sub.descent);
        float scriptX = base.width + sizePx * 0.03f;
        float w = scriptX + Math.max(sup == null ? 0 : sup.width, sub == null ? 0 : sub.width);
        Placed[] parts = {base, sup, sub};
        float[] xs = {0, scriptX, scriptX};
        float[] bs = {0, -supLift, subDrop};
        return new Placed(n, sizePx, w, ascent, descent, parts, xs, bs, 0, 0, 0, null, 0, 0, 0, null);
    }

    private static Placed preScripts(Omml.Node n, float sizePx, Paint p) {
        float script = Math.max(sizePx * SCRIPT_MIN, sizePx * SCRIPT);
        Placed sub = layout(n.items.get(0), script, p);
        Placed sup = layout(n.items.get(1), script, p);
        Placed base = layout(n.items.get(2), sizePx, p);
        float colW = Math.max(sub.width, sup.width) + sizePx * 0.06f;
        // A gap between the pre-scripts and what they belong to, so the 14 and the C are not jammed together.
        float lead = sizePx * 0.1f;
        float ascent = Math.max(base.ascent, sup.height() + sizePx * 0.35f);
        float descent = Math.max(base.descent, sub.height() + sizePx * 0.1f);
        Placed[] parts = {sub, sup, base};
        float[] xs = {(colW - sub.width) / 2f, (colW - sup.width) / 2f, colW + lead};
        float[] bs = {sizePx * 0.2f, -sizePx * 0.42f, 0};
        return new Placed(n, sizePx, colW + lead + base.width, ascent, descent, parts, xs, bs, 0, 0, 0,
                null, 0, 0, 0, null);
    }

    private static Placed rad(Omml.Node n, float sizePx, Paint p) {
        Placed deg = n.hideDeg ? null : layout(n.items.get(0), Math.max(sizePx * SCRIPT_MIN, sizePx * 0.58f), p);
        Placed body = layout(n.items.get(1), sizePx, p);
        float gap = sizePx * 0.1f;
        // The hook is sized so that its upstroke reaches the bar's line, and the bar's line is a gap above the
        // radicand's own ink. The glyph is measured from its own pixels, not from the paint's metrics: the metrics
        // carry the font's ascent, which sits well above the tip, and their integer rounding is coarse at small sizes.
        float[] probe = hookInk("\u221A", sizePx, p);
        float signSize = Math.max(sizePx * 0.9f, sizePx * ((body.ascent + gap) / Math.max(1f, probe[0])));
        float[] sign = hookInk("\u221A", signSize, p);
        float signInk = Math.max(1f, sign[2]);
        float[] signBox = new float[]{sign[0], sign[3]};
        float hair = Math.max(0.75f, sizePx * 0.06f);
        float signW = signInk + hair;
        float degW = deg == null ? 0 : deg.width + sizePx * 0.05f;
        float w = degW + signW + body.width + sizePx * 0.04f;
        float ascent = Math.max(body.ascent + gap * 2f, signBox[0]);
        float descent = Math.max(body.descent, signBox[1]);
        // The bar is one line with the hook's stroke end: it starts where the ink ends, a hair before it so no gap
        // shows, runs level at the ink's top and reaches the radicand's far edge. The degree sits in the hook's upper
        // left, above that line, at about half the body size.
        // The bar sits on the hook's own ink top, not on the box's ascent: when the box is taller than the glyph the
        // bar floated above the hook and left a gap at the join.
        // The bar's band is set low enough to cross the hook's tip: the glyph's ink top measured from the paint sits a
        // fraction of a pixel above the drawn tip, and a bar placed on that measure leaves a hairline of background.
        // The bar's line is the tip's own row, and its left end starts inside the tip's ink: a join placed on the
        // measured edge opens again at another size, and the tip is a point, so the bar has to cross it.
        float barY = -sign[0] + Math.max(0.5f, signSize * 0.012f);
        float barFrom = degW + Math.max(0f, sign[1] - Math.max(1.5f, sizePx * 0.1f));
        float barTo = w - sizePx * 0.02f;
        float degBase = deg == null ? 0 : barY - sizePx * 0.04f - deg.descent;
        if (System.getProperty("eq.probe") != null)
            System.out.println("EQRAD size " + sizePx + " signSize " + signSize + " inkAsc " + sign[0]
                    + " tipX " + sign[1] + " inkRight " + sign[2] + " barY " + barY + " barFrom " + barFrom
                    + " barTo " + barTo + " degW " + degW + " bodyAsc " + body.ascent);
        Placed[] parts = {deg, body};
        float[] xs = {0, degW + signW};
        float[] bs = {degBase, 0};
        return new Placed(n, sizePx, w, ascent, descent, parts, xs, bs,
                barY, barFrom, barTo, "\u221A", signSize, degW, 0, null);
    }

    private static Placed nary(Omml.Node n, float sizePx, Paint p) {
        float script = Math.max(sizePx * SCRIPT_MIN, sizePx * SCRIPT);
        Placed sub = layout(n.items.get(0), script, p);
        Placed sup = layout(n.items.get(1), script, p);
        Placed body = layout(n.items.get(2), sizePx, p);
        // The sign is stretched to what it governs: tall enough that its ends clear the limits above and below, and
        // never smaller than the body's own height.
        // A sign with its limits beside it only has to cover the expression it governs; a sign with them above and
        // below has to reach past both of them.
        float opSize = n.pos == 1
                ? Math.max(sizePx * 1.7f, body.height() * 1.05f)
                : Math.max(sizePx * 1.7f, sub.height() + sup.height() + sizePx * 0.55f);
        p.setTextSize(opSize);
        float opW = Math.max(p.measureText(n.text), sizePx * 0.9f);
        // The sign's own ink, not a share of its size: an integral reaches far higher above the baseline than a sum.
        float[] opInk = inkOf(n.text, opSize, p);
        // The sign is not a letter: its limits and the expression it governs need room, or the limits sit on the
        // sign's shoulders and the body starts under its own limit.
        float gap = sizePx * 0.22f;
        if (n.pos == 1) {
            // m:limLoc says subSup: the limits go to the right of the sign, one raised to its head and one lowered to
            // its foot, each a clear gap off the sign's ink so neither sits on the hook. An integral is the case that
            // shows it: its limits belong at its shoulder and its heel, never stacked over the sign.
            // The limits belong to the sign, not to the space after it: a hair right of its ink, the superscript just
            // above the maths axis and the subscript just below, and the integrand only after whichever of them is
            // wider. Centring them in the gap instead made them read as loose marks between the sign and the body.
            // The limits hang on the sign's ends: the superscript's foot on its head and the subscript's head on its
            // foot, both hard against its right edge, so they read as part of the sign rather than as marks floating
            // beside it at the axis.
            float limX = opW + sizePx * 0.02f;
            float limW = Math.max(sub.width, sup.width);
            float supBase = -opInk[0];
            float subBase = opInk[1] + sub.ascent;
            float ascent = Math.max(body.ascent, opInk[0] + sup.ascent);
            float descent = Math.max(body.descent, opInk[1] + sub.ascent + sub.descent);
            float bodyX = limX + limW + sizePx * 0.12f;
            Placed[] parts = {sub, sup, body};
            float[] xs = {limX, limX, bodyX};
            float[] bs = {subBase, supBase, 0};
            return new Placed(n, sizePx, bodyX + body.width, ascent, descent, parts, xs, bs, 0, 0, 0,
                    n.text, opSize, 0, 0, null);
        }
        // Limits above and below the operator, as a display sum writes them, each keeping clear air between itself and
        // the sign: the sign's ink reaches about 0.75 of its size above the baseline and 0.2 below.
        float w = Math.max(opW, Math.max(sub.width, sup.width)) + gap * 2 + body.width;
        float air = sizePx * 0.18f;
        float ascent = sup.height() + air + opInk[0];
        float descent = sub.height() + air + opInk[1];
        Placed[] parts = {sub, sup, body};
        float[] xs = {(Math.max(opW, Math.max(sub.width, sup.width)) - sub.width) / 2f,
                (Math.max(opW, Math.max(sub.width, sup.width)) - sup.width) / 2f,
                Math.max(opW, Math.max(sub.width, sup.width)) + gap * 2};
        float[] bs = {descent - sub.height(), -(ascent - sup.height()), 0};
        return new Placed(n, sizePx, w, ascent, descent, parts, xs, bs, 0, 0, 0,
                n.text, opSize, (Math.max(opW, Math.max(sub.width, sup.width)) - opW) / 2f, 0, null);
    }

    private static Placed delim(Omml.Node n, float sizePx, Paint p) {
        Placed[] kids = new Placed[n.items.size()];
        float inside = 0, ascent = 0, descent = 0;
        for (int i = 0; i < n.items.size(); i++) {
            kids[i] = layout(n.items.get(i), sizePx, p);
            inside += kids[i].width;
            ascent = Math.max(ascent, kids[i].ascent);
            descent = Math.max(descent, kids[i].descent);
        }
        // The brackets grow with what they hold, and their ink is placed to cover exactly the box of that content:
        // the top of the glyph sits on the top of the box and its bottom on the bottom, so a bracket never runs
        // above the line it belongs to and never falls short of the matrix or fraction it encloses.
        float openW = delimWidth(n.beg, ascent, descent, sizePx, p);
        float closeW = delimWidth(n.end, ascent, descent, sizePx, p);
        float total = openW + inside + closeW;
        java.util.List<Placed> parts = new ArrayList<>();
        java.util.List<Float> xs = new ArrayList<>(), bs = new ArrayList<>();
        parts.add(openGlyph(n.beg, ascent, descent, sizePx, p));
        xs.add(0f);
        bs.add(0f);
        float at = openW;
        for (Placed kid : kids) {
            parts.add(kid);
            xs.add(at);
            bs.add(ascent - kid.ascent);
            at += kid.width;
        }
        parts.add(closeGlyph(n.end, ascent, descent, sizePx, p));
        xs.add(at);
        bs.add(0f);
        if (System.getProperty("eq.probe") != null)
            System.out.println("EQDELIM | beg '" + n.beg + "' end '" + n.end + "' | kids " + n.items.size()
                    + " | insideAsc " + ascent + " insideDesc " + descent + " | glyphSize "
                    + delimSize(n.beg, ascent, descent, sizePx, p) + " | total " + total);
        return placed(n, sizePx, total, ascent, descent, parts, xs, bs);
    }

    /** The width a bracket takes at a given size, with a little air so it never touches the formula. */
    private static float glyph(String which, float sizePx, Paint p) {
        if (which == null || which.isEmpty()) return 0;
        p.setTextSize(sizePx);
        return p.measureText(which);
    }

    private static Placed openGlyph(String which, float ascent, float descent, float sizePx, Paint p) {
        return delimGlyph(which, ascent, descent, sizePx, p);
    }

    private static Placed closeGlyph(String which, float ascent, float descent, float sizePx, Paint p) {
        return delimGlyph(which, ascent, descent, sizePx, p);
    }

    /** The size a delimiter is drawn at so its ink covers the content's box, and nothing more. */
    private static float delimSize(String which, float ascent, float descent, float sizePx, Paint p) {
        if (which == null || which.isEmpty()) return 0;
        float need = Math.max(ascent + descent, sizePx);
        float size = sizePx;
        float[] ink = inkOf(which, size, p);
        float inkH = ink[0] + ink[1];
        if (inkH > 0.01f && inkH < need) size = sizePx * (need / inkH);
        return size;
    }

    private static float delimWidth(String which, float ascent, float descent, float sizePx, Paint p) {
        if (which == null || which.isEmpty()) return 0;
        float size = delimSize(which, ascent, descent, sizePx, p);
        return glyph(which, size, p) + sizePx * 0.05f;
    }

    /**
     * One growing delimiter: drawn at the size its ink needs to span the content's box, with its ink top on the box
     * top. A bracket that is drawn from the font's usual baseline instead reaches above the box and is cut by the
     * line it sits on, which is what a short-looking bracket and a matrix hanging below it really are.
     */
    private static Placed delimGlyph(String which, float ascent, float descent, float sizePx, Paint p) {
        if (which == null || which.isEmpty()) return null;
        float size = delimSize(which, ascent, descent, sizePx, p);
        float[] ink = inkOf(which, size, p);
        float w = glyph(which, size, p);
        return new Placed(null, sizePx, w, ascent, descent, null, null, null, 0, 0, 0,
                which, size, 0, -ascent + ink[0], null);
    }

    private static Placed grid(Omml.Node n, float sizePx, Paint p) {
        int rows = n.rows.size();
        int cols = 0;
        for (List1 row : wrap(n.rows)) cols = Math.max(cols, row.cells.size());
        Placed[][] cells = new Placed[rows][cols];
        float[] colW = new float[cols];
        float rowH[] = new float[rows];
        float rowAsc[] = new float[rows];
        float gap = sizePx * 0.35f;
        // A grid is drawn inside a delimiter that grows to its box, so the box needs air above the first row and
        // below the last one: without it the bracket's own hooks sit on the rows and the last row reads as falling
        // outside the bracket. The air belongs to the box, so what the engine measures is what it paints.
        float pad = sizePx * 0.12f;
        for (int r = 0; r < rows; r++) {
            for (int c = 0; c < cols; c++) {
                if (c < n.rows.get(r).size()) {
                    cells[r][c] = layout(n.rows.get(r).get(c), sizePx, p);
                    colW[c] = Math.max(colW[c], cells[r][c].width);
                    rowAsc[r] = Math.max(rowAsc[r], cells[r][c].ascent);
                    rowH[r] = Math.max(rowH[r], cells[r][c].height());
                }
            }
        }
        float w = 0;
        for (float cw : colW) w += cw + gap;
        float h = 0;
        for (float rh : rowH) h += rh + gap * 0.5f;
        List<Placed> parts = new ArrayList<>();
        List<Float> xs = new ArrayList<>(), bs = new ArrayList<>();
        // The rows are placed from the box's top, and a baseline offset is measured from the box's baseline, which is
        // at the box's foot: the row offsets must be negative or every row is painted below the box the delimiter
        // grows to, which is a bracket that covers one row with the rest hanging under it.
        float sumRows = 0;
        for (int r = 0; r < rows; r++) sumRows += rowH[r] + gap * 0.5f;
        float totalAsc = sumRows - gap * 0.5f + pad;
        float y = 0;
        for (int r = 0; r < rows; r++) {
            float x = 0;
            for (int c = 0; c < cols; c++) {
                if (cells[r][c] != null) {
                    parts.add(cells[r][c]);
                    xs.add(x + (colW[c] - cells[r][c].width) / 2f);
                    bs.add(pad + y + rowAsc[r] - totalAsc);
                }
                x += colW[c] + gap;
            }
            y += rowH[r] + gap * 0.5f;
        }
        if (System.getProperty("eq.probe") != null) {
            StringBuilder sb = new StringBuilder();
            for (int r = 0; r < rows; r++) sb.append(" row").append(r).append(" kind=")
                    .append(n.rows.get(r).isEmpty() ? "-" : String.valueOf(n.rows.get(r).get(0).kind))
                    .append(" h=").append(rowH[r])
                    .append(" asc=").append(rowAsc[r]).append(" cells=").append(n.rows.get(r).size());
            System.out.println("EQGRID | " + n.kind + " | rows " + rows + " cols " + cols + " | w " + w
                    + " | boxAsc " + (y - gap * 0.5f) + sb + " | parts " + parts.size());
        }
        return placed(n, sizePx, w, totalAsc, pad, parts, xs, bs);
    }

    /** A small helper so the row loop above reads plainly. */
    private static final class List1 {
        final java.util.List<Omml.Node> cells;

        List1(java.util.List<Omml.Node> cells) {
            this.cells = cells;
        }
    }

    private static java.util.List<List1> wrap(java.util.List<java.util.List<Omml.Node>> rows) {
        java.util.List<List1> out = new ArrayList<>();
        for (java.util.List<Omml.Node> r : rows) out.add(new List1(r));
        return out;
    }

    private static Placed accent(Omml.Node n, float sizePx, Paint p) {
        Placed body = layout(n.items.get(0), sizePx, p);
        String mark = n.text == null || n.text.isEmpty() ? "\u0302" : n.text;
        if ("\u0302".equals(mark)) mark = "^";
        if ("\u0304".equals(mark)) mark = "\u00AF";
        if ("\u20D7".equals(mark)) mark = "\u2192";
        float markSize = Math.max(sizePx * 0.8f, body.width * 0.9f);
        p.setTextSize(markSize);
        float markW = p.measureText(mark);
        // A mark never runs wider than the letter under it. An arrow at 0.8em measures wider than a single letter,
        // and drawn at the box's left edge it stuck out past the base and read as a mark off its letter.
        if (body.width > 0 && markW > body.width) {
            markSize = Math.max(1f, markSize * body.width / markW);
            p.setTextSize(markSize);
            markW = p.measureText(mark);
        }
        float[] markInk = inkOf(mark, markSize, p);
        // The accent belongs over the middle of what it accents: a mark drawn at the box's left edge with the box's
        // width was the hat that sat off its letter and the arrow that missed its vector.
        float markX = Math.max(0, (body.width - markW) / 2f);
        // The body is drawn 0.35em above the accent box's own baseline, so the mark's baseline is measured from the
        // body's, not from the box's: measured from the box's, every accent floated a line above its letter.
        // The base is drawn 0.35em above the accent box's baseline, and the mark sits on top of the base's own ink:
        // the letters' ink, not the box's font ascent, which sits a good half-em higher and left every accent
        // floating a line above its letter.
        String baseText = firstText(n.items.get(0));
        float baseInk = baseText == null ? body.ascent : inkBox(baseText, sizePx, p)[0];
        float markBaseline = sizePx * 0.35f - baseInk - Math.max(1f, sizePx * 0.03f);
        float accAscent = Math.max(body.ascent + sizePx * 0.02f, -markBaseline + markInk[0]);
        Placed[] parts = {body};
        float[] xs = {0};
        float[] bs = {sizePx * 0.35f};
        return new Placed(n, sizePx, Math.max(body.width, markW), accAscent, body.descent,
                parts, xs, bs, 0, 0, 0, mark, markSize, markX, markBaseline, null);
    }

    /** The first characters a node actually draws, so a base's ink can be measured from its glyphs. */
    private static String firstText(Omml.Node n) {
        if (n == null) return null;
        if (n.text != null && !n.text.isEmpty()) return n.text;
        if (n.items != null) {
            for (Omml.Node c : n.items) {
                String t = firstText(c);
                if (t != null) return t;
            }
        }
        return null;
    }

    /** The ink of a string at a size, from its outline: {ascent above the baseline, descent below it}. */
    private static float[] inkBox(String text, float size, Paint p) {
        android.graphics.Path path = new android.graphics.Path();
        float was = p.getTextSize();
        p.setTextSize(size);
        p.getTextPath(text, 0, text.length(), 0, 0, path);
        p.setTextSize(was);
        android.graphics.RectF r = new android.graphics.RectF();
        path.computeBounds(r, true);
        if (r.isEmpty()) return new float[] { size * 0.7f, 0f };
        return new float[] { -r.top, r.bottom };
    }

    private static Placed bar(Omml.Node n, float sizePx, Paint p) {
        Placed body = layout(n.items.get(0), sizePx, p);
        float thick = Math.max(1f, sizePx * 0.05f);
        Placed[] parts = {body};
        float[] xs = {0};
        float[] bs = {n.pos == 1 ? -thick : thick};
        float ascent = body.ascent + (n.pos == 1 ? 0 : thick * 2);
        float descent = body.descent + (n.pos == 1 ? thick * 2 : 0);
        return new Placed(n, sizePx, body.width, ascent, descent, parts, xs, bs,
                n.pos == 1 ? body.descent + thick : -body.ascent - thick, 0, body.width,
                null, 0, 0, 0, null);
    }

    private static Placed groupChr(Omml.Node n, float sizePx, Paint p) {
        Placed body = layout(n.items.get(0), sizePx, p);
        String chr = n.text == null || n.text.isEmpty() ? "\u23DF" : n.text;
        float markSize = Math.max(sizePx * 0.9f, body.width);
        p.setTextSize(markSize);
        float markW = p.measureText(chr);
        float markX = Math.max(0, (body.width - markW) / 2f);
        Placed[] parts = {body};
        float[] xs = {0};
        boolean below = n.pos == 1;
        float[] bs = {below ? -sizePx * 0.3f : sizePx * 0.3f};
        Placed made = new Placed(n, sizePx, Math.max(body.width, markW),
                body.ascent + (below ? 0 : sizePx * 0.45f), body.descent + (below ? sizePx * 0.45f : 0),
                parts, xs, bs, 0, 0, 0, null, 0, 0, 0, null);
        float air = sizePx * 0.06f;
        return made.withBrace(-air, body.width + air * 2f,
                below ? body.descent + sizePx * 0.18f : -(body.ascent + sizePx * 0.18f),
                below ? sizePx * 0.22f : -sizePx * 0.22f);
    }

    private static Placed box(Omml.Node n, float sizePx, Paint p) {
        Placed body = layout(n.items.get(0), sizePx, p);
        float pad = sizePx * 0.16f;
        Placed[] parts = {body};
        float[] xs = {pad};
        float[] bs = {pad};
        return new Placed(n, sizePx, body.width + pad * 2, body.ascent + pad * 2, body.descent + pad,
                parts, xs, bs, 0, 0, 0, null, 0, 0, 0,
                new RectF(0, -(body.ascent + pad * 2), body.width + pad * 2, body.descent + pad));
    }

    private static Placed limLow(Omml.Node n, float sizePx, Paint p) {
        float script = Math.max(sizePx * SCRIPT_MIN, sizePx * 0.65f);
        Placed base = layout(n.items.get(0), sizePx, p);
        Placed lim = layout(n.items.get(1), script, p);
        float w = Math.max(base.width, lim.width);
        Placed[] parts = {base, lim};
        float[] xs = {(w - base.width) / 2f, (w - lim.width) / 2f};
        float[] bs = {0, base.descent + sizePx * 0.12f + lim.ascent};
        return new Placed(n, sizePx, w, base.ascent, base.descent + sizePx * 0.12f + lim.height(),
                parts, xs, bs, 0, 0, 0, null, 0, 0, 0, null);
    }

    /** How far a glyph's ink reaches above and below the baseline when it is drawn at this size. */
    /** Measured hook ink by glyph and size: {ink above the baseline, tip x, ink right, ink below the baseline}. */
    private static final java.util.HashMap<String, float[]> HOOK_INK = new java.util.HashMap<>();

    /**
     * The hook's ink as it is actually drawn: the glyph is rasterised once at this size and its pixels are read, so
     * the tip's row and its x are the drawn ones. The paint's metrics give the font's ascent instead, which sits well
     * above the tip and rounds coarsely, and a bar placed on that measure floats above the stroke at some sizes.
     */
    private static float[] hookInk(String glyph, float size, Paint p) {
        String key = glyph + "@" + Math.round(size * 100f);
        float[] had = HOOK_INK.get(key);
        if (had != null) return had;
        // Measured upright, which is the face the sign is drawn in: a bold or slanted paint reports a different ink
        // box for the same glyph, and a bar placed from that measure misses the stroke it belongs to.
        Paint upright = new Paint(p);
        upright.setTypeface(Typeface.create(p.getTypeface(), 0));
        upright.setTextSize(size);
        Paint.FontMetrics fm = upright.getFontMetrics();
        float[] out = new float[]{Math.max(1f, -fm.ascent), Math.max(1f, upright.measureText(glyph)),
                Math.max(1f, upright.measureText(glyph)), Math.max(1f, fm.descent)};
        try {
            // The glyph's outline, not a raster: a path's bounds are floats, so the tip's row and its x are exact at
            // every size, where a bitmap would round to whole pixels and a metric would report the font's ascent.
            android.graphics.Path path = new android.graphics.Path();
            upright.getTextPath(glyph, 0, glyph.length(), 0, 0, path);
            android.graphics.RectF b = new android.graphics.RectF();
            path.computeBounds(b, true);
            if (!b.isEmpty()) {
                out[0] = Math.max(0.5f, -b.top);   // the ink above the baseline, which is where the tip is
                out[1] = b.right;                  // the tip sits at the stroke's right end
                out[2] = b.right;
                out[3] = Math.max(0.5f, b.bottom);
            }
        } catch (Throwable ignored) {
            // A paint that cannot give an outline keeps the metrics, which are right for most sizes.
        }
        HOOK_INK.put(key, out);
        return out;
    }

    /**
     * The glyph's own ink, measured from the character rather than from the font: a font's ascent sits well above the
     * ink of a sign like the radical hook, and anything placed on that measure floats above the glyph it belongs to.
     */
    private static float[] inkBounds(String glyph, float sizePx, Paint p) {
        if (glyph == null || glyph.isEmpty()) return new float[]{0, 0};
        p.setTextSize(sizePx);
        Rect b = new Rect();
        p.getTextBounds(glyph, 0, glyph.length(), b);
        if (b.isEmpty()) return inkOf(glyph, sizePx, p);
        return new float[]{-b.top, b.bottom};
    }

    private static float[] inkOf(String glyph, float sizePx, Paint p) {
        if (glyph == null || glyph.isEmpty()) return new float[]{0, 0};
        p.setTextSize(sizePx);
        Paint.FontMetrics fm = p.getFontMetrics();
        return new float[]{-fm.ascent, fm.descent};
    }

    private static Placed placed(Omml.Node n, float size, float w, float ascent, float descent,
                                 java.util.List<Placed> parts, java.util.List<Float> xs, java.util.List<Float> bs) {
        Placed[] pa = parts.toArray(new Placed[0]);
        float[] xa = new float[xs.size()];
        float[] ba = new float[bs.size()];
        for (int i = 0; i < xa.length; i++) {
            xa[i] = xs.get(i);
            ba[i] = bs.get(i);
        }
        return new Placed(n, size, w, ascent, descent, pa, xa, ba, 0, 0, 0, null, 0, 0, 0, null);
    }
}
