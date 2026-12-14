package com.hyv.excelviewer;

import android.content.Context;
import android.graphics.Canvas;
import android.graphics.Color;
import android.graphics.Paint;
import android.graphics.Typeface;
import android.graphics.drawable.GradientDrawable;
import android.os.Build;
import android.text.Layout;
import android.text.Spannable;
import android.text.SpannableString;
import android.text.Spanned;
import android.text.TextPaint;
import android.text.style.BackgroundColorSpan;
import android.text.style.ForegroundColorSpan;
import android.text.style.LeadingMarginSpan;
import android.text.style.MetricAffectingSpan;
import android.text.style.RelativeSizeSpan;
import android.text.style.ReplacementSpan;
import android.text.style.ScaleXSpan;
import android.text.style.StrikethroughSpan;
import android.text.style.StyleSpan;
import android.text.style.SubscriptSpan;
import android.text.style.SuperscriptSpan;
import android.util.TypedValue;
import android.view.Gravity;
import android.view.View;
import android.widget.TextView;
import com.hyv.excelviewer.docx.DocxReader;
import com.hyv.excelviewer.docx.WordFaceWidth;
import com.hyv.excelviewer.docx.WordFormat;
import java.util.Collections;
import java.util.HashMap;
import java.util.List;
import java.util.Map;

/**
 * The paragraph of a Word page as a view, built from the file's own formatting. It lives outside the activity so the
 * harness can build the page the app really draws and measure it, instead of measuring a copy of it.
 */
public final class WordPageText {
    /** What the paragraph needs from the screen it is drawn on. */
    public interface Host {
        float zoom();
        int ink();
        Integer colour(String hex);
        float pt(String value, float fallback);
        int dp(int value);
        int contentDp();
        int tabStep();
        void lastTextPx(float px);
        /** The face the text is drawn in, so the line box measured here is the box that draws; null for the system's. */
        Typeface face();
    }

    private WordPageText() {
    }

    /**
     * Where a paragraph build spends its time, in nanoseconds: the view's constructor, the setup before the text, the
     * spans and setText, and the tail. Null in the app; the harness sets it to measure a page.
     */
    public static long[] PROFILE;

    /** The faces already made, by the face they came from and the style asked for. */
    private static final Map<String, Typeface> FACES = new java.util.HashMap<String, Typeface>();

    /**
     * The faces a run asks for by family, taken once from the framework's own objects and never made again. A
     * TypefaceSpan built from a family name resolves it through Typeface.create on every apply, and on this phone that
     * call goes into MIUI's font replacement manager and reloads the font settings on the thread that builds the page:
     * 253 ms in one sample, which is the freeze he feels. A span that carries the face itself applies it with a
     * setTypeface and touches no font lookup.
     */
    private static final Typeface MONO = Typeface.MONOSPACE;
    private static final Typeface SERIF = Typeface.SERIF;
    private static final Typeface SANS = Typeface.SANS_SERIF;

    /** A run's face, carried resolved. It keeps the style the paint already had, the way TypefaceSpan did. */
    static final class FaceSpan extends MetricAffectingSpan {
        private final Typeface face;

        FaceSpan(Typeface face) {
            this.face = face;
        }

        @Override
        public void updateDrawState(TextPaint tp) {
            applyFace(tp, face);
        }

        @Override
        public void updateMeasureState(TextPaint tp) {
            applyFace(tp, face);
        }

        /** The face this span carries: the harness reads it to prove the span holds a resolved one. */
        Typeface face() {
            return face;
        }
    }

    /** The face onto a paint, with the bold and italic it cannot draw itself faked, as the framework's span did. */
    private static void applyFace(Paint paint, Typeface face) {
        Typeface old = paint.getTypeface();
        int oldStyle = old == null ? 0 : old.getStyle();
        int fake = oldStyle & ~face.getStyle();
        if ((fake & Typeface.BOLD) != 0) paint.setFakeBoldText(true);
        if ((fake & Typeface.ITALIC) != 0) paint.setTextSkewX(-0.25f);
        paint.setTypeface(face);
    }

    private static Typeface faceFor(Typeface base, int style) {
        Typeface from = base == null ? Typeface.DEFAULT : base;
        // The two styles every paragraph asks for are the framework's own objects, so the common case makes no face at
        // all: not even the one cached create below, whose first call is the MIUI font lookup that blocks.
        if (from == Typeface.DEFAULT && style == Typeface.NORMAL) return Typeface.DEFAULT;
        if (from == Typeface.DEFAULT && style == Typeface.BOLD) return Typeface.DEFAULT_BOLD;
        String key = System.identityHashCode(from) + "|" + style;
        Typeface made = FACES.get(key);
        if (made == null) {
            made = Typeface.create(from, style);
            FACES.put(key, made);
        }
        return made;
    }

    public static ReadText build(Context ctx, ReadText.Claim claim, Host host, String text, DocxReader.Block b) {
        long __p0 = System.nanoTime();
        ReadText t = new ReadText(ctx, claim);
        long __p1 = System.nanoTime();
        // Android pads every line box above and below the font's own metrics unless it is told not to, and Word does
        // not: at 72 pt that padding is worth more than twenty points a line, which is the height a title page loses
        // and the reason a block that fits in Word is pushed onto the next page here.
        t.setIncludeFontPadding(false);
        String body = text == null ? "" : text;
        // A paragraph that carries a formula is drawn from the reader's own text for that paragraph, not from the
        // pagination's copy of it. The span offsets belong to the reader's text, and a character the file writes as an
        // attribute of the formula (a sum's sign is m:chr, not a run) is in the reader's text and not in the copy, so
        // the two would disagree by one character and every span after it would land on the wrong letters, or be
        // dropped altogether. One text for the reader and the page is what keeps them from drifting apart again.
        if (b != null && b.text != null && b.spans != null && !b.spans.isEmpty()) {
            for (DocxReader.Span sp : b.spans) {
                if (sp.math != null) {
                    body = b.text;
                    break;
                }
            }
        }
        String marker = b == null || b.listMarker == null || b.listMarker.isEmpty() ? "" : b.listMarker + "  ";
        int heading = b == null ? 0 : b.heading;
        // The size the file sets, in points, and the same size in the view's units. The run spans below compare a run's
        // size against this paragraph's size, so they need the points: given the zoomed size instead, every run of
        // every paragraph came out 65% too large, which is a page that holds fewer lines than the desktop's.
        float sizePt = b != null && b.sizeHalfPt > 0 ? b.sizeHalfPt / 2f
                : heading == 1 ? 24 : heading == 2 ? 20 : heading == 3 ? 18 : 16;
        float sp = sizePt * host.zoom();
        host.lastTextPx(TypedValue.applyDimension(TypedValue.COMPLEX_UNIT_DIP, sp,
                ctx.getResources().getDisplayMetrics()));
        t.setTextSize(TypedValue.COMPLEX_UNIT_DIP, sp);
        t.setTextColor(host.ink());
        boolean bold = (b != null && b.bold) || heading > 0;
        boolean italic = b != null && b.italic;
        int style = bold && italic ? Typeface.BOLD_ITALIC : bold ? Typeface.BOLD : italic ? Typeface.ITALIC : Typeface.NORMAL;
        // The face for a style is made once: Typeface.create was running for every paragraph of every page, and a page
        // of sixteen paragraphs paid it sixteen times before a single line was shaped.
        t.setTypeface(faceFor(host.face(), style));
        Map<String, String> para = b == null || b.para == null ? Collections.<String, String>emptyMap() : b.para;
        // The text is drawn at the size the file sets. The width is the file's too: a face the document names and the
        // phone does not carry is drawn at the ratio measured between that face and the phone's on this kind of text,
        // so a line holds the words the desktop put on it. A face with no measurement is drawn at its natural width.
        String face = para.get(WordFormat.FACE);
        if (face == null && b != null && b.spans != null && !b.spans.isEmpty()) {
            face = b.spans.get(0).format.get(WordFormat.FACE);
        }
        float widthScale = WordFaceWidth.ratio(face);
        if (widthScale != 1f) t.setTextScaleX(widthScale);
        // The direction is the file's: a right-to-left paragraph starts on the right, whatever the app's language.
        int dir = WordDirection.direction(para, b != null);
        boolean rtl = dir == WordDirection.RTL;
        t.setTextDirection(rtl ? View.TEXT_DIRECTION_RTL
                : dir == WordDirection.LTR ? View.TEXT_DIRECTION_LTR : View.TEXT_DIRECTION_FIRST_STRONG);
        int align = b == null ? WordFormat.LEFT : b.align;
        if (align == WordFormat.CENTER) {
            // The same mechanism as left and right: the gravity is the side the text is drawn from, so a centred
            // paragraph is centred by the view that draws it and not by a flag the layout is free to ignore.
            t.setTextAlignment(View.TEXT_ALIGNMENT_GRAVITY);
            t.setGravity(Gravity.CENTER_HORIZONTAL);
        } else if (align == WordFormat.RIGHT || align == WordFormat.LEFT) {
            // Left and right are the sides of the screen; the reading direction does not move them.
            t.setTextAlignment(View.TEXT_ALIGNMENT_GRAVITY);
            t.setGravity(align == WordFormat.RIGHT ? Gravity.RIGHT : Gravity.LEFT);
        } else {
            t.setTextAlignment(View.TEXT_ALIGNMENT_TEXT_START);
        }
        if (align == WordFormat.JUSTIFY && Build.VERSION.SDK_INT >= 26) {
            t.setJustificationMode(Layout.JUSTIFICATION_MODE_INTER_WORD);
        }

        // Indents: the left indent is the padding; a first line indent or hanging indent is a leading margin on the
        // first line (or on the lines after it, for a hanging indent). The right indent is the end padding.
        int leftTw = WordFormat.twips(para, WordFormat.IND_LEFT, 0, 4000, 0);
        int rightTw = WordFormat.twips(para, WordFormat.IND_RIGHT, 0, 4000, 0);
        int firstTw = WordFormat.twips(para, WordFormat.IND_FIRST, -4000, 4000, 0);
        // The lead side is the start of the paragraph: left for left-to-right, right for right-to-left.
        int leadDp = Math.round(WordLayout.twipsToDp(rtl ? rightTw : leftTw, 0, 240) * host.zoom());
        int trailDp = Math.round(WordLayout.twipsToDp(rtl ? leftTw : rightTw, 0, 240) * host.zoom());
        int hangDp = firstTw < 0 ? Math.round(WordLayout.twipsToDp(-firstTw, 0, 240) * host.zoom()) : 0;
        int startDp = Math.max(0, leadDp - hangDp);
        int restDp = leadDp - startDp;
        int firstDp = firstTw > 0 ? Math.round(WordLayout.twipsToDp(firstTw, 0, 240) * host.zoom()) : 0;
        int[] sides = WordDirection.physical(rtl, startDp, trailDp);

        // Spacing before and after: the file's values, or a small gap when the file sets none.
        int beforeTw = WordFormat.twips(para, WordFormat.BEFORE, 0, 20000, -1);
        int afterTw = WordFormat.twips(para, WordFormat.AFTER, 0, 20000, -1);
        // No invented gap: when neither the paragraph nor its style chain sets spacing, Word puts none, and six
        // points of our own before and after every paragraph is height the document does not have.
        int beforeDp = beforeTw < 0 ? 0 : WordLayout.twipsToDp(beforeTw, 0, 240);
        int afterDp = afterTw < 0 ? 0 : WordLayout.twipsToDp(afterTw, 0, 240);
        beforeDp = Math.round(beforeDp * host.zoom());
        afterDp = Math.round(afterDp * host.zoom());
        t.setPadding(host.dp(sides[0]), host.dp(beforeDp), host.dp(sides[1]), host.dp(afterDp));
        int lineTw = WordFormat.twips(para, WordFormat.LINE, 0, 10000, 0);
        String lineRule = para.get(WordFormat.LINE_RULE);
        int sizeHalf = b == null ? 0 : b.sizeHalfPt;
        float lineMult = WordFormat.lineMultiple(lineTw, lineRule, sizeHalf);
        float extraPx;
        if (lineRule != null && !"auto".equals(lineRule)) {
            // An exact or a minimum line: the file gives the pitch itself, so the gap is that pitch less the font's box.
            extraPx = WordFormat.lineExtraDp(lineTw, lineRule, sizeHalf, host.zoom())
                    * ctx.getResources().getDisplayMetrics().density;
        } else {
            // Word's "auto" line rule is a multiple of the font SIZE; Android multiplies the font's own line box instead,
            // and for an Arabic face that box is about 14% taller, so a page held fewer lines than Word's page and every
            // paragraph broke in the wrong place. The gap is taken out here so the pitch is the file's.
            // The leading is the face's own: the pitch is corrected through the SIZE, below, so no line is ever
            // squeezed under its own ink and no mark can collide with the line above.
            extraPx = 0f;
        }
        t.setLineSpacing(extraPx, lineMult);
        Integer shade = host.colour(para.get(WordFormat.SHADE));
        boolean boxed = WordFormat.flag(para, WordFormat.BOX);
        if (shade != null || boxed) {
            GradientDrawable back = new GradientDrawable();
            back.setColor(shade != null ? shade : Color.TRANSPARENT);
            // Text of automatic colour reads against the shading, as Word turns it light on a dark fill.
            if (shade != null) t.setTextColor(WordPaper.textOn(shade));
            if (boxed) {
                Integer line = host.colour(para.get(WordFormat.BOX_COLOUR));
                back.setStroke(Math.max(1, host.dp(1)), line != null ? line : host.ink());
            }
            t.setBackground(back);
        }
        // A drawn shape (a box or an oval) shows with its fill and outline, sized as the file gives it.
        String shape = para.get(WordFormat.SHAPE);
        if (shape != null) {
            GradientDrawable g = new GradientDrawable();
            g.setShape("oval".equals(shape) ? GradientDrawable.OVAL : GradientDrawable.RECTANGLE);
            Integer shapeFill = host.colour(para.get(WordFormat.SHAPE_FILL));
            g.setColor(shapeFill != null ? shapeFill : 0xFFDEEAF6);
            Integer shapeStroke = host.colour(para.get(WordFormat.SHAPE_STROKE));
            g.setStroke(Math.max(1, host.dp(1)), shapeStroke != null ? shapeStroke : 0xFF2F5496);
            t.setBackground(g);
            t.setMinimumWidth(host.dp(Math.round(host.pt(para.get(WordFormat.SHAPE_W), 150) * host.zoom())));
            t.setMinimumHeight(host.dp(Math.round(host.pt(para.get(WordFormat.SHAPE_H), 90) * host.zoom())));
        }

        // The runs: colour, highlight or shading, bold and italic, underline, strike, size, and font group. The runs
        // belong to the text as the reader saw it, so they are only drawn while the text is unchanged.
        long __p2 = System.nanoTime();
        // All capitals are the run's own letters, so the text is changed before the spans are read: a span cannot
        // capitalise, and one that could would move every offset after it. Small capitals are the same letters at a
        // smaller size, which is a span (see addRunSpans).
        String shown = body;
        if (b != null && b.spans != null && body.equals(b.text)) shown = withCaps(body, b.spans);
        SpannableString s = new SpannableString(marker + shown);
        int off = marker.length();
        if (b != null && b.spans != null && body.equals(b.text)) {
            for (DocxReader.Span run : b.spans) addRunSpans(host, s, off, run, sizePt);
        }
        if (firstTw != 0) {
            s.setSpan(new LeadingMarginSpan.Standard(host.dp(firstDp), host.dp(restDp)), 0, s.length(),
                    Spanned.SPAN_INCLUSIVE_INCLUSIVE);
        }
        // Tabs: each one takes the room Word gives it, so the text after it starts, ends or lines up on the stop the
        // file writes, and a leader fills the gap where the file asks for one.
        if (body.indexOf('\t') >= 0) {
            applyTabGaps(ctx, host, t, s, para, rtl ? rightTw : leftTw);
        }
        t.setText(s);
        long __p3 = System.nanoTime();
        // An empty paragraph still holds one line, as Word draws it: without this the blank lines of the file collapse.
        if (body.isEmpty()) {
            t.setMinLines(1);
            // A paragraph with no text has no glyph to make a line of, so its height must come from the paragraph mark
            // and not from the face that would have drawn it. Word gives that line its single spacing, about 1.15 of
            // the mark's size. Android gives it the substituted face's whole box instead, and the Arabic face a phone
            // falls back to measures about 1.64, so a text-less paragraph came out half again as tall as the desktop's:
            // five of them in document three filled a page the desktop puts the labels and the title on, and the title
            // was pushed to a page of its own. The gap is taken out of the one line here, which leaves every spacing
            // rule above untouched: before, after, contextual spacing and the page-top suppression all still apply.
            float targetPx = 1.15f * sizePt * host.zoom() * ctx.getResources().getDisplayMetrics().density;
            Paint.FontMetrics fm = t.getPaint().getFontMetrics();
            float boxPx = fm.descent - fm.ascent;
            if (boxPx > targetPx && boxPx > 0f) {
                // The line is the face's box, so the size that draws nothing is the one to shrink: no glyph is lost,
                // and the paragraph keeps the height of the mark Word would give it.
                t.setTextSize(TypedValue.COMPLEX_UNIT_PX, t.getTextSize() * targetPx / boxPx);
            }
        }
        if (PROFILE != null) {
            PROFILE[0] += __p1 - __p0;
            PROFILE[1] += __p2 - __p1;
            PROFILE[2] += __p3 - __p2;
            PROFILE[3] += System.nanoTime() - __p3;
        }
        return t;
    }

    /**
     * Gives every tab of a paragraph the room Word gives it: the gap to the next stop of the file, or to the default
     * grid past its last stop, measured with the text's own paint so the text after the tab lands on the stop.
     */
    /**
     * The block's text with its all-capitals runs in capitals. The length never changes: a run whose capitals would
     * be a different length is left as the file wrote it, so every offset in the spans still points at its own letter.
     */
    static String withCaps(String body, List<DocxReader.Span> spans) {
        char[] chars = body.toCharArray();
        for (DocxReader.Span run : spans) {
            if (run == null || run.format == null || !WordFormat.flag(run.format, WordFormat.CAPS)) continue;
            int from = Math.max(0, run.start);
            int to = Math.min(chars.length, run.end);
            for (int i = from; i < to; i++) {
                char c = chars[i];
                char up = Character.toUpperCase(c);
                if (up != c) chars[i] = up;
            }
        }
        return new String(chars);
    }

    static void applyTabGaps(Context ctx, Host host, TextView t, Spannable s, Map<String, String> para, int leadTw) {
        List<WordTabs.Stop> own = WordTabs.parse(para.get(WordFormat.TABS));
        int step = host.tabStep() > 0 ? host.tabStep() : WordTabs.DEFAULT_TWIPS;
        List<WordTabs.Stop> stops = WordTabs.resolved(own, step, leadTw, 20000);
        final TextPaint paint = new TextPaint(t.getPaint());
        float twipsToPx = host.zoom() * ctx.getResources().getDisplayMetrics().density / 20f;
        final CharSequence text = s;
        WordTabs.Gap[] gaps = WordTabs.gaps(text, stops, step, twipsToPx, new WordTabs.Widths() {
            @Override
            public float of(int start, int end) {
                return paint.measureText(text, start, end);
            }
        });
        int g = 0;
        for (int i = 0; i < s.length() && g < gaps.length; i++) {
            if (s.charAt(i) != '\t') continue;
            s.setSpan(new TabGapSpan(gaps[g].width, gaps[g].leader), i, i + 1, Spanned.SPAN_EXCLUSIVE_EXCLUSIVE);
            g++;
        }
    }

    /** The room one tab of a paragraph takes, with the leader Word draws across it (dots, hyphens or a rule). */
    static final class TabGapSpan extends ReplacementSpan {
        private final float width;
        private final String leader;

        TabGapSpan(float width, String leader) {
            this.width = width;
            this.leader = leader;
        }

        @Override
        public int getSize(Paint paint, CharSequence text, int start, int end, Paint.FontMetricsInt fm) {
            return Math.max(0, Math.round(width));
        }

        @Override
        public void draw(Canvas canvas, CharSequence text, int start, int end, float x, int top, int y, int bottom,
                Paint paint) {
            if (leader == null) return;
            String mark = "underscore".equals(leader) ? "_" : "hyphen".equals(leader) ? "-" : ".";
            float markWidth = paint.measureText(mark);
            if (markWidth <= 0f) return;
            int count = (int) (width / markWidth);
            for (int i = 0; i < count; i++) canvas.drawText(mark, x + i * markWidth, y, paint);
        }
    }

    /** Adds the formatting of one run of a paragraph to the text. Offsets are shifted by the list marker, if any. */
    /** Adds one run's spans. paraPt is the paragraph's own size in points, the size the run's size is relative to. */
    static void addRunSpans(Host host, SpannableString s, int off, DocxReader.Span run, float paraPt) {
        int from = off + run.start;
        int to = Math.min(s.length(), off + run.end);
        if (from < off || from >= to) return;
        Map<String, String> f = run.format;
        int flags = Spanned.SPAN_EXCLUSIVE_EXCLUSIVE;
        if (System.getProperty("eq.probe") != null && run.math == null) {
            CharSequence piece = s.subSequence(from, Math.min(to, from + 30));
            String t = piece.toString();
            if (t.contains("\u2211") || t.contains("\u222b") || t.contains("lim") || t.contains("\u221a"))
                System.out.println("EQNOSPAN | '" + t.replace('\n', ' ') + "' | span " + run.start + ".." + run.end);
        }
        if (run.math != null) {
            // The formula engine's adapter: the equation takes the place of its own characters, and the line it sits
            // on is raised to the formula's height, which is what makes a display equation a block of its own.
            Integer runColour = host.colour(f.get(WordFormat.COLOR));
            // A display equation's paragraph usually sets no colour of its own; the colour is on the equation's own
            // runs. The span is built here, from the tree it will draw, so that is where the colour has to be read.
            if (runColour == null && com.hyv.excelviewer.math.Omml.ink(run.math) != 0)
                runColour = com.hyv.excelviewer.math.Omml.ink(run.math);
            MathSpan maths = MathSpan.of(run.math, host.pt(Float.toString(paraPt), 10f),
                    runColour == null ? 0 : runColour);
            if (System.getProperty("eq.probe") != null)
                System.out.println("EQSPANRANGE | " + from + ".." + to + " of " + s.length() + " | paraPt " + paraPt
                        + " | tree " + (run.math == null ? "-" : run.math.kind.toString())
                        + " | span '" + s.subSequence(from, Math.min(to, from + 20)) + "' | maths "
                        + (maths == null ? "null" : "ok"));
            if (maths != null) s.setSpan(maths, from, to, Spanned.SPAN_EXCLUSIVE_EXCLUSIVE);
        }
        Integer colour = host.colour(f.get(WordFormat.COLOR));
        if (colour != null) s.setSpan(new ForegroundColorSpan(colour), from, to, flags);
        Integer mark = host.colour(f.get(WordFormat.HIGHLIGHT));
        if (mark == null) mark = host.colour(f.get(WordFormat.RUN_SHADE));
        if (mark != null) s.setSpan(new BackgroundColorSpan(mark), from, to, flags);
        // Automatic text colour on a highlight or run shading is light or dark to read against it.
        if (colour == null && mark != null) s.setSpan(new ForegroundColorSpan(WordPaper.textOn(mark)), from, to, flags);
        boolean bold = WordFormat.flag(f, WordFormat.BOLD);
        boolean italic = WordFormat.flag(f, WordFormat.ITALIC);
        int st = bold && italic ? Typeface.BOLD_ITALIC : bold ? Typeface.BOLD : italic ? Typeface.ITALIC : Typeface.NORMAL;
        s.setSpan(new StyleSpan(st), from, to, flags);
        // The underline the file asks for, not Android's one line: the reading view paints the style itself.
        String u = f.get(WordFormat.UNDERLINE);
        if (u != null && !"none".equals(u)) {
            Integer uc = host.colour(f.get(WordFormat.U_COLOR));
            s.setSpan(new WordUnderline(WordUnderline.of(u), uc), from, to, flags);
        }
        if (WordFormat.flag(f, WordFormat.STRIKE)) s.setSpan(new StrikethroughSpan(), from, to, flags);
        // The character properties Word measures with, which Android leaves to the app: letter spacing, a run raised or
        // lowered at its own size, and the character scale (66% or 150% of the run's width).
        String spacing = f.get(WordFormat.SPACING);
        if (spacing != null) {
            try {
                int tw = Integer.parseInt(spacing);
                if (tw != 0) {
                    s.setSpan(new WordRunSpans.LetterSpacing(host.dp(Math.round(Math.abs(tw) / 20f * host.zoom()))
                            * (tw < 0 ? -1 : 1)), from, to, flags);
                }
            } catch (NumberFormatException ignored) {
                // A spacing the file writes badly leaves the run as it is.
            }
        }
        String pos = f.get(WordFormat.POSITION);
        if (pos != null) {
            try {
                int half = Integer.parseInt(pos);
                if (half != 0) {
                    s.setSpan(new WordRunSpans.Baseline(host.dp(Math.round(Math.abs(half) / 2f * host.zoom()))
                            * (half < 0 ? -1 : 1)), from, to, flags);
                }
            } catch (NumberFormatException ignored) {
                // A position the file writes badly leaves the run on its line.
            }
        }
        if (WordFormat.flag(f, WordFormat.SMALL_CAPS)) {
            // Small capitals: the letters in capitals at four fifths of the run's size, set on the same line.
            s.setSpan(new RelativeSizeSpan(0.8f), from, to, flags);
        }
        String scale = f.get(WordFormat.CHAR_SCALE);
        if (scale != null) {
            try {
                int pct = Integer.parseInt(scale);
                if (pct > 0 && pct != 100) s.setSpan(new ScaleXSpan(pct / 100f), from, to, flags);
            } catch (NumberFormatException ignored) {
                // A scale the file writes badly leaves the run at its own width.
            }
        }
        String vert = f.get(WordFormat.VERT);
        if ("superscript".equals(vert)) s.setSpan(new SuperscriptSpan(), from, to, flags);
        else if ("subscript".equals(vert)) s.setSpan(new SubscriptSpan(), from, to, flags);
        int sz = WordFormat.twips(f, WordFormat.SIZE, 8, 144, 0);
        if (sz > 0 && paraPt > 0) s.setSpan(new RelativeSizeSpan((sz / 2f) / paraPt), from, to, flags);
        String font = f.get(WordFormat.FONT);
        if ("mono".equals(font)) {
            s.setSpan(new FaceSpan(MONO), from, to, flags);
        } else if ("serif".equals(font)) {
            s.setSpan(new FaceSpan(SERIF), from, to, flags);
        } else if ("sans".equals(font)) {
            s.setSpan(new FaceSpan(SANS), from, to, flags);
        }
    }
}
