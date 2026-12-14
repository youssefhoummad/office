# OMML equations: state and diagnosis (survives context resets)

## The engine (done, shared)
- `src/com/hyv/excelviewer/math/Omml.java` - OMML tree. `Omml.math(Element oMath)` returns `Omml.Node`.
  Kinds: RUN, FRAC, SUP, SUB, SUBSUP, PRESUP, RAD, NARY, DELIM, MATRIX, EQARR, ACC, BAR, GROUPCHR, BOX, LIMLOW, FUNC, GROUP.
  A RUN keeps `text`, `sizePt`, `colour`, `bold`, `italic`; italic defaults true unless `m:nor` / `m:sty p`.
- `src/com/hyv/excelviewer/math/OmmlPaint.java` - 2D layout and painter. `OmmlPaint.layout(Node, sizePx, Paint)` returns
  `OmmlPaint.Placed` with `width/ascent/descent` and `draw(Canvas, x, baseline, Paint, colour)`.
  Fractions (bar on the maths axis), scripts, pre-scripts, radicals (sign drawn at its ink width, bar from the tip),
  n-ary with limits above/below or beside, delimiters that grow, matrices, equation arrays, accents, bars, group
  characters, boxes, lower limits, functions. Groups line up their children's axes.
- Harness test `OmmlPaintTest` draws all 24 equations of his docx standalone to `/downloads/eq/math-NN.png`.

## The word view's paint path (verified)
- `WordPageCanvas.onDraw` line ~392 calls `t.layout.draw(canvas)`; `Text` holds an `android.text.Layout`.
  So the page IS a StaticLayout of a SpannableString, and a `ReplacementSpan` is the right instrument.
- `WordPageText.build(...)` builds `SpannableString s = new SpannableString(marker + shown)` (line ~262) and applies
  `b.spans` through `addRunSpans(host, s, off, run, sizePt)` (line ~265, method at ~379).
- `addRunSpans` now also applies `MathSpan.of(run.math, host.pt(...))` for a span carrying a tree.

## The docx reader (done, additive)
- `DocxReader.Span` has `public final Omml.Node math` (null for a run of words), 4-arg constructor.
- `DocxReader.collect(...)` has `case "oMath"`: appends the flat words via `flatMath(tree)` and adds
  `new Span(from, to, new HashMap<>(), tree)`; `case "oMathPara"` recurses with `collect(e, acc)`.
- Paragraph build: `Acc acc = new Acc(); collect(p, acc);` at line ~2378.

## The fault (open)
- Probe in `MathSpan` (`-Deq.probe=1` prints on getSize and draw) printed **zero** lines on a page render of his file:
  the MathSpan is never measured and never drawn, so it never reaches the Spannable.
- The words still draw, in the runs' own colour and size, so `b.spans` carries run formats but not the math spans.
- Suspect: the paragraph is **split into parts** before the Block is built (`Block part = new Block(text.substring(start,end), ...)`
  at line ~237 and ~264), which re-bases or drops spans; a span added to the whole paragraph's text would be lost.
  Next: read lines 180-270 of DocxReader, find the Block constructor's span list and the split path.

## Rules that must hold
- Flat text stays the paragraph's text (search, copy, editor).
- Unknown node kinds degrade to their text, never blank.
- Display equation = own block at its own height; inline equation raises its line (the span's fm ascent/descent does this).
- Do not regress: 0258 zoom (portrait 4140/4140, landscape 12490/12490, room and padding 356, 22px gap).
- A plain open-and-save must write the equations back as OMML (the writer patches the XML it read).
- Send messages with `--json` and check for `agent_message_id`: a send without it printed nothing and was lost at 17:58.

## Build and test
- Build: `cd /downloads/xlsproj2/excel-viewer-v65 && ANDROID_HOME=/home/sandbox/android-sdk JDK=/home/sandbox/jdk-17.0.21.1+2 KS=/tmp/debug-ks.jks ANDROID_KEYSTORE_PASSWORD=android ANDROID_KEY_PASSWORD=android ANDROID_KEY_ALIAS=debug bash build.sh`
- Pages: harness `com.hyv.excelviewer.EquationRenderTest` (writes `/downloads/eq/app-docx-page-N.png`, `/downloads/eq/app-pptx-slide-N.png`).
- Gate: `harness.CorpusGateTest` (105 files) + `harness.ScreenRouteGateTest`.
- Harness env: `JAVA_HOME=/home/sandbox/jdk-17.0.21.1+2 ANDROID_JAR=/home/sandbox/android-sdk/platforms/android-35/android.jar HARNESS_APP_RESOURCES=1 APP_RES_APK=<apk> APP_DIR=/tmp/appresNNN LANG=C.UTF-8 JAVA_TOOL_OPTIONS="-Dfile.encoding=UTF-8"`, gradle at `/home/sandbox/gradle-8.7/bin/gradle --offline`.

## Next steps, in the order the parent set (18:07)

### 1. Clipping (block height)
Traced: `MainActivity` pagination pass at ~10601-10618 re-measures each block view at the page's text width
(EXACTLY width, UNSPECIFIED height) and takes `v.getMeasuredHeight()` into `heights[i]` for `WordPaginate`;
`WordPageCanvas` line ~195 builds `new Text(lay, y + bPx, leftPx, textWidthPx, bPx, aPx, hPx)` and clips to `hPx`
(line ~390). The formula raises the line inside the `Layout`, but the block view's measured height is the flat text's,
so the box is short and the clip cuts EQ01's radical top, EQ07's brackets and EQ09's second line.
Decided fix (parent's call): the block view's measured height = max(flat measure, the layout's own height) when the
paragraph carries math. Do NOT teach WordPaginate about formulas. Then check his 34 page file: page count and the last
line of every page inside its box.
Where to look: the views in `addWordPages(List<View> blocks, ...)` (called at ~4358 `wordViews = blocks`); find the
class those views are and its onMeasure.

### 2. EQ04 and EQ05 still flat
Neighbours draw; the probe counted 30 measures for 20 equations. Both are m:oMathPara with an nary. Check whether those
paragraphs go through the merge path (`DocxReader` ~2465, patched to carry s.math) rather than the slice, and print
`b.spans` with their `math` field for the paragraph that carries the sum.

### 3. EQ03 stray marks
The radical draws its degree at x=0 while the sign's ink starts later, so the degree lands left of the root. Fix the
degree x in `OmmlPaint.rad` (use the sign's ink width, as the radicand does).

### 4. Then
Build, photograph all 24 in the page (`EquationRenderTest`), then the deck adapter (mc:Choice a14:m through the same
engine, mc:Fallback text when the choice cannot be read), then the save round trip, then the APK + source + photographs.

## Correction to step 1 (found 18:07)
The block view is `ReadText`, which `extends TextView` (ReadText.java line 24) and is wrapped in a plain `LinearLayout box`
(`MainActivity` ~4292-4301: `LinearLayout box = wordBox(); views.add(box); ReadText pv = wordParagraph(text, f); box.addView(pv)`).
Because ReadText is a TextView, its measured height already comes from its own `Layout`, which now includes the raised
line, so "max(flat, layout)" in the block view is probably NOT the fix and would change nothing.
The clip is therefore elsewhere. Two candidates, both cheap to check:
 (a) `WordPageCanvas` clips each `Text` to `hPx` (line ~390), and `hPx` came from the paginator's height for that block,
     measured in the pass at ~10601-10618 from the *box* view. If the box was measured before the paragraph's Layout
     existed (or with a stale cache), `hPx` is the flat height and the clip is the symptom.
 (b) The clip cuts the TOP of EQ07's brackets, which is what a baseline placed above the box does; check whether the
     page places the block by its top and the Layout draws the first line's ascent above it.
Next: print, in the pagination pass, `v.getMeasuredHeight()` and the inner ReadText's `getLayout().getHeight()` for the
paragraph carrying EQ07, and compare with the `hPx` the page later clips to. That single print decides (a) or (b).

## Clipping: the cause is the painter's own ascent (proved 18:09)
- Probe in `WordPageCanvas.onDraw` printing `t.height` against `t.layout.getHeight()`: **zero lines**, so the box height
  always equals the layout height. The clip was never the cause, and `MathSpan`'s line-box padding (0.14/0.08 of the
  size) did not change the picture either.
- Therefore the ink is drawn ABOVE the ascent the painter reports. The constructs that do it are the ones painted as a
  glyph at a bigger size or at an offset: DELIM (brackets drawn at glyphSize with an offset), RAD (the radical sign at
  signSize), ACC, GROUPCHR, BAR. Their ink reaches `offset - 0.75*glyphSize` above the baseline while `ascent` is only
  the body's.
- Fix to make in `OmmlPaint`, per construct: after placing a glyph, set
  `ascent = max(ascent, -(offset - 0.78f * glyphSize))` and `descent = max(descent, offset + 0.25f * glyphSize)`
  (in DELIM both glyph parts, in RAD the sign, in ACC/GROUPCHR/BAR the mark). Then the reported box contains the ink and
  the page cannot cut it.
- Check after the fix: EQ01 radical top, EQ07 brackets complete top and bottom, EQ09 second line, and the page count
  plus last line of every page of his 34 page file.

## Still open
- EQ04 and EQ05 flat (sum and integral): print `b.spans` with the `math` field for the paragraph carrying the sum.
- EQ03: the radical's degree x should follow the sign's ink.
- Then the deck adapter (mc:Choice a14:m, mc:Fallback text), the save round trip, and the APK + source + photographs.

## After the glyph-ink rule (18:10)
- EQ03 fixed: the degrees now sit clear of the radical signs, no stray marks (the degree x is the degree's own width
  plus a hair, and the sign starts after it).
- EQ01 and EQ07 are still cut at the TOP, and the cut lines up with the label paragraph above, not with a clip of the
  formula's own box. So the block is placed by its top and the formula's ascent begins above that top: the page needs to
  place the block by the baseline the layout reports, or the block's height must start at the formula's ascent.
  Where: WordPageCanvas places each Text at `y + bPx` (line ~195) and clips to `t.top` (line ~390); the sheet's block
  tops come from `wordTopOf(v)` in the pagination pass (~10601-10618). The fix is to make the block's top account for
  the first line's ascent when the paragraph carries math, not to pad the span further (padding the span only moves the
  baseline inside the same box).

## Handover: the next edit (18:11)
Requirement, from the parent and from the picture: the top of a math block must start at the formula's ascent above the
baseline the layout reports, so nothing above it is cut and the paragraph above is not overdrawn.
Check against: EQ01's radical top, EQ07's brackets top and bottom, EQ09's brace and its second line, EQ08's delimiters
(which currently draw as partial glyphs with their tops and bottoms missing - a bracket drawn at a taller textSize is
still a bracket glyph, so a missing top/bottom there means the same placement/clip fault, not a stretched glyph).
Places: `WordPageCanvas` builds `new Text(lay, y + bPx, leftPx, textWidthPx, bPx, aPx, hPx)` (line ~195) and clips to
`t.top .. t.top + clipH` (line ~390); block tops come from `wordTopOf(v)` in the pagination pass (~10601-10618).
Then: EQ04 and EQ05 flat (print `b.spans` with the `math` field for the paragraph carrying the sum), then build and
photograph all 24 (`EquationRenderTest` writes `/downloads/eq/app-docx-page-N.png`), then the deck adapter
(mc:Choice a14:m through the same engine, mc:Fallback text when the choice cannot be read), then the save round trip,
then APK + source + photographs in one message.
Tree state at handover: compiles, builds, formulas draw for the equations that keep their span, EQ03 correct, clipping
understood, no APK sent, 0258 is the user's build.

## 19:17 state (engine geometry)
- DELIM fixed: delimiter ink is scaled only as far as the content box needs and placed with its ink top on the box top
  (delimSize/delimGlyph in OmmlPaint). EQ08's paren round the fraction is now right; EQ07's bracket tops are whole.
- Probed the grid (EQGRID line under -Deq.probe=1): MATRIX rows 2 cols 2 boxAsc 105.79 (row h 49.22 each), EQARR rows 2
  boxAsc 105.79. So the grid box already is the sum of the rows.
- Open: the bracket in the page still covers one row only, and the EQARR paints nothing after its brace, although both
  report two rows and a two-row box. Next: print the DELIM's own ascent and its kid kinds, and the EQARR cell kinds in
  the same probe, then act.
- Probe lines live in MainActivity (EQPROBE block), WordPageCanvas (clip/grow), MathSpan (EQSPAN), OmmlPaint (EQGRID).
  The WordPageCanvas clip "grow" experiment is still in the tree and changes nothing; remove it when the real fix lands.

## 19:24 state
- Fixed and photographed: the sum (EQ04) and the integral (EQ05) now draw. Durable fix in WordPageText.build: a
  paragraph carrying a math span is drawn from the reader's b.text, not the pagination's copy, so the two texts agree
  by construction and an attribute-borne character (m:chr on a nary) cannot split them again.
- Whole now: EQ01-06, EQ08, EQ11, EQ12, EQ14, EQ15, EQ16, EQ18, SZ01, IN02.
- Open, in order: EQ09 (a math paragraph split by a page break: wordPartView builds whole.substring(from,to) with the
  whole block's spans, so a piece's offsets are wrong; a math block must be atomic in the pagination split), EQ07
  (matrix rows against the bracket at 16pt), TB01 (table cell path applies no span), EQ10 (accents off their letters),
  EQ13 (groupChr not drawn), EQ17 (crowding, n! on the limit line), SZ02 (red/bold unverified).

## 19:33 handover
Done and photographed: grid row baselines (EQ07, EQ09 whole), accent centring (EQ10), brace as two curves
(depth 0.22, 0.06 past content) (EQ13), nary/preScripts spacing (EQ17), plus the durable text fix (EQ04, EQ05).
Left:
1. TB01: reader emits spans on the cell blocks it builds, offsets into the cell's own text. Cell text is built around
   DocxReader 2601 (joined cell text through take()); give it the same Accumulator treatment collect() uses so the
   offsets are cell-local. The cell builder is MainActivity 4298 wordParagraph(text, f); WordPageText.build already
   applies MathSpan for any Block carrying a math span and uses the block's text, so nothing else should be needed.
2. SZ02 crop from page 3 to settle red/bold.
3. Page 3 read, then pages 2 and 3 with the list.

## 19:37 handover (two items open)
- SZ02: colour still not applied. Two attempts failed (span colour carried into MathSpan; oMath span inheriting the
  enclosing run's format). NEXT: dump the document XML around the second SZ formula and read where the colour sits
  (pPr/rPr on the paragraph mark, or m:rPr inside the math runs) before touching the format map again.
- TB01: table cells are plain strings; the table model has no span list. Plan: per-cell span list on the model,
  cellParts fills it with one Acc per cell as collect() does, cell Block at MainActivity 4298 carries it so
  WordPageText.build applies MathSpan. Build, then crop the cell.
- 0259 APK (versionCode 259) built with the same debug key and delivered with pages 2 and 3.

## 19:38 axis change
- GROUP now aligns children on the maths axis; a part with no axis of its own is taken at 0.25 em. This is what made
  the fraction after a sum draw a line lower (read as a wrapped display equation).
- Open, in his order: (1) radical bar covers the radicand and the degree sits in the hook (EQ01, EQ03);
  (2) integral sign stretched to the integrand with its limits clear (EQ05); (3) sum's limits clear of the sign and of
  the i (EQ04); then TB01's per-cell span list, then SZ02 from the XML dump.
- His addition (18:38): the radical's bar must begin exactly where the hook's stroke ends, level, and run to the
  radicand's far edge with no gap. Do that with the bar/degree work in rad().

## 19:19 radical + nary
- rad(): bar now starts at the hook's ink end (hair before it, no gap), level at the ink top, reaching the radicand's
  far edge; the degree's baseline is taken from that same bar line. Verified on EQ01 and EQ03 crops.
- nary(): opSize = max(1.7*size, sub.h + sup.h + 0.55*size); ascent = sup.h + 0.14*size + 0.75*opSize;
  descent = sub.h + 0.14*size + 0.2*opSize. Built; EQ04/EQ05 not yet inspected.
- Then: TB01 per-cell spans, SZ02 from the XML dump.

## 19:21 build 0260
- rad(): barY now taken from the hook's ink top (-signBox[0]) instead of -ascent, so the bar joins the hook.
- 0260 built (versionCode 260) and delivered with page 1.
- EQ05 still: limits jammed against the sign, and the "=" plus the radical fraction drop below the integral instead
  of staying on the display line. The axis alignment in GROUP is not reaching that case; look at how the nary's axis
  is set (it reports none, so it is taken at 0.25 em while the fraction's axis may be larger).
- Then TB01 per-cell spans, SZ02 from the XML dump.

## 19:23 row builder
- GROUP: a child with no axis sits on the line's baseline (bs = 0); a child with an axis is shifted so its axis meets
  the group's axis. This fixed the "=" + fraction dropping a line after a sum (EQ04 now one line).
- nary(): limits cleared from the sign's own ink (inkOf at opSize) with 0.18 body air. EQ04 good; EQ05's limits still
  touch the integral's shoulder at the top left.
- Open: EQ05 limits clearance; TB01 per-cell spans; SZ02 colour from the XML dump.

## 19:26 m:limLoc
- Omml parsed limLoc only as `m:val`; when the parser hands back the unprefixed `val` the integral fell into the
  undOvr branch and stacked its limits over the sign. Both spellings are read now.
- nary() subSup branch: sign sized to the body (1.7 em floor), limits to the right of the sign with a gap, the
  superscript at the sign's head and the subscript at its heel, each 0.22 em off the sign's own ink.
- EQ05 whole: ∫ with ∞ upper right, 0 lower right, body and = sqrt(pi)/2 on one line. EQ04 unchanged.

## 19:31 radical join (0263)
- Cause of the gap he zoomed into: bar was placed on the font's ascent for U+221A, ~0.2 em above where the stroke's
  ink ends. New inkBounds() measures the glyph itself (getTextBounds), not the font metrics.
- rad(): sign scaled so the upstroke reaches the bar's line: signSize = sizePx * ((body.ascent + 0.1em) / hookInkAsc).
  barY = glyph ink top; barFrom = degW + (ink.right - max(2px, 0.14em)) so the bar starts inside the hook's ink.
- EQ01 pixels: bar rows 358-359, upstroke tip rows 357-360 same columns, radicand ink row 363. No blank row.
- nary(): m:limLoc read as both m:val and val; subSup puts limits beside the sign (EQ05 whole), undOvr stacks (EQ04).
- 0263 built, manifest read back. Remaining: TB01 per-cell spans, SZ02 colour (needs the XML dump first).

## 19:40 subSup limits at the sign (0264)
- limLoc=subSup: limits start 0.08 em right of the sign's ink; sup foot just above the axis (axisY = -0.26 em),
  sub head just below; integrand at limX + max(lim widths) + 0.12 em. No more centring in the gap.
- Open question for him: limits at the axis (now) vs at the sign's head/heel; one constant either way.

## 19:54 radical at small sizes (0269) - OPEN
- He saw SZ01 (24pt) with a broken upstroke and SZ02 right; on the app render the SMALL one (SZ02, 11pt) is the
  broken one: hook short, bar floating above it. So the join still fails at small sizes.
- rad() now measures the hook from its outline (Paint.getTextPath + Path.computeBounds, float precision, cached by
  glyph+size): signSize = sizePx * ((body.ascent + gap) / hookInkAsc), barY = -inkAsc + 0.5.., barFrom = tipX -
  0.1em. That did not close it at 11pt.
- Next: measure the drawn glyph's actual tip in the page bitmap (page 3, top formula) and compare with what
  hookInk reports at that size; the suspicion is the drawn glyph is a different size or face from the measured one
  (Placed.draw ORs the paint's style into the typeface now), so measure the sign as it is drawn.
- SZ02 colour: colour and bold are on each m:r (proved by probe: read trees ink ffc00000 bold true), the page draws
  a tree with neither, so the loss is between reading and the page model. Next: dump the round-tripped document.xml.

## 19:56 small-size hook (0270) - still open, with the pixel map
- Reverted the face OR in Placed.draw (Typeface.create(wasFace, style())) and made hookInk measure upright, so the
  sign is measured and drawn in one face. The small formula's join is unchanged, so the face was not the cause.
- Page 3, top (small, 11pt) formula, pixel map rows 392-411, cols 128-161:
  - hook upstroke reaches its top at rows 393-394, cols 148-149;
  - the drawn bar is row 399, cols 139-144 (six pixels, left of and six rows BELOW the tip);
  - the radicand's ink starts about col 150, rows 395+; the fraction bar is row 411.
  So at this size the bar is not merely high or short of the tip: it is drawn below the tip and to its left, which
  means barFrom/barY are not what rad() computed from the outline. Next step is to print signSize, sign[0..3],
  barY and barFrom for this equation from rad() itself and compare with those pixels - the suspicion is that the
  glyph drawn is not at signSize (a clamped or re-laid size), or that the bar is being drawn by a different Placed.
- SZ02 colour still open: colour and bold are read (probe: ink ffc00000, bold true) and the drawn tree has neither.

## 20:01 pptx scope (new, from the user via main)
- The engine is wired to the docx path only: Omml/OmmlPaint are used by DocxReader, WordPageText and MathSpan.
  src/com/hyv/excelviewer/pptx/ (PptxReader, PptxWriter, SlideView, SvgPicture, ShapeResize) has no a14 or math
  handling at all, so a deck's equations are not read as equations today.
- Work to add, same engine, deck adapter only:
  1. PptxReader: inside each a:p, read a14:m (whose m:oMath child is the same OMML the docx carries) into an
     Omml tree, keep the flat characters in the paragraph text, and record the tree on the paragraph as the docx
     reader records Span.math.
  2. The slide's text layout: put a MathSpan on the run range, exactly as WordPageText.addRunSpans does, with the
     run's colour (Omml.ink(tree) when the run sets none).
  3. Nothing in the engine changes; if a deck needs a construct the engine lacks, that is an engine fix, not a
     second implementation.
- Acceptance: his equations_compatibility_test.pptx (3 slides, 18 display equations) renders as formulas, checked
  as pixels from the app's slide render.

## 20:01 small hook: what the numbers say
- rad() probe for the two SZ radicals: size 14.72 -> signSize 21.28, inkAsc 15.13, tipX 12.23, barY -14.63,
  barFrom 10.73 (1.5 px inside the tip); size 14.72 -> signSize 25.40, inkAsc 18.05, tipX 14.59, barY -17.55,
  barFrom 13.09. Both self-consistent, so the layout's bar really does cross its own tip.
- Yet the page bitmap shows the small formula's bar about six rows below and six columns left of the hook's top.
  So either the glyph is drawn at another size than signSize, or what I read in the bitmap is the glyph's own short
  bar and the OMML bar is elsewhere. Next diagnostic: draw one radical alone at a known size into a bitmap from the
  test and compare with rad()'s numbers for it.

## 20:04 pptx equations render (0271)
- PptxReader: Run.math carries the equation; the a:p walk now reads a14:m (m:oMathPara > m:oMath, or m:oMath
  directly) through Omml.math, keeps Omml.flat(tree) as the run's characters, and takes the placeholder's size and
  colour. mc:AlternateContent is now opened by expand(): its mc:Choice branch is the modern one and every equation
  shape in his deck sits inside one, which is why the deck showed empty boxes before.
- SlideView.layout: a run with a tree gets MathSpan.of(tree, size*scale, run colour or Omml.ink(tree)), the same
  adapter the Word page uses. MathSpan is public now for the deck package.
- Renders: app-pptx-slide-1..3.png, all 18 equations drawn by the shared engine.
- Known defect on the deck: EQ10's accents (hat, bar, arrow) are drawn to the left of their base instead of above
  it. The docx path draws them correctly, so it is in the deck adapter or a size effect; next.

## 20:20 Arabic: run join (the ع break) and flipped shapes (0275)
- The ع break was a run split, not a shaper fault. سكراتش.pptx slide 2 writes "قصص تفاعلية" as two runs,
  "قصص تفاع " and "لية", and each fragment was shaped on its own, so the ع came out in its non-joining form and a
  gap opened before "لية". PptxReader.mergeRuns joins neighbouring runs whose look (font, size, colour, bold,
  italic, underline) is the same before the paragraph is laid out. Probe after the change: one run,
  "[قصص تفاعلية]". -Deq.nomerge=1 switches the join off in a harness render so the defect can be shown beside the
  fix (z-ar-before-0275.png / z-ar-after-0275.png).
- The flip was applied in the wrong layer. A flipped group (a:xfrm flipV/flipH on p:grpSp) mirrors the space its
  children are placed in; PowerPoint turns the geometry over and keeps the words upright. readShape now carries the
  group's flip down as a negative scale plus a mirrored offset, and the child's own flip is XORed with the group's,
  so a box with its own flipV inside a flipV group is drawn unmirrored. SlideView keeps the counter-flip that keeps
  glyphs upright.
- 0273 also grew spAutoFit boxes to hold their words (a:spAutoFit). The deck's title is one 28pt run in a 0.57in
  box; it wraps to two lines and the second line ("النوافل") was being clipped away, which also shrank the yellow
  panel around it.
- Checked against a reference render (soffice -> pdf -> png) of the same deck: title two lines with the red rule
  between them, the three label groups upright with the words above and the arrow below, bottom labels with the
  arrow above. A synthetic deck (synth-flip-rot.pptx) with flipH, flipV, a flipV group, a flipH group, rot=90,
  rot=270 and a short spAutoFit box matches the same reference shape for shape.
- Open on the deck path: EQ10 accents (hat/bar/arrow) still draw above-left of their base on slide 2; bullets in
  سكراتش.pptx slide 3 are symbol-font glyphs this phone has no face for and show as empty boxes.

## 20:27 app-wide items from the same session (0275-0280)
- 0275: Arabic flip (group flip carried as a negative scale in readShape, child flip XORed with the group's) and the
  run join (mergeRuns) described above; also spAutoFit growth.
- 0277: accent marks are never wider than the base they sit on (OmmlPaint.accent shrinks the mark to the base width
  before centring it). EQ10 on the deck still shows its marks on their own line above and left of the bases, and the
  accent box's own draw() never paints mark/markSize/markX, so what shows is not coming from the accent layout.
  Open.
- 0279: a private-use character (Wingdings bullets, U+F0DF in سكراتش.pptx slide 4) that this phone's face cannot
  draw becomes a plain bullet U+2022 in the run's own colour and size, and the run's face is dropped. General rule,
  not a font list: symbolSafe() checks Paint.hasGlyph per private-use character. The file's own render shows an
  empty box too, so the original glyph cannot be checked on this machine.
- 0280: back cancels the search panel. DeckPager fling lives in 0278: an OverScroller started from
  GestureDetector.onFling (which nobody consumed before), clamped to the content range, driven from computeScroll,
  aborted on ACTION_DOWN; harness test DeckBackAndScrollTest.aThrowCarriesTheDeckAndSlowsToRest prints the throw
  travelling 0 -> 64 -> 582 -> 848 -> 899 on his 5-slide deck.
- Search/back: closeSearch() is now the one close path; onBackPressed checks the panel before every other branch;
  toggleSearch closes a showing panel even with no file open (it used to return early, which is how the panel got
  stuck over the start screen). Harness: DeckBackAndScrollTest.backCancelsTheSearchAndStaysOnTheDeck.

## 20:30 EQ10 accents: the mark was measured from the wrong baseline (0282)
- The accent's mark is painted through the box's glyph path (accent() passes mark/markSize/markX as
  glyph/glyphSize/glyphX), so it was always drawn - just a line too high. The body is drawn 0.35em above the accent
  box's own baseline (bs = {sizePx * 0.35f}), and markBaseline was measured from the box's baseline instead of the
  body's: -body.ascent + 0.02*size. That put every mark exactly 0.35em above its letter.
- Fix: markBaseline = sizePx * 0.35f - body.ascent - markInk[1] - sizePx * 0.04f. One line, engine only, so the
  deck and the Word page both move together. Verified on both paths: hat over x, bar over y, arrow over v, on the
  letter, no second line (z-deck-eq10-0282.png, z-docx-eq10-0282.png).
- Earlier this run I tried -body.ascent - markInk[1] and it did not move the mark: that attempt is reverted, and the
  0.35em body offset is the whole story.

## 20:33 EQ10 not fixed: measured gaps, and what the numbers miss
- Measured off my own deck render (0283, everySlide, EQ10 box): mark ink bottom / base ink top / gap / base height,
  per accent: 589 / 623 / 33px / 19px (hat over x), 594 / 612 / 17px / 27px (bar over y), 601 / 623 / 21px / 19px
  (arrow over v). The reference has the mark touching its base, so every one of these is still wrong.
- Tried two baselines: (a) -body.ascent - markInk[1], (b) sizePx*0.35 + inkTop(body) - markInk[1] - 1px, where
  inkTop reads the base run's own glyph ink. Neither moved the mark measurably, which means the drawn mark is not
  being placed by the accent box's glyphBaseline the way the layout numbers imply. Both attempts are reverted; the
  tree holds the 0282 line.
- Next: instrument the draw, not the layout - print x, baseline, glyphBaseline, glyphSize and the measured ink of
  both glyphs at draw time for the three accents, and compare with the pixels. The OMML is m:acc (chr U+0302) over
  a run "x", m:bar for y and m:acc (U+20D7) over "v", so all three go through accent(); the bar may go through
  bar() instead and should be measured separately.

## 20:35 EQ10: the draw-time numbers (the layout is not what moves the ink)
- Draw probe on the deck (0283+recursive inkTop): accent '^' drawn with textSize 28.8 at baseline y 31.73, the accent
  box's own baseline 61.0, glyphBaseline -29.27; the base sits at baseline 73.6 with ascent 33.4 and NO glyph of its
  own (a group wraps the run), so the base's ink top had to be found by walking into the group. '→' the same shape:
  size 17.5, y 34.49, glyphBaseline -26.51.
- Two layout changes were tried and neither moved the rendered mark: (a) baseline from the base box's ascent,
  (b) baseline from the base's own glyph ink, found recursively. The rendered gaps measured identical in all three
  builds, and the crop still shows the marks a clear gap above the letters.
- So the mark's y is not being set by what accent() computes, or the harness render is not picking the change up.
  Next run must settle which: print the y at draw time in the SAME build that renders, and confirm the crop moves
  when that number changes. Until then EQ10 stays open and the tree keeps the 0282 line (both experiments reverted,
  draw probe removed).

## 20:37 pipeline settled: the render is honest, and the mark moves 1:1
- Absurd test: markBaseline = +200 in accent(). The hat and the arrow left the box entirely; the bar over y stayed,
  because m:bar goes through bar(), not accent(). So the crop does come from the build, and accent() is the code that
  draws the two marks.
- Calibration: markBaseline +10 moved the hat's gap from 33px to 23px and the arrow's from 21px to 11px, exactly
  10px, so one equation px is one render px and the offset is linear.
- The ink-based baseline (inkTop walking into the group for the base's glyph ink) measured the same 33/17/21 as the
  plain -body.ascent line, so the base's ink top is coming back as its ascent: the run inside the group still reports
  no glyph to that walk.
- Remaining gap to close: 32px for the hat, 20px for the arrow, 16px for the bar (bar() is a separate fix). The
  difference between the two accents (32 vs 20) tracks the mark's own ink measure, so the next step is to print
  inkOf() for '^' and for U+20D7 at the size they are drawn and stop subtracting a descent that the drawn ink does
  not have.

## 20:47 General-format numbers: 15 significant digits (0283)
- CellFormat.general rounded to 10 significant digits, so a cell showed 1.570796327 where the reference shows
  1.5707963267949. Now 15, which is what a spreadsheet shows and what the LibreOffice render of his formulas test
  prints (3.14159265358979, 0.785398163397448, 6666.66666666667, 21.6663003632039, 58.6579427875837).
- plainNumber (the value bar and the editor) keeps full precision on purpose: Excel's formula bar does the same.
  An earlier audit line of mine said the cells showed 17 digits; that was editText, not the cell.
- Sweep of the whole workbook through the app's own display text (389 rows, all 16 sheets): 44 rows changed, every
  one only in its trailing digits, none to scientific notation, none to a different value. Math MT35/36/43 and the
  Stats ST rows now match the reference exactly; EXP(1) differs from LibreOffice by one in the last place
  (2.71828182845905 against 2.71828182845904) because LibreOffice truncates and we round half up, as Excel does.
- Harness hooks added for the audit: GridView.scrollToRowForTest/scrollToColForTest and
  MainActivity.showSheetCellForTest; XlsxAuditTest dumps every sheet's display text and renders two rows.

## 20:48 EQ10: measured gaps, band by band (row profile of the render)
- Bands in the deck render for the EQ10 box: hat 579-589, bar 593-594, arrow 598-601, letters 612-641. Gaps to the
  letters' ink top: hat 22px, bar 17px, arrow 10px. My earlier 33/17/21 came from clustering columns, which paired a
  mark with the wrong letter.
- Placing the mark on the base's own ink (0.35em + inkTop(body), no ink descent subtracted) moved the bands to
  hat 583-593, 599-602, letters 609-637: gaps 15 and 6. Better, still not the 1-2 the reference shows, and the two
  marks do not converge, so one constant cannot fix it.
- That means the marks' real drawn descents differ per glyph and getTextBounds does not report them (it gave 7px of
  descent for '^', which draws none, so subtracting it over-corrected by about that much). Next attempt: rasterise
  each mark once at its size and read its ink box from the pixels, then place the baseline so that box's bottom sits
  1px above the base's ink top.
- Tree is back on the 0282 accent line; nothing unverified shipped.

## 20:50 EQ10: outline-based ink measured, still not converged (reverted)
- Third attempt: read both ink boxes from the glyph outlines (Path.getTextPath + computeBounds) instead of
  getTextBounds, and place the mark's outline bottom 1px above the base's outline top. Measured gaps per letter
  column on the deck render: hat over x 15px, bar over y 17px, arrow over v 16px. Before this attempt they were
  22 / 17 / 10, so the hat improved, the bar did not move (it is bar(), a different path) and the arrow got worse.
- Reverted. The tree is back on the 0282 accent line and the build is clean.
- What is left to understand: the accent box's own baseline is what draw() adds glyphBaseline to, and the body is
  drawn at +0.35em from it. Every formula I try assumes those two are consistent with where the ink lands; the
  measurements say they are not by 15-17px, and the error differs per mark. Next step is to log the drawn baseline
  and the resulting ink rows for one accent at one size, and derive the offset from that single case instead of
  composing offsets.

## 20:51 EQ10 fourth measurement: the base's own text ink (kept, not shipped)
- Formula now: baseInk = outline ink ascent of the base's first text at sizePx; markBaseline = 0.35em - baseInk -
  max(1, 0.03em). Measured gaps per letter column on the deck render: hat over x 11px, bar over y 17px, arrow over v
  2px. The three gap sets measured today: 22/17/10 (shipped 0282 line), 15/17/16 (Placed-tree ink), 11/17/2 (this).
- So the arrow is right (2px) and the hat is still about 11px high; the bar has not moved because m:bar goes through
  bar(), a different function, and needs its own fix.
- Kept in the tree because it is better than the 0282 line on two of three and no worse on the bar; 0283 (delivered)
  does not include it. Parked here per main's call; the radical hook, TB01 and SZ02 come first now.

## 20:54 SZ02 small radical, measured against LibreOffice
- Page 3 of his docx, the 11pt equation. App: bar row 316 from x 173 to 221, hook ink rows 317-333 (17px tall), the
  radicand's b is rows 326-333 (8px), fraction rule row 340. LibreOffice at 150dpi: bar row 468 from x 644 to 726,
  hook rows 469-494 (26px), b rows 483-494 (12px), rule row 501.
- So the join is closed (bar row is one row above the hook's tip row in both), the bar ends at the radicand's right
  edge in both, and the hook is 2.1x the x-height in the app against 2.17x in the reference: the hook is not short.
- The difference the crop shows is the hook's weight: the app's radical sign is a heavy stroke where the reference's
  is a light one. The placement measures the sign with an upright normal face (hookInk) while the draw uses the paint
  of the run, which is bold for this equation. Next: check whether the draw uses that bold paint and, if so, draw the
  sign with the same upright normal face it was measured in.

## 20:53 xlsx reader: a cell with <is><t> and no t attribute
- Kept, general and safe: a cell with no type attribute that carries an <is> child is an inline string by the spec,
  and it used to fall through to the number branch and come out empty. Inline strings written with t="inlineStr"
  already read correctly, with a plain <t> or rich runs; nothing else was wrong in the reader.
- Checked the draw path: Placed.draw builds the sign's face from the tree alone (Typeface.create(wasFace, style())),
  and style() is bold/italic from the node. So a sign drawn heavy means the node came out bold, while hookInk
  measures an upright normal face. Next run: print n.bold for the SZ02 radical and compare with the reference, which
  draws the same equation in a regular weight. If the node is wrongly bold, that is a reader bug and it is likely the
  same thing behind the open SZ02 colour item, so fix both there.

## 20:56 Formula engine, build 1 (0284)
- New file src/com/hyv/excelviewer/xlsx/Formula.java: one recursive-descent parser and evaluator. Operators + - * / ^
  % (Excel's ^ is left to right: 2^3^2 = 64), unary minus, parentheses, comparisons = <> < > <= >=, concatenation &,
  references A1/$A$1, ranges A1:B10, cross-sheet Sheet!A1 and 'My sheet'!A1, literals, and SUM IF AVERAGE COUNT COUNTA
  MAX MIN ROUND LEN LEFT RIGHT. TRUE/FALSE are literals, not references.
- Wired at the end of Workbook.parseAll: Formula.evaluateMissing(this). It only fills a formula cell whose type is
  T_EMPTY, so a cell that carries a saved value keeps it; anything unsupported returns #NAME? (or #VALUE!/#DIV/0!/
  #REF!) and is written into the cell, never left blank. Saving is untouched: the writer still patches only edited
  cells, so a computed value never rewrites the file.
- Counts on his test workbook (the one main generated), match column: Math 12 TRUE / 28 #NAME?, Text 5 / 21, Logic
  4 / 10 / 1 #VALUE!, Stats 5 / 10 / 5 #VALUE!, Lookup 0 / 9, Dates 0 / 10. Every TRUE row is a build-1 function; every
  #NAME? row is a function outside the list (SQRT, PI, EXP, PRODUCT, MOD, INT, ABS, POWER, MID, UPPER, CONCATENATE...).
- The six #VALUE! rows are all array constants: =LARGE({3,7,1},1), SMALL, GEOMEAN, HARMEAN, RANK and =TRUE()+0. The
  parser has no {..} syntax yet; next it should answer those with a clear unsupported error, and array constants are
  worth supporting because Excel files use them for exactly these functions.

## 21:05 Formula engine build 2 (0285)
- Added SUMIF, IFERROR, VLOOKUP (exact and approximate, 2D table kept as rows), CONCATENATE, MID, TODAY; the maths set
  SQRT, PI, EXP, ABS, MOD, INT, POWER, PRODUCT, SUMPRODUCT; array constants {1,2,3} and {1,2;3,4}; and LARGE, SMALL,
  RANK, GEOMEAN, HARMEAN so those rows compute instead of erroring. TRUE() and FALSE() are functions as well as
  literals, so =TRUE()+0 is 1.
- Match column on main's workbook: Math 23 TRUE / 17 #NAME?, Text 9 / 17, Logic 6 / 9, Stats 12 / 8, Lookup 2 / 7,
  Dates 0 / 10. 52 of 120 TRUE, no #VALUE! and no blank left. The 68 #NAME? rows are functions outside both lists:
  LOG10, LN, SIN, COS, TAN, DEGREES, RADIANS, FACT, GCD, LCM, TRUNC, CEILING, FLOOR, ROMAN, QUOTIENT, SIGN, SUMSQ,
  UPPER, LOWER, TRIM, SUBSTITUTE, REPT, FIND, SEARCH, EXACT, AND, OR, NOT, ISNUMBER, ISTEXT, ISBLANK, N, INDEX, MATCH,
  OFFSET, INDIRECT, CHOOSE, LOOKUP, DATE, YEAR, MONTH, DAY, TEXT. Dates is the whole sheet: it is DATE/YEAR/MONTH/DAY,
  not TODAY.

## 21:09 Formula engine build 3 (0286): his 755-formula workbook measured
- Added, in the order his own file asked for: the date set (DATE, YEAR, MONTH, DAY, TIME, TEXT with yyyy-mm-dd,
  dd/mm/yyyy, dddd, mmmm, 0.00, 0% and #,##0), COUNTIF with * and ? wildcards, the error set (ERROR.TYPE, ISERROR,
  ISERR, ISNA, ISNUMBER, ISTEXT, ISBLANK, ISLOGICAL, NA), INDEX, MATCH, SUBSTITUTE (with the instance number), UPPER,
  LOWER, TRIM, FIND, SEARCH, REPT, CHAR, AND, OR, NOT, ROWS, COLUMNS, LN, LOG10, SIGN, TRUNC, NOW, RAND, plus whole
  column ranges (E:E) and whole row ranges (1:1).
- Also fixed from the comparison: SUM/AVERAGE/COUNT read a text or boolean argument typed into the formula as a number
  (SUM("5",TRUE) is 6) but skip text inside a range; comparisons round to Excel's 15 significant digits so 0.1+0.2=0.3
  is TRUE; DATE follows Excel's 1900 leap-year bug for dates before 1900-03-01; a non-finite result is #NUM!.
- Measurement method: dumpAllCells writes every formula cell with the value the app shows and the value computed fresh
  (Formula.evalText), and the fresh value is compared with LibreOffice's own recalculation of the same file
  (soffice --convert-to xlsx, read with openpyxl data_only).
- Result: 523 of 755 compute (444 before), 197 #NAME? (311 before), and of the 523, 508 agree with LibreOffice exactly.
  The 15 that differ: six are array semantics (Arrays C2, C3, C6, C7, C8 and Stats C44, where a range inside IF or a
  comparison has to be evaluated element by element), Summary C13/B13/B14 follow from booleans inside a SUM range
  (LibreOffice counts TRUE as 1 there, Excel does not: ours is the Excel answer), B7/C7 are a cascade from Lookup E28,
  DATE(1900,2,29) is Excel's phantom day, and Structure has two left to look at.

## 21:11 Formula engine build 4 (0287): arrays, names, _xlfn
- Array evaluation: a range on either side of an arithmetic operator or a comparison is read cell by cell, and IF over
  a range picks cell by cell. That is what SUM(IF(range="Eng",range)), SUMPRODUCT((C2:C9="Eng")*(D2:D9>60)) and
  MAX(IF(...)) need; Arrays and Stats now agree with the reference completely.
- A one-value function (LEN, ABS, INT, SIGN, SQRT, EXP, LN, LOG10, TRUNC, UPPER, LOWER, TRIM, YEAR, MONTH, DAY, ROUND
  and the IS* tests) applied to a range maps over it, which fixes SUM(LEN(B2:B9)).
- Workbook names resolve to their rectangle, and Excel's _xlfn./_xlws. prefixes are stripped before dispatch, so
  _xlfn.FORMULATEXT is FORMULATEXT. FORMULATEXT returns the cell's formula text.
- Excel's phantom 29 February 1900 is DATE(1900,2,29) = 60.
- His workbook now: 520 of 755 compute, 197 #NAME?, and 514 of the 520 are identical to LibreOffice's recalculation.
  The 6 that differ are all Excel-versus-LibreOffice, not bugs: Summary C13/B13/B14 (LibreOffice counts a TRUE inside a
  SUM range as 1, Excel does not), Summary B7/C7 (a cascade from Lookup E28), and Lookup E28 itself (FORMULATEXT
  renders the reference as $Data.$B$2:$F$9 where Excel writes Data!$B$2:$F$9).
- Structure C11/C12 (ROWS/COLUMNS of tblData) now answer #REF! instead of a wrong 1: tblData is a table part, not a
  defined name, and table names are not read yet. That is the next honest gap, not a number to fake.

## 21:12 Formula engine build 5 (0288): table names
- Table parts (xl/tables/tableN.xml) are now read as names: displayName plus the rectangle, attached to the sheet whose
  worksheet rels point at that part. tblData therefore resolves, and ROWS(tblData) is 9 where LibreOffice says 8 because
  Excel counts the table's header row and LibreOffice does not; ours is the Excel answer.
- His workbook: 522 of 755 compute, 197 #NAME?, 515 of the 522 identical to LibreOffice. The 7 differences are the same
  Excel-versus-LibreOffice rules as before (a TRUE inside a SUM range, FORMULATEXT's reference spelling, and the table
  header row).

## 21:15 Formula engine build 6 (0289/0290): the long tail, and recalculation
- Added the statistics set (MEDIAN, MODE, VAR/VARP/VAR.S/VAR.P, STDEV/STDEVP/STDEV.S/STDEV.P, SKEW, KURT, AVEDEV,
  DEVSQ, PERCENTILE, QUARTILE, PERCENTRANK, CORREL, SLOPE, INTERCEPT, RSQ, FORECAST, COUNTBLANK, COUNTIFS, SUMIFS,
  AVERAGEIFS, SUBTOTAL, AGGREGATE), the financial set (PMT, FV, PV, NPER, NPV, IRR, RATE, SLN, SYD, DDB, EFFECT,
  NOMINAL), the engineering set (DEC2HEX, DEC2BIN, DEC2OCT, HEX2DEC, BIN2DEC, OCT2DEC, BITAND, BITOR, BITXOR,
  BITLSHIFT, BITRSHIFT, IMABS, IMREAL, IMAGINARY, DELTA, GESTEP, ERF, ERFC, BASE, DECIMAL), the trigonometric set
  (SIN, COS, TAN, ASIN, ACOS, ATAN, ATAN2, SINH, COSH, TANH, DEGREES, RADIANS), the maths odds (SUMSQ, FACT,
  FACTDOUBLE, GCD, LCM, QUOTIENT, CEILING, FLOOR, ROUNDUP, ROUNDDOWN, MROUND, EVEN, ODD, LOG, MULTINOMIAL, COMBIN,
  PERMUT, SQRTPI, RANDBETWEEN), the text odds (PROPER, CLEAN, VALUE, REPLACE, CODE, EXACT, T, N, CONCAT, TEXTJOIN,
  UNICHAR, UNICODE, FIXED), the logic odds (XOR, IFNA, IFS, SWITCH, CHOOSE, ISODD, ISEVEN) and the date odds (EDATE,
  EOMONTH, WEEKDAY, HOUR, MINUTE, SECOND, DATEVALUE, DAYS). ERF is Simpson's rule on the integrand, accurate to 1e-13,
  because the series approximation was only good to 1e-7 and his file compares against the reference.
- Behaviour change, on main's instruction: a formula cell whose value this engine can work out now shows the computed
  value instead of the saved one; a formula it cannot compute keeps the saved value untouched, and only a cell with
  nothing saved shows the error. A cell edit now recalculates the whole workbook (the approved simplification), so
  dependents on other sheets follow.
- Verified, not assumed: the harness test editRecalculates loads his workbook, prints Data!D2 (55), calls the app's own
  setValue with 100, and compares every formula cell before and after. 57 formula cells changed, among them Summary C13
  (0 -> 2), C10/C11 (0 -> 1), D10/D11 (15 -> 16), B10/B11 (15 -> 14) and B14 (ALL OK -> CHECK DIFF ROWS).
- His workbook now: 624 of 755 compute, 95 #NAME?, 616 of the 624 identical to LibreOffice's recalculation. What the app
  actually displays: 720 of 755 cells agree with the reference, 11 differ, 24 show an error where the file had saved
  nothing. The 11 are the known Excel-versus-LibreOffice rules (a TRUE inside a SUM range, FORMULATEXT's reference
  spelling and its two cascades, the table header row, and one float comparison in Arrays E8).

## 21:18 Formula engine build 7 (0291): the rest of the tail
- The _xlfn. prefix strip never fired because the name as written in the file starts with an underscore
  (_xlfn.TEXTJOIN), so those cells kept coming back #NAME?; the underscore now comes off first.
- Added AVERAGEIF, MAXIFS, MINIFS, DATEDIF, TYPE, ROMAN, ARABIC, NUMBERVALUE, DOLLAR (money format, parentheses for a
  negative), WEEKNUM, ISOWEEKNUM, TIMEVALUE, YEARFRAC (Excel's 30/360 basis, which is what made 0.4959 instead of 0.5),
  NETWORKDAYS, WORKDAY, CEILING.MATH, FLOOR.MATH, XLOOKUP, XMATCH, NORM.S.DIST, NORM.DIST, NORM.S.INV, NORM.INV,
  BINOM.DIST, POISSON.DIST, ADDRESS.
- His workbook: 676 of 755 compute, 42 #NAME?, 660 of the 676 identical to LibreOffice (98%). What the app shows: 720
  of 755 agree with the reference, 11 differ, 24 show an error where the file saved nothing. Still missing: CONVERT (4),
  ROW and COLUMN without an argument (4), INDIRECT (3), OFFSET (2), MDETERM, DAYS360, ISREF, LOOKUP, HLOOKUP, TRANSPOSE,
  MMULT, and the dynamic-array set (SORT, FILTER, UNIQUE, FREQUENCY).

## 21:20 Formula engine build 8 (0292): references, matrices, spills
- ROW() and COLUMN() with no argument now answer for the cell being computed (the parser carries its row and column);
  with an argument they read the reference the argument came from. CONVERT covers mass, length, time, volume, speed and
  the affine temperature units. INDIRECT resolves text to a reference or a workbook name. OFFSET moves a reference.
  LOOKUP, HLOOKUP, TRANSPOSE, MMULT, MDETERM, DAYS360, ISREF, FREQUENCY, UNIQUE, SORT and FILTER are in.
- A formula that produces a block now spills it into the cells it covers, and the sheet is filled in two passes so a
  formula that sums a spilled column sees the numbers. Without this, SUM(H9:H10) over a MMULT spill read empty cells
  and answered 0, which replaced a saved 56: that was a real regression and the reason the spill exists.
- His workbook: 696 of 755 compute, 16 #NAME?, 672 of the 696 identical to LibreOffice (96.5%). Display: 719 agree, 17
  differ, 19 show an error where the file saved nothing (was 24 errors before the spill). The six extra differences
  against the last build are the Arrays check column, where C16 is 1 against a reference 15 because one spill
  (UNIQUE/FILTER over five rows) is only partly materialised; the rest of that column now matches.
- Still #NAME?: nested SUM inside an unsupported argument (3), HYPERLINK, DOLLARDE, FVSCHEDULE, IPMT, PPMT, CUMPRINC,
  COMPLEX, IMSUM, IMPRODUCT, and a few more singletons.

## 21:21 Formula engine build 9 (0293): spill finished, Arrays column clean
- The spill now covers the whole block, and two more gaps behind the Arrays column are closed: a unary minus over a
  range maps cell by cell, so SUMPRODUCT(--(range>60)) works again (it had gone to #NUM!), and ROW(range) or
  COLUMN(range) answers with a block, which is what ROW(Data!A1:A5) spilling five rows needs.
- DAYS360 follows Excel's US rule (an end on the 31st becomes the 1st of the next month when the start is before the
  30th), which is why 1 Jan to 31 Dec is 360 and not 359.
- His workbook: 696 of 755 compute, 16 #NAME?, 681 of the 696 identical to LibreOffice. Display: 725 agree, 12 differ,
  18 error where the file saved nothing. Against 0291 that is +5 agreeing, -6 errors, +1 difference; the Arrays check
  column now matches the reference on every row, which was the regression.
- The 12: nine are the agreed Excel-vs-LibreOffice rules (a TRUE inside a SUM range, FORMULATEXT's reference spelling
  and its cascades, the table header row), one is UNIQUE where we answer 1 and LibreOffice says #NAME? because it does
  not know the function (ours is right), one is T(5) where we write an empty string and the reference holds nothing,
  and one is Structure ROWS(tblData) (9 against 8, the header row).
- Lesson: a render can be fresh and still be identical to the last one; check the hash against the previous build's
  crop before calling it evidence.

## 21:23 Formula engine build 10 (0294): the last functions, and the error cells explained
- Added HYPERLINK, DOLLARDE, FVSCHEDULE, IPMT, PPMT, CUMPRINC, MINVERSE, COMPLEX, IMSUM, IMPRODUCT. The prefix strip
  now loops over both prefixes and the underscore between them, so _xlfn._xlws.SORT and _xlfn._xlws.FILTER resolve.
- The 15 cells that still show an error are the file's own error cells, not ours: the Errors sheet stores '#DIV/0!',
  '#N/A', '#REF!', '#NUM!', '#VALUE!', '#NULL!' and '#NAME?' as the saved value of those cells (they exist to show how
  errors display), and Lookup C4 stores '#N/A'. Verified against the original file with openpyxl: every one of the 15
  matches what the file holds, so the guard is doing its job and there is no error over a saved number.
- The only #NAME? left is Errors C7, FOO_UNKNOWN(1), a deliberately unknown function in his own error sheet, and its
  saved value is #NAME? as well.
- His workbook: 708 of 755 compute, 1 #NAME?, 693 of the 708 identical to LibreOffice. Display: 726 agree, 14 differ,
  15 error (all the file's own error cells). The 14: five Summary cells from the TRUE-in-a-SUM-range rule and its
  cascades, one Text check cell following T(5), Lookup C28/E28 from FORMULATEXT's reference spelling, Structure C11/E11
  from the table header row, and Arrays T13/W14/Z15 where we answer SORT, UNIQUE and FILTER and LibreOffice answers
  #NAME? because it does not know those functions (ours is the Excel answer).

## 21:45 Word tab audit: the measurement rules I learned the hard way
- wordPageBitmapForTest numbers pages from 1, so asking for page 0 returns null. A null bitmap compares equal to a
  null bitmap and every control looked dead. Always ask for a page the app has and assert the bitmap is not null
  before comparing two of them.
- Test a control on a paragraph where its change would show. Paragraph 0 of his docx is already bold, so tapping غامق
  changed the copy (it added the bCs twin) and changed nothing on the page, which read as a defect. On paragraph 5 the
  same tap repaints the page. An audit that always uses block 0 produces false defects.
- The copy hash (DocxEdit.toBytes) is the reliable "did anything happen" signal; the page bitmap is the "did he see it"
  signal. A control needs both, and a menu item needs a third check that its menu opened.

## Word tab audit, second pass (22:30-22:45)

Measurement rules added, because the page bitmap lied twice in one hour:
1. Two page frames can only be compared when they are the same size. `wordPageBitmapForTest` returns a page that is
   still being built: the same file came back 900x1312 before an edit and 900x2848 after it, so the first pixel diff
   was -1 and proved nothing.
2. An ink COUNT cannot see a translation. Centring a paragraph shifts its glyphs without changing how many ink pixels
   there are, and the page-level bounding box is the union over every paragraph, so one paragraph moving 22 px leaves
   both numbers identical. Count pixels that differ between two same-size frames, never ink totals.
3. When a control looks dead, draw the block's own view (`wordBlockBitmapForTest`) before and after. That separates
   "the edit never reached the view" from "the page did not take the view".

What the block-level drawing showed on his docx (block 1, 96 characters, and block 40 for a left-to-right paragraph):
- توسيط: ink box x0..620 -> x22..642. The paragraph really centres. It did not before this build: `setTextAlignment(
  TEXT_ALIGNMENT_CENTER)` left the layout at ALIGN_NORMAL (measured), so the alignment never reached the layout.
  Centring now goes through gravity, the same route left and right already used.
- محاذاة يمين: x1..558 -> x104..661, the paragraph moves to the right edge. The button was never the fault.
- محاذاة ضبط: x0..620 -> x1..663, the lines stretch.
- زيادة: x0..620 -> x61..622, the indent is 61 px of padding.
- قائمة نقطية: 14 more ink pixels and the text moves to x61..635, so the bullet draws and the text shifts with it.

Still open, and separate from the buttons: after the first edit the page model collapses. Before an edit the same file
lays out as 3 sheets with page 1 at 900x1312; after one tap it is 1 sheet at 900x2848 holding the whole document
(report line: "pages 1 ... content 2612/2612 fits"). No page-level before/after frame is possible until that is fixed.

## Pagination collapse after an edit: where to look next (22:45)

Measured on his docx with the audit hooks: right after open, `wordSheetSegs` holds 3 pages and page 1 is 900x1312.
After one tap on any Home control: `wordSheetSegs` holds 1 page, page 1 is 900x2848, and the app's own report says
"content 2612/2612 fits". breaks is 0 before and after (the file has no page breaks), so the 3 pages came from the
measured heights, and after the edit the same 48 blocks are all reported as fitting one page of 390 dp.
`docxBlocks 48 / editBlocks 48` both sides, so `same` is true and the blocks are not the mismatch.

Next place to look: `measureWordPagesInner`, the per-block height loop (heights[i] = blockPx / density, tops/bottoms,
`present[i] = tops[i] >= 0`), and what `WordPaginate.paginate` does with a block whose `present` is false. If the views
created by an edit are not measurable on the first pass (`blockPx <= 0` -> tops -1 -> present false), every block reads
as absent, the pass puts them all on one page, and the sheet then grows to the real content height. The test to hold it
to: page count, break positions and sheet sizes after an edit must equal what the same file gives before it.

## 0296: the page model survives an edit

Two faults fixed, both measured on his equations docx.

1. Centre never moved a glyph. The paragraph carried jc=center and the reader returned align=1, but the view was built
   with `setTextAlignment(TEXT_ALIGNMENT_CENTER)` and the layout came out ALIGN_NORMAL. Centre now sets the gravity
   (TEXT_ALIGNMENT_GRAVITY + CENTER_HORIZONTAL), the same route left and right already used. The paragraph's ink box
   moves x0..620 -> x22..642.

2. The page model collapsed after the first edit: 3 pages became one 900x2848 sheet. Cause: `addWordPages` rebuilds the
   sheets from the file's own page breaks, and `measureWordPagesInner` then stops on its memo
   (`lastWordHeights == heights && lastWordTextDp == wordTextDp`) because the block heights did not change. The memo
   describes the pagination of the previous page model, not the sheets that were just rebuilt, so the one-page state
   was kept. Fix: `addWordPages` clears `lastWordHeights`, so the next measuring pass paginates the rebuilt pages. It
   converges in one extra pass (sheets 1 -> 3), no cascade.

Proof after an edit on the same file: page count 3, break positions identical (segs 19/21/8), page 1 measured 900x1312
before and after, page 1 pixel diff 5809 of 1,180,800 for the centre tap. Same page model for justify (5670), bullet
(5650) and indent (5632).

Instrument note kept from the earlier pass: an ink COUNT cannot see a translation, so page frames must be compared
pixel by pixel at the same size. `five-<tag>-before.png` and `-after.png` in /downloads/eq are those frames, written by
`WordFiveTest`.

## 0296 audit: the six "more" menus, every item tapped (22:50)

Harness: `WordMenuTest` in the harness app (everyMenuItem, resetItems, crops). Each item is tapped on a fresh copy of
his docx with the cursor on paragraph 1, and the page frame is compared before and after at the same size.

- أحرف أخرى: 3 items. أعلى السطر and أسفل السطر change the copy and the page (the page grows 1312 -> 1319 and -> 1322,
  the paragraph rises or drops); بدون أعلى السطر أو أسفله puts it back exactly (page returns to 1312).
- أنماط أخرى: 5 items. عنوان 1..4 change the page by 49269 / 45300 / 8049 / 8176 pixels; عادي restores after عنوان 1.
- ألوان أخرى: 7 colours, all change the page (3143 black, 3563 the rest, 3477 grey).
- ألوان تمييز أخرى: 10 highlights, all change the page (18421 for eight of them, 18401 and 18152 for the two greys).
- اتجاه النص: اليسار لليمين moves the paragraph from the right margin to the left (5890 pixels); اليمين لليسار restores it.
  So it was never a no-op: the earlier "changes nothing" reading came from tapping it on a paragraph that was already
  right to left.
- قوائم أخرى: 4 items. قائمة نقطية 5650, نقاط مفرغة 5650, قائمة مرقمة 5688 (the "1." marker draws at the right of the
  RTL paragraph and the text indents 61 px); بدون قائمة restores.

Every item in the six menus works. The four items that looked dead (بدون أعلى السطر، عادي، بدون قائمة، اليمين لليسار)
are correct no-ops on a paragraph already in that state, and each was proven by doing the opposite first and watching
the page come back.

## 0296 audit: the Insert tab, all fourteen controls (22:53)

Harness: `WordInsertTest` (every control, plus every item of any menu a control opens) and `WordInsertProbeTest`
(the ones that need text typed into their dialog).

Working, with the page frame as the witness:
- الجدول: the page grows 1312 -> 1327.
- صفحة فارغة / صفحة فارغة عمودية / صفحة فارغة تخطيط أفقي: a new section and a new page; the landscape one really is
  landscape (section 1 is 792x612, its page 1014 px tall) and gives 5 pages against the portrait one's 4.
- شكل: two items, مستطيل and بيضاوية, both draw (131068 and 111373 pixels).
- فواصل: فاصل صفحات (20885) and فاصل قسم (38756).
- الحاشية السفلية and التعليق الختامي: with text typed, the reference mark appears in the paragraph and the note is
  drawn (33880 pixels on page 1; the endnote adds a page).
- مربع نص: with text typed, the box draws (43534 pixels).
- ملاحظة: writes the comment into the file and draws nothing on the page, which is what a comment is.
- صورة and مسح النص: they open the system picker and the scan flow, so nothing happens without a file.

Dead, and this is a real gap: رأس وتذييل الصفحة and رقم الصفحة. Both write the header or footer into the copy (the
frames are pixel-identical before and after, 0 differing pixels, so nothing shows), because the app never draws a
header or a footer: DocxReader.Content parses headerEdge/footerEdge/sectionHeaders/sectionFooters and no view in the
app reads them. Footnotes are drawn (addWordFootnotes); headers and footers are not.

To draw them next: a per-page band in the page layer, the way addWordFootnotes places its rule and note views with
addWordNoteShape (Placement posFromPage, keys 200..240 per page). Header at the top margin, footer at the bottom, the
page number substituted where Edge.pageField is set. Keep it in the layer, not in the sheet, so pagination is not
touched by it.

## 0297 (held): the reading place across an edit, and the panel over the caret

Two things, both from his own testing of 0296: after any edit the pages flash and the view returns to page 1, and when
the tools panel opens the paragraph he is on can end up behind it.

Written in 0297, built, NOT shipped:
- `wordChanged` records `wordScroll.pageScrollY()` and the chosen block before the rebuild, puts the block back with
  `pickBlock`, and asks for the same offset back.
- The offset is applied by `applyWordKeepScroll` on every measuring pass until it lands, because a scroll asked for
  before the new pages have their height is clamped to the old document height, and that clamp is what sent the reader
  to the top. It is also called on the memo early-return, which is the pass an edit actually takes when the block
  heights did not change.
- `showTools` calls `keepCaretAbovePanel(PhoneFit.panelHeightPx(...))`, which moves the page up only when the chosen
  paragraph's bottom would fall behind the panel.

The first real defect found while doing this: the offset was being read with `getScrollY()`, which is always 0 on this
view. `wordScroll` is a WordPinchView (a PageZoomLayout), and its offset is `pageScrollY()`; `scrollTo(x, y)` sets its
own origin and clamps it. Anything that reads or restores the reading place must use `pageScrollY()`.

Why it is held: the harness cannot show it. After an edit the pages are rebuilt but never laid out in the test, so the
scroll clamps to 0 there and the view reads page 1 whichever way the fix is written. The panel half measured
`SCROLL | panel | scroll 1216 -> 1216 | block 46 at 1216..1257 | its bottom on screen 41 | panel starts at 1287`, which
proves the paragraph is above the panel but only for a paragraph that was already visible. Next step: give the harness a
layout pass after the rebuild (lay out the sheets so the document height is real), or check it on the phone.

## 0297 shipped: the reading place survives an edit

Proved on his equations docx with the cursor on paragraph 40 (page 3) and one توسيط tap:
`SCROLL | edit | scroll 1216 -> 1216 | page at top 3 -> 3 | page3 frame 900x1312 both sides | page3 diff 4862`
(the diff is the centred paragraph itself). The panel half measured paragraph 46 at 1216..1257, its bottom 41 px down
the screen with the panel starting at 1287: clear of the panel, though that paragraph was already visible, so the move
itself is his to confirm on the phone.

Harness lesson, and it cost several builds: after a rebuild the pages are new views with no height, so the scroll clamps
to 0 and the view reads page 1 however the fix is written. `WordScrollTest` now calls `wordLayoutForTest()` (which lays
out the reading view and its page child) and paginates once after the edit before it reads the scroll. Any future test of
the reading place must do the same, and must read `pageScrollY()`, never `getScrollY()`.

## 0299: the flash, and the panel over the caret

The flash was a clamp, not a lost offset. The rebuilt pages are shorter than the old ones until they are measured, and
PageZoomLayout.scrollTo clamps to the document height it holds at that moment, so the offset fell to 0 for a frame and
came back. Fix: wordChanged keeps the document height the page had (`setDocumentSize(w, max(keepDocH, keepY + viewH))`)
until the new pages are measured, so the offset never clamps and nothing moves on screen except the edited text.
Measured: the offset is unchanged across the edit (1150 -> 1150) where 0297 went 1216 -> 0.

The panel: the height is now read from the panel actually on screen after it is laid out (falling back to
PhoneFit.panelHeightPx), with a 24 px margin under it, and a paragraph taller than the room left above the panel is
pinned by its top instead of its bottom. Measured: the page moves 66 px once, and the chosen paragraph's bottom lands
107 px down the screen with the panel starting at 1287.

Header/footer band: written but NOT working. With "رأس الصفحة" typed into the header, `docx.headerText` reads back
empty and the band has nothing to draw, so the fault is in what the write puts in the file (or in how the reader finds
it again), not in the drawing. Check `edit.addHeaderText` and the reader's header part lookup next.

## 0300/0301: the corner line, and the document height that goes to zero

The harness said the offset survives an edit; his phone says the pages flash. 0301 puts a small line in the corner of the
app (last four lines kept, `wordDiag` in MainActivity, added with addContentView so it cannot move the page) reporting:
after an edit `E off <before>-><after> h <before>-><after> pages <n>`, and when the panel opens
`P view <visible rect> panelTop <y> para <top>..<bottom> y <offset>`.

What it showed on the first run: at the moment of an edit the document height goes from 4178 to 0. PageZoomLayout clamps
any scroll to the document height, so a height of 0 puts the reader at the top until the pages are measured again. That
is the flash, and the harness never saw it because it lays the pages out itself before reading anything.
`wordPageWidth`/`pageDocumentSize` (line ~5316) now refuses to shrink the height below the current one while
`wordKeepScrollY >= 0`, but the zero is written by a path not yet identified: look for `clearDocumentSize()` and for
`setDocumentSize(...)` calls during the rebuild, and for the layout listener that runs while the sheets are detached.

Header/footer: the write is verified correct end to end (part 292 bytes with the text, relationship rId9, reference in
the section), and the reader resolves rId9 to word/header1.xml and reads the text back ("رأس الصفحة") inside
pagePartText, yet the Content's sectionHeaders entry comes back empty. The break is between pagePartText returning the
Edge and the Content holding it. `word.edgeprobe` prints the chain for the next run.

## 0303: the panel in screen pixels, and the blank frame

His screenshot settled the edit case: `E off 2604->2604 h 13559->13559 pages 9`. The offset and the document height
both survive an edit on the phone, so the jump is gone and what remains is the drawing.

Panel case, the real bug: my line mixed two spaces. The paragraph's top and bottom were in the page's document space and
were compared against `viewH - panelH`, a screen-space number, and the page view's own height is not clipped by the panel
(his screenshot: view to 2400, panel from 1140). Now both rects come from `getGlobalVisibleRect` after the panel is laid
out, and `keepCaretAbovePanel(panelTop, viewTop, viewBottom)` works entirely in screen pixels: the paragraph's screen
position is `viewTop + (docY - pageScrollY())`, and `need = caretBottom - (panelTop - dp(24))`.

Flash: the rebuilt pages were attached with no size, so one frame painted blank sheets. `addWordPages` now measures and
lays out `wordText` before returning, so the first frame after an edit already carries the content.

The corner line stays in these builds until he confirms both: `wordDiag`, last four lines, added with addContentView so
it cannot change the layout it reports. Remove it before a clean release build.

## 0304: naming the event that moves the reader

His answer: after an edit it goes back several pages, or to the start. The edit itself is ruled out (offset 2604 -> 2604
through the edit, height 13559 -> 13559, 9 pages), so the move happens later. 0304's corner line keeps six lines and
records the offset at: window size changes (the keyboard, `K h<root height> y<offset>`), panel open and close
(`Popen`/`Pclose`), the save pill (`S`), the edit (`E off ...`), and half a second after the edit (`E500`).

Header thread, state at 23:20: the write is correct byte for byte (part word/header1.xml with the text, rId9 in
word/_rels/document.xml.rels, footerReference r:id=rId10 and headerReference r:id=rId9 as the first children of the one
sectPr). The reader resolves both ids and pagePartText returns "رأس الصفحة" and "تذييل الصفحة". The unexplained part:
`pagePart` (whole-body lookup) returns the edge, while `pagePartOf` (per-section lookup) returns NONE for the same
section, although the REF probe lists the same children (footerReference,headerReference,pgSz,...) on both paths. Pick
it up with `word.edgeprobe`: the REF line prints the children and the SEC line prints what each path got.

## 0305: the place belongs to the page view, once

The reader's place was owned in three places and by none of them: every height change or document-size change ran a
clamp against whatever height was current, so the keyboard, the panel closing and the rebuild after an edit each moved
him. Now PageZoomLayout owns it:
- `stickyY` is the last place that was good. `scrollTo` sets it only when the scroll actually landed (a clamped scroll
  does not count), `rememberPlace()` sets it when a pan's finger lifts.
- `setDocumentSize` never lets the document shrink below `stickyY + getHeight()`, so a rebuild cannot clamp the place.
- `onSizeChanged` and `setDocumentSize` both call `restorePlace()` afterwards.

Measured: place 1216, view laid out at 55% height -> 1216, laid out at full height -> 1216 (`WordScrollTest.resizeKeepsPlace`).
The corner line (`wordDiag`) stays in these builds and records the place at K (window size change), Popen, Pclose, S
(save), E (edit) and E500 (half a second after the edit), so one screenshot names any event that still moves him.

Open: header/footer reader asymmetry (whole-body lookup resolves the reference, per-section lookup returns none for the
same section); View and Data tabs unaudited. Remove `wordDiag` before a clean release build.

## 0306: the panel moves only when it must, and the flash gets an instrument that can name it

Panel: the rect I compared against was the dialog's decor, and a Dialog's decor covers the whole window, so its top was
the status bar and "behind the panel" was true for everything: the page moved on every open. The rect is now read from
the panel's own content view (the LinearLayout set as the dialog's content), so `panelTop` is the panel's real edge, and
the move happens only when the paragraph's bottom is behind it, by exactly the number of pixels it is behind, plus the
24 px margin. If the paragraph is already clear, nothing moves.

Flash instrument: the corner line now carries the page container's child count at each event (`Popen ... c3`,
`Pclose ... c3`, `Ec 3` just before an edit rebuild) and a `D pages <n> y<offset>` line written from inside
PageSheetsView.dispatchDraw whenever the count changes. If the count drops to 0 and comes back, the views are thrown
away and that is the flash; if it stays put, the flash is drawn over the page and the first suspect is the panel's dim
overlay.

## 0307 — header and footer band

- رأس وتذييل and رقم الصفحة were dead: DocxReader.firstNamed was called with a null name and threw, so every section
  read back with no header and no footer. Guarded; the band now draws.
- Page 1 of the audit file shows the header "رأس الصفحة" at 0,0 779x24, the footer "تذييل الصفحة", and a page number
  field in a footer draws the sheet's own number. Pagination unchanged, 7 pages.
- Crop: /downloads/eq/band-headerband-after.png. Build: versionCode 307, /downloads/eq/yoffice-0307/.

## Flash — reproduced in the harness, cause located, fix not yet built

Frames across one edit (one توسيط tap, page 3, paragraph 40, 1080x2340, whole reading view):
  0 before ink 29954 white 2210177 | 1 right after the tap ink 976 white 181255 | 2 ink 30079 white 2174936 |
  3 ink 30079 white 2242796 | 4 ink 30079 white 2242796
Frame 1 is the desk with no paper on it. Frames in /downloads/eq/frame-*.png. Test: WordScrollTest.framesAcrossAnEdit,
drawing hook wordViewBitmapForTest.

Ruled out by measurement, each reverted afterwards:
- pre-measuring the column at the page width before the frame returned: frame 1 identical to the digit.
- laying wordScroll and the page layer out again inside the rebuild: frame 1 identical to the digit.

Cause: the rebuild empties the column (wordText.removeAllViews() at the top of the render) and only registers the new
pages' paper at the end of addWordPages, so a frame drawn in that gap has nothing to draw. Layout cannot close the gap.

Next fix: build the new pages beside the old ones and swap in one step, or keep the old paper attached until the new
pages have registered theirs, so no frame can be drawn against an empty page layer. Ship it with the fix, not alone.

## 0308 — the flash

Cause, found by dumping the view tree at the blank frame: after an edit the rebuild can only start a page where the file
carries a break, and his file carries none, so the rebuilt document was ONE page (1367 tall) while the column was still
4178 tall and he was reading at offset 2228. The band he was reading fell past the end of that single page and drew as the
bare desk. The split into pages came on the next layout pass, one frame later. That is the flash, and it is why the page
children never changed, no scroll happened, and forcing layout or the paper changed nothing.

Fix: the rebuild is paginated before it returns (measureWordPages, then lay the column out), and the new pages are built
in a column of their own and swapped in one step so no frame has an empty column either.

Frames across one edit (WordScrollTest.framesAcrossAnEdit), 0308:
  0 before ink 29954 white 2210177 | 1 right after the tap ink 30079 white 2174936 | 2..4 ink 30079 white 2174936/2242796
A/B on the same build, only the pre-pagination switched: frame 1 ink 30079 with it, ink 976 without it; every other
printed number identical (scroll 1216->1150, block 40 at 1216..1257, page3 diff 4862). Full Word suite 31 tests, 0 failures.

Open, predates this build: staysOnPageThree prints "page at top 3 -> 1 | page model CHANGED" with and without 0308, so
it is not from the flash fix. Needs explaining before the audit moves on.

## 0309 — بحث واستبدال in the Word View tab

The tile was built with no action and the disabled flag, so the button did nothing. The search panel itself already
handled a Word file (collectWordFind, marks on the page), so the fix is the wiring: the tile closes the tools sheet and
opens the same panel the menu opens.

WordFindTest: panel closed before the tap, tile enabled and clickable, panel open after it, query "EQ05" gives matches 1
and marks EQ05 on the page. Screenshot /downloads/eq/word-find-after.png shows the panel with the query and the marked
word on page 1.

Also found: all four tiles in toolsWordView are built disabled, including تدوير الشاشة and وضع الليل, though the comment
above them says rotation and night mode work. That is why وضع الليل threw while being tapped in the audit: the throw is in
the greyed reason lookup (a resource id not in the table), not in night mode itself.

## 0310 — the View row cluster

Rotation and search are wired in toolsWordView (search in 0309). حماية العين stays greyed with its own reason: page
protection has no Word implementation. وضع الليل is held back on purpose: wiring it makes the tap run toggleDark, which
throws on drawable tb_menu_2 (0x7f030050) while that drawable IS in the APK, so the throw is in the harness's resource
table or in the dark rebuild, and it is not settled. Handing him a crash where today he has a button that does nothing is
worse, so it stays greyed until the throw is explained.

Suite on this build, split in two invocations: the six-class half printed no failures; the eight-class half reports
26 tests, 0 failures, 0 errors. Rotation is proven wired, not proven working: the harness cannot show a screen rotation.

## 0313 — night mode, PDF for a docx, the page colours

Night mode: the tile is wired (it was built disabled). The throw I had been chasing was never night mode: onCreate asks
for drawable tb_menu_2 through glyph(), my harness's resource table cannot resolve it, and the exception surfaced on the
next looper idle. glyph() now degrades to a blank icon instead of taking the screen down, which is right on a device too.
Proof: tap وضع الليل, mean brightness 249 -> 22, dark pixels 24478 -> 2475850 of 2527200, and the screen after the tap is
a new activity instance (dark mode rebuilds the screen). Frame /downloads/eq/word-dark-after.png.

PDF: تصدير PDF was greyed for Word and exportPdf returned early with no workbook. Now supportedFor(EXPORT_PDF, word) is
true, wordAct maps it to exportPdf, and exportWordPdf draws one PDF page per page sheet at the file's own paper size
(612x792 pt for his file). Harness: 3 pages in the reader, 3 PDF pages requested, no throw. The bytes themselves cannot be
produced in the harness: Robolectric's PdfDocument throws "document is closed!" on writeTo even with nothing drawn, so the
file size and the file are his phone's to confirm.

Page colours: all five work. Screen pixel inside the page after each tap: peach #FFCC99, blue #99CCFF, grey #808080,
black #000000, none #FFFFFF, each one a change. The earlier audit that called three of them dead was my page bitmap, which
does not draw the paper; the screen does. Third instrument error of the night, recorded so the pattern is visible.

Suite on 0313: 38 tests, 0 failures, 0 errors (two invocations).

## Spreadsheet tab audit (after 0313, nothing shipped for it)

Method that finally worked: tap the control, close the tools panel, draw the screen, and read three signals - the
screen changed, a dialog is showing, or a toast carries a reason. Any one of the three means the control is not dead.

Result on his formulas workbook:
- Home works across the board: strike, super/subscript, font size, the five colours, no fill, centre/right/top/middle/
  bottom alignment, indent more, borders around a range, all borders with a range, wrap, and the four row/column sizes.
- Silent by state, with the app's own reason: sort ascending/descending ("لم يتغير شيء: المنطقة مرتبة أصلا، أو فيها
  معادلات"), and the five sheet moves ("في الملف معادلات، وتغيير الصفوف والأعمدة معها غير مدعوم بعد").
- التصفية works: it opens a chooser titled "اختر العمود". My probe missed it because the app reuses one dialog instance,
  so comparing dialog identity is not a valid test - count the showing dialogs instead.
- Insert tab: عمود/صف/خلية are the same refused moves with the same reason.
- View tab: بحث واستبدال works; ملء الشاشة and تدوير الشاشة are harness-blind.

Test hooks added for this: markRangeForTest(r1,c1,r2,c2), startEditForTest, exportPdfForTest, wordSheetsCountForTest,
wordScrollToForTest. Harness tests: SheetTabInventoryTest (inventory + unknownsInEditMode), WordFindTest,
WordDarkModeTest, WordPaperTest, WordPdfTest, WordPanelCaretTest.

Open scope question left with main: a formula-aware row/column move. Cells-only move is small but leaves formulas
pointing at old rows; the real fix is a reference rewriter (A1 refs with $ handling, ranges, cross-sheet prefixes, plus
named ranges, validation, conditional formatting and merged ranges), which I sized at two builds.

## Presentation tab audit (after 0313, nothing shipped)

The deck ribbon is a model of his design: SlideRibbon.TABS has five tabs and 73 items, and every item carries the line it
says when tapped. 69 of the 73 say "هذه الميزة لم تُبنَ بعد", so a tap there is a declared gap, not a dead handler.

- إدراج 13 items, one built (شريحة جديدة). تشغيل 3 items, two built (من الشريحة الحالية, من البداية), one greyed as
  unbuilt. عرض 5 items, one built (تدوير الشاشة). التصميم 6 items, none built. الانتقالات 46 items, none built (the full
  PowerPoint transition list, two groups).
- Tapping شريحة جديدة in the harness adds no slide and shows no picker: showLayoutPicker returns early unless screen is
  attached to a parent, which it is not in a harness-built panel. So the button is wired and the harness cannot exercise
  it; one device tap settles it.

Harness tests added: DeckRibbonModelTest (the model dump), DeckRibbonAuditTest (taps what it can), DeckWorkingControlsTest.
Hook added: slideRibbonViewForTest(tab).

## 0314 — formula-aware row and column moves, stage one

SheetMove no longer refuses because of formulas. FormulaShift rewrites the references a move invalidates: a reference
below an insertion moves with the cells it names, one above it stays, a reference into deleted rows becomes #REF!, and a
$ does not stop any of it (it stops a reference moving when the formula is copied, not when rows move under it). Bare
references and references qualified with the moved sheet's own name are rewritten on the moved sheet; references to that
sheet from every other sheet are rewritten too. A name followed by "(" is a function, not a cell: LOG10(A2) was being
rewritten to LOG11 until the raw comparison caught it.

Still refused, on purpose: shared and array formulas, defined names, external ([...]) references, and the older blockers
that have nothing to do with formulas (conditional formatting, validation, filters, tables, merges, breaks).

Proof on his own workbook, Summary sheet, one row inserted above row 2:
  before  Math r2 65, Stats r3 45, ... TOTAL r13 = 351 {SUM(B2:B12)}, Status r14 "ALL OK" {IF(C13=0,...)}
  after   every row one lower; Math r3 65, ... TOTAL r14 = 351 {SUM(B3:B13)}, Status r15 "ALL OK" {IF(C14=0,...)}
  the cross-sheet COUNTIF(Math!E:E,"OK") formulas unchanged, which is right: a whole-column reference cannot shift.
Every displayed value identical, only the rows moved. Synthetic workbook: SUM range grows A1:A4 -> A1:A5 and keeps 100,
$A$4 -> $A$5 keeps 40, IF(A2>15,"big","small") -> IF(A3>15,...) keeps "big", the quoted string untouched.

Suite: 43 tests, 0 failures (two invocations). Tests added: SheetMoveFormulaTest (shifter cases + his workbook),
SheetMoveValuesTest (synthetic workbook values).

## Stage two of the move: what is left, and where it lives

1. Defined names. Workbook.Name is immutable (name, scope, sheet, r1..c2) and is read from wb.xml's <definedName>
   elements (Workbook.java around line 401, Name built at 452/515). To move them with a sheet change we need to rebuild
   the Name objects with shifted r1..c2 for names whose sheet is the moved sheet, and rewrite the same rectangles in the
   workbook XML. SheetMove refuses these today with NAMES.
2. The ranges other features hold: conditionalFormatting/@sqref, dataValidations/@sqref, autoFilter/@ref, tableParts and
   the table part's @ref. SheetMove refuses these today with RULES. The shapes are attribute rectangles on the sheet XML,
   so a rectangle shifter over those attributes is the work, plus the table part in its own XML part.
3. Shared and array formulas (FORMULA_SHARED): <f t="shared" si="n"> groups would have to be shifted as a group with
   their master formula, and array formulas cannot change shape at all, so a move that would resize one must refuse.
4. A formula that names another sheet and also carries an external [..] reference still refuses (Data and Structure in his
   workbook): the bracketed reference would have to be left alone while the sheet-qualified one moves, which the shifter
   can do once it knows the difference between the two - it already tracks the qualifier, so this is a small extension.

Order I would take them: 4 (smallest, unblocks two of his sheets), then 2 (the rules rectangles, unblocks the six sheets
that hold conditional formatting), then 1 (names), then 3 (shared formulas, rarest and most delicate).

## 0315 — stage two, first half: the ranges rules and filters hold

Conditional formatting, data validation, autoFilter and sortState rectangles now move with the rows: sqref and ref are
shifted by the same rules as references, and a rectangle the change deletes completely is dropped rather than left
pointing at nothing. tableParts is still refused (the table lives in its own part), as are shared and array formulas and
defined names.

On his workbook this took the movable sheets from 1 to 14 of 16. Only Data and Arrays still refuse, both for a shared
formula. Proof on Math, which carries a conditional format and a filter on the same range:
  rules before sqref="E2:E400" ref="E2:E400"   ->   rules after sqref="E3:E401" ref="E3:E401"
and every displayed result identical, one row lower (MT01 ABS(-5) 5 at r2 -> r3), with Summary's cross-sheet counts
unchanged.

FormulaFunctionNameTest added: eight cases where a function name is also a legal cell address (LOG10, ATAN2, DAYS360),
including "=LOG10" alone, which is a cell and does move. 0 wrong.

Suite: 44 tests, 0 failures (two invocations).

## 0316 — stage two complete: shared and array formulas, names, tables

- Shared and array formulas: the rectangle a group covers is shifted with its text. A change that would resize or split
  the rectangle still refuses (an insertion strictly inside it, or a deletion touching it); an insertion on its first row
  is a pure move and is allowed.
- Defined names: Workbook.shiftNames rewrites both xl/workbook.xml and the app's own list, and drops a name whose
  rectangle the change deletes.
- Tables: Workbook.shiftTableParts resolves each tablePart r:id through the sheet's rels part and shifts the table part's
  ref and its autoFilter ref.
- RULES_XML is retired: nothing in that group stops a move any more.

All 16 sheets of his workbook now accept a row move (was 1 before 0315, 14 after it). Proof on Data, which carries a
table and names: rows 1..8 shifted one down with identical values (Ali 55, Sara 82, ... Huda 45), the header row stayed,
and Summary still reads TOTAL 351 / ALL OK.

Suite: 44 tests, 0 failures. FormulaFunctionNameTest green (8 cases).

## 0317 — the caret's own line, and the insert position

Caret: keepCaretAbovePanel aligned the paragraph's box. A long paragraph puts its caret far from the box, so the move
carried the caret off the top. Now it aligns the line the caret sits on (ReadText.caretLine, added to wordTops[block]),
and only for a block that holds exactly one paragraph; a table keeps the box rule. caretLine returns null when the text
has no caret and no selection, so the old behaviour is unchanged where there is nothing to align.

Proof on a six-paragraph file (/downloads/long-para.docx), a 741 px paragraph whose top is off the screen and whose caret
is on its last line:
  before the panel: paragraph on screen -476..265, caret line 1300..1324 (under the panel top 1287)
  after  the panel: page moved 103 px, paragraph -579..162, caret line 1197..1221, inside both margins
and the two earlier setups still read the same as in 0311 (scroll 1176 -> 1150 and 0 -> 101).

Insert position: already his rule. Row insert with row 5 selected puts the blank at row 5 and pushes the old row 5 down;
column insert with column C selected puts the blank at C and pushes Dept to D. Proven with a mid-sheet selection on Data.

Suite: 46 tests, 0 failures.

## 0318 — the caret rule reaches table cells too

0317 aligned the caret's line but only for a block holding one paragraph, so a caret inside a table cell kept the old box
rule. Now the block is searched for the text that actually holds the caret, and the caret's line is the block's top plus
where that text sits inside the block plus where the line sits inside the text. That works for a paragraph and for a cell.

Numbers, his audit file, the two setups:
  setup 0: caret line on screen 66..98 (the top margin is 66), box 47..153, scroll 1176 -> 1169
  setup 1: caret line on screen 1189..1221 (the panel margin is 1221), box 1170..1276, scroll 0 -> 46
and the long-paragraph case from 0317 still lands at 1197..1221 with the paragraph's top off the screen.

The harness verdict now judges the caret line, not the paragraph box, which is what made 0317 read as a regression when it
was not.

Suite: 46 tests, 0 failures.

## 0319 — تعديل and أدوات off the bottom bar

His words: "زر التعديل وادوات من الشريط السفلي ازلهما (اترك الكود الخاص بهما خاملا)", with his note that he is turning
editing off for Word and PowerPoint, and for Excel except changing cell values.

What changed: BarButtons.viewRow() is fit + search. The Word row is fit + search. The deck's own row is empty, since
أدوات was its only button, and the row stays built and hidden. Nothing else on the bar was touched: the edit-mode row
still carries its six buttons (keyboard, merge, fill colour, font colour, bold, done).

The two removed buttons are dormant, not deleted: their enum values, words (تعديل / أدوات), icons (tb_pencil /
tb_layout_grid), listeners and the actions behind them (startEdit, openTools, wordAction) are all still in the code.
The Word edit button and the Word tools button are still built (wordEditBtns, wordToolsBtn) and only the addShare that
put them on the row is gone, so putting either back is one line in viewRow and one addShare.

Proof, BottomBarTest, drawn from this build's resources:
  sheet: viewRow [ملائمة الشاشة | بحث واستبدال] on screen; editRow [لوحة المفاتيح | دمج الخلايا | لون التعبئة | لون الخط | غامق | تم]
  word:  wordRow [ملائمة الشاشة | بحث واستبدال]
  deck:  deckRow [] (still hidden); the row a deck shows is the two buttons
  the two buttons keep their places: fit's icon at x 214..357 (centre 285), search's at 739..870 (centre 805) on a
  1080 px screen, i.e. the same left and right positions they had as buttons 2 and 3 of the old four
  frames: /downloads/eq/bar-0319-sheet.png, bar-0319-word.png, bar-0319-deck.png

Consequence, reported to him: with both buttons gone the sheet has no door into edit mode (the edit button was it; the
tools panel's keyboard icon lives inside the panel, and the panel opened from أدوات), so cell-value editing, which he
keeps for Excel, cannot be reached today. The tools panel itself has no door on the sheet or on Word now. The deck's
tools ribbon on the reading screen is unreachable too; the slide edit screen keeps its own أدوات.

Suite: 56 tests, 0 failures, three invocations.

## 0320 — the formula line opens editing, and the keyboard follows the cell

He picked the first door to editing: "1. مع التمييز بين خانة خاصة للأرقام يظهر كيبورد الارقام فقط. وخانات اخرى تخرج
كيبورد الكتابة بالحروف".

The door: a tap on the formula line (valueFrame) starts editing the selected cell, the way the edit button used to
before it came off the bar. In view mode the field cannot take focus, so the tap lands on the frame; in edit mode the
field is live and takes the touch itself, so the listener only runs on the way in. A Word file has no cell, and there
the tap starts nothing (checked).

The keyboard: EntryKeyboard already decides from the cell, not from what is typed, and setValueKeyboard applies it on
every selection: a cell whose type is a number gets the number pad (TYPE_CLASS_NUMBER|DECIMAL|SIGNED = 12290), a date
cell gets the date pad, and text, booleans, errors and General/@ empties get the letters keyboard (TYPE_CLASS_TEXT = 1).
An empty cell whose format is a number, currency or percent format gets the number pad. No new rule was invented here;
what 0320 adds is the door plus the proof over his own file.

Numbers, his audit workbook (ValueKeyboardTest):
  cells by keyboard: 596 number, 8 date, 1355 letters
  through the app, one cell per case: Summary!B5 (number) -> number; Data!E4 (yyyy-mm-dd) -> date;
  Summary!A4 (text) -> letters; Math!D62 (boolean TRUE) -> letters; Lookup!C4 (error) -> letters
  the tap: Data!A2 (number, General, value 1) -> editing=true, field input type 12290; Data!A1 (text "ID") -> 1
  frame: /downloads/eq/edit-0320-after-tap.png (the line editing and the edit row on the bar)
The harness has no phone keyboard to draw, so the pad itself is evidenced by the input type the field carries; the
frame shows the door and the edit row.

Suite: 60 tests, 0 failures, three invocations.

## 0321 — six chrome changes: no hamburger, no bottom bar, no save button except in edit mode

His words, in his order: "حيد زر الهامبورجر، ودير بلاصتو زر البحث والاستبدال. حيد الشريط السفلي كامل. حيد زر حفظ من
الجميع. زر حفظ يبان في إكسل في حالة التعديل. حيد زر المفضلة وديرو داخل زر الثلاث نقط. حيد من قائمة الثلاث نقط عرض
الملف الأصلي". And on fit to screen: "تحيد معاه" - it goes with the bar, no other home.

1. The top bar's first icon was the hamburger (tb_menu_2, القائمة). It is search and replace now (tb_search), running
   the same toggleSearch the bottom bar's بحث واستبدال ran. showMenu() is untouched and dormant: the file menu it
   opened has no door on the reading screen any more, and one addView puts it back.
2. The whole bottom bar is off the screen: the pill is built as before (all four rows, every button, every word) and
   nothing adds it to the frame. `frame.addView(items, flp)` is the one line that brings it back, kept as a comment.
   applyEndRoom already follows the bar's visibility, so the room under the content is the navigation bar's only, and
   barInsetPx falls back to the navigation bar so a tools window that used to sit above the bar now sits above the
   navigation bar.
3. The save pill is off every screen: the sheet in view mode, a Word file, a deck, the deck's own edit screen, and the
   start page. Every edit is still written to the app's own copy as it is made (autosaveSheet, writeDeck), so nothing
   waits on the pill.
4. It shows in one place: an Excel sheet in edit mode, at the right end of the top bar, its first child, the same place
   the pill has always had. updateSavePill() is the single rule and it runs from applyMode and showScreen.
5. The star came off the recent row and is the first row of the three-dot menu, its word following the file's state:
   إضافة إلى المفضلة / إزالة من المفضلة. The row now ends with one mark, the dots.
6. عرض الملف الأصلي left that menu. Its action, icon and openOriginal call are still in the code, dormant.

Proof (ChromeTest, drawn from this build):
  sheet top bar  "حفظ"(hidden) "افتح ملف إكسل" [تراجع] [إعادة] [بحث واستبدال] - no [القائمة]; the search button opens
    the find panel (visibility VISIBLE after the tap)
  bottom bar attached false, height 0, endRoom 0
  edit mode: save button visible, child 0 of 6 on the top bar, drawn at x 28..174 of 1080, pill height 94
  word and deck bars: same two marks plus search, no save button, no bottom bar
  menu rows (5): إضافة إلى المفضلة | تغيير الاسم | مشاركة | خصائص المستند | إزالة من العناصر الحديثة
  recent row: [ملف وورد] "تقرير.docx" "Download/تقرير.docx" [خيارات الملف] - no star
  frames: /downloads/eq/chrome-0321-sheet.png, -sheet-edit.png, -word.png, -deck.png, -row.png, /downloads/menu-one-rename.png

Consequences reported with the build: the file menu (print, share, save copy, rename, PDF, merge, open another, export
copy) has no door on the reading screen; the tools panel has none since 0319; the edit-mode row (keyboard toggle, merge,
fill colour, font colour, bold, تم) went with the bar, so edit mode is left with back (which saves) or Enter.

Instrument note: the harness cannot place a purely Arabic line in that row - it reports a laid-out left of 1,048,394 px
for the name, so my row picture shows the path but not the name. The same row with a Latin name draws both lines, and
forcing the name's direction to LTR or LOCALE changes neither number, so this is the instrument, not the row.

Suite: 69 tests, 0 failures, three invocations.

## 0322 — a tap on the formula line opens the keyboard

He tested 0321 on his phone: the tap left the line live and no keyboard came up, and he added that the hint
"اكتب القيمة ثم Enter" is not a substitute for the keyboard.

Cause, and it was mine twice over. 0321 put the click listener on the frame around the line; the field inside it is the
view a finger lands on and it takes the touch itself, so the listener never ran. My harness proof used performClick on
the frame, which calls the listener directly and never exercises the dispatch a finger goes through - the instrument
agreed with the code instead of testing it.

The door now lives in the field: the value box overrides onTouchEvent, and in view mode a touch up on it starts editing
and the touch is consumed; in edit mode the touch is the field's own, so the caret moves exactly as before. The frame's
listener stays for the part of the line outside the field.

The keyboard ask: showInput now requests focus and calls showSoftInput now, on the next frame, and again at 150 ms and
450 ms, because the first ask can land before the field is attached or before the window has taken focus. Every ask is
counted (imeAsks), so the harness can report a number.

Proof (ValueBarTapTest, the touch dispatched to the view under the finger):
  before: editing false, keyboard asks 0, keyboard visible false
  after : editing true,  keyboard asks 1, keyboard visible true (the shadow of the real InputMethodManager reports the
          request, not the field's input type), field input type matching the cell's own kind
  a second tap while editing: still editing, no new ask, caret at the end - the line keeps behaving as a text field
  the field is 904x125 inside a 904x125 frame, so a finger on the line lands on the field, not beside it

Suite: 71 tests, 0 failures, three invocations (31 + 13 + 27).

## The cleaned tree for the main branch (in progress)

He asked for the dormant code to come out of 0322 and the result to go to main. Done and compiling (commit 1ae1b5e,
APK 1,035,607 bytes against 1,044,000):
  BarButtons.java and WordBar.java deleted; the floating pill and its four rows gone with the fields and plumbing only
  they used; fit to screen (toggleFit, fitItem, wordFitWidth) gone; the file menu (showMenu, runMenu, iconFor) and
  MenuRows' rows gone, MenuRows kept as copyFileName/baseOf/sizeText for the save box and the properties dialog;
  عرض الملف الأصلي gone with openOriginal; the floating bar's leftovers (floatingParams, applyEndRoom's bar branch,
  barInsetPx's bar fallback, the bar reports in the harness hooks) gone.

Still to do: the tools panel. Deleting ToolsPanel.java turns into 100 compile errors across MainActivity and PhoneFit
because its four tabs are woven through the activity. The way through is tab by tab: delete the tab builders and the
tools dialog, then prune each private method the compiler says is now unreferenced, until the build is clean; then the
harness audit tests that walk those tabs (SheetTabInventoryTest, WordTabAuditTest, WordTabTapTest, DeckTabInventoryTest,
DeckRibbonAuditTest, DeckWorkingControlsTest, SlideEditScreenTest, DesignTabTest, PlayTabTest) go with it.

## The tools panel came out too

He said the whole path goes, the panel included. Deleted ToolsPanel.java and the 97 methods in MainActivity whose names
are the panel's (the tools dialog, its strip, its four tabs, every row, tile, list and label builder, and the Word
variants), then the two harness hooks that opened it. What that cost in the tree: nothing that a live control needs
except four helpers the rest of the sheet still calls, which stay: toolRange (the marked range as a rectangle),
toolShownSet, toolShownDone and toolClearShown (screen-only look changes), and toolModelDone (the line after a model
change). PhoneFit.panelHeightPx went, since the panel was its only caller.

The harness audit tests that walked those tabs went with it: SheetTabInventoryTest, WordTabAuditTest, WordTabTapTest,
DeckTabInventoryTest, WordDarkModeTest, WordFindTest, WordFiveTest, WordInsertTest, WordInsertProbeTest, WordMenuTest,
WordPanelCaretTest, WordPaperTest, WordPdfTest, WordScrollTest, WordViewDataTabTest, and the three bar tests
(BottomBarTest, DeckBarTest, WordBarTest) and the two room tests (SheetBarRoomTest, SystemBarRoomTest), which measured
things that no longer exist.

Build: 990,551 bytes against 1,044,000 at 0322. Suite on the remaining tests: 24 tests, 0 failures, two invocations.
