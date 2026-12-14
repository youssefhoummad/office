package com.hyv.excelviewer.docx;

import com.hyv.excelviewer.FileGuard;
import com.hyv.excelviewer.WordTabs;
import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.EOFException;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.util.ArrayList;
import java.util.Collections;
import java.util.HashMap;
import java.util.HashSet;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.Set;
import java.util.zip.ZipEntry;
import java.util.zip.ZipException;
import java.util.zip.ZipInputStream;
import javax.xml.XMLConstants;
import javax.xml.parsers.DocumentBuilderFactory;
import org.w3c.dom.Document;
import org.w3c.dom.Element;
import org.w3c.dom.NamedNodeMap;
import org.w3c.dom.Node;

/**
 * Reads the text of a Word file (docx) for a read-only view: paragraphs with their heading level and bold or italic
 * flags, and tables as rows of cell texts. Only the main text part is read. Pictures in top-level paragraphs are read
 * with their paragraph, within a media budget; pictures inside tables, headers, footers and comments are left out.
 * Tracked deletions are dropped while insertions are shown as ordinary text.
 *
 * The file is never changed. It is read with the same safety rules as the spreadsheet reader: a DTD is refused in
 * UTF-8 and both UTF-16 byte orders, parts and total size are capped, and the parser does not expand entities.
 * Pure logic, so the host tests check it without an Android device.
 */
public final class DocxReader {
    private DocxReader() {
    }

    /** The most top-level paragraphs read from one file. */
    public static final int MAX_PARAGRAPHS = 20000;

    /** The most table rows read from one table. */
    public static final int MAX_TABLE_ROWS = 2000;

    /** The most cells read from one row. */
    public static final int MAX_CELLS_PER_ROW = 200;

    /** The most UTF-8 bytes of text read from the whole file. */
    public static final long MAX_TEXT_BYTES = 5L * 1024 * 1024;

    static final int MAX_PART_BYTES = 150 * 1024 * 1024;
    static final long MAX_TOTAL_BYTES = 150L * 1024 * 1024;
    static final int MAX_PARTS = 2000;

    /** The part of the zip file that holds the text of the document. */
    public static final String DOCUMENT_PART = "word/document.xml";
    private static final String STYLES_PART = "word/styles.xml";
    private static final String SETTINGS_PART = "word/settings.xml";
    private static final String WORKBOOK_PART = "xl/workbook.xml";
    private static final String NUMBERING_PART = "word/numbering.xml";
    private static final String COMMENTS_PREFIX = "word/comments";
    /** The part name prefixes of the notes and the page parts: footnotes1.xml, header2.xml and so on. */
    private static final String FOOTNOTES_PREFIX = "word/footnote";
    private static final String ENDNOTES_PREFIX = "word/endnote";
    /** The theme part holds the colour scheme and the fonts the styles and runs name. */
    private static final String THEME_PREFIX = "word/theme/";
    /** The indent keys a list level can set. A paragraph's own indents win over them. */
    private static final String[] LIST_INDENTS = {WordFormat.IND_LEFT, WordFormat.IND_RIGHT, WordFormat.IND_FIRST};

    /** Plain messages for the member. They are read out loud, so they stay in Arabic. */
    public static final String MSG_UNSUPPORTED = "هذه الصيغة غير مدعومة، جرّب ملف docx.";
    public static final String MSG_NOT_WORD = "هذا الملف ليس ملف وورد صالحا.";
    public static final String MSG_LOCKED = "هذا الملف مقفل بكلمة سر أو محمي، لا يمكن فتحه هنا.";
    public static final String MSG_UNSAFE = "هذا الملف يحتوي على تعليمات غير آمنة، لن يُفتح.";
    public static final String MSG_BROKEN = "تعذّر قراءة نص هذا الملف.";
    public static final String MSG_TOO_BIG = "هذا الملف كبير جدا.";
    public static final String MSG_CUT = "لم يتسع الملف للعرض كاملا، عُرض الجزء الذي يتسع فقط.";

    /** One block of the text: a paragraph (rows is null) or a table (text is null). */
    public static final class Block {
        /** The paragraph text, with tabs as tab characters and line breaks as new lines. Null for a table. */
        public final String text;
        /** 0 for body text, 1 to 3 for a heading taken from its style. */
        public final int heading;
        public final boolean bold;
        public final boolean italic;
        /** The table rows, each a list of cell texts. Null for a paragraph. */
        public final List<List<String>> rows;
        /** The pictures in this paragraph, in order. Empty for a table and for a paragraph without pictures. */
        public final List<DocxImages.Picture> pictures;
        /** 0 left, 1 centred, 2 right, 3 justified. Paragraphs only. */
        public final int align;
        /** Left indent in twips (1/20 of a point), 0 when none. */
        public final int indentTw;
        /** Text size of the first sized run in half points, 0 when the file does not give one. */
        public final int sizeHalfPt;
        /** The marker of a list item ("•", "1.", "b)"), "" for a numbered item with no marker, null when not a list item. */
        public final String listMarker;
        /** True when the paragraph starts a new page: a page break or section break before it, or "page break before". */
        public final boolean pageBreakBefore;
        /** Table column widths in twips. Empty for a paragraph or when the file gives no grid. */
        public final List<Integer> columnWidthsTw;
        /** The resolved paragraph formatting under the keys of WordFormat. Empty for a table. */
        public final Map<String, String> para;
        /** The runs of the paragraph with their own formatting, in order. Empty for a table. */
        public final List<Span> spans;
        /**
         * For each row, the number of grid columns each cell spans, one entry per child cell in the same order as the
         * row. Empty for a paragraph, and for a table read without spans.
         */
        public final List<List<Integer>> cellSpans;
        /** The look of a table: the grid colour, whether it draws no borders, and the fill of each cell. Null for a paragraph. */
        public final TableLook tableLook;
        /** The text columns of the section the block sits in (1 for a plain page). Set once the section is read. */
        public int cols = 1;
        /** The index of the section the block sits in, counted from 0 in the order the sections appear. */
        public int section;
        /** The gap between those columns in twips. */
        public int colGapTw = 720;
        /**
         * The footnotes and endnotes this paragraph refers to, in order, as the labels the file numbers them with. An
         * endnote's label is prefixed with "e". The page that carries the paragraph is the page whose foot carries
         * those notes, which is what the layout needs to put a footnote under its own page.
         */
        public List<String> noteLabels = Collections.emptyList();
        /** The drawn shapes and text boxes of the paragraph, shown under its text. Empty for none. */
        public List<DocxShapes.Shape> shapes = Collections.emptyList();
        /** 0 for an ordinary paragraph; 1 to 9 for an entry of a table of contents, at its own level. */
        public int tocLevel;
        /**
         * True when the paragraph carries a page break of its own: the flow goes on on a new page after it. A
         * paragraph that is only its own empty mark and carries one is laid out on the page the flow has reached,
         * never on a page of its own, as Word lays it.
         */
        public boolean pageBreakAfter;
        /** True when the paragraph ends its section and the next section starts on a new page. */
        public boolean sectionBreakAfter;
        /**
         * The pictures inside a table's cells: one list per row, one list per cell in that row, each holding the cell's
         * pictures in order. Empty for a paragraph, and for a table without pictures in its cells.
         */
        public List<List<List<DocxImages.Picture>>> cellPictures = Collections.emptyList();

        private Block(String text, int heading, boolean bold, boolean italic, List<List<String>> rows,
                List<DocxImages.Picture> pictures, int align, int indentTw, int sizeHalfPt, String listMarker,
                boolean pageBreakBefore, List<Integer> columnWidthsTw, Map<String, String> para, List<Span> spans,
                List<List<Integer>> cellSpans, TableLook tableLook) {
            this.text = text;
            this.heading = heading;
            this.bold = bold;
            this.italic = italic;
            this.rows = rows;
            this.pictures = pictures;
            this.align = align;
            this.indentTw = indentTw;
            this.sizeHalfPt = sizeHalfPt;
            this.listMarker = listMarker;
            this.pageBreakBefore = pageBreakBefore;
            this.columnWidthsTw = columnWidthsTw;
            this.para = para;
            this.spans = spans;
            this.cellSpans = cellSpans;
            this.tableLook = tableLook;
        }

        static Block paragraph(String text, int heading, boolean bold, boolean italic) {
            return paragraph(text, heading, bold, italic, Collections.<DocxImages.Picture>emptyList());
        }

        static Block paragraph(String text, int heading, boolean bold, boolean italic,
                List<DocxImages.Picture> pictures) {
            return paragraph(text, heading, bold, italic, pictures, 0, 0, 0, null, false);
        }

        static Block paragraph(String text, int heading, boolean bold, boolean italic,
                List<DocxImages.Picture> pictures, int align, int indentTw, int sizeHalfPt, String listMarker,
                boolean pageBreakBefore) {
            return paragraph(text, heading, bold, italic, pictures, align, indentTw, sizeHalfPt, listMarker,
                    pageBreakBefore, Collections.<String, String>emptyMap(), Collections.<Span>emptyList());
        }

        static Block paragraph(String text, int heading, boolean bold, boolean italic,
                List<DocxImages.Picture> pictures, int align, int indentTw, int sizeHalfPt, String listMarker,
                boolean pageBreakBefore, Map<String, String> para, List<Span> spans) {
            return new Block(text, heading, bold, italic, null, Collections.unmodifiableList(pictures), align,
                    indentTw, sizeHalfPt, listMarker, pageBreakBefore, Collections.<Integer>emptyList(),
                    Collections.unmodifiableMap(para), Collections.unmodifiableList(spans),
                    Collections.<List<Integer>>emptyList(), null);
        }

        static Block table(List<List<String>> rows) {
            return table(rows, Collections.<Integer>emptyList(), false);
        }

        static Block table(List<List<String>> rows, List<Integer> widths, boolean pageBreakBefore) {
            return table(rows, widths, pageBreakBefore, Collections.<List<Integer>>emptyList());
        }

        static Block table(List<List<String>> rows, List<Integer> widths, boolean pageBreakBefore,
                List<List<Integer>> cellSpans) {
            return table(rows, widths, pageBreakBefore, cellSpans, null);
        }

        static Block table(List<List<String>> rows, List<Integer> widths, boolean pageBreakBefore,
                List<List<Integer>> cellSpans, TableLook look) {
            return new Block(null, 0, false, false, Collections.unmodifiableList(rows),
                    Collections.<DocxImages.Picture>emptyList(), 0, 0, 0, null, pageBreakBefore,
                    Collections.unmodifiableList(widths), Collections.<String, String>emptyMap(),
                    Collections.<Span>emptyList(), Collections.unmodifiableList(cellSpans), look);
        }

        /**
         * The lines of a paragraph from start to end in its text, for the page a paragraph straddles, as Word breaks
         * it line by line. The first part keeps the first line indent, the list marker and the pictures; a
         * continuation starts flush, without them. A table never splits.
         */
        public static Block slice(Block b, int start, int end) {
            if (b == null || b.isTable() || b.text == null) return b;
            String text = b.text;
            start = Math.max(0, Math.min(start, text.length()));
            end = Math.max(start, Math.min(end, text.length()));
            List<Span> spans = new ArrayList<>();
            for (Span s : b.spans) {
                int a = Math.max(s.start, start);
                int z = Math.min(s.end, end);
                // A slice keeps the formula a span carries: dropping it here is what kept every equation from
                // ever reaching the page, because every paragraph is sliced before it is drawn.
                if (a < z) spans.add(new Span(a - start, z - start, s.format, s.math));
            }
            Map<String, String> para = new HashMap<>(b.para);
            if (start > 0) {
                // A first line indent opens the paragraph only; a hanging indent holds on every line.
                String first = para.get(WordFormat.IND_FIRST);
                if (first != null && !first.startsWith("-")) para.remove(WordFormat.IND_FIRST);
            }
            Block part = new Block(text.substring(start, end), b.heading, b.bold, b.italic, null,
                    start == 0 ? b.pictures : Collections.<DocxImages.Picture>emptyList(), b.align, b.indentTw,
                    b.sizeHalfPt, start == 0 ? b.listMarker : null, false, b.columnWidthsTw,
                    Collections.unmodifiableMap(para), Collections.unmodifiableList(spans),
                    Collections.<List<Integer>>emptyList(), null);
            part.cols = b.cols;
            part.colGapTw = b.colGapTw;
            if (start == 0) part.shapes = b.shapes;
            return part;
        }

        public boolean isTable() {
            return rows != null;
        }

        /**
         * The rows of a table from fromRow to toRow, for the page a table straddles, as Word breaks it row by row.
         * The first part keeps the page break flag; a continuation starts without it.
         */
        public static Block sliceRows(Block b, int fromRow, int toRow) {
            if (b == null || !b.isTable()) return b;
            int from = Math.max(0, Math.min(fromRow, b.rows.size()));
            int to = Math.max(from, Math.min(toRow, b.rows.size()));
            List<List<Integer>> spans = b.cellSpans.isEmpty() ? b.cellSpans
                    : new ArrayList<>(b.cellSpans.subList(Math.min(from, b.cellSpans.size()),
                            Math.min(to, b.cellSpans.size())));
            TableLook look = b.tableLook == null ? null : b.tableLook.sliceRows(from, to);
            Block part = new Block(null, 0, false, false,
                    Collections.unmodifiableList(new ArrayList<>(b.rows.subList(from, to))),
                    Collections.<DocxImages.Picture>emptyList(), 0, 0, 0, null,
                    from == 0 && b.pageBreakBefore, b.columnWidthsTw, Collections.<String, String>emptyMap(),
                    Collections.<Span>emptyList(), Collections.unmodifiableList(spans), look);
            if (!b.cellPictures.isEmpty()) {
                // The part keeps the pictures of the rows it shows, so a table cut by a page break keeps them.
                part.cellPictures = Collections.unmodifiableList(new ArrayList<>(
                        b.cellPictures.subList(Math.min(from, b.cellPictures.size()),
                                Math.min(to, b.cellPictures.size()))));
            }
            return part;
        }
    }

    /** A run of a paragraph with its own formatting. Start and end are offsets in the paragraph text. */
    public static final class Span {
        public final int start;
        public final int end;
        /** The resolved run formatting under the keys of WordFormat. */
        public final Map<String, String> format;
        /** The formula this span covers, or null for a run of words. The text still holds the formula's characters. */
        public final com.hyv.excelviewer.math.Omml.Node math;

        public Span(int start, int end, Map<String, String> format) {
            this(start, end, format, null);
        }

        public Span(int start, int end, Map<String, String> format, com.hyv.excelviewer.math.Omml.Node math) {
            this.start = start;
            this.end = end;
            this.format = Collections.unmodifiableMap(format);
            this.math = math;
        }
    }

    /**
     * The size and margins of the page, in twips (1/20 of a point). Defaults are A4 with 2.5 cm margins. The
     * background is the page colour of the file, as six hex digits, or null for none. The border colour and width
     * (in eighths of a point) are from the page borders of the file; the width is 0 when there is no border.
     */
    public static final class Page {
        public final int widthTw;
        public final int heightTw;
        public final int topTw;
        public final int bottomTw;
        public final int leftTw;
        public final int rightTw;
        public final String background;
        public final String borderColour;
        public final int borderEighthPt;
        /** How far the page border sits inside the page (or the text margin), in twips. */
        public final int borderSpaceTw;
        /** True when the file measures its page border from the page edge rather than from the text margin. */
        public final boolean borderFromPage;

        Page(int widthTw, int heightTw, int topTw, int bottomTw, int leftTw, int rightTw, String background,
                String borderColour, int borderEighthPt) {
            this(widthTw, heightTw, topTw, bottomTw, leftTw, rightTw, background, borderColour, borderEighthPt, 0, false);
        }

        Page(int widthTw, int heightTw, int topTw, int bottomTw, int leftTw, int rightTw, String background,
                String borderColour, int borderEighthPt, int borderSpaceTw, boolean borderFromPage) {
            this.widthTw = widthTw;
            this.heightTw = heightTw;
            this.topTw = topTw;
            this.bottomTw = bottomTw;
            this.leftTw = leftTw;
            this.rightTw = rightTw;
            this.background = background;
            this.borderColour = borderColour;
            this.borderEighthPt = borderEighthPt;
            this.borderSpaceTw = borderSpaceTw;
            this.borderFromPage = borderFromPage;
        }

        /** The page the reader uses when the file gives no size. */
        public static Page standard() {
            return new Page(11906, 16838, 1440, 1440, 1440, 1440, null, null, 0);
        }
    }

    /** The blocks of the document in reading order. Truncated is true when a limit cut the text short. */
    /** A header or a footer: its text, the pictures it draws, and whether it carries the page number. */
    public static final class Edge {
        public final String text;
        public final boolean pageField;
        public final List<DocxImages.Picture> pictures;
        /** The drawn shapes of the header or footer: a rule, a box or a logo the edge draws itself. */
        public final List<DocxShapes.Shape> shapes;
        /** The colour the file gives the edge's own text, as six hex digits, or null when it gives none. */
        public final String textColour;
        /** The size of the edge's own text in points, or 0 when the file gives none. */
        public final float textSizePt;
        /** True when the file right-aligns the edge's text, which is what a right-to-left header does. */
        public final boolean textRight;
        /** How many runs of the edge's own text were read: more than one means the edge is not one plain line. */
        public final int textRuns;

        Edge(String text, boolean pageField, List<DocxImages.Picture> pictures, List<DocxShapes.Shape> shapes) {
            this(text, pageField, pictures, shapes, null, 0f, false, 0);
        }

        Edge(String text, boolean pageField, List<DocxImages.Picture> pictures, List<DocxShapes.Shape> shapes,
                String textColour, float textSizePt, boolean textRight, int textRuns) {
            this.textColour = textColour;
            this.textSizePt = textSizePt;
            this.textRight = textRight;
            this.textRuns = textRuns;
            this.text = text;
            this.pageField = pageField;
            this.pictures = pictures == null ? Collections.<DocxImages.Picture>emptyList()
                    : Collections.unmodifiableList(pictures);
            this.shapes = shapes == null ? Collections.<DocxShapes.Shape>emptyList()
                    : Collections.unmodifiableList(shapes);
        }

        /** An edge the file does not write. */
        public static final Edge NONE = new Edge(null, false, null, null);

        /** True when there is nothing to draw for this edge. */
        public boolean isEmpty() {
            return (text == null || text.isEmpty()) && pictures.isEmpty() && shapes.isEmpty() && !pageField;
        }
    }

    public static final class Content {
        public final List<Block> blocks;
        public final boolean truncated;
        public final Page page;
        /**
         * The page of every section of the file, in order. Each block names its own section in
         * {@link Block#section}, so a page is laid out with the size and margins of the section it belongs to.
         */
        public final List<Page> sectionPages;
        /** The footnote and endnote texts in their numbered order; empty when the file has none. */
        public final List<String> footnotes;
        /** The size of each footnote's own text in points, 0 where the note gives none. */
        public final List<Float> footnoteSizes;
        /** True for a footnote that reads right to left, and its own alignment (0 left, 1 centred, 2 right). */
        public final List<Boolean> footnoteRtl;
        public final List<Integer> footnoteAligns;
        /** Each footnote's own first-line indent in twips: how far Word draws the note and its rule inside the column. */
        public final List<Integer> footnoteFirsts;
        public final List<String> endnotes;
        /** The text of the default header and footer, or null when the file has none. */
        public final String headerText;
        public final String footerText;
        /** True when the header or footer holds a page number field: the view draws the sheet's number there. */
        public final boolean headerPage;
        public final boolean footerPage;
        /** The visible bookmarks of the file, in order, each with the block it sits on. Hidden names ("_…") are left out. */
        public final List<Bookmark> bookmarks;
        /** The comment texts in their numbered order; empty when the file has none. */
        public final List<String> comments;
        /** The gap between the default tab stops of the file, in twips (720 when the file does not say). */
        public final int defaultTabTw;
        /** The header and the footer the file shows on its pages, with their pictures. */
        public final Edge headerEdge;
        public final Edge footerEdge;
        /** The header and the footer of the first page, when the file gives the first page its own. */
        public final Edge headerFirstEdge;
        public final Edge footerFirstEdge;
        /** True when the file asks for a different header and footer on its first page. */
        public final boolean titlePage;
        /**
         * The header and the footer of every section, in the order of {@link #sectionPages}. A section that writes
         * none holds {@link Edge#NONE}: its pages carry no header or footer at all, which is what فوائد's cover does.
         */
        public final List<Edge> sectionHeaders;
        public final List<Edge> sectionFooters;
        public final List<Edge> sectionHeadersFirst;
        public final List<Edge> sectionFootersFirst;
        /** True for a section that asks for a different header and footer on its first page. */
        public final List<Boolean> sectionTitlePage;
        /**
         * True when the file's own settings keep a paragraph's space before at the top of a page. Word drops that
         * space at a page top unless the file turns the dropping off, so a file that carries the flag is drawn with
         * the gap its paragraphs ask for and every other file starts its pages at the text.
         */
        public final boolean keepTopSpacing;

        private Content(List<Block> blocks, boolean truncated, Page page, List<Page> sectionPages,
                List<String> footnotes, List<Float> footnoteSizes, List<Boolean> footnoteRtl,
                List<Integer> footnoteAligns, List<Integer> footnoteFirsts,
                List<String> endnotes, String headerText, boolean headerPage, String footerText, boolean footerPage,
                List<Bookmark> bookmarks, List<String> comments, int defaultTabTw, Edge headerEdge,
                Edge footerEdge, Edge headerFirstEdge, Edge footerFirstEdge, boolean titlePage,
                boolean keepTopSpacing, List<Edge> sectionHeaders, List<Edge> sectionFooters,
                List<Edge> sectionHeadersFirst, List<Edge> sectionFootersFirst, List<Boolean> sectionTitlePage) {
            this.blocks = Collections.unmodifiableList(blocks);
            this.truncated = truncated;
            this.page = page;
            this.sectionPages = sectionPages == null ? Collections.<Page>emptyList()
                    : Collections.unmodifiableList(sectionPages);
            this.footnotes = Collections.unmodifiableList(footnotes);
            this.footnoteSizes = Collections.unmodifiableList(footnoteSizes == null
                    ? Collections.<Float>emptyList() : footnoteSizes);
            this.footnoteRtl = Collections.unmodifiableList(footnoteRtl == null
                    ? Collections.<Boolean>emptyList() : footnoteRtl);
            this.footnoteAligns = Collections.unmodifiableList(footnoteAligns == null
                    ? Collections.<Integer>emptyList() : footnoteAligns);
            this.footnoteFirsts = Collections.unmodifiableList(footnoteFirsts == null
                    ? Collections.<Integer>emptyList() : footnoteFirsts);
            this.endnotes = Collections.unmodifiableList(endnotes);
            this.headerText = headerText;
            this.footerText = footerText;
            this.headerPage = headerPage;
            this.footerPage = footerPage;
            this.bookmarks = Collections.unmodifiableList(bookmarks);
            this.comments = Collections.unmodifiableList(comments);
            this.defaultTabTw = defaultTabTw;
            this.headerEdge = headerEdge == null ? Edge.NONE : headerEdge;
            this.footerEdge = footerEdge == null ? Edge.NONE : footerEdge;
            this.headerFirstEdge = headerFirstEdge == null ? Edge.NONE : headerFirstEdge;
            this.footerFirstEdge = footerFirstEdge == null ? Edge.NONE : footerFirstEdge;
            this.titlePage = titlePage;
            this.keepTopSpacing = keepTopSpacing;
            this.sectionHeaders = sectionHeaders == null ? Collections.<Edge>emptyList()
                    : Collections.unmodifiableList(sectionHeaders);
            this.sectionFooters = sectionFooters == null ? Collections.<Edge>emptyList()
                    : Collections.unmodifiableList(sectionFooters);
            this.sectionHeadersFirst = sectionHeadersFirst == null ? Collections.<Edge>emptyList()
                    : Collections.unmodifiableList(sectionHeadersFirst);
            this.sectionFootersFirst = sectionFootersFirst == null ? Collections.<Edge>emptyList()
                    : Collections.unmodifiableList(sectionFootersFirst);
            this.sectionTitlePage = sectionTitlePage == null ? Collections.<Boolean>emptyList()
                    : Collections.unmodifiableList(sectionTitlePage);
        }

        /** The header a page of this section carries: its own, and none when the section writes none. */
        public Edge headerOf(int section) {
            if (section < 0 || section >= sectionHeaders.size()) return headerEdge;
            return sectionHeaders.get(section);
        }

        /** The footer a page of this section carries, or none when the section writes none. */
        public Edge footerOf(int section) {
            if (section < 0 || section >= sectionFooters.size()) return footerEdge;
            return sectionFooters.get(section);
        }

        /** The header the first page of this section carries when it asks for one of its own. */
        public Edge headerFirstOf(int section) {
            if (section < 0 || section >= sectionHeadersFirst.size()) return headerFirstEdge;
            return sectionHeadersFirst.get(section);
        }

        /** The footer the first page of this section carries when it asks for one of its own. */
        public Edge footerFirstOf(int section) {
            if (section < 0 || section >= sectionFootersFirst.size()) return footerFirstEdge;
            return sectionFootersFirst.get(section);
        }

        /** True when this section gives its first page a header and a footer of its own. */
        public boolean titlePageOf(int section) {
            if (section < 0 || section >= sectionTitlePage.size()) return titlePage;
            return Boolean.TRUE.equals(sectionTitlePage.get(section));
        }
    }

    /** The look of a table as the file writes it: grid colour, borderless flag, and the fill of each cell. */
    public static final class TableLook {
        /** The grid colour as six hex digits, or null for the default line colour. */
        public final String border;
        /** True when the file turns every table border off: the table draws no grid. */
        public final boolean none;
        /** The background of each cell, row by row, as six hex digits or null; may be shorter than the rows. */
        public final List<List<String>> fills;
        /** The cells whose own borders are all off, row by row; may be shorter than the rows. */
        public final List<List<Boolean>> borderless;
        /** True when the file lays the table out right to left: its first column stands on the right, as Word shows it. */
        public final boolean rtl;
        /** The grid colour of each cell where a table style gives it one, row by row; may be shorter than the rows. */
        public final List<List<String>> lines;
        /**
         * The width of each cell's own grid lines in half points, row by row; may be shorter than the rows. Zero means
         * the cell writes no width and takes the table's, and {@link #borderHalfPt} holds that one.
         */
        public final List<List<Integer>> lineWidths;
        /** The table's own grid width in half points, 0 when the file gives none. */
        public final int borderHalfPt;

        TableLook(String border, boolean none, List<List<String>> fills, List<List<Boolean>> borderless) {
            this(border, none, fills, borderless, false);
        }

        TableLook(String border, boolean none, List<List<String>> fills, List<List<Boolean>> borderless,
                boolean rtl) {
            this(border, none, fills, borderless, rtl, null, null, 0);
        }

        TableLook(String border, boolean none, List<List<String>> fills, List<List<Boolean>> borderless,
                boolean rtl, List<List<String>> lines) {
            this(border, none, fills, borderless, rtl, lines, null, 0);
        }

        TableLook(String border, boolean none, List<List<String>> fills, List<List<Boolean>> borderless,
                boolean rtl, List<List<String>> lines, List<List<Integer>> lineWidths, int borderHalfPt) {
            this.border = border;
            this.none = none;
            this.fills = fills;
            this.borderless = borderless;
            this.rtl = rtl;
            this.lines = lines;
            this.lineWidths = lineWidths;
            this.borderHalfPt = borderHalfPt;
        }

        /**
         * The width of the grid line the cell (r, c) draws, in half points: the cell's own when it writes one, else the
         * table's, else Word's default half point line. A caller turns it into pixels at the view's zoom.
         */
        public int lineHalfPt(int r, int c) {
            if (lineWidths != null && r < lineWidths.size() && lineWidths.get(r) != null
                    && c < lineWidths.get(r).size()) {
                Integer own = lineWidths.get(r).get(c);
                if (own != null && own > 0) return own;
            }
            return borderHalfPt > 0 ? borderHalfPt : 4;
        }

        /** The grid colour the style gives the cell (r, c), or null for the table's own colour. */
        public String line(int r, int c) {
            if (lines == null || r >= lines.size() || c >= lines.get(r).size()) return null;
            return lines.get(r).get(c);
        }

        /** The fill of the cell (r, c), or null. */
        public String fill(int r, int c) {
            if (fills == null || r >= fills.size() || c >= fills.get(r).size()) return null;
            return fills.get(r).get(c);
        }

        /** True when the cell (r, c) draws no borders. */
        public boolean borderless(int r, int c) {
            if (borderless == null || r >= borderless.size() || c >= borderless.get(r).size()) return false;
            return borderless.get(r).get(c);
        }

        /** The look of the rows from fromRow to toRow, for a table a page break cuts. */
        public TableLook sliceRows(int fromRow, int toRow) {
            List<List<String>> f = fills == null ? null
                    : new ArrayList<>(fills.subList(Math.min(fromRow, fills.size()), Math.min(toRow, fills.size())));
            List<List<Boolean>> b = borderless == null ? null
                    : new ArrayList<>(borderless.subList(Math.min(fromRow, borderless.size()),
                            Math.min(toRow, borderless.size())));
            List<List<Integer>> w = lineWidths == null ? null
                    : new ArrayList<>(lineWidths.subList(Math.min(fromRow, lineWidths.size()),
                            Math.min(toRow, lineWidths.size())));
            return new TableLook(border, none, f, b, rtl, null, w, borderHalfPt);
        }
    }

    /** A bookmark of the file: its name and the block (paragraph or table) it marks, zero based. */
    public static final class Bookmark {
        public final String name;
        public final int block;

        Bookmark(String name, int block) {
            this.name = name;
            this.block = block;
        }
    }

    /**
     * True when the bytes are a zip file with a Word text part and no spreadsheet part. Used to recognise a Word file
     * by its content, not only by its name.
     */
    public static boolean isDocx(byte[] data) {
        if (data == null || FileGuard.isOle(data)) return false;
        boolean word = false;
        try (ZipInputStream zin = new ZipInputStream(new ByteArrayInputStream(data))) {
            ZipEntry e;
            int count = 0;
            while ((e = zin.getNextEntry()) != null && count++ < MAX_PARTS) {
                String name = e.getName();
                if (WORKBOOK_PART.equals(name)) return false;
                if (DOCUMENT_PART.equals(name)) word = true;
            }
        } catch (IOException ex) {
            return false;
        }
        return word;
    }

    /** Reads the text of a docx file. Throws an IOException whose message is a plain Arabic sentence when it cannot. */
    public static Content read(byte[] data) throws IOException {
        if (data == null || data.length < 4) throw new IOException(MSG_NOT_WORD);
        if (FileGuard.isOle(data)) throw new IOException(MSG_LOCKED);
        Map<String, byte[]> parts = new HashMap<>();
        Map<String, byte[]> media = new HashMap<>();
        Set<String> skipped = new HashSet<>();
        long total = 0;
        long mediaBytes = 0;
        int count = 0;
        try (ZipInputStream zin = new ZipInputStream(new ByteArrayInputStream(data))) {
            ZipEntry e;
            while ((e = zin.getNextEntry()) != null) {
                if (++count > MAX_PARTS) throw new IOException(MSG_TOO_BIG);
                if (e.isDirectory()) continue;
                ByteArrayOutputStream bo = new ByteArrayOutputStream();
                byte[] buf = new byte[8192];
                int n;
                while ((n = zin.read(buf)) > 0) {
                    if (bo.size() + n > MAX_PART_BYTES || total + bo.size() + n > MAX_TOTAL_BYTES) {
                        throw new IOException(MSG_TOO_BIG);
                    }
                    bo.write(buf, 0, n);
                }
                total += bo.size();
                String name = e.getName();
                // Every xml part under word/ is captured: the relationships name the parts, not fixed paths.
                // The relationships kept beside a part are read too, so a header can find its own pictures.
                if (DocxImages.REL_PART.equals(name) || name.startsWith("word/")
                        && (name.endsWith(".xml") || name.endsWith(".rels"))) {
                    parts.put(name, bo.toByteArray());
                } else if (name.startsWith(DocxImages.MEDIA_PREFIX)) {
                    // Media is kept in zip order until the budget is spent; the rest only lets their pictures say so.
                    if (DocxImages.keepsMedia(mediaBytes, bo.size())) {
                        media.put(name, bo.toByteArray());
                        mediaBytes += bo.size();
                    } else {
                        skipped.add(name);
                    }
                }
            }
        } catch (ZipException | EOFException ex) {
            throw new IOException(MSG_NOT_WORD, ex);
        }
        // Bytes that are not a zip file give no entries at all.
        if (count == 0) throw new IOException(MSG_NOT_WORD);
        Map<String, String> rels;
        Map<String, String> types;
        try {
            rels = DocxImages.relations(parts.get(DocxImages.REL_PART));
            types = relTypes(parts.get(DocxImages.REL_PART));
        } catch (IOException ex) {
            // A risky relationship part refuses the file; a damaged one only loses its pictures.
            if (MSG_UNSAFE.equals(ex.getMessage())) throw ex;
            rels = new HashMap<>();
            types = new HashMap<>();
        }
        byte[] doc = parts.get(DOCUMENT_PART);
        if (doc == null) throw new IOException(MSG_UNSUPPORTED);
        // The related parts follow the relationships of the document; the usual names are the fallback.
        byte[] stylesPart = partOf(parts, types, "styles", STYLES_PART);
        Map<String, Integer> levels = styleLevels(stylesPart);
        Theme theme = themeOf(parts, types);
        WordStyles formats = styleFormats(stylesPart, theme);
        ListNumbers numbers = new ListNumbers(numberings(partOf(parts, types, "numbering", NUMBERING_PART)));
        Element body;
        Element root;
        try {
            Document xml = parseXml(doc);
            root = xml.getDocumentElement();
            body = firstNamed(root, "body");
        } catch (RuntimeException ex) {
            throw new IOException(MSG_BROKEN, ex);
        }
        if (body == null) throw new IOException(MSG_BROKEN);
        Notes foot = notesPart(parts, types, "footnotes", FOOTNOTES_PREFIX, formats);
        Notes end = notesPart(parts, types, "endnotes", ENDNOTES_PREFIX, formats);
        Notes com = notesPart(parts, types, "comments", COMMENTS_PREFIX, "comment", formats);
        Walker w = new Walker(levels, formats, rels, media, skipped, numbers, foot.labels, end.labels, com.labels,
                theme, parts);
        try {
            w.body(body);
            Element lastSect = firstNamed(body, "sectPr");
            if (lastSect != null) w.closeSection(lastSect);
        } catch (RuntimeException ex) {
            throw new IOException(MSG_BROKEN, ex);
        }
        // The header and the footer of the pages, and the ones the first page takes when the file gives it its own.
        List<Element> sects = sectionProps(body);
        Element lastSect = sects.isEmpty() ? null : sects.get(sects.size() - 1);
        boolean titlePage = lastSect != null && onOff(firstNamed(lastSect, "titlePg"), false);
        int[] shownEdge = {0};
        Set<String> skippedEdge = new HashSet<>();
        Edge head = pagePart(body, rels, parts, media, skippedEdge, shownEdge, true, "default", formats);
        Edge foot2 = pagePart(body, rels, parts, media, skippedEdge, shownEdge, false, "default", formats);
        Edge headFirst = titlePage
                ? pagePart(body, rels, parts, media, skippedEdge, shownEdge, true, "first", formats) : Edge.NONE;
        Edge footFirst = titlePage
                ? pagePart(body, rels, parts, media, skippedEdge, shownEdge, false, "first", formats) : Edge.NONE;
        // Each section carries its own header and footer, or none at all: فوائد's first two sections write neither, so
        // its cover has no header, while its third writes the pair the rest of the pages show. The single edges above
        // stay for the callers that do not know which page they are drawing.
        List<Edge> secHead = new ArrayList<>();
        List<Edge> secFoot = new ArrayList<>();
        List<Edge> secHeadFirst = new ArrayList<>();
        List<Edge> secFootFirst = new ArrayList<>();
        List<Boolean> secTitle = new ArrayList<>();
        for (Element sect : sects) {
            boolean tp = onOff(firstNamed(sect, "titlePg"), false);
            DocxReader.Edge sh = pagePartOf(sect, rels, parts, media, skippedEdge, shownEdge, true, "default", formats);
            DocxReader.Edge sf = pagePartOf(sect, rels, parts, media, skippedEdge, shownEdge, false, "default", formats);
            if (System.getProperty("word.edgeprobe") != null) {
                System.out.println("SEC | head \"" + sh.text + "\" empty " + sh.isEmpty()
                        + " | foot \"" + sf.text + "\" empty " + sf.isEmpty()
                        + " | ridH " + edgeRef(sect, true, "default") + " ridF " + edgeRef(sect, false, "default")
                        + " | sameAsBody " + (sect == (sects.isEmpty() ? null : sects.get(0)))
                        + " | sects " + sects.size());
            }
            secHead.add(sh);
            secFoot.add(sf);
            secHeadFirst.add(tp ? pagePartOf(sect, rels, parts, media, skippedEdge, shownEdge, true, "first", formats)
                    : Edge.NONE);
            secFootFirst.add(tp ? pagePartOf(sect, rels, parts, media, skippedEdge, shownEdge, false, "first", formats)
                    : Edge.NONE);
            secTitle.add(tp);
        }
        boolean showBackground = showsBackground(partOf(parts, types, "settings", SETTINGS_PART));
        // A file that asks for its gutter at the top of the page adds it to the top margin of every section that
        // carries one, so the text and the objects anchored to the margin both start lower. The side gutter is a
        // declared unknown: no file here shows it moving anything, so it is left unread rather than guessed at.
        byte[] settingsPart = partOf(parts, types, "settings", SETTINGS_PART);
        boolean gutterTop = gutterAtTop(settingsPart);
        boolean keepTop = keepsTopSpacing(settingsPart);
        return new Content(w.blocks, w.truncated,
                pageOf(body, root, theme, showBackground, gutterTop),
                pagesOf(body, root, theme, showBackground, gutterTop),
                foot.texts, foot.sizes, foot.rtl, foot.aligns, foot.firsts, end.texts, head.text, head.pageField, foot2.text, foot2.pageField, w.bookmarks,
                com.texts, defaultTabTwips(settingsPart),
                head, foot2, headFirst, footFirst, titlePage, keepTop,
                secHead, secFoot, secHeadFirst, secFootFirst, secTitle);
    }

    /** The gap between the default tab stops, from the file's settings, or half an inch when it does not say. */
    static int defaultTabTwips(byte[] settings) {
        if (settings == null) return WordTabs.DEFAULT_TWIPS;
        try {
            Element root = parseXml(settings).getDocumentElement();
            return intOf(attrOf(root, "defaultTabStop", "val"), 1, 20000, WordTabs.DEFAULT_TWIPS);
        } catch (IOException | RuntimeException ex) {
            return WordTabs.DEFAULT_TWIPS;
        }
    }

    /** The relationship types of the document part by their tail ("styles", "image", …), each with its part name. */
    private static Map<String, String> relTypes(byte[] rels) throws IOException {
        Map<String, String> out = new HashMap<>();
        if (rels == null) return out;
        org.w3c.dom.Document doc = parseXml(rels);
        org.w3c.dom.NodeList list = doc.getElementsByTagNameNS("*", "Relationship");
        for (int i = 0; i < list.getLength(); i++) {
            Element r = (Element) list.item(i);
            String type = r.getAttribute("Type");
            if (type == null || "External".equalsIgnoreCase(r.getAttribute("TargetMode"))) continue;
            String name = DocxImages.resolveTarget(r.getAttribute("Target"));
            if (!name.isEmpty()) out.putIfAbsent(type.substring(type.lastIndexOf('/') + 1), name);
        }
        return out;
    }

    /** The part a relationship names, or the fixed-name part when the relationship says nothing. */
    private static byte[] partOf(Map<String, byte[]> parts, Map<String, String> types, String tail, String fixed) {
        String name = types.get(tail);
        if (name != null && parts.containsKey(name)) return parts.get(name);
        return fixed == null ? null : parts.get(fixed);
    }

    /** True when the settings of the file ask Word to draw the page colour; false when the part says no or is bad. */
    private static boolean showsBackground(byte[] settings) {
        if (settings == null) return false;
        try {
            Element root = parseXml(settings).getDocumentElement();
            return flagOn(root, "displayBackgroundShape");
        } catch (IOException | RuntimeException ex) {
            return false;
        }
    }

    /**
     * True when the file's settings keep the space before a paragraph that lands at the top of a page. Word drops
     * that space by default, and only a setting that turns the dropping off changes it: suppressTopSpacing, the older
     * switch that keeps the gap. A file that carries it is drawn with its paragraphs' own gap at the page top.
     */
    private static boolean keepsTopSpacing(byte[] settings) {
        if (settings == null) return false;
        try {
            Element root = parseXml(settings).getDocumentElement();
            return flagOn(root, "suppressTopSpacing");
        } catch (IOException | RuntimeException ex) {
            return false;
        }
    }

    /** True when the file's settings put the gutter at the top of the page instead of the binding edge. */
    private static boolean gutterAtTop(byte[] settings) {
        if (settings == null) return false;
        try {
            Element root = parseXml(settings).getDocumentElement();
            return flagOn(root, "gutterAtTop");
        } catch (IOException | RuntimeException ex) {
            return false;
        }
    }

    /** The theme of the file, from the part its relationship names or its first theme part; empty when unreadable. */
    private static Theme themeOf(Map<String, byte[]> parts, Map<String, String> types) {
        String named = types.get("theme");
        byte[] first = named != null ? parts.get(named) : null;
        if (first == null) {
            for (Map.Entry<String, byte[]> e : parts.entrySet()) {
                if (e.getKey().startsWith(THEME_PREFIX) && e.getKey().endsWith(".xml")) {
                    first = e.getValue();
                    break;
                }
            }
        }
        if (first == null) return Theme.EMPTY;
        try {
            return Theme.parse(first);
        } catch (IOException | RuntimeException ex) {
            return Theme.EMPTY;
        }
    }

    /**
     * The document theme: the colour scheme and the fonts a run or a style can name instead of writing a colour or a
     * font out. A theme colour can be shaded (darkened) or tinted (lightened) by a factor out of 255, as Word does.
     */
    static final class Theme {
        static final Theme EMPTY = new Theme(Collections.<String, String>emptyMap(), null, null, null, null);
        final Map<String, String> colours;
        final String major;
        final String minor;
        final String majorArab;
        final String minorArab;

        private Theme(Map<String, String> colours, String major, String minor, String majorArab, String minorArab) {
            this.colours = colours;
            this.major = major;
            this.minor = minor;
            this.majorArab = majorArab;
            this.minorArab = minorArab;
        }

        static Theme parse(byte[] part) throws IOException {
            Element root = parseXml(part).getDocumentElement();
            Map<String, String> colours = new HashMap<>();
            Element scheme = deep(root, "clrScheme");
            if (scheme != null) {
                for (Element c : DocxTree.children(scheme)) {
                    String n = c.getLocalName();
                    Element srgb = firstNamed(c, "srgbClr");
                    Element sys = firstNamed(c, "sysClr");
                    String hex = WordFormat.hex(srgb != null ? attr(srgb, "val")
                            : sys != null ? attr(sys, "lastClr") : null);
                    if (n == null || hex == null) continue;
                    colours.put(n, hex);
                    if ("dk1".equals(n)) { colours.put("dark1", hex); colours.put("text1", hex); }
                    if ("lt1".equals(n)) { colours.put("light1", hex); colours.put("background1", hex); }
                    if ("dk2".equals(n)) { colours.put("dark2", hex); colours.put("text2", hex); }
                    if ("lt2".equals(n)) { colours.put("light2", hex); colours.put("background2", hex); }
                    if ("hlink".equals(n)) colours.put("hyperlink", hex);
                    if ("folHlink".equals(n)) colours.put("followedHyperlink", hex);
                }
            }
            Element fonts = deep(root, "fontScheme");
            String major = null, minor = null, majorArab = null, minorArab = null;
            if (fonts != null) {
                for (Element f : DocxTree.children(fonts)) {
                    boolean isMajor = "majorFont".equals(f.getLocalName());
                    if (!isMajor && !"minorFont".equals(f.getLocalName())) continue;
                    Element latin = firstNamed(f, "latin");
                    String face = latin == null ? null : attr(latin, "typeface");
                    String arab = null;
                    for (Element sf : DocxTree.children(f)) {
                        if ("font".equals(sf.getLocalName()) && "Arab".equals(attr(sf, "script"))) {
                            arab = attr(sf, "typeface");
                        }
                    }
                    if (isMajor) { major = face; majorArab = arab; } else { minor = face; minorArab = arab; }
                }
            }
            return new Theme(colours, major, minor, majorArab, minorArab);
        }

        /** The theme colour by its Word name, shaded or tinted when the run asks for it, or null when unknown. */
        String colour(String name, String shade, String tint) {
            String hex = name == null ? null : colours.get(name);
            if (hex == null) return null;
            int v = Integer.parseInt(hex, 16);
            int r = (v >> 16) & 255, g = (v >> 8) & 255, b = v & 255;
            Integer s = hexByte(shade);
            if (s != null) {
                r = r * s / 255; g = g * s / 255; b = b * s / 255;
            }
            Integer t = hexByte(tint);
            if (t != null) {
                r = r + (255 - r) * (255 - t) / 255;
                g = g + (255 - g) * (255 - t) / 255;
                b = b + (255 - b) * (255 - t) / 255;
            }
            return String.format(java.util.Locale.ROOT, "%02X%02X%02X", r, g, b);
        }

        /** The font a theme attribute ("minorHAnsi", "majorCS", …) names, or null when the theme does not say. */
        String fontName(String themeAttr) {
            if (themeAttr == null) return null;
            boolean arab = themeAttr.endsWith("CS") || themeAttr.endsWith("Bidi");
            if (themeAttr.startsWith("major")) return arab && majorArab != null ? majorArab : major;
            if (themeAttr.startsWith("minor")) return arab && minorArab != null ? minorArab : minor;
            return null;
        }

        private static Integer hexByte(String v) {
            if (v == null || v.trim().length() != 2) return null;
            try {
                return Integer.parseInt(v.trim(), 16);
            } catch (NumberFormatException ex) {
                return null;
            }
        }

        /** The first descendant with the local name, depth first, or null. */
        private static Element deep(Element e, String name) {
            if (name.equals(e.getLocalName())) return e;
            for (Element c : DocxTree.children(e)) {
                Element hit = deep(c, name);
                if (hit != null) return hit;
            }
            return null;
        }
    }
    /** The first footnotes or endnotes part with the given name prefix; empty when the file has none. */
    private static Notes notesPart(Map<String, byte[]> parts, Map<String, String> types, String tail,
            String prefix, WordStyles formats) {
        return notesPart(parts, types, tail, prefix, null, formats);
    }

    /** The notes of one kind: the part the relationship names, or the first part under the fixed prefix. */
    private static Notes notesPart(Map<String, byte[]> parts, Map<String, String> types, String tail,
            String prefix, String element, WordStyles formats) {
        byte[] part = partOf(parts, types, tail, null);
        if (part == null) {
            for (Map.Entry<String, byte[]> e : parts.entrySet()) {
                if (e.getKey().startsWith(prefix) && e.getKey().endsWith(".xml")) {
                    part = e.getValue();
                    break;
                }
            }
        }
        if (part == null) return Notes.EMPTY;
        try {
            return Notes.parse(part, element, formats);
        } catch (IOException | RuntimeException ex) {
            return Notes.EMPTY;
        }
    }

    /** The notes of a footnotes or endnotes part; empty when the part cannot be read. */
    static Notes notesPart(byte[] part) {
        try {
            return Notes.parse(part);
        } catch (IOException | RuntimeException ex) {
            return Notes.EMPTY;
        }
    }

    /** The footnotes or endnotes of the file: the label each id shows, and the note texts in their numbered order. */
    static final class Notes {
        static final Notes EMPTY = new Notes(Collections.<String, String>emptyMap(), Collections.<String>emptyList(),
                Collections.<Float>emptyList(), Collections.<Boolean>emptyList(), Collections.<Integer>emptyList(),
                Collections.<Integer>emptyList());
        final Map<String, String> labels;
        final List<String> texts;
        /** Each note's own text size in points, 0 when the note gives none and takes it from its style. */
        final List<Float> sizes;
        /** True for a note that reads right to left: its own bidi, or its words are Arabic or Hebrew. */
        final List<Boolean> rtl;
        /** Each note's own alignment: 0 left, 1 centred, 2 right. */
        final List<Integer> aligns;
        /**
         * Each note's own first-line indent in twips, from the note's paragraph through its style. Word draws the note
         * and its separator rule that far in from the start edge of the page's text column, so a note that inherits
         * the body style's first-line indent sits inside the column rather than on its edge.
         */
        final List<Integer> firsts;

        private Notes(Map<String, String> labels, List<String> texts) {
            this(labels, texts, Collections.<Float>emptyList());
        }

        private Notes(Map<String, String> labels, List<String> texts, List<Float> sizes) {
            this(labels, texts, sizes, Collections.<Boolean>emptyList(), Collections.<Integer>emptyList());
        }

        private Notes(Map<String, String> labels, List<String> texts, List<Float> sizes, List<Boolean> rtl,
                List<Integer> aligns) {
            this(labels, texts, sizes, rtl, aligns, Collections.<Integer>emptyList());
        }

        private Notes(Map<String, String> labels, List<String> texts, List<Float> sizes, List<Boolean> rtl,
                List<Integer> aligns, List<Integer> firsts) {
            this.labels = labels;
            this.texts = texts;
            this.sizes = sizes;
            this.rtl = rtl;
            this.aligns = aligns;
            this.firsts = firsts;
        }

        static Notes parse(byte[] part) throws IOException {
            return parse(part, null, null);
        }

        static Notes parse(byte[] part, String element) throws IOException {
            return parse(part, element, null);
        }

        /** The entries of a notes part: footnotes and endnotes by default, or the given element ("comment"). */
        static Notes parse(byte[] part, String element, WordStyles formats) throws IOException {
            Element root = parseXml(part).getDocumentElement();
            Map<String, String> labels = new LinkedHashMap<>();
            List<String> texts = new ArrayList<>();
            List<Float> sizes = new ArrayList<>();
            List<Boolean> rtls = new ArrayList<>();
            List<Integer> aligns = new ArrayList<>();
            List<Integer> firsts = new ArrayList<>();
            for (Element note : DocxTree.children(root)) {
                String n = note.getLocalName();
                boolean match = element != null ? element.equals(n) : "footnote".equals(n) || "endnote".equals(n);
                if (!match) continue;
                // The separator and continuation entries are not notes: they never get a number.
                if (element == null && attr(note, "type") != null) continue;
                labels.put(attr(note, "id"), Integer.toString(labels.size() + 1));
                texts.add(noteText(note));
                sizes.add(noteTextSize(note));
                rtls.add(noteRtl(note));
                aligns.add(noteAlign(note));
                firsts.add(noteFirstIndent(note, formats));
            }
            return new Notes(labels, texts, sizes, rtls, aligns, firsts);
        }
    }

    /**
     * The size of a note's own text in points: the complex-script size of the first run that carries words, then its
     * sz, then the paragraph mark's. Zero when the note gives none and takes it from its style.
     */
    private static float noteTextSize(Element note) {
        for (Element p : DocxTree.children(note)) {
            if (!"p".equals(p.getLocalName())) continue;
            for (Element r : DocxTree.children(p)) {
                if (!"r".equals(r.getLocalName())) continue;
                Element rPr = firstNamed(r, "rPr");
                int half = halfPoints(rPr);
                if (half > 0) return half / 2f;
                Element t = firstNamed(r, "t");
                if (t != null && t.getTextContent() != null && !t.getTextContent().trim().isEmpty()) break;
            }
            Element pPr = firstNamed(p, "pPr");
            int mark = halfPoints(pPr == null ? null : firstNamed(pPr, "rPr"));
            if (mark > 0) return mark / 2f;
        }
        return 0f;
    }

    /** The formatting of a note's reference mark in the body: raised, as Word draws it. */
    private static Map<String, String> superscript() {
        Map<String, String> fmt = new HashMap<>();
        fmt.put(WordFormat.VERT, "superscript");
        return fmt;
    }

    /** True for a note whose own paragraph is right to left: its bidi mark, or its words are Arabic or Hebrew. */
    private static boolean noteRtl(Element note) {
        for (Element p : DocxTree.children(note)) {
            if (!"p".equals(p.getLocalName())) continue;
            Element pPr = firstNamed(p, "pPr");
            Element bidi = pPr == null ? null : firstNamed(pPr, "bidi");
            if (bidi != null && !"0".equals(attr(bidi, "val")) && !"false".equals(attr(bidi, "val"))) return true;
            Element jc = pPr == null ? null : firstNamed(pPr, "jc");
            String v = jc == null ? null : attr(jc, "val");
            if ("right".equals(v) || "end".equals(v)) return true;
            StringBuilder sb = new StringBuilder();
            plainText(p, sb);
            for (int i = 0; i < sb.length(); i++) {
                char c = sb.charAt(i);
                if (c >= 0x0590 && c <= 0x08FF) return true;
                if (c >= 0xFB1D && c <= 0xFDFF) return true;
                if (c >= 0xFE70 && c <= 0xFEFF) return true;
            }
            return false;
        }
        return false;
    }

    /** A note's own alignment: 0 left, 1 centred, 2 right; right when the note reads right to left. */
    private static int noteAlign(Element note) {
        for (Element p : DocxTree.children(note)) {
            if (!"p".equals(p.getLocalName())) continue;
            Element pPr = firstNamed(p, "pPr");
            Element jc = pPr == null ? null : firstNamed(pPr, "jc");
            String v = jc == null ? null : attr(jc, "val");
            if ("center".equals(v)) return 1;
            if ("right".equals(v) || "end".equals(v)) return 2;
            if ("left".equals(v) || "start".equals(v)) return 0;
            return noteRtl(note) ? 2 : 0;
        }
        return 0;
    }

    /**
     * A note's own first-line indent in twips: its paragraph's indent through its style and the document defaults, as
     * Word resolves it. Zero when the note gives none, and zero for a hanging indent, which opens the line at the
     * column edge rather than inside it.
     */
    private static int noteFirstIndent(Element note, WordStyles formats) {
        for (Element p : DocxTree.children(note)) {
            if (!"p".equals(p.getLocalName())) continue;
            Element pPr = firstNamed(p, "pPr");
            Element styleEl = pPr == null ? null : firstNamed(pPr, "pStyle");
            Map<String, String> fmt = formats == null ? new HashMap<String, String>()
                    : formats.paragraph(styleEl == null ? null : attr(styleEl, "val"));
            fmt.putAll(paraProps(pPr, Theme.EMPTY));
            int tw = WordFormat.twips(fmt, WordFormat.IND_FIRST, -4000, 4000, 0);
            return tw > 0 ? tw : 0;
        }
        return 0;
    }

    /** The text of one note: its paragraphs joined with a line break, without the note's own mark. */
    private static String noteText(Element note) {
        StringBuilder sb = new StringBuilder();
        for (Element p : DocxTree.children(note)) {
            if (!"p".equals(p.getLocalName())) continue;
            StringBuilder line = new StringBuilder();
            plainText(p, line);
            String s = line.toString().trim();
            if (sb.length() > 0 && !s.isEmpty()) sb.append('\n');
            sb.append(s);
        }
        return sb.toString().trim();
    }

    private static void plainText(Node node, StringBuilder out) {
        for (Node c = node.getFirstChild(); c != null; c = c.getNextSibling()) {
            if (!(c instanceof Element)) continue;
            Element e = (Element) c;
            String n = e.getLocalName();
            if ("t".equals(n)) {
                out.append(e.getTextContent());
            } else if ("tab".equals(n)) {
                out.append('\t');
            } else if (!"footnoteRef".equals(n) && !"endnoteRef".equals(n)) {
                plainText(e, out);
            }
        }
    }

    /**
     * The text and the page-number flag of the first default header (or footer) of the file, as {text, "1" or "0"}.
     * The text is null when the file has no such part or the part holds no words outside its fields.
     */
    /**
     * The header or the footer of the kind Word asks for: "default" for the pages, "first" for a first page the file
     * gives its own. The part carries its own pictures, which are looked up through the part's own relationships.
     */
    private static Edge pagePart(Element body, Map<String, String> rels, Map<String, byte[]> parts,
            Map<String, byte[]> media, Set<String> skipped, int[] shown, boolean header, String kind,
            WordStyles formats) {
        String rid = null;
        for (Element sect : sectionProps(body)) {
            rid = edgeRef(sect, header, kind);
            if (rid != null) break;
        }
        return edgePart(rid, rels, parts, media, skipped, shown, formats);
    }

    /** The header or the footer one section writes itself, with the pictures of its own part. */
    private static Edge pagePartOf(Element sect, Map<String, String> rels, Map<String, byte[]> parts,
            Map<String, byte[]> media, Set<String> skipped, int[] shown, boolean header, String kind,
            WordStyles formats) {
        return edgePart(edgeRef(sect, header, kind), rels, parts, media, skipped, shown, formats);
    }

    /** The relationship id of a section's header or footer of the kind asked for, or null when it writes none. */
    private static String edgeRef(Element sect, boolean header, String kind) {
        if (sect == null) return null;
        String ref = header ? "headerReference" : "footerReference";
        if (System.getProperty("word.edgeprobe") != null) {
            StringBuilder sb = new StringBuilder();
            for (Element c : DocxTree.children(sect)) sb.append(c.getLocalName()).append(',');
            System.out.println("REF | " + ref + " kind " + kind + " | children " + sb);
        }
        for (Element c : DocxTree.children(sect)) {
            if (!ref.equals(c.getLocalName())) continue;
            String type = attr(c, "type");
            if (type == null) type = "default";
            if (!type.equals(kind)) continue;
            return attr(c, "id");
        }
        return null;
    }

    /** The edge a relationship names, read from its part; none when the part is missing or damaged. */
    private static Edge edgePart(String rid, Map<String, String> rels, Map<String, byte[]> parts,
            Map<String, byte[]> media, Set<String> skipped, int[] shown, WordStyles formats) {
        if (System.getProperty("word.edgeprobe") != null) {
            String n = rid == null ? null : rels.get(rid);
            System.out.println("EDGE | rid " + rid + " | name " + n + " | bytes "
                    + (n == null ? -1 : (parts.get(n) == null ? -1 : parts.get(n).length)));
        }
        if (rid == null) return Edge.NONE;
        String name = rels.get(rid);
        byte[] bytes = name == null ? null : parts.get(name);
        if (bytes == null) return Edge.NONE;
        try {
            return pagePartText(bytes, name, parts, media, skipped, shown, formats);
        } catch (IOException | RuntimeException ex) {
            if (System.getProperty("word.edgeprobe") != null) {
                System.out.println("EDGEFAIL | " + name + " | " + ex);
            }
            // A damaged page part only loses its header or footer.
            return Edge.NONE;
        }
    }

    /** The relationships of a part, kept beside it: word/header1.xml has word/_rels/header1.xml.rels. */
    static Map<String, String> partRelations(String partName, Map<String, byte[]> parts) {
        if (partName == null) return Collections.emptyMap();
        int slash = partName.lastIndexOf('/');
        String dir = slash < 0 ? "" : partName.substring(0, slash + 1);
        String file = slash < 0 ? partName : partName.substring(slash + 1);
        byte[] rels = parts.get(dir + "_rels/" + file + ".rels");
        if (rels == null) return Collections.emptyMap();
        try {
            return DocxImages.relations(rels);
        } catch (IOException | RuntimeException ex) {
            return Collections.emptyMap();
        }
    }

    /** True for an on/off element that is present and not turned off (w:val 0, false or off turn it off). */
    private static boolean onOff(Element e, boolean absent) {
        if (e == null) return absent;
        String v = attr(e, "val");
        return v == null || !("0".equals(v) || "false".equals(v) || "off".equals(v));
    }

    /** The section properties of the body in order: the body's own and the ones ending a section in a paragraph. */
    private static List<Element> sectionProps(Element body) {
        List<Element> out = new ArrayList<>();
        for (Element c : DocxTree.children(body)) {
            if ("sectPr".equals(c.getLocalName())) {
                out.add(c);
            } else if ("p".equals(c.getLocalName())) {
                Element pPr = firstNamed(c, "pPr");
                Element s = pPr == null ? null : firstNamed(pPr, "sectPr");
                if (s != null) out.add(s);
            }
        }
        return out;
    }

    /**
     * The colour of the edge's own text: the first w:color of the run that carries the words, else the paragraph
     * mark's. The search stops at the run: a header's page-number box sits inside the same paragraph and has its own
     * colour, and reading that one would paint the words in the number's colour.
     */
    private static String edgeTextColour(Element root) {
        Element r = edgeTextRun(root);
        Element c = r == null ? null : firstNamed(firstNamed(r, "rPr"), "color");
        if (c == null) {
            Element p = edgeTextParagraph(root);
            Element pPr = p == null ? null : firstNamed(p, "pPr");
            c = pPr == null ? null : firstNamed(firstNamed(pPr, "rPr"), "color");
        }
        String v = c == null ? null : attr(c, "val");
        return v == null || "auto".equals(v) ? null : WordFormat.hex(v);
    }

    /**
     * The size of the edge's own text in points: the run's complex-script size first, as an Arabic header sets that
     * one, then its sz, then the paragraph mark's. Zero when the part gives none and the size comes from its style.
     */
    private static float edgeTextSize(Element root, WordStyles formats) {
        Element p = edgeTextParagraph(root);
        if (p == null) return 0f;
        Element r = edgeTextRun(root);
        Element rPr = r == null ? null : firstNamed(r, "rPr");
        Element pPr = firstNamed(p, "pPr");
        Element mark = pPr == null ? null : firstNamed(pPr, "rPr");
        Element styleEl = pPr == null ? null : firstNamed(pPr, "pStyle");
        String styleId = styleEl == null ? null : attr(styleEl, "val");
        // The run's own size first, then the paragraph mark's, then the chain of the paragraph's style: a header often
        // gives no size at all and takes it from the style, which is where فوائد's 18pt comes from.
        int half = halfPoints(rPr);
        if (half == 0) half = halfPoints(mark);
        if (half == 0 && formats != null) {
            Map<String, String> resolved = formats.run(styleId, null, runProps(rPr));
            String cs = resolved.get(WordFormat.CS_SIZE);
            if (cs == null) cs = resolved.get(WordFormat.SIZE);
            if (cs != null) {
                try {
                    half = Integer.parseInt(cs.trim());
                } catch (NumberFormatException ignored) {
                    half = 0;
                }
            }
        }
        return half > 0 ? half / 2f : 0f;
    }

    /** The complex-script size of a run properties element in half points, or its sz, or 0. */
    private static int halfPoints(Element rPr) {
        if (rPr == null) return 0;
        Element sz = firstNamed(rPr, "szCs");
        if (sz == null) sz = firstNamed(rPr, "sz");
        return sz == null ? 0 : intOf(attr(sz, "val"), 1, 800, 0);
    }

    /** The first run of the edge's paragraph that carries words, or null. */
    private static Element edgeTextRun(Element root) {
        Element p = edgeTextParagraph(root);
        if (p == null) return null;
        for (Element r : DocxTree.children(p)) {
            if (!"r".equals(r.getLocalName())) continue;
            Element t = firstNamed(r, "t");
            if (t != null && t.getTextContent() != null && !t.getTextContent().trim().isEmpty()) return r;
        }
        return null;
    }

    /** True when the edge's text is right-aligned, which a right-to-left header is even without a w:jc. */
    private static boolean edgeTextRight(Element root) {
        Element p = edgeTextParagraph(root);
        if (p == null) return false;
        Element pPr = firstNamed(p, "pPr");
        Element jc = pPr == null ? null : firstNamed(pPr, "jc");
        String v = jc == null ? null : attr(jc, "val");
        if ("right".equals(v) || "end".equals(v)) return true;
        if ("center".equals(v) || "left".equals(v) || "start".equals(v)) return false;
        return deep(p, "rtl") != null;
    }

    /** How many runs carry the edge's text: one is a plain line, more is a line the app cannot place as one string. */
    private static int edgeTextRuns(Element root) {
        Element p = edgeTextParagraph(root);
        if (p == null) return 0;
        int runs = 0;
        for (Node c = p.getFirstChild(); c != null; c = c.getNextSibling()) {
            if (!(c instanceof Element) || !"r".equals(((Element) c).getLocalName())) continue;
            Element r = (Element) c;
            Element t = firstNamed(r, "t");
            if (t != null && t.getTextContent() != null && !t.getTextContent().trim().isEmpty()) runs++;
        }
        return runs;
    }

    /** The first paragraph of the edge that carries words outside its fields, or null when it carries none. */
    private static Element edgeTextParagraph(Element root) {
        List<Element> ps = new ArrayList<>();
        collectNamed(root, "p", ps);
        for (Element p : ps) {
            StringBuilder sb = new StringBuilder();
            plainText(p, sb);
            if (!sb.toString().trim().isEmpty()) return p;
        }
        return null;
    }

    /** Every element of the given name under a node, in document order. */
    private static void collectNamed(Node node, String local, List<Element> out) {
        for (Node c = node.getFirstChild(); c != null; c = c.getNextSibling()) {
            if (!(c instanceof Element)) continue;
            Element e = (Element) c;
            if (local.equals(e.getLocalName())) out.add(e);
            collectNamed(e, local, out);
        }
    }

    /** The first element of the given name anywhere under a node, or null. */
    private static Element deep(Element node, String local) {
        List<Element> found = new ArrayList<>();
        collectNamed(node, local, found);
        return found.isEmpty() ? null : found.get(0);
    }

    /** {text, page flag} of a header or footer part: field results are left out, a PAGE field sets the flag. */
    private static Edge pagePartText(byte[] bytes, String partName, Map<String, byte[]> parts,
            Map<String, byte[]> media, Set<String> skipped, int[] shown, WordStyles formats) throws IOException {
        Element root = parseXml(bytes).getDocumentElement();
        StringBuilder text = new StringBuilder();
        boolean[] page = {false};
        List<DocxImages.Picture> pictures = new ArrayList<>();
        List<DocxShapes.Shape> shapes = new ArrayList<>();
        Map<String, String> partRels = partRelations(partName, parts);
        edgeContent(root, text, page, pictures, shapes, partRels, media, skipped, shown);
        String t = text.toString().trim();
        if (System.getProperty("word.edgeprobe") != null) {
            System.out.println("EDGE | part " + partName + " | text \"" + t + "\" | children "
                    + DocxTree.children(root).size() + " | root " + root.getLocalName());
        }
        String colour = edgeTextColour(root);
        float size = edgeTextSize(root, formats);
        boolean right = edgeTextRight(root);
        int runs = edgeTextRuns(root);
        return new Edge(t.isEmpty() ? null : t, page[0], pictures, shapes, colour, size, right, runs);
    }

    /**
     * The pictures of a paragraph of a header or a footer. A graphic is written twice, once for Word and once for the
     * older readers, so only the first copy of it is taken.
     */
    private static List<DocxImages.Ref> edgeRefs(Element p) {
        List<DocxImages.Ref> out = new ArrayList<>();
        for (Element c : DocxTree.children(p)) {
            if ("AlternateContent".equals(c.getLocalName())) {
                Element pick = firstNamed(c, "Choice");
                if (pick == null) pick = firstNamed(c, "Fallback");
                if (pick != null) out.addAll(DocxImages.refs(pick));
            } else {
                out.addAll(DocxImages.refs(c));
            }
        }
        return out;
    }

    /**
     * The text and the pictures of a header or a footer, in the order Word shows them. A header often lays its words
     * out in a table, so a row of a table becomes one line with its cells side by side, and a text box or a content
     * control is read through.
     */
    /** The drawn shapes of a header or footer paragraph, read the way the body reads its own paragraphs. */
    private static void edgeShapes(Element p, Map<String, String> partRels, Map<String, byte[]> media,
            List<DocxShapes.Shape> out) {
        // A header writes each drawing twice: the newer drawing form for Word, and the older pict form beside it. The
        // two do not always agree. فوائد's even header offsets its frame -6.3pt in the pict form and gives no offset
        // at all in the newer one, and its PDF has the frame at the pict form's 24.78mm, so the pict form is the one
        // taken when the paragraph carries it and the newer form is the fallback for a paragraph without one.
        List<DocxShapes.Shape> vml = new ArrayList<>();
        edgePicts(p, vml);
        List<DocxShapes.Shape> newer = new ArrayList<>();
        for (Element d : DocxShapes.drawings(p)) {
            newer.addAll(DocxShapes.parse(d, null, id -> {
                String part = partRels.get(id);
                return part == null ? null : media.get(part);
            }));
        }
        if (!vml.isEmpty()) {
            // The box and the offset stay the pict's, but the form comes from the newer drawing the file pairs with it:
            // a pict cannot say "ten point star", so a decoration written that way reads as a plain rectangle and the
            // page number ends up inside a square.
            for (int i = 0; i < vml.size() && i < newer.size(); i++) vml.get(i).formOf(newer.get(i));
            // Word stacks these by their own z-index: the frame first, the decoration over it, the text box last. The
            // file's order puts the frame's group after the star, which would draw the frame's rule across the star's
            // white fill instead of behind it.
            boolean stacked = true;
            for (DocxShapes.Shape sh : vml) if (sh.zOrder == 0) stacked = false;
            if (stacked) java.util.Collections.sort(vml, (x, y) -> Integer.compare(x.zOrder, y.zOrder));
            out.addAll(vml);
            return;
        }
        out.addAll(newer);
    }

    /** The VML shapes of a header or footer: the older pict form Word writes beside the newer drawing form. */
    private static void edgePicts(Node node, List<DocxShapes.Shape> out) {
        for (Node c = node.getFirstChild(); c != null; c = c.getNextSibling()) {
            if (!(c instanceof Element)) continue;
            Element e = (Element) c;
            if ("pict".equals(e.getLocalName())) {
                // Every shape the edge draws, not only the text box the body reads: a header's frame is a group of two
                // rules, and a decoration is a star beside them.
                List<DocxShapes.Shape> all = DocxShapes.parseVmlShapes(e);
                if (all.isEmpty()) {
                    DocxShapes.Shape vml = DocxShapes.parseVml(e);
                    if (vml != null) out.add(vml);
                } else {
                    out.addAll(all);
                }
                continue;
            }
            edgePicts(e, out);
        }
    }

    private static void edgeContent(Element container, StringBuilder text, boolean[] page,
            List<DocxImages.Picture> pictures, List<DocxShapes.Shape> shapes, Map<String, String> partRels,
            Map<String, byte[]> media, Set<String> skipped, int[] shown) {
        for (Element c : DocxTree.children(container)) {
            String n = c.getLocalName();
            if ("p".equals(n)) {
                StringBuilder line = new StringBuilder();
                int[] depth = {0};
                boolean[] hasPage = {false};
                fieldText(c, line, depth, hasPage);
                page[0] |= hasPage[0];
                String s = line.toString().trim();
                if (text.length() > 0 && !s.isEmpty()) text.append('\n');
                text.append(s);
                for (DocxImages.Ref r : edgeRefs(c)) {
                    pictures.add(DocxImages.resolve(r, partRels, media, skipped, shown));
                }
                edgeShapes(c, partRels, media, shapes);
            } else if ("tbl".equals(n)) {
                for (Element tr : DocxTree.children(c)) {
                    if (!"tr".equals(tr.getLocalName())) continue;
                    StringBuilder row = new StringBuilder();
                    for (Element tc : DocxTree.children(tr)) {
                        if (!"tc".equals(tc.getLocalName())) continue;
                        StringBuilder cell = new StringBuilder();
                        edgeContent(tc, cell, page, pictures, shapes, partRels, media, skipped, shown);
                        String s = cell.toString().trim().replace('\n', ' ');
                        if (s.isEmpty()) continue;
                        if (row.length() > 0) row.append("    ");
                        row.append(s);
                    }
                    if (row.length() == 0) continue;
                    if (text.length() > 0) text.append('\n');
                    text.append(row);
                }
            } else if ("AlternateContent".equals(n)) {
                // Word takes the first choice it can run; the fallback stands in when there is none.
                Element pick = firstNamed(c, "Choice");
                if (pick == null) pick = firstNamed(c, "Fallback");
                if (pick != null) edgeContent(pick, text, page, pictures, shapes, partRels, media, skipped, shown);
            } else if ("sdt".equals(n) || "sdtContent".equals(n) || "pict".equals(n)
                    || "txbxContent".equals(n)) {
                edgeContent(c, text, page, pictures, shapes, partRels, media, skipped, shown);
            }
        }
    }

    private static void fieldText(Node node, StringBuilder out, int[] depth, boolean[] page) {
        for (Node c = node.getFirstChild(); c != null; c = c.getNextSibling()) {
            if (!(c instanceof Element)) continue;
            Element e = (Element) c;
            String n = e.getLocalName();
            if (n == null) continue;
            if ("fldChar".equals(n)) {
                String t = attr(e, "fldCharType");
                if ("begin".equals(t)) depth[0]++;
                else if ("end".equals(t) && depth[0] > 0) depth[0]--;
            } else if ("instrText".equals(n)) {
                for (String token : e.getTextContent().split("[^A-Za-z]+")) {
                    if ("PAGE".equals(token)) {
                        page[0] = true;
                        break;
                    }
                }
            } else if ("t".equals(n)) {
                if (depth[0] == 0) out.append(e.getTextContent());
            } else {
                fieldText(e, out, depth, page);
            }
        }
    }

    // ---- Reading the parts -------------------------------------------------------------------------------

    /** Heading level by style id, from the style names and the style ids in the styles part. */
    private static Map<String, Integer> styleLevels(byte[] styles) throws IOException {
        Map<String, Integer> levels = new HashMap<>();
        if (styles == null) return levels;
        Document sd;
        try {
            sd = parseXml(styles);
        } catch (IOException ex) {
            if (MSG_UNSAFE.equals(ex.getMessage())) throw ex;
            return levels; // a damaged styles part leaves every paragraph as body text
        }
        org.w3c.dom.NodeList list = sd.getElementsByTagNameNS("*", "style");
        for (int i = 0; i < list.getLength(); i++) {
            Element s = (Element) list.item(i);
            String id = attr(s, "styleId");
            Element nameEl = firstNamed(s, "name");
            String name = nameEl == null ? "" : attr(nameEl, "val").trim().toLowerCase(java.util.Locale.ROOT);
            if (id == null) continue;
            int level = levelOf(name);
            if (level == 0) level = levelOf(id.trim().toLowerCase(java.util.Locale.ROOT));
            if (level > 0) levels.put(id, level);
        }
        return levels;
    }

    /** The list levels by number id, from the numbering part. A damaged part leaves every list with bullets. */
    private static Map<String, ListNumbers.Level[]> numberings(byte[] part) throws IOException {
        Map<String, ListNumbers.Level[]> out = new HashMap<>();
        if (part == null) return out;
        Document nd;
        try {
            nd = parseXml(part);
        } catch (IOException ex) {
            if (MSG_UNSAFE.equals(ex.getMessage())) throw ex;
            return out;
        }
        Map<String, String> numToAbstract = new HashMap<>();
        org.w3c.dom.NodeList nums = nd.getElementsByTagNameNS("*", "num");
        for (int i = 0; i < nums.getLength(); i++) {
            Element num = (Element) nums.item(i);
            Element abs = firstNamed(num, "abstractNumId");
            String id = attr(num, "numId");
            if (id != null && abs != null && attr(abs, "val") != null) numToAbstract.put(id, attr(abs, "val"));
        }
        Map<String, ListNumbers.Level[]> abstracts = new HashMap<>();
        org.w3c.dom.NodeList defs = nd.getElementsByTagNameNS("*", "abstractNum");
        for (int i = 0; i < defs.getLength(); i++) {
            Element an = (Element) defs.item(i);
            String id = attr(an, "abstractNumId");
            if (id == null) continue;
            ListNumbers.Level[] levels = new ListNumbers.Level[ListNumbers.LEVELS];
            for (Element lvl : DocxTree.children(an)) {
                if (!"lvl".equals(lvl.getLocalName())) continue;
                int ilvl = intOf(attr(lvl, "ilvl"), 0, ListNumbers.LEVELS - 1, -1);
                if (ilvl < 0) continue;
                Element fmt = firstNamed(lvl, "numFmt");
                Element text = firstNamed(lvl, "lvlText");
                levels[ilvl] = new ListNumbers.Level(fmt == null ? null : attr(fmt, "val"),
                        text == null ? null : attr(text, "val"), paraProps(firstNamed(lvl, "pPr")));
            }
            abstracts.put(id, levels);
        }
        for (Map.Entry<String, String> e : numToAbstract.entrySet()) {
            ListNumbers.Level[] levels = abstracts.get(e.getValue());
            if (levels != null) out.put(e.getKey(), levels);
        }
        return out;
    }

    /** The page of every section of the body, in order: each with its own size, margins and border. */
    private static List<Page> pagesOf(Element body, Element root, Theme theme, boolean showBackground,
            boolean gutterTop) {
        Page d = Page.standard();
        Element bg = root == null ? null : firstNamed(root, "background");
        String background = bg == null ? null : WordFormat.hex(attr(bg, "color"));
        if (background == null && bg != null && theme != null) {
            background = theme.colour(attr(bg, "themeColor"), attr(bg, "themeShade"), attr(bg, "themeTint"));
        }
        if (!showBackground) background = null;
        List<Element> sections = sectionProps(body);
        List<Page> out = new ArrayList<>();
        if (sections.isEmpty()) {
            out.add(new Page(d.widthTw, d.heightTw, d.topTw, d.bottomTw, d.leftTw, d.rightTw, background, null, 0));
            return out;
        }
        // The page border belongs to the section's own pages: فوائد draws its art border on the two sections that
        // carry the cover and drops it on the third, so a section with no pgBorders gets no border at all.
        for (Element section : sections) {
            String[] borderColour = {null};
            int[] borderEighths = {0};
            int[] borderSpaceTw = {0};
            boolean[] borderFromPage = {false};
            Element borders = firstNamed(section, "pgBorders");
            if (borders != null) {
                borderFromPage[0] = "page".equals(attr(borders, "offsetFrom"));
                for (String side : new String[] {"top", "left", "bottom", "right"}) {
                    Element b = firstNamed(borders, side);
                    if (b == null || attr(b, "val") == null || "none".equals(attr(b, "val"))) continue;
                    String c = WordFormat.hex(attr(b, "color"));
                    borderColour[0] = c != null ? c : "000000";
                    borderEighths[0] = intOf(attr(b, "sz"), 2, 96, 4);
                    borderSpaceTw[0] = intOf(attr(b, "space"), 0, 620, 0) * 20;
                    break;
                }
            }
            out.add(pageOfSection(section, d, background, borderColour[0], borderEighths[0], borderSpaceTw[0],
                    borderFromPage[0], gutterTop));
        }
        return out;
    }

    /** The page of one section: its own page size and margins, over the file's page colour and border. */
    private static Page pageOfSection(Element sect, Page d, String background, String borderColour, int borderEighths,
            int borderSpaceTw, boolean borderFromPage, boolean gutterTop) {
        int w = d.widthTw;
        int h = d.heightTw;
        Element size = sect == null ? null : firstNamed(sect, "pgSz");
        if (size != null) {
            w = intOf(attr(size, "w"), 2000, 30000, w);
            h = intOf(attr(size, "h"), 2000, 30000, h);
        }
        int t = d.topTw;
        int b = d.bottomTw;
        int l = d.leftTw;
        int r = d.rightTw;
        Element m = sect == null ? null : firstNamed(sect, "pgMar");
        if (m != null) {
            t = intOf(attr(m, "top"), 0, 5000, t);
            b = intOf(attr(m, "bottom"), 0, 5000, b);
            l = intOf(attr(m, "left"), 0, 5000, l);
            r = intOf(attr(m, "right"), 0, 5000, r);
            t = topWithGutter(m, t, gutterTop);
        }
        return new Page(w, h, t, b, l, r, background, borderColour, borderEighths, borderSpaceTw, borderFromPage);
    }

    /**
     * The top margin with the file's gutter added when the settings put the gutter at the top of the page. A side
     * gutter is not read here: the binding edge it belongs to is a declared unknown.
     */
    private static int topWithGutter(Element pgMar, int topTw, boolean gutterTop) {
        if (!gutterTop) return topTw;
        int gutter = intOf(attr(pgMar, "gutter"), 0, 5000, 0);
        return gutter > 0 ? topTw + gutter : topTw;
    }

    /** The page size and margins. Missing or wrong values keep the standard page. */
    private static Page pageOf(Element body, Element root, Theme theme, boolean showBackground, boolean gutterTop) {
        Page d = Page.standard();
        Element bg = root == null ? null : firstNamed(root, "background");
        String background = bg == null ? null : WordFormat.hex(attr(bg, "color"));
        if (background == null && bg != null && theme != null) {
            background = theme.colour(attr(bg, "themeColor"), attr(bg, "themeShade"), attr(bg, "themeTint"));
        }
        // Word draws the page colour only when the file's settings say so.
        if (!showBackground) background = null;
        // The page size and margins come from the last section, as Word uses them for its last pages. The page border
        // is drawn for the whole file, so it comes from the first section that gives one: a file that drops the border
        // in its last section still shows the frame on the pages that have it.
        List<Element> sections = sectionProps(body);
        Element sect = sections.isEmpty() ? null : sections.get(sections.size() - 1);
        if (sect == null) return new Page(d.widthTw, d.heightTw, d.topTw, d.bottomTw, d.leftTw, d.rightTw,
                background, null, 0);
        String borderColour = null;
        int borderEighths = 0;
        int borderSpaceTw = 0;
        boolean borderFromPage = false;
        Element borders = null;
        for (Element section : sections) {
            Element found = firstNamed(section, "pgBorders");
            if (found != null) {
                borders = found;
                break;
            }
        }
        if (borders != null) {
            borderFromPage = "page".equals(attr(borders, "offsetFrom"));
            for (String side : new String[] {"top", "left", "bottom", "right"}) {
                Element b = firstNamed(borders, side);
                if (b == null || attr(b, "val") == null || "none".equals(attr(b, "val"))) continue;
                String c = WordFormat.hex(attr(b, "color"));
                borderColour = c != null ? c : "000000";
                borderEighths = intOf(attr(b, "sz"), 2, 96, 4);
                // The space is in points: how far the border sits inside the page or the text margin.
                borderSpaceTw = intOf(attr(b, "space"), 0, 620, 0) * 20;
                break;
            }
        }
        int w = d.widthTw;
        int h = d.heightTw;
        Element size = firstNamed(sect, "pgSz");
        if (size != null) {
            w = intOf(attr(size, "w"), 2000, 30000, w);
            h = intOf(attr(size, "h"), 2000, 30000, h);
        }
        int t = d.topTw;
        int b = d.bottomTw;
        int l = d.leftTw;
        int r = d.rightTw;
        Element m = firstNamed(sect, "pgMar");
        if (m != null) {
            t = intOf(attr(m, "top"), 0, 5000, t);
            b = intOf(attr(m, "bottom"), 0, 5000, b);
            l = intOf(attr(m, "left"), 0, 5000, l);
            r = intOf(attr(m, "right"), 0, 5000, r);
            t = topWithGutter(m, t, gutterTop);
        }
        return new Page(w, h, t, b, l, r, background, borderColour, borderEighths, borderSpaceTw, borderFromPage);
    }

    /**
     * The resolved formatting rules of the styles part: the document defaults, and each paragraph and character style
     * with the formatting it sets. A damaged part leaves the defaults empty, so the text keeps its plain form.
     */
    static WordStyles styleFormats(byte[] styles) throws IOException {
        return styleFormats(styles, Theme.EMPTY);
    }

    static WordStyles styleFormats(byte[] styles, Theme theme) throws IOException {
        Map<String, String> docPara = new HashMap<>();
        Map<String, String> docRun = new HashMap<>();
        List<WordStyles.Style> list = new ArrayList<>();
        if (styles == null) return new WordStyles(docPara, docRun, list);
        Document sd;
        try {
            sd = parseXml(styles);
        } catch (IOException ex) {
            if (MSG_UNSAFE.equals(ex.getMessage())) throw ex;
            return new WordStyles(docPara, docRun, list);
        }
        Element root = sd.getDocumentElement();
        Element defaults = root == null ? null : firstNamed(root, "docDefaults");
        if (defaults != null) {
            Element ppd = firstNamed(defaults, "pPrDefault");
            docPara = paraProps(ppd == null ? null : firstNamed(ppd, "pPr"), theme);
            Element rpd = firstNamed(defaults, "rPrDefault");
            docRun = runProps(rpd == null ? null : firstNamed(rpd, "rPr"), theme);
        }
        org.w3c.dom.NodeList all = sd.getElementsByTagNameNS("*", "style");
        for (int i = 0; i < all.getLength(); i++) {
            Element s = (Element) all.item(i);
            String id = attr(s, "styleId");
            if (id == null) continue;
            String type = attr(s, "type");
            if (type == null) type = "paragraph";
            Element based = firstNamed(s, "basedOn");
            String basedOn = based == null ? null : attr(based, "val");
            boolean isDefault = "1".equals(attr(s, "default")) || "true".equals(attr(s, "default"));
            list.add(new WordStyles.Style(id, type, basedOn, isDefault, paraProps(firstNamed(s, "pPr"), theme),
                    runProps(firstNamed(s, "rPr"), theme),
                    "table".equals(type) ? tableStyle(s, theme) : null));
        }
        return new WordStyles(docPara, docRun, list);
    }

    /**
     * The look a table style writes: the grid colour and the fill of the table itself, and the look it gives each of
     * its parts (its first row, a band of rows, a corner cell and so on), as Word paints them.
     */
    static WordTableStyle tableStyle(Element style, Theme theme) {
        Map<String, WordTableStyle.Look> parts = new HashMap<>();
        for (Element c : DocxTree.children(style)) {
            if (!"tblStylePr".equals(c.getLocalName())) continue;
            String type = attr(c, "type");
            if (type == null) continue;
            parts.put(type, tableLook(firstNamed(c, "tblPr"), firstNamed(c, "tcPr"), theme));
        }
        WordTableStyle.Look whole = tableLook(firstNamed(style, "tblPr"), firstNamed(style, "tcPr"), theme);
        WordTableStyle.Look all = parts.remove("wholeTable");
        if (all != null) whole = whole.over(all);
        Element styleTblPr = firstNamed(style, "tblPr");
        int rowBand = intOf(attrOf(styleTblPr, "tblStyleRowBandSize", "val"), 1, 12, 0);
        int colBand = intOf(attrOf(styleTblPr, "tblStyleColBandSize", "val"), 1, 12, 0);
        return new WordTableStyle(whole.fill, whole.border, whole.bordersSet, whole.bordersNone, parts, rowBand,
                colBand);
    }

    /**
     * The fill and the grid colour written by a table properties and cell properties pair. The borders count as set
     * when the pair writes them at all, so a style that turns every border off leaves the table without a grid.
     */
    static WordTableStyle.Look tableLook(Element tblPr, Element tcPr, Theme theme) {
        String border = null;
        boolean set = false;
        boolean visible = false;
        Element bs = tblPr == null ? null : firstNamed(tblPr, "tblBorders");
        if (bs != null) {
            set = true;
            for (String side : new String[] {"top", "start", "left", "bottom", "end", "right", "insideH",
                    "insideV"}) {
                Element b = firstNamed(bs, side);
                if (b == null) continue;
                String v = attr(b, "val");
                if ("none".equals(v) || "nil".equals(v)) continue;
                visible = true;
                if (border == null) border = borderColour(b, theme);
            }
        }
        String fill = null;
        Element shd = tcPr == null ? null : firstNamed(tcPr, "shd");
        if (shd != null) {
            fill = WordFormat.hex(attr(shd, "fill"));
            if (fill == null && theme != null) {
                fill = theme.colour(attr(shd, "themeFill"), attr(shd, "themeShade"), attr(shd, "themeTint"));
            }
        }
        return new WordTableStyle.Look(fill, border, set, set && !visible);
    }

    /** The value of an attribute of a named child, or null when either the child or the attribute is missing. */
    static String attrOf(Element parent, String child, String name) {
        Element c = parent == null ? null : firstNamed(parent, child);
        return c == null ? null : attr(c, name);
    }

    /** The colour a border element draws in: its own colour, its theme colour, or the text colour for "auto". */
    static String borderColour(Element b, Theme theme) {
        String hex = WordFormat.hex(attr(b, "color"));
        if (hex == null && theme != null) {
            hex = theme.colour(attr(b, "themeColor"), attr(b, "themeShade"), attr(b, "themeTint"));
        }
        if (hex == null && "auto".equals(attr(b, "color"))) hex = "000000";
        return hex;
    }

    /** One setting of a table's look, from its own attribute, else from its packed value, else the Word default. */
    static boolean lookFlag(Element look, String name, int bit, boolean dflt) {
        String v = attr(look, name);
        if (v != null) return "1".equals(v) || "true".equals(v) || "on".equals(v);
        String val = attr(look, "val");
        if (val != null) {
            try {
                return (Integer.parseInt(val, 16) & bit) != 0;
            } catch (NumberFormatException ex) {
                return dflt;
            }
        }
        return dflt;
    }

    /**
     * The parts of a table style that paint the cell (r, c), from the weakest to the strongest: a band of rows or of
     * columns, then the first and last row and column, then the corner cell the row and the column meet in.
     */
    static List<String> styleParts(int r, int c, int nRows, int nCols, boolean firstRow, boolean lastRow,
            boolean firstCol, boolean lastCol, boolean noHBand, boolean noVBand, int rowBand, int colBand,
            boolean rtl) {
        List<String> out = new ArrayList<>();
        boolean header = firstRow && r == 0;
        boolean footer = lastRow && r == nRows - 1;
        boolean left = firstCol && c == 0;
        boolean right = lastCol && c == nCols - 1;
        if (!noHBand) {
            int start = firstRow ? 1 : 0;
            int end = lastRow ? nRows - 1 : nRows;
            if (r >= start && r < end) out.add(((r - start) / rowBand) % 2 == 0 ? "band1Horz" : "band2Horz");
        }
        if (!noVBand) {
            int start = firstCol ? 1 : 0;
            int end = lastCol ? nCols - 1 : nCols;
            if (c >= start && c < end) out.add(((c - start) / colBand) % 2 == 0 ? "band1Vert" : "band2Vert");
        }
        if (header) out.add("firstRow");
        if (footer) out.add("lastRow");
        if (left) out.add("firstCol");
        if (right) out.add("lastCol");
        // A table laid out right to left shows its first column on the right, so its corners swap over.
        if (header && left) out.add(rtl ? "neCell" : "nwCell");
        if (header && right) out.add(rtl ? "nwCell" : "neCell");
        if (footer && left) out.add(rtl ? "seCell" : "swCell");
        if (footer && right) out.add(rtl ? "swCell" : "seCell");
        return out;
    }

    /** The paragraph formatting written in a paragraph properties element, under the keys of WordFormat. */
    static Map<String, String> paraProps(Element pPr) {
        return paraProps(pPr, Theme.EMPTY);
    }

    /** The paragraph formatting with the theme colours of the file resolved, under the keys of WordFormat. */
    static Map<String, String> paraProps(Element pPr, Theme theme) {
        Map<String, String> m = new HashMap<>();
        if (pPr == null) return m;
        boolean bidi = flagOn(pPr, "bidi");
        if (firstNamed(pPr, "bidi") != null) m.put(WordFormat.BIDI, bidi ? WordFormat.ON : "0");
        Element jc = firstNamed(pPr, "jc");
        if (jc != null && attr(jc, "val") != null) m.put(WordFormat.JC, attr(jc, "val"));
        Element sp = firstNamed(pPr, "spacing");
        if (sp != null) {
            putNum(m, WordFormat.BEFORE, attr(sp, "before"), 0, 20000);
            putNum(m, WordFormat.AFTER, attr(sp, "after"), 0, 20000);
            putNum(m, WordFormat.LINE, attr(sp, "line"), 0, 10000);
            String rule = attr(sp, "lineRule");
            if (rule != null) m.put(WordFormat.LINE_RULE, rule);
        }
        Element ind = firstNamed(pPr, "ind");
        if (ind != null) {
            // In a right-to-left paragraph "start" is the right side and "end" the left side.
            String start = attr(ind, "start");
            String end = attr(ind, "end");
            String left = attr(ind, "left");
            String right = attr(ind, "right");
            if (left == null) left = bidi ? end : start;
            if (right == null) right = bidi ? start : end;
            putNum(m, WordFormat.IND_LEFT, left, 0, 4000);
            putNum(m, WordFormat.IND_RIGHT, right, 0, 4000);
            Integer hang = num(attr(ind, "hanging"), 0, 4000);
            Integer first = num(attr(ind, "firstLine"), 0, 4000);
            if (hang != null) {
                m.put(WordFormat.IND_FIRST, Integer.toString(-hang));
            } else if (first != null) {
                m.put(WordFormat.IND_FIRST, Integer.toString(first));
            }
        }
        Element shd = firstNamed(pPr, "shd");
        String fill = shd == null ? null : WordFormat.hex(attr(shd, "fill"));
        if (fill == null && shd != null && theme != null) {
            fill = theme.colour(attr(shd, "themeFill"), attr(shd, "themeShade"), attr(shd, "themeTint"));
        }
        if (fill != null) m.put(WordFormat.SHADE, fill);
        Element tabs = firstNamed(pPr, "tabs");
        if (tabs != null) {
            StringBuilder sb = new StringBuilder();
            for (Element t : DocxTree.children(tabs)) {
                if (!"tab".equals(t.getLocalName())) continue;
                String v = attr(t, "val");
                // A clear stop takes a stop away and a bar stop draws a line: text lands on neither of them.
                if ("clear".equals(v) || "bar".equals(v)) continue;
                int pos = intOf(attr(t, "pos"), 1, 100000, -1);
                if (pos < 0) continue;
                if (sb.length() > 0) sb.append(',');
                sb.append(pos).append(':').append(v == null ? "left" : v);
                String leader = attr(t, "leader");
                if (leader != null && !leader.isEmpty() && !"none".equals(leader)) sb.append(':').append(leader);
            }
            if (sb.length() > 0) m.put(WordFormat.TABS, sb.toString());
        }
        // A border on any side draws a box around the paragraph, as Word does: a text box and a note box use it.
        Element pBdr = firstNamed(pPr, "pBdr");
        if (pBdr != null) {
            for (String side : new String[] {"top", "left", "bottom", "right"}) {
                Element b = firstNamed(pBdr, side);
                if (b == null) continue;
                String v = attr(b, "val");
                if (v != null && ("none".equals(v) || "nil".equals(v))) continue;
                m.put(WordFormat.BOX, WordFormat.ON);
                String bc = WordFormat.hex(attr(b, "color"));
                if (bc != null) m.put(WordFormat.BOX_COLOUR, bc);
                break;
            }
        }
        // The list number and level, direct or from a style. A numId of 0 turns the list off.
        Element numPr = firstNamed(pPr, "numPr");
        if (numPr != null) {
            Element numEl = firstNamed(numPr, "numId");
            String id = numEl == null ? null : attr(numEl, "val");
            if (id != null && !id.trim().isEmpty()) m.put(WordFormat.NUM_ID, id.trim());
            Element ilvl = firstNamed(numPr, "ilvl");
            String lvl = ilvl == null ? null : attr(ilvl, "val");
            if (lvl != null && !lvl.trim().isEmpty()) m.put(WordFormat.NUM_LVL, lvl.trim());
        }
        return m;
    }

    /** The run formatting written in a run properties element, under the keys of WordFormat. */
    static Map<String, String> runProps(Element rPr) {
        return runProps(rPr, Theme.EMPTY);
    }

    /** The run formatting with the theme colours and fonts of the file resolved, under the keys of WordFormat. */
    static Map<String, String> runProps(Element rPr, Theme theme) {
        Map<String, String> m = new HashMap<>();
        if (rPr == null) return m;
        flagInto(m, WordFormat.BOLD, rPr, "b");
        flagInto(m, WordFormat.ITALIC, rPr, "i");
        flagInto(m, WordFormat.STRIKE, rPr, "strike");
        // Word writes the marks of complex scripts (Arabic, Hebrew) as bCs, iCs and szCs: they count when the plain
        // mark is absent, so Arabic bold and size show as Word shows them.
        if (!m.containsKey(WordFormat.BOLD)) flagInto(m, WordFormat.BOLD, rPr, "bCs");
        if (!m.containsKey(WordFormat.ITALIC)) flagInto(m, WordFormat.ITALIC, rPr, "iCs");
        // Kept apart as well, so a run of Arabic takes these over the plain marks whatever the plain marks say.
        flagInto(m, WordFormat.CS_BOLD, rPr, "bCs");
        flagInto(m, WordFormat.CS_ITALIC, rPr, "iCs");
        Element va = firstNamed(rPr, "vertAlign");
        String vert = va == null ? null : attr(va, "val");
        if ("superscript".equals(vert) || "subscript".equals(vert)) m.put(WordFormat.VERT, vert);
        // The underline keeps the value the file writes - single, double, wave, words - because the reading draws
        // each of them its own way; only "none" and an absent mark mean no underline.
        Element u = firstNamed(rPr, "u");
        if (u != null) {
            String v = attr(u, "val");
            m.put(WordFormat.UNDERLINE, v == null || v.isEmpty() ? "single" : v);
        }
        Element uColor = firstNamed(rPr, "uColor");
        if (uColor != null) {
            String uc = WordFormat.hex(attr(uColor, "val"));
            if (uc != null) m.put(WordFormat.U_COLOR, uc);
        }
        flagInto(m, WordFormat.CAPS, rPr, "caps");
        flagInto(m, WordFormat.SMALL_CAPS, rPr, "smallCaps");
        Element spacing = firstNamed(rPr, "spacing");
        if (spacing != null && attr(spacing, "val") != null) m.put(WordFormat.SPACING, attr(spacing, "val"));
        Element position = firstNamed(rPr, "position");
        if (position != null && attr(position, "val") != null) m.put(WordFormat.POSITION, attr(position, "val"));
        Element scale = firstNamed(rPr, "w");
        if (scale != null && attr(scale, "val") != null) m.put(WordFormat.CHAR_SCALE, attr(scale, "val"));
        Element c = firstNamed(rPr, "color");
        String colour = c == null ? null : WordFormat.hex(attr(c, "val"));
        if (colour == null && c != null && theme != null) {
            colour = theme.colour(attr(c, "themeColor"), attr(c, "themeShade"), attr(c, "themeTint"));
        }
        if (colour != null) m.put(WordFormat.COLOR, colour);
        Element hl = firstNamed(rPr, "highlight");
        String high = hl == null ? null : WordFormat.highlight(attr(hl, "val"));
        if (high != null) m.put(WordFormat.HIGHLIGHT, high);
        Element shd = firstNamed(rPr, "shd");
        String fill = shd == null ? null : WordFormat.hex(attr(shd, "fill"));
        if (fill == null && shd != null && theme != null) {
            fill = theme.colour(attr(shd, "themeFill"), attr(shd, "themeShade"), attr(shd, "themeTint"));
        }
        if (fill != null) m.put(WordFormat.RUN_SHADE, fill);
        Element sz = firstNamed(rPr, "sz");
        Element szCs = firstNamed(rPr, "szCs");
        if (szCs != null) putNum(m, WordFormat.CS_SIZE, attr(szCs, "val"), 8, 144);
        if (sz == null) sz = szCs;
        if (sz != null) putNum(m, WordFormat.SIZE, attr(sz, "val"), 8, 144);
        Element fonts = firstNamed(rPr, "rFonts");
        if (fonts != null) {
            // The face the file asks for is kept as written, so the view can draw Arabic at the width of that face:
            // a complex-script name wins, because that is the face an Arabic run is drawn in.
            String csFace = attr(fonts, "cs");
            if (csFace == null && theme != null) csFace = theme.fontName(attr(fonts, "cstheme"));
            String name = attr(fonts, "ascii");
            if (name == null) name = attr(fonts, "hAnsi");
            if (name == null) name = attr(fonts, "cs");
            if (name == null && theme != null) {
                name = theme.fontName(attr(fonts, "asciiTheme"));
                if (name == null) name = theme.fontName(attr(fonts, "hAnsiTheme"));
                if (name == null) name = theme.fontName(attr(fonts, "cstheme"));
            }
            String family = WordFormat.family(name);
            if (family != null) m.put(WordFormat.FONT, family);
            String face = csFace != null ? csFace : name;
            if (face != null && !face.trim().isEmpty()) m.put(WordFormat.FACE, face.trim());
        }
        return m;
    }

    /** A flag written in run or paragraph properties: on when present without "0", off when written as "0". */
    private static void flagInto(Map<String, String> m, String key, Element props, String name) {
        if (firstNamed(props, name) != null) m.put(key, flagOn(props, name) ? WordFormat.ON : "0");
    }

    private static void putNum(Map<String, String> m, String key, String v, int min, int max) {
        Integer n = num(v, min, max);
        if (n != null) m.put(key, Integer.toString(n));
    }

    /** The whole number of a text in the range, or null when it is missing, not a number or out of range. */
    private static Integer num(String v, int min, int max) {
        if (v == null) return null;
        try {
            int n = Integer.parseInt(v.trim());
            return n < min || n > max ? null : n;
        } catch (NumberFormatException ex) {
            return null;
        }
    }

    /** A whole number in a range, or the fallback when the text is missing, not a number or out of range. */
    static int intOf(String v, int min, int max, int fallback) {
        if (v == null) return fallback;
        try {
            int n = Integer.parseInt(v.trim());
            return n < min || n > max ? fallback : n;
        } catch (NumberFormatException ex) {
            return fallback;
        }
    }

    /** 1 to 3 for "heading 1" to "heading 3" and for "title", otherwise 0. Input is lower case. */
    private static int levelOf(String s) {
        if (s.equals("title")) return 1;
        if (s.startsWith("heading ")) return digitLevel(s.substring(8).trim());
        if (s.startsWith("heading")) return digitLevel(s.substring(7).trim());
        return 0;
    }

    private static int digitLevel(String d) {
        if (d.equals("1")) return 1;
        if (d.equals("2")) return 2;
        if (d.equals("3")) return 3;
        return 0;
    }

    /** The parser used for every part: no DTD, no entity expansion, secure mode where the parser allows it. */
    static Document parseXml(byte[] b) throws IOException {
        String text = new String(b, StandardCharsets.UTF_8);
        // A DTD can hide entity tricks in any of the three encodings, so each one is checked.
        if (FileGuard.declaresDtd(text) || FileGuard.declaresDtd(new String(b, StandardCharsets.UTF_16LE))
                || FileGuard.declaresDtd(new String(b, StandardCharsets.UTF_16BE))) {
            throw new IOException(MSG_UNSAFE);
        }
        DocumentBuilderFactory f = DocumentBuilderFactory.newInstance();
        f.setNamespaceAware(true);
            // No Xerces-only feature is asked for: Android's parser rejects those, and a hardening switch must never
            // be the reason a file will not open. The DTD check above is what refuses the risky files.
        try {
            f.setFeature(XMLConstants.FEATURE_SECURE_PROCESSING, true);
        } catch (Exception ignored) {
            // This parser does not support the switch. The check above already refuses the risky files.
        }
        f.setExpandEntityReferences(false);
        try {
            javax.xml.parsers.DocumentBuilder builder = f.newDocumentBuilder();
            builder.setErrorHandler(new org.xml.sax.helpers.DefaultHandler() {
                @Override
                public void error(org.xml.sax.SAXParseException e) {
                    // Silent: the caller gets the plain message, not the parser's text.
                }

                @Override
                public void fatalError(org.xml.sax.SAXParseException e) throws org.xml.sax.SAXException {
                    throw e;
                }
            });
            return builder.parse(new ByteArrayInputStream(b));
        } catch (Exception ex) {
            throw new IOException(MSG_BROKEN, ex);
        }
    }

    // ---- Walking the body --------------------------------------------------------------------------------

    /** The words of a formula in order, which is what the paragraph's text keeps for search and copy. */
    /** A compact shape of a math tree for the probe: kind, items and rows, a few levels deep. */
    /** The first colour the equation's own runs set, 0 when none does. */
    private static int treeColour(com.hyv.excelviewer.math.Omml.Node n) {
        if (n == null) return 0;
        if (n.kind == com.hyv.excelviewer.math.Omml.Kind.RUN && n.colour != 0) return n.colour;
        for (com.hyv.excelviewer.math.Omml.Node kid : n.items) {
            int c = treeColour(kid);
            if (c != 0) return c;
        }
        for (java.util.List<com.hyv.excelviewer.math.Omml.Node> row : n.rows)
            for (com.hyv.excelviewer.math.Omml.Node cell : row) {
                int c = treeColour(cell);
                if (c != 0) return c;
            }
        return 0;
    }

    /** Whether any of the equation's own runs is bold. */
    private static boolean treeBold(com.hyv.excelviewer.math.Omml.Node n) {
        if (n == null) return false;
        if (n.kind == com.hyv.excelviewer.math.Omml.Kind.RUN && n.bold) return true;
        for (com.hyv.excelviewer.math.Omml.Node kid : n.items) if (treeBold(kid)) return true;
        for (java.util.List<com.hyv.excelviewer.math.Omml.Node> row : n.rows)
            for (com.hyv.excelviewer.math.Omml.Node cell : row) if (treeBold(cell)) return true;
        return false;
    }

    private static String describe(com.hyv.excelviewer.math.Omml.Node n, int depth) {
        if (n == null) return "-";
        StringBuilder sb = new StringBuilder();
        sb.append(n.kind).append('[').append(n.items.size()).append('/').append(n.rows.size()).append(']');
        if (depth >= 3) return sb.toString();
        sb.append('(');
        for (com.hyv.excelviewer.math.Omml.Node kid : n.items) sb.append(describe(kid, depth + 1)).append(' ');
        for (java.util.List<com.hyv.excelviewer.math.Omml.Node> row : n.rows) {
            sb.append('|');
            for (com.hyv.excelviewer.math.Omml.Node cell : row) sb.append(describe(cell, depth + 1)).append(' ');
        }
        return sb.append(')').toString();
    }

    private static String flatMath(com.hyv.excelviewer.math.Omml.Node n) {
        StringBuilder sb = new StringBuilder();
        flatMath(n, sb);
        return sb.toString();
    }

    private static void flatMath(com.hyv.excelviewer.math.Omml.Node n, StringBuilder sb) {
        if (n == null) return;
        if (n.kind == com.hyv.excelviewer.math.Omml.Kind.RUN) {
            if (n.text != null) sb.append(n.text);
            return;
        }
        if (n.kind == com.hyv.excelviewer.math.Omml.Kind.NARY && n.text != null) sb.append(n.text);
        for (com.hyv.excelviewer.math.Omml.Node kid : n.items) flatMath(kid, sb);
        for (java.util.List<com.hyv.excelviewer.math.Omml.Node> row : n.rows) {
            for (com.hyv.excelviewer.math.Omml.Node cell : row) flatMath(cell, sb);
        }
    }

    private static final class Acc {
        final StringBuilder text = new StringBuilder();
        int runs;
        int boldRuns;
        int italicRuns;
        int sizeHalfPt;
        boolean pageBreak;
        /** Set while a tracked deletion holds the run: the run shows struck through, as Word marks it. */
        boolean inDel;
        /** The comment ranges open at this point of the text, by comment id. */
        final Map<String, Integer> commentOpen = new HashMap<>();
        /** Set while a hyperlink holds the run: the run shows as a link, blue and underlined, as Word draws it. */
        boolean inLink;
        /** The link target of the hyperlink holding the run, or empty. */
        String linkUrl;
        /** Set when Word's own page break mark opens this paragraph: the paragraph starts a new page. */
        boolean pageBreakBeforeMark;
        final List<Span> spans = new ArrayList<>();
        /** The footnotes and endnotes this paragraph refers to, in the order the references appear. */
        final List<String> notes = new ArrayList<>();

        boolean bold() {
            return runs > 0 && boldRuns == runs;
        }

        boolean italic() {
            return runs > 0 && italicRuns == runs;
        }
    }

    private static final class Walker {
        private final Map<String, Integer> levels;
        private final Map<String, String> rels;
        private final Map<String, byte[]> media;
        /** Every xml part of the file, so a drawing can reach a chart part as well as a picture. */
        private final Map<String, byte[]> parts;
        private final Set<String> skipped;
        private final ListNumbers numbers;
        private final int[] shown = {0};
        final List<Block> blocks = new ArrayList<>();
        final List<Bookmark> bookmarks = new ArrayList<>();
        private long textBytes = 0;
        private int paragraphs = 0;
        boolean truncated = false;
        private boolean stop = false;
        /** True when the next block starts a new page, after a page or section break. */
        private boolean breakNext = false;
        /** The label each footnote or endnote id shows, from the notes parts. */
        private final Map<String, String> footLabels;
        private final Map<String, String> endLabels;
        /** The drawn shape of the paragraph being read, or null for none. */
        private String shapeKind;
        /** The DrawingML and text box shapes met in the paragraph being read. */
        private List<DocxShapes.Shape> shapes = new ArrayList<>();
        private String shapeFill;
        private String shapeStroke;
        private String shapeW;
        private String shapeH;

        /** The style id of the paragraph being read, for the runs in it. Null when it names none. */
        private String paraStyle;
        private final WordStyles formats;
        private final Map<String, String> commentLabels;
        private final Theme theme;

        Walker(Map<String, Integer> levels, WordStyles formats, Map<String, String> rels,
                Map<String, byte[]> media, Set<String> skipped, ListNumbers numbers,
                Map<String, String> footLabels, Map<String, String> endLabels,
                Map<String, String> commentLabels, Theme theme, Map<String, byte[]> parts) {
            this.levels = levels;
            this.formats = formats;
            this.rels = rels;
            this.media = media;
            this.skipped = skipped;
            this.numbers = numbers;
            this.footLabels = footLabels;
            this.endLabels = endLabels;
            this.commentLabels = commentLabels;
            this.theme = theme;
            this.parts = parts;
        }

        void body(Element container) {
            for (Element c : DocxTree.children(container)) {
                if (stop) return;
                String n = c.getLocalName();
                if ("p".equals(n)) {
                    paragraph(c);
                } else if ("tbl".equals(n)) {
                    bookmarkScan(c);
                    table(c);
                } else if ("sdt".equals(n)) {
                    Element content = firstNamed(c, "sdtContent");
                    if (content != null) body(content);
                } else if ("AlternateContent".equals(n)) {
                    // Word takes the first choice it can run; the fallback stands in when there is none.
                    Element pick = firstNamed(c, "Choice");
                    if (pick == null) pick = firstNamed(c, "Fallback");
                    if (pick != null) body(pick);
                } else if ("bookmarkStart".equals(n)) {
                    bookmark(c);
                }
            }
        }

        /** The visible bookmarks sitting directly on an element, each bound to the block that comes next. */
        private void bookmarkScan(Element container) {
            for (Element c : DocxTree.children(container)) {
                if ("bookmarkStart".equals(c.getLocalName())) bookmark(c);
            }
        }

        private void bookmark(Element start) {
            String name = attr(start, "name");
            // Word hides the bookmarks whose name starts with an underscore (its own anchors), and so do we.
            if (name == null || name.startsWith("_")) return;
            bookmarks.add(new Bookmark(name, blocks.size()));
        }

        private void paragraph(Element p) {
            if (paragraphs >= MAX_PARAGRAPHS) {
                cut();
                return;
            }
            paragraphs++;
            bookmarkScan(p);
            Element pPr = firstNamed(p, "pPr");
            paraStyle = styleIdOf(pPr);
            shapeKind = null;
            shapes = new ArrayList<>();
            Acc acc = new Acc();
            collect(p, acc);
            String text = take(acc.text.toString());
            Map<String, String> direct = paraProps(pPr, theme);
            Map<String, String> para = new HashMap<>(formats.paragraph(paraStyle));
            para.putAll(direct);
            // An empty paragraph is as tall as its paragraph mark, and the mark's size is written in the paragraph
            // properties, not in a run. Without it the blank lines a file uses to push a title down its cover
            // collapse to the default size, and the title lands at the top of the page over the labels. The mark
            // carries two sizes, the Latin and the complex-script one, and the taller of the two lines is the one
            // that shows, as Word lays it.
            if (acc.runs == 0) {
                Element mark = pPr == null ? null : firstNamed(pPr, "rPr");
                if (mark != null) {
                    Map<String, String> markFmt = runProps(mark, theme);
                    int markHalf = Math.max(WordFormat.twips(markFmt, WordFormat.SIZE, 8, 144, 0),
                            WordFormat.twips(markFmt, WordFormat.CS_SIZE, 8, 144, 0));
                    if (markHalf > 0) acc.sizeHalfPt = markHalf;
                    String markFace = markFmt.get(WordFormat.FACE);
                    if (markFace != null && !para.containsKey(WordFormat.FACE)) para.put(WordFormat.FACE, markFace);
                }
            }
            if (shapeKind != null) {
                para.put(WordFormat.SHAPE, shapeKind);
                if (shapeFill != null) para.put(WordFormat.SHAPE_FILL, shapeFill);
                if (shapeStroke != null) para.put(WordFormat.SHAPE_STROKE, shapeStroke);
                if (shapeW != null) para.put(WordFormat.SHAPE_W, shapeW);
                if (shapeH != null) para.put(WordFormat.SHAPE_H, shapeH);
            }
            boolean brk = breakNext || acc.pageBreakBeforeMark || (pPr != null && flagOn(pPr, "pageBreakBefore"));
            breakNext = acc.pageBreak || sectionBreak(pPr);
            String marker = null;
            int level = 0;
            // The list comes from the paragraph, or from its style when the paragraph names none.
            String numId = para.get(WordFormat.NUM_ID);
            if (numId != null && !"0".equals(numId)) {
                level = intOf(para.get(WordFormat.NUM_LVL), 0, ListNumbers.LEVELS - 1, 0);
                marker = numbers.next(numId, level);
                // The list level's indents apply unless the paragraph sets its own.
                Map<String, String> lv = numbers.paragraph(numId, level);
                for (String key : LIST_INDENTS) {
                    if (!direct.containsKey(key) && lv.containsKey(key)) para.put(key, lv.get(key));
                }
            }
            int align = WordFormat.align(para);
            int indent = WordFormat.twips(para, WordFormat.IND_LEFT, 0, 4000, -1);
            if (marker != null && indent < 0) indent = 720 * (level + 1);
            blocks.add(Block.paragraph(text, headingOf(p), acc.bold(), acc.italic(), pictures(p), align,
                    Math.max(0, indent), acc.sizeHalfPt, marker, brk, para, clip(acc.spans, text.length())));
            if (!shapes.isEmpty()) blocks.get(blocks.size() - 1).shapes = Collections.unmodifiableList(shapes);
            if (!acc.notes.isEmpty()) {
                blocks.get(blocks.size() - 1).noteLabels = Collections.unmodifiableList(new ArrayList<>(acc.notes));
            }
            int toc = tocLevel(p);
            if (toc > 0) blocks.get(blocks.size() - 1).tocLevel = toc;
            blocks.get(blocks.size() - 1).pageBreakAfter = acc.pageBreak;
            blocks.get(blocks.size() - 1).sectionBreakAfter = sectionBreak(pPr);
            blocks.get(blocks.size() - 1).section = sectIndex;
            Element endSect = pPr == null ? null : firstNamed(pPr, "sectPr");
            if (endSect != null) closeSection(endSect);
        }

        /** The index of the first block of the section being read, and of the section itself. */
        int sectStart = 0;
        int sectIndex = 0;

        /** Gives the blocks read since the last section end the columns of the section that ends here. */
        void closeSection(Element sect) {
            Element cols = firstNamed(sect, "cols");
            int n = cols == null ? 1 : intOf(attr(cols, "num"), 1, 6, 1);
            int gap = cols == null ? 720 : intOf(attr(cols, "space"), 0, 4000, 720);
            for (int k = sectStart; k < blocks.size(); k++) {
                blocks.get(k).cols = n;
                blocks.get(k).colGapTw = gap;
            }
            sectStart = blocks.size();
            sectIndex++;
        }

        /** The runs cut to the text that was kept, with neighbouring runs of the same formatting joined. */
        private List<Span> clip(List<Span> spans, int length) {
            List<Span> out = new ArrayList<>();
            for (Span s : spans) {
                int end = Math.min(s.end, length);
                if (s.start >= end) continue;
                int last = out.size() - 1;
                if (last >= 0 && out.get(last).end == s.start && out.get(last).format.equals(s.format)) {
                    out.set(last, new Span(out.get(last).start, end, s.format, s.math));
                } else {
                    out.add(new Span(s.start, end, s.format, s.math));
                }
            }
            return out;
        }

        private String styleIdOf(Element pPr) {
            Element st = pPr == null ? null : firstNamed(pPr, "pStyle");
            return st == null ? null : attr(st, "val");
        }

        /** The pictures of a paragraph in order, each resolved to its media part or to a plain note. */
        private List<DocxImages.Picture> pictures(Element p) {
            List<DocxImages.Ref> refs = DocxImages.refs(p);
            if (refs.isEmpty()) return Collections.emptyList();
            List<DocxImages.Picture> out = new ArrayList<>();
            for (DocxImages.Ref r : refs) {
                out.add(DocxImages.resolve(r, rels, media, skipped, shown));
            }
            return out;
        }

        private void table(Element tbl) {
            boolean brk = breakNext;
            breakNext = false;
            List<Integer> widths = new ArrayList<>();
            Element grid = firstNamed(tbl, "tblGrid");
            if (grid != null) {
                for (Element gc : DocxTree.children(grid)) {
                    if (!"gridCol".equals(gc.getLocalName()) || widths.size() >= MAX_CELLS_PER_ROW) continue;
                    widths.add(intOf(attr(gc, "w"), 0, 30000, 0));
                }
            }
            List<List<String>> rows = new ArrayList<>();
            List<List<Integer>> spans = new ArrayList<>();
            List<List<String>> fills = new ArrayList<>();
            List<List<Boolean>> borderless = new ArrayList<>();
            List<List<List<DocxImages.Picture>>> cellPics = new ArrayList<>();
            List<List<Integer>> lineWidths = new ArrayList<>();
            Element tblPr = firstNamed(tbl, "tblPr");
            Element tblBorders = tblPr == null ? null : firstNamed(tblPr, "tblBorders");
            boolean none = false;
            String border = null;
            int borderHalf = 0;
            if (tblBorders != null) {
                boolean any = false;
                for (String side : new String[] {"top", "left", "bottom", "right", "insideH", "insideV"}) {
                    Element b = firstNamed(tblBorders, side);
                    if (b == null) continue;
                    String v = attr(b, "val");
                    if (v != null && ("none".equals(v) || "nil".equals(v))) continue;
                    any = true;
                    if (border == null) border = borderColour(b, theme);
                    if (borderHalf == 0) borderHalf = intOf(attr(b, "sz"), 0, 96, 0);
                }
                // A table whose borders are all none draws no grid, as Word shows it.
                none = !any;
            }
            // A table the file marks bidiVisual lays its columns right to left, as Word shows it. A table that does
            // not carry the mark stays left to right, whatever the direction of the text around it.
            boolean rtl = tblPr != null && onOff(firstNamed(tblPr, "bidiVisual"), false);
            // A table style paints the grid and the cells of a table the file writes no look on, as Word does.
            Element styleEl = tblPr == null ? null : firstNamed(tblPr, "tblStyle");
            WordTableStyle style = formats.tableStyle(styleEl == null ? null : attr(styleEl, "val"));
            // How many rows or columns make one band: the table's own setting wins over its style's.
            int rowBand = intOf(attrOf(tblPr, "tblStyleRowBandSize", "val"), 1, 12,
                    style == null ? 1 : style.rowsPerBand());
            int colBand = intOf(attrOf(tblPr, "tblStyleColBandSize", "val"), 1, 12,
                    style == null ? 1 : style.colsPerBand());
            if (tblBorders == null && style != null) {
                border = style.border;
                none = style.bordersNone;
            }
            // Which parts of the style paint the table: its own look settings say, and Word's default look when the
            // file writes none.
            Element lookEl = tblPr == null ? null : firstNamed(tblPr, "tblLook");
            boolean firstRow = true;
            boolean lastRow = false;
            boolean firstCol = true;
            boolean lastCol = false;
            boolean noHBand = false;
            boolean noVBand = true;
            if (lookEl != null) {
                firstRow = lookFlag(lookEl, "firstRow", 0x0020, firstRow);
                lastRow = lookFlag(lookEl, "lastRow", 0x0040, lastRow);
                firstCol = lookFlag(lookEl, "firstColumn", 0x0080, firstCol);
                lastCol = lookFlag(lookEl, "lastColumn", 0x0100, lastCol);
                noHBand = lookFlag(lookEl, "noHBand", 0x0200, noHBand);
                noVBand = lookFlag(lookEl, "noVBand", 0x0400, noVBand);
            }
            for (Element tr : DocxTree.children(tbl)) {
                if (stop) break;
                if (!"tr".equals(tr.getLocalName())) continue;
                if (rows.size() >= MAX_TABLE_ROWS) {
                    cut();
                    break;
                }
                List<String> cells = new ArrayList<>();
                List<Integer> rowSpans = new ArrayList<>();
                List<String> rowFills = new ArrayList<>();
                List<Boolean> rowNone = new ArrayList<>();
                List<Integer> rowWidths = new ArrayList<>();
                List<List<DocxImages.Picture>> rowPictures = new ArrayList<>();
                for (Element tc : DocxTree.children(tr)) {
                    if (!"tc".equals(tc.getLocalName())) continue;
                    if (cells.size() >= MAX_CELLS_PER_ROW) {
                        truncated = true;
                        break;
                    }
                    List<String> parts = new ArrayList<>();
                    cellParts(tc, parts);
                    StringBuilder joined = new StringBuilder();
                    for (int i = 0; i < parts.size(); i++) {
                        if (i > 0) joined.append('\n');
                        joined.append(parts.get(i));
                    }
                    boolean dropped = stop || vmergeCont(tc);
                    cells.add(dropped ? "" : take(joined.toString()));
                    // A cell's own pictures are shown inside the cell; a merged continuation owns none of its own.
                    List<DocxImages.Picture> pics = new ArrayList<>();
                    if (!dropped) cellPictures(tc, pics);
                    rowPictures.add(Collections.unmodifiableList(pics));
                    rowSpans.add(gridSpan(tc));
                    rowFills.add(cellFill(tc));
                    rowNone.add(cellBorderless(tc));
                    rowWidths.add(cellBorderHalfPt(tc));
                }
                rows.add(cells);
                spans.add(rowSpans);
                fills.add(rowFills);
                borderless.add(rowNone);
                lineWidths.add(Collections.unmodifiableList(rowWidths));
                cellPics.add(Collections.unmodifiableList(rowPictures));
            }
            List<List<String>> lines = new ArrayList<>();
            if (style != null) {
                int nRows = rows.size();
                for (int r = 0; r < nRows; r++) {
                    List<String> rowFill = fills.get(r);
                    List<Boolean> rowNone = borderless.get(r);
                    List<String> rowLines = new ArrayList<>();
                    int nCols = rowFill.size();
                    for (int c = 0; c < nCols; c++) {
                        WordTableStyle.Look merged = null;
                        for (String part : styleParts(r, c, nRows, nCols, firstRow, lastRow, firstCol, lastCol,
                                noHBand, noVBand, rowBand, colBand, rtl)) {
                            WordTableStyle.Look lk = style.part(part);
                            if (lk != null) merged = merged == null ? lk : merged.over(lk);
                        }
                        String line = null;
                        if (merged != null) {
                            if (merged.fill != null && rowFill.get(c) == null) rowFill.set(c, merged.fill);
                            if (merged.bordersSet) {
                                line = merged.border;
                                if (merged.bordersNone) rowNone.set(c, Boolean.TRUE);
                            }
                        }
                        if (rowFill.get(c) == null && style.fill != null) rowFill.set(c, style.fill);
                        rowLines.add(line);
                    }
                    lines.add(rowLines);
                }
            }
            if (!rows.isEmpty()) {
                Block t = Block.table(rows, widths, brk, spans,
                        new TableLook(border, none, fills, borderless, rtl, lines, lineWidths, borderHalf));
                t.cellPictures = Collections.unmodifiableList(cellPics);
                t.section = sectIndex;
                blocks.add(t);
            }
        }

        /** The pictures of a cell, in order, from every paragraph it holds, a nested table included. */
        private void cellPictures(Element container, List<DocxImages.Picture> out) {
            for (Element c : DocxTree.children(container)) {
                String n = c.getLocalName();
                if ("p".equals(n)) {
                    out.addAll(pictures(c));
                } else if ("tbl".equals(n)) {
                    for (Element tr : DocxTree.children(c)) {
                        if (!"tr".equals(tr.getLocalName())) continue;
                        for (Element tc : DocxTree.children(tr)) {
                            if ("tc".equals(tc.getLocalName())) cellPictures(tc, out);
                        }
                    }
                } else if ("sdt".equals(n)) {
                    Element content = firstNamed(c, "sdtContent");
                    if (content != null) cellPictures(content, out);
                }
            }
        }

        /** The background of a cell, from its shading; the theme fill counts when no plain fill is written. */
        private String cellFill(Element tc) {
            Element tcPr = firstNamed(tc, "tcPr");
            Element shd = tcPr == null ? null : firstNamed(tcPr, "shd");
            if (shd == null) return null;
            String fill = WordFormat.hex(attr(shd, "fill"));
            if (fill == null && theme != null) {
                fill = theme.colour(attr(shd, "themeFill"), attr(shd, "themeShade"), attr(shd, "themeTint"));
            }
            return fill;
        }

        /** True when the cell's own borders are all none: it draws no grid lines, as Word shows it. */
        private boolean cellBorderless(Element tc) {
            Element tcPr = firstNamed(tc, "tcPr");
            Element cb = tcPr == null ? null : firstNamed(tcPr, "tcBorders");
            if (cb == null) return false;
            for (String side : new String[] {"top", "left", "bottom", "right"}) {
                Element b = firstNamed(cb, side);
                if (b == null) continue;
                String v = attr(b, "val");
                if (v == null || !("none".equals(v) || "nil".equals(v))) return false;
            }
            return true;
        }

        /** The widest line the cell draws on its own sides, in half points; 0 when it writes none. */
        private int cellBorderHalfPt(Element tc) {
            Element tcPr = firstNamed(tc, "tcPr");
            Element cb = tcPr == null ? null : firstNamed(tcPr, "tcBorders");
            if (cb == null) return 0;
            int widest = 0;
            for (String side : new String[] {"top", "left", "bottom", "right", "start", "end", "insideH", "insideV"}) {
                Element b = firstNamed(cb, side);
                if (b == null) continue;
                String v = attr(b, "val");
                if (v != null && ("none".equals(v) || "nil".equals(v))) continue;
                widest = Math.max(widest, intOf(attr(b, "sz"), 0, 96, 0));
            }
            return widest;
        }

        /** True when the cell continues a vertical merge: Word keeps its text in the top cell of the merge. */
        private boolean vmergeCont(Element tc) {
            Element tcPr = firstNamed(tc, "tcPr");
            Element vm = tcPr == null ? null : firstNamed(tcPr, "vMerge");
            if (vm == null) return false;
            String v = attr(vm, "val");
            return v == null || "continue".equals(v);
        }

        /** The number of grid columns a cell spans, from its properties. 1 when it spans none. */
        private int gridSpan(Element tc) {
            Element tcPr = firstNamed(tc, "tcPr");
            Element gs = tcPr == null ? null : firstNamed(tcPr, "gridSpan");
            return intOf(gs == null ? null : attr(gs, "val"), 1, MAX_CELLS_PER_ROW, 1);
        }

        /** The paragraph texts of a cell, nested tables included, in reading order. */
        private void cellParts(Element container, List<String> out) {
            for (Element c : DocxTree.children(container)) {
                String n = c.getLocalName();
                if ("p".equals(n)) {
                    Acc acc = new Acc();
                    collect(c, acc);
                    out.add(acc.text.toString());
                } else if ("tbl".equals(n)) {
                    for (Element tr : DocxTree.children(c)) {
                        if (!"tr".equals(tr.getLocalName())) continue;
                        for (Element tc : DocxTree.children(tr)) {
                            if ("tc".equals(tc.getLocalName())) cellParts(tc, out);
                        }
                    }
                } else if ("sdt".equals(n)) {
                    Element content = firstNamed(c, "sdtContent");
                    if (content != null) cellParts(content, out);
                }
            }
        }

        private void cut() {
            truncated = true;
            stop = true;
        }

        /** The part of the text that still fits in the text budget. Cuts the file short when it does not fit. */
        private String take(String s) {
            long left = MAX_TEXT_BYTES - textBytes;
            long bytes = 0;
            int i = 0;
            while (i < s.length()) {
                int cp = s.codePointAt(i);
                int len = utf8Length(cp);
                if (bytes + len > left) {
                    truncated = true;
                    stop = true;
                    break;
                }
                bytes += len;
                i += Character.charCount(cp);
            }
            textBytes += bytes;
            return s.substring(0, i);
        }

        /** The level of a table of contents entry, from its style ("TOC1" to "TOC9"); 0 for any other paragraph. */
        private int tocLevel(Element p) {
            Element pPr = firstNamed(p, "pPr");
            Element style = pPr == null ? null : firstNamed(pPr, "pStyle");
            String id = style == null ? null : attr(style, "val");
            if (id == null || id.length() < 4 || !id.regionMatches(true, 0, "toc", 0, 3)) return 0;
            char c = id.charAt(3);
            return c >= '1' && c <= '9' ? c - '0' : 0;
        }

        private int headingOf(Element p) {
            Element pPr = firstNamed(p, "pPr");
            if (pPr == null) return 0;
            Element style = firstNamed(pPr, "pStyle");
            if (style != null) {
                Integer level = levels.get(attr(style, "val"));
                if (level != null) return level;
            }
            Element outline = firstNamed(pPr, "outlineLvl");
            if (outline != null) {
                String v = attr(outline, "val");
                if ("0".equals(v)) return 1;
                if ("1".equals(v)) return 2;
                if ("2".equals(v)) return 3;
            }
            return 0;
        }

        /** Collects the text of a paragraph or run. Pictures, drawings, deleted text and field codes are left out. */
        private void collect(Node container, Acc acc) {
            for (Node c = container.getFirstChild(); c != null; c = c.getNextSibling()) {
                if (!(c instanceof Element)) continue;
                Element e = (Element) c;
                String n = e.getLocalName();
                if (n == null) continue;
                switch (n) {
                    case "pPr":
                    case "rPr":
                    case "sdtPr":
                    case "tblPr":
                    case "trPr":
                    case "tcPr":
                    case "sectPr":
                    case "instrText":
                    case "drawing":
                    case "pict":
                    case "object":
                        break;
                    case "del":
                    case "moveFrom": {
                        // Tracked deletions show struck through, as Word shows them with the markup on.
                        boolean wasDel = acc.inDel;
                        acc.inDel = true;
                        collect(e, acc);
                        acc.inDel = wasDel;
                        break;
                    }
                    case "delText":
                        acc.text.append(e.getTextContent());
                        break;
                    case "commentRangeStart":
                        acc.commentOpen.put(attr(e, "id"), acc.text.length());
                        break;
                    case "commentRangeEnd": {
                        Integer from = acc.commentOpen.remove(attr(e, "id"));
                        if (from != null && from < acc.text.length()) {
                            Map<String, String> mark = new HashMap<>();
                            mark.put(WordFormat.RUN_SHADE, "FFF2CC");
                            acc.spans.add(new Span(from, acc.text.length(), mark));
                        }
                        break;
                    }
                    case "r":
                        run(e, acc);
                        break;
                    case "oMath": {
                        // The equation's words still go into the paragraph, so search, copy and the editor see them;
                        // the tree goes on the span, and the page draws the formula in their place.
                        int from = acc.text.length();
                        com.hyv.excelviewer.math.Omml.Node tree = com.hyv.excelviewer.math.Omml.math(e);
                        acc.text.append(flatMath(tree));
                        if (System.getProperty("eq.probe") != null)
                            System.out.println("EQREAD | '" + flatMath(tree).replace('\n', ' ') + "' | id "
                                    + System.identityHashCode(tree) + " | " + describe(tree, 0));
                        if (acc.text.length() > from) {
                            // The equation sits inside a run and takes that run's formatting: its colour, its weight.
                            // An empty format map here is why a red equation came out in the body's ink.
                            Map<String, String> mathFmt = acc.spans.isEmpty()
                                    ? new HashMap<>()
                                    : new HashMap<>(acc.spans.get(acc.spans.size() - 1).format);
                            // The equation's own runs carry the colour and weight Word writes on each m:r, and the
                            // paragraph around a display equation usually sets neither. Carrying them onto the span
                            // is what paints a red bold formula red and bold instead of the body's ink.
                            int treeInk = treeColour(tree);
                            if (treeInk != 0 && !mathFmt.containsKey(WordFormat.COLOR))
                                mathFmt.put(WordFormat.COLOR, String.format("%06X", treeInk & 0xFFFFFF));
                            if (treeBold(tree) && !mathFmt.containsKey(WordFormat.BOLD))
                                mathFmt.put(WordFormat.BOLD, "1");
                            if (System.getProperty("eq.probe") != null)
                                System.out.println("EQMATH id " + System.identityHashCode(tree) + " ink "
                                        + Integer.toHexString(treeInk) + " bold " + treeBold(tree) + " fmt " + mathFmt);
                            acc.spans.add(new Span(from, acc.text.length(), mathFmt, tree));
                        }
                        break;
                    }
                    case "oMathPara":
                        collect(e, acc);
                        break;
                    case "t":
                        acc.text.append(e.getTextContent());
                        break;
                    case "tab":
                        acc.text.append('\t');
                        break;
                    case "br":
                        if ("page".equals(attr(e, "type"))) acc.pageBreak = true;
                        // Every break keeps its line in the text, so the text matches the copy the editor makes and
                        // words on the two sides of a page break do not merge.
                        acc.text.append('\n');
                        break;
                    case "lastRenderedPageBreak":
                        // Word's cached note of where it broke the page on its last render, not a break in the document:
                        // it sits where Word's own layout happened to fall, so honouring it forces a break our layout
                        // did not ask for and manufactures short pages (22 pages became 34 on the first audit file).
                        // A real break is w:br type="page", w:pageBreakBefore, or a section break, and those are read
                        // on their own below.
                        break;
                    case "cr":
                        acc.text.append('\n');
                        break;
                    case "noBreakHyphen":
                        acc.text.append('-');
                        break;
                    case "footnoteReference": {
                        String label = footLabels.get(attr(e, "id"));
                        if (label != null) {
                            int from = acc.text.length();
                            acc.text.append(label);
                            acc.notes.add(label);
                            acc.spans.add(new Span(from, acc.text.length(), superscript()));
                        }
                        break;
                    }
                    case "endnoteReference": {
                        String label = endLabels.get(attr(e, "id"));
                        if (label != null) {
                            int from = acc.text.length();
                            acc.text.append(label);
                            acc.notes.add("e" + label);
                            acc.spans.add(new Span(from, acc.text.length(), superscript()));
                        }
                        break;
                    }
                    case "commentReference": {
                        String label = commentLabels.get(attr(e, "id"));
                        if (label != null) acc.text.append('[' + label + ']');
                        break;
                    }
                    case "hyperlink": {
                        boolean was = acc.inLink;
                        String wasUrl = acc.linkUrl;
                        acc.inLink = true;
                        acc.linkUrl = rels.get(attr(e, "id"));
                        collect(e, acc);
                        acc.inLink = was;
                        acc.linkUrl = wasUrl;
                        break;
                    }
                    case "AlternateContent": {
                        // Word takes the first choice it can run; the fallback stands in when there is none.
                        Element pick = firstNamed(e, "Choice");
                        if (pick == null) pick = firstNamed(e, "Fallback");
                        if (pick != null) collect(pick, acc);
                        break;
                    }
                    default:
                        collect(e, acc);
                        break;
                }
            }
        }

        /**
         * Gives a run of Arabic (or another complex script) the bold, italic and size the file keeps for that script.
         * Word writes those as bCs, iCs and szCs and leaves b, i and sz for the Latin text of the same run, so an
         * Arabic sentence that is bold at 14 pt can carry 10 pt plain Latin marks beside it. Without this the Arabic
         * came out at the Latin size, plain.
         */
        private void complexScript(CharSequence text, Map<String, String> fmt) {
            if (text == null || !isComplexScript(text)) return;
            String bold = fmt.get(WordFormat.CS_BOLD);
            if (bold != null) fmt.put(WordFormat.BOLD, bold);
            String italic = fmt.get(WordFormat.CS_ITALIC);
            if (italic != null) fmt.put(WordFormat.ITALIC, italic);
            String size = fmt.get(WordFormat.CS_SIZE);
            if (size != null) fmt.put(WordFormat.SIZE, size);
        }

        /** True when the text holds a letter of Arabic, Hebrew or another script Word formats with the cs marks. */
        private boolean isComplexScript(CharSequence text) {
            for (int i = 0; i < text.length(); i++) {
                char c = text.charAt(i);
                if (c >= 0x0590 && c <= 0x08FF) return true;
                if (c >= 0xFB1D && c <= 0xFDFF) return true;
                if (c >= 0xFE70 && c <= 0xFEFF) return true;
            }
            return false;
        }

        private void run(Element r, Acc acc) {
            Acc inner = new Acc();
            collect(r, inner);
            Element pict = firstNamed(r, "pict");
            if (shapes.size() < 40) {
                for (Element d : DocxShapes.drawings(r)) {
                    // A picture inside a group is drawn with the group, so the group is given the file's parts.
                    shapes.addAll(DocxShapes.parse(d, theme, id -> {
                        String part = rels.get(id);
                        if (part == null) return null;
                        byte[] bytes = media.get(part);
                        return bytes != null ? bytes : parts.get(part);
                    }));
                }
            }
            if (pict != null) {
                DocxShapes.Shape vml = DocxShapes.parseVml(pict);
                if (vml != null) shapes.add(vml);
                else shape(pict);
            }
            if (inner.pageBreak) acc.pageBreak = true;
            if (inner.pageBreakBeforeMark) {
                if (acc.text.length() == 0) {
                    acc.pageBreakBeforeMark = true;
                } else {
                    acc.pageBreak = true;
                }
            }
            // A run is collected into its own accumulator and merged into the paragraph's: the notes it refers to have
            // to come across with its text, and before the early return, because a run that holds only a reference has
            // no text at all.
            if (!inner.notes.isEmpty()) acc.notes.addAll(inner.notes);
            if (inner.text.length() == 0) return;
            Element rPr = firstNamed(r, "rPr");
            Element rs = rPr == null ? null : firstNamed(rPr, "rStyle");
            Map<String, String> fmt = formats.run(paraStyle, rs == null ? null : attr(rs, "val"), runProps(rPr, theme));
            if (acc.inLink) {
                fmt.put(WordFormat.UNDERLINE, "1");
                if (!fmt.containsKey(WordFormat.COLOR)) {
                    String link = theme == null ? null : theme.colour("hyperlink", null, null);
                    fmt.put(WordFormat.COLOR, link != null ? link : "0563C1");
                }
            }
            if (acc.inDel) fmt.put(WordFormat.STRIKE, "1");
            if (acc.linkUrl != null && !acc.linkUrl.isEmpty()) fmt.put(WordFormat.LINK_URL, acc.linkUrl);
            complexScript(inner.text, fmt);
            int start = acc.text.length();
            acc.text.append(inner.text);
            acc.spans.add(new Span(start, acc.text.length(), fmt));
            acc.runs++;
            if (acc.sizeHalfPt == 0) acc.sizeHalfPt = WordFormat.twips(fmt, WordFormat.SIZE, 8, 144, 0);
            if (WordFormat.flag(fmt, WordFormat.BOLD)) acc.boldRuns++;
            if (WordFormat.flag(fmt, WordFormat.ITALIC)) acc.italicRuns++;
        }

        /** A VML box or oval the paragraph draws, as Word shows it. One with a picture is left to the pictures. */
        private void shape(Element pict) {
            for (Element c : DocxTree.children(pict)) {
                String n = c.getLocalName();
                if (!"rect".equals(n) && !"oval".equals(n)) continue;
                if (firstNamed(c, "imagedata") != null) continue;
                shapeKind = n;
                // VML writes its colours with a leading '#'; the Word hex keys keep the six digits only.
                shapeFill = WordFormat.hex(stripHash(attr(c, "fillcolor")));
                shapeStroke = WordFormat.hex(stripHash(attr(c, "strokecolor")));
                String style = attr(c, "style");
                shapeW = styleNum(style, "width");
                shapeH = styleNum(style, "height");
                return;
            }
        }

        private static String stripHash(String v) {
            return v != null && v.startsWith("#") ? v.substring(1) : v;
        }

        /** The number after "key:" in a VML style string, or null when the key is not there. */
        private static String styleNum(String style, String key) {
            if (style == null) return null;
            int at = style.indexOf(key + ":");
            if (at < 0) return null;
            int i = at + key.length() + 1;
            StringBuilder sb = new StringBuilder();
            while (i < style.length() && (Character.isDigit(style.charAt(i)) || style.charAt(i) == '.')) {
                sb.append(style.charAt(i));
                i++;
            }
            return sb.length() == 0 ? null : sb.toString();
        }
    }

    /** True when the paragraph ends a section that starts a new page (a section that is not continuous). */
    private static boolean sectionBreak(Element pPr) {
        Element sect = pPr == null ? null : firstNamed(pPr, "sectPr");
        if (sect == null) return false;
        Element type = firstNamed(sect, "type");
        return type == null || !"continuous".equals(attr(type, "val"));
    }

    private static boolean flagOn(Element rPr, String name) {
        if (rPr == null) return false;
        Element f = firstNamed(rPr, name);
        if (f == null) return false;
        String v = attr(f, "val");
        return v == null || !(v.equals("0") || v.equals("false") || v.equals("off"));
    }

    private static int utf8Length(int cp) {
        if (cp < 0x80) return 1;
        if (cp < 0x800) return 2;
        if (cp < 0x10000) return 3;
        return 4;
    }

    // ---- Small DOM helpers -------------------------------------------------------------------------------

    private static Element firstNamed(Element e, String localName) {
        // A header or a footer the app itself writes carries no run properties, and a null parent here used to throw
        // and take the whole edge with it: the part read as empty and the page drew no header at all.
        if (e == null) return null;
        for (Element c : DocxTree.children(e)) {
            if (localName.equals(c.getLocalName())) return c;
        }
        return null;
    }

    /** An attribute by its local name, whatever the prefix. Null when absent. */
    private static String attr(Element e, String localName) {
        NamedNodeMap map = e.getAttributes();
        for (int i = 0; i < map.getLength(); i++) {
            Node a = map.item(i);
            String n = a.getLocalName() != null ? a.getLocalName() : a.getNodeName();
            if (n.equals(localName) || n.endsWith(":" + localName)) return a.getNodeValue();
        }
        return null;
    }
}
