package com.hyv.excelviewer;

import android.app.Activity;
import android.app.AlertDialog;
import android.app.Dialog;
import android.content.ClipData;
import android.content.ClipboardManager;
import android.content.Context;
import android.content.Intent;
import android.content.pm.ActivityInfo;
import android.content.res.Configuration;
import android.database.Cursor;
import android.graphics.Bitmap;
import android.graphics.BitmapFactory;
import android.graphics.Canvas;
import android.graphics.Color;
import android.graphics.ColorFilter;
import android.graphics.Paint;
import android.graphics.PixelFormat;
import android.graphics.Typeface;
import android.graphics.drawable.ColorDrawable;
import android.graphics.drawable.Drawable;
import android.graphics.drawable.GradientDrawable;
import android.net.Uri;
import android.os.Build;
import android.os.Bundle;
import android.os.Handler;
import android.os.Looper;
import android.print.PrintManager;
import android.provider.DocumentsContract;
import android.provider.OpenableColumns;
import android.text.Editable;
import android.text.InputType;
import android.text.Layout;
import android.text.Spannable;
import android.text.SpannableString;
import android.text.TextPaint;
import android.text.TextUtils;
import android.text.TextWatcher;
import android.util.TypedValue;
import android.view.Gravity;
import android.view.View;
import android.view.ViewGroup;
import android.view.Window;
import android.view.WindowInsets;
import android.view.inputmethod.EditorInfo;
import android.view.inputmethod.InputMethodManager;
import android.webkit.WebView;
import android.webkit.WebViewClient;
import android.widget.Button;
import android.widget.EditText;
import android.widget.FrameLayout;
import android.widget.HorizontalScrollView;
import android.widget.ImageButton;
import android.widget.ImageView;
import android.widget.LinearLayout;
import android.widget.PopupWindow;
import android.widget.ScrollView;
import android.widget.TextView;
import android.widget.Toast;
import com.hyv.excelviewer.docx.DocxEdit;
import com.hyv.excelviewer.docx.DocxImages;
import com.hyv.excelviewer.docx.DocxReader;
import com.hyv.excelviewer.docx.DocxShapes;
import com.hyv.excelviewer.docx.EdgePlace;
import com.hyv.excelviewer.docx.Placement;
import com.hyv.excelviewer.docx.ShapePlace;
import com.hyv.excelviewer.docx.WordFormat;
import com.hyv.excelviewer.pptx.PptxReader;
import com.hyv.excelviewer.pptx.PptxWriter;
import com.hyv.excelviewer.pptx.ShapeResize;
import com.hyv.excelviewer.pptx.SlideView;
import com.hyv.excelviewer.xlsx.CellFormat;
import com.hyv.excelviewer.xlsx.CellReplace;
import com.hyv.excelviewer.xlsx.CellSearch;
import com.hyv.excelviewer.xlsx.ColumnFilter;
import com.hyv.excelviewer.xlsx.ConditionMark;
import com.hyv.excelviewer.xlsx.Duplicates;
import com.hyv.excelviewer.xlsx.EntryKeyboard;
import com.hyv.excelviewer.xlsx.RangeStats;
import com.hyv.excelviewer.xlsx.ScreenLooks;
import com.hyv.excelviewer.xlsx.SheetMove;
import com.hyv.excelviewer.xlsx.SheetPictures;
import com.hyv.excelviewer.xlsx.SheetPivot;
import com.hyv.excelviewer.xlsx.SheetRules;
import com.hyv.excelviewer.xlsx.SheetText;
import com.hyv.excelviewer.xlsx.Workbook;
import java.io.ByteArrayOutputStream;
import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.text.SimpleDateFormat;
import java.util.ArrayList;
import java.util.Collections;
import java.util.Date;
import java.util.HashMap;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.UUID;

/** One screen: a top bar, sheet tabs, a value bar, the grid, and a floating bar with screen-only looks. */
public class MainActivity extends Activity implements GridView.Listener {

    private static final String XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
    private static final String THMX_MIME = "application/vnd.ms-officetheme";
    private static final String DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
    private static final String PPTX_MIME =
            "application/vnd.openxmlformats-officedocument.presentationml.presentation";
    /** The blue of the Word copy: the line under its open tab, and its blue icons. */
    private static final int WORD_BLUE = 0xFF185ABD;
    /** The light grey of the chevrons in the Word cards. */
    private static final int PANEL_CHEVRON = 0xFF9A9A9A;
    // The most bytes read from a picked file; a bigger file is refused.
    private static final int MAX_FILE_BYTES = 100 * 1024 * 1024;
    private static final int REQ_OPEN = 1, REQ_SAVE = 2, REQ_PDF = 3;
    /** The picture picked for a Word copy. */
    private static final int REQ_PICTURE = 4;
    /** The file picked again for a recent entry that could not be opened. */
    private static final int REQ_RELINK = 5;

    /** The picker for a picture that goes into a picture placeholder on the slide being edited. */
    private static final int REQ_SLIDE_PICTURE = 6;
    private static final String RECENT_PREFS = "recent", RECENT_KEY = "list";
    /** The order the recent list is shown in, kept between opens. */
    /** The line shown while a file is being read. It is cleared as soon as the file is up, or replaced by the reason. */
    private static final String OPENING_LINE = "جارٍ الفتح…";
    private static final String RECENT_SORT_KEY = "sort";
    private static final String RECENT_FILTER_KEY = "filter";
    /** The blue of a chosen sort chip, the same blue the filter chips use. */
    private static final int SORT_CHOSEN_BLUE = 0xFF1A56DB;
    /** The page colour picked for the Word view, kept between files. */
    private static final String WORD_PREFS = "word", WORD_PAPER_KEY = "paper";

    private final Handler ui = new Handler(Looper.getMainLooper());
    private Workbook wb;
    private int sheetIndex;
    // The corner a range starts from, set by the tools panel; -1 when no range is marked.
    private int rangeR = -1, rangeC = -1;

    /** Whether the status line shows the total of the marked range (the View tab switch). */
    private boolean showTotals;
    private boolean busy;

    /** The order the recent list is shown in, and the row of chips that picks it. */
    private RecentSort.Mode recentSort = RecentSort.Mode.NAME;
    private RecentFilter.Kind recentFilter = RecentFilter.Kind.ALL;
    private LinearLayout startFilterRow;
    // The five bubbles, so the filled one can move the moment he taps without rebuilding the page.
    private final java.util.LinkedHashMap<RecentFilter.Kind, TextView> bubbleViews = new java.util.LinkedHashMap<>();
    // A size check is already running: a second one would only repeat it.
    private boolean refreshingSizes;
    // The dark look is on now: the member's pick, or the phone's night setting when there is no pick.
    private boolean dark;

    private GridView grid;
    private TextView refLabel, status;
    private EditText valueBox;
    private LinearLayout tabs;
    private static final String PENDING_SAVE_KEY = "yoffice.pendingSave";
    private static final String PENDING_PDF_KEY = "yoffice.pendingPdf";
    private static final String SHEET_KEY = "yoffice.sheet";
    /** The sheet the member was on, kept apart from loadedSheet so it survives a rebuild of the screen. */
    private int restoredSheet = -1;
    private byte[] pendingSave;
    // The PDF of the current sheet, waiting for the place the member picks.
    private byte[] pendingPdf;
    // The file the member opened; an export is never written to this same file, so the original stays as it was.
    private Uri openedUri;
    /** The name the member gave the copy (no ending needed); null until renamed. */
    private String copyName;
    /** The copy last saved in this app's folder, so a rename can change its name on disk. */
    private File lastCopy;
    // Where the file being opened is read from: its private copy when a recent row opened it, else the file itself.
    private Uri readFrom;
    // A file opened as a new open (not from the recent list), and its size, until its private copy is kept or refused.
    private Uri freshUri;
    private long freshSize;
    private WebView printView;
    // The cell the value bar was last loaded from; its typed text is written there on move, save or open.
    private int loadedSheet = -1, loadedRow, loadedCol;
    // Undo and redo of typed values, and the screen-only bold and colours (never written to the file).
    private final EditHistory history = new EditHistory();
    private final ScreenLooks looks = new ScreenLooks();
    private ImageButton undoBtn, redoBtn, nextBtn;
    private TextView boldItem, merge, fitItem;
    private View fillLine, fontLine;
    private boolean keyboardUp;
    // The bars' height at the last grid pass, and whether the grid is held at the fallback height (not weighted).
    private int lastBarsPx = -1;
    private boolean gridFallback;
    // View mode (the default) or edit mode; in view mode the value bar is read-only and typing changes nothing.
    private final ViewMode mode = new ViewMode();
    private LinearLayout editRow, viewRow, searchRow, replaceRow, deckRow;
    private LinearLayout bottomBar;
    // The presentation show: its own surface over everything, read only, and nothing of the editor is touched.
    private FrameLayout slideShow;
    private FrameLayout slideShowStage;
    private SlideView slideShowView;
    private TextView slideShowCounter;
    private int slideShowIndex;
    private float slideShowScale;
    private float showDownX, showDownY;
    // The floating bar's own layout, so its bottom room can follow the navigation bar's height.
    private FrameLayout.LayoutParams floatingParams;
    // The height the system status bar takes at the top of the window. The content is drawn behind the bars, so the
    // one view every screen is built in leaves this much room and the clock, the battery and the wifi mark never land
    // on a control. Every screen is a child of that view, so no screen can be left out of it.
    private int topInsetPx;
    private int navInsetPx;
    private int imeInsetPx;
    /** The pixels per point a slide gets when it is fitted to the screen's width, before any zoom. */
    private float deckFitScale = 1f;
    /** The zoom over that fit, as a multiple: 1 means the slide exactly fills the width. */
    private float deckZoom = 1f;

    /** The room the end of the content gets so nothing of it stays under the floating bar, in pixels. */
    private int endRoomPx;
    private FrameLayout contentFrame;
    private ScrollView startScroll;
    private EditText searchBox, replaceBox;
    // Search and replace, his design: one panel, the same in Word, in a sheet and on a slide. The close X at one end,
    // بحث and استبدال as two tabs with the current one underlined, a slot kept at the other end for the gear he has
    // not named yet, and the fields pinned at the bottom over the page.
    private FrameLayout findPanel;
    private View findTopBar;
    private LinearLayout findBottomBlock;
    private TextView findTabSearch, findTabReplace;
    private View findTabSearchLine, findTabReplaceLine;
    private LinearLayout findControls;
    private Button findReplaceOne, findReplaceAll;
    private ImageButton findPrevArrow, findNextArrow;
    private int findTab;
    /** The redraw of the marks that waits for the typing to pause. */
    private final Runnable findPending = () -> refreshFindMarks();
    // Where the matches are, in the order they are stepped: a view and a hit in Word, a cell in a sheet, a shape on a
    // slide. The one the arrows are on is marked in its own colour.
    private final java.util.List<View> findWordViews = new java.util.ArrayList<>();
    private final java.util.List<FindHits.Hit> findHits = new java.util.ArrayList<>();
    private int findAt = -1;
    // A sheet's matches are marked in the cells themselves: the hits of each cell, and which cell and hit the arrows
    // are on.
    private final java.util.Map<Long, java.util.List<FindHits.Hit>> findCellHits = new java.util.HashMap<>();
    private long findCellKey = Long.MIN_VALUE;
    private int findCellHit = -1;
    // A slide's matches: the hits of each paragraph of each shape on the slide that is being stepped, and the one the
    // arrows are on.
    // slide -> box -> paragraph -> hits: the slide view is given one slide's boxes, keyed by the box it draws.
    private final java.util.Map<Integer, java.util.Map<Integer, java.util.Map<Integer, java.util.List<FindHits.Hit>>>> findSlideMarks = new java.util.HashMap<>();
    private final java.util.List<int[]> findSlideSteps = new java.util.ArrayList<>(); // {slide, box, para, hit}
    private int findSlideAt = -1;
    private FrameLayout valueFrame;
    // Start screen (no file open): the recent files, a search box and the red + button.
    private RecentList recent = new RecentList();
    // The recent entry whose file is being picked again, or null.
    private RecentList.Entry awaitingPick;
    private FrameLayout startView;
    /** The Word file open now, read only, or null. It is shown in wordScroll; no workbook is open then. */
    /** The deck log's file name, in the app's own files folder. */
    private static final String DECK_LOG = "deck-open.log";
    /** The last line written about a deck that did not open. */
    private String deckLog;
    /** The PowerPoint deck open now, or null. It is shown in slideScroll, over the sheet screen. */
    private PptxReader.Deck deck;
    /** The presentation's tools panel under the slides, the tab it has open, and the column it draws into. */
    private LinearLayout slidePanelWindow;
    private LinearLayout slideStripHost;

    /** The slide he is editing, which draws every box: the touch is resolved against its boxes. */
    private com.hyv.excelviewer.pptx.SlideView slideEditCanvas;

    /** One open, asked for from the menu, that must read the file itself rather than any copy of it. */
    private boolean openOriginalOnly;

    /** True while the file on screen is the original, so nothing writes to the app's copy behind his back. */
    private boolean showingOriginal;

    /** The object he has selected on the slide he is editing, so the frame survives the screen being rebuilt. */
    private int slideEditSelection = -1;

    /** A drag in flight: where it started, whether it is armed, and whether it has become a drag. */
    private float dragFromX, dragFromY;
    private boolean dragArmed, dragging, rotateArmed;
    // A corner of the selection frame is being dragged out: which corner, the box it started from, and the finger.
    private boolean resizeArmed;
    private int resizeCorner;
    private float resizeFromX, resizeFromY, resizeFromW, resizeFromH, resizeFromPx, resizeFromPy;

    /** True while a write is in flight, so the harness can wait for it rather than guess. */
    private boolean savingDeck;

    /** His حفظ pill, so it can say it is working while the file is written. */
    private TextView slideSavePill;

    /** The shape a picked picture goes into, or null when the slide has no picture box. */
    private PptxReader.Box slideEditPictureBox;
    private LinearLayout slidePanelHost;
    private ScrollView slidePanelScroll;
    private PanelMotion slidePanes;
    private boolean slidePanelOpen;

    /**
     * The bytes of the deck that is open, and the name it was opened under. A new slide is appended to these bytes and
     * the deck is shown again from the result, so what is on screen is what a save would write.
     */
    private byte[] deckBytes;

    /** The slide being typed into, the placeholder being typed into, and the bar that takes the words. */
    private int slideEditIndex = -1;
    private int slideEditPh = -1;
    private LinearLayout slideEditBar;
    private EditText slideTextField;
    /** The last save the app offered to open, kept for the harness. */
    private Intent lastSaveIntent;
    private Uri deckUri;
    private String deckShown = "deck.pptx";

    /** His layout page, full screen over the deck: opened by the شريحة جديدة tile, closed by its own back chevron. */
    private LinearLayout layoutPickerWindow;
    private int slideRibbonTab;
    private DeckPager slideScroll;
    private LinearLayout slideColumn;
    private DocxReader.Content docx;
    private long docxSize;
    /** The gap between the default tab stops of the Word file open now, in twips (half an inch unless it says). */
    private int defaultTabTw = WordTabs.DEFAULT_TWIPS;
    private WordPinchView wordScroll;
    /** The blocks of the editable Word view in order (null for a block not shown), so the view can scroll to one. */
    private List<View> wordViews;
    private LinearLayout wordText, wordRow;
    /** The column of pages, kept typed so the page band can be given to it. */
    private PageSheetsView wordPageColumn;
    /** Holds the pages and, over them, the shapes the file places by the page instead of by their paragraph. */
    private PageLayer wordLayer;
    /** The shapes placed by the page: their view and the place on the page they ask for. */
    private final List<WordPageItems.PageShape> wordPageShapes = new ArrayList<>();
    /** One paper backdrop per page, drawn under the text so a shape the file puts behind the text stays visible. */
    /** The stacking order last given to the page layer, so it is rebuilt only when the order changes. */
    private String wordLayerOrder;

    /** The page colour the member picked for the Word view, or null for the file's own colour. */
    private Integer wordPaper;
    /** Where each block of the Word view sits from the last layout: tops and bottoms in px, and its page; the last page entry is the count. */
    private int[] wordTops, wordBottoms, wordPages;
    /** The page breaks of the open Word file, one per block. */
    private boolean[] wordBreaks;
    /** Per block: is it only its own empty paragraph mark, and which kind of break that mark carries. */
    private boolean[] wordEmptyMarks;
    private int[] wordMarkBreaks;
    private int wordPageTotal = 1;
    /** The page size and margins of the open Word file, the height of its text area in dp, and its page sheets. */
    private DocxReader.Page wordSheetPage;
    /** The scale the Word view shows the file's text at: the file's column fits the phone's column, so a page holds
     *  the same words on a line and the same lines as Word. 1 when the phone is wide enough. */
    private TextView wordFitBtn;
    private float wordZoom = 1f;
    /** The pinch factor on the fitted page. The page is drawn once at the fit and this only scales it: no word, line
     *  or picture moves when the reader zooms. */
    private float wordZoomPinch = 1f;
    /** The point between the fingers, in the view, which the zoom keeps still. */
    private float wordPinchFocusX, wordPinchFocusY;
    /** The width of the page as it is drawn at the fit, in px, frozen after the first layout of a build. */
    private int wordPageWidthPx;
    /** Set when the zoom or the page drawing failed: the page is then shown at the fit, without the transform. */
    private boolean wordZoomBroken;
    /**
     * True once the page has been rebuilt at the zoom the page area's own width gives it. The fit is decided from the
     * width the page is shown in, and that width is only known once the area is measured; the blocks are built before
     * that. So the first layout pass that knows the width rebuilds the page once at the settled zoom, and never again:
     * a table measured at one zoom and a page sized at another is a table wider than its column, which is what a phone
     * shows as a table cut at the edge.
     */
    private boolean wordZoomSettled;
    /** The zoom the current pinch started from, the page point held under the middle of the screen and where that
     *  point sat on screen, all in px at the fit. Every frame recomputes the transform from these three, so repeated
     *  zooming cannot drift. */
    private float wordPinchStart = 1f;
    private float wordPinchAnchorY;
    private float wordPinchAnchorScreenY;
    /** The page point the next settle should keep in view, or 0 for the middle of the screen. */
    private float wordSettleAnchorY;
    private double wordTextDp = 1;
    /** The text height of the page the current pagination run is filling: a section's own page height. */
    private double wordChunkTextDp = 1;
    /** How many pagination passes have run, for the harness: a page count that never moved says no pass ran. */
    private int wordPagPasses;
    /** The block of each sheet segment, with the part of its text it shows: [block, start, end), end MAX_VALUE for whole. */
    private List<List<int[]>> wordSheetSegs = new ArrayList<>();
    /** The views of the parts of a split paragraph, by block. A block appears here only while it is split. */
    private final Map<Integer, List<View>> wordPartViews = new HashMap<>();
    /**
     * The paragraph views a page break cuts, kept by the block and the piece of it, so a regroup re-parents them instead
     * of building them again. A new ReadText lays its text out the first time it is measured, and one of those layouts
     * measured 255 ms on the phone: a rebuild under the reader's finger is that stall. The key carries the text of the
     * piece, so an edit that changes the words can never be served a view that shows the old ones.
     */
    private final Map<String, ReadText> wordPartCache = new HashMap<>();
    /** The measured height of a split paragraph, kept while it is split so the pages do not move under the reader. */
    private final Map<Integer, Double> wordSplitHeights = new HashMap<>();
    /** The first sheet a rebuild has to build: the pages before it keep their views. */
    private int wordBuildFrom;
    /** The heights the last page pass used, so the same heights are not paginated twice. */
    private double[] lastWordHeights;
    /** The reading place an edit must return to, applied once the pages have been measured again. -1 when none. */
    private int wordKeepScrollY = -1;
    private double lastWordTextDp = Double.NaN;
    /** The text each block view shows, by block; null for a table. */
    private List<String> wordBlockTexts = new ArrayList<>();
    /** True while the Word view edits the copy: a part view takes and selects like a whole block. */
    private boolean wordEditPages;
    private final List<LinearLayout> wordSheets = new ArrayList<>();
    /** The page box and the slider of the View tab, while that tab is open; the position is kept up to date. */
    private TextView wordPageBox;
    private android.widget.SeekBar wordPageSlider;
    private boolean wordPageSliding;
    /** The editable copy of the open Word file; null when the file is shown read only. */
    private DocxEdit edit;
    /** The paragraph or cell the cursor is in last, where the Word bar's edit buttons and a picked picture go. Never changes the file by itself. */
    private final WordCursor wordTarget = new WordCursor();
    /** The three edit buttons of the Word bar, in WordBar.Action order. */
    private final TextView[] wordEditBtns = new TextView[WordBar.Action.values().length];
    /** The fit and the find and replace buttons of the Word bar; the search one shows for the editable copy only. */
    private TextView wordSearchBtn;
    /** Fit to width for the Word view: the page sides shrink so the text fills the phone's width. */
    /** True once this open file's text measurement has been written to the log. */
    /** The text of the Word view that holds the caret or selection now; the others drop theirs. Never changes the file. */
    private ReadText readActive;
    /** Select all is on: every text of the Word view shows its whole text as selected. */
    private boolean wordAllSelected;
    /** The view of each block of the read-only Word view, by block index; null for a block cut from the view. */
    private final List<View> readBlocks = new ArrayList<>();
    private View tabsBar, valueBar, checkBtn, shareBtn;
    private EditText startSearch;
    private LinearLayout startList, screen, floating;

    @Override
    // ===== the window, its bars and the system insets =====
    protected void onCreate(Bundle state) {
        installCrashReporter();
        // The phone's night setting decides; an old saved pick is dropped. The in-app switch holds only until the phone's setting changes.
        getSharedPreferences(DarkMode.PREFS, MODE_PRIVATE).edit().remove(DarkMode.KEY).apply();
        boolean sysNow = systemDark(getResources().getConfiguration());
        if (darkOverride != null && darkOverrideFor != sysNow) darkOverride = null;
        dark = darkOverride != null ? darkOverride : sysNow;
        // The theme is chosen before the views exist, so text and dialogs start in the right look.
        setTheme(dark ? android.R.style.Theme_Material_NoActionBar : android.R.style.Theme_Material_Light_NoActionBar);
        super.onCreate(state);
        if (state != null) {
            // A save or a PDF waiting for the file picker outlives a rotation, or the file the member chose is thrown away.
            pendingSave = state.getByteArray(PENDING_SAVE_KEY);
            pendingPdf = state.getByteArray(PENDING_PDF_KEY);
            // The sheet is kept here, in its own field, so a theme change or a rotation cannot lose it whatever the
            // open-file path does with loadedSheet.
            restoredSheet = state.getInt(SHEET_KEY, -1);
        }
        recent = RecentList.fromStored(getSharedPreferences(RECENT_PREFS, MODE_PRIVATE).getString(RECENT_KEY, null));
        new android.os.Handler(getMainLooper()).postDelayed(this::showLastCrash, 400);
        android.content.SharedPreferences wordPrefs = getSharedPreferences(WORD_PREFS, MODE_PRIVATE);
        wordPaper = wordPrefs.contains(WORD_PAPER_KEY) ? Integer.valueOf(wordPrefs.getInt(WORD_PAPER_KEY, WordPaper.PEACH)) : null;
        sweepCopies();
        LinearLayout root = new LinearLayout(this);
        root.setOrientation(LinearLayout.VERTICAL);
        root.setBackgroundColor(tone(Color.WHITE));
        root.setPadding(0, 0, 0, 0); // the floating bar sits over the content; nothing is reserved under it
        root.setOnApplyWindowInsetsListener((v, ins) -> {
            if (Build.VERSION.SDK_INT >= 30) keyboardUp = ins.isVisible(WindowInsets.Type.ime());
            // From API 30 the content is drawn behind the system bars so the navigation bar can show it through.
            // The status bar keeps the app background, so its height is left empty at the top of the content.
            int top = Build.VERSION.SDK_INT >= 30 ? ins.getInsets(WindowInsets.Type.statusBars()).top : 0;
            // The keyboard's height comes in with the bars. The content is drawn behind it, so anything pinned at the
            // bottom of the screen - the search fields above all - has to move up by it.
            int ime = Build.VERSION.SDK_INT >= 30 ? ins.getInsets(WindowInsets.Type.ime()).bottom : 0;
            applySystemBarsRoom(top, ins.getInsets(WindowInsets.Type.navigationBars()).bottom, ime);
            return ins;
        });
        // Every layout of the screen checks the grid again, after the bars above it have been measured.
        root.addOnLayoutChangeListener((lv, a1, a2, a3, a4, a5, a6, a7, a8) -> root.post(() -> keepGridTall()));

        // Top bar: save copy, menu, share (export), redo, undo, next sheet. The sheets are picked from the tabs below.
        LinearLayout bar = new LinearLayout(this);
        bottomBar = bar;
        bar.setOrientation(LinearLayout.HORIZONTAL);
        bar.setGravity(Gravity.CENTER_VERTICAL);
        bar.setPadding(dp(10), dp(4), dp(10), dp(4));
        // The save control is his orange pill, the same one the deck carries, in the same place on the bar.
        TextView check = savePill("حفظ");
        check.setOnClickListener(v -> saveCopy());
        checkBtn = check;
        ImageButton menu = icon(R.drawable.tb_menu_2, tone(INK_TEXT), "القائمة");
        menu.setOnClickListener(v -> showMenu());
        redoBtn = icon(R.drawable.tb_arrow_forward_up, tone(INK_TEXT), "إعادة");
        redoBtn.setOnClickListener(v -> redo());
        undoBtn = icon(R.drawable.tb_arrow_back_up, tone(INK_TEXT), "تراجع");
        undoBtn.setOnClickListener(v -> undo());
        nextBtn = icon(R.drawable.tb_chevron_right, tone(INK_TEXT), "التالي");
        nextBtn.setOnClickListener(v -> goNext());
        status = new BarStatus(this);
        status.setTextSize(TypedValue.COMPLEX_UNIT_SP, 13);
        status.setPadding(dp(6), 0, dp(6), 0);
        status.setSingleLine(true);
        status.setEllipsize(android.text.TextUtils.TruncateAt.END);
        // His bar: the pill at the right end, then room, then undo, redo and the menu at the left end. The share
        // mark, the title and the arrow are not on it.
        bar.addView(check, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.WRAP_CONTENT, dp(34)));
        // The status line takes a share of the room and is cut at its end; it never grows enough to push the controls
        // off the bar, which is what squeezed the menu against the edge.
        bar.addView(status, new LinearLayout.LayoutParams(0, LinearLayout.LayoutParams.WRAP_CONTENT, 1f));
        View barRoom = new View(this);
        bar.addView(barRoom, new LinearLayout.LayoutParams(0, 1, 1f));
        bar.addView(undoBtn);
        bar.addView(redoBtn);
        bar.addView(menu);
        root.addView(bar, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT));
        // The bar's height decides how far the presentation's tools window sits above it, so follow the bar.
        bar.addOnLayoutChangeListener((v, left, top, right, bottom, oldLeft, oldTop, oldRight, oldBottom) ->
                applyPanelWindowInset());

        HorizontalScrollView hs = new HorizontalScrollView(this);
        tabsBar = hs;
        tabs = new LinearLayout(this);
        tabs.setOrientation(LinearLayout.HORIZONTAL);
        hs.addView(tabs);
        root.addView(hs, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT));

        LinearLayout vb = new LinearLayout(this);
        valueBar = vb;
        vb.setOrientation(LinearLayout.HORIZONTAL);
        vb.setGravity(Gravity.CENTER_VERTICAL);
        refLabel = new TextView(this);
        refLabel.setTextSize(TypedValue.COMPLEX_UNIT_SP, 14);
        refLabel.setMinWidth(dp(64));
        refLabel.setGravity(Gravity.CENTER);
        refLabel.setBackgroundColor(tone(LINE_GREY));
        valueBox = new EditText(this);
        valueBox.setSingleLine(true);
        valueBox.setInputType(InputType.TYPE_CLASS_TEXT);
        valueBox.setTextDirection(View.TEXT_DIRECTION_FIRST_STRONG);
        valueBox.setImeOptions(EditorInfo.IME_ACTION_NEXT);
        valueBox.setHint("اكتب القيمة ثم Enter");
        valueBox.setOnEditorActionListener((v, actionId, ev) -> {
            commitValue();
            return true;
        });
        // In view mode the value bar is not focusable (see applyMode), so it never gets focus or the keyboard.
        // A tap on the formula line only selects; it never starts editing. The edit button starts editing.
        // No view covers it here: a match-parent cover inside this wrap-height frame made the frame take the whole
        // remaining screen height in view mode, which pushed the info line and the sheet to 0 height.
        valueFrame = new FrameLayout(this);
        valueFrame.addView(valueBox, new FrameLayout.LayoutParams(FrameLayout.LayoutParams.MATCH_PARENT, FrameLayout.LayoutParams.WRAP_CONTENT));
        vb.addView(refLabel, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.WRAP_CONTENT, LinearLayout.LayoutParams.WRAP_CONTENT));
        vb.addView(valueFrame, new LinearLayout.LayoutParams(0, LinearLayout.LayoutParams.WRAP_CONTENT, 1f));
        root.addView(vb, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT));

        // Search field: his rounded box, the magnifier at its end, pinned at the bottom of the page.
        searchRow = new LinearLayout(this);
        searchRow.setOrientation(LinearLayout.HORIZONTAL);
        searchRow.setGravity(Gravity.CENTER_VERTICAL);
        searchRow.setVisibility(View.VISIBLE);
        searchRow.setBackground(fieldBox());
        searchRow.setPadding(dp(12), 0, dp(6), 0);
        searchBox = new EditText(this);
        searchBox.setSingleLine(true);
        searchBox.setHint("الرجاء إدخال النص للبحث");
        searchBox.setTextSize(TypedValue.COMPLEX_UNIT_SP, 15);
        searchBox.setBackground(null);
        searchBox.setImeOptions(EditorInfo.IME_ACTION_SEARCH);
        searchBox.addTextChangedListener(new TextWatcher() {
            @Override
            public void beforeTextChanged(CharSequence s, int a, int b, int c) {
            }

            @Override
            public void onTextChanged(CharSequence s, int a, int b, int c) {
            }

            @Override
            public void afterTextChanged(Editable e) {
                // The marks are redrawn once the typing pauses, not on every letter: a sheet with a lot of cells takes
                // long enough to scan that a fast word would leave the screen showing the first letter's matches.
                searchBox.removeCallbacks(findPending);
                searchBox.postDelayed(findPending, 180);
            }
        });
        searchBox.setOnEditorActionListener((v, actionId, ev) -> {
            findNext();
            return true;
        });
        ImageButton findMagnifier = icon(R.drawable.tb_search, tone(HINT_GREY), "ابحث");
        findMagnifier.setOnClickListener(v -> findNext());
        searchRow.addView(searchBox, new LinearLayout.LayoutParams(0, LinearLayout.LayoutParams.WRAP_CONTENT, 1f));
        searchRow.addView(findMagnifier, new LinearLayout.LayoutParams(dp(40), dp(40)));

        // Replacement field, the same box under it, with the two arrows of his picture.
        replaceRow = new LinearLayout(this);
        replaceRow.setOrientation(LinearLayout.HORIZONTAL);
        replaceRow.setGravity(Gravity.CENTER_VERTICAL);
        replaceRow.setVisibility(View.GONE);
        replaceRow.setBackground(fieldBox());
        replaceRow.setPadding(dp(12), 0, dp(6), 0);
        replaceBox = new EditText(this);
        replaceBox.setSingleLine(true);
        replaceBox.setHint("أدخل نص الاستبدال");
        replaceBox.setTextSize(TypedValue.COMPLEX_UNIT_SP, 15);
        replaceBox.setBackground(null);
        ImageView findSwap = new ImageView(this);
        findSwap.setImageDrawable(glyph(R.drawable.tb_swap, tone(HINT_GREY)));
        replaceRow.addView(replaceBox, new LinearLayout.LayoutParams(0, LinearLayout.LayoutParams.WRAP_CONTENT, 1f));
        replaceRow.addView(findSwap, new LinearLayout.LayoutParams(dp(24), dp(24)));
        replaceRow.setPadding(dp(12), 0, dp(12), 0);

        // The row of his replace tab: the two arrows, استبدال الكل and استبدال, in his order.
        findControls = new LinearLayout(this);
        findControls.setOrientation(LinearLayout.HORIZONTAL);
        findControls.setGravity(Gravity.CENTER_VERTICAL);
        findControls.setVisibility(View.GONE);
        ImageButton nextArrow = new ImageButton(this);
        nextArrow.setContentDescription("التالي");
        nextArrow.setOnClickListener(v -> findNext());
        findNextArrow = nextArrow;
        ImageButton prevArrow = new ImageButton(this);
        prevArrow.setContentDescription("السابق");
        prevArrow.setOnClickListener(v -> findPrevious());
        findPrevArrow = prevArrow;
        Button replaceAllBtn = flatButton("استبدال الكل");
        replaceAllBtn.setOnClickListener(v -> replaceAll());
        Button replaceOneBtn = filledButton("استبدال");
        replaceOneBtn.setOnClickListener(v -> replaceOne());
        findReplaceOne = replaceOneBtn;
        findReplaceAll = replaceAllBtn;
        findControls.addView(findNextArrow, new LinearLayout.LayoutParams(dp(52), dp(40)));
        findControls.addView(findPrevArrow, new LinearLayout.LayoutParams(dp(52), dp(40)));
        findControls.addView(replaceAllBtn, new LinearLayout.LayoutParams(0, dp(40), 1f));
        findControls.addView(replaceOneBtn, new LinearLayout.LayoutParams(0, dp(40), 1f));

        // The panel's top bar: the close X at one end, بحث and استبدال with the current one underlined, and the slot
        // the gear will take at the other end once he has named its options.
        findTopBar = buildFindTopBar();

        grid = new GridView(this);
        grid.setListener(this);
        grid.setDark(dark);
        // A tap on a cell selects it. The mode does not change; in edit mode the keyboard comes up.
        grid.setOnClickListener(v -> {
            mode.on(ViewMode.Event.TAP_CELL);
            if (mode.cellTapOpensKeyboard()) showInput();
        });
        root.addView(grid, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT, 0, 1f));

        // A Word file is shown here instead of the grid: its text and tables; the copy can be edited.
        // Two fingers on the Word view scale the finished page. The pinch is read here, before the paragraph under
        // the fingers takes the touch, so it works wherever the fingers land.
        wordScroll = new WordPinchView(this, new WordPinchView.Listener() {
            @Override
            public void onPinchBegin() {
                wordPinchBegin();
            }

            @Override
            public void onPinch(float accumulated, float focusX, float focusY) {
                wordPinched(accumulated, focusX, focusY);
            }

            @Override
            public void onPinchEnd() {
                wordPinchEnd();
            }

            @Override
            public void onZoomToggle(float x, float y) {
                wordZoomReset(x, y);
            }
        });
        wordScroll.setVisibility(View.GONE);
        // The pages are drawn by a column that skips the pages the viewport cannot see, so a zoom never rasterizes
        // the whole document.
        wordPageColumn = new PageSheetsView(this);
        wordPageColumn.onDrawSample = () -> {
            int c = wordPageColumn.getChildCount();
            if (c != wordDiagPages) {
                wordDiagPages = c;
                wordDiag("D pages " + c + " y " + (wordScroll == null ? -1 : wordScroll.pageScrollY()));
            }
        };
        wordText = wordPageColumn;
        wordText.setPadding(dp(WordPageFrame.SIDE_DP), dp(WordPageFrame.TOP_DP),
                dp(WordPageFrame.SIDE_DP), dp(WordPageFrame.BOTTOM_DP));
        // The desk the pages lie on: the paper stays white, and the frame and the gaps between pages show against it.
        wordScroll.setBackgroundColor(tone(PANEL_GREY));
        // The pages sit in a layer that also holds the shapes the file places by the page, so those are drawn over the page.
        // The layer holds every page's paper and every placed shape, so it draws only what the viewport can see.
        wordLayer = new PageLayer(this);
        // The page layer places its children by absolute pixels, so it stays left-to-right even when the
        // phone's language is right-to-left: a mirrored frame would move the paper and every placed picture.
        wordLayer.setLayoutDirection(View.LAYOUT_DIRECTION_LTR);
        wordLayer.addView(wordText, new FrameLayout.LayoutParams(ViewGroup.LayoutParams.MATCH_PARENT,
                ViewGroup.LayoutParams.WRAP_CONTENT));
        // The layer is the view's only child. It is measured once at the document's own size, and the zoom is a
        // matrix on the canvas, so nothing in the page is laid out again because of a zoom.
        wordScroll.addView(wordLayer, new FrameLayout.LayoutParams(ViewGroup.LayoutParams.MATCH_PARENT,
                ViewGroup.LayoutParams.WRAP_CONTENT));
        wordText.getViewTreeObserver().addOnGlobalLayoutListener(this::measureWordPages);
        wordScroll.setOnPanListener(this::updateWordProgress);
        wordScroll.setPageCount(new PageZoomLayout.PageCount() {
            @Override
            public int drawnPages() {
                return wordPageColumn == null ? -1 : wordPageColumn.drawnPages();
            }

            @Override
            public void setVisible(float top, float bottom) {
                if (wordPageColumn != null) wordPageColumn.setVisible(top, bottom);
                if (wordLayer != null) wordLayer.setVisibleBand(top, bottom);
            }
        });
        root.addView(wordScroll, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT, 0, 1f));

        // Floating bar at the bottom. Edit mode: keyboard, merge (off), fill colour, font colour, bold, done.
        screen = root;
        FrameLayout frame = new FrameLayout(this);
        // The one view every screen is built in: the start page, the three file views, the floating bar and the panels.
        // The system status bar's height is left empty at its top, so nothing of any screen sits under the clock.
        contentFrame = frame;
        frame.setBackgroundColor(tone(0xFFFFFFFF));
        frame.setPadding(0, topInsetPx, 0, 0);
        frame.addView(root, new FrameLayout.LayoutParams(FrameLayout.LayoutParams.MATCH_PARENT, FrameLayout.LayoutParams.MATCH_PARENT));
        LinearLayout items = new LinearLayout(this);
        items.setOrientation(LinearLayout.HORIZONTAL);
        items.setGravity(Gravity.CENTER_VERTICAL);
        items.setPadding(dp(4), dp(4), dp(4), dp(4));
        GradientDrawable fb = new GradientDrawable();
        // Solid: the bar floats over the content with nothing showing through it. The band that used to sit behind it is
        // gone at the screen level instead, so the bar keeps its own clean surface.
        int barFill = tone(0xFFFFFFFF) | 0xFF000000;
        fb.setColor(barFill);
        fb.setCornerRadius(dp(28));
        fb.setStroke(dp(1), tone(RULE_GREY));
        items.setBackground(fb);
        items.setElevation(dp(6));
        floating = items;
        // The floating bar's height and place decide how far the presentation's tools window sits above it.
        floating.addOnLayoutChangeListener((v, left, top, right, bottom, oldLeft, oldTop, oldRight, oldBottom) ->
                applyPanelWindowInset());
        screen.addOnLayoutChangeListener((v, left, top, right, bottom, oldLeft, oldTop, oldRight, oldBottom) ->
                applyPanelWindowInset());
        // The room the bar needs follows its own height. On the reading screen the room goes inside the page column and
        // not on the screen's container: the desk and the paper then run all the way down behind the bar, so the pill
        // floats over the page and nothing draws a rectangle behind it. The last line still scrolls clear of the bar.
        // The sheet screens keep the room on the container: their grid is drawn edge to edge and has nowhere else to
        // put it.
        items.addOnLayoutChangeListener((view, left, top, right, bottom, oldLeft, oldTop, oldRight, oldBottom) ->
                applyEndRoom());
        // Edit mode bar: the items share the width equally, so every one is on screen with no scrolling.
        editRow = new LinearLayout(this);
        editRow.setOrientation(LinearLayout.HORIZONTAL);
        editRow.setGravity(Gravity.CENTER_VERTICAL);
        for (BarButtons.Item it : BarButtons.editRow()) addShare(editRow, editItem(it));
        // View mode bar: edit, fit to screen, search and replace, tools.
        viewRow = new LinearLayout(this);
        viewRow.setOrientation(LinearLayout.HORIZONTAL);
        viewRow.setGravity(Gravity.CENTER_VERTICAL);
        for (BarButtons.Item it : BarButtons.viewRow()) addShare(viewRow, viewItem(it));
        items.addView(editRow, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT));
        items.addView(viewRow, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT));
        // A Word file has only the tools button in this bar: the sheet buttons do not apply to it.
        wordRow = new LinearLayout(this);
        wordRow.setOrientation(LinearLayout.HORIZONTAL);
        wordRow.setGravity(Gravity.CENTER_VERTICAL);
        wordRow.setVisibility(View.GONE);
        // The same four buttons the sheet bar carries, in the same order: edit, fit, search and replace, tools.
        // Editable copy only: edit the chosen paragraph or cell. Faded until the cursor is in one.
        for (WordBar.Action a : WordBar.Action.values()) {
            TextView b = barItem(WordBar.label(a, false), wordBarIcon(a), tone(INK_TEXT), v -> wordAction(a));
            wordEditBtns[a.ordinal()] = b;
            addShare(wordRow, b);
        }
        wordFitBtn = barItem(WordBar.FIT_LABEL, R.drawable.tb_arrow_autofit_width, tone(INK_TEXT), v -> wordFitWidth());
        addShare(wordRow, wordFitBtn);
        wordSearchBtn = barItem(WordBar.SEARCH_LABEL, R.drawable.tb_search, tone(INK_TEXT), v -> toggleSearch());
        addShare(wordRow, wordSearchBtn);
        addShare(wordRow, viewItem(BarButtons.Item.TOOLS));
        items.addView(wordRow, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT));
        // A presentation has its own bar, the way a Word file does: the sheet's buttons are not its buttons.
        deckRow = new LinearLayout(this);
        deckRow.setOrientation(LinearLayout.HORIZONTAL);
        deckRow.setGravity(Gravity.CENTER_VERTICAL);
        deckRow.setVisibility(View.GONE);
        for (BarButtons.Item it : BarButtons.deckRow()) addShare(deckRow, viewItem(it));
        items.addView(deckRow, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT));
        FrameLayout.LayoutParams flp = new FrameLayout.LayoutParams(FrameLayout.LayoutParams.MATCH_PARENT, FrameLayout.LayoutParams.WRAP_CONTENT, Gravity.BOTTOM);
        flp.setMargins(dp(8), 0, dp(8), dp(12));
        floatingParams = flp;
        frame.addView(items, flp);
        frame.addView(buildStartScreen(), new FrameLayout.LayoutParams(FrameLayout.LayoutParams.MATCH_PARENT, FrameLayout.LayoutParams.MATCH_PARENT));
        // The search and replace panel sits over the page: the top bar where the app's own bar is, the fields at the
        // bottom, and the page in between with its matches marked.
        findPanel = new FrameLayout(this);
        findPanel.setVisibility(View.GONE);
        // The panel sits over the app's own bars, so it has to be drawn above them.
        findPanel.setElevation(dp(12));
        findPanel.addView(findTopBar, new FrameLayout.LayoutParams(FrameLayout.LayoutParams.MATCH_PARENT, dp(56), Gravity.TOP));
        LinearLayout findBottom = new LinearLayout(this);
        findBottomBlock = findBottom;
        findBottom.setOrientation(LinearLayout.VERTICAL);
        findBottom.setPadding(dp(12), dp(8), dp(12), dp(10) + Math.max(navigationBarRoom(), imeInsetPx));
        findBottom.addView(searchRow, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT, dp(48)));
        LinearLayout.LayoutParams secondParams = new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT, dp(48));
        secondParams.topMargin = dp(8);
        findBottom.addView(replaceRow, secondParams);
        LinearLayout.LayoutParams controlsParams = new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT);
        controlsParams.topMargin = dp(10);
        findBottom.addView(findControls, controlsParams);
        findPanel.addView(findBottom, new FrameLayout.LayoutParams(FrameLayout.LayoutParams.MATCH_PARENT, FrameLayout.LayoutParams.WRAP_CONTENT, Gravity.BOTTOM));
        frame.addView(findPanel, new FrameLayout.LayoutParams(FrameLayout.LayoutParams.MATCH_PARENT, FrameLayout.LayoutParams.MATCH_PARENT));

        setContentView(frame);
        applySystemBars();
        applyMode();
        updateHistoryButtons();
        refreshStart();
        showScreen();
        // The top bar, the tabs and the value bar have their heights only after the first layout pass: the grid is drawn again then.
        screen.post(() -> grid.redraw());

        if (wb == null) status.setText("افتح ملف إكسل");
        // The screen is built again for a new look: the file that was open comes back where it was left.
        Reopen back = kept;
        kept = null;
        if (back != null) reopen(back);
        else handleIntent(getIntent());
    }

    /** The colour to use now: its dark partner in the dark look (see DarkMode), otherwise the same colour. */
    private int tone(int light) {
        return DarkMode.tone(light, dark);
    }

    private static boolean systemDark(android.content.res.Configuration c) {
        return (c.uiMode & android.content.res.Configuration.UI_MODE_NIGHT_MASK) == android.content.res.Configuration.UI_MODE_NIGHT_YES;
    }

    /** The phone's night setting changed while the app is open: the look follows it unless the member picked one. Unsaved work is not interrupted. */
    @Override
    public void onConfigurationChanged(android.content.res.Configuration newConfig) {
        super.onConfigurationChanged(newConfig);
        boolean sys = systemDark(newConfig);
        if (darkOverride != null && darkOverrideFor != sys) darkOverride = null;
        syncDark(sys);
    }

    /** What the screen showed when it was built again in the other look, so the open file is not closed by a look change. */
    private static final class Reopen {
        DocxReader.Content doc;
        DocxEdit edit;
        Workbook book;
        Uri uri;
        long size;
        int scrollY, sheet, row, col;
        boolean editing;
    }
    /** The open file kept across the rebuild of the screen for a new look; null when nothing is open. */
    private static Reopen kept;

    /** Set when the phone's night setting changed while unsaved work stopped the rebuild; applied once it is safe. */
    private boolean darkPending;
    /** The in-app switch's choice for this run, valid while the phone's setting stays as it was. */
    private static Boolean darkOverride;
    private static boolean darkOverrideFor;

    private void syncDark(boolean sys) {
        boolean want = darkOverride != null ? darkOverride : sys;
        if (want == dark) {
            darkPending = false;
            return;
        }
        if ((wb != null && wb.isDirty()) || (edit != null && edit.canUndo())) {
            darkPending = true;
            return;
        }
        darkPending = false;
        rebuildLook();
    }

    /**
     * Builds the whole screen again in the other look. The open file and the place it was at are kept, so a change of
     * the phone's night setting never closes the document and never sends the member back to the start screen.
     */
    private void rebuildLook() {
        kept = keepOpen();
        recreate();
    }

    /** The open file with its sheet, cell and reading place, to show again once the screen is built in the other look. */
    private Reopen keepOpen() {
        if (wb == null && docx == null) return null;
        Reopen r = new Reopen();
        r.doc = docx;
        r.edit = edit;
        r.book = wb;
        r.uri = openedUri != null ? openedUri : readFrom;
        r.size = docxSize;
        r.scrollY = wordScroll == null ? 0 : wordScroll.pageScrollY();
        r.sheet = loadedSheet >= 0 ? loadedSheet : restoredSheet;
        r.row = loadedRow;
        r.col = loadedCol;
        r.editing = mode.isEditing();
        return r;
    }

    /** Shows again the file that was open before the look changed, on the same sheet, cell and reading place. */
    private void reopen(Reopen r) {
        readFrom = r.uri;
        if (r.doc != null) {
            showWord(r.doc, r.edit, r.uri, r.size);
            if (r.editing && r.edit != null) {
                mode.startEdit();
                applyMode();
            }
            // The pages have their heights only after the screen is laid out: the place is set again once they do.
            final int y = r.scrollY;
            wordScroll.post(() -> wordScroll.scrollTo(0, y));
            wordScroll.postDelayed(() -> wordScroll.scrollTo(0, y), 300);
            return;
        }
        if (r.book == null) return;
        showWorkbook(r.book, r.uri);
        if (r.sheet > 0) selectSheet(r.sheet);
        if (grid.canSelect(r.row, r.col)) grid.setSelection(r.row, r.col);
    }

    @Override
    protected void onResume() {
        super.onResume();
        if (darkPending) syncDark(systemDark(getResources().getConfiguration()));
    }

    @Override
    protected void onNewIntent(Intent intent) {
        super.onNewIntent(intent);
        handleIntent(intent);
    }

    @Override
    protected void onSaveInstanceState(Bundle out) {
        super.onSaveInstanceState(out);
        if (pendingSave != null) out.putByteArray(PENDING_SAVE_KEY, pendingSave);
        if (pendingPdf != null) out.putByteArray(PENDING_PDF_KEY, pendingPdf);
        out.putInt(SHEET_KEY, loadedSheet >= 0 ? loadedSheet : restoredSheet);
    }

    private void handleIntent(Intent intent) {
        if (intent == null) return;
        String action = intent.getAction();
        Uri uri = null;
        if (Intent.ACTION_VIEW.equals(action)) uri = intent.getData();
        else if (Intent.ACTION_SEND.equals(action)) uri = intent.getParcelableExtra(Intent.EXTRA_STREAM);
        if (uri == null) return;
        // A uri that points inside this app's own storage is not a document from another app, and opening it would copy
        // our own private file into the shared copy folder.
        if (ownPath(uri)) return;
        // A file opened from another app is kept in the recent list too, so it needs the same lasting read access.
        keepAccess(uri);
        load(uri);
    }

    /** True when the uri points inside this app's own files or cache: never a document from another app. */
    private boolean ownPath(Uri uri) {
        if (!"file".equals(uri.getScheme())) return false;
        String path = uri.getPath();
        if (path == null) return true;
        File files = getFilesDir();
        File cache = getCacheDir();
        if (files != null && path.startsWith(files.getAbsolutePath())) return true;
        return cache != null && path.startsWith(cache.getAbsolutePath());
    }

    /**
     * Asks the system to keep read access to a provider file, so its row in the recent list still opens after the
     * app restarts. Read only; nothing is written. Returns false when the system does not allow it; the file still opens now.
     */
    private boolean keepAccess(Uri uri) {
        if (!RecentAccess.canKeep(uri.toString())) return false;
        try {
            getContentResolver().takePersistableUriPermission(uri, Intent.FLAG_GRANT_READ_URI_PERMISSION);
            return true;
        } catch (RuntimeException e) {
            // Not every provider or sender allows it.
            return false;
        }
    }

    /** Gives back the lasting read access of a file that left the recent list. Nothing is written to the file. */
    private void releaseAccess(String uriText) {
        if (!RecentAccess.canKeep(uriText)) return;
        try {
            getContentResolver().releasePersistableUriPermission(Uri.parse(uriText), Intent.FLAG_GRANT_READ_URI_PERMISSION);
        } catch (RuntimeException ignored) {
            // The provider never granted it, or it is already gone.
        }
    }

    private Button button(String text) {
        Button b = new Button(this);
        b.setText(text);
        b.setAllCaps(false);
        return b;
    }

    /** A Tabler outline icon from res/drawable, tinted with the given colour. */
    private Drawable glyph(int res, int color) {
        try {
            Drawable d = getResources().getDrawable(res, getTheme()).mutate();
            d.setTint(color);
            return d;
        } catch (android.content.res.Resources.NotFoundException e) {
            // A picture that is not in the build must not take the screen down with it: the button keeps its size and
            // its description, and only its icon is blank.
            android.graphics.drawable.ColorDrawable blank =
                    new android.graphics.drawable.ColorDrawable(Color.TRANSPARENT);
            blank.setBounds(0, 0, dp(24), dp(24));
            return blank;
        }
    }

    /** A top bar button: an outline icon with a description for the screen reader. */
    private ImageButton icon(int res, int color, String desc) {
        ImageButton b = new ImageButton(this);
        b.setImageDrawable(glyph(res, color));
        b.setScaleType(ImageView.ScaleType.FIT_CENTER);
        b.setMinimumWidth(dp(PhoneFit.TOUCH_DP));
        b.setMinimumHeight(dp(PhoneFit.TOUCH_DP));
        b.setPadding(dp(8), dp(8), dp(8), dp(8));
        b.setBackgroundColor(Color.TRANSPARENT);
        b.setContentDescription(desc);
        return b;
    }

    /**
     * His save pill: the orange rounded button with the word حفظ, the same in the sheet, the Word file and the deck.
     * One place draws it, so the three can never drift apart.
     */
    /**
     * The colour of the save pill for the file that is open right now, not for the screen he last visited: a sheet
     * green, a deck orange, a Word file blue - the colours of the three kinds of file.
     */
    private int savePillColour() {
        if (wb != null) return SAVE_PILL_GREEN;
        if (deck != null) return SAVE_PILL_ORANGE;
        return SAVE_PILL_BLUE;
    }

    /**
     * The system's own bars take the app's background, so they blend into it instead of sitting as a grey band, and
     * their icons are dark on a light background and light on a dark one, so they stay readable in both looks.
     */
    private void applySystemBars() {
        android.view.Window w = getWindow();
        if (w == null) return;
        int bg = tone(0xFFFFFFFF);
        w.setStatusBarColor(bg);
        // The navigation bar is see-through: what is behind it shows, and the gesture line stays readable over it.
        w.setNavigationBarColor(android.graphics.Color.TRANSPARENT);
        if (Build.VERSION.SDK_INT >= 29) w.setNavigationBarContrastEnforced(false);
        w.addFlags(android.view.WindowManager.LayoutParams.FLAG_DRAWS_SYSTEM_BAR_BACKGROUNDS);
        boolean darkIcons = !dark;
        int mask = android.view.WindowInsetsController.APPEARANCE_LIGHT_STATUS_BARS
                | android.view.WindowInsetsController.APPEARANCE_LIGHT_NAVIGATION_BARS;
        if (Build.VERSION.SDK_INT >= 30 && w.getInsetsController() != null) {
            w.getInsetsController().setSystemBarsAppearance(darkIcons ? mask : 0, mask);
            // The content is drawn behind the navigation bar, so what sits there shows through it.
            w.setDecorFitsSystemWindows(false);
        } else {
            int flags = w.getDecorView().getSystemUiVisibility()
                    | View.SYSTEM_UI_FLAG_LAYOUT_HIDE_NAVIGATION | View.SYSTEM_UI_FLAG_LAYOUT_STABLE;
            if (darkIcons) {
                flags |= View.SYSTEM_UI_FLAG_LIGHT_STATUS_BAR | View.SYSTEM_UI_FLAG_LIGHT_NAVIGATION_BAR;
            } else {
                flags &= ~(View.SYSTEM_UI_FLAG_LIGHT_STATUS_BAR | View.SYSTEM_UI_FLAG_LIGHT_NAVIGATION_BAR);
            }
            w.getDecorView().setSystemUiVisibility(flags);
        }
    }

    /**
     * Leaves the room the system bars take. The top room goes on the screen, so the app's own bar starts below the
     * status bar; the bottom room goes under the floating bar, so the bar sits above the navigation bar.
     */
    private void applySystemBarsRoom(int top, int bottom) {
        applySystemBarsRoom(top, bottom, imeInsetPx);
    }

    private void applySystemBarsRoom(int top, int bottom, int ime) {
        navInsetPx = bottom;
        imeInsetPx = ime;
        if (top != topInsetPx) {
            topInsetPx = top;
            if (contentFrame != null) contentFrame.setPadding(0, top, 0, contentFrame.getPaddingBottom());
        }
        if (findBottomBlock != null) {
            // The keyboard wins over the navigation bar: the fields sit above whichever is taller, so they are never
            // buried under the keyboard while he types.
            findBottomBlock.setPadding(dp(12), dp(8), dp(12), dp(10) + Math.max(bottom, ime));
        }
        // The last row of the start page clears the navigation bar too, so nothing on it sits under the gesture line.
        if (startScroll != null && startScroll.getPaddingBottom() != dp(72) + bottom) {
            startScroll.setPadding(0, 0, 0, dp(72) + bottom);
        }
        if (floatingParams != null && floatingParams.bottomMargin != dp(12) + bottom) {
            floatingParams.bottomMargin = dp(12) + bottom;
            if (floating != null) floating.setLayoutParams(floatingParams);
        }
        // A navigation bar that comes or goes changes the room the end of the content needs.
        applyEndRoom();
    }

    /** Test hook: the same room the window insets hand over, with the heights a phone reports. */
    // ===== harness hooks: reads and controls used by the tests =====
    void applySystemBarsRoomForTest(int top, int bottom) {
        applySystemBarsRoom(top, bottom);
    }

    /** Test hook: the app's own top bar, to measure where it starts. */
    android.widget.LinearLayout topBarForTest() { return bottomBar; }

    /** Test hook: the floating bar, to measure how far it clears the navigation bar. */
    android.widget.LinearLayout floatingBarForTest() { return floating; }

    /** Test hook: the start page's search field, the first thing on that page. */
    android.widget.EditText startSearchForTest() { return startSearch; }

    /** Test hook: opens the search panel with a query typed and a tab chosen, then marks the page. */
    void openFindForTest(String query, int tab) {
        toggleSearch();
        chooseFindTab(tab);
        searchBox.setText(query);
        searchBox.setSelection(searchBox.getText().length());
        refreshFindMarks();
    }

    /** Test hook: the search field and the replacement field, to measure them too. */
    View findSearchFieldForTest() {
        return searchRow;
    }

    View findReplaceFieldForTest() {
        return replaceRow;
    }

    View findControlsForTest() {
        return findControls;
    }

    /** Test hook: types into the search field one letter at a time, the way a keyboard does. */
    void typeFindForTest(String text) {
        searchBox.setText("");
        for (int i = 0; i < text.length(); i++) {
            searchBox.append(String.valueOf(text.charAt(i)));
        }
    }

    /** Test hook: the words the page is showing marks on, so a mark left from an older query cannot hide. */
    String markedWordsForTest() {
        refreshFindMarks();
        java.util.List<TextView> views = new java.util.ArrayList<>();
        collectTextViews(wordText, views);
        StringBuilder sb = new StringBuilder();
        for (TextView tv : views) {
            CharSequence now = tv.getText();
            if (!(now instanceof android.text.Spannable)) continue;
            android.text.Spannable sp = (android.text.Spannable) now;
            for (FindMarks.Mark m : sp.getSpans(0, sp.length(), FindMarks.Mark.class)) {
                int a = sp.getSpanStart(m), b = sp.getSpanEnd(m);
                if (a < 0 || b > sp.length() || a >= b) continue;
                if (sb.length() > 0) sb.append('|');
                sb.append(sp.subSequence(a, b));
            }
        }
        return sb.toString();
    }

    /** Test hook: what the field holds now, so a cut query cannot hide. */
    String findQueryForTest() {
        return searchBox.getText().toString();
    }

    /** Test hook: the colour the replace button is painted in now, so the two states can be told apart. */
    int replaceStateColourForTest() {
        if (findReplaceOne == null || !(findReplaceOne.getBackground() instanceof GradientDrawable)) return 0;
        GradientDrawable d = (GradientDrawable) findReplaceOne.getBackground();
        return d.getColor() == null ? 0 : d.getColor().getDefaultColor();
    }

    /** Test hook: the arrow's colour, the same question for the two arrows. */
    int arrowStateColourForTest() {
        if (findNextArrow == null || !(findNextArrow.getBackground() instanceof GradientDrawable)) return 0;
        GradientDrawable d = (GradientDrawable) findNextArrow.getBackground();
        return d.getColor() == null ? 0 : d.getColor().getDefaultColor();
    }

    /** Test hook: the keyboard of the given height, as the window insets report it. */
    void setKeyboardForTest(int height) {
        applySystemBarsRoom(topInsetPx, navInsetPx, height);
    }

    /** Test hook: how many matches the panel found, and which one it is on. */
    int findCountForTest() {
        refreshFindMarks();
        return findHits.size() + findCellHits.size() + findSlideSteps.size();
    }

    /** Test hook: whether the slide on screen carries the marks, and how many slides were stepped. */
    String findDeckReportForTest() {
        StringBuilder sb = new StringBuilder();
        sb.append("steps ").append(findSlideSteps.size()).append(" at ").append(findSlideAt);
        if (slideColumn != null) {
            for (int i = 0; i < slideColumn.getChildCount(); i++) {
                View v = slideColumn.getChildAt(i);
                if (v instanceof SlideView) {
                    sb.append(" | slide ").append(i).append(" marks ").append(((SlideView) v).hasFindMarks());
                }
            }
        }
        return sb.toString();
    }

    /** Test hook: the grid, to measure how far down it is drawn. */
    View gridForTest() { return grid; }

    /** Test hook: whether the sheet tab strip is on screen. */
    boolean tabsBarVisibleForTest() { return tabsBar != null && tabsBar.getVisibility() == View.VISIBLE; }

    /** Repaints the save pill of the bar that is up, so its colour follows the open file. */
    private void paintSavePills() {
        int colour = savePillColour();
        for (TextView pill : new TextView[]{checkBtn instanceof TextView ? (TextView) checkBtn : null, slideSavePill}) {
            if (pill == null) continue;
            GradientDrawable shape = new GradientDrawable();
            shape.setColor(colour);
            shape.setCornerRadius(dp(16));
            pill.setBackground(shape);
        }
    }

    private TextView savePill(String label) {
        TextView pill = new TextView(this);
        pill.setText(label);
        pill.setTextSize(TypedValue.COMPLEX_UNIT_SP, 14);
        pill.setTextColor(0xFFFFFFFF);
        pill.setGravity(Gravity.CENTER);
        GradientDrawable shape = new GradientDrawable();
        shape.setColor(savePillColour());
        shape.setCornerRadius(dp(16));
        pill.setBackground(shape);
        pill.setPadding(dp(14), dp(6), dp(14), dp(6));
        return pill;
    }

    /**
     * The bar's status line. It takes room only when it has something to say, so an empty line never sits in the bar
     * where the title used to be.
     */
    private final class BarStatus extends TextView {
        BarStatus(android.content.Context c) {
            super(c);
            // His line, broken over two lines rather than cut to one: the words stay exactly as they are.
            setMaxLines(2);
            setEllipsize(android.text.TextUtils.TruncateAt.END);
            setVisibility(View.GONE);
        }

        @Override
        public void setText(CharSequence text, BufferType type) {
            super.setText(text, type);
            setVisibility(text != null && text.length() > 0 ? View.VISIBLE : View.GONE);
        }
    }

    /**
     * Every dialog in the app, built here so they all carry the same rounded corners as its bars and sheets. The
     * background is drawn in the look that is on, so a dialog is white in the light look and dark in the dark one.
     */
    private AlertDialog.Builder roundedBuilder() {
        return new AlertDialog.Builder(this) {
            @Override
            public AlertDialog show() {
                AlertDialog d = super.show();
                roundWindow(d);
                return d;
            }

            @Override
            public AlertDialog create() {
                AlertDialog d = super.create();
                roundWindow(d);
                return d;
            }
        };
    }

    /** Gives a dialog window the app's corner radius, in the look that is on. */
    private void roundWindow(AlertDialog d) {
        if (d == null || d.getWindow() == null) return;
        GradientDrawable bg = new GradientDrawable();
        bg.setColor(tone(0xFFFFFFFF));
        bg.setCornerRadius(dp(22));
        d.getWindow().setBackgroundDrawable(bg);
        d.getWindow().setDimAmount(0.35f);
        d.getWindow().setWindowAnimations(R.style.AppDialogMotion);
    }

    /** Adds an item to a bar row with an equal share of the width; labels may wrap to two lines. */
    private void addShare(LinearLayout row, View v) {
        row.addView(v, new LinearLayout.LayoutParams(0, LinearLayout.LayoutParams.WRAP_CONTENT, 1f));
    }

    /** A bar item: an outline icon above its label, and the label is what the screen reader reads. */
    private TextView barItem(String label, int res, int color, View.OnClickListener click) {
        TextView t = new TextView(this);
        t.setText(label);
        t.setTextSize(TypedValue.COMPLEX_UNIT_SP, 11);
        t.setTextColor(tone(INK_TEXT));
        t.setGravity(Gravity.CENTER);
        t.setMaxLines(2);
        t.setEllipsize(android.text.TextUtils.TruncateAt.END);
        t.setPadding(dp(2), dp(6), dp(2), dp(6));
        t.setCompoundDrawablePadding(dp(2));
        t.setCompoundDrawablesWithIntrinsicBounds(null, glyph(res, color), null, null);
        if (click != null) t.setOnClickListener(click);
        return t;
    }

    /** A bar item with a colour line under its label; the whole item is tapped. */
    private LinearLayout colourItem(String label, int res, View line, View.OnClickListener click) {
        LinearLayout col = new LinearLayout(this);
        col.setOrientation(LinearLayout.VERTICAL);
        col.setGravity(Gravity.CENTER_HORIZONTAL);
        col.addView(barItem(label, res, tone(INK_TEXT), null));
        col.addView(line, new LinearLayout.LayoutParams(dp(28), dp(3)));
        col.setOnClickListener(click);
        return col;
    }

    private int dp(int v) {
        return Math.round(v * getResources().getDisplayMetrics().density);
    }

    private void openFile() {
        startPicker(REQ_OPEN);
    }

    /** Opens the system file picker for Excel, Word and PowerPoint files; the picked file gets a lasting read permission. */
    private void startPicker(int requestCode) {
        startActivityForResult(pickerIntent(), requestCode);
    }

    /**
     * The picker's own intent: the three file types this app opens. A type missing here is a type the member cannot
     * pick, however well the app can read it.
     */
    private Intent pickerIntent() {
        Intent i = new Intent(Intent.ACTION_OPEN_DOCUMENT);
        i.addCategory(Intent.CATEGORY_OPENABLE);
        i.setType("*/*");
        i.putExtra(Intent.EXTRA_MIME_TYPES, new String[]{XLSX_MIME, DOCX_MIME, PPTX_MIME, THMX_MIME});
        i.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION | Intent.FLAG_GRANT_PERSISTABLE_URI_PERMISSION);
        return i;
    }

    /** The file types the app's own picker offers, for the harness. */
    String[] pickerMimesForTest() {
        return pickerIntent().getStringArrayExtra(Intent.EXTRA_MIME_TYPES);
    }

    /** Saves a new .xlsx copy with the edited values into this app's own folder, without asking for a place. */
    private void saveCopy() {
        // One pill, three files: a sheet is written as it always was, a Word copy and a deck go to the app's own
        // space as well. Before this, the pill did nothing at all in a Word file or a deck, because both paths asked
        // for a workbook that was not there.
        if (docx != null) {
            saveWordToAppSpace();
            return;
        }
        if (deck != null) {
            saveDeckNow();
            return;
        }
        saveCopyThen(null, null);
    }

    /**
     * The pill in a Word file: the edited document written into the app's own space, under a name of its own, so his
     * reading copy keeps his edits and the original file is never written.
     */
    private void saveWordToAppSpace() {
        if (wordNow()) wordDiag("S " + (wordScroll == null ? -1 : wordScroll.pageScrollY()));
        if (edit == null) {
            sayQuietly("هذا الملف للقراءة فقط، لا شيء يُحفظ");
            return;
        }
        final byte[] bytes;
        try {
            bytes = edit.toBytes();
        } catch (IOException e) {
            Toast.makeText(this, "تعذر تجهيز الملف للحفظ", Toast.LENGTH_LONG).show();
            return;
        }
        final File base = getExternalFilesDir(null) != null ? getExternalFilesDir(null) : getFilesDir();
        final File dir = new File(base, "saved");
        final String stamp = new SimpleDateFormat("yyyyMMdd-HHmmss", Locale.US).format(new Date());
        String asked = displayName(openedUri);
        int dot = asked.lastIndexOf('.');
        final String name = ShareFile.shareName((dot > 0 ? asked.substring(0, dot) : asked) + "-" + stamp + ".docx");
        new Thread(() -> {
            try {
                if (!dir.isDirectory() && !dir.mkdirs()) throw new IOException("no folder");
                final File f = new File(dir, name);
                try (FileOutputStream fo = new FileOutputStream(f)) {
                    fo.write(bytes);
                }
                ui.post(() -> Toast.makeText(this, "تم الحفظ في مجلد التطبيق: " + name, Toast.LENGTH_LONG).show());
            } catch (IOException e) {
                ui.post(() -> Toast.makeText(this, "تعذر الحفظ، ولم يتغير شيء", Toast.LENGTH_LONG).show());
            }
        }).start();
    }

    /**
     * Saves the copy as saveCopy does, then runs onSaved on the screen; onFailed runs when the save did not work.
     * Either callback may be null.
     */
    private void saveCopyThen(final Runnable onSaved, final Runnable onFailed) {
        if (wb == null) return;
        saveEdit();
        final File base = getExternalFilesDir(null) != null ? getExternalFilesDir(null) : getFilesDir();
        final File dir = new File(base, "saved");
        final String asked = copyName != null ? copyName
                : "excel-" + new SimpleDateFormat("yyyyMMdd-HHmmss", Locale.US).format(new Date()) + ".xlsx";
        // A name is a name, never a path: a typed name must not reach outside the saved folder.
        final String name = ShareFile.isSafeName(asked) ? asked : ShareFile.shareName(asked);
        new Thread(() -> {
            try {
                // Written on this thread, not on the one that draws: a workbook of any size took the frame with it.
                final byte[] bytes = wb.toBytes();
                if (!dir.isDirectory() && !dir.mkdirs()) throw new IOException("no folder");
                final File f = new File(dir, name);
                try (FileOutputStream fo = new FileOutputStream(f)) {
                    fo.write(bytes);
                }
                ui.post(() -> {
                    lastCopy = f;
                    Toast.makeText(this, "تم الحفظ في مجلد التطبيق: " + name, Toast.LENGTH_LONG).show();
                    if (onSaved != null) onSaved.run();
                });
            } catch (IOException e) {
                ui.post(() -> {
                    Toast.makeText(this, "تعذر الحفظ في مجلد التطبيق", Toast.LENGTH_LONG).show();
                    if (onFailed != null) onFailed.run();
                });
            }
        }).start();
    }

    /**
     * Saves the edited Word copy to a place the member picks, as a new .docx with today's date in its name.
     * The original file is never written: the save screen refuses it, and only the copy's bytes go out.
     */
    private void exportWordCopy() {
        if (edit == null) return;
        try {
            pendingSave = edit.toBytes();
        } catch (IOException e) {
            Toast.makeText(this, "تعذر تجهيز الملف للحفظ", Toast.LENGTH_LONG).show();
            return;
        }
        Intent i = new Intent(Intent.ACTION_CREATE_DOCUMENT);
        i.addCategory(Intent.CATEGORY_OPENABLE);
        i.setType(DOCX_MIME);
        String today = new SimpleDateFormat("yyyy-MM-dd", Locale.US).format(new Date());
        String base = displayName(openedUri);
        int dot = base.lastIndexOf('.');
        if (dot > 0) base = base.substring(0, dot);
        i.putExtra(Intent.EXTRA_TITLE, base + "-" + today + ".docx");
        startActivityForResult(i, REQ_SAVE);
    }

    /** Saves a copy to a place the member picks. */
    private void exportFile() {
        if (edit != null) {
            exportWordCopy();
            return;
        }
        if (wb == null) return;
        saveEdit();
        try {
            pendingSave = wb.toBytes();
        } catch (IOException e) {
            Toast.makeText(this, "تعذر تجهيز الملف للحفظ", Toast.LENGTH_LONG).show();
            return;
        }
        Intent i = new Intent(Intent.ACTION_CREATE_DOCUMENT);
        i.addCategory(Intent.CATEGORY_OPENABLE);
        i.setType(XLSX_MIME);
        String today = new SimpleDateFormat("yyyy-MM-dd", Locale.US).format(new Date());
        i.putExtra(Intent.EXTRA_TITLE, ShareFile.copyName(copyName != null ? copyName : displayName(openedUri), today));
        startActivityForResult(i, REQ_SAVE);
    }

    /**
     * Saves the current sheet of the working copy as a PDF to a place the member picks. The edits on the copy are
     * included; the opened file itself is never written.
     */
    // ===== exporting, printing and sharing =====
    private void exportPdf() {
        if (wb == null && docx != null) {
            exportWordPdf();
            return;
        }
        if (wb == null) {
            Toast.makeText(this, "افتح ملفا أولا ثم صدّره", Toast.LENGTH_SHORT).show();
            return;
        }
        saveEdit();
        final PdfExport.Result result;
        try {
            result = PdfExport.render(wb, sheetIndex, looks);
        } catch (IOException | RuntimeException e) {
            Toast.makeText(this, "تعذر تجهيز ملف PDF", Toast.LENGTH_LONG).show();
            return;
        }
        if (result == null) {
            Toast.makeText(this, "الورقة فارغة، ولا يوجد ما يُصدَّر", Toast.LENGTH_SHORT).show();
            return;
        }
        if (result.cut) {
            Toast.makeText(this, "الورقة طويلة، وسيُحفظ أول " + result.pages + " صفحة فقط", Toast.LENGTH_LONG).show();
        }
        pendingPdf = result.bytes;
        Intent i = new Intent(Intent.ACTION_CREATE_DOCUMENT);
        i.addCategory(Intent.CATEGORY_OPENABLE);
        i.setType("application/pdf");
        String today = new SimpleDateFormat("yyyy-MM-dd", Locale.US).format(new Date());
        String fileName = copyName != null ? copyName : displayName(openedUri);
        i.putExtra(Intent.EXTRA_TITLE, PdfPages.defaultName(fileName, currentSheet().name, today));
        startActivityForResult(i, REQ_PDF);
    }

    /**
     * Exports a Word file to PDF, one PDF page per page of the file, drawn from the page sheets the reader already
     * lays out. The page keeps the file's own paper size in points, so the PDF is the size Word would print, and the
     * sheet is scaled into it: the same pages he sees, not a second rendering of the document.
     */
    private void exportWordPdf() {
        saveEdit();
        if (wordSheets.isEmpty()) {
            Toast.makeText(this, "لا توجد صفحات لتصديرها", Toast.LENGTH_SHORT).show();
            return;
        }
        final byte[] bytes;
        try {
            android.graphics.pdf.PdfDocument doc = new android.graphics.pdf.PdfDocument();
            float density = getResources().getDisplayMetrics().density;
            for (int i = 0; i < wordSheets.size(); i++) {
                LinearLayout sheet = wordSheets.get(i);
                DocxReader.Page page = wordSectionPage(wordSheetSegs.get(Math.min(i, wordSheetSegs.size() - 1)));
                int pageW = Math.round(page.widthTw / 20f);
                int pageH = Math.round(page.heightTw / 20f);
                android.graphics.pdf.PdfDocument.PageInfo info =
                        new android.graphics.pdf.PdfDocument.PageInfo.Builder(pageW, pageH, i + 1).create();
                android.graphics.pdf.PdfDocument.Page out = doc.startPage(info);
                android.graphics.Canvas canvas = out.getCanvas();
                int sheetW = sheet.getWidth() > 0 ? sheet.getWidth() : wordPageWidthPx;
                int sheetH = sheet.getHeight() > 0 ? sheet.getHeight() : Math.round(pageH * density);
                if (sheetW > 0 && sheetH > 0) {
                    canvas.save();
                    canvas.scale(pageW / (float) sheetW, pageH / (float) sheetH);
                    sheet.draw(canvas);
                    canvas.restore();
                }
                doc.finishPage(out);
            }
            java.io.ByteArrayOutputStream out = new java.io.ByteArrayOutputStream();
            doc.writeTo(out);
            doc.close();
            bytes = out.toByteArray();
        } catch (java.io.IOException | RuntimeException e) {
            Toast.makeText(this, "تعذر تجهيز ملف PDF", Toast.LENGTH_LONG).show();
            return;
        }
        if (bytes == null || bytes.length == 0) {
            Toast.makeText(this, "لا توجد صفحات لتصديرها", Toast.LENGTH_SHORT).show();
            return;
        }
        pendingPdf = bytes;
        Intent i = new Intent(Intent.ACTION_CREATE_DOCUMENT);
        i.addCategory(Intent.CATEGORY_OPENABLE);
        i.setType("application/pdf");
        String today = new SimpleDateFormat("yyyy-MM-dd", Locale.US).format(new Date());
        String fileName = copyName != null ? copyName : displayName(openedUri);
        i.putExtra(Intent.EXTRA_TITLE, PdfPages.defaultName(fileName, "word", today));
        startActivityForResult(i, REQ_PDF);
    }

    /** Test hook: the bytes of the PDF the export prepared, so the harness can read the file it wrote. */
    /** Test hook: the export the button runs, without the panel in the way. */
    void exportPdfForTest() {
        exportPdf();
    }

    int wordSheetsCountForTest() {
        return wordSheets == null ? -1 : wordSheets.size();
    }

    int pendingPdfSizeForTest() {
        return pendingPdf == null ? -1 : pendingPdf.length;
    }

    byte[] pendingPdfForTest() {
        return pendingPdf;
    }

    /**
     * Shares a copy of the workbook with the edits applied: it is written to the app's cache folder, and the
     * share list opens with it. The opened file itself is never written.
     */
    private void shareCopy() {
        if (wb == null) {
            Toast.makeText(this, "افتح ملفا أولا ثم شاركه", Toast.LENGTH_SHORT).show();
            return;
        }
        saveEdit();
        final byte[] bytes;
        try {
            bytes = wb.toBytes();
        } catch (IOException e) {
            Toast.makeText(this, "تعذر تجهيز الملف للمشاركة", Toast.LENGTH_LONG).show();
            return;
        }
        final String name = ShareFile.shareName(copyName != null ? copyName : displayName(openedUri));
        final File dir = new File(getCacheDir(), "share");
        new Thread(() -> {
            try {
                if (!dir.isDirectory() && !dir.mkdirs()) throw new IOException("no folder");
                // Copies from earlier shares are no longer needed: remove them so they do not pile up.
                File[] old = dir.listFiles();
                if (old != null) for (File o : old) o.delete();
                final File f = new File(dir, name);
                try (FileOutputStream fo = new FileOutputStream(f)) {
                    fo.write(bytes);
                }
                ui.post(() -> sendCopy(f));
            } catch (IOException e) {
                ui.post(() -> Toast.makeText(this, "تعذر تجهيز الملف للمشاركة", Toast.LENGTH_LONG).show());
            }
        }).start();
    }

    /** Opens the share list with a read-only address for the copy in the cache folder. */
    private void sendCopy(File f) {
        try {
            Uri uri = ShareProvider.uriFor(this, f);
            Intent send = new Intent(Intent.ACTION_SEND);
            send.setType(ShareFile.mimeFor(f.getName()));
            send.putExtra(Intent.EXTRA_STREAM, uri);
            send.setClipData(ClipData.newRawUri("", uri));
            send.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION);
            startActivity(Intent.createChooser(send, "مشاركة الملف عبر"));
        } catch (IOException | RuntimeException e) {
            Toast.makeText(this, "تعذر فتح قائمة المشاركة", Toast.LENGTH_LONG).show();
        }
    }

    @Override
    protected void onPause() {
        // Leaving the app writes what is in the field: the same rule as back, so a sentence is not lost.
        if (slideEditPh >= 0) commitSlideText();
        super.onPause();
    }

    @Override
    protected void onActivityResult(int req, int res, Intent data) {
        super.onActivityResult(req, res, data);
        if (res != RESULT_OK || data == null || data.getData() == null) {
            pendingSave = null;
            pendingPdf = null;
            awaitingPick = null;
            return;
        }
        if (req == REQ_OPEN) {
            Uri picked = data.getData();
            // Keep the read permission so the file can be opened from the recent list later.
            keepAccess(picked);
            load(picked);
        }
        else if (req == REQ_RELINK) {
            Uri picked = data.getData();
            RecentList.Entry was = awaitingPick;
            awaitingPick = null;
            keepAccess(picked);
            if (was != null && RecentRelink.onPick(was.name, was.folder, displayName(picked),
                    RecentList.folderOf(picked.getLastPathSegment())) == RecentRelink.Choice.REPLACE_ENTRY) {
                replaceRecent(was.uri, picked);
            } else if (was != null) {
                Toast.makeText(this, RecentRelink.OTHER_FILE_NOTE, Toast.LENGTH_LONG).show();
            }
            load(picked);
        }
        else if (req == REQ_PICTURE) {
            pictureChosen(data.getData());
        }
        else if (req == REQ_SLIDE_PICTURE) {
            slidePictureChosen(data.getData());
        }
        else if (req == REQ_SAVE && pendingSave != null) {
            if (data.getData().equals(openedUri)) {
                pendingSave = null;
                Toast.makeText(this, "اختر مكانا غير الملف الأصلي، فالملف الأصلي لا يتغير", Toast.LENGTH_LONG).show();
                return;
            }
            writeOut(data.getData(), pendingSave);
        }
        else if (req == REQ_PDF && pendingPdf != null) {
            byte[] pdf = pendingPdf;
            pendingPdf = null;
            if (data.getData().equals(openedUri)) {
                Toast.makeText(this, "اختر مكانا غير الملف الأصلي، فالملف الأصلي لا يتغير", Toast.LENGTH_LONG).show();
                return;
            }
            writeOut(data.getData(), pdf);
        }
    }

    private void load(final Uri uri) {
        load(uri, false);
    }

    /**
     * Which screen a file's bytes go to: the theme package's own preview, a deck's slides, a document's pages, or the
     * sheet. The loader takes this answer, and a test reads the same answer, so the two cannot drift apart.
     */
    public static String screenFor(String fileName, byte[] bytes) {
        String lower = fileName == null ? "" : fileName.toLowerCase(Locale.ROOT);
        if (ThemePackage.isThemePackage(fileName, bytes)) return "theme";
        if (PptxReader.isPptx(bytes) || lower.endsWith(".pptx") || lower.endsWith(".ppt")) return "slides";
        if (DocxReader.isDocx(bytes) || lower.endsWith(".docx")) return "word";
        return "sheet";
    }

    /**
     * A theme package's preview: its twelve colour slots with their values, then its four font slots drawn in the face
     * each one names. This is the whole of what a .thmx holds that a reader can show.
     */
    private void showThemePreview(ThemePackage theme, String fileName) {
        if (theme == null) {
            Toast.makeText(this, "تعذر فتح ملف الثيم", Toast.LENGTH_LONG).show();
            return;
        }
        android.widget.ScrollView scroll = new android.widget.ScrollView(this);
        scroll.addView(themePreviewBody(theme, fileName));
        new android.app.AlertDialog.Builder(this)
                .setTitle("ملف ثيم")
                .setView(scroll)
                .setPositiveButton("إغلاق", null)
                .show();
    }

    /** The preview's content, apart from the window it is shown in, so the harness can draw it and look at it. */
    android.view.View themePreviewForTest(byte[] bytes, String fileName) {
        android.widget.ScrollView scroll = new android.widget.ScrollView(this);
        scroll.addView(themePreviewBody(ThemePackage.read(bytes), fileName));
        return scroll;
    }

    private android.view.View themePreviewBody(ThemePackage theme, String fileName) {
        android.widget.LinearLayout box = new android.widget.LinearLayout(this);
        box.setOrientation(android.widget.LinearLayout.VERTICAL);
        int pad = dp(16);
        box.setPadding(pad, pad, pad, pad);
        android.widget.TextView head = new android.widget.TextView(this);
        head.setText(theme.name == null || theme.name.isEmpty() ? "ثيم" : theme.name);
        head.setTextSize(18f);
        head.setTypeface(null, android.graphics.Typeface.BOLD);
        box.addView(head);
        android.widget.TextView sub = new android.widget.TextView(this);
        sub.setText(fileName == null ? "" : fileName);
        sub.setTextSize(12f);
        sub.setTextColor(0xFF6B6B6B);
        box.addView(sub);
        for (int i = 0; i < ThemePackage.SLOTS.length; i++) {
            if (theme.colours[i] == 0) continue;
            android.widget.LinearLayout row = new android.widget.LinearLayout(this);
            row.setOrientation(android.widget.LinearLayout.HORIZONTAL);
            row.setGravity(android.view.Gravity.CENTER_VERTICAL);
            row.setPadding(0, dp(6), 0, dp(6));
            android.view.View swatch = new android.view.View(this);
            android.graphics.drawable.GradientDrawable shape = new android.graphics.drawable.GradientDrawable();
            shape.setColor(theme.colours[i]);
            shape.setCornerRadius(dp(4));
            shape.setStroke(dp(1), 0xFFDDDDDD);
            swatch.setBackground(shape);
            row.addView(swatch, new android.widget.LinearLayout.LayoutParams(dp(36), dp(28)));
            android.widget.TextView label = new android.widget.TextView(this);
            label.setText(ThemePackage.SLOTS[i] + "  \u00b7  "
                    + String.format(Locale.ROOT, "%06X", theme.colours[i] & 0xFFFFFF));
            label.setTextSize(14f);
            label.setPadding(dp(12), 0, 0, 0);
            row.addView(label);
            box.addView(row);
        }
        addThemeFontLine(box, "خط العناوين", theme.majorLatin);
        addThemeFontLine(box, "خط العناوين للعربية", theme.majorCs);
        addThemeFontLine(box, "خط النص", theme.minorLatin);
        addThemeFontLine(box, "خط النص للعربية", theme.minorCs);
        return box;
    }

    /** One font slot of a theme package, written in the face it names so the preview shows the shape, not only the name. */
    private void addThemeFontLine(android.widget.LinearLayout box, String label, String face) {
        if (face == null || face.isEmpty()) return;
        android.widget.TextView line = new android.widget.TextView(this);
        line.setText(label + ": " + face + "  \u00b7  Aa \u0661\u0662\u0663");
        line.setTextSize(16f);
        line.setPadding(0, dp(8), 0, 0);
        line.setTypeface(FaceCache.of(face, android.graphics.Typeface.NORMAL));
        box.addView(line);
    }

    /** Opens a file on a background thread. fromRecent is true when the file was tapped in the recent list. */
    private void load(final Uri uri, final boolean fromRecent) {
        if (busy) return;
        // A recent row reads the private copy when the copy is there; the original is read only when there is none.
        final RecentList.Entry listed = fromRecent ? findRecent(uri.toString()) : null;
        final String listedName = listed != null ? listed.name : displayName(uri);
        // The app's own copy of a deck he has edited comes first, ahead of the recent list's private copy of the file:
        // that private copy is the file as it was, so reading it made a finished save look like it never happened.
        // The file he picked is never written, and the copy is never opened silently - the line at the top says so.
        final File deckCopy = !openOriginalOnly && listedName != null
                && listedName.toLowerCase(Locale.US).endsWith(".pptx") ? deckCopyOf(listedName) : null;
        final boolean askedForOriginal = openOriginalOnly;
        openOriginalOnly = false;
        // Whether the copy is older than the file he has now, so the line can say that instead of pretending.
        final SheetCopy.Standing copyStanding = deckCopy == null ? SheetCopy.Standing.UNKNOWN
                : SheetCopy.standing(deckCopy.lastModified(),
                        longValue(uri, DocumentsContract.Document.COLUMN_LAST_MODIFIED));
        // The recent list's own copy of the file is the file as it was first listed: that is exactly what "the
        // original" means here, and it opens even when the file has been moved, deleted or its permission lost.
        final boolean useCopy = listed != null && copyIsThere(listed.copy) && deckCopy == null;
        final Uri source = useCopy ? Uri.fromFile(copyFile(listed.copy)) : uri;
        final String fileName = useCopy ? listed.name : listedName;
        final Uri readSource = deckCopy != null ? Uri.fromFile(deckCopy) : source;

        busy = true;
        status.setText(OPENING_LINE);
        new Thread(() -> {
            try {
                byte[] bytes = readAll(readSource);
                readFrom = source;
                freshUri = fromRecent ? null : uri;
                freshSize = bytes.length;
                String lower = fileName == null ? "" : fileName.toLowerCase(Locale.ROOT);
                final String screen = screenFor(fileName, bytes);
                if ("theme".equals(screen)) {
                    // A theme package has no pages and no cells: it opens as its own kind, and its preview is its
                    // colours and its font slots. Handing it to a workbook or a deck reader only loses it.
                    final ThemePackage theme = ThemePackage.read(bytes);
                    final String shownTheme = fileName;
                    ui.post(() -> {
                        busy = false;
                        showThemePreview(theme, shownTheme);
                    });
                    return;
                }
                if ("slides".equals(screen)) {
                    final PptxReader.Report report;
                    try {
                        report = PptxReader.open(bytes);
                    } catch (Throwable e) {
                        ui.post(() -> {
                            busy = false;
                            String line = "throw: " + e;
                            noteDeckFailure(fileName, line);
                            Toast.makeText(this, line, Toast.LENGTH_LONG).show();
                            status.setText(line);
                        });
                        return;
                    }
                    final String shown = fileName;
                    ui.post(() -> {
                        busy = false;
                        if (!report.ok()) {
                            // The stage and the reason, not one sentence for every cause: a deck that does not open
                            // has to say where it stopped, on screen and in the log the next build can read.
                            String line = report.stage + ": " + report.reason;
                            noteDeckFailure(shown, line);
                            Toast.makeText(this, report.line(), Toast.LENGTH_LONG).show();
                            status.setText(report.line());
                            return;
                        }
                        if (!report.reason.isEmpty()) noteDeckFailure(shown, "partial: " + report.line());
                        saveEdit();
                        deckBytes = bytes;
                        deckUri = uri;
                        if (!askedForOriginal) showingOriginal = false;
                        deckShown = shown;
                        showSlides(report.deck, uri, shown);
                        if (!report.reason.isEmpty()) status.setText(shown + " · " + report.line());
                        // Said after the deck is on screen, or the line that names the deck would replace it.
                        if (askedForOriginal) {
                            sayQuietly("هذا هو الملف الأصلي كما هو على الجهاز، وتعديلاتك في نسخة التطبيق "
                                    + "ليست هنا · للقراءة فقط");
                        } else if (deckCopy != null) {
                            sayQuietly(SheetCopy.line(copyStanding,
                                    copyTimeText(deckCopy.lastModified())));
                        }
                    });
                    return;
                }
                if ("word".equals(screen)) {
                    openWord(uri, bytes);
                    return;
                }
                final Workbook w = Workbook.load(bytes);
                ui.post(() -> {
                    saveEdit();
                    if (wb != null && OpenChoice.mustAsk(wb.isDirty())) {
                        askBeforeOpen(w, uri);
                        return;
                    }
                    busy = false;
                    showWorkbook(w, uri);
                });
            } catch (Exception | OutOfMemoryError | StackOverflowError e) {
                // A crafted file can run out of memory or recurse too deep: refuse it here, not crash the app.
                ui.post(() -> {
                    busy = false;
                    if (e instanceof Workbook.LockedFileException) {
                        Toast.makeText(this, Workbook.LOCKED_MESSAGE, Toast.LENGTH_LONG).show();
                        status.setText("تعذر فتح الملف");
                    } else if (RecentAccess.failureFor(fromRecent, e) == RecentAccess.Failure.PICK_AGAIN) {
                        // The file is gone or no longer allowed. The entry stays; the member can pick the file again from its place.
                        showPickAgain(uri);
                    } else if (RecentAccess.failureFor(fromRecent, e) == RecentAccess.Failure.NOTE) {
                        Toast.makeText(this, RecentAccess.FRESH_GONE_MESSAGE, Toast.LENGTH_LONG).show();
                    } else {
                        Toast.makeText(this, "تعذّر فتح هذا الملف، تأكد أنه ملف إكسل بصيغة xlsx", Toast.LENGTH_LONG).show();
                    }
                    status.setText("تعذر فتح الملف");
                });
            }
        }).start();
    }

    /** Reads a Word file on the background thread, then shows it: editable as a copy when allowed, else read only. Every path ends the busy state. */
    /**
     * The reading path a Word file takes when it is opened, for the harness: it runs the same code the file list
     * runs, so a smoke test fails when that path stops working or stops putting pages and drawings on the screen.
     */
    /** A checksum of the editable Word copy as it would be saved, so an audit can tell whether a control changed it. */
    String wordCopyHashForTest() {
        if (edit == null) return "none";
        try {
            return Integer.toHexString(java.util.Arrays.hashCode(edit.toBytes()));
        } catch (java.io.IOException e) {
            return "error";
        }
    }

    /** Puts the Word cursor on a paragraph, the way a tap on it does, so the audit can act on a target. */
    void wordPickBlockForTest(int block) {
        pickBlock(block, -1, -1);
    }

    /** The first piece of the page's text, so a test can tap it the way a finger would and set the cursor. */
    android.view.View wordFirstPartForTest() {
        for (java.util.List<View> views : wordPartViews.values()) {
            for (View v : views) {
                if (v instanceof ReadText) return v;
            }
        }
        return null;
    }

    /**
     * What one block's text view was built with, for the audit: the alignment, the indent padding and the width the
     * view actually got. A control that writes the copy and does not reach these numbers never reaches the page.
     */
    String wordPartInfoForTest(int block) {
        StringBuilder head = new StringBuilder();
        DocxReader.Block rb = docx != null && block >= 0 && block < docx.blocks.size() ? docx.blocks.get(block) : null;
        head.append("read align ").append(rb == null ? "?" : rb.align)
                .append(" ind ").append(rb == null ? "?" : rb.indentTw)
                .append(" marker ").append(rb == null ? "?" : rb.listMarker)
                .append(" | editPages ").append(wordEditPages)
                .append(" | sheets ").append(wordSheets.size())
                .append(" | parts ").append(wordPartViews.size())
                .append(" | docxBlocks ").append(docx == null ? -1 : docx.blocks.size())
                .append(" | editBlocks ").append(edit == null ? -1 : edit.blockCount())
                .append(" | breaks ").append(countTrue(wordBreaks))
                .append(" | segPages ").append(wordSheetSegs == null ? -1 : wordSheetSegs.size())
                .append(" | buildFrom ").append(wordBuildFrom)
                .append(" | :: ");
        java.util.List<View> parts = new java.util.ArrayList<>();
        View whole = wordViews == null || block < 0 || block >= wordViews.size() ? null : wordViews.get(block);
        if (whole != null) parts.add(whole);
        java.util.List<View> split = wordPartViews.get(block);
        if (split != null) parts.addAll(split);
        if (parts.isEmpty()) return head + "no view for block " + block;
        StringBuilder sb = new StringBuilder(head);
        for (int i = 0; i < parts.size(); i++) {
            View v = parts.get(i);
            TextView t = v instanceof TextView ? (TextView) v : firstTextIn(v);
            if (t == null) { sb.append(i).append(": no text in ").append(v.getClass().getSimpleName()).append(' '); continue; }
            sb.append(i).append(": align ")
                    .append(t.getTextAlignment() == View.TEXT_ALIGNMENT_CENTER ? "center"
                            : t.getTextAlignment() == View.TEXT_ALIGNMENT_GRAVITY ? (t.getGravity() == Gravity.RIGHT ? "gravity-right" : "gravity-left")
                            : t.getTextAlignment() == View.TEXT_ALIGNMENT_TEXT_START ? "text-start" : "other")
                    .append(" | justify ")
                    .append(android.os.Build.VERSION.SDK_INT >= 26 ? t.getJustificationMode() : -1)
                    .append(" | padL ")
                    .append(t.getPaddingLeft())
                    .append(" | w ")
                    .append(t.getWidth())
                    .append(" | len ")
                    .append(t.getText() == null ? 0 : t.getText().length())
                    .append(" | id ")
                    .append(System.identityHashCode(t))
                    .append(" | rawta ")
                    .append(t.getTextAlignment())
                    .append(" | grav ")
                    .append(t.getGravity())
                    .append(" | layal ")
                    .append(t.getLayout() == null ? -1 : t.getLayout().getAlignment().ordinal())
                    .append(" | canvas ")
                    .append(sheetHasCanvas())
                    .append(" | inSheet0 ")
                    .append(isUnder(t, wordSheets.isEmpty() ? null : wordSheets.get(0)))
                    .append(" | sheetsWithIt ")
                    .append(sheetsContaining(t))
                    .append(" | ");
        }
        return sb.toString();
    }

    private static int countTrue(boolean[] a) {
        if (a == null) return -1;
        int n = 0;
        for (boolean b : a) if (b) n++;
        return n;
    }

    /** True when a view is inside the given sheet, which is the view the page bitmap draws. */
    private static boolean isUnder(View v, View sheet) {
        if (v == null || sheet == null) return false;
        android.view.ViewParent p = v.getParent();
        while (p != null) {
            if (p == sheet) return true;
            p = p.getParent();
        }
        return false;
    }

    /** How many of the page sheets hold this view, so a rebuilt view left off the page is caught. */
    private String sheetsContaining(View v) {
        int n = 0;
        for (int i = 0; i < wordSheets.size(); i++) if (isUnder(v, wordSheets.get(i))) n++;
        return n + "/" + wordSheets.size();
    }

    /** One paragraph's own drawing, measured at a width, so a test can see what that block draws by itself. */
    android.graphics.Bitmap wordBlockBitmapForTest(int block, int widthPx) {
        View v = wordViews == null || block < 0 || block >= wordViews.size() ? null : wordViews.get(block);
        if (v == null) return null;
        v.measure(android.view.View.MeasureSpec.makeMeasureSpec(widthPx, android.view.View.MeasureSpec.EXACTLY),
                android.view.View.MeasureSpec.makeMeasureSpec(0, android.view.View.MeasureSpec.UNSPECIFIED));
        if (v.getMeasuredWidth() <= 0 || v.getMeasuredHeight() <= 0) return null;
        v.layout(0, 0, v.getMeasuredWidth(), v.getMeasuredHeight());
        android.graphics.Bitmap bmp = android.graphics.Bitmap.createBitmap(v.getMeasuredWidth(),
                v.getMeasuredHeight(), android.graphics.Bitmap.Config.ARGB_8888);
        android.graphics.Canvas c = new android.graphics.Canvas(bmp);
        c.drawColor(android.graphics.Color.WHITE);
        v.draw(c);
        return bmp;
    }

    /** True when the first sheet is drawn by a page canvas rather than by its paragraph views. */
    private boolean sheetHasCanvas() {
        if (wordSheets == null || wordSheets.isEmpty()) return false;
        ViewGroup sheet = wordSheets.get(0);
        for (int i = 0; i < sheet.getChildCount(); i++) {
            if (sheet.getChildAt(i) instanceof WordPageCanvas) return true;
        }
        return false;
    }

    /**
     * The whole reading view as it is drawn on the phone: the desk, the papers, the placed shapes and the text. The
     * plain page bitmap stops at one sheet, so it cannot show a frame where the paper or the page is missing.
     */
    android.graphics.Bitmap wordViewBitmapForTest(int w, int h) {
        if (wordScroll == null) return null;
        wordScroll.measure(android.view.View.MeasureSpec.makeMeasureSpec(w, android.view.View.MeasureSpec.EXACTLY),
                android.view.View.MeasureSpec.makeMeasureSpec(h, android.view.View.MeasureSpec.EXACTLY));
        wordScroll.layout(0, 0, w, h);
        android.graphics.Bitmap bmp = android.graphics.Bitmap.createBitmap(w, h,
                android.graphics.Bitmap.Config.ARGB_8888);
        android.graphics.Canvas c = new android.graphics.Canvas(bmp);
        wordScroll.draw(c);
        return bmp;
    }

    /** The reading view's tree with each box's size and place, for the harness: a frame that draws nothing shows here
     *  as the box that had no size when it was drawn. */
    String wordTreeForTest() {
        StringBuilder sb = new StringBuilder();
        wordTreeAppend(sb, wordScroll, 0);
        return sb.toString();
    }

    private void wordTreeAppend(StringBuilder sb, android.view.View v, int depth) {
        if (v == null || depth > 4) return;
        sb.append('[').append(depth).append(']').append(v.getClass().getSimpleName())
                .append(' ').append(v.getWidth()).append('x').append(v.getHeight())
                .append(" @").append(v.getLeft()).append(',').append(v.getTop())
                .append(" vis").append(v.getVisibility()).append(" a").append(v.getAlpha()).append(' ');
        if (v instanceof android.view.ViewGroup) {
            android.view.ViewGroup g = (android.view.ViewGroup) v;
            sb.append('{').append(g.getChildCount()).append("} ");
            for (int i = 0; i < Math.min(8, g.getChildCount()); i++) wordTreeAppend(sb, g.getChildAt(i), depth + 1);
        }
    }

    /** Gives the reading view the size of the phone, for the harness: without it nothing can scroll. */
    void wordLayoutForTest() {
        wordLayoutForTest(getResources().getDisplayMetrics().heightPixels);
    }

    /** Lays the reading view out at a given height, the way the keyboard opening shrinks it. */
    void wordLayoutForTest(int h) {
        if (wordScroll == null) return;
        int w = getResources().getDisplayMetrics().widthPixels;
        wordScroll.measure(android.view.View.MeasureSpec.makeMeasureSpec(w, android.view.View.MeasureSpec.EXACTLY),
                android.view.View.MeasureSpec.makeMeasureSpec(h, android.view.View.MeasureSpec.EXACTLY));
        wordScroll.layout(0, 0, w, h);
        // The scroll needs content with a height: the pages inside are measured here so the view can actually move.
        if (wordScroll instanceof ViewGroup) {
            ViewGroup g = (ViewGroup) wordScroll;
            for (int i = 0; i < g.getChildCount(); i++) {
                View child = g.getChildAt(i);
                try {
                    child.measure(android.view.View.MeasureSpec.makeMeasureSpec(w, android.view.View.MeasureSpec.EXACTLY),
                            android.view.View.MeasureSpec.makeMeasureSpec(0, android.view.View.MeasureSpec.UNSPECIFIED));
                    child.layout(0, 0, child.getMeasuredWidth(), child.getMeasuredHeight());
                } catch (Throwable t) {
                    android.util.Log.e("yOfficeWord", "harness layout of the page child failed", t);
                }
            }
        }
    }

    /**
     * One page as the phone shows it: the sheet, then the page layer's drawings and the header and footer band over it.
     * The plain page bitmap stops at the sheet, which is why a header could be drawn and still measure as no change.
     */
    android.graphics.Bitmap wordPageFullBitmapForTest(int page, int maxWidthPx) {
        android.graphics.Bitmap base = wordPageBitmapForTest(page, maxWidthPx);
        if (base == null || wordPageShapes == null) return base;
        android.graphics.Canvas c = new android.graphics.Canvas(base);
        float scale = base.getWidth() / (float) Math.max(1, wordPageWidthPx);
        for (WordPageItems.PageShape ps : wordPageShapes) {
            if (ps.page != page || ps.view == null || ps.view.getWidth() <= 0 || ps.view.getHeight() <= 0) continue;
            c.save();
            c.translate(ps.view.getLeft() * scale, ps.view.getTop() * scale);
            c.scale(scale, scale);
            ps.view.draw(c);
            c.restore();
        }
        return base;
    }

    /** What a page's header and footer say, for the harness: their text and where they sit in the page. */
    String wordHeadFootInfoForTest(int page) {
        StringBuilder sb = new StringBuilder();
        sb.append("layer ").append(wordLayer == null ? "null" : "ok")
                .append(" headerText \"").append(docx == null || docx.headerText == null ? "" : docx.headerText)
                .append("\" page ").append(docx != null && docx.headerPage)
                .append(" footerText \"").append(docx == null || docx.footerText == null ? "" : docx.footerText)
                .append("\" page ").append(docx != null && docx.footerPage)
                .append(" shapes ").append(wordPageShapes == null ? -1 : wordPageShapes.size())
                .append(" | ");
        if (wordPageShapes == null) return sb + "no layer";
        for (WordPageItems.PageShape ps : wordPageShapes) {
            if (ps.page != page || !ps.edge || ps.edgeKey < HEADFOOT_KEY || ps.edgeKey > HEADFOOT_KEY + 1) continue;
            CharSequence text = ps.view instanceof TextView ? ((TextView) ps.view).getText() : "";
            sb.append(ps.edgeKey == HEADFOOT_KEY ? "header" : "footer").append(" \"")
                    .append(text == null ? "" : text).append("\" at ").append(ps.view.getLeft()).append(',')
                    .append(ps.view.getTop()).append(' ').append(ps.view.getWidth()).append('x')
                    .append(ps.view.getHeight()).append("; ");
        }
        return sb.length() == 0 ? "none" : sb.toString();
    }

    /** The measured top and bottom of a block in scroll pixels, for the harness. */
    int[] wordBlockBoundsForTest(int block) {
        if (wordTops == null || wordBottoms == null || block < 0 || block >= wordTops.length) return null;
        float z = wordZoomPinch > 0 ? wordZoomPinch : 1f;
        return new int[]{Math.round(wordTops[block] * z), Math.round(wordBottoms[block] * z)};
    }

    /** Where the reader is, for the harness: the scroll offset and the page it lands on. */
    /** Test hook: puts the page at a given offset, so a case can be set up where it would be at. */
    void wordScrollToForTest(int y) {
        if (wordScroll != null) wordScroll.scrollTo(0, y);
    }

    int wordScrollYForTest() {
        return wordScroll == null ? -1 : wordScroll.pageScrollY();
    }

    /** Turns the view to a page, for the harness, the way the page slider does. */
    void wordGoToPageForTest(int page) {
        wordScrollToPage(page);
    }

    /** The page the top of the view is showing, from the measured block tops. */
    int wordPageAtTopForTest() {
        if (wordTops == null || wordPages == null || wordScroll == null) return -1;
        int y = wordScroll.pageScrollY();
        float z = wordZoomPinch > 0 ? wordZoomPinch : 1f;
        int page = 1;
        for (int i = 0; i < wordTops.length; i++) {
            if (wordTops[i] >= 0 && Math.round(wordTops[i] * z) <= y) page = wordPages[i];
        }
        return page;
    }

    /** The first text view inside a box, so a hook can report what the page will actually draw. */
    private static TextView firstTextIn(View v) {
        if (v instanceof TextView) return (TextView) v;
        if (v instanceof ViewGroup) {
            ViewGroup g = (ViewGroup) v;
            for (int i = 0; i < g.getChildCount(); i++) {
                TextView hit = firstTextIn(g.getChildAt(i));
                if (hit != null) return hit;
            }
        }
        return null;
    }

    /** Opens the tools panel on a tab, for the audit that taps every control. */
    void openToolsForTest(int tab) {
        showTools(tab);
    }

    /** The tools panel's own window, so a test can draw it and tap what is on it. */
    android.view.View toolsPanelForTest() {
        if (toolsSheet == null) return null;
        android.view.Window w = toolsSheet.getWindow();
        return w == null ? null : w.getDecorView();
    }

    void openWordForTest(byte[] bytes) {
        openWord(null, bytes);
    }

    /**
     * Draws one page of the open file the way the phone draws it, for the harness: the page laid out at the width the
     * phone gives it, its text, its tables and its notes, drawn into a bitmap. The paper and the header drawings sit in
     * the page layer above it and are not part of this image.
     */
    android.graphics.Bitmap wordPageBitmapForTest(int page, int maxWidthPx) {
        if (wordSheets == null || page < 1 || page > wordSheets.size()) return null;
        LinearLayout sheet = wordSheets.get(page - 1);
        int w = maxWidthPx > 0 ? maxWidthPx : Math.max(1, wordPageWidthPx);
        sheet.measure(android.view.View.MeasureSpec.makeMeasureSpec(w,
                        android.view.View.MeasureSpec.AT_MOST),
                android.view.View.MeasureSpec.makeMeasureSpec(0, android.view.View.MeasureSpec.UNSPECIFIED));
        sheet.layout(0, 0, sheet.getMeasuredWidth(), sheet.getMeasuredHeight());
        if (sheet.getMeasuredWidth() <= 0 || sheet.getMeasuredHeight() <= 0) return null;
        android.graphics.Bitmap bmp = android.graphics.Bitmap.createBitmap(sheet.getMeasuredWidth(),
                sheet.getMeasuredHeight(), android.graphics.Bitmap.Config.ARGB_8888);
        android.graphics.Canvas canvas = new android.graphics.Canvas(bmp);
        canvas.drawColor(android.graphics.Color.WHITE);
        sheet.draw(canvas);
        return bmp;
    }

    /**
     * Every shape placed on one page, for the harness: its kind, its box in points, where it sits, and whether it is a
     * header or footer shape. This is what the page layer draws over the paper, in drawing order.
     */
    String wordShapesReportForTest(int page) {
        StringBuilder sb = new StringBuilder();
        int n = 0;
        for (int i = 0; i < wordPageShapes.size(); i++) {
            WordPageItems.PageShape ps = wordPageShapes.get(i);
            if (page >= 0 && ps.page != page) continue;
            n++;
            String kind = "-";
            if (ps.view instanceof ShapeView) {
                try {
                    java.lang.reflect.Field f = ShapeView.class.getDeclaredField("shape");
                    f.setAccessible(true);
                    Object sh = f.get(ps.view);
                    if (sh instanceof DocxShapes.Shape) kind = ((DocxShapes.Shape) sh).kind;
                } catch (Throwable ignored) {
                    kind = "?";
                }
            }
            sb.append("\nshape ").append(n).append(" page=").append(ps.page).append(" kind=").append(kind)
                    .append(ps.edge ? " edge" : "")
                    .append(" w=").append(Math.round(ps.w)).append("px h=").append(Math.round(ps.h)).append("px");
            if (ps.place != null) {
                sb.append(" at ").append(Math.round(ps.place.posX)).append(",").append(Math.round(ps.place.posY))
                        .append("pt box ").append(Math.round(ps.place.w)).append("x").append(Math.round(ps.place.h))
                        .append("pt");
            }
        }
        return "page " + page + " shapes " + n + sb;
    }

    /**
     * The shapes of one page drawn where the layer puts them, for the harness: the header as the phone draws it, at a
     * zoom, without the page's own text.
     */
    android.graphics.Bitmap wordShapesBitmapForTest(int page, int widthPx) {
        java.util.List<WordPageItems.PageShape> onPage = new ArrayList<>();
        int maxX = 1, maxY = 1;
        for (int i = 0; i < wordPageShapes.size(); i++) {
            WordPageItems.PageShape ps = wordPageShapes.get(i);
            if ((page >= 0 && ps.page != page) || ps.view == null) continue;
            onPage.add(ps);
            maxX = Math.max(maxX, ps.view.getLeft() + ps.view.getWidth());
            maxY = Math.max(maxY, ps.view.getTop() + ps.view.getHeight());
        }
        if (onPage.isEmpty()) return null;
        int scale = 3;
        android.graphics.Bitmap bmp = android.graphics.Bitmap.createBitmap(Math.max(1, maxX * scale / 2),
                Math.max(1, maxY * scale / 2), android.graphics.Bitmap.Config.ARGB_8888);
        android.graphics.Canvas canvas = new android.graphics.Canvas(bmp);
        canvas.drawColor(android.graphics.Color.WHITE);
        canvas.scale(scale / 2f, scale / 2f);
        for (int i = 0; i < onPage.size(); i++) {
            View v = onPage.get(i).view;
            canvas.save();
            canvas.translate(v.getLeft(), v.getTop());
            v.draw(canvas);
            canvas.restore();
        }
        return bmp;
    }

    /**
     * The end of the scroll, for the harness: how far the reading can scroll, where the last page's bottom edge sits
     * when it is scrolled all the way, and whether the floating bar still covers any of it there.
     */
    String wordScrollEndReportForTest() {
        int scrollH = wordScroll == null ? 0 : wordScroll.getHeight();
        int docH = wordScroll == null ? 0 : wordScroll.getDocumentHeight();
        int maxScroll = Math.max(0, docH - scrollH);
        // From the pages' own sizes, so the number does not depend on which layout pass this is read in.
        int lastBottom = dp(WordPageFrame.TOP_DP);
        for (int i = 0; i < wordSheets.size(); i++) {
            DocxReader.Page sp = wordSectionPage(wordSheetSegs.get(i));
            lastBottom += WordLayout.pageBoxPx(sp.heightTw / 20.0, wordZoom,
                    getResources().getDisplayMetrics().density) + dp(WordPageFrame.GAP_DP);
        }
        int pill = floating == null ? 0 : floating.getHeight();
        int room = wordText == null ? 0 : wordText.getPaddingBottom();
        int bottomOnScreen = lastBottom - maxScroll;
        boolean clear = bottomOnScreen + pill + dp(12) <= scrollH;
        return "scrollH " + scrollH + " | docH " + docH + " | maxScroll " + maxScroll + " | lastPageBottom "
                + lastBottom + " | pageBottomAtFullScroll " + bottomOnScreen + " | pillH " + pill + " | columnRoom "
                + room + " | clear " + clear;
    }

    /**
     * Runs the pagination pass the phone runs from its layout listener, for the harness: the harness lays the view
     * tree out itself and never fires the listener, so without this the page count is only the file's explicit breaks.
     */
    void wordPaginateForTest() {
        measureWordPages();
    }

    /**
     * Every page the reader got, for the harness: its box, its margins, the section it belongs to and that section's
     * page size. A file that mixes portrait and landscape sections shows here as pages of two sizes, or as pages that
     * all took one section's size.
     */
    String wordPagesReportForTest() {
        StringBuilder sb = new StringBuilder();
        int n = wordSheets.size();
        sb.append("pages ").append(n);
        if (docx != null && docx.sectionPages != null) {
            sb.append(" | sections ").append(docx.sectionPages.size()).append(":");
            for (int k = 0; k < docx.sectionPages.size(); k++) {
                DocxReader.Page sp = docx.sectionPages.get(k);
                sb.append(" [").append(k).append(" ").append(Math.round(sp.widthTw / 20.0)).append("x")
                        .append(Math.round(sp.heightTw / 20.0)).append("]");
            }
        }
        if (docx != null) {
            sb.append(" | blocks ").append(docx.blocks.size()).append(" sections");
            java.util.TreeMap<Integer, Integer> counts = new java.util.TreeMap<>();
            for (int k = 0; k < docx.blocks.size(); k++) {
                int sec = docx.blocks.get(k).section;
                Integer c = counts.get(sec);
                counts.put(sec, c == null ? 1 : c + 1);
            }
            sb.append(counts);
            sb.append(" textDp ").append(Math.round(wordTextDp))
                    .append(" chunkDp ").append(Math.round(wordChunkTextDp))
                    .append(" total ").append(wordPageTotal)
                    .append(" sect0Dp ").append(Math.round(wordSectionTextDp(0)))
                    .append(" sect2Dp ").append(Math.round(wordSectionTextDp(2)))
                    .append(" passes ").append(wordPagPasses).append(" sheetPage ").append(wordSheetPage == null ? "-"
                            : Math.round(wordSheetPage.widthTw / 20.0) + "x"
                            + Math.round(wordSheetPage.heightTw / 20.0));
        }
        for (int i = 0; i < n; i++) {
            LinearLayout sheet = wordSheets.get(i);
            DocxReader.Page p = wordSectionPage(wordSheetSegs.get(i));
            int section = wordSectionIndex(wordSheetSegs.get(i));
            sb.append("\npage ").append(i + 1)
                    .append(" w ").append(sheet.getWidth())
                    .append(" h ").append(sheet.getHeight())
                    .append(" minH ").append(sheet.getMinimumHeight())
                    .append(" pad ").append(sheet.getPaddingLeft()).append("/").append(sheet.getPaddingTop())
                    .append("/").append(sheet.getPaddingRight()).append("/").append(sheet.getPaddingBottom())
                    .append(" sect ").append(section)
                    .append(" size ").append(Math.round(p.widthTw / 20.0)).append("x")
                    .append(Math.round(p.heightTw / 20.0)).append("pt ")
                    .append(p.widthTw > p.heightTw ? "landscape" : "portrait");
            if (i < wordSheetSegs.size() && wordSheetSegs.get(i) != null) {
                java.util.List<int[]> segs = wordSheetSegs.get(i);
                sb.append(" segs ").append(segs.size());
                int real = 0;
                for (int q = 0; q < segs.size(); q++) {
                    int blk = segs.get(q)[0];
                    boolean mark = wordEmptyMarks != null && blk >= 0 && blk < wordEmptyMarks.length
                            && wordEmptyMarks[blk];
                    if (!mark) real++;
                }
                sb.append(" real ").append(real);
                int contentPx = 0;
                for (int q = 0; q < sheet.getChildCount(); q++) contentPx += sheet.getChildAt(q).getHeight();
                int boxPx = sheet.getHeight() > 0 ? sheet.getHeight()
                        : (wordSectionPage(segs) == null ? 0 : WordLayout.pageBoxPx(
                                wordSectionPage(segs).heightTw / 20.0, wordZoom,
                                getResources().getDisplayMetrics().density));
                int room = boxPx - sheet.getPaddingTop() - sheet.getPaddingBottom();
                sb.append(" content ").append(contentPx).append("/").append(room)
                        .append(contentPx > room ? " OVERFLOW " + (contentPx - room) : " fits");
                if (!segs.isEmpty() && docx != null && segs.get(0)[0] < docx.blocks.size()) {
                    String t = docx.blocks.get(segs.get(0)[0]).text;
                    if (t != null && t.length() > 0) {
                        sb.append(" first \"").append(t.substring(0, Math.min(28, t.length()))).append("\"");
                    }
                }
            }
        }
        return sb.toString();
    }

    /**
     * Where one page's sheet sits inside the box the page scrolls in, for the harness: left, top, width and height, so
     * an image can put the page where the phone puts it and the page's own side margins can be seen.
     */
    int[] wordSheetBoxForTest(int page) {
        if (wordSheets == null || page < 1 || page > wordSheets.size()) return null;
        LinearLayout sheet = wordSheets.get(page - 1);
        int x = 0, y = 0;
        View cur = sheet;
        while (cur != null && cur != wordScroll) {
            x += cur.getLeft();
            y += cur.getTop();
            cur = cur.getParent() instanceof View ? (View) cur.getParent() : null;
        }
        return new int[] {x, y, sheet.getWidth(), sheet.getHeight()};
    }

    /** The desk colour the pages lie on, for the harness's composed page-area image. */
    int wordDeskColourForTest() {
        return tone(PANEL_GREY);
    }

    /**
     * The widths the reading screen itself holds, for the harness: the box the page scrolls in, the box that holds
     * every page, and the page inside it. A table measured against one of these and drawn inside another is the shape
     * of a table clipped at its edge.
     */
    String wordContainerReportForTest(int page) {
        StringBuilder sb = new StringBuilder();
        sb.append("scroll ").append(wordScroll == null ? -1 : wordScroll.getWidth()).append("x")
                .append(wordScroll == null ? -1 : wordScroll.getHeight());
        sb.append(" | text ").append(wordText == null ? -1 : wordText.getWidth()).append("px");
        sb.append(" | pageWidthPx ").append(wordPageWidthPx).append(" | docW ")
                .append(wordScroll == null ? -1 : wordScroll.getDocumentWidth());
        if (wordSheets != null && page >= 1 && page <= wordSheets.size()) {
            LinearLayout sheet = wordSheets.get(page - 1);
            sb.append(" | sheet ").append(sheet.getWidth()).append("px pad l").append(sheet.getPaddingLeft())
                    .append(" r").append(sheet.getPaddingRight()).append(" | inner ")
                    .append(sheet.getWidth() - sheet.getPaddingLeft() - sheet.getPaddingRight()).append("px");
        }
        sb.append(" | zoom ").append(wordZoom).append(" pinch ").append(wordZoomPinch);
        return sb.toString();
    }

    /**
     * What one page's tables measure, for the harness: for every table row, its width and the width of each cell, and
     * the width of the page it sits in. This is the row the phone lays out, not a copy of it.
     */
    String wordTableReportForTest(int page) {
        if (wordSheets == null || page < 1 || page > wordSheets.size()) return "no page " + page;
        LinearLayout sheet = wordSheets.get(page - 1);
        StringBuilder sb = new StringBuilder();
        sb.append("sheet ").append(sheet.getWidth()).append("px measured ").append(sheet.getMeasuredWidth())
                .append("px | pad l").append(sheet.getPaddingLeft()).append(" r").append(sheet.getPaddingRight())
                .append(" | zoom ").append(wordZoom).append(" | pageWidthPx ").append(wordPageWidthPx);
        collectTableRows(sheet, sb, "");
        return sb.toString();
    }

    /** Every table row under this view, with the widths of its cells. */
    private void collectTableRows(android.view.View v, StringBuilder sb, String where) {
        if (v instanceof android.widget.HorizontalScrollView) {
            android.view.View child = ((android.widget.HorizontalScrollView) v).getChildAt(0);
            sb.append("\nTABLE ").append(where).append(" scroll ").append(v.getWidth()).append("px measured ")
                    .append(v.getMeasuredWidth()).append("px | table ").append(child == null ? -1 : child.getWidth())
                    .append("px");
            if (child instanceof android.view.ViewGroup) {
                android.view.ViewGroup t = (android.view.ViewGroup) child;
                for (int r = 0; r < t.getChildCount(); r++) {
                    android.view.View row = t.getChildAt(r);
                    int sum = 0;
                    StringBuilder cells = new StringBuilder();
                    if (row instanceof android.view.ViewGroup) {
                        android.view.ViewGroup g = (android.view.ViewGroup) row;
                        for (int c = 0; c < g.getChildCount(); c++) {
                            android.view.View cell = g.getChildAt(c);
                            int cw = cell.getWidth();
                            sum += cw;
                            String lines = "";
                            if (cell instanceof android.widget.TextView) {
                                android.text.Layout lay = ((android.widget.TextView) cell).getLayout();
                                lines = lay == null ? "?" : Integer.toString(lay.getLineCount());
                            }
                            cells.append(cw).append("x").append(cell.getHeight()).append("(").append(lines)
                                    .append("L) ");
                        }
                    }
                    sb.append("\n  row ").append(r).append(" width ").append(row.getWidth()).append("px cells ")
                            .append(cells).append("= ").append(sum).append("px");
                }
            }
            return;
        }
        if (v instanceof android.view.ViewGroup) {
            android.view.ViewGroup g = (android.view.ViewGroup) v;
            for (int i = 0; i < g.getChildCount(); i++) collectTableRows(g.getChildAt(i), sb, where + i + ".");
        }
    }

    /** What the reading screen holds: its pages, its page drawings, and the edge drawings of a given page. */
    String wordSmokeReport() {
        int edges = 0;
        for (WordPageItems.PageShape ps : wordPageShapes) if (ps.edge) edges++;
        return "pages " + wordSheets.size() + ", page drawings " + (wordPageShapes.size() - edges)
                + ", edge drawings " + edges + ", layer children " + (wordLayer == null ? -1 : wordLayer.getChildCount());
    }

    // ===== the Word page =====
    private void openWord(final Uri uri, final byte[] bytes) {
        final DocxReader.Content c;
        try {
            c = DocxReader.read(bytes);
        } catch (IOException e) {
            ui.post(() -> {
                busy = false;
                Toast.makeText(this, e.getMessage(), Toast.LENGTH_LONG).show();
                status.setText("تعذر فتح الملف");
            });
            return;
        }
        // A copy that can be edited is made when the file allows it; otherwise the file stays read only and the reason is shown.
        DocxEdit made = null;
        String reason = null;
        try {
            made = DocxEdit.open(bytes);
        } catch (IOException e) {
            reason = e.getMessage();
        }
        final DocxEdit ed = made;
        final String why = reason;
        ui.post(() -> {
            busy = false;
            saveEdit();
            if (wb != null && OpenChoice.mustAsk(wb.isDirty())) {
                Toast.makeText(this, "هناك تعديلات غير محفوظة في الملف المفتوح، احفظه أولا", Toast.LENGTH_LONG).show();
                return;
            }
            showWord(c, ed, uri, bytes.length);
            if (why != null) Toast.makeText(this, why, Toast.LENGTH_LONG).show();
        });
    }

    /**
     * Shows a Word file: editable when ed is not null (the copy changes, the file does not), otherwise read only.
     * Its text and tables take the grid's place; the sheet bars are hidden.
     */
    private void showWord(DocxReader.Content c, DocxEdit ed, Uri uri, long size) {
        // Before the file is read into the page: the scale, the place and the fault flag belong to the file that was
        // open until now, and a new file starts where a fresh launch starts.
        resetWordReading();
        wb = null;
        deck = null;
        docx = c;
        edit = ed;
        wordTarget.tap(-1, -1, -1);
        readActive = null;
        docxSize = size;
        openedUri = readFrom;
        loadedSheet = -1;
        copyName = null;
        lastCopy = null;
        history.clear();
        looks.clear();
        mode.reset();
        if (findPanel != null) findPanel.setVisibility(View.GONE);
        String shown = displayName(openedUri);
        if (ed != null) renderWordEdit(shown); else buildWordText(c, shown);
        applyMode();
        updateReplaceRow();
        updateHistoryButtons();
        recordRecent(uri, shown);
        useGridWeight();
        showScreen();
        setBarTitle(shown);
        // A deck built after the bar has laid out still needs the room at the end of its column.
        applyEndRoom();
    }

    /**
     * Shows a PowerPoint deck: one slide under another, each at the deck's own size fitted to the screen's width, in the
     * order the presentation part lists them. The screen is its own overlay, so the sheet's bars stay out of the way.
     */
    // ===== the deck =====
    private void showSlides(PptxReader.Deck d, Uri uri, String shown) {
        deck = d;
        wb = null;
        docx = null;
        ViewGroup host = (ViewGroup) screen.getParent();
        if (slideScroll == null) {
            slideScroll = new DeckPager(this);
            slideScroll.setBackgroundColor(tone(PANEL_GREY));
            slideColumn = new LinearLayout(this);
            slideColumn.setOrientation(LinearLayout.VERTICAL);
            slideScroll.addView(slideColumn, new FrameLayout.LayoutParams(FrameLayout.LayoutParams.WRAP_CONTENT,
                    FrameLayout.LayoutParams.WRAP_CONTENT));
        }
        // A pinch asks for a zoom and a double tap asks for the fit again. The pager keeps the point under the
        // fingers still and pans in both directions; the screen only says what scale the slides are drawn at.
        slideScroll.setZoomListener(new DeckPager.Listener() {
            @Override
            public void onZoom(float zoom) {
                // The pager draws the zoom itself, one canvas scale per frame; nothing is measured or laid out here.
            }

            @Override
            public void onResetZoom() {
                // Same: the pager is already back at the fit, and the slides hear about it when the gesture settles.
            }

            @Override
            public void onZoomSettled(float zoom) {
                setDeckScale(zoom);
            }
        });
        slideColumn.removeAllViews();
        int width = Math.max(240, getResources().getDisplayMetrics().widthPixels - dp(8));
        float scale = width / d.widthPt;
        // The fit to the width is where a new deck starts; a zoom is a multiple of it, and a new file starts at one.
        deckFitScale = scale;
        deckZoom = 1f;
        for (int i = 0; i < d.slides.size(); i++) {
            final int slideAt = i;
            SlideView v = new SlideView(this, d.slides.get(i), scale);
            v.setOnTouchListener((view, event) -> {
                if (event.getAction() != android.view.MotionEvent.ACTION_UP || slideAt != slideEditIndex) return false;
                SlideView target = (SlideView) view;
                int ph = target.placeholderAt(event.getX(), event.getY());
                if (ph < 0) return false;
                openSlideField(target, ph);
                return true;
            });
            LinearLayout.LayoutParams lp = new LinearLayout.LayoutParams(Math.max(1, Math.round(d.widthPt * scale)),
                    Math.max(1, Math.round(d.heightPt * scale)));
            lp.topMargin = dp(4);
            lp.bottomMargin = dp(4);
            slideColumn.addView(v, lp);
        }
        if (slidePanelWindow == null) {
            // The tools window: half the screen height, its own surface over the slides, built once here so it can
            // never attach late. Its first row is the tab strip; the tiles and rows scroll under it.
            slidePanelWindow = new LinearLayout(this);
            slidePanelWindow.setOrientation(LinearLayout.VERTICAL);
            android.graphics.drawable.GradientDrawable windowShape = new android.graphics.drawable.GradientDrawable();
            windowShape.setColor(tone(0xFFFFFFFF));
            float corner = dp(16);
            windowShape.setCornerRadii(new float[]{corner, corner, corner, corner, corner, corner, corner, corner});
            slidePanelWindow.setBackground(windowShape);
            slidePanelWindow.setVisibility(View.GONE);
            slideStripHost = new LinearLayout(this);
            slideStripHost.setOrientation(LinearLayout.VERTICAL);
            // The header: the tabs, and a close button at the left end of the same line. The button closes the window
            // through the same state the tools button uses, so the two ways out can never disagree.
            LinearLayout header = new LinearLayout(this);
            header.setOrientation(LinearLayout.HORIZONTAL);
            header.setLayoutDirection(View.LAYOUT_DIRECTION_LTR);
            header.setGravity(Gravity.CENTER_VERTICAL);
            ImageButton close = icon(R.drawable.tb_x, tone(0xFF4A4A4A), "إغلاق الأدوات");
            close.setOnClickListener(v -> {
                slidePanelOpen = false;
                refreshSlideRibbon();
            });
            header.addView(close, new LinearLayout.LayoutParams(dp(48), dp(48)));
            header.addView(slideStripHost, new LinearLayout.LayoutParams(0,
                    LinearLayout.LayoutParams.WRAP_CONTENT, 1f));
            slidePanelWindow.addView(header, new LinearLayout.LayoutParams(
                    LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT));
            slidePanelWindow.addView(ribbonDivider(), new LinearLayout.LayoutParams(
                    LinearLayout.LayoutParams.MATCH_PARENT, dp(1)));
            slidePanes = new PanelMotion(this);
            slidePanes.setBackgroundColor(tone(Color.WHITE));
            slidePanelWindow.addView(slidePanes, new LinearLayout.LayoutParams(
                    LinearLayout.LayoutParams.MATCH_PARENT, 0, 1f));
        }
        if (slideScroll.getParent() == null) {
            // The slides sit inside the screen's own column, under the top bar, not over the whole frame: laid over
            // the frame they covered the bar and a presentation had no bar at all.
            ((LinearLayout) screen).addView(slideScroll,
                    new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT, 0, 1f));
            FrameLayout.LayoutParams windowParams = new FrameLayout.LayoutParams(
                    FrameLayout.LayoutParams.MATCH_PARENT, halfScreenPx());
            windowParams.gravity = Gravity.BOTTOM;
            windowParams.bottomMargin = barInsetPx();
            host.addView(slidePanelWindow, windowParams);
        }
        refreshSlideRibbon();
        applyPanelWindowInset();
        recordRecent(uri, shown);
        showScreen();
        setBarTitle(shown);
    }

    /**
     * The presentation's tools panel: the tabs in the member's own order, and inside the open tab the tiles and the rows
     * he drew. Design only for now - every item is present and tappable, and one that is not built yet says so in a
     * single quiet line rather than doing nothing.
     */
    private View slideRibbon(int tab) {
        LinearLayout column = new LinearLayout(this);
        column.setOrientation(LinearLayout.VERTICAL);
        column.setBackgroundColor(tone(0xFFF7F7F7));
        column.addView(slideStrip(tab), new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT,
                LinearLayout.LayoutParams.WRAP_CONTENT));
        column.addView(ribbonDivider(), new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT, dp(1)));
        column.addView(slidePanelBody(tab), new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT,
                LinearLayout.LayoutParams.WRAP_CONTENT));
        return column;
    }

    /** The strip of tabs with its divider line, on its own so it can sit above the slides. */
    private View slideStrip(int tab) {
        LinearLayout column = new LinearLayout(this);
        column.setOrientation(LinearLayout.VERTICAL);
        column.setBackgroundColor(tone(0xFFF7F7F7));
        column.setLayoutDirection(View.LAYOUT_DIRECTION_RTL);
        column.setPadding(dp(10), dp(8), dp(10), dp(6));

        // The strip: his order read from the right, إدراج first at the right edge. The strip's own direction is
        // pinned to LTR and the tabs are added left to right in the reverse of his order, so where each tab lands
        // is fixed by this code and cannot be flipped by the layout direction the screen happens to resolve.
        LinearLayout strip = new LinearLayout(this);
        strip.setOrientation(LinearLayout.HORIZONTAL);
        strip.setLayoutDirection(View.LAYOUT_DIRECTION_LTR);
        strip.setGravity(Gravity.RIGHT | Gravity.CENTER_VERTICAL);
        for (int k = SlideRibbon.TABS.length - 1; k >= 0; k--) {
            final int which = k;
            boolean open = k == tab;
            TextView tabView = new TextView(this);
            tabView.setText(SlideRibbon.TABS[k]);
            tabView.setTextSize(TypedValue.COMPLEX_UNIT_SP, 14);
            tabView.setTextColor(open ? tone(0xFFE07A1F) : tone(0xFF4A4A4A));
            tabView.setGravity(Gravity.CENTER);
            tabView.setPadding(dp(8), dp(8), dp(8), dp(6));
            tabView.setTag(which);
            if (open) {
                // The open tab is marked under its own word, the way his app marks it, not by colour alone.
                final int barH = dp(2);
                final int barColour = tone(0xFFE07A1F);
                tabView.setBackground(new android.graphics.drawable.Drawable() {
                    private final android.graphics.Paint paint = new android.graphics.Paint();
                    @Override public void draw(android.graphics.Canvas canvas) {
                        android.graphics.Rect b = getBounds();
                        paint.setColor(barColour);
                        canvas.drawRect(b.left, b.bottom - barH, b.right, b.bottom, paint);
                    }
                    @Override public void setAlpha(int alpha) { }
                    @Override public void setColorFilter(android.graphics.ColorFilter filter) { }
                    @Override public int getOpacity() { return android.graphics.PixelFormat.TRANSLUCENT; }
                });
            }
            tabView.setOnClickListener(v -> {
                if (which == slideRibbonTab) return;
                int side = Integer.compare(slideRibbonTab, which); // Index zero is on the right.
                slideRibbonTab = which;
                refreshSlideRibbon(side);
            });
            LinearLayout.LayoutParams tabParams = new LinearLayout.LayoutParams(
                    LinearLayout.LayoutParams.WRAP_CONTENT, LinearLayout.LayoutParams.WRAP_CONTENT);
            tabParams.setMargins(dp(2), 0, dp(2), 0);
            strip.addView(tabView, tabParams);
        }
        column.addView(strip, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT,
                LinearLayout.LayoutParams.WRAP_CONTENT));

        return column;
    }

    /** A hairline under the strip, full width, so the close button sits on the same band as the tabs. */
    private View ribbonDivider() {
        View line = new View(this);
        line.setBackgroundColor(tone(LINE_GREY));
        return line;
    }


    /**
     * His layout page: full screen over the deck, headed التخطيط with a back chevron at the right, then his section
     * heading and a two-across grid of the layouts his picture names, each a 16:9 card with grey placeholder lines and
     * its caption underneath. Built once and only shown and hidden after that.
     */
    private void showLayoutPicker() {
        if (screen == null || !(screen.getParent() instanceof ViewGroup)) return;
        ViewGroup host = (ViewGroup) screen.getParent();
        if (layoutPickerWindow == null) {
            layoutPickerWindow = new LinearLayout(this);
            layoutPickerWindow.setOrientation(LinearLayout.VERTICAL);
            layoutPickerWindow.setLayoutDirection(View.LAYOUT_DIRECTION_RTL);
            layoutPickerWindow.setBackgroundColor(tone(0xFFFFFFFF));
            layoutPickerWindow.setVisibility(View.GONE);

            // His header reads right to left: the chevron at the right edge, his title to its left. The order is pinned
            // with gravity and not left to the resolved layout direction, so the two never swap places.
            LinearLayout header = new LinearLayout(this);
            header.setOrientation(LinearLayout.HORIZONTAL);
            header.setLayoutDirection(View.LAYOUT_DIRECTION_LTR);
            header.setGravity(Gravity.CENTER_VERTICAL | Gravity.RIGHT);
            header.setPadding(dp(6), dp(6), dp(6), dp(6));
            TextView title = new TextView(this);
            title.setText(SlideLayouts.TITLE);
            title.setTextSize(TypedValue.COMPLEX_UNIT_SP, 18);
            title.setTextColor(tone(INK_TEXT));
            LinearLayout.LayoutParams titleParams = new LinearLayout.LayoutParams(
                    LinearLayout.LayoutParams.WRAP_CONTENT, LinearLayout.LayoutParams.WRAP_CONTENT);
            titleParams.setMarginEnd(dp(2));
            header.addView(title, titleParams);
            ImageButton back = icon(R.drawable.tb_chevron_right, tone(INK_TEXT), "رجوع");
            back.setOnClickListener(v -> hideLayoutPicker());
            header.addView(back, new LinearLayout.LayoutParams(dp(48), dp(48)));
            layoutPickerWindow.addView(header, new LinearLayout.LayoutParams(
                    LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT));
            layoutPickerWindow.addView(ribbonDivider(), new LinearLayout.LayoutParams(
                    LinearLayout.LayoutParams.MATCH_PARENT, dp(1)));

            ScrollView scroll = new ScrollView(this);
            scroll.setVerticalScrollBarEnabled(false);
            scroll.setBackgroundColor(tone(0xFFFFFFFF));
            LinearLayout page = new LinearLayout(this);
            page.setOrientation(LinearLayout.VERTICAL);
            page.setLayoutDirection(View.LAYOUT_DIRECTION_LTR);
            page.setPadding(dp(14), dp(14), dp(14), dp(18));
            TextView section = new TextView(this);
            section.setText(SlideLayouts.SECTION);
            section.setTextSize(TypedValue.COMPLEX_UNIT_SP, 16);
            section.setTextColor(tone(INK_TEXT));
            section.setGravity(Gravity.CENTER_VERTICAL | Gravity.RIGHT);
            LinearLayout.LayoutParams sectionParams = new LinearLayout.LayoutParams(
                    LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT);
            sectionParams.bottomMargin = dp(12);
            page.addView(section, sectionParams);

            int pairs = (SlideLayouts.CAPTIONS.length + 1) / 2;
            for (int pair = 0; pair < pairs; pair++) {
                LinearLayout row = new LinearLayout(this);
                row.setOrientation(LinearLayout.HORIZONTAL);
                // Fixed left to right, and the pair is added in reverse, so his first layout of the pair is the right
                // one on every device, whatever direction the container resolves.
                row.setLayoutDirection(View.LAYOUT_DIRECTION_LTR);
                for (int side = 1; side >= 0; side--) {
                    int index = pair * 2 + side;
                    LinearLayout.LayoutParams cellParams = new LinearLayout.LayoutParams(0,
                            LinearLayout.LayoutParams.WRAP_CONTENT, 1f);
                    cellParams.setMarginStart(dp(side == 0 ? 10 : 0));
                    if (index >= SlideLayouts.CAPTIONS.length) {
                        row.addView(new View(this), cellParams);
                        continue;
                    }
                    LinearLayout cell = new LinearLayout(this);
                    cell.setOrientation(LinearLayout.VERTICAL);
                    cell.setGravity(Gravity.CENTER_HORIZONTAL);
                    SlideLayouts.Thumb thumb = new SlideLayouts.Thumb(this, SlideLayouts.KINDS[index],
                            tone(0xFFFFFFFF), tone(0xFFDDDDDD), tone(0xFFD8D8D8), tone(0xFFBFBFBF));
                    cell.addView(thumb, new LinearLayout.LayoutParams(
                            LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT));
                    TextView caption = new TextView(this);
                    caption.setText(SlideLayouts.CAPTIONS[index]);
                    caption.setTextSize(TypedValue.COMPLEX_UNIT_SP, 14);
                    caption.setTextColor(tone(INK_TEXT));
                    caption.setGravity(Gravity.CENTER);
                    LinearLayout.LayoutParams captionParams = new LinearLayout.LayoutParams(
                            LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT);
                    captionParams.topMargin = dp(8);
                    cell.addView(caption, captionParams);
                    final int card = index;
                    cell.setOnClickListener(v -> addSlideFromCard(card));
                    row.addView(cell, cellParams);
                }
                LinearLayout.LayoutParams rowParams = new LinearLayout.LayoutParams(
                        LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT);
                rowParams.bottomMargin = dp(14);
                page.addView(row, rowParams);
            }
            scroll.addView(page, new FrameLayout.LayoutParams(FrameLayout.LayoutParams.MATCH_PARENT,
                    FrameLayout.LayoutParams.WRAP_CONTENT));
            layoutPickerWindow.addView(scroll, new LinearLayout.LayoutParams(
                    LinearLayout.LayoutParams.MATCH_PARENT, 0, 1f));
        }
        if (layoutPickerWindow.getParent() == null) {
            host.addView(layoutPickerWindow, new FrameLayout.LayoutParams(
                    FrameLayout.LayoutParams.MATCH_PARENT, FrameLayout.LayoutParams.MATCH_PARENT));
        }
        layoutPickerWindow.setVisibility(View.VISIBLE);
        layoutPickerWindow.bringToFront();
    }

    /**
     * Adds a slide from one of his layout cards: the deck's bytes grow by one slide that points at the layout the card
     * maps to, the result is read back, and the deck is shown from it, so the screen shows exactly what a save would
     * write. If anything fails, the deck on screen is left alone and one line says so.
     */
    private void addSlideFromCard(int card) {
        if (deckBytes == null || deck == null) {
            sayQuietly("لا يوجد عرض مفتوح");
            return;
        }
        int before = deck.slides.size();
        try {
            List<PptxWriter.Layout> layouts = PptxWriter.layouts(deckBytes);
            List<PptxWriter.Choice> choices = PptxWriter.mapCards(layouts, SlideLayouts.CAPTIONS);
            if (card < 0 || card >= choices.size()) throw new java.io.IOException("no such card");
            PptxWriter.Choice choice = choices.get(card);
            byte[] grown = PptxWriter.appendSlide(deckBytes, choice.layoutPart);
            // Into the app's own storage first, as he asked: no picker, no second step. The write goes through a
            // temporary file and a move, so a failure leaves nothing half-written and the deck on screen unchanged.
            File kept = deckStoreFile(deckShown);
            PptxWriter.saveAsNewCopy(grown, kept);
            byte[] stored = readAll(android.net.Uri.fromFile(kept));
            PptxReader.Deck grownDeck = PptxReader.read(stored);
            // What is shown is what is stored: the deck is read back from the file, not from memory.
            if (grownDeck == null || grownDeck.slides.size() != before + 1) {
                throw new java.io.IOException("the stored deck did not read back");
            }
            deckBytes = stored;
            hideLayoutPicker();
            showSlides(grownDeck, deckUri, deckShown);
            if (slideScroll != null) {
                final DeckPager scroll = slideScroll;
                scroll.post(scroll::scrollToEnd);
            }
            // His edit screen for the new slide, with the stored copy as the first step the undo can come back to.
            slideEditSteps.clear();
            pushSlideEditStep(stored);
            showSlideEditScreen(before);
            status.setText("أُضيفت شريحة على تخطيط " + choice.layoutName + " وحُفظت في مساحة التطبيق · حفظ");
            status.setOnClickListener(v -> saveDeckCopy());
        } catch (Exception e) {
            // Nothing was kept, so nothing changes on screen: one line says so instead of a deck that looks saved.
            sayQuietly("تعذر حفظ الشريحة، ولم يتغير العرض");
        }
    }

    /**
     * The app's own copy of the open sheet: every edit is written there as it is made, as he asked, and حفظ نسخة stays
     * the way to export a copy somewhere else. A write that cannot finish says so in one line and changes nothing else.
     */
    private void autosaveSheet() {
        if (wb == null) return;
        final byte[] bytes;
        try {
            bytes = wb.toBytes();
        } catch (IOException e) {
            status.setText("تعذر حفظ التعديل في مساحة التطبيق");
            return;
        }
        File target = sheetStoreFile(openedUri == null ? null : displayName(openedUri));
        try {
            AppStore.save(bytes, target);
        } catch (IOException e) {
            status.setText("تعذر حفظ التعديل في مساحة التطبيق");
        }
    }

    /** The app's own copy of a deck, when it is there: the bytes his edits were saved into. */
    private File deckCopyOf(String shown) {
        if (shown == null || shown.isEmpty()) return null;
        File copy = deckStoreFile(shown);
        return copy.isFile() ? copy : null;
    }

    /** The app's own copy of a sheet, when it is there: the bytes his edits were saved into. */
    private File appCopyOf(String shown) {
        if (shown == null || shown.isEmpty()) return null;
        File copy = sheetStoreFile(shown);
        return copy.isFile() ? copy : null;
    }

    /** The time of the last save, as the line above the sheet says it. */
    private String copyTimeText(long when) {
        return new SimpleDateFormat("HH:mm", Locale.US).format(new Date(when));
    }

    /** The app's own copy of a sheet, under its own name, in the app's private storage. */
    private File sheetStoreFile(String shown) {
        File dir = AppStore.folder(getFilesDir(), "sheets");
        String name = shown == null || shown.isEmpty() ? "sheet.xlsx" : shown;
        if (!name.toLowerCase(Locale.US).endsWith(".xlsx")) name = name + ".xlsx";
        return new File(dir, ShareFile.isSafeName(name) ? name : ShareFile.shareName(name));
    }

    /** Opens a sheet for the harness: the same path opening a file from the recent list takes. */
    /** True when the sheet grid is drawing in the dark look, for the harness. */
    boolean gridDarkForTest() {
        return grid != null && grid.isDarkForTest();
    }

    /** Picks a sheet and puts a row at the top of the grid, for the harness. */
    void showSheetRowForTest(int sheet, int row) {
        showSheetCellForTest(sheet, row, 0);
    }

    /** Picks a sheet and puts a cell at the top left of the grid, for the harness. */
    void showSheetCellForTest(int sheet, int row, int col) {
        if (wb == null) return;
        selectSheet(sheet);
        grid.scrollToRowForTest(row);
        grid.scrollToColForTest(col);
    }

    void openSheetForTest(byte[] bytes) {
        try {
            Workbook w = Workbook.load(bytes);
            openedUri = null;
            showWorkbook(w, null);
        } catch (IOException e) {
            status.setText("تعذر فتح الورقة");
        }
    }

    /** The deck that is on the screen right now, for the harness: what he is looking at, not what is stored. */
    PptxReader.Deck shownDeckForTest() {
        return deck;
    }

    /** Asks the app to save, for the harness: the same call his pill makes. */
    void saveDeckForTest() {
        saveDeckNow();
    }

    /** Opens a deck the way a tap in the recent list does, for the harness. */
    void openRecentForTest(String address) {
        load(Uri.parse(address), true);
    }

    /** Opens a sheet by its address, for the harness: the same path the picker and the recent list take. */
    void openUriForTest(String address) {
        load(Uri.parse(address), false);
    }

    /** The line at the top of the screen, for the harness: what the app says about the file it opened. */
    String statusTextForTest() {
        return status == null || status.getText() == null ? "" : status.getText().toString();
    }

    /** Puts the open sheet into edit mode, for the harness: the same state the edit button sets. */
    void startEditForTest() {
        mode.startEdit();
        applyMode();
    }

    /** Marks a range for the harness: the same state the Home tab's "حدّد البداية" then a cell tap leaves. */
    void markRangeForTest(int r1, int c1, int r2, int c2) {
        rangeR = r1;
        rangeC = c1;
        onSelectionChanged(r2, c2);
    }

    /** Types a value into a cell, for the harness: the same path a tap on a cell and a commit takes. */
    void typeValueForTest(int row, int col, String text) {
        if (wb == null) return;
        onSelectionChanged(row, col);
        valueBox.setText(text);
        commitValue();
    }

    /** Where the app keeps its copy of the open sheet, for the harness. */
    File sheetStoreFileForTest() {
        return sheetStoreFile(openedUri == null ? null : displayName(openedUri));
    }


    /** Opens the field on one placeholder: the box is marked, and the field starts from the words it already has. */
    private void openSlideField(SlideView view, int placeholderIndex) {
        slideEditPh = placeholderIndex;
        view.setSelectedPlaceholder(placeholderIndex);
        if (slideEditBar == null) buildSlideEditBar();
        slideTextField.setText(view.placeholderText(placeholderIndex));
        slideEditBar.setVisibility(View.VISIBLE);
        // The edit surface is drawn over the screen, so the field that takes the words has to come up over it.
        slideEditBar.bringToFront();
        slideTextField.requestFocus();
        InputMethodManager imm = (InputMethodManager) getSystemService(INPUT_METHOD_SERVICE);
        if (imm != null) imm.showSoftInput(slideTextField, InputMethodManager.SHOW_IMPLICIT);
    }

    /** The bar that takes the words: one field and a done mark, over the deck, above the floating bar. */
    private void buildSlideEditBar() {
        slideEditBar = new LinearLayout(this);
        slideEditBar.setOrientation(LinearLayout.HORIZONTAL);
        slideEditBar.setLayoutDirection(View.LAYOUT_DIRECTION_RTL);
        slideEditBar.setGravity(Gravity.CENTER_VERTICAL);
        slideEditBar.setBackgroundColor(tone(0xFFFFFFFF));
        slideEditBar.setPadding(dp(8), dp(6), dp(8), dp(6));
        slideEditBar.setVisibility(View.GONE);
        slideTextField = new EditText(this);
        // Several lines: the enter key starts a new paragraph in the box, and the check mark (or tapping away)
        // stores the whole thing. One line per paragraph is what the slide then holds.
        slideTextField.setSingleLine(false);
        slideTextField.setInputType(android.text.InputType.TYPE_CLASS_TEXT
                | android.text.InputType.TYPE_TEXT_FLAG_MULTI_LINE);
        slideTextField.setGravity(Gravity.TOP | Gravity.START);
        slideTextField.setMinLines(2);
        slideTextField.setMaxLines(5);
        slideTextField.setTextSize(TypedValue.COMPLEX_UNIT_SP, 16);
        slideTextField.setTextColor(tone(INK_TEXT));
        slideTextField.setHint("اكتب النص هنا، واضغط Enter لسطر جديد");
        slideTextField.setImeOptions(android.view.inputmethod.EditorInfo.IME_FLAG_NO_ENTER_ACTION
                | android.view.inputmethod.EditorInfo.IME_ACTION_NONE);
        slideTextField.setOnEditorActionListener((v, actionId, event) -> {
            if (actionId == android.view.inputmethod.EditorInfo.IME_ACTION_DONE) {
                commitSlideText();
                return true;
            }
            return false;
        });
        slideTextField.setOnFocusChangeListener((v, hasFocus) -> {
            if (!hasFocus) commitSlideText();
        });
        slideEditBar.addView(slideTextField, new LinearLayout.LayoutParams(0,
                LinearLayout.LayoutParams.WRAP_CONTENT, 1f));
        ImageButton done = icon(R.drawable.tb_check, tone(INK_TEXT), "تم");
        done.setOnClickListener(v -> commitSlideText());
        slideEditBar.addView(done, new LinearLayout.LayoutParams(dp(48), dp(48)));
        if (screen != null && screen.getParent() instanceof ViewGroup) {
            ViewGroup host = (ViewGroup) screen.getParent();
            FrameLayout.LayoutParams lp = new FrameLayout.LayoutParams(
                    FrameLayout.LayoutParams.MATCH_PARENT, FrameLayout.LayoutParams.WRAP_CONTENT);
            lp.gravity = Gravity.BOTTOM;
            lp.bottomMargin = barInsetPx();
            host.addView(slideEditBar, lp);
        }
    }

    /**
     * Writes what is in the field into the placeholder, saves the deck into the app's own storage, reads it back and
     * shows it. Called on done, on tapping away, on back and on pause, so a sentence is not lost when the screen closes.
     */
    private void commitSlideText() {
        if (slideEditIndex < 0 || deckBytes == null) return;
        if (slideEditPh < 0 || slideTextField == null) {
            // Nothing is open to type into: say so instead of swallowing the tap.
            sayQuietly("انقر مرتين على مكان في الشريحة، ثم اكتب");
            return;
        }
        if (slideEditBar != null) slideEditBar.setVisibility(View.GONE);
        final String text = slideTextField.getText().toString();
        final int index = slideEditIndex;
        final int placeholder = slideEditPh;
        final byte[] bytes = deckBytes;
        slideEditPh = -1;
        writeDeck(() -> new Object[]{PptxWriter.setSlideText(bytes, index, placeholder, text), index,
                "حُفظ النص في مساحة التطبيق"}, "تعذر حفظ النص، ولم يتغير شيء");
    }

    /**
     * Writes a deck into the app's own copy on a background thread, reads it back from the file and shows it.
     * Everything that touches the disk happens off the UI thread: a flush on the UI thread is what makes a save
     * look like a frozen app. The work hands back the bytes to store, the slide to come back to, and the line to say.
     */
    private void writeDeck(final DeckWrite write, final String failLine) {
        if (deckBytes == null || deck == null) return;
        if (showingOriginal) {
            sayQuietly("هذا هو الملف الأصلي، ولا يُعدَّل. افتح نسخة التطبيق لتعدّل");
            return;
        }
        final int slides = deck.slides.size();
        savingDeck = true;
        if (slideSavePill != null) {
            slideSavePill.setEnabled(false);
            slideSavePill.setText("جارٍ الحفظ");
        }
        new Thread(() -> {
            String fail = null;
            byte[] stored = null;
            int index = -1;
            String line = "";
            try {
                Object[] out = write.make();
                byte[] next = (byte[]) out[0];
                index = (Integer) out[1];
                line = (String) out[2];
                File kept = deckStoreFile(deckShown);
                PptxWriter.saveAsNewCopy(next, kept);
                stored = readAll(android.net.Uri.fromFile(kept));
                if (stored == null || stored.length == 0) fail = "empty";
            } catch (Exception e) {
                fail = String.valueOf(e);
            }
            final String problem = fail;
            final byte[] back = stored;
            final int backIndex = index;
            final String doneLine = line;
            ui.post(() -> {
                savingDeck = false;
                if (slideSavePill != null) {
                    slideSavePill.setEnabled(true);
                    slideSavePill.setText("حفظ");
                }
                if (problem != null || back == null) {
                    sayQuietly(failLine);
                    return;
                }
                PptxReader.Deck read = PptxReader.read(back);
                if (read == null || read.slides.size() != slides) {
                    sayQuietly(failLine);
                    return;
                }
                deckBytes = back;
                pushSlideEditStep(back);
                showSlides(read, deckUri, deckShown);
                if (backIndex >= 0 && backIndex < read.slides.size()) {
                    slideEditIndex = backIndex;
                    showSlideEditScreen(backIndex);
                }
                sayQuietly(doneLine);
                // The line at the top belongs to the deck screen, which his edit surface covers: the same words are
                // shown where he can see them, or a save looks like nothing happened.
                if (slideEditScreen != null && slideEditScreen.getVisibility() == View.VISIBLE) {
                    Toast.makeText(this, doneLine, Toast.LENGTH_SHORT).show();
                }
            });
        }).start();
    }

    /** One piece of work that produces the bytes to store, the slide to come back to, and the line to say. */
    private interface DeckWrite {
        Object[] make() throws Exception;
    }

    /** The picture's own width and height in pixels, or {1,1} when the bytes do not say. */
    private static int[] pictureSize(byte[] image) {
        android.graphics.BitmapFactory.Options options = new android.graphics.BitmapFactory.Options();
        options.inJustDecodeBounds = true;
        android.graphics.BitmapFactory.decodeByteArray(image, 0, image.length, options);
        int w = options.outWidth > 0 ? options.outWidth : 1;
        int h = options.outHeight > 0 ? options.outHeight : 1;
        return new int[]{w, h};
    }

    /**
     * The box a free picture gets, in EMU: his image's own shape kept, most of the slide's width, in the middle.
     * A picture that would be taller than the slide is brought down by its height instead.
     */
    private long[] freePictureBox(byte[] image) {
        int[] size = pictureSize(image);
        float slideW = deck == null ? 960f : deck.widthPt;
        float slideH = deck == null ? 540f : deck.heightPt;
        float share = 0.7f;
        float w = slideW * share;
        float h = w * size[1] / (float) size[0];
        if (h > slideH * share) {
            h = slideH * share;
            w = h * size[0] / (float) size[1];
        }
        long cx = Math.round(w * 12700f), cy = Math.round(h * 12700f);
        long x = Math.round(((slideW - w) / 2f) * 12700f), y = Math.round(((slideH - h) / 2f) * 12700f);
        return new long[]{x, y, cx, cy};
    }

    /**
     * The picture box on the slide being edited, or null when it has none. The box itself is what the writer is given:
     * two shapes can carry the same placeholder number on his slides, and only the box says which one he meant.
     */
    private PptxReader.Box slidePictureBox() {
        if (deck == null || slideEditIndex < 0 || slideEditIndex >= deck.slides.size()) return null;
        for (PptxReader.Box box : deck.slides.get(slideEditIndex).boxes) {
            if ("pic".equals(box.phType)) return box;
        }
        return null;
    }

    /** Opens the system picker for the picture box on the slide being edited, or for the slide itself. */
    private void pickSlidePicture(PptxReader.Box box) {
        if (deckBytes == null || slideEditIndex < 0) return;
        slideEditPictureBox = box;
        slideEditPh = box == null ? -1 : box.phIdx;
        Intent i = new Intent(Intent.ACTION_OPEN_DOCUMENT);
        i.addCategory(Intent.CATEGORY_OPENABLE);
        i.setType("image/*");
        i.putExtra(Intent.EXTRA_MIME_TYPES, new String[]{"image/png", "image/jpeg"});
        startActivityForResult(i, REQ_SLIDE_PICTURE);
    }

    /** Reads the picked picture on a background thread, then puts it into the placeholder. */
    private void slidePictureChosen(final Uri picked) {
        new Thread(() -> {
            byte[] img = null;
            String err = null;
            String ext = "png";
            try {
                img = readUpTo(picked, DocxEdit.MAX_PICTURE_BYTES);
                if (img == null) err = DocxEdit.MSG_PICTURE_BIG;
                String type = getContentResolver().getType(picked);
                if (type != null && type.toLowerCase(Locale.US).contains("jpeg")) ext = "jpg";
            } catch (IOException | RuntimeException e) {
                err = DocxEdit.MSG_PICTURE_BROKEN;
            }
            final byte[] data = img;
            final String fail = err;
            final String kind = ext;
            ui.post(() -> {
                if (fail != null) {
                    sayQuietly(fail);
                    return;
                }
                commitSlidePicture(data, kind);
            });
        }).start();
    }

    /**
     * Puts the picture into the open placeholder, saves the deck in the app's own storage, reads it back and shows it.
     * The same route the typed words take, so the picture is in the deck he opens next time.
     */
    private void commitSlidePicture(byte[] image, String ext) {
        if (slideEditIndex < 0 || deckBytes == null) return;
        final int index = slideEditIndex;
        final PptxReader.Box target = slideEditPictureBox;
        final byte[] bytes = deckBytes;
        slideEditPh = -1;
        slideEditPictureBox = null;
        writeDeck(() -> {
            long[] free = freePictureBox(image);
            byte[] next = target != null
                    ? PptxWriter.setSlidePictureAt(bytes, index, target.phIdx, target.xPt, target.yPt,
                            target.wPt, target.hPt, image, ext)
                    : PptxWriter.addSlidePicture(bytes, index, image, ext, free[0], free[1], free[2], free[3]);
            return new Object[]{next, index, "وُضعت الصورة في الشريحة"};
        }, "تعذر وضع الصورة، ولم يتغير شيء");
    }

    /** Opens the field on a placeholder with these words in it, for the harness: what a finger leaves behind. */
    void openSlideFieldForTest(int placeholderIndex, String text) {
        if (deck == null || slideEditIndex < 0 || slideEditCanvas == null) return;
        openSlideField(slideEditCanvas, placeholderIndex);
        slideTextField.setText(text);
        slideTextField.setSelection(text.length());
    }

    /** Puts a picture into a placeholder, for the harness: the same path the picker takes. */
    void putSlidePictureForTest(int placeholderIndex, byte[] image, String ext) {
        if (deck == null || slideEditIndex < 0) return;
        slideEditPh = placeholderIndex;
        slideEditPictureBox = placeholderIndex >= 0 ? boxAtPlaceholder(placeholderIndex) : null;
        commitSlidePicture(image, ext);
    }

    /** The middle of the selected object in the slide view's pixels, or null. */
    private float[] selectedBoxCentrePx() {
        if (deck == null || slideEditIndex < 0 || slideEditCanvas == null) return null;
        int which = slideEditCanvas.selectedBoxForTest();
        if (which < 0 || which >= deck.slides.get(slideEditIndex).boxes.size()) return null;
        PptxReader.Box box = deck.slides.get(slideEditIndex).boxes.get(which);
        float scale = slideEditCanvas.getWidth() / deck.widthPt;
        return new float[]{(box.xPt + box.wPt / 2f) * scale, (box.yPt + box.hPt / 2f) * scale};
    }

    /** Writes the turn he just made with the grip: the angle goes into the deck, and the file follows. */
    private void commitSlideRotate() {
        if (deck == null || slideEditIndex < 0 || slideEditCanvas == null) return;
        int which = slideEditCanvas.selectedBoxForTest();
        float angle = slideEditCanvas.rotatePreview();
        slideEditCanvas.clearRotatePreview();
        if (which < 0 || which >= deck.slides.get(slideEditIndex).boxes.size()) return;
        if (Math.abs(angle) < 0.5f) return;
        final PptxReader.Box box = deck.slides.get(slideEditIndex).boxes.get(which);
        final int index = slideEditIndex;
        final byte[] bytes = deckBytes;
        writeDeck(() -> new Object[]{
                PptxWriter.rotateSlideShape(bytes, index, box.xPt, box.yPt, box.wPt, box.hPt, angle),
                index, "دُوّر الكائن وحُفظ"}, "تعذر تدوير الكائن");
    }

    /** Writes the corner drag he just finished: the new box goes into the deck, and the file follows. */
    private void commitSlideResize() {
        if (deck == null || slideEditIndex < 0 || slideEditCanvas == null) return;
        int which = slideEditCanvas.selectedBoxForTest();
        float[] to = slideEditCanvas.resizePreview();
        slideEditCanvas.clearResizePreview();
        if (which < 0 || to == null || which >= deck.slides.get(slideEditIndex).boxes.size()) return;
        final PptxReader.Box box = deck.slides.get(slideEditIndex).boxes.get(which);
        if (Math.abs(to[0] - box.xPt) < 0.5f && Math.abs(to[1] - box.yPt) < 0.5f
                && Math.abs(to[2] - box.wPt) < 0.5f && Math.abs(to[3] - box.hPt) < 0.5f) return;
        final int index = slideEditIndex;
        final byte[] bytes = deckBytes;
        writeDeck(() -> new Object[]{
                PptxWriter.resizeSlideShapeTo(bytes, index, box.xPt, box.yPt, box.wPt, box.hPt,
                        to[0], to[1], to[2], to[3]),
                index, "غُيّر حجم الكائن وحُفظ"}, "تعذر تغيير حجم الكائن");
    }

    /** Writes the drag he just finished: the object's new place goes into the deck, and the file follows. */
    private void commitSlideDrag() {
        if (deck == null || slideEditIndex < 0 || slideEditCanvas == null) return;
        int which = slideEditCanvas.selectedBoxForTest();
        float dx = slideEditCanvas.dragDx(), dy = slideEditCanvas.dragDy();
        slideEditCanvas.clearDragOffset();
        if (which < 0 || which >= deck.slides.get(slideEditIndex).boxes.size()) return;
        if (dx == 0f && dy == 0f) return;
        final PptxReader.Box box = deck.slides.get(slideEditIndex).boxes.get(which);
        final int index = slideEditIndex;
        final byte[] bytes = deckBytes;
        final float toX = box.xPt + dx, toY = box.yPt + dy;
        writeDeck(() -> new Object[]{
                PptxWriter.moveSlideShape(bytes, index, box.xPt, box.yPt, box.wPt, box.hPt, toX, toY),
                index, "حُرّك الكائن وحُفظ"}, "تعذر تحريك الكائن");
    }

    /** What his حفظ pill does: the words first when a box is open, otherwise the deck as it stands. */
    private void saveDeckNow() {
        if (deckBytes == null || deck == null) {
            sayQuietly("لا يوجد عرض مفتوح");
            return;
        }
        if (slideEditPh >= 0 && slideEditBar != null && slideEditBar.getVisibility() == View.VISIBLE) {
            commitSlideText();
            return;
        }
        final byte[] bytes = deckBytes;
        final int index = slideEditIndex;
        writeDeck(() -> new Object[]{bytes, index,
                "حُفظت نسخة التطبيق " + copyTimeText(System.currentTimeMillis())},
                "تعذر الحفظ، ولم يتغير شيء");
    }

    /** Types into the open placeholder, for the harness: the same path the field's done takes. */
    void typeSlideTextForTest(int placeholderIndex, String text) {
        if (deck == null || slideEditIndex < 0) return;
        if (slideEditBar == null) buildSlideEditBar();
        slideEditPh = placeholderIndex;
        slideTextField.setText(text);
        commitSlideText();
    }

    /** The slide he is editing, for the harness: the view a finger actually lands on. */
    com.hyv.excelviewer.pptx.SlideView slideEditCanvasForTest() {
        return slideEditCanvas;
    }

    /** The box on the slide being edited that carries this placeholder number, or null. */
    private PptxReader.Box boxAtPlaceholder(int placeholderIndex) {
        if (deck == null || slideEditIndex < 0 || slideEditIndex >= deck.slides.size()) return null;
        for (PptxReader.Box box : deck.slides.get(slideEditIndex).boxes) {
            if (box.phIdx == placeholderIndex && "pic".equals(box.phType)) return box;
        }
        return null;
    }

    /** The first placeholder on the edited slide that takes words, for the harness's touches. */
    int slideEditTextPlaceholderForTest() {
        if (deck == null || slideEditIndex < 0) return -1;
        for (PptxReader.Box box : deck.slides.get(slideEditIndex).boxes) {
            if (box.phIdx >= 0 && !"pic".equals(box.phType)) return box.phIdx;
        }
        return -1;
    }

    /** Whether the field that takes the words is on screen, and what it holds. */
    boolean slideFieldOpenForTest() {
        return slideEditBar != null && slideEditBar.getVisibility() == View.VISIBLE;
    }

    String slideFieldTextForTest() {
        return slideTextField == null ? "" : slideTextField.getText().toString();
    }

    /** The middle of a placeholder in the edited slide's own pixels, for the harness's touches. */
    float[] slideEditPlaceholderCentreForTest(int placeholderIndex) {
        if (deck == null || slideEditIndex < 0 || slideEditCanvas == null) return null;
        float scale = slideEditCanvas.getWidth() / deck.widthPt;
        for (PptxReader.Box box : deck.slides.get(slideEditIndex).boxes) {
            if (box.phIdx != placeholderIndex) continue;
            return new float[]{(box.xPt + box.wPt / 2f) * scale, (box.yPt + box.hPt / 2f) * scale};
        }
        return null;
    }

    /** Which slide is being edited, for the harness. */
    int slideEditIndexForTest() {
        return slideEditIndex;
    }

    /** The app's own copy of the open deck, under its own name, in the app's private storage. */
    private File deckStoreFile(String shown) {
        File dir = new File(getFilesDir(), "decks");
        //noinspection ResultOfMethodCallIgnored
        dir.mkdirs();
        String name = shown == null || shown.isEmpty() ? "deck.pptx" : shown;
        if (!name.toLowerCase(Locale.US).endsWith(".pptx")) name = name + ".pptx";
        return new File(dir, ShareFile.isSafeName(name) ? name : ShareFile.shareName(name));
    }

    /** Where the app keeps its copy of the open deck, for the harness. */
    File deckStoreFileForTest() {
        return deckStoreFile(deckShown);
    }

    /**
     * Saves the deck as a new copy in a place the member picks. The original is never written: the picker refuses it,
     * and the copy's bytes are the deck on screen. A save that cannot finish says so and claims nothing.
     */
    private void saveDeckCopy() {
        if (deckBytes == null) return;
        pendingSave = deckBytes;
        Intent i = new Intent(Intent.ACTION_CREATE_DOCUMENT);
        lastSaveIntent = i;
        i.addCategory(Intent.CATEGORY_OPENABLE);
        i.setType(PPTX_MIME);
        String base = deckShown == null ? "deck" : deckShown;
        int dot = base.lastIndexOf('.');
        if (dot > 0) base = base.substring(0, dot);
        String today = new SimpleDateFormat("yyyy-MM-dd", Locale.US).format(new Date());
        i.putExtra(Intent.EXTRA_TITLE, base + "-" + today + ".pptx");
        startActivityForResult(i, REQ_SAVE);
    }

    /** Whether the deck screen is offering a save, for the harness: the line is there and it does something. */
    boolean deckSaveOfferedForTest() {
        CharSequence text = status.getText();
        return text != null && text.toString().contains("· حفظ");
    }

    /** The save the offer would open, for the harness: its type and the name it proposes. */
    Intent deckSaveIntentForTest() {
        saveDeckCopy();
        return lastSaveIntent;
    }

    /** The last slide of the open deck, drawn by the app's own renderer, for the harness. */
    android.graphics.Bitmap lastSlideBitmapForTest(int widthPx) {
        if (slideColumn == null) return null;
        return slideBitmapForTest(slideColumn.getChildCount() - 1, widthPx);
    }

    /** One slide of the open deck, by its place in the deck, drawn by the app's own renderer, for the harness. */
    android.graphics.Bitmap slideBitmapForTest(int index, int widthPx) {
        if (slideColumn == null || index < 0 || index >= slideColumn.getChildCount()) return null;
        View last = slideColumn.getChildAt(index);
        int width = Math.max(240, widthPx);
        // A slide's height comes from the deck's own size, held in its layout parameters, not from measuring it.
        int height = last.getLayoutParams() != null && last.getLayoutParams().height > 0
                ? last.getLayoutParams().height : Math.round(width * 9f / 16f);
        last.measure(View.MeasureSpec.makeMeasureSpec(width, View.MeasureSpec.EXACTLY),
                View.MeasureSpec.makeMeasureSpec(height, View.MeasureSpec.EXACTLY));
        last.layout(0, 0, last.getMeasuredWidth(), last.getMeasuredHeight());
        android.graphics.Bitmap bmp = android.graphics.Bitmap.createBitmap(
                Math.max(1, last.getMeasuredWidth()), Math.max(1, last.getMeasuredHeight()),
                android.graphics.Bitmap.Config.ARGB_8888);
        last.draw(new android.graphics.Canvas(bmp));
        return bmp;
    }

    /** Adds a slide from a layout card, for the harness: the same path a tap takes. */
    void addSlideFromCardForTest(int card) {
        addSlideFromCard(card);
    }

    /** Adds a slide from a named layout part, for the harness: the same path his card takes. */
    void addSlideFromLayoutForTest(String layoutPart) {
        if (deckBytes == null || deck == null) return;
        int before = deck.slides.size();
        try {
            byte[] grown = PptxWriter.appendSlide(deckBytes, layoutPart);
            File kept = deckStoreFile(deckShown);
            PptxWriter.saveAsNewCopy(grown, kept);
            byte[] stored = readAll(android.net.Uri.fromFile(kept));
            PptxReader.Deck grownDeck = PptxReader.read(stored);
            if (grownDeck == null || grownDeck.slides.size() != before + 1) return;
            deckBytes = stored;
            showSlides(grownDeck, deckUri, deckShown);
            slideEditSteps.clear();
            pushSlideEditStep(stored);
            showSlideEditScreen(before);
        } catch (Exception e) {
            sayQuietly("تعذرت إضافة الشريحة");
        }
    }

    /** The picture placeholder on the slide being edited, for the harness: what the صورة tile looks for. */
    int slidePicturePlaceholderForTest() {
        PptxReader.Box box = slidePictureBox();
        return box == null ? -1 : box.phIdx;
    }

    /** What the app has stored for the open deck, for the harness: the file the picture was written into. */
    byte[] storedDeckForTest() throws java.io.IOException {
        return readAll(android.net.Uri.fromFile(deckStoreFile(deckShown)));
    }

    /** The layout each of his cards would use on the open deck, for the harness: the same mapping the tap uses. */
    String layoutMapForTest() {
        if (deckBytes == null) return "no deck";
        try {
            List<PptxWriter.Choice> choices = PptxWriter.mapCards(PptxWriter.layouts(deckBytes),
                    SlideLayouts.CAPTIONS);
            StringBuilder sb = new StringBuilder();
            for (PptxWriter.Choice c : choices) {
                if (sb.length() > 0) sb.append('\n');
                sb.append(c.cardName).append(" -> ").append(c.layoutName)
                        .append(c.exact ? "" : " (" + c.shortfall + ")");
            }
            return sb.toString();
        } catch (Exception e) {
            return "mapping failed: " + e;
        }
    }

    /** Closes his layout page and leaves the deck exactly as it was, tools window included. */
    private void hideLayoutPicker() {
        if (layoutPickerWindow != null) layoutPickerWindow.setVisibility(View.GONE);
    }

    private boolean layoutPickerShowing() {
        return layoutPickerWindow != null && layoutPickerWindow.getVisibility() == View.VISIBLE;
    }

    /** One tab's body under the strip: its four tiles and its rows, or the line of a tab not drawn yet. */
    private View slidePanelBody(int tab) {
        LinearLayout column = new LinearLayout(this);
        column.setOrientation(LinearLayout.VERTICAL);
        column.setBackgroundColor(tone(0xFFF7F7F7));
        column.setLayoutDirection(View.LAYOUT_DIRECTION_RTL);
        column.setPadding(dp(10), dp(8), dp(10), dp(10));

        List<SlideRibbon.Item> items = SlideRibbon.items(tab);
        for (SlideRibbon.Item item : items) {
            if (item.kind == SlideRibbon.Kind.GRID || item.kind == SlideRibbon.Kind.HEADING) {
                return transitionsBody(items);
            }
        }
        String tabNote = SlideRibbon.tabNote(tab);
        if (tabNote != null) {
            TextView note = new TextView(this);
            note.setText(tabNote);
            note.setTextSize(TypedValue.COMPLEX_UNIT_SP, 14);
            note.setTextColor(tone(0xFF7A7A7A));
            note.setGravity(Gravity.CENTER);
            note.setPadding(0, dp(18), 0, dp(18));
            column.addView(note);
            return column;
        }

        // The tiles: the first four items, across one row, each a rounded card with its icon over its words.
        LinearLayout tiles = new LinearLayout(this);
        tiles.setOrientation(LinearLayout.HORIZONTAL);
        tiles.setLayoutDirection(View.LAYOUT_DIRECTION_RTL);
        List<SlideRibbon.Item> tileItems = new ArrayList<>();
        List<SlideRibbon.Item> rowItems = new ArrayList<>();
        for (SlideRibbon.Item item : items) {
            if (item.kind == SlideRibbon.Kind.TILE) tileItems.add(item); else rowItems.add(item);
        }
        for (SlideRibbon.Item item : tileItems) {
            LinearLayout card = new LinearLayout(this);
            card.setOrientation(LinearLayout.VERTICAL);
            card.setGravity(Gravity.CENTER);
            android.graphics.drawable.GradientDrawable shape = new android.graphics.drawable.GradientDrawable();
            shape.setColor(tone(0xFFFFFFFF));
            shape.setCornerRadius(dp(TOOL_CARD_RADIUS_DP));
            card.setBackground(shape);
            card.setPadding(dp(6), dp(12), dp(6), dp(10));
            ImageView icon = new ImageView(this);
            icon.setImageDrawable(glyph(item.icon, tone(PANEL_INK)));
            card.addView(icon, new LinearLayout.LayoutParams(dp(28), dp(28)));
            TextView label = new TextView(this);
            label.setText(item.label);
            label.setTextSize(TypedValue.COMPLEX_UNIT_SP, 13);
            label.setTextColor(tone(INK_TEXT));
            label.setGravity(Gravity.CENTER);
            LinearLayout.LayoutParams tileLabel = new LinearLayout.LayoutParams(
                    LinearLayout.LayoutParams.WRAP_CONTENT, LinearLayout.LayoutParams.WRAP_CONTENT);
            tileLabel.topMargin = dp(6);
            card.addView(label, tileLabel);
            card.setOnClickListener(v -> {
                if (item.doit == SlideRibbon.Do.NEW_SLIDE) showLayoutPicker();
                else sayQuietly(item.note);
            });
            LinearLayout.LayoutParams lp = new LinearLayout.LayoutParams(0, LinearLayout.LayoutParams.WRAP_CONTENT, 1f);
            lp.setMarginEnd(dp(8));
            tiles.addView(card, lp);
        }
        if (!tileItems.isEmpty()) {
            LinearLayout.LayoutParams tl = new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT,
                    LinearLayout.LayoutParams.WRAP_CONTENT);
            tl.bottomMargin = dp(10);
            column.addView(tiles, tl);
        }

        // The rows: one rounded card per group, each row with its icon at the trailing edge and a chevron after it.
        LinearLayout card = null;
        int openGroup = Integer.MIN_VALUE;
        if (!rowItems.isEmpty()) {
            for (int i = 0; i < rowItems.size(); i++) {
                SlideRibbon.Item item = rowItems.get(i);
                if (card == null || item.group != openGroup) {
                    openGroup = item.group;
                    card = new LinearLayout(this);
                    card.setOrientation(LinearLayout.VERTICAL);
                    card.setLayoutDirection(View.LAYOUT_DIRECTION_RTL);
                    android.graphics.drawable.GradientDrawable shape = new android.graphics.drawable.GradientDrawable();
                    shape.setColor(tone(0xFFFFFFFF));
                    shape.setCornerRadius(dp(TOOL_CARD_RADIUS_DP));
                    card.setBackground(shape);
                    LinearLayout.LayoutParams cardParams = new LinearLayout.LayoutParams(
                            LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT);
                    cardParams.bottomMargin = dp(10);
                    column.addView(card, cardParams);
                }
                android.widget.RelativeLayout row = new android.widget.RelativeLayout(this);
                row.setPadding(dp(14), dp(12), dp(14), dp(12));
                ImageView icon = new ImageView(this);
                icon.setId(View.generateViewId());
                icon.setImageDrawable(glyph(item.icon, tone(PANEL_INK)));
                android.widget.RelativeLayout.LayoutParams iconParams =
                        new android.widget.RelativeLayout.LayoutParams(dp(24), dp(24));
                iconParams.addRule(android.widget.RelativeLayout.ALIGN_PARENT_RIGHT);
                iconParams.addRule(android.widget.RelativeLayout.CENTER_VERTICAL);
                row.addView(icon, iconParams);
                TextView label = new TextView(this);
                label.setText(item.label);
                label.setTextSize(TypedValue.COMPLEX_UNIT_SP, 16);
                label.setTextColor(tone(INK_TEXT));
                label.setId(View.generateViewId());
                android.widget.RelativeLayout.LayoutParams labelParams =
                        new android.widget.RelativeLayout.LayoutParams(
                                item.sub != null ? android.widget.RelativeLayout.LayoutParams.WRAP_CONTENT
                                        : android.widget.RelativeLayout.LayoutParams.MATCH_PARENT,
                                android.widget.RelativeLayout.LayoutParams.WRAP_CONTENT);
                labelParams.addRule(android.widget.RelativeLayout.LEFT_OF, icon.getId());
                labelParams.addRule(android.widget.RelativeLayout.CENTER_VERTICAL);
                labelParams.setMargins(0, 0, dp(14), 0);
                row.addView(label, labelParams);
                if (item.sub != null) {
                    // The grey value sits to the left of the label, the way his picture shows the slide size.
                    TextView sub = new TextView(this);
                    sub.setText(item.sub);
                    sub.setTextSize(TypedValue.COMPLEX_UNIT_SP, 14);
                    sub.setTextColor(tone(0xFF9A9A9A));
                    android.widget.RelativeLayout.LayoutParams subParams =
                            new android.widget.RelativeLayout.LayoutParams(
                                    android.widget.RelativeLayout.LayoutParams.WRAP_CONTENT,
                                    android.widget.RelativeLayout.LayoutParams.WRAP_CONTENT);
                    subParams.addRule(android.widget.RelativeLayout.LEFT_OF, label.getId());
                    subParams.addRule(android.widget.RelativeLayout.CENTER_VERTICAL);
                    row.addView(sub, subParams);
                }
                if (item.kind == SlideRibbon.Kind.SWITCH) {
                    // A switch row keeps the switch where the chevron sits, and stays a switch, as he drew it.
                    android.widget.Switch sw = new android.widget.Switch(this);
                    sw.setChecked(false);
                    sw.setClickable(false);
                    sw.setFocusable(false);
                    android.widget.RelativeLayout.LayoutParams swParams =
                            new android.widget.RelativeLayout.LayoutParams(
                                    android.widget.RelativeLayout.LayoutParams.WRAP_CONTENT,
                                    android.widget.RelativeLayout.LayoutParams.WRAP_CONTENT);
                    swParams.addRule(android.widget.RelativeLayout.ALIGN_PARENT_LEFT);
                    swParams.addRule(android.widget.RelativeLayout.CENTER_VERTICAL);
                    row.addView(sw, swParams);
                } else if (item.kind == SlideRibbon.Kind.ACTION) {
                    // A row that acts on the spot carries no chevron: nothing opens behind it.
                } else {
                    ImageView chevron = new ImageView(this);
                    chevron.setImageDrawable(glyph(R.drawable.tb_chevron_right, tone(0xFFB0B0B0)));
                    // The row reads right to left, so the chevron points the way the eye travels: to the left.
                    chevron.setRotation(180f);
                    android.widget.RelativeLayout.LayoutParams chevParams =
                            new android.widget.RelativeLayout.LayoutParams(dp(16), dp(16));
                    chevParams.addRule(android.widget.RelativeLayout.ALIGN_PARENT_LEFT);
                    chevParams.addRule(android.widget.RelativeLayout.CENTER_VERTICAL);
                    row.addView(chevron, chevParams);
                }
                if (item.off) {
                    // His standing rule: a function that is not there is drawn greyed and cannot be tapped, so the
                    // row never reads as ready.
                    row.setAlpha(0.4f);
                    row.setEnabled(false);
                } else {
                    row.setOnClickListener(v -> {
                        if (item.doit == SlideRibbon.Do.ROTATE) toggleRotate();
                        else if (item.doit == SlideRibbon.Do.PLAY_HERE) startSlideShow(shownSlideIndex());
                        else if (item.doit == SlideRibbon.Do.PLAY_START) startSlideShow(0);
                        else sayQuietly(item.note);
                    });
                }
                card.addView(row, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT,
                        LinearLayout.LayoutParams.WRAP_CONTENT));
                boolean lastOfGroup = i == rowItems.size() - 1 || rowItems.get(i + 1).group != item.group;
                if (!lastOfGroup) {
                    View sep = new View(this);
                    sep.setBackgroundColor(tone(LINE_GREY));
                    card.addView(sep, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT, dp(1)));
                }
            }
        }
        return column;
    }


    /**
     * His الانتقالات tab: one row that applies to every slide, then his three groups, each a heading over a card of
     * previews five across, in his order and his wording. The one item his picture shows chosen is drawn in a box.
     */
    private View transitionsBody(List<SlideRibbon.Item> items) {
        LinearLayout column = new LinearLayout(this);
        column.setOrientation(LinearLayout.VERTICAL);
        // Fixed left to right, and each row of five is filled from the right, so his first item of a group is the
        // right-hand one on every device whatever direction the container resolves.
        column.setLayoutDirection(View.LAYOUT_DIRECTION_LTR);
        column.setBackgroundColor(tone(0xFFF7F7F7));
        column.setPadding(dp(10), dp(8), dp(10), dp(10));

        int index = 0;
        while (index < items.size()) {
            SlideRibbon.Item item = items.get(index);
            if (item.kind == SlideRibbon.Kind.HEADING) {
                TextView heading = new TextView(this);
                heading.setText(item.label);
                heading.setTextSize(TypedValue.COMPLEX_UNIT_SP, 13);
                heading.setTextColor(tone(0xFF8A8A8A));
                heading.setGravity(Gravity.CENTER_VERTICAL | Gravity.RIGHT);
                LinearLayout.LayoutParams hp = new LinearLayout.LayoutParams(
                        LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT);
                hp.setMargins(dp(4), dp(8), dp(4), dp(6));
                column.addView(heading, hp);
                index++;
                continue;
            }
            if (item.kind != SlideRibbon.Kind.GRID) {
                // His one row at the top: a card of its own, icon at the right and no chevron, because it acts.
                LinearLayout card = whiteCard();
                android.widget.RelativeLayout row = new android.widget.RelativeLayout(this);
                row.setPadding(dp(14), dp(12), dp(14), dp(12));
                ImageView icon = new ImageView(this);
                icon.setId(View.generateViewId());
                icon.setImageDrawable(glyph(item.icon, tone(0xFF3C3C3C)));
                android.widget.RelativeLayout.LayoutParams iconParams =
                        new android.widget.RelativeLayout.LayoutParams(dp(24), dp(24));
                iconParams.addRule(android.widget.RelativeLayout.ALIGN_PARENT_RIGHT);
                iconParams.addRule(android.widget.RelativeLayout.CENTER_VERTICAL);
                row.addView(icon, iconParams);
                TextView label = new TextView(this);
                label.setText(item.label);
                label.setTextSize(TypedValue.COMPLEX_UNIT_SP, 16);
                label.setTextColor(tone(INK_TEXT));
                android.widget.RelativeLayout.LayoutParams labelParams =
                        new android.widget.RelativeLayout.LayoutParams(
                                android.widget.RelativeLayout.LayoutParams.MATCH_PARENT,
                                android.widget.RelativeLayout.LayoutParams.WRAP_CONTENT);
                labelParams.addRule(android.widget.RelativeLayout.LEFT_OF, icon.getId());
                labelParams.addRule(android.widget.RelativeLayout.CENTER_VERTICAL);
                labelParams.setMargins(0, 0, dp(14), 0);
                row.addView(label, labelParams);
                row.setOnClickListener(v -> sayQuietly(item.note));
                card.addView(row, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT,
                        LinearLayout.LayoutParams.WRAP_CONTENT));
                column.addView(card, cardParams());
                index++;
                continue;
            }
            // A run of previews, five to a line, in his order from the right.
            LinearLayout card = whiteCard();
            card.setPadding(dp(6), dp(10), dp(6), dp(10));
            List<SlideRibbon.Item> run = new ArrayList<>();
            while (index < items.size() && items.get(index).kind == SlideRibbon.Kind.GRID) {
                run.add(items.get(index));
                index++;
            }
            for (int start = 0; start < run.size(); start += 5) {
                LinearLayout line = new LinearLayout(this);
                line.setOrientation(LinearLayout.HORIZONTAL);
                line.setLayoutDirection(View.LAYOUT_DIRECTION_LTR);
                int end = Math.min(start + 5, run.size());
                for (int i = end - 1; i >= start; i--) {
                    line.addView(previewCell(run.get(i)), new LinearLayout.LayoutParams(0,
                            LinearLayout.LayoutParams.WRAP_CONTENT, 1f));
                }
                for (int pad = end - start; pad < 5; pad++) {
                    line.addView(new View(this), new LinearLayout.LayoutParams(0,
                            LinearLayout.LayoutParams.WRAP_CONTENT, 1f));
                }
                LinearLayout.LayoutParams lineParams = new LinearLayout.LayoutParams(
                        LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT);
                lineParams.topMargin = dp(start == 0 ? 0 : 8);
                card.addView(line, lineParams);
            }
            column.addView(card, cardParams());
        }
        return column;
    }

    /** One cell of a transition grid: its preview over its name, inside a box when his picture shows it chosen. */
    private View previewCell(SlideRibbon.Item item) {
        LinearLayout cell = new LinearLayout(this);
        cell.setOrientation(LinearLayout.VERTICAL);
        cell.setGravity(Gravity.CENTER_HORIZONTAL);
        cell.setPadding(dp(2), dp(6), dp(2), dp(6));
        if (item.selected) {
            android.graphics.drawable.GradientDrawable box = new android.graphics.drawable.GradientDrawable();
            box.setColor(tone(0xFFF0F0F0));
            box.setCornerRadius(dp(10));
            box.setStroke(Math.max(1, dp(1)), tone(0xFF3C3C3C));
            cell.setBackground(box);
        }
        ImageView icon = new ImageView(this);
        icon.setImageDrawable(glyph(item.icon, tone(0xFF3C3C3C)));
        cell.addView(icon, new LinearLayout.LayoutParams(dp(26), dp(26)));
        TextView label = new TextView(this);
        label.setText(item.label);
        label.setTextSize(TypedValue.COMPLEX_UNIT_SP, 11);
        label.setTextColor(tone(INK_TEXT));
        label.setGravity(Gravity.CENTER);
        label.setMaxLines(2);
        LinearLayout.LayoutParams lp = new LinearLayout.LayoutParams(
                LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT);
        lp.topMargin = dp(6);
        cell.addView(label, lp);
        cell.setOnClickListener(v -> sayQuietly(item.note));
        return cell;
    }

    private LinearLayout whiteCard() {
        LinearLayout card = new LinearLayout(this);
        card.setOrientation(LinearLayout.VERTICAL);
        card.setLayoutDirection(View.LAYOUT_DIRECTION_LTR);
        android.graphics.drawable.GradientDrawable shape = new android.graphics.drawable.GradientDrawable();
        shape.setColor(tone(0xFFFFFFFF));
        shape.setCornerRadius(dp(TOOL_CARD_RADIUS_DP));
        card.setBackground(shape);
        return card;
    }

    private LinearLayout.LayoutParams cardParams() {
        LinearLayout.LayoutParams lp = new LinearLayout.LayoutParams(
                LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT);
        lp.bottomMargin = dp(10);
        return lp;
    }

    /** One quiet line about an item that is not built yet: no dialog, no sound, and it goes away by itself. */
    private void sayQuietly(String text) {
        status.setText(text);
        // A line that is not the save offer must not carry the offer's action any more.
        status.setOnClickListener(null);
    }

    /** Puts the presentation's tools panel under the slides, in the open tab. */
    // ===== the slide tools window =====
    private void refreshSlideRibbon() {
        refreshSlideRibbon(0);
    }

    private void refreshSlideRibbon(int side) {
        if (slidePanelWindow == null || slideStripHost == null || slidePanes == null) return;
        slideStripHost.removeAllViews();
        slideStripHost.addView(slideStrip(slideRibbonTab));
        if (slidePanelOpen) {
            slidePanelScroll = new ScrollView(this);
            slidePanelScroll.setBackgroundColor(tone(Color.WHITE));
            slidePanelScroll.setVerticalScrollBarEnabled(false);
            slidePanelHost = new LinearLayout(this);
            slidePanelHost.setOrientation(LinearLayout.VERTICAL);
            slidePanelHost.addView(slidePanelBody(slideRibbonTab));
            slidePanelScroll.addView(slidePanelHost, new FrameLayout.LayoutParams(
                    FrameLayout.LayoutParams.MATCH_PARENT, FrameLayout.LayoutParams.WRAP_CONTENT));
            slidePanes.show(slidePanelScroll, side);
        } else {
            slidePanes.show(null, 0);
        }
        slidePanelWindow.setVisibility(slidePanelOpen ? View.VISIBLE : View.GONE);
        // The window sits over the slides, so while it is open the deck keeps room under its last slide for it: the
        // last slide comes fully into view without dragging, and the scroll range - not the window - is what changes.
        if (slideScroll != null) {
            int room = slidePanelOpen ? halfScreenPx() + barInsetPx() + dp(8) : 0;
            slideScroll.setClipToPadding(false);
            slideScroll.setPadding(slideScroll.getPaddingLeft(), slideScroll.getPaddingTop(),
                    slideScroll.getPaddingRight(), room);
        }
    }

    /**
     * How far the tools window sits above the bottom of the slide screen: the height of the floating bar plus a small
     * gap, so the bar stays whole and tappable and none of the window is covered by it.
     */
    private int barInsetPx() {
        if (screen == null || floating == null || screen.getHeight() <= 0 || floating.getHeight() <= 0) return dp(96);
        // Both are children of the same root, so their own edges are comparable without going through the window.
        // Flush with the bar's top edge: a gap would show a sliver of the slides through it.
        int inset = screen.getBottom() - floating.getTop();
        if (inset <= 0 || inset > screen.getHeight() / 2) return dp(96);
        return inset;
    }

    /** Puts the tools window above the floating bar, and keeps it there when the bar changes height. */
    private void applyPanelWindowInset() {
        if (slidePanelWindow == null) return;
        android.view.ViewGroup.LayoutParams lp = slidePanelWindow.getLayoutParams();
        if (!(lp instanceof FrameLayout.LayoutParams)) return;
        FrameLayout.LayoutParams fp = (FrameLayout.LayoutParams) lp;
        int inset = barInsetPx();
        if (fp.bottomMargin != inset) {
            fp.bottomMargin = inset;
            slidePanelWindow.setLayoutParams(fp);
        }
    }

    /** Half the screen height in pixels, so the tools window is half the screen on any phone, never a fixed dp. */
    private int halfScreenPx() {
        int half = getResources().getDisplayMetrics().heightPixels / 2;
        return Math.max(dp(200), half);
    }

    /**
     * The tools button. On a presentation it opens and closes the tools panel: the strip above the slides and the
     * panel body below them. Everywhere else it opens the tools dialog it always opened.
     */
    private void openTools() {
        if (deck != null) {
            slidePanelOpen = !slidePanelOpen;
            refreshSlideRibbon();
            return;
        }
        showTools(ToolsPanel.HOME_TAB);
    }

    /**
     * Opens a PowerPoint deck the way the file list opens it, for the harness: it runs the same reading code, so a
     * smoke test fails when a deck stops opening or stops putting its slides on the screen.
     */
    void openSlidesForTest(byte[] bytes) {
        PptxReader.Report report = PptxReader.open(bytes);
        if (!report.ok()) {
            noteDeckFailure("harness.pptx", report.stage + ": " + report.reason);
            status.setText(report.line());
            return;
        }
        if (!report.reason.isEmpty()) noteDeckFailure("harness.pptx", "partial: " + report.line());
        deckBytes = bytes;
        deckUri = null;
        deckShown = "deck.pptx";
        showSlides(report.deck, null, "deck.pptx");
    }

    /** Every box on one slide of the open deck, for the harness: where it is, and the size of its first run. */
    String slideBoxesForTest(int index) {
        if (deck == null || index < 0 || index >= deck.slides.size()) return "no slide " + index;
        StringBuilder sb = new StringBuilder();
        PptxReader.Slide slide = deck.slides.get(index);
        for (PptxReader.Box b : slide.boxes) {
            float size = 0;
            String text = "";
            if (!b.paras.isEmpty() && !b.paras.get(0).runs.isEmpty()) {
                size = b.paras.get(0).runs.get(0).sizePt;
                text = b.paras.get(0).runs.get(0).text;
            }
            sb.append("\n  box ").append(b.kind).append(" ").append(Math.round(b.xPt)).append(",")
                    .append(Math.round(b.yPt)).append(" ").append(Math.round(b.wPt)).append("x")
                    .append(Math.round(b.hPt)).append("pt size ").append(Math.round(size)).append("pt");
            if (!text.isEmpty()) sb.append(" \"").append(text.length() > 24 ? text.substring(0, 24) : text).append("\"");
        }
        return "slide " + index + " boxes " + slide.boxes.size() + sb;
    }

    /**
     * One recent-file row drawn on its own, for the harness: the picture a file of that name gets, in the row the start
     * screen builds for it, so an icon can be looked at in place rather than assumed from its resource.
     */
    /** Opens a file as the menu's "عرض الملف الأصلي" does, for the harness. */
    void openOriginalForTest(String address) {
        RecentList.Entry entry = new RecentList.Entry(address, displayName(Uri.parse(address)),
                "Download", false, "");
        openOriginal(entry);
    }

    /** One recent row as a view, for the harness: the same row the start page draws. */
    View recentRowForTest(String fileName) {
        RecentList.Entry entry = new RecentList.Entry("content://harness/" + fileName, fileName,
                "Download", true, "");
        return recentRow(entry);
    }

    android.graphics.Bitmap recentRowBitmapForTest(String fileName, boolean favourite, int widthPx) {
        RecentList.Entry entry = new RecentList.Entry("content://harness/" + fileName, fileName,
                "Download", favourite, "");
        View row = recentRow(entry);
        int width = Math.max(240, widthPx);
        row.measure(View.MeasureSpec.makeMeasureSpec(width, View.MeasureSpec.EXACTLY),
                View.MeasureSpec.makeMeasureSpec(0, View.MeasureSpec.UNSPECIFIED));
        row.layout(0, 0, row.getMeasuredWidth(), row.getMeasuredHeight());
        android.graphics.Bitmap bmp = android.graphics.Bitmap.createBitmap(
                Math.max(1, row.getMeasuredWidth()), Math.max(1, row.getMeasuredHeight()),
                android.graphics.Bitmap.Config.ARGB_8888);
        android.graphics.Canvas canvas = new android.graphics.Canvas(bmp);
        canvas.drawColor(tone(PANEL_GREY));
        row.draw(canvas);
        return bmp;
    }

    /** The deck's scrolling area, for the harness. */
    DeckPager slideScrollForTest() {
        return slideScroll;
    }

    /** The tools window of a presentation, for the harness: the same view the screen shows. */
    View slidePanelWindowForTest() {
        return slidePanelWindow;
    }

    /** His layout page as a view, for the harness: the header and the grid it draws. */
    View layoutPickerWindowForTest() {
        showLayoutPicker();
        return layoutPickerWindow;
    }

    /** Opens his layout page, for the harness: the same page the شريحة جديدة tile opens. */
    void showLayoutPickerForTest() {
        showLayoutPicker();
    }

    /** His layout page, laid out at a given size and drawn, for the harness. */
    android.graphics.Bitmap layoutPickerBitmapForTest(int widthPx, int heightPx) {
        showLayoutPicker();
        if (layoutPickerWindow == null) return null;
        int width = Math.max(240, widthPx);
        int height = Math.max(320, heightPx);
        layoutPickerWindow.measure(View.MeasureSpec.makeMeasureSpec(width, View.MeasureSpec.EXACTLY),
                View.MeasureSpec.makeMeasureSpec(height, View.MeasureSpec.EXACTLY));
        layoutPickerWindow.layout(0, 0, width, height);
        android.graphics.Bitmap bmp = android.graphics.Bitmap.createBitmap(width, height,
                android.graphics.Bitmap.Config.ARGB_8888);
        android.graphics.Canvas canvas = new android.graphics.Canvas(bmp);
        canvas.drawColor(tone(0xFFFFFFFF));
        layoutPickerWindow.draw(canvas);
        return bmp;
    }

    /** The captions of his layout page, in his order, for the harness. */
    java.util.List<String> layoutPickerCaptionsForTest() {
        return new java.util.ArrayList<>(java.util.Arrays.asList(SlideLayouts.CAPTIONS));
    }

    /** The tabs of the live window's header, laid out, for the harness: their positions, not their picture. */
    java.util.List<View> slideWindowTabsForTest() {
        View[] found = new View[SlideRibbon.TABS.length];
        if (slideStripHost != null) collectTabCells(slideStripHost, found);
        return new java.util.ArrayList<>(java.util.Arrays.asList(found));
    }

    /** Opens the tools panel on a given tab, for the harness: the same state a tab tap sets. */
    void setSlideRibbonTabForTest(int tab) {
        slideRibbonTab = tab;
        refreshSlideRibbon();
    }

    /** Opens or closes the presentation's tools panel, for the harness: the same state the tools button sets. */
    void setSlidePanelOpenForTest(boolean open) {
        slidePanelOpen = open;
        refreshSlideRibbon();
    }

    /** The whole slide screen, strip and panel included, laid out at a given size, for the harness. */
    android.graphics.Bitmap slideScreenBitmapForTest(int widthPx, int heightPx) {
        if (slideStripHost == null || !(slideStripHost.getParent() instanceof View)) return null;
        View column = (View) slideStripHost.getParent();
        int width = Math.max(240, widthPx);
        int height = Math.max(320, heightPx);
        column.measure(View.MeasureSpec.makeMeasureSpec(width, View.MeasureSpec.EXACTLY),
                View.MeasureSpec.makeMeasureSpec(height, View.MeasureSpec.EXACTLY));
        column.layout(0, 0, width, height);
        android.graphics.Bitmap bmp = android.graphics.Bitmap.createBitmap(width, height,
                android.graphics.Bitmap.Config.ARGB_8888);
        android.graphics.Canvas canvas = new android.graphics.Canvas(bmp);
        canvas.drawColor(tone(0xFFEDEDED));
        column.draw(canvas);
        return bmp;
    }

    /** The presentation's tools panel of one tab as a view, so the harness can tap what is on it. */
    android.view.View slideRibbonViewForTest(int tab) {
        android.view.View panel = slideRibbon(tab);
        if (panel == null) return null;
        int width = getResources().getDisplayMetrics().widthPixels;
        panel.measure(android.view.View.MeasureSpec.makeMeasureSpec(width, android.view.View.MeasureSpec.EXACTLY),
                android.view.View.MeasureSpec.makeMeasureSpec(0, android.view.View.MeasureSpec.UNSPECIFIED));
        panel.layout(0, 0, panel.getMeasuredWidth(), panel.getMeasuredHeight());
        return panel;
    }

    /** The presentation's tools panel of one tab, drawn on its own, for the harness. */
    android.graphics.Bitmap slideRibbonBitmapForTest(int tab, int widthPx) {
        View panel = slideRibbon(tab);
        int width = Math.max(240, widthPx);
        panel.measure(View.MeasureSpec.makeMeasureSpec(width, View.MeasureSpec.EXACTLY),
                View.MeasureSpec.makeMeasureSpec(0, View.MeasureSpec.UNSPECIFIED));
        panel.layout(0, 0, panel.getMeasuredWidth(), panel.getMeasuredHeight());
        android.graphics.Bitmap bmp = android.graphics.Bitmap.createBitmap(
                Math.max(1, panel.getMeasuredWidth()), Math.max(1, panel.getMeasuredHeight()),
                android.graphics.Bitmap.Config.ARGB_8888);
        android.graphics.Canvas canvas = new android.graphics.Canvas(bmp);
        canvas.drawColor(tone(0xFFEDEDED));
        panel.draw(canvas);
        return bmp;
    }

    /**
     * The tab strip of the tools panel, laid out at a given width, as the list of its tab cells in his order, for the
     * harness. Positions only: which edge a tab lands on is checked from these bounds, not from the resolved direction.
     */
    java.util.List<View> slideRibbonTabsForTest(int tab, int widthPx) {
        View panel = slideRibbon(tab);
        int width = Math.max(240, widthPx);
        panel.measure(View.MeasureSpec.makeMeasureSpec(width, View.MeasureSpec.EXACTLY),
                View.MeasureSpec.makeMeasureSpec(0, View.MeasureSpec.UNSPECIFIED));
        panel.layout(0, 0, panel.getMeasuredWidth(), panel.getMeasuredHeight());
        View[] found = new View[SlideRibbon.TABS.length];
        collectTabCells(panel, found);
        return new java.util.ArrayList<>(java.util.Arrays.asList(found));
    }

    private void collectTabCells(View v, View[] found) {
        Object tag = v.getTag();
        if (tag instanceof Integer) {
            int which = (Integer) tag;
            if (which >= 0 && which < found.length) found[which] = v;
        }
        if (v instanceof android.view.ViewGroup) {
            android.view.ViewGroup g = (android.view.ViewGroup) v;
            for (int i = 0; i < g.getChildCount(); i++) collectTabCells(g.getChildAt(i), found);
        }
    }
    LinearLayout recentMenuCardForTest(String fileName) {
        RecentList.Entry entry = new RecentList.Entry("content://harness/" + fileName, fileName, "Download", false, "");
        return recentMenuCard(entry, null);
    }

    /** The recent-file menu card, drawn on its own, for the harness: the same view the screen shows. */
    android.graphics.Bitmap recentMenuBitmapForTest(String fileName) {
        RecentList.Entry entry = new RecentList.Entry("content://harness/" + fileName, fileName, "Download", false, "");
        LinearLayout card = recentMenuCard(entry, null);
        card.measure(View.MeasureSpec.makeMeasureSpec(dp(240), View.MeasureSpec.EXACTLY),
                View.MeasureSpec.makeMeasureSpec(0, View.MeasureSpec.UNSPECIFIED));
        card.layout(0, 0, card.getMeasuredWidth(), card.getMeasuredHeight());
        android.graphics.Bitmap bmp = android.graphics.Bitmap.createBitmap(
                Math.max(1, card.getMeasuredWidth()), Math.max(1, card.getMeasuredHeight()),
                android.graphics.Bitmap.Config.ARGB_8888);
        android.graphics.Canvas canvas = new android.graphics.Canvas(bmp);
        canvas.drawColor(tone(PANEL_GREY));
        card.draw(canvas);
        return bmp;
    }

    /** How many slides the open deck holds, for the harness. */
    int slideCountForTest() {
        return deck == null ? 0 : deck.slides.size();
    }

    /** The open deck's slide size in points, for the harness: the file's own sldSz, not a preset. */
    String slideSizeForTest() {
        if (deck == null) return "no deck";
        return Math.round(deck.widthPt) + "x" + Math.round(deck.heightPt) + "pt";
    }

    /**
     * One slide of the open deck drawn into a bitmap at a scale, for the harness: what the phone would show for that
     * slide, without the scroll around it.
     */
    android.graphics.Bitmap slideBitmapForTest(int index, float scale) {
        if (deck == null || index < 0 || index >= deck.slides.size()) return null;
        SlideView v = new SlideView(this, deck.slides.get(index), scale);
        int w = v.slideWidthPx(deck), h = v.slideHeightPx(deck);
        android.graphics.Bitmap bmp = android.graphics.Bitmap.createBitmap(Math.max(1, w), Math.max(1, h),
                android.graphics.Bitmap.Config.ARGB_8888);
        v.layout(0, 0, w, h);
        v.draw(new android.graphics.Canvas(bmp));
        return bmp;
    }

    /**
     * Writes one line about a deck that did not open where a later build can read it: the app's own files folder, one
     * line per attempt, newest last. The same line is shown on screen, so a screenshot carries it too.
     */
    private void noteDeckFailure(String fileName, String line) {
        String stamp = new SimpleDateFormat("yyyy-MM-dd HH:mm:ss", Locale.US).format(new Date());
        String text = stamp + " | " + fileName + " | " + line;
        deckLog = text;
        try {
            File dir = getFilesDir();
            if (dir == null) return;
            File log = new File(dir, DECK_LOG);
            long size = log.isFile() ? log.length() : 0;
            if (size > 64 * 1024) {
                // Keep the file small: it is a diagnostic, not a history. Plain streams, so this works on every
                // phone the app supports and not only on the ones with the newer file API.
                String all = readSmallText(log);
                all = all.length() > 32 * 1024 ? all.substring(all.length() - 32 * 1024) : all;
                try (java.io.FileOutputStream cut = new java.io.FileOutputStream(log, false)) {
                    cut.write(all.getBytes(java.nio.charset.StandardCharsets.UTF_8));
                }
            }
            try (java.io.FileOutputStream out = new java.io.FileOutputStream(log, true)) {
                out.write((text + "\n").getBytes(java.nio.charset.StandardCharsets.UTF_8));
            }
        } catch (Throwable ignored) {
            // A log that cannot be written must not change what the member sees.
        }
    }

    /** A small text file read whole, or an empty string. Plain streams, for every phone the app supports. */
    private static String readSmallText(File file) {
        try (java.io.FileInputStream in = new java.io.FileInputStream(file)) {
            java.io.ByteArrayOutputStream bo = new java.io.ByteArrayOutputStream();
            byte[] buf = new byte[8192];
            int n;
            while ((n = in.read(buf)) > 0) bo.write(buf, 0, n);
            return new String(bo.toByteArray(), java.nio.charset.StandardCharsets.UTF_8);
        } catch (Throwable e) {
            return "";
        }
    }

    /** The last deck failure line, for the harness. */
    String deckLogForTest() {
        return deckLog == null ? "" : deckLog;
    }

    /**
     * The build on the phone, from the manifest, so a screenshot says which build it came from: four builds went out
     * without anyone able to tell which one a screenshot was of.
     */
    private String buildLabel() {
        try {
            String v = getPackageManager().getPackageInfo(getPackageName(), 0).versionName;
            // The screen's width and the page's own width in the same label, so one screenshot says which of the two
            // numbers the reader's page was built from: a page as wide as the screen has lost its side margins.
            int screen = getResources().getDisplayMetrics().widthPixels;
            return (v == null || v.isEmpty() ? "" : " · " + v) + " · " + screen + "/" + wordPageWidthPx;
        } catch (Exception e) {
            return "";
        }
    }

    /**
     * The bar's title: the file's own name, nothing else. The build and width numbers are for my measurements, so they
     * go to the log and never onto his screen.
     */
    private void setBarTitle(String name) {
        // He asked for no title in the top bar, so the name is not drawn: it goes to the log with the build and width
        // numbers, which are for my measurements only.
        android.util.Log.i("yOfficeBar", "open " + name + buildLabel());
    }

    /** Puts the build label back after the page's width is known: the label carries that width. */
    private void refreshBuildLabel() {
        // The bar carries no title any more, so there is nothing to write there. The numbers go to the log for my own
        // measurements only; the reading never depended on them.
        try {
            android.util.Log.i("yOfficeBar", "page " + displayName(openedUri) + buildLabel());
        } catch (Throwable ignored) {
            // Logging is a convenience: the reading does not depend on it.
        }
    }

    /**
     * The reading, back to what a fresh launch has: the fit and no pinch, the top of the page, and no fault carried
     * over from the file opened before.
     *
     * The scale the reader set with two fingers and the place he scrolled to live in fields that outlive a document, and
     * the page structure of the file before is what the next page pass compares against. Without this, a file opened
     * after a zoomed one came up at that zoom, a file opened after a scrolled one came up halfway down, and a file that
     * failed to build left every file after it unable to zoom. The natural fit itself is not a field: it is worked out
     * from the new file's own page and applied to a layer built at that size, so the scale here is one.
     */
    private void resetWordReading() {
        wordZoomPinch = 1f;
        wordPinchFocusX = 0;
        wordPinchFocusY = 0;
        wordZoomBroken = false;
        wordZoomSettled = false;
        // The heights of the last page pass belong to the file that was open: compared against the new file's blocks,
        // they can match by coincidence and skip its pagination.
        lastWordHeights = null;
        lastWordTextDp = Double.NaN;
        if (wordScroll == null) return;
        try {
            wordScroll.resetPan();
            wordScroll.setZoom(1f);
            wordScroll.scrollTo(0, 0);
        } catch (Throwable ignored) {
            // A scroll that cannot be put back is no worse than the one the file before left behind.
        }
    }

    /** True while a Word file is open: the screen then shows its text and no sheet. */
    private boolean wordNow() {
        return docx != null;
    }

    /** Cells drawn for a Word file's tables at most; the rest is cut and the note says so. */
    private static final int WORD_VIEW_CELLS = 20000;
    /** Most decoded picture pixels kept at once in the Word view, about 48 MB of bitmaps. Pictures past it say too big. */
    private static final long WORD_PICTURE_PIXELS = 12L * 1024 * 1024;
    private long wordPictureBudget = WORD_PICTURE_PIXELS;

    /** Under the save-copy row of a Word file: the change goes to the copy only. */
    private static final String WORD_COPY_NOTE = "التعديل يحدث في النسخة فقط، الملف الأصلي لا يتغير";

    /** Largest height of a picture in the Word view, in dp. Taller pictures are scaled down to it. */
    private static final int WORD_PICTURE_MAX_DP = 1200;

    /**
     * Fills the Word view in page form: the pages as read, each block with its layout. Tapping a block marks it, a
     * long press selects it. Nothing here can be edited.
     */
    private void buildWordText(DocxReader.Content c, String name) {
        try {
            buildWordTextInner(c, name);
        } catch (Throwable t) {
            wordBuildFailed(t);
        }
    }

    /** Draws the read-only page. A fault here is caught by buildWordText, so the app stays up and says what happened. */
    private void buildWordTextInner(DocxReader.Content c, String name) {
        defaultTabTw = c.defaultTabTw;
        wordText.removeAllViews();
        clearPageShapes();
        readBlocks.clear();
        readActive = null;
        wordAllSelected = false;
        wordZoom = wordZoomFor(c.page);
        resetWordLayerBox();
        sizeWordPageWidth();
        int contentDp = wordContentDp(c.page);
        int cells = 0;
        boolean cut = c.truncated;
        boolean stop = false;
        wordPictureBudget = WORD_PICTURE_PIXELS;
        boolean[] breaks = new boolean[c.blocks.size()];
        boolean[] marks = new boolean[c.blocks.size()];
        int[] markBreaks = new int[c.blocks.size()];
        wordBlockTexts = new ArrayList<>();
        wordEditPages = false;
        for (int i = 0; i < c.blocks.size(); i++) {
            DocxReader.Block b = c.blocks.get(i);
            int blockContentDp = wordContentDp(wordSectionPage(i));
            breaks[i] = b.pageBreakBefore && !wordContinuousSectionStart(i);
            marks[i] = wordEmptyMark(b);
            markBreaks[i] = marks[i] ? wordBreakKind(b) : WordPaginate.BREAK_NONE;
            if (stop) {
                readBlocks.add(null);
                wordBlockTexts.add(null);
                continue;
            }
            if (!b.isTable() && b.cols >= 2) {
                // A section with text columns: its paragraphs flow in side by side columns, as Word sets them.
                int end = i + 1;
                while (end < c.blocks.size() && !c.blocks.get(end).isTable() && c.blocks.get(end).cols == b.cols
                        && !c.blocks.get(end).pageBreakBefore) end++;
                readBlocks.add(wordColumnsBox(c.blocks.subList(i, end), blockContentDp, null, -1));
                wordBlockTexts.add(b.text);
                for (int k = i + 1; k < end; k++) {
                    breaks[k] = false;
                    readBlocks.add(null);
                    wordBlockTexts.add(c.blocks.get(k).text);
                }
                i = end - 1;
                continue;
            }
            LinearLayout box = wordBox();
            if (!b.isTable()) {
                // A picture-only paragraph has no text line above the picture; its picture sits where the paragraph sits.
                boolean bare = (b.text == null || b.text.isEmpty()) && (b.listMarker == null || b.listMarker.isEmpty())
                        && b.pictures != null && !b.pictures.isEmpty();
                if (!bare) {
                    if (b.tocLevel > 0 && b.text != null && b.text.indexOf('\t') >= 0) {
                        // A table of contents entry: the title, the dots, and the page number at the far side.
                        box.addView(wordTocEntry(b));
                    } else {
                        ReadText pv = wordParagraph(b.text, b);
                        pv.setOnSelected(() -> showWordMenu(pv, -1, -1, -1));
                        box.addView(pv);
                    }
                }
                addWordPictures(box, b.pictures, blockContentDp, b.align, i);
                addWordShapes(box, b.shapes, blockContentDp, b.align, i);
                readBlocks.add(box);
                wordBlockTexts.add(b.text);
                continue;
            }
            int cols = 0;
            for (List<String> r : b.rows) cols = Math.max(cols, r.size());
            int fit = cols == 0 ? b.rows.size() : Math.min(b.rows.size(), Math.max(0, (WORD_VIEW_CELLS - cells) / cols));
            if (fit < b.rows.size()) cut = true;
            List<List<Integer>> spans = b.cellSpans.isEmpty() ? null
                    : b.cellSpans.subList(0, Math.min(fit, b.cellSpans.size()));
            List<List<List<DocxImages.Picture>>> cellPics = b.cellPictures.isEmpty() ? null
                    : b.cellPictures.subList(0, Math.min(fit, b.cellPictures.size()));
            box.addView(wordTableView(b.rows.subList(0, fit), cols, spans, -1, b.columnWidthsTw, blockContentDp,
                    b.tableLook, 0, cellPics));
            cells += fit * cols;
            readBlocks.add(box);
            wordBlockTexts.add(null);
            if (cut) stop = true;
        }
        addWordPages(readBlocks, breaks, marks, markBreaks, c.page);
        addWordNotes();
        if (cut) {
            TextView note = new TextView(this);
            note.setText(DocxReader.MSG_CUT);
            note.setTextSize(TypedValue.COMPLEX_UNIT_SP, 14);
            note.setTextColor(tone(MUTED_TEXT));
            note.setPadding(0, dp(12), 0, 0);
            wordHost().addView(note);
        }
    }

    /**
     * The paragraphs of a section with text columns as one box: the columns side by side, the paragraphs shared out
     * between them by their length so the columns come out about even, in reading order (the first column is on the
     * right in a right to left file, as Word lays it).
     */
    private LinearLayout wordColumnsBox(List<DocxReader.Block> run, int contentDp, List<String> texts, int baseBlock) {
        int n = Math.max(2, run.get(0).cols);
        int gapDp = Math.max(4, Math.min(60, Math.round(run.get(0).colGapTw / 20f * wordZoom)));
        int colDp = Math.max(60, (contentDp - gapDp * (n - 1)) / n);
        long total = 0;
        for (int q = 0; q < run.size(); q++) {
            String tx = texts != null ? texts.get(q) : run.get(q).text;
            total += 40 + (tx == null ? 0 : tx.length());
        }
        LinearLayout box = wordBox();
        LinearLayout row = new LinearLayout(this);
        row.setOrientation(LinearLayout.HORIZONTAL);
        row.setBaselineAligned(false);
        boolean rtl = false;
        for (DocxReader.Block b : run) {
            if (b.para != null && "1".equals(b.para.get(WordFormat.BIDI))) rtl = true;
        }
        row.setLayoutDirection(rtl ? View.LAYOUT_DIRECTION_RTL : View.LAYOUT_DIRECTION_LTR);
        LinearLayout[] cols = new LinearLayout[n];
        for (int k = 0; k < n; k++) {
            cols[k] = new LinearLayout(this);
            cols[k].setOrientation(LinearLayout.VERTICAL);
            LinearLayout.LayoutParams lp = new LinearLayout.LayoutParams(dp(colDp), ViewGroup.LayoutParams.WRAP_CONTENT);
            if (k > 0) lp.setMarginStart(dp(gapDp));
            row.addView(cols[k], lp);
        }
        long share = Math.max(1, total / n);
        long used = 0;
        int at = 0;
        for (int q = 0; q < run.size(); q++) {
            final DocxReader.Block b = run.get(q);
            final String tx = texts != null ? texts.get(q) : b.text;
            final int blockNo = baseBlock >= 0 ? baseBlock + q : -1;
            long len = 40 + (tx == null ? 0 : tx.length());
            // Move on to the next column once this one holds its share (a block is never cut between columns).
            if (at < n - 1 && used > 0 && used + len / 2 > share) {
                at++;
                used = 0;
            }
            LinearLayout cell = wordBox();
            ReadText pv = wordParagraph(tx, b);
            if (blockNo >= 0) {
                pv.setOnTake(() -> pickBlock(blockNo, -1, -1));
                pv.setOnSelected(() -> showWordMenu(pv, blockNo, -1, -1));
                pv.setTag(new int[] {blockNo, -1, -1});
            } else {
                pv.setOnSelected(() -> showWordMenu(pv, -1, -1, -1));
            }
            cell.addView(pv);
            addWordPictures(cell, b.pictures, colDp, b.align, -1);
            addWordShapes(cell, b.shapes, colDp, b.align, -1);
            cols[at].addView(cell);
            used += len;
        }
        box.addView(row);
        return box;
    }

    private void addWordShapes(LinearLayout box, List<DocxShapes.Shape> shapes, int contentDp, int align, int block) {
        WordPageMedia.addShapes(box, shapes, contentDp, align, block, wordMedia);
    }

    /** What the pictures and shapes need from this screen, with the picture budget owned here, one per sheet. */
    private final WordPageMedia.Host wordMedia = new WordPageMedia.Host() {
        @Override public android.content.Context context() { return MainActivity.this; }
        @Override public float zoom() { return wordZoom; }
        @Override public int dp(int value) { return MainActivity.this.dp(value); }
        @Override public int ink() { return wordInk(); }
        @Override public int noteColour() { return tone(MUTED_TEXT); }
        @Override public long budget() { return wordPictureBudget; }
        @Override public void spend(long pixels) { wordPictureBudget -= pixels; }
        @Override public int maxPictureDp() { return WORD_PICTURE_MAX_DP; }
        @Override public int maxPreviewSide() { return MAX_PREVIEW_SIDE; }
        @Override public float leftMarginTw() { return docx == null ? 0f : docx.page.leftTw / 20f; }
        @Override public void anchored(WordPageItems.PageShape shape) { wordPageShapes.add(shape); }
    };

    private void addWordPictures(LinearLayout box, List<DocxImages.Picture> pics, int contentDp, int align, int block) {
        WordPageMedia.addPictures(box, pics, contentDp, align, block, wordMedia);
    }

    /** Fills the Word view from the editable copy. Tapping a paragraph or a cell opens its options. */
    private void renderWordEdit(String name) {
        try {
            renderWordEditInner(name);
        } catch (Throwable t) {
            wordBuildFailed(t);
        }
    }

    /** Draws the editable page. A fault here is caught by renderWordEdit, so the app stays up and says what happened. */
    private void renderWordEditInner(String name) {
        // The new pages are built in a column of their own while the old ones stay on screen, and the two are swapped in
        // one step at the end. Emptied first, the page area was drawn with nothing in it for one frame, and that empty
        // frame is the flash seen on every edit.
        wordBuildStart();
        clearPageShapes();
        readActive = null;
        wordAllSelected = false;
        if (edit == null) {
            wordBuildSwap();
            return;
        }
        keepTargetInFile();
        int n = edit.blockCount();
        DocxReader.Page page = docx == null ? DocxReader.Page.standard() : docx.page;
        wordZoom = wordZoomFor(page);
        resetWordLayerBox();
        sizeWordPageWidth();
        int contentDp = wordContentDp(page);
        // The layout comes from the file as read, but only while its blocks still line up with the copy's.
        boolean same = docx != null && docx.blocks.size() == n;
        wordPictureBudget = WORD_PICTURE_PIXELS;
        boolean[] breaks = new boolean[n];
        boolean[] marks = new boolean[n];
        int[] markBreaks = new int[n];
        List<View> views = new ArrayList<>();
        wordBlockTexts = new ArrayList<>();
        wordEditPages = true;
        for (int i = 0; i < n; i++) {
            final int block = i;
            boolean table = edit.isTable(i);
            DocxReader.Block f = same ? docx.blocks.get(i) : null;
            if (f != null && f.isTable() != table) f = null;
            breaks[i] = f != null && f.pageBreakBefore && !wordContinuousSectionStart(i);
            marks[i] = f != null && wordEmptyMark(f);
            markBreaks[i] = marks[i] ? wordBreakKind(f) : WordPaginate.BREAK_NONE;
            if (f != null && !table && f.cols >= 2) {
                // A section with text columns keeps its side by side columns in the editable copy too.
                int end = i + 1;
                while (end < n && same && !edit.isTable(end) && docx.blocks.get(end).cols == f.cols
                        && !docx.blocks.get(end).pageBreakBefore && !docx.blocks.get(end).isTable()) end++;
                List<DocxReader.Block> run = new ArrayList<>();
                List<String> texts = new ArrayList<>();
                for (int k = i; k < end; k++) {
                    run.add(docx.blocks.get(k));
                    String tx;
                    try {
                        tx = edit.paragraphText(k);
                    } catch (DocxEdit.EditException e) {
                        tx = "";
                    }
                    texts.add(tx);
                }
                views.add(wordColumnsBox(run, wordContentDp(wordSectionPage(i)), texts, i));
                wordBlockTexts.add(texts.get(0));
                for (int k = i + 1; k < end; k++) {
                    breaks[k] = false;
                    views.add(null);
                    wordBlockTexts.add(texts.get(k - i));
                }
                i = end - 1;
                continue;
            }
            LinearLayout box = wordBox();
            views.add(box);
            if (!table) {
                String text;
                try {
                    text = edit.paragraphText(i);
                } catch (DocxEdit.EditException e) {
                    text = "";
                }
                wordBlockTexts.add(text);
                // A table cell is read as plain text, so it carries no spans of its own. When its text is the text of
                // a paragraph that does carry a formula, the cell is drawn with that paragraph's block, which is what
                // puts the equation inside the cell. Nothing else about a cell changes.
                DocxReader.Block mathSource = wordMathBlockForText(text);
                ReadText pv = wordParagraph(text, mathSource != null ? mathSource : f);
                pv.setOnTake(() -> pickBlock(block, -1, -1));
                pv.setOnSelected(() -> showWordMenu(pv, block, -1, -1));
                pv.setTag(new int[] {block, -1, -1});
                box.addView(pv);
                if (f != null) {
                    addWordPictures(box, f.pictures, wordContentDp(wordSectionPage(i)), f.align, i);
                    addWordShapes(box, f.shapes, wordContentDp(wordSectionPage(i)), f.align, i);
                }
            } else {
                try {
                    List<List<String>> rows = edit.tableRows(i);
                    int cols = 0;
                    for (List<String> r : rows) cols = Math.max(cols, r.size());
                    box.addView(wordTableView(rows, cols, f == null ? null : f.cellSpans, i,
                            f == null ? null : f.columnWidthsTw, wordContentDp(wordSectionPage(i)), f == null ? null : f.tableLook));
                    wordBlockTexts.add(null);
                } catch (DocxEdit.EditException e) {
                    showWordError(e.getMessage());
                    views.set(i, null);
                }
            }
        }
        addWordPages(views, breaks, marks, markBreaks, page);
        addWordNotes();
        wordBuildSwap();
        // The rebuilt document is split into its pages here, before the next frame. The rebuild itself can only make a
        // page where the file carries a break, so a document with no breaks is one long page until the measuring pass
        // splits it: the frame drawn in between had one page where the reader was on page three, and the band he was
        // reading fell past its end and drew as the bare desk. That frame is the flash on every edit.
        measureWordPages();
        wordLayOutPages(wordText);
    }

    /** An empty block of the Word view: a paragraph or a table is added to it. */
    private LinearLayout wordBox() {
        LinearLayout box = new LinearLayout(this);
        box.setOrientation(LinearLayout.VERTICAL);
        return box;
    }

    /**
     * Puts the blocks on pages: each page is a white sheet the height of the file's own page, with its margins, and a
     * page break in the file starts a new sheet. Until the view is measured the sheets follow the page breaks; the
     * measuring then splits them by the content. Null blocks are left out.
     */
    /**
     * True for a paragraph that is only its own mark: no text, no picture, no shape, no list marker. Such a mark that
     * carries a break is laid out on the page the flow has reached, as Word lays it, instead of taking a page itself.
     */
    /** The kind of break an empty paragraph mark carries, for the pagination pass. */
    private static int wordBreakKind(DocxReader.Block b) {
        if (b.sectionBreakAfter) return WordPaginate.BREAK_SECTION;
        if (b.pageBreakAfter) return WordPaginate.BREAK_PAGE;
        return WordPaginate.BREAK_NONE;
    }

    private static boolean wordEmptyMark(DocxReader.Block b) {
        if (b == null || b.isTable()) return false;
        if (b.text != null && !b.text.trim().isEmpty()) return false;
        if (b.listMarker != null && !b.listMarker.isEmpty()) return false;
        if (b.pictures != null && !b.pictures.isEmpty()) return false;
        return b.shapes == null || b.shapes.isEmpty();
    }

    private void addWordPages(List<View> blocks, boolean[] breaks, boolean[] marks, int[] markBreaks,
            DocxReader.Page page) {
        wordViews = blocks;
        wordBreaks = breaks;
        wordEmptyMarks = marks;
        wordMarkBreaks = markBreaks;
        wordSheetPage = page == null ? DocxReader.Page.standard() : page;
        // The reader hands the last section's page; the first section's page is the one the reading starts on, and the
        // pagination takes every section's own height from the file anyway. One height for the whole file was what made
        // a landscape section's pages come out at the portrait height.
        DocxReader.Page first = docx != null && docx.sectionPages != null && !docx.sectionPages.isEmpty()
                ? docx.sectionPages.get(0) : wordSheetPage;
        wordTextDp = WordLayout.textHeightDp(first.heightTw, first.topTw, first.bottomTw) * wordZoom;
        wordSheets.clear();
        wordPartViews.clear();
        wordPartCache.clear();
        wordSplitHeights.clear();
        // The pages are about to be built again from the copy's own breaks, so the memo of the last pagination no
        // longer describes them. Without this the measuring pass saw the same block heights, stopped on the memo, and
        // left the document on the single page the rebuild had made: one edit and every page break in the file was
        // gone, three pages becoming one sheet the height of the whole document.
        lastWordHeights = null;
        wordSheetSegs = segsOfRanges(WordLayout.pageRanges(breaks));
        buildWordSheets(-1);
        // The pages are measured here, before the next frame is drawn. Attached without a size they paint as blank
        // sheets for one frame, and that blank frame is what reads as a flash on every edit.
        wordLayOutPages(wordHost());
    }

    /** The column the pages are being built in, or the page column itself when nothing is being built again. */
    private android.view.ViewGroup wordHost() {
        return wordBuild != null ? wordBuild : wordText;
    }

    /**
     * Starts a column of new pages beside the old ones. The old pages stay on screen until the new ones are finished,
     * so the page area is never drawn empty in between, which is what read as a flash on every edit.
     */
    private void wordBuildStart() {
        LinearLayout build = new LinearLayout(this);
        build.setOrientation(wordText.getOrientation());
        build.setPadding(wordText.getPaddingLeft(), wordText.getPaddingTop(),
                wordText.getPaddingRight(), wordText.getPaddingBottom());
        wordBuild = build;
    }

    /** Puts the pages that were built in one step: the page area goes from the old document to the new one, with no
     *  frame in between that carries neither. */
    private void wordBuildSwap() {
        LinearLayout build = wordBuild;
        wordBuild = null;
        if (build == null) return;
        int n = build.getChildCount();
        View[] pages = new View[n];
        for (int i = 0; i < n; i++) pages[i] = build.getChildAt(i);
        build.removeAllViews();
        wordText.removeAllViews();
        for (View page : pages) wordText.addView(page);
        updateWordPaper();
        wordLayOutPages(wordText);
    }

    /** Measures and lays out a page column at the width it has, or at the page width while it has none yet. */
    private void wordLayOutPages(android.view.ViewGroup host) {
        try {
            int w = host.getWidth() > 0 ? host.getWidth() : wordPageWidthPx;
            if (w <= 0) return;
            host.measure(android.view.View.MeasureSpec.makeMeasureSpec(w, android.view.View.MeasureSpec.EXACTLY),
                    android.view.View.MeasureSpec.makeMeasureSpec(0, android.view.View.MeasureSpec.UNSPECIFIED));
            host.layout(0, 0, host.getMeasuredWidth(), host.getMeasuredHeight());
        } catch (Throwable t) {
            android.util.Log.e("yOfficeWord", "laying the pages out before the frame failed", t);
        }
    }

    /**
     * The piece of a paragraph that one page shows, built once and taken back from the cache on every later regroup. The
     * sheet a cached view was on has been taken down by then, so it is detached before it goes on the new one.
     */
    private ReadText wordPartView(int block, int from, int to, String whole, DocxReader.Block part) {
        int end = Math.min(to, whole.length());
        if (from >= end) return null;
        // The key carries the paragraph's formatting as well as its text. A key of the text alone gave back the view
        // built before a formatting-only edit, so alignment and indent changed in the copy and the page kept the old
        // view: the button looked dead on a document that had been changed.
        String key = block + ":" + from + ":" + end + ":" + whole.substring(from, end).hashCode()
                + ":" + wordFormatKey(block);
        ReadText cached = wordPartCache.get(key);
        if (cached != null) {
            android.view.ViewParent parent = cached.getParent();
            if (parent instanceof ViewGroup) ((ViewGroup) parent).removeView(cached);
            return cached;
        }
        ReadText made = wordParagraph(whole.substring(from, end), part);
        if (wordPartCache.size() > 240) wordPartCache.clear();
        wordPartCache.put(key, made);
        return made;
    }

    /**
     * The formatting a paragraph's view is built from: alignment, indent, the list marker, the heading level, the marks
     * and the size, plus every paragraph property the file sets. Two builds with the same key draw the same view.
     */
    private String wordFormatKey(int block) {
        DocxReader.Block b = docx == null || block < 0 || block >= docx.blocks.size() ? null : docx.blocks.get(block);
        if (b == null) return "-";
        StringBuilder sb = new StringBuilder();
        sb.append(b.align).append(',').append(b.indentTw).append(',').append(b.heading).append(',')
                .append(b.bold).append(',').append(b.italic).append(',').append(b.sizeHalfPt).append(',')
                .append(b.listMarker);
        if (b.para != null) {
            for (Map.Entry<String, String> e : new java.util.TreeMap<>(b.para).entrySet()) {
                sb.append(';').append(e.getKey()).append('=').append(e.getValue());
            }
        }
        return Integer.toHexString(sb.toString().hashCode()) + "-" + sb.length();
    }

    /** One whole-block segment per block of each range. */
    private static List<List<int[]>> segsOfRanges(List<int[]> ranges) {
        List<List<int[]>> out = new ArrayList<>();
        for (int[] range : ranges) {
            List<int[]> segs = new ArrayList<>();
            for (int i = range[0]; i < range[1]; i++) {
                segs.add(new int[] {i, 0, Integer.MAX_VALUE});
            }
            out.add(segs);
        }
        return out;
    }

    /** Adds one sheet per page of segments, at index at in the Word view (at -1 adds them at the end). */
    private void buildWordSheets(int at) {
        int index = at;
        for (int sheetIndex = wordBuildFrom; sheetIndex < wordSheetSegs.size(); sheetIndex++) {
            List<int[]> segs = wordSheetSegs.get(sheetIndex);
            LinearLayout sheet = wordSheet(wordSectionPage(segs));
            int pageNo = wordSheets.size() + 1;
            int section = wordSectionIndex(segs);
            wordSheetEdge(sheet, true, pageNo, section);
            addWordFootnotes(pageNo, segs);
            addWordHeadFoot(pageNo, segs);
            // Word drops the space before a paragraph that lands at the top of a page: the page starts at the text,
            // not at a gap that was only ever meant to separate paragraphs. A file whose own settings keep that space
            // is drawn with it, so the gap stays where the file asks for it.
            boolean firstOnPage = true;
            boolean keepTopSpacing = docx != null && docx.keepTopSpacing;
            // The paragraph views of this page, kept so the page can be drawn from their measured boxes. A page that
            // holds a piece of a paragraph the break cuts keeps the per-paragraph views instead.
            List<View> canvasViews = new ArrayList<View>();
            boolean canvasWhole = true;
            for (int[] seg : segs) {
                int block = seg[0];
                if (block >= wordViews.size()) continue;
                if (seg[1] == 0 && seg[2] == Integer.MAX_VALUE) {
                    View v = wordViews.get(block);
                    if (v != null) {
                        canvasViews.add(v);
                        sheet.addView(v);
                        if (firstOnPage) {
                            if (!keepTopSpacing) dropTopSpacing(v);
                            firstOnPage = false;
                        }
                    }
                    continue;
                }
                // A part of a paragraph the page break cuts: the lines of its page only, as Word breaks them.
                canvasWhole = false;
                String whole = block < wordBlockTexts.size() ? wordBlockTexts.get(block) : null;
                DocxReader.Block fullT = docx != null && block < docx.blocks.size() ? docx.blocks.get(block) : null;
                if (fullT != null && fullT.isTable()) {
                    // A part of a table the page break cuts: the rows of its page only, as Word breaks them.
                    int from = Math.max(0, seg[1]);
                    int to = Math.min(seg[2], fullT.rows.size());
                    if (from >= to) continue;
                    DocxReader.Block partT = DocxReader.Block.sliceRows(fullT, from, to);
                    int tcols = 0;
                    for (List<String> r : partT.rows) tcols = Math.max(tcols, r.size());
                    LinearLayout tbox = wordBox();
                    tbox.addView(wordTableView(partT.rows, tcols,
                            partT.cellSpans.isEmpty() ? null : partT.cellSpans, wordEditPages ? block : -1,
                            partT.columnWidthsTw, wordContentDp(wordSectionPage(block)), partT.tableLook, from,
                            partT.cellPictures.isEmpty() ? null : partT.cellPictures));
                    sheet.addView(tbox);
                    List<View> tparts = wordPartViews.get(block);
                    if (tparts == null) {
                        tparts = new ArrayList<>();
                        wordPartViews.put(block, tparts);
                    }
                    tparts.add(tbox);
                    continue;
                }
                if (whole == null) continue;
                int end = Math.min(seg[2], whole.length());
                if (seg[1] >= end) continue;
                DocxReader.Block full = docx != null && block < docx.blocks.size() ? docx.blocks.get(block) : null;
                DocxReader.Block part = full != null && whole.equals(full.text)
                        ? DocxReader.Block.slice(full, seg[1], end) : null;
                LinearLayout box = wordBox();
                final int atBlock = block;
                ReadText pv = wordPartView(atBlock, seg[1], end, whole, part);
                if (wordEditPages) {
                    pv.setOnTake(() -> pickBlock(atBlock, -1, -1));
                    pv.setOnSelected(() -> showWordMenu(pv, atBlock, -1, -1));
                    pv.setTag(new int[] {atBlock, -1, -1});
                } else {
                    pv.setOnSelected(() -> showWordMenu(pv, -1, -1, -1));
                }
                box.addView(pv);
                if (seg[1] == 0 && part != null) {
                    addWordPictures(box, part.pictures, wordContentDp(wordSectionPage(block)), part.align, -1);
                    addWordShapes(box, part.shapes, wordContentDp(wordSectionPage(block)), part.align, -1);
                }
                sheet.addView(box);
                if (firstOnPage) {
                    if (!keepTopSpacing) dropTopSpacing(pv);
                    firstOnPage = false;
                }
                List<View> parts = wordPartViews.get(block);
                if (parts == null) {
                    parts = new ArrayList<>();
                    wordPartViews.put(block, parts);
                }
                parts.add(box);
            }
            // One surface per page instead of one view per paragraph: the views above are the boxes the pagination was
            // made from, so the page is filled from their measured boxes and the pages themselves cannot change. A page
            // that holds a piece of a paragraph the break cuts keeps the per-paragraph views, and any failure here
            // leaves them in place.
            if (!wordEditPages && canvasWhole && !canvasViews.isEmpty()) {
                try {
                    int w = 0, h = 0;
                    for (View v : canvasViews) {
                        w = Math.max(w, v.getMeasuredWidth());
                        h += v.getMeasuredHeight();
                    }
                    WordPageCanvas pageCanvas = new WordPageCanvas(this);
                    if (w > 0 && h > 0 && pageCanvas.setPageFromViews(canvasViews, w, h)) {
                        for (View v : canvasViews) sheet.removeView(v);
                        sheet.addView(pageCanvas, new LinearLayout.LayoutParams(w, h));
                    }
                } catch (RuntimeException ignored) {
                    // The per-paragraph views are still on the sheet, which is what this page draws from.
                }
            }
            wordSheetEdge(sheet, false, pageNo, section);
            // Every page is exactly its own section's page height at the zoom, whatever it holds: a page with one line
            // on it and a page with nothing on it are both a whole page, and a page whose content runs past the height
            // is clipped at the page's edge, which is what pagination exists to prevent in the first place.
            DocxReader.Page sheetPage = wordSectionPage(segs);
            int pageHeightPx = WordLayout.pageBoxPx(sheetPage.heightTw / 20.0, wordZoom,
                    getResources().getDisplayMetrics().density);
            LinearLayout.LayoutParams lp = new LinearLayout.LayoutParams(ViewGroup.LayoutParams.MATCH_PARENT,
                    Math.max(1, pageHeightPx));
            lp.bottomMargin = dp(WordPageFrame.GAP_DP);
            wordHost().addView(sheet, index < 0 ? -1 : index++, lp);
            wordSheets.add(sheet);
        }
        // The sheets exist now, so the layer can draw their paper: a page built after the last page pass still shows as
        // a page, which is what a paper owned by the shapes pass alone could not do.
        updateWordPaper();
    }

    /**
     * The header or the footer of the file on one sheet, as Word shows it: the file's own header and footer, or the one
     * it gives its first page, with the pictures that header or footer holds. A page number field in it draws the
     * sheet's own number.
     */
    private void wordSheetEdge(LinearLayout sheet, boolean header, int pageNo, int section) {
        if (docx == null) return;
        // The header and the footer of the page's own section: a section that writes none shows none, which is what
        // keeps a cover with no header clear of the one the pages after it carry.
        DocxReader.Edge edge = header ? docx.headerOf(section) : docx.footerOf(section);
        // A section that gives its first page a header or footer of its own shows that one on page one.
        if (docx.titlePageOf(section) && pageNo == 1) {
            DocxReader.Edge first = header ? docx.headerFirstOf(section) : docx.footerFirstOf(section);
            if (first != null && !first.isEmpty()) edge = first;
        }
        if (edge == null || edge.isEmpty()) return;
        LinearLayout box = new LinearLayout(this);
        box.setOrientation(LinearLayout.VERTICAL);
        box.setGravity(Gravity.CENTER);
        if (!edge.pictures.isEmpty()) {
            addWordPictures(box, edge.pictures, wordContentDp(wordSheetPage), WordFormat.CENTER, -1);
        }
        // The edge's own words are drawn on the page layer, in the file's own place, colour and size (addWordEdgeText):
        // this box starts at the text margin, which is below the header band the words belong in.
        if (header) {
            box.setPadding(0, 0, 0, dp(6));
            sheet.addView(box, 0);
        } else {
            box.setPadding(0, dp(6), 0, 0);
            sheet.addView(box);
        }
        // The frame the header or footer draws itself: the rules, the box and the page's number, drawn on the page
        // layer where the file's own numbers put them rather than inside this box, which starts at the text margin.
        for (int i = 0; i < edge.shapes.size(); i++) {
            addWordEdgeShape(edge.shapes.get(i), header, pageNo, (header ? 0 : 100) + i);
        }
        addWordEdgeText(edge, header, pageNo);
    }

    /**
     * The words a header or a footer draws itself, on the page layer at the place the file gives them: the right edge on
     * the right margin when the file right-aligns them, the top at the header's own distance from the page edge, in the
     * file's colour and size. The page number is not appended when the edge's own box already draws it: that would draw
     * it twice.
     */
    private void addWordEdgeText(DocxReader.Edge edge, boolean header, int pageNo) {
        if (wordLayer == null || edge == null || edge.text == null || edge.text.isEmpty()) return;
        DocxReader.Page pg = wordSheetPage == null ? DocxReader.Page.standard() : wordSheetPage;
        float pageW = pg.widthTw / 20f, pageH = pg.heightTw / 20f;
        float leftPt = pg.leftTw / 20f, rightPt = pg.rightTw / 20f;
        float density = getResources().getDisplayMetrics().density;
        float zoom = wordZoom > 0 ? wordZoom : 1f;
        TextView text = new TextView(this);
        text.setText(edge.text);
        text.setTextSize(TypedValue.COMPLEX_UNIT_PX,
                edge.textSizePt > 0 ? edge.textSizePt * zoom * density : Math.max(9f, 11 * wordZoom) * density);
        text.setTextColor(edge.textColour != null ? wordColour(edge.textColour) : tone(MUTED_TEXT));
        text.setSingleLine(true);
        text.measure(View.MeasureSpec.UNSPECIFIED, View.MeasureSpec.UNSPECIFIED);
        float wPt = text.getMeasuredWidth() / (density * zoom);
        float hPt = text.getMeasuredHeight() / (density * zoom);
        float x = edge.textRight ? Math.max(leftPt, pageW - rightPt - wPt)
                : leftPt + Math.max(0f, (pageW - leftPt - rightPt - wPt) / 2f);
        float y = header ? WORD_EDGE_PT : pageH - WORD_EDGE_PT - hPt;
        Placement place = new Placement();
        place.w = wPt;
        place.h = hPt;
        place.posX = x;
        place.posY = y;
        place.posFromPage = true;
        place.posYRef = 1;
        place.anchored = true;
        place.behind = false;
        place.zOrder = 0;
        int key = header ? -1 : -2;
        WordPageItems.PageShape.dropEdge(wordPageShapes, pageNo, key, old -> {
            if (wordLayer != null && old != null && old.getParent() == wordLayer) wordLayer.removeView(old);
        });
        WordPageItems.PageShape ps = new WordPageItems.PageShape();
        ps.view = text;
        ps.place = place;
        ps.block = -1;
        ps.page = pageNo;
        ps.edge = true;
        ps.edgeKey = key;
        ps.w = text.getMeasuredWidth();
        ps.h = text.getMeasuredHeight();
        wordLayer.addView(text);
        wordPageShapes.add(ps);
    }

    /** The header's distance from the page's top edge and the footer's from its foot: Word's own default, 1.25cm. */
    private static final float WORD_EDGE_PT = 35.4f;

    /**
     * One drawing of a header or a footer, placed by the page's own numbers: the frame the file measures from, its
     * offset inside that frame, and the header's distance from the top edge. The page layer draws it with the other
     * page-placed drawings, so it lands where the desktop puts it.
     */
    private void addWordEdgeShape(DocxShapes.Shape sh, boolean header, int pageNo, int key) {
        if (wordLayer == null || sh == null || pageNo <= 0) return;
        if (sh.fill == null && sh.stroke == null && sh.children.isEmpty() && !sh.hasText()) return;
        DocxReader.Page pg = wordSheetPage == null ? DocxReader.Page.standard() : wordSheetPage;
        float pageW = pg.widthTw / 20f, pageH = pg.heightTw / 20f;
        float leftPt = pg.leftTw / 20f, rightPt = pg.rightTw / 20f, topPt = pg.topTw / 20f;
        float bottomPt = pg.bottomTw / 20f;
        // The header's offsets count down from the header's own top; a footer's count up from the foot of the page,
        // and the app does not know the footer's line height, so its own box is taken as its height.
        float frameTop = header ? WORD_EDGE_PT : pageH - WORD_EDGE_PT - sh.h;
        float[] at = EdgePlace.place(sh, pageW, pageH, leftPt, topPt, rightPt, bottomPt, frameTop);
        float density = getResources().getDisplayMetrics().density;
        float zoom = wordZoom > 0 ? wordZoom : 1f;
        ShapeView v = new ShapeView(this, sh, density * zoom, wordInk());
        // A box in a header often holds the page number as a field: it draws this page's own number, not the one the
        // file cached when it was saved.
        v.setPageNumbers(pageNo, Math.max(pageNo, wordSheetSegs.size()));
        v.measure(View.MeasureSpec.UNSPECIFIED, View.MeasureSpec.UNSPECIFIED);
        Placement place = new Placement();
        place.w = sh.w;
        place.h = sh.h;
        place.posX = at[0];
        place.posY = at[1];
        place.posFromPage = true;
        place.posYRef = 1;
        place.anchored = true;
        place.behind = false;
        place.zOrder = sh.zOrder;
        // A sheet that is rebuilt draws its edge again: the drawing of this page with this key goes first, so a rebuild
        // replaces it instead of stacking a second frame on it. The other drawings of the same page are not touched:
        // removing every edge shape of the page left only the last one standing, which is how the header's number box
        // went missing on the phone while the harness, which draws all three, still showed it.
        WordPageItems.PageShape.dropEdge(wordPageShapes, pageNo, key, old -> {
            if (wordLayer != null && old != null && old.getParent() == wordLayer) wordLayer.removeView(old);
        });
        WordPageItems.PageShape ps = new WordPageItems.PageShape();
        ps.view = v;
        ps.place = place;
        ps.block = -1;
        ps.page = pageNo;
        ps.edge = true;
        ps.edgeKey = key;
        ps.w = v.getMeasuredWidth();
        ps.h = v.getMeasuredHeight();
        wordLayer.addView(v);
        wordPageShapes.add(ps);
    }

    /** The footnotes and endnotes of the file under the pages, numbered as Word numbers them. */
    private void addWordNotes() {
        if (docx == null) return;
        List<String> end = docx.endnotes;
        List<String> com = docx.comments;
        if ((end == null || end.isEmpty()) && (com == null || com.isEmpty())) return;
        LinearLayout card = new LinearLayout(this);
        card.setOrientation(LinearLayout.VERTICAL);
        card.setPadding(dp(12), dp(10), dp(12), dp(10));
        GradientDrawable paper = new GradientDrawable();
        paper.setColor(tone(Color.WHITE));
        paper.setStroke(dp(1), tone(RULE_GREY));
        card.setBackground(paper);
        // The footnotes are drawn at the foot of the page that carries each one; what is left for the end of the
        // document is the endnotes, which Word gathers there, and the comments.
        if (end != null && !end.isEmpty()) wordNotesSection(card, "التعليق الختامي", end);
        if (com != null && !com.isEmpty()) wordNotesSection(card, "التعليقات", com);
        LinearLayout.LayoutParams lp = new LinearLayout.LayoutParams(ViewGroup.LayoutParams.MATCH_PARENT,
                ViewGroup.LayoutParams.WRAP_CONTENT);
        lp.bottomMargin = dp(12);
        wordHost().addView(card, lp);
    }

    private void wordNotesSection(LinearLayout card, String title, List<String> notes) {
        TextView head = new TextView(this);
        head.setText(title);
        head.setTextSize(TypedValue.COMPLEX_UNIT_SP, 13);
        head.setTypeface(Typeface.DEFAULT_BOLD);
        head.setTextColor(wordInk());
        card.addView(head);
        for (int i = 0; i < notes.size(); i++) {
            TextView line = new TextView(this);
            line.setText((i + 1) + ". " + notes.get(i));
            line.setTextSize(TypedValue.COMPLEX_UNIT_SP, 12);
            line.setTextColor(wordInk());
            line.setPadding(0, dp(2), 0, dp(2));
            card.addView(line);
        }
    }

    /**
     * One empty page sheet: white, or the page colour the member or the file picks, with the file's margins. Its height
     * is the file's page height, so a page shows at its real length; the content only makes it taller when a block is
     * taller than a whole page.
     */
    private LinearLayout wordSheet(DocxReader.Page page) {
        LinearLayout sheet = new LinearLayout(this);
        sheet.setOrientation(LinearLayout.VERTICAL);
        int[] pad = wordPad(page);
        // The file's left margin is the page's physical left side, whatever the phone's language is.
        sheet.setPadding(dp(pad[0]), dp(pad[1]), dp(pad[2]), dp(pad[3]));
        sheet.setMinimumHeight(Math.round(page.heightTw * getResources().getDisplayMetrics().density * wordZoom / 20f));
        // The paper itself is drawn by the page layer, under everything the layer draws over it (see updateWordPaper),
        // so a shape the file puts behind the text still shows: the sheet itself stays clear.
        sheet.setBackground(null);
        return sheet;
    }

    /**
     * The paper of a page: the file's page colour (white when it gives none), and its page border drawn where the file
     * puts it, inset from the page edge by the space the file gives. A page with no border of its own keeps the thin
     * grey edge that marks where the paper ends.
     */
    private Drawable wordPaperDrawable(DocxReader.Page page) {
        final DocxReader.Page p = page == null ? DocxReader.Page.standard() : page;
        final Integer pageColour = wordPaper != null ? wordPaper : wordColour(p.background);
        final float zoom = wordZoom > 0 ? wordZoom : 1f;
        return WordPageFrame.paper(p, pageColour, wordColour(p.borderColour), zoom,
                getResources().getDisplayMetrics().density, tone(Color.WHITE), tone(RULE_GREY));
    }

    /**
     * Re-splits the sheets when the measured blocks fall on other pages than the sheets show. The views move to the new
     * sheets in the same place in the Word view, and a paragraph a page break cuts is rebuilt as its parts.
     */
    private void regroupWordSheets(List<List<int[]>> segs) {
        if (System.getProperty("eq.probe") != null) {
            for (int pg = 0; pg < segs.size(); pg++) {
                StringBuilder sb = new StringBuilder();
                for (int[] sg : segs.get(pg)) sb.append('[').append(sg[0]).append(' ').append(sg[1]).append(' ')
                        .append(sg[2] == Integer.MAX_VALUE ? "end" : String.valueOf(sg[2])).append(']');
                System.out.println("EQSEGS | page " + (pg + 1) + " | " + sb);
            }
        }
        int at = wordSheets.isEmpty() ? -1 : wordText.indexOfChild(wordSheets.get(0));
        // Only the pages whose content actually changed are rebuilt. Before this, one split anywhere tore down every
        // sheet of the document and built them all again, which is a whole-document cost paid when the reader reached a
        // page that needed a split: seconds of wait, one page of scroll, seconds of wait.
        int firstChanged = 0;
        List<List<int[]>> old = wordSheetSegs;
        if (old != null && old.size() == segs.size()) {
            firstChanged = segs.size();
            for (int i = 0; i < segs.size(); i++) {
                if (!sameSeg(old.get(i), segs.get(i))) {
                    firstChanged = i;
                    break;
                }
            }
            if (firstChanged == segs.size()) {
                wordSheetSegs = segs;
                return;
            }
        }
        for (int i = wordSheets.size() - 1; i >= firstChanged; i--) {
            LinearLayout s = wordSheets.remove(i);
            s.removeAllViews();
            wordText.removeView(s);
        }
        if (firstChanged == 0) wordPartViews.clear();
        wordSheetSegs = segs;
        wordBuildFrom = firstChanged;
        buildWordSheets(at);
        wordBuildFrom = 0;
    }

    /** True when two pages hold the same blocks, cut at the same places. */
    private static boolean sameSeg(List<int[]> a, List<int[]> b) {
        if (a == null || b == null || a.size() != b.size()) return false;
        for (int i = 0; i < a.size(); i++) {
            int[] x = a.get(i), y = b.get(i);
            if (x[0] != y[0] || x[1] != y[1] || x[2] != y[2]) return false;
        }
        return true;
    }

    private static boolean sameSegs(List<List<int[]>> a, List<List<int[]>> b) {
        if (a.size() != b.size()) return false;
        for (int i = 0; i < a.size(); i++) {
            List<int[]> x = a.get(i);
            List<int[]> y = b.get(i);
            if (x.size() != y.size()) return false;
            for (int j = 0; j < x.size(); j++) {
                if (x.get(j)[0] != y.get(j)[0] || x.get(j)[1] != y.get(j)[1] || x.get(j)[2] != y.get(j)[2]) return false;
            }
        }
        return true;
    }

    /** The scale that shows the file's text column in the phone's column: text, spacing and page height shrink by
     *  it, so the lines and the pages match Word. 1 when the phone's column is at least the file's. */
    private float wordZoomFor(DocxReader.Page page) {
        DocxReader.Page p = page == null ? DocxReader.Page.standard() : page;
        // The fit is the page the reading starts on - the first section's - and not the widest page of the file: a
        // landscape section at the end would otherwise set the fit for every portrait page, and each of them would
        // wrap its text in a column narrower than Word's and run a page longer.
        if (docx != null && docx.sectionPages != null && !docx.sectionPages.isEmpty()
                && docx.sectionPages.get(0) != null) {
            p = docx.sectionPages.get(0);
        }
        float pageW = Math.max(1f, p.widthTw / 20f);
        // The width the page is shown in: the box it scrolls in once that box is measured, the screen before that. The
        // fit is the page filling that box, so the column the text wraps in and the column a table is measured against
        // come out the same number.
        int viewportPx = wordPageAreaPx();
        float screenDp = (viewportPx > 0 ? viewportPx : getResources().getDisplayMetrics().widthPixels)
                / getResources().getDisplayMetrics().density;
        // The page fits the phone's width, whole: the paper is the page, so the paper keeps the file's proportions and
        // the text column inside it keeps the file's share of the page. Fitting the column instead stretched the page
        // sideways and put every centred or margin-placed drawing out by half the stretch.
        return Math.max(0.2f, Math.min(1f, screenDp / pageW));
    }

    /**
     * The width the page itself gets, in px: the box it scrolls in less that box's own side padding. The pages sit
     * inside a column with 12dp of side padding, so the page is 24dp narrower than the scroll box, and a page fitted to
     * the scroll box is that much wider than the space it is drawn in - which a table, measured against the page's own
     * column, shows as its last column cut at the edge.
     */
    private int wordPageAreaPx() {
        // The screen before the scroll box is measured: the padding is the column's own and is known either way, so the
        // fit is the same number on the first build as on every rebuild after it.
        int viewport = wordScroll != null && wordScroll.getWidth() > 0 ? wordScroll.getWidth()
                : getResources().getDisplayMetrics().widthPixels;
        // The box is never taken as wider than the screen: a scroll box that measured its own content would hand the
        // fit a width the reader cannot see, and the page built from it would be wider than the phone - edge to edge,
        // with the text past the screen's side - and every pass after it would keep the wider number.
        viewport = Math.min(viewport, getResources().getDisplayMetrics().widthPixels);
        // The column's side padding from the constant the column is padded with, never from the view's own padding: a
        // fit worked out on a pass where that padding reads zero fills the screen with the page and leaves the paper no
        // side margin, and the number sticks, because the settle then finds no change to correct.
        int side = dp(WordPageFrame.SIDE_DP) * 2;
        return Math.max(1, viewport - side);
    }

    /** The page's margins in dp, as left, top, right and bottom. The sides are kept within what a phone can show; the top and bottom are the file's own, scaled by the view's zoom. */
    private int[] wordPad(DocxReader.Page page) {
        DocxReader.Page p = page == null ? DocxReader.Page.standard() : page;
        // The file's own margins, in points, at the view's zoom. They are what places a drawing the file puts from the
        // margin or centres in the text column, so they are the file's and nothing else: a margin held to a phone-sized
        // cap made the page wider than the file's page and moved those drawings by half the difference.
        float z = wordZoom > 0 ? wordZoom : 1f;
        return new int[] {
                WordPageWidth.marginDp(p.leftTw / 20f, z),
                WordPageWidth.marginDp(p.topTw / 20f, z),
                WordPageWidth.marginDp(p.rightTw / 20f, z),
                WordPageWidth.marginDp(p.bottomTw / 20f, z)};
    }

    /**
     * Scales the finished page. The page, its paper, its text and the shapes the file places on it are all inside
     * wordLayer, so scaling that one view zooms them together and nothing is laid out again. The box the layer sits in
     * is the page at the fit times the pinch, so the scroll range follows the zoom.
     */
    private void applyWordZoom() {
        if (wordLayer == null || wordText == null || wordZoomBroken) return;
        try {
            applyWordZoomNow();
        } catch (Throwable t) {
            android.util.Log.e("yOfficeWord", "zoom failed, the page stays at the fit", t);
            wordZoomFallback();
        }
    }

    /** Puts the layer back to the fitted page: no scale, no translation, a box sized by its content. */

    /**
     * Gives the page its width: the phone's width, worked out here and stored, and from then on only ever read. It is
     * not derived from a measured view and not multiplied by the zoom, so a rebuild, a settle or a zoom cannot change
     * the width the text wraps in.
     */
    private void sizeWordPageWidth() {
        // The page's own width at the zoom, from the file's page and nothing else. The width the text wraps in is this
        // page less its margins, which is exactly the column the tables and the notes are measured against; taken from
        // the box the page scrolls in instead, the two disagreed by whatever padding that box has, and a table wider
        // than the text was clipped at the column's edge with its last column cut off.
        // The widest page of the file at the zoom: a section with a wider page than the last one would otherwise be
        // clipped by the box that holds every page. Each sheet still takes its own section's width and margins.
        // The page the reading starts on: the first section's. Taken from the widest page of the file instead, a
        // landscape section at the end shrank every portrait page's text column to the landscape width's fit, and the
        // portrait pages then held fewer lines than they do in Word - a whole extra page over a six page file. A
        // section wider than this one keeps its own width and scrolls sideways, which is what Word shows.
        DocxReader.Page sized = wordSheetPage == null ? DocxReader.Page.standard() : wordSheetPage;
        if (docx != null && docx.sectionPages != null && !docx.sectionPages.isEmpty()
                && docx.sectionPages.get(0) != null) {
            sized = docx.sectionPages.get(0);
        }
        float widestPt = Math.max(1f, sized.widthTw / 20f);
        wordPageWidthPx = WordPageWidth.pagePx(widestPt, wordZoom,
                getResources().getDisplayMetrics().density);
        // The page is never wider than the area it is shown in: a zoom that came out wider than the box - a fit taken
        // on a pass that saw no side padding, or a page the file makes wider than the section it is read in - would
        // draw the paper edge to edge with no margin and put the text past the screen's edge. The area is the number
        // the fit is measured against, so this can only ever take back a page that overshot it.
        wordPageWidthPx = Math.min(wordPageWidthPx, wordPageAreaPx());
        // The page's own width plus the column's side padding: the padding sits inside this box, so a box as wide as
        // the page leaves the page itself 24dp short of the space the fit was measured in.
        int side = dp(WordPageFrame.SIDE_DP) * 2;
        wordText.setLayoutParams(new FrameLayout.LayoutParams(
                WordPageWidth.textWidthPx(wordPageWidthPx, wordZoomPinch) + side,
                ViewGroup.LayoutParams.WRAP_CONTENT));
        refreshBuildLabel();
    }

    /**
     * Puts the layer back to its natural size before a page is measured. Without this the text would be measured
     * inside a box left over from an earlier zoom, and every rebuild would freeze a wider page than the last.
     */
    private void resetWordLayerBox() {
        wordPageWidthPx = 0;
        if (wordScroll == null) return;
        try {
            // The page is unmeasured, so the next measure takes its height from its own content. No view is resized:
            // the zoom is a matrix and the layer keeps the document's own size.
            wordScroll.clearDocumentSize();
        } catch (Throwable ignored) {
        }
    }

    /** Back to the page as it is drawn at the fit: no scale, and a layer sized by its content. */
    private void wordZoomFallback() {
        wordZoomBroken = true;
        wordZoomPinch = 1f;
        try {
            if (wordScroll != null) wordScroll.setZoom(1f);
        } catch (Throwable ignored) {
            // Nothing left to put right here; the page keeps whatever scale it already has.
        }
    }

    /** The page area says what went wrong, in place of the page, so the reader can send the text on. */
    private void wordBuildFailed(Throwable t) {
        android.util.Log.e("yOfficeWord", "Word page build failed", t);
        wordZoomFallback();
        String what = t.getClass().getSimpleName() + (t.getMessage() == null ? "" : ": " + t.getMessage());
        try {
            if (wordText != null) {
                wordBuild = null;
                wordText.removeAllViews();
                TextView msg = new TextView(this);
                msg.setText("تعذر عرض الصفحة\n" + what);
                msg.setTextColor(wordInk());
                msg.setTextSize(TypedValue.COMPLEX_UNIT_DIP, 14);
                msg.setPadding(dp(12), dp(16), dp(12), dp(16));
                wordText.addView(msg);
            }
        } catch (Throwable ignored) {
            // The page area is what failed; the log line above is the only record left.
        }
        try {
            showWordError("تعذر عرض الصفحة: " + t.getClass().getSimpleName());
        } catch (Throwable ignored) {
        }
    }

    /**
     * Brings the box the page scrolls in up to the zoom, after the gesture: the transform is flattened, the box is
     * sized to the scaled page, and the scroll is moved so the page point that was being looked at stays in view.
     * This is the only place a layout is asked for, and it never runs while the fingers are down.
     */
    private void applyWordZoomNow() {
                float z = wordZoomScale();
        float density = getResources().getDisplayMetrics().density;
        DocxReader.Page p = wordSheetPage == null ? DocxReader.Page.standard() : wordSheetPage;
        // The scroll range is the whole document, from the page count pagination produced, never the sheets that
        // happen to be attached: clamped against a handful of sheets, the page stopped after four screens of a
        // hundred and thirty-two page file, and every further move was refused at the bottom clamp.
        int sheets = Math.max(1, wordPageTotal);
        int natW = wordPageWidthPx > 0 ? wordPageWidthPx
                : WordPageWidth.fitWidthPx(wordScroll == null ? 0 : wordScroll.getWidth(),
                        getResources().getDisplayMetrics().widthPixels);
        int fileH = WordLayout.pageBoxPx(p.heightTw / 20.0 * sheets, wordZoom, density) + dp(24);
        int measuredH = wordText.getHeight() > 0 ? wordText.getHeight() + dp(24) : 0;
        int natH = Math.max(fileH, measuredH);
        if (wordScroll != null) {
            // While an edit is being put back together the page count is not known yet, and a height taken from it
            // shrinks the document to one page: the offset is clamped to the top for a frame and the reader sees the
            // page flick to page one and back. The height the page had is kept until the new pages are measured.
            int keepH = natH;
            if (wordKeepScrollY >= 0) keepH = Math.max(keepH, wordScroll.getDocumentHeight());
            wordScroll.setDocumentSize(natW, keepH);
            float fx = wordPinchFocusX > 0 ? wordPinchFocusX : wordScroll.getWidth() / 2f;
            float fy = wordPinchFocusY > 0 ? wordPinchFocusY : wordScroll.getHeight() / 2f;
            wordPinchFocusX = 0;
            wordPinchFocusY = 0;
            wordScroll.setZoomAt(z, fx, fy);
        }
    }

    /**
     * Two fingers on the page: the finished page is scaled, live, and nothing on it is laid out again. The place at the
     * middle of the screen stays where it was, so the page grows and shrinks under the fingers.
     */
    /** Writes the next crash to a file the app can show on the following launch. */
    private void installCrashReporter() {
        try {
            CrashLog.install(getApplicationContext(), new CrashLog.State() {
                @Override
                public String describe() {
                    return wordStateForCrash();
                }
            });
        } catch (Throwable ignored) {
            // A phone that will not take the handler still runs the app; the system dialog remains.
        }
    }

    /** The zoom state at the moment of a crash, for the report. */
    private String wordStateForCrash() {
        StringBuilder sb = new StringBuilder();
        try {
            sb.append("wordZoom=").append(wordZoom)
                    .append(" pinch=").append(wordZoomPinch)
                    .append(" pinchStart=").append(wordPinchStart)
                    .append(" anchorY=").append(wordPinchAnchorY)
                    .append(" anchorScreenY=").append(wordPinchAnchorScreenY)
                    .append(" pageWidthPx=").append(wordPageWidthPx)
                    .append(" broken=").append(wordZoomBroken);
            if (wordLayer != null) {
                sb.append(" layerScale=").append(wordLayer.getScaleX()).append(',').append(wordLayer.getScaleY())
                        .append(" layerTranslationY=").append(wordLayer.getTranslationY())
                        .append(" layerW=").append(wordLayer.getWidth())
                        .append(" layerH=").append(wordLayer.getHeight());
            }
            if (wordText != null) {
                sb.append(" textW=").append(wordText.getWidth())
                        .append(" textH=").append(wordText.getHeight())
                        .append(" children=").append(wordText.getChildCount());
            }
            if (wordScroll != null) {
                sb.append(" scrollY=").append(wordScroll.pageScrollY())
                        .append(" viewport=").append(wordScroll.getWidth()).append('x').append(wordScroll.getHeight());
            }
            if (wordSheets != null) sb.append(" sheets=").append(wordSheets.size());
        } catch (Throwable ignored) {
        }
        return sb.toString();
    }

    /** Shows the crash the last run died of, once, in a box he can scroll and copy. */
    private void showLastCrash() {
        String text;
        try {
            text = CrashLog.read(this);
        } catch (Throwable ignored) {
            text = null;
        }
        if (text == null || text.isEmpty()) return;
        try {
            CrashLog.clear(this);
            final String body = text;
            TextView view = new TextView(this);
            view.setText(body);
            view.setTextIsSelectable(true);
            view.setTextSize(TypedValue.COMPLEX_UNIT_DIP, 12);
            view.setPadding(dp(12), dp(12), dp(12), dp(12));
            ScrollView box = new ScrollView(this);
            box.addView(view);
            roundedBuilder()
                    .setTitle("تقرير الخلل")
                    .setView(box)
                    .setPositiveButton("نسخ", (d, w) -> {
                        try {
                            ClipboardManager cm = (ClipboardManager) getSystemService(Context.CLIPBOARD_SERVICE);
                            if (cm != null) cm.setPrimaryClip(ClipData.newPlainText("crash", body));
                        } catch (Throwable ignored) {
                        }
                    })
                    .setNegativeButton("إغلاق", null)
                    .show();
        } catch (Throwable ignored) {
            // The dialog is a courtesy; a failure to show it must not take the app down again.
        }
    }

    /** Two fingers down: remember the zoom they start from and the page point held at the middle of the screen. */
    private void wordPinchBegin() {
        try {
            if (wordScroll == null) return;
            wordPinchStart = wordZoomPinch > 0 ? wordZoomPinch : 1f;
            wordPinchFocusX = wordScroll.getWidth() / 2f;
            wordPinchFocusY = wordScroll.getHeight() / 2f;
            int vh = wordScroll.getHeight();
            wordPinchAnchorScreenY = wordScroll.pageScrollY() + vh / 2f;
            wordPinchAnchorY = wordPinchAnchorScreenY / wordPinchStart;
        } catch (Throwable t) {
            android.util.Log.e("yOfficeWord", "pinch start failed", t);
            wordZoomFallback();
        }
    }

    /** Fingers up: now, and only now, the scroll extent is brought up to the zoom that was chosen. */
    private void wordPinchEnd() {
        wordPinchStart = wordZoomPinch > 0 ? wordZoomPinch : 1f;
        wordSettleAnchorY = wordPinchAnchorY;
        applyWordZoom();
    }

    /**
     * A double tap: fit -> twice the fit -> fit, about the point that was tapped. This build has no pinch, so this is
     * the only way the zoom changes.
     */
    /**
     * The Word bar's ملائمة: the page back to the width of the box it is read in, which is the fit the file opens at.
     * A two-finger scale is undone; nothing else about the reading moves.
     */
    private void wordFitWidth() {
        if (wordScroll == null) return;
        if (wordZoomBroken) {
            sayQuietly("لا يمكن تكبير هذه الصفحة");
            return;
        }
        try {
            wordZoomPinch = 1f;
            applyWordZoom();
        } catch (Throwable t) {
            android.util.Log.e("yOfficeWord", "fit to width failed, the page stays where it is", t);
            wordZoomFallback();
        }
    }

    private void wordZoomReset(float x, float y) {
        try {
            if (wordScroll == null || wordZoomBroken) return;
            wordZoomPinch = wordZoomPinch < 1.5f ? 2f : 1f;
            wordPinchFocusX = x;
            wordPinchFocusY = y;
            applyWordZoom();
        } catch (Throwable t) {
            android.util.Log.e("yOfficeWord", "zoom toggle failed, the page stays where it is", t);
            wordZoomFallback();
        }
    }

    /**
     * One frame of the pinch, and the only thing it touches is the transform of the layer that holds the page: a scale
     * and a translation. No measure, no layout, no rebuild, no re-wrap, no child offset recomputed. The zoom is the
     * gesture's start zoom times the factor accumulated since it began, and the page point that was under the middle
     * of the screen at the start is held there by the translation, so nothing on the page moves relative to anything
     * else while the fingers are down.
     */
    private void wordPinched(float accumulated, float focusX, float focusY) {
        try {
            if (wordZoomBroken || wordLayer == null || wordScroll == null || !wordNow()) return;
            float pinch = WordZoom.scale(wordPinchStart, accumulated);
            if (Math.abs(pinch - wordZoomPinch) < 0.002f) return;
            wordZoomPinch = pinch;
            wordPinchFocusX = focusX;
            wordPinchFocusY = focusY;
            wordZoomTransform();
        } catch (Throwable t) {
            android.util.Log.e("yOfficeWord", "pinch failed, the page stays at the fit", t);
            wordZoomFallback();
            try {
                showWordError("تعذر التكبير، رجعت الصفحة لحجمها");
            } catch (Throwable ignored) {
            }
        }
    }

    /**
     * The scale the page is drawn at. One function, used by the gesture, by the settle and by the reading on screen,
     * so the number the app believes and the number it applies cannot differ.
     */
    private float wordZoomScale() {
        return WordZoom.clamp(wordZoomPinch);
    }

    /** The gesture's transform: scale on the layer, and the translation that keeps the anchor point in place. */
    private void wordZoomTransform() {
        if (wordScroll == null || wordZoomBroken) return;
        // The scale and the scroll are the same matrix, so the page grows under the fingers with the point between
        // them staying where it is, and nothing is measured or laid out.
        wordScroll.setZoomAt(wordZoomScale(), wordPinchFocusX, wordPinchFocusY);
    }


    /** Width in dp for the text on a page: the phone's width less the Word view's margin and the page's own margins. */
    /**
     * The page of the section a block belongs to. A section may set its own margins, so a block is laid out in the
     * column of its own section and not in the first section's: a section that narrows its margins has a wider text
     * column, and lines break there where the file breaks them.
     */
    /** The section one block belongs to, or -1 when the file gives none. */
    private int wordSectionOf(int block) {
        if (docx != null && block >= 0 && block < docx.blocks.size()) return docx.blocks.get(block).section;
        return -1;
    }

    /**
     * True when this block is the first of a section that carries on from the page before it (a continuous section).
     * The break the paragraph before it wrote is not a page break then: the section's own w:type, written on the
     * sectPr that ends it, is what decides.
     */
    private boolean wordContinuousSectionStart(int block) {
        if (docx == null || block <= 0 || block >= docx.blocks.size()) return false;
        int s = docx.blocks.get(block).section;
        if (s < 0 || s == docx.blocks.get(block - 1).section) return false;
        int last = block;
        while (last + 1 < docx.blocks.size() && docx.blocks.get(last + 1).section == s) last++;
        return !docx.blocks.get(last).sectionBreakAfter;
    }

    /** The text height of one section's page at the zoom, in dp: its own page less its own top and bottom margins. */
    private double wordSectionTextDp(int section) {
        DocxReader.Page p = null;
        if (docx != null && docx.sectionPages != null && section >= 0 && section < docx.sectionPages.size()) {
            p = docx.sectionPages.get(section);
        }
        if (p == null) p = wordSheetPage == null ? DocxReader.Page.standard() : wordSheetPage;
        return WordLayout.textHeightDp(p.heightTw, p.topTw, p.bottomTw) * wordZoom;
    }

    private DocxReader.Page wordSectionPage(int block) {
        if (docx == null) return wordSheetPage;
        if (block >= 0 && block < docx.blocks.size()) {
            int section = docx.blocks.get(block).section;
            if (section >= 0 && section < docx.sectionPages.size()) return docx.sectionPages.get(section);
        }
        return wordSheetPage;
    }

    /** The page of the section a page's blocks belong to, for the sheet that holds them. */
    private DocxReader.Page wordSectionPage(java.util.List<int[]> segs) {
        if (segs != null) {
            for (int[] seg : segs) {
                if (seg == null || seg.length == 0) continue;
                if (seg[0] >= 0 && docx != null && seg[0] < docx.blocks.size()) return wordSectionPage(seg[0]);
            }
        }
        return wordSheetPage;
    }

    /** The section a page belongs to, from the first block it shows; -1 when the file does not say. */
    private int wordSectionIndex(java.util.List<int[]> segs) {
        if (segs != null && docx != null) {
            for (int[] seg : segs) {
                if (seg == null || seg.length == 0) continue;
                if (seg[0] >= 0 && seg[0] < docx.blocks.size()) return docx.blocks.get(seg[0]).section;
            }
        }
        return -1;
    }

    private int wordContentDp(DocxReader.Page page) {
        DocxReader.Page p = page == null ? DocxReader.Page.standard() : page;
        // The file's text column, in points, at the view's zoom: the page is the file's page, so its column is the
        // file's column and the lines break where Word breaks them.
        float z = wordZoom > 0 ? wordZoom : 1f;
        // One rule with the page's own width: the column is the page less its two side margins, so a table or a note
        // measured here is exactly as wide as the text the page wraps.
        return WordPageWidth.columnDp(p.widthTw / 20f, p.leftTw / 20f, p.rightTw / 20f, z);
    }

    /**
     * Column widths in dp for a table: the file's own proportions, but no column narrower than the longest word it
     * holds, so a cell never cuts its text off at the side.
     */
    private int[] wordColumns(List<List<String>> rows, List<Integer> twips, int cols, int contentDp) {
        // One builder, shared with the harness: the widths the phone lays a row out with are the widths a test measures.
        final TextPaint paint = new TextPaint(Paint.ANTI_ALIAS_FLAG);
        final float density = getResources().getDisplayMetrics().density;
        paint.setTextSize(TypedValue.applyDimension(TypedValue.COMPLEX_UNIT_DIP, 14 * wordZoom,
                getResources().getDisplayMetrics()));
        int pad = 2 * Math.max(1, Math.round(6 * wordZoom)) + 2;
        // Never wider than the text column it sits in: a table the file makes a few pixels wider - a column floor
        // lifting a narrow column, or the last column rounding up - makes the box that holds the table wider than the
        // page, and a page whose content is wider than the page is drawn edge to edge with no margin.
        return WordTableViews.fitToColumnPx(
                WordTableViews.columns(rows, twips, cols, contentDp, word -> paint.measureText(word) / density, pad),
                contentDp, density);
    }

    /** A text of the Word view took the caret: the text that had it before drops its caret, and so does every text after Select all. */
    private void claimRead(ReadText who) {
        if (wordAllSelected) {
            wordAllSelected = false;
            List<ReadText> texts = new ArrayList<>();
            collectWordTexts(wordText, texts);
            for (ReadText t : texts) {
                if (t != who) t.clearCaret();
            }
        }
        if (readActive != null && readActive != who) readActive.clearCaret();
        readActive = who;
    }

    /** Every text of the Word view, in reading order, the texts inside tables included. */
    private void collectWordTexts(View v, List<ReadText> out) {
        if (v instanceof ReadText) out.add((ReadText) v);
        if (v instanceof ViewGroup) {
            ViewGroup g = (ViewGroup) v;
            for (int i = 0; i < g.getChildCount(); i++) collectWordTexts(g.getChildAt(i), out);
        }
    }

    /**
     * The floating bar of a selection in the Word view: copy, paste (editable copy only) and select all, in one
     * horizontal row with icons, on a white card. It opens above the selection whenever there is room, and under
     * it only when the selection is too near the top of the screen. Copy and select all re-open it on the same
     * selection; paste re-draws the view, which clears the selection.
     */
    private void showWordMenu(final ReadText anchor, final int block, final int row, final int col) {
        if (anchor == null || !anchor.hasSelection()) return;
        final String link = wordBlockLink(block);
        final List<WordMenu.Item> items = WordMenu.items(edit != null, clipboardText() != null, link != null);
        LinearLayout bar = new LinearLayout(this);
        bar.setOrientation(LinearLayout.HORIZONTAL);
        bar.setLayoutDirection(View.LAYOUT_DIRECTION_RTL);
        int pad = dp(4);
        bar.setPadding(pad, pad, pad, pad);
        final PopupWindow popup = new PopupWindow(bar, ViewGroup.LayoutParams.WRAP_CONTENT,
                ViewGroup.LayoutParams.WRAP_CONTENT, false);
        for (final WordMenu.Item item : items) {
            TextView b = new TextView(this);
            b.setText(item.label);
            b.setTextSize(TypedValue.COMPLEX_UNIT_SP, 13);
            b.setTextColor(Color.rgb(0x22, 0x22, 0x22));
            b.setGravity(Gravity.CENTER);
            b.setMinWidth(dp(68));
            int hp = dp(10);
            b.setPadding(hp, dp(6), hp, dp(6));
            b.setCompoundDrawablesWithIntrinsicBounds(null, wordMenuIcon(item.action), null, null);
            b.setCompoundDrawablePadding(dp(3));
            b.setAlpha(item.enabled ? 1f : 0.35f);
            TypedValue tv = new TypedValue();
            if (getTheme().resolveAttribute(android.R.attr.selectableItemBackgroundBorderless, tv, true)
                    && tv.resourceId != 0) {
                b.setBackgroundResource(tv.resourceId);
            }
            if (item.enabled) {
                b.setOnClickListener(v -> {
                    popup.dismiss();
                    switch (item.action) {
                        case COPY:
                            copyWordSelection();
                            ui.post(() -> showWordMenu(anchor, block, row, col));
                            break;
                        case PASTE:
                            pasteWordText(anchor, block, row, col);
                            break;
                        case SELECT_ALL:
                            selectAllWordText();
                            ui.post(() -> showWordMenu(anchor, block, row, col));
                            break;
                        case OPEN_LINK:
                            openWordLink(link);
                            break;
                        default:
                            break;
                    }
                });
            }
            bar.addView(b);
        }
        GradientDrawable bg = new GradientDrawable();
        bg.setColor(Color.WHITE);
        bg.setCornerRadius(dp(14));
        popup.setBackgroundDrawable(bg);
        popup.setOutsideTouchable(true);
        popup.setElevation(dp(8));
        bar.measure(View.MeasureSpec.makeMeasureSpec(0, View.MeasureSpec.UNSPECIFIED),
                View.MeasureSpec.makeMeasureSpec(0, View.MeasureSpec.UNSPECIFIED));
        int pw = bar.getMeasuredWidth();
        int ph = bar.getMeasuredHeight();
        float[] sb = anchor.selectionBounds();
        int[] loc = new int[2];
        anchor.getLocationOnScreen(loc);
        int selTop = sb == null ? loc[1] : loc[1] + Math.round(sb[1]);
        int selBottom = sb == null ? loc[1] + anchor.getHeight() : loc[1] + Math.round(sb[3]);
        int centerX = sb == null ? loc[0] + anchor.getWidth() / 2 : loc[0] + Math.round((sb[0] + sb[2]) / 2f);
        int margin = dp(6);
        int screenW = getResources().getDisplayMetrics().widthPixels;
        int x = Math.max(margin, Math.min(centerX - pw / 2, screenW - pw - margin));
        // Above the selection first; under it only when the bar would leave the screen.
        int y = selTop - ph - margin;
        if (y < margin) y = selBottom + margin;
        popup.showAtLocation(anchor, Gravity.NO_GRAVITY, x, y);
    }

    /** The icon of one item of the selection bar, in the same Tabler outline style as the rest of the app. */
    private Drawable wordMenuIcon(WordMenu.Action action) {
        int res = action == WordMenu.Action.COPY ? R.drawable.tb_copy
                : action == WordMenu.Action.PASTE ? R.drawable.tb_clipboard
                : action == WordMenu.Action.OPEN_LINK ? R.drawable.tb_link
                : R.drawable.tb_select_all;
        return getDrawable(res);
    }

    /** The link target of a paragraph, when it holds one. */
    private String wordBlockLink(int block) {
        if (docx == null || block < 0 || block >= docx.blocks.size()) return null;
        for (DocxReader.Span run : docx.blocks.get(block).spans) {
            String url = run.format.get(WordFormat.LINK_URL);
            if (url != null && !url.isEmpty()) return url;
        }
        return null;
    }

    /** Opens a link of the text in a browser. Only web and mail links go out; anything else is refused. */
    private void openWordLink(String url) {
        if (url == null) return;
        String u = url.trim();
        if (u.isEmpty()) return;
        if (!u.contains("://") && !u.startsWith("mailto:")) u = "https://" + u;
        String low = u.toLowerCase(Locale.ROOT);
        if (!low.startsWith("https://") && !low.startsWith("http://") && !low.startsWith("mailto:")) {
            showWordError("تعذر فتح الرابط.");
            return;
        }
        try {
            startActivity(new Intent(Intent.ACTION_VIEW, Uri.parse(u)));
        } catch (RuntimeException e) {
            showWordError("تعذر فتح الرابط.");
        }
    }

    /** Copies the selected Word text to the clipboard: every selected part, one per line. Never changes the file. */
    private void copyWordSelection() {
        List<ReadText> texts = new ArrayList<>();
        collectWordTexts(wordText, texts);
        List<String> parts = new ArrayList<>();
        for (ReadText t : texts) {
            if (t.hasSelection()) parts.add(t.selectedText());
        }
        String s = WordText.joinParts(parts);
        if (s.isEmpty()) {
            showWordError(WordMenu.NOTHING_SELECTED);
            return;
        }
        ClipboardManager cm = (ClipboardManager) getSystemService(Context.CLIPBOARD_SERVICE);
        if (cm == null) {
            showWordError("تعذر الوصول إلى الحافظة.");
            return;
        }
        cm.setPrimaryClip(ClipData.newPlainText("word", s));
        Toast.makeText(this, WordMenu.COPIED, Toast.LENGTH_SHORT).show();
    }

    /** The text on the clipboard, or null when it holds no text. */
    private String clipboardText() {
        ClipboardManager cm = (ClipboardManager) getSystemService(Context.CLIPBOARD_SERVICE);
        if (cm == null || !cm.hasPrimaryClip()) return null;
        ClipData cd = cm.getPrimaryClip();
        if (cd == null || cd.getItemCount() == 0) return null;
        CharSequence cs = cd.getItemAt(0).coerceToText(this);
        return cs == null || cs.length() == 0 ? null : cs.toString();
    }

    /** Select all: every text of the Word view is shown as selected. The next tap or long press clears it. */
    private void selectAllWordText() {
        List<ReadText> texts = new ArrayList<>();
        collectWordTexts(wordText, texts);
        for (ReadText t : texts) t.selectWhole();
        readActive = null;
        wordAllSelected = true;
    }

    /**
     * Paste into the editable copy: the clipboard text replaces the selected part of the paragraph or cell where the
     * dropdown opened, or goes in at the caret. With Select all, only that paragraph or cell is replaced.
     */
    private void pasteWordText(ReadText anchor, int block, int row, int col) {
        if (edit == null) return;
        String clip = clipboardText();
        if (clip == null) {
            showWordError(WordMenu.CLIPBOARD_EMPTY);
            return;
        }
        int[] r = anchor.insertRange();
        try {
            if (row < 0) {
                String body = edit.paragraphText(block);
                // The shown text starts with the list marker, which is not in the file: the offsets shift by its length.
                int shift = Math.max(0, anchor.getText().length() - body.length());
                edit.setParagraphText(block, WordText.replaceRange(body, r[0] - shift, r[1] - shift, clip));
            } else {
                String cur = edit.tableRows(block).get(row).get(col);
                edit.setCellText(block, row, col, WordText.replaceRange(cur, r[0], r[1], clip));
            }
            wordChanged();
            Toast.makeText(this, WordMenu.PASTED, Toast.LENGTH_SHORT).show();
        } catch (DocxEdit.EditException e) {
            showWordError(e.getMessage());
        } catch (IndexOutOfBoundsException e) {
            showWordError("لا يمكن تعديل هذه الخلية هنا.");
        }
    }

    /** Shows a plain reason for a Word change that did not work. */
    private void showWordError(String msg) {
        Toast.makeText(this, msg, Toast.LENGTH_LONG).show();
    }

    /** Re-draws the editable Word view and the undo button after a change. */
    private void wordChanged() {
        // The reading place survives the edit. The pages are built again from the copy, and the rebuilt page is a new
        // view with its own top, so without this the reader was thrown back to page one on every tap: the pages
        // flashed, and the paragraph he had just changed was somewhere below the top of the screen.
        final int keepY = wordScroll == null ? -1 : wordScroll.pageScrollY();
        wordKeepScrollY = keepY;
        final int keepDocH = wordScroll == null ? 0 : wordScroll.getDocumentHeight();
        final int keepBlock = wordTarget.block();
        final int keepRow = wordTarget.row();
        final int keepCol = wordTarget.col();
        refreshWordLayout();
        renderWordEdit(displayName(openedUri));
        updateHistoryButtons();
        if (WordBar.hasTarget(wordTarget) || keepBlock >= 0) pickBlock(keepBlock, keepRow, keepCol);
        if (keepY > 0 && wordScroll != null) {
            // The rebuilt pages are shorter until they are measured, and a scroll is clamped to the document height.
            // Keeping the height the page had means the offset never clamps to the top, so the reader sees the text
            // change and nothing else: no flick to page one and back.
            int viewH = wordScroll.getHeight() > 0 ? wordScroll.getHeight()
                    : getResources().getDisplayMetrics().heightPixels;
            wordScroll.setDocumentSize(wordScroll.getDocumentWidth(), Math.max(keepDocH, keepY + viewH));
            // Now, and again once the new pages have their heights: a scroll asked for before the pages are measured
            // is clamped to the height the view still has from the old ones.
            wordScroll.scrollTo(0, keepY);
            wordScroll.post(() -> wordScroll.scrollTo(0, keepY));
            wordScroll.postDelayed(() -> wordScroll.scrollTo(0, keepY), 120);
            wordScroll.postDelayed(() -> wordScroll.scrollTo(0, keepY), 400);
        }
        if (wordScroll != null) {
            wordScroll.postDelayed(() -> wordDiag("E500 " + wordScroll.pageScrollY()
                    + " h " + wordScroll.getDocumentHeight()), 500);
        }
        watchKeyboard();
        wordDiag("Ec " + (wordText == null ? -1 : wordText.getChildCount()));
        wordDiag("E off " + keepY + "->" + (wordScroll == null ? -1 : wordScroll.pageScrollY())
                + " h " + keepDocH + "->" + (wordScroll == null ? -1 : wordScroll.getDocumentHeight())
                + " pages " + wordPageTotal);
    }

    /**
     * Reads the copy as it is now, so the view draws its marks (bold, italic, size and so on) and its layout from the
     * edited text. Without this the view keeps the file as it was opened and an edit does not show until reopening.
     * When the copy cannot be read, the earlier layout stays.
     */
    private void refreshWordLayout() {
        if (edit == null) return;
        try {
            docx = DocxReader.read(edit.toBytes());
        } catch (IOException | RuntimeException e) {
            // Keep the layout already shown.
        }
    }

    /** Opens the system picker for PNG or JPEG pictures. The picker needs no permission of this app. */
    private void pickWordPicture() {
        if (edit == null) return;
        if (!WordBar.hasTarget(wordTarget)) {
            Toast.makeText(this, WordBar.PICK_FIRST, Toast.LENGTH_LONG).show();
            return;
        }
        if (WordBar.isCell(wordTarget)) {
            Toast.makeText(this, "الصورة توضع في فقرة، اضغط على فقرة أولا", Toast.LENGTH_LONG).show();
            return;
        }
        Intent i = new Intent(Intent.ACTION_OPEN_DOCUMENT);
        i.addCategory(Intent.CATEGORY_OPENABLE);
        i.setType("image/*");
        i.putExtra(Intent.EXTRA_MIME_TYPES, new String[]{"image/png", "image/jpeg"});
        startActivityForResult(i, REQ_PICTURE);
    }

    /** Reads the picked picture on a background thread, then puts it into the copy at the paragraph last tapped. */
    private void pictureChosen(final Uri picked) {
        final int at = wordTarget.block();
        new Thread(() -> {
            byte[] img = null;
            String err = null;
            try {
                img = readUpTo(picked, DocxEdit.MAX_PICTURE_BYTES);
                if (img == null) err = DocxEdit.MSG_PICTURE_BIG;
            } catch (IOException | RuntimeException e) {
                err = DocxEdit.MSG_PICTURE_BROKEN;
            }
            final byte[] data = img;
            final String fail = err;
            ui.post(() -> {
                if (edit == null) return;
                if (fail != null) {
                    showWordError(fail);
                    return;
                }
                try {
                    wordTarget.tap(edit.insertPicture(at, data), -1, -1);
                    wordChanged();
                } catch (DocxEdit.EditException e) {
                    showWordError(e.getMessage());
                }
            });
        }).start();
    }

    /** The bytes of a picked file, or null when it is bigger than the limit. Reads at most one byte over the limit. */
    private byte[] readUpTo(Uri uri, long limit) throws IOException {
        try (InputStream in = getContentResolver().openInputStream(uri)) {
            if (in == null) throw new IOException("no stream");
            ByteArrayOutputStream bo = new ByteArrayOutputStream();
            byte[] buf = new byte[8192];
            long total = 0;
            int n;
            while ((n = in.read(buf)) > 0) {
                total += n;
                if (total > limit) return null;
                bo.write(buf, 0, n);
            }
            return bo.toByteArray();
        }
    }

    /** A paragraph or cell took the caret or a selection: the Word bar's edit buttons act on it from now on. Never changes the file. */
    private void pickBlock(int block, int row, int col) {
        wordTarget.tap(block, row, col);
        updateWordBar();
    }

    /** Drops the chosen block when the copy no longer has it, for example after its paragraph or row was deleted. */
    private void keepTargetInFile() {
        if (edit != null) wordTarget.keepWithin(edit.blockCount());
    }

    /** The Word bar's edit buttons: shown only for the editable copy, faded until a paragraph or cell is chosen. */
    private void updateWordBar() {
        boolean has = WordBar.hasTarget(wordTarget);
        boolean cell = WordBar.isCell(wordTarget);
        for (WordBar.Action a : WordBar.Action.values()) {
            TextView b = wordEditBtns[a.ordinal()];
            if (b == null) continue;
            b.setText(WordBar.label(a, cell));
            b.setAlpha(WordBar.alpha(has));
            b.setVisibility(edit == null ? View.GONE : View.VISIBLE);
        }
        if (wordSearchBtn != null) wordSearchBtn.setVisibility(edit == null ? View.GONE : View.VISIBLE);
    }

    /** The icon of an edit button. The same icon serves a paragraph and a table cell. */
    private int wordBarIcon(WordBar.Action a) {
        switch (a) {
            case EDIT:
            default: return R.drawable.tb_pencil;
        }
    }

    /** An edit button of the Word bar: acts on the paragraph or cell last taken, and asks for a pick when there is none. */
    private void wordAction(WordBar.Action a) {
        if (edit == null) return;
        if (!WordBar.hasTarget(wordTarget)) {
            Toast.makeText(this, WordBar.PICK_FIRST, Toast.LENGTH_LONG).show();
            return;
        }
        final int block = wordTarget.block();
        final int row = wordTarget.row();
        final int col = wordTarget.col();
        final boolean cell = WordBar.isCell(wordTarget);
        try {
            switch (a) {
                case EDIT:
                    if (cell) {
                        String cur = edit.tableRows(block).get(row).get(col);
                        wordTextDialog("تعديل الخلية", cur, text -> edit.setCellText(block, row, col, text));
                    } else {
                        wordTextDialog("تعديل الفقرة", edit.paragraphText(block), text -> edit.setParagraphText(block, text));
                    }
                    break;
                default:
                    break;
            }
        } catch (DocxEdit.EditException e) {
            showWordError(e.getMessage());
        } catch (IndexOutOfBoundsException e) {
            showWordError("لا يمكن تعديل هذه الخلية هنا.");
        }
    }

    /** Receives the typed text of a dialog; may refuse it. */
    private interface WordSave {
        void save(String text) throws DocxEdit.EditException;
    }

    /** A plain text box with the current text; OK hands the typed text to save and redraws the Word view. */
    private void wordTextDialog(String title, String current, final WordSave save) {
        final EditText input = new EditText(this);
        input.setText(current);
        input.setTextDirection(View.TEXT_DIRECTION_FIRST_STRONG);
        input.setMinLines(2);
        roundedBuilder()
                .setTitle(title)
                .setView(input)
                .setPositiveButton("حفظ", (d, which) -> {
                    try {
                        save.save(input.getText().toString());
                        wordChanged();
                    } catch (DocxEdit.EditException e) {
                        showWordError(e.getMessage());
                    }
                })
                .setNegativeButton("إلغاء", null)
                .show();
    }

    /** A paragraph of a Word file: headings are larger and bold; bold and italic are kept as in the file. */
    /** The dots that lead a table of contents entry across to its page number. */
    private static final String LEADER_DOTS = "\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7"
            + "\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7"
            + "\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7"
            + "\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7"
            + "\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7\u00b7";

    /**
     * An entry of a table of contents: its title, a line of dots, and its page number at the far side of the column, as
     * Word and the desktop show it. The title keeps the paragraph's own formatting and stays selectable; the number
     * sits at the end the paragraph reads towards, so a right-to-left entry keeps its number on the left.
     */
    private View wordTocEntry(DocxReader.Block b) {
        String text = b.text;
        int tab = text.lastIndexOf('\t');
        String title = text.substring(0, tab);
        String number = text.substring(tab + 1).trim();
        Map<String, String> para = b.para == null ? Collections.<String, String>emptyMap() : b.para;
        boolean rtl = "1".equals(para.get(WordFormat.BIDI));
        float sp = (b.sizeHalfPt > 0 ? b.sizeHalfPt / 2f : 16) * wordZoom;
        LinearLayout row = new LinearLayout(this);
        row.setOrientation(LinearLayout.HORIZONTAL);
        row.setBaselineAligned(true);
        row.setLayoutDirection(rtl ? View.LAYOUT_DIRECTION_RTL : View.LAYOUT_DIRECTION_LTR);
        ReadText t = wordParagraph(title, b);
        t.setOnSelected(() -> showWordMenu(t, -1, -1, -1));
        row.addView(t, new LinearLayout.LayoutParams(ViewGroup.LayoutParams.WRAP_CONTENT,
                ViewGroup.LayoutParams.WRAP_CONTENT));
        TextView dots = new TextView(this);
        dots.setText(LEADER_DOTS);
        dots.setSingleLine(true);
        dots.setEllipsize(TextUtils.TruncateAt.END);
        dots.setTextSize(TypedValue.COMPLEX_UNIT_DIP, Math.max(8f, sp * 0.8f));
        dots.setTextColor(tone(MUTED_TEXT));
        dots.setPadding(dp(2), 0, dp(2), 0);
        row.addView(dots, new LinearLayout.LayoutParams(0, ViewGroup.LayoutParams.WRAP_CONTENT, 1f));
        TextView page = new TextView(this);
        page.setText(number);
        page.setTextSize(TypedValue.COMPLEX_UNIT_DIP, sp);
        page.setTextColor(wordInk());
        page.setTypeface(Typeface.DEFAULT, b.bold ? Typeface.BOLD : Typeface.NORMAL);
        page.setPadding(dp(2), 0, dp(2), 0);
        row.addView(page, new LinearLayout.LayoutParams(ViewGroup.LayoutParams.WRAP_CONTENT,
                ViewGroup.LayoutParams.WRAP_CONTENT));
        return row;
    }

    /**
     * Word drops the space before a paragraph that opens a page, so a page never begins with a paragraph gap. The
     * measure that decided the pages still counts it, which only makes the pages break earlier than Word's, never later.
     */
    private static void dropTopSpacing(View v) {
        v.setPadding(v.getPaddingLeft(), 0, v.getPaddingRight(), v.getPaddingBottom());
    }

    /** The paragraph builder's view of this screen: the zoom, the ink, the colours and the width it draws into. */
    private final WordPageText.Host wordHost = new WordPageText.Host() {
        @Override public float zoom() { return wordZoom; }
        @Override public int ink() { return wordInk(); }
        @Override public Integer colour(String hex) { return wordColour(hex); }
        @Override public float pt(String value, float fallback) { return wordPt(value, fallback); }
        @Override public int dp(int value) { return MainActivity.this.dp(value); }
        @Override public int contentDp() { return wordContentDp(wordSheetPage); }
        @Override public int tabStep() { return defaultTabTw; }
        @Override public void lastTextPx(float px) { }
        @Override public Typeface face() { return null; }
    };

    /** The block whose text is this text and which carries a formula, or null when no such block exists. */
    private DocxReader.Block wordMathBlockForText(String text) {
        if (docx == null || text == null || text.isEmpty()) return null;
        for (DocxReader.Block b : docx.blocks) {
            if (b == null || b.spans == null || !text.equals(b.text)) continue;
            for (DocxReader.Span sp : b.spans) if (sp.math != null) return b;
        }
        return null;
    }

    private ReadText wordParagraph(String text, DocxReader.Block b) {
        return WordPageText.build(this, this::claimRead, wordHost, text, b);
    }



    /** A size in points from the file, or the fallback when it is missing or out of a sane range. */
    private static float wordPt(String s, float fallback) {
        if (s == null) return fallback;
        try {
            float v = Float.parseFloat(s);
            return v > 0 && v < 2000 ? v : fallback;
        } catch (NumberFormatException e) {
            return fallback;
        }
    }

    /** A six digit colour from the file as an Android colour, or null for none. Applied as the file gives it. */
    private Integer wordColour(String hex) {
        String h = WordFormat.hex(hex);
        if (h == null) return null;
        try {
            return Color.parseColor("#" + h);
        } catch (IllegalArgumentException e) {
            return null;
        }
    }

    private void addRunSpans(SpannableString s, int off, DocxReader.Span run, float paraPt) {
        WordPageText.addRunSpans(wordHost, s, off, run, paraPt);
    }

    /**
     * A table of a Word file as rows of cells with a thin border, each column as wide as widths (in dp) says. Short rows
     * are padded, so the columns line up.
     */
    private View wordTable(List<List<String>> rows, int cols, final int tbl, final int[] widths,
            List<List<Integer>> spans, DocxReader.TableLook look, final int rowBase,
            List<List<List<DocxImages.Picture>>> cellPics) {
        WordTableGrid table = new WordTableGrid(this);
        table.setOrientation(LinearLayout.VERTICAL);
        table.setPadding(0, dp(6), 0, dp(6));
        // The grid the table draws once over its cells: the widest line any cell asks for, its colour, and whether any
        // cell asks for one at all. A file that turns every border off draws none.
        int gridHalfPt = 0;
        String gridColourHex = look == null ? null : look.border;
        boolean anyBorder = look == null;
        for (int ri = 0; ri < rows.size(); ri++) {
            List<String> r = rows.get(ri);
            final int row = rowBase + ri;
            LinearLayout line = new LinearLayout(this);
            line.setOrientation(LinearLayout.HORIZONTAL);
            // Rows line up by their box, not by a text baseline: a cell that wraps to two lines keeps its own height.
            line.setBaselineAligned(false);
            // With spans, each child cell is one view as wide as the grid columns it spans. Without, every row is
            // padded to the same number of columns.
            // The row's cell widths come from the shared builder, so the row the phone lays out is the row a test
            // measures: the sum of the grid columns a cell spans, or one column per cell.
            int[] cellDp = WordTableViews.rowWidths(widths,
                    spans == null ? null : spans.get(ri), spans == null ? Math.max(cols, r.size()) : r.size());
            int n = cellDp.length;
            // A table the file lays out right to left shows its first column on the right, as Word does.
            boolean rtl = look != null && look.rtl;
            for (int ii = 0; ii < n; ii++) {
                final int col = rtl ? n - 1 - ii : ii;
                ReadText cell = new ReadText(this, this::claimRead);
                cell.setText(col < r.size() ? r.get(col) : "");
                if (tbl >= 0) {
                    cell.setOnTake(() -> pickBlock(tbl, row, col));
                    cell.setTag(new int[] {tbl, row, col});
                }
                cell.setOnSelected(() -> showWordMenu(cell, tbl, row, col));
                cell.setTextSize(TypedValue.COMPLEX_UNIT_DIP, 14 * wordZoom);
                cell.setTextColor(wordInk());
                // The cell reads the way the table does: its first column stands on the right in a right-to-left table,
                // so the words in it start at the cell's right edge, as Word draws them.
                cell.setTextDirection(rtl ? View.TEXT_DIRECTION_RTL : View.TEXT_DIRECTION_LTR);
                cell.setGravity((rtl ? android.view.Gravity.RIGHT : android.view.Gravity.LEFT)
                        | android.view.Gravity.CENTER_VERTICAL);
                cell.setPadding(cellPadX(), cellPadY(), cellPadX(), cellPadY());
                GradientDrawable border = new GradientDrawable();
                String fill = look == null ? null : look.fill(ri, col);
                border.setColor(fill == null ? tone(Color.WHITE) : Color.parseColor("#" + fill));
                // Automatic text colour reads against the cell's fill, light on a dark one, as Word does.
                if (fill != null) cell.setTextColor(WordPaper.textOn(Color.parseColor("#" + fill)));
                // A table or cell the file marks borderless draws no grid, and the grid takes the file's colour.
                boolean noBorder = look != null && (look.none || look.borderless(ri, col));
                // A table style can give a cell its own grid colour, as Word paints a banded or a header row.
                String cellLine = look == null ? null : look.line(ri, col);
                if (cellLine == null && look != null) cellLine = look.border;
                int gridLine = cellLine != null ? Color.parseColor("#" + cellLine) : tone(RULE_GREY);
                // The line is as thick as the file says: half points at the view's zoom and the phone's density, never
                // thinner than a pixel. A fixed one dp drew every grid three times Word's half point line on a phone.
                int halfPt = look == null ? 4 : look.lineHalfPt(ri, col);
                // The grid is drawn once by the table over its cells, so a cell paints only its fill: two cells that
                // meet share one line instead of drawing two side by side.
                border.setStroke(0, gridLine);
                if (!noBorder) {
                    anyBorder = true;
                    gridHalfPt = Math.max(gridHalfPt, halfPt);
                    if (cellLine != null) gridColourHex = cellLine;
                }
                cell.setBackground(border);
                int w = cellDp[col];
                List<DocxImages.Picture> pics = cellPics == null || ri >= cellPics.size()
                        || col >= cellPics.get(ri).size() ? null : cellPics.get(ri).get(col);
                if (pics == null || pics.isEmpty()) {
                    line.addView(cell, new LinearLayout.LayoutParams(dp(w), LinearLayout.LayoutParams.WRAP_CONTENT));
                    continue;
                }
                // A cell with pictures keeps its border on a box that holds the text and the pictures under it, so a
                // picture in a table cell shows inside the cell as Word shows it. The text keeps its own inset; the
                // pictures sit from the cell's own edge, which is where the file measures a cell-relative offset.
                LinearLayout cellBox = new LinearLayout(this);
                cellBox.setOrientation(LinearLayout.VERTICAL);
                cellBox.setBackground(border);
                LinearLayout textBox = new LinearLayout(this);
                textBox.setOrientation(LinearLayout.VERTICAL);
                textBox.setPadding(cellPadX(), cellPadY(), cellPadX(), cellPadY());
                cell.setBackground(null);
                cell.setPadding(0, 0, 0, 0);
                textBox.addView(cell, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT,
                        LinearLayout.LayoutParams.WRAP_CONTENT));
                cellBox.addView(textBox, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT,
                        LinearLayout.LayoutParams.WRAP_CONTENT));
                addWordPictures(cellBox, pics, Math.max(20, w - 2), WordFormat.LEFT, -1);
                line.addView(cellBox, new LinearLayout.LayoutParams(dp(w),
                        LinearLayout.LayoutParams.WRAP_CONTENT));
            }
            // Word draws every cell of a row as tall as the tallest cell in it, so a cell whose text wraps leaves no
            // white gap beside a cell that does not.
            line.measure(android.view.View.MeasureSpec.makeMeasureSpec(0, android.view.View.MeasureSpec.UNSPECIFIED),
                    android.view.View.MeasureSpec.makeMeasureSpec(0, android.view.View.MeasureSpec.UNSPECIFIED));
            int rowHeight = line.getMeasuredHeight();
            for (int k = 0; k < line.getChildCount(); k++) {
                android.view.View child = line.getChildAt(k);
                android.view.ViewGroup.LayoutParams lp = child.getLayoutParams();
                if (lp != null) {
                    lp.height = rowHeight;
                    child.setLayoutParams(lp);
                }
            }
            table.addView(line);
        }
        if (anyBorder) {
            // w:sz counts eighths of a point, so a cell that says 4 asks for half a point: at the zoom and the
            // density that is a fraction of a pixel, and one whole pixel is what Word's hairline comes to on a phone.
            int eighthPt = gridHalfPt > 0 ? gridHalfPt : 4;
            int strokePx = Math.max(1, Math.round(eighthPt / 8f * wordZoom
                    * getResources().getDisplayMetrics().density));
            int colour = tone(RULE_GREY);
            if (gridColourHex != null) {
                try {
                    colour = Color.parseColor("#" + gridColourHex);
                } catch (IllegalArgumentException ignored) {
                    // A colour the file writes badly keeps the default line.
                }
            }
            table.setGrid(strokePx, colour);
        }
        HorizontalScrollView scroll = new HorizontalScrollView(this);
        scroll.addView(table);
        return scroll;
    }

    /**
     * A Word table as the view shows it. The cells take the grid columns they span when the spans still match the
     * rows, and each cell keeps its child cell index, which editing uses. Otherwise each row shows one column per cell.
     */
    private View wordTableView(List<List<String>> rows, int cols, List<List<Integer>> spans, int tbl,
            List<Integer> twips, int contentDp, DocxReader.TableLook look) {
        return wordTableView(rows, cols, spans, tbl, twips, contentDp, look, 0, null);
    }

    /** The same table, with the cell tags offset by rowBase, for a part of a table a page break cuts. */
    private View wordTableView(List<List<String>> rows, int cols, List<List<Integer>> spans, int tbl,
            List<Integer> twips, int contentDp, DocxReader.TableLook look, int rowBase) {
        return wordTableView(rows, cols, spans, tbl, twips, contentDp, look, rowBase, null);
    }

    /** The same table with the pictures its cells hold, drawn inside the cells. */
    private View wordTableView(List<List<String>> rows, int cols, List<List<Integer>> spans, int tbl,
            List<Integer> twips, int contentDp, DocxReader.TableLook look, int rowBase,
            List<List<List<DocxImages.Picture>>> cellPics) {
        if (WordLayout.spansFit(rows, spans)) {
            int grid = WordLayout.gridColumns(spans);
            return wordTable(rows, grid, tbl, wordColumns(rows, twips, grid, contentDp), spans, look, rowBase,
                    cellPics);
        }
        return wordTable(rows, cols, tbl, wordColumns(rows, twips, cols, contentDp), null, look, rowBase,
                cellPics);
    }

    /** The side inset of a table cell, in dp: it shrinks with the zoom so a narrow column keeps room for its word. */
    private int cellPadX() {
        return Math.max(1, Math.round(6 * wordZoom));
    }

    /** The top and bottom inset of a table cell, in dp. */
    private int cellPadY() {
        return Math.max(1, Math.round(4 * wordZoom));
    }

    /** Puts the new workbook on the screen in place of the current one. */
    private void showWorkbook(Workbook w, Uri uri) {
        docx = null;
        edit = null;
        loadedSheet = -1;
        wb = w;
        openedUri = readFrom;
        history.clear();
        looks.clear();
        mode.reset();
        if (findPanel != null) findPanel.setVisibility(View.GONE);
        applyMode();
        updateReplaceRow();
        updateHistoryButtons();
        buildTabs();
        selectSheet(0);
        copyName = null;
        lastCopy = null;
        String shown = displayName(openedUri);
        recordRecent(uri, shown);
        useGridWeight();
        showScreen();
        setBarTitle(shown);
    }

    /**
     * Shows the right bar and the right value bar for the mode. In view mode the value bar is read-only:
     * the value bar cannot take focus or show the keyboard.
     */
    private void applyMode() {
        boolean editing = mode.isEditing();
        boolean word = wordNow();
        editRow.setVisibility(editing && !word ? View.VISIBLE : View.GONE);
        viewRow.setVisibility(editing || word ? View.GONE : View.VISIBLE);
        wordRow.setVisibility(word ? View.VISIBLE : View.GONE);
        // The deck's own bar is built and ready, but which buttons it carries is the member's call, so a deck keeps
        // the bar it has today until he says. One line here turns it on.
        if (deckRow != null) deckRow.setVisibility(View.GONE);
        // The edit surface carries its own bottom bar, so the deck's floating bar goes away while it is up:
        // one bar on the screen at a time, never the two drawn over each other.
        boolean editSurfaceUp = slideEditScreen != null && slideEditScreen.getVisibility() == View.VISIBLE;
        if (floating != null) {
            floating.setVisibility(editSurfaceUp ? View.GONE : View.VISIBLE);
            applyEndRoom();
        }
        updateWordBar();
        valueBox.setFocusable(editing);
        valueBox.setFocusableInTouchMode(editing);
        valueBox.setCursorVisible(editing);
        if (!editing) {
            valueBox.clearFocus();
            hideKeyboard();
        }
        updateHistoryButtons();
        refreshValueBar();
        updateReplaceRow();
        // Every mode change draws the grid again, so view mode never keeps an old or empty picture.
        if (!word && RedrawRule.mustRedraw(RedrawRule.Trigger.MODE_CHANGED)) grid.redraw();
    }

    /** The replace row shows only in edit mode, and only while the search row is open. */
    private void updateReplaceRow() {
        boolean show = findPanel != null && findPanel.getVisibility() == View.VISIBLE
                && findTab == 1 && (edit != null || mode.isEditing() || deck != null);
        replaceRow.setVisibility(show ? View.VISIBLE : View.GONE);
        if (findControls != null) findControls.setVisibility(show ? View.VISIBLE : View.GONE);
    }

    /** Puts the selected cell's text in the value bar: raw value when editing, shown content in view mode. */
    private void refreshValueBar() {
        if (wb == null || loadedSheet < 0 || loadedSheet >= wb.sheets.size()) return;
        Workbook.Cell cell = wb.sheets.get(loadedSheet).cell(loadedRow, loadedCol);
        valueBox.setText(mode.isEditing() ? wb.editText(cell) : wb.viewText(cell));
        valueBox.setSelection(valueBox.getText().length());
    }

    /** Edit button, or a tap on the value bar: editing starts and the keyboard opens for the selected cell. */
    private void startEdit() {
        if (wb == null || mode.isEditing()) return;
        mode.startEdit();
        applyMode();
        showInput();
    }

    /** Back button in edit mode: the typed value is saved and the screen goes back to view mode. */
    private void stopEdit() {
        if (!mode.isEditing()) return;
        saveEdit();
        mode.stopEdit();
        applyMode();
    }

    /**
     * The system back button: editing goes back to view mode (as done does), a file open in view mode is closed and
     * the start screen shows, and on the start screen the app is left to the system.
     */
    @Override
    public void onBackPressed() {
        // The search panel is the last thing opened, so back cancels the search before it closes anything else: the
        // words and the results go, the field closes, and he stays on the screen he was on. Without this, back took
        // him to the start page and left the field showing over it.
        if (findPanel != null && findPanel.getVisibility() == View.VISIBLE) {
            searchBox.setText("");
            replaceBox.setText("");
            closeSearch();
            return;
        }
        // Words still in the field are written before anything closes, so back cannot lose a sentence.
        if (slideShow != null && slideShow.getVisibility() == View.VISIBLE) {
            endSlideShow();
            return;
        }
        if (slideEditPh >= 0) {
            commitSlideText();
            return;
        }
        // His layout page is a page of its own: back leaves it and returns to the deck, not to the start screen.
        if (layoutPickerShowing()) {
            hideLayoutPicker();
            return;
        }
        // His edit surface is a screen of its own: back leaves it and puts the deck back as it was, and only the next
        // back leaves the deck. Without this, back fell through to the deck branch and took him out of the app.
        if (slideEditScreen != null && slideEditScreen.getVisibility() == View.VISIBLE) {
            leaveSlideEditScreen();
            return;
        }
        // The tools window is the last thing opened, so it is the first thing back closes: the deck stays exactly where
        // it was, and only a second back leaves the deck.
        if (deck != null && slidePanelOpen) {
            slidePanelOpen = false;
            refreshSlideRibbon();
            return;
        }
        // A deck has no sheet and no page to step back through: back closes it and shows the start screen.
        if (deck != null) {
            deck = null;
            if (slideColumn != null) slideColumn.removeAllViews();
            showScreen();
            status.setText("افتح ملف إكسل");
            return;
        }
        ViewMode.BackAction action = ViewMode.backAction(mode.get(), wb != null || docx != null);
        if (action == ViewMode.BackAction.EDIT_TO_VIEW) stopEdit();
        else if (action == ViewMode.BackAction.VIEW_TO_START) leaveFile();
        else super.onBackPressed();
    }

    /**
     * Back from view mode: the file is closed and the start screen shows. The file stays in the recent list.
     * Unsaved edits are asked about first, the same way as before another file is opened.
     */
    private void leaveFile() {
        if (wb == null && docx == null) return;
        if (edit != null && edit.canUndo()) {
            askUnsavedWord();
            return;
        }
        if (wb == null || !OpenChoice.mustAsk(wb.isDirty())) {
            closeFile();
            return;
        }
        roundedBuilder()
                .setMessage("هناك تعديلات غير محفوظة. ماذا تريد أن تفعل قبل إغلاق الملف؟")
                .setPositiveButton("حفظ أولا", (d, which) -> saveCopyThen(this::closeFile, null))
                .setNeutralButton("تجاهل التعديلات", (d, which) -> closeFile())
                .setNegativeButton("إلغاء", null)
                .show();
    }

    /**
     * The question before closing a Word copy with unsaved edits: save, drop the edits, or stay. His words on the
     * buttons, and the dialog carries the app's rounded corners.
     */
    private AlertDialog askUnsavedWord() {
        return roundedBuilder()
                .setMessage("التعديلات لم تُحفظ. ماذا تريد أن تفعل قبل إغلاق الملف؟")
                .setPositiveButton("حفظ", (d, which) -> {
                    saveWordToAppSpace();
                    closeFile();
                })
                .setNeutralButton("تجاهل التعديلات", (d, which) -> closeFile())
                .setNegativeButton("إلغاء", null)
                .show();
    }

    /** Closes the open file and shows the start screen. The file stays in the recent list. */
    private void closeFile() {
        if (status != null && OPENING_LINE.contentEquals(status.getText())) status.setText("");
        deck = null;
        if (slideColumn != null) slideColumn.removeAllViews();
        if (wb == null && docx == null) return;
        wb = null;
        docx = null;
        edit = null;
        wordBuild = null;
        wordText.removeAllViews();
        clearPageShapes();
        wordSheets.clear();
        openedUri = null;
        copyName = null;
        lastCopy = null;
        loadedSheet = -1;
        history.clear();
        looks.clear();
        mode.reset();
        if (findPanel != null) findPanel.setVisibility(View.GONE);
        applyMode();
        updateReplaceRow();
        useGridWeight();
        refreshStart();
        showScreen();
    }

    private void hideKeyboard() {
        InputMethodManager imm = (InputMethodManager) getSystemService(INPUT_METHOD_SERVICE);
        if (imm != null) imm.hideSoftInputFromWindow(valueBox.getWindowToken(), 0);
        keyboardUp = false;
    }

    /** The colour of every match, and of the one the arrows are on. */
    private int findHitColour() {
        return tone(0xFFFFF3A3);
    }

    private int findCurrentColour() {
        return tone(0xFFFFC400);
    }

    /** Finds every match of what is typed and marks it where it sits in the page. */
    private void refreshFindMarks() {
        if (searchBox != null) searchBox.removeCallbacks(findPending);
        if (findPanel == null || findPanel.getVisibility() != View.VISIBLE) return;
        // The marks of the previous query go first, every one of them. A view that has no hit for the new query is not
        // touched by the marking below, so without this its old marks would stay on the page.
        clearWordMarks();
        findWordViews.clear();
        findHits.clear();
        findCellHits.clear();
        findCellKey = Long.MIN_VALUE;
        findCellHit = -1;
        String q = searchBox == null ? "" : searchBox.getText().toString();
        if (q.trim().isEmpty()) {
            clearFindMarks();
            return;
        }
        if (edit != null) collectWordFind(q);
        else if (wb != null) collectSheetFind(q);
        else if (deck != null) collectDeckFind(q);
        if (findAt < 0 || findAt >= findHits.size()) findAt = findHits.isEmpty() ? -1 : 0;
        applyFindMarks();
        paintFindStates();
    }

    /** Every match on the Word pages, in the order the page shows them. */
    private void collectWordFind(String q) {
        java.util.List<TextView> views = new java.util.ArrayList<>();
        collectTextViews(wordText, views);
        for (TextView tv : views) {
            CharSequence now = tv.getText();
            if (now == null || now.length() == 0) continue;
            java.util.List<FindHits.Hit> hits = FindHits.in(now.toString(), q, false, false);
            for (FindHits.Hit hit : hits) {
                findWordViews.add(tv);
                findHits.add(hit);
            }
        }
    }

    private void collectTextViews(View v, java.util.List<TextView> into) {
        if (v == null) return;
        if (v instanceof TextView) {
            into.add((TextView) v);
            return;
        }
        if (v instanceof android.view.ViewGroup) {
            android.view.ViewGroup g = (android.view.ViewGroup) v;
            for (int i = 0; i < g.getChildCount(); i++) collectTextViews(g.getChildAt(i), into);
        }
    }

    /** Every matching cell of this sheet, in row order so the arrows step the way the sheet reads. */
    private void collectSheetFind(String q) {
        Workbook.Sheet sh = wb.sheets.get(sheetIndex);
        // Only the cells the sheet actually has, never the whole rectangle: a big sheet made every letter of a typed
        // word wait behind a scan of millions of empty places.
        java.util.List<Long> keys = new java.util.ArrayList<>(sh.cells.keySet());
        java.util.Collections.sort(keys);
        for (long key : keys) {
            Workbook.Cell cell = sh.cells.get(key);
            if (cell == null) continue;
            String text = wb.displayText(cell);
            if (text == null || text.isEmpty() || text.indexOf(q) < 0) continue;
            java.util.List<FindHits.Hit> hits = FindHits.in(text, q, false, false);
            if (hits.isEmpty()) continue;
            findCellHits.put(key, hits);
            if (findCellKey == Long.MIN_VALUE) {
                findCellKey = key;
                findCellHit = 0;
            }
        }
    }

    /** Every shape on the deck that holds the text, slide by slide, paragraph by paragraph. */
    private void collectDeckFind(String q) {
        findSlideMarks.clear();
        findSlideSteps.clear();
        findSlideAt = -1;
        if (deck == null || deck.slides == null) return;
        for (int i = 0; i < deck.slides.size(); i++) {
            java.util.List<PptxReader.Box> boxes = deck.slides.get(i).boxes;
            if (boxes == null) continue;
            for (int j = 0; j < boxes.size(); j++) {
                PptxReader.Box box = boxes.get(j);
                if (box.paras == null) continue;
                for (int p = 0; p < box.paras.size(); p++) {
                    String text = deckParaText(box.paras.get(p));
                    // The words of a shape are matched by the search itself, never by a plain compare: a title in
                    // capitals is still a match for the word typed in small letters.
                    if (text.isEmpty()) continue;
                    java.util.List<FindHits.Hit> hits = FindHits.in(text, q, false, false);
                    if (hits.isEmpty()) continue;
                    java.util.Map<Integer, java.util.Map<Integer, java.util.List<FindHits.Hit>>> byBox = findSlideMarks.get(i);
                    if (byBox == null) {
                        byBox = new java.util.HashMap<>();
                        findSlideMarks.put(i, byBox);
                    }
                    java.util.Map<Integer, java.util.List<FindHits.Hit>> byPara = byBox.get(j);
                    if (byPara == null) {
                        byPara = new java.util.HashMap<>();
                        byBox.put(j, byPara);
                    }
                    byPara.put(p, hits);
                    for (int k = 0; k < hits.size(); k++) findSlideSteps.add(new int[]{i, j, p, k});
                }
            }
        }
        if (!findSlideSteps.isEmpty()) findSlideAt = 0;
    }

    /** The words of one paragraph of a shape. */
    private String deckParaText(PptxReader.Para para) {
        StringBuilder out = new StringBuilder();
        if (para.runs == null) return "";
        for (PptxReader.Run run : para.runs) out.append(run.text);
        return out.toString();
    }

    /** Puts the marks on the views that hold the text. */
    private void applyFindMarks() {
        // Word: the marks go on the text as it already is, so the file's own styling stays.
        java.util.Map<TextView, java.util.List<FindHits.Hit>> byView = new java.util.HashMap<>();
        java.util.Map<TextView, Integer> current = new java.util.HashMap<>();
        for (int i = 0; i < findHits.size(); i++) {
            View v = findWordViews.get(i);
            if (!(v instanceof TextView)) continue;
            TextView tv = (TextView) v;
            java.util.List<FindHits.Hit> list = byView.get(tv);
            if (list == null) {
                list = new java.util.ArrayList<>();
                byView.put(tv, list);
            }
            if (i == findAt) current.put(tv, list.size());
            list.add(findHits.get(i));
        }
        for (java.util.Map.Entry<TextView, java.util.List<FindHits.Hit>> e : byView.entrySet()) {
            Integer cur = current.get(e.getKey());
            e.getKey().setText(FindMarks.mark(e.getKey().getText(), e.getValue(),
                    cur == null ? -1 : cur, findHitColour(), findCurrentColour()), TextView.BufferType.SPANNABLE);
        }
        if (grid != null) grid.setFindMarks(findCellHits, findCellKey, findCellHit);
        // Mark all matching slides; only the match selected with the arrows gets the active colour.
        if (slideColumn != null && deck != null) {
            int[] at = findSlideAt >= 0 && findSlideAt < findSlideSteps.size() ? findSlideSteps.get(findSlideAt) : null;
            for (int i = 0; i < slideColumn.getChildCount(); i++) {
                View v = slideColumn.getChildAt(i);
                if (!(v instanceof SlideView)) continue;
                if (at != null && at[0] == i) {
                    ((SlideView) v).setFindMarks(findSlideMarks.get(i), at[1], at[2], at[3]);
                } else {
                    ((SlideView) v).setFindMarks(findSlideMarks.get(i), -1, -1, -1);
                }
            }
        }
    }

    /** Takes the search marks off every view that holds text, and leaves the file's own styling alone. */
    private void clearWordMarks() {
        java.util.List<TextView> views = new java.util.ArrayList<>();
        collectTextViews(wordText, views);
        for (TextView tv : views) {
            CharSequence now = tv.getText();
            if (now == null || now.length() == 0) continue;
            // The copy keeps the file's own styling and drops only the search's marks. It is set back as a spannable,
            // because a text view handed a plain spanned string keeps a copy nothing can change afterwards, and a mark
            // on such a copy can never be taken off.
            tv.setText(FindMarks.clear(new android.text.SpannableStringBuilder(now)),
                    TextView.BufferType.SPANNABLE);
        }
    }

    /** Takes every search mark off the page. */
    private void clearFindMarks() {
        clearWordMarks();
        findWordViews.clear();
        findHits.clear();
        findCellHits.clear();
        findCellKey = Long.MIN_VALUE;
        findCellHit = -1;
        findAt = -1;
        findSlideMarks.clear();
        findSlideSteps.clear();
        findSlideAt = -1;
        if (grid != null) grid.setFindMarks(null, Long.MIN_VALUE, -1);
        if (slideColumn != null) {
            for (int i = 0; i < slideColumn.getChildCount(); i++) {
                View v = slideColumn.getChildAt(i);
                if (v instanceof SlideView) ((SlideView) v).setFindMarks(null, -1, -1, -1);
            }
        }
    }

    /** The height the navigation bar takes, as the last insets reported; 0 before the window has said. */
    private int navigationBarRoom() {
        return Math.max(0, navInsetPx);
    }

    /**
     * The room the end of the content needs so nothing of it stays under the floating bar: the bar's own height, the
     * system navigation bar beneath it, and a small gap. It goes into the scroll range of each viewer rather than
     * painting a band behind the bar, so the last line, the last slide and the last row can all be scrolled clear of
     * it. Hidden bar: only the navigation bar's room, so a screen without the bar is not padded for nothing.
     */
    void applyEndRoom() {
        int bar = floating != null && floating.getVisibility() == View.VISIBLE ? floating.getHeight() : 0;
        int room = bar > 0 ? bar + dp(20) + navigationBarRoom() : navigationBarRoom();
        endRoomPx = room;
        if (grid != null) grid.setBottomRoom(room);
        if (wordText != null && wordText.getPaddingBottom() != room) {
            // The reading screen keeps its room inside the page column, so the desk and the paper still run down
            // behind the bar and only the words stop short of it.
            wordText.setPadding(dp(WordPageFrame.SIDE_DP), dp(WordPageFrame.TOP_DP),
                    dp(WordPageFrame.SIDE_DP), room);
        }
        if (slideColumn != null && slideColumn.getPaddingBottom() != room) {
            // The slides are one column in a scroll view, so the room is a tail on the column: the last slide then
            // comes to rest above the bar instead of under it.
            slideColumn.setPadding(0, 0, 0, room);
        }
    }

    /** The room the last line, slide or row gets, for the harness to read. */
    int endRoomForTest() {
        return endRoomPx;
    }

    /** The bar's height and the navigation bar's, so a report can say what the room is made of. */
    String endRoomPartsForTest() {
        int bar = floating == null || floating.getVisibility() != View.VISIBLE ? 0 : floating.getHeight();
        int slidePad = slideColumn == null ? -1 : slideColumn.getPaddingBottom();
        // The pager knows its own range, which is the column's size through the zoom.
        String slideRange = slideScroll == null ? "none" : slideScroll.rangeForTest();
        return "bar " + bar + " | nav " + navigationBarRoom() + " | gap " + dp(20) + " | room " + endRoomPx
                + " | slidePad " + slidePad + " | slideScroll " + slideRange;
    }

    /**
     * Draws every slide of the open deck at a zoom over its fit to the width. The slides redraw at the new scale and
     * the column takes each one's new height, so the scroll range follows. The end room is the bar's height and the
     * inset, not the slide's scale, so it is left exactly as it is.
     */
    void setDeckScale(float zoom) {
        if (slideColumn == null || deck == null || !(zoom > 0) || Float.isNaN(zoom)) return;
        deckZoom = zoom;
        // The slides keep their laid-out size and are drawn through the zoom, so this only tells them how large they
        // are actually shown, which is the size their pictures are drawn at. Nothing here measures or lays out.
        for (int i = 0; i < slideColumn.getChildCount(); i++) {
            View v = slideColumn.getChildAt(i);
            if (!(v instanceof SlideView)) continue;
            SlideView slide = (SlideView) v;
            slide.setDrawZoom(zoom);
            slide.clearPictureCache();
        }
        if (slideScroll != null) slideScroll.setZoom(zoom);
    }

    /** The room the deck's column keeps under its last slide, for the harness. */
    int deckEndRoomPadForTest() {
        return slideColumn == null ? 0 : slideColumn.getPaddingBottom();
    }

    /** The zoom and what the column made of it, for the harness. */
    String deckScaleForTest() {
        if (slideColumn == null || slideColumn.getChildCount() == 0) return "no deck";
        View first = slideColumn.getChildAt(0);
        int h = first.getLayoutParams() == null ? -1 : first.getLayoutParams().height;
        float slideScale = first instanceof SlideView ? ((SlideView) first).scaleForTest() : -1f;
        int sum = slideColumn.getPaddingTop() + slideColumn.getPaddingBottom();
        for (int i = 0; i < slideColumn.getChildCount(); i++) {
            View child = slideColumn.getChildAt(i);
            ViewGroup.LayoutParams lp = child.getLayoutParams();
            if (lp instanceof LinearLayout.LayoutParams) {
                LinearLayout.LayoutParams llp = (LinearLayout.LayoutParams) lp;
                sum += llp.height + llp.topMargin + llp.bottomMargin;
            }
        }
        return "zoom " + deckZoom + " | fitScale " + deckFitScale + " | slideScale " + slideScale
                + " | firstHeight " + h + " | slides " + slideColumn.getChildCount()
                + " | pad " + slideColumn.getPaddingBottom() + " | lpSum " + sum;
    }

    /**
     * The five numbers that place the last slide against the bar, for the harness: where the last slide's bottom
     * edge lands on screen, where the bar's top edge is, the column's content height, the scrolling view's visible
     * height, and how far it can and does scroll. A wrong layout shows up here as a slide bottom below the bar's top.
     */
    String deckGeometryForTest() {
        if (slideColumn == null || slideScroll == null) return "no deck";
        int n = slideColumn.getChildCount();
        if (n == 0) return "empty column";
        android.view.View last = slideColumn.getChildAt(n - 1);
        int[] scrollAt = new int[2], lastAt = new int[2], barAt = new int[2];
        slideScroll.getLocationOnScreen(scrollAt);
        last.getLocationOnScreen(lastAt);
        int barTop = -1;
        if (floating != null && floating.getVisibility() == View.VISIBLE) {
            floating.getLocationOnScreen(barAt);
            barTop = barAt[1];
        }
        int content = slideColumn.getHeight();
        int viewport = slideScroll.getHeight();
        int max = Math.max(0, content - viewport);
        return "slideBottom " + (lastAt[1] + last.getHeight())
                + " | barTop " + barTop
                + " | columnContent " + content
                + " | scrollViewport " + viewport
                + " | scroll " + slideScroll.contentScrollY() + "/" + max
                + " | scrollTop " + scrollAt[1]
                + " | pad " + slideColumn.getPaddingBottom()
                + " | lastSlideH " + last.getHeight();
    }

    /** Scrolls whichever viewer is open to its very end, for the harness. */
    void scrollToEndForTest() {
        if (screen != null) scrollEveryScrollViewToEnd(screen);
        if (grid != null) grid.scrollToEndForTest();
    }

    private void scrollEveryScrollViewToEnd(View view) {
        if (view instanceof DeckPager) {
            ((DeckPager) view).scrollToEnd();
            return;
        }
        if (view instanceof ScrollView) {
            ((ScrollView) view).fullScroll(View.FOCUS_DOWN);
            return;
        }
        if (!(view instanceof android.view.ViewGroup)) return;
        android.view.ViewGroup group = (android.view.ViewGroup) view;
        for (int i = 0; i < group.getChildCount(); i++) scrollEveryScrollViewToEnd(group.getChildAt(i));
    }

    /** His rounded field: a light box with a thin blue edge, the same for both fields of the panel. */
    private GradientDrawable fieldBox() {
        GradientDrawable d = new GradientDrawable();
        d.setColor(tone(0xFFF1F3F4));
        d.setCornerRadius(dp(10));
        d.setStroke(dp(1), tone(0xFF7BAAF7));
        return d;
    }

    /**
     * The box of one of the panel's controls in its two states: the full colour when it works, a pale one when it does
     * not, so a working control can never be mistaken for a faded one.
     */
    private GradientDrawable stateBox(boolean on) {
        GradientDrawable d = new GradientDrawable();
        // Working: a bright, luminous blue. Not working: a dull grey, with no colour of its own at all.
        d.setColor(on ? FIND_ON_BLUE : tone(0xFFE8E8E8));
        d.setCornerRadius(dp(8));
        return d;
    }

    /** Paints the replace row for what it can do now: solid where it works, pale where it does not. */
    private void paintFindStates() {
        boolean canReplace = edit != null || wb != null;
        boolean hasMatches = !findHits.isEmpty() || !findCellHits.isEmpty() || !findSlideSteps.isEmpty();
        if (findReplaceOne != null) {
            findReplaceOne.setEnabled(canReplace);
            findReplaceOne.setTextColor(canReplace ? 0xFFFFFFFF : tone(0xFFAFAFAF));
            findReplaceOne.setBackground(stateBox(canReplace));
        }
        if (findReplaceAll != null) {
            findReplaceAll.setEnabled(canReplace);
            findReplaceAll.setTextColor(canReplace ? tone(INK_TEXT) : tone(0xFFAFAFAF));
        }
        paintFindArrow(findNextArrow, R.drawable.tb_arrow_right, hasMatches);
        paintFindArrow(findPrevArrow, R.drawable.tb_arrow_left, hasMatches);
    }

    private void paintFindArrow(ImageButton arrow, int res, boolean on) {
        if (arrow == null) return;
        arrow.setEnabled(on);
        arrow.setBackground(stateBox(on));
        arrow.setImageDrawable(glyph(res, on ? 0xFFFFFFFF : tone(0xFFAFAFAF)));
    }

    /** A plain word button with no box, like استبدال الكل in his picture. */
    private Button flatButton(String label) {
        Button b = new Button(this);
        b.setText(label);
        b.setTextSize(TypedValue.COMPLEX_UNIT_SP, 14);
        b.setTextColor(tone(0xFF8A8A8A));
        b.setAllCaps(false);
        b.setBackground(null);
        b.setPadding(dp(4), 0, dp(4), 0);
        b.setMinWidth(0);
        b.setMinimumWidth(0);
        return b;
    }

    /** A filled button with white words, like استبدال in his picture. */
    private Button filledButton(String label) {
        Button b = new Button(this);
        b.setText(label);
        b.setTextSize(TypedValue.COMPLEX_UNIT_SP, 14);
        b.setTextColor(0xFFFFFFFF);
        b.setAllCaps(false);
        b.setBackground(stateBox(true));
        b.setPadding(dp(8), 0, dp(8), 0);
        b.setMinWidth(0);
        b.setMinimumWidth(0);
        return b;
    }

    /** One tab of the panel: its word, and the thick line under the one that is up. */
    private View findTabColumn(TextView label, View line) {
        LinearLayout col = new LinearLayout(this);
        col.setOrientation(LinearLayout.VERTICAL);
        col.setGravity(Gravity.CENTER_HORIZONTAL);
        col.addView(label, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.WRAP_CONTENT, 0, 1f));
        col.addView(line, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT, dp(3)));
        return col;
    }

    private TextView findTabLabel(String text) {
        TextView t = new TextView(this);
        t.setText(text);
        t.setTextSize(TypedValue.COMPLEX_UNIT_SP, 16);
        t.setGravity(Gravity.CENTER);
        t.setPadding(dp(14), 0, dp(14), 0);
        return t;
    }

    private View findTabLine() {
        View v = new View(this);
        v.setBackgroundColor(tone(INK_TEXT));
        return v;
    }

    /** Switches between بحث and استبدال: the current tab is dark with a thick line, the other is grey. */
    private void chooseFindTab(int tab) {
        findTab = tab;
        if (findTabSearch == null || findTabReplace == null) return;
        boolean searching = tab == 0;
        findTabSearch.setTextColor(tone(searching ? INK_TEXT : HINT_GREY));
        findTabReplace.setTextColor(tone(searching ? HINT_GREY : INK_TEXT));
        findTabSearchLine.setVisibility(searching ? View.VISIBLE : View.INVISIBLE);
        findTabReplaceLine.setVisibility(searching ? View.INVISIBLE : View.VISIBLE);
        if (replaceRow != null) replaceRow.setVisibility(searching ? View.GONE : View.VISIBLE);
        // Replace writes into a Word copy or a sheet; a deck has no such path yet, so its two buttons stay drawn and
        // greyed rather than looking live and doing nothing.
        boolean canReplace = edit != null || wb != null;
        paintFindStates();
        if (findControls != null) findControls.setVisibility(searching ? View.GONE : View.VISIBLE);
        if (findPanel != null && findPanel.getVisibility() == View.VISIBLE) refreshFindMarks();
    }

    /** The panel's top bar: the close X at one end, the two tabs, and the gear's slot at the other end. */
    private View buildFindTopBar() {
        LinearLayout top = new LinearLayout(this);
        top.setOrientation(LinearLayout.HORIZONTAL);
        top.setGravity(Gravity.CENTER_VERTICAL);
        top.setBackgroundColor(tone(0xFFFFFFFF));
        top.setPadding(dp(6), 0, dp(6), 0);
        // The gear is drawn where his picture puts it and stays grey and untappable until he names the six words of its
        // sheet: a control that looks live and does nothing is worse than one that is plainly waiting.
        ImageButton gear = icon(R.drawable.tb_gear, tone(0xFFC9C9C9), "إعدادات البحث");
        gear.setEnabled(false);
        gear.setAlpha(0.55f);
        ImageButton close = icon(R.drawable.tb_x, tone(INK_TEXT), "إغلاق البحث");
        close.setOnClickListener(v -> toggleSearch());
        LinearLayout tabs = new LinearLayout(this);
        tabs.setOrientation(LinearLayout.HORIZONTAL);
        tabs.setGravity(Gravity.CENTER_VERTICAL);
        findTabSearch = findTabLabel("بحث");
        findTabReplace = findTabLabel("استبدال");
        findTabSearchLine = findTabLine();
        findTabReplaceLine = findTabLine();
        findTabSearch.setOnClickListener(v -> chooseFindTab(0));
        findTabReplace.setOnClickListener(v -> chooseFindTab(1));
        tabs.addView(findTabColumn(findTabSearch, findTabSearchLine));
        tabs.addView(findTabColumn(findTabReplace, findTabReplaceLine));
        top.addView(gear, new LinearLayout.LayoutParams(dp(48), dp(48)));
        top.addView(new View(this), new LinearLayout.LayoutParams(0, 1, 1f));
        top.addView(tabs, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.WRAP_CONTENT, LinearLayout.LayoutParams.MATCH_PARENT));
        top.addView(new View(this), new LinearLayout.LayoutParams(0, 1, 1f));
        top.addView(close, new LinearLayout.LayoutParams(dp(48), dp(48)));
        return top;
    }

    /** Closes the search panel and what it found. Back and the panel's own X both come through here. */
    private void closeSearch() {
        if (findPanel == null || findPanel.getVisibility() != View.VISIBLE) return;
        findPanel.setVisibility(View.GONE);
        showScreen();
        searchBox.clearFocus();
        replaceBox.clearFocus();
        hideKeyboard();
        clearFindMarks();
    }

    /** Opens the search panel from the harness, the same path the menu takes. */
    void toggleSearchForTest() {
        toggleSearch();
    }

    /** The words in the search field, for the harness. */
    String searchQueryForTest() {
        return searchBox == null ? "" : searchBox.getText().toString();
    }

    /** True while the search panel is on screen, so back can cancel it before anything else. */
    boolean searchOpenForTest() {
        return findPanel != null && findPanel.getVisibility() == View.VISIBLE;
    }

    /** Opens or closes the search panel. Opening it puts the keyboard on the search field. */
    private void toggleSearch() {
        // A panel that is showing always closes, even with no file open: back can leave it over the start screen.
        if (findPanel.getVisibility() == View.VISIBLE) {
            closeSearch();
            return;
        }
        if (wb == null && edit == null && deck == null) return;
        findPanel.setVisibility(View.VISIBLE);
        if (floating != null) {
            floating.setVisibility(View.GONE);
            applyEndRoom();
        }
        chooseFindTab(0);
        searchBox.requestFocus();
        InputMethodManager imm = (InputMethodManager) getSystemService(INPUT_METHOD_SERVICE);
        if (imm != null) imm.showSoftInput(searchBox, InputMethodManager.SHOW_IMPLICIT);
        refreshFindMarks();
    }

    /** Steps the deck's matches, and brings the slide that holds the one stepped to into view. */
    private void stepSlideFind(boolean forward) {
        String q = searchBox.getText().toString();
        if (q.trim().isEmpty()) {
            status.setText("اكتب ما تبحث عنه");
            return;
        }
        if (findSlideSteps.isEmpty() || findSlideAt < 0) {
            refreshFindMarks();
            if (findSlideSteps.isEmpty()) {
                status.setText("لم أجد هذا النص في العرض");
                return;
            }
        }
        int n = findSlideSteps.size();
        findSlideAt = forward ? (findSlideAt + 1) % n : (findSlideAt - 1 + n) % n;
        applyFindMarks();
        int[] at = findSlideSteps.get(findSlideAt);
        if (slideColumn != null && at[0] < slideColumn.getChildCount()) {
            View v = slideColumn.getChildAt(at[0]);
            if (slideScroll != null && v != null) slideScroll.smoothScrollTo(0, v.getTop());
        }
        status.setText("وجدت النص في الشريحة " + (at[0] + 1));
    }

    /** Moves the selection to the next cell in this sheet that holds the searched text, wrapping at the end. */
    private void findNext() {
        if (edit != null) {
            findInWord(true);
            return;
        }
        if (deck != null) {
            stepSlideFind(true);
            return;
        }
        if (wb == null) return;
        String q = searchBox.getText().toString();
        if (q.trim().isEmpty()) {
            status.setText("اكتب ما تبحث عنه");
            return;
        }
        int[] hit = CellSearch.next(wb, wb.sheets.get(sheetIndex), grid.selRow(), grid.selCol(), q);
        if (hit == null) {
            status.setText("لم أجد هذا النص في هذه الورقة");
            return;
        }
        grid.setSelection(hit[0], hit[1]);
        status.setText("وجدت النص في الخانة " + Workbook.colName(hit[1]) + (hit[0] + 1));
    }

    /** Moves the selection to the previous cell in this sheet that holds the searched text, wrapping at the start. */
    private void findPrevious() {
        if (edit != null) {
            findInWord(false);
            return;
        }
        if (deck != null) {
            stepSlideFind(false);
            return;
        }
        if (wb == null) return;
        String q = searchBox.getText().toString();
        if (q.trim().isEmpty()) {
            status.setText("اكتب ما تبحث عنه");
            return;
        }
        int[] hit = CellSearch.previous(wb, wb.sheets.get(sheetIndex), grid.selRow(), grid.selCol(), q);
        if (hit == null) {
            status.setText("لم أجد هذا النص في هذه الورقة");
            return;
        }
        grid.setSelection(hit[0], hit[1]);
        status.setText("وجدت النص في الخانة " + Workbook.colName(hit[1]) + (hit[0] + 1));
    }

    /**
     * Replace one: the selected cell when it matches, else the next match. Then the selection moves on to
     * the next match after the replaced cell. Works in edit mode only, through the same undo history.
     */
    private void replaceOne() {
        if (edit != null) {
            replaceOneInWord();
            return;
        }
        if (wb == null || !mode.isEditing()) return;
        String q = searchBox.getText().toString();
        if (q.trim().isEmpty()) {
            status.setText("اكتب ما تبحث عنه");
            return;
        }
        if (!saveEdit()) return;
        Workbook.Sheet sh = wb.sheets.get(sheetIndex);
        int[] at = CellReplace.target(wb, sh, grid.selRow(), grid.selCol(), q);
        if (at == null) {
            status.setText("لم أجد هذا النص في هذه الورقة");
            return;
        }
        CellReplace.Change ch = CellReplace.replaceIn(wb, sh, at[0], at[1], q, replaceBox.getText().toString());
        if (ch == null) {
            Workbook.Cell cell = sh.cell(at[0], at[1]);
            if (cell != null && cell.formula != null) {
                Toast.makeText(this, "هذه الخانة فيها معادلة، ولا يمكن تغييرها", Toast.LENGTH_LONG).show();
            } else {
                status.setText("لم يُغيَّر شيء في هذه الخانة");
            }
            return;
        }
        history.recordStep(Collections.singletonList(
                new EditHistory.Edit(sheetIndex, ch.row, ch.col, ch.before, ch.after)));
        loadedSheet = -1;
        grid.refresh();
        int[] nxt = CellSearch.next(wb, sh, at[0], at[1], q);
        if (nxt == null) nxt = at;
        grid.setSelection(nxt[0], nxt[1]);
        status.setText("بدلت نص واحد في الخانة " + Workbook.colName(ch.col) + (ch.row + 1));
        updateHistoryButtons();
    }

    /** Replace all: every matching cell of this sheet, as one undo step. Works in edit mode only. */
    private void replaceAll() {
        if (edit != null) {
            replaceAllInWord();
            return;
        }
        if (wb == null || !mode.isEditing()) return;
        String q = searchBox.getText().toString();
        if (q.trim().isEmpty()) {
            status.setText("اكتب ما تبحث عنه");
            return;
        }
        if (!saveEdit()) return;
        Workbook.Sheet sh = wb.sheets.get(sheetIndex);
        CellReplace.Result res = CellReplace.replaceAll(wb, sh, q, replaceBox.getText().toString());
        if (res.changes.isEmpty()) {
            status.setText(res.skippedFormulas > 0
                    ? "كل الخانات التي فيها هذا النص معادلات، ولا تُستبدل"
                    : "لم أجد ما يُستبدل في هذه الورقة");
            return;
        }
        List<EditHistory.Edit> edits = new ArrayList<>();
        for (CellReplace.Change ch : res.changes) {
            edits.add(new EditHistory.Edit(sheetIndex, ch.row, ch.col, ch.before, ch.after));
        }
        history.recordStep(edits);
        loadedSheet = -1;
        grid.refresh();
        grid.setSelection(grid.selRow(), grid.selCol());
        String done = "بدلت " + res.changes.size() + " خانة";
        if (res.skippedFormulas > 0) done += "، ولم تُستبدل الخانات التي فيها معادلات";
        status.setText(done);
        updateHistoryButtons();
    }

    /**
     * Replace one in the Word copy: the paragraph or cell last taken when it holds the text, else the next one that does.
     * The selection then moves on to the next place with the text. One undo step.
     */
    private void replaceOneInWord() {
        String q = searchBox.getText().toString().trim();
        if (q.isEmpty()) {
            status.setText("اكتب ما تبحث عنه");
            return;
        }
        try {
            int from = wordTarget.block() < 0 ? 0 : wordTarget.block();
            int[] at = edit.findText(from, q);
            if (at == null) {
                status.setText("لم أجد هذا النص في الملف");
                return;
            }
            if (!edit.replaceFirstAt(at, q, replaceBox.getText().toString())) {
                status.setText("لم يُغيَّر شيء في هذا الموضع");
                return;
            }
            wordChanged();
            int[] nxt = edit.findText(at[0] + 1, q);
            if (nxt == null) nxt = at;
            pickBlock(nxt[0], nxt[1], nxt[2]);
            scrollWordTo(nxt[0]);
            status.setText("بدلت نص واحد في الفقرة " + (at[0] + 1));
        } catch (DocxEdit.EditException e) {
            showWordError(e.getMessage());
        }
    }

    /** Replace all in the Word copy: every paragraph and cell with the text, as one undo step. */
    private void replaceAllInWord() {
        String q = searchBox.getText().toString().trim();
        if (q.isEmpty()) {
            status.setText("اكتب ما تبحث عنه");
            return;
        }
        try {
            DocxEdit.Replaced r = edit.replaceAllText(q, replaceBox.getText().toString());
            if (r.changed == 0) {
                status.setText(r.skipped > 0
                        ? "لم تُستبدل أي فقرة، لأن النص في أماكن غير مدعومة"
                        : "لم أجد ما يُستبدل في الملف");
                return;
            }
            wordChanged();
            String done = "بدلت النص في " + r.changed + " فقرة أو خلية";
            if (r.skipped > 0) done += "، ولم تُستبدل " + r.skipped + " لأنها غير مدعومة";
            status.setText(done);
        } catch (DocxEdit.EditException e) {
            showWordError(e.getMessage());
        }
    }

    /** Fit to screen: the columns on screen are scaled so the sheet fills the width. The file is not changed. */
    private void toggleFit() {
        grid.setFitScreen(!grid.isFitScreen());
        fitItem.setBackgroundColor(grid.isFitScreen() ? tone(SHADE_GREY) : Color.TRANSPARENT);
    }

    /** One button of the edit bar. Merge stays off; the two colour buttons show their colour under the label. */
    private View editItem(BarButtons.Item it) {
        String label = BarButtons.label(it);
        int res = iconRes(it);
        switch (it) {
            case KEYBOARD:
                return barItem(label, res, tone(INK_TEXT), v -> toggleKeyboard());
            case MERGE:
                merge = barItem(label, res, tone(INK_TEXT), null);
                merge.setEnabled(false);
                merge.setAlpha(0.4f);
                return merge;
            case FILL_COLOUR:
                fillLine = new View(this);
                fillLine.setBackgroundColor(tone(ACCENT_ORANGE));
                return colourItem(label, res, fillLine, v -> pickFill());
            case FONT_COLOUR:
                fontLine = new View(this);
                fontLine.setBackgroundColor(tone(ACCENT_ORANGE));
                return colourItem(label, res, fontLine, v -> pickFont());
            case BOLD:
                boldItem = barItem(label, res, tone(INK_TEXT), v -> toggleBold());
                boldItem.setTypeface(Typeface.DEFAULT_BOLD);
                return boldItem;
            default: {
                TextView done = barItem(label, res, tone(DONE_GREEN), v -> stopEdit());
                done.setTypeface(Typeface.DEFAULT_BOLD);
                done.setTextColor(tone(DONE_GREEN));
                done.setBackgroundColor(tone(DONE_GREEN_PALE));
                done.setContentDescription("تم، الرجوع إلى وضع القراءة");
                return done;
            }
        }
    }

    /** One button of the view bar. Tools opens the same menu as the top menu button. */
    private View viewItem(BarButtons.Item it) {
        String label = BarButtons.label(it);
        int res = iconRes(it);
        switch (it) {
            case EDIT:
                return barItem(label, res, tone(INK_TEXT), v -> startEdit());
            case FIT:
                fitItem = barItem(label, res, tone(INK_TEXT), v -> toggleFit());
                fitItem.setBackgroundColor(grid.isFitScreen() ? tone(SHADE_GREY) : Color.TRANSPARENT);
                return fitItem;
            case SEARCH:
                return barItem(label, res, tone(INK_TEXT), v -> toggleSearch());
            case TOOLS:
                return barItem(label, res, tone(INK_TEXT), v -> openTools());
            default:
                return barItem(label, res, tone(INK_TEXT), v -> showMenu());
        }
    }

    /** The drawable for a bar button; the file names are listed in BarButtons. */
    private int iconRes(BarButtons.Item it) {
        switch (it) {
            case EDIT: return R.drawable.tb_pencil;
            case FIT: return R.drawable.tb_arrow_autofit_width;
            case SEARCH: return R.drawable.tb_search;
            case TOOLS: return R.drawable.tb_layout_grid;
            case KEYBOARD: return R.drawable.tb_keyboard;
            case MERGE: return R.drawable.tb_arrows_join;
            case FILL_COLOUR: return R.drawable.tb_color_swatch;
            case FONT_COLOUR: return R.drawable.tb_letter_a;
            case BOLD: return R.drawable.tb_bold;
            default: return R.drawable.tb_check;
        }
    }

    /**
     * Asks once what to do with the unsaved edits before the new file replaces the current one.
     * Stays busy until the member answers, so a second open does not ask again on top of this one.
     */
    private void askBeforeOpen(final Workbook w, final Uri uri) {
        roundedBuilder()
                .setMessage("هناك تعديلات غير محفوظة. ماذا تريد أن تفعل قبل فتح الملف الجديد؟")
                .setPositiveButton("حفظ أولا", (d, which) -> answerOpen(OpenChoice.Choice.SAVE_COPY, w, uri))
                .setNeutralButton("تجاهل التعديلات", (d, which) -> answerOpen(OpenChoice.Choice.DISCARD, w, uri))
                .setNegativeButton("إلغاء", (d, which) -> answerOpen(OpenChoice.Choice.CANCEL, w, uri))
                .setOnCancelListener(d -> answerOpen(OpenChoice.Choice.CANCEL, w, uri))
                .show();
    }

    private void answerOpen(OpenChoice.Choice choice, final Workbook w, final Uri uri) {
        OpenChoice.Next next = OpenChoice.after(choice);
        if (next == OpenChoice.Next.SAVE_THEN_OPEN) {
            saveCopyThen(() -> {
                busy = false;
                showWorkbook(w, uri);
            }, () -> {
                busy = false;
                status.setText("هناك تعديلات غير محفوظة");
            });
            return;
        }
        busy = false;
        if (next == OpenChoice.Next.OPEN) showWorkbook(w, uri);
        else status.setText("هناك تعديلات غير محفوظة");
    }

    /** The file's own name from the provider; the last part of its address when the provider has none. */
    private String displayName(Uri uri) {
        // A file opened from bytes alone has no address: the name is then whatever the caller shows.
        if (uri == null) return "";
        String owner = copyOwnerName(uri);
        if (owner != null) return owner;
        try (Cursor c = getContentResolver().query(uri, new String[]{OpenableColumns.DISPLAY_NAME}, null, null, null)) {
            if (c != null && c.moveToFirst()) {
                String n = c.getString(0);
                if (n != null && !n.isEmpty()) return n;
            }
        } catch (RuntimeException e) {
            // Fall back to the address below.
        }
        String p = uri.getLastPathSegment();
        return p == null ? "" : p;
    }

    /**
     * Puts the opened file at the top of the recent list and saves the list. A file opened as a new open gets a private
     * copy, unless it already has one: the oldest copies make room when needed, and the copy is written in the background
     * and listed only once it is whole. Copies of files that left the list are deleted.
     */
    private void recordRecent(Uri uri, String name) {
        // A file read from bytes has no address to remember: nothing goes on the recent list for it.
        if (uri == null) return;
        List<RecentList.Entry> before = recent.all();
        String key = uri.toString();
        String folder = RecentList.folderOf(uri.getLastPathSegment());
        boolean fresh = uri.equals(freshUri);
        long size = freshSize;
        freshUri = null;
        String newCopy = null;
        boolean tooBig = false;
        if (fresh && !copyIsThere(recent.copyOf(key))) {
            RecentCopies.Plan p = RecentCopies.plan(recent.all(), key, copySizes(recent.all()), size, RecentCopies.LIMIT_BYTES);
            if (p.keep) {
                for (String clear : p.clearUris) recent.setCopy(clear, "");
                newCopy = RecentCopies.newName(UUID.randomUUID().toString(), name);
            } else {
                tooBig = true;
            }
            recent.opened(key, name, folder, "");
        } else {
            recent.opened(key, name, folder);
        }
        // A file pushed off the full list, removed, picked again or cleared no longer needs its read access, and its copy goes.
        List<String> gone = RecentCopies.obsolete(before, recent.all());
        for (String g : RecentAccess.dropped(before, recent.all())) releaseAccess(g);
        saveRecent();
        deleteCopies(gone);
        if (tooBig) Toast.makeText(this, RecentCopies.TOO_BIG_NOTE, Toast.LENGTH_LONG).show();
        if (newCopy != null) writeCopy(uri, key, newCopy);
        stampRecent(key, size);
    }

    /**
     * Notes when a file was last opened and how big it is, for the newest and largest orders. Both numbers are kept
     * with the list, so the orders still hold after the app is closed and opened again.
     */
    /**
     * Fills the chosen bubble and outlines the rest. Called when the page is built and on every tap, so the blue moves
     * with his finger instead of waiting for the page to be rebuilt.
     */
    private void paintBubbles() {
        for (java.util.Map.Entry<RecentFilter.Kind, TextView> e : bubbleViews.entrySet()) {
            boolean chosen = e.getKey() == recentFilter;
            TextView chip = e.getValue();
            GradientDrawable shape = new GradientDrawable();
            shape.setCornerRadius(dp(18));
            shape.setColor(chosen ? SORT_CHOSEN_BLUE : tone(0xFFFFFFFF));
            if (!chosen) shape.setStroke(Math.max(1, dp(1)), tone(0xFFD0D0D0));
            chip.setBackground(shape);
            chip.setTextColor(chosen ? 0xFFFFFFFF : tone(INK_TEXT));
        }
    }

    /**
     * His tap on a bubble: the choice is remembered, the blue moves to it at once, and the list is filtered again.
     * One road, so the harness checks the same code his finger runs.
     */
    private void chooseBubble(RecentFilter.Kind kind) {
        recentFilter = kind;
        getSharedPreferences(RECENT_PREFS, MODE_PRIVATE).edit()
                .putString(RECENT_FILTER_KEY, kind.name()).apply();
        paintBubbles();
        refreshStart();
    }

    /** Picks a bubble for the harness: the same call his tap makes. */
    void chooseBubbleForTest(String kindName) {
        chooseBubble(RecentFilter.fromName(kindName));
    }

    /** The colour each bubble is drawn with, for the harness: "الكل=1A56DB مستندات=FFFFFF ...". */
    String bubbleFillsForTest() {
        StringBuilder sb = new StringBuilder();
        for (java.util.Map.Entry<RecentFilter.Kind, TextView> e : bubbleViews.entrySet()) {
            if (sb.length() > 0) sb.append(' ');
            int colour = 0;
            if (e.getValue().getBackground() instanceof GradientDrawable) {
                colour = ((GradientDrawable) e.getValue().getBackground()).getColor() == null
                        ? 0 : ((GradientDrawable) e.getValue().getBackground()).getColor().getDefaultColor();
            }
            sb.append(RecentFilter.label(e.getKey())).append('=')
                    .append(String.format("%06X", colour & 0xFFFFFF));
        }
        return sb.toString();
    }

    /**
     * His sort sheet: the three orders with the current one marked, and a pick closes the sheet and reorders the list.
     * The header carries the close mark at one end and the title at the other, the way his other sheets do.
     */
    private void showSortSheet() {
        final Dialog sheet = new Dialog(this);
        sheet.requestWindowFeature(android.view.Window.FEATURE_NO_TITLE);
        LinearLayout card = new LinearLayout(this);
        card.setOrientation(LinearLayout.VERTICAL);
        card.setLayoutDirection(View.LAYOUT_DIRECTION_RTL);
        card.setPadding(dp(18), dp(14), dp(18), dp(10));
        GradientDrawable sheetBg = new GradientDrawable();
        sheetBg.setColor(tone(0xFFFFFFFF));
        sheetBg.setCornerRadius(dp(22));
        card.setBackground(sheetBg);

        LinearLayout head = new LinearLayout(this);
        head.setOrientation(LinearLayout.HORIZONTAL);
        head.setLayoutDirection(View.LAYOUT_DIRECTION_RTL);
        head.setGravity(Gravity.CENTER_VERTICAL);
        TextView title = new TextView(this);
        title.setText(RecentSort.SHEET_TITLE);
        title.setTextSize(TypedValue.COMPLEX_UNIT_SP, 18);
        title.setTypeface(Typeface.DEFAULT_BOLD);
        title.setTextColor(tone(INK_TEXT));
        head.addView(title, new LinearLayout.LayoutParams(0, LinearLayout.LayoutParams.WRAP_CONTENT, 1f));
        ImageButton close = icon(R.drawable.tb_x, tone(INK_TEXT), "إغلاق");
        close.setOnClickListener(v -> sheet.dismiss());
        head.addView(close, new LinearLayout.LayoutParams(dp(40), dp(40)));
        card.addView(head, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT,
                LinearLayout.LayoutParams.WRAP_CONTENT));

        RecentSort.Mode[] all = RecentSort.modes();
        for (int i = 0; i < all.length; i++) {
            final RecentSort.Mode mode = all[i];
            boolean chosen = mode == recentSort;
            LinearLayout row = new LinearLayout(this);
            row.setOrientation(LinearLayout.HORIZONTAL);
            row.setLayoutDirection(View.LAYOUT_DIRECTION_RTL);
            row.setGravity(Gravity.CENTER_VERTICAL);
            row.setPadding(dp(6), dp(15), dp(6), dp(15));
            TextView word = new TextView(this);
            word.setText(RecentSort.label(mode));
            word.setTextSize(TypedValue.COMPLEX_UNIT_SP, 16);
            word.setTextColor(chosen ? SORT_CHOSEN_BLUE : tone(INK_TEXT));
            row.addView(word, new LinearLayout.LayoutParams(0, LinearLayout.LayoutParams.WRAP_CONTENT, 1f));
            if (chosen) {
                ImageView tick = new ImageView(this);
                tick.setImageDrawable(glyph(R.drawable.tb_check, SORT_CHOSEN_BLUE));
                row.addView(tick, new LinearLayout.LayoutParams(dp(22), dp(22)));
            }
            row.setOnClickListener(v -> {
                recentSort = mode;
                getSharedPreferences(RECENT_PREFS, MODE_PRIVATE).edit()
                        .putString(RECENT_SORT_KEY, mode.name()).apply();
                refreshStart();
                sheet.dismiss();
            });
            card.addView(row, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT,
                    LinearLayout.LayoutParams.WRAP_CONTENT));
            if (i < all.length - 1) {
                View divider = new View(this);
                divider.setBackgroundColor(tone(0xFFE6E6E6));
                card.addView(divider, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT, Math.max(1, dp(1))));
            }
        }
        sheet.setContentView(card);
        sheet.getWindow().setBackgroundDrawable(new android.graphics.drawable.ColorDrawable(0));
        sheet.getWindow().setDimAmount(0.35f);
        sheet.getWindow().setWindowAnimations(R.style.AppDialogMotion);
        sheet.show();
        android.view.WindowManager.LayoutParams lp = new android.view.WindowManager.LayoutParams();
        lp.copyFrom(sheet.getWindow().getAttributes());
        lp.width = getResources().getDisplayMetrics().widthPixels - dp(40);
        lp.height = android.view.WindowManager.LayoutParams.WRAP_CONTENT;
        sheet.getWindow().setAttributes(lp);
    }

    private void stampRecent(String key, long size) {
        recent.setStamps(key, System.currentTimeMillis(), size > 0 ? size : -1L);
    }

    /**
     * Fills in the size of listed files the list has no number for yet, and corrects it when a file changed on disk.
     * Runs off the UI thread and changes nothing on screen by itself; the list is only redrawn when a number moved.
     */
    private void refreshRecentSizes() {
        if (refreshingSizes) return;
        final List<RecentList.Entry> list = recent.all();
        if (list.isEmpty()) return;
        refreshingSizes = true;
        new Thread(() -> {
            final java.util.LinkedHashMap<String, Long> sizes = new java.util.LinkedHashMap<>();
            final java.util.LinkedHashMap<String, Long> modified = new java.util.LinkedHashMap<>();
            for (RecentList.Entry e : list) {
                Uri u = Uri.parse(e.uri);
                long size = longValue(u, OpenableColumns.SIZE);
                if (size >= 0 && size != e.sizeBytes) sizes.put(e.uri, size);
                long when = longValue(u, android.provider.DocumentsContract.Document.COLUMN_LAST_MODIFIED);
                if (when > 0 && when != e.modifiedAt) modified.put(e.uri, when);
            }
            ui.post(() -> {
                refreshingSizes = false;
                if (sizes.isEmpty() && modified.isEmpty()) return;
                boolean changed = false;
                for (java.util.Map.Entry<String, Long> m : modified.entrySet()) {
                    if (recent.setModified(m.getKey(), m.getValue())) changed = true;
                }
                for (java.util.Map.Entry<String, Long> m : sizes.entrySet()) {
                    RecentList.Entry e = recent.find(m.getKey());
                    if (e == null) continue;
                    if (recent.setStamps(e.uri, e.addedAt, m.getValue())) changed = true;
                }
                if (!changed) return;
                saveRecent();
                refreshStart();
            });
        }).start();
    }

    /** The folder that holds the private copies, inside the app's private files folder. */
    private File copiesDir() {
        return new File(getFilesDir(), RecentCopies.FOLDER);
    }

    private File copyFile(String name) {
        return new File(copiesDir(), name);
    }

    /** True when the listed copy name is one the app makes and its file is there. */
    private boolean copyIsThere(String name) {
        return RecentCopies.isSafeName(name) && copyFile(name).isFile();
    }

    /** The bytes of each listed copy that is there, by its name. */
    private Map<String, Long> copySizes(List<RecentList.Entry> list) {
        Map<String, Long> sizes = new HashMap<>();
        for (RecentList.Entry e : list) {
            if (copyIsThere(e.copy)) sizes.put(e.copy, copyFile(e.copy).length());
        }
        return sizes;
    }

    /**
     * For the address of a private copy: the name of the listed file it copies, so the title and the save names read
     * as the member's file. Null for any other address.
     */
    private String copyOwnerName(Uri uri) {
        if (!"file".equals(uri.getScheme()) || uri.getPath() == null) return null;
        File f = new File(uri.getPath());
        if (!copiesDir().equals(f.getParentFile())) return null;
        for (RecentList.Entry e : recent.all()) {
            if (f.getName().equals(e.copy)) return e.name;
        }
        return f.getName();
    }

    /** Copies a newly opened file into the private folder on a background thread. The copy is listed only when it is whole. */
    private void writeCopy(final Uri source, final String key, final String copy) {
        new Thread(() -> {
            File f = copyFile(copy);
            boolean wrote = false;
            copiesDir().mkdirs();
            try (InputStream in = getContentResolver().openInputStream(source);
                 OutputStream out = new FileOutputStream(f)) {
                if (in == null) throw new IOException("no stream");
                byte[] buf = new byte[65536];
                long total = 0;
                int n;
                while ((n = in.read(buf)) > 0) {
                    total += n;
                    if (total > MAX_FILE_BYTES) throw new IOException("file too big");
                    out.write(buf, 0, n);
                }
                wrote = true;
            } catch (IOException | RuntimeException ex) {
                wrote = false;
            }
            final boolean done = wrote;
            ui.post(() -> {
                if (done && recent.setCopy(key, copy)) {
                    saveRecent();
                    return;
                }
                // The copy failed, or the file left the list while it was written: the partial copy goes.
                deleteCopies(Collections.singletonList(copy));
                if (!done && findRecent(key) != null) Toast.makeText(this, RecentCopies.WRITE_FAILED_NOTE, Toast.LENGTH_LONG).show();
            });
        }).start();
    }

    /** Deletes copy files in the background. Only names the app makes are touched. */
    private void deleteCopies(final List<String> names) {
        if (names.isEmpty()) return;
        new Thread(() -> removeCopyFiles(names)).start();
    }

    private void removeCopyFiles(List<String> names) {
        for (String n : names) {
            if (RecentCopies.isSafeName(n)) copyFile(n).delete();
        }
    }

    /**
     * Deletes copy files that no listed entry refers to. Files written in the last minute are left alone, since a copy
     * may still be being written.
     */
    private void sweepCopies() {
        final List<RecentList.Entry> listed = recent.all();
        new Thread(() -> {
            File[] files = copiesDir().listFiles();
            if (files == null) return;
            long now = System.currentTimeMillis();
            List<String> names = new ArrayList<>();
            for (File f : files) {
                if (now - f.lastModified() > 60_000) names.add(f.getName());
            }
            removeCopyFiles(RecentCopies.unreferenced(names, listed));
        }).start();
    }

    private void saveRecent() {
        getSharedPreferences(RECENT_PREFS, MODE_PRIVATE).edit().putString(RECENT_KEY, recent.toStored()).apply();
    }

    /** The start screen, shown while no file is open: a search box, the recent files, and a red + to open a file. */
    private FrameLayout buildStartScreen() {
        // The order he picked last time, before the chips are drawn so the right one starts filled.
        recentSort = RecentSort.fromName(
                getSharedPreferences(RECENT_PREFS, MODE_PRIVATE).getString(RECENT_SORT_KEY, ""));
        recentFilter = RecentFilter.fromName(
                getSharedPreferences(RECENT_PREFS, MODE_PRIVATE).getString(RECENT_FILTER_KEY, ""));
        FrameLayout box = new FrameLayout(this);
        box.setBackgroundColor(tone(Color.WHITE));
        startView = box;
        LinearLayout col = new LinearLayout(this);
        col.setOrientation(LinearLayout.VERTICAL);
        col.setPadding(dp(12), dp(12), dp(12), dp(12));
        startSearch = new EditText(this);
        startSearch.setSingleLine(true);
        startSearch.setHint("ابحث باسم الملف");
        startSearch.setInputType(InputType.TYPE_CLASS_TEXT);
        GradientDrawable sbg = new GradientDrawable();
        sbg.setColor(tone(0xFFF1F3F4));
        sbg.setCornerRadius(dp(24));
        startSearch.setBackground(sbg);
        startSearch.setPadding(dp(16), dp(10), dp(16), dp(10));
        startSearch.addTextChangedListener(new TextWatcher() {
            @Override
            public void beforeTextChanged(CharSequence s, int a, int b, int c) {
            }

            @Override
            public void onTextChanged(CharSequence s, int a, int b, int c) {
            }

            @Override
            public void afterTextChanged(Editable s) {
                refreshStart();
            }
        });
        col.addView(startSearch, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT));
        // His bubbles: which files the list shows, right to left in the order he named them, with one sort button at
        // the far end that opens the sort sheet. The bubbles scroll sideways when the phone is too narrow for five.
        LinearLayout filterLine = new LinearLayout(this);
        filterLine.setOrientation(LinearLayout.HORIZONTAL);
        filterLine.setLayoutDirection(View.LAYOUT_DIRECTION_RTL);
        filterLine.setGravity(Gravity.CENTER_VERTICAL);
        filterLine.setPadding(0, dp(10), 0, 0);
        LinearLayout bubbles = new LinearLayout(this);
        bubbles.setOrientation(LinearLayout.HORIZONTAL);
        bubbles.setLayoutDirection(View.LAYOUT_DIRECTION_RTL);
        startFilterRow = bubbles;
        bubbleViews.clear();
        // The five bubbles share the width left of the sort button, so the fifth is never half off the screen and
        // nothing has to be scrolled to be pressed.
        for (final RecentFilter.Kind kind : RecentFilter.kinds()) {
            TextView chip = new TextView(this);
            chip.setText(RecentFilter.label(kind));
            chip.setTextSize(TypedValue.COMPLEX_UNIT_SP, 12);
            chip.setGravity(Gravity.CENTER);
            chip.setMaxLines(2);
            chip.setPadding(dp(4), dp(7), dp(4), dp(7));
            bubbleViews.put(kind, chip);
            chip.setOnClickListener(v -> chooseBubble(kind));
            LinearLayout.LayoutParams chipParams = new LinearLayout.LayoutParams(0,
                    LinearLayout.LayoutParams.WRAP_CONTENT, 1f);
            chipParams.setMargins(dp(3), 0, dp(3), 0);
            bubbles.addView(chip, chipParams);
        }
        paintBubbles();
        filterLine.addView(bubbles, new LinearLayout.LayoutParams(0,
                LinearLayout.LayoutParams.WRAP_CONTENT, 1f));
        // The sort button sits at the far end of the row and opens the sort sheet: three orders, one marked.
        ImageButton sortButton = icon(R.drawable.tb_sort_ascending, tone(INK_TEXT), "الفرز");
        sortButton.setPadding(dp(10), dp(10), dp(10), dp(10));
        sortButton.setOnClickListener(v -> showSortSheet());
        filterLine.addView(sortButton, new LinearLayout.LayoutParams(dp(44), dp(44)));
        col.addView(filterLine, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT,
                LinearLayout.LayoutParams.WRAP_CONTENT));
        TextView heading = new TextView(this);
        heading.setText("الملفات الأخيرة");
        heading.setTextSize(TypedValue.COMPLEX_UNIT_SP, 14);
        heading.setTypeface(Typeface.DEFAULT_BOLD);
        heading.setPadding(dp(4), dp(14), dp(4), dp(6));
        col.addView(heading, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT));
        ScrollView scroll = new ScrollView(this);
        // The list scrolls without drawing its bar: the bar sat on the reading edge in Arabic and the member asked for it
        // gone. Only the indicator is off - the scrolling, the fling and the width are untouched, so nothing shifts.
        scroll.setVerticalScrollBarEnabled(false);
        scroll.setClipToPadding(false);
        scroll.setPadding(0, 0, 0, dp(72)); // room under the last row for the + button
        startScroll = scroll;
        startList = new LinearLayout(this);
        startList.setOrientation(LinearLayout.VERTICAL);
        scroll.addView(startList);
        col.addView(scroll, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT, 0, 1f));
        box.addView(col, new FrameLayout.LayoutParams(FrameLayout.LayoutParams.MATCH_PARENT, FrameLayout.LayoutParams.MATCH_PARENT));

        ImageView plus = new ImageView(this);
        plus.setImageDrawable(glyph(R.drawable.tb_plus, Color.WHITE));
        plus.setScaleType(ImageView.ScaleType.FIT_CENTER);
        plus.setPadding(dp(16), dp(16), dp(16), dp(16));
        GradientDrawable round = new GradientDrawable();
        round.setShape(GradientDrawable.OVAL);
        round.setColor(tone(0xFFE53935));
        plus.setBackground(round);
        plus.setElevation(dp(6));
        plus.setContentDescription("فتح ملف إكسل");
        plus.setOnClickListener(v -> openFile());
        FrameLayout.LayoutParams pl = new FrameLayout.LayoutParams(dp(56), dp(56), Gravity.BOTTOM | Gravity.LEFT);
        pl.setMargins(dp(16), dp(16), dp(16), dp(16));
        box.addView(plus, pl);
        return box;
    }

    /** Fills the start list with the recent files that match the search box, newest first. */
    private void refreshStart() {
        if (startList == null) return;
        startList.removeAllViews();
        refreshRecentSizes();
        List<RecentList.Entry> matching = new ArrayList<>();
        for (RecentList.Entry e : recent.filter(startSearch.getText().toString())) {
            if (RecentFilter.matches(e, recentFilter)) matching.add(e);
        }
        List<RecentList.Entry> shown = RecentSort.order(matching, recentSort);
        if (shown.isEmpty()) {
            TextView none = new TextView(this);
            none.setText(recent.all().isEmpty() ? "لم تُفتح ملفات بعد. اضغط + لفتح ملف" : "لم أجد ملفا بهذا الاسم");
            none.setGravity(Gravity.CENTER);
            none.setPadding(dp(8), dp(24), dp(8), dp(8));
            startList.addView(none);
            return;
        }
        for (RecentList.Entry e : shown) startList.addView(recentRow(e));
    }

    /** The type icon of a recent file: Word, Excel or PowerPoint, in its own colour, with the kind as its description. */
    private ImageView kindIcon(FileKind kind) {
        int res;
        switch (kind) {
            case WORD: res = R.drawable.tb_file_word; break;
            case POWERPOINT: res = R.drawable.tb_file_powerpoint; break;
            default: res = R.drawable.tb_file_excel; break;
        }
        ImageView icon = new ImageView(this);
        icon.setImageDrawable(getResources().getDrawable(res, getTheme()));
        icon.setScaleType(ImageView.ScaleType.FIT_CENTER);
        icon.setPadding(dp(4), dp(4), dp(4), dp(4));
        icon.setContentDescription(kind.description());
        return icon;
    }

    /** The picture of a recent file that is an Excel or Word file: the card with its symbol, no padding, transparent edges. */
    private ImageView pictureIcon(TypeIcon.Pick pick) {
        int res = pick == TypeIcon.Pick.WORD_PICTURE ? R.drawable.ic_type_word
                : pick == TypeIcon.Pick.POWERPOINT_PICTURE ? R.drawable.ic_type_pptx
                : R.drawable.ic_type_excel;
        FileKind kind = pick == TypeIcon.Pick.WORD_PICTURE ? FileKind.WORD
                : pick == TypeIcon.Pick.POWERPOINT_PICTURE ? FileKind.POWERPOINT : FileKind.EXCEL;
        ImageView icon = new ImageView(this);
        icon.setImageResource(res);
        icon.setScaleType(ImageView.ScaleType.FIT_CENTER);
        icon.setContentDescription(kind.description());
        return icon;
    }

    /**
     * One recent file: its type icon, its title (the list label or the name), the path in light grey under it,
     * a screen-only favourite star, and a three-dot menu. Tapping the row opens the file in view mode.
     */
    private View recentRow(final RecentList.Entry e) {
        LinearLayout row = new LinearLayout(this);
        row.setOrientation(LinearLayout.HORIZONTAL);
        row.setGravity(Gravity.CENTER_VERTICAL);
        // The room is kept on the side the file icon sits on; the dots' side has none, so the dots can reach the
        // row's edge. Stated as start and end so it follows the phone's direction.
        row.setPaddingRelative(dp(8), dp(10), 0, dp(10));
        TypeIcon.Pick pick = TypeIcon.of(e.name);
        if (pick == TypeIcon.Pick.OLD_LOOK) {
            row.addView(kindIcon(FileKind.of(e.name)), new LinearLayout.LayoutParams(dp(40), dp(40)));
        } else {
            row.addView(pictureIcon(pick), new LinearLayout.LayoutParams(dp(48), dp(48)));
        }
        LinearLayout texts = new LinearLayout(this);
        texts.setOrientation(LinearLayout.VERTICAL);
        TextView name = new TextView(this);
        name.setText(e.title());
        name.setTextSize(TypedValue.COMPLEX_UNIT_SP, 16);
        name.setTextColor(tone(INK_TEXT));
        name.setSingleLine(true);
        name.setEllipsize(android.text.TextUtils.TruncateAt.END);
        name.setTextDirection(View.TEXT_DIRECTION_FIRST_STRONG);
        texts.addView(name);
        TextView path = new TextView(this);
        path.setText(e.path());
        path.setTextSize(TypedValue.COMPLEX_UNIT_SP, 12);
        path.setTextColor(tone(0xFFA0A0A0));
        path.setSingleLine(true);
        path.setEllipsize(android.text.TextUtils.TruncateAt.END);
        path.setTextDirection(View.TEXT_DIRECTION_FIRST_STRONG);
        texts.addView(path);

        row.addView(texts, new LinearLayout.LayoutParams(0, LinearLayout.LayoutParams.WRAP_CONTENT, 1f));
        ImageView star = new ImageView(this);
        // A favourite keeps a filled star and the rest keep the outline, the same shape at the same size and colour,
        // so the two states read as one control that is on or off rather than as two different marks.
        star.setImageDrawable(glyph(e.favourite ? R.drawable.tb_star_filled : R.drawable.tb_star,
                e.favourite ? tone(0xFFF9A825) : tone(HINT_GREY)));
        star.setScaleType(ImageView.ScaleType.FIT_CENTER);
        star.setPadding(dp(12), dp(12), dp(12), dp(12));
        star.setContentDescription(e.favourite ? "إزالة النجمة" : "إضافة نجمة");
        star.setOnClickListener(v -> {
            recent.toggleFavourite(e.uri);
            saveRecent();
            refreshStart();
        });
        // The star is pulled in towards the dots, so the two read as one cluster at the row's end instead of the star
        // floating in the middle of the row. Its own box and its drawn size are unchanged; only the gap between the
        // two marks is taken out, and the dots do not move.
        LinearLayout.LayoutParams starParams = new LinearLayout.LayoutParams(
                LinearLayout.LayoutParams.WRAP_CONTENT, LinearLayout.LayoutParams.WRAP_CONTENT);
        starParams.setMarginEnd(-dp(20));
        row.addView(star, starParams);
        ImageView dots = new ImageView(this);
        dots.setImageDrawable(glyph(R.drawable.tb_dots_vertical, tone(HINT_GREY)));
        dots.setScaleType(ImageView.ScaleType.FIT_CENTER);
        // The mark is drawn at the size it always had: a 48dp touch target whose content box is exactly the 24dp the
        // picture needs, so nothing scales. The room that used to sit outside the mark was the picture's own empty
        // margin, so the box is pulled outward instead of the picture being shrunk: the three dots land about 6dp
        // from the row's edge and their drawn size is untouched.
        dots.setPaddingRelative(dp(24), dp(10), 0, dp(10));
        dots.setContentDescription("خيارات الملف");
        dots.setOnClickListener(v -> showRecentMenu(v, e));
        LinearLayout.LayoutParams dotsParams = new LinearLayout.LayoutParams(dp(48),
                LinearLayout.LayoutParams.WRAP_CONTENT);
        dotsParams.setMarginEnd(-dp(6));
        row.addView(dots, dotsParams);
        row.setOnClickListener(v -> load(Uri.parse(e.uri), true));
        LinearLayout wrap = new LinearLayout(this);
        wrap.setOrientation(LinearLayout.VERTICAL);
        wrap.addView(row, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT));
        View line = new View(this);
        line.setBackgroundColor(tone(LINE_GREY));
        wrap.addView(line, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT, dp(1)));
        return wrap;
    }

    /**
     * Opens the three-dot menu of one recent file, with its entries in the order of RecentMenu. The menu is the app's own
     * panel rather than the system's list: a rounded card in the app's own colour, one outline icon per entry drawn in the
     * same language as the rest of the panel, and the same tap behaviour as before.
     */
    // ===== the recent list =====
    private void showRecentMenu(View anchor, final RecentList.Entry e) {
        final android.widget.PopupWindow window = new android.widget.PopupWindow(this);
        LinearLayout card = recentMenuCard(e, window);
        card.measure(View.MeasureSpec.makeMeasureSpec(dp(240), View.MeasureSpec.EXACTLY),
                View.MeasureSpec.makeMeasureSpec(0, View.MeasureSpec.UNSPECIFIED));
        window.setContentView(card);
        window.setWidth(dp(240));
        window.setHeight(ViewGroup.LayoutParams.WRAP_CONTENT);
        window.setFocusable(true);
        window.setBackgroundDrawable(new android.graphics.drawable.ColorDrawable(0));
        window.setOutsideTouchable(true);
        window.setElevation(dp(8));
        window.showAsDropDown(anchor, -dp(200), dp(2));
    }

    /** The rounded card of the recent-file menu: one row per entry, its outline icon on the reading side. */
    private LinearLayout recentMenuCard(final RecentList.Entry e, final android.widget.PopupWindow window) {
        final List<RecentMenu.Row> rows = RecentMenu.items();
        LinearLayout card = new LinearLayout(this);
        card.setOrientation(LinearLayout.VERTICAL);
        card.setPadding(0, dp(6), 0, dp(6));
        // Arabic interface: the card and every row in it are laid out right to left, stated here rather than left to
        // the phone's own setting, so the leading edge is always the right one whatever the system is set to.
        card.setLayoutDirection(View.LAYOUT_DIRECTION_RTL);
        android.graphics.drawable.GradientDrawable shape = new android.graphics.drawable.GradientDrawable();
        shape.setColor(tone(0xFFFFFFFF));
        shape.setCornerRadius(dp(16));
        shape.setStroke(dp(1), tone(LINE_GREY));
        card.setBackground(shape);
        card.setElevation(dp(8));
        for (int i = 0; i < rows.size(); i++) {
            final RecentMenu.Row row = rows.get(i);
            // The row is placed by its edges rather than by the order of its children, so the icon is on the right
            // whatever the phone's own direction is: the icon is pinned to the right edge and the words fill the rest.
            android.widget.RelativeLayout item = new android.widget.RelativeLayout(this);
            item.setPadding(dp(14), dp(11), dp(14), dp(11));
            ImageView icon = new ImageView(this);
            icon.setId(View.generateViewId());
            icon.setImageDrawable(glyph(menuIcon(row.action), tone(0xFF5A5A5A)));
            icon.setScaleType(ImageView.ScaleType.FIT_CENTER);
            android.widget.RelativeLayout.LayoutParams iconParams = new android.widget.RelativeLayout.LayoutParams(
                    dp(22), dp(22));
            iconParams.addRule(android.widget.RelativeLayout.ALIGN_PARENT_RIGHT);
            iconParams.addRule(android.widget.RelativeLayout.CENTER_VERTICAL);
            item.addView(icon, iconParams);
            TextView label = new TextView(this);
            label.setText(row.label);
            label.setTextSize(TypedValue.COMPLEX_UNIT_SP, 15);
            label.setTextColor(tone(INK_TEXT));
            android.widget.RelativeLayout.LayoutParams labelParams = new android.widget.RelativeLayout.LayoutParams(
                    android.widget.RelativeLayout.LayoutParams.MATCH_PARENT,
                    android.widget.RelativeLayout.LayoutParams.WRAP_CONTENT);
            labelParams.addRule(android.widget.RelativeLayout.LEFT_OF, icon.getId());
            labelParams.addRule(android.widget.RelativeLayout.CENTER_VERTICAL);
            // The words sit to the left of the icon, so the room between them is the label's right margin.
            labelParams.setMargins(dp(4), 0, dp(14), 0);
            item.addView(label, labelParams);
            item.setOnClickListener(v -> {
                if (window != null) window.dismiss();
                switch (row.action) {
                    case VIEW_ORIGINAL: openOriginal(e); break;
                    case RENAME: renameRecent(e); break;
                    case SHARE: shareRecent(e); break;
                    case PROPERTIES: showProperties(e); break;
                    case REMOVE: removeRecent(e); break;
                    default: break;
                }
            });
            card.addView(item, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT,
                    LinearLayout.LayoutParams.WRAP_CONTENT));
        }
        return card;
    }

    /** The outline icon of one recent-file menu entry, from the app's own set. */
    private static int menuIcon(RecentMenu.Action action) {
        switch (action) {
            case RENAME: return R.drawable.tb_pencil;
            case SHARE: return R.drawable.tb_share;
            case PROPERTIES: return R.drawable.tb_info;
            case REMOVE: return R.drawable.tb_trash;
            case VIEW_ORIGINAL: return R.drawable.tb_eye;
            default: return R.drawable.tb_info;
        }
    }

    /**
     * Opens the file as it is on the phone, with none of the app's edits, and says so: this is the file itself, read
     * only. His rule that the original is never written holds here too - the save refuses while it is open.
     */
    private void openOriginal(RecentList.Entry e) {
        openOriginalOnly = true;
        showingOriginal = true;
        // The line is said once the file is on screen, or the open would replace it.
        load(Uri.parse(e.uri), true);
    }

    /** Asks for a new name in the recent list. Only the label in the list changes; the file on the phone keeps its name. */
    private void renameRecent(final RecentList.Entry e) {
        final EditText box = new EditText(this);
        box.setSingleLine(true);
        box.setText(e.title());
        box.setSelectAllOnFocus(true);
        TextView note = new TextView(this);
        note.setText("يتغير الاسم في الملفات الأخيرة فقط، ولا يتغير اسم الملف على الجهاز.");
        note.setTextSize(TypedValue.COMPLEX_UNIT_SP, 13);
        note.setTextColor(tone(MUTED_TEXT));
        LinearLayout col = new LinearLayout(this);
        col.setOrientation(LinearLayout.VERTICAL);
        col.setPadding(dp(20), dp(8), dp(20), 0);
        col.addView(note);
        col.addView(box);
        roundedBuilder()
                .setTitle("تغيير الاسم")
                .setView(col)
                .setPositiveButton("حفظ الاسم", (d, which) -> {
                    if (!recent.rename(e.uri, box.getText().toString())) {
                        Toast.makeText(this, "اكتب اسما غير فارغ", Toast.LENGTH_LONG).show();
                        return;
                    }
                    saveRecent();
                    refreshStart();
                })
                .setNegativeButton("إلغاء", null)
                .show();
    }

    /**
     * The note for a recent file that cannot be opened, with a button to pick it again from the same place. The entry
     * stays in the list. When the entry is no longer listed, only the short note is shown.
     */
    private void showPickAgain(final Uri uri) {
        final RecentList.Entry e = findRecent(uri.toString());
        if (e == null) {
            Toast.makeText(this, RecentAccess.FRESH_GONE_MESSAGE, Toast.LENGTH_LONG).show();
            return;
        }
        roundedBuilder()
                .setMessage(RecentAccess.GONE_MESSAGE)
                .setPositiveButton(RecentRelink.BUTTON, (d, which) -> {
                    awaitingPick = e;
                    startPicker(REQ_RELINK);
                })
                .setNegativeButton("إغلاق", null)
                .show();
    }

    /** The listed entry with this address, or null when it is not listed. */
    private RecentList.Entry findRecent(String uriText) {
        for (RecentList.Entry e : recent.all()) {
            if (e.uri.equals(uriText)) return e;
        }
        return null;
    }

    /**
     * Puts the address of a picked file in place of the old address of its listed entry: same place, star and label.
     * The old address gives back its lasting read access, since it is no longer listed.
     */
    private void replaceRecent(String oldUri, Uri picked) {
        String pickedText = picked.toString();
        List<RecentList.Entry> before = recent.all();
        if (!recent.relink(oldUri, pickedText, displayName(picked), RecentList.folderOf(picked.getLastPathSegment()))) return;
        // The picked file gets a new private copy when it is opened, so the copy it had goes.
        recent.setCopy(pickedText, "");
        saveRecent();
        if (!oldUri.equals(pickedText)) releaseAccess(oldUri);
        deleteCopies(RecentCopies.obsolete(before, recent.all()));
    }

    /** Shares the original file, read-only, after checking that it can still be read. */
    private void shareRecent(final RecentList.Entry e) {
        final Uri uri = Uri.parse(e.uri);
        new Thread(() -> {
            final boolean ok = canRead(uri);
            ui.post(() -> {
                if (!ok) {
                    showPickAgain(uri);
                    return;
                }
                try {
                    Intent send = new Intent(Intent.ACTION_SEND);
                    send.setType(ShareFile.mimeFor(e.name));
                    send.putExtra(Intent.EXTRA_STREAM, uri);
                    send.setClipData(ClipData.newRawUri("", uri));
                    send.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION);
                    startActivity(Intent.createChooser(send, "مشاركة الملف عبر"));
                } catch (RuntimeException ex) {
                    Toast.makeText(this, "تعذر فتح قائمة المشاركة", Toast.LENGTH_LONG).show();
                }
            });
        }).start();
    }

    /** True when the file can be opened for reading right now. */
    private boolean canRead(Uri uri) {
        try (InputStream in = getContentResolver().openInputStream(uri)) {
            return in != null;
        } catch (IOException | RuntimeException ex) {
            return false;
        }
    }

    /** Shows the document properties: name, path, size and last change, read in the background. */
    private void showProperties(final RecentList.Entry e) {
        final Uri uri = Uri.parse(e.uri);
        new Thread(() -> {
            final long size = longValue(uri, OpenableColumns.SIZE);
            final long modified = longValue(uri, DocumentsContract.Document.COLUMN_LAST_MODIFIED);
            final String text = RecentMenu.propertiesText(e.name, e.title(), e.path(), size, modified);
            ui.post(() -> roundedBuilder()
                    .setTitle("خصائص المستند")
                    .setMessage(text)
                    .setPositiveButton("إغلاق", null)
                    .show());
        }).start();
    }

    /** One number a provider gives for a file, or -1 when it gives none. */
    private long longValue(Uri uri, String column) {
        try (Cursor c = getContentResolver().query(uri, new String[]{column}, null, null, null)) {
            if (c != null && c.moveToFirst() && !c.isNull(0)) return c.getLong(0);
        } catch (RuntimeException ex) {
            // The provider does not give this value.
        }
        return -1;
    }

    /** Takes one file off the recent list only. The file itself is not touched. */
    private void removeRecent(RecentList.Entry e) {
        List<RecentList.Entry> before = recent.all();
        recent.remove(e.uri);
        releaseAccess(e.uri);
        saveRecent();
        deleteCopies(RecentCopies.obsolete(before, recent.all()));
        refreshStart();
        Toast.makeText(this, "أزلناه من الملفات الأخيرة، والملف نفسه لم يتغير", Toast.LENGTH_SHORT).show();
    }

    /** The start screen while no file is open; the grid screen with its bars once a file is open. */
    private void showScreen() {
        boolean open = wb != null || docx != null || deck != null;
        boolean word = docx != null;
        screen.setVisibility(open ? View.VISIBLE : View.GONE);
        floating.setVisibility(open ? View.VISIBLE : View.GONE);
        applyEndRoom();
        startView.setVisibility(open ? View.GONE : View.VISIBLE);
        // The grid, the sheet tab strip and the formula bar belong to a sheet. They are taken out of the layout for
        // anything else, a presentation included, instead of being left in and covered by the slides.
        boolean sheet = wb != null;
        int sheetPart = sheet ? View.VISIBLE : View.GONE;
        grid.setVisibility(sheetPart);
        tabsBar.setVisibility(sheetPart);
        valueBar.setVisibility(sheetPart);
        // The bottom bar keeps the reach it has today: hidden for a Word file, shown otherwise. Which of its buttons a
        // presentation should carry is the member's call, so none is removed here.
        // One bar in all three views: the pill, the menu, the share mark, undo, redo and the arrow are on every file.
        // The arrow steps to the next sheet, the next page or the next slide, whichever is open.
        checkBtn.setVisibility(View.VISIBLE);
        undoBtn.setVisibility(View.VISIBLE);
        redoBtn.setVisibility(View.VISIBLE);
        nextBtn.setVisibility(View.VISIBLE);
        paintSavePills();
        // A deck floats its bar over the slides just as a Word file does, so the room kept under the grid for the bar
        // is given back to the content; a sheet keeps it, because its grid has nowhere else to put it.
        if (screen != null) {
            if (screen.getPaddingBottom() != 0) screen.setPadding(0, 0, 0, 0);
        }
        // The file is up: the opening line has done its job and goes, whatever path brought us here. A failure sets
        // its own reason in its place, so the bar never keeps a line that is no longer true.
        if (status != null && OPENING_LINE.contentEquals(status.getText())) status.setText("");
        wordScroll.setVisibility(word ? View.VISIBLE : View.GONE);
        if (slideScroll != null) slideScroll.setVisibility(deck != null ? View.VISIBLE : View.GONE);
        // When a file is shown, the grid is laid out and drawn again with the sheet that was just loaded.
        if (wb != null && RedrawRule.mustRedraw(RedrawRule.Trigger.SCREEN_SHOWN)) {
            grid.redraw();
            // The screen was hidden until now: the grid is drawn again once its first layout pass has run.
            screen.post(() -> grid.redraw());
            // And once more after the first frames, in case the first pass ran before the bars had their heights.
            screen.postDelayed(() -> grid.redraw(), 300);
        }
    }

    /**
     * Checks the grid after a layout of the screen. It draws again when the bars above it changed size after it was
     * laid out. When a sheet is loaded and the grid is measured as 0, it is held at the screen height minus the bars
     * (never 0), so a sheet is never left blank. Only changes what is needed, so it settles after one pass.
     */
    private void keepGridTall() {
        if (grid == null || wb == null) return;
        // Until the screen has a height there is nothing to measure against; the layout listener calls this again.
        if (screen.getHeight() <= 0) return;
        // The bars are measured child by child (the grid excluded), so they are right even while the grid has no height.
        int count = screen.getChildCount();
        int[] heights = new int[count];
        int gridIndex = -1;
        for (int i = 0; i < count; i++) {
            View child = screen.getChildAt(i);
            if (child == grid) gridIndex = i;
            heights[i] = child.getVisibility() == View.GONE ? 0 : child.getHeight();
        }
        int barsPx = GridSize.barsHeight(heights, gridIndex);
        int previous = lastBarsPx;
        lastBarsPx = barsPx;
        boolean loaded = grid.hasSheet();
        if (!GridSize.needsRemeasure(grid.getHeight(), previous, barsPx, loaded)) return;
        LinearLayout.LayoutParams lp = (LinearLayout.LayoutParams) grid.getLayoutParams();
        if (GridSize.needsFallback(grid.getHeight(), loaded)) {
            lp.weight = 0;
            gridFallback = true;
        }
        if (gridFallback) {
            // The screen's own height (not the display's) minus the bars and the room under the grid.
            lp.height = GridSize.fallbackHeight(screen.getHeight(), barsPx, screen.getPaddingBottom(), dp(120));
            grid.setLayoutParams(lp);
        } else {
            grid.redraw();
        }
    }

    /** Puts the grid back under the weighted layout once a new file is shown. */
    private void useGridWeight() {
        if (!gridFallback) return;
        gridFallback = false;
        LinearLayout.LayoutParams lp = (LinearLayout.LayoutParams) grid.getLayoutParams();
        lp.height = 0;
        lp.weight = 1f;
        grid.setLayoutParams(lp);
    }

    private byte[] readAll(Uri uri) throws IOException {
        try (InputStream in = getContentResolver().openInputStream(uri)) {
            if (in == null) throw new IOException("no stream");
            ByteArrayOutputStream bo = new ByteArrayOutputStream();
            byte[] buf = new byte[65536];
            int n;
            while ((n = in.read(buf)) > 0) {
                // A file this big is refused before it fills the memory of the phone.
                if (bo.size() + n > MAX_FILE_BYTES) throw new IOException("file too big");
                bo.write(buf, 0, n);
            }
            return bo.toByteArray();
        }
    }

    private void writeOut(final Uri uri, final byte[] bytes) {
        pendingSave = null;
        new Thread(() -> {
            try (OutputStream out = getContentResolver().openOutputStream(uri, "wt")) {
                if (out == null) throw new IOException("no stream");
                out.write(bytes);
                ui.post(() -> Toast.makeText(this, "تم حفظ الملف", Toast.LENGTH_SHORT).show());
            } catch (IOException e) {
                ui.post(() -> Toast.makeText(this, "تعذر حفظ الملف", Toast.LENGTH_LONG).show());
            }
        }).start();
    }

    /**
     * One flat tab per sheet: the name in a thin strip, with a green marker line under the shown sheet. A tap on a
     * tab shows that sheet. The row scrolls sideways when there are many sheets.
     */
    private void buildTabs() {
        tabs.removeAllViews();
        TypedValue ripple = new TypedValue();
        getTheme().resolveAttribute(android.R.attr.selectableItemBackground, ripple, true);
        for (int i = 0; i < wb.sheets.size(); i++) {
            final int idx = i;
            LinearLayout tab = new LinearLayout(this);
            tab.setOrientation(LinearLayout.VERTICAL);
            tab.setBackgroundResource(ripple.resourceId);
            TextView name = new TextView(this);
            name.setText(CellFormat.westernDigits(wb.sheets.get(i).name));
            name.setTextSize(TypedValue.COMPLEX_UNIT_SP, 14);
            name.setSingleLine(true);
            name.setGravity(Gravity.CENTER);
            name.setPadding(dp(14), 0, dp(14), 0);
            name.setMinHeight(dp(SheetTabs.HEIGHT_DP - SheetTabs.MARK_DP));
            tab.addView(name, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.WRAP_CONTENT,
                    LinearLayout.LayoutParams.WRAP_CONTENT));
            tab.addView(new View(this), new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT, dp(SheetTabs.MARK_DP)));
            tab.setOnClickListener(v -> selectSheet(idx));
            tabs.addView(tab);
        }
    }

    private void selectSheet(int idx) {
        if (wb == null || SheetTabs.valid(idx, wb.sheets.size()) < 0) return;
        sheetIndex = idx;
        rangeR = -1;
        rangeC = -1;
        Workbook.Sheet sh = wb.sheets.get(idx);
        grid.setLooks(looks, idx);
        nextBtn.setEnabled(wb.sheets.size() > 1);
        nextBtn.setAlpha(wb.sheets.size() > 1 ? 1f : 0.35f);
        boolean wasFiltered = grid.filterColumn() >= 0;
        grid.setSheet(wb, sh);
        if (wasFiltered) status.setText(wb.isDirty() ? "هناك تعديلات غير محفوظة" : "");
        valueBox.setTextDirection(sh.rtl ? View.TEXT_DIRECTION_RTL : View.TEXT_DIRECTION_FIRST_STRONG);
        for (int i = 0; i < tabs.getChildCount(); i++) {
            boolean on = SheetTabs.isSelected(i, idx);
            LinearLayout tab = (LinearLayout) tabs.getChildAt(i);
            TextView name = (TextView) tab.getChildAt(0);
            name.setTextColor(tone(SheetTabs.textColour(on)));
            name.setTypeface(null, on ? Typeface.BOLD : Typeface.NORMAL);
            tab.getChildAt(1).setBackgroundColor(tone(SheetTabs.markColour(on)));
        }
    }

    @Override
    public void onSelectionChanged(int row, int col) {
        saveEdit();
        loadedSheet = sheetIndex;
        loadedRow = row;
        loadedCol = col;
        refLabel.setText(Workbook.colName(col) + (row + 1));
        Workbook.Sheet sh = wb.sheets.get(sheetIndex);
        Workbook.Cell cell = sh.cell(row, col);
        setValueKeyboard(EntryKeyboard.kind(cell == null ? Workbook.T_EMPTY : cell.type, wb.styleOf(cell).numFmtCode));
        // The formula line shows the cell's content: the formula for a formula cell, read-only.
        valueBox.setText(wb.viewText(cell));
        valueBox.setSelection(valueBox.getText().length());
        updateBarState();
        updateTotals();
    }

    /**
     * Number keyboard for numeric cells, the normal text keyboard otherwise. Only the keyboard type changes:
     * setRawInputType keeps the text filter, so a typed slash, percent sign or currency sign is not removed.
     */
    private void setValueKeyboard(int kind) {
        int type;
        if (kind == EntryKeyboard.NUMBER) {
            type = InputType.TYPE_CLASS_NUMBER | InputType.TYPE_NUMBER_FLAG_DECIMAL | InputType.TYPE_NUMBER_FLAG_SIGNED;
        } else if (kind == EntryKeyboard.DATE) {
            type = InputType.TYPE_CLASS_DATETIME | InputType.TYPE_DATETIME_VARIATION_DATE;
        } else {
            type = InputType.TYPE_CLASS_TEXT;
        }
        if (valueBox.getInputType() == type) return;
        valueBox.setRawInputType(type);
    }

    /**
     * Writes the value bar text into the cell it was loaded from, when it changed.
     * Returns false when the cell holds a formula and the text was not written.
     */
    private boolean saveEdit() {
        if (wb == null || loadedSheet < 0 || loadedSheet >= wb.sheets.size()) return true;
        // View mode never writes a cell, whatever the value bar holds.
        if (!mode.typingChangesCells()) return true;
        Workbook.Sheet sh = wb.sheets.get(loadedSheet);
        String typed = valueBox.getText().toString();
        Workbook.Cell loaded = sh.cell(loadedRow, loadedCol);
        // A formula cell left as it was shows its formula and is not written.
        if (loaded != null && loaded.formula != null && typed.equals(wb.viewText(loaded))) return true;
        if (!wb.needsSave(sh, loadedRow, loadedCol, typed)) return true;
        String before = wb.editText(loaded);
        String err = wb.setValue(sh, loadedRow, loadedCol, typed);
        if ("formula".equals(err)) {
            Toast.makeText(this, "هذه الخانة فيها معادلة، ولا يمكن تعديلها", Toast.LENGTH_LONG).show();
            valueBox.setText(wb.viewText(sh.cell(loadedRow, loadedCol)));
            return false;
        }
        history.record(loadedSheet, loadedRow, loadedCol, before, typed);
        autosaveSheet();
        grid.refresh();
        status.setText(wb.isDirty() ? "هناك تعديلات غير محفوظة" : "");
        updateHistoryButtons();
        return true;
    }

    /** Enter: save the typed value, then move down one cell. */
    private void commitValue() {
        if (wb == null || !saveEdit()) return;
        grid.setSelection(grid.selRow() + 1, grid.selCol());
    }

    /** Tapping a cell opens the keyboard on the value bar. */
    private void showInput() {
        valueBox.requestFocus();
        InputMethodManager imm = (InputMethodManager) getSystemService(INPUT_METHOD_SERVICE);
        if (imm != null) imm.showSoftInput(valueBox, InputMethodManager.SHOW_IMPLICIT);
        keyboardUp = true;
    }

    /** Shows the keyboard, or hides it when it is up. */
    private void toggleKeyboard() {
        if (!keyboardUp) {
            showInput();
            return;
        }
        InputMethodManager imm = (InputMethodManager) getSystemService(INPUT_METHOD_SERVICE);
        if (imm != null) imm.hideSoftInputFromWindow(valueBox.getWindowToken(), 0);
        keyboardUp = false;
    }

    /** The range the tools change: from the marked corner to the selected cell, or the selected cell alone. */
    private int[] toolRange() {
        // A range dragged on the grid, or picked by a heading, comes first.
        if (grid.rangeOn()) return grid.selectedRect();
        int r = grid.selRow(), c = grid.selCol();
        return new int[]{rangeR >= 0 ? rangeR : r, rangeR >= 0 ? rangeC : c, r, c};
    }

    /** True when a range is set: marked on the Home tab, or dragged or picked by a heading on the grid. */
    private boolean hasRange() { return rangeR >= 0 || grid.rangeOn(); }

    /** The range as {r1, c1, r2, c2} with the top-left corner first. */
    private int[] selectedRange() {
        int[] g = toolRange();
        return SelectionEdit.rect(g[0], g[1], g[2], g[3]);
    }

    private Workbook.Sheet currentSheet() { return wb.sheets.get(sheetIndex); }

    /** While the total switch is on, the status line shows the total of the marked range; off, it clears that. */
    private void updateTotals() {
        if (wb == null || status == null) return;
        // A range dragged on the grid shows its totals even when the switch is off.
        if (!showTotals && !grid.rangeOn()) {
            if (totalLine) {
                totalLine = false;
                status.setText(wb.isDirty() ? "هناك تعديلات غير محفوظة" : "");
            }
            return;
        }
        String base = wb.isDirty() ? "هناك تعديلات غير محفوظة. " : "";
        totalLine = true;
        if (!hasRange()) {
            status.setText(base + "حدّد منطقة لتظهر المجموع");
            return;
        }
        int[] g = selectedRange();
        double[] s = Workbook.sumRange(currentSheet(), g[0], g[1], g[2], g[3]);
        long cells = SelectionEdit.cellCount(g);
        status.setText(base + "عدد الخانات: " + cells + "، المجموع: " + plainNumber(s[0]) + "، عدد الأرقام: " + (int) s[1]);
    }

    @Override
    public void onRangeChanged(boolean on, int anchorRow, int anchorCol) {
        updateTotals();
    }

    /** True when the sheet protection stops widths (rows false) or heights (rows true) from changing. */
    @Override
    public boolean sizeLocked(boolean rows) {
        return wb != null && SheetRules.sizeLocked(currentSheet(), rows);
    }

    /** A border drag on a protected sheet is refused with the same note as the other protected changes. */
    @Override
    public void onSizeRefused() {
        Toast.makeText(this, SheetRules.LOCKED_SHEET, Toast.LENGTH_LONG).show();
    }

    /** A total written with at most six decimals and no trailing zeros, for showing only. */
    private static String plainNumber(double v) {
        return java.math.BigDecimal.valueOf(v).setScale(6, java.math.RoundingMode.HALF_UP)
                .stripTrailingZeros().toPlainString();
    }

    /** The name of the device font shown for the selected cell (the default when the file's own face is used). */
    private String toolFaceName() {
        ScreenLooks.Look here = looks.get(sheetIndex, grid.selRow(), grid.selCol());
        String face = here == null ? null : here.fontFace;
        for (int i = 0; i < ScreenLooks.FONT_FACES.length; i++) {
            if (ScreenLooks.FONT_FACES[i].equals(face)) return ScreenLooks.FONT_FACE_NAMES[i];
        }
        return ScreenLooks.FONT_FACE_NAMES[0];
    }

    /** Picks a device font for the marked range or the selected cell. Screen only. */
    private void toolPickFace() {
        if (wb == null) return;
        roundedBuilder().setTitle("نوع الخط")
                .setItems(ScreenLooks.FONT_FACE_NAMES, (d, which) -> {
                    final String face = ScreenLooks.FONT_FACES[which];
                    toolShownSet("تم تغيير نوع الخط إلى " + ScreenLooks.FONT_FACE_NAMES[which], l -> l.fontFace = face);
                })
                .setNegativeButton("إلغاء", null).show();
    }

    /** The ready-made cell styles, and a choice that clears the look on screen. Screen only. */
    private void pickCellStyle() {
        if (wb == null) return;
        final int presets = ScreenLooks.PRESET_NAMES.length;
        final String[] names = new String[presets + 1];
        System.arraycopy(ScreenLooks.PRESET_NAMES, 0, names, 0, presets);
        names[presets] = "بدون نمط";
        roundedBuilder().setTitle("نمط الخلية")
                .setItems(names, (d, which) -> {
                    if (which == presets) {
                        toolClearShown();
                    } else {
                        toolShownSet("تم تطبيق نمط " + names[which], l -> ScreenLooks.overlay(ScreenLooks.preset(which), l));
                    }
                })
                .setNegativeButton("إلغاء", null).show();
    }

    /** Checks that a marked range is set, and that it is not bigger than the screen-only look can cover. */
    private boolean toolRangeReady() {
        if (wb == null) return false;
        if (!hasRange()) {
            Toast.makeText(this, "حدّد المنطقة أولا من الصفحة الرئيسية: خانة البداية ثم الأخيرة", Toast.LENGTH_LONG).show();
            return false;
        }
        int[] g = toolRange();
        long cells = (long) (Math.abs(g[2] - g[0]) + 1) * (Math.abs(g[3] - g[1]) + 1);
        if (cells > ScreenLooks.MAX_RANGE_CELLS) {
            Toast.makeText(this, "المنطقة كبيرة جدا، اختر منطقة أصغر", Toast.LENGTH_LONG).show();
            return false;
        }
        return true;
    }

    /** One of the five figures (sum, average, count, smallest, largest) for the marked range, shown only. */
    private void toolFunction() {
        if (!toolRangeReady()) return;
        roundedBuilder().setTitle("وظيفة")
                .setItems(RangeStats.NAMES, (d, which) -> toolShowFunction(which))
                .setNegativeButton("إلغاء", null).show();
    }

    private void toolShowFunction(int fn) {
        int[] g = toolRange();
        Double v = RangeStats.compute(currentSheet(), fn, g[0], g[1], g[2], g[3]);
        String shown = v == null ? "لا توجد أرقام في المنطقة" : RangeStats.format(v);
        roundedBuilder().setTitle(RangeStats.NAMES[fn])
                .setMessage(shown + "\n\nالنتيجة تظهر هنا فقط، ولا تُكتب في الملف.")
                .setPositiveButton("حسنا", null).show();
    }

    /** Most lines a pivot shows on screen; the total line always adds up every line. */
    private static final int PIVOT_LINES = 50;

    /**
     * A pivot of the marked range, shown only: the first row is the header, the first column gives the lines and the
     * last column gives the figures. Nothing is written into the file.
     */
    private void toolPivot() {
        if (!toolRangeReady()) return;
        int[] g = toolRange();
        List<SheetPivot.Group> groups = SheetPivot.build(currentSheet(), g[0], g[1], g[2], g[3]);
        if (groups.isEmpty()) {
            Toast.makeText(this, "المنطقة تحتاج صفا للعناوين وصفا للبيانات على الأقل", Toast.LENGTH_LONG).show();
            return;
        }
        StringBuilder text = new StringBuilder();
        int shown = Math.min(groups.size(), PIVOT_LINES);
        for (int i = 0; i < shown; i++) text.append(pivotLine(groups.get(i))).append('\n');
        text.append(pivotLine(SheetPivot.total(groups)));
        String note = (shown < groups.size() ? "يظهر أول " + PIVOT_LINES + " سطرا. " : "")
                + "الجدول يظهر هنا فقط، ولا يُكتب في الملف، والملف الأصلي لا يتغير.";
        roundedBuilder().setTitle("الجدول المحوري")
                .setMessage(text + "\n\n" + note)
                .setPositiveButton("حسنا", null).show();
    }

    /** One line of a pivot: the label, its row count, and the sum and average when it has numbers. */
    private static String pivotLine(SheetPivot.Group grp) {
        String line = grp.label + ": " + grp.rows + " صف";
        if (grp.numbers > 0) {
            line += "، المجموع " + RangeStats.format(grp.sum) + "، المتوسط " + RangeStats.format(grp.average());
        }
        return line;
    }

    /** Most bars a preview shows; a longer range shows its first rows only, and the box says so. */
    private static final int CHART_BARS = 40;

    /** A bar preview of the first column of the marked range, one bar per row. Shown only; nothing is drawn into the file. */
    private void toolChart() {
        if (!toolRangeReady()) return;
        int[] g = toolRange();
        int r1 = Math.min(g[0], g[2]), r2 = Math.max(g[0], g[2]), col = Math.min(g[1], g[3]);
        int last = Math.min(r2, r1 + CHART_BARS - 1);
        double[] values = RangeStats.column(currentSheet(), col, r1, last);
        int numbers = 0;
        for (double v : values) if (!Double.isNaN(v)) numbers++;
        if (numbers == 0) {
            Toast.makeText(this, "لا توجد أرقام في أول عمود من المنطقة", Toast.LENGTH_LONG).show();
            return;
        }
        String note = (last < r2 ? "يظهر أول " + CHART_BARS + " صفا من المنطقة. " : "")
                + "المخطط يظهر هنا فقط، ولا يُكتب في الملف.";
        roundedBuilder().setTitle("مخطط")
                .setView(new BarPreview(this, values))
                .setMessage(note)
                .setPositiveButton("حسنا", null).show();
    }

    /** Asks which rule and value to mark rows by, for the marked range. */
    private void toolCondition() {
        if (!toolRangeReady()) return;
        roundedBuilder().setTitle("التنسيق الشرطي")
                .setItems(ConditionMark.NAMES, (d, which) -> toolAskConditionValue(which))
                .setNegativeButton("إلغاء", null).show();
    }

    private void toolAskConditionValue(final int rule) {
        final EditText input = new EditText(this);
        input.setInputType(InputType.TYPE_CLASS_NUMBER | InputType.TYPE_NUMBER_FLAG_DECIMAL | InputType.TYPE_NUMBER_FLAG_SIGNED);
        input.setHint("القيمة");
        roundedBuilder().setTitle("تمييز الصفوف " + ConditionMark.NAMES[rule])
                .setView(input)
                .setPositiveButton("تطبيق", (d, w) -> toolMarkRule(rule, input.getText().toString()))
                .setNegativeButton("إلغاء", null).show();
    }

    /**
     * Marks the rows of the first column of the marked range that meet the rule, with the same tint as duplicates.
     * The mark stays on screen until it is removed; the file is not changed.
     */
    private void toolMarkRule(int rule, String typed) {
        double value;
        try {
            value = Double.parseDouble(westernDigits(typed).trim());
        } catch (NumberFormatException e) {
            Toast.makeText(this, "اكتب رقما", Toast.LENGTH_SHORT).show();
            return;
        }
        int[] g = toolRange();
        int r1 = Math.min(g[0], g[2]), r2 = Math.max(g[0], g[2]), col = Math.min(g[1], g[3]);
        boolean[] marks = ConditionMark.mark(currentSheet(), col, r1, r2, rule, value);
        grid.setMarkedRows(col, marks);
        status.setText((wb.isDirty() ? "هناك تعديلات غير محفوظة. " : "") + "تم تمييز " + ConditionMark.count(marks) + " صف");
        roundedBuilder().setTitle("تم التمييز")
                .setMessage("تم تمييز " + ConditionMark.count(marks) + " صف. التمييز يظهر هنا فقط، ولا يُكتب في الملف.")
                .setPositiveButton("حسنا", null)
                .setNeutralButton("إزالة التمييز", (d, w) -> clearDuplicates())
                .show();
    }

    /** Arabic-Indic digits and the Arabic decimal mark turned into the usual ones, for a typed number. */
    private static String westernDigits(String s) {
        StringBuilder out = new StringBuilder(s.length());
        for (int i = 0; i < s.length(); i++) {
            char ch = s.charAt(i);
            if (ch >= '\u0660' && ch <= '\u0669') out.append((char) ('0' + (ch - '\u0660')));
            else if (ch == '\u066B') out.append('.');
            else if (ch == '\u066C') continue;
            else out.append(ch);
        }
        return out.toString();
    }

    /** Shows the total of the marked range in a box. Nothing is written into the file. */
    private void toolAutoSum() {
        if (!hasRange()) {
            Toast.makeText(this, "حدّد المنطقة أولا من الصفحة الرئيسية: خانة البداية ثم الأخيرة", Toast.LENGTH_LONG).show();
            return;
        }
        int[] g = toolRange();
        double[] s = Workbook.sumRange(currentSheet(), g[0], g[1], g[2], g[3]);
        roundedBuilder().setTitle("جمع تلقائي")
                .setMessage("المجموع: " + plainNumber(s[0]) + "\nعدد الأرقام: " + (int) s[1]
                        + "\n\nالمجموع يظهر هنا فقط، ولا يُكتب في الملف.")
                .setPositiveButton("حسنا", null).show();
    }

    /** After a tool ran: shows the change in the grid, or the reason nothing changed. */
    private void toolDone(boolean changed, String done, String notDone) {
        if (changed) {
            grid.refresh();
            status.setText(wb.isDirty() ? "هناك تعديلات غير محفوظة" : "");
            Toast.makeText(this, done, Toast.LENGTH_SHORT).show();
        } else {
            Toast.makeText(this, notDone, Toast.LENGTH_LONG).show();
        }
    }

    /** Colours of the tools panel: a grey body with white cards, and greyed controls for what the app cannot do yet. */
    private static final int PANEL_GREY = 0xFFEFEFEF;
    private static final int PANEL_INK = 0xFF222222;
    private static final int PANEL_GREYED = 0xFFB5B5B5;
    private static final int PANEL_LABEL = 0xFF666666;
    private static final int PANEL_GREEN = 0xFF217346;
    // Colours used on more than one screen. Each value is the one the screens always used.
    private static final int INK_TEXT = 0xFF222222;
    private static final int MUTED_TEXT = 0xFF666666;
    private static final int LINE_GREY = 0xFFEEEEEE;
    private static final int RULE_GREY = 0xFFDDDDDD;
    private static final int ACCENT_ORANGE = 0xFFFF9800;
    private static final int DONE_GREEN = 0xFF2E7D32;
    private static final int DONE_GREEN_PALE = 0xFFE8F5E9;
    /** The save pill's colour follows the file that is open: orange for a Word file, green for a sheet, blue for a deck. */
    private static final int SAVE_PILL_ORANGE = 0xFFD2691E;
    private static final int SAVE_PILL_GREEN = 0xFF217346;
    private static final int SAVE_PILL_BLUE = 0xFF1A56DB;
    /** The blue of a control of the search panel that works: bright and luminous, so it never reads as faded. */
    private static final int FIND_ON_BLUE = 0xFF64B5F6;
    private static final int SHADE_GREY = 0xFFD0D0D0;
    private static final int HINT_GREY = 0xFF9E9E9E;
    /** The longest side a picture is decoded at for the preview; bigger pictures are shrunk while decoding. */
    private static final int MAX_PREVIEW_SIDE = 2048;

    /**
     * A tap in the tools panel: a pick keeps the panel open, except the keyboard and the screen rotation, which close it
     * (see ToolsPanel.closesOnPick); a greyed control says why it is not supported yet and keeps the panel open; a working one then runs.
     */
    private void toolTap(final Dialog sheet, ToolsPanel.Control c, Runnable act) {
        boolean word = wordNow();
        if (ToolsPanel.closesOnPickFor(c, word)) sheet.dismiss();
        if (!ToolsPanel.supportedFor(c, word)) {
            Toast.makeText(this, ToolsPanel.reasonFor(c, word), Toast.LENGTH_SHORT).show();
            return;
        }
        if (word) wordAct(c).run();
        else act.run();
    }

    /** The tools panel that is open now, so that no older panel can stay on the screen under a new one. */
    private Dialog toolsSheet;
    private static final int TOOL_CARD_RADIUS_DP = 12;

    /** An icon in a row of the tools panel. Greyed when the app cannot do it; the colour is used for the icon when it works. */
    private ImageView toolIcon(final Dialog sheet, final ToolsPanel.Control c, int res, int colour, final Runnable act, String desc) {
        boolean on = ToolsPanel.supportedFor(c, wordNow());
        ImageView v = new ImageView(this);
        v.setImageDrawable(glyph(res, on ? colour : tone(PANEL_GREYED)));
        v.setScaleType(ImageView.ScaleType.FIT_CENTER);
        v.setPadding(dp(9), dp(9), dp(9), dp(9));
        v.setMinimumWidth(dp(PhoneFit.TOUCH_DP));
        v.setMinimumHeight(dp(PhoneFit.TOUCH_DP));
        v.setContentDescription(on ? desc : desc + ", " + ToolsPanel.reasonFor(c, wordNow()));
        v.setOnClickListener(x -> toolTap(sheet, c, act));
        return v;
    }

    /** An icon that only labels a row: it does nothing when tapped. */
    private ImageView toolDecor(int res, int colour, String desc) {
        ImageView v = new ImageView(this);
        v.setImageDrawable(glyph(res, colour));
        v.setScaleType(ImageView.ScaleType.FIT_CENTER);
        v.setPadding(dp(9), dp(9), dp(9), dp(9));
        v.setMinimumWidth(dp(PhoneFit.TOUCH_DP));
        v.setMinimumHeight(dp(PhoneFit.TOUCH_DP));
        v.setContentDescription(desc);
        return v;
    }

    /** A coloured dot in a row of the tools panel, for a highlight colour; faded when the app cannot do it yet. */
    private ImageView toolDot(final Dialog sheet, final ToolsPanel.Control c, int argb, String desc) {
        boolean on = ToolsPanel.supportedFor(c, wordNow());
        int colour = on ? argb : ((argb & 0x00FFFFFF) | 0x66000000);
        ImageView v = new ImageView(this);
        v.setImageDrawable(new ColourSwatch(colour, dp(24), 0));
        v.setScaleType(ImageView.ScaleType.FIT_XY);
        v.setMinimumWidth(dp(PhoneFit.TOUCH_DP));
        v.setMinimumHeight(dp(PhoneFit.TOUCH_DP));
        v.setContentDescription(on ? desc : desc + ", " + ToolsPanel.reasonFor(c, wordNow()));
        v.setOnClickListener(x -> toolTap(sheet, c, null));
        return v;
    }

    /** A text button in a row of the tools panel, greyed when the app cannot do it. */
    private TextView toolText(final Dialog sheet, final ToolsPanel.Control c, String label, final Runnable act) {
        TextView t = new TextView(this);
        boolean on = ToolsPanel.supportedFor(c, wordNow());
        t.setText(label);
        t.setTextSize(TypedValue.COMPLEX_UNIT_SP, 14);
        t.setTextColor(on ? tone(PANEL_INK) : tone(PANEL_GREYED));
        t.setGravity(Gravity.CENTER);
        t.setPadding(dp(6), dp(10), dp(6), dp(10));
        t.setMinHeight(dp(PhoneFit.TOUCH_DP));
        t.setOnClickListener(x -> toolTap(sheet, c, act));
        return t;
    }

    /** A white rounded card that holds rows of the tools panel. */
    private LinearLayout toolCard(LinearLayout body) {
        LinearLayout card = new LinearLayout(this);
        card.setOrientation(LinearLayout.VERTICAL);
        GradientDrawable bg = new GradientDrawable();
        bg.setColor(tone(Color.WHITE));
        bg.setCornerRadius(dp(TOOL_CARD_RADIUS_DP));
        card.setBackground(bg);
        card.setPadding(dp(4), dp(2), dp(4), dp(2));
        LinearLayout.LayoutParams lp = new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT);
        lp.setMargins(0, dp(4), 0, dp(4));
        body.addView(card, lp);
        return card;
    }

    /** A row in a card: items share the width equally. A thin line separates it from the row above. */
    private LinearLayout toolRow(LinearLayout card) {
        return toolRow(card, 0);
    }

    /** A row in a card; its line above stops short of the right edge by the given width, where the icon column is. */
    private LinearLayout toolRow(LinearLayout card, int lineInsetRightPx) {
        if (card.getChildCount() > 0) {
            View line = new View(this);
            line.setBackgroundColor(tone(0xFFE6E6E6));
            LinearLayout.LayoutParams lp = new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT, dp(1));
            lp.rightMargin = lineInsetRightPx;
            card.addView(line, lp);
        }
        LinearLayout row = new LinearLayout(this);
        row.setLayoutDirection(View.LAYOUT_DIRECTION_LTR);
        row.setOrientation(LinearLayout.HORIZONTAL);
        row.setGravity(Gravity.CENTER_VERTICAL);
        row.setMinimumHeight(dp(PhoneFit.TOUCH_DP));
        card.addView(row, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT));
        return row;
    }

    /** Adds an item to a row, sharing the width with the others. */
    private void toolAdd(LinearLayout row, View item) {
        row.addView(item, new LinearLayout.LayoutParams(0, LinearLayout.LayoutParams.MATCH_PARENT, 1f));
    }

    /** A grey section label above a card. */
    private void toolHeading(LinearLayout body, String text) {
        TextView h = new TextView(this);
        h.setText(text);
        h.setTextSize(TypedValue.COMPLEX_UNIT_SP, 13);
        h.setTextColor(tone(PANEL_LABEL));
        h.setPadding(dp(4), dp(10), 0, 0);
        body.addView(h);
    }

    /** Bold, italic, underline or strike-through for the range: the opposite of the selected cell's state. */
    /** Turns the subscript or superscript of the selected cell on, or back off. Shown on screen only; the file is not changed. */
    private void toolScript(final String kind, final String name) {
        Workbook.Style s = shownStyle(grid.selRow(), grid.selCol());
        final String next = kind.equals(s.script) ? "none" : kind;
        toolShownSet("none".equals(next) ? "تم إيقاف " + name : "تم تفعيل " + name, l -> l.script = next);
    }

    private void toolFontFlag(Workbook.FontFlag flag, String name) {
        Workbook.Style s = shownStyle(grid.selRow(), grid.selCol());
        boolean cur = flag == Workbook.FontFlag.BOLD ? s.bold : flag == Workbook.FontFlag.ITALIC ? s.italic
                : flag == Workbook.FontFlag.UNDERLINE ? s.underline : s.strike;
        final boolean on = !cur;
        toolShownSet(on ? "تم تفعيل " + name : "تم إيقاف " + name, l -> {
            if (flag == Workbook.FontFlag.BOLD) l.bold = on;
            else if (flag == Workbook.FontFlag.ITALIC) l.italic = on;
            else if (flag == Workbook.FontFlag.UNDERLINE) l.underline = on;
            else l.strike = on;
        });
    }

    /** The font size one step bigger or smaller than the selected cell's, kept between 6 and 72 points. */
    private void toolFontSize(int step) {
        Workbook.Style s = shownStyle(grid.selRow(), grid.selCol());
        int cur = Math.round(s.fontSize);
        final int next = Math.max(6, Math.min(72, cur + step));
        if (next == cur) {
            Toast.makeText(this, step > 0 ? "الخط وصل للحجم الكبير الممكن (72)" : "الخط وصل للحجم الصغير الممكن (6)",
                    Toast.LENGTH_LONG).show();
            return;
        }
        toolShownSet("تم تغيير حجم الخط: " + next, l -> l.fontSize = (float) next);
    }

    /** The indent of the selected cell moves one step, from 0 to 15. A step up on a cell with no left or right alignment left-aligns it, as Excel does. */
    private void toolIndent(int step) {
        Workbook.Style s = shownStyle(grid.selRow(), grid.selCol());
        int cur = s.indent;
        final int next = Math.max(0, Math.min(15, cur + step));
        if (next == cur) {
            Toast.makeText(this, step > 0 ? "المسافة وصلت للحد الأقصى (15)" : "لا توجد مسافة يمكن تقليصها", Toast.LENGTH_SHORT).show();
            return;
        }
        final boolean leftIt = step > 0 && !"left".equals(s.halign) && !"right".equals(s.halign);
        toolShownSet((step > 0 ? "تم زيادة المسافة إلى " : "تم تقليل المسافة إلى ") + next, l -> {
            l.indent = next;
            if (leftIt) l.halign = "left";
        });
    }

    /** The font colour for the range. */
    private void toolFontColor(int argb, String name) {
        toolShownSet("تم تغيير لون الخط إلى " + name, l -> l.fontColor = argb);
    }

    /** The keyboard icon in the tools panel: the panel has closed, and the keyboard opens for the selected cell. */
    private void toolsKeyboard() {
        if (mode.isEditing()) showInput();
        else startEdit();
    }

    /** The top strip of the tools panel: close, keyboard, then the four tabs; the open tab is green with a bar. */
    private View toolStrip(final Dialog sheet, final int current, final LinearLayout root) {
        // The strip runs left to right whatever the language: the close and keyboard icons stay on the left,
        // and the tabs follow in the order of the reference, with the Home tab at the right end.
        LinearLayout strip = new LinearLayout(this);
        strip.setLayoutDirection(View.LAYOUT_DIRECTION_LTR);
        strip.setOrientation(LinearLayout.HORIZONTAL);
        strip.setGravity(Gravity.CENTER_VERTICAL);
        strip.setBackgroundColor(tone(Color.WHITE));
        ImageView close = toolIcon(sheet, ToolsPanel.Control.CLOSE, R.drawable.tb_x, tone(PANEL_INK), () -> { }, "إغلاق الأدوات");
        close.setOnClickListener(v -> sheet.dismiss());
        strip.addView(close, new LinearLayout.LayoutParams(dp(PhoneFit.TOUCH_DP), dp(48)));
        ImageView keyboard = toolIcon(sheet, ToolsPanel.Control.KEYBOARD, R.drawable.tb_keyboard, tone(PANEL_INK), () -> toolsKeyboard(), "فتح لوحة المفاتيح");
        strip.addView(keyboard, new LinearLayout.LayoutParams(dp(PhoneFit.TOUCH_DP), dp(48)));
        final HorizontalScrollView tabs = new HorizontalScrollView(this);
        tabs.setHorizontalScrollBarEnabled(false);
        LinearLayout row = new LinearLayout(this);
        row.setLayoutDirection(View.LAYOUT_DIRECTION_LTR);
        row.setOrientation(LinearLayout.HORIZONTAL);
        final boolean word = wordNow();
        for (int i = 0; i < ToolsPanel.TABS.length; i++) {
            final int index = i;
            boolean open = i == current;
            boolean works = ToolsPanel.tabSupportedFor(index, word);
            // The open tab of a sheet is green; a Word file marks it in ink with a blue line, as its own copy does.
            boolean marked = open && works;
            TextView t = new TextView(this);
            t.setText(ToolsPanel.tabLabel(index, word));
            t.setTextSize(TypedValue.COMPLEX_UNIT_SP, 14);
            t.setGravity(Gravity.CENTER);
            t.setPadding(dp(10), dp(12), dp(10), dp(8));
            t.setTextColor(!works ? tone(PANEL_GREYED) : marked && !word ? tone(PANEL_GREEN) : tone(PANEL_INK));
            t.setTypeface(marked ? Typeface.DEFAULT_BOLD : Typeface.DEFAULT);
            t.setContentDescription(ToolsPanel.tabLabel(index, word));
            t.setOnClickListener(v -> {
                if (!works) {
                    Toast.makeText(this, ToolsPanel.WORD_REVIEW_REASON, Toast.LENGTH_SHORT).show();
                } else if (!open) {
                    rebuildToolsTab(sheet, root, index, Integer.compare(index, current), tabs.getScrollX());
                }
            });
            LinearLayout tab = new LinearLayout(this);
            tab.setOrientation(LinearLayout.VERTICAL);
            tab.addView(t, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.WRAP_CONTENT, LinearLayout.LayoutParams.WRAP_CONTENT));
            View bar = new View(this);
            bar.setBackgroundColor(marked ? tone(word ? WORD_BLUE : PANEL_GREEN) : Color.TRANSPARENT);
            tab.addView(bar, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT, dp(3)));
            row.addView(tab, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.WRAP_CONTENT, LinearLayout.LayoutParams.WRAP_CONTENT));
        }
        tabs.addView(row);
        // The Home tab is the last one at the right end: show that end when the tabs are wider than the screen.
        tabs.post(() -> {
            if (current == ToolsPanel.HOME_TAB) tabs.fullScroll(View.FOCUS_RIGHT);
        });
        strip.addView(tabs, new LinearLayout.LayoutParams(0, LinearLayout.LayoutParams.WRAP_CONTENT, 1f));
        strip.setTag(tabs);
        return strip;
    }

    /** A tile of a tab: a white rounded card with an icon above its label, greyed when the app cannot do it yet. */
    private LinearLayout toolTile(final Dialog sheet, final ToolsPanel.Control c, int res, String label, final Runnable act) {
        return toolTile(sheet, c, res, label, act, false);
    }

    /** A tile; the Word copy's tiles are a little smaller, as in its reference. */
    private LinearLayout toolTile(final Dialog sheet, final ToolsPanel.Control c, int res, String label, final Runnable act, boolean word) {
        boolean on = ToolsPanel.supportedFor(c, wordNow());
        LinearLayout tile = new LinearLayout(this);
        tile.setOrientation(LinearLayout.VERTICAL);
        tile.setGravity(Gravity.CENTER);
        GradientDrawable bg = new GradientDrawable();
        bg.setColor(tone(Color.WHITE));
        bg.setCornerRadius(dp(TOOL_CARD_RADIUS_DP));
        tile.setBackground(bg);
        tile.setPadding(dp(4), dp(word ? 8 : 12), dp(4), dp(word ? 8 : 10));
        ImageView icon = new ImageView(this);
        icon.setImageDrawable(glyph(res, on ? tone(PANEL_INK) : tone(PANEL_GREYED)));
        icon.setScaleType(ImageView.ScaleType.FIT_CENTER);
        int iconDp = word ? 24 : 30;
        tile.addView(icon, new LinearLayout.LayoutParams(dp(iconDp), dp(iconDp)));
        TextView t = new TextView(this);
        t.setText(label);
        t.setTextSize(TypedValue.COMPLEX_UNIT_SP, 13);
        t.setTextColor(on ? tone(PANEL_INK) : tone(PANEL_GREYED));
        t.setGravity(Gravity.CENTER);
        LinearLayout.LayoutParams tl = new LinearLayout.LayoutParams(LinearLayout.LayoutParams.WRAP_CONTENT, LinearLayout.LayoutParams.WRAP_CONTENT);
        tl.setMargins(0, dp(word ? 4 : 6), 0, 0);
        tile.addView(t, tl);
        tile.setContentDescription(on ? label : label + ", " + ToolsPanel.reasonFor(c, wordNow()));
        tile.setOnClickListener(x -> toolTap(sheet, c, act));
        return tile;
    }

    /** A line of tiles, sharing the width equally. */
    private void toolTiles(LinearLayout body, View... tiles) {
        LinearLayout line = new LinearLayout(this);
        line.setLayoutDirection(View.LAYOUT_DIRECTION_LTR);
        line.setOrientation(LinearLayout.HORIZONTAL);
        for (View t : tiles) {
            LinearLayout.LayoutParams lp = new LinearLayout.LayoutParams(0, LinearLayout.LayoutParams.WRAP_CONTENT, 1f);
            lp.setMargins(dp(4), dp(4), dp(4), dp(4));
            line.addView(t, lp);
        }
        body.addView(line, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT));
    }

    /** The kinds of the left end of a list row: nothing, a switch, or a chevron. */
    private static final int KIND_PLAIN = 0, KIND_SWITCH = 1, KIND_CHEVRON = 2;

    /**
     * A row of a card: at the left a switch, a chevron or nothing; then the label, right-aligned; then the icon.
     * A switch row flips in place and keeps the panel open; the other rows run as a tap in the panel does (see toolTap).
     */
    private void toolListRow(final Dialog sheet, LinearLayout card, final ToolsPanel.Control c, String label, int res,
                             final Runnable act, int kind, boolean on) {
        toolListRowLook(sheet, card, c, label, null, res, act, kind, on, false);
    }

    /**
     * A row of a Word card, as in its reference: the line above stops before the icon column, the chevron is light grey,
     * the label is larger, and a row may carry a greyed sub-label between its chevron and its label.
     */
    private void toolListRowLook(final Dialog sheet, LinearLayout card, final ToolsPanel.Control c, String label, String sub, int res,
                             final Runnable act, int kind, boolean on, boolean word) {
        final boolean works = ToolsPanel.supportedFor(c, wordNow());
        LinearLayout row = toolRow(card, word ? dp(PhoneFit.TOUCH_DP) : 0);
        final android.widget.Switch sw = kind == KIND_SWITCH ? new android.widget.Switch(this) : null;
        if (sw != null) {
            sw.setChecked(on);
            sw.setEnabled(works);
            sw.setClickable(false);
            sw.setFocusable(false);
            row.addView(sw, new LinearLayout.LayoutParams(dp(60), LinearLayout.LayoutParams.WRAP_CONTENT));
        } else if (kind == KIND_CHEVRON) {
            ImageView chev = toolDecor(R.drawable.tb_chevron_right, works ? tone(word ? PANEL_CHEVRON : PANEL_INK) : tone(PANEL_GREYED), label);
            toolFixed(row, chev, dp(PhoneFit.TOUCH_DP));
        } else {
            toolFixed(row, new View(this), dp(PhoneFit.TOUCH_DP));
        }
        if (sub != null) {
            TextView s = new TextView(this);
            s.setText(sub);
            s.setTextSize(TypedValue.COMPLEX_UNIT_SP, 14);
            s.setTextColor(tone(PANEL_GREYED));
            s.setGravity(Gravity.LEFT | Gravity.CENTER_VERTICAL);
            s.setSingleLine(true);
            s.setPadding(dp(6), 0, dp(6), 0);
            toolAdd(row, s);
        }
        TextView t = toolLabel(label);
        t.setTextColor(works ? tone(PANEL_INK) : tone(PANEL_GREYED));
        if (word) t.setTextSize(TypedValue.COMPLEX_UNIT_SP, 16);
        if (sub != null) row.addView(t, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.WRAP_CONTENT, LinearLayout.LayoutParams.MATCH_PARENT));
        else toolAdd(row, t);
        toolFixed(row, toolDecor(res, works ? tone(PANEL_INK) : tone(PANEL_GREYED), label), dp(PhoneFit.TOUCH_DP));
        row.setOnClickListener(x -> {
            if (!works) {
                Toast.makeText(this, ToolsPanel.reasonFor(c, wordNow()), Toast.LENGTH_SHORT).show();
            } else if (sw != null) {
                act.run();
                sw.setChecked(!sw.isChecked());
            } else {
                toolTap(sheet, c, act);
            }
        });
    }

    /** A text with an icon before it, for a button inside a row; greyed when the app cannot do it yet. */
    private LinearLayout toolIconText(final Dialog sheet, final ToolsPanel.Control c, String label, int res, final Runnable act) {
        boolean on = ToolsPanel.supportedFor(c, wordNow());
        int colour = on ? tone(PANEL_INK) : tone(PANEL_GREYED);
        LinearLayout box = new LinearLayout(this);
        box.setOrientation(LinearLayout.HORIZONTAL);
        box.setGravity(Gravity.CENTER);
        box.setPadding(dp(4), 0, dp(4), 0);
        ImageView icon = new ImageView(this);
        icon.setImageDrawable(glyph(res, colour));
        icon.setScaleType(ImageView.ScaleType.FIT_CENTER);
        box.addView(icon, new LinearLayout.LayoutParams(dp(20), dp(20)));
        TextView t = new TextView(this);
        t.setText(label);
        t.setTextSize(TypedValue.COMPLEX_UNIT_SP, 14);
        t.setTextColor(colour);
        t.setPadding(dp(6), 0, 0, 0);
        box.addView(t, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.WRAP_CONTENT, LinearLayout.LayoutParams.WRAP_CONTENT));
        box.setContentDescription(on ? label : label + ", " + ToolsPanel.reasonFor(c, wordNow()));
        box.setOnClickListener(x -> toolTap(sheet, c, act));
        return box;
    }

    private void toolBorders(Workbook.BorderMode mode) {
        int[] g = toolRange();
        toolModelDone(wb.setBorders(currentSheet(), g[0], g[1], g[2], g[3], mode), "تم وضع الحدود",
                "لم يتغير شيء في الحدود، فالخانات فيها حدود بهذا الشكل");
    }

    private void toolFormat(String code) {
        int[] g = toolRange();
        toolModelDone(wb.setNumberFormat(currentSheet(), g[0], g[1], g[2], g[3], code), "تم تغيير شكل الرقم",
                "لم يتغير شيء، فالخانات موجودة بهذا الشكل أصلا");
    }

    private void toolDecimal(boolean more) {
        int[] g = toolRange();
        toolModelDone(wb.changeDecimals(currentSheet(), g[0], g[1], g[2], g[3], more), "تم تغيير الأرقام العشرية",
                "لا يمكن تغيير الأرقام العشرية في هذه الخانات");
    }

    private void toolWrap(boolean on) {
        toolShownSet(on ? "تم تفعيل التفاف النص" : "تم إيقاف التفاف النص", l -> l.wrap = on);
    }

    /** The note that goes with every change that only shows on this screen. */
    private static final String SHOWN_ONLY = "للعرض هنا فقط، ولا يُكتب في الملف";

    /** The note for a change written into the workbook copy in memory, which the original file does not get. */
    private static final String MODEL_NOTE = "لا يُحفظ في الملف الأصلي";

    /** Like toolDone, for a change written into the workbook model: the status and the toast say it is not saved to the file. */
    private void toolModelDone(boolean changed, String done, String notDone) {
        if (changed) {
            grid.refresh();
            autosaveSheet();
            status.setText("هناك تعديلات: " + MODEL_NOTE);
            Toast.makeText(this, done + ". " + MODEL_NOTE, Toast.LENGTH_LONG).show();
        } else {
            Toast.makeText(this, notDone, Toast.LENGTH_LONG).show();
        }
    }

    /** The style of a cell as the member sees it: the file's style with the screen-only changes applied. */
    private Workbook.Style shownStyle(int r, int c) {
        return ScreenLooks.apply(wb.styleAt(currentSheet(), r, c), looks.get(sheetIndex, r, c));
    }

    /** Applies a screen-only change to the marked range, or the selected cell, and says it is for this view only. */
    private void toolShownSet(String done, java.util.function.Consumer<ScreenLooks.Look> change) {
        int[] g = toolRange();
        if (!looks.setRange(sheetIndex, g[0], g[1], g[2], g[3], change)) {
            Toast.makeText(this, "المنطقة كبيرة جدا، اختر منطقة أصغر", Toast.LENGTH_LONG).show();
            return;
        }
        toolShownDone(done);
    }

    private void toolShownDone(String done) {
        lookChanged();
        status.setText((wb.isDirty() ? "هناك تعديلات غير محفوظة. " : "") + SHOWN_ONLY);
        Toast.makeText(this, done + ". " + SHOWN_ONLY, Toast.LENGTH_LONG).show();
    }

    /**
     * Widens or narrows the selected column (column true), or makes the selected row taller or shorter, on this
     * screen only. The panel stays open. A protected sheet that locks the size is refused; one that does not is
     * allowed, and the note says so.
     */
    private void toolResize(boolean column, int dir) {
        if (wb == null) return;
        Workbook.Sheet sh = currentSheet();
        if (SheetRules.sizeLocked(sh, !column)) {
            Toast.makeText(this, SheetRules.LOCKED_SHEET, Toast.LENGTH_LONG).show();
            return;
        }
        if (!grid.stepSize(column, dir)) {
            Toast.makeText(this, "وصلنا إلى أقصى حد أو أدنى حد لهذا الحجم", Toast.LENGTH_SHORT).show();
            return;
        }
        String done = column ? (dir > 0 ? "تم توسيع العمود" : "تم تقليص العمود")
                : (dir > 0 ? "تم زيادة ارتفاع الصف" : "تم تقليص ارتفاع الصف");
        if (SheetRules.isProtected(sh)) done += ". الحماية لا تمنع تغيير الحجم";
        toolShownDone(done);
    }

    private void toolAlign(String halign, String name) {
        toolShownSet("تم تغيير المحاذاة إلى " + name, l -> l.halign = halign);
    }

    /** Vertical alignment for the range, on screen only: "top", "center" or "bottom". */
    private void toolVAlign(String valign, String name) {
        toolShownSet("تم تغيير المحاذاة العمودية إلى " + name, l -> l.valign = valign);
    }

    /** Copies the display format of the selected cell (font, fill, alignment, wrap) to the marked range, on screen only. */
    private void toolFormatPainter() {
        if (wb == null) return;
        if (!hasRange()) {
            Toast.makeText(this, "حدّد المنطقة التي تريد نسخ التنسيق إليها أولا", Toast.LENGTH_LONG).show();
            return;
        }
        final Workbook.Style src = shownStyle(grid.selRow(), grid.selCol());
        toolShownSet("تم نسخ التنسيق إلى المنطقة المحددة", l -> ScreenLooks.copyLook(src, l));
    }

    /** Drops the screen-only changes in the marked range or the selected cell; the file's own look shows again. */
    private void toolClearShown() {
        if (wb == null) return;
        int[] g = toolRange();
        if (!looks.clearRange(sheetIndex, g[0], g[1], g[2], g[3])) {
            Toast.makeText(this, "المنطقة كبيرة جدا، اختر منطقة أصغر", Toast.LENGTH_LONG).show();
            return;
        }
        toolShownDone("تم مسح التنسيق المعروض هنا");
    }

    private void toolMerge() {
        int[] g = toolRange();
        if (wb.mergeRange(currentSheet(), g[0], g[1], g[2], g[3])) {
            rangeR = -1;
            rangeC = -1;
            grid.clearPickedArea();
            toolModelDone(true, "تم دمج الخلايا", "");
        } else {
            Toast.makeText(this, "لا يمكن الدمج هنا: اختر أكثر من خانة، واترك القيمة في الخانة الأولى فقط", Toast.LENGTH_LONG).show();
        }
    }

    /**
     * Inserts or deletes rows, columns or cells in the working copy. The opened file is never written. A refused change
     * says why and leaves the copy as it was. Undo steps and screen-only looks are dropped, since they point at old places.
     */
    private void toolMove(int mode, int r1, int r2, int c1, int c2) {
        if (wb == null) return;
        String why = SheetMove.move(wb, currentSheet(), mode, r1, r2, c1, c2);
        if (why != null) {
            Toast.makeText(this, why, Toast.LENGTH_LONG).show();
            return;
        }
        history.clear();
        looks.clear();
        rangeR = -1;
        rangeC = -1;
        grid.clearPickedArea();
        toolModelDone(true, "تم التعديل. خطوات التراجع السابقة ألغيت لأن أماكن الخلايا تغيرت", "");
    }

    /** The first and last row of the marked range, or of the selected cell alone. */
    private int[] toolRowSpan() {
        int[] g = toolRange();
        return new int[]{Math.min(g[0], g[2]), Math.max(g[0], g[2])};
    }

    /** The first and last column of the marked range, or of the selected cell alone. */
    private int[] toolColSpan() {
        int[] g = toolRange();
        return new int[]{Math.min(g[1], g[3]), Math.max(g[1], g[3])};
    }

    /** Inserts the selected rows above the selection, as many as are selected. */
    private void toolRowsInsert() {
        int[] s = toolRowSpan();
        toolMove(SheetMove.ROWS_INSERT, s[0], s[1], 0, SheetMove.MAX_COLS - 1);
    }

    private void toolRowsDelete() {
        int[] s = toolRowSpan();
        toolMove(SheetMove.ROWS_DELETE, s[0], s[1], 0, SheetMove.MAX_COLS - 1);
    }

    private void toolColumnsInsert() {
        int[] s = toolColSpan();
        toolMove(SheetMove.COLS_INSERT, 0, SheetMove.MAX_ROWS - 1, s[0], s[1]);
    }

    private void toolColumnsDelete() {
        int[] s = toolColSpan();
        toolMove(SheetMove.COLS_DELETE, 0, SheetMove.MAX_ROWS - 1, s[0], s[1]);
    }

    /** Inserts empty cells in the selected block and moves the cells below it down, in the same columns. */
    private void toolInsertCells() {
        int[] r = toolRowSpan(), c = toolColSpan();
        toolMove(SheetMove.MOVE_DOWN, r[0], r[1], c[0], c[1]);
    }

    /** Deletes the cells of the selected block and moves the cells below it up, in the same columns. */
    private void toolDeleteCells() {
        int[] r = toolRowSpan(), c = toolColSpan();
        toolMove(SheetMove.MOVE_UP, r[0], r[1], c[0], c[1]);
    }

    private void toolUnmerge() {
        toolModelDone(wb.unmergeAt(currentSheet(), grid.selRow(), grid.selCol()), "تم فك الدمج", "هذه الخانة ليس فيها دمج");
    }

    /** Sorts the marked range by the column of the selected cell (or its first column when the cell is outside). */
    private void toolSort(boolean ascending) {
        if (!hasRange()) {
            Toast.makeText(this, "حدّد المنطقة أولا من الصفحة الرئيسية: خانة البداية ثم الأخيرة", Toast.LENGTH_LONG).show();
            return;
        }
        int[] g = toolRange();
        int ra = Math.min(g[0], g[2]), rb = Math.max(g[0], g[2]);
        int ca = Math.min(g[1], g[3]), cb = Math.max(g[1], g[3]);
        int keyCol = grid.selCol() >= ca && grid.selCol() <= cb ? grid.selCol() : ca;
        boolean changed = wb.sortRows(currentSheet(), ra, ca, rb, cb, keyCol, ascending);
        toolModelDone(changed, "تم ترتيب المنطقة", "لم يتغير شيء: المنطقة مرتبة أصلا، أو فيها معادلات");
    }

    /** Shown when a copy or paste or fill is tried in a view-only copy. */
    private static final String VIEW_ONLY_NOTE = "الملف مفتوح للعرض. افتح وضع التعديل لتغيير الخانات";

    /** The cell content kept by Copy, inside the app only (the system clipboard is not used), and where it was copied from. */
    private Workbook.CellValue clipValue;
    private int clipRow, clipCol;
    /** True while the status line shows a total, so that it is cleared when the total goes away. */
    private boolean totalLine;

    /** Copies the selected cell's value and formula into the app's own memory. Nothing is written. */
    private void toolCopy() {
        if (wb == null) return;
        saveEdit();
        int r = grid.selRow(), c = grid.selCol();
        clipValue = wb.snapshot(currentSheet(), r, c);
        clipRow = r;
        clipCol = c;
        Toast.makeText(this, "تم نسخ الخانة " + Workbook.colName(c) + (r + 1) + ". اختر الخانات ثم اضغط لصق", Toast.LENGTH_LONG).show();
    }

    /** Pastes the copied cell into the selected cells; a formula moves its references as a copy does. */
    private void toolPaste() {
        if (wb == null) return;
        if (clipValue == null) {
            Toast.makeText(this, "انسخ خانة أولا، ثم اختر الخانات واضغط لصق", Toast.LENGTH_LONG).show();
            return;
        }
        if (!mode.typingChangesCells()) {
            Toast.makeText(this, VIEW_ONLY_NOTE, Toast.LENGTH_LONG).show();
            return;
        }
        saveEdit();
        if (SheetRules.isProtected(currentSheet())) {
            Toast.makeText(this, SheetRules.LOCKED_SHEET, Toast.LENGTH_LONG).show();
            return;
        }
        int[] t = selectedRange();
        Workbook.CellValue[] block = SelectionEdit.pasteRange(clipValue, clipRow, clipCol, t);
        if (block == null) {
            Toast.makeText(this, "لا يمكن لصق هذه الخانة هنا: الاختيار كبير جدا، أو مراجع المعادلة تخرج عن الصفحة. لم يتغير شيء.", Toast.LENGTH_LONG).show();
            return;
        }
        List<EditHistory.Edit> edits = writeBlock(sheetIndex, t, block, t[3] - t[1] + 1);
        history.recordStep(edits);
        reloadValueBar();
        toolModelDone(!edits.isEmpty(), "تم اللصق", "لم يتغير شيء");
    }

    /**
     * Fill handle released: each column of the selection continues into the rows below it (numbers with a step,
     * or the last cell, with formulas moved by their rows). The filled rows become the selection.
     */
    @Override
    public void onFillDown(int[] sel, int targetRow) {
        if (wb == null) return;
        saveEdit();
        if (!mode.typingChangesCells()) {
            Toast.makeText(this, VIEW_ONLY_NOTE, Toast.LENGTH_LONG).show();
            return;
        }
        Workbook.Sheet sh = currentSheet();
        if (SheetRules.isProtected(sh)) {
            Toast.makeText(this, SheetRules.LOCKED_SHEET, Toast.LENGTH_LONG).show();
            return;
        }
        int[] area = SelectionEdit.fillArea(sel, targetRow);
        if (area == null) return;
        if (!SelectionEdit.fits(area, SelectionEdit.MAX_FILL_CELLS)) {
            Toast.makeText(this, SelectionEdit.REFUSE_TOO_MANY, Toast.LENGTH_LONG).show();
            return;
        }
        int count = area[2] - area[0] + 1, w = sel[3] - sel[1] + 1, h = sel[2] - sel[0] + 1;
        Workbook.CellValue[] block = new Workbook.CellValue[count * w];
        for (int c = 0; c < w; c++) {
            Workbook.CellValue[] src = new Workbook.CellValue[h];
            for (int r = 0; r < h; r++) src[r] = wb.snapshot(sh, sel[0] + r, sel[1] + c);
            Workbook.CellValue[] fill = SelectionEdit.fillCells(src, count);
            if (fill == null) {
                Toast.makeText(this, "لا يمكن ملء هذه المعادلات إلى الأسفل لأن مراجعها تخرج عن الصفحة. لم يتغير شيء.", Toast.LENGTH_LONG).show();
                return;
            }
            for (int k = 0; k < count; k++) block[k * w + c] = fill[k];
        }
        List<EditHistory.Edit> edits = writeBlock(sheetIndex, area, block, w);
        history.recordStep(edits);
        grid.selectRect(sel[0], sel[1], area[2], sel[3]);
        reloadValueBar();
        toolModelDone(!edits.isEmpty(), "تم ملء الخانات إلى الأسفل", "لم يتغير شيء");
    }

    /** Writes contents into a rectangle {r1, c1, r2, c2} in row order; block holds one content per cell, w cells wide. Returns the undo edits. */
    private List<EditHistory.Edit> writeBlock(int sheetIdx, int[] t, Workbook.CellValue[] block, int w) {
        List<EditHistory.Edit> edits = new ArrayList<>();
        boolean failed = false;
        for (int r = t[0]; r <= t[2]; r++) {
            for (int c = t[1]; c <= t[3]; c++) {
                EditHistory.Edit e = writeCell(sheetIdx, r, c, block[(r - t[0]) * w + (c - t[1])]);
                if (e == null) failed = true;
                else edits.add(e);
            }
        }
        if (failed) Toast.makeText(this, "تعذر الكتابة في بعض الخانات", Toast.LENGTH_LONG).show();
        return edits;
    }

    /** Writes one cell's content and returns its undo edit with exact snapshots, or null when it was refused. */
    private EditHistory.Edit writeCell(int sheetIdx, int r, int c, Workbook.CellValue v) {
        Workbook.Sheet sh = wb.sheets.get(sheetIdx);
        String before = wb.editText(sh.cell(r, c));
        Workbook.CellValue beforeValue = wb.snapshot(sh, r, c);
        if (v == null || !wb.restore(sh, r, c, v)) return null;
        return new EditHistory.Edit(sheetIdx, r, c, before, wb.editText(sh.cell(r, c)), beforeValue, wb.snapshot(sh, r, c));
    }

    /** After cells were written by a tool: reload the value bar for the active cell, so that an old text is not written back. */
    private void reloadValueBar() {
        loadedSheet = -1;
        onSelectionChanged(grid.selRow(), grid.selCol());
        updateHistoryButtons();
    }

    /** Go to a cell typed by the member, such as B12. */
    private void toolGoTo() {
        final EditText box = new EditText(this);
        box.setSingleLine(true);
        box.setHint("مثلا: B12");
        roundedBuilder().setTitle("الانتقال إلى الخلايا").setView(box)
                .setPositiveButton("انتقل", (d, w) -> {
                    int[] rc = Workbook.refToRowCol(CellFormat.westernDigits(box.getText().toString().trim()));
                    if (rc == null || rc[0] < 0 || rc[1] < 0) {
                        Toast.makeText(this, "اكتب اسم الخانة مثل B12", Toast.LENGTH_LONG).show();
                        return;
                    }
                    if (!grid.canSelect(rc[0], rc[1])) {
                        Toast.makeText(this, "هذه الخانة خارج حدود الورقة", Toast.LENGTH_LONG).show();
                        return;
                    }
                    grid.setSelection(rc[0], rc[1]);
                })
                .setNegativeButton("إلغاء", null).show();
    }

    /** The filter tile: turns a running filter off, or asks for a column. Only the rows on screen change; the file does not. */
    private void toolFilter() {
        if (wb == null || currentSheet() == null) return;
        if (grid.filterColumn() >= 0) {
            String what = ColumnFilter.headerName(wb, currentSheet(), grid.filterColumn());
            roundedBuilder().setTitle("التصفية")
                    .setMessage("التصفية مفعّلة على العمود «" + what + "» = «" + grid.filterValue() + "».\n\nالتصفية لم تغيّر الملف.")
                    .setPositiveButton("أظهر كل الصفوف", (d, w) -> clearFilter())
                    .setNeutralButton("اختر غيرها", (d, w) -> pickFilterColumn())
                    .setNegativeButton("إلغاء", null).show();
            return;
        }
        pickFilterColumn();
    }

    /** Lists the columns of the sheet by their header names; the pick goes on to its values. */
    private void pickFilterColumn() {
        final Workbook.Sheet sh = currentSheet();
        final List<Integer> cols = ColumnFilter.columns(sh);
        if (cols.isEmpty()) {
            Toast.makeText(this, "لا توجد أعمدة صالحة للتصفية", Toast.LENGTH_LONG).show();
            return;
        }
        String[] names = new String[cols.size()];
        for (int i = 0; i < names.length; i++) names[i] = ColumnFilter.headerName(wb, sh, cols.get(i));
        roundedBuilder().setTitle("اختر العمود")
                .setItems(names, (d, i) -> pickFilterValue(cols.get(i)))
                .setNegativeButton("إلغاء", null).show();
    }

    /** Lists the distinct values under the header of one column; picking one keeps only the rows with it. */
    private void pickFilterValue(final int col) {
        final Workbook.Sheet sh = currentSheet();
        final List<String> vals = ColumnFilter.values(wb, sh, col);
        if (vals.isEmpty()) {
            Toast.makeText(this, "لا توجد قيم تحت عنوان هذا العمود", Toast.LENGTH_LONG).show();
            return;
        }
        String title = "القيم في «" + ColumnFilter.headerName(wb, sh, col) + "»";
        if (vals.size() >= ColumnFilter.MAX_VALUES) title += "\nأول " + ColumnFilter.MAX_VALUES + " قيمة";
        roundedBuilder().setTitle(title)
                .setItems(vals.toArray(new String[0]), (d, i) -> applyFilter(col, vals.get(i)))
                .setNegativeButton("إلغاء", null).show();
    }

    /** Keeps the header and the rows whose cell shows value; the status line says what is on. */
    private void applyFilter(int col, String value) {
        grid.setRowFilter(col, value);
        String what = ColumnFilter.headerName(wb, currentSheet(), col);
        status.setText("التصفية مفعّلة: العمود «" + what + "» = «" + value + "»، ظهر " + grid.shownDataRows()
                + " صف. التصفية لم تغيّر الملف.");
    }

    /** Shows every row again. */
    private void clearFilter() {
        grid.setRowFilter(-1, null);
        status.setText(wb.isDirty() ? "هناك تعديلات غير محفوظة" : "");
    }

    /** The slide the deck is standing at: the first one on screen, which is where his show starts from here. */
    private int shownSlideIndex() {
        if (slideScroll == null || slideColumn == null || slideColumn.getChildCount() == 0) return 0;
        int top = slideScroll.contentScrollY();
        for (int i = 0; i < slideColumn.getChildCount(); i++) {
            if (slideColumn.getChildAt(i).getBottom() - dp(4) > top) return i;
        }
        return slideColumn.getChildCount() - 1;
    }

    // ===== the presentation show: one slide at a time, full screen, read only =====

    /** Starts the show at one slide. The deck is drawn, never written, and no editor state changes. */
    void startSlideShow(int index) {
        if (deck == null || deck.slides.isEmpty() || screen == null || !(screen.getParent() instanceof ViewGroup)) return;
        ViewGroup host = (ViewGroup) screen.getParent();
        if (slideShow == null) {
            slideShow = new FrameLayout(this);
            slideShow.setBackgroundColor(Color.BLACK);
            slideShow.setClickable(true);
            slideShowStage = new FrameLayout(this);
            slideShow.addView(slideShowStage, new FrameLayout.LayoutParams(
                    FrameLayout.LayoutParams.MATCH_PARENT, FrameLayout.LayoutParams.MATCH_PARENT));
            ImageButton close = icon(R.drawable.tb_x, Color.WHITE, "إنهاء العرض");
            close.setOnClickListener(v -> endSlideShow());
            FrameLayout.LayoutParams closeParams = new FrameLayout.LayoutParams(dp(44), dp(44),
                    Gravity.TOP | Gravity.END);
            closeParams.setMargins(0, dp(10), dp(10), 0);
            slideShow.addView(close, closeParams);
            slideShowCounter = new TextView(this);
            slideShowCounter.setTextColor(tone(0xFFEDEDED));
            slideShowCounter.setTextSize(TypedValue.COMPLEX_UNIT_SP, 13);
            FrameLayout.LayoutParams counterParams = new FrameLayout.LayoutParams(
                    FrameLayout.LayoutParams.WRAP_CONTENT, FrameLayout.LayoutParams.WRAP_CONTENT,
                    Gravity.BOTTOM | Gravity.CENTER_HORIZONTAL);
            counterParams.bottomMargin = dp(10);
            slideShow.addView(slideShowCounter, counterParams);
            slideShow.setOnTouchListener((v, event) -> showTouch(event));
            // The phone turns while a show is open: the slide is fitted again to the new screen.
            slideShow.addOnLayoutChangeListener((v, l, t, r, b, ol, ot, or, ob) -> {
                if (slideShow.getVisibility() != View.VISIBLE || deck == null) return;
                float fit = fitScale(Math.max(1, r - l), Math.max(1, b - t));
                if (Math.abs(fit - slideShowScale) > 0.0001f) showSlideAt(slideShowIndex);
            });
            host.addView(slideShow, new FrameLayout.LayoutParams(
                    FrameLayout.LayoutParams.MATCH_PARENT, FrameLayout.LayoutParams.MATCH_PARENT));
        }
        slideShowIndex = Math.max(0, Math.min(deck.slides.size() - 1, index));
        slideShow.setVisibility(View.VISIBLE);
        slideShow.bringToFront();
        enterShowFullScreen();
        showSlideAt(slideShowIndex);
    }

    private float fitScale(int width, int height) {
        return Math.max(0.01f, Math.min(width / deck.widthPt, height / deck.heightPt));
    }

    /** Draws one slide of the show, the way the editor draws it: the same view and the same shared engine. */
    private void showSlideAt(int index) {
        if (slideShow == null || deck == null || deck.slides.isEmpty()) return;
        slideShowIndex = Math.max(0, Math.min(deck.slides.size() - 1, index));
        int width = slideShow.getWidth() > 0 ? slideShow.getWidth()
                : getResources().getDisplayMetrics().widthPixels;
        int height = slideShow.getHeight() > 0 ? slideShow.getHeight()
                : getResources().getDisplayMetrics().heightPixels;
        slideShowScale = fitScale(width, height);
        if (slideShowView != null) slideShowStage.removeView(slideShowView);
        slideShowView = new SlideView(this, deck.slides.get(slideShowIndex), slideShowScale);
        slideShowStage.addView(slideShowView, new FrameLayout.LayoutParams(
                Math.max(1, Math.round(deck.widthPt * slideShowScale)),
                Math.max(1, Math.round(deck.heightPt * slideShowScale)), Gravity.CENTER));
        if (slideShowCounter != null) {
            slideShowCounter.setText(SheetPictures.arabicDigits(slideShowIndex + 1) + " / "
                    + SheetPictures.arabicDigits(deck.slides.size()));
        }
    }

    /** A finger in the show: a swipe steps a slide, a tap opens a link or advances. */
    private boolean showTouch(android.view.MotionEvent event) {
        switch (event.getActionMasked()) {
            case android.view.MotionEvent.ACTION_DOWN:
                showDownX = event.getX();
                showDownY = event.getY();
                return true;
            case android.view.MotionEvent.ACTION_UP: {
                float dx = event.getX() - showDownX, dy = event.getY() - showDownY;
                if (Math.abs(dx) > dp(48) && Math.abs(dx) > Math.abs(dy)) {
                    showStep(dx < 0 ? 1 : -1);
                    return true;
                }
                if (Math.abs(dy) <= dp(24)) return showTap(event.getX(), event.getY());
                return true;
            }
            default:
                return true;
        }
    }

    /** A tap on the slide: the shape's own link opens if there is one, otherwise the show moves on. */
    boolean showTap(float x, float y) {
        if (slideShowView == null) return false;
        String link = slideShowView.linkAt(x - slideShowView.getLeft(), y - slideShowView.getTop());
        if (link != null) {
            openShowLink(link);
            return true;
        }
        showStep(1);
        return true;
    }

    /** Opens a shape's link in the browser. Only web and mail links go out; anything else is refused. */
    private void openShowLink(String url) {
        String u = url == null ? "" : url.trim();
        String low = u.toLowerCase(Locale.ROOT);
        if (!low.startsWith("https://") && !low.startsWith("http://") && !low.startsWith("mailto:")) {
            sayQuietly("تعذر فتح الرابط.");
            return;
        }
        try {
            startActivity(new android.content.Intent(android.content.Intent.ACTION_VIEW,
                    android.net.Uri.parse(u)));
        } catch (RuntimeException e) {
            sayQuietly("تعذر فتح الرابط.");
        }
    }

    /** Moves the show one slide: -1 back, +1 forward, and it stops at the two ends instead of wrapping. */
    void showStep(int direction) {
        if (deck == null) return;
        int next = slideShowIndex + direction;
        if (next < 0 || next >= deck.slides.size()) return;
        showSlideAt(next);
    }

    private void enterShowFullScreen() {
        View decor = getWindow().getDecorView();
        decor.setSystemUiVisibility(View.SYSTEM_UI_FLAG_FULLSCREEN | View.SYSTEM_UI_FLAG_HIDE_NAVIGATION
                | View.SYSTEM_UI_FLAG_IMMERSIVE_STICKY | View.SYSTEM_UI_FLAG_LAYOUT_STABLE);
    }

    /** Leaves the show: the deck is back exactly as it was, and the slide in the show is released. */
    void endSlideShow() {
        if (slideShow == null) return;
        slideShow.setVisibility(View.GONE);
        if (slideShowView != null) {
            slideShowStage.removeView(slideShowView);
            slideShowView = null;
        }
        getWindow().getDecorView().setSystemUiVisibility(View.SYSTEM_UI_FLAG_VISIBLE);
    }

    // ===== the show, for the harness =====
    void startShowForTest(int index) { startSlideShow(index); }
    int showIndexForTest() { return slideShowIndex; }
    boolean showShowingForTest() { return slideShow != null && slideShow.getVisibility() == View.VISIBLE; }
    void showStepForTest(int direction) { showStep(direction); }
    void endShowForTest() { endSlideShow(); }
    boolean showTapForTest(float x, float y) { return showTap(x, y); }

    /** The slide the show is on, drawn as the phone would draw it. */
    android.graphics.Bitmap showBitmapForTest() {
        if (slideShowView == null) return null;
        int w = Math.max(1, slideShowView.getLayoutParams().width);
        int h = Math.max(1, slideShowView.getLayoutParams().height);
        slideShowView.layout(0, 0, w, h);
        android.graphics.Bitmap bmp = android.graphics.Bitmap.createBitmap(w, h,
                android.graphics.Bitmap.Config.ARGB_8888);
        slideShowView.draw(new android.graphics.Canvas(bmp));
        return bmp;
    }

    /** The middle of the first linked shape on the show's slide, for the harness: {x, y, address length} or null. */
    float[] showLinkBoxForTest() {
        if (slideShowView == null || deck == null) return null;
        for (PptxReader.Box box : deck.slides.get(slideShowIndex).boxes) {
            if (box.link == null) continue;
            float scale = slideShowView.getLayoutParams().width / deck.widthPt;
            return new float[] {(box.xPt + box.wPt / 2) * scale, (box.yPt + box.hPt / 2) * scale, box.link.length()};
        }
        return null;
    }

    /** The link under a point of the show's slide, for the harness. */
    String showLinkAtForTest(float x, float y) {
        return slideShowView == null ? null : slideShowView.linkAt(x, y);
    }

    /** Rotates the screen between portrait and landscape. */
    private void toggleRotate() {
        boolean landscape = getResources().getConfiguration().orientation == Configuration.ORIENTATION_LANDSCAPE;
        setRequestedOrientation(landscape ? ActivityInfo.SCREEN_ORIENTATION_PORTRAIT : ActivityInfo.SCREEN_ORIENTATION_LANDSCAPE);
    }

    /** Full screen: hides the status bar and the navigation bar; a swipe from the edge brings them back. */
    private void toggleFullScreen() {
        View decor = getWindow().getDecorView();
        boolean full = (decor.getSystemUiVisibility() & View.SYSTEM_UI_FLAG_FULLSCREEN) != 0;
        decor.setSystemUiVisibility(full ? View.SYSTEM_UI_FLAG_VISIBLE
                : View.SYSTEM_UI_FLAG_FULLSCREEN | View.SYSTEM_UI_FLAG_HIDE_NAVIGATION | View.SYSTEM_UI_FLAG_IMMERSIVE_STICKY);
    }

    /** The Home tab body: the font section, the format painter, then the sections restored from the earlier Home tab, and the range line last. */
    private void toolsHome(final Dialog sheet, LinearLayout body) {
        final Workbook.Style st = shownStyle(grid.selRow(), grid.selCol());

        // Font. The rows read left to right on the screen, as in the reference picture.
        toolHeading(body, ToolsPanel.SECTIONS[0]);
        LinearLayout font = toolCard(body);
        LinearLayout r1 = toolRow(font);
        toolAdd(r1, toolIcon(sheet, ToolsPanel.Control.SUBSCRIPT, R.drawable.tb_subscript, tone(PANEL_INK), () -> toolScript("sub", "أسفل السطر"), "أسفل السطر"));
        toolAdd(r1, toolIcon(sheet, ToolsPanel.Control.SUPERSCRIPT, R.drawable.tb_superscript, tone(PANEL_INK), () -> toolScript("super", "أعلى السطر"), "أعلى السطر"));
        toolAdd(r1, toolIcon(sheet, ToolsPanel.Control.STRIKE, R.drawable.tb_strikethrough, tone(PANEL_INK),
                () -> toolFontFlag(Workbook.FontFlag.STRIKE, "الشطب"), "مشطوب"));
        toolAdd(r1, toolIcon(sheet, ToolsPanel.Control.UNDERLINE, R.drawable.tb_underline, tone(PANEL_INK),
                () -> toolFontFlag(Workbook.FontFlag.UNDERLINE, "التسطير"), "تسطير"));
        toolAdd(r1, toolIcon(sheet, ToolsPanel.Control.ITALIC, R.drawable.tb_italic, tone(PANEL_INK),
                () -> toolFontFlag(Workbook.FontFlag.ITALIC, "الخط المائل"), "مائل"));
        toolAdd(r1, toolIcon(sheet, ToolsPanel.Control.BOLD, R.drawable.tb_bold, tone(PANEL_INK),
                () -> toolFontFlag(Workbook.FontFlag.BOLD, "الخط الغامق"), "غامق"));

        // Font name: a device font family, shown on screen only. The file's font is not changed.
        LinearLayout r2 = toolRow(font);
        LinearLayout face = new LinearLayout(this);
        face.setOrientation(LinearLayout.HORIZONTAL);
        face.setGravity(Gravity.CENTER_VERTICAL);
        ImageView back = toolDecor(R.drawable.tb_chevron_right, tone(PANEL_INK), "نوع الخط");
        back.setRotation(180f);
        face.addView(back, new LinearLayout.LayoutParams(dp(36), LinearLayout.LayoutParams.MATCH_PARENT));
        TextView name = new TextView(this);
        name.setText(toolFaceName());
        name.setTextSize(TypedValue.COMPLEX_UNIT_SP, 14);
        name.setTextColor(tone(PANEL_INK));
        face.setClickable(true);
        face.setOnClickListener(tapped -> toolPickFace());
        name.setGravity(Gravity.LEFT | Gravity.CENTER_VERTICAL);
        face.addView(name, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.WRAP_CONTENT, LinearLayout.LayoutParams.MATCH_PARENT));
        r2.addView(face, new LinearLayout.LayoutParams(0, LinearLayout.LayoutParams.MATCH_PARENT, 1f));
        toolAdd(r2, toolLabel("خط"));
        toolFixed(r2, toolDecor(R.drawable.tb_letter_a, tone(PANEL_INK), "خط"), dp(PhoneFit.TOUCH_DP));

        // Font size: the size box shows the size of the selected cell.
        LinearLayout r3 = toolRow(font);
        toolFixed(r3, toolIcon(sheet, ToolsPanel.Control.FONT_SIZE_UP, R.drawable.tb_plus, tone(PANEL_INK), () -> toolFontSize(1), "تكبير الخط"), dp(PhoneFit.TOUCH_DP));
        TextView size = new TextView(this);
        size.setText(String.valueOf(Math.round(st.fontSize)));
        size.setTextSize(TypedValue.COMPLEX_UNIT_SP, 14);
        size.setTextColor(tone(PANEL_INK));
        size.setGravity(Gravity.CENTER);
        size.setBackgroundColor(tone(0xFFE6E6E6));
        r3.addView(size, new LinearLayout.LayoutParams(dp(52), dp(34)));
        toolFixed(r3, toolIcon(sheet, ToolsPanel.Control.FONT_SIZE_DOWN, R.drawable.tb_minus, tone(PANEL_INK), () -> toolFontSize(-1), "تصغير الخط"), dp(PhoneFit.TOUCH_DP));
        toolAdd(r3, toolLabel("حجم الخط"));
        toolFixed(r3, toolDecor(R.drawable.tb_letter_case_upper, tone(PANEL_INK), "حجم الخط"), dp(PhoneFit.TOUCH_DP));

        // Colours: more colours, then the colour presets of the file.
        LinearLayout r4 = toolRow(font);
        toolAdd(r4, toolIcon(sheet, ToolsPanel.Control.COLOUR_MORE, R.drawable.tb_dots, tone(PANEL_INK), () -> toolMoreColours(sheet), "ألوان أخرى"));
        int[] pick = {3, 2, 4, 1, 0};
        ToolsPanel.Control[] pickC = {ToolsPanel.Control.COLOUR_BLUE, ToolsPanel.Control.COLOUR_GREEN, ToolsPanel.Control.COLOUR_ORANGE,
                ToolsPanel.Control.COLOUR_RED, ToolsPanel.Control.COLOUR_BLACK};
        for (int k = 0; k < pick.length; k++) {
            final int idx = pick[k];
            toolAdd(r4, toolIcon(sheet, pickC[k], R.drawable.tb_letter_a, ScreenLooks.FONT_COLOURS[idx], () ->
                    toolFontColor(ScreenLooks.FONT_COLOURS[idx], ScreenLooks.FONT_NAMES[idx]), "لون " + ScreenLooks.FONT_NAMES[idx]));
        }

        // Format painter: not in the model yet, so greyed.
        toolHeading(body, ToolsPanel.SECTIONS[1]);
        LinearLayout painter = toolCard(body);
        LinearLayout pr = toolRow(painter);
        TextView painterText = toolText(sheet, ToolsPanel.Control.FORMAT_PAINTER, "تنسيق الرسام", () -> toolFormatPainter());
        painterText.setGravity(Gravity.RIGHT | Gravity.CENTER_VERTICAL);
        toolAdd(pr, painterText);
        toolFixed(pr, toolIcon(sheet, ToolsPanel.Control.FORMAT_PAINTER, R.drawable.tb_paint, tone(PANEL_INK), () -> toolFormatPainter(), "تنسيق الرسام"), dp(PhoneFit.TOUCH_DP));

        // Fill colour: shown on this screen only, never written into the file.
        toolHeading(body, ToolsPanel.SECTIONS[2]);
        LinearLayout fill = toolCard(body);
        LinearLayout fr = toolRow(fill);
        toolAdd(fr, toolIcon(sheet, ToolsPanel.Control.FILL_COLOUR, R.drawable.tb_bucket, tone(PANEL_INK), () -> pickRangeFill(), "لون التعبئة"));
        toolAdd(fr, toolIcon(sheet, ToolsPanel.Control.FILL_COLOUR, R.drawable.tb_circle_off, tone(PANEL_INK), () -> toolShownSet("تم إزالة التعبئة", l -> l.fillColor = 0), "بدون تعبئة"));

        // Alignment: left, centre and right are shown on this screen only; the vertical ones and indent stay greyed.
        toolHeading(body, ToolsPanel.SECTIONS[3]);
        LinearLayout align = toolCard(body);
        LinearLayout a1 = toolRow(align);
        toolAdd(a1, toolIcon(sheet, ToolsPanel.Control.ALIGN_LEFT, R.drawable.tb_align_left, tone(PANEL_INK), () -> toolAlign("left", "يسار"), "محاذاة يسار"));
        toolAdd(a1, toolIcon(sheet, ToolsPanel.Control.ALIGN_CENTER, R.drawable.tb_align_center, tone(PANEL_INK), () -> toolAlign("center", "وسط"), "توسيط"));
        toolAdd(a1, toolIcon(sheet, ToolsPanel.Control.ALIGN_RIGHT, R.drawable.tb_align_right, tone(PANEL_INK), () -> toolAlign("right", "يمين"), "محاذاة يمين"));
        toolAdd(a1, toolIcon(sheet, ToolsPanel.Control.ALIGN_TOP, R.drawable.tb_layout_align_top, tone(PANEL_INK), () -> toolVAlign("top", "فوق"), "محاذاة فوق"));
        LinearLayout a2 = toolRow(align);
        toolAdd(a2, toolIcon(sheet, ToolsPanel.Control.ALIGN_MIDDLE, R.drawable.tb_layout_align_middle, tone(PANEL_INK), () -> toolVAlign("center", "وسط"), "محاذاة وسط"));
        toolAdd(a2, toolIcon(sheet, ToolsPanel.Control.ALIGN_BOTTOM, R.drawable.tb_layout_align_bottom, tone(PANEL_INK), () -> toolVAlign("bottom", "تحت"), "محاذاة تحت"));
        toolAdd(a2, toolIcon(sheet, ToolsPanel.Control.INDENT_LESS, R.drawable.tb_indent_decrease, tone(PANEL_INK), () -> toolIndent(-1), "تقليل المسافة"));
        toolAdd(a2, toolIcon(sheet, ToolsPanel.Control.INDENT_MORE, R.drawable.tb_indent_increase, tone(PANEL_INK), () -> toolIndent(1), "زيادة المسافة"));

        // Borders
        toolHeading(body, ToolsPanel.SECTIONS[4]);
        LinearLayout borders = toolCard(body);
        LinearLayout b1 = toolRow(borders);
        toolAdd(b1, toolIcon(sheet, ToolsPanel.Control.BORDER_MORE, R.drawable.tb_dots, tone(PANEL_INK), () -> toolMoreBorders(sheet), "حدود أخرى"));
        toolAdd(b1, toolIcon(sheet, ToolsPanel.Control.BORDER_NONE, R.drawable.tb_border_none, tone(PANEL_INK),
                () -> toolBorders(Workbook.BorderMode.NONE), "بدون حدود"));
        toolAdd(b1, toolIcon(sheet, ToolsPanel.Control.BORDER_OUTER, R.drawable.tb_border_outer, tone(PANEL_INK),
                () -> toolBorders(Workbook.BorderMode.OUTLINE), "حول المنطقة"));
        toolAdd(b1, toolIcon(sheet, ToolsPanel.Control.BORDER_ALL, R.drawable.tb_border_all, tone(PANEL_INK),
                () -> toolBorders(Workbook.BorderMode.ALL), "كل الخطوط"));

        // Number formats
        toolHeading(body, ToolsPanel.SECTIONS[5]);
        LinearLayout numbers = toolCard(body);
        LinearLayout n1 = toolRow(numbers);
        toolAdd(n1, toolIcon(sheet, ToolsPanel.Control.DECIMAL_MORE, R.drawable.tb_decimal_plus, tone(PANEL_INK),
                () -> toolDecimal(true), "زيادة خانة عشرية"));
        toolAdd(n1, toolIcon(sheet, ToolsPanel.Control.DECIMAL_LESS, R.drawable.tb_decimal_minus, tone(PANEL_INK),
                () -> toolDecimal(false), "نقص خانة عشرية"));
        toolAdd(n1, toolIcon(sheet, ToolsPanel.Control.NUMBER_COMMA, R.drawable.tb_number_123, tone(PANEL_INK),
                () -> toolFormat("#,##0.00"), "فاصلة"));
        toolAdd(n1, toolIcon(sheet, ToolsPanel.Control.NUMBER_PERCENT, R.drawable.tb_percentage, tone(PANEL_INK),
                () -> toolFormat("0%"), "نسبة"));
        toolAdd(n1, toolIcon(sheet, ToolsPanel.Control.NUMBER_CURRENCY, R.drawable.tb_currency_dollar, tone(PANEL_INK),
                () -> toolFormat("$#,##0.00"), "عملة $"));
        toolAdd(n1, toolText(sheet, ToolsPanel.Control.NUMBER_MORE, "رقم", () -> toolMoreNumbers(sheet)));

        // Cell format: wrap and merge change with the state of the selected cell
        toolHeading(body, ToolsPanel.SECTIONS[6]);
        LinearLayout cells = toolCard(body);
        LinearLayout c1 = toolRow(cells);
        boolean merged = Workbook.mergeAt(currentSheet(), grid.selRow(), grid.selCol()) != null;
        toolAdd(c1, toolText(sheet, ToolsPanel.Control.MERGE, merged ? "فك الدمج" : "دمج الخلايا",
                () -> { if (merged) toolUnmerge(); else toolMerge(); }));
        toolAdd(c1, toolText(sheet, ToolsPanel.Control.WRAP, st.wrap ? "إيقاف التفاف" : "التفاف النص", () -> toolWrap(!st.wrap)));

        // The cell list, as in the reference. Insert and delete change the working copy; protection is not in the app yet, so greyed.
        LinearLayout cellList = toolCard(body);
        toolListRow(sheet, cellList, ToolsPanel.Control.INSERT_CELL, "إدراج خلايا", R.drawable.tb_square_plus, () -> toolInsertCells(), KIND_CHEVRON, false);
        toolListRow(sheet, cellList, ToolsPanel.Control.DELETE_CELL, "حذف خلايا", R.drawable.tb_x, () -> toolDeleteCells(), KIND_CHEVRON, false);
        toolListRow(sheet, cellList, ToolsPanel.Control.CELL_STYLE, "نمط الخلية / إعدادات الخلفية", R.drawable.tb_layout_grid, () -> pickCellStyle(), KIND_CHEVRON, false);
        toolListRow(sheet, cellList, ToolsPanel.Control.FILL_COLOUR, "تعبئة", R.drawable.tb_bucket, () -> pickRangeFill(), KIND_CHEVRON, false);
        toolListRow(sheet, cellList, ToolsPanel.Control.CELL_CLEAR, "مسح", R.drawable.tb_eraser, () -> toolClearShown(), KIND_CHEVRON, false);
        toolListRow(sheet, cellList, ToolsPanel.Control.CELL_PROTECT, "حماية الخلايا", R.drawable.tb_lock, () -> toolProtect(), KIND_CHEVRON, false);

        // Rows and columns: inserting and deleting change the working copy, the selected rows or columns.
        toolHeading(body, ToolsPanel.SECTIONS[7]);
        LinearLayout rows = toolCard(body);
        LinearLayout w1 = toolRow(rows);
        toolAdd(w1, toolIconText(sheet, ToolsPanel.Control.ROW_ADD, "إدراج صف", R.drawable.tb_row_insert_bottom, () -> toolRowsInsert()));
        toolAdd(w1, toolIconText(sheet, ToolsPanel.Control.ROW_DELETE, "حذف صف", R.drawable.tb_row_remove, () -> toolRowsDelete()));
        LinearLayout w2 = toolRow(rows);
        toolAdd(w2, toolIconText(sheet, ToolsPanel.Control.COLUMN_ADD, "إدراج عمود", R.drawable.tb_column_insert_right, () -> toolColumnsInsert()));
        toolAdd(w2, toolIconText(sheet, ToolsPanel.Control.COLUMN_DELETE, "حذف عمود", R.drawable.tb_column_remove, () -> toolColumnsDelete()));
        // Widths and heights on this screen only, for the selected column or row; the panel stays open.
        LinearLayout sizes = toolCard(body);
        LinearLayout s1 = toolRow(sizes);
        toolAdd(s1, toolIconText(sheet, ToolsPanel.Control.COLUMN_WIDER, "توسيع العمود، للعرض فقط", R.drawable.tb_arrows_maximize, () -> toolResize(true, 1)));
        toolAdd(s1, toolIconText(sheet, ToolsPanel.Control.COLUMN_NARROWER, "تقليص العمود، للعرض فقط", R.drawable.tb_arrows_join, () -> toolResize(true, -1)));
        LinearLayout s2 = toolRow(sizes);
        toolAdd(s2, toolIconText(sheet, ToolsPanel.Control.ROW_TALLER, "زيادة ارتفاع الصف، للعرض فقط", R.drawable.tb_layout_rows, () -> toolResize(false, 1)));
        toolAdd(s2, toolIconText(sheet, ToolsPanel.Control.ROW_SHORTER, "تقليص ارتفاع الصف، للعرض فقط", R.drawable.tb_layout_align_middle, () -> toolResize(false, -1)));

        // The range line: where the tools apply, with the buttons that mark and clear it (range marking is not in the reference).
        int[] g = toolRange();
        String here = Workbook.colName(g[3]) + (g[2] + 1);
        LinearLayout rangeCard = toolCard(body);
        LinearLayout range = toolRow(rangeCard);
        TextView where = new TextView(this);
        where.setText(hasRange() ? "المنطقة: من " + Workbook.colName(g[1]) + (g[0] + 1) + " إلى " + here
                : "الخانة المختارة: " + here);
        where.setTextSize(TypedValue.COMPLEX_UNIT_SP, 12);
        where.setTextColor(tone(PANEL_LABEL));
        toolAdd(range, where);
        toolAdd(range, toolText(sheet, ToolsPanel.Control.RANGE_MARK, "حدّد البداية", () -> {
            rangeR = grid.selRow();
            rangeC = grid.selCol();
            grid.clearPickedArea();
            updateTotals();
            Toast.makeText(this, "اختر الآن الخانة الأخيرة ثم أعد فتح الأدوات", Toast.LENGTH_LONG).show();
        }));
        toolAdd(range, toolText(sheet, ToolsPanel.Control.RANGE_CLEAR, "امسح المنطقة", () -> {
            rangeR = -1;
            rangeC = -1;
            grid.clearPickedArea();
            updateTotals();
            Toast.makeText(this, "عدنا إلى الخانة المختارة", Toast.LENGTH_SHORT).show();
        }));
        toolAdd(range, toolText(sheet, ToolsPanel.Control.COPY_CELL, "نسخ", () -> toolCopy()));
        toolAdd(range, toolText(sheet, ToolsPanel.Control.PASTE_CELL, "لصق", () -> toolPaste()));
    }

    /** The View tab: four tiles, then the rows of the view options. */
    private void toolsView(final Dialog sheet, LinearLayout body) {
        toolTiles(body,
                toolTile(sheet, ToolsPanel.Control.VIEW_FULL_SCREEN, R.drawable.tb_arrows_maximize, "ملء الشاشة", () -> toggleFullScreen()),
                toolTile(sheet, ToolsPanel.Control.VIEW_ROTATE, R.drawable.tb_rotate, "تدوير الشاشة", () -> toggleRotate()),
                toolTile(sheet, ToolsPanel.Control.VIEW_FILTER, R.drawable.tb_filter, "التصفية", () -> toolFilter()),
                toolTile(sheet, ToolsPanel.Control.VIEW_SEARCH, R.drawable.tb_search, "بحث واستبدال", () -> toggleSearch()));

        LinearLayout card = toolCard(body);
        toolListRow(sheet, card, ToolsPanel.Control.VIEW_TOTALS, "إظهار المجموع", R.drawable.tb_sum, () -> {
            showTotals = !showTotals;
            if (showTotals) updateTotals();
            else status.setText(wb.isDirty() ? "هناك تعديلات غير محفوظة" : "");
        }, KIND_SWITCH, showTotals);
        toolListRow(sheet, card, ToolsPanel.Control.VIEW_GO_TO, "الانتقال إلى الخلايا", R.drawable.tb_current_location,
                () -> toolGoTo(), KIND_PLAIN, false);
        toolListRow(sheet, card, ToolsPanel.Control.VIEW_HIGHLIGHT, "تمييز الصف والعمود", R.drawable.tb_layout_rows, () -> {
            grid.highlightSelection = !grid.highlightSelection;
            grid.refresh();
        }, KIND_SWITCH, grid.highlightSelection);
        toolListRow(sheet, card, ToolsPanel.Control.VIEW_FREEZE, "تجميد أجزاء", R.drawable.tb_lock, () -> {
            grid.setFrozen(!grid.isFrozen());
        }, KIND_SWITCH, grid.isFrozen());
        toolListRow(sheet, card, ToolsPanel.Control.VIEW_HIDE_GRID, "إخفاء خطوط الشبكة", R.drawable.tb_table_off, () -> {
            Workbook.Sheet cur = currentSheet();
            cur.showGrid = !cur.showGrid;
            grid.refresh();
        }, KIND_SWITCH, !currentSheet().showGrid);
        toolListRow(sheet, card, ToolsPanel.Control.VIEW_HIDE_HEADINGS, "إخفاء العناوين", R.drawable.tb_layout_grid, () -> {
            grid.setHeadingsShown(!grid.headingsShown());
        }, KIND_SWITCH, !grid.headingsShown());
        toolListRow(sheet, card, ToolsPanel.Control.VIEW_SHOW_SHEET, "إظهار الورقة", R.drawable.tb_file_spreadsheet, () -> toolShowSheet(), KIND_PLAIN, false);
        toolListRow(sheet, card, ToolsPanel.Control.VIEW_DARK_MODE, "الوضع الداكن", R.drawable.tb_moon, () -> toggleDark(), KIND_SWITCH, dark);
    }

    /**
     * The dark look switch in the View tab: the member's pick is saved and the screen is built again in the other look.
     * A workbook with unsaved changes is not rebuilt; the member is asked to save the copy first.
     */
    private void toggleDark() {
        if (toolsSheet != null) toolsSheet.dismiss();
        if ((wb != null && wb.isDirty()) || (edit != null && edit.canUndo())) {
            Toast.makeText(this, "احفظ أولا، ثم غيّر الوضع", Toast.LENGTH_LONG).show();
            return;
        }
        darkOverride = !dark;
        darkOverrideFor = systemDark(getResources().getConfiguration());
        rebuildLook();
    }

    /** Shows the note of the selected cell as text. The file is not changed. */
    private void toolNote() {
        if (wb == null || currentSheet() == null) return;
        String text = currentSheet().notes.get(Workbook.key(grid.selRow(), grid.selCol()));
        roundedBuilder().setTitle("ملاحظة في الخلية " + Workbook.colName(grid.selCol()) + (grid.selRow() + 1))
                .setMessage(text == null ? "لا توجد ملاحظة في هذه الخلية" : text)
                .setPositiveButton("إغلاق", null).show();
    }

    /**
     * Shows the pictures the file already has on this sheet, one at a time, read-only. A sheet with none says so. Nothing is
     * drawn on the sheet and nothing is written to the file.
     */
    private void toolPictures() {
        if (wb == null || currentSheet() == null) return;
        final List<SheetPictures.Picture> pics = currentSheet().pictures;
        LinearLayout box = new LinearLayout(this);
        box.setOrientation(LinearLayout.VERTICAL);
        box.setGravity(Gravity.CENTER_HORIZONTAL);
        int pad = dp(12);
        box.setPadding(pad, pad, pad, pad);
        final TextView caption = new TextView(this);
        caption.setGravity(Gravity.CENTER);
        caption.setTextSize(15);
        box.addView(caption, new LinearLayout.LayoutParams(ViewGroup.LayoutParams.MATCH_PARENT, ViewGroup.LayoutParams.WRAP_CONTENT));
        if (pics.isEmpty()) {
            caption.setText(SheetPictures.NONE);
            roundedBuilder().setTitle("صورة").setView(box).setPositiveButton("إغلاق", null).show();
            return;
        }
        final ImageView image = new ImageView(this);
        image.setScaleType(ImageView.ScaleType.FIT_CENTER);
        image.setAdjustViewBounds(true);
        image.setMaxHeight(getResources().getDisplayMetrics().heightPixels * 55 / 100);
        box.addView(image, new LinearLayout.LayoutParams(ViewGroup.LayoutParams.MATCH_PARENT, ViewGroup.LayoutParams.WRAP_CONTENT));
        final TextView note = new TextView(this);
        note.setGravity(Gravity.CENTER);
        note.setVisibility(View.GONE);
        box.addView(note, new LinearLayout.LayoutParams(ViewGroup.LayoutParams.MATCH_PARENT, ViewGroup.LayoutParams.WRAP_CONTENT));
        final int[] at = {0};
        final Runnable show = () -> {
            Bitmap b = decodePicture(pics.get(at[0]).bytes);
            image.setImageBitmap(b);
            image.setVisibility(b == null ? View.GONE : View.VISIBLE);
            note.setText(b == null ? "تعذر عرض هذه الصورة" : "");
            note.setVisibility(b == null ? View.VISIBLE : View.GONE);
            caption.setText(SheetPictures.caption(at[0], pics.size()));
        };
        if (pics.size() > 1) {
            LinearLayout nav = new LinearLayout(this);
            nav.setOrientation(LinearLayout.HORIZONTAL);
            nav.setGravity(Gravity.CENTER);
            Button prev = new Button(this);
            prev.setText("السابقة");
            prev.setOnClickListener(x -> { at[0] = (at[0] + pics.size() - 1) % pics.size(); show.run(); });
            Button next = new Button(this);
            next.setText("التالية");
            next.setOnClickListener(x -> { at[0] = (at[0] + 1) % pics.size(); show.run(); });
            nav.addView(prev);
            nav.addView(next);
            box.addView(nav, new LinearLayout.LayoutParams(ViewGroup.LayoutParams.WRAP_CONTENT, ViewGroup.LayoutParams.WRAP_CONTENT));
        }
        show.run();
        roundedBuilder().setTitle("صورة").setView(box).setPositiveButton("إغلاق", null).show();
    }

    /**
     * Shows the text boxes, or the shapes with text, that the file already has on this sheet: each one numbered, with its
     * text under a one-line caption. A sheet with none says so. Nothing is drawn on the sheet and nothing is written to the file.
     */
    private void toolTexts(final SheetText.Kind kind) {
        if (wb == null || currentSheet() == null) return;
        List<SheetText.Item> items = SheetText.ofKind(currentSheet().texts, kind);
        LinearLayout box = new LinearLayout(this);
        box.setOrientation(LinearLayout.VERTICAL);
        int pad = dp(12);
        box.setPadding(pad, pad, pad, pad);
        if (items.isEmpty()) {
            TextView none = new TextView(this);
            none.setGravity(Gravity.CENTER);
            none.setTextSize(15);
            none.setText(SheetText.none(kind));
            box.addView(none, new LinearLayout.LayoutParams(ViewGroup.LayoutParams.MATCH_PARENT, ViewGroup.LayoutParams.WRAP_CONTENT));
        } else {
            for (int i = 0; i < items.size(); i++) {
                TextView cap = new TextView(this);
                cap.setGravity(Gravity.START);
                cap.setTextSize(14);
                cap.setText(SheetText.caption(kind, i, items.size()));
                box.addView(cap, new LinearLayout.LayoutParams(ViewGroup.LayoutParams.MATCH_PARENT, ViewGroup.LayoutParams.WRAP_CONTENT));
                TextView body = new TextView(this);
                body.setGravity(Gravity.START);
                body.setTextSize(15);
                body.setTextIsSelectable(true);
                body.setText(items.get(i).text);
                LinearLayout.LayoutParams lp = new LinearLayout.LayoutParams(ViewGroup.LayoutParams.MATCH_PARENT, ViewGroup.LayoutParams.WRAP_CONTENT);
                lp.bottomMargin = dp(12);
                box.addView(body, lp);
            }
        }
        ScrollView scroll = new ScrollView(this);
        scroll.addView(box);
        String title = kind == SheetText.Kind.TEXT_BOX ? "مربع نص" : "شكل";
        roundedBuilder().setTitle(title).setView(scroll).setPositiveButton("إغلاق", null).show();
    }

    /** Decodes a stored picture for display, scaled down when it is very large. Null when it cannot be shown. */
    private static Bitmap decodePicture(byte[] bytes) {
        return WordPageItems.decodePicture(bytes, MAX_PREVIEW_SIDE);
    }

    /** Shows the hyperlink of the selected cell as text only. The link is never opened from here. */
    private void toolLink() {
        if (wb == null || currentSheet() == null) return;
        String text = currentSheet().links.get(Workbook.key(grid.selRow(), grid.selCol()));
        roundedBuilder().setTitle("ارتباط تشعبي في الخلية " + Workbook.colName(grid.selCol()) + (grid.selRow() + 1))
                .setMessage(text == null ? "لا يوجد ارتباط في هذه الخلية" : text)
                .setPositiveButton("إغلاق", null).show();
    }

    /** The Insert tab: three tiles, then the rows of the things that can go into a sheet. Notes, links, pictures, text boxes and shapes are read-only. */
    private void toolsInsert(final Dialog sheet, LinearLayout body) {
        toolTiles(body,
                toolTile(sheet, ToolsPanel.Control.COLUMN_ADD, R.drawable.tb_column_insert_right, "عمود", () -> toolColumnsInsert()),
                toolTile(sheet, ToolsPanel.Control.ROW_ADD, R.drawable.tb_row_insert_bottom, "صف", () -> toolRowsInsert()),
                toolTile(sheet, ToolsPanel.Control.INSERT_CELL, R.drawable.tb_square_plus, "خلية", () -> toolInsertCells()));

        LinearLayout card = toolCard(body);
        toolListRow(sheet, card, ToolsPanel.Control.INSERT_PICTURE_CELL, "صورة في الخلية", R.drawable.tb_photo, () -> toolPictures(), KIND_CHEVRON, false);
        toolListRow(sheet, card, ToolsPanel.Control.INSERT_PICTURE_OVER, "صورة فوق الخلايا", R.drawable.tb_photo_up, () -> toolPictures(), KIND_CHEVRON, false);
        toolListRow(sheet, card, ToolsPanel.Control.INSERT_SHAPE, "شكل", R.drawable.tb_circle_square, () -> toolTexts(SheetText.Kind.SHAPE), KIND_CHEVRON, false);
        toolListRow(sheet, card, ToolsPanel.Control.INSERT_TEXTBOX, "مربع نص", R.drawable.tb_text_box, () -> toolTexts(SheetText.Kind.TEXT_BOX), KIND_CHEVRON, false);
        toolListRow(sheet, card, ToolsPanel.Control.INSERT_CHART, "مخطط", R.drawable.tb_chart_bar, () -> toolChart(), KIND_CHEVRON, false);

        LinearLayout noteCard = toolCard(body);
        toolListRow(sheet, noteCard, ToolsPanel.Control.INSERT_NOTE, "ملاحظة", R.drawable.tb_text_box, () -> toolNote(), KIND_PLAIN, false);

        LinearLayout formulaCard = toolCard(body);
        toolListRow(sheet, formulaCard, ToolsPanel.Control.INSERT_FUNCTION, "وظيفة", R.drawable.tb_number_123, () -> toolFunction(), KIND_CHEVRON, false);
        toolListRow(sheet, formulaCard, ToolsPanel.Control.INSERT_PIVOT, "الجدول المحوري (للعرض فقط)", R.drawable.tb_layout_grid, () -> toolPivot(), KIND_CHEVRON, false);
        toolListRow(sheet, formulaCard, ToolsPanel.Control.INSERT_HYPERLINK, "ارتباط تشعبي", R.drawable.tb_arrows_join, () -> toolLink(), KIND_CHEVRON, false);
    }

    /** The Data tab: the sort and filter tiles work; the rows below them do not yet. */
    private void toolsData(final Dialog sheet, LinearLayout body) {
        toolTiles(body,
                toolTile(sheet, ToolsPanel.Control.SORT_ASC, R.drawable.tb_sort_ascending, "فرز تصاعدي", () -> toolSort(true)),
                toolTile(sheet, ToolsPanel.Control.SORT_DESC, R.drawable.tb_sort_descending, "فرز تنازلي", () -> toolSort(false)),
                toolTile(sheet, ToolsPanel.Control.TABLE_FILTER, R.drawable.tb_filter, "التصفية", () -> toolFilter()));

        LinearLayout card = toolCard(body);
        toolListRow(sheet, card, ToolsPanel.Control.DUPLICATES, "تمييز التكرارات", R.drawable.tb_copy, () -> toolDuplicates(), KIND_PLAIN, false);
        toolListRow(sheet, card, ToolsPanel.Control.CONDITIONAL_FORMAT, "التنسيق الشرطي", R.drawable.tb_color_swatch, () -> toolCondition(), KIND_PLAIN, false);
        toolListRow(sheet, card, ToolsPanel.Control.TEXT_TO_COLUMNS, "النص إلى أعمدة", R.drawable.tb_columns_3, () -> toolSplitText(), KIND_PLAIN, false);
        toolListRow(sheet, card, ToolsPanel.Control.VALIDATION, "التحقق من البيانات", R.drawable.tb_checklist, () -> toolValidation(), KIND_CHEVRON, false);

        LinearLayout sumCard = toolCard(body);
        toolListRow(sheet, sumCard, ToolsPanel.Control.AUTO_SUM, "جمع تلقائي", R.drawable.tb_sum, () -> toolAutoSum(), KIND_PLAIN, false);
        toolListRow(sheet, sumCard, ToolsPanel.Control.DATA_RECALC, "إعادة الحساب", R.drawable.tb_rotate, () -> { }, KIND_PLAIN, false);

        LinearLayout nameCard = toolCard(body);
        toolListRow(sheet, nameCard, ToolsPanel.Control.DATA_NAME, "الاسم", R.drawable.tb_letter_a, () -> toolNames(), KIND_PLAIN, false);

        LinearLayout pdfCard = toolCard(body);
        toolListRow(sheet, pdfCard, ToolsPanel.Control.EXPORT_PDF, "تصدير PDF", R.drawable.tb_file_type_pdf, () -> exportPdf(), KIND_PLAIN, false);
    }

    private int sheetNamed(String name) {
        for (int i = 0; i < wb.sheets.size(); i++) if (wb.sheets.get(i).name.equals(name)) return i;
        return -1;
    }

    /** Lists the named ranges the file defines: the workbook ones and the ones of this sheet. Picking one selects it. */
    private void toolNames() {
        if (wb == null || currentSheet() == null) return;
        final List<Workbook.Name> list = new ArrayList<>();
        for (Workbook.Name n : wb.names) {
            if (n.scope != null && !n.scope.equals(currentSheet().name)) continue;
            if (sheetNamed(n.sheet) < 0) continue;
            list.add(n);
        }
        if (list.isEmpty()) {
            Toast.makeText(this, "لا توجد أسماء لمناطق في الملف", Toast.LENGTH_LONG).show();
            return;
        }
        String[] labels = new String[list.size()];
        for (int i = 0; i < labels.length; i++) {
            Workbook.Name n = list.get(i);
            labels[i] = n.name + "  (" + n.address() + (n.sheet.equals(currentSheet().name) ? "" : "، ورقة " + n.sheet) + ")";
        }
        roundedBuilder().setTitle("الأسماء في الملف")
                .setItems(labels, (d, i) -> pickName(list.get(i)))
                .setNegativeButton("إلغاء", null).show();
    }

    /** Selects a named range: its top-left cell is the marked corner, its bottom-right cell the selected one. */
    private void pickName(Workbook.Name n) {
        int idx = sheetNamed(n.sheet);
        if (idx < 0) return;
        if (idx != sheetIndex) selectSheet(idx);
        rangeR = n.r1;
        rangeC = n.c1;
        grid.setPickedArea(n.r1, n.c1, n.r2, n.c2);
        grid.setSelection(n.r2, n.c2);
        status.setText((wb.isDirty() ? "هناك تعديلات غير محفوظة. " : "") + "حُدّدت المنطقة «" + n.name + "»: " + n.address()
                + ". امسح المنطقة من الأدوات عند الانتهاء.");
        updateTotals();
    }

    /** Lists the sheets the file hides; picking one adds its tab after the last one. The file itself is not changed. */
    private void toolShowSheet() {
        if (wb == null) return;
        if (wb.hiddenSheets.isEmpty()) {
            Toast.makeText(this, "لا توجد ورقة مخفية في الملف", Toast.LENGTH_LONG).show();
            return;
        }
        String[] names = new String[wb.hiddenSheets.size()];
        for (int i = 0; i < names.length; i++) names[i] = CellFormat.westernDigits(wb.hiddenSheets.get(i).name);
        roundedBuilder().setTitle("الأوراق المخفية")
                .setItems(names, (d, i) -> showHiddenSheet(i))
                .setNegativeButton("إلغاء", null).show();
    }

    private void showHiddenSheet(int hiddenIndex) {
        String name = wb.hiddenSheets.get(hiddenIndex).name;
        int idx = wb.revealSheet(hiddenIndex);
        if (idx < 0) return;
        buildTabs();
        selectSheet(idx);
        status.setText((wb.isDirty() ? "هناك تعديلات غير محفوظة. " : "") + "ظهرت الورقة «" + name + "». لم يتغير الملف.");
    }

    /** Marks the repeated values of one column with a tint. The marks only show on the screen; the file is not changed. */
    /** The rectangle of the marked range (or the selected cell), top-left first: row, column, row, column. */
    private int[] toolBox() {
        int[] g = toolRange();
        return new int[]{Math.min(g[0], g[2]), Math.min(g[1], g[3]), Math.max(g[0], g[2]), Math.max(g[1], g[3])};
    }

    /** Text to columns on the copy: the first column of the marked range is split at the chosen separator. */
    private void toolSplitText() {
        if (!toolRangeReady()) return;
        roundedBuilder().setTitle("النص إلى أعمدة")
                .setItems(SheetRules.NAMES, (d, which) -> {
                    if (which == SheetRules.SEP_OTHER) toolAskSeparator();
                    else toolApplySplit(SheetRules.SEPARATORS[which]);
                })
                .setNegativeButton("إلغاء", null).show();
    }

    private void toolAskSeparator() {
        final EditText input = new EditText(this);
        input.setHint("اكتب الحرف");
        roundedBuilder().setTitle("النص إلى أعمدة")
                .setView(input)
                .setPositiveButton("تطبيق", (d, w) -> {
                    String sep = input.getText().toString();
                    if (sep.length() != 1) Toast.makeText(this, "اكتب حرفا واحدا", Toast.LENGTH_LONG).show();
                    else toolApplySplit(sep);
                })
                .setNegativeButton("إلغاء", null).show();
    }

    private void toolApplySplit(String sep) {
        int[] b = toolBox();
        String why = SheetRules.splitText(wb, currentSheet(), b[0], b[2], b[1], b[3], sep);
        if (why != null) {
            Toast.makeText(this, why, Toast.LENGTH_LONG).show();
            return;
        }
        history.clear();
        toolModelDone(true, "تم تقسيم النص إلى الأعمدة المجاورة", "");
    }

    /** Data rules on the copy: a list of values, or a whole number between two limits. */
    private void toolValidation() {
        if (!toolRangeReady()) return;
        roundedBuilder().setTitle("التحقق من البيانات")
                .setItems(new String[]{"قائمة قيم", "رقم صحيح بين حدّين"}, (d, which) -> {
                    if (which == 0) toolAskListValues();
                    else toolAskWholeLimits();
                })
                .setNegativeButton("إلغاء", null).show();
    }

    private void toolAskListValues() {
        final EditText input = new EditText(this);
        input.setHint("القيم مفصولة بفاصلة، مثل: نعم، لا");
        roundedBuilder().setTitle("قائمة القيم")
                .setView(input)
                .setPositiveButton("تطبيق", (d, w) -> {
                    int[] b = toolBox();
                    toolApplyRule(SheetRules.addList(currentSheet(), b[0], b[1], b[2], b[3], input.getText().toString()));
                })
                .setNegativeButton("إلغاء", null).show();
    }

    private void toolAskWholeLimits() {
        LinearLayout box = new LinearLayout(this);
        box.setOrientation(LinearLayout.VERTICAL);
        final EditText low = new EditText(this);
        low.setHint("الحد الأدنى");
        low.setInputType(InputType.TYPE_CLASS_NUMBER | InputType.TYPE_NUMBER_FLAG_SIGNED);
        final EditText high = new EditText(this);
        high.setHint("الحد الأعلى");
        high.setInputType(InputType.TYPE_CLASS_NUMBER | InputType.TYPE_NUMBER_FLAG_SIGNED);
        box.addView(low);
        box.addView(high);
        roundedBuilder().setTitle("رقم صحيح بين حدّين")
                .setView(box)
                .setPositiveButton("تطبيق", (d, w) -> {
                    int[] b = toolBox();
                    toolApplyRule(SheetRules.addWhole(currentSheet(), b[0], b[1], b[2], b[3],
                            low.getText().toString(), high.getText().toString()));
                })
                .setNegativeButton("إلغاء", null).show();
    }

    private void toolApplyRule(String why) {
        if (why != null) {
            Toast.makeText(this, why, Toast.LENGTH_LONG).show();
            return;
        }
        history.clear();
        toolModelDone(true, "تمت إضافة قاعدة التحقق للمنطقة", "");
    }

    /** Sheet protection on the copy, with no password. Shows the state and asks before it changes. */
    private void toolProtect() {
        if (wb == null || currentSheet() == null) return;
        final boolean on = SheetRules.isProtected(currentSheet());
        String msg = on ? "هذه الصفحة محمية. هل تريد إزالة الحماية؟"
                : "هل تريد حماية هذه الصفحة؟ لا تُستخدم كلمة سر.";
        roundedBuilder().setTitle("حماية الخلايا")
                .setMessage(msg + "\n\nالحماية تظهر عند فتح الملف في برنامج الجداول، والتطبيق نفسه لا يمنع التعديل.")
                .setPositiveButton(on ? "أزل الحماية" : "احمِ الصفحة", (d, w) -> {
                    String why = SheetRules.protect(currentSheet(), !on);
                    if (why != null) {
                        Toast.makeText(this, why, Toast.LENGTH_LONG).show();
                        return;
                    }
                    history.clear();
                    toolModelDone(true, on ? "أُزيلت الحماية" : "تمت حماية الصفحة", "");
                })
                .setNegativeButton("إلغاء", null).show();
    }

    private void toolDuplicates() {
        if (wb == null || currentSheet() == null) return;
        if (grid.hasMarkedRows()) {
            roundedBuilder().setTitle("تمييز التكرارات")
                    .setMessage("التكرارات محددة الآن. العلامات لا تغيّر الملف.")
                    .setPositiveButton("امسح العلامات", (d, w) -> clearDuplicates())
                    .setNeutralButton("اختر عموداً آخر", (d, w) -> pickDuplicateColumn())
                    .setNegativeButton("إلغاء", null).show();
            return;
        }
        pickDuplicateColumn();
    }

    /** Lists the columns by their header names; the pick marks the repeated values under that header. */
    private void pickDuplicateColumn() {
        final Workbook.Sheet sh = currentSheet();
        final List<Integer> cols = ColumnFilter.columns(sh);
        if (cols.isEmpty()) {
            Toast.makeText(this, "لا توجد أعمدة صالحة لتمييز التكرارات", Toast.LENGTH_LONG).show();
            return;
        }
        String[] names = new String[cols.size()];
        for (int i = 0; i < names.length; i++) names[i] = ColumnFilter.headerName(wb, sh, cols.get(i));
        roundedBuilder().setTitle("اختر العمود")
                .setItems(names, (d, i) -> markDuplicates(cols.get(i)))
                .setNegativeButton("إلغاء", null).show();
    }

    private void markDuplicates(int col) {
        Workbook.Sheet sh = currentSheet();
        boolean[] marks = Duplicates.repeats(wb, sh, col);
        int n = Duplicates.count(marks);
        String what = ColumnFilter.headerName(wb, sh, col);
        if (n == 0) {
            Toast.makeText(this, "لا توجد قيم مكررة تحت «" + what + "»", Toast.LENGTH_LONG).show();
            return;
        }
        grid.setMarkedRows(col, marks);
        status.setText((wb.isDirty() ? "هناك تعديلات غير محفوظة. " : "") + "يوجد " + n + " صف مكرر تحت «" + what
                + "»، وهي محددة بلون. العلامات لا تغيّر الملف.");
    }

    private void clearDuplicates() {
        grid.clearMarkedRows();
        status.setText(wb.isDirty() ? "هناك تعديلات غير محفوظة" : "");
    }

    /** Opens one tab of the tools panel: the tab strip on top, then the tab's body. */
    private void showTools(int tab) {
        if (docx == null && (wb == null || grid == null || !grid.hasSheet())) return;
        if (toolsSheet != null) {
            toolsSheet.dismiss();
            toolsSheet = null;
        }
        final Dialog sheet = new Dialog(this);
        sheet.requestWindowFeature(Window.FEATURE_NO_TITLE);
        toolsSheet = sheet;
        sheet.setOnDismissListener(d -> {
            if (toolsSheet == sheet) toolsSheet = null;
            if (wordNow()) wordDiag("Pclose " + (wordScroll == null ? -1 : wordScroll.pageScrollY())
                    + " c" + (wordText == null ? -1 : wordText.getChildCount()));
        });

        LinearLayout root = new LinearLayout(this);
        root.setOrientation(LinearLayout.VERTICAL);
        root.setBackgroundColor(tone(PANEL_GREY));
        rebuildToolsTab(sheet, root, tab, 0, -1);
        sheet.setContentView(root);
        Window w = sheet.getWindow();
        if (w != null) {
            w.setGravity(Gravity.BOTTOM);
            w.setLayout(ViewGroup.LayoutParams.MATCH_PARENT, PhoneFit.panelHeightPx(getResources().getDisplayMetrics().heightPixels, getResources().getDisplayMetrics().density));
            w.setBackgroundDrawable(new ColorDrawable(tone(Color.WHITE)));
            w.setWindowAnimations(R.style.AppPanelMotion);
        }
        sheet.show();
        if (wordNow()) wordDiag("Popen " + (wordScroll == null ? -1 : wordScroll.pageScrollY())
                + " c" + (wordText == null ? -1 : wordText.getChildCount()));
        // The panel covers the lower part of the page, so the paragraph he is working on can end up behind it. The
        // page moves up just enough to leave the chosen paragraph in the part that is still visible.
        if (wordNow()) {
            // Both rects are read in the same space, screen pixels, after the panel is laid out: the panel is a window
            // of its own that covers the page, so the page's own height says nothing about what is still visible.
            final View decor = root;
            final Runnable measure = () -> {
                android.graphics.Rect vr = new android.graphics.Rect();
                android.graphics.Rect pr = new android.graphics.Rect();
                boolean okV = wordScroll != null && wordScroll.getGlobalVisibleRect(vr);
                boolean okP = decor != null && decor.getGlobalVisibleRect(pr) && pr.height() > 0;
                if (!okV || !okP) {
                    android.util.DisplayMetrics dm = getResources().getDisplayMetrics();
                    int h = PhoneFit.panelHeightPx(dm.heightPixels, dm.density);
                    keepCaretAbovePanel(dm.heightPixels - h, 0, dm.heightPixels);
                    return;
                }
                keepCaretAbovePanel(pr.top, vr.top, vr.bottom);
            };
            if (decor != null) decor.post(measure);
            measure.run();
        }
    }

    private int wordKbHeight = -1;
    private int wordDiagPages = -1;

    /** Records the page offset whenever the window changes size: the keyboard opening or closing is one of those. */
    private void watchKeyboard() {
        if (wordKbWatched) return;
        final View rootView = getWindow() == null ? null : getWindow().getDecorView();
        if (rootView == null) return;
        wordKbWatched = true;
        rootView.getViewTreeObserver().addOnGlobalLayoutListener(() -> {
            int h = rootView.getHeight();
            if (h == wordKbHeight) return;
            wordKbHeight = h;
            wordDiag("K h" + h + " y " + (wordScroll == null ? -1 : wordScroll.pageScrollY()));
        });
    }

    private boolean wordKbWatched;

    /** A line in the corner with the numbers the page kept to itself, for a screenshot from the phone. */
    private TextView wordDiagView;
    private final java.util.ArrayDeque<String> wordDiagLines = new java.util.ArrayDeque<>();

    private void wordDiag(String line) {
        try {
            if (wordDiagView == null) {
                TextView v = new TextView(this);
                v.setTextSize(8.5f);
                v.setTextColor(0xFFB00020);
                v.setBackgroundColor(0xE6FFFFFF);
                v.setPadding(dp(4), dp(2), dp(4), dp(2));
                v.setGravity(Gravity.TOP | Gravity.START);
                android.widget.FrameLayout.LayoutParams lp = new android.widget.FrameLayout.LayoutParams(
                        android.view.ViewGroup.LayoutParams.MATCH_PARENT,
                        android.view.ViewGroup.LayoutParams.WRAP_CONTENT, Gravity.TOP);
                addContentView(v, lp);
                wordDiagView = v;
            }
            wordDiagLines.addLast(line);
            while (wordDiagLines.size() > 6) wordDiagLines.removeFirst();
            StringBuilder sb = new StringBuilder();
            for (String l : wordDiagLines) sb.append(l).append('\n');
            wordDiagView.setText(sb.toString());
        } catch (Throwable ignored) {
            // A diagnostic line must never be the reason a page fails to draw.
        }
    }

    /**
     * Moves the page up so the chosen paragraph stays above the tools panel. Every number here is a screen pixel: the
     * panel's top edge, the page view's visible top and bottom, and the paragraph's own top and bottom worked out from
     * the offset the page is scrolled to. The paragraph used to be compared in the page's document space against a
     * screen-space threshold, so a paragraph under the panel read as visible and the page was never moved.
     */
    /** The line the caret sits on, in document pixels, or null when the paragraph has no text view to ask. */
    private int[] wordCaretLineDoc(int block) {
        if (wordViews == null || block < 0 || block >= wordViews.size()) return null;
        // The caret's own text, which in a table is one cell among many and not necessarily the first. A block with no
        // caret in it anywhere keeps the paragraph-box rule it had before.
        View box = wordViews.get(block);
        ReadText text = wordReadTextWithCaret(box);
        if (text == null || text.getLayout() == null) return null;
        int[] line = text.caretLine();
        if (line == null) return null;
        // The block's top is already in document pixels, so the caret's line is that plus where the text sits inside the
        // block and where the line sits inside the text. Summing up to the column instead double counted the page and
        // put the caret a thousand pixels below the paragraph it belongs to.
        int inside = 0;
        View v = text;
        while (v != null && v != box) {
            inside += v.getTop();
            v = v.getParent() instanceof View ? (View) v.getParent() : null;
        }
        return new int[]{wordTops[block] + inside + line[0], wordTops[block] + inside + line[1]};
    }

    /** The paragraph text in this block that holds the caret or a selection, or null when none does. */
    private ReadText wordReadTextWithCaret(View v) {
        if (v == null) return null;
        if (v instanceof ReadText) {
            ReadText t = (ReadText) v;
            return t.caretLine() == null ? null : t;
        }
        if (v instanceof android.view.ViewGroup) {
            android.view.ViewGroup g = (android.view.ViewGroup) v;
            for (int i = 0; i < g.getChildCount(); i++) {
                ReadText hit = wordReadTextWithCaret(g.getChildAt(i));
                if (hit != null) return hit;
            }
        }
        return null;
    }

    /** How many paragraph texts a block's box holds: one for a paragraph, many for a table. */
    private int countReadTexts(View v) {
        if (v == null) return 0;
        if (v instanceof ReadText) return 1;
        if (v instanceof android.view.ViewGroup) {
            android.view.ViewGroup g = (android.view.ViewGroup) v;
            int n = 0;
            for (int i = 0; i < g.getChildCount(); i++) n += countReadTexts(g.getChildAt(i));
            return n;
        }
        return 0;
    }

    /** The first paragraph text inside a block's box, or null for a block that holds none. */
    private ReadText wordReadText(View v) {
        if (v == null) return null;
        if (v instanceof ReadText) return (ReadText) v;
        if (v instanceof android.view.ViewGroup) {
            android.view.ViewGroup g = (android.view.ViewGroup) v;
            for (int i = 0; i < g.getChildCount(); i++) {
                ReadText hit = wordReadText(g.getChildAt(i));
                if (hit != null) return hit;
            }
        }
        return null;
    }

    /** Test hook: how many paragraphs a block holds and where its caret line is, for the panel check. */
    String wordCaretProbeForTest(int block) {
        if (wordViews == null || block < 0 || block >= wordViews.size()) return "no block";
        View box = wordViews.get(block);
        int texts = countReadTexts(box);
        ReadText text = wordReadText(box);
        int[] line = text == null ? null : text.caretLine();
        return "texts " + texts + " | caret line " + (line == null ? "none" : line[0] + ".." + line[1])
                + " | bounds " + (wordTops == null || block >= wordTops.length ? "?"
                        : wordTops[block] + ".." + wordBottoms[block]);
    }

    /** Test hook: puts the caret at an offset of a block's paragraph, the state a tap in that paragraph leaves. */
    void wordCaretAtForTest(int block, int offset) {
        if (wordViews == null || block < 0 || block >= wordViews.size()) return;
        ReadText text = wordReadText(wordViews.get(block));
        if (text == null) return;
        text.placeCaret(offset);
        wordTarget.tap(block, -1, -1);
        updateWordBar();
    }

    /** Test hook: where the caret's line is on screen now, {top, bottom}, for the panel check. */
    int[] wordCaretLineOnScreenForTest() {
        int block = wordTarget.block();
        if (block < 0) return null;
        int[] line = wordCaretLineDoc(block);
        if (line == null) return null;
        float z = wordZoomPinch > 0 ? wordZoomPinch : 1f;
        int y = wordScroll == null ? 0 : wordScroll.pageScrollY();
        return new int[]{Math.round(line[0] * z) - y, Math.round(line[1] * z) - y};
    }

    private void keepCaretAbovePanel(final int panelTop, final int viewTop, final int viewBottom) {
        final int block = wordTarget.block();
        if (wordScroll == null || wordTops == null || wordBottoms == null
                || block < 0 || block >= wordTops.length || wordTops[block] < 0) return;
        final Runnable move = () -> {
            float z = wordZoomPinch > 0 ? wordZoomPinch : 1f;
            int docTop = Math.round(wordTops[block] * z);
            int docBottom = Math.round((wordBottoms[block] >= wordTops[block] ? wordBottoms[block] : wordTops[block]) * z);
            // The caret's own line, not the paragraph's box: a long paragraph puts the caret far from its top and
            // bottom, so a move worked out from the box can carry the caret off the screen while the box looks fine.
            int[] caretLine = wordCaretLineDoc(block);
            if (caretLine != null) {
                docTop = Math.round(caretLine[0] * z);
                docBottom = Math.round(caretLine[1] * z);
            }
            int y = wordScroll.pageScrollY();
            int caretTop = viewTop + (docTop - y);
            int caretBottom = viewTop + (docBottom - y);
            int margin = dp(24);
            int limit = panelTop - margin;
            int topLimit = viewTop + margin;
            int need = caretBottom - limit;
            // The move that clears the panel is capped at the point where the caret's top would reach the top margin.
            // Uncapped, a paragraph low on the screen was carried up until its caret went off the top of the view: it
            // cleared the panel and lost the caret. A paragraph taller than the room above the panel keeps its top at
            // the margin and lets its bottom sit behind the panel, which is where he can still see what he is writing.
            int maxMove = Math.max(0, caretTop - topLimit);
            int step = Math.min(need, maxMove);
            wordDiag("P v" + viewTop + ".." + viewBottom + " panel" + panelTop
                    + " caret " + caretTop + ".." + caretBottom + " y " + y + " need " + need + " move " + step);
            if (step > 0) {
                wordScroll.scrollTo(0, y + step);
            } else if (need <= 0 && caretTop < topLimit) {
                wordScroll.scrollTo(0, Math.max(0, y - (topLimit - caretTop)));
            }
        };
        move.run();
        wordScroll.post(move);
    }


    private void rebuildToolsTab(Dialog sheet, LinearLayout root, int tab, int side, int stripScroll) {
        View strip = toolStrip(sheet, tab, root);
        if (root.getChildCount() > 0) root.removeViewAt(0);
        root.addView(strip, 0);
        if (stripScroll >= 0) {
            HorizontalScrollView tabs = (HorizontalScrollView) strip.getTag();
            tabs.post(() -> tabs.scrollTo(stripScroll, 0));
        }
        final PanelMotion panes;
        if (root.getChildCount() == 1) {
            View topLine = new View(this);
            topLine.setBackgroundColor(tone(RULE_GREY));
            root.addView(topLine, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT, dp(1)));
            panes = new PanelMotion(this);
            root.addView(panes, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT, 0, 1f));
        } else {
            panes = (PanelMotion) root.getChildAt(2);
        }

        LinearLayout body = new LinearLayout(this);
        body.setOrientation(LinearLayout.VERTICAL);
        body.setPadding(dp(12), dp(0), dp(12), dp(16));
        if (wordNow() && tab == ToolsPanel.HOME_TAB) {
            toolsWordHome(sheet, body);
        } else if (wordNow() && tab == ToolsPanel.INSERT_TAB) {
            toolsWordInsert(sheet, body);
        } else if (wordNow() && tab == ToolsPanel.VIEW_TAB) {
            toolsWordView(sheet, body);
        } else if (wordNow()) {
            toolsWord(sheet, body);
        } else switch (tab) {
            case ToolsPanel.HOME_TAB: toolsHome(sheet, body); break;
            case ToolsPanel.VIEW_TAB: toolsView(sheet, body); break;
            case ToolsPanel.INSERT_TAB: toolsInsert(sheet, body); break;
            default: toolsData(sheet, body); break;
        }

        ScrollView scroll = new ScrollView(this);
        scroll.setBackgroundColor(tone(PANEL_GREY));
        scroll.addView(body);
        panes.show(scroll, side);
    }

    /** Marks an item of the reference as the one in use: a light grey box behind it. */
    private void toolPicked(View v) {
        GradientDrawable bg = new GradientDrawable();
        bg.setColor(tone(0xFFE6E6E6));
        bg.setCornerRadius(dp(8));
        v.setBackground(bg);
    }

    /**
     * The Home tab of a Word file, in the design of the reference: font format, copy format, highlight, paragraphs, direction
     * and numbering, and nothing from the sheet's Excel-only cards. Every control here works on the selected text, or on the
     * whole copy after Select all. Only the controls with no Word action are left out of this tab, so none is greyed here.
     */
    private void toolsWordHome(final Dialog sheet, LinearLayout body) {
        final int ink = tone(PANEL_INK);

        // Font format: the icons, the styles, the font, the size and the colours, as in the reference. Items go left to right.
        toolHeading(body, ToolsPanel.SECTIONS[0]);
        LinearLayout font = toolCard(body);
        LinearLayout r1 = toolRow(font);
        toolAdd(r1, toolIcon(sheet, ToolsPanel.Control.WORD_SCRIPT_MORE, R.drawable.tb_dots, ink, null, "أحرف أخرى"));
        toolAdd(r1, toolIcon(sheet, ToolsPanel.Control.SUPERSCRIPT, R.drawable.tb_superscript, ink, null, "أعلى السطر"));
        toolAdd(r1, toolIcon(sheet, ToolsPanel.Control.STRIKE, R.drawable.tb_strikethrough, ink, null, "مشطوب"));
        toolAdd(r1, toolIcon(sheet, ToolsPanel.Control.UNDERLINE, R.drawable.tb_underline, ink, null, "تسطير"));
        toolAdd(r1, toolIcon(sheet, ToolsPanel.Control.ITALIC, R.drawable.tb_italic, ink, null, "مائل"));
        toolAdd(r1, toolIcon(sheet, ToolsPanel.Control.BOLD, R.drawable.tb_bold, ink, null, "غامق"));

        LinearLayout r2 = toolRow(font);
        toolAdd(r2, toolIcon(sheet, ToolsPanel.Control.WORD_STYLE_MORE, R.drawable.tb_dots, ink, null, "أنماط أخرى"));
        toolAdd(r2, toolText(sheet, ToolsPanel.Control.WORD_STYLE_NORMAL, "عادي", null));
        toolAdd(r2, toolText(sheet, ToolsPanel.Control.WORD_STYLE_HEADING3, "عنوان 3", null));
        toolAdd(r2, toolText(sheet, ToolsPanel.Control.WORD_STYLE_HEADING2, "عنوان 2", null));
        toolAdd(r2, toolText(sheet, ToolsPanel.Control.WORD_STYLE_HEADING1, "عنوان 1", null));

        // The font name: opens the list of fonts and sets the font on the selected text, or on the whole copy after Select all.
        toolListRowLook(sheet, font, ToolsPanel.Control.FONT_NAME, "خط", null, R.drawable.tb_letter_a, null, KIND_CHEVRON, false, true);

        // The font size: the size box has no reading yet for a Word file, so it shows a dash.
        LinearLayout r3 = toolRow(font);
        toolFixed(r3, toolIcon(sheet, ToolsPanel.Control.FONT_SIZE_UP, R.drawable.tb_plus, ink, null, "تكبير الخط"), dp(PhoneFit.TOUCH_DP));
        TextView size = new TextView(this);
        size.setText("—");
        size.setTextSize(TypedValue.COMPLEX_UNIT_SP, 14);
        size.setTextColor(tone(PANEL_LABEL));
        size.setGravity(Gravity.CENTER);
        size.setBackgroundColor(tone(0xFFE6E6E6));
        r3.addView(size, new LinearLayout.LayoutParams(dp(52), dp(34)));
        toolFixed(r3, toolIcon(sheet, ToolsPanel.Control.FONT_SIZE_DOWN, R.drawable.tb_minus, ink, null, "تصغير الخط"), dp(PhoneFit.TOUCH_DP));
        toolAdd(r3, toolLabel("حجم الخط"));

        // The colours: blue, green, yellow, red and black, set on the selected text or on the whole copy after Select all.
        LinearLayout r4 = toolRow(font);
        toolAdd(r4, toolIcon(sheet, ToolsPanel.Control.COLOUR_MORE, R.drawable.tb_dots, ink, null, "ألوان أخرى"));
        toolAdd(r4, toolIcon(sheet, ToolsPanel.Control.COLOUR_BLUE, R.drawable.tb_letter_a, ScreenLooks.FONT_COLOURS[3], null, "لون " + ScreenLooks.FONT_NAMES[3]));
        toolAdd(r4, toolIcon(sheet, ToolsPanel.Control.COLOUR_GREEN, R.drawable.tb_letter_a, ScreenLooks.FONT_COLOURS[2], null, "لون " + ScreenLooks.FONT_NAMES[2]));
        toolAdd(r4, toolIcon(sheet, ToolsPanel.Control.COLOUR_YELLOW, R.drawable.tb_letter_a, 0xFFFDD835, null, "لون أصفر"));
        toolAdd(r4, toolIcon(sheet, ToolsPanel.Control.COLOUR_RED, R.drawable.tb_letter_a, ScreenLooks.FONT_COLOURS[1], null, "لون " + ScreenLooks.FONT_NAMES[1]));
        toolAdd(r4, toolIcon(sheet, ToolsPanel.Control.COLOUR_BLACK, R.drawable.tb_letter_a, ScreenLooks.FONT_COLOURS[0], null, "لون " + ScreenLooks.FONT_NAMES[0]));

        // Highlight: left to right the "..." more button, magenta, cyan, green, yellow, then the no-highlight circle, selected.
        toolHeading(body, "تمييز");
        LinearLayout hl = toolCard(body);
        LinearLayout h1 = toolRow(hl);
        toolAdd(h1, toolIcon(sheet, ToolsPanel.Control.WORD_HIGHLIGHT_MORE, R.drawable.tb_dots, ink, null, "ألوان تمييز أخرى"));
        toolAdd(h1, toolDot(sheet, ToolsPanel.Control.WORD_HIGHLIGHT_MAGENTA, 0xFFFF00FF, "تمييز أرجواني"));
        toolAdd(h1, toolDot(sheet, ToolsPanel.Control.WORD_HIGHLIGHT_CYAN, 0xFF00FFFF, "تمييز سماوي"));
        toolAdd(h1, toolDot(sheet, ToolsPanel.Control.WORD_HIGHLIGHT_GREEN, 0xFF00FF00, "تمييز أخضر"));
        toolAdd(h1, toolDot(sheet, ToolsPanel.Control.WORD_HIGHLIGHT_YELLOW, 0xFFFFFF00, "تمييز أصفر"));
        ImageView noHighlight = toolIcon(sheet, ToolsPanel.Control.WORD_HIGHLIGHT_NONE, R.drawable.tb_circle_off, WORD_BLUE, null, "بدون تمييز");
        noHighlight.setImageDrawable(glyph(R.drawable.tb_circle_off, WORD_BLUE));
        toolAdd(h1, noHighlight);

        // Paragraphs: the text direction and the alignments in one row, then line spacing.
        toolHeading(body, "فقرات");
        LinearLayout para = toolCard(body);
        LinearLayout p1 = toolRow(para);
        toolAdd(p1, toolIcon(sheet, ToolsPanel.Control.WORD_TEXT_DIRECTION, R.drawable.tb_text_direction, ink, null, "اتجاه النص"));
        ImageView justify = toolIcon(sheet, ToolsPanel.Control.WORD_ALIGN_JUSTIFY, R.drawable.tb_align_justified, ink, null, "محاذاة ضبط");
        toolPicked(justify);
        toolAdd(p1, justify);
        toolAdd(p1, toolIcon(sheet, ToolsPanel.Control.ALIGN_RIGHT, R.drawable.tb_align_right, ink, null, "محاذاة يمين"));
        toolAdd(p1, toolIcon(sheet, ToolsPanel.Control.ALIGN_CENTER, R.drawable.tb_align_center, ink, null, "توسيط"));
        toolAdd(p1, toolIcon(sheet, ToolsPanel.Control.ALIGN_LEFT, R.drawable.tb_align_left, ink, null, "محاذاة يسار"));
        toolListRowLook(sheet, para, ToolsPanel.Control.WORD_LINE_SPACING, "تباعد الأسطر", "متعدد (1.0)", R.drawable.tb_line_height, null, KIND_CHEVRON, false, true);

        // Reading direction: left to right, then right to left (the one in use is blue in the reference).
        LinearLayout dir = toolCard(body);
        LinearLayout d1 = toolRow(dir);
        toolAdd(d1, toolText(sheet, ToolsPanel.Control.WORD_DIR_LTR, "اليسار لليمين", null));
        TextView rtl = toolText(sheet, ToolsPanel.Control.WORD_DIR_RTL, "اليمين لليسار", null);
        rtl.setTextColor(WORD_BLUE);
        toolAdd(d1, rtl);

        // Numbering: left to right the "..." more button, numbered, hollow bullets, bullets, then no list, selected.
        toolHeading(body, "التنسيق الرقمي");
        LinearLayout list = toolCard(body);
        LinearLayout l1 = toolRow(list);
        toolAdd(l1, toolIcon(sheet, ToolsPanel.Control.WORD_LIST_MORE, R.drawable.tb_dots, ink, null, "قوائم أخرى"));
        toolAdd(l1, toolIcon(sheet, ToolsPanel.Control.WORD_LIST_NUMBER, R.drawable.tb_list_numbers, ink, null, "قائمة مرقمة"));
        toolAdd(l1, toolIcon(sheet, ToolsPanel.Control.WORD_LIST_HOLLOW, R.drawable.tb_list_hollow, ink, null, "قائمة نقاط مفرغة"));
        toolAdd(l1, toolIcon(sheet, ToolsPanel.Control.WORD_LIST_BULLET, R.drawable.tb_list, ink, null, "قائمة نقطية"));
        ImageView noList = toolIcon(sheet, ToolsPanel.Control.WORD_LIST_NONE, R.drawable.tb_circle_off, ink, null, "بدون قائمة");
        toolPicked(noList);
        toolAdd(l1, noList);
        LinearLayout l2 = toolRow(list);
        toolAdd(l2, toolText(sheet, ToolsPanel.Control.WORD_LIST_DECREASE, "تقليل", null));
        toolAdd(l2, toolText(sheet, ToolsPanel.Control.WORD_LIST_INCREASE, "زيادة", null));
    }

    /**
     * The Insert tab of a Word file, in the design of the sheet's Insert tab: four tiles, then a card of three rows, then a card
     * of seven rows. Every item works except the scan, which stays greyed with its reason.
     */
    private void toolsWordInsert(final Dialog sheet, LinearLayout body) {
        // The row runs left to right, so the first tile of the reference (picture) is added last, at the right end.
        toolTiles(body,
                toolTile(sheet, ToolsPanel.Control.WORD_NOTE, R.drawable.tb_note_plus, "ملاحظة", null, true),
                toolTile(sheet, ToolsPanel.Control.WORD_TABLE, R.drawable.tb_layout_grid, "الجدول", null, true),
                toolTile(sheet, ToolsPanel.Control.WORD_BLANK_PAGE, R.drawable.tb_file_minus, "صفحة فارغة", null, true),
                toolTile(sheet, ToolsPanel.Control.WORD_PICTURE, R.drawable.tb_photo, "صورة", null, true));

        LinearLayout card = toolCard(body);
        toolListRowLook(sheet, card, ToolsPanel.Control.WORD_SHAPE, "شكل", null, R.drawable.tb_circle_square, null, KIND_CHEVRON, false, true);
        toolListRowLook(sheet, card, ToolsPanel.Control.WORD_TEXTBOX, "مربع نص", null, R.drawable.tb_text_dashed, null, KIND_PLAIN, false, true);
        toolListRowLook(sheet, card, ToolsPanel.Control.WORD_SCAN, "مسح النص", "استخراج النص وإدراجه", R.drawable.tb_text_box, null, KIND_CHEVRON, false, true);

        LinearLayout pages = toolCard(body);
        toolListRowLook(sheet, pages, ToolsPanel.Control.WORD_BLANK_PORTRAIT, "صفحة فارغة عمودية", null, R.drawable.tb_file_plain, null, KIND_PLAIN, false, true);
        toolListRowLook(sheet, pages, ToolsPanel.Control.WORD_BLANK_LANDSCAPE, "صفحة فارغة تخطيط أفقي", null, R.drawable.tb_file_landscape, null, KIND_PLAIN, false, true);
        toolListRowLook(sheet, pages, ToolsPanel.Control.WORD_BREAKS, "فواصل", null, R.drawable.tb_section_break, null, KIND_PLAIN, false, true);
        toolListRowLook(sheet, pages, ToolsPanel.Control.WORD_PAGE_NUMBER, "رقم الصفحة", null, R.drawable.tb_file_hash, null, KIND_PLAIN, false, true);
        toolListRowLook(sheet, pages, ToolsPanel.Control.WORD_HEADER_FOOTER, "رأس وتذييل الصفحة", null, R.drawable.tb_header_footer, null, KIND_PLAIN, false, true);
        toolListRowLook(sheet, pages, ToolsPanel.Control.WORD_FOOTNOTE, "الحاشية السفلية", null, R.drawable.tb_footnote, null, KIND_PLAIN, false, true);
        toolListRowLook(sheet, pages, ToolsPanel.Control.WORD_ENDNOTE, "التعليق الختامي", null, R.drawable.tb_endnote, null, KIND_PLAIN, false, true);
    }

    /**
     * The View tab of a Word file, in the design of the reference: four tiles, then the reading progress, the page background,
     * the reading settings and the document navigation. Search, night mode, rotation and the no-colour background work; the
     * rest stay greyed with their reasons (see ToolsPanel.reasonFor).
     */
    private void toolsWordView(final Dialog sheet, LinearLayout body) {
        final int ink = tone(PANEL_INK);

        // The row runs left to right, so the reference order (search, night mode, eye, rotation from right to left) is added in reverse.
        // Rotation and night mode are the app's own: they change the screen, not the file, so they work on a Word file
        // the same way they work on a workbook. They were built disabled here, which made both unreachable in Word.
        toolTiles(body,
                toolTile(sheet, ToolsPanel.Control.VIEW_ROTATE, R.drawable.tb_rotate, "تدوير الشاشة",
                        () -> { sheet.dismiss(); toggleRotate(); }, false),
                toolTile(sheet, ToolsPanel.Control.WORD_VIEW_EYE, R.drawable.tb_eye, "حماية العين", null, true),
                // Night mode is the app's own screen setting, like rotation: it works on a Word file the same way.
                toolTile(sheet, ToolsPanel.Control.VIEW_DARK_MODE, R.drawable.tb_moon, "وضع الليل",
                        () -> { sheet.dismiss(); toggleDark(); }, false),
                // Search works in a Word file: the same panel the menu opens, which steps the matches in the text and
                // marks them on the page. It was built disabled, so the button did nothing at all.
                toolTile(sheet, ToolsPanel.Control.VIEW_SEARCH, R.drawable.tb_search, "بحث واستبدال",
                        () -> { sheet.dismiss(); toggleSearch(); }, false));

        // Reading progress: the label, the page in its box (the page now shown of all the pages), then the slider. A drag
        // turns the pages to the page under the thumb.
        toolHeading(body, "تقدم القراءة");
        LinearLayout progress = toolCard(body);
        LinearLayout pr = toolRow(progress);
        pr.addView(toolLabel("الصفحات"), new LinearLayout.LayoutParams(LinearLayout.LayoutParams.WRAP_CONTENT, LinearLayout.LayoutParams.MATCH_PARENT));
        final TextView page = new TextView(this);
        page.setTextSize(TypedValue.COMPLEX_UNIT_SP, 13);
        page.setTextColor(tone(PANEL_INK));
        page.setGravity(Gravity.CENTER);
        page.setBackgroundColor(tone(0xFFE6E6E6));
        pr.addView(page, new LinearLayout.LayoutParams(dp(52), dp(34)));
        final android.widget.SeekBar slider = new android.widget.SeekBar(this);
        slider.setProgressTintList(android.content.res.ColorStateList.valueOf(WORD_BLUE));
        slider.setProgressBackgroundTintList(android.content.res.ColorStateList.valueOf(tone(0xFFE6E6E6)));
        slider.setThumbTintList(android.content.res.ColorStateList.valueOf(WORD_BLUE));
        slider.setOnSeekBarChangeListener(new android.widget.SeekBar.OnSeekBarChangeListener() {
            @Override
            public void onProgressChanged(android.widget.SeekBar s, int value, boolean fromUser) {
                if (!fromUser) return;
                int p = value + 1;
                page.setText(p + "/" + wordPageTotal);
                wordScrollToPage(p);
            }

            @Override
            public void onStartTrackingTouch(android.widget.SeekBar s) {
                wordPageSliding = true;
            }

            @Override
            public void onStopTrackingTouch(android.widget.SeekBar s) {
                wordPageSliding = false;
            }
        });
        wordPageBox = page;
        wordPageSlider = slider;
        toolAdd(pr, slider);
        updateWordProgress();

        // Page background: the "..." more button, then peach, light blue, grey, black, and no colour. The colour in use is ringed.
        toolHeading(body, "خلفية الصفحة");
        LinearLayout bg = toolCard(body);
        LinearLayout br = toolRow(bg);
        toolAdd(br, toolIcon(sheet, ToolsPanel.Control.WORD_BG_MORE, R.drawable.tb_dots, ink, null, "ألوان خلفية أخرى"));
        ImageView peach = toolDot(sheet, ToolsPanel.Control.WORD_BG_PEACH, WordPaper.PEACH, "خلفية برتقالية فاتحة");
        ringWordPick(peach, paperIs(WordPaper.PEACH));
        toolAdd(br, peach);
        ImageView blue = toolDot(sheet, ToolsPanel.Control.WORD_BG_BLUE, WordPaper.BLUE, "خلفية زرقاء فاتحة");
        ringWordPick(blue, paperIs(WordPaper.BLUE));
        toolAdd(br, blue);
        ImageView grey = toolDot(sheet, ToolsPanel.Control.WORD_BG_GREY, WordPaper.GREY, "خلفية رمادية");
        ringWordPick(grey, paperIs(WordPaper.GREY));
        toolAdd(br, grey);
        ImageView black = toolDot(sheet, ToolsPanel.Control.WORD_BG_BLACK, WordPaper.BLACK, "خلفية سوداء");
        ringWordPick(black, paperIs(WordPaper.BLACK));
        toolAdd(br, black);
        ImageView noColour = toolIcon(sheet, ToolsPanel.Control.WORD_BG_NONE, R.drawable.tb_circle_off, WORD_BLUE, null, "بدون لون");
        ringWordPick(noColour, wordPaper == null);
        toolAdd(br, noColour);

        // Reading settings: the page turn with the volume buttons, a switch that is greyed for now.
        toolHeading(body, "إعدادات القراءة");
        LinearLayout settings = toolCard(body);
        toolListRowLook(sheet, settings, ToolsPanel.Control.WORD_PAGE_TURN, "تقليب الصفحات بأزرار مستوى الصوت", null,
                R.drawable.tb_page_turn, null, KIND_SWITCH, false, true);

        // Document navigation: the table of contents and the bookmarks, each a row with a chevron; the thumbnails are greyed for now.
        toolHeading(body, "توجيه المستند");
        LinearLayout nav = toolCard(body);
        toolListRowLook(sheet, nav, ToolsPanel.Control.WORD_OUTLINE, "الفهرس", null, R.drawable.tb_outline, null, KIND_CHEVRON, false, true);
        toolListRowLook(sheet, nav, ToolsPanel.Control.WORD_BOOKMARK, "الإشارة المرجعية", null, R.drawable.tb_bookmark, null, KIND_CHEVRON, false, true);
        toolListRowLook(sheet, nav, ToolsPanel.Control.WORD_THUMBNAILS, "صور مصغرة", null, R.drawable.tb_photo, null, KIND_CHEVRON, false, true);
    }

    /**
     * The Word fallback for the tabs that have no Word design: the review tab, shown greyed because the Word copy has no review
     * tools yet. The changes go to a copy only, so the sheet controls are shown greyed out with the reason when tapped; only
     * Close and the tabs work (see ToolsPanel.supportedFor).
     */
    private void toolsWord(final Dialog sheet, LinearLayout body) {
        ToolsPanel.Control[] ctl = new ToolsPanel.Control[]{ToolsPanel.Control.SORT_ASC, ToolsPanel.Control.SORT_DESC,
                ToolsPanel.Control.TABLE_FILTER, ToolsPanel.Control.DUPLICATES, ToolsPanel.Control.AUTO_SUM,
                ToolsPanel.Control.EXPORT_PDF};
        String[] labels = new String[]{"فرز تصاعدي", "فرز تنازلي", "تصفية", "التكرارات", "المجموع التلقائي", "تصدير PDF"};
        LinearLayout card = toolCard(body);
        for (int i = 0; i < ctl.length; i += 3) {
            LinearLayout row = toolRow(card);
            for (int j = i; j < Math.min(i + 3, ctl.length); j++) {
                toolAdd(row, toolText(sheet, ctl[j], labels[j], wordAct(ctl[j])));
            }
        }
    }

    /** Rings a dot or icon in the Word blue: the page colour in use. Nothing when it is not in use. */
    private void ringWordPick(View v, boolean on) {
        if (!on) {
            v.setBackground(null);
            return;
        }
        v.setBackground(new ColourSwatch(WORD_BLUE, dp(34), dp(2)));
    }

    /** True when the picked page colour is this one. */
    private boolean paperIs(int colour) {
        return wordPaper != null && wordPaper == colour;
    }

    /**
     * Picks the page colour of the Word view, or null for the file's own colour. The pick is kept for the next file, and
     * the file is drawn again at the same place.
     */
    private void setWordPaper(Integer colour) {
        wordPaper = colour;
        android.content.SharedPreferences.Editor e = getSharedPreferences(WORD_PREFS, MODE_PRIVATE).edit();
        if (colour == null) e.remove(WORD_PAPER_KEY);
        else e.putInt(WORD_PAPER_KEY, colour);
        e.apply();
        if (!wordNow()) return;
        final int y = wordScroll.pageScrollY();
        String name = displayName(openedUri);
        if (edit != null) renderWordEdit(name);
        else buildWordText(docx, name);
        wordScroll.post(() -> wordScroll.scrollTo(0, y));
    }

    /** The text colour of the Word view: the usual ink, or light or dark text on a picked page colour. */
    private int wordInk() {
        Integer page = wordPaper != null ? wordPaper : docx != null ? wordColour(docx.page.background) : null;
        return page == null ? tone(INK_TEXT) : WordPaper.textOn(page);
    }

    /** The y position of a view inside the Word view, in px. */
    private int wordTopOf(View v) {
        int y = 0;
        View cur = v;
        while (cur != null && cur != wordText) {
            y += cur.getTop();
            cur = cur.getParent() instanceof View ? (View) cur.getParent() : null;
        }
        return y;
    }

    /** Takes the page-placed shapes off the page layer; the next build adds them again. */
    private void clearPageShapes() {
        if (wordLayer != null) {
            for (WordPageItems.PageShape ps : wordPageShapes) wordLayer.removeView(ps.view);
        }
        wordPageShapes.clear();
        wordLayerOrder = null;
    }

    /**
     * Hands the page layer the paper of a page. The layer draws the paper of every page itself, from the box each sheet
     * has when it draws, so a page that is built later than the others still gets its frame, and a page that is rebuilt
     * at another size never keeps a paper of the size it had.
     */
    /** The column the new pages are built in while the old ones are still on screen. */
    private LinearLayout wordBuild;

    private void updateWordPaper() {
        if (wordLayer == null || wordText == null) return;
        // One paper per page, from the page of the section that page belongs to: a section that gives no page border
        // draws none, and the pages before it keep their own.
        Drawable[] papers = new Drawable[wordSheetSegs.size()];
        for (int i = 0; i < papers.length; i++) papers[i] = wordPaperDrawable(wordSectionPage(wordSheetSegs.get(i)));
        wordLayer.setPapers(wordText, papers);
    }

    /**
     * Stacks the page layer the way the file does: the paper, then the shapes the file puts behind the text, then the
     * text, then the rest of the shapes, each group in the file's own order (its relativeHeight, lowest first).
     */
    private void stackWordLayer() {
        if (wordLayer == null) return;
        List<WordPageItems.PageShape> behind = new ArrayList<>(), front = new ArrayList<>();
        for (WordPageItems.PageShape ps : wordPageShapes) {
            if (ps.place != null && ps.place.behind) behind.add(ps); else front.add(ps);
        }
        behind.sort((a, b) -> Integer.compare(a.place.zOrder, b.place.zOrder));
        front.sort((a, b) -> Integer.compare(a.place.zOrder, b.place.zOrder));
        // The column's own width is part of the stack: a width that arrives after the first stack has to put the column
        // back at its real size, or the pages stay at the width of the frame that ran before it.
        int columnWidth = wordPageWidthPx > 0
                ? WordPageWidth.textWidthPx(wordPageWidthPx, wordZoomPinch)
                        + wordText.getPaddingLeft() + wordText.getPaddingRight()
                : ViewGroup.LayoutParams.MATCH_PARENT;
        StringBuilder sig = new StringBuilder().append('w').append(columnWidth);
        for (WordPageItems.PageShape ps : behind) sig.append('b').append(System.identityHashCode(ps.view));
        for (WordPageItems.PageShape ps : front) sig.append('f').append(System.identityHashCode(ps.view));
        if (sig.toString().equals(wordLayerOrder)) return;
        wordLayerOrder = sig.toString();
        wordLayer.removeAllViews();
        for (WordPageItems.PageShape ps : behind) wordLayer.addView(ps.view);
        wordLayer.addView(wordText, new FrameLayout.LayoutParams(columnWidth, ViewGroup.LayoutParams.WRAP_CONTENT));
        for (WordPageItems.PageShape ps : front) wordLayer.addView(ps.view);
    }

    /** The page a block's own section gives it: its size and its margins. The last section when the file is unclear. */
    private DocxReader.Page wordPageOf(int block) {
        DocxReader.Page fallback = wordSheetPage == null ? DocxReader.Page.standard() : wordSheetPage;
        if (docx == null || block < 0 || block >= docx.blocks.size()) return fallback;
        List<DocxReader.Page> pages = docx.sectionPages;
        if (pages == null || pages.isEmpty()) return fallback;
        int sect = docx.blocks.get(block).section;
        return sect >= 0 && sect < pages.size() ? pages.get(sect) : fallback;
    }

    /**
     * Puts the shapes the file places by the page where they belong: at their offset from the page edge or from the
     * top margin, on the page their paragraph falls on, drawn over the text.
     */
    private void placePageShapes() {
        if (wordLayer == null) return;
        // The paper of every page is part of the frame, not of the shapes: a file that places no shape still shows its
        // pages as pages.
        updateWordPaper();
        stackWordLayer();
        if (wordPageShapes.isEmpty()) return;
        if (wordSheets.isEmpty() || wordPages == null) return;
        float density = getResources().getDisplayMetrics().density;
        float zoom = wordZoom > 0 ? wordZoom : 1f;
        for (WordPageItems.PageShape ps : wordPageShapes) {
            // A drawing of a header or a footer names its page: it is the same frame on every page and belongs to no
            // paragraph of the text.
            int page = ps.page > 0 ? ps.page
                    : ps.block >= 0 && ps.block < wordPages.length ? wordPages[ps.block] : 1;
            page = Math.max(1, Math.min(wordSheets.size(), page));
            View sheet = wordSheets.get(page - 1);
            // Not measured yet: the next layout pass places it, since every pass asks for the place again. Skipping it
            // here is a delay of one frame, never a permanent corner.
            if (sheet.getWidth() <= 0) continue;
            // The page this shape sits on is laid out with the page its own section gives it, not with the last
            // section of the file: a file that changes its margins part way through centres each object in the text
            // area of the page it is on, as the desktop does.
            DocxReader.Page pg = wordPageOf(ps.block);
            int[] pad = wordPad(pg);
            // The page as it is drawn here: its margins and its text column, in the file's own points.
            float leftPt = pad[0] / zoom, topPt = pad[1] / zoom, rightPt = pad[2] / zoom, bottomPt = pad[3] / zoom;
            float pageW = leftPt + wordContentDp(pg) / zoom + rightPt;
            // The page's height in the file's points: the sheet is drawn at that height, so a centred or
            // bottom-aligned object lands in the middle of the page, or on its foot, as the desktop puts it.
            float pageH = pg.heightTw / 20f;
            int sheetTop = wordTopOf(sheet);
            int sheetLeft = sheet.getLeft();
            // The top and the height of the paragraph that holds the anchor, in the file's points from the page edge.
            float paraTop = 0f, paraH = 0f;
            if (ps.block >= 0 && wordTops != null && ps.block < wordTops.length && wordTops[ps.block] >= 0) {
                paraTop = (wordTops[ps.block] - sheetTop) / (density * zoom);
                if (wordBottoms != null && ps.block < wordBottoms.length && wordBottoms[ps.block] >= wordTops[ps.block]) {
                    paraH = (wordBottoms[ps.block] - wordTops[ps.block]) / (density * zoom);
                }
            }
            float[] at = ShapePlace.place(ps.place, pageW, pageH, leftPt, topPt, rightPt, bottomPt, paraTop, paraH);
            int x = sheetLeft + Math.round(at[0] * density * zoom);
            int y = sheetTop + Math.round(at[1] * density * zoom);
            x = Math.max(sheetLeft, Math.min(sheetLeft + sheet.getWidth() - ps.w, x));
            y = Math.max(sheetTop, y);
            FrameLayout.LayoutParams lp = (FrameLayout.LayoutParams) ps.view.getLayoutParams();
            if (lp == null) lp = new FrameLayout.LayoutParams(ps.w, ps.h);
            lp.gravity = Gravity.TOP | Gravity.LEFT;
            if (lp.leftMargin == x && lp.topMargin == y && lp.width == ps.w && lp.height == ps.h) continue;
            lp.leftMargin = x;
            lp.topMargin = y;
            lp.width = ps.w;
            lp.height = ps.h;
            if (ps.view.getParent() == wordLayer) ps.view.setLayoutParams(lp);
        }
    }

    /**
     * Measures the Word view after each layout: where every block sits and the page it falls on. The page count follows
     * the content, the font size and the page size, and no layout changes here.
     */
    /**
     * Records one piece of page work by name. Called from every place that can ask for a layout or write a text, so a
     * layout that asks for the next layout names itself: the counts are logged once a second, and a request made from
     * inside a layout pass is logged the moment it happens.
     */
    private void measureWordPages() {
        try {
            measureWordPagesInner();
        } catch (Throwable t) {
            android.util.Log.e("yOfficeWord", "page measuring failed, the page stays at the fit", t);
            wordZoomFallback();
        }
    }

    /**
     * Rebuilds the page once at the zoom its own area's width gives it, when the area has been measured and that zoom
     * differs from the one the blocks were built at. True when it rebuilt, so the caller stops: the rebuild asks for
     * its own layout, and the pass that follows runs on the settled page.
     */
    private boolean settleWordZoom() {
        if (wordZoomSettled || wordZoomBroken) return false;
        if (wordScroll == null || wordScroll.getWidth() <= 0) return false;
        if (wordZoomPinch != 1f) {
            wordZoomSettled = true;
            return false;
        }
        wordZoomSettled = true;
        DocxReader.Page page = wordSheetPage == null ? DocxReader.Page.standard() : wordSheetPage;
        float settled = wordZoomFor(page);
        if (!(settled > 0f) || Math.abs(settled - wordZoom) <= 0.004f) return false;
        wordZoom = settled;
        String shown = displayName(openedUri);
        try {
            if (edit != null) {
                renderWordEditInner(shown);
            } else if (docx != null) {
                buildWordText(docx, shown);
            } else {
                return false;
            }
        } catch (Throwable t) {
            android.util.Log.e("yOfficeWord", "rebuilding at the settled zoom failed", t);
            return false;
        }
        return true;
    }

    /** Where every block sits and the page it falls on. A fault is caught by measureWordPages. */
    private void measureWordPagesInner() {
        wordPagPasses++;
        if (!wordNow() || wordViews == null) return;
        if (settleWordZoom()) return;
        try {
            if (wordPageWidthPx <= 0 && !wordZoomBroken) sizeWordPageWidth();
            // Only a page that has not been given its size yet. A settle on every layout pass would ask for the layout
            // that asked for the settle, and the page would never get a frame.
            if (wordScroll != null && (wordScroll.getDocumentWidth() <= 0 || wordScroll.getDocumentHeight() <= 0
                    || (wordPageWidthPx > 0 && wordScroll.getDocumentWidth() != wordPageWidthPx))) {
                applyWordZoom();
            }
        } catch (Throwable t) {
            android.util.Log.e("yOfficeWord", "page sizing failed, the page stays at the fit", t);
            wordZoomFallback();
        }
        // A page drawing is placed from the sheet it sits on, and a sheet built or rebuilt on the last pass has no width
        // until this layout. The heights guard below returns before the placement at the end of the pass, so a drawing
        // on a rebuilt page would keep the place it was created with, 0,0 in the page layer's corner, and stay there.
        // Every pass asks again instead: a drawing whose place has not moved is left alone, so this costs one loop over
        // the file's page drawings and never a frame's work on a page that did not change.
        if (wordPages != null && !wordSheets.isEmpty() && !wordPageShapes.isEmpty()) placePageShapes();
        int n = wordViews.size();
        double density = getResources().getDisplayMetrics().density;
        double[] heights = new double[n];
        int[] tops = new int[n];
        int[] bottoms = new int[n];
        for (int i = 0; i < n; i++) {
            Double frozen = wordSplitHeights.get(i);
            if (frozen != null) {
                // A split paragraph keeps the height it was split with, so the pages do not move under the reader.
                heights[i] = frozen;
                List<View> parts = wordPartViews.get(i);
                if (parts == null || parts.isEmpty()) {
                    tops[i] = -1;
                    bottoms[i] = -1;
                } else {
                    View last = parts.get(parts.size() - 1);
                    tops[i] = wordTopOf(parts.get(0));
                    bottoms[i] = wordTopOf(last) + last.getHeight();
                }
                continue;
            }
            View v = wordViews.get(i);
            if (v == null) {
                tops[i] = -1;
                bottoms[i] = -1;
                continue;
            }
            // The height of a block is its own, measured at the page's text width and free of the space left in the
            // sheet it happens to sit in. Measured from where it was laid out instead, a block near the end of the
            // column came out shorter than it is, the pass produced a different document height, and the next pass
            // squeezed it differently: a page was added every pass and every pass was slower than the last.
            int blockWidthPx = Math.round((float) (wordContentDp(wordSectionPage(i)) * density));
            if (blockWidthPx > 0) {
                v.measure(View.MeasureSpec.makeMeasureSpec(blockWidthPx, View.MeasureSpec.EXACTLY),
                        View.MeasureSpec.makeMeasureSpec(0, View.MeasureSpec.UNSPECIFIED));
            }
            int blockPx = v.getMeasuredHeight() > 0 ? v.getMeasuredHeight() : v.getHeight();
            if (blockPx <= 0) {
                tops[i] = -1;
                bottoms[i] = -1;
                continue;
            }
            int top = wordTopOf(v);
            if (System.getProperty("eq.probe") != null && v instanceof ViewGroup) {
                View inner = ((ViewGroup) v).getChildAt(0);
                if (inner instanceof ReadText) {
                    CharSequence cs = ((ReadText) inner).getText();
                    if (cs instanceof android.text.Spanned
                            && ((android.text.Spanned) cs).getSpans(0, cs.length(), MathSpan.class).length > 0) {
                        android.text.Layout lay = ((ReadText) inner).getLayout();
                        System.out.println("EQPROBE | block " + i + " | wrapper " + blockPx + " | inner "
                                + inner.getMeasuredHeight() + " | layout " + (lay == null ? -1 : lay.getHeight())
                                + " | top " + top + " | clipChildren " + ((ViewGroup) v).getClipChildren()
                                + " | innerTop " + inner.getTop()
                                + (lay == null ? "" : " | lineTop " + lay.getLineTop(0) + " | lineAsc " + lay.getLineAscent(0)
                                   + " | lineBase " + lay.getLineBaseline(0) + " | lineBottom " + lay.getLineBottom(0)));
                    }
                }
            }
            tops[i] = top;
            bottoms[i] = top + blockPx;
            heights[i] = blockPx / density;
        }
        boolean[] breaks = wordBreaks != null && wordBreaks.length == n ? wordBreaks : new boolean[n];
        boolean[] marks = wordEmptyMarks != null && wordEmptyMarks.length == n ? wordEmptyMarks : null;
        int[] markBreaks = wordMarkBreaks != null && wordMarkBreaks.length == n ? wordMarkBreaks : null;
        boolean[] present = new boolean[n];
        for (int i = 0; i < n; i++) present[i] = tops[i] >= 0;
        if (System.getProperty("word.pagprobe") != null) {
            int absent = 0;
            double sumH = 0;
            for (int i = 0; i < n; i++) { if (!present[i]) absent++; sumH += heights[i]; }
            System.out.println("PAGPASS | n " + n + " | absent " + absent + " | sumH " + Math.round(sumH)
                    + " | limit " + Math.round(wordSectionTextDp(0)) + " | widthDp "
                    + Math.round(wordContentDp(wordSectionPage(0))) + " | zoom " + wordZoom
                    + " | pass " + wordPagPasses + " | sheets " + wordSheets.size());
        }
        // The pass is pure arithmetic over the measured heights (WordPaginate), so the same file at the same width
        // always gives the same pages: paginating twice cannot add a page.
        // This runs from the layout listener, so it runs on every global layout: a scroll, a visibility change, a bar
        // appearing. The same block heights in the same column give the same pages, so the pass stops here instead of
        // regrouping every sheet again, which is what turned one layout into a cascade of them.
        if (wordPageTotal > 0 && lastWordTextDp == wordTextDp && java.util.Arrays.equals(lastWordHeights, heights)) {
            // The pages are already the ones this pass would make, so only the reading place is left to put back.
            applyWordKeepScroll();
            return;
        }
        // A gesture owns the scroll while it lasts. Re-paginating under a finger changes the document's height and the
        // page offsets, and that is what made the origin jump between gestures and the same offset report two pages:
        // the rebuild is deferred to the next layout pass after the finger and the fling are done.
        if (wordScroll != null && wordScroll.isGestureActive()) {
            return;
        }
        lastWordHeights = heights.clone();
        lastWordTextDp = wordTextDp;
        // Each section paginates on its own page height, and a section break of a page kind starts the next section on
        // a new page: a file that mixes a portrait and a landscape section has pages of both sizes, and the landscape
        // section's pages are its own height, not the height of the page the reader happened to start from. A
        // continuous break carries on in the same run, unless the page size itself changes there.
        double[] noteReserve = wordNoteReserve(n);
        int[] pages = new int[n + 1];
        List<List<int[]>> filled = new ArrayList<>();
        int pageBase = 0;
        double docHeightDp = 0;
        int start = 0;
        while (start < n) {
            final int chunkStart = start;
            int sect = wordSectionOf(start);
            int end = start + 1;
            while (end < n) {
                int next = wordSectionOf(end);
                if (next != sect) {
                    // A section's own w:type says how it starts, and it is written on the sectPr that ends that
                    // section: so the kind of section `next` is read from the last block that belongs to it. A
                    // continuous section carries on in the same run; a next-page one starts a page of its own, and a
                    // section whose page size differs starts one whatever its type says.
                    int lastOfNext = end;
                    while (lastOfNext + 1 < n && wordSectionOf(lastOfNext + 1) == next) lastOfNext++;
                    DocxReader.Block endB = docx != null && lastOfNext < docx.blocks.size()
                            ? docx.blocks.get(lastOfNext) : null;
                    boolean newPage = endB != null && endB.sectionBreakAfter;
                    boolean newSize = Math.abs(wordSectionTextDp(next) - wordSectionTextDp(sect)) > 0.5;
                    if (newPage || newSize) break;
                }
                end++;
            }
            final int len = end - start;
            final double limit = wordSectionTextDp(sect);
            wordChunkTextDp = limit;
            WordPaginate.Result part = WordPaginate.paginate(
                    java.util.Arrays.copyOfRange(heights, start, end),
                    java.util.Arrays.copyOfRange(breaks, start, end),
                    java.util.Arrays.copyOfRange(present, start, end),
                    marks == null ? null : java.util.Arrays.copyOfRange(marks, start, end),
                    markBreaks == null ? null : java.util.Arrays.copyOfRange(markBreaks, start, end),
                    noteReserve == null ? null : java.util.Arrays.copyOfRange(noteReserve, start, end),
                    limit,
                    new WordPaginate.Splitter() {
                        @Override
                        public List<int[]> parts(int block, double topDp, double heightDp) {
                            return wordSplitParts(block + chunkStart, topDp, heightDp);
                        }

                        @Override
                        public void split(int block, double heightDp) {
                            wordSplitHeights.put(block + chunkStart, heightDp);
                        }
                    });
            // A page that holds nothing but the empty paragraph carrying the section break is not a page: the break
            // closes the page the content was on, and the next section opens the following one. Left in, that mark
            // draws a blank stub page between the last page of a section and the first page of the next.
            int chunkPages = part.pages[len];
            int segCount = part.segs.size();
            boolean dropped = false;
            if (end < n && chunkPages > 1 && segCount == chunkPages) {
                List<int[]> lastPage = part.segs.get(segCount - 1);
                boolean onlyMarks = !lastPage.isEmpty();
                for (int q = 0; onlyMarks && q < lastPage.size(); q++) {
                    int[] sg = lastPage.get(q);
                    int blk = sg[0] + start;
                    boolean mark = marks != null && blk >= 0 && blk < marks.length && marks[blk];
                    if (!mark || sg[1] != 0 || sg[2] != Integer.MAX_VALUE) onlyMarks = false;
                }
                if (onlyMarks) {
                    dropped = true;
                    chunkPages--;
                    segCount--;
                }
            }
            for (int i = 0; i < len; i++) {
                int pg = part.pages[i];
                if (dropped && pg == part.pages[len]) pg = chunkPages;
                pages[start + i] = pg + pageBase;
            }
            for (int k = 0; k < segCount; k++) {
                List<int[]> pageSegs = part.segs.get(k);
                List<int[]> shifted = new ArrayList<>();
                for (int q = 0; q < pageSegs.size(); q++) {
                    // A segment is [block, from, to]: only the block number moves with the chunk.
                    int[] seg = pageSegs.get(q).clone();
                    seg[0] = seg[0] + start;
                    shifted.add(seg);
                }
                filled.add(shifted);
            }
            pageBase += chunkPages;
            docHeightDp += chunkPages * limit;
            start = end;
        }
        wordChunkTextDp = wordTextDp;
        pages[n] = pageBase;
        if (!sameSegs(filled, wordSheetSegs)) {
                        regroupWordSheets(filled);
        }
        wordTops = tops;
        wordBottoms = bottoms;
        wordPages = pages;
        wordPageTotal = pages[n];
        // The pages are known now, so the scroll can be told how tall the document really is. Without this the range
        // stays at the height of the few sheets laid out so far until the next zoom settle.
        if (wordScroll != null) {
            // The document is as tall as the pages it has, each at its own section's height: a landscape page is
            // shorter than a portrait one, and counting every page at one height left the scroll range wrong.
            // The room the floating bar needs is part of the range, not only of the column's padding: the range is
            // what the reader can scroll, and a range that stops at the last page's edge leaves everything below that
            // edge under the pill with no way to bring it up. Counted here as well, the last page can always be
            // scrolled clear of the bar.
            int barRoom = floating == null ? 0 : floating.getHeight() + dp(20);
            int fullH = WordLayout.pageBoxPx(docHeightDp, 1f, (float) density) + dp(24) + barRoom;
            int laidOut = wordText != null && wordText.getHeight() > 0 ? wordText.getHeight() + dp(24) + barRoom : 0;
            // And from the pages themselves, so the range holds the last page's bottom edge, the bar's room and a
            // margin even on the pass that runs before the column is laid out: a range measured only from a view that
            // has no height yet stops short, and the end of the document cannot be scrolled clear of the bar.
            int pagesPx = 0;
            for (int i = 0; i < wordSheets.size(); i++) {
                DocxReader.Page sp = wordSectionPage(wordSheetSegs.get(i));
                pagesPx += WordLayout.pageBoxPx(sp.heightTw / 20.0, wordZoom, (float) density)
                        + dp(WordPageFrame.GAP_DP);
            }
            int needed = dp(WordPageFrame.TOP_DP) + pagesPx + barRoom + dp(24);
            wordScroll.setDocumentSize(wordScroll.getDocumentWidth(),
                    Math.max(needed, Math.max(fullH, laidOut)));
        }
                placePageShapes();
                updateWordProgress();
        // The reading place an edit asked for is applied here, once the pages have their heights: a scroll asked for
        // before this pass is clamped to the height the view still carries from the old pages, which is what sent the
        // reader back to page one.
        applyWordKeepScroll();
    }

    /**
     * Puts the reading place back where an edit left it. The scroll only takes once the pages have their height, so it
     * is tried on every measuring pass until it lands; a scroll asked for too early is clamped to the old height and
     * that is what threw the reader back to page one.
     */
    private void applyWordKeepScroll() {
        if (wordKeepScrollY < 0 || wordScroll == null) return;
        wordScroll.scrollTo(0, wordKeepScrollY);
        if (wordScroll.pageScrollY() == wordKeepScrollY) wordKeepScrollY = -1;
    }

    /** The footnote separator's own line, and the gap under it: Word's short rule and the space before the words. */
    /** Page-layer keys for the header and the footer of a page, next to the footnote band's 200..240. */
    private static final int HEADFOOT_KEY = 230;

    private static final float NOTE_SEPARATOR_PT = 0.75f;
    private static final float NOTE_GAP_PT = 7.5f;
    /** The separator's width: Word's own two inches. */
    private static final float NOTE_SEPARATOR_W_PT = 144f;

    /**
     * The height each block's notes need at the foot of the page it lands on, in dp: the separator, the gap under it,
     * and the note texts at their own size in the page's text width. Zero for a block that refers to no note. The
     * paginator takes this room off the page before it breaks the text, so the last line of the body cannot land on
     * the footnote.
     */
    private double[] wordNoteReserve(int n) {
        double[] out = new double[n];
        if (docx == null || docx.footnotes.isEmpty()) return out;
        for (int i = 0; i < n && i < docx.blocks.size(); i++) {
            List<String> labels = docx.blocks.get(i).noteLabels;
            if (labels == null || labels.isEmpty()) continue;
            double sum = 0;
            boolean first = true;
            for (String label : labels) {
                if (label.startsWith("e")) continue;
                sum += wordNoteHeightDp(label, first);
                first = false;
            }
            out[i] = sum;
        }
        return out;
    }

    /** One note's height in dp at the current zoom: its text at its own size, wrapped in the page's text width. */
    private float wordNoteHeightDp(String label, boolean withSeparator) {
        TextView v = wordNoteView(label);
        float sep = withSeparator ? (NOTE_SEPARATOR_PT + NOTE_GAP_PT) : 0f;
        if (v == null) return sep;
        return sep + v.getMeasuredHeight() / (getResources().getDisplayMetrics().density);
    }

    /** A note's text as the view draws it: its own size, the page's text width, its label in front of it. */
    private TextView wordNoteView(String label) {
        // One builder, shared with the harness: the view the harness measures is the view the phone draws.
        float density = getResources().getDisplayMetrics().density;
        float zoom = wordZoom > 0 ? wordZoom : 1f;
        return WordNoteViews.build(this, docx, label, zoom, density, wordContentDp(wordSheetPage), wordInk(),
                wordNoteFirstTw(label));
    }

    /**
     * A note's own first-line indent in twips, as the file writes it: Word draws the note and the rule above it that
     * far in from the start edge of the text column. Zero when the note gives none.
     */
    private int wordNoteFirstTw(String label) {
        if (docx == null || label == null || docx.footnoteFirsts == null) return 0;
        int index;
        try {
            index = Integer.parseInt(label) - 1;
        } catch (NumberFormatException ex) {
            return 0;
        }
        return index >= 0 && index < docx.footnoteFirsts.size() ? docx.footnoteFirsts.get(index) : 0;
    }

    /**
     * The foot of one page: the file's separator rule, then the notes that page's text refers to, at the foot of the
     * page's own text area. The room is already reserved by the paginator, so the body stops above it.
     */
    private void addWordFootnotes(int pageNo, List<int[]> segs) {
        if (docx == null || wordLayer == null || pageNo <= 0 || segs == null) return;
        List<String> labels = new ArrayList<>();
        for (int[] seg : segs) {
            if (seg == null || seg.length == 0 || seg[0] < 0 || seg[0] >= docx.blocks.size()) continue;
            List<String> on = docx.blocks.get(seg[0]).noteLabels;
            if (on == null) continue;
            for (String label : on) if (!label.startsWith("e") && !labels.contains(label)) labels.add(label);
        }
        // A rebuilt sheet draws its foot again: the notes of this page go first.
        for (int k = 200; k < 240; k++) {
            final int key = k;
            WordPageItems.PageShape.dropEdge(wordPageShapes, pageNo, key, old -> {
                if (wordLayer != null && old != null && old.getParent() == wordLayer) wordLayer.removeView(old);
            });
        }
        if (labels.isEmpty()) return;
        DocxReader.Page pg = wordSheetPage == null ? DocxReader.Page.standard() : wordSheetPage;
        float pageW = pg.widthTw / 20f, pageH = pg.heightTw / 20f;
        float leftPt = pg.leftTw / 20f, rightPt = pg.rightTw / 20f, bottomPt = pg.bottomTw / 20f;
        float density = getResources().getDisplayMetrics().density;
        float zoom = wordZoom > 0 ? wordZoom : 1f;
        List<TextView> views = new ArrayList<>();
        float areaPt = NOTE_SEPARATOR_PT + NOTE_GAP_PT;
        for (String label : labels) {
            TextView v = wordNoteView(label);
            if (v == null) continue;
            views.add(v);
            areaPt += v.getMeasuredHeight() / (density * zoom);
        }
        if (views.isEmpty()) return;
        float areaTop = pageH - bottomPt - areaPt;
        // The notes on this page open where the file's first-line indent puts them, and Word draws the rule to the
        // same edge: the separator ends where the note's own first line ends, not on the column's edge.
        float firstPt = 0;
        for (String label : labels) {
            int tw = wordNoteFirstTw(label);
            if (tw > 0) {
                firstPt = tw / 20f;
                break;
            }
        }
        // The separator: a short rule the width Word gives it, at the page's right margin less the note's indent.
        View rule = new View(this);
        android.graphics.drawable.GradientDrawable bar = new android.graphics.drawable.GradientDrawable();
        bar.setColor(wordInk());
        rule.setBackground(bar);
        float ruleH = NOTE_SEPARATOR_PT;
        float ruleW = Math.min(NOTE_SEPARATOR_W_PT, pageW - leftPt - rightPt);
        addWordNoteShape(rule, pageNo, 200, pageW - rightPt - ruleW - firstPt, areaTop, ruleW, ruleH);
        float y = areaTop + NOTE_SEPARATOR_PT + NOTE_GAP_PT;
        int key = 201;
        for (TextView v : views) {
            float wPt = v.getMeasuredWidth() / (density * zoom);
            float hPt = v.getMeasuredHeight() / (density * zoom);
            addWordNoteShape(v, pageNo, key++, leftPt, y, wPt, hPt);
            y += hPt;
        }
    }

    /**
     * The header and the footer of one page, drawn in the page's margins from the file's own text. The reader parses
     * them and nothing drew them, so a page number or a header the file carries showed nowhere: the control wrote the
     * file and the page stayed as it was. They sit in the page layer, not in the sheet, so the pagination is untouched.
     */
    private void addWordHeadFoot(int pageNo, List<int[]> segs) {
        if (docx == null || wordLayer == null || pageNo <= 0) return;
        for (int k = HEADFOOT_KEY; k < HEADFOOT_KEY + 4; k++) {
            final int key = k;
            WordPageItems.PageShape.dropEdge(wordPageShapes, pageNo, key, old -> {
                if (wordLayer != null && old != null && old.getParent() == wordLayer) wordLayer.removeView(old);
            });
        }
        int section = segs == null ? 0 : wordSectionIndex(segs);
        boolean firstOfSection = pageNo <= 1
                || wordSheetSegs == null || pageNo - 2 >= wordSheetSegs.size()
                || wordSectionIndex(wordSheetSegs.get(pageNo - 2)) != section;
        boolean titlePage = docx.sectionTitlePage != null && section >= 0 && section < docx.sectionTitlePage.size()
                && Boolean.TRUE.equals(docx.sectionTitlePage.get(section));
        DocxReader.Edge head = wordEdge(firstOfSection && titlePage ? docx.sectionHeadersFirst : docx.sectionHeaders,
                section, docx.headerEdge);
        DocxReader.Edge foot = wordEdge(firstOfSection && titlePage ? docx.sectionFootersFirst : docx.sectionFooters,
                section, docx.footerEdge);
        DocxReader.Page pg = wordSectionPage(segs);
        float pageW = pg.widthTw / 20f, pageH = pg.heightTw / 20f;
        float leftPt = pg.leftTw / 20f, rightPt = pg.rightTw / 20f;
        float topPt = pg.topTw / 20f, bottomPt = pg.bottomTw / 20f;
        float columnPt = Math.max(1f, pageW - leftPt - rightPt);
        // The reader keeps the plain case twice: an Edge and, for a header that is only text, the text itself. Both are
        // read here, or a header the file carries would be drawn only when it also carried pictures or shapes.
        String headText = head != null && head.text != null && !head.text.isEmpty() ? head.text : docx.headerText;
        boolean headPage = (head != null && head.pageField) || docx.headerPage;
        String footText = foot != null && foot.text != null && !foot.text.isEmpty() ? foot.text : docx.footerText;
        boolean footPage = (foot != null && foot.pageField) || docx.footerPage;
        placeWordEdge(headText, headPage, head == null ? 0f : head.textSizePt,
                head == null ? null : head.textColour, head != null && head.textRight,
                pageNo, HEADFOOT_KEY, leftPt, Math.max(0f, topPt / 2f), columnPt, pageH);
        placeWordEdge(footText, footPage, foot == null ? 0f : foot.textSizePt,
                foot == null ? null : foot.textColour, foot != null && foot.textRight,
                pageNo, HEADFOOT_KEY + 1, leftPt, Math.max(0f, pageH - bottomPt / 2f), columnPt, pageH);
    }

    /** The edge a section carries, falling back to the file's own when the section list has none for it. */
    private static DocxReader.Edge wordEdge(List<DocxReader.Edge> edges, int section, DocxReader.Edge fallback) {
        if (edges == null || section < 0 || section >= edges.size()) return fallback;
        DocxReader.Edge edge = edges.get(section);
        return edge == null ? fallback : edge;
    }

    /** One header or footer view, centred in the margin band it belongs to. */
    private void placeWordEdge(String edgeText, boolean pageField, float edgeSizePt, String edgeColour, boolean edgeRight,
            int pageNo, int key, float xPt, float midPt, float columnPt, float pageH) {
        String text = edgeText == null ? "" : edgeText;
        if (pageField) text = text.isEmpty() ? String.valueOf(pageNo) : text + " " + pageNo;
        if (text.trim().isEmpty()) return;
        TextView v = new TextView(this);
        float density = getResources().getDisplayMetrics().density;
        float zoom = wordZoom > 0 ? wordZoom : 1f;
        float sizePt = edgeSizePt > 0 ? edgeSizePt : 10f;
        v.setTextSize(android.util.TypedValue.COMPLEX_UNIT_DIP, sizePt * zoom);
        Integer colour = edgeColour == null ? null : wordColour(edgeColour);
        v.setTextColor(colour == null ? tone(MUTED_TEXT) : colour);
        v.setText(text);
        v.setSingleLine(false);
        boolean rtl = false;
        for (DocxReader.Block b : docx.blocks) {
            if (b != null && b.text != null && !b.text.trim().isEmpty()) {
                rtl = WordDirection.direction(b.para, true) == WordDirection.RTL;
                break;
            }
        }
        v.setTextDirection(rtl ? View.TEXT_DIRECTION_RTL : View.TEXT_DIRECTION_LTR);
        v.setTextAlignment(View.TEXT_ALIGNMENT_GRAVITY);
        v.setGravity((edgeRight || rtl ? Gravity.RIGHT : Gravity.LEFT) | Gravity.CENTER_VERTICAL);
        v.setIncludeFontPadding(false);
        int widthPx = Math.max(1, Math.round(columnPt * zoom * density));
        v.measure(View.MeasureSpec.makeMeasureSpec(widthPx, View.MeasureSpec.EXACTLY),
                View.MeasureSpec.makeMeasureSpec(0, View.MeasureSpec.UNSPECIFIED));
        float hPt = v.getMeasuredHeight() / (density * zoom);
        float yPt = Math.max(0f, Math.min(pageH - hPt, midPt - hPt / 2f));
        addWordNoteShape(v, pageNo, key, xPt, yPt, columnPt, hPt);
    }

    /** One view at the foot of a page, placed from the page's own top left corner. */
    private void addWordNoteShape(View v, int pageNo, int key, float xPt, float yPt, float wPt, float hPt) {
        Placement place = new Placement();
        place.w = wPt;
        place.h = hPt;
        place.posX = xPt;
        place.posY = yPt;
        place.posFromPage = true;
        place.posYRef = 1;
        place.anchored = true;
        place.behind = false;
        place.zOrder = 0;
        v.measure(View.MeasureSpec.makeMeasureSpec(Math.max(1, Math.round(wPt * wordZoom
                * getResources().getDisplayMetrics().density)), View.MeasureSpec.EXACTLY),
                View.MeasureSpec.makeMeasureSpec(Math.max(1, Math.round(hPt * wordZoom
                        * getResources().getDisplayMetrics().density)), View.MeasureSpec.EXACTLY));
        v.layout(0, 0, v.getMeasuredWidth(), v.getMeasuredHeight());
        WordPageItems.PageShape ps = new WordPageItems.PageShape();
        ps.view = v;
        ps.place = place;
        ps.block = -1;
        ps.page = pageNo;
        ps.edge = true;
        ps.edgeKey = key;
        ps.w = v.getMeasuredWidth();
        ps.h = v.getMeasuredHeight();
        wordLayer.addView(v);
        wordPageShapes.add(ps);
    }

    /**
     * The parts of a paragraph that runs past its page, cut at its line ends as Word breaks it: at least two lines
     * stay on a page and at least two move, else no cut and the block goes whole. Null when the block cannot split.
     */
    /** True when the block at this index carries a formula, which makes it one unit for the paginator. */
    private boolean wordBlockHasMath(int i) {
        if (docx == null || i < 0 || i >= docx.blocks.size()) return false;
        DocxReader.Block b = docx.blocks.get(i);
        if (b == null || b.spans == null) return false;
        for (DocxReader.Span sp : b.spans) if (sp.math != null) return true;
        return false;
    }

    private List<int[]> wordSplitParts(int i, double topDp, double heightDp) {
        if (topDp + heightDp <= wordChunkTextDp + 0.5) return null;
        // A paragraph that carries a formula is one block and stays one: Word does not break an equation across a
        // page either. Split, the two pieces would each get the whole block's span offsets, so one piece drew the
        // brace alone and the other drew the array's lines without it. Refusing the split moves the paragraph whole
        // to the next page, which is what the paginator already does for a block it cannot break.
        if (System.getProperty("eq.probe") != null) {
            String tx = i >= 0 && i < wordBlockTexts.size() && wordBlockTexts.get(i) != null
                    ? wordBlockTexts.get(i) : "";
            System.out.println("EQSPLIT | block " + i + " top " + topDp + " h " + heightDp
                    + " math " + wordBlockHasMath(i) + " | '" + tx.substring(0, Math.min(18, tx.length())) + "'");
        }
        if (wordBlockHasMath(i)) return null;
        View box = wordViews.get(i);
        if (!(box instanceof ViewGroup)) return null;
        ViewGroup g = (ViewGroup) box;
        if (g.getChildCount() == 0) return null;
        if (!(g.getChildAt(0) instanceof ReadText)) return wordSplitTableParts(i, topDp);
        String whole = i < wordBlockTexts.size() ? wordBlockTexts.get(i) : null;
        if (whole == null || whole.isEmpty()) return null;
        ReadText pv = (ReadText) g.getChildAt(0);
        Layout layout = pv.getLayout();
        if (layout == null || layout.getLineCount() < 4) return null;
        double density = getResources().getDisplayMetrics().density;
        double pagePx = wordChunkTextDp * density;
        double boundary = pagePx - topDp * density;
        int lines = layout.getLineCount();
        int pvTop = pv.getTop();
        List<int[]> out = new ArrayList<>();
        int startLine = 0;
        int startChar = 0;
        while (out.size() < 20) {
            int lastFit = -1;
            for (int l = startLine; l < lines; l++) {
                if (pvTop + layout.getLineBottom(l) <= boundary + 1) {
                    lastFit = l;
                } else {
                    break;
                }
            }
            int fit = lastFit - startLine + 1;
            int rest = lines - lastFit - 1;
            if (fit >= 2 && rest >= 2) {
                int cut = layout.getLineEnd(lastFit);
                if (cut <= startChar || cut >= whole.length()) break;
                out.add(new int[] {i, startChar, cut});
                startChar = cut;
                startLine = lastFit + 1;
                boundary += pagePx;
            } else {
                break;
            }
        }
        if (out.isEmpty()) return null;
        out.add(new int[] {i, startChar, whole.length()});
        return out;
    }

    /**
     * The row ranges of a table that runs past its page, cut at row ends as Word breaks a table row by row: at least
     * one row stays and one moves, else no cut and the table goes whole. Null when the block cannot split.
     */
    private List<int[]> wordSplitTableParts(int i, double topDp) {
        DocxReader.Block blk = docx != null && i < docx.blocks.size() ? docx.blocks.get(i) : null;
        if (blk == null || !blk.isTable()) return null;
        View box = wordViews.get(i);
        if (!(box instanceof ViewGroup)) return null;
        ViewGroup g = (ViewGroup) box;
        if (g.getChildCount() == 0 || !(g.getChildAt(0) instanceof ViewGroup)) return null;
        ViewGroup scroll = (ViewGroup) g.getChildAt(0);
        if (scroll.getChildCount() == 0 || !(scroll.getChildAt(0) instanceof LinearLayout)) return null;
        LinearLayout table = (LinearLayout) scroll.getChildAt(0);
        int rows = table.getChildCount();
        if (rows < 3) return null;
        double density = getResources().getDisplayMetrics().density;
        double boundary = (wordChunkTextDp - topDp) * density;
        int base = scroll.getTop() + table.getTop() + table.getPaddingTop();
        List<int[]> out = new ArrayList<>();
        int startRow = 0;
        while (out.size() < 40) {
            int lastFit = -1;
            for (int r = startRow; r < rows; r++) {
                if (base + table.getChildAt(r).getBottom() <= boundary + 1) lastFit = r;
                else break;
            }
            int fit = lastFit - startRow + 1;
            int rest = rows - lastFit - 1;
            if (fit >= 1 && rest >= 1) {
                out.add(new int[] {i, startRow, lastFit + 1});
                startRow = lastFit + 1;
                boundary += wordTextDp * density;
            } else {
                break;
            }
        }
        if (out.isEmpty()) return null;
        out.add(new int[] {i, startRow, rows});
        return out;
    }

    /** Shows the page now at the top of the screen, of all the pages, in the page box and on the slider. */
    private void updateWordProgress() {
        if (!wordNow() || wordTops == null || wordBottoms == null || wordPages == null) return;
        float z = wordZoomPinch > 0 ? wordZoomPinch : 1f;
        int y = Math.round(wordScroll.pageScrollY() / z);
        int page = wordPageTotal;
        for (int i = 0; i < wordTops.length; i++) {
            if (wordTops[i] < 0) continue;
            if (wordBottoms[i] > y) {
                page = wordPages[i];
                break;
            }
        }
        int total = Math.max(1, wordPageTotal);
        if (wordPageBox != null) {
            // setText asks for a layout even when the text is the same, so it is only called when it is not.
            String want = page + "/" + total;
            if (!want.contentEquals(wordPageBox.getText())) {
                                wordPageBox.setText(want);
            }
        }
        if (wordPageSlider != null) {
            if (wordPageSlider.getMax() != total - 1) wordPageSlider.setMax(total - 1);
            if (!wordPageSliding && wordPageSlider.getProgress() != page - 1) {
                                wordPageSlider.setProgress(page - 1);
            }
        }
    }

    /** Turns the Word view to the first block of a page. */
    private void wordScrollToPage(int page) {
        if (wordTops == null || wordPages == null) return;
        if (page <= 1) {
            wordScroll.scrollTo(0, 0);
            return;
        }
        float z = wordZoomPinch > 0 ? wordZoomPinch : 1f;
        for (int i = 0; i < wordTops.length; i++) {
            if (wordTops[i] >= 0 && wordPages[i] >= page) {
                wordScroll.scrollTo(0, Math.round(wordTops[i] * z));
                return;
            }
        }
    }

    /** What a control does in a Word file. Only the controls the Word copy can take do anything; the others are greyed. */
    private Runnable wordAct(ToolsPanel.Control c) {
        switch (c) {
            case WORD_PICTURE: return this::pickWordPicture;
            case WORD_TABLE: return () -> wordAtBlock(b -> edit.addTableAfter(b, 3, 3));
            case WORD_BLANK_PAGE: return () -> wordAtBlock(b -> edit.addBlankPageAfter(b));
            case WORD_BLANK_PORTRAIT: return () -> wordAtBlock(b -> edit.addBlankPageSectionAfter(b, false));
            case WORD_BLANK_LANDSCAPE: return () -> wordAtBlock(b -> edit.addBlankPageSectionAfter(b, true));
            case WORD_NOTE: return () -> wordTextAtBlock("نص الملاحظة", (b, t) -> edit.addNoteAfter(b, t));
            case WORD_TEXTBOX: return () -> wordTextAtBlock("نص مربع النص", (b, t) -> edit.addTextBoxAfter(b, t));
            case WORD_SHAPE: return this::pickWordShape;
            case WORD_BREAKS: return this::pickWordBreak;
            case WORD_PAGE_NUMBER: return () -> wordDoc(() -> edit.addPageNumber());
            case WORD_HEADER_FOOTER: return this::pickWordHeaderFooter;
            case WORD_FOOTNOTE: return () -> wordTextAtBlock("نص الحاشية السفلية", (b, t) -> edit.addNoteReference(b, false, t));
            case WORD_ENDNOTE: return () -> wordTextAtBlock("نص التعليق الختامي", (b, t) -> edit.addNoteReference(b, true, t));
            case BOLD: return () -> formatWord(DocxEdit.Format.BOLD);
            case ITALIC: return () -> formatWord(DocxEdit.Format.ITALIC);
            case UNDERLINE: return () -> formatWord(DocxEdit.Format.UNDERLINE);
            case ALIGN_LEFT: return () -> formatWord(DocxEdit.Format.ALIGN_LEFT);
            case ALIGN_CENTER: return () -> formatWord(DocxEdit.Format.ALIGN_CENTER);
            case ALIGN_RIGHT: return () -> formatWord(DocxEdit.Format.ALIGN_RIGHT);
            case FONT_SIZE_UP: return () -> changeWordSize(true);
            case FONT_SIZE_DOWN: return () -> changeWordSize(false);
            case FILL_COLOUR: return this::pickWordFill;
            case BORDER_ALL: return () -> runWordEdit((b, r, k) -> edit.applyBorders(b, r, k));
            case MERGE: return this::mergeWordCells;
            case EXPORT_PDF: return this::exportPdf;
            case VIEW_SEARCH: return this::toggleSearch;
            case VIEW_GO_TO: return this::pickWordGoTo;
            case WORD_OUTLINE: return this::showWordOutline;
            case WORD_BOOKMARK: return this::showWordBookmarks;
            case VIEW_DARK_MODE: return this::toggleDark;
            case VIEW_ROTATE: return this::toggleRotate;
            case VIEW_FULL_SCREEN: return this::toggleFullScreen;
            case WORD_BG_PEACH: return () -> setWordPaper(WordPaper.PEACH);
            case WORD_BG_BLUE: return () -> setWordPaper(WordPaper.BLUE);
            case WORD_BG_GREY: return () -> setWordPaper(WordPaper.GREY);
            case WORD_BG_BLACK: return () -> setWordPaper(WordPaper.BLACK);
            case WORD_BG_NONE: return () -> setWordPaper(null);
            case STRIKE: return () -> wordMark(DocxEdit.Mark.STRIKE, null);
            case SUPERSCRIPT: return () -> wordMark(DocxEdit.Mark.VERT, "superscript");
            case SUBSCRIPT: return () -> wordMark(DocxEdit.Mark.VERT, "subscript");
            case WORD_SCRIPT_MORE: return this::pickWordScript;
            case FONT_NAME: case WORD_FONT_MORE: return this::pickWordFont;
            case COLOUR_BLUE: return () -> wordMark(DocxEdit.Mark.COLOUR, fontHex(3));
            case COLOUR_GREEN: return () -> wordMark(DocxEdit.Mark.COLOUR, fontHex(2));
            case COLOUR_ORANGE: return () -> wordMark(DocxEdit.Mark.COLOUR, fontHex(4));
            case COLOUR_YELLOW: return () -> wordMark(DocxEdit.Mark.COLOUR, "FDD835");
            case COLOUR_RED: return () -> wordMark(DocxEdit.Mark.COLOUR, fontHex(1));
            case COLOUR_BLACK: return () -> wordMark(DocxEdit.Mark.COLOUR, fontHex(0));
            case COLOUR_MORE: return this::pickWordColour;
            case WORD_HIGHLIGHT_YELLOW: return () -> wordMark(DocxEdit.Mark.HIGHLIGHT, "yellow");
            case WORD_HIGHLIGHT_GREEN: return () -> wordMark(DocxEdit.Mark.HIGHLIGHT, "green");
            case WORD_HIGHLIGHT_CYAN: return () -> wordMark(DocxEdit.Mark.HIGHLIGHT, "cyan");
            case WORD_HIGHLIGHT_MAGENTA: return () -> wordMark(DocxEdit.Mark.HIGHLIGHT, "magenta");
            case WORD_HIGHLIGHT_NONE: return () -> wordMark(DocxEdit.Mark.HIGHLIGHT, "none");
            case WORD_HIGHLIGHT_MORE: return this::pickWordHighlight;
            case WORD_STYLE_NORMAL: return () -> wordStyle("Normal");
            case WORD_STYLE_HEADING1: return () -> wordStyle("Heading1");
            case WORD_STYLE_HEADING2: return () -> wordStyle("Heading2");
            case WORD_STYLE_HEADING3: return () -> wordStyle("Heading3");
            case WORD_STYLE_MORE: return this::pickWordStyle;
            case WORD_ALIGN_JUSTIFY: return () -> formatWord(DocxEdit.Format.ALIGN_JUSTIFY);
            case WORD_DIR_LTR: return () -> formatWord(DocxEdit.Format.DIR_LTR);
            case WORD_DIR_RTL: return () -> formatWord(DocxEdit.Format.DIR_RTL);
            case WORD_TEXT_DIRECTION: return this::pickWordDirection;
            case WORD_LINE_SPACING: return this::pickWordSpacing;
            case WORD_LIST_NONE: return () -> wordList("none");
            case WORD_LIST_BULLET: return () -> wordList("bullet");
            case WORD_LIST_HOLLOW: return () -> wordList("hollow");
            case WORD_LIST_NUMBER: return () -> wordList("decimal");
            case WORD_LIST_MORE: return this::pickWordList;
            case WORD_LIST_INCREASE: return () -> wordIndent(true);
            case WORD_LIST_DECREASE: return () -> wordIndent(false);
            default: return () -> { };
        }
    }

    /** One insert in the copy after a block (a paragraph or a table) of the copy. */
    private interface WordBlockEdit {
        void run(int block) throws DocxEdit.EditException;
    }

    /** One insert in the copy after a block, with the text the member typed. */
    private interface WordTextEdit {
        void run(int block, String text) throws DocxEdit.EditException;
    }

    /** One change to the copy as a whole, with no block (page numbers, headers and footers). */
    private interface WordDocEdit {
        void run() throws DocxEdit.EditException;
    }

    /**
     * Runs an insert after the block last taken, in the copy, and redraws the view. The new block goes after the target,
     * so the target stays where it was. Asks for a pick first when there is none.
     */
    private void wordAtBlock(WordBlockEdit w) {
        if (edit == null) return;
        if (!WordBar.hasTarget(wordTarget)) {
            Toast.makeText(this, WordBar.PICK_FIRST, Toast.LENGTH_LONG).show();
            return;
        }
        try {
            w.run(wordTarget.block());
            wordChanged();
        } catch (DocxEdit.EditException e) {
            showWordError(e.getMessage());
        } catch (IndexOutOfBoundsException e) {
            showWordError("لا يمكن الإضافة هنا.");
        }
    }

    /** Asks for the text first, then runs the insert after the block last taken. An empty text is not added. */
    private void wordTextAtBlock(final String title, final WordTextEdit w) {
        if (edit == null) return;
        if (!WordBar.hasTarget(wordTarget)) {
            Toast.makeText(this, WordBar.PICK_FIRST, Toast.LENGTH_LONG).show();
            return;
        }
        final int block = wordTarget.block();
        wordTextDialog(title, "", text -> {
            if (text.trim().isEmpty()) {
                showWordError("اكتب النص أولا.");
                return;
            }
            try {
                w.run(block, text);
            } catch (IndexOutOfBoundsException e) {
                showWordError("لا يمكن الإضافة هنا.");
            }
        });
    }

    /** Runs a change to the whole copy (no block needed) and redraws the view. */
    private void wordDoc(WordDocEdit w) {
        if (edit == null) return;
        try {
            w.run();
            wordChanged();
        } catch (DocxEdit.EditException e) {
            showWordError(e.getMessage());
        }
    }

    /** Asks for the text of a header or footer, then puts it on every page of the copy. */
    private void wordTextDoc(final String title, final boolean footer) {
        if (edit == null) return;
        wordTextDialog(title, "", text -> {
            if (text.trim().isEmpty()) {
                showWordError("اكتب النص أولا.");
                return;
            }
            if (footer) edit.setFooterText(text);
            else edit.setHeaderText(text);
        });
    }

    /** Rectangle or ellipse, after the block last taken. */
    private void pickWordShape() {
        if (edit == null) return;
        roundedBuilder()
                .setTitle("شكل")
                .setItems(new String[]{"مستطيل", "بيضاوية"}, (d, which) -> {
                    final boolean ellipse = which == 1;
                    wordAtBlock(b -> edit.addShapeAfter(b, ellipse));
                })
                .show();
    }

    /** A page break or a section break (the next text starts on a new page), after the block last taken. */
    private void pickWordBreak() {
        if (edit == null) return;
        roundedBuilder()
                .setTitle("فواصل")
                .setItems(new String[]{"فاصل صفحات", "فاصل قسم (يبدأ في صفحة جديدة)"}, (d, which) -> {
                    if (which == 0) wordAtBlock(b -> edit.addPageBreakAfter(b));
                    else wordAtBlock(b -> edit.addSectionBreakAfter(b));
                })
                .show();
    }

    /** Header or footer text, for every page of the copy. */
    private void pickWordHeaderFooter() {
        if (edit == null) return;
        roundedBuilder()
                .setTitle("رأس وتذييل الصفحة")
                .setItems(new String[]{"نص الرأس", "نص التذييل"}, (d, which) -> wordTextDoc(
                        which == 0 ? "نص الرأس" : "نص التذييل", which == 1))
                .show();
    }

    /**
     * Bold, italic, underline or alignment in the copy. With text selected, bold, italic and underline apply to the
     * selected characters only; alignment applies to the paragraph that holds the selection, as Word does.
     */
    private void formatWord(final DocxEdit.Format f) {
        if (wordAllSelected) {
            wordDoc(() -> edit.applyFormatAll(f));
            return;
        }
        final int[] keep = wordSelectionNow();
        runWordEdit((b, r, c) -> {
            int[] sel = isCharacterFormat(f) ? wordSelectionAt(b, r, c) : null;
            if (sel != null) edit.applyFormatSelection(b, r, c, sel[0], sel[1], f);
            else edit.applyFormat(b, r, c, f);
        });
        restoreWordSelection(keep);
    }

    private static boolean isCharacterFormat(DocxEdit.Format f) {
        return f == DocxEdit.Format.BOLD || f == DocxEdit.Format.ITALIC || f == DocxEdit.Format.UNDERLINE;
    }

    /**
     * The selected offsets in the text of the paragraph or cell at (block, row, col), as the copy counts them, or null
     * when no text is selected there. A paragraph's shown text starts with its list marker, which is not in the file,
     * so the offsets move back by the marker's length.
     */
    private int[] wordSelectionAt(int block, int row, int col) throws DocxEdit.EditException {
        ReadText t = readActive;
        if (t == null || wordAllSelected) return null;
        int[] range = t.selectedRange();
        if (range == null) return null;
        if (row >= 0 && col >= 0) return range;
        int shift = Math.max(0, t.getText().length() - edit.paragraphText(block).length());
        int to = range[1] - shift;
        // A selection that maps to nothing of the file's text (the list marker, for example) refuses the edit:
        // falling back to the whole paragraph would mark text the member did not choose.
        if (to <= 0) throw new DocxEdit.EditException(WordMenu.NOTHING_SELECTED);
        return new int[] {Math.max(0, range[0] - shift), to};
    }

    /** The range selected in the Word view now, or null. Kept over the re-draw that follows an edit. */
    private int[] wordSelectionNow() {
        return readActive != null ? readActive.selectedRange() : null;
    }

    /**
     * Puts a kept selection back on the text of the chosen block after the Word view is re-drawn. Formats keep the
     * text, so the same offsets still point at the same word.
     */
    private void restoreWordSelection(int[] range) {
        if (range == null || !WordBar.hasTarget(wordTarget)) return;
        List<ReadText> texts = new ArrayList<>();
        collectWordTexts(wordText, texts);
        for (ReadText t : texts) {
            Object tag = t.getTag();
            if (!(tag instanceof int[])) continue;
            int[] id = (int[]) tag;
            if (id[0] == wordTarget.block() && id[1] == wordTarget.row() && id[2] == wordTarget.col()) {
                t.selectRange(range[0], range[1]);
                return;
            }
        }
    }

    /** Runs one edit on the paragraph or cell last taken, in the copy, and redraws the view. Asks for a pick when there is none. */
    private void runWordEdit(WordEdit w) {
        if (edit == null) return;
        if (!WordBar.hasTarget(wordTarget)) {
            Toast.makeText(this, WordBar.PICK_FIRST, Toast.LENGTH_LONG).show();
            return;
        }
        try {
            w.run(wordTarget.block(), wordTarget.row(), wordTarget.col());
            wordChanged();
        } catch (DocxEdit.EditException e) {
            showWordError(e.getMessage());
        } catch (IndexOutOfBoundsException e) {
            showWordError("لا يمكن تعديل هذه الخلية هنا.");
        }
    }

    /** One edit of the copy at a block, and a row and column (negative for a paragraph). */
    private interface WordEdit {
        void run(int block, int row, int col) throws DocxEdit.EditException;
    }

    /** One step bigger or smaller for the text of the paragraph or cell last taken. */
    private void changeWordSize(final boolean bigger) {
        if (wordAllSelected) {
            wordDoc(() -> edit.changeFontSizeAll(bigger, 22));
            return;
        }
        final int[] keep = wordSelectionNow();
        runWordEdit((b, r, c) -> {
            int[] sel = wordSelectionAt(b, r, c);
            if (sel != null) edit.changeFontSizeSelection(b, r, c, sel[0], sel[1], bigger, wordBaseHalfPt(b));
            else edit.changeFontSize(b, r, c, bigger, wordBaseHalfPt(b));
        });
        restoreWordSelection(keep);
    }

    /** The size the view shows for a paragraph of the copy, in half points: the file's size, else 11 points. */
    private int wordBaseHalfPt(int block) {
        boolean same = docx != null && edit != null && docx.blocks.size() == edit.blockCount();
        if (same && block >= 0 && block < docx.blocks.size() && docx.blocks.get(block).sizeHalfPt > 0) {
            return docx.blocks.get(block).sizeHalfPt;
        }
        return 22;
    }

    /** The six digit hex of one of the sheet's font colours (see ScreenLooks.FONT_COLOURS), as the copy writes it. */
    private static String fontHex(int i) {
        return String.format(Locale.ROOT, "%06X", ScreenLooks.FONT_COLOURS[i] & 0xFFFFFF);
    }

    /** One text mark on the selected characters of the paragraph or cell last taken; on all the text when all is selected. */
    private void wordMark(final DocxEdit.Mark m, final String value) {
        if (edit == null) return;
        if (wordAllSelected) {
            wordDoc(() -> edit.setMarkAll(m, value));
            return;
        }
        final int[] keep = wordSelectionNow();
        runWordEdit((b, r, c) -> {
            int[] sel = wordSelectionAt(b, r, c);
            if (sel != null) edit.setMark(b, r, c, sel[0], sel[1], m, value);
            else edit.setMark(b, r, c, -1, -1, m, value);
        });
        restoreWordSelection(keep);
    }

    /** A paragraph style for the paragraph or cell last taken, or for every paragraph when all is selected. */
    private void wordStyle(final String styleId) {
        if (edit == null) return;
        if (wordAllSelected) {
            wordDoc(() -> edit.setStyleAll(styleId));
            return;
        }
        runWordEdit((b, r, c) -> edit.setStyle(b, r, c, styleId));
    }

    /** A list kind ("bullet", "hollow", "decimal" or "none") for the paragraph or cell last taken, or for all of the copy. */
    private void wordList(final String kind) {
        if (edit == null) return;
        if (wordAllSelected) {
            wordDoc(() -> edit.setListAll(kind));
            return;
        }
        runWordEdit((b, r, c) -> edit.setList(b, r, c, kind));
    }

    /** One indent step in or out for the paragraph or cell last taken, or for all of the copy. */
    private void wordIndent(final boolean in) {
        if (edit == null) return;
        if (wordAllSelected) {
            wordDoc(() -> edit.changeIndentAll(in));
            return;
        }
        runWordEdit((b, r, c) -> edit.changeIndent(b, r, c, in));
    }

    /** The line spacing (240ths of a line) for the paragraph or cell last taken, or for all of the copy. */
    private void wordSpacing(final int line) {
        if (edit == null) return;
        if (wordAllSelected) {
            wordDoc(() -> edit.setLineSpacingAll(line));
            return;
        }
        runWordEdit((b, r, c) -> edit.setLineSpacing(b, r, c, line));
    }

    /** One answer of a choice list in the copy. */
    private interface WordChoice {
        void run(int which);
    }

    /** Shows a list of choices under a title and runs the one picked. */
    private void pickWordChoice(String title, final String[] names, final WordChoice w) {
        if (edit == null) return;
        roundedBuilder()
                .setTitle(title)
                .setItems(names, (d, which) -> w.run(which))
                .show();
    }

    private static final String[] WORD_FONT_FACES = {"Arial", "Times New Roman", "Courier New", "Calibri", "Georgia", "Tahoma"};
    private static final String[] WORD_HIGHLIGHT_KEYS = {"blue", "red", "darkBlue", "darkCyan", "darkGreen", "darkMagenta",
        "darkRed", "darkYellow", "darkGray", "lightGray"};
    private static final String[] WORD_HIGHLIGHT_NAMES = {"أزرق", "أحمر", "أزرق داكن", "تركوازي داكن", "أخضر داكن",
        "أرجواني داكن", "أحمر داكن", "أصفر داكن", "رمادي داكن", "رمادي فاتح"};

    private void pickWordScript() {
        pickWordChoice("الأحرف", new String[] {"أعلى السطر", "أسفل السطر", "بدون أعلى السطر أو أسفله"},
                which -> wordMark(DocxEdit.Mark.VERT, which == 0 ? "superscript" : which == 1 ? "subscript" : "baseline"));
    }

    private void pickWordFont() {
        pickWordChoice("نوع الخط", WORD_FONT_FACES, which -> wordMark(DocxEdit.Mark.FONT, WORD_FONT_FACES[which]));
    }

    /** The first seven font colours of the sheet, without white, which would not show on the page. */
    private void pickWordColour() {
        String[] names = new String[7];
        for (int i = 0; i < names.length; i++) names[i] = ScreenLooks.FONT_NAMES[i];
        pickWordChoice("لون الخط", names, which -> wordMark(DocxEdit.Mark.COLOUR, fontHex(which)));
    }

    private void pickWordHighlight() {
        pickWordChoice("تمييز النص", WORD_HIGHLIGHT_NAMES,
                which -> wordMark(DocxEdit.Mark.HIGHLIGHT, WORD_HIGHLIGHT_KEYS[which]));
    }

    private void pickWordStyle() {
        pickWordChoice("الأنماط", new String[] {"عادي", "عنوان 1", "عنوان 2", "عنوان 3", "عنوان 4"},
                which -> wordStyle(which == 0 ? "Normal" : "Heading" + which));
    }

    private void pickWordDirection() {
        pickWordChoice("اتجاه النص", new String[] {"اليسار لليمين", "اليمين لليسار"},
                which -> formatWord(which == 0 ? DocxEdit.Format.DIR_LTR : DocxEdit.Format.DIR_RTL));
    }

    private void pickWordSpacing() {
        pickWordChoice("تباعد الأسطر", new String[] {"1.0", "1.15", "1.5", "2.0"},
                which -> wordSpacing(new int[] {240, 276, 360, 480}[which]));
    }

    private void pickWordList() {
        pickWordChoice("القوائم", new String[] {"بدون قائمة", "قائمة نقطية", "قائمة نقاط مفرغة", "قائمة مرقمة"},
                which -> wordList(new String[] {"none", "bullet", "hollow", "decimal"}[which]));
    }

    /** Asks for one of the fill colours from the sheet's list and shades the paragraph or cell last taken. */
    private void pickWordFill() {
        if (edit == null) return;
        if (!WordBar.hasTarget(wordTarget)) {
            Toast.makeText(this, WordBar.PICK_FIRST, Toast.LENGTH_LONG).show();
            return;
        }
        roundedBuilder()
                .setTitle("لون التعبئة")
                .setItems(ScreenLooks.FILL_NAMES, (d, which) -> {
                    final String hex = which == 0 ? null
                            : String.format(Locale.ROOT, "%06X", ScreenLooks.FILL_COLOURS[which] & 0xFFFFFF);
                    runWordEdit((b, r, c) -> edit.applyFill(b, r, c, hex));
                })
                .show();
    }

    /** Merges the cell last taken with the cell after it in its row. Needs a cell, not a paragraph. */
    private void mergeWordCells() {
        if (edit == null) return;
        if (!WordBar.hasTarget(wordTarget)) {
            Toast.makeText(this, WordBar.PICK_FIRST, Toast.LENGTH_LONG).show();
            return;
        }
        if (!WordBar.isCell(wordTarget)) {
            showWordError("اختر خلية من الجدول أولا، ثم ادمجها مع التي بعدها.");
            return;
        }
        runWordEdit((b, r, c) -> edit.mergeWithNext(b, r, c));
    }

    /** Asks for a paragraph or table number of the copy and moves the view and the cursor to it. */
    private void pickWordGoTo() {
        if (edit == null) return;
        final int n = edit.blockCount();
        final EditText input = new EditText(this);
        input.setInputType(InputType.TYPE_CLASS_NUMBER);
        input.setHint("1 - " + n);
        roundedBuilder()
                .setTitle("الانتقال إلى فقرة")
                .setMessage("اكتب رقم الفقرة أو الجدول، من 1 إلى " + n)
                .setView(input)
                .setPositiveButton("انتقال", (d, which) -> {
                    int no;
                    try {
                        no = Integer.parseInt(input.getText().toString().trim());
                    } catch (NumberFormatException e) {
                        no = 0;
                    }
                    if (no < 1 || no > n) {
                        showWordError("اكتب رقما من 1 إلى " + n);
                        return;
                    }
                    pickBlock(no - 1, -1, -1);
                    scrollWordTo(no - 1);
                })
                .setNegativeButton("إلغاء", null)
                .show();
    }

    /** The table of contents of the file: its headings in order; a tap moves the view (and the cursor) to the heading. */
    private void showWordOutline() {
        if (docx == null) return;
        final List<Integer> blocks = new ArrayList<>();
        List<CharSequence> lines = new ArrayList<>();
        for (int i = 0; i < docx.blocks.size(); i++) {
            DocxReader.Block b = docx.blocks.get(i);
            if (b == null || b.heading <= 0 || b.text == null || b.text.trim().isEmpty()) continue;
            blocks.add(i);
            StringBuilder pad = new StringBuilder();
            for (int k = 1; k < b.heading && k < 6; k++) pad.append("    ");
            String t = b.text.trim();
            lines.add(pad + (t.length() > 60 ? t.substring(0, 60) + "…" : t));
        }
        if (blocks.isEmpty()) {
            showWordError("لا توجد عناوين في هذا الملف لبناء الفهرس");
            return;
        }
        roundedBuilder()
                .setTitle("الفهرس")
                .setItems(lines.toArray(new CharSequence[0]), (d, which) -> {
                    int idx = blocks.get(which);
                    if (edit != null) pickBlock(idx, -1, -1);
                    scrollWordTo(idx);
                })
                .setNegativeButton("إغلاق", null)
                .show();
    }

    /** The bookmarks of the file; a tap moves the view (and the cursor) to the marked block. */
    private void showWordBookmarks() {
        if (docx == null || docx.bookmarks.isEmpty()) {
            showWordError("لا توجد إشارات مرجعية في هذا الملف");
            return;
        }
        final List<DocxReader.Bookmark> marks = docx.bookmarks;
        List<CharSequence> names = new ArrayList<>();
        for (DocxReader.Bookmark m : marks) names.add(m.name);
        roundedBuilder()
                .setTitle("الإشارة المرجعية")
                .setItems(names.toArray(new CharSequence[0]), (d, which) -> {
                    int idx = marks.get(which).block;
                    if (edit != null) pickBlock(idx, -1, -1);
                    scrollWordTo(idx);
                })
                .setNegativeButton("إغلاق", null)
                .show();
    }

    /** Scrolls the Word view so the block is at the top of the screen. Does nothing for a block not shown. */
    private void scrollWordTo(final int block) {
        if (wordViews == null || block < 0 || block >= wordViews.size()) return;
        View v = wordViews.get(block);
        List<View> parts = wordPartViews.get(block);
        if (parts != null && !parts.isEmpty()) v = parts.get(0);
        // A paragraph inside a column box is found by the box that holds it, the nearest one before it.
        for (int k = block; v == null && k > 0; ) v = wordViews.get(--k);
        if (v == null) return;
        final View target = v;
        wordScroll.post(() -> {
            int y = 0;
            View cur = target;
            while (cur != null && cur != wordScroll) {
                y += cur.getTop();
                cur = cur.getParent() instanceof View ? (View) cur.getParent() : null;
            }
            wordScroll.smoothScrollTo(0, y);
        });
    }

    /** Finds the next (or previous) paragraph or table cell of the copy with the searched text, from the one last taken. */
    private void findInWord(boolean forward) {
        String q = searchBox.getText().toString().trim();
        if (q.isEmpty()) {
            status.setText("اكتب ما تبحث عنه");
            return;
        }
        try {
            int n = edit.blockCount();
            int cur = wordTarget.block();
            int[] hit = null;
            if (n > 0 && forward) {
                hit = edit.findText(cur < 0 ? 0 : cur + 1, q);
            } else if (n > 0) {
                int from = cur < 0 ? n : cur;
                for (int k = 1; k <= n && hit == null; k++) {
                    int i = ((from - k) % n + n) % n;
                    int[] h = edit.findText(i, q);
                    if (h != null && h[0] == i) hit = h;
                }
            }
            if (hit == null) {
                status.setText("لم أجد هذا النص في الملف");
                return;
            }
            int total = edit.countText(q);
            pickBlock(hit[0], hit[1], hit[2]);
            scrollWordTo(hit[0]);
            status.setText("وجدت النص في الفقرة " + (hit[0] + 1) + "، ويرد " + total + " مرة في الملف");
        } catch (DocxEdit.EditException e) {
            status.setText("تعذر البحث في هذا الملف");
        }
    }

    /** A label of a row, on the right of its row, not a control. */
    private TextView toolLabel(String text) {
        TextView t = new TextView(this);
        t.setText(text);
        t.setTextSize(TypedValue.COMPLEX_UNIT_SP, 14);
        t.setTextColor(tone(PANEL_INK));
        t.setGravity(Gravity.RIGHT | Gravity.CENTER_VERTICAL);
        t.setPadding(dp(6), 0, dp(6), 0);
        return t;
    }

    /** Adds an item of a fixed width to a row. */
    private void toolFixed(LinearLayout row, View item, int widthPx) {
        row.addView(item, new LinearLayout.LayoutParams(widthPx, LinearLayout.LayoutParams.MATCH_PARENT));
    }

    /** The "..." of the font colours: the eight colours of the file, from a list. */
    private void toolMoreColours(Dialog sheet) {
        final String[] names = ScreenLooks.FONT_NAMES;
        roundedBuilder().setTitle("لون الخط").setItems(names, (d, i) ->
                toolFontColor(ScreenLooks.FONT_COLOURS[i], names[i])).show();
    }

    /** The "..." of the borders: one side of the range. */
    private void toolMoreBorders(Dialog sheet) {
        roundedBuilder().setTitle("حدود أخرى").setItems(new String[]{"فوق", "تحت", "يمين", "يسار"}, (d, i) -> {
            Workbook.BorderMode[] modes = {Workbook.BorderMode.TOP, Workbook.BorderMode.BOTTOM, Workbook.BorderMode.RIGHT, Workbook.BorderMode.LEFT};
            toolBorders(modes[i]);
        }).show();
    }

    /** The "..." of the number formats: the common formats from a list. */
    private void toolMoreNumbers(Dialog sheet) {
        final String[] codes = {"General", "0.00", "#,##0.00", "0%", "$#,##0.00"};
        roundedBuilder().setTitle("تنسيقات الأرقام").setItems(
                new String[]{"عام", "رقم", "فاصلة", "نسبة", "عملة $"}, (d, i) -> toolFormat(codes[i])).show();
    }

    /** The menu bottom sheet: the file name and size, a quick row, then the list of actions. */
    private void showMenu() {
        if (wb == null && docx == null) return;
        final boolean word = wordNow();
        final Dialog sheet = new Dialog(this);
        sheet.requestWindowFeature(Window.FEATURE_NO_TITLE);
        LinearLayout body = new LinearLayout(this);
        body.setOrientation(LinearLayout.VERTICAL);
        body.setPadding(dp(16), dp(12), dp(16), dp(20));
        body.setBackgroundColor(tone(Color.WHITE));

        TextView name = new TextView(this);
        name.setText(displayName(openedUri));
        name.setTextSize(TypedValue.COMPLEX_UNIT_SP, 16);
        name.setTypeface(Typeface.DEFAULT_BOLD);
        name.setTextColor(tone(INK_TEXT));
        body.addView(name);
        TextView size = new TextView(this);
        size.setText("حجم الملف: " + MenuRows.sizeText(word ? docxSize : wb.sourceSize));
        size.setTextSize(TypedValue.COMPLEX_UNIT_SP, 13);
        size.setTextColor(tone(MUTED_TEXT));
        body.addView(size);

        // A Word file has no quick row: its sheet actions (print, share, save, pdf) do not apply to it.
        LinearLayout quick = new LinearLayout(this);
        quick.setOrientation(LinearLayout.HORIZONTAL);
        quick.setPadding(0, dp(12), 0, dp(8));
        // A Word file gets the print row of the quick row (the print dialog also saves as PDF); the rest is sheets only.
        List<MenuRows.Row> quickRows = word ? new ArrayList<MenuRows.Row>() : MenuRows.quickRow();
        if (word) quickRows.add(new MenuRows.Row(MenuRows.Action.PRINT, "طباعة / PDF", true, ""));
        for (MenuRows.Row row : quickRows) {
            addShare(quick, barItem(row.label, iconFor(row.action), tone(INK_TEXT), v -> {
                sheet.dismiss();
                runMenu(row.action);
            }));
        }
        if (!word) body.addView(quick);

        for (MenuRows.Row row : MenuRows.listRows()) {
            LinearLayout line = new LinearLayout(this);
            line.setOrientation(LinearLayout.HORIZONTAL);
            // Rows line up by their box, not by a text baseline: a cell that wraps to two lines keeps its own height.
            line.setBaselineAligned(false);
            line.setGravity(Gravity.CENTER_VERTICAL);
            line.setPadding(dp(4), dp(12), dp(4), dp(12));
            // A Word file: opening another file and saving the copy work; every other row is greyed with the reason.
            boolean on = word ? row.action == MenuRows.Action.OPEN_OTHER || row.action == MenuRows.Action.EXPORT_COPY : row.enabled;
            final String rowNote = word && row.action == MenuRows.Action.EXPORT_COPY ? WORD_COPY_NOTE : row.note;
            int color = on ? tone(INK_TEXT) : tone(HINT_GREY);
            TextView label = new TextView(this);
            label.setText(row.label);
            label.setTextSize(TypedValue.COMPLEX_UNIT_SP, 15);
            label.setTextColor(color);
            label.setCompoundDrawablePadding(dp(12));
            label.setCompoundDrawablesWithIntrinsicBounds(glyph(iconFor(row.action), color), null, null, null);
            line.addView(label, new LinearLayout.LayoutParams(0, LinearLayout.LayoutParams.WRAP_CONTENT, 1f));
            if (!rowNote.isEmpty()) {
                TextView note = new TextView(this);
                note.setText(rowNote);
                note.setTextSize(TypedValue.COMPLEX_UNIT_SP, 12);
                note.setTextColor(tone(HINT_GREY));
                line.addView(note);
            }
            if (on) {
                line.setBackgroundColor(Color.TRANSPARENT);
                line.setOnClickListener(v -> {
                    sheet.dismiss();
                    runMenu(row.action);
                });
            } else if (word) {
                line.setOnClickListener(v -> Toast.makeText(this, ToolsPanel.WORD_REASON, Toast.LENGTH_SHORT).show());
            }
            body.addView(line);
        }

        ScrollView scroll = new ScrollView(this);
        scroll.addView(body);
        sheet.setContentView(scroll);
        Window w = sheet.getWindow();
        if (w != null) {
            w.setGravity(Gravity.BOTTOM);
            w.setLayout(ViewGroup.LayoutParams.MATCH_PARENT, ViewGroup.LayoutParams.WRAP_CONTENT);
            w.setBackgroundDrawable(new ColorDrawable(tone(Color.WHITE)));
            w.setWindowAnimations(R.style.AppPanelMotion);
        }
        sheet.show();
    }

    /** The outline icon for a menu row. */
    private int iconFor(MenuRows.Action a) {
        switch (a) {
            case PRINT: return R.drawable.tb_printer;
            case SHARE: return R.drawable.tb_share;
            case FIND: return R.drawable.tb_search;
            case SAVE_AS: return R.drawable.tb_device_floppy;
            case RENAME: return R.drawable.tb_pencil;
            case EXPORT_PDF: return R.drawable.tb_file_type_pdf;
            case EXPORT_IMAGE: return R.drawable.tb_photo;
            case MERGE_SHEETS: return R.drawable.tb_arrows_join;
            case OPEN_OTHER: return R.drawable.tb_file_spreadsheet;
            default: return R.drawable.tb_share;
        }
    }

    /** Runs the action of a menu row that is built. */
    private void runMenu(MenuRows.Action a) {
        switch (a) {
            case PRINT: if (wordNow()) printWord(); else printSheet(); break;
            case SHARE: shareCopy(); break;
            case EXPORT_COPY: exportFile(); break;
            case FIND:
                if (searchRow.getVisibility() != View.VISIBLE) toggleSearch();
                break;
            case SAVE_AS: saveCopy(); break;
            case RENAME: renameCopy(); break;
            case OPEN_OTHER: openFile(); break;
            default: break;
        }
    }

    /** Asks for a new name for the copy. Only the copy in this app's folder changes; the opened file never does. */
    private void renameCopy() {
        final EditText box = new EditText(this);
        box.setSingleLine(true);
        box.setText(MenuRows.baseOf(copyName != null ? copyName : displayName(openedUri)));
        box.setSelectAllOnFocus(true);
        roundedBuilder()
                .setTitle("اسم الملف")
                .setView(box)
                .setPositiveButton("حفظ الاسم", (d, which) -> {
                    String name = MenuRows.copyFileName(box.getText().toString());
                    if (name == null) {
                        Toast.makeText(this, "اكتب اسما غير فارغ، ولا يحتوي على /", Toast.LENGTH_LONG).show();
                        return;
                    }
                    applyCopyName(name);
                })
                .setNegativeButton("إلغاء", null)
                .show();
    }

    /** Keeps the new name for the next copy, and renames the copy already in the app's folder when there is one. */
    private void applyCopyName(String name) {
        copyName = name;
        if (lastCopy != null && lastCopy.isFile()) {
            File target = new File(lastCopy.getParentFile(), name);
            if (target.equals(lastCopy)) {
                Toast.makeText(this, "الاسم هو نفسه", Toast.LENGTH_SHORT).show();
                return;
            }
            if (!target.exists() && lastCopy.renameTo(target)) {
                lastCopy = target;
                Toast.makeText(this, "تم تغيير اسم الملف: " + name, Toast.LENGTH_LONG).show();
                return;
            }
            Toast.makeText(this, "تعذر تغيير اسم الملف الحالي، يُستخدم الاسم عند الحفظ التالي", Toast.LENGTH_LONG).show();
            return;
        }
        Toast.makeText(this, "تم اختيار الاسم: " + name + "، ويُستخدم عند الحفظ", Toast.LENGTH_LONG).show();
    }

    /** Prints the Word file, or saves it as a PDF from the print dialog: its paragraphs and tables as shown. */
    private void printWord() {
        if (docx == null) return;
        final String job = displayName(openedUri);
        StringBuilder h = new StringBuilder();
        h.append("<html dir=\"rtl\"><head><meta charset=\"utf-8\"></head><body>");
        for (int i = 0; i < docx.blocks.size(); i++) {
            DocxReader.Block b = docx.blocks.get(i);
            if (b == null) continue;
            if (b.isTable()) {
                boolean borders = b.tableLook == null || !b.tableLook.none;
                h.append("<table ").append(borders ? "border=\"1\" " : "")
                        .append("cellspacing=\"0\" cellpadding=\"4\" style=\"border-collapse:collapse\">");
                for (List<String> r : b.rows) {
                    h.append("<tr>");
                    for (String cell : r) h.append("<td>").append(escHtml(cell)).append("</td>");
                    h.append("</tr>");
                }
                h.append("</table>");
            } else {
                String tag = b.heading > 0 ? "h" + Math.min(6, b.heading) : "p";
                String text = i < wordBlockTexts.size() && wordBlockTexts.get(i) != null
                        ? wordBlockTexts.get(i) : b.text;
                h.append('<').append(tag).append('>').append(escHtml(text == null ? "" : text))
                        .append("</").append(tag).append('>');
            }
        }
        h.append("</body></html>");
        printHtmlPage(job, h.toString());
    }

    /** HTML-escaped text, its line breaks kept. */
    private static String escHtml(String s) {
        return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace("\n", "<br>");
    }

    /** Prints the current sheet as a table with the shown values, hidden rows left out. */
    private void printSheet() {
        if (wb == null) return;
        saveEdit();
        final Workbook.Sheet sh = wb.sheets.get(sheetIndex);
        int maxR = -1, maxC = -1;
        for (long k : sh.cells.keySet()) {
            maxR = Math.max(maxR, (int) (k >> 14));
            maxC = Math.max(maxC, (int) (k & 0x3FFF));
        }
        if (maxR < 0) {
            Toast.makeText(this, "الورقة فارغة، ولا يوجد ما يُطبع", Toast.LENGTH_LONG).show();
            return;
        }
        List<Integer> cols = sh.visibleCols(maxC + 1);
        List<String> heads = new ArrayList<>();
        for (int c : cols) heads.add(Workbook.colName(c));
        List<List<String>> rows = new ArrayList<>();
        for (int r = 0; r <= maxR; r++) {
            if (sh.isRowHidden(r)) continue;
            List<String> line = new ArrayList<>();
            for (int c : cols) {
                Workbook.Cell cell = sh.cell(r, c);
                line.add(cell == null ? "" : wb.displayText(cell));
            }
            rows.add(line);
        }
        final String job = displayName(openedUri);
        final String html = PrintHtml.page(job, heads, rows);
        printHtmlPage(job, html);
    }

    /** Shows an HTML page in a locked-down WebView and hands it to the printer (or the PDF save of the dialog). */
    private void printHtmlPage(final String job, final String html) {
        final boolean[] printed = {false};
        WebView page = new WebView(this);
        printView = page;
        // The page only shows the sheet's own text, so scripts and file access stay off.
        page.getSettings().setJavaScriptEnabled(false);
        page.getSettings().setAllowFileAccess(false);
        page.getSettings().setAllowContentAccess(false);
        page.setWebViewClient(new WebViewClient() {
            @Override
            public void onPageFinished(WebView view, String url) {
                if (printed[0]) return;
                printed[0] = true;
                PrintManager pm = (PrintManager) getSystemService(Context.PRINT_SERVICE);
                if (pm == null) {
                    Toast.makeText(MainActivity.this, "الطباعة غير متاحة على هذا الجهاز", Toast.LENGTH_LONG).show();
                    return;
                }
                pm.print(job, view.createPrintDocumentAdapter(job), null);
            }
        });
        page.loadDataWithBaseURL(null, html, "text/html", "utf-8", null);
    }

    private void updateHistoryButtons() {
        // A Word copy keeps its own undo steps, and now its own redo as well.
        boolean u = edit != null ? edit.canUndo() : mode.undoAllowed() && history.canUndo();
        boolean r = edit != null ? edit.canRedo() : mode.undoAllowed() && history.canRedo();
        undoBtn.setEnabled(u);
        undoBtn.setAlpha(u ? 1f : 0.35f);
        redoBtn.setEnabled(r);
        redoBtn.setAlpha(r ? 1f : 0.35f);
    }

    /** Takes back the last change: one typed value, or one Replace all. */
    private void undo() {
        if (edit != null) {
            if (edit.canUndo()) {
                edit.undo();
                refreshWordLayout();
                renderWordEdit(displayName(openedUri));
            }
            updateHistoryButtons();
            return;
        }
        if (wb == null) return;
        saveEdit();
        List<EditHistory.Edit> step = history.undo();
        if (step == null) {
            updateHistoryButtons();
            return;
        }
        applyHistory(step, true);
    }

    /** Puts back the last change that was taken back. */
    private void redo() {
        if (edit != null) {
            if (edit.canRedo()) {
                edit.redo();
                refreshWordLayout();
                renderWordEdit(displayName(openedUri));
            }
            updateHistoryButtons();
            return;
        }
        if (wb == null) return;
        saveEdit();
        List<EditHistory.Edit> step = history.redo();
        if (step == null) {
            updateHistoryButtons();
            return;
        }
        applyHistory(step, false);
    }

    /** Writes the before (undo) or after (redo) texts of a step into its cells, and shows the first cell. */
    private void applyHistory(List<EditHistory.Edit> step, boolean back) {
        // The value bar must not write its old text back over this change.
        loadedSheet = -1;
        boolean failed = false;
        for (EditHistory.Edit e : step) {
            Workbook.Sheet sh = wb.sheets.get(e.sheet);
            // An edit that kept exact snapshots (copy, paste, fill) puts the snapshot back; a typed edit writes its text.
            Workbook.CellValue exact = back ? e.beforeValue : e.afterValue;
            boolean ok = exact != null ? wb.restore(sh, e.row, e.col, exact)
                    : wb.setValue(sh, e.row, e.col, back ? e.before : e.after) == null;
            if (!ok) failed = true;
        }
        if (failed) Toast.makeText(this, "تعذر التراجع عن بعض الخانات", Toast.LENGTH_LONG).show();
        autosaveSheet();
        EditHistory.Edit first = step.get(0);
        if (first.sheet != sheetIndex) selectSheet(first.sheet);
        grid.setSelection(first.row, first.col);
        grid.refresh();
        status.setText(wb.isDirty() ? "هناك تعديلات غير محفوظة" : "");
        updateHistoryButtons();
    }

    /** What the arrow does: the next sheet, the next page of a Word file, or the next slide of a deck. */
    private void goNext() {
        if (wb != null) {
            nextSheet();
            return;
        }
        if (docx != null) {
            nextWordPage();
            return;
        }
        if (deck != null) nextSlide();
    }

    /**
     * The arrow in a Word file: one page down, so the page he is reading is replaced by the next one. The step is the
     * page's own height at the current fit, not the screen's, and the view stops at the end of the file.
     */
    private void nextWordPage() {
        if (wordScroll == null || docx == null) return;
        DocxReader.Page first = docx.sectionPages != null && !docx.sectionPages.isEmpty()
                && docx.sectionPages.get(0) != null ? docx.sectionPages.get(0) : DocxReader.Page.standard();
        int pagePx = WordLayout.pageBoxPx(first.heightTw / 20.0, wordZoom,
                getResources().getDisplayMetrics().density);
        int step = pagePx > 0 ? pagePx : wordScroll.getHeight();
        if (step <= 0) return;
        int y = Math.round(wordScroll.pageScrollY());
        try {
            wordScroll.scrollTo(0, y + step);
        } catch (Throwable t) {
            android.util.Log.e("yOfficeWord", "the arrow could not move the page", t);
        }
    }

    /** The arrow in a presentation: the next slide, which stops at the last one. */
    private void nextSlide() {
        if (slideScroll == null || slideColumn == null) return;
        int y = slideScroll.contentScrollY();
        for (int i = 0; i < slideColumn.getChildCount(); i++) {
            View child = slideColumn.getChildAt(i);
            if (child.getTop() > y + dp(4)) {
                slideScroll.smoothScrollTo(0, child.getTop());
                return;
            }
        }
    }

    private void nextSheet() {
        if (wb == null || wb.sheets.size() < 2) return;
        selectSheet(SheetTabs.next(sheetIndex, wb.sheets.size()));
    }

    private void pickFill() {
        if (wb == null) return;
        roundedBuilder()
                .setTitle("لون التعبئة")
                .setItems(ScreenLooks.FILL_NAMES, (d, which) -> {
                    looks.setFillColour(sheetIndex, grid.selRow(), grid.selCol(), ScreenLooks.FILL_COLOURS[which]);
                    lookChanged();
                })
                .show();
    }

    /** Pick a fill from the palette for the marked range or the selected cell. Screen only. */
    private void pickRangeFill() {
        if (wb == null) return;
        roundedBuilder()
                .setTitle("لون التعبئة")
                .setItems(ScreenLooks.FILL_NAMES, (d, which) -> {
                    int colour = ScreenLooks.FILL_COLOURS[which];
                    toolShownSet("تم تغيير لون التعبئة", l -> l.fillColor = colour);
                })
                .show();
    }

    private void pickFont() {
        if (wb == null) return;
        roundedBuilder()
                .setTitle("لون الخط")
                .setItems(ScreenLooks.FONT_NAMES, (d, which) -> {
                    looks.setFontColour(sheetIndex, grid.selRow(), grid.selCol(), ScreenLooks.FONT_COLOURS[which]);
                    lookChanged();
                })
                .show();
    }

    private void toggleBold() {
        if (wb == null) return;
        int r = grid.selRow(), c = grid.selCol();
        boolean fileBold = wb.styleOf(wb.sheets.get(sheetIndex).cell(r, c)).bold;
        looks.toggleBold(sheetIndex, r, c, fileBold);
        lookChanged();
    }

    /** Redraws the grid after a screen-only change and updates the floating bar for the selected cell. */
    private void lookChanged() {
        grid.refresh();
        updateBarState();
    }

    /** Shows bold and colour state of the selected cell on the floating bar. */
    private void updateBarState() {
        if (wb == null || sheetIndex >= wb.sheets.size()) return;
        int r = grid.selRow(), c = grid.selCol();
        boolean fileBold = wb.styleOf(wb.sheets.get(sheetIndex).cell(r, c)).bold;
        boldItem.setBackgroundColor(looks.isBold(sheetIndex, r, c, fileBold) ? tone(SHADE_GREY) : Color.TRANSPARENT);
        ScreenLooks.Look look = looks.get(sheetIndex, r, c);
        int fill = look != null && look.fillColor != null ? look.fillColor : 0;
        boolean hasFill = look != null && look.fillColor != null;
        fillLine.setBackgroundColor(!hasFill ? tone(ACCENT_ORANGE) : fill == 0 ? tone(0xFFBDBDBD) : fill);
        fontLine.setBackgroundColor(look != null && look.fontColor != null ? look.fontColor : tone(ACCENT_ORANGE));
        merge.setEnabled(false);
    }

    // ---------------------------------------------------------------- the edit screen of a slide he just added

    /** The edit screen, over the deck: only the new slide, his bars, and his words. */
    private LinearLayout slideEditScreen;
    /** The previous stored copies of the deck, for undo; the index is where the screen stands in them. */
    private final java.util.List<byte[]> slideEditSteps = new java.util.ArrayList<>();
    private int slideEditStep = -1;
    /** How many steps back he can go. Ten is enough to undo a paragraph typed and retyped, and bounded so the copies
     *  cannot grow without limit: each one is a whole deck in memory. */
    private static final int SLIDE_EDIT_STEPS = 10;
    private ImageButton slideUndoButton;
    private ImageButton slideRedoButton;

    /**
     * His edit screen after a slide is added: only the new slide on its own, its empty placeholders dashed with his
     * prompt lines, his top bar (رجوع، تراجع، إعادة، the slide's number، القائمة، and حفظ), his thumbnail strip with
     * the + tile and the page count, and his five-item bottom bar.
     */
    private void showSlideEditScreen(int index) {
        if (deck == null || screen == null || !(screen.getParent() instanceof ViewGroup)) return;
        ViewGroup host = (ViewGroup) screen.getParent();
        if (slideEditScreen == null) {
            slideEditScreen = new LinearLayout(this);
            slideEditScreen.setOrientation(LinearLayout.VERTICAL);
            slideEditScreen.setBackgroundColor(tone(0xFFF2F2F2));
            slideEditScreen.setVisibility(View.GONE);
            if (slideEditBar != null && slideEditBar.getParent() != null) {
                ((ViewGroup) slideEditBar.getParent()).removeView(slideEditBar);
            }
        }
        slideEditScreen.removeAllViews();
        slideEditIndex = index;

        // The same bar as the reading screen, in the same order: the حفظ pill at the right, the slide's number in
        // the middle, then undo, redo and the menu at the left. The bar follows the phone's direction instead of being
        // pinned one way, which is what had it mirrored on his screen.
        LinearLayout top = new LinearLayout(this);
        top.setOrientation(LinearLayout.HORIZONTAL);
        top.setLayoutDirection(View.LAYOUT_DIRECTION_RTL);
        top.setGravity(Gravity.CENTER_VERTICAL);
        top.setBackgroundColor(tone(0xFFFFFFFF));
        top.setPadding(dp(6), dp(6), dp(6), dp(6));
        TextView save = savePill("حفظ");
        slideSavePill = save;
        // His pill saves. With a box open it stores the words; otherwise it stores the deck as it stands, so the
        // pill is never a tap that does nothing.
        save.setOnClickListener(v -> saveDeckNow());
        top.addView(save, new LinearLayout.LayoutParams(
                LinearLayout.LayoutParams.WRAP_CONTENT, dp(34)));
        View spacerLeft = new View(this);
        top.addView(spacerLeft, new LinearLayout.LayoutParams(0, 1, 1f));
        TextView badge = new TextView(this);
        badge.setText(String.valueOf(index + 1));
        badge.setTextSize(TypedValue.COMPLEX_UNIT_SP, 13);
        badge.setTextColor(tone(INK_TEXT));
        badge.setGravity(Gravity.CENTER);
        android.graphics.drawable.GradientDrawable badgeShape = new android.graphics.drawable.GradientDrawable();
        badgeShape.setColor(tone(0xFFFFFFFF));
        badgeShape.setCornerRadius(dp(4));
        badgeShape.setStroke(Math.max(1, dp(1)), tone(0xFFCFCFCF));
        badge.setBackground(badgeShape);
        LinearLayout.LayoutParams badgeParams = new LinearLayout.LayoutParams(dp(26), dp(28));
        badgeParams.setMargins(dp(4), 0, dp(4), 0);
        top.addView(badge, badgeParams);
        View spacerRight = new View(this);
        top.addView(spacerRight, new LinearLayout.LayoutParams(0, 1, 1f));
        slideUndoButton = icon(R.drawable.tb_arrow_back_up, tone(INK_TEXT), "تراجع");
        slideUndoButton.setOnClickListener(v -> stepSlideEdit(-1));
        top.addView(slideUndoButton, new LinearLayout.LayoutParams(dp(44), dp(44)));
        slideRedoButton = icon(R.drawable.tb_arrow_forward_up, tone(INK_TEXT), "إعادة");
        slideRedoButton.setOnClickListener(v -> stepSlideEdit(1));
        top.addView(slideRedoButton, new LinearLayout.LayoutParams(dp(44), dp(44)));
        ImageButton menu = icon(R.drawable.tb_menu_2, tone(INK_TEXT), "القائمة");
        menu.setOnClickListener(v -> sayQuietly("قائمة الشريحة لم تُبنَ بعد"));
        top.addView(menu, new LinearLayout.LayoutParams(dp(44), dp(44)));
        slideEditScreen.addView(top, new LinearLayout.LayoutParams(
                LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT));
        slideEditScreen.addView(ribbonDivider(), new LinearLayout.LayoutParams(
                LinearLayout.LayoutParams.MATCH_PARENT, dp(1)));

        // The canvas: only the new slide, at the screen's width, with its empty placeholders dashed and named.
        ScrollView canvas = new ScrollView(this);
        canvas.setVerticalScrollBarEnabled(false);
        canvas.setClipToPadding(false);
        LinearLayout canvasColumn = new LinearLayout(this);
        canvasColumn.setOrientation(LinearLayout.VERTICAL);
        canvasColumn.setPadding(dp(12), dp(12), dp(12), dp(12));
        int width = Math.max(240, getResources().getDisplayMetrics().widthPixels - dp(24));
        float scale = width / deck.widthPt;
        SlideView only = new SlideView(this, deck.slides.get(index), scale);
        // His gesture is a double tap to type, and a single tap marks the box he touched so a tap is never silent.
        // The slide is one view that draws every box, so the box under the finger comes from the touch coordinates.
        final android.view.GestureDetector taps = new android.view.GestureDetector(this,
                new android.view.GestureDetector.SimpleOnGestureListener() {
                    @Override
                    public boolean onSingleTapConfirmed(android.view.MotionEvent e) {
                        // Any object he taps is selected, with its frame and handles, whatever kind it is.
                        int which = only.boxIndexAt(e.getX(), e.getY());
                        if (which < 0) {
                            only.setSelectedBox(-1);
                            return false;
                        }
                        slideEditPh = -1;
                        slideEditSelection = which;
                        only.setSelectedBox(which);
                        PptxReader.Box tapped = deck.slides.get(slideEditIndex).boxes.get(which);
                        if (tapped.phIdx >= 0 && !"pic".equals(tapped.phType)) {
                            only.setSelectedPlaceholder(tapped.phIdx);
                            sayQuietly("انقر نقراً مزدوجاً على المكان لكتابة النص فيه");
                        }
                        return true;
                    }

                    @Override
                    public boolean onDoubleTap(android.view.MotionEvent e) {
                        int which = only.boxIndexAt(e.getX(), e.getY());
                        if (which < 0) return false;
                        PptxReader.Box tapped = deck.slides.get(slideEditIndex).boxes.get(which);
                        only.setSelectedBox(which);
                        if (tapped.phIdx < 0) return false;
                        if ("pic".equals(tapped.phType)) {
                            pickSlidePicture(tapped);
                            return true;
                        }
                        openSlideField(only, tapped.phIdx);
                        return true;
                    }
                });
        // A touch that starts on a box is taken whole. Without this the slide view - which is not clickable, so it
        // does not take the gesture itself - leaves the scroll container to take it after the first event, and the
        // double tap never sees the second one. That is why it drew correctly and answered nothing on the phone.
        only.setOnTouchListener((v, event) -> {
            int action = event.getActionMasked();
            if (action == android.view.MotionEvent.ACTION_DOWN && only.onRotateGrip(event.getX(), event.getY())) {
                // The grip above the frame turns the object: the finger's angle around the middle is the angle.
                rotateArmed = true;
                dragging = false;
                dragArmed = false;
                v.getParent().requestDisallowInterceptTouchEvent(true);
                return true;
            }
            if (action == android.view.MotionEvent.ACTION_DOWN && deck != null && slideEditIndex >= 0
                    && only.onCornerHandle(event.getX(), event.getY()) >= 0) {
                // A corner of the frame is held: the object is dragged out from that corner, the opposite one fixed.
                int corner = only.onCornerHandle(event.getX(), event.getY());
                int sel = only.selectedBoxForTest();
                if (sel >= 0 && sel < deck.slides.get(slideEditIndex).boxes.size()) {
                    PptxReader.Box b = deck.slides.get(slideEditIndex).boxes.get(sel);
                    resizeCorner = corner;
                    resizeFromX = b.xPt;
                    resizeFromY = b.yPt;
                    resizeFromW = b.wPt;
                    resizeFromH = b.hPt;
                    resizeFromPx = event.getX();
                    resizeFromPy = event.getY();
                    resizeArmed = true;
                    dragging = false;
                    dragArmed = false;
                    rotateArmed = false;
                    v.getParent().requestDisallowInterceptTouchEvent(true);
                    return true;
                }
            }
            if (action == android.view.MotionEvent.ACTION_DOWN) {
                int under = only.boxIndexAt(event.getX(), event.getY());
                boolean onBox = under >= 0;
                // A tap selects the object; a drag moves the object that is already selected, so the two gestures
                // never fight over the same finger.
                dragFromX = event.getX();
                dragFromY = event.getY();
                dragArmed = onBox && under == only.selectedBoxForTest();
                dragging = false;
                v.getParent().requestDisallowInterceptTouchEvent(onBox);
                taps.onTouchEvent(event);
                return onBox;
            }
            if (action == android.view.MotionEvent.ACTION_MOVE && resizeArmed) {
                float s = only.getWidth() / deck.widthPt;
                float dx = (event.getX() - resizeFromPx) / s, dy = (event.getY() - resizeFromPy) / s;
                float[] nb = ShapeResize.byCorner(resizeCorner, resizeFromX, resizeFromY,
                        resizeFromW, resizeFromH, dx, dy);
                only.setResizePreview(nb[0], nb[1], nb[2], nb[3]);
                return true;
            }
            if (action == android.view.MotionEvent.ACTION_MOVE && rotateArmed) {
                float[] middle = selectedBoxCentrePx();
                if (middle != null) {
                    double degrees = Math.toDegrees(Math.atan2(event.getY() - middle[1], event.getX() - middle[0])) + 90;
                    only.setRotatePreview((float) degrees);
                }
                return true;
            }
            if (action == android.view.MotionEvent.ACTION_MOVE && dragArmed) {
                float dx = event.getX() - dragFromX, dy = event.getY() - dragFromY;
                if (!dragging && Math.hypot(dx, dy) > dp(6)) dragging = true;
                if (dragging) {
                    float dragScale = only.getWidth() / deck.widthPt;
                    only.setDragOffset(dx / dragScale, dy / dragScale);
                    return true;
                }
            }
            if (action == android.view.MotionEvent.ACTION_UP
                    || action == android.view.MotionEvent.ACTION_CANCEL) {
                v.getParent().requestDisallowInterceptTouchEvent(false);
                if (resizeArmed) {
                    resizeArmed = false;
                    if (action == android.view.MotionEvent.ACTION_CANCEL) only.clearResizePreview();
                    else commitSlideResize();
                    return true;
                }
                if (rotateArmed) {
                    rotateArmed = false;
                    if (action == android.view.MotionEvent.ACTION_CANCEL) only.clearRotatePreview();
                    else commitSlideRotate();
                    return true;
                }
                if (dragging) {
                    boolean cancel = action == android.view.MotionEvent.ACTION_CANCEL;
                    dragging = false;
                    dragArmed = false;
                    if (cancel) only.clearDragOffset();
                    else commitSlideDrag();
                    return true;
                }
                dragArmed = false;
            }
            taps.onTouchEvent(event);
            return true;
        });
        slideEditCanvas = only;
        if (slideEditSelection >= 0 && slideEditSelection < deck.slides.get(index).boxes.size()) {
            only.setSelectedBox(slideEditSelection);
        }
        canvasColumn.addView(only, new LinearLayout.LayoutParams(width,
                Math.max(1, Math.round(deck.heightPt * scale))));
        canvas.addView(canvasColumn, new FrameLayout.LayoutParams(
                FrameLayout.LayoutParams.MATCH_PARENT, FrameLayout.LayoutParams.WRAP_CONTENT));
        slideEditScreen.addView(canvas, new LinearLayout.LayoutParams(
                LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT));

        // His thumbnail strip, with the + tile, the current slide outlined with its number, and the page count.
        LinearLayout strip = new LinearLayout(this);
        strip.setOrientation(LinearLayout.HORIZONTAL);
        strip.setLayoutDirection(View.LAYOUT_DIRECTION_LTR);
        strip.setGravity(Gravity.CENTER_VERTICAL | Gravity.END);
        strip.setPadding(dp(10), dp(6), dp(10), dp(6));
        strip.setBackgroundColor(tone(0xFFFFFFFF));
        // His strip, read left to right: the + tile, then the slides from the newest back to the first,
        // each carrying its own number in the corner, and the page count at the right end.
        ImageButton plus = icon(R.drawable.tb_plus, tone(INK_TEXT), "شريحة جديدة");
        plus.setOnClickListener(v -> {
            leaveSlideEditScreen();
            showLayoutPicker();
        });
        android.graphics.drawable.GradientDrawable plusShape = new android.graphics.drawable.GradientDrawable();
        plusShape.setColor(tone(0xFFFFFFFF));
        plusShape.setCornerRadius(dp(6));
        plusShape.setStroke(Math.max(1, dp(1)), tone(0xFFCFCFCF));
        plus.setBackground(plusShape);
        LinearLayout.LayoutParams plusParams = new LinearLayout.LayoutParams(dp(44), dp(34));
        plusParams.setMargins(0, 0, dp(6), 0);
        strip.addView(plus, plusParams);
        for (int i = deck.slides.size() - 1; i >= 0; i--) {
            final int at = i;
            FrameLayout cell = new FrameLayout(this);
            android.graphics.drawable.GradientDrawable shape = new android.graphics.drawable.GradientDrawable();
            shape.setColor(tone(0xFFFFFFFF));
            shape.setCornerRadius(dp(4));
            if (i == index) shape.setStroke(Math.max(2, dp(2)), 0xFFD2691E);
            else shape.setStroke(Math.max(1, dp(1)), tone(0xFFD0D0D0));
            cell.setBackground(shape);
            int thumbW = dp(44), thumbH = dp(34);
            float thumbScale = thumbW / deck.widthPt;
            SlideView small = new SlideView(this, deck.slides.get(at), thumbScale);
            small.measure(View.MeasureSpec.makeMeasureSpec(thumbW, View.MeasureSpec.EXACTLY),
                    View.MeasureSpec.makeMeasureSpec(thumbH, View.MeasureSpec.EXACTLY));
            small.layout(0, 0, thumbW, thumbH);
            android.graphics.Bitmap shot = android.graphics.Bitmap.createBitmap(
                    Math.max(1, thumbW), Math.max(1, thumbH), android.graphics.Bitmap.Config.ARGB_8888);
            small.draw(new android.graphics.Canvas(shot));
            ImageView swatch = new ImageView(this);
            swatch.setImageBitmap(shot);
            swatch.setScaleType(ImageView.ScaleType.FIT_XY);
            cell.addView(swatch, new FrameLayout.LayoutParams(thumbW, thumbH));
            // Every slide carries its number in the corner: orange on the one he is on, grey on the rest.
            TextView number = new TextView(this);
            number.setText(String.valueOf(i + 1));
            number.setTextSize(TypedValue.COMPLEX_UNIT_SP, 9);
            number.setTextColor(0xFFFFFFFF);
            number.setGravity(Gravity.CENTER);
            android.graphics.drawable.GradientDrawable numberShape = new android.graphics.drawable.GradientDrawable();
            numberShape.setColor(i == index ? 0xFFD2691E : 0xFF9E9E9E);
            numberShape.setCornerRadius(dp(3));
            number.setBackground(numberShape);
            FrameLayout.LayoutParams np = new FrameLayout.LayoutParams(dp(16), dp(14));
            np.gravity = Gravity.BOTTOM | Gravity.END;
            cell.addView(number, np);
            cell.setOnClickListener(v -> {
                slideEditIndex = at;
                showSlideEditScreen(at);
            });
            LinearLayout.LayoutParams cellParams = new LinearLayout.LayoutParams(dp(44), dp(34));
            cellParams.setMargins(0, 0, dp(6), 0);
            strip.addView(cell, cellParams);
        }
        TextView count = new TextView(this);
        count.setText(String.valueOf(deck.slides.size()));
        count.setTextSize(TypedValue.COMPLEX_UNIT_SP, 12);
        count.setTextColor(tone(0xFF8A8A8A));
        count.setGravity(Gravity.CENTER_VERTICAL);
        LinearLayout.LayoutParams countParams = new LinearLayout.LayoutParams(dp(20), dp(20));
        countParams.setMargins(dp(4), 0, 0, 0);
        strip.addView(count, countParams);
        slideEditScreen.addView(strip, new LinearLayout.LayoutParams(
                LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT));
        // The strip follows the slide, as his does, and the room that is left over sits under the strip.
        slideEditScreen.addView(new View(this), new LinearLayout.LayoutParams(
                LinearLayout.LayoutParams.MATCH_PARENT, 0, 1f));

        // His bottom bar: five items right to left, in a rounded bar.
        LinearLayout bar = new LinearLayout(this);
        bar.setOrientation(LinearLayout.HORIZONTAL);
        // Pinned left to right like the top bar, his five items in his order: أدوات at the left end.
        bar.setLayoutDirection(View.LAYOUT_DIRECTION_LTR);
        bar.setGravity(Gravity.CENTER_VERTICAL);
        android.graphics.drawable.GradientDrawable barShape = new android.graphics.drawable.GradientDrawable();
        barShape.setColor(tone(0xFFFFFFFF));
        barShape.setCornerRadius(dp(22));
        barShape.setStroke(Math.max(1, dp(1)), tone(0xFFE4E4E4));
        bar.setBackground(barShape);
        bar.setPadding(dp(6), dp(8), dp(6), dp(8));
        String[] names = {"أدوات", "شكل", "مربع نص", "صورة", "شريحة جديدة"};
        int[] icons = {R.drawable.tb_tools_grid, R.drawable.tb_circle_square, R.drawable.tb_text_box,
                R.drawable.tb_photo, R.drawable.tb_square_plus};
        for (int step = 0; step < names.length; step++) {
            final int i = step;
            final int which = i;
            LinearLayout item = new LinearLayout(this);
            item.setOrientation(LinearLayout.VERTICAL);
            item.setGravity(Gravity.CENTER);
            ImageView glyphView = new ImageView(this);
            glyphView.setImageDrawable(glyph(icons[i], tone(0xFF3C3C3C)));
            item.addView(glyphView, new LinearLayout.LayoutParams(dp(24), dp(24)));
            TextView label = new TextView(this);
            label.setText(names[i]);
            label.setTextSize(TypedValue.COMPLEX_UNIT_SP, 11);
            label.setTextColor(tone(INK_TEXT));
            label.setGravity(Gravity.CENTER);
            LinearLayout.LayoutParams lp = new LinearLayout.LayoutParams(
                    LinearLayout.LayoutParams.WRAP_CONTENT, LinearLayout.LayoutParams.WRAP_CONTENT);
            lp.topMargin = dp(4);
            item.addView(label, lp);
            item.setOnClickListener(v -> slideEditBarAction(which));
            bar.addView(item, new LinearLayout.LayoutParams(0, LinearLayout.LayoutParams.WRAP_CONTENT, 1f));
        }
        LinearLayout barWrap = new LinearLayout(this);
        barWrap.setOrientation(LinearLayout.VERTICAL);
        barWrap.setPadding(dp(10), dp(6), dp(10), dp(10));
        barWrap.setBackgroundColor(tone(0xFFF2F2F2));
        barWrap.addView(bar, new LinearLayout.LayoutParams(
                LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT));
        slideEditScreen.addView(barWrap, new LinearLayout.LayoutParams(
                LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT));

        if (slideEditScreen.getParent() == null) {
            host.addView(slideEditScreen, new FrameLayout.LayoutParams(
                    FrameLayout.LayoutParams.MATCH_PARENT, FrameLayout.LayoutParams.MATCH_PARENT));
        }
        slideEditScreen.setVisibility(View.VISIBLE);
        slideEditScreen.bringToFront();
        // His deck bar leaves the screen while his edit surface is up.
        applyMode();
        updateSlideEditButtons();
    }

    /** What his five items do: two are drawn and say the honest line, since they are not built yet. */
    private void slideEditBarAction(int which) {
        switch (which) {
            case 0:
                slidePanelOpen = !slidePanelOpen;
                refreshSlideRibbon();
                break;
            case 2:
                sayQuietly("اختر مربع نص في الشريحة، ثم اكتب فيه");
                break;
            case 3:
                // A picture goes in wherever he is: into the picture box when the slide has one, and centred on the
                // slide when it does not.
                pickSlidePicture(slidePictureBox());
                break;
            case 4:
                leaveSlideEditScreen();
                showLayoutPicker();
                break;
            default:
                sayQuietly("هذه الميزة لم تُبنَ بعد");
                break;
        }
    }

    /** Leaves the edit screen and puts the deck back, at the slide he was on. */
    private void leaveSlideEditScreen() {
        if (slideEditPh >= 0) commitSlideText();
        if (slideEditScreen != null) slideEditScreen.setVisibility(View.GONE);
        // The deck's own bar comes back exactly as it was.
        applyMode();
    }

    /** Steps through the stored copies: -1 back, +1 forward. Disabled at either end rather than dead. */
    private void stepSlideEdit(int direction) {
        int next = slideEditStep + direction;
        if (next < 0 || next >= slideEditSteps.size()) return;
        try {
            byte[] bytes = slideEditSteps.get(next);
            PptxReader.Deck read = PptxReader.read(bytes);
            if (read == null) throw new java.io.IOException("unreadable step");
            deckBytes = bytes;
            PptxWriter.saveAsNewCopy(bytes, deckStoreFile(deckShown));
            slideEditStep = next;
            showSlides(read, deckUri, deckShown);
            if (slideEditIndex >= read.slides.size()) slideEditIndex = read.slides.size() - 1;
            showSlideEditScreen(slideEditIndex);
        } catch (Exception e) {
            sayQuietly("تعذر التراجع، ولم يتغير شيء");
        }
    }

    /** Records a stored copy so it can be stepped back to, and drops the oldest when the stack is full. */
    private void pushSlideEditStep(byte[] bytes) {
        if (slideEditStep >= 0 && slideEditStep + 1 < slideEditSteps.size()) {
            while (slideEditSteps.size() > slideEditStep + 1) slideEditSteps.remove(slideEditSteps.size() - 1);
        }
        slideEditSteps.add(bytes);
        if (slideEditSteps.size() > SLIDE_EDIT_STEPS) slideEditSteps.remove(0);
        slideEditStep = slideEditSteps.size() - 1;
        updateSlideEditButtons();
    }

    /** A control that cannot step anywhere is drawn disabled, never left dead. */
    private void updateSlideEditButtons() {
        if (slideUndoButton != null) {
            slideUndoButton.setEnabled(slideEditStep > 0);
            slideUndoButton.setAlpha(slideEditStep > 0 ? 1f : 0.35f);
        }
        if (slideRedoButton != null) {
            boolean canRedo = slideEditStep >= 0 && slideEditStep + 1 < slideEditSteps.size();
            slideRedoButton.setEnabled(canRedo);
            slideRedoButton.setAlpha(canRedo ? 1f : 0.35f);
        }
    }

    /** The edit screen of a slide, for the harness. */
    View slideEditScreenForTest() {
        return slideEditScreen;
    }

    /** How many steps back are stored, and where the screen stands, for the harness. */
    String slideEditStepsForTest() {
        return slideEditSteps.size() + "/" + slideEditStep;
    }


}
