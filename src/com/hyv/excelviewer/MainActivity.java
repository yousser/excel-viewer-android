package com.hyv.excelviewer;

import android.app.Activity;
import android.app.AlertDialog;
import android.app.Dialog;
import android.content.pm.ActivityInfo;
import android.content.res.Configuration;
import android.content.ClipData;
import android.content.ClipboardManager;
import android.content.Context;
import android.content.Intent;
import android.database.Cursor;
import android.graphics.Bitmap;
import android.graphics.BitmapFactory;
import android.graphics.Color;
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
import android.text.SpannableString;
import android.text.Spanned;
import android.text.TextWatcher;
import android.text.style.BackgroundColorSpan;
import android.text.style.ForegroundColorSpan;
import android.text.style.LeadingMarginSpan;
import android.text.style.RelativeSizeSpan;
import android.text.style.StrikethroughSpan;
import android.text.style.SubscriptSpan;
import android.text.style.SuperscriptSpan;
import android.text.style.StyleSpan;
import android.text.style.TypefaceSpan;
import android.text.style.UnderlineSpan;
import android.webkit.WebView;
import android.webkit.WebViewClient;
import android.util.TypedValue;
import android.view.Gravity;
import android.view.Menu;
import android.view.MenuItem;
import android.view.View;
import android.view.ViewGroup;
import android.view.Window;
import android.view.WindowInsets;
import android.view.inputmethod.EditorInfo;
import android.view.inputmethod.InputMethodManager;
import android.widget.Button;
import android.widget.EditText;
import android.widget.FrameLayout;
import android.widget.HorizontalScrollView;
import android.widget.ImageButton;
import android.widget.ImageView;
import android.widget.LinearLayout;
import android.widget.PopupMenu;
import android.widget.ScrollView;
import android.widget.TextView;
import android.widget.Toast;

import com.hyv.excelviewer.docx.DocxEdit;
import com.hyv.excelviewer.docx.DocxImages;
import com.hyv.excelviewer.docx.DocxReader;
import com.hyv.excelviewer.docx.WordFormat;
import com.hyv.excelviewer.xlsx.CellFormat;
import com.hyv.excelviewer.xlsx.CellReplace;
import com.hyv.excelviewer.xlsx.CellSearch;
import com.hyv.excelviewer.xlsx.ConditionMark;
import com.hyv.excelviewer.xlsx.ColumnFilter;
import com.hyv.excelviewer.xlsx.Duplicates;
import com.hyv.excelviewer.xlsx.EntryKeyboard;
import com.hyv.excelviewer.xlsx.RangeStats;
import com.hyv.excelviewer.xlsx.ScreenLooks;
import com.hyv.excelviewer.xlsx.SheetMove;
import com.hyv.excelviewer.xlsx.SheetRules;
import com.hyv.excelviewer.xlsx.SheetPictures;
import com.hyv.excelviewer.xlsx.SheetPivot;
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
    private static final String DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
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
    private static final String RECENT_PREFS = "recent", RECENT_KEY = "list";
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
    // The dark look is on now: the member's pick, or the phone's night setting when there is no pick.
    private boolean dark;

    private GridView grid;
    private TextView refLabel, status;
    private EditText valueBox;
    private LinearLayout tabs;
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
    private LinearLayout editRow, viewRow, searchRow, replaceRow;
    private EditText searchBox, replaceBox;
    private FrameLayout valueFrame;
    // Start screen (no file open): the recent files, a search box and the red + button.
    private RecentList recent = new RecentList();
    // The recent entry whose file is being picked again, or null.
    private RecentList.Entry awaitingPick;
    private FrameLayout startView;
    /** The Word file open now, read only, or null. It is shown in wordScroll; no workbook is open then. */
    private DocxReader.Content docx;
    private long docxSize;
    private ScrollView wordScroll;
    /** The blocks of the editable Word view in order (null for a block not shown), so the view can scroll to one. */
    private List<View> wordViews;
    private LinearLayout wordText, wordRow;
    /** The page colour the member picked for the Word view, or null for the file's own colour. */
    private Integer wordPaper;
    /** Where each block of the Word view sits from the last layout: tops and bottoms in px, and its page; the last page entry is the count. */
    private int[] wordTops, wordBottoms, wordPages;
    /** The page breaks of the open Word file, one per block. */
    private boolean[] wordBreaks;
    private int wordPageTotal = 1;
    /** The page size and margins of the open Word file, the height of its text area in dp, and its page sheets. */
    private DocxReader.Page wordSheetPage;
    private double wordTextDp = 1;
    private List<int[]> wordRanges = new ArrayList<>();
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
    private TextView wordFitBtn, wordSearchBtn;
    /** Fit to width for the Word view: the page sides shrink so the text fills the phone's width. */
    private boolean wordFit;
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
    protected void onCreate(Bundle state) {
        dark = DarkMode.decide(getSharedPreferences(DarkMode.PREFS, MODE_PRIVATE).getString(DarkMode.KEY, null),
                systemDark(getResources().getConfiguration()));
        // The theme is chosen before the views exist, so text and dialogs start in the right look.
        setTheme(dark ? android.R.style.Theme_Material_NoActionBar : android.R.style.Theme_Material_Light_NoActionBar);
        super.onCreate(state);
        recent = RecentList.fromStored(getSharedPreferences(RECENT_PREFS, MODE_PRIVATE).getString(RECENT_KEY, null));
        android.content.SharedPreferences wordPrefs = getSharedPreferences(WORD_PREFS, MODE_PRIVATE);
        wordPaper = wordPrefs.contains(WORD_PAPER_KEY) ? Integer.valueOf(wordPrefs.getInt(WORD_PAPER_KEY, WordPaper.PEACH)) : null;
        sweepCopies();
        LinearLayout root = new LinearLayout(this);
        root.setOrientation(LinearLayout.VERTICAL);
        root.setBackgroundColor(tone(Color.WHITE));
        root.setPadding(0, 0, 0, dp(88)); // room under the grid for the floating bar (two-line labels)
        root.setOnApplyWindowInsetsListener((v, ins) -> {
            if (Build.VERSION.SDK_INT >= 30) keyboardUp = ins.isVisible(WindowInsets.Type.ime());
            return ins;
        });
        // Every layout of the screen checks the grid again, after the bars above it have been measured.
        root.addOnLayoutChangeListener((lv, a1, a2, a3, a4, a5, a6, a7, a8) -> root.post(() -> keepGridTall()));

        // Top bar: save copy, menu, share (export), redo, undo, next sheet. The sheets are picked from the tabs below.
        LinearLayout bar = new LinearLayout(this);
        bar.setOrientation(LinearLayout.HORIZONTAL);
        bar.setGravity(Gravity.CENTER_VERTICAL);
        bar.setPadding(dp(4), dp(4), dp(4), dp(4));
        ImageButton check = icon(R.drawable.tb_device_floppy, tone(DONE_GREEN), "حفظ نسخة");
        GradientDrawable pill = new GradientDrawable();
        pill.setColor(tone(DONE_GREEN_PALE));
        pill.setCornerRadius(dp(18));
        check.setBackground(pill);
        check.setOnClickListener(v -> saveCopy());
        checkBtn = check;
        ImageButton menu = icon(R.drawable.tb_menu_2, tone(INK_TEXT), "القائمة");
        menu.setOnClickListener(v -> showMenu());
        ImageButton share = icon(R.drawable.tb_share, tone(INK_TEXT), "مشاركة");
        share.setOnClickListener(v -> shareCopy());
        shareBtn = share;
        redoBtn = icon(R.drawable.tb_arrow_forward_up, tone(INK_TEXT), "إعادة");
        redoBtn.setOnClickListener(v -> redo());
        undoBtn = icon(R.drawable.tb_arrow_back_up, tone(INK_TEXT), "تراجع");
        undoBtn.setOnClickListener(v -> undo());
        nextBtn = icon(R.drawable.tb_chevron_right, tone(INK_TEXT), "الورقة التالية");
        nextBtn.setOnClickListener(v -> nextSheet());
        status = new TextView(this);
        status.setTextSize(TypedValue.COMPLEX_UNIT_SP, 13);
        status.setPadding(dp(6), 0, dp(6), 0);
        status.setSingleLine(true);
        status.setEllipsize(android.text.TextUtils.TruncateAt.END);
        bar.addView(check);
        bar.addView(menu);
        bar.addView(share);
        bar.addView(redoBtn);
        bar.addView(undoBtn);
        bar.addView(nextBtn);
        bar.addView(status, new LinearLayout.LayoutParams(0, LinearLayout.LayoutParams.WRAP_CONTENT, 1f));
        root.addView(bar, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT));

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

        // Search row, shown only after the search button: the next cell with the typed text.
        searchRow = new LinearLayout(this);
        searchRow.setOrientation(LinearLayout.HORIZONTAL);
        searchRow.setGravity(Gravity.CENTER_VERTICAL);
        searchRow.setVisibility(View.GONE);
        searchBox = new EditText(this);
        searchBox.setSingleLine(true);
        searchBox.setHint("اكتب ما تبحث عنه");
        searchBox.setImeOptions(EditorInfo.IME_ACTION_SEARCH);
        searchBox.setOnEditorActionListener((v, actionId, ev) -> {
            findNext();
            return true;
        });
        Button prevFound = compactButton("السابق");
        prevFound.setOnClickListener(v -> findPrevious());
        Button nextFound = compactButton("التالي");
        nextFound.setOnClickListener(v -> findNext());
        ImageButton closeSearch = icon(R.drawable.tb_x, tone(INK_TEXT), "إغلاق البحث");
        closeSearch.setOnClickListener(v -> toggleSearch());
        searchRow.addView(searchBox, new LinearLayout.LayoutParams(0, LinearLayout.LayoutParams.WRAP_CONTENT, 1f));
        searchRow.addView(prevFound);
        searchRow.addView(nextFound);
        searchRow.addView(closeSearch);
        root.addView(searchRow, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT));

        // Replace row, shown under the search row in edit mode only.
        replaceRow = new LinearLayout(this);
        replaceRow.setOrientation(LinearLayout.HORIZONTAL);
        replaceRow.setGravity(Gravity.CENTER_VERTICAL);
        replaceRow.setVisibility(View.GONE);
        replaceBox = new EditText(this);
        replaceBox.setSingleLine(true);
        replaceBox.setHint("اكتب النص الجديد");
        Button replaceOneBtn = compactButton("استبدال");
        replaceOneBtn.setOnClickListener(v -> replaceOne());
        Button replaceAllBtn = compactButton("استبدال الكل");
        replaceAllBtn.setOnClickListener(v -> replaceAll());
        replaceRow.addView(replaceBox, new LinearLayout.LayoutParams(0, LinearLayout.LayoutParams.WRAP_CONTENT, 1f));
        replaceRow.addView(replaceOneBtn);
        replaceRow.addView(replaceAllBtn);
        root.addView(replaceRow, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT));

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
        wordScroll = new ScrollView(this);
        wordScroll.setVisibility(View.GONE);
        wordText = new LinearLayout(this);
        wordText.setOrientation(LinearLayout.VERTICAL);
        wordText.setPadding(dp(12), dp(8), dp(12), dp(16));
        wordScroll.addView(wordText);
        wordText.getViewTreeObserver().addOnGlobalLayoutListener(this::measureWordPages);
        wordScroll.getViewTreeObserver().addOnScrollChangedListener(this::updateWordProgress);
        root.addView(wordScroll, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT, 0, 1f));

        // Floating bar at the bottom. Edit mode: keyboard, merge (off), fill colour, font colour, bold, done.
        screen = root;
        FrameLayout frame = new FrameLayout(this);
        frame.addView(root, new FrameLayout.LayoutParams(FrameLayout.LayoutParams.MATCH_PARENT, FrameLayout.LayoutParams.MATCH_PARENT));
        LinearLayout items = new LinearLayout(this);
        items.setOrientation(LinearLayout.HORIZONTAL);
        items.setGravity(Gravity.CENTER_VERTICAL);
        items.setPadding(dp(4), dp(4), dp(4), dp(4));
        GradientDrawable fb = new GradientDrawable();
        fb.setColor(tone(0xFFFFFFFF));
        fb.setCornerRadius(dp(28));
        fb.setStroke(dp(1), tone(RULE_GREY));
        items.setBackground(fb);
        items.setElevation(dp(6));
        floating = items;
        // The grid keeps clear of the bar: its bottom room follows the bar's height, so large text never covers the last rows.
        items.addOnLayoutChangeListener((view, left, top, right, bottom, oldLeft, oldTop, oldRight, oldBottom) -> {
            int room = (bottom - top) + dp(20);
            if (root.getPaddingBottom() != room) root.setPadding(0, 0, 0, room);
        });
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
        addShare(wordRow, barItem("حفظ نسخة", iconFor(MenuRows.Action.EXPORT_COPY), tone(INK_TEXT), v -> exportFile()));
        // Editable copy only: edit the chosen paragraph or cell. Faded until the cursor is in one.
        for (WordBar.Action a : WordBar.Action.values()) {
            TextView b = barItem(WordBar.label(a, false), wordBarIcon(a), tone(INK_TEXT), v -> wordAction(a));
            wordEditBtns[a.ordinal()] = b;
            addShare(wordRow, b);
        }
        wordFitBtn = barItem(WordBar.FIT_LABEL, R.drawable.tb_arrow_autofit_width, tone(INK_TEXT), v -> toggleWordFit());
        addShare(wordRow, wordFitBtn);
        wordSearchBtn = barItem(WordBar.SEARCH_LABEL, R.drawable.tb_search, tone(INK_TEXT), v -> toggleSearch());
        addShare(wordRow, wordSearchBtn);
        addShare(wordRow, viewItem(BarButtons.Item.TOOLS));
        items.addView(wordRow, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT));
        FrameLayout.LayoutParams flp = new FrameLayout.LayoutParams(FrameLayout.LayoutParams.MATCH_PARENT, FrameLayout.LayoutParams.WRAP_CONTENT, Gravity.BOTTOM);
        flp.setMargins(dp(8), 0, dp(8), dp(12));
        frame.addView(items, flp);
        frame.addView(buildStartScreen(), new FrameLayout.LayoutParams(FrameLayout.LayoutParams.MATCH_PARENT, FrameLayout.LayoutParams.MATCH_PARENT));

        setContentView(frame);
        applyMode();
        updateHistoryButtons();
        refreshStart();
        showScreen();
        // The top bar, the tabs and the value bar have their heights only after the first layout pass: the grid is drawn again then.
        screen.post(() -> grid.redraw());

        if (wb == null) status.setText("افتح ملف إكسل");
        handleIntent(getIntent());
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
        String saved = getSharedPreferences(DarkMode.PREFS, MODE_PRIVATE).getString(DarkMode.KEY, null);
        if (DarkMode.followsSystem(saved) && systemDark(newConfig) != dark && (wb == null || !wb.isDirty()) && (edit == null || !edit.canUndo())) recreate();
    }

    @Override
    protected void onNewIntent(Intent intent) {
        super.onNewIntent(intent);
        handleIntent(intent);
    }

    private void handleIntent(Intent intent) {
        if (intent == null) return;
        String action = intent.getAction();
        Uri uri = null;
        if (Intent.ACTION_VIEW.equals(action)) uri = intent.getData();
        else if (Intent.ACTION_SEND.equals(action)) uri = intent.getParcelableExtra(Intent.EXTRA_STREAM);
        if (uri == null) return;
        // A file opened from another app is kept in the recent list too, so it needs the same lasting read access.
        keepAccess(uri);
        load(uri);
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

    /**
     * A button for the search and replace rows: smaller text, less side padding and no minimum width, so the
     * row with its text box still fits a 360 px wide screen. A long label may take two lines, never gets cut off.
     */
    private Button compactButton(String text) {
        Button b = button(text);
        b.setTextSize(TypedValue.COMPLEX_UNIT_SP, 13);
        b.setMinWidth(0);
        b.setMinimumWidth(0);
        b.setPadding(dp(6), 0, dp(6), 0);
        b.setMaxLines(2);
        return b;
    }

    /** A Tabler outline icon from res/drawable, tinted with the given colour. */
    private Drawable glyph(int res, int color) {
        Drawable d = getResources().getDrawable(res, getTheme()).mutate();
        d.setTint(color);
        return d;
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

    /** Opens the system file picker for Excel and Word files; the picked file gets a lasting read permission. */
    private void startPicker(int requestCode) {
        Intent i = new Intent(Intent.ACTION_OPEN_DOCUMENT);
        i.addCategory(Intent.CATEGORY_OPENABLE);
        i.setType("*/*");
        i.putExtra(Intent.EXTRA_MIME_TYPES, new String[]{XLSX_MIME, DOCX_MIME});
        i.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION | Intent.FLAG_GRANT_PERSISTABLE_URI_PERMISSION);
        startActivityForResult(i, requestCode);
    }

    /** Saves a new .xlsx copy with the edited values into this app's own folder, without asking for a place. */
    private void saveCopy() {
        saveCopyThen(null, null);
    }

    /**
     * Saves the copy as saveCopy does, then runs onSaved on the screen; onFailed runs when the save did not work.
     * Either callback may be null.
     */
    private void saveCopyThen(final Runnable onSaved, final Runnable onFailed) {
        if (wb == null) return;
        saveEdit();
        final byte[] bytes;
        try {
            bytes = wb.toBytes();
        } catch (IOException e) {
            Toast.makeText(this, "تعذر تجهيز الملف للحفظ", Toast.LENGTH_LONG).show();
            if (onFailed != null) onFailed.run();
            return;
        }
        final File base = getExternalFilesDir(null) != null ? getExternalFilesDir(null) : getFilesDir();
        final File dir = new File(base, "saved");
        final String name = copyName != null ? copyName
                : "excel-" + new SimpleDateFormat("yyyyMMdd-HHmmss", Locale.US).format(new Date()) + ".xlsx";
        new Thread(() -> {
            try {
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
    private void exportPdf() {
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

    /** Opens a file on a background thread. fromRecent is true when the file was tapped in the recent list. */
    private void load(final Uri uri, final boolean fromRecent) {
        if (busy) return;
        // A recent row reads the private copy when the copy is there; the original is read only when there is none.
        final RecentList.Entry listed = fromRecent ? findRecent(uri.toString()) : null;
        final boolean useCopy = listed != null && copyIsThere(listed.copy);
        final Uri source = useCopy ? Uri.fromFile(copyFile(listed.copy)) : uri;
        final String fileName = useCopy ? listed.name : displayName(uri);
        busy = true;
        status.setText("جاري الفتح...");
        new Thread(() -> {
            try {
                byte[] bytes = readAll(source);
                readFrom = source;
                freshUri = fromRecent ? null : uri;
                freshSize = bytes.length;
                if (DocxReader.isDocx(bytes) || fileName.toLowerCase(Locale.ROOT).endsWith(".docx")) {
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
                Toast.makeText(this, "هناك تعديلات غير محفوظة في الملف المفتوح، احفظ نسخة منه أولا", Toast.LENGTH_LONG).show();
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
        wb = null;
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
        searchRow.setVisibility(View.GONE);
        String shown = displayName(openedUri);
        if (ed != null) renderWordEdit(shown); else buildWordText(c, shown);
        applyMode();
        updateReplaceRow();
        updateHistoryButtons();
        recordRecent(uri, shown);
        useGridWeight();
        showScreen();
        status.setText(shown);
    }

    /** True while a Word file is open: the screen then shows its text and no sheet. */
    private boolean wordNow() {
        return docx != null;
    }

    /** Cells drawn for a Word file's tables at most; the rest is cut and the note says so. */
    private static final int WORD_VIEW_CELLS = 20000;
    /** The narrowest a column or a grid column of a Word table is, in dp. */
    private static final int WORD_MIN_COL_DP = 40;

    /** Most decoded picture pixels kept at once in the Word view, about 48 MB of bitmaps. Pictures past it say too big. */
    private static final long WORD_PICTURE_PIXELS = 12L * 1024 * 1024;
    private long wordPictureBudget = WORD_PICTURE_PIXELS;

    /** Under the save-copy row of a Word file: the change goes to the copy only. */
    private static final String WORD_COPY_NOTE = "التعديل يحدث في النسخة فقط، الملف الأصلي لا يتغير";

    /** Largest height of a picture in the Word view, in dp. Taller pictures are scaled down to it. */
    private static final int WORD_PICTURE_MAX_DP = 1200;

    /**
     * Fills the Word view in page form: the file name, then the pages as read, each block with its layout. Tapping a
     * block marks it, a long press selects it. Nothing here can be edited.
     */
    private void buildWordText(DocxReader.Content c, String name) {
        wordText.removeAllViews();
        wordText.addView(wordTitle(name));
        readBlocks.clear();
        readActive = null;
        wordAllSelected = false;
        int contentDp = wordContentDp(c.page);
        int cells = 0;
        boolean cut = c.truncated;
        boolean stop = false;
        wordPictureBudget = WORD_PICTURE_PIXELS;
        boolean[] breaks = new boolean[c.blocks.size()];
        for (int i = 0; i < c.blocks.size(); i++) {
            DocxReader.Block b = c.blocks.get(i);
            breaks[i] = b.pageBreakBefore;
            if (stop) {
                readBlocks.add(null);
                continue;
            }
            LinearLayout box = wordBox();
            if (!b.isTable()) {
                // A picture-only paragraph has no text line above the picture; its picture sits where the paragraph sits.
                boolean bare = (b.text == null || b.text.isEmpty()) && (b.listMarker == null || b.listMarker.isEmpty())
                        && b.pictures != null && !b.pictures.isEmpty();
                if (!bare) {
                    ReadText pv = wordParagraph(b.text, b);
                    pv.setOnSelected(() -> showWordMenu(pv, -1, -1, -1));
                    box.addView(pv);
                }
                addWordPictures(box, b.pictures, contentDp, b.align);
                readBlocks.add(box);
                continue;
            }
            int cols = 0;
            for (List<String> r : b.rows) cols = Math.max(cols, r.size());
            int fit = cols == 0 ? b.rows.size() : Math.min(b.rows.size(), Math.max(0, (WORD_VIEW_CELLS - cells) / cols));
            if (fit < b.rows.size()) cut = true;
            List<List<Integer>> spans = b.cellSpans.isEmpty() ? null
                    : b.cellSpans.subList(0, Math.min(fit, b.cellSpans.size()));
            box.addView(wordTableView(b.rows.subList(0, fit), cols, spans, -1, b.columnWidthsTw, contentDp));
            cells += fit * cols;
            readBlocks.add(box);
            if (cut) stop = true;
        }
        addWordPages(readBlocks, breaks, c.page);
        if (cut) {
            TextView note = new TextView(this);
            note.setText(DocxReader.MSG_CUT);
            note.setTextSize(TypedValue.COMPLEX_UNIT_SP, 14);
            note.setTextColor(tone(MUTED_TEXT));
            note.setPadding(0, dp(12), 0, 0);
            wordText.addView(note);
        }
    }

    /**
     * Adds the pictures of a paragraph under its text, in order. A picture that cannot be shown gets its plain note
     * instead. Decoding stops once the view's pixel budget is spent, so many large pictures cannot exhaust memory.
     */
    private void addWordPictures(LinearLayout box, List<DocxImages.Picture> pics, int contentDp, int align) {
        for (DocxImages.Picture p : pics) {
            Bitmap bm = null;
            String note = p.note();
            if (p.status == DocxImages.Status.SHOW) {
                if (wordPictureBudget <= 0) {
                    note = DocxImages.MSG_TOO_BIG;
                } else {
                    bm = decodePicture(p.bytes);
                    if (bm == null) {
                        note = DocxImages.MSG_MISSING;
                    } else {
                        long px = (long) bm.getWidth() * bm.getHeight();
                        if (px > wordPictureBudget) {
                            bm.recycle();
                            bm = null;
                            note = DocxImages.MSG_TOO_BIG;
                        } else {
                            wordPictureBudget -= px;
                        }
                    }
                }
            }
            if (bm != null) {
                ImageView image = new ImageView(this);
                image.setScaleType(ImageView.ScaleType.FIT_CENTER);
                image.setImageBitmap(bm);
                image.setPadding(0, dp(6), 0, dp(6));
                // The size the file gives, scaled down to the page width; without a size the picture keeps its own.
                // The picture sits on the side its paragraph is aligned to.
                int[] size = WordLayout.pictureDp(p.cx, p.cy, contentDp, WORD_PICTURE_MAX_DP);
                LinearLayout.LayoutParams ilp;
                if (size != null) {
                    ilp = new LinearLayout.LayoutParams(dp(size[0]), dp(size[1]) + dp(12));
                } else {
                    image.setAdjustViewBounds(true);
                    ilp = new LinearLayout.LayoutParams(ViewGroup.LayoutParams.MATCH_PARENT,
                            ViewGroup.LayoutParams.WRAP_CONTENT);
                }
                ilp.gravity = wordPictureGravity(align);
                box.addView(image, ilp);
            } else if (note != null) {
                TextView t = new TextView(this);
                t.setText(note);
                t.setTextSize(TypedValue.COMPLEX_UNIT_SP, 14);
                t.setTextColor(tone(MUTED_TEXT));
                t.setPadding(0, dp(6), 0, dp(6));
                box.addView(t);
            }
        }
    }

    /** Where a picture sits across its paragraph's line: the side the paragraph is aligned to, the start side otherwise. */
    private int wordPictureGravity(int align) {
        if (align == WordFormat.CENTER) return Gravity.CENTER_HORIZONTAL;
        if (align == WordFormat.RIGHT) return Gravity.RIGHT;
        if (align == WordFormat.LEFT) return Gravity.LEFT;
        return Gravity.START;
    }

    /** The file name at the top of the Word view. */
    private TextView wordTitle(String name) {
        TextView title = new TextView(this);
        title.setText(name);
        title.setTextSize(TypedValue.COMPLEX_UNIT_SP, 18);
        title.setTypeface(Typeface.DEFAULT_BOLD);
        title.setTextColor(tone(INK_TEXT));
        title.setPadding(0, 0, 0, dp(12));
        return title;
    }

    /** Fills the Word view from the editable copy. Tapping a paragraph or a cell opens its options. */
    private void renderWordEdit(String name) {
        wordText.removeAllViews();
        wordText.addView(wordTitle(name));
        readActive = null;
        wordAllSelected = false;
        if (edit == null) return;
        keepTargetInFile();
        int n = edit.blockCount();
        DocxReader.Page page = docx == null ? DocxReader.Page.standard() : docx.page;
        int contentDp = wordContentDp(page);
        // The layout comes from the file as read, but only while its blocks still line up with the copy's.
        boolean same = docx != null && docx.blocks.size() == n;
        wordPictureBudget = WORD_PICTURE_PIXELS;
        boolean[] breaks = new boolean[n];
        List<View> views = new ArrayList<>();
        for (int i = 0; i < n; i++) {
            final int block = i;
            boolean table = edit.isTable(i);
            DocxReader.Block f = same ? docx.blocks.get(i) : null;
            if (f != null && f.isTable() != table) f = null;
            breaks[i] = f != null && f.pageBreakBefore;
            LinearLayout box = wordBox();
            views.add(box);
            if (!table) {
                String text;
                try {
                    text = edit.paragraphText(i);
                } catch (DocxEdit.EditException e) {
                    text = "";
                }
                ReadText pv = wordParagraph(text, f);
                pv.setOnTake(() -> pickBlock(block, -1, -1));
                pv.setOnSelected(() -> showWordMenu(pv, block, -1, -1));
                box.addView(pv);
                if (f != null) addWordPictures(box, f.pictures, contentDp, f.align);
            } else {
                try {
                    List<List<String>> rows = edit.tableRows(i);
                    int cols = 0;
                    for (List<String> r : rows) cols = Math.max(cols, r.size());
                    box.addView(wordTableView(rows, cols, f == null ? null : f.cellSpans, i,
                            f == null ? null : f.columnWidthsTw, contentDp));
                } catch (DocxEdit.EditException e) {
                    showWordError(e.getMessage());
                    views.set(i, null);
                }
            }
        }
        addWordPages(views, breaks, page);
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
    private void addWordPages(List<View> blocks, boolean[] breaks, DocxReader.Page page) {
        wordViews = blocks;
        wordBreaks = breaks;
        wordSheetPage = page == null ? DocxReader.Page.standard() : page;
        wordTextDp = WordLayout.textHeightDp(wordSheetPage.heightTw, wordSheetPage.topTw, wordSheetPage.bottomTw);
        wordSheets.clear();
        wordRanges = WordLayout.pageRanges(breaks);
        buildWordSheets(-1);
    }

    /** Adds one sheet per range of blocks, at index at in the Word view (at -1 adds them at the end). */
    private void buildWordSheets(int at) {
        int index = at;
        for (int[] range : wordRanges) {
            LinearLayout sheet = wordSheet(wordSheetPage);
            for (int i = range[0]; i < range[1] && i < wordViews.size(); i++) {
                View v = wordViews.get(i);
                if (v != null) sheet.addView(v);
            }
            LinearLayout.LayoutParams lp = new LinearLayout.LayoutParams(ViewGroup.LayoutParams.MATCH_PARENT,
                    ViewGroup.LayoutParams.WRAP_CONTENT);
            lp.bottomMargin = dp(12);
            wordText.addView(sheet, index < 0 ? -1 : index++, lp);
            wordSheets.add(sheet);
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
        sheet.setPaddingRelative(dp(pad[0]), dp(pad[1]), dp(pad[2]), dp(pad[3]));
        sheet.setMinimumHeight(Math.round(page.heightTw * getResources().getDisplayMetrics().density / 20f));
        GradientDrawable paper = new GradientDrawable();
        // The sheet is white unless the file gives its own page colour; the file's page border is drawn as its edge.
        Integer pageColour = wordPaper != null ? wordPaper : wordColour(page.background);
        paper.setColor(pageColour != null ? pageColour : tone(Color.WHITE));
        Integer edge = wordColour(page.borderColour);
        int edgeDp = page.borderEighthPt <= 0 ? 1 : Math.max(1, Math.min(4, Math.round(page.borderEighthPt / 8f)));
        paper.setStroke(dp(edge != null ? edgeDp : 1), edge != null ? edge : tone(RULE_GREY));
        sheet.setBackground(paper);
        return sheet;
    }

    /**
     * Re-splits the sheets when the measured blocks fall on other pages than the sheets show. The views move to the new
     * sheets in the same place in the Word view.
     */
    private void regroupWordSheets(List<int[]> ranges) {
        int at = wordSheets.isEmpty() ? -1 : wordText.indexOfChild(wordSheets.get(0));
        for (LinearLayout s : wordSheets) {
            s.removeAllViews();
            wordText.removeView(s);
        }
        wordSheets.clear();
        wordRanges = ranges;
        buildWordSheets(at);
    }

    private static boolean sameRanges(List<int[]> a, List<int[]> b) {
        if (a.size() != b.size()) return false;
        for (int i = 0; i < a.size(); i++) {
            if (a.get(i)[0] != b.get(i)[0] || a.get(i)[1] != b.get(i)[1]) return false;
        }
        return true;
    }

    /** The page's margins in dp, as left, top, right and bottom. The sides are kept within what a phone can show; the top and bottom are the file's own. */
    private int[] wordPad(DocxReader.Page page) {
        DocxReader.Page p = page == null ? DocxReader.Page.standard() : page;
        return new int[] {
                WordFit.sideDp(WordLayout.twipsToDp(p.leftTw, 8, 48), wordFit), WordLayout.twipsToDp(p.topTw, 0, 5000),
                WordFit.sideDp(WordLayout.twipsToDp(p.rightTw, 8, 48), wordFit), WordLayout.twipsToDp(p.bottomTw, 0, 5000)};
    }

    /** Fit to width in the Word view: the page sides shrink so the text fills the phone's width. The file is not changed. */
    private void toggleWordFit() {
        wordFit = !wordFit;
        wordFitBtn.setBackgroundColor(wordFit ? tone(SHADE_GREY) : Color.TRANSPARENT);
        if (!wordNow()) return;
        final int y = wordScroll.getScrollY();
        String name = displayName(openedUri);
        if (edit != null) renderWordEdit(name); else buildWordText(docx, name);
        wordScroll.post(() -> wordScroll.scrollTo(0, y));
    }

    /** Width in dp for the text on a page: the phone's width less the Word view's margin and the page's own margins. */
    private int wordContentDp(DocxReader.Page page) {
        int[] pad = wordPad(page);
        int screen = Math.round(getResources().getDisplayMetrics().widthPixels / getResources().getDisplayMetrics().density);
        return Math.max(120, screen - 24 - pad[0] - pad[2]);
    }

    /** Column widths in dp for a table of cols columns, from the widths the file gives in twips. */
    private int[] wordColumns(List<Integer> twips, int cols, int contentDp) {
        int[] tw = null;
        if (twips != null && !twips.isEmpty()) {
            tw = new int[twips.size()];
            for (int i = 0; i < tw.length; i++) tw[i] = twips.get(i);
        }
        return WordLayout.columnDp(tw, contentDp, WORD_MIN_COL_DP, cols);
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
     * The dropdown of a selection in the Word view: copy, paste (editable copy only) and select all. Copy and select all
     * re-open it on the same selection; paste re-draws the view, which clears the selection.
     */
    private void showWordMenu(final ReadText anchor, final int block, final int row, final int col) {
        if (anchor == null || !anchor.hasSelection()) return;
        final List<WordMenu.Item> items = WordMenu.items(edit != null, clipboardText() != null);
        PopupMenu menu = new PopupMenu(this, anchor);
        for (int i = 0; i < items.size(); i++) {
            MenuItem mi = menu.getMenu().add(Menu.NONE, i, i, items.get(i).label);
            mi.setEnabled(items.get(i).enabled);
        }
        menu.setOnMenuItemClickListener(picked -> {
            WordMenu.Item item = items.get(picked.getItemId());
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
                default:
                    break;
            }
            return true;
        });
        menu.show();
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
        refreshWordLayout();
        renderWordEdit(displayName(openedUri));
        updateHistoryButtons();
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
        new AlertDialog.Builder(this)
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
    private ReadText wordParagraph(String text, DocxReader.Block b) {
        ReadText t = new ReadText(this, this::claimRead);
        String body = text == null ? "" : text;
        String marker = b == null || b.listMarker == null || b.listMarker.isEmpty() ? "" : b.listMarker + "  ";
        int heading = b == null ? 0 : b.heading;
        float sp = b != null && b.sizeHalfPt > 0 ? b.sizeHalfPt / 2f : heading == 1 ? 24 : heading == 2 ? 20 : heading == 3 ? 18 : 16;
        t.setTextSize(TypedValue.COMPLEX_UNIT_SP, sp);
        t.setTextColor(wordInk());
        boolean bold = (b != null && b.bold) || heading > 0;
        boolean italic = b != null && b.italic;
        int style = bold && italic ? Typeface.BOLD_ITALIC : bold ? Typeface.BOLD : italic ? Typeface.ITALIC : Typeface.NORMAL;
        t.setTypeface(Typeface.DEFAULT, style);
        Map<String, String> para = b == null || b.para == null ? Collections.<String, String>emptyMap() : b.para;
        // The direction is the file's: a right-to-left paragraph starts on the right, whatever the app's language.
        int dir = WordDirection.direction(para, b != null);
        boolean rtl = dir == WordDirection.RTL;
        t.setTextDirection(rtl ? View.TEXT_DIRECTION_RTL
                : dir == WordDirection.LTR ? View.TEXT_DIRECTION_LTR : View.TEXT_DIRECTION_FIRST_STRONG);
        int align = b == null ? WordFormat.LEFT : b.align;
        if (align == WordFormat.CENTER) {
            t.setTextAlignment(View.TEXT_ALIGNMENT_CENTER);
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
        int leadDp = WordLayout.twipsToDp(rtl ? rightTw : leftTw, 0, 240);
        int trailDp = WordLayout.twipsToDp(rtl ? leftTw : rightTw, 0, 240);
        int hangDp = firstTw < 0 ? WordLayout.twipsToDp(-firstTw, 0, 240) : 0;
        int startDp = Math.max(0, leadDp - hangDp);
        int restDp = leadDp - startDp;
        int firstDp = firstTw > 0 ? WordLayout.twipsToDp(firstTw, 0, 240) : 0;
        int[] sides = WordDirection.physical(rtl, startDp, trailDp);

        // Spacing before and after: the file's values, or a small gap when the file sets none.
        int beforeTw = WordFormat.twips(para, WordFormat.BEFORE, 0, 20000, -1);
        int afterTw = WordFormat.twips(para, WordFormat.AFTER, 0, 20000, -1);
        int beforeDp = beforeTw < 0 ? 6 : WordLayout.twipsToDp(beforeTw, 0, 240);
        int afterDp = afterTw < 0 ? 6 : WordLayout.twipsToDp(afterTw, 0, 240);
        t.setPadding(dp(sides[0]), dp(beforeDp), dp(sides[1]), dp(afterDp));
        int lineTw = WordFormat.twips(para, WordFormat.LINE, 0, 10000, 0);
        t.setLineSpacing(0f, WordFormat.lineMultiple(lineTw, para.get(WordFormat.LINE_RULE), b == null ? 0 : b.sizeHalfPt));
        Integer shade = wordColour(para.get(WordFormat.SHADE));
        if (shade != null) t.setBackgroundColor(shade);

        // The runs: colour, highlight or shading, bold and italic, underline, strike, size, and font group. The runs
        // belong to the text as the reader saw it, so they are only drawn while the text is unchanged.
        SpannableString s = new SpannableString(marker + body);
        int off = marker.length();
        if (b != null && b.spans != null && body.equals(b.text)) {
            for (DocxReader.Span run : b.spans) addRunSpans(s, off, run, sp);
        }
        if (firstTw != 0) {
            s.setSpan(new LeadingMarginSpan.Standard(dp(firstDp), dp(restDp)), 0, s.length(),
                    Spanned.SPAN_INCLUSIVE_INCLUSIVE);
        }
        t.setText(s);
        return t;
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

    /** Adds the formatting of one run of a paragraph to the text. Offsets are shifted by the list marker, if any. */
    private void addRunSpans(SpannableString s, int off, DocxReader.Span run, float paraSp) {
        int from = off + run.start;
        int to = Math.min(s.length(), off + run.end);
        if (from < off || from >= to) return;
        Map<String, String> f = run.format;
        int flags = Spanned.SPAN_EXCLUSIVE_EXCLUSIVE;
        Integer colour = wordColour(f.get(WordFormat.COLOR));
        if (colour != null) s.setSpan(new ForegroundColorSpan(colour), from, to, flags);
        Integer mark = wordColour(f.get(WordFormat.HIGHLIGHT));
        if (mark == null) mark = wordColour(f.get(WordFormat.RUN_SHADE));
        if (mark != null) s.setSpan(new BackgroundColorSpan(mark), from, to, flags);
        boolean bold = WordFormat.flag(f, WordFormat.BOLD);
        boolean italic = WordFormat.flag(f, WordFormat.ITALIC);
        int st = bold && italic ? Typeface.BOLD_ITALIC : bold ? Typeface.BOLD : italic ? Typeface.ITALIC : Typeface.NORMAL;
        s.setSpan(new StyleSpan(st), from, to, flags);
        if (WordFormat.flag(f, WordFormat.UNDERLINE)) s.setSpan(new UnderlineSpan(), from, to, flags);
        if (WordFormat.flag(f, WordFormat.STRIKE)) s.setSpan(new StrikethroughSpan(), from, to, flags);
        String vert = f.get(WordFormat.VERT);
        if ("superscript".equals(vert)) s.setSpan(new SuperscriptSpan(), from, to, flags);
        else if ("subscript".equals(vert)) s.setSpan(new SubscriptSpan(), from, to, flags);
        int sz = WordFormat.twips(f, WordFormat.SIZE, 8, 144, 0);
        if (sz > 0 && paraSp > 0) s.setSpan(new RelativeSizeSpan((sz / 2f) / paraSp), from, to, flags);
        String font = f.get(WordFormat.FONT);
        if ("mono".equals(font)) {
            s.setSpan(new TypefaceSpan("monospace"), from, to, flags);
        } else if ("serif".equals(font)) {
            s.setSpan(new TypefaceSpan("serif"), from, to, flags);
        } else if ("sans".equals(font)) {
            s.setSpan(new TypefaceSpan("sans-serif"), from, to, flags);
        }
    }

    /**
     * A table of a Word file as rows of cells with a thin border, each column as wide as widths (in dp) says. Short rows
     * are padded, so the columns line up.
     */
    private View wordTable(List<List<String>> rows, int cols, final int tbl, final int[] widths,
            List<List<Integer>> spans) {
        LinearLayout table = new LinearLayout(this);
        table.setOrientation(LinearLayout.VERTICAL);
        table.setPadding(0, dp(6), 0, dp(6));
        for (int ri = 0; ri < rows.size(); ri++) {
            List<String> r = rows.get(ri);
            final int row = ri;
            LinearLayout line = new LinearLayout(this);
            line.setOrientation(LinearLayout.HORIZONTAL);
            // With spans, each child cell is one view as wide as the grid columns it spans. Without, every row is
            // padded to the same number of columns.
            int[] cellDp = spans == null ? null : WordLayout.spannedDp(widths, spans.get(ri), WORD_MIN_COL_DP);
            int n = cellDp == null ? cols : r.size();
            for (int i = 0; i < n; i++) {
                final int col = i;
                ReadText cell = new ReadText(this, this::claimRead);
                cell.setText(i < r.size() ? r.get(i) : "");
                if (tbl >= 0) cell.setOnTake(() -> pickBlock(tbl, row, col));
                cell.setOnSelected(() -> showWordMenu(cell, tbl, row, col));
                cell.setTextSize(TypedValue.COMPLEX_UNIT_SP, 14);
                cell.setTextColor(wordInk());
                cell.setTextDirection(View.TEXT_DIRECTION_FIRST_STRONG);
                cell.setPadding(dp(6), dp(4), dp(6), dp(4));
                GradientDrawable border = new GradientDrawable();
                border.setColor(tone(Color.WHITE));
                border.setStroke(dp(1), tone(RULE_GREY));
                cell.setBackground(border);
                int w = cellDp == null ? widths[i] : cellDp[i];
                line.addView(cell, new LinearLayout.LayoutParams(dp(w), LinearLayout.LayoutParams.WRAP_CONTENT));
            }
            table.addView(line);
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
            List<Integer> twips, int contentDp) {
        if (WordLayout.spansFit(rows, spans)) {
            int grid = WordLayout.gridColumns(spans);
            return wordTable(rows, grid, tbl, wordColumns(twips, grid, contentDp), spans);
        }
        return wordTable(rows, cols, tbl, wordColumns(twips, cols, contentDp), null);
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
        searchRow.setVisibility(View.GONE);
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
        status.setText(shown);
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
        boolean show = searchRow.getVisibility() == View.VISIBLE && (edit != null || mode.isEditing());
        replaceRow.setVisibility(show ? View.VISIBLE : View.GONE);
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
            new AlertDialog.Builder(this)
                    .setMessage("التعديلات في النسخة لم تُحفظ. ماذا تريد أن تفعل قبل إغلاق الملف؟")
                    .setPositiveButton("حفظ نسخة", (d, which) -> exportWordCopy())
                    .setNeutralButton("تجاهل التعديلات", (d, which) -> closeFile())
                    .setNegativeButton("إلغاء", null)
                    .show();
            return;
        }
        if (wb == null || !OpenChoice.mustAsk(wb.isDirty())) {
            closeFile();
            return;
        }
        new AlertDialog.Builder(this)
                .setMessage("هناك تعديلات غير محفوظة. ماذا تريد أن تفعل قبل إغلاق الملف؟")
                .setPositiveButton("حفظ نسخة أولا", (d, which) -> saveCopyThen(this::closeFile, null))
                .setNeutralButton("تجاهل التعديلات", (d, which) -> closeFile())
                .setNegativeButton("إلغاء", null)
                .show();
    }

    /** Closes the open file and shows the start screen. The file stays in the recent list. */
    private void closeFile() {
        if (wb == null && docx == null) return;
        wb = null;
        docx = null;
        edit = null;
        wordText.removeAllViews();
        wordSheets.clear();
        openedUri = null;
        copyName = null;
        lastCopy = null;
        loadedSheet = -1;
        history.clear();
        looks.clear();
        mode.reset();
        searchRow.setVisibility(View.GONE);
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

    /** Opens or closes the search row. Opening it puts the keyboard on the search box. */
    private void toggleSearch() {
        if (wb == null && edit == null) return;
        if (searchRow.getVisibility() == View.VISIBLE) {
            searchRow.setVisibility(View.GONE);
            searchBox.clearFocus();
            replaceBox.clearFocus();
            hideKeyboard();
            updateReplaceRow();
            return;
        }
        searchRow.setVisibility(View.VISIBLE);
        searchBox.requestFocus();
        updateReplaceRow();
        InputMethodManager imm = (InputMethodManager) getSystemService(INPUT_METHOD_SERVICE);
        if (imm != null) imm.showSoftInput(searchBox, InputMethodManager.SHOW_IMPLICIT);
    }

    /** Moves the selection to the next cell in this sheet that holds the searched text, wrapping at the end. */
    private void findNext() {
        if (edit != null) {
            findInWord(true);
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
                Toast.makeText(this, "هذه الخانة فيها معادلة، ولا يمكن تغييرها في هذه النسخة", Toast.LENGTH_LONG).show();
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
                        ? "لم تُستبدل أي فقرة، لأن النص في أماكن غير مدعومة في هذه النسخة"
                        : "لم أجد ما يُستبدل في الملف");
                return;
            }
            wordChanged();
            String done = "بدلت النص في " + r.changed + " فقرة أو خلية";
            if (r.skipped > 0) done += "، ولم تُستبدل " + r.skipped + " لأنها غير مدعومة في هذه النسخة";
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
                return barItem(label, res, tone(INK_TEXT), v -> showTools(ToolsPanel.HOME_TAB));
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
        new AlertDialog.Builder(this)
                .setMessage("هناك تعديلات غير محفوظة. ماذا تريد أن تفعل قبل فتح الملف الجديد؟")
                .setPositiveButton("حفظ نسخة أولا", (d, which) -> answerOpen(OpenChoice.Choice.SAVE_COPY, w, uri))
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
        TextView heading = new TextView(this);
        heading.setText("الملفات الأخيرة");
        heading.setTextSize(TypedValue.COMPLEX_UNIT_SP, 14);
        heading.setTypeface(Typeface.DEFAULT_BOLD);
        heading.setPadding(dp(4), dp(14), dp(4), dp(6));
        col.addView(heading, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT));
        ScrollView scroll = new ScrollView(this);
        scroll.setClipToPadding(false);
        scroll.setPadding(0, 0, 0, dp(72)); // room under the last row for the + button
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
        List<RecentList.Entry> shown = recent.filter(startSearch.getText().toString());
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
        boolean word = pick == TypeIcon.Pick.WORD_PICTURE;
        ImageView icon = new ImageView(this);
        icon.setImageResource(word ? R.drawable.ic_type_word : R.drawable.ic_type_excel);
        icon.setScaleType(ImageView.ScaleType.FIT_CENTER);
        icon.setContentDescription((word ? FileKind.WORD : FileKind.EXCEL).description());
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
        row.setPadding(dp(8), dp(10), dp(4), dp(10));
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
        star.setImageDrawable(glyph(R.drawable.tb_star, e.favourite ? tone(0xFFF9A825) : tone(HINT_GREY)));
        star.setScaleType(ImageView.ScaleType.FIT_CENTER);
        star.setPadding(dp(12), dp(12), dp(12), dp(12));
        star.setContentDescription(e.favourite ? "إزالة النجمة" : "إضافة نجمة");
        star.setOnClickListener(v -> {
            recent.toggleFavourite(e.uri);
            saveRecent();
            refreshStart();
        });
        row.addView(star);
        ImageView dots = new ImageView(this);
        dots.setImageDrawable(glyph(R.drawable.tb_dots, tone(HINT_GREY)));
        dots.setScaleType(ImageView.ScaleType.FIT_CENTER);
        dots.setPadding(dp(12), dp(12), dp(12), dp(12));
        dots.setContentDescription("خيارات الملف");
        dots.setOnClickListener(v -> showRecentMenu(v, e));
        row.addView(dots);
        row.setOnClickListener(v -> load(Uri.parse(e.uri), true));
        LinearLayout wrap = new LinearLayout(this);
        wrap.setOrientation(LinearLayout.VERTICAL);
        wrap.addView(row, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT));
        View line = new View(this);
        line.setBackgroundColor(tone(LINE_GREY));
        wrap.addView(line, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT, dp(1)));
        return wrap;
    }

    /** Opens the three-dot menu of one recent file, with its entries in the order of RecentMenu. */
    private void showRecentMenu(View anchor, final RecentList.Entry e) {
        final List<RecentMenu.Row> rows = RecentMenu.items();
        PopupMenu pm = new PopupMenu(this, anchor);
        for (int i = 0; i < rows.size(); i++) pm.getMenu().add(Menu.NONE, i, i, rows.get(i).label);
        pm.setOnMenuItemClickListener(item -> {
            switch (rows.get(item.getItemId()).action) {
                case RENAME:
                case RENAME_AGAIN: renameRecent(e); break;
                case SHARE: shareRecent(e); break;
                case PROPERTIES: showProperties(e); break;
                case REMOVE: removeRecent(e); break;
                default: break;
            }
            return true;
        });
        pm.show();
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
        new AlertDialog.Builder(this)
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
        new AlertDialog.Builder(this)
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
            ui.post(() -> new AlertDialog.Builder(this)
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
        boolean open = wb != null || docx != null;
        boolean word = docx != null;
        screen.setVisibility(open ? View.VISIBLE : View.GONE);
        floating.setVisibility(open ? View.VISIBLE : View.GONE);
        startView.setVisibility(open ? View.GONE : View.VISIBLE);
        // A Word file takes the grid's place; the sheet-only parts of the screen are hidden while it is shown.
        int sheetPart = word ? View.GONE : View.VISIBLE;
        grid.setVisibility(sheetPart);
        tabsBar.setVisibility(sheetPart);
        valueBar.setVisibility(sheetPart);
        checkBtn.setVisibility(sheetPart);
        shareBtn.setVisibility(sheetPart);
        // Undo works for a sheet and for a Word copy, so the button stays on screen in both.
        undoBtn.setVisibility(View.VISIBLE);
        redoBtn.setVisibility(sheetPart);
        nextBtn.setVisibility(sheetPart);
        wordScroll.setVisibility(word ? View.VISIBLE : View.GONE);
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
            Toast.makeText(this, "هذه الخانة فيها معادلة، ولا يمكن تعديلها في هذه النسخة", Toast.LENGTH_LONG).show();
            valueBox.setText(wb.viewText(sh.cell(loadedRow, loadedCol)));
            return false;
        }
        history.record(loadedSheet, loadedRow, loadedCol, before, typed);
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
        new AlertDialog.Builder(this).setTitle("نوع الخط")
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
        new AlertDialog.Builder(this).setTitle("نمط الخلية")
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
        new AlertDialog.Builder(this).setTitle("وظيفة")
                .setItems(RangeStats.NAMES, (d, which) -> toolShowFunction(which))
                .setNegativeButton("إلغاء", null).show();
    }

    private void toolShowFunction(int fn) {
        int[] g = toolRange();
        Double v = RangeStats.compute(currentSheet(), fn, g[0], g[1], g[2], g[3]);
        String shown = v == null ? "لا توجد أرقام في المنطقة" : RangeStats.format(v);
        new AlertDialog.Builder(this).setTitle(RangeStats.NAMES[fn])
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
        new AlertDialog.Builder(this).setTitle("الجدول المحوري")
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
        new AlertDialog.Builder(this).setTitle("مخطط")
                .setView(new BarPreview(this, values))
                .setMessage(note)
                .setPositiveButton("حسنا", null).show();
    }

    /** Asks which rule and value to mark rows by, for the marked range. */
    private void toolCondition() {
        if (!toolRangeReady()) return;
        new AlertDialog.Builder(this).setTitle("التنسيق الشرطي")
                .setItems(ConditionMark.NAMES, (d, which) -> toolAskConditionValue(which))
                .setNegativeButton("إلغاء", null).show();
    }

    private void toolAskConditionValue(final int rule) {
        final EditText input = new EditText(this);
        input.setInputType(InputType.TYPE_CLASS_NUMBER | InputType.TYPE_NUMBER_FLAG_DECIMAL | InputType.TYPE_NUMBER_FLAG_SIGNED);
        input.setHint("القيمة");
        new AlertDialog.Builder(this).setTitle("تمييز الصفوف " + ConditionMark.NAMES[rule])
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
        new AlertDialog.Builder(this).setTitle("تم التمييز")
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
        new AlertDialog.Builder(this).setTitle("جمع تلقائي")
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
        GradientDrawable dot = new GradientDrawable();
        dot.setShape(GradientDrawable.OVAL);
        dot.setColor(on ? argb : ((argb & 0x00FFFFFF) | 0x66000000));
        ImageView v = new ImageView(this);
        v.setImageDrawable(dot);
        v.setScaleType(ImageView.ScaleType.FIT_CENTER);
        v.setPadding(dp(12), dp(12), dp(12), dp(12));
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
        bg.setCornerRadius(dp(12));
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
    private View toolStrip(final Dialog sheet, final int current) {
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
                    sheet.dismiss();
                    showTools(index);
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
        tabs.post(() -> tabs.fullScroll(View.FOCUS_RIGHT));
        strip.addView(tabs, new LinearLayout.LayoutParams(0, LinearLayout.LayoutParams.WRAP_CONTENT, 1f));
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
        bg.setCornerRadius(dp(12));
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
    private static final String VIEW_ONLY_NOTE = "هذه النسخة مفتوحة للعرض. افتح وضع التعديل لتغيير الخانات";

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
        new AlertDialog.Builder(this).setTitle("الانتقال إلى الخلايا").setView(box)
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
            new AlertDialog.Builder(this).setTitle("التصفية")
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
        new AlertDialog.Builder(this).setTitle("اختر العمود")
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
        new AlertDialog.Builder(this).setTitle(title)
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
            Toast.makeText(this, "احفظ النسخة أولا، ثم غيّر الوضع", Toast.LENGTH_LONG).show();
            return;
        }
        getSharedPreferences(DarkMode.PREFS, MODE_PRIVATE).edit().putString(DarkMode.KEY, DarkMode.stored(!dark)).apply();
        recreate();
    }

    /** Shows the note of the selected cell as text. The file is not changed. */
    private void toolNote() {
        if (wb == null || currentSheet() == null) return;
        String text = currentSheet().notes.get(Workbook.key(grid.selRow(), grid.selCol()));
        new AlertDialog.Builder(this).setTitle("ملاحظة في الخلية " + Workbook.colName(grid.selCol()) + (grid.selRow() + 1))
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
            new AlertDialog.Builder(this).setTitle("صورة").setView(box).setPositiveButton("إغلاق", null).show();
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
        new AlertDialog.Builder(this).setTitle("صورة").setView(box).setPositiveButton("إغلاق", null).show();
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
        new AlertDialog.Builder(this).setTitle(title).setView(scroll).setPositiveButton("إغلاق", null).show();
    }

    /** Decodes a stored picture for display, scaled down when it is very large. Null when it cannot be shown. */
    private static Bitmap decodePicture(byte[] bytes) {
        try {
            BitmapFactory.Options o = new BitmapFactory.Options();
            o.inJustDecodeBounds = true;
            BitmapFactory.decodeByteArray(bytes, 0, bytes.length, o);
            if (o.outWidth <= 0 || o.outHeight <= 0) return null;
            int side = Math.max(o.outWidth, o.outHeight), s = 1;
            while (side / s > MAX_PREVIEW_SIDE) s *= 2;
            o.inJustDecodeBounds = false;
            o.inSampleSize = s;
            return BitmapFactory.decodeByteArray(bytes, 0, bytes.length, o);
        } catch (RuntimeException | OutOfMemoryError damaged) {
            return null;
        }
    }

    /** Shows the hyperlink of the selected cell as text only. The link is never opened from here. */
    private void toolLink() {
        if (wb == null || currentSheet() == null) return;
        String text = currentSheet().links.get(Workbook.key(grid.selRow(), grid.selCol()));
        new AlertDialog.Builder(this).setTitle("ارتباط تشعبي في الخلية " + Workbook.colName(grid.selCol()) + (grid.selRow() + 1))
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
        new AlertDialog.Builder(this).setTitle("الأسماء في الملف")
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
        new AlertDialog.Builder(this).setTitle("الأوراق المخفية")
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
        new AlertDialog.Builder(this).setTitle("النص إلى أعمدة")
                .setItems(SheetRules.NAMES, (d, which) -> {
                    if (which == SheetRules.SEP_OTHER) toolAskSeparator();
                    else toolApplySplit(SheetRules.SEPARATORS[which]);
                })
                .setNegativeButton("إلغاء", null).show();
    }

    private void toolAskSeparator() {
        final EditText input = new EditText(this);
        input.setHint("اكتب الحرف");
        new AlertDialog.Builder(this).setTitle("النص إلى أعمدة")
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
        new AlertDialog.Builder(this).setTitle("التحقق من البيانات")
                .setItems(new String[]{"قائمة قيم", "رقم صحيح بين حدّين"}, (d, which) -> {
                    if (which == 0) toolAskListValues();
                    else toolAskWholeLimits();
                })
                .setNegativeButton("إلغاء", null).show();
    }

    private void toolAskListValues() {
        final EditText input = new EditText(this);
        input.setHint("القيم مفصولة بفاصلة، مثل: نعم، لا");
        new AlertDialog.Builder(this).setTitle("قائمة القيم")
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
        new AlertDialog.Builder(this).setTitle("رقم صحيح بين حدّين")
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
        String msg = on ? "هذه الصفحة محمية في النسخة. هل تريد إزالة الحماية؟"
                : "هل تريد حماية هذه الصفحة في النسخة؟ لا تُستخدم كلمة سر.";
        new AlertDialog.Builder(this).setTitle("حماية الخلايا")
                .setMessage(msg + "\n\nالحماية تظهر عند فتح الملف في برنامج الجداول، والتطبيق نفسه لا يمنع التعديل.")
                .setPositiveButton(on ? "أزل الحماية" : "احمِ الصفحة", (d, w) -> {
                    String why = SheetRules.protect(currentSheet(), !on);
                    if (why != null) {
                        Toast.makeText(this, why, Toast.LENGTH_LONG).show();
                        return;
                    }
                    history.clear();
                    toolModelDone(true, on ? "أُزيلت الحماية في النسخة" : "تمت حماية الصفحة في النسخة", "");
                })
                .setNegativeButton("إلغاء", null).show();
    }

    private void toolDuplicates() {
        if (wb == null || currentSheet() == null) return;
        if (grid.hasMarkedRows()) {
            new AlertDialog.Builder(this).setTitle("تمييز التكرارات")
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
        new AlertDialog.Builder(this).setTitle("اختر العمود")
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
        });

        LinearLayout root = new LinearLayout(this);
        root.setOrientation(LinearLayout.VERTICAL);
        root.setBackgroundColor(tone(PANEL_GREY));
        root.addView(toolStrip(sheet, tab));
        View topLine = new View(this);
        topLine.setBackgroundColor(tone(RULE_GREY));
        root.addView(topLine, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT, dp(1)));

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
        root.addView(scroll, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT, 0, 1f));
        sheet.setContentView(root);
        Window w = sheet.getWindow();
        if (w != null) {
            w.setGravity(Gravity.BOTTOM);
            w.setLayout(ViewGroup.LayoutParams.MATCH_PARENT, PhoneFit.panelHeightPx(getResources().getDisplayMetrics().heightPixels, getResources().getDisplayMetrics().density));
            w.setBackgroundDrawable(new ColorDrawable(tone(Color.WHITE)));
        }
        sheet.show();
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
        toolTiles(body,
                toolTile(sheet, ToolsPanel.Control.VIEW_ROTATE, R.drawable.tb_rotate, "تدوير الشاشة", null, true),
                toolTile(sheet, ToolsPanel.Control.WORD_VIEW_EYE, R.drawable.tb_eye, "حماية العين", null, true),
                toolTile(sheet, ToolsPanel.Control.VIEW_DARK_MODE, R.drawable.tb_moon, "وضع الليل", null, true),
                toolTile(sheet, ToolsPanel.Control.VIEW_SEARCH, R.drawable.tb_search, "بحث واستبدال", null, true));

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

        // Document navigation: the bookmarks, the outline and the thumbnails, each a row with a chevron; all greyed for now.
        toolHeading(body, "توجيه المستند");
        LinearLayout nav = toolCard(body);
        toolListRowLook(sheet, nav, ToolsPanel.Control.WORD_BOOKMARK, "الإشارة المرجعية", null, R.drawable.tb_bookmark, null, KIND_CHEVRON, false, true);
        toolListRowLook(sheet, nav, ToolsPanel.Control.WORD_OUTLINE, "إطار", null, R.drawable.tb_outline, null, KIND_CHEVRON, false, true);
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
        GradientDrawable ring = new GradientDrawable();
        ring.setShape(GradientDrawable.OVAL);
        ring.setStroke(dp(2), WORD_BLUE);
        v.setBackground(ring);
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
        final int y = wordScroll.getScrollY();
        String name = displayName(openedUri);
        if (edit != null) renderWordEdit(name);
        else buildWordText(docx, name);
        wordScroll.post(() -> wordScroll.scrollTo(0, y));
    }

    /** The text colour of the Word view: the usual ink, or light or dark text on a picked page colour. */
    private int wordInk() {
        return wordPaper == null ? tone(INK_TEXT) : WordPaper.textOn(wordPaper);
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

    /**
     * Measures the Word view after each layout: where every block sits and the page it falls on. The page count follows
     * the content, the font size and the page size, and no layout changes here.
     */
    private void measureWordPages() {
        if (!wordNow() || wordViews == null) return;
        int n = wordViews.size();
        double density = getResources().getDisplayMetrics().density;
        double[] heights = new double[n];
        int[] tops = new int[n];
        int[] bottoms = new int[n];
        for (int i = 0; i < n; i++) {
            View v = wordViews.get(i);
            if (v == null || v.getHeight() <= 0) {
                tops[i] = -1;
                bottoms[i] = -1;
                continue;
            }
            int top = wordTopOf(v);
            tops[i] = top;
            bottoms[i] = top + v.getHeight();
            heights[i] = v.getHeight() / density;
        }
        boolean[] breaks = wordBreaks != null && wordBreaks.length == n ? wordBreaks : new boolean[n];
        int[] pages = WordLayout.blockPages(heights, breaks, wordTextDp);
        // The sheets follow the measured blocks: a page holds the blocks that fit its height.
        List<int[]> ranges = WordLayout.pageRangesOf(pages);
        if (!sameRanges(ranges, wordRanges)) regroupWordSheets(ranges);
        wordTops = tops;
        wordBottoms = bottoms;
        wordPages = pages;
        wordPageTotal = pages[n];
        updateWordProgress();
    }

    /** Shows the page now at the top of the screen, of all the pages, in the page box and on the slider. */
    private void updateWordProgress() {
        if (!wordNow() || wordTops == null || wordBottoms == null || wordPages == null) return;
        int y = wordScroll.getScrollY();
        int page = wordPageTotal;
        for (int i = 0; i < wordTops.length; i++) {
            if (wordTops[i] < 0) continue;
            if (wordBottoms[i] > y) {
                page = wordPages[i];
                break;
            }
        }
        int total = Math.max(1, wordPageTotal);
        if (wordPageBox != null) wordPageBox.setText(page + "/" + total);
        if (wordPageSlider != null) {
            if (wordPageSlider.getMax() != total - 1) wordPageSlider.setMax(total - 1);
            if (!wordPageSliding) wordPageSlider.setProgress(page - 1);
        }
    }

    /** Turns the Word view to the first block of a page. */
    private void wordScrollToPage(int page) {
        if (wordTops == null || wordPages == null) return;
        if (page <= 1) {
            wordScroll.scrollTo(0, 0);
            return;
        }
        for (int i = 0; i < wordTops.length; i++) {
            if (wordTops[i] >= 0 && wordPages[i] >= page) {
                wordScroll.scrollTo(0, wordTops[i]);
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
            case VIEW_SEARCH: return this::toggleSearch;
            case VIEW_GO_TO: return this::pickWordGoTo;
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
        new AlertDialog.Builder(this)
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
        new AlertDialog.Builder(this)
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
        new AlertDialog.Builder(this)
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
        runWordEdit((b, r, c) -> {
            int[] sel = isCharacterFormat(f) ? wordSelectionAt(b, r, c) : null;
            if (sel != null) edit.applyFormatSelection(b, r, c, sel[0], sel[1], f);
            else edit.applyFormat(b, r, c, f);
        });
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
        if (to <= 0) return null;
        return new int[] {Math.max(0, range[0] - shift), to};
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
        runWordEdit((b, r, c) -> {
            int[] sel = wordSelectionAt(b, r, c);
            if (sel != null) edit.changeFontSizeSelection(b, r, c, sel[0], sel[1], bigger, wordBaseHalfPt(b));
            else edit.changeFontSize(b, r, c, bigger, wordBaseHalfPt(b));
        });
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
        runWordEdit((b, r, c) -> {
            int[] sel = wordSelectionAt(b, r, c);
            if (sel != null) edit.setMark(b, r, c, sel[0], sel[1], m, value);
            else edit.setMark(b, r, c, -1, -1, m, value);
        });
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
        new AlertDialog.Builder(this)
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
        new AlertDialog.Builder(this)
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
        new AlertDialog.Builder(this)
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

    /** Scrolls the Word view so the block is at the top of the screen. Does nothing for a block not shown. */
    private void scrollWordTo(final int block) {
        if (edit == null || wordViews == null || block < 0 || block >= wordViews.size()) return;
        final View v = wordViews.get(block);
        if (v == null) return;
        wordScroll.post(() -> {
            int y = 0;
            View cur = v;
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
        new AlertDialog.Builder(this).setTitle("لون الخط").setItems(names, (d, i) ->
                toolFontColor(ScreenLooks.FONT_COLOURS[i], names[i])).show();
    }

    /** The "..." of the borders: one side of the range. */
    private void toolMoreBorders(Dialog sheet) {
        new AlertDialog.Builder(this).setTitle("حدود أخرى").setItems(new String[]{"فوق", "تحت", "يمين", "يسار"}, (d, i) -> {
            Workbook.BorderMode[] modes = {Workbook.BorderMode.TOP, Workbook.BorderMode.BOTTOM, Workbook.BorderMode.RIGHT, Workbook.BorderMode.LEFT};
            toolBorders(modes[i]);
        }).show();
    }

    /** The "..." of the number formats: the common formats from a list. */
    private void toolMoreNumbers(Dialog sheet) {
        final String[] codes = {"General", "0.00", "#,##0.00", "0%", "$#,##0.00"};
        new AlertDialog.Builder(this).setTitle("تنسيقات الأرقام").setItems(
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
        for (MenuRows.Row row : word ? new ArrayList<MenuRows.Row>() : MenuRows.quickRow()) {
            addShare(quick, barItem(row.label, iconFor(row.action), tone(INK_TEXT), v -> {
                sheet.dismiss();
                runMenu(row.action);
            }));
        }
        if (!word) body.addView(quick);

        for (MenuRows.Row row : MenuRows.listRows()) {
            LinearLayout line = new LinearLayout(this);
            line.setOrientation(LinearLayout.HORIZONTAL);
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
            case PRINT: printSheet(); break;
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
        new AlertDialog.Builder(this)
                .setTitle("اسم النسخة")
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
                Toast.makeText(this, "تم تغيير اسم النسخة: " + name, Toast.LENGTH_LONG).show();
                return;
            }
            Toast.makeText(this, "تعذر تغيير اسم النسخة الحالية، يُستخدم الاسم عند الحفظ التالي", Toast.LENGTH_LONG).show();
            return;
        }
        Toast.makeText(this, "تم اختيار الاسم: " + name + "، ويُستخدم عند حفظ النسخة", Toast.LENGTH_LONG).show();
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
        // A Word copy has its own undo steps and no redo.
        boolean u = edit != null ? edit.canUndo() : mode.undoAllowed() && history.canUndo();
        boolean r = edit == null && mode.undoAllowed() && history.canRedo();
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
        EditHistory.Edit first = step.get(0);
        if (first.sheet != sheetIndex) selectSheet(first.sheet);
        grid.setSelection(first.row, first.col);
        grid.refresh();
        status.setText(wb.isDirty() ? "هناك تعديلات غير محفوظة" : "");
        updateHistoryButtons();
    }

    private void nextSheet() {
        if (wb == null || wb.sheets.size() < 2) return;
        selectSheet(SheetTabs.next(sheetIndex, wb.sheets.size()));
    }

    private void pickFill() {
        if (wb == null) return;
        new AlertDialog.Builder(this)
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
        new AlertDialog.Builder(this)
                .setTitle("لون التعبئة")
                .setItems(ScreenLooks.FILL_NAMES, (d, which) -> {
                    int colour = ScreenLooks.FILL_COLOURS[which];
                    toolShownSet("تم تغيير لون التعبئة", l -> l.fillColor = colour);
                })
                .show();
    }

    private void pickFont() {
        if (wb == null) return;
        new AlertDialog.Builder(this)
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
}
