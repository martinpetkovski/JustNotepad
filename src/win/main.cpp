// JustNotepad - Windows front end.
//
// Two windows: a frame (menu, status strip) and one child view that draws the
// text itself. There is no edit control: the view asks the core for the rows
// that are on screen and paints them, so the cost of every paint and every
// keystroke depends on the window size, never on the file size.
#ifndef UNICODE
#define UNICODE
#endif
#ifndef _UNICODE
#define _UNICODE
#endif
#define WIN32_LEAN_AND_MEAN
#ifndef NOMINMAX
#define NOMINMAX
#endif
#include <windows.h>
#include <windowsx.h>
#include <shellapi.h>
#include <shlobj.h>
#include <commctrl.h>
#include <uxtheme.h>
#include <imm.h>

#include <stdlib.h>
#include <string.h>
#include <wchar.h>
#include <wctype.h>

#include <algorithm>
#include <atomic>
#include <optional>
#include <condition_variable>
#include <mutex>
#include <functional>
#include <cmath>
#include <ctime>
#include <ctype.h>
#include <memory>
#include <string>
#include <thread>
#include <unordered_map>
#include <vector>

#include "../core/diff.h"
#include "../core/csv.h"
#include "../core/datatree.h"
#include "../core/highlight.h"
#include "../core/markdown.h"
#include "../core/doc.h"
#include "../core/fileindex.h"
#include "../core/layout.h"
#include "../core/lineindex.h"
#include "../core/utf.h"
#include "gfx.h"
#include <map>

#include "resource.h"
#include "terminal.h"
#include "theme.h"
#include "updater.h"
#include "vcs.h"
#include "version.h"
#include "ui.h"
#include "dxui.h"
#include <dwrite.h>
#include "vgdi.h"  // (last: from here on the GDI names are vgdi's)

using namespace jnp;

// Defined below, outside this file's private namespace (next to wWinMain).
void onOpenFromOtherCopy(const COPYDATASTRUCT* cd);
void dispatchAppMessage(MSG& msg);

namespace {

const wchar_t* const kAppName = L"JustNotepad";
const wchar_t* const kFrameClass = L"JustNotepadFrame";
const wchar_t* const kViewClass = L"JustNotepadView";
const wchar_t* const kDiffClass = L"JustNotepadDiff";
const wchar_t* const kStripClass = L"JustNotepadDiffStrip";
const wchar_t* const kDiffHeadClass = L"JustNotepadDiffHeader";  // the bar above the two sides of a diff
const wchar_t* const kPreviewClass = L"JustNotepadPreview";
const wchar_t* const kSplitClass = L"JustNotepadSplitter";
const wchar_t* const kHexClass = L"JustNotepadHex";
const wchar_t* const kCsvClass = L"JustNotepadTable";

#define JN_WIDEN2(x) L##x
#define JN_WIDEN(x) JN_WIDEN2(x)

// Files up to this size are read into memory, so other programs can keep
// writing to them. Larger files are memory-mapped and open instantly.
const u64 kHeapMax = 32ull << 20;
// Files up to this size get their line index before the first paint (a few
// milliseconds). Larger ones are indexed on a background thread.
const u64 kSyncIndexMax = 8ull << 20;
const u64 kMaxClipboard = 256ull << 20;

// Change markers and the diff view are computed for files up to this size.
const u64 kDiffMax = 16ull << 20;
// Below this size the diff is refreshed on every edit; above, shortly after typing stops.
const u64 kDiffInstant = 256u << 10;

const UINT WM_APP_INDEX = WM_APP + 1, WM_APP_VCS = WM_APP + 2, WM_APP_P4ASK = WM_APP + 3,
           WM_APP_P4EDITED = WM_APP + 4, WM_APP_BLAME = WM_APP + 5, WM_APP_DISKCHECK = WM_APP + 6;
const UINT_PTR kTimerBlink = 1, kTimerIndex = 2, kTimerDrag = 3, kTimerDiff = 4, kTimerSession = 5, kTimerSide = 6,
                kTimerDisk = 7;

// Colours of the diff are in the palette (theme.h): added / changed / removed
// for the kind of change, depot / yours for the two sides, as in P4Merge.
enum HunkChoice { kUseDepot = 0, kUseBoth = 1, kKeepYours = 2 };

enum FileEnc { FE_UTF8, FE_UTF8BOM, FE_UTF16LE, FE_UTF16BE, FE_ANSI };

struct Backing {
    HANDLE file = INVALID_HANDLE_VALUE;
    HANDLE map = nullptr;
    const u8* view = nullptr;
    std::vector<u8> heap;
    bool mapped = false;

    void close() {
        if (view) UnmapViewOfFile(view);
        if (map) CloseHandle(map);
        if (file != INVALID_HANDLE_VALUE) CloseHandle(file);
        view = nullptr;
        map = nullptr;
        file = INVALID_HANDLE_VALUE;
        mapped = false;
        std::vector<u8>().swap(heap);
    }
    void take(Backing& o) {
        close();
        file = o.file;
        map = o.map;
        view = o.view;
        mapped = o.mapped;
        heap = std::move(o.heap);
        o.file = INVALID_HANDLE_VALUE;
        o.map = nullptr;
        o.view = nullptr;
        o.mapped = false;
    }
};

struct DockPanel;

// Everything that belongs to one open file (one tab).
struct DocState {
    Doc doc;
    std::unique_ptr<LineIndex> index;
    Backing back;
    u64 bomSkip = 0;
    unsigned indexGen = 0;
    bool indexing = false;
    std::wstring path;
    FileEnc enc = FE_UTF8;
    bool crlf = true;

    // On screen: its own window of the editor's class, and its tab in a dock
    // group (see "files as panels" in the docking).
    HWND view = nullptr;
    DockPanel* panel = nullptr;

    // where the view was
    u64 top = 0, caret = 0, anchor = 0;
    int wantCol = -1;
    int hcol = 0;
    int topFill = 0;  // filler rows shown above the top line of the editor

    // version control and diff
    VcsInfo vcs;
    unsigned vcsGen = 0;
    bool vcsPending = false, p4Asked = false, checkingOut = false;
    std::vector<u8> baseText;   // base revision, in the same form as the document
    LineIndex baseIdx;
    Doc baseDoc;
    std::vector<u64> baseHash;  // one hash per base line
    std::vector<u64> curHash;   // one hash per current line
    std::vector<Hunk> hunks;    // base -> current
    u64 diffDocVersion = NPOS;
    // Choices made with the three buttons, kept until the base changes
    // (submit, revert, sync). Keyed by the base lines they cover, which do
    // not move while you edit.
    struct Choice { u32 aStart, aCount; std::string yours; int choice; };
    std::vector<Choice> choices;
    // Aligned diff: blank filler rows on the shorter side of each change so
    // both sides keep the same number of rows and scroll together.
    struct Fill { u64 line, count, cum; };  // `count` rows before `line`; cum = running total
    std::vector<Fill> fillA, fillB;

    // Syntax highlighting: the language, and the tokenizer state at the start
    // of every kHlStep-th line (for this text and for the base revision).
    struct HlCache {
        std::vector<u32> states;
        u64 version = NPOS;
        // The state at the start of lines worked out recently (exactly): going
        // back up a line then costs one line, not up to kHlStep of them.
        std::unordered_map<u64, u32> lineStates;
    };
    const Lang* lang = nullptr;
    HlCache hl, hlBase;

    // Who changed what: blame of the latest revision (fetched when the diff
    // opens), and how the edited text differs from that revision.
    Blame blame;
    bool blameLoaded = false, blamePending = false;
    std::wstring blameError;
    unsigned blameGen = 0;
    std::vector<u64> headHash;   // per line of the blamed revision
    std::vector<Hunk> localHunks; // blamed revision -> current text
    u64 localVersion = NPOS;

    // Diff against a chosen revision (File History) instead of #have / HEAD.
    std::wstring baseSpec, baseLabel;

    bool binary = false;    // looks like binary data: the hex view opens with it
    bool forceHex = false;  // View > Show as Hex

    // Session backup of unsaved text (see saveSession).
    std::wstring backupName;
    u64 backupVersion = NPOS;

    // Extra carets / selections (Ctrl+Alt+click, Shift+Alt+., Alt+drag). The
    // main one stays in caret/anchor.
    // `pad`: the caret sits that many columns past the end of its line
    // (column selection over short lines); typing there fills in spaces first.
    struct Sel { u64 caret, anchor; int pad = 0; };
    std::vector<Sel> extra;
    int caretPad = 0;  // the same for the main caret

    // The file on disk as we last read or wrote it, to notice outside changes.
    FILETIME diskTime = {};
    u64 diskSize = 0;
    bool diskKnown = false;

    DocState() {
        // Keep extra carets on the same text while it changes.
        doc.onEdit = [this](u64 pos, u64 removed, u64 inserted) {
            auto map = [&](u64 x) { return x < pos ? x : x < pos + removed ? pos : x - removed + inserted; };
            for (Sel& e : extra) {
                e.caret = map(e.caret);
                e.anchor = map(e.anchor);
            }
        };
    }
};

struct ClosedTab {
    std::wstring path;
    u64 caret, top;
};

struct App {
    std::vector<ClosedTab> closed;  // for Ctrl+Shift+T, most recent last
    // open files; `d` is the one shown
    std::vector<std::unique_ptr<DocState>> tabs;
    DocState* d = nullptr;
    int tabHover = -1, tabCloseHover = -1;
    int tabFirst = 0;                         // first tab shown when they do not all fit
    RECT tabListRect = {};                    // the ▾ listing every tab (empty when all fit)
    bool tabListHot = false, tabListPress = false;
    std::vector<RECT> tabRects, tabCloseRects;

    HINSTANCE inst = nullptr;
    HWND frame = nullptr, view = nullptr;
    HMENU menu = nullptr;
    HACCEL accel = nullptr;


    // view state
    bool wrap = false, lineNumbers = true;
    std::vector<Row> rows;
    int cliW = 0, cliH = 0, visRows = 1, visCols = 1, gutterPx = 0, vshift = 0;
    bool caretOn = true, focused = false, selecting = false;
    // Selecting with the mouse (as in VS Code): by characters, by words (a
    // double click and drag) or by lines (a triple click, or the line numbers),
    // around what the first click took; and dragging the selection to move it
    // (Ctrl: copy). Past an edge the view scrolls, faster the further out.
    int selUnit = 0;                 // 0 characters, 1 words, 2 lines
    u64 selOrigA = 0, selOrigB = 0;  // what the first click took (a word, a line)
    ULONGLONG dblAt = 0;             // when the last double click was (a click soon after, near it: a triple click)
    POINT dblPt = {};
    bool dndPending = false, dndOn = false;  // pressed in the selection / dragging it
    POINT dndDown = {};
    u64 dndAt = 0;                   // where it would land
    bool revealCenter = false;       // the next time the caret is brought into view, from off screen: in the middle (find, go to)
    int zoomAcc = 0;                 // Ctrl+wheel: what is left over of a notch (touchpads send parts of one)
    int hwheelAcc = 0;               // sideways scrolling, the same
    // Auto-closed brackets and quotes: where the closing ones typed by the
    // editor are, while nothing else has changed the text (doc version acVer).
    std::vector<u64> acPos;
    u64 acVer = 0;
    int wheelAcc = 0;
    wchar_t pendingHigh = 0;
    bool inScrollUpdate = false;

    // drawing
    HFONT font = nullptr, uiFont = nullptr;
    std::wstring fontFace = L"Consolas";
    int fontPt = 11;
    int dpi = 96, cw = 8, ch = 16, statusH = 22;
    int uiTextH = 15;  // the height of a line in the UI font
    HDC memDC = nullptr;
    HBITMAP memBmp = nullptr;
    HGDIOBJ memOld = nullptr;
    int memW = 0, memH = 0;

    // single-byte ("ANSI") files
    UINT ansiCp = 1252;
    u16 ansi[256] = {};
    bool ansiReady = false;

    // find / replace
    wchar_t findBuf[256] = {}, replBuf[256] = {};
    bool findCase = false, findWord = false;

    // version control and diff
    HWND diffPane = nullptr, strip = nullptr;
    HWND diffHead = nullptr;  // the diff's header: what each side is, and previous / next change (under the file's tab)
    std::vector<u8> rowFill;         // parallel to rows: 1 = filler row
    Palette pal = makePalette(false);
    int themeMode = 0;               // 0 system, 1 light, 2 dark
    bool highlight = true;           // View > Syntax Highlighting

    // side pane (data view / Markdown preview)
    bool sideOn = true;              // on by default: JSON, XML and Markdown open with it
    HWND sideTree = nullptr, sidePreview = nullptr;
    DataTree data;                   // what the tree shows
    std::vector<bool> dataFilled;    // nodes whose children are in the tree
    const DocState* dataDoc = nullptr;
    u64 dataVersion = NPOS;
    bool treeUpdating = false;
    int mdScroll = 0;
    u64 mdSyncedTop = NPOS;
    bool sideShown = false;          // what layoutFrame last laid out
    // Movable dividers: share of the width for the diff's left side and for
    // the side pane; dragging one (1 = diff strip, 2 = side divider).
    double diffSplit = 0.5, sideSplit = 0.42;
    int dragSplit = 0, dragOffset = 0;
    RECT sideSplitRect = {};
    HWND sideSplitter = nullptr;
    HWND sideHex = nullptr, sideCsv = nullptr;
    int hexShift = 0;
    struct IconHit { RECT rc; int hunk, choice; };
    std::vector<IconHit> icons;      // choice buttons as last painted in the strip
    int hoverHunk = -1, hoverChoice = -1;
    int pressHunk = -1, pressChoice = -1;  // choice button held down
    int navHover = 0, navPress = 0;        // header arrows: 1 previous, 2 next
    int tabClosePress = -1;                // tab whose close button is held down
    std::wstring hint;               // shown in the status bar while hovering a button
    RECT navPrev = {}, navNext = {}; // previous / next change arrows in the header (g.diffHead's coordinates)
    bool diffOn = false, wrapBeforeDiff = false;
    int updatePct = -1;        // update download progress, -1 when none

    // editor extras
    bool showWs = false;             // View > Show Whitespace
    bool minimap = true;             // View > Minimap
    bool mmChars = true;             // the minimap draws characters (not blocks)
    bool mmSliderAlways = false;     // its slider shows always, not only under the mouse
    int mmW = 0;                     // its width; the text area (cliW) ends where it starts
    bool boxActive = false, boxDrag = false, altClicked = false;
    u64 boxL0 = 0, boxL1 = 0;        // column (box) selection: lines and columns of its corners
    int boxC0 = 0, boxC1 = 0;
    std::vector<std::wstring> recent;  // File > Open Recent, newest first
    HMENU recentMenu = nullptr, encMenu = nullptr, eolMenu = nullptr, revMenu = nullptr, layoutMenu = nullptr;

    // terminal panel (View > Terminal, Ctrl+`), below the editor
    HWND term = nullptr;
    bool termOn = false;
    double termSplit = 0.32;  // share of the window height

    std::wstring statusLeft, statusRight, title;
    u64 gotoLine = 0;
};

App g;

// Waiting for something slow (see awaitWork).
DWORD g_uiThread = 0;

struct Busy {
    int depth = 0;
    std::wstring label;
    ULONGLONG since = 0;
    int frame = 0;
    bool closeWanted = false;  // the window was closed during a wait: close after it
    // What was asked for during a wait that has to wait for its end (another
    // file to the front, a file to open, a command): done right after it,
    // in order, instead of being refused with a beep.
    std::vector<std::function<void()>> later;
} g_busy;
const UINT WM_APP_LATER = WM_APP + 83;

// Runs `f` now, or (during a wait) as soon as the wait is over.
bool deferWhileBusy(std::function<void()> f);

const UINT_PTR kTimerBusy = 10;

bool busy() { return g_busy.depth > 0; }
void paintBusy(HDC dc, RECT r);

// The spinner: eight squares around a circle, one bright, going round by
// the clock. The renderer is asked for a frame every tick while one is on
// screen (spinnersOn); a timer (spinTick, started by spinKick) keeps the
// places that show one up to date.
const UINT_PTR kTimerSpin = 22;
void spinKick();
int spinnerW() { return MulDiv(16, g.dpi, 96); }
void drawSpinner(HDC dc, int cx, int cy, COLORREF bg);
const wchar_t* bgWork();
ULONGLONG g_bgSince = 0;  // since when bgWork has had something

struct Project;  // a Git repository or Perforce workspace the folder view can show (see "the project view")
struct FolderView {
    HWND tree = nullptr, splitter = nullptr;
    Project* proj = nullptr;  // the project shown (the tree is its files), or none: folders on disk
    bool on = false;
    double split = 0.2;  // share of the window width
    std::wstring root;
    HTREEITEM rootItem = nullptr;
    struct Node { std::wstring path; int kind; bool filled; };  // kind: 0 file, 1 folder, 2 ".."
    std::vector<Node> nodes;  // item lParam -> node
    bool revealing = false;
    bool searching = false;  // the tree shows search results
};
FolderView g_fv;
bool g_fvStartOn = false;  // the folder view was open last time
bool g_panelsPending = false;  // starting: the layout's panels open after the first frame (nothing is saved till then)
unsigned g_gen = 0;  // source of unique ids for background work replies

INT_PTR dialogTheme(HWND dlg, UINT msg, WPARAM wp, LPARAM lp);
void scrollRows(int n);
void syncHexToEditor();
void hexScrollbar();
void syncCsvToEditor();
void saveSettings();
std::wstring formatTime(long long t);
bool findBarOpen();
void updateFindStatus(u64 hit);
void paintRowMatches(HDC dc, const Row& r, int y, const LayoutCfg& c);
void closeFindBar();
void showEditorMenu(POINT screen);
POINT caretPoint();
void onCommand(int id);
void layoutFrame();
bool sideVisible();
void updateSidePane();
void syncPreviewToEditor();
void themeSidePane();
void addTab();
bool isPristine(const DocState* d);
void paintTabs(HDC dc);
bool openInTab(const std::wstring& path);
int tabIndex(const DocState* d);
void activateTab(int i);
void fillRect(HDC dc, int l, int t, int r, int b, COLORREF c);
int edgeW();
COLORREF inlineOf(COLORREF c);
bool inlineSpan(const Doc& doc, u64 s, u64 e, const Doc& other, u64 otherLine, u64& x0, u64& x1);
int headerH();
int tabBarH();
int stripH();
int ctlH();
RECT glyphBox(const RECT& r);
int msgBox(HWND owner, const wchar_t* text, const wchar_t* title, UINT flags);
void invalidateTabs();
DocState* tabByVcsGen(unsigned gen);
COLORREF changeColor(u32 aCount, u32 bCount);
COLORREF tintOf(COLORREF c);
COLORREF fillTintOf(COLORREF c);
COLORREF edgeOf(COLORREF c);
COLORREF fillerColorB(u64 line);
void cmdChangelistFiles(bool show = true);
void cmdWorkspaceFiles(bool show = true);
void cmdHistory(bool show = true);
void scFollowFile();
bool multi();
void clearExtras();
void multiInsert(const std::string& t);
bool multiKey(WPARAM vk, bool ctrl, bool shift);
bool multiCopy();
void multiPaste(std::string s);
std::vector<std::pair<u64, u64>> selRanges();
void editEach(const std::function<void(DocState::Sel&, size_t)>& f);
void eraseSel(DocState::Sel& s);
std::string newlineText(u64 at, size_t& caretOff);
std::string indentUnit();
void toggleComment();
bool outdentCloser(u32 cp);
bool bracketPair(u64& a, u64& b);
void noteDiskState();
void addRecent(const std::wstring& path);
void rebuildRecentMenu();
void checkDisk(bool mayAsk);
void addCaretAt(u64 p);
int titleH();
void invalidateTitle();
void paintTitle(HDC dc);
void termFollowFile();
void fvTheme();
void toggleScripts();
void scriptsRefresh(bool force);
void scriptsTheme();
LRESULT onScriptsNotify(NMHDR* h);
void runScript(const std::wstring& path);
HWND g_scriptsTree();  // the Command Palette's list (null until first shown)
bool g_scriptsOn();
void showHideTerminal();
void toggleFolderView();
void updateMenu();
void fvInitGitHub(const std::wstring& folder);
void fvShellMenu(const std::wstring& path, POINT screen);

// ---- the file menu: what can be done with files, the same in every window
// that shows them (tabs, the folder view, Workspace Files, Changelists, the
// scripts). Each window adds it to its own menu (fileMenuAdd) and hands the
// command back (fileMenuRun). Its commands are FM_FIRST and up.
enum FileMenuCmd : UINT {
    FM_FIRST = 0x7C00, FM_OPEN = FM_FIRST, FM_DIFF, FM_HISTORY, FM_P4OPEN, FM_GITADD, FM_REVERT, FM_RENAME, FM_DELETE,
    FM_COPYPATH, FM_COPYNAME, FM_FOLDERVIEW, FM_EXPLORER, FM_TERMINAL, FM_SHELL, FM_LAST
};
struct FileMenu {
    size_t count = 0;           // how many files
    std::wstring first;         // the first of them (empty: not known yet, see fileMenuRun's paths)
    int kind = -1;              // 0 no source control, 1 Git, 2 Perforce; -1: found out from `first`
    bool folder = false;        // a folder, not files
    bool open = true;           // with Open (not on a tab: it is open)
    bool vcs = true;            // with the source-control commands (not in Changelists: it has its own)
    bool onDisk = true;
};
void fileMenuAdd(HMENU m, FileMenu& f);
bool fileMenuRun(UINT cmd, const FileMenu& f, const std::function<std::vector<std::wstring>()>& paths, HWND owner, POINT screen);
void fvStartSearch();
void fvFollow(bool force);
void fvShowProject();
bool fvFillProject(HTREEITEM item, size_t node);
void fvProjectSearch();
Project* projectOf(const DocState* d, bool create);
const std::wstring& projRoot(const Project* p);
std::wstring parentFolder(const std::wstring& p);
enum { DS_LEFT = 0, DS_RIGHT = 1, DS_TOP = 2, DS_BOTTOM = 3, DS_FLOAT = 4 };      // where a panel group docks
enum { DP_FOLDER = 0, DP_SIDE = 1, DP_TERMINAL = 2, DP_CHANGES = 3, DP_WORKSPACE = 4, DP_HISTORY = 5, DP_SCRIPTS = 6, DP_COUNT = 7 };  // the dockable panels
bool dockShowing(int id);
void dockSideChanged();
void saveDock();
void loadDockSettings(const wchar_t* f);
void paintDockSplits(HDC dc);
void dockTheme();
void dockFront(int id);
void dockInvalidate();
std::vector<DocState*> dockTabOrder();
int docGroupOrdinal(const DocState* d);
bool docIsFront(const DocState* d);
void dockOpenIn(int ordinal);
void docPlace(DocState* d);
void docToFront(DocState* d);
void dockRestoreDone();
void rebuildLayoutMenu();
std::wstring pickChangelist(HWND owner, const std::wstring& cwd, const std::wstring& label);
std::wstring p4Into(const std::wstring& change);
void marksRefreshSoon();
void marksReset();
void fileDragStart(HWND from, const std::vector<std::wstring>& paths, const std::vector<std::pair<int, int>>& clFiles, bool folder);
void fileDropFromOutside(const std::vector<std::wstring>& files);
bool fileDragging();
void cmdLayoutSave();
void cmdLayouts();
void dockApplyOpen(bool starting);
void dockOpenLater();
void cmdLayoutLoad(size_t i);
void cmdLayoutDelete(size_t i);
void cmdLayoutReset();
void docCurrent(DocState* was);
void docFocus();
void docAttach(DocState* d);
void docDetach(DocState* d);
DocState* docNeighbor(const DocState* d);
struct DockPanel;
void dockMoveTab(DockPanel* p, int dir);
void paintPassive(DocState* d);
void passiveWheel(DocState* d, int delta);
void boxRebuild();
bool boxPoint(int x, int y, u64& line, int& col);
void showEncodingMenu(POINT screen);
void detectLang();
bool isWordByte(u8 b);
bool findNext(bool down);

// ====================================================================== helpers

u64 selMin() { return std::min(g.d->caret, g.d->anchor); }
u64 selMax() { return std::max(g.d->caret, g.d->anchor); }
bool hasSel() { return g.d->caret != g.d->anchor; }

void ensureAnsiTable() {
    if (g.ansiReady) return;
    UINT cp = GetACP();
    CPINFO info;
    if (cp == CP_UTF8 || !GetCPInfo(cp, &info) || info.MaxCharSize != 1) cp = 1252;
    g.ansiCp = cp;
    for (int i = 0; i < 256; i++) {
        char c = (char)i;
        wchar_t w = 0;
        if (MultiByteToWideChar(cp, 0, &c, 1, &w, 1) != 1 || w == 0) w = 0xFFFD;
        g.ansi[i] = (i < 0x80) ? (u16)i : (u16)w;
    }
    g.ansiReady = true;
}

LayoutCfg cfg() {
    LayoutCfg c;
    c.wrapCols = g.wrap ? std::max(g.visCols - 1, 8) : 0;
    c.tabw = 4;
    c.ansi = g.d->enc == FE_ANSI ? g.ansi : nullptr;
    return c;
}

UINT docCodepage() { return g.d->enc == FE_ANSI ? g.ansiCp : CP_UTF8; }

std::string toDocBytes(const wchar_t* w, int n) {
    std::string s;
    if (n <= 0) return s;
    int k = WideCharToMultiByte(docCodepage(), 0, w, n, nullptr, 0, nullptr, nullptr);
    if (k <= 0) return s;
    s.resize((size_t)k);
    WideCharToMultiByte(docCodepage(), 0, w, n, &s[0], k, nullptr, nullptr);
    return s;
}

std::wstring fromDocBytes(const std::string& s) {
    std::wstring w;
    if (s.empty()) return w;
    int k = MultiByteToWideChar(docCodepage(), 0, s.data(), (int)s.size(), nullptr, 0);
    if (k <= 0) return w;
    w.resize((size_t)k);
    MultiByteToWideChar(docCodepage(), 0, s.data(), (int)s.size(), &w[0], k);
    return w;
}

std::wstring widenUtf8(const std::string& s) {
    std::wstring w;
    if (s.empty()) return w;
    int k = MultiByteToWideChar(CP_UTF8, 0, s.data(), (int)s.size(), nullptr, 0);
    if (k <= 0) return w;
    w.resize((size_t)k);
    MultiByteToWideChar(CP_UTF8, 0, s.data(), (int)s.size(), &w[0], k);
    return w;
}

std::wstring fileNameOf(const std::wstring& p) {
    if (p.empty()) return L"Untitled";
    size_t i = p.find_last_of(L"\\/");
    return i == std::wstring::npos ? p : p.substr(i + 1);
}

void errorBox(const wchar_t* what, const std::wstring& path, DWORD err) {
    wchar_t sys[512] = L"";
    if (err)
        FormatMessageW(FORMAT_MESSAGE_FROM_SYSTEM | FORMAT_MESSAGE_IGNORE_INSERTS, nullptr, err, 0, sys, 512,
                       nullptr);
    std::wstring msg = std::wstring(what) + L"\n\n" + path;
    if (sys[0]) msg += std::wstring(L"\n\n") + sys;
    msgBox(g.frame, msg.c_str(), kAppName, MB_OK | MB_ICONERROR);
}

std::wstring humanSize(u64 n) {
    wchar_t b[64];
    if (n < 1024) swprintf(b, 64, L"%llu bytes", (unsigned long long)n);
    else if (n < (1ull << 20)) swprintf(b, 64, L"%.1f KB", (double)n / 1024.0);
    else if (n < (1ull << 30)) swprintf(b, 64, L"%.1f MB", (double)n / (double)(1ull << 20));
    else swprintf(b, 64, L"%.2f GB", (double)n / (double)(1ull << 30));
    return b;
}

COLORREF blend(COLORREF a, COLORREF b, int pctA) {
    int r = (GetRValue(a) * pctA + GetRValue(b) * (100 - pctA)) / 100;
    int gg = (GetGValue(a) * pctA + GetGValue(b) * (100 - pctA)) / 100;
    int bb = (GetBValue(a) * pctA + GetBValue(b) * (100 - pctA)) / 100;
    return RGB(r, gg, bb);
}

// ====================================================================== fonts and metrics

void makeFonts() {
    themeSetDpi(g.dpi);  // called at start-up and whenever the window moves to a display with another DPI
    if (g.font) DeleteObject(g.font);
    LOGFONTW lf = {};
    lf.lfHeight = -MulDiv(g.fontPt, g.dpi, 72);
    lf.lfWeight = FW_NORMAL;
    lf.lfCharSet = DEFAULT_CHARSET;
    lf.lfQuality = CLEARTYPE_QUALITY;
    lf.lfPitchAndFamily = FIXED_PITCH | FF_MODERN;
    lstrcpynW(lf.lfFaceName, g.fontFace.c_str(), LF_FACESIZE);
    g.font = CreateFontIndirectW(&lf);

    HDC dc = GetDC(g.frame);
    HGDIOBJ old = SelectObject(dc, g.font);
    TEXTMETRICW tm = {};
    GetTextMetricsW(dc, &tm);
    SelectObject(dc, old);
    ReleaseDC(g.frame, dc);
    g.ch = std::max<int>(1, tm.tmHeight + tm.tmExternalLeading);
    g.cw = std::max<int>(1, tm.tmAveCharWidth);

    if (g.uiFont) DeleteObject(g.uiFont);
    NONCLIENTMETRICSW ncm = {};
    ncm.cbSize = sizeof(ncm);
    // The UI as Visual Studio Code sets it: Segoe UI at 13 px, rows and the
    // status bar 22 px, tab rows and the title bar 35 px (see stripH, ctlH).
    {
        LOGFONTW uf = {};
        if (SystemParametersInfoForDpi(SPI_GETNONCLIENTMETRICS, sizeof(ncm), &ncm, 0, (UINT)g.dpi)) uf = ncm.lfMessageFont;
        uf.lfHeight = -MulDiv(13, g.dpi, 96);
        uf.lfWeight = FW_NORMAL;
        uf.lfQuality = CLEARTYPE_QUALITY;
        lstrcpynW(uf.lfFaceName, L"Segoe UI", LF_FACESIZE);
        g.uiFont = CreateFontIndirectW(&uf);
        if (!g.uiFont) g.uiFont = (HFONT)GetStockObject(DEFAULT_GUI_FONT);
        g.statusH = MulDiv(22, g.dpi, 96);
    }
    HDC udc = GetDC(g.frame);
    HGDIOBJ uold = SelectObject(udc, g.uiFont);
    TEXTMETRICW um = {};
    GetTextMetricsW(udc, &um);
    SelectObject(udc, uold);
    ReleaseDC(g.frame, udc);
    g.uiTextH = std::max<int>(1, um.tmHeight);
    vg::defaultFont(g.uiFont);       // where no font was chosen (or a dialog's from Windows was)
    uiTheme(g.pal, g.uiFont, g.dpi);  // the app's controls: the same font, colours and size
}

// Minimap geometry: 1 x 2 pixels per character, 2 x 4 from 200% (as VS Code
// rounds it), and a narrow gutter on its left for version-control marks.
int mmScale() { return g.dpi >= 192 ? 2 : 1; }
int mmGutter() { return MulDiv(8, g.dpi, 96); }

// VS Code's rule: the minimap shows as many columns as the text area beside
// it, up to 120.
int minimapWidth(int textW) {
    if (!g.minimap || textW <= 0) return 0;
    const int s = mmScale();
    int w = std::max(0, (textW - MulDiv(2, g.dpi, 96)) * s / (g.cw + s)) + mmGutter();
    return std::min(w, 120 * s);
}

void computeMetrics() {
    RECT rc;
    GetClientRect(g.view, &rc);
    g.cliW = rc.right;
    g.cliH = rc.bottom;
    if (g.lineNumbers) {
        u64 est = g.d->doc.linesKnown() ? g.d->doc.newlineCount() + 1 : std::max<u64>(g.d->doc.size() / 32, 9999);
        int digits = 1;
        while (est >= 10) {
            est /= 10;
            digits++;
        }
        if (digits < 3) digits = 3;
        g.gutterPx = (digits + 2) * g.cw;
    } else {
        g.gutterPx = g.cw / 2;
    }
    g.mmW = std::min<int>(minimapWidth((int)rc.right - g.gutterPx), std::max<int>(0, (int)rc.right - g.gutterPx));
    g.cliW = rc.right - g.mmW;
    g.visCols = std::max(1, (g.cliW - g.gutterPx) / g.cw);
    g.visRows = std::max(1, g.cliH / g.ch);
}

// ---- aligned diff rows
//
// Each change gets max(lines removed, lines added) rows on both sides; the
// shorter side is padded with filler rows after its lines. Outside changes
// the two sides match line for line, so a row on the left is always level
// with the same row on the right and both scroll exactly together.

bool alignOn() { return g.diffOn && (!g.d->fillA.empty() || !g.d->fillB.empty()); }

u64 fillsUpTo(const std::vector<DocState::Fill>& f, u64 line) {  // filler rows before or at `line`
    auto it = std::upper_bound(f.begin(), f.end(), line, [](u64 l, const DocState::Fill& x) { return l < x.line; });
    return it == f.begin() ? 0 : (it - 1)->cum;
}

u64 fillAt(const std::vector<DocState::Fill>& f, u64 line) {  // filler rows right before `line`
    auto it = std::lower_bound(f.begin(), f.end(), line, [](const DocState::Fill& x, u64 l) { return x.line < l; });
    return it != f.end() && it->line == line ? it->count : 0;
}

u64 alignedA(u64 a) { return a + fillsUpTo(g.d->fillA, a); }
u64 alignedB(u64 b) { return b + fillsUpTo(g.d->fillB, b); }

void buildFills() {
    g.d->fillA.clear();
    g.d->fillB.clear();
    for (const Hunk& h : g.d->hunks) {
        if (h.aCount > h.bCount) g.d->fillB.push_back({(u64)h.bStart + h.bCount, (u64)(h.aCount - h.bCount), 0});
        if (h.bCount > h.aCount) g.d->fillA.push_back({(u64)h.aStart + h.aCount, (u64)(h.bCount - h.aCount), 0});
    }
    for (auto* f : {&g.d->fillA, &g.d->fillB}) {
        u64 cum = 0;
        for (auto& x : *f) x.cum = (cum += x.count);
    }
}

// First aligned row shown at the top of both panes.
u64 alignedTop() {
    if (!g.d->doc.linesKnown()) return 0;
    u64 t = alignedB(g.d->doc.lineOf(g.d->top));
    return t >= (u64)g.d->topFill ? t - (u64)g.d->topFill : 0;
}

void relayout() {
    computeMetrics();
    LayoutCfg c = cfg();
    u64 size = g.d->doc.size();
    if (g.d->top > size) g.d->top = size;
    if (g.d->caret > size) g.d->caret = size;
    if (g.d->anchor > size) g.d->anchor = size;
    g.d->top = rowContaining(g.d->doc, g.d->top, c).start;
    g.rows.clear();
    g.rowFill.clear();
    const bool al = alignOn() && g.d->doc.linesKnown();
    const size_t cap = (size_t)g.visRows + 1;
    auto push = [&](const Row& r, bool fill) {
        g.rows.push_back(r);
        g.rowFill.push_back(fill ? 1 : 0);
    };
    Row r = rowAt(g.d->doc, g.d->top, c);
    u64 line = al ? g.d->doc.lineOf(g.d->top) : 0;
    if (al) {
        g.d->topFill = (int)std::min<u64>((u64)std::max(0, g.d->topFill), fillAt(g.d->fillB, line));
        for (int k = 0; k < g.d->topFill && g.rows.size() < cap; k++) push(r, true);
    } else {
        g.d->topFill = 0;
    }
    push(r, false);
    while (g.rows.size() < cap) {
        Row nx;
        const bool has = nextRow(g.d->doc, r, c, nx);
        if (al && ((r.hard && r.end < r.next) || !has)) {
            line++;
            // Filler rows stand in for lines that exist only on the left. A
            // click on one lands on the real line below it.
            u64 n = fillAt(g.d->fillB, line);
            for (u64 k = 0; k < n && g.rows.size() < cap; k++) push(has ? nx : r, true);
        }
        if (!has || g.rows.size() >= cap) break;
        r = nx;
        push(r, false);
    }
}

// Aligned diff: total rows (the longer of the two padded sides).
u64 alignedTotal() {
    u64 a = alignedA(g.d->baseHash.size()), b = alignedB(g.d->doc.newlineCount() + 1);
    return std::max(a, b);
}

// Puts aligned row `row` at the top of both panes.
void setTopRow(u64 row) {
    const u64 lines = g.d->doc.newlineCount() + 1;
    u64 lo = 0, hi = lines;  // smallest line whose aligned row is at or below `row`
    while (lo < hi) {
        u64 mid = (lo + hi) / 2;
        if (alignedB(mid) < row) lo = mid + 1;
        else hi = mid;
    }
    if (lo >= lines) lo = lines - 1;
    g.d->top = g.d->doc.lineStart(lo);
    u64 at = alignedB(lo);
    g.d->topFill = at > row ? (int)std::min<u64>(at - row, fillAt(g.d->fillB, lo)) : 0;
}

void updateScrollbars() {
    if (g.inScrollUpdate) return;
    g.inScrollUpdate = true;
    SCROLLINFO si = {};
    si.cbSize = sizeof(si);
    si.fMask = SIF_RANGE | SIF_PAGE | SIF_POS | SIF_DISABLENOSCROLL;
    if (alignOn() && g.d->doc.linesKnown()) {
        // In the diff the scroll bar counts aligned rows, so the thumb means
        // the same place in both panes.
        u64 total = alignedTotal();
        si.nMin = 0;
        si.nMax = (int)std::min<u64>(total + (u64)g.visRows / 2, 0x7FFFFFFF);
        si.nPage = (UINT)std::max(1, g.visRows);
        si.nPos = (int)std::min<u64>(alignedTop(), 0x7FFFFFFF);
        g.vshift = 0;
    } else {
        u64 size = g.d->doc.size();
        int sh = 0;
        while ((size >> sh) > 0x3FFFFFFFull) sh++;
        g.vshift = sh;
        u64 visBytes = g.rows.empty() ? 0 : g.rows.back().next - g.d->top;
        si.nMin = 0;
        si.nMax = (int)(size >> sh);
        si.nPage = (UINT)std::max<u64>(1, visBytes >> sh);
        si.nPos = (int)(g.d->top >> sh);
        bool allVisible = g.d->top == 0 && !g.rows.empty() && g.rows.back().next >= size &&
                          (int)g.rows.size() <= g.visRows;
        if (allVisible) si.nPage = (UINT)si.nMax + 1;
    }
    SetScrollInfo(g.view, SB_VERT, &si, TRUE);

    if (!g.wrap) {
        LayoutCfg c = cfg();
        int maxCols = 0;
        for (const Row& r : g.rows) maxCols = std::max(maxCols, colOf(g.d->doc, r, r.end, c));
        si.nMin = 0;
        si.nMax = std::max(maxCols + 1, g.d->hcol + g.visCols - 1);
        si.nPage = (UINT)g.visCols;
        si.nPos = g.d->hcol;
        SetScrollInfo(g.view, SB_HORZ, &si, TRUE);
    }
    g.inScrollUpdate = false;
}

void recomputeDiff() {
    g.d->hunks.clear();
    g.d->diffDocVersion = g.d->doc.version();
    if (!g.d->vcs.haveBase || g.d->doc.size() > kDiffMax || !g.d->doc.linesKnown()) {
        buildFills();
        return;
    }
    std::vector<u64> cur;
    hashDocLines(g.d->doc, cur);
    g.d->hunks = diffLines(g.d->baseHash, cur);
    g.d->curHash.swap(cur);
    buildFills();
}

std::wstring vcsText() {
    if (g.d->vcs.kind == VcsKind::None) return L"";
    std::wstring s = g.d->vcs.kind == VcsKind::Git ? L"git: " : L"p4: ";
    if (g.d->vcs.toolMissing) return s + (g.d->vcs.kind == VcsKind::Git ? L"git.exe not found      " : L"p4.exe not found      ");
    s += g.d->vcs.label;
    if (g.d->checkingOut) return s + L" (checking out\x2026)      ";
    if (g.d->vcs.kind == VcsKind::Perforce) s += g.d->vcs.opened ? L" (" + g.d->vcs.action + L")" : L" (not checked out)";
    else if (!g.d->vcs.tracked) s += L" (new file)";
    if (g.d->vcs.haveBase && g.d->doc.size() <= kDiffMax) {
        wchar_t b[48];
        if (g.d->hunks.empty()) swprintf(b, 48, L", no changes");
        else swprintf(b, 48, L", %d change%ls", (int)g.d->hunks.size(), g.d->hunks.size() == 1 ? L"" : L"s");
        s += b;
    }
    return s + L"      ";
}

void updateStatus() {
    LayoutCfg c = cfg();
    wchar_t b[256];
    Row r = rowContaining(g.d->doc, g.d->caret, c);
    int col = colOf(g.d->doc, r, g.d->caret, c) + 1;
    std::wstring left;
    if (g.d->doc.linesKnown()) {
        swprintf(b, 256, L"Ln %llu, Col %d", (unsigned long long)g.d->doc.lineOf(g.d->caret) + 1, col);
        left = b;
    } else {
        u64 total = g.d->index ? g.d->index->size() : 0;
        u64 done = g.d->index ? g.d->index->progressBytes() : 0;
        int pct = total ? (int)(done * 100 / total) : 0;
        swprintf(b, 256, L"Col %d    Counting lines\x2026 %d%%", col, pct);
        left = b;
    }
    if (multi()) {
        swprintf(b, 256, L"    %llu carets", (unsigned long long)g.d->extra.size() + 1);
        left += b;
    } else if (hasSel()) {
        swprintf(b, 256, L"    %llu bytes selected", (unsigned long long)(selMax() - selMin()));
        left += b;
    }
    if (!g.hint.empty()) left = g.hint;
    static const wchar_t* const encNames[] = {L"UTF-8", L"UTF-8 with BOM", L"UTF-16 LE", L"UTF-16 BE", L"ANSI"};
    std::wstring upd;
    if (g.updatePct >= 0) {
        swprintf(b, 256, L"Downloading update\x2026 %d%%      ", g.updatePct);
        upd = b;
    }
    std::wstring langText;
    if (g.highlight && g.d->lang) langText = widenUtf8(langName(g.d->lang)) + L"      ";
    std::wstring zoom;
    if (g.fontPt != 11) {
        swprintf(b, 256, L"%d%%      ", (g.fontPt * 100 + 5) / 11);
        zoom = b;
    }
    std::wstring right = upd + vcsText() + langText + zoom + humanSize(g.d->doc.size()) + L"      " + encNames[g.d->enc] + L"      " +
                         (g.d->crlf ? L"Windows (CRLF)" : L"Unix (LF)");
    if (left != g.statusLeft || right != g.statusRight) {
        g.statusLeft = left;
        g.statusRight = right;
        RECT rc;
        GetClientRect(g.frame, &rc);
        rc.top = rc.bottom - g.statusH;
        InvalidateRect(g.frame, &rc, FALSE);
    }
    std::wstring title = (g.d->doc.modified() ? L"*" : L"") + fileNameOf(g.d->path) + L" - " + kAppName;
    if (title != g.title) {
        g.title = title;
        SetWindowTextW(g.frame, title.c_str());
        invalidateTitle();
        invalidateTabs();  // the tab shows the modified dot too
    }
    // Perforce keeps files read-only until they are checked out: check it out
    // (or offer to, if automatic checkout is off) the first time it is edited.
    if (g.d->vcs.kind == VcsKind::Perforce && !g.d->vcs.opened && !g.d->p4Asked && g.d->doc.modified()) {
        g.d->p4Asked = true;
        PostMessageW(g.frame, WM_APP_P4ASK, 0, 0);
    }
}

void ensureCaretVisible() {
    relayout();
    LayoutCfg c = cfg();
    int full = std::max(1, g.visRows);
    bool vis = false;
    for (int i = 0; i < (int)g.rows.size() && i < full; i++) {
        if (!g.rowFill[(size_t)i] && rowHas(g.d->doc, g.rows[(size_t)i], g.d->caret)) {
            vis = true;
            break;
        }
    }
    Row r = rowContaining(g.d->doc, g.d->caret, c);
    const bool center = g.revealCenter;
    g.revealCenter = false;
    if (!vis && center) {  // a jump (find, go to line): the caret's row in the middle, as VS Code does
        g.d->topFill = 0;
        u64 t = r.start;
        for (int i = 0; i < full / 2; i++) {
            Row pv;
            if (!prevRow(g.d->doc, t, c, pv)) break;
            t = pv.start;
        }
        g.d->top = t;
        relayout();
    } else if (!vis) {
        g.d->topFill = 0;
        if (g.d->caret < g.d->top) {
            g.d->top = r.start;
        } else {
            u64 t = r.start;
            for (int i = 0; i < full - 1; i++) {
                Row pv;
                if (!prevRow(g.d->doc, t, c, pv)) break;
                t = pv.start;
            }
            g.d->top = t;
        }
        relayout();
        // Filler rows can push the caret below the window: scroll on until it shows.
        for (int guard = 0; guard < 4096; guard++) {
            bool shown = false;
            for (int i = 0; i < (int)g.rows.size() && i < full; i++)
                if (!g.rowFill[(size_t)i] && rowHas(g.d->doc, g.rows[(size_t)i], g.d->caret)) shown = true;
            if (shown || g.d->caret < g.d->top) break;
            scrollRows(1);
            relayout();
        }
    }
    if (g.wrap) {
        g.d->hcol = 0;
    } else {
        int col = colOf(g.d->doc, r, g.d->caret, c);
        if (col < g.d->hcol) g.d->hcol = std::max(0, col - 8);
        else if (col >= g.d->hcol + g.visCols - 1) g.d->hcol = std::max(0, col - g.visCols + 2);
    }
}

int headerH();
int tabBarH();
int stripH();
int ctlH();
RECT glyphBox(const RECT& r);
int msgBox(HWND owner, const wchar_t* text, const wchar_t* title, UINT flags);
void invalidateTabs();
DocState* tabByVcsGen(unsigned gen);

// What every file is drawn with: when any of it changes, the files shown
// beside the one being edited are drawn again too.
u64 viewSettingsSig() {
    u64 s = (u64)g.fontPt * 131 + (u64)g.dpi;
    s = s * 131 + (u64)g.cw;
    s = s * 131 + (u64)g.ch;
    for (bool b : {g.wrap, g.lineNumbers, g.showWs, g.minimap, g.mmChars, g.highlight, g.pal.dark}) s = s * 2 + (b ? 1 : 0);
    return s;
}

void refresh(bool followCaret) {
    if (!g.view) return;
    static u64 lastSig = 0;
    if (const u64 sig = viewSettingsSig(); sig != lastSig) {
        lastSig = sig;
        dockInvalidate();
    }
    if (g.sideTree) {
        const bool want = sideVisible();
        if (want != g.sideShown) {
            g.sideShown = want;
            layoutFrame();
            updateSidePane();
        } else if (want && g.dataDoc == g.d && g.dataVersion != g.d->doc.version()) {
            SetTimer(g.frame, kTimerSide, 400, nullptr);  // the tree follows once typing pauses
        }
    }
    if (g.d->vcs.haveBase && g.d->diffDocVersion != g.d->doc.version()) {
        if (g.d->doc.size() <= kDiffInstant) recomputeDiff();
        else SetTimer(g.frame, kTimerDiff, 150, nullptr);
    }
    if (followCaret) ensureCaretVisible();
    else relayout();
    updateScrollbars();
    InvalidateRect(g.view, nullptr, FALSE);
    if (g.diffOn && g.diffPane) {
        InvalidateRect(g.diffPane, nullptr, FALSE);
        InvalidateRect(g.strip, nullptr, FALSE);
        RECT hd = {0, 0, 32767, titleH() + tabBarH() + headerH()};
        if (g.diffHead) InvalidateRect(g.diffHead, nullptr, FALSE);  // (the diff's header is its own window)
        InvalidateRect(g.frame, &hd, FALSE);
        // Paint all three now, together. Otherwise, while the scroll bar
        // thumb is dragged, Windows repaints the editor (it owns the scroll
        // bar) right away but the left pane and strip only later, and the
        // two sides visibly drift apart until the mouse stops.
        UpdateWindow(g.view);
        UpdateWindow(g.diffPane);
        UpdateWindow(g.strip);
    }
    updateStatus();
    if (g.sideShown && g.sidePreview && IsWindowVisible(g.sidePreview)) {
        InvalidateRect(g.sidePreview, nullptr, FALSE);  // laid out again if the text changed
        syncPreviewToEditor();
    }
    if (g.sideShown && g.sideHex && IsWindowVisible(g.sideHex)) {
        syncHexToEditor();
        hexScrollbar();
        InvalidateRect(g.sideHex, nullptr, FALSE);
    }
    if (g.sideShown && g.sideCsv && IsWindowVisible(g.sideCsv)) {
        syncCsvToEditor();
        InvalidateRect(g.sideCsv, nullptr, FALSE);  // re-read if the text changed
    }
}

void scrollRows(int n) {
    LayoutCfg c = cfg();
    if (alignOn() && g.d->doc.linesKnown()) {
        // Step through filler rows too, one row at a time, so the editor and
        // the left pane move by exactly the same amount.
        for (int i = 0; i < std::abs(n); i++) {
            if (n > 0) {
                if (g.d->topFill > 0) {
                    g.d->topFill--;
                    continue;
                }
                Row nx;
                if (!nextRow(g.d->doc, rowAt(g.d->doc, g.d->top, c), c, nx)) break;
                g.d->top = nx.start;
                g.d->topFill = (int)fillAt(g.d->fillB, g.d->doc.lineOf(g.d->top));
            } else {
                if ((u64)g.d->topFill < fillAt(g.d->fillB, g.d->doc.lineOf(g.d->top))) {
                    g.d->topFill++;
                    continue;
                }
                Row pv;
                if (!prevRow(g.d->doc, g.d->top, c, pv)) break;
                g.d->top = pv.start;
                g.d->topFill = 0;
            }
        }
        return;
    }
    Row r = rowAt(g.d->doc, g.d->top, c);
    if (n > 0) {
        for (int i = 0; i < n; i++) {
            Row nx;
            if (!nextRow(g.d->doc, r, c, nx)) break;
            r = nx;
        }
    } else {
        for (int i = 0; i < -n; i++) {
            Row pv;
            if (!prevRow(g.d->doc, r.start, c, pv)) break;
            r = pv;
        }
    }
    g.d->top = r.start;
}

// ====================================================================== painting

void ensureBackBuffer(HDC ref) {
    if (g.memDC && g.memW >= g.cliW + g.mmW && g.memH >= g.cliH) return;
    if (g.memDC) {
        SelectObject(g.memDC, g.memOld);
        DeleteObject(g.memBmp);
        DeleteDC(g.memDC);
    }
    g.memW = std::max(g.cliW + g.mmW, 1) + 64;
    g.memH = std::max(g.cliH, 1) + 64;
    g.memDC = CreateCompatibleDC(ref);
    g.memBmp = CreateCompatibleBitmap(ref, g.memW, g.memH);
    g.memOld = SelectObject(g.memDC, g.memBmp);
}

// ---- syntax highlighting glue

const u64 kHlStep = 256;               // keep the tokenizer state every 256 lines
const u64 kHlLineCap = 64u << 10;      // longer lines are coloured only in their first 64 KB

bool hlOn() { return g.highlight && g.d && g.d->lang; }

// Colours (or only follows the state through) line `line` of `d`.
u32 hlLex(const Doc& d, const Lang* lang, u64 line, u32 st, std::vector<u8>* kinds) {
    u64 s = d.lineStart(line), e = d.lineStart(line + 1);
    u64 n = std::min(e - s, kHlLineCap);
    static std::vector<u8> t;  // one buffer for every line (no allocation per line)
    if (t.size() < n) t.resize((size_t)n);
    size_t len = (size_t)d.copy(s, t.data(), n);
    while (len && (t[len - 1] == '\n' || t[len - 1] == '\r')) len--;
    if (kinds) kinds->assign(len, (u8)HL_TEXT);
    return highlightLine(lang, t.data(), len, st, kinds ? kinds->data() : nullptr);
}

// Seconds on a fine clock.
double nowSec() {
    static LARGE_INTEGER f = {};
    if (!f.QuadPart) QueryPerformanceFrequency(&f);
    LARGE_INTEGER c;
    QueryPerformanceCounter(&c);
    return (double)c.QuadPart / (double)f.QuadPart;
}

const UINT_PTR kTimerHl = 21;

// Works the saved states forward towards `need` (a state index) for at most
// `ms`; true once there.
bool hlAdvance(const Doc& d, const Lang* lang, DocState::HlCache& c, u64 need, double ms) {
    if (c.states.empty()) c.states.push_back(0);
    const double stop = nowSec() + ms / 1000.0;
    while (c.states.size() <= need) {
        u64 l0 = (c.states.size() - 1) * kHlStep;
        u32 st = c.states.back();
        for (u64 l = l0; l < l0 + kHlStep; l++) st = hlLex(d, lang, l, st, nullptr);
        c.states.push_back(st);
        if (nowSec() > stop) return c.states.size() > need;
    }
    return true;
}

// Tokenizer state at the start of `line`, from the nearest saved state. Far
// below what has been worked out (huge files), it works forward a bounded
// amount per paint and starts fresh a little above the line meanwhile.
u32 hlStateAt(const Doc& d, const Lang* lang, DocState::HlCache& c, u64 line, bool* exact = nullptr) {
    if (auto it = c.lineStates.find(line); it != c.lineStates.end()) {
        if (exact) *exact = true;
        return it->second;
    }
    const u64 need = line / kHlStep;
    // A few milliseconds per paint at most, so scrolling never waits on it; the
    // rest is done between messages (kTimerHl) and the view repainted then.
    if (!hlAdvance(d, lang, c, need, 3.0) && g.frame) SetTimer(g.frame, kTimerHl, 1, nullptr);
    u64 from;
    u32 st;
    if (c.states.size() > need) {
        from = need * kHlStep;
        st = c.states[need];
    } else {
        from = line > 64 ? line - 64 : 0;
        st = 0;
    }
    const bool ok = c.states.size() > need;  // from a saved state, not a guess
    if (exact) *exact = ok;
    if (c.lineStates.size() > 20000) c.lineStates.clear();
    for (u64 l = from; l < line; l++) {
        if (ok) c.lineStates[l] = st;
        st = hlLex(d, lang, l, st, nullptr);
    }
    if (ok) c.lineStates[line] = st;
    return st;
}

// Drops saved states that an edit may have changed.
void hlSync(const Doc& d, DocState::HlCache& c) {
    if (c.version == d.version()) return;
    c.version = d.version();
    c.lineStates.clear();
    if (d.size() < (8u << 20) || !d.linesKnown()) {
        c.states.clear();  // small: start over, it is quick
        return;
    }
    // Large: keep what lies above the caret and the view (edits happen there).
    u64 keep = std::min(d.lineOf(std::min(g.d->caret, g.d->top)) / kHlStep + 1, (u64)c.states.size());
    c.states.resize((size_t)keep);
}

// Colours for one paint: lines in order, each line lexed once.
struct HlPainter {
    const Doc* d = nullptr;
    const Lang* lang = nullptr;
    DocState::HlCache* cache = nullptr;
    u64 line = NPOS;
    u32 endState = 0;
    bool exact = false;  // endState came from a saved state
    std::vector<u8> kinds;

    // Kinds for the row starting at byte `rowStart` of line `ln`, or null.
    const u8* row(u64 ln, u64 rowStart, u64 rowEnd) {
        if (!lang || !d->linesKnown()) return nullptr;
        if (ln != line) {
            bool ok = exact;
            u32 st = (line != NPOS && ln == line + 1) ? endState : hlStateAt(*d, lang, *cache, ln, &ok);
            endState = hlLex(*d, lang, ln, st, &kinds);
            exact = ok;
            if (ok) cache->lineStates[ln + 1] = endState;  // the next line's start, for whoever comes next
            kinds.resize(kinds.size() + 2, (u8)HL_TEXT);  // a line break the row may include
            line = ln;
        }
        u64 off = rowStart - d->lineStart(ln);
        // Rows past the coloured part of a very long line stay plain.
        return off + (rowEnd - rowStart) <= kinds.size() ? kinds.data() + off : nullptr;
    }
};

COLORREF hlColor(u8 kind) {
    // Visual Studio-like colours for each theme.
    static const COLORREF dark[HL_COUNT] = {
        0,                   // text
        RGB(86, 156, 214),   // keyword
        RGB(78, 201, 176),   // type
        RGB(86, 156, 214),   // literal
        RGB(220, 220, 170),  // function
        RGB(214, 157, 133),  // string
        RGB(181, 206, 168),  // number
        RGB(106, 153, 85),   // comment
        RGB(189, 99, 197),   // preprocessor / macros
        RGB(86, 156, 214),   // tag
        RGB(156, 220, 254),  // attribute / key
        RGB(181, 206, 168),  // inserted
        RGB(240, 120, 110),  // deleted
    };
    static const COLORREF light[HL_COUNT] = {
        0,
        RGB(0, 0, 255),
        RGB(43, 145, 175),
        RGB(0, 0, 255),
        RGB(116, 83, 31),
        RGB(163, 21, 21),
        RGB(9, 134, 88),
        RGB(0, 128, 0),
        RGB(128, 0, 128),
        RGB(128, 0, 0),
        RGB(200, 30, 30),
        RGB(9, 134, 88),
        RGB(190, 30, 30),
    };
    if (kind >= HL_COUNT) return g.pal.fg;
    return g.pal.dark ? dark[kind] : light[kind];
}

std::string utf8Of(const std::wstring& w) {
    int k = WideCharToMultiByte(CP_UTF8, 0, w.c_str(), (int)w.size(), nullptr, 0, nullptr, nullptr);
    std::string s((size_t)std::max(k, 0), '\0');
    if (k > 0) WideCharToMultiByte(CP_UTF8, 0, w.c_str(), (int)w.size(), &s[0], k, nullptr, nullptr);
    return s;
}

// Picks the language of the open file from its name (or a "#!" first line).
void detectLang() {
    std::string first = g.d->doc.text(0, std::min<u64>(g.d->doc.size(), 200));
    size_t nl = first.find('\n');
    if (nl != std::string::npos) first.resize(nl);
    g.d->lang = langForFile(utf8Of(g.d->path), first);
    g.d->hl = DocState::HlCache();
    g.d->hlBase = DocState::HlCache();
}

// Draws one row. `kinds`, if given, has one HlKind per byte of the row
// (from row.start); runs of the same kind are drawn in their colour.
void drawRowText(HDC dc, const Doc& doc, const Row& row, int x0, int xMax, int y, int hcol, int cols,
                 const LayoutCfg& c, const u8* kinds = nullptr) {
    static std::vector<u8> bytes;
    static std::vector<wchar_t> text;
    static std::vector<INT> dx;
    static std::vector<u8> runKind;  // kind of each wchar in `text`
    runKind.clear();
    u64 n = row.end - row.start;
    if (n == 0) return;
    if (bytes.size() < n + 8) bytes.resize((size_t)n + 8);
    doc.copy(row.start, bytes.data(), n);
    const u8* b = bytes.data();
    text.clear();
    dx.clear();
    const int first = hcol, last = hcol + cols + 1;
    int col = 0;
    u64 i = 0;
    while (i < n && col < last) {
        u32 cp;
        const u8 kind = kinds ? kinds[i] : (u8)HL_TEXT;
        int len = decodeChar(b + i, n - i, c.ansi, cp);
        int w = cellsFor(cp, col, c.tabw);
        int c0 = col, c1 = col + w;
        i += (u64)len;
        col = c1;
        if (c1 <= first) continue;  // left of the visible area
        if (cp == '\t' || c0 < first) {
            // Tabs, and wide characters cut by the left edge, become blank cells.
            int visible = c1 - std::max(c0, first);
            for (int k = 0; k < visible; k++) {
                text.push_back(L' ');
                dx.push_back(g.cw);
                runKind.push_back(kind);
            }
            continue;
        }
        if (cp < 0x20 || cp == 0x7F) cp = 0xB7;  // control characters show as a middle dot
        if (cp < 0x10000) {
            text.push_back((wchar_t)cp);
            dx.push_back(w * g.cw);
            runKind.push_back(kind);
        } else {
            u32 v = cp - 0x10000;
            text.push_back((wchar_t)(0xD800 + (v >> 10)));
            dx.push_back(w * g.cw);
            text.push_back((wchar_t)(0xDC00 + (v & 0x3FF)));
            dx.push_back(0);
            runKind.push_back(kind);
            runKind.push_back(kind);
        }
    }
    if (text.empty()) return;
    RECT rc = {x0, y, xMax, y + g.ch};
    if (!kinds) {
        ExtTextOutW(dc, x0, y, ETO_CLIPPED, &rc, text.data(), (UINT)text.size(), dx.data());
        return;
    }
    // One call per run of the same colour.
    const COLORREF plain = GetTextColor(dc);
    int x = x0;
    size_t a = 0;
    while (a < text.size()) {
        size_t e = a;
        int w = 0;
        while (e < text.size() && runKind[e] == runKind[a]) w += dx[e++];
        if (runKind[a] != HL_TEXT || text[a] != L' ' || e - a > 0) {
            SetTextColor(dc, runKind[a] == HL_TEXT ? plain : hlColor(runKind[a]));
            ExtTextOutW(dc, x, y, ETO_CLIPPED, &rc, text.data() + a, (UINT)(e - a), dx.data() + a);
        }
        x += w;
        a = e;
    }
    SetTextColor(dc, plain);
}

// ---- blame: who made each change

void startBlame() {
    DocState* t = g.d;
    if (!g.diffOn || t->blameLoaded || t->blamePending || t->path.empty() || t->vcs.kind == VcsKind::None ||
        t->vcs.toolMissing || !t->vcs.tracked)
        return;
    t->blamePending = true;
    spinKick();
    unsigned gen = t->blameGen = ++g_gen;
    std::wstring path = t->path;
    VcsKind kind = t->vcs.kind;
    HWND frame = g.frame;
    std::thread([path, kind, gen, frame]() {
        Blame* b = new Blame();
        std::wstring err;
        if (!blameFile(path, kind, *b, err)) {
            b->line.clear();
            b->infos.clear();
            BlameInfo e;
            e.summary = err.empty() ? L"blame failed" : err;  // carried to the UI in the first info
            b->infos.push_back(e);
        }
        if (!PostMessageW(frame, WM_APP_BLAME, (WPARAM)gen, (LPARAM)b)) delete b;
    }).detach();
}

void onBlame(unsigned gen, Blame* raw) {
    std::unique_ptr<Blame> b(raw);
    for (auto& tp : g.tabs) {
        DocState* t = tp.get();
        if (t->blameGen != gen) continue;
        t->blamePending = false;
        t->blameLoaded = true;
        t->blame = std::move(*b);
        t->blameError = t->blame.line.empty() && !t->blame.infos.empty() ? t->blame.infos[0].summary : L"";
        LineHasher h;
        h.feed((const u8*)t->blame.text.data(), t->blame.text.size());
        h.finish();
        t->headHash.swap(h.lines);
        t->localVersion = NPOS;
        if (t == g.d) {
            InvalidateRect(g.view, nullptr, FALSE);
            RECT hd = {0, 0, 32767, titleH() + tabBarH() + headerH()};  // the header names the file's creator
            if (g.diffHead) InvalidateRect(g.diffHead, nullptr, FALSE);  // (the diff's header is its own window)
            InvalidateRect(g.frame, &hd, FALSE);
        }
        return;
    }
}

std::wstring ago(long long t) {
    if (t <= 0) return L"";
    long long now = (long long)time(nullptr), d = now - t;
    wchar_t b[48];
    if (d < 3600) swprintf(b, 48, L"%lld min ago", std::max(1LL, d / 60));
    else if (d < 86400) swprintf(b, 48, L"%lld hour%ls ago", d / 3600, d / 3600 == 1 ? L"" : L"s");
    else if (d < 86400 * 45) swprintf(b, 48, L"%lld day%ls ago", d / 86400, d / 86400 == 1 ? L"" : L"s");
    else return formatTime(t).substr(0, 10);
    return b;
}

// Who made a change: name on one line, "change 1234 · 3 days ago" on the next.
struct Owner {
    std::wstring who, detail;
};

Owner changeOwner(const Hunk& h) {
    const bool p4 = g.d->vcs.kind == VcsKind::Perforce;
    const Owner yours = {L"You", p4 ? L"not submitted" : L"not committed"};
    // Against the latest revision every difference is your own edit.
    if (g.d->baseSpec.empty()) return yours;
    if (h.bCount == 0) return {L"Removed", L"after that revision"};
    if (!g.d->blameLoaded) return {L"\x2026", L""};
    if (g.d->blame.line.empty()) {  // say why, rather than nothing
        std::wstring e = g.d->blameError;
        size_t nl = e.find_first_of(L"\r\n");
        return {L"Unknown", nl == std::wstring::npos ? e : e.substr(0, nl)};
    }
    if (g.d->localVersion != g.d->doc.version() && g.d->diffDocVersion == g.d->doc.version()) {
        g.d->localHunks = diffLines(g.d->headHash, g.d->curHash);  // what you changed since the latest revision
        g.d->localVersion = g.d->doc.version();
    }
    // Count owners over the change's lines (a few thousand at most).
    std::vector<int> count(g.d->blame.infos.size() + 1, 0);  // last slot: you
    const u32 n = std::min<u32>(h.bCount, 4000);
    for (u32 k = 0; k < n; k++) {
        const u32 line = h.bStart + k;
        int hi = hunkAtB(g.d->localHunks, line);
        if (hi >= 0 && g.d->localHunks[(size_t)hi].bCount > 0) {
            count.back()++;
            continue;
        }
        i64 headLine = mapBtoA(g.d->localHunks, line);
        if (headLine >= 0 && (u64)headLine < g.d->blame.line.size()) {
            int who = g.d->blame.line[(size_t)headLine];
            if (who >= 0) count[(size_t)who]++;
        }
    }
    int best = -1, owners = 0;
    for (size_t i = 0; i < count.size(); i++) {
        if (!count[i]) continue;
        owners++;
        if (best < 0 || count[i] > count[(size_t)best]) best = (int)i;
    }
    if (best < 0) return {L"", L""};
    Owner o;
    if ((size_t)best == count.size() - 1) {
        o = yours;
    } else {
        const BlameInfo& bi = g.d->blame.infos[(size_t)best];
        o.who = (p4 ? L"#" + bi.change : bi.change.substr(0, 7)) + L" " + (bi.who.empty() ? L"?" : bi.who);
        o.detail = ago(bi.time);
    }
    if (owners > 1) {
        wchar_t b[32];
        swprintf(b, 32, L" +%d", owners - 1);
        o.who += b;
    }
    return o;
}


// ====================================================================== minimap
//
// As in Visual Studio Code: the text in miniature on the right of the editor,
// one pixel wide and two tall per character (twice that at 200% and up), in
// its syntax colours, with the selection, find matches and version-control
// changes. The slider marks what is on screen: drag it to scroll, or click
// anywhere else to bring that line to the middle of the editor. When the file
// is taller than the minimap, the minimap scrolls along with the editor so the
// slider's travel spans the whole file. Only the rows around the view are laid
// out, so the size of the file does not matter.

// Characters drawn at this size and averaged down to s x 2s pixels, one set
// per font and scale: how much ink each part of each character has.
struct MmAtlas {
    std::wstring face;
    int s = 0;
    unsigned gen = 0;
    std::vector<u8> a;  // printable ASCII (32..126), 2*s*s values each, 0..255
};
MmAtlas g_mmAtlas;

void mmBuildAtlas() {
    const int s = mmScale();
    MmAtlas& A = g_mmAtlas;
    A.s = s;
    A.face = g.fontFace;
    A.gen++;
    const int n = 95, cells = 2 * s * s;
    A.a.assign((size_t)n * cells, 0);
    // Each character drawn by DirectWrite into a cell 32 * s pixels high and as
    // wide as the font's characters; the ink of each part of the cell summed.
    IDWriteFactory* dw = nullptr;
    if (FAILED(DWriteCreateFactory(DWRITE_FACTORY_TYPE_SHARED, __uuidof(IDWriteFactory), (IUnknown**)&dw)) || !dw) return;
    IDWriteFontFace* face = nullptr;
    IDWriteFontCollection* coll = nullptr;
    if (SUCCEEDED(dw->GetSystemFontCollection(&coll, FALSE)) && coll) {
        UINT32 at = 0;
        BOOL exists = FALSE;
        coll->FindFamilyName(g.fontFace.c_str(), &at, &exists);
        if (!exists) coll->FindFamilyName(L"Consolas", &at, &exists);
        IDWriteFontFamily* fam = nullptr;
        if (exists && SUCCEEDED(coll->GetFontFamily(at, &fam)) && fam) {
            IDWriteFont* font = nullptr;
            if (SUCCEEDED(fam->GetFirstMatchingFont(DWRITE_FONT_WEIGHT_NORMAL, DWRITE_FONT_STRETCH_NORMAL, DWRITE_FONT_STYLE_NORMAL, &font)) && font) {
                font->CreateFontFace(&face);
                font->Release();
            }
            fam->Release();
        }
        coll->Release();
    }
    if (face) {
        DWRITE_FONT_METRICS fm = {};
        face->GetMetrics(&fm);
        const int H = 32 * s;
        const float upem = (float)std::max<UINT16>(1, fm.designUnitsPerEm);
        const float em = (float)H * upem / std::max(1.0f, (float)(fm.ascent + fm.descent));
        const float asc = em * (float)fm.ascent / upem;
        UINT32 zero = L'0';
        UINT16 g0 = 0;
        face->GetGlyphIndices(&zero, 1, &g0);
        DWRITE_GLYPH_METRICS gm = {};
        face->GetDesignGlyphMetrics(&g0, 1, &gm, FALSE);
        const int W = std::max(1, (int)std::lround(em * (float)gm.advanceWidth / upem));
        std::vector<double> sum((size_t)n * cells, 0.0);
        for (int i = 1; i < n; i++) {  // (0 is the space: no ink)
            UINT32 cp = (UINT32)(32 + i);
            UINT16 gi = 0;
            face->GetGlyphIndices(&cp, 1, &gi);
            if (!gi) continue;
            FLOAT adv = 0;
            DWRITE_GLYPH_OFFSET off = {};
            DWRITE_GLYPH_RUN run = {face, em, 1, &gi, &adv, &off, FALSE, 0};
            IDWriteGlyphRunAnalysis* an = nullptr;
            if (FAILED(dw->CreateGlyphRunAnalysis(&run, 1.0f, nullptr, DWRITE_RENDERING_MODE_CLEARTYPE_NATURAL, DWRITE_MEASURING_MODE_NATURAL, 0.0f,
                                                  asc, &an)) ||
                !an)
                continue;
            RECT b = {};
            if (SUCCEEDED(an->GetAlphaTextureBounds(DWRITE_TEXTURE_CLEARTYPE_3x1, &b)) && b.right > b.left && b.bottom > b.top) {
                const int bw = (int)(b.right - b.left), bh = (int)(b.bottom - b.top);
                std::vector<BYTE> px((size_t)bw * (size_t)bh * 3);
                if (SUCCEEDED(an->CreateAlphaTexture(DWRITE_TEXTURE_CLEARTYPE_3x1, &b, px.data(), (UINT32)px.size())))
                    for (int y = 0; y < bh; y++)
                        for (int x = 0; x < bw; x++) {
                            const int X = (int)b.left + x, Y = (int)b.top + y;
                            if (X < 0 || X >= W || Y < 0 || Y >= H) continue;
                            const BYTE* q = &px[((size_t)y * bw + x) * 3];
                            sum[(size_t)i * cells + (size_t)(Y * 2 * s / H) * s + (size_t)(X * s / W)] += (q[0] + q[1] + q[2]) / 3.0;
                        }
            }
            an->Release();
        }
        // The brightest part of any character becomes full strength (as in VS Code).
        double top = 1;
        for (double v : sum) top = std::max(top, v);
        for (size_t k = 0; k < sum.size(); k++) A.a[k] = (u8)std::min(255L, std::lround(sum[k] * 255.0 / top));
        face->Release();
    }
    dw->Release();
}

const u8* mmGlyph(u32 cp) {
    if (g_mmAtlas.s != mmScale() || g_mmAtlas.face != g.fontFace) mmBuildAtlas();
    const int i = cp >= 33 && cp <= 126 ? (int)cp - 32 : 'x' - 32;  // anything else: like a small letter
    return g_mmAtlas.a.data() + (size_t)i * 2 * g_mmAtlas.s * g_mmAtlas.s;
}

struct Minimap {
    // As last laid out (by the paint); the mouse goes by it.
    bool shown = false;
    int x = 0, w = 0, h = 0, s = 1, lh = 2;
    std::vector<Row> rows;  // drawn from y0 down, lh apart
    int y0 = 0;
    int topI = 0;  // index in `rows` of the editor's top row
    int sliderTop = 0, sliderH = 0, maxSliderTop = 0;
    bool exact = false;  // the whole file was counted (rows above and below the view)
    int total = 0;       // rows in the file, when exact
    double frac = 0;     // otherwise: how far down the file the view is, 0..1
    // The mouse.
    bool hover = false, overSlider = false, drag = false;
    int dragX = 0, dragY = 0, dragFill = 0, dragMax = 0;
    u64 dragTop = 0;
    bool dragExact = false;
    double dragFrac = 0, dragPxPerRow = 0;
    // The picture without the slider, redrawn only when what it shows changes.
    std::vector<u32> pic;
    std::string key;
    std::string layoutKey;  // what the rows were laid out for
    // Each row's text, drawn once: colour and coverage per pixel (w x lh),
    // by the row's first byte. Dropped when the text or its look changes.
    struct Strip { std::vector<u32> col; std::vector<u8> a; };
    std::unordered_map<u64, Strip> strips;
    std::string stripKey;
    // The picture as shown (with the slider), and where the renderer takes it from.
    std::vector<u32> buf;
    u32* bits = nullptr;
    int bw = 0, bh = 0;
    gfx::Sheet* sheet = nullptr;
};
Minimap g_mm;

bool wholeWordAt(u64 pos, u64 n);
std::string findNeedle();

// How far down the file the view is, and the other way round. Lines once they
// are counted (as the scroll bar), bytes before that.
double mmFraction() {
    const Doc& d = g.d->doc;
    if (d.linesKnown()) {
        const u64 lines = d.newlineCount() + 1;
        return lines > 1 ? std::min(1.0, (double)d.lineOf(g.d->top) / (double)(lines - 1)) : 0.0;
    }
    return d.size() ? std::min(1.0, (double)g.d->top / (double)d.size()) : 0.0;
}

void mmSetFraction(double f) {
    f = std::clamp(f, 0.0, 1.0);
    const Doc& d = g.d->doc;
    if (d.linesKnown()) {
        const u64 lines = d.newlineCount() + 1;
        g.d->top = d.lineStart(std::min(lines - 1, (u64)(f * (double)(lines - 1) + 0.5)));
    } else {
        g.d->top = rowContaining(d, std::min(d.size(), (u64)(f * (double)d.size())), cfg()).start;
    }
    g.d->topFill = 0;
}

void mmLayout() {
    Minimap& m = g_mm;
    m.shown = g.minimap && g.mmW > 0 && g.cliH > 0 && g.d;
    if (!m.shown) {
        m.rows.clear();
        m.layoutKey.clear();
        return;
    }
    // Paints that change nothing here (the caret blinking, the mouse over it)
    // keep the rows from last time.
    {
        std::string k;
        auto put = [&](const auto& v) { k.append((const char*)&v, sizeof(v)); };
        put(g.d);
        put(g.d->doc.version());
        put(g.d->doc.linesKnown());
        put(g.d->top);
        put(g.d->topFill);
        put(g.cliW);
        put(g.cliH);
        put(g.mmW);
        put(g.ch);
        put(g.visRows);
        put(g.wrap);
        put(g.visCols);
        put(g.dpi);
        if (k == m.layoutKey && !m.rows.empty()) return;
        m.layoutKey.swap(k);
    }
    m.rows.clear();
    m.x = g.cliW;
    m.w = g.mmW;
    m.h = g.cliH;
    m.s = mmScale();
    m.lh = 2 * m.s;
    const LayoutCfg c = cfg();
    const Doc& d = g.d->doc;
    const int fitting = std::max(1, m.h / m.lh);
    // Up to a minimap's worth of rows above the editor's top row (nearest
    // first) and from it down.
    std::vector<Row> above, below;
    const Row r = rowAt(d, g.d->top, c);
    u64 t = r.start;
    while ((int)above.size() < fitting) {
        Row pv;
        if (!prevRow(d, t, c, pv)) break;
        above.push_back(pv);
        t = pv.start;
    }
    const bool hitStart = t == 0;
    bool hitEnd = false;
    below.push_back(r);
    while (!hitEnd && (int)below.size() < fitting) {
        Row nx;
        if (nextRow(d, below.back(), c, nx)) below.push_back(nx);
        else hitEnd = true;
    }
    if (!hitEnd) {
        Row nx;
        hitEnd = !nextRow(d, below.back(), c, nx);
    }
    const int A = (int)above.size(), B = (int)below.size();
    // The slider is as tall as the editor, at the minimap's scale. It moves
    // from 0 to maxSliderTop as the editor scrolls from the top to the last
    // row at the top.
    m.sliderH = std::max(m.lh, (int)((long long)g.cliH * m.lh / std::max(1, g.ch)));
    m.exact = hitStart && hitEnd;
    if (m.exact) {
        m.total = A + B;
        m.maxSliderTop = std::max(0, std::min(m.h - m.sliderH, (m.total - 1) * m.lh));
        m.sliderTop = m.total > 1 ? (int)((long long)A * m.maxSliderTop / (m.total - 1)) : 0;
    } else {
        m.total = 0;
        m.maxSliderTop = std::max(0, m.h - m.sliderH);
        m.frac = mmFraction();
        m.sliderTop = (int)(m.frac * m.maxSliderTop + 0.5);
    }
    // Small files are drawn from the top. Otherwise the editor's top row sits
    // level with the top of the slider, and the minimap scrolls with it.
    int k;
    if (m.exact && m.total + g.visRows - 1 <= fitting) {
        k = A;
        m.y0 = 0;
    } else {
        k = (m.sliderTop + m.lh - 1) / m.lh;
        if (k > A) {  // close to the start of the file: the slider stays on its rows
            k = A;
            m.sliderTop = A * m.lh;
        }
        m.y0 = m.sliderTop - k * m.lh;
    }
    for (int i = k - 1; i >= 0; i--) m.rows.push_back(above[(size_t)i]);
    m.topI = k;
    for (const Row& x : below) {
        if (m.y0 + (int)m.rows.size() * m.lh >= m.h) break;
        m.rows.push_back(x);
    }
}

inline u32 mmPx(COLORREF c) { return ((u32)GetRValue(c) << 16) | ((u32)GetGValue(c) << 8) | GetBValue(c); }

// `src` over `dst` at strength a (0..255).
inline u32 mmMix(u32 dst, u32 src, int a) {
    const int r = (int)((dst >> 16) & 0xFF), gg = (int)((dst >> 8) & 0xFF), b = (int)(dst & 0xFF);
    const int R = (int)((src >> 16) & 0xFF), G = (int)((src >> 8) & 0xFF), Bb = (int)(src & 0xFF);
    return ((u32)(r + (R - r) * a / 255) << 16) | ((u32)(gg + (G - gg) * a / 255) << 8) | (u32)(b + (Bb - b) * a / 255);
}

void mmFill(std::vector<u32>& p, int W, int H, int x0, int y0, int x1, int y1, u32 c, int a = 255) {
    x0 = std::max(0, x0);
    y0 = std::max(0, y0);
    x1 = std::min(W, x1);
    y1 = std::min(H, y1);
    for (int y = y0; y < y1; y++)
        for (int x = x0; x < x1; x++) {
            u32& d = p[(size_t)y * W + x];
            d = a >= 255 ? c : mmMix(d, c, a);
        }
}

void mmRender() {
    Minimap& m = g_mm;
    const Doc& d = g.d->doc;
    const LayoutCfg c = cfg();
    const bool linesOk = d.linesKnown();
    std::vector<std::pair<u64, u64>> sels = multi() ? selRanges() : std::vector<std::pair<u64, u64>>{{selMin(), selMax()}};
    const bool findOn = findBarOpen();
    const std::string nd = findOn ? findNeedle() : std::string();
    bool shadow = false;  // text runs on under the minimap
    if (!g.wrap) {
        SCROLLINFO si = {};
        si.cbSize = sizeof(si);
        si.fMask = SIF_ALL;
        if (GetScrollInfo(g.view, SB_HORZ, &si)) shadow = si.nPos + (int)si.nPage < si.nMax;
    }
    if (g_mmAtlas.s != m.s || g_mmAtlas.face != g.fontFace) mmBuildAtlas();

    std::string key;
    auto put = [&](const auto& v) { key.append((const char*)&v, sizeof(v)); };
    put(g.d);
    put(d.version());
    put(m.w);
    put(m.h);
    put(m.y0);
    put(m.rows.empty() ? NPOS : m.rows.front().start);
    put(m.rows.size());
    put(g.pal.bg);
    put(g.pal.fg);
    put(g.pal.selection);
    put(hlOn());
    put(g.d->hl.states.size());  // colours far into a big file firm up over a few paints
    put(g.d->hl.version);
    put(linesOk);
    put(c.wrapCols);
    put(g.d->enc);
    put(g.mmChars);
    put(g.diffOn);
    put(shadow);
    put(g_mmAtlas.gen);
    for (const auto& se : sels) put(se);
    put(findOn);
    if (findOn) {
        key += nd;
        put(g.findCase);
        put(g.findWord);
    }
    put(g.d->diffDocVersion);
    for (const Hunk& h : g.d->hunks) put(h);
    if (key == m.key && m.pic.size() == (size_t)m.w * m.h) return;
    m.key.swap(key);

    const int W = m.w, H = m.h, s = m.s, lh = m.lh;
    std::vector<u32>& p = m.pic;
    p.assign((size_t)W * H, mmPx(g.pal.bg));
    const int gut = mmGutter(), textX = gut;
    const int maxCols = std::max(0, (W - textX) / s);
    HlPainter hp;
    if (hlOn() && linesOk) {
        hlSync(d, g.d->hl);
        hp.d = &d;
        hp.lang = g.d->lang;
        hp.cache = &g.d->hl;
    }
    const u32 fgPx = mmPx(g.pal.fg), selPx = mmPx(g.pal.selection), findPx = mmPx(RGB(209, 134, 22));
    static std::vector<u8> bytes;
    // The rows' text is kept from paint to paint while the text and its look stay.
    {
        std::string sk;
        auto put2 = [&](const auto& v) { sk.append((const char*)&v, sizeof(v)); };
        put2(g.d);
        put2(d.version());
        put2(W);
        put2(s);
        put2(g.pal.fg);
        put2(g.pal.dark);
        put2(hlOn());
        put2(g.d->hl.states.size());
        put2(c.wrapCols);
        put2(g.d->enc);
        put2(g.mmChars);
        put2(g_mmAtlas.gen);
        if (sk != m.stripKey || m.strips.size() > (size_t)8 * std::max<size_t>(1, m.rows.size())) {
            m.strips.clear();
            m.stripKey.swap(sk);
        }
    }
    u64 rowLine = NPOS;  // line of the previous row, to step instead of looking up
    u64 prevStart = NPOS;
    for (size_t i = 0; i < m.rows.size(); i++) {
        const Row& r = m.rows[i];
        const int y = m.y0 + (int)i * lh;
        if (y + lh <= 0) continue;
        if (y >= H) break;
        const bool startsLine = r.start == 0 || d.at(r.start - 1) == '\n';
        u64 line = 0;
        if (linesOk) {
            if (rowLine != NPOS && prevStart != NPOS && r.start > prevStart) line = startsLine ? rowLine + 1 : rowLine;
            else line = d.lineOf(r.start);
        }
        rowLine = line;
        prevStart = r.start;
        // Changes against version control: a bar in the gutter (the whole row in the diff).
        if (linesOk && !g.d->hunks.empty()) {
            const int hi = hunkAtB(g.d->hunks, (u32)line);
            if (hi >= 0) {
                const Hunk& h = g.d->hunks[(size_t)hi];
                const int bw = std::max(2, MulDiv(3, g.dpi, 96));
                if (h.bCount == 0) {
                    if (startsLine) mmFill(p, W, H, 0, y - s, bw, y + s, mmPx(g.pal.removed));
                } else {
                    const COLORREF col = changeColor(h.aCount, h.bCount);
                    if (g.diffOn) mmFill(p, W, H, 0, y, W, y + lh, mmPx(tintOf(col)));
                    mmFill(p, W, H, 0, y, bw, y + lh, mmPx(col));
                }
            }
        }
        // Selections and find matches, behind the text.
        auto span = [&](u64 a, u64 b, u32 col, bool pastEnd) {
            const int c0 = a <= r.start ? 0 : colOf(d, r, a, c);
            const int c1 = pastEnd ? colOf(d, r, r.end, c) + 1 : colOf(d, r, b, c);
            if (c1 > c0) mmFill(p, W, H, textX + c0 * s, y, textX + std::min(c1, maxCols) * s, y + lh, col);
        };
        for (const auto& se : sels)
            if (se.first < se.second && se.second > r.start && se.first < r.next) span(se.first, se.second, selPx, se.second > r.end);
        if (!nd.empty() && nd.size() <= 255 && r.end > r.start && r.end - r.start <= (1u << 16)) {
            const u64 from = r.start > nd.size() ? r.start - nd.size() + 1 : 0;
            const u64 to = std::min(d.size(), r.end + nd.size() - 1);
            u64 pos = from;
            while (pos < to) {
                const u64 hpos = d.searchFwd(nd, pos, to, g.findCase);
                if (hpos == NPOS) break;
                pos = hpos + 1;
                if (g.findWord && !wholeWordAt(hpos, nd.size())) continue;
                const u64 a = std::max(hpos, r.start), b = std::min(hpos + nd.size(), r.end);
                if (b > a) span(a, b, findPx, false);
            }
        }
        // The text: drawn into the row's strip the first time it shows, then reused.
        const u64 n = std::min<u64>(r.end - r.start, 8192);
        if (n == 0) continue;
        auto found = m.strips.find(r.start);
        if (found == m.strips.end()) {
            Minimap::Strip st;
            st.col.assign((size_t)W * lh, 0);
            st.a.assign((size_t)W * lh, 0);
            if (bytes.size() < n + 8) bytes.resize((size_t)n + 8);
            d.copy(r.start, bytes.data(), n);
            const u8* kinds = hlOn() && linesOk ? hp.row(line, r.start, r.end) : nullptr;
            int col = 0;
            u64 bi = 0;
            while (bi < n && col < maxCols) {
                u32 cp;
                const int len = decodeChar(bytes.data() + bi, n - bi, c.ansi, cp);
                const int w = cellsFor(cp, col, c.tabw);
                const u8 kind = kinds ? kinds[bi] : (u8)HL_TEXT;
                bi += (u64)std::max(1, len);
                if (cp > ' ' && cp != 0x7F && !(cp >= 0x80 && cp < 0xA0) && cp != 0x3000 && cp != 0xA0) {
                    const u32 fc = kind == HL_TEXT ? fgPx : mmPx(hlColor(kind));
                    const u8* gl = mmGlyph(cp);
                    for (int k = 0; k < w && col + k < maxCols; k++) {
                        const int x = textX + (col + k) * s;
                        for (int gy = 0; gy < lh; gy++)
                            for (int gx = 0; gx < s && x + gx < W; gx++) {
                                // characters: the glyph's ink; blocks: half the row, a gap below
                                const int a = g.mmChars ? gl[gy * s + gx] : (gy < std::max(1, lh / 2) ? 140 : 0);
                                if (!a) continue;
                                st.col[(size_t)gy * W + x + gx] = fc;
                                st.a[(size_t)gy * W + x + gx] = (u8)a;
                            }
                    }
                }
                col += w;
            }
            found = m.strips.emplace(r.start, std::move(st)).first;
        }
        const Minimap::Strip& st = found->second;
        for (int gy = 0; gy < lh; gy++) {
            const int yy = y + gy;
            if (yy < 0 || yy >= H) continue;
            u32* dst = &p[(size_t)yy * W];
            const u32* sc = &st.col[(size_t)gy * W];
            const u8* sa = &st.a[(size_t)gy * W];
            for (int x = 0; x < W; x++)
                if (sa[x]) dst[x] = mmMix(dst[x], sc[x], sa[x]);
        }
    }
    // A soft shadow on the left edge when the text goes on under the minimap.
    if (shadow) {
        const int sw = MulDiv(6, g.dpi, 96);
        const u32 sc = g.pal.dark ? 0x000000 : 0xDDDDDD;
        for (int x = 0; x < sw && x < W; x++) mmFill(p, W, H, x, 0, x + 1, H, sc, (sw - x) * (g.pal.dark ? 150 : 255) / sw);
    }
}

void paintMinimap(HDC dc) {
    mmLayout();
    Minimap& m = g_mm;
    if (!m.shown) return;
    if (m.w <= 0 || m.h <= 0) return;
    if (m.buf.empty() || m.bw != m.w || m.bh != m.h) {
        m.buf.assign((size_t)m.w * (size_t)m.h, 0);
        m.bits = m.buf.data();
        m.bw = m.w;
        m.bh = m.h;
        m.key.clear();
    }
    mmRender();
    memcpy(m.bits, m.pic.data(), m.pic.size() * sizeof(u32));
    // The slider: shown while the mouse is over the minimap (or always, if
    // chosen), and only when there is something to scroll.
    if (m.maxSliderTop > 0 && (m.hover || m.drag || g.mmSliderAlways)) {
        u32 col;
        int a;
        if (m.drag) {
            col = g.pal.dark ? 0xBFBFBF : 0x000000;
            a = g.pal.dark ? 51 : 77;
        } else if (m.overSlider) {
            col = 0x646464;
            a = 89;
        } else {
            col = g.pal.dark ? 0x797979 : 0x646464;
            a = 51;
        }
        const int y0 = std::max(0, m.sliderTop), y1 = std::min(m.h, m.sliderTop + m.sliderH);
        for (int y = y0; y < y1; y++)
            for (int x = 0; x < m.w; x++) {
                u32& px = m.bits[(size_t)y * m.w + x];
                px = mmMix(px, col, a);
            }
    }
    // Into the frame: a picture of its own (a sheet) that the renderer shows where the minimap is.
    int ox = 0, oy = 0;
    gfx::DrawList* L = vg::target(dc, &ox, &oy);
    if (!L) return;
    if (!m.sheet) m.sheet = gfx::sheetMake();
    gfx::sheetSet(m.sheet, (const unsigned char*)m.bits, m.w, m.h);
    L->sheet(m.sheet, (float)(ox + m.x), (float)oy);
}

bool mmHit(int x, int y) { return g_mm.shown && x >= g_mm.x && x < g_mm.x + g_mm.w && y >= 0 && y < g_mm.h; }
bool mmOnSlider(int y) { return g_mm.maxSliderTop > 0 && y >= g_mm.sliderTop && y < g_mm.sliderTop + g_mm.sliderH; }

void mmInvalidate() {
    if (!g_mm.shown) return;
    RECT r = {g_mm.x, 0, g_mm.x + g_mm.w, g_mm.h};
    InvalidateRect(g.view, &r, FALSE);
}

// A press on the slider starts dragging it; anywhere else brings the line
// there to the middle of the editor.
void mmMouseDown(HWND hwnd, int x, int y) {
    Minimap& m = g_mm;
    if (m.rows.empty()) return;
    if (mmOnSlider(y)) {
        m.drag = true;
        m.dragX = x;
        m.dragY = y;
        m.dragTop = g.d->top;
        m.dragFill = g.d->topFill;
        m.dragExact = m.exact;
        m.dragFrac = m.frac;
        m.dragMax = m.maxSliderTop;
        m.dragPxPerRow = m.exact && m.total > 1 ? (double)m.maxSliderTop / (m.total - 1) : 0;
        SetCapture(hwnd);
        mmInvalidate();
        return;
    }
    int i = (y - m.y0) / m.lh;
    i = std::clamp(i, 0, (int)m.rows.size() - 1);
    const int delta = (i - m.topI) - (g.visRows - 1) / 2;
    if (delta) {
        scrollRows(delta);
        refresh(false);
    }
}

void mmDragTo(int x, int y) {
    Minimap& m = g_mm;
    g.d->top = m.dragTop;
    g.d->topFill = m.dragFill;
    // As in VS Code on Windows: wandering far off to the side puts it back.
    if (std::abs(x - m.dragX) <= MulDiv(140, g.dpi, 96)) {
        const int dy = y - m.dragY;
        if (m.dragExact) {
            if (m.dragPxPerRow > 0) scrollRows((int)std::lround(dy / m.dragPxPerRow));
        } else if (m.dragMax > 0) {
            mmSetFraction(m.dragFrac + (double)dy / m.dragMax);
        }
    }
    refresh(false);
}

void mmEndDrag(bool release) {
    if (!g_mm.drag) return;
    g_mm.drag = false;
    if (release) ReleaseCapture();
    mmInvalidate();
}

// The mouse moved over the view: the slider shows while it is over the minimap.
void mmTrackHover(HWND hwnd, int x, int y) {
    const bool h = mmHit(x, y), os = h && mmOnSlider(y);
    if (h != g_mm.hover || os != g_mm.overSlider) {
        g_mm.hover = h;
        g_mm.overSlider = os;
        mmInvalidate();
    }
    if (h) {
        TRACKMOUSEEVENT tme = {};
        tme.cbSize = sizeof(tme);
        tme.dwFlags = TME_LEAVE;
        tme.hwndTrack = hwnd;
        TrackMouseEvent(&tme);
    }
}

// A popup menu, shown by the app itself (themeTrackMenu) rather than by
// Windows: the arguments and the answer are TrackPopupMenuEx's.
UINT trackMenu(HMENU m, UINT flags, int x, int y, HWND owner, LPTPMPARAMS) {
    MenuTrack t;
    t.owner = owner ? owner : g.frame;
    t.at = {x, y};
    t.flags = flags;
    t.font = g.uiFont;
    t.keyboard = GetKeyState(VK_APPS) < 0 || (GetKeyState(VK_SHIFT) < 0 && GetKeyState(VK_F10) < 0);
    const UINT cmd = themeTrackMenu(m, t, g.pal);
    if (flags & TPM_RETURNCMD) return cmd;
    if (cmd) SendMessageW(t.owner, WM_COMMAND, MAKEWPARAM(cmd, 0), 0);
    return cmd != 0;
}

// Right click on the minimap: its options, as in VS Code.
void showMinimapMenu(POINT screen) {
    HMENU m = CreatePopupMenu();
    AppendMenuW(m, MF_STRING | MF_CHECKED, IDM_MINIMAP, L"&Minimap");
    AppendMenuW(m, MF_STRING | (g.mmChars ? MF_CHECKED : 0), IDM_MINIMAP_CHARS, L"Render &Characters");
    HMENU sl = CreatePopupMenu();
    AppendMenuW(sl, MF_STRING | (!g.mmSliderAlways ? MF_CHECKED : 0), IDM_MINIMAP_SLIDER_HOVER, L"&Mouse Over");
    AppendMenuW(sl, MF_STRING | (g.mmSliderAlways ? MF_CHECKED : 0), IDM_MINIMAP_SLIDER_ALWAYS, L"&Always");
    AppendMenuW(m, MF_POPUP, (UINT_PTR)sl, L"&Vertical Slider");
    UINT cmd = (UINT)trackMenu(m, TPM_RETURNCMD | TPM_RIGHTBUTTON | TPM_NONOTIFY, screen.x, screen.y, g.frame, nullptr);
    DestroyMenu(m);
    if (cmd) onCommand((int)cmd);
}


// View > Show Whitespace: a dot for each space, an arrow for each tab.
void paintWhitespace(HDC dc, const Row& r, int y, const LayoutCfg& c) {
    const u64 n = std::min<u64>(r.end - r.start, 16384);
    const std::string b = g.d->doc.text(r.start, n);
    SetTextColor(dc, g.pal.faint);
    const int maxCol = g.d->hcol + g.visCols + 1;
    int col = 0;
    u64 i = 0;
    while (i < n && col < maxCol) {
        u32 cp;
        const int len = decodeChar((const u8*)b.data() + i, n - i, c.ansi, cp);
        const int w = cellsFor(cp, col, c.tabw);
        if ((cp == ' ' || cp == '\t') && col >= g.d->hcol) {
            const int x = g.gutterPx + (col - g.d->hcol) * g.cw;
            RECT rc = {x, y, x + (cp == ' ' ? g.cw : std::max(g.cw, w * g.cw)), y + g.ch};
            DrawTextW(dc, cp == ' ' ? L"\x00B7" : L"\x2192", 1, &rc,
                      (cp == ' ' ? DT_CENTER : DT_LEFT) | DT_SINGLELINE | DT_VCENTER | DT_NOPREFIX | DT_NOCLIP);
        }
        col += w;
        i += (u64)std::max(1, len);
    }
}

void paintView(HWND hwnd) {
    PAINTSTRUCT ps;
    HDC wdc = BeginPaint(hwnd, &ps);
    ensureBackBuffer(wdc);
    HDC dc = g.memDC;
    LayoutCfg c = cfg();

    const COLORREF bg = g.pal.bg, fg = g.pal.fg;
    const COLORREF selBg = g.pal.selection;
    const COLORREF dim = g.pal.dim;

    RECT all = {0, 0, g.cliW, g.cliH};
    SetBkColor(dc, bg);
    ExtTextOutW(dc, 0, 0, ETO_OPAQUE, &all, L"", 0, nullptr);
    HGDIOBJ oldFont = SelectObject(dc, g.font);
    SetBkMode(dc, TRANSPARENT);

    const bool linesOk = g.d->doc.linesKnown();
    // Every selection and caret (more than one with multiple carets).
    std::vector<std::pair<u64, u64>> selList = multi() ? selRanges() : std::vector<std::pair<u64, u64>>{{selMin(), selMax()}};
    std::vector<std::pair<u64, int>> caretList{{g.d->caret, g.d->caretPad}};
    for (auto& x : g.d->extra) caretList.push_back({x.caret, x.pad});
    if (g.dndOn) caretList.push_back({g.dndAt, 0});  // where a dragged selection would land
    u64 brA = NPOS, brB = NPOS;  // the bracket at the caret and its partner
    if (!hasSel() && !multi() && !bracketPair(brA, brB)) brA = brB = NPOS;
    if (g.diffOn) startBlame();
    HlPainter hp;
    if (hlOn() && linesOk) {
        hlSync(g.d->doc, g.d->hl);
        hp.d = &g.d->doc;
        hp.lang = g.d->lang;
        hp.cache = &g.d->hl;
    }
    const bool knowLines = g.lineNumbers && linesOk;
    u64 lineNo = linesOk ? g.d->doc.lineOf(g.d->top) + 1 : 0;  // line of the current row, 1-based
    const u64 caretLine = linesOk && !multi() ? g.d->doc.lineOf(g.d->caret) : NPOS;  // its number is drawn brighter
    const bool lineBox = !hasSel() && !multi();  // the caret's row: a frame round it (VS Code's line highlight)
    bool startsLine = g.d->top == 0 || g.d->doc.at(g.d->top - 1) == '\n';

    for (size_t i = 0; i < g.rows.size(); i++) {
        const Row& r = g.rows[i];
        int y = (int)i * g.ch;
        if (y >= g.cliH) break;
        if (g.rowFill[i]) {
            // Lines that exist only on the left: a blank row in the change's colour.
            u64 below = linesOk ? g.d->doc.lineOf(r.start) : 0;
            RECT f = {0, y, g.cliW, y + g.ch};
            const COLORREF fc = fillerColorB(below);
            SetBkColor(dc, fillTintOf(fc));
            ExtTextOutW(dc, 0, 0, ETO_OPAQUE, &f, L"", 0, nullptr);
            if ((i == 0 && g.d->topFill == 0) || (i > 0 && !g.rowFill[i - 1])) {
                // Top of a run of fillers: a thin line marks where the lines were.
                RECT e = {0, y, g.cliW, y + edgeW()};
                SetBkColor(dc, edgeOf(fc));
                ExtTextOutW(dc, 0, 0, ETO_OPAQUE, &e, L"", 0, nullptr);

            }
            continue;
        }

        const bool endsLine = r.hard && r.end < r.next;
        // Change marker against the base revision.
        if (linesOk && !g.d->hunks.empty()) {
            int hi = hunkAtB(g.d->hunks, (u32)(lineNo - 1));
            if (hi >= 0) {
                const Hunk& h = g.d->hunks[(size_t)hi];
                int bw = std::max(2, MulDiv(3, g.dpi, 96));
                int bx = g.lineNumbers ? g.gutterPx - g.cw / 2 - bw / 2 : 0;
                if (h.bCount == 0) {
                    if (startsLine) {  // lines were removed just above this one
                        RECT m = {bx - bw, y - 1, bx + 2 * bw, y + bw - 1};
                        SetBkColor(dc, g.pal.removed);
                        ExtTextOutW(dc, 0, 0, ETO_OPAQUE, &m, L"", 0, nullptr);
                    }
                } else {
                    COLORREF col = changeColor(h.aCount, h.bCount);
                    if (g.diffOn) {
                        // The whole row, line number included.
                        fillRect(dc, 0, y, g.cliW, y + g.ch, tintOf(col));
                        const u64 cur = lineNo - 1;
                        const int ew = edgeW();
                        if (startsLine && cur == h.bStart) fillRect(dc, 0, y, g.cliW, y + ew, edgeOf(col));
                        if (endsLine && cur + 1 == (u64)h.bStart + h.bCount)
                            fillRect(dc, 0, y + g.ch - ew, g.cliW, y + g.ch, edgeOf(col));
                        // What changed within the line, against the matching base line.
                        if (h.aCount && cur - h.bStart < h.aCount) {
                            u64 x0, x1;
                            if (inlineSpan(g.d->doc, r.start, r.end, g.d->baseDoc, h.aStart + (cur - h.bStart), x0, x1)) {
                                int c0 = colOf(g.d->doc, r, x0, c), c1 = colOf(g.d->doc, r, x1, c);
                                int px0 = std::max(g.gutterPx, g.gutterPx + (c0 - g.d->hcol) * g.cw);
                                int px1 = std::min(g.cliW, g.gutterPx + (c1 - g.d->hcol) * g.cw);
                                if (px1 > px0) fillRect(dc, px0, y + ew, px1, y + g.ch - ew, inlineOf(col));
                            }
                        }
                    } else {
                        RECT m = {bx, y, bx + bw, y + g.ch};
                        SetBkColor(dc, col);
                        ExtTextOutW(dc, 0, 0, ETO_OPAQUE, &m, L"", 0, nullptr);
                    }
                }
            }
        }
        if (knowLines && startsLine) {
            wchar_t nb[32];
            int k = swprintf(nb, 32, L"%llu", (unsigned long long)lineNo);
            RECT grc = {0, y, g.gutterPx - g.cw, y + g.ch};
            SetTextColor(dc, lineNo - 1 == caretLine ? fg : dim);  // the caret's line number stands out (VS Code)
            DrawTextW(dc, nb, k, &grc, DT_RIGHT | DT_SINGLELINE | DT_NOPREFIX | DT_NOCLIP);
        }
        if (lineBox && rowHas(g.d->doc, r, g.d->caret)) {
            const COLORREF lc = blend(fg, bg, 7);
            const int t = std::max(1, MulDiv(2, g.dpi, 96));
            fillRect(dc, g.gutterPx, y, g.cliW, y + t, lc);
            fillRect(dc, g.gutterPx, y + g.ch - t, g.cliW, y + g.ch, lc);
        }
        paintRowMatches(dc, r, y, c);
        for (const auto& se : selList) {
            const u64 s = se.first, e = se.second;
            if (!(s < e && e > r.start && s < r.next)) continue;
            int c0 = s <= r.start ? 0 : colOf(g.d->doc, r, s, c);
            int c1 = e > r.end ? colOf(g.d->doc, r, r.end, c) + 1 : colOf(g.d->doc, r, e, c);
            int x0 = g.gutterPx + (c0 - g.d->hcol) * g.cw;
            int x1 = g.gutterPx + (c1 - g.d->hcol) * g.cw;
            x0 = std::max(x0, g.gutterPx);
            x1 = std::min(x1, g.cliW);
            if (x1 > x0) {
                RECT src = {x0, y, x1, y + g.ch};
                SetBkColor(dc, selBg);
                ExtTextOutW(dc, 0, 0, ETO_OPAQUE, &src, L"", 0, nullptr);
            }
        }
        // Column selection: the whole rectangle, the empty space past short lines included.
        if (g.boxActive && g.boxC0 != g.boxC1 && startsLine && linesOk) {
            const u64 ln = lineNo - 1;
            if (ln >= std::min(g.boxL0, g.boxL1) && ln <= std::max(g.boxL0, g.boxL1)) {
                const int x0 = std::max(g.gutterPx, g.gutterPx + (std::min(g.boxC0, g.boxC1) - g.d->hcol) * g.cw);
                const int x1 = std::min(g.cliW, g.gutterPx + (std::max(g.boxC0, g.boxC1) - g.d->hcol) * g.cw);
                if (x1 > x0) fillRect(dc, x0, y, x1, y + g.ch, selBg);
            }
        }
        // Matching brackets: a light square around each.
        for (u64 bp : {brA, brB}) {
            if (bp == NPOS || bp < r.start || bp >= r.end) continue;
            const int x = g.gutterPx + (colOf(g.d->doc, r, bp, c) - g.d->hcol) * g.cw;
            if (x < g.gutterPx || x >= g.cliW) continue;
            const COLORREF edge = g.pal.dim;
            fillRect(dc, x, y, x + g.cw, y + g.ch, blend(fg, bg, 12));
            const int ew = edgeW();
            fillRect(dc, x, y, x + g.cw, y + ew, edge);
            fillRect(dc, x, y + g.ch - ew, x + g.cw, y + g.ch, edge);
            fillRect(dc, x, y, x + ew, y + g.ch, edge);
            fillRect(dc, x + g.cw - ew, y, x + g.cw, y + g.ch, edge);
        }
        SetTextColor(dc, fg);
        drawRowText(dc, g.d->doc, r, g.gutterPx, g.cliW, y, g.d->hcol, g.visCols, c,
                    hlOn() && linesOk ? hp.row(lineNo - 1, r.start, r.end) : nullptr);
        if (g.showWs && r.end > r.start) paintWhitespace(dc, r, y, c);

        for (const auto& cp : caretList) {
            const u64 cpos = cp.first;
            if (!(g.focused && (g.caretOn || g.dndOn) && rowHas(g.d->doc, r, cpos))) continue;
            int col = colOf(g.d->doc, r, cpos, c) + cp.second;
            int x = g.gutterPx + (col - g.d->hcol) * g.cw;
            if (x >= g.gutterPx && x < g.cliW) {
                RECT crc = {x, y, x + std::max(1, MulDiv(2, g.dpi, 96)), y + g.ch};
                SetBkColor(dc, fg);
                ExtTextOutW(dc, 0, 0, ETO_OPAQUE, &crc, L"", 0, nullptr);
            }
        }
        startsLine = endsLine;
        if (endsLine) lineNo++;
    }
    SelectObject(dc, oldFont);
    paintMinimap(dc);
    BitBlt(wdc, ps.rcPaint.left, ps.rcPaint.top, ps.rcPaint.right - ps.rcPaint.left,
           ps.rcPaint.bottom - ps.rcPaint.top, dc, ps.rcPaint.left, ps.rcPaint.top, SRCCOPY);
    EndPaint(hwnd, &ps);
}

// ---- diff geometry and choices
//
// A "slot" is one place where the three buttons appear: a current difference,
// or a change you already settled with a button (it stays selectable until
// you submit, revert or the base revision changes).

// Two strip heights and one control height, all following the UI font:
// stripH for the title bar, the tab row, the bars and the diff header;
// g.statusH for the status bar and the panels' captions and tabs, and for the
// buttons and text boxes inside a strip.
int stripH() { return MulDiv(35, g.dpi, 96); }  // tab rows, the title bar, search and find bars (VS Code: 35)
int ctlH() { return MulDiv(24, g.dpi, 96); }     // text boxes and buttons in them
// Every glyph is drawn in a square of this size, whatever the button's size.
RECT glyphBox(const RECT& r) {
    const int w = (int)(r.right - r.left), h = (int)(r.bottom - r.top);
    const int s = std::min(MulDiv(16, g.dpi, 96), std::min(w, h));
    const int x = (int)r.left + (w - s) / 2, y = (int)r.top + (h - s) / 2;
    return {x, y, x + s, y + s};
}
int headerH() { return g.diffOn ? stripH() : 0; }
int tabBarH() { return 0; }  // the tabs are in the dock groups now: the editor's window has no tab row of its own
int stripW() { return MulDiv(22, g.dpi, 96); }  // thin: a column of the three choice buttons
int splitW() { return MulDiv(8, g.dpi, 96); }

struct Slot {
    u32 aStart, aCount, bStart, bCount;
    int choice;  // kUseDepot / kUseBoth / kKeepYours
    int rec;     // index into g.d->choices, or -1 for an untouched difference
};

u32 lineCount(const std::string& t) {
    u32 n = 0;
    for (char ch : t) n += ch == '\n';
    return n + (!t.empty() && t.back() != '\n' ? 1 : 0);
}

// Current line where base line `a` sits, for a base range that starts a
// change (h.aStart == a) or lies in an unchanged stretch.
u32 mapAtoB(u32 a) {
    i64 off = 0;
    for (const Hunk& h : g.d->hunks) {
        if (h.aStart == a && h.aCount) return h.bStart;
        if ((u64)h.aStart + h.aCount <= a && !(h.aStart == a && h.aCount == 0)) {
            off = ((i64)h.bStart + h.bCount) - ((i64)h.aStart + h.aCount);
        } else if (h.aStart > a || (h.aStart == a && h.aCount == 0)) {
            break;
        }
    }
    return (u32)std::max<i64>(0, (i64)a + off);
}

std::vector<Slot> g_slots;  // as last painted in the strip; hover / click indices refer to it

std::vector<Slot> buildSlots() {
    std::vector<Slot> out;
    for (size_t i = 0; i < g.d->choices.size(); i++) {
        const DocState::Choice& c = g.d->choices[i];
        Slot sl = {c.aStart, c.aCount, mapAtoB(c.aStart), 0, c.choice, (int)i};
        u32 mine = lineCount(c.yours);
        sl.bCount = c.choice == kUseDepot ? c.aCount : c.choice == kUseBoth ? c.aCount + mine : mine;
        out.push_back(sl);
    }
    for (const Hunk& h : g.d->hunks) {
        // Differences that belong to a settled choice ("both" leaves one, and
        // so does "keep yours") are already covered by that slot.
        bool owned = false;
        for (const Slot& o : out) {
            u32 e = o.bStart + std::max<u32>(o.bCount, 1);
            if (h.bStart >= o.bStart && h.bStart < e) owned = true;
            if (h.bCount == 0 && h.bStart == o.bStart + o.bCount && o.rec >= 0 &&
                g.d->choices[(size_t)o.rec].choice != kUseDepot)
                owned = true;
        }
        if (!owned) out.push_back({h.aStart, h.aCount, h.bStart, h.bCount, kKeepYours, -1});
    }
    std::sort(out.begin(), out.end(), [](const Slot& x, const Slot& y) { return x.bStart < y.bStart; });
    return out;
}

void fillRect(HDC dc, int l, int t, int r, int b, COLORREF c) {
    RECT rc = {l, t, r, b};
    SetBkColor(dc, c);
    ExtTextOutW(dc, 0, 0, ETO_OPAQUE, &rc, L"", 0, nullptr);
}

// One colour scheme for both panes and the strip, so a change reads as a
// single shape flowing from one side to the other.
COLORREF changeColor(u32 aCount, u32 bCount) {
    return aCount == 0 ? g.pal.added : bCount == 0 ? g.pal.removed : g.pal.changed;
}
COLORREF tintOf(COLORREF c) { return blend(c, g.pal.bg, g.pal.dark ? 30 : 17); }      // changed lines
COLORREF fillTintOf(COLORREF c) { return blend(c, g.pal.bg, g.pal.dark ? 14 : 8); }   // filler rows
COLORREF edgeOf(COLORREF c) { return blend(c, g.pal.bg, g.pal.dark ? 70 : 60); }      // outlines
int edgeW() { return std::max(1, MulDiv(1, g.dpi, 96)); }  // one border width everywhere
COLORREF inlineOf(COLORREF c) { return blend(c, g.pal.bg, g.pal.dark ? 55 : 38); }  // changed characters

// The part of line [s, e) of `doc` that differs from line `otherLine` of
// `other`: everything between their common start and common end.
bool inlineSpan(const Doc& doc, u64 s, u64 e, const Doc& other, u64 otherLine, u64& x0, u64& x1) {
    const u64 cap = 1u << 16;  // very long lines: not worth it
    if (e - s > cap) return false;
    u64 os = other.lineStart(otherLine), oe = other.lineStart(otherLine + 1);
    std::string mine = doc.text(s, e - s), theirs = other.text(os, std::min(oe - os, cap));
    while (!theirs.empty() && (theirs.back() == '\n' || theirs.back() == '\r')) theirs.pop_back();
    while (!mine.empty() && (mine.back() == '\n' || mine.back() == '\r')) mine.pop_back();
    size_t p = 0, n = std::min(mine.size(), theirs.size());
    while (p < n && mine[p] == theirs[p]) p++;
    size_t q = 0;
    while (q < n - p && mine[mine.size() - 1 - q] == theirs[theirs.size() - 1 - q]) q++;
    // Do not split a UTF-8 character.
    while (p > 0 && p < mine.size() && ((u8)mine[p] & 0xC0) == 0x80) p--;
    size_t end = mine.size() - q;
    while (end < mine.size() && ((u8)mine[end] & 0xC0) == 0x80) end++;
    if (end <= p) return false;  // nothing of this line's own differs (only removed text)
    if (p == 0 && end == mine.size()) return false;  // the whole line differs: the row tint says it
    x0 = s + p;
    x1 = s + end;
    return true;
}

// First aligned row of a change. A side with no lines has its filler rows at
// that position, which come before the row its next real line sits on.
u64 changeTopRow(u32 aStart, u32 aCount, u32 bStart, u32 bCount) {
    if (aCount == 0) return alignedA(aStart) - fillAt(g.d->fillA, aStart);
    if (bCount == 0) return alignedB(bStart) - fillAt(g.d->fillB, bStart);
    return alignedA(aStart);
}

// Colour of the change that filler rows before current line `line` belong to.
COLORREF fillerColorB(u64 line) {
    for (const Hunk& h : g.d->hunks)
        if ((u64)h.bStart + h.bCount == line && h.aCount > h.bCount) return changeColor(h.aCount, h.bCount);
    return g.pal.removed;
}

const wchar_t* diffNote() {
    if (g.d->path.empty()) return L"Save the file to compare it with version control.";
    if (g.d->vcs.kind == VcsKind::None)
        return g.d->vcsPending ? L"Checking version control\x2026" : L"This file is not under Git or Perforce.";
    if (g.d->vcs.toolMissing) return g.d->vcs.kind == VcsKind::Git ? L"git.exe was not found." : L"p4.exe was not found.";
    if (!g.d->vcs.haveBase)
        return !g.d->vcs.tracked             ? L"New file: there is no earlier revision to compare with."
               : !g.d->vcs.baseError.empty() ? g.d->vcs.baseError.c_str()
                                          : L"The base revision is too large to compare.";
    if (g.d->doc.size() > kDiffMax) return L"The file is too large to compare (limit 16 MB).";
    if (!g.d->doc.linesKnown()) return L"Counting lines\x2026";
    return nullptr;
}

// Title bar above the two sides: what each side is, and the change navigator.
void paintHeader(HDC dc) {
    RECT rc;
    GetClientRect(g.diffHead, &rc);
    // Follow the strip where it really is (the middle can be dragged).
    RECT strip;
    GetWindowRect(g.strip, &strip);
    MapWindowPoints(nullptr, g.diffHead, (POINT*)&strip, 2);
    RECT viewR;
    GetWindowRect(g.view, &viewR);
    MapWindowPoints(nullptr, g.diffHead, (POINT*)&viewR, 2);
    const int H = headerH(), sw = stripW(), left = std::max(0, (int)strip.left);
    const int editorRight = viewR.right;  // the side pane may follow the editor
    const COLORREF face = g.pal.face, text = g.pal.faceText;
    fillRect(dc, 0, 0, rc.right, H, face);
    fillRect(dc, 0, H - 1, rc.right, H, g.pal.border);
    const int pad = MulDiv(8, g.dpi, 96), sq = MulDiv(8, g.dpi, 96);
    SetBkMode(dc, TRANSPARENT);
    SetTextColor(dc, text);
    auto side = [&](int x0, int x1, COLORREF col, const std::wstring& label) {
        int cy = H / 2;
        fillRect(dc, x0 + pad, cy - sq / 2, x0 + pad + sq, cy - sq / 2 + sq, col);
        RECT t = {x0 + pad + sq + pad, 0, x1 - pad, H};
        DrawTextW(dc, label.c_str(), (int)label.size(), &t,
                  DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX | DT_PATH_ELLIPSIS);
    };
    std::wstring base;
    if (!g.d->baseLabel.empty()) base = g.d->baseLabel;  // a revision picked in File History
    else if (g.d->vcs.kind == VcsKind::Perforce) base = L"Depot  " + (g.d->vcs.baseFrom.empty() ? g.d->vcs.label : g.d->vcs.baseFrom);
    else if (g.d->vcs.kind == VcsKind::Git) base = L"Committed  HEAD (" + g.d->vcs.label + L")";
    else base = L"Base";
    // Who created the file (from the blame, fetched when the diff opens).
    if (g.d->blameLoaded && !g.d->blame.creator.empty())
        base += L"   \x00B7   created by " + g.d->blame.creator + (g.d->blame.created ? L", " + ago(g.d->blame.created) : L"");
    // Previous / next change: two buttons over the strip between the sides, as
    // wide as they need (the strip itself is thinner); the two labels end
    // and start beside them.
    const int bs = std::min(H - MulDiv(8, g.dpi, 96), MulDiv(20, g.dpi, 96)), gap = MulDiv(4, g.dpi, 96);
    const int navW = 2 * bs + gap;
    const int bx = std::clamp(left + sw / 2 - navW / 2, 0, std::max(0, (int)rc.right - navW)), by = (H - bs) / 2;
    side(0, bx - gap + pad, g.pal.depot, base);
    side(bx + navW + gap - pad, editorRight, g.pal.yours,
         std::wstring(L"Yours  ") + (g.d->doc.modified() ? L"(unsaved)  " : L"") + g.d->path);

    g.navPrev = {bx, by, bx + bs, by + bs};
    g.navNext = {bx + bs + gap, by, bx + 2 * bs + gap, by + bs};
    const bool any = !g.d->hunks.empty() || !g.d->choices.empty();
    const COLORREF arrow = any ? g.pal.faceText : g.pal.faceFaint;
    for (int k = 1; k <= 2; k++) {
        const RECT& r = k == 1 ? g.navPrev : g.navNext;
        const bool hot = any && g.navHover == k, held = hot && g.navPress == k;
        drawButton(dc, r, held ? BTN_PRESSED : hot ? BTN_HOT : BTN_NORMAL, g.pal, 0);
        drawGlyph(dc, glyphBox(r), k == 1 ? GLYPH_UP : GLYPH_DOWN, arrow, arrow, false);
    }
}

void gotoChange(bool next);

// The diff's header (g.diffHead): what each side is, and the previous / next change buttons.
LRESULT CALLBACK diffHeadProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {
    switch (msg) {
    case WM_ERASEBKGND: return 1;
    case WM_PAINT: {
        PAINTSTRUCT ps;
        HDC dc = BeginPaint(hwnd, &ps);
        if (g.d && g.diffOn) {
            HGDIOBJ of = SelectObject(dc, g.uiFont);
            paintHeader(dc);
            SelectObject(dc, of);
        }
        EndPaint(hwnd, &ps);
        return 0;
    }
    case WM_MOUSEMOVE: {
        const POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
        const int nav = PtInRect(&g.navPrev, pt) ? 1 : PtInRect(&g.navNext, pt) ? 2 : 0;
        if (nav != g.navHover) {
            g.navHover = nav;
            InvalidateRect(hwnd, nullptr, FALSE);
            TRACKMOUSEEVENT tme = {sizeof(tme), TME_LEAVE, hwnd, 0};
            TrackMouseEvent(&tme);
        }
        return 0;
    }
    case WM_MOUSELEAVE:
        if (g.navHover && GetCapture() != hwnd) {
            g.navHover = 0;
            InvalidateRect(hwnd, nullptr, FALSE);
        }
        return 0;
    case WM_LBUTTONDOWN:
    case WM_LBUTTONDBLCLK: {
        const POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
        g.navPress = PtInRect(&g.navPrev, pt) ? 1 : PtInRect(&g.navNext, pt) ? 2 : 0;
        if (!g.navPress) {
            if (g.view) SetFocus(g.view);
            return 0;
        }
        SetCapture(hwnd);  // (it acts when let go over the same button)
        InvalidateRect(hwnd, nullptr, FALSE);
        return 0;
    }
    case WM_LBUTTONUP: {
        if (GetCapture() != hwnd) return 0;
        const POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
        const int nav = g.navPress;
        g.navPress = 0;
        ReleaseCapture();
        if (nav == 1 && PtInRect(&g.navPrev, pt)) gotoChange(false);
        else if (nav == 2 && PtInRect(&g.navNext, pt)) gotoChange(true);
        if (g.view) SetFocus(g.view);
        InvalidateRect(hwnd, nullptr, FALSE);
        return 0;
    }
    case WM_CAPTURECHANGED:
        if (g.navPress) {
            g.navPress = 0;
            InvalidateRect(hwnd, nullptr, FALSE);
        }
        return 0;
    }
    return DefWindowProcW(hwnd, msg, wp, lp);
}

void paintStatus(HWND hwnd) {
    PAINTSTRUCT ps;
    HDC wdc = BeginPaint(hwnd, &ps);
    // Everything goes to an off-screen bitmap first and reaches the screen in
    // one copy, so hovering the tabs or buttons never flickers.
    RECT full;
    GetClientRect(hwnd, &full);
    HDC dc = CreateCompatibleDC(wdc);
    HBITMAP bmp = CreateCompatibleBitmap(wdc, std::max(1, (int)full.right), std::max(1, (int)full.bottom));
    HGDIOBJ oldBmp = SelectObject(dc, bmp);
    RECT rc = full;
    rc.top = rc.bottom - g.statusH;
    SetBkColor(dc, g.pal.face);
    ExtTextOutW(dc, 0, 0, ETO_OPAQUE, &rc, L"", 0, nullptr);
    RECT line = {rc.left, rc.top, rc.right, rc.top + 1};
    SetBkColor(dc, g.pal.border);
    ExtTextOutW(dc, 0, 0, ETO_OPAQUE, &line, L"", 0, nullptr);
    HGDIOBJ old = SelectObject(dc, g.uiFont);
    SetBkMode(dc, TRANSPARENT);
    SetTextColor(dc, g.pal.faceText);
    int pad = MulDiv(8, g.dpi, 96);
    RECT t = {rc.left + pad, rc.top + 1, rc.right - pad, rc.bottom};
    DrawTextW(dc, g.statusRight.c_str(), (int)g.statusRight.size(), &t,
              DT_RIGHT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX);
    // Background work for this file (version control, who changed what): a
    // spinner with what it is, left of the details on the right.
    if (const wchar_t* what = bgWork(); what && GetTickCount64() - g_bgSince >= 250) {
        SIZE rs = {};
        GetTextExtentPoint32W(dc, g.statusRight.c_str(), (int)g.statusRight.size(), &rs);
        SIZE ws = {};
        GetTextExtentPoint32W(dc, what, lstrlenW(what), &ws);
        const int gap = MulDiv(16, g.dpi, 96), x1 = (int)t.right - rs.cx - gap, x0 = x1 - ws.cx;
        RECT wr = {x0, t.top, x1, t.bottom};
        SetTextColor(dc, g.pal.faceDim);
        DrawTextW(dc, what, -1, &wr, DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX);
        drawSpinner(dc, x0 - spinnerW() / 2 - MulDiv(4, g.dpi, 96), (t.top + t.bottom) / 2, g.pal.face);
    }
    if (busy() && GetTickCount64() - g_busy.since >= 150) {  // after a moment: the throbber instead of the position
        paintBusy(dc, t);
    } else
    DrawTextW(dc, g.statusLeft.c_str(), (int)g.statusLeft.size(), &t,
              DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX);
    paintTitle(dc);
    paintTabs(dc);
    paintDockSplits(dc);
    if (!IsRectEmpty(&g.sideSplitRect)) {
        const RECT& sr = g.sideSplitRect;
        fillRect(dc, sr.left, sr.top, sr.right, sr.bottom, g.pal.face);
        // A grip in the middle: three small squares.
        const int cx = (sr.left + sr.right) / 2, cy = (sr.top + sr.bottom) / 2, k = std::max(2, MulDiv(2, g.dpi, 96));
        for (int n = -1; n <= 1; n++) {
            int y = cy + n * 3 * k;
            fillRect(dc, cx - k / 2, y, cx - k / 2 + k, y + k, g.pal.faceFaint);
        }
    }
    SelectObject(dc, old);
    BitBlt(wdc, ps.rcPaint.left, ps.rcPaint.top, ps.rcPaint.right - ps.rcPaint.left, ps.rcPaint.bottom - ps.rcPaint.top, dc,
           ps.rcPaint.left, ps.rcPaint.top, SRCCOPY);
    SelectObject(dc, oldBmp);
    DeleteObject(bmp);
    DeleteDC(dc);
    EndPaint(hwnd, &ps);
}

// ====================================================================== caret and editing

void moveCaret(u64 pos, bool extend, bool keepWantCol = false) {
    g.boxActive = false;
    g.d->caret = std::min(pos, g.d->doc.size());
    if (!extend) g.d->anchor = g.d->caret;
    if (!keepWantCol) g.d->wantCol = -1;
    g.caretOn = true;
    g.d->doc.breakCoalesce();
    refresh(true);
}

void afterEdit(u64 caret) {
    g.d->caret = g.d->anchor = std::min(caret, g.d->doc.size());
    g.d->wantCol = -1;
    g.caretOn = true;
    refresh(true);
}

void replaceSel(const u8* s, u64 n, bool coalesce) {
    if (hasSel()) {
        u64 a = selMin(), len = selMax() - a;
        g.d->doc.beginGroup();
        g.d->doc.erase(a, len);
        g.d->doc.insert(a, s, n);
        g.d->doc.endGroup();
        afterEdit(a + n);
    } else if (n) {
        u64 at = g.d->caret;
        g.d->doc.insert(at, s, n, coalesce);
        afterEdit(at + n);
    }
}

void moveVertical(int rowsDelta, bool extend, bool scrollToo) {
    LayoutCfg c = cfg();
    Row r = rowContaining(g.d->doc, g.d->caret, c);
    if (g.d->wantCol < 0) g.d->wantCol = colOf(g.d->doc, r, g.d->caret, c);
    int moved = 0;
    if (rowsDelta > 0) {
        for (; moved < rowsDelta; moved++) {
            Row nx;
            if (!nextRow(g.d->doc, r, c, nx)) break;
            r = nx;
        }
    } else {
        for (; moved < -rowsDelta; moved++) {
            Row pv;
            if (!prevRow(g.d->doc, r.start, c, pv)) break;
            r = pv;
        }
    }
    if (scrollToo) scrollRows(rowsDelta > 0 ? moved : -moved);
    if (moved == 0 && rowsDelta != 0) {  // up on the first row: to its start; down on the last: to its end (VS Code)
        moveCaret(rowsDelta < 0 ? r.start : r.end, extend);
        return;
    }
    moveCaret(posOfCol(g.d->doc, r, g.d->wantCol, c), extend, true);
}

// Enter: a line break with the indent (see newlineText), at every caret.
void typeNewline() {
    editEach([](DocState::Sel& s, size_t) {
        s.pad = 0;
        eraseSel(s);
        const u64 at = s.caret;
        size_t off = 0;
        const std::string t = newlineText(at, off);
        g.d->doc.insert(at, (const u8*)t.data(), t.size());
        s.caret = s.anchor = at + off;
    });
}

// ---- brackets and quotes typed in pairs (as VS Code: autoClosingBrackets,
// autoClosingQuotes, autoSurround, autoClosingOvertype and autoClosingDelete)
//
// An opening bracket or a quote typed before a space, the end of the line or
// a closing character brings its closing one along, the caret between them.
// Typing that closing one where the editor put it steps over it; Backspace
// between the two (nothing typed between) takes both. With a selection, the
// selection is put between the pair. Only where one caret is.

const char kAcOpen[] = "([{\"'`", kAcClose[] = ")]}\"'`";

// The closing ones the editor typed are only known while nothing else has changed the text.
void acSync() {
    if (g.d->doc.version() != g.acVer) g.acPos.clear();
}

void acNoteEdit(u64 at, i64 delta) {  // a change at `at` of `delta` bytes made here: the closing ones after it move
    std::vector<u64> keep;
    for (u64 p : g.acPos) {
        if (p < at) keep.push_back(p);
        else if (delta >= 0 || (i64)(p - at) >= -delta) keep.push_back((u64)((i64)p + delta));
    }
    g.acPos.swap(keep);
    g.acVer = g.d->doc.version();
}

bool acTracked(u64 p) { return std::find(g.acPos.begin(), g.acPos.end(), p) != g.acPos.end(); }

// True: the character was handled here.
bool autoPair(u32 cp) {
    if (multi() || cp > 0x7F || !g.d->lang) return false;  // (plain text: no pairs, as in VS Code)
    const char* o = strchr(kAcOpen, (int)cp);
    const char* cl = strchr(kAcClose, (int)cp);
    if (!o && !cl) return false;
    Doc& d = g.d->doc;
    acSync();
    const u64 at = g.d->caret;
    // Over a closing one the editor typed: step over it.
    if (cl && !hasSel() && at < d.size() && d.at(at) == (u8)cp && acTracked(at)) {
        g.acPos.erase(std::find(g.acPos.begin(), g.acPos.end(), at));
        d.breakCoalesce();
        moveCaret(at + 1, false);
        return true;
    }
    if (!o) return false;
    const char close = kAcClose[o - kAcOpen];
    const bool quote = cp == '"' || cp == '\'' || cp == '`';
    // A selection: put between the pair.
    if (hasSel()) {
        const u64 a = selMin(), b = selMax();
        const bool fwd = g.d->caret == b;
        const u8 open8 = (u8)cp, close8 = (u8)close;
        d.breakCoalesce();
        d.beginGroup();
        d.insert(b, &close8, 1);
        d.insert(a, &open8, 1);
        d.endGroup();
        d.breakCoalesce();
        g.d->anchor = fwd ? a + 1 : b + 1;
        g.d->caret = fwd ? b + 1 : a + 1;
        g.acPos.clear();
        g.acVer = d.version();
        refresh(true);
        return true;
    }
    // Only before a space, the end of the line or a closing character; a quote not right after a word (it's an apostrophe).
    const u8 next = at < d.size() ? d.at(at) : '\n';
    if (!(next == ' ' || next == '\t' || next == '\r' || next == '\n' || strchr(";:.,=}])>", next))) return false;
    if (quote) {
        const u8 prev = at > 0 ? d.at(at - 1) : ' ';
        if (isWordByte(prev) || prev == (u8)cp || prev == '\\') return false;
    }
    const u8 pair[2] = {(u8)cp, (u8)close};
    acNoteEdit(at, 0);  // (in step with the text before the change)
    replaceSel(pair, 2, true);
    acNoteEdit(at, 2);
    g.acPos.push_back(at + 1);
    g.d->caret = g.d->anchor = at + 1;
    refresh(true);
    return true;
}

void typeChar(u32 cp);

// Tab with no selection: the file's indent (a tab, or spaces up to the next tab stop), as VS Code inserts it.
void typeTab() {
    const std::string unit = indentUnit();
    if (unit == "\t" || multi()) {
        typeChar('\t');
        return;
    }
    LayoutCfg c = cfg();
    const u64 from = hasSel() ? selMin() : g.d->caret;
    const int col = colOf(g.d->doc, rowContaining(g.d->doc, from, c), from, c);
    const int w = (int)unit.size(), n = w - col % w;
    const std::string sp((size_t)n, ' ');
    replaceSel((const u8*)sp.data(), sp.size(), true);
}

void typeChar(u32 cp) {
    u8 b[8];
    u64 n;
    if (g.d->enc == FE_ANSI) {
        wchar_t w[2];
        int wn = 1;
        if (cp < 0x10000) {
            w[0] = (wchar_t)cp;
        } else {
            w[0] = (wchar_t)(0xD800 + ((cp - 0x10000) >> 10));
            w[1] = (wchar_t)(0xDC00 + ((cp - 0x10000) & 0x3FF));
            wn = 2;
        }
        int k = WideCharToMultiByte(g.ansiCp, 0, w, wn, (char*)b, 8, nullptr, nullptr);
        if (k <= 0) return;
        n = (u64)k;
    } else {
        n = (u64)utf8Encode(cp, b);
    }
    if (multi()) {
        multiInsert(std::string((const char*)b, (size_t)n));
        return;
    }
    if (autoPair(cp)) return;
    if (outdentCloser(cp)) return;
    acSync();
    const u64 at = hasSel() ? selMin() : g.d->caret;
    if (hasSel()) g.acPos.clear();
    replaceSel(b, n, true);
    acNoteEdit(at, (i64)n);  // (the closing ones after it move along)
}

void deleteSel() {
    if (multi()) {
        multiInsert("");
        return;
    }
    if (!hasSel()) return;
    u64 a = selMin();
    g.d->doc.erase(a, selMax() - a);
    afterEdit(a);
}

// Visual Studio marks whole-line copies with this clipboard format; using the
// same name means line copies paste as lines in both editors.
UINT lineClipFormat() {
    static UINT f = RegisterClipboardFormatW(L"VisualStudioEditorOperationsLineCutCopyClipboardTag");
    return f;
}

bool setClipboard(const std::wstring& w, bool wholeLines) {
    if (!OpenClipboard(g.frame)) return false;
    EmptyClipboard();
    HGLOBAL h = GlobalAlloc(GMEM_MOVEABLE, (w.size() + 1) * sizeof(wchar_t));
    if (h) {
        wchar_t* p = (wchar_t*)GlobalLock(h);
        memcpy(p, w.c_str(), (w.size() + 1) * sizeof(wchar_t));
        GlobalUnlock(h);
        if (!SetClipboardData(CF_UNICODETEXT, h)) GlobalFree(h);
    }
    if (wholeLines) {
        HGLOBAL t = GlobalAlloc(GMEM_MOVEABLE, 1);
        if (t && !SetClipboardData(lineClipFormat(), t)) GlobalFree(t);
    }
    CloseClipboard();
    return true;
}

// Lines covered by the selection (or the caret's line), as [first, last].
bool selLines(u64& l0, u64& l1) {
    if (!g.d->doc.linesKnown()) return false;
    l0 = g.d->doc.lineOf(selMin());
    l1 = g.d->doc.lineOf(selMax());
    // A selection ending at the very start of a line does not include it.
    if (l1 > l0 && g.d->doc.lineStart(l1) == selMax()) l1--;
    return true;
}
u64 lastLine() { return g.d->doc.newlineCount(); }
const char* eolStr() { return g.d->crlf ? "\r\n" : "\n"; }

// Text of lines [l0, l1], always ending with a line break.
std::string linesText(u64 l0, u64 l1) {
    u64 a = g.d->doc.lineStart(l0), b = g.d->doc.lineStart(l1 + 1);
    std::string t = g.d->doc.text(a, b - a);
    if (t.empty() || t.back() != '\n') t += eolStr();
    return t;
}

// Replaces [a, b) with `t` as one undo step, then selects anchor..caret.
void replaceRange(u64 a, u64 b, const std::string& t, u64 anchor, u64 caret) {
    g.d->doc.breakCoalesce();
    g.d->doc.beginGroup();
    if (b > a) g.d->doc.erase(a, b - a);
    if (!t.empty()) g.d->doc.insert(a, (const u8*)t.data(), t.size());
    g.d->doc.endGroup();
    g.d->doc.breakCoalesce();
    afterEdit(caret);
    g.d->anchor = std::min(anchor, g.d->doc.size());
    refresh(true);
}

void copyLines(bool cut) {
    u64 l0, l1;
    if (!selLines(l0, l1)) return;
    setClipboard(fromDocBytes(linesText(l0, l1)), true);
    if (!cut) return;
    u64 a = g.d->doc.lineStart(l0), b = g.d->doc.lineStart(l1 + 1);
    // Cutting the last line: take the line break before it instead.
    if (l1 == lastLine() && l0 > 0) a = g.d->doc.lineStart(l0) - (g.d->crlf && a >= 2 && g.d->doc.at(a - 2) == '\r' ? 2 : 1);
    replaceRange(a, b, "", a, a);
}

void doCopy() {
    if (multi() && multiCopy()) return;
    if (!hasSel()) {  // no selection: copy the whole line, like Visual Studio
        copyLines(false);
        return;
    }
    u64 n = selMax() - selMin();
    if (n > kMaxClipboard) {
        msgBox(g.frame, L"The selection is too large for the clipboard (limit 256 MB).", kAppName,
               MB_OK | MB_ICONINFORMATION);
        return;
    }
    setClipboard(fromDocBytes(g.d->doc.text(selMin(), n)), false);
}

void doPaste() {
    if (!OpenClipboard(g.frame)) return;
    std::string s;
    HANDLE h = GetClipboardData(CF_UNICODETEXT);
    if (h) {
        const wchar_t* p = (const wchar_t*)GlobalLock(h);
        if (p) {
            s = toDocBytes(p, lstrlenW(p));
            GlobalUnlock(h);
        }
    }
    const bool lines = IsClipboardFormatAvailable(lineClipFormat()) != 0;
    CloseClipboard();
    if (s.empty()) return;
    if (multi()) {
        multiPaste(s);
        return;
    }
    normalizeEol(s, g.d->crlf);
    if (lines && !hasSel() && g.d->doc.linesKnown()) {
        // A whole-line copy pastes above the caret's line; the caret keeps its column.
        u64 ls = g.d->doc.lineStart(g.d->doc.lineOf(g.d->caret)), off = g.d->caret - ls;
        if (s.back() != '\n') s += eolStr();
        replaceRange(ls, ls, s, ls + s.size() + off, ls + s.size() + off);
        return;
    }
    g.d->doc.breakCoalesce();
    replaceSel((const u8*)s.data(), s.size(), false);
    g.d->doc.breakCoalesce();
}

u64 posFromPoint(int x, int y) {
    if (g.rows.empty()) return 0;
    LayoutCfg c = cfg();
    int ri = y / g.ch;
    if (y < 0) ri = 0;
    if (ri >= (int)g.rows.size()) ri = (int)g.rows.size() - 1;
    int col = g.d->hcol;
    if (x > g.gutterPx) col += (x - g.gutterPx + g.cw / 2) / g.cw;
    return posOfCol(g.d->doc, g.rows[(size_t)ri], col, c);
}

// ====================================================================== files

void startIndex(const u8* data, u64 len, bool forceSync) {
    std::unique_ptr<LineIndex> idx(new LineIndex());
    KillTimer(g.frame, kTimerIndex);
    g.d->indexing = false;
    unsigned gen = g.d->indexGen = ++g_gen;
    if (forceSync || len <= kSyncIndexMax) {
        idx->buildSync(data, len);
    } else {
        HWND frame = g.frame;
        idx->buildAsync(data, len, [frame, gen]() { PostMessageW(frame, WM_APP_INDEX, (WPARAM)gen, 0); });
        g.d->indexing = true;
        SetTimer(g.frame, kTimerIndex, 200, nullptr);
    }
    // Replacing the old index stops its worker; the caller must do this before
    // releasing the memory that worker was reading.
    g.d->index = std::move(idx);
}

void clearVcs() {
    g.d->vcs = VcsInfo();
    g.d->choices.clear();
    g.d->hunks.clear();
    g.d->baseHash.clear();
    g.d->baseDoc.reset(nullptr, 0, nullptr);
    g.d->baseText.clear();
    g.d->diffDocVersion = NPOS;
}

// Asks a worker thread which version control system manages the file and for
// its base revision. The answer arrives as WM_APP_VCS; opening never waits.
void startVcsQuery(bool samePath) {
    unsigned gen = g.d->vcsGen = ++g_gen;
    if (!samePath) {
        clearVcs();
        g.d->p4Asked = false;
    }
    g.d->vcsPending = !g.d->path.empty();
    if (g.d->vcsPending) spinKick();
    if (g.d->path.empty()) return;
    std::wstring path = g.d->path, spec = g.d->baseSpec;
    HWND frame = g.frame;
    std::thread([path, spec, gen, frame]() {
        VcsInfo* r = new VcsInfo(queryVcs(path, (size_t)kDiffMax));
        if (!spec.empty() && r->kind != VcsKind::None) {
            // A revision picked in File History is the base instead.
            std::vector<u8> bytes;
            std::wstring err;
            if (fetchRevision(path, r->kind, spec, (size_t)kDiffMax, bytes, err)) {
                r->base.swap(bytes);
                r->haveBase = true;
                r->tracked = true;
                r->baseError.clear();
            } else {
                r->base.clear();
                r->haveBase = false;
                r->tracked = true;
                r->baseError = err;
            }
            r->baseFrom = spec;
        }
        if (!PostMessageW(frame, WM_APP_VCS, (WPARAM)gen, (LPARAM)r)) delete r;
    }).detach();
}

// Set by onVcsResult: the answer says something else about a file than was
// known (checked out, reverted, moved to another changelist): the Changelists
// panel is behind. A first answer about a file is no change. And: Source
// Control > Refresh was chosen, which reads the panels again whatever came.
bool g_vcsStateChanged = false, g_scRefreshAsked = false;

void onVcsResult(unsigned gen, VcsInfo* raw) {
    std::unique_ptr<VcsInfo> info(raw);
    g_vcsStateChanged = false;
    // The answer may be for a tab in the background; apply it to that tab.
    DocState* t = tabByVcsGen(gen);
    if (!t) return;  // the file was closed or asked again since
    DocState* active = g.d;
    g.d = t;
    g.d->vcsPending = false;
    std::vector<u8> oldBase;
    oldBase.swap(g.d->baseText);
    g.d->baseDoc.reset(nullptr, 0, nullptr);
    g.d->baseHash.clear();
    g_vcsStateChanged = g.d->vcs.kind != VcsKind::None &&
                        (g.d->vcs.action != info->action || g.d->vcs.change != info->change || g.d->vcs.opened != info->opened);
    g.d->vcs = std::move(*info);
    if (g.d->vcs.haveBase) {
        // Bring the base revision into the same form the document is held in.
        const std::vector<u8>& b = g.d->vcs.base;
        if (b.size() >= 2 && ((b[0] == 0xFF && b[1] == 0xFE) || (b[0] == 0xFE && b[1] == 0xFF)))
            utf16ToUtf8(b.data() + 2, b.size() - 2, b[0] == 0xFE, g.d->baseText);
        else if (b.size() >= 3 && b[0] == 0xEF && b[1] == 0xBB && b[2] == 0xBF)
            g.d->baseText.assign(b.begin() + 3, b.end());
        else
            g.d->baseText = b;
        std::vector<u8>().swap(g.d->vcs.base);
        g.d->baseIdx.buildSync(g.d->baseText.data(), g.d->baseText.size());
        g.d->baseDoc.reset(g.d->baseText.data(), g.d->baseText.size(), &g.d->baseIdx);
        LineHasher h;
        h.feed(g.d->baseText.data(), g.d->baseText.size());
        h.finish();
        g.d->baseHash.swap(h.lines);
    }
    // Choices stay until the base revision changes (submit, revert, sync).
    if (g.d->baseText != oldBase) g.d->choices.clear();
    // The latest revision may have moved (sync, submit): blame it again when needed.
    g.d->blameLoaded = false;
    g.d->localVersion = NPOS;
    g.d->hlBase = DocState::HlCache();
    recomputeDiff();
    g.d = active;
    if (t == active) refresh(false);
    else invalidateTabs();
    // Its repository or workspace is indexed from now on; the folder view shows it if this file is in front.
    if (t == active) fvFollow(false);
    else projectOf(t, true);
}

bool loadBacking(const std::wstring& path, Backing& b, u64& size, bool forceMap, DWORD& err) {
    b.file = CreateFileW(path.c_str(), GENERIC_READ, FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                         nullptr, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, nullptr);
    if (b.file == INVALID_HANDLE_VALUE) {
        err = GetLastError();
        return false;
    }
    LARGE_INTEGER li;
    if (!GetFileSizeEx(b.file, &li)) {
        err = GetLastError();
        b.close();
        return false;
    }
    size = (u64)li.QuadPart;
    if (size == 0) {
        b.close();
        return true;
    }
    if (size <= kHeapMax && !forceMap) {
        b.heap.resize((size_t)size);
        u64 done = 0;
        while (done < size) {
            DWORD got = 0;
            DWORD want = (DWORD)std::min<u64>(size - done, 1u << 30);
            if (!ReadFile(b.file, b.heap.data() + done, want, &got, nullptr) || got == 0) break;
            done += got;
        }
        if (done != size) {  // the file shrank while reading; keep what we got
            size = done;
            b.heap.resize((size_t)size);
        }
        CloseHandle(b.file);
        b.file = INVALID_HANDLE_VALUE;
        return true;
    }
    b.map = CreateFileMappingW(b.file, nullptr, PAGE_READONLY, 0, 0, nullptr);
    if (b.map) b.view = (const u8*)MapViewOfFile(b.map, FILE_MAP_READ, 0, 0, 0);
    if (!b.view) {
        err = GetLastError();
        b.close();
        return false;
    }
    b.mapped = true;
    return true;
}

void resetViewState() {
    g.d->top = g.d->caret = g.d->anchor = 0;
    g.d->hcol = 0;
    g.d->wantCol = -1;
}

bool openPath(const std::wstring& path, bool keepView) {
    Backing nb;
    u64 size = 0;
    DWORD err = 0;
    if (!loadBacking(path, nb, size, false, err)) {
        errorBox(L"Could not open the file.", path, err);
        return false;
    }
    const u8* data = nb.mapped ? nb.view : nb.heap.data();
    u64 skip = 0;
    FileEnc enc = FE_UTF8;
    if (size >= 3 && data[0] == 0xEF && data[1] == 0xBB && data[2] == 0xBF) {
        enc = FE_UTF8BOM;
        skip = 3;
    } else if (size >= 2 && data[0] == 0xFF && data[1] == 0xFE) {
        enc = FE_UTF16LE;
    } else if (size >= 2 && data[0] == 0xFE && data[1] == 0xFF) {
        enc = FE_UTF16BE;
    } else if (!looksUtf8(data, std::min<u64>(size, 1u << 16))) {
        enc = FE_ANSI;
        ensureAnsiTable();
    }
    if (enc == FE_UTF16LE || enc == FE_UTF16BE) {
        // UTF-16 is converted once on load and converted back on save.
        std::vector<u8> conv;
        utf16ToUtf8(data + 2, size - 2, enc == FE_UTF16BE, conv);
        nb.close();
        nb.heap.swap(conv);
        data = nb.heap.data();
        size = nb.heap.size();
    }
    const u8* text = size ? data + skip : nullptr;
    u64 len = size - skip;

    // Line ending style: whatever the first line uses.
    bool crlf = true;
    if (len) {
        const void* q = memchr(text, '\n', (size_t)std::min<u64>(len, 1u << 16));
        if (q) crlf = q != (const void*)text && ((const u8*)q)[-1] == '\r';
    }

    // Order matters: stop the old index worker, point the document at the new
    // data, and only then release the old file.
    g.d->index.reset();
    startIndex(text, len, false);
    g.d->doc.reset(text, len, g.d->index.get());
    g.d->back.take(nb);
    g.d->bomSkip = skip;
    const bool samePath = lstrcmpiW(path.c_str(), g.d->path.c_str()) == 0;
    g.d->path = path;
    g.d->enc = enc;
    g.d->crlf = crlf;
    if (!keepView) resetViewState();
    // Binary: a NUL byte near the start (text files do not have them).
    g.d->binary = len && memchr(text, 0, (size_t)std::min<u64>(len, 64u << 10)) != nullptr;
    g.d->extra.clear();
    g.boxActive = false;
    noteDiskState();
    detectLang();
    startVcsQuery(samePath);
    refresh(false);
    return true;
}

void newDocument() {
    g.d->index.reset();
    startIndex(nullptr, 0, true);
    g.d->doc.reset(nullptr, 0, g.d->index.get());
    g.d->back.close();
    g.d->bomSkip = 0;
    g.d->path.clear();
    g.d->enc = FE_UTF8;
    g.d->crlf = true;
    g.d->extra.clear();
    g.d->diskKnown = false;
    resetViewState();
    startVcsQuery(false);
    refresh(false);
}

struct Writer {
    HANDLE h = INVALID_HANDLE_VALUE;
    std::vector<u8> buf;
    bool ok = true;
    DWORD err = 0;

    void raw(const u8* p, u64 n) {
        while (n && ok) {
            DWORD want = (DWORD)std::min<u64>(n, 64u << 20), put = 0;
            if (!WriteFile(h, p, want, &put, nullptr) || put == 0) {
                ok = false;
                err = GetLastError();
                return;
            }
            p += put;
            n -= put;
        }
    }
    void flush() {
        if (!buf.empty()) raw(buf.data(), buf.size());
        buf.clear();
    }
    void put(const u8* p, u64 n) {
        if (n >= (1u << 20)) {
            flush();
            raw(p, n);
            return;
        }
        buf.insert(buf.end(), p, p + n);
        if (buf.size() >= (1u << 20)) flush();
    }
};

bool writeDoc(const std::wstring& tmp, DWORD& err) {
    Writer w;
    w.h = CreateFileW(tmp.c_str(), GENERIC_WRITE, 0, nullptr, CREATE_ALWAYS, FILE_ATTRIBUTE_NORMAL, nullptr);
    if (w.h == INVALID_HANDLE_VALUE) {
        err = GetLastError();
        return false;
    }
    w.buf.reserve(1u << 20);
    if (g.d->enc == FE_UTF8BOM) {
        const u8 bom[3] = {0xEF, 0xBB, 0xBF};
        w.put(bom, 3);
    }
    if (g.d->enc == FE_UTF16LE || g.d->enc == FE_UTF16BE) {
        const bool be = g.d->enc == FE_UTF16BE;
        const u8 bom[2] = {(u8)(be ? 0xFE : 0xFF), (u8)(be ? 0xFF : 0xFE)};
        w.put(bom, 2);
        Utf8ToUtf16 conv;
        std::vector<u16> out;
        auto emit = [&]() {
            if (be)
                for (u16& u : out) u = (u16)((u << 8) | (u >> 8));
            w.put((const u8*)out.data(), out.size() * 2);
            out.clear();
        };
        g.d->doc.forEachPiece([&](const u8* p, u64 n) {
            while (n && w.ok) {
                u64 k = std::min<u64>(n, 1u << 18);
                conv.feed(p, k, out);
                emit();
                p += k;
                n -= k;
            }
            return w.ok;
        });
        conv.finish(out);
        emit();
    } else {
        g.d->doc.forEachPiece([&](const u8* p, u64 n) {
            w.put(p, n);
            return w.ok;
        });
    }
    w.flush();
    if (w.ok && !FlushFileBuffers(w.h)) {
        w.ok = false;
        w.err = GetLastError();
    }
    CloseHandle(w.h);
    err = w.err;
    return w.ok;
}

bool replaceFile(const std::wstring& tmp, const std::wstring& path, DWORD& err) {
    if (GetFileAttributesW(path.c_str()) != INVALID_FILE_ATTRIBUTES) {
        // Keeps the original file's attributes and permissions.
        if (ReplaceFileW(path.c_str(), tmp.c_str(), nullptr, REPLACEFILE_IGNORE_MERGE_ERRORS, nullptr, nullptr))
            return true;
    }
    if (MoveFileExW(tmp.c_str(), path.c_str(), MOVEFILE_REPLACE_EXISTING | MOVEFILE_COPY_ALLOWED)) return true;
    err = GetLastError();
    return false;
}

bool saveTo(const std::wstring& path) {
    const bool wasUntitled = g.d->path.empty();
    HCURSOR oldCur = SetCursor(LoadCursorW(nullptr, IDC_WAIT));
    std::wstring tmp = path + L".jn-tmp";
    DWORD err = 0;
    if (!writeDoc(tmp, err)) {
        DeleteFileW(tmp.c_str());
        SetCursor(oldCur);
        errorBox(L"Could not write the file.", path, err);
        return false;
    }
    const bool samePath = !g.d->path.empty() && lstrcmpiW(path.c_str(), g.d->path.c_str()) == 0;
    const bool wasMapped = g.d->back.mapped;
    const bool mustRelease = wasMapped && samePath;
    if (mustRelease) {
        // Windows will not replace a file that is memory-mapped, so let go of it first.
        g.d->index.reset();
        g.d->back.close();
    }
    if (!replaceFile(tmp, path, err)) {
        if (mustRelease) {
            // Put the mapping back; the document itself is untouched.
            Backing nb;
            u64 size = 0;
            DWORD e2 = 0;
            if (loadBacking(g.d->path, nb, size, true, e2) && nb.view && size >= g.d->bomSkip) {
                const u8* text = nb.view + g.d->bomSkip;
                startIndex(text, size - g.d->bomSkip, true);
                g.d->doc.rebaseOriginal(text, g.d->index.get());
                g.d->doc.indexReady();
                g.d->back.take(nb);
                DeleteFileW(tmp.c_str());
                SetCursor(oldCur);
                errorBox(L"Could not replace the file. Your changes are still open and unsaved.", path, err);
            } else {
                // The original is gone as well. The edited text is in the temp file.
                g.d->doc.reset(nullptr, 0, nullptr);
                SetCursor(oldCur);
                errorBox(L"Could not replace the file, and the original could not be reopened.\n"
                         L"Your edited text was written next to it with the extension .jn-tmp.",
                         path, err);
                openPath(tmp, true);
            }
        } else {
            DeleteFileW(tmp.c_str());
            SetCursor(oldCur);
            errorBox(L"Could not replace the file.", path, err);
        }
        refresh(false);
        return false;
    }
    if (wasMapped) {
        // Continue from the freshly written file (undo history starts over).
        // If the old mapping was released, the document must not point at it
        // while the new file is being opened.
        if (mustRelease) g.d->doc.reset(nullptr, 0, nullptr);
        if (!openPath(path, true)) {
            g.d->path = path;
            detectLang();
        }
    } else {
        g.d->path = path;
        detectLang();
        g.d->doc.markSaved();
        startVcsQuery(samePath);
    }
    noteDiskState();
    addRecent(path);
    // An Untitled file got a folder: its terminal was in the home folder, a new one starts next to the file.
    if (wasUntitled && g.term) termClose((UINT_PTR)g.d);
    termFollowFile();
    SetCursor(oldCur);
    refresh(false);
    return true;
}

// The folder Open and Save As start in: the last one used, else the file in front's.
std::wstring g_lastDialogFolder;

bool cmdSaveAs() {
    std::wstring file = g.d->path;
    if (file.empty()) file = g_lastDialogFolder.empty() ? std::wstring() : g_lastDialogFolder + L"\\Untitled.txt";
    if (!uiFileDialog(g.frame, true, file)) return false;
    const size_t k = file.find_last_of(L'\\');
    if (k != std::wstring::npos) g_lastDialogFolder = file.substr(0, k);
    return saveTo(file);
}

bool cmdSave() {
    if (g.d->path.empty()) return cmdSaveAs();
    if (!g.d->doc.modified()) return true;
    return saveTo(g.d->path);
}

bool confirmDiscard() {
    if (!g.d->doc.modified()) return true;
    std::wstring msg = L"Do you want to save changes to " + fileNameOf(g.d->path) + L"?";
    int r = msgBox(g.frame, msg.c_str(), kAppName, MB_YESNOCANCEL | MB_ICONWARNING);
    if (r == IDYES) return cmdSave();
    return r == IDNO;
}

void cmdOpen() {
    std::wstring start = g_lastDialogFolder;
    if (start.empty() && g.d && !g.d->path.empty()) {
        const size_t k = g.d->path.find_last_of(L'\\');
        if (k != std::wstring::npos) start = g.d->path.substr(0, k);
    }
    std::wstring file = start;
    if (!uiFileDialog(g.frame, false, file)) return;
    const size_t k = file.find_last_of(L'\\');
    if (k != std::wstring::npos) g_lastDialogFolder = file.substr(0, k);
    openInTab(file);
}

// ====================================================================== changes and diff view

void layoutFrame();
void setWrap(bool on);

void gotoChange(bool forward) {
    if (!g.d->doc.linesKnown()) return;
    if (g.d->diffDocVersion != g.d->doc.version()) recomputeDiff();
    std::vector<Slot> slots = buildSlots();
    u64 line = g.d->doc.lineOf(g.d->caret);
    int pick = -1;
    if (forward) {
        for (size_t i = 0; i < slots.size(); i++)
            if (slots[i].bStart > line) {
                pick = (int)i;
                break;
            }
    } else {
        for (size_t i = slots.size(); i-- > 0;)
            if (slots[i].bStart < line) {
                pick = (int)i;
                break;
            }
    }
    if (pick < 0) {
        MessageBeep(MB_OK);
        return;
    }
    const Slot& sl = slots[(size_t)pick];
    moveCaret(g.d->doc.lineStart(sl.bStart), false);
    // Bring the change to the middle of the window.
    g.d->top = g.d->doc.lineStart(sl.bStart);
    g.d->topFill = 0;
    scrollRows(-(g.visRows / 2));
    refresh(false);
}

// Puts the base revision's lines back for the change the caret is in.
// Applies one of the three choices to change `hi`.
// The text a slot's lines should hold for a given choice.
std::string choiceText(const DocState::Choice& c, int choice) {
    std::string base = g.d->baseDoc.text(g.d->baseDoc.lineStart(c.aStart),
                                      g.d->baseDoc.lineStart(c.aStart + c.aCount) - g.d->baseDoc.lineStart(c.aStart));
    normalizeEol(base, g.d->crlf);
    const char* eol = g.d->crlf ? "\r\n" : "\n";
    if (choice == kUseDepot) return base;
    if (choice == kKeepYours) return c.yours;
    if (!base.empty() && base.back() != '\n' && !c.yours.empty()) base += eol;
    return base + c.yours;
}

// Applies one of the three choices to slot `si` (as painted). Any choice can
// be changed again later: your own lines are remembered until you submit.
void applyChoice(int si, int choice) {
    if (!g.d->vcs.haveBase || !g.d->doc.linesKnown()) return;
    if (g.d->diffDocVersion != g.d->doc.version()) recomputeDiff();
    std::vector<Slot> slots = buildSlots();
    if (si < 0 || (size_t)si >= slots.size()) return;
    Slot sl = slots[(size_t)si];
    const u64 b0 = g.d->doc.lineStart(sl.bStart), b1 = g.d->doc.lineStart(sl.bStart + sl.bCount);
    const std::string now = g.d->doc.text(b0, b1 - b0);
    if (sl.rec < 0) {
        g.d->choices.push_back({sl.aStart, sl.aCount, now, kKeepYours});
        sl.rec = (int)g.d->choices.size() - 1;
    }
    DocState::Choice& rec = g.d->choices[(size_t)sl.rec];
    // If you edited these lines after choosing, your edit becomes "yours".
    if (now != choiceText(rec, rec.choice)) {
        rec.yours = now;
        rec.choice = kKeepYours;
    }
    if (choice == rec.choice) return;
    std::string t = choiceText(rec, choice);
    const char* eol = g.d->crlf ? "\r\n" : "\n";
    if (!t.empty() && t.back() != '\n' && b1 < g.d->doc.size()) t += eol;
    if (!t.empty() && b0 == g.d->doc.size() && b0 > 0 && g.d->doc.at(b0 - 1) != '\n') t = eol + t;
    rec.choice = choice;
    g.d->doc.breakCoalesce();
    g.d->doc.beginGroup();
    g.d->doc.erase(b0, b1 - b0);
    g.d->doc.insert(b0, (const u8*)t.data(), t.size());
    g.d->doc.endGroup();
    afterEdit(b0);
}

// Ctrl+R: use the depot version of the change at the caret.
// Ctrl+R: use the depot version of the change at the caret.
void revertChange() {
    if (!g.d->vcs.haveBase || !g.d->doc.linesKnown()) return;
    if (g.d->diffDocVersion != g.d->doc.version()) recomputeDiff();
    u32 line = (u32)g.d->doc.lineOf(g.d->caret);
    std::vector<Slot> slots = buildSlots();
    for (size_t i = 0; i < slots.size(); i++) {
        const Slot& sl = slots[i];
        if (line >= sl.bStart && line < sl.bStart + std::max<u32>(sl.bCount, 1)) {
            applyChoice((int)i, kUseDepot);
            return;
        }
    }
    MessageBeep(MB_OK);
}

void toggleDiff() {
    g.diffOn = !g.diffOn;
    if (g.diffOn) {
        // The two sides are matched line by line, so wrapping is off while comparing.
        g.wrapBeforeDiff = g.wrap;
        if (g.wrap) setWrap(false);
    }
    ShowWindow(g.diffPane, g.diffOn ? SW_SHOW : SW_HIDE);
    ShowWindow(g.strip, g.diffOn ? SW_SHOW : SW_HIDE);
    layoutFrame();
    updateSidePane();
    if (!g.diffOn && g.wrapBeforeDiff) setWrap(true);
    refresh(true);
}

// Left pane of the diff view: the base revision, read-only, scrolled so that
// the line matching the middle of the editor sits at the same height.
// ---- left pane: the base revision

void paintDiff(HWND hwnd) {
    PAINTSTRUCT ps;
    HDC wdc = BeginPaint(hwnd, &ps);
    RECT rc;
    GetClientRect(hwnd, &rc);
    const int W = rc.right, H = rc.bottom;
    if (W <= 0 || H <= 0) {
        EndPaint(hwnd, &ps);
        return;
    }
    HDC dc = CreateCompatibleDC(wdc);
    HBITMAP bmp = CreateCompatibleBitmap(wdc, W, H);
    HGDIOBJ oldBmp = SelectObject(dc, bmp);
    const COLORREF bg = g.pal.bg, fg = g.pal.fg;
    const COLORREF dim = g.pal.dim;
    fillRect(dc, 0, 0, W, H, bg);
    SetBkMode(dc, TRANSPARENT);

    if (const wchar_t* note = diffNote()) {
        HGDIOBJ of = SelectObject(dc, g.uiFont);
        SetTextColor(dc, dim);
        RECT t = {MulDiv(12, g.dpi, 96), 0, W - MulDiv(12, g.dpi, 96), H};
        RECT m = t;
        DrawTextW(dc, note, -1, &m, DT_CENTER | DT_WORDBREAK | DT_NOPREFIX | DT_CALCRECT);
        t.top += std::max(0, (H - (int)(m.bottom - m.top)) / 2);
        DrawTextW(dc, note, -1, &t, DT_CENTER | DT_WORDBREAK | DT_NOPREFIX);
        SelectObject(dc, of);
    } else {
        HGDIOBJ of = SelectObject(dc, g.font);
        LayoutCfg c = cfg();
        c.wrapCols = 0;
        const u64 totalA = g.d->baseHash.size();
        int digits = 3;
        for (u64 v = totalA; v >= 1000; v /= 10) digits++;
        const int gut = (digits + 2) * g.cw;
        const int cols = std::max(1, (W - gut) / g.cw);
        const u64 top = alignedTop();
        auto yOfRow = [&](u64 row) { return (int)(((i64)row - (i64)top) * g.ch); };
        HlPainter hpBase;
        if (hlOn()) {
            hlSync(g.d->baseDoc, g.d->hlBase);
            hpBase.d = &g.d->baseDoc;
            hpBase.lang = g.d->lang;
            hpBase.cache = &g.d->hlBase;
        }
        // Change backgrounds first (line numbers included), so text draws over them.
        for (const Hunk& h : g.d->hunks) {
            const u64 r0 = changeTopRow(h.aStart, h.aCount, h.bStart, h.bCount);
            const int y0 = yOfRow(r0), yLines = yOfRow(r0 + h.aCount), y1 = yOfRow(r0 + std::max(h.aCount, h.bCount));
            if (y1 < 0 && y0 < 0) continue;
            if (y0 > H) continue;
            const COLORREF col = changeColor(h.aCount, h.bCount);
            fillRect(dc, 0, y0, W, yLines, tintOf(col));       // lines that changed
            fillRect(dc, 0, yLines, W, y1, fillTintOf(col));   // fillers: lines only on the right
            // Borders: the same lines the band in the strip continues.
            const int ew = edgeW();
            fillRect(dc, 0, y0, W, y0 + ew, edgeOf(col));
            if (h.aCount > 0) fillRect(dc, 0, yLines - ew, W, yLines, edgeOf(col));
        }
        // Binary search for the first base line at or below the top row.
        u64 lo = 0, hi = totalA;
        while (lo < hi) {
            u64 mid = (lo + hi) / 2;
            if (alignedA(mid) < top) lo = mid + 1;
            else hi = mid;
        }
        u64 row = top;
        for (u64 line = lo;; line++) {
            const u64 at = line < totalA ? alignedA(line) : alignedA(totalA);
            // Rows before this line that have no line on this side: fillers.
            row = std::max(row, at);  // filler rows were painted with their change above
            if (line >= totalA) break;
            const int y = yOfRow(at);
            if (y >= H) break;
            row = at + 1;
            wchar_t nb[32];
            int k = swprintf(nb, 32, L"%llu", (unsigned long long)line + 1);
            RECT grc = {0, y, gut - g.cw, y + g.ch};
            SetTextColor(dc, dim);
            DrawTextW(dc, nb, k, &grc, DT_RIGHT | DT_SINGLELINE | DT_NOPREFIX | DT_NOCLIP);
            Row r = rowAt(g.d->baseDoc, g.d->baseDoc.lineStart(line), c);
            // What changed within the line, against the matching current line.
            int hi = hunkAtA(g.d->hunks, (u32)line);
            if (hi >= 0) {
                const Hunk& h = g.d->hunks[(size_t)hi];
                if (h.aCount && h.bCount && line - h.aStart < h.bCount) {
                    u64 x0, x1;
                    if (inlineSpan(g.d->baseDoc, r.start, r.end, g.d->doc, h.bStart + (line - h.aStart), x0, x1)) {
                        int c0 = colOf(g.d->baseDoc, r, x0, c), c1 = colOf(g.d->baseDoc, r, x1, c);
                        int px0 = std::max(gut, gut + (c0 - g.d->hcol) * g.cw);
                        int px1 = std::min(W, gut + (c1 - g.d->hcol) * g.cw);
                        const int ew = edgeW();
                        if (px1 > px0) fillRect(dc, px0, y + ew, px1, y + g.ch - ew, inlineOf(changeColor(h.aCount, h.bCount)));
                    }
                }
            }
            SetTextColor(dc, fg);
            drawRowText(dc, g.d->baseDoc, r, gut, W, y, g.d->hcol, cols, c, hlOn() ? hpBase.row(line, r.start, r.end) : nullptr);
        }
        SelectObject(dc, of);
    }
    BitBlt(wdc, 0, 0, W, H, dc, 0, 0, SRCCOPY);
    SelectObject(dc, oldBmp);
    DeleteObject(bmp);
    DeleteDC(dc);
    EndPaint(hwnd, &ps);
}

LRESULT CALLBACK diffProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {
    switch (msg) {
    case WM_ERASEBKGND: return 1;
    case WM_PAINT: paintDiff(hwnd); return 0;
    case WM_MOUSEWHEEL:
    case WM_MOUSEHWHEEL: return SendMessageW(g.view, msg, wp, lp);
    case WM_LBUTTONDOWN: SetFocus(g.view); return 0;
    }
    return DefWindowProcW(hwnd, msg, wp, lp);
}

// ---- middle strip: connecting bands and the three choices per change




void paintStrip(HWND hwnd) {
    PAINTSTRUCT ps;
    HDC wdc = BeginPaint(hwnd, &ps);
    RECT rc;
    GetClientRect(hwnd, &rc);
    const int W = rc.right, H = rc.bottom;
    g.icons.clear();
    if (W <= 0 || H <= 0) {
        EndPaint(hwnd, &ps);
        return;
    }
    HDC dc = CreateCompatibleDC(wdc);
    HBITMAP bmp = CreateCompatibleBitmap(wdc, W, H);
    HGDIOBJ oldBmp = SelectObject(dc, bmp);
    const COLORREF face = g.pal.face, bg = g.pal.bg,
                   fg = g.pal.fg;
    // Same background as the panes, so the bands flow straight into them.
    fillRect(dc, 0, 0, W, H, bg);
    (void)face;
    (void)fg;

    if (!diffNote()) {
        const u64 top = alignedTop();
        const int icon = MulDiv(13, g.dpi, 96), gap = MulDiv(3, g.dpi, 96);
        g_slots = buildSlots();
        for (size_t i = 0; i < g_slots.size(); i++) {
            const Slot& sl = g_slots[i];
            const u64 ra = changeTopRow(sl.aStart, sl.aCount, sl.bStart, sl.bCount), rb = ra;
            auto y = [&](u64 row) { return (double)((i64)row - (i64)top) * g.ch; };
            // The band starts and ends exactly where the tinted rows are on
            // each side; a side with no lines is a thin line at its position.
            const double a0 = y(ra), a1 = y(ra + sl.aCount), b0 = y(rb), b1 = y(rb + sl.bCount);
            if (std::max(a1, b1) < -g.ch || std::min(a0, b0) > H + g.ch) continue;
            const bool settled = sl.choice == kUseDepot;
            const COLORREF col = settled ? g.pal.dim : sl.choice == kUseBoth ? g.pal.added
                                                                : changeColor(sl.aCount, sl.bCount);
            drawDiffBand(dc, W, (float)a0, (float)a1, (float)b0, (float)b1, settled ? fillTintOf(col) : tintOf(col),
                         edgeOf(col), (float)edgeW());

            // The three choices as buttons, one above the other, centred on the
            // band. The one in effect is tinted and outlined in its colour, like
            // a toggle that is on. (Who made the change is in the status bar
            // while the mouse is on them: see setHover.)
            const int bs = std::min(W - MulDiv(4, g.dpi, 96), MulDiv(18, g.dpi, 96)), bgap = MulDiv(2, g.dpi, 96);
            const int total = 3 * bs + 2 * bgap;
            const int cy = (int)std::lround((std::min(a0, b0) + std::max(a1, b1)) / 2);
            if (cy + total / 2 < 0 || cy - total / 2 > H) continue;
            const int x = (W - bs) / 2;
            int by = cy - total / 2;  // (the top of the next button)
            const int order[3] = {kUseDepot, kUseBoth, kKeepYours};
            const Glyph glyphs[3] = {GLYPH_LEFT, GLYPH_BOTH, GLYPH_RIGHT};
            const COLORREF tints[3] = {g.pal.depot, g.pal.added, g.pal.yours};
            for (int k = 0; k < 3; k++) {
                const int choice = order[k];
                RECT r = {x, by, x + bs, by + bs};
                const bool hot = g.hoverHunk == (int)i && g.hoverChoice == choice;
                const bool held = hot && g.pressHunk == (int)i && g.pressChoice == choice;
                const bool on = sl.choice == choice;
                ButtonState st = held ? BTN_PRESSED : on ? (hot ? BTN_LATCHED_HOT : BTN_LATCHED) : hot ? BTN_HOT : BTN_NORMAL;
                drawButton(dc, r, st, g.pal, tints[k]);
                drawGlyph(dc, glyphBox(r), glyphs[k], choice == kKeepYours ? g.pal.yours : g.pal.depot, g.pal.yours,
                          false);
                g.icons.push_back({r, (int)i, choice});
                by += bs + bgap;
            }
        }
    }
    BitBlt(wdc, 0, 0, W, H, dc, 0, 0, SRCCOPY);
    SelectObject(dc, oldBmp);
    DeleteObject(bmp);
    DeleteDC(dc);
    EndPaint(hwnd, &ps);
}

const wchar_t* choiceHint(int choice) {
    switch (choice) {
    case kUseDepot: return L"Use the depot version here (you can switch back until you submit)";
    case kUseBoth: return L"Use both: the depot lines followed by yours";
    default: return L"Use your version here";
    }
}

void applyChoice(int hi, int choice);

void setHover(int hunk, int choice) {
    if (hunk == g.hoverHunk && choice == g.hoverChoice) return;
    g.hoverHunk = hunk;
    g.hoverChoice = choice;
    g.hint = hunk >= 0 ? choiceHint(choice) : L"";
    // And who made the change (the strip is too thin to say it).
    if (hunk >= 0 && hunk < (int)g_slots.size() && g.d && g.d->vcs.kind != VcsKind::None) {
        const Slot& sl = g_slots[(size_t)hunk];
        const Owner o = changeOwner({sl.aStart, sl.aCount, sl.bStart, sl.bCount});
        if (!o.who.empty()) g.hint += L"   \x00B7   " + o.who + (o.detail.empty() ? std::wstring() : L", " + o.detail);
    }
    InvalidateRect(g.strip, nullptr, FALSE);
    updateStatus();
}

LRESULT CALLBACK stripProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {
    auto hit = [&](POINT pt, int& hunk, int& choice) {
        hunk = choice = -1;
        for (const auto& ic : g.icons)
            if (PtInRect(&ic.rc, pt)) {
                hunk = ic.hunk;
                choice = ic.choice;
            }
    };
    switch (msg) {
    case WM_ERASEBKGND: return 1;
    case WM_PAINT: paintStrip(hwnd); return 0;
    case WM_MOUSEWHEEL:
    case WM_MOUSEHWHEEL: return SendMessageW(g.view, msg, wp, lp);
    case WM_MOUSEMOVE: {
        POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
        if (g.dragSplit == 1) {  // moving the middle: where the strip's left edge goes
            // On the screen: the two sides sit in the group of the file being edited, wherever that is.
            POINT f = pt;
            ClientToScreen(hwnd, &f);
            RECT dr, vr;
            GetWindowRect(g.diffPane, &dr);
            GetWindowRect(g.view, &vr);
            const int avail = (int)(vr.right - dr.left) - stripW();
            if (avail > 0) g.diffSplit = std::clamp((double)(f.x - dr.left - g.dragOffset) / avail, 0.05, 0.95);
            layoutFrame();
            UpdateWindow(g.frame);
            return 0;
        }
        int hunk, choice;
        hit(pt, hunk, choice);
        setHover(hunk, choice);
        TRACKMOUSEEVENT tme = {sizeof(tme), TME_LEAVE, hwnd, 0};
        TrackMouseEvent(&tme);
        return 0;
    }
    case WM_MOUSELEAVE:
        if (GetCapture() != hwnd) setHover(-1, -1);
        return 0;
    case WM_SETCURSOR:
        if (g.hoverHunk >= 0) {
            SetCursor(LoadCursorW(nullptr, IDC_HAND));
            return TRUE;
        }
        // Anywhere else the strip is the divider between the two sides.
        SetCursor(LoadCursorW(nullptr, IDC_SIZEWE));
        return TRUE;
    case WM_LBUTTONDOWN:
    case WM_LBUTTONDBLCLK: {
        // Pushed in while held; the choice applies on release, over the same button.
        if (g.hoverHunk >= 0) {
            g.pressHunk = g.hoverHunk;
            g.pressChoice = g.hoverChoice;
            SetCapture(hwnd);
            InvalidateRect(hwnd, nullptr, FALSE);
        } else if (msg == WM_LBUTTONDBLCLK) {  // double click: both sides equal again
            g.diffSplit = 0.5;
            layoutFrame();
            saveSettings();
        } else {
            g.dragSplit = 1;
            g.dragOffset = GET_X_LPARAM(lp);
            SetCapture(hwnd);
        }
        return 0;
    }
    case WM_LBUTTONUP: {
        if (GetCapture() != hwnd) return 0;
        if (g.dragSplit == 1) {
            g.dragSplit = 0;
            ReleaseCapture();
            saveSettings();
            SetFocus(g.view);
            return 0;
        }
        POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
        int hunk, choice;
        hit(pt, hunk, choice);
        const int ph = g.pressHunk, pc = g.pressChoice;
        g.pressHunk = g.pressChoice = -1;
        ReleaseCapture();
        SetFocus(g.view);
        if (hunk == ph && choice == pc && ph >= 0) applyChoice(ph, pc);
        InvalidateRect(hwnd, nullptr, FALSE);
        return 0;
    }
    case WM_CAPTURECHANGED:
        if (g.dragSplit == 1) g.dragSplit = 0;
        if (g.pressHunk >= 0) {
            g.pressHunk = g.pressChoice = -1;
            InvalidateRect(hwnd, nullptr, FALSE);
        }
        return 0;
    }
    return DefWindowProcW(hwnd, msg, wp, lp);
}

// ====================================================================== version control actions

bool cmdSave();

std::wstring quoted(const std::wstring& s) { return L"\"" + s + L"\""; }

// ====================================================================== waiting without freezing
//
// Anything slow (git / p4, the server, searching the disk) runs on a worker
// thread while this one keeps handling messages: the window repaints, scrolls,
// takes typing and stays movable, and a throbber in the status bar says what
// it is waiting for. While a wait is on, commands that would change which file
// is open (or start another git / p4 command) are held off with a beep, so
// the code that resumes after the wait finds things as it left them.


void invalidateStatus() {
    if (!g.frame) return;
    RECT rc;
    GetClientRect(g.frame, &rc);
    rc.top = rc.bottom - g.statusH;
    InvalidateRect(g.frame, &rc, FALSE);
}

// A refused action while waiting: a beep, and the status bar says why.
bool refuseWhileBusy() {
    if (!busy()) return false;
    MessageBeep(MB_OK);
    return true;
}

bool deferWhileBusy(std::function<void()> f) {
    if (!busy()) return false;
    if (g_busy.later.size() < 64) g_busy.later.push_back(std::move(f));
    return true;
}

// (WM_APP_LATER) What waited for a wait to end. Anything that finds another wait under way waits again.
void runLater() {
    std::vector<std::function<void()>> todo;
    todo.swap(g_busy.later);
    for (auto& f : todo) {
        if (busy()) {
            g_busy.later.push_back(std::move(f));
            continue;
        }
        f();
    }
}

std::wstring waitLabel(const std::wstring& cmd) {
    const std::wstring p4 = p4Program(), git = gitCmd();
    if (!p4.empty() && cmd.compare(0, p4.size(), p4) == 0) return L"Waiting for Perforce";
    if (!git.empty() && cmd.compare(0, git.size(), git) == 0) return L"Waiting for Git";
    return L"Working";
}

template <class F>
auto awaitWork(const std::wstring& label, F&& work) -> decltype(work()) {
    using R = decltype(work());
    if (GetCurrentThreadId() != g_uiThread || !g.frame) return work();  // already off the UI thread
    std::optional<R> out;
    HANDLE done = CreateEventW(nullptr, TRUE, FALSE, nullptr);
    std::thread worker([&]() {
        out.emplace(work());
        SetEvent(done);
    });
    if (g_busy.depth++ == 0) {
        g_busy.since = GetTickCount64();
        g_busy.frame = 0;
        SetTimer(g.frame, kTimerBusy, 90, nullptr);
        spinKick();
    }
    const std::wstring prevLabel = g_busy.label;
    g_busy.label = label;
    // A dialog that started it is disabled meanwhile, so its buttons cannot run twice.
    HWND act = GetActiveWindow();
    wchar_t cls[16] = L"";
    const bool lockDialog = act && act != g.frame && GetClassNameW(act, cls, 16) && (lstrcmpW(cls, L"#32770") == 0 || lstrcmpW(cls, UI_DIALOG) == 0);
    if (lockDialog) EnableWindow(act, FALSE);
    bool quit = false;
    int quitCode = 0;
    for (;;) {
        const DWORD w = quit ? WaitForSingleObject(done, INFINITE)
                             : MsgWaitForMultipleObjectsEx(1, &done, INFINITE, QS_ALLINPUT, MWMO_INPUTAVAILABLE);
        if (w == WAIT_OBJECT_0) break;
        MSG m;
        while (!quit && PeekMessageW(&m, nullptr, 0, 0, PM_REMOVE)) {
            if (m.message == WM_QUIT) {
                quit = true;
                quitCode = (int)m.wParam;
                break;
            }
            dispatchAppMessage(m);
            dxui::touch(&m);  // as in the app's loop: what the message changed is drawn
        }
    }
    worker.join();
    CloseHandle(done);
    if (lockDialog && IsWindow(act)) {
        EnableWindow(act, TRUE);
        SetActiveWindow(act);
    }
    g_busy.label = prevLabel;
    if (--g_busy.depth == 0) {
        KillTimer(g.frame, kTimerBusy);
        invalidateStatus();
        if (g_busy.closeWanted) {
            g_busy.closeWanted = false;
            PostMessageW(g.frame, WM_CLOSE, 0, 0);
        }
        // (Posted: the code that waited goes on first, finding things as it left them.)
        if (!g_busy.later.empty()) PostMessageW(g.frame, WM_APP_LATER, 0, 0);
    }
    if (quit) PostQuitMessage(quitCode);
    return std::move(*out);
}

// runProcess, without freezing the window.
RunResult runAwait(const std::wstring& cmd, const std::wstring& cwd, unsigned long timeoutMs, bool merge, size_t maxOut,
                   const std::string& input = std::string()) {
    return awaitWork(waitLabel(cmd), [&]() { return runProcess(cmd, cwd, timeoutMs, merge, maxOut, input); });
}

// The throbber: eight squares around a circle, one bright, going round.
// A spinner centred on (cx, cy), fading into `bg`.
void drawSpinner(HDC dc, int cx, int cy, COLORREF bg) {
    const int sz = std::max(2, MulDiv(3, g.dpi, 96)), rad = MulDiv(5, g.dpi, 96);
    // By the clock, not by a count of ticks: every frame shows where it is
    // now, however the frames come (see spinnersOn).
    const int head = (int)((GetTickCount64() / 90) % 8);
    for (int i = 0; i < 8; i++) {
        const double a = i * 3.14159265 / 4;
        const int x = cx + (int)std::lround(std::cos(a) * rad) - sz / 2, y = cy + (int)std::lround(std::sin(a) * rad) - sz / 2;
        const int age = (head - i + 8) % 8;  // 0: the bright one
        fillRect(dc, x, y, x + sz, y + sz, blend(g.pal.accent, bg, std::max(15, 100 - age * 14)));
    }
}

void paintBusy(HDC dc, RECT r) {
    const int sz = std::max(2, MulDiv(3, g.dpi, 96)), rad = MulDiv(5, g.dpi, 96);
    const int cx = r.left + rad + sz, cy = (r.top + r.bottom) / 2;
    drawSpinner(dc, cx, cy, g.pal.face);
    RECT t = {cx + rad + sz + MulDiv(8, g.dpi, 96), r.top, r.right, r.bottom};
    std::wstring label = g_busy.label + L"\x2026";
    SetTextColor(dc, g.pal.faceText);
    DrawTextW(dc, label.c_str(), (int)label.size(), &t, DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX | DT_END_ELLIPSIS);
}

// Runs a git / p4 command in the file's folder and reports failures.
bool runVcs(const std::wstring& cmd) {
    RunResult r = runAwait(cmd, dirOf(g.d->path), 30000, true, 1u << 20);
    if (!r.started) {
        std::wstring msg = L"Could not run:\n\n" + cmd + L"\n\nMake sure the tool is installed and on PATH.";
        msgBox(g.frame, msg.c_str(), kAppName, MB_OK | MB_ICONERROR);
        return false;
    }
    if (r.timedOut || r.exitCode != 0) {
        std::wstring msg = cmd + L"\n\n" + (r.timedOut ? L"The command timed out.\n\n" : L"") + widenUtf8(r.out);
        msgBox(g.frame, msg.c_str(), kAppName, MB_OK | MB_ICONERROR);
        return false;
    }
    return true;
}

bool vcsReady(bool mustBeSaved) {
    if (g.d->vcs.kind == VcsKind::None || g.d->vcs.toolMissing || g.d->path.empty()) return false;
    if (mustBeSaved && g.d->doc.modified() && !cmdSave()) return false;
    return true;
}

// Git: stage the file. Perforce: check it out, into the changelist that is
// picked (a file checked out already moves to it).
void vcsPrepare() {
    const bool git = g.d->vcs.kind == VcsKind::Git;
    if (!vcsReady(git)) return;
    bool ok = false;
    if (git) {
        ok = runVcs(gitCmd() + L" add -- " + quoted(nameOf(g.d->path)));
    } else {
        DocState* t = g.d;
        const std::wstring path = t->path;
        const bool opened = t->vcs.opened;
        const std::wstring cl = pickChangelist(g.frame, dirOf(path), (opened ? L"Move " : L"Check out ") + fileNameOf(path) + (opened ? L" to:" : L" into:"));
        if (cl.empty() || g.d != t) return;
        ok = runVcs(p4Cmd(dirOf(g.d->path)) + (opened ? L" reopen -c " + cl : L" edit" + p4Into(cl)) + L" " + quoted(path));
    }
    if (ok) startVcsQuery(true);
}

// What the submit dialog shows and returns.
struct SubmitDlg {
    std::wstring title, message;
    std::vector<std::wstring> files;  // as shown
    std::vector<bool> checked;        // in / out, parallel to files
};

INT_PTR CALLBACK commitProc(HWND dlg, UINT msg, WPARAM wp, LPARAM lp) {
    if (INT_PTR br = dialogTheme(dlg, msg, wp, lp)) return br;
    switch (msg) {
    case WM_INITDIALOG: {
        SetWindowLongPtrW(dlg, DWLP_USER, lp);
        SubmitDlg* d = (SubmitDlg*)lp;
        SetWindowTextW(dlg, d->title.c_str());
        HWND lv = GetDlgItem(dlg, IDC_FILES);
        ListView_SetExtendedListViewStyle(lv, LVS_EX_CHECKBOXES);
        for (size_t i = 0; i < d->files.size(); i++) {
            LVITEMW it = {};
            it.mask = LVIF_TEXT;
            it.iItem = (int)i;
            it.pszText = (LPWSTR)d->files[i].c_str();
            ListView_InsertItem(lv, &it);
            ListView_SetCheckState(lv, (int)i, d->checked[i] ? TRUE : FALSE);
        }
        SetDlgItemTextW(dlg, IDC_MSG, d->message.c_str());
        if (d->title.rfind(L"Commit", 0) == 0) SetDlgItemTextW(dlg, IDOK, L"&Commit");
        SetFocus(GetDlgItem(dlg, IDC_MSG));
        SendDlgItemMessageW(dlg, IDC_MSG, EM_SETSEL, 0, -1);
        return FALSE;
    }
    case WM_COMMAND:
        if (LOWORD(wp) == IDOK) {
            SubmitDlg* d = (SubmitDlg*)GetWindowLongPtrW(dlg, DWLP_USER);
            HWND lv = GetDlgItem(dlg, IDC_FILES);
            bool any = false;
            for (size_t i = 0; i < d->files.size(); i++) {
                d->checked[i] = ListView_GetCheckState(lv, (int)i) != 0;
                any = any || d->checked[i];
            }
            if (!any) {
                msgBox(dlg, L"Tick at least one file to submit.", kAppName, MB_OK | MB_ICONINFORMATION);
                return TRUE;
            }
            int len = GetWindowTextLengthW(GetDlgItem(dlg, IDC_MSG));
            std::wstring m((size_t)len + 1, L'\0');
            GetDlgItemTextW(dlg, IDC_MSG, &m[0], len + 1);
            m.resize((size_t)len);
            if (m.find_first_not_of(L" \t\r\n") == std::wstring::npos) {
                msgBox(dlg, L"Please enter a description.", kAppName, MB_OK | MB_ICONINFORMATION);
                return TRUE;
            }
            d->message = m;
            EndDialog(dlg, 1);
            return TRUE;
        }
        if (LOWORD(wp) == IDCANCEL) {
            EndDialog(dlg, 0);
            return TRUE;
        }
        break;
    }
    return FALSE;
}

// Runs a command quietly and returns its output, or "" on failure.
std::string vcsOutput(const std::wstring& cmd) {
    RunResult r = runAwait(cmd, dirOf(g.d->path), 20000, false, 1u << 20);
    return r.started && !r.timedOut && r.exitCode == 0 ? r.out : std::string();
}

std::wstring crlfText(const std::string& s) {
    std::wstring w = widenUtf8(s), out;
    for (wchar_t c : w) {
        if (c == L'\r') continue;
        if (c == L'\n') out += L'\r';
        out += c;
    }
    while (!out.empty() && (out.back() == L'\n' || out.back() == L'\r')) out.pop_back();
    return out;
}

std::string toUtf8(const std::wstring& w) {
    int k = WideCharToMultiByte(CP_UTF8, 0, w.c_str(), (int)w.size(), nullptr, 0, nullptr, nullptr);
    std::string s((size_t)std::max(k, 0), '\0');
    if (k > 0) WideCharToMultiByte(CP_UTF8, 0, w.c_str(), (int)w.size(), &s[0], k, nullptr, nullptr);
    return s;
}

// The Description block of a `p4 change -o` spec, as plain text.
std::string specDescription(const std::string& spec) {
    std::string out;
    size_t p = spec.find("\nDescription:");
    if (p == std::string::npos) return out;
    p = spec.find('\n', p + 1);
    while (p != std::string::npos && p + 1 < spec.size() && spec[p + 1] == '\t') {
        size_t e = spec.find('\n', p + 1);
        std::string line = spec.substr(p + 2, (e == std::string::npos ? spec.size() : e) - p - 2);
        if (!line.empty() && line.back() == '\r') line.pop_back();
        out += line + "\n";
        p = e;
    }
    while (!out.empty() && out.back() == '\n') out.pop_back();
    return out;
}

// The same spec with its Description replaced.
std::string specWithDescription(const std::string& spec, const std::wstring& desc) {
    std::string body = "Description:\n";
    std::string d = toUtf8(desc);
    size_t i = 0;
    while (i <= d.size()) {
        size_t e = d.find('\n', i);
        std::string line = d.substr(i, (e == std::string::npos ? d.size() : e) - i);
        if (!line.empty() && line.back() == '\r') line.pop_back();
        body += "\t" + line + "\n";
        if (e == std::string::npos) break;
        i = e + 1;
    }
    size_t p = spec.find("\nDescription:");
    if (p == std::string::npos) return spec;
    size_t q = spec.find('\n', p + 1);
    while (q != std::string::npos && q + 1 < spec.size() && spec[q + 1] == '\t') q = spec.find('\n', q + 1);
    return spec.substr(0, p + 1) + body + (q == std::string::npos ? "" : spec.substr(q + 1));
}

// The file lines ("\t//depot/a.txt\t# edit") of a change spec's Files block.
std::vector<std::string> specFiles(const std::string& spec) {
    std::vector<std::string> v;
    size_t p = spec.find("\nFiles:");
    if (p == std::string::npos) return v;
    p = spec.find('\n', p + 1);
    while (p != std::string::npos && p + 1 < spec.size() && spec[p + 1] == '\t') {
        size_t e = spec.find('\n', p + 1);
        std::string line = spec.substr(p + 1, (e == std::string::npos ? spec.size() : e) - p - 1);
        if (!line.empty() && line.back() == '\r') line.pop_back();
        v.push_back(line);
        p = e;
    }
    return v;
}

// The same spec with only the given file lines.
std::string specWithFiles(const std::string& spec, const std::vector<std::string>& keep) {
    size_t p = spec.find("\nFiles:");
    if (p == std::string::npos) return spec;
    size_t q = spec.find('\n', p + 1);
    while (q != std::string::npos && q + 1 < spec.size() && spec[q + 1] == '\t') q = spec.find('\n', q + 1);
    std::string body = "Files:\n";
    for (const std::string& f : keep) body += f + "\n";
    return spec.substr(0, p + 1) + body + (q == std::string::npos ? "" : spec.substr(q + 1));
}

// "\t//depot/a.txt\t# edit" -> "//depot/a.txt"
std::string specFilePath(const std::string& line) {
    size_t a = line.find_first_not_of('\t');
    size_t b = line.find('\t', a == std::string::npos ? 0 : a);
    return a == std::string::npos ? "" : line.substr(a, (b == std::string::npos ? line.size() : b) - a);
}

// Git: top folder of the repository holding the open file.
std::wstring gitTop() {
    std::string o = vcsOutput(gitCmd() + L" rev-parse --show-toplevel");
    while (!o.empty() && (o.back() == '\n' || o.back() == '\r')) o.pop_back();
    std::wstring w = widenUtf8(o);
    for (wchar_t& c : w)
        if (c == L'/') c = L'\\';
    return w;
}

// Git: changed tracked files as "XY path" lines and their paths.
void gitChanges(std::vector<std::wstring>& shown, std::vector<std::wstring>& paths, bool untracked) {
    std::string st = vcsOutput(gitCmd() + L" status --porcelain" + (untracked ? L"" : L" --untracked-files=no"));
    size_t pos = 0;
    while (pos < st.size()) {
        size_t e = st.find('\n', pos);
        if (e == std::string::npos) e = st.size();
        std::string line = st.substr(pos, e - pos);
        pos = e + 1;
        if (!line.empty() && line.back() == '\r') line.pop_back();
        if (line.size() < 4) continue;
        std::string path = line.substr(3);
        size_t arrow = path.find(" -> ");
        if (arrow != std::string::npos) path = path.substr(arrow + 4);
        if (path.size() >= 2 && path.front() == '"' && path.back() == '"') path = path.substr(1, path.size() - 2);
        shown.push_back(widenUtf8(line));
        paths.push_back(widenUtf8(path));
    }
}

// Perforce: submit the changelist this file is open in (every file in it).
// Git: commit every changed tracked file in the repository.
// After a submit, commit or revert: every open tab asks again (the other
// files of the changelist are no longer checked out, revisions moved on).
void refreshAllTabsVcs() {
    DocState* keep = g.d;
    for (auto& t : g.tabs) {
        if (t->path.empty()) continue;
        g.d = t.get();
        g.d->baseSpec.clear();  // "diff against #3" made sense before the submit, not after
        g.d->baseLabel.clear();
        g.d->p4Asked = false;
        startVcsQuery(true);
    }
    g.d = keep;
    refresh(false);
    invalidateTabs();
}

// `p4Change` is the Perforce changelist to submit ("" or "default" for the
// default one); Git commits the changed files. True when something went in.
bool vcsSubmit(HWND owner, const std::wstring& p4Change) {
    const bool git = g.d->vcs.kind == VcsKind::Git;
    if (!vcsReady(true)) return false;
    SubmitDlg d;
    if (git) {
        d.title = L"Commit Changes";
        std::vector<std::wstring> paths;
        gitChanges(d.files, paths, false);
        if (d.files.empty()) {
            msgBox(owner, L"There are no changes to commit.", kAppName, MB_OK | MB_ICONINFORMATION);
            return false;
        }
        d.checked.assign(d.files.size(), true);
        if (DialogBoxParamW(g.inst, MAKEINTRESOURCEW(IDD_COMMIT), owner, commitProc, (LPARAM)&d) != 1) return false;
        // The message goes through a temp file so quotes and newlines survive.
        wchar_t dir[MAX_PATH], file[MAX_PATH];
        if (!GetTempPathW(MAX_PATH, dir) || !GetTempFileNameW(dir, L"jn", 0, file)) return false;
        std::string bytes = toUtf8(d.message);
        HANDLE h = CreateFileW(file, GENERIC_WRITE, 0, nullptr, CREATE_ALWAYS, FILE_ATTRIBUTE_NORMAL, nullptr);
        if (h == INVALID_HANDLE_VALUE) return false;
        DWORD put = 0;
        WriteFile(h, bytes.data(), (DWORD)bytes.size(), &put, nullptr);
        CloseHandle(h);
        std::wstring cmd = gitCmd() + L" commit -F " + quoted(file) + L" --";
        for (size_t i = 0; i < paths.size(); i++)
            if (d.checked[i]) cmd += L" " + quoted(paths[i]);
        std::wstring top = gitTop();
        RunResult r = runAwait(cmd, top.empty() ? dirOf(g.d->path) : top, 30000, true, 1u << 20);
        DeleteFileW(file);
        if (!r.started || r.timedOut || r.exitCode != 0) {
            msgBox(owner, (L"Commit failed.\n\n" + widenUtf8(r.out)).c_str(), kAppName, MB_OK | MB_ICONERROR);
            return false;
        }
        g.d->choices.clear();
        refreshAllTabsVcs();
        return true;
    }

    const std::wstring change = p4Change.empty() ? L"default" : p4Change;
    const bool numbered = change != L"default";
    std::string spec = vcsOutput(p4Cmd(dirOf(g.d->path)) + L" change -o" + (numbered ? L" " + change : L""));
    if (spec.empty()) {
        runVcs(p4Cmd(dirOf(g.d->path)) + L" change -o " + change);  // shows the error
        return false;
    }
    std::vector<std::string> lines = specFiles(spec);
    if (lines.empty()) {
        msgBox(owner, L"This changelist has no files.", kAppName, MB_OK | MB_ICONINFORMATION);
        return false;
    }
    d.title = numbered ? L"Submit Changelist " + change : L"Submit Default Changelist";
    for (const std::string& l : lines) {
        std::string path = specFilePath(l);
        size_t hash = l.find("# ");
        std::string action = hash == std::string::npos ? "" : l.substr(hash + 2);
        d.files.push_back(widenUtf8(path) + (action.empty() ? L"" : L"   (" + widenUtf8(action) + L")"));
    }
    d.checked.assign(lines.size(), true);
    if (numbered) {
        std::string desc = specDescription(spec);
        if (desc != "<enter description here>") d.message = crlfText(desc);
    }
    if (DialogBoxParamW(g.inst, MAKEINTRESOURCEW(IDD_COMMIT), owner, commitProc, (LPARAM)&d) != 1) return false;

    std::vector<std::string> keep, leave;
    for (size_t i = 0; i < lines.size(); i++) (d.checked[i] ? keep : leave).push_back(lines[i]);
    HCURSOR old = GetCursor();
    // Files left out of a numbered changelist go back to the default one, so
    // they stay checked out but are not submitted.
    if (numbered && !leave.empty()) {
        std::wstring cmd = p4Cmd(dirOf(g.d->path)) + L" reopen -c default";
        for (const std::string& l : leave) cmd += L" " + quoted(widenUtf8(specFilePath(l)));
        if (!runVcs(cmd)) {
            SetCursor(old);
            return false;
        }
        spec = vcsOutput(p4Cmd(dirOf(g.d->path)) + L" change -o " + change);
    }
    // Write the description (and, for the default changelist, the chosen
    // files) through `p4 change -i`; quotes and newlines survive that way.
    std::string newSpec = specWithDescription(numbered ? spec : specWithFiles(spec, keep), d.message);
    RunResult r = runAwait(p4Cmd(dirOf(g.d->path)) + L" change -i", dirOf(g.d->path), 30000, true, 1u << 20, newSpec);
    SetCursor(old);
    if (!r.started || r.timedOut || r.exitCode != 0) {
        msgBox(owner, (L"Could not save the changelist.\n\n" + widenUtf8(r.out)).c_str(), kAppName,
               MB_OK | MB_ICONERROR);
        return false;
    }
    std::wstring num = change;
    if (!numbered) {  // "Change 1234 created with 2 open file(s)."
        num.clear();
        size_t p = r.out.find("Change ");
        for (size_t i = p == std::string::npos ? r.out.size() : p + 7; i < r.out.size() && isdigit((unsigned char)r.out[i]); i++)
            num += (wchar_t)r.out[i];
        if (num.empty()) {
            msgBox(owner, (L"Unexpected answer from p4 change:\n\n" + widenUtf8(r.out)).c_str(), kAppName,
                   MB_OK | MB_ICONERROR);
            return false;
        }
    }
    // Was the file in front part of it? (Asked before the submit changes the answer.)
    const bool mine = g.d->vcs.opened && (g.d->vcs.change.empty() ? std::wstring(L"default") : g.d->vcs.change) == change;
    if (!runVcs(p4Cmd(dirOf(g.d->path)) + L" submit -c " + num)) return false;
    if (mine) {
        g.d->choices.clear();
        // Submitting makes the file read-only again and may rewrite keywords.
        openPath(g.d->path, true);
    }
    refreshAllTabsVcs();  // the other files of the changelist, too
    return true;
}

void vcsCommit() { vcsSubmit(g.frame, g.d->vcs.change); }

// ---- File History: every revision, diff against any, get any

std::vector<Revision> g_history;
std::wstring g_hiNote;  // why the History panel shows nothing (the file in front has no history ...)

std::wstring formatTime(long long t) {
    if (t <= 0) return L"";
    ULARGE_INTEGER u;
    u.QuadPart = (ULONGLONG)t * 10000000ULL + 116444736000000000ULL;
    FILETIME ft = {u.LowPart, u.HighPart};
    SYSTEMTIME utc, local;
    FileTimeToSystemTime(&ft, &utc);
    SystemTimeToTzSpecificLocalTime(nullptr, &utc, &local);
    wchar_t b[32];
    swprintf(b, 32, L"%04u-%02u-%02u %02u:%02u", local.wYear, local.wMonth, local.wDay, local.wHour, local.wMinute);
    return b;
}

std::wstring firstLine(const std::wstring& s) {
    size_t n = s.find_first_of(L"\r\n");
    return n == std::wstring::npos ? s : s.substr(0, n);
}

void diffAgainstRevision(const Revision& r) {
    const bool p4 = g.d->vcs.kind == VcsKind::Perforce;
    g.d->baseSpec = r.spec;
    g.d->baseLabel = p4 ? L"Depot  #" + r.rev + L"  (change " + r.change + L", " + r.user + L", " + formatTime(r.time) + L")"
                        : L"Commit  " + r.rev + L"  " + firstLine(r.desc) + L"  (" + r.user + L", " + formatTime(r.time) + L")";
    startVcsQuery(true);
    if (!g.diffOn) toggleDiff();
    invalidateTabs();
}

void diffAgainstLatest() {
    g.d->baseSpec.clear();
    g.d->baseLabel.clear();
    startVcsQuery(true);
    if (!g.diffOn) toggleDiff();
    invalidateTabs();
}

// Puts revision `r` of the file on disk and reopens it.
// Perforce: p4 sync file#N (your workspace then has #N). Git: the file's
// content at that commit is written over the working file.
bool getRevision(HWND owner, const Revision& r) {
    const bool p4 = g.d->vcs.kind == VcsKind::Perforce;
    const std::wstring name = fileNameOf(g.d->path);
    std::wstring what = p4 ? L"#" + r.rev + L" (change " + r.change + L")" : L"commit " + r.rev;
    std::wstring msg = L"Replace " + name + L" with " + what + L"?";
    const bool localChanges = g.d->doc.modified() || (p4 ? g.d->vcs.opened : !g.d->hunks.empty() && g.d->baseSpec.empty());
    if (p4 && g.d->vcs.opened)
        msg += L"\n\nThe file is checked out: it is reverted first, so your changes to it are lost.";
    else if (localChanges)
        msg += L"\n\nYour changes to it are lost.";
    if (msgBox(owner, msg.c_str(), L"Get Revision", MB_OKCANCEL | (localChanges ? MB_ICONWARNING : MB_ICONQUESTION)) != IDOK)
        return false;
    HCURSOR old = GetCursor();
    bool ok = true;
    if (p4) {
        if (g.d->vcs.opened) ok = runVcs(p4Cmd(dirOf(g.d->path)) + L" revert " + quoted(g.d->path));
        if (ok) ok = runVcs(p4Cmd(dirOf(g.d->path)) + L" sync " + quoted(g.d->path + L"#" + r.rev));
    } else {
        std::vector<u8> bytes;
        std::wstring err;
        const std::wstring path = g.d->path;
        ok = awaitWork(L"Waiting for Git", [&]() { return fetchRevision(path, VcsKind::Git, r.spec, 1u << 30, bytes, err); });
        if (ok) {
            HANDLE h = CreateFileW((g.d->path + L".jn-tmp").c_str(), GENERIC_WRITE, 0, nullptr, CREATE_ALWAYS, FILE_ATTRIBUTE_NORMAL, nullptr);
            DWORD put = 0;
            ok = h != INVALID_HANDLE_VALUE && WriteFile(h, bytes.data(), (DWORD)bytes.size(), &put, nullptr) && put == bytes.size();
            if (h != INVALID_HANDLE_VALUE) CloseHandle(h);
            DWORD e2 = 0;
            ok = ok && replaceFile(g.d->path + L".jn-tmp", g.d->path, e2);
            if (!ok) DeleteFileW((g.d->path + L".jn-tmp").c_str());
        }
        if (!ok) msgBox(owner, (L"Could not get " + what + L".\n\n" + err).c_str(), kAppName, MB_OK | MB_ICONERROR);
    }
    SetCursor(old);
    if (!ok) return false;
    g.d->choices.clear();
    g.d->baseSpec.clear();
    g.d->baseLabel.clear();
    openPath(g.d->path, true);
    return true;
}

// ---- a one-line question

struct InputDlg {
    const wchar_t* title;
    const wchar_t* label;
    std::wstring value;
};

INT_PTR CALLBACK inputProc(HWND dlg, UINT msg, WPARAM wp, LPARAM lp) {
    if (INT_PTR br = dialogTheme(dlg, msg, wp, lp)) return br;
    switch (msg) {
    case WM_INITDIALOG: {
        SetWindowLongPtrW(dlg, DWLP_USER, lp);
        InputDlg* d = (InputDlg*)lp;
        SetWindowTextW(dlg, d->title);
        SetDlgItemTextW(dlg, IDC_INPUT_LABEL, d->label);
        SetDlgItemTextW(dlg, IDC_INPUT_TEXT, d->value.c_str());
        SendDlgItemMessageW(dlg, IDC_INPUT_TEXT, EM_SETSEL, 0, -1);
        return TRUE;
    }
    case WM_COMMAND:
        if (LOWORD(wp) == IDOK) {
            InputDlg* d = (InputDlg*)GetWindowLongPtrW(dlg, DWLP_USER);
            const int len = GetWindowTextLengthW(GetDlgItem(dlg, IDC_INPUT_TEXT));
            std::wstring v((size_t)len + 1, L'\0');
            GetDlgItemTextW(dlg, IDC_INPUT_TEXT, &v[0], len + 1);
            v.resize((size_t)len);
            d->value = v;
            EndDialog(dlg, 1);
            return TRUE;
        }
        if (LOWORD(wp) == IDCANCEL) {
            EndDialog(dlg, 0);
            return TRUE;
        }
        break;
    }
    return FALSE;
}

// Asks for one line of text; `value` is what the box starts with and what
// comes back (trimmed). False when cancelled.
bool inputBox(HWND owner, const wchar_t* title, const wchar_t* label, std::wstring& value) {
    InputDlg d = {title, label, value};
    if (DialogBoxParamW(g.inst, MAKEINTRESOURCEW(IDD_INPUT), owner, inputProc, (LPARAM)&d) != 1) return false;
    const size_t a = d.value.find_first_not_of(L" \t"), b = d.value.find_last_not_of(L" \t");
    value = a == std::wstring::npos ? std::wstring() : d.value.substr(a, b - a + 1);
    return true;
}

// ---- Changelists: what is checked out and where; move, open, revert, submit
//
// Perforce: the workspace's pending changelists and the files open in each.
// Git: the changed files, and the untracked ones, as two lists.

struct ClFile {
    std::wstring name;    // Perforce: depot path. Git: path inside the repository
    std::wstring action;  // edit, add, delete ... / Git's two status letters
    std::wstring local;   // on disk. Git: always known. Perforce: asked for when needed
};

struct ClList {
    std::wstring id;  // Perforce: "default" or the number. Git: "changes" / "untracked"
    std::wstring title;
    std::vector<ClFile> files;
};

// One line of the tree: a changelist, or one of its files.
struct ClRow {
    int list;  // index into ClState::lists
    int file;  // index into that list's files; -1 for the changelist's own line
};

struct ClState {
    bool git = false;
    std::wstring where;   // the workspace or the repository, shown in the status strip
    std::wstring top;     // Git: the repository's folder
    std::wstring cwd;     // where git / p4 are run: the folder of the file the window was opened from
    std::wstring note;    // why there is nothing to show (the file in front is not under source control ...)
    std::vector<ClList> lists;
    std::vector<ClRow> rows;              // the tree as shown, top to bottom
    std::vector<std::wstring> opened;  // ids of the changelists that are open (all are folded at first)
    // A drag in progress: what is being dragged, as (list, file), and the changelist under the mouse.
    bool dragging = false;
    std::vector<std::pair<int, int>> dragged;
    int dropList = -1;
    // The columns of the table (clColumns): where the name, the folder, the
    // changelist (only while searching: the list is flat then) and the action start.
    bool flat = false;
    int xChange = 0, xName = 0, xFolder = 0, xList = 0, xAct = 0, right = 0;
};

ClState g_cl;
bool g_clFilling = false;  // the lists are being filled: their notifications are not the user's

// `p4 -ztag` output as records of key and value. A record ends where a key
// comes round again; a line without "... " continues the value before it
// (descriptions run over several lines).
using ZRec = std::vector<std::pair<std::string, std::string>>;

std::string zget(const ZRec& r, const char* key) {
    for (const auto& kv : r)
        if (kv.first == key) return kv.second;
    return std::string();
}

std::vector<ZRec> ztagRecords(const std::string& out) {
    std::vector<ZRec> v;
    ZRec cur;
    size_t pos = 0;
    while (pos < out.size()) {
        size_t eol = out.find('\n', pos);
        if (eol == std::string::npos) eol = out.size();
        std::string line = out.substr(pos, eol - pos);
        pos = eol + 1;
        if (!line.empty() && line.back() == '\r') line.pop_back();
        if (line.compare(0, 4, "... ") == 0) {
            const size_t sp = line.find(' ', 4);
            const std::string key = sp == std::string::npos ? line.substr(4) : line.substr(4, sp - 4);
            const std::string val = sp == std::string::npos ? std::string() : line.substr(sp + 1);
            bool seen = false;
            for (const auto& kv : cur) seen = seen || kv.first == key;
            if (seen) {
                v.push_back(cur);
                cur.clear();
            }
            cur.push_back({key, val});
        } else if (!cur.empty()) {
            cur.back().second += "\n" + line;
        }
    }
    if (!cur.empty()) v.push_back(cur);
    return v;
}

// Runs a git / p4 command for the window, showing what went wrong.
bool clRun(HWND owner, const std::wstring& cmd, const std::wstring& cwd, const std::string& input = std::string(),
           std::string* out = nullptr) {
    RunResult r = runAwait(cmd, cwd.empty() ? g_cl.cwd : cwd, 60000, true, 1u << 20, input);
    if (!r.started || r.timedOut || r.exitCode != 0) {
        std::wstring msg = cmd + L"\n\n";
        if (!r.started) msg += L"The program could not be started. Make sure it is installed and on PATH.";
        else msg += (r.timedOut ? std::wstring(L"The command timed out.\n\n") : std::wstring()) + widenUtf8(r.out);
        msgBox(owner, msg.c_str(), kAppName, MB_OK | MB_ICONERROR);
        return false;
    }
    if (out) *out = r.out;
    return true;
}

// The same for a command that takes a list of files: a batch at a time,
// because a command line has a length limit.
bool clRunOn(HWND owner, const std::wstring& cmd, const std::vector<std::wstring>& names, const std::wstring& cwd) {
    for (size_t i = 0; i < names.size(); i += 40) {
        std::wstring c = cmd;
        for (size_t k = i; k < names.size() && k < i + 40; k++) c += L" " + quoted(names[k]);
        if (!clRun(owner, c, cwd)) return false;
    }
    return true;
}

// A change spec without its Files block (a new changelist starts empty).
std::string specWithoutFiles(const std::string& spec) {
    size_t p = spec.find("\nFiles:");
    if (p == std::string::npos) return spec;
    size_t q = spec.find('\n', p + 1);
    while (q != std::string::npos && q + 1 < spec.size() && spec[q + 1] == '\t') q = spec.find('\n', q + 1);
    return spec.substr(0, p + 1) + (q == std::string::npos ? std::string() : spec.substr(q + 1));
}

// Perforce: a new, empty pending changelist. Returns its number, "" on failure.
// (`cwd`: a folder of the workspace; empty for the one the Changelists panel shows.)
std::wstring clNewChangelist(HWND owner, const std::wstring& desc, const std::wstring& cwd = std::wstring()) {
    // (The connection is the one for that folder: with none given, the panel's.)
    const std::wstring dir = cwd.empty() ? g_cl.cwd : cwd;
    std::string spec;
    if (!clRun(owner, p4Cmd(dir) + L" change -o", dir, std::string(), &spec)) return L"";
    std::string out;
    if (!clRun(owner, p4Cmd(dir) + L" change -i", dir, specWithDescription(specWithoutFiles(spec), desc), &out)) return L"";
    std::wstring num;  // "Change 1234 created."
    const size_t p = out.find("Change ");
    for (size_t i = p == std::string::npos ? out.size() : p + 7; i < out.size() && isdigit((unsigned char)out[i]); i++)
        num += (wchar_t)out[i];
    if (num.empty()) msgBox(owner, (L"Unexpected answer from p4 change:\n\n" + widenUtf8(out)).c_str(), kAppName, MB_OK | MB_ICONERROR);
    return num;
}

// A git / p4 query for the Changelists panel: its output, or "" on failure.
std::string clOut(const std::wstring& cmd) {
    const RunResult r = runAwait(cmd, g_cl.git ? g_cl.top : g_cl.cwd, 30000, false, 8u << 20);
    return r.started && !r.timedOut && r.exitCode == 0 ? r.out : std::string();
}

// What the Changelists panel shows, as read from git / p4.
struct ClData {
    unsigned gen = 0;
    std::wstring where;
    std::vector<ClList> lists;
};

// Reads the lists from git / p4. Slow (it runs them), and touches nothing of
// ours: it is also called off the UI thread.
ClData clRead(bool git, const std::wstring& top, const std::wstring& cwd) {
    ClData d;
    const auto out = [&](const std::wstring& cmd) -> std::string {
        const RunResult r = runProcess(cmd, git ? top : cwd, 30000, false, 8u << 20);
        return r.started && !r.timedOut && r.exitCode == 0 ? r.out : std::string();
    };
    if (git) {
        d.where = top;
        ClList changes, untracked;
        changes.id = L"changes";
        changes.title = L"Changes";
        untracked.id = L"untracked";
        untracked.title = L"Untracked files";
        // "XY path" per changed file; a rename is "XY old -> new".
        const std::string st = out(gitCmd() + L" -c core.quotepath=off status --porcelain");
        size_t pos = 0;
        while (pos < st.size()) {
            size_t e = st.find('\n', pos);
            if (e == std::string::npos) e = st.size();
            std::string line = st.substr(pos, e - pos);
            pos = e + 1;
            if (!line.empty() && line.back() == '\r') line.pop_back();
            if (line.size() < 4) continue;
            std::string path = line.substr(3);
            const size_t arrow = path.find(" -> ");
            if (arrow != std::string::npos) path = path.substr(arrow + 4);
            if (path.size() >= 2 && path.front() == '"' && path.back() == '"') path = path.substr(1, path.size() - 2);
            ClFile f;
            f.name = widenUtf8(path);
            f.action = widenUtf8(line.substr(0, 2));
            std::wstring p = f.name;
            for (wchar_t& ch : p)
                if (ch == L'/') ch = L'\\';
            f.local = top + L"\\" + p;
            (f.action == L"??" ? untracked : changes).files.push_back(f);
        }
        d.lists.push_back(changes);
        d.lists.push_back(untracked);
    } else {
        const std::vector<std::string> cn = ztagAll(out(p4Cmd(cwd) + L" -ztag info"), "clientName");
        const std::wstring client = cn.empty() ? std::wstring() : widenUtf8(cn[0]);
        d.where = client.empty() ? std::wstring(L"Perforce") : L"Workspace  " + client;
        ClList def;
        def.id = L"default";
        def.title = L"Default changelist";
        d.lists.push_back(def);
        if (!client.empty() && client != L"*unknown*") {
            for (const ZRec& r : ztagRecords(out(p4Cmd(cwd) + L" -ztag changes -l -s pending -c " + quoted(client)))) {
                ClList l;
                l.id = widenUtf8(zget(r, "change"));
                if (l.id.empty()) continue;
                std::wstring desc = widenUtf8(zget(r, "desc"));
                const size_t a = desc.find_first_not_of(L" \t\r\n");
                desc = a == std::wstring::npos ? std::wstring() : desc.substr(a);
                l.title = l.id + L"   " + firstLine(desc);
                d.lists.push_back(l);
            }
        }
        for (const ZRec& r : ztagRecords(out(p4Cmd(cwd) + L" -ztag opened"))) {
            ClFile f;
            f.name = widenUtf8(zget(r, "depotFile"));
            f.action = widenUtf8(zget(r, "action"));
            if (f.name.empty()) continue;
            const std::wstring ch = widenUtf8(zget(r, "change"));
            size_t into = d.lists.size();
            for (size_t i = 0; i < d.lists.size(); i++)
                if (d.lists[i].id == ch) into = i;
            if (into == d.lists.size()) {  // a changelist the listing above did not have
                ClList l;
                l.id = ch;
                l.title = ch;
                d.lists.push_back(l);
            }
            d.lists[into].files.push_back(f);
        }
    }
    // Each list by file type first, then by the folder the file is in, then by name.
    for (ClList& l : d.lists)
        std::stable_sort(l.files.begin(), l.files.end(), [](const ClFile& a, const ClFile& b) {
            auto split = [](const std::wstring& p, std::wstring& ext, std::wstring& dir, std::wstring& leaf) {
                const size_t sl = p.find_last_of(L"\\/");
                dir = sl == std::wstring::npos ? L"" : p.substr(0, sl);
                leaf = sl == std::wstring::npos ? p : p.substr(sl + 1);
                const size_t dot = leaf.find_last_of(L'.');
                ext = dot == std::wstring::npos || dot == 0 ? L"" : leaf.substr(dot + 1);
            };
            std::wstring ea, da, la, eb, db, lb;
            split(a.name, ea, da, la);
            split(b.name, eb, db, lb);
            auto cmp = [](const std::wstring& x, const std::wstring& y) { return CompareStringOrdinal(x.c_str(), -1, y.c_str(), -1, TRUE); };
            int c = cmp(ea, eb);
            if (c == CSTR_EQUAL) c = cmp(da, db);
            if (c == CSTR_EQUAL) c = cmp(la, lb);
            return c == CSTR_LESS_THAN;
        });
    return d;
}

// Reads the lists afresh, waiting for them.
bool g_clWaiting = false;  // a reading the Changelists panel waits for (clLoad)

void clLoad() {
    ClState& c = g_cl;
    const bool git = c.git;
    const std::wstring top = c.top, cwd = c.cwd;
    g_clWaiting = true;
    spinKick();
    ClData d = awaitWork(git ? L"Waiting for Git" : L"Waiting for Perforce", [&]() { return clRead(git, top, cwd); });
    g_clWaiting = false;
    c.where = d.where;
    c.lists = std::move(d.lists);
}

// ---- Workspace Files: every file source control manages below a folder
//
// Perforce: what the workspace has (p4 have), with what the disk says about
// each file: missing, or writable although it is not checked out. Writable
// files that are not checked out are then compared with the depot, which
// finds the ones changed outside any changelist. Git: the tracked files, the
// changed ones and the untracked ones.
//
// A workspace can hold hundreds of thousands of files, so the list is read on
// a background thread, kept compact (UTF-8 paths below the root) and shown in
// a list that only asks for the rows on screen.

const unsigned char kWsOpened = 1,     // checked out (in a changelist)
                    kWsWritable = 2,   // on disk without the read-only flag
                    kWsMissing = 4,    // not on disk
                    kWsModified = 8,   // differs from the depot / from HEAD
                    kWsUntracked = 16, // Git: not tracked
                    kWsUnchecked = 32; // writable and not checked out, but not compared with the depot

struct WsFile {
    std::string rel;  // path below the root: UTF-8, backslashes
    unsigned char flags = 0;
    int extra = -1;   // checked-out files: index into the extras
};

struct WsExtra {
    std::wstring action, change;
};

// What the background load hands to the window.
struct WsData {
    unsigned gen = 0;
    bool git = false;
    std::wstring root;  // the folder listed, without a slash at the end
    std::vector<WsFile> files;
    std::vector<WsExtra> extras;
    std::wstring note;  // why the list is empty or incomplete
};

// The result of comparing with the depot, which arrives later.
struct WsMarks {
    unsigned gen = 0;
    std::vector<int> modified, unchecked;  // indices into the files
};

const UINT WM_APP_WSDATA = WM_APP + 60, WM_APP_WSMARKS = WM_APP + 61;
std::atomic<unsigned> g_wsGen{0};  // which load is current; older ones are dropped when they arrive

std::string wsLower(std::string s) {
    for (char& ch : s)
        if (ch >= 'A' && ch <= 'Z') ch = (char)(ch + 32);
    return s;
}

// Fuzzy match, as in an editor's "go to file". The characters of `q` (lower
// case) must all appear in `s` from `from` on, in that order, but not
// necessarily next to each other. Returns how good the match is (higher is
// better, never below zero) or -1 when there is none: runs of matching characters and matches
// at the start of a word (after a slash, _ - . or a space, or a capital after
// a small letter) count for more; a late start and a long text count against.
template <class Str>
int fuzzyScore(const Str& s, size_t from, const Str& q) {
    const size_t n = s.size(), m = q.size();
    if (m == 0) return 0;
    if (from > n || n - from < m) return -1;
    int score = 0, run = 0;
    size_t qi = 0, first = n;
    for (size_t i = from; i < n && qi < m; i++) {
        const unsigned c = (unsigned)s[i];
        const unsigned low = c >= 'A' && c <= 'Z' ? c + 32 : c;
        if (low != (unsigned)q[qi]) {
            run = 0;
            continue;
        }
        const unsigned prev = i > from ? (unsigned)s[i - 1] : (unsigned)'\\';
        const bool wordStart = prev == '\\' || prev == '/' || prev == '_' || prev == '-' || prev == '.' || prev == ' ' ||
                               (c >= 'A' && c <= 'Z' && prev >= 'a' && prev <= 'z');
        score += 1 + (wordStart ? 8 : 0) + (run > 0 ? 4 + 2 * std::min(run, 4) : 0);
        run++;
        if (first == n) first = i;
        qi++;
    }
    if (qi < m) return -1;
    return 100 + score - (int)std::min<size_t>(first - from, 20) - (int)std::min<size_t>((n - from) / 4, 30);
}

// Where `q` (lower case) occurs in `s` from `from` on as one run, ignoring the
// case of ASCII letters; npos when it does not.
template <class Str>
size_t findNoCase(const Str& s, size_t from, const Str& q) {
    const size_t n = s.size(), m = q.size();
    if (m == 0) return from <= n ? from : Str::npos;
    for (size_t i = from; i + m <= n; i++) {
        size_t k = 0;
        while (k < m) {
            const unsigned c = (unsigned)s[i + k];
            if ((c >= 'A' && c <= 'Z' ? c + 32 : c) != (unsigned)q[k]) break;
            k++;
        }
        if (k == m) return i;
    }
    return Str::npos;
}

// One search word against a path. Best: the word as it stands in the file
// name; then its letters in order in the file name; then anywhere in the
// path. A word with a slash in it is matched against the whole path.
int fuzzyPathScore(const std::string& rel, const std::string& word) {
    const size_t slash = rel.find_last_of('\\');
    const size_t name = slash == std::string::npos ? 0 : slash + 1;
    if (word.find('\\') == std::string::npos) {
        const size_t at = findNoCase(rel, name, word);
        if (at != std::string::npos) return 3000 + (at == name ? 300 : 0) - (int)std::min<size_t>(rel.size() - name, 200);
        const int s = fuzzyScore(rel, name, word);
        if (s >= 0) return 2000 + s;
    }
    const size_t at = findNoCase(rel, 0, word);
    if (at != std::string::npos) return 1000 - (int)std::min<size_t>(rel.size(), 300);
    return fuzzyScore(rel, 0, word);
}

// "sub\file.txt" for a path below `rootLower` (lower case, UTF-8, ending in a backslash); the whole path otherwise.
std::string wsBelow(const std::string& local, const std::string& rootLower) {
    if (local.size() > rootLower.size() && wsLower(local.substr(0, rootLower.size())) == rootLower) return local.substr(rootLower.size());
    return local;
}

// Perforce, on the worker thread. `candidates` gets the files to compare with
// the depot afterwards: (index, path on disk).
void wsLoadP4(WsData& d, std::vector<std::pair<int, std::wstring>>& candidates, const std::wstring& p4, const std::wstring& cwd) {
    if (d.root.empty()) {  // no folder given: the workspace's root
        const RunResult info = runProcess(p4 + L" -ztag info", cwd, 30000, false, 1u << 20);
        if (!info.started) {
            d.note = L"p4 could not be started.";
            return;
        }
        const std::vector<std::string> cr = ztagAll(info.out, "clientRoot");
        if (!cr.empty()) d.root = widenUtf8(cr[0]);
        while (d.root.size() > 3 && (d.root.back() == L'\\' || d.root.back() == L'/')) d.root.pop_back();
        if (d.root.empty() || d.root == L"null") {
            d.root.clear();
            d.note = L"The workspace has no single root folder. Type a folder above and press Load.";
            return;
        }
    }
    const std::wstring spec = L" \"" + d.root + L"\\...\"";
    const std::string rootLower = wsLower(toUtf8(d.root)) + "\\";

    // What is checked out (not many), with where each file is on disk.
    std::unordered_map<std::string, int> opened;  // path on disk, lower case -> index into the extras
    std::vector<std::string> openedPath;          // the same paths as p4 gave them, by that index
    {
        const RunResult r = runProcess(p4 + L" -ztag opened" + spec, cwd, 120000, false, 64u << 20);
        std::vector<std::wstring> depot;
        for (const ZRec& rec : ztagRecords(r.out)) {
            const std::string df = zget(rec, "depotFile");
            if (df.empty()) continue;
            WsExtra e;
            e.action = widenUtf8(zget(rec, "action"));
            e.change = widenUtf8(zget(rec, "change"));
            d.extras.push_back(e);
            depot.push_back(widenUtf8(df));
        }
        openedPath.assign(depot.size(), std::string());
        for (size_t i = 0; i < depot.size(); i += 40) {
            std::wstring cmd = p4 + L" -ztag where";
            size_t n = 0;
            for (size_t k = i; k < depot.size() && k < i + 40; k++, n++) cmd += L" \"" + depot[k] + L"\"";
            const std::vector<std::string> paths = ztagAll(runProcess(cmd, cwd, 60000, false, 4u << 20).out, "path");
            if (paths.size() != n) continue;  // a file the workspace does not map
            for (size_t k = 0; k < n; k++) {
                opened[wsLower(paths[k])] = (int)(i + k);
                openedPath[i + k] = paths[k];
            }
        }
    }

    // Everything the workspace has: "//depot/a.txt#3 - C:\ws\a.txt", a line per file.
    const RunResult have = runProcess(p4 + L" have" + spec, cwd, 900000, false, (size_t)768 << 20);
    if (!have.started) {
        d.note = L"p4 could not be started.";
        return;
    }
    if (have.timedOut) d.note = L"p4 took too long: the list is not complete. Try a folder further down.";
    else if (have.truncated) d.note = L"Too many files: the list is not complete. Try a folder further down.";
    std::vector<char> seen(d.extras.size(), 0);
    const std::string& o = have.out;
    size_t pos = 0;
    while (pos < o.size()) {
        size_t eol = o.find('\n', pos);
        if (eol == std::string::npos) eol = o.size();
        size_t end = eol;
        if (end > pos && o[end - 1] == '\r') end--;
        const size_t hash = o.find('#', pos);
        const size_t sep = hash == std::string::npos || hash >= end ? std::string::npos : o.find(" - ", hash);
        if (sep != std::string::npos && sep + 3 < end) {
            const std::string local = o.substr(sep + 3, end - sep - 3);
            const std::wstring wide = widenUtf8(local);
            WsFile f;
            f.rel = wsBelow(local, rootLower);
            const DWORD at = GetFileAttributesW(wide.c_str());
            if (at == INVALID_FILE_ATTRIBUTES) f.flags |= kWsMissing;
            else if (!(at & FILE_ATTRIBUTE_READONLY)) f.flags |= kWsWritable;
            const auto it = opened.find(wsLower(local));
            if (it != opened.end()) {
                f.flags |= kWsOpened;
                f.extra = it->second;
                seen[(size_t)it->second] = 1;
            } else if (f.flags & kWsWritable) {
                candidates.push_back({(int)d.files.size(), wide});
            }
            d.files.push_back(std::move(f));
        }
        pos = eol + 1;
    }
    // Files opened for add are not in that list yet.
    for (size_t i = 0; i < openedPath.size(); i++) {
        if (seen[i] || openedPath[i].empty()) continue;
        WsFile f;
        f.rel = wsBelow(openedPath[i], rootLower);
        f.flags = kWsOpened;
        const DWORD at = GetFileAttributesW(widenUtf8(openedPath[i]).c_str());
        if (at == INVALID_FILE_ATTRIBUTES) f.flags |= kWsMissing;
        else if (!(at & FILE_ATTRIBUTE_READONLY)) f.flags |= kWsWritable;
        f.extra = (int)i;
        d.files.push_back(std::move(f));
    }
    if (d.files.empty() && d.note.empty()) d.note = L"The workspace has no files below this folder.";
}

// Perforce, on the worker thread: which of the writable files that are not
// checked out really differ from the depot (p4 diff -se).
void wsCompare(const std::vector<std::pair<int, std::wstring>>& candidates, WsMarks& m, const std::wstring& p4, const std::wstring& cwd,
               unsigned gen) {
    const size_t limit = 3000;  // more than this is not compared: it would take minutes
    const size_t n = std::min(candidates.size(), limit);
    for (size_t i = n; i < candidates.size(); i++) m.unchecked.push_back(candidates[i].first);
    std::unordered_map<std::string, int> byPath;
    auto key = [](std::string s) {
        for (char& ch : s)
            if (ch == '/') ch = '\\';
        return wsLower(s);
    };
    for (size_t i = 0; i < n; i++) byPath[key(toUtf8(candidates[i].second))] = candidates[i].first;
    bool answered = false, matched = false;
    for (size_t i = 0; i < n;) {
        if (g_wsGen.load() != gen) return;  // the window has moved on
        std::wstring cmd = p4 + L" -ztag diff -se";
        size_t k = i;
        while (k < n && (k == i || cmd.size() + candidates[k].second.size() < 7000)) {
            cmd += L" \"" + candidates[k].second + L"\"";
            k++;
        }
        const RunResult r = runProcess(cmd, cwd, 300000, false, 16u << 20);
        std::vector<std::string> names = ztagAll(r.out, "clientFile");
        if (names.empty()) {  // not tagged: one path per line
            size_t pos = 0;
            while (pos < r.out.size()) {
                size_t eol = r.out.find('\n', pos);
                if (eol == std::string::npos) eol = r.out.size();
                std::string line = r.out.substr(pos, eol - pos);
                pos = eol + 1;
                if (!line.empty() && line.back() == '\r') line.pop_back();
                if (!line.empty()) names.push_back(line);
            }
        }
        for (const std::string& name : names) {
            answered = true;
            const auto it = byPath.find(key(name));
            if (it == byPath.end()) continue;
            matched = true;
            m.modified.push_back(it->second);
        }
        i = k;
    }
    // p4 named files but none could be matched to ours: say "not compared" rather than "the same".
    if (answered && !matched) {
        m.modified.clear();
        for (size_t i = 0; i < n; i++) m.unchecked.push_back(candidates[i].first);
    }
}

// Git, on the worker thread: tracked files, the changed among them, and the untracked.
void wsLoadGit(WsData& d, const std::wstring& git, const std::wstring& top) {
    auto eachLine = [](const std::string& out, const std::function<void(std::string&)>& f) {
        size_t pos = 0;
        while (pos < out.size()) {
            size_t eol = out.find('\n', pos);
            if (eol == std::string::npos) eol = out.size();
            std::string line = out.substr(pos, eol - pos);
            pos = eol + 1;
            if (!line.empty() && line.back() == '\r') line.pop_back();
            if (!line.empty()) f(line);
        }
    };
    auto native = [](std::string p) {
        if (p.size() >= 2 && p.front() == '"' && p.back() == '"') p = p.substr(1, p.size() - 2);
        for (char& ch : p)
            if (ch == '/') ch = '\\';
        return p;
    };
    std::unordered_map<std::string, int> changed;
    std::vector<std::string> untracked;
    const RunResult st = runProcess(git + L" -c core.quotepath=off status --porcelain", top, 120000, false, 64u << 20);
    eachLine(st.out, [&](std::string& line) {
        if (line.size() < 4) return;
        std::string path = line.substr(3);
        const size_t arrow = path.find(" -> ");
        if (arrow != std::string::npos) path = path.substr(arrow + 4);
        if (line.compare(0, 2, "??") == 0) untracked.push_back(native(path));
        else changed[native(path)] = 1;
    });
    const RunResult ls = runProcess(git + L" -c core.quotepath=off ls-files", top, 300000, false, (size_t)512 << 20);
    if (!ls.started) {
        d.note = L"git could not be started.";
        return;
    }
    if (ls.truncated) d.note = L"Too many files: the list is not complete.";
    eachLine(ls.out, [&](std::string& line) {
        WsFile f;
        f.rel = native(line);
        if (changed.count(f.rel)) f.flags |= kWsModified;
        d.files.push_back(std::move(f));
    });
    for (const std::string& u : untracked) {
        WsFile f;
        f.rel = u;
        f.flags = kWsUntracked;
        d.files.push_back(std::move(f));
    }
}

// The worker thread. Everything it needs is passed by value; what it finds
// goes to the window as messages (the window owns it from then on).
void wsLoadThread(HWND dlg, unsigned gen, bool git, std::wstring tool, std::wstring root, std::wstring cwd) {
    WsData* d = new WsData();
    d->gen = gen;
    d->git = git;
    d->root = root;
    std::vector<std::pair<int, std::wstring>> candidates;
    if (git) wsLoadGit(*d, tool, cwd);
    else wsLoadP4(*d, candidates, tool, cwd);
    if (!PostMessageW(dlg, WM_APP_WSDATA, 0, (LPARAM)d)) {
        delete d;
        return;
    }
    if (git || g_wsGen.load() != gen) return;
    WsMarks* m = new WsMarks();
    m->gen = gen;
    if (!candidates.empty()) wsCompare(candidates, *m, tool, cwd, gen);
    if (!PostMessageW(dlg, WM_APP_WSMARKS, 0, (LPARAM)m)) delete m;
}

struct WsState {
    bool git = false;
    std::wstring tool, cwd;  // the command ("p4 -p ..." / "git") and the folder to run it in
    std::wstring root;       // the folder listed
    std::vector<WsFile> files;
    std::vector<WsExtra> extras;
    std::vector<int> shown;  // the rows of the list: indices into the files
    int view = 0;
    std::string filter;      // what Find holds: lower case, UTF-8
    bool loading = false, comparing = false;
    std::wstring note;
};

WsState g_ws;
bool g_wsFilling = false;

const wchar_t* const kWsViewsP4[] = {L"All files", L"Changed, not in a changelist", L"Writable, not checked out", L"Missing on disk",
                                     L"Checked out"};
const wchar_t* const kWsViewsGit[] = {L"All tracked files", L"Changed", L"Untracked"};
int wsViewCount() { return g_ws.git ? 3 : 5; }

bool wsInView(const WsFile& f, int view) {
    if (g_ws.git) {
        if (view == 1) return (f.flags & kWsModified) != 0;
        if (view == 2) return (f.flags & kWsUntracked) != 0;
        return (f.flags & kWsUntracked) == 0;
    }
    const bool out = (f.flags & kWsOpened) != 0;
    switch (view) {
    case 1: return !out && (f.flags & (kWsModified | kWsMissing | kWsUnchecked)) != 0;
    case 2: return !out && (f.flags & kWsWritable) != 0;
    case 3: return !out && (f.flags & kWsMissing) != 0;
    case 4: return out;
    default: return true;
    }
}

std::wstring wsStateText(const WsFile& f) {
    const WsState& s = g_ws;
    if (f.flags & kWsUntracked) return L"untracked";
    if ((f.flags & kWsOpened) && f.extra >= 0 && f.extra < (int)s.extras.size()) return s.extras[(size_t)f.extra].action;
    if (f.flags & kWsMissing) return L"missing on disk";
    if (f.flags & kWsModified) return s.git ? L"changed" : L"changed, not checked out";
    if (f.flags & kWsUnchecked) return L"writable, not compared";
    if (f.flags & kWsWritable) return s.comparing ? L"writable, comparing\x2026" : L"writable, same as depot";
    return L"";
}

std::wstring wsLocal(const WsFile& f) {
    const std::wstring rel = widenUtf8(f.rel);
    if (rel.size() >= 2 && (rel[1] == L':' || (rel[0] == L'\\' && rel[1] == L'\\'))) return rel;  // not below the root
    return g_ws.root + L"\\" + rel;
}

// ---- Source Control > Get Revision: the file's revisions as a menu
//
// A click gets that revision (after the usual question). The list can be
// narrowed with a filter: the words are looked for in the number, the user,
// the date and the description.

struct RevMenu {
    std::wstring path;         // the file the list was read for
    ULONGLONG at = 0;          // when (GetTickCount64)
    std::vector<Revision> all;
    std::vector<int> shown;    // menu position -> index into `all`
    std::wstring filter;
};

RevMenu g_rev;
const int kRevMenuMax = 40;  // revisions listed in the menu; File History has them all

std::wstring lowerText(std::wstring s) {
    if (!s.empty()) CharLowerBuffW(&s[0], (DWORD)s.size());
    return s;
}

void rebuildRevisionMenu() {
    HMENU m = g.revMenu;
    if (!m) return;
    while (GetMenuItemCount(m) > 0) DeleteMenu(m, 0, MF_BYPOSITION);
    g_rev.shown.clear();
    const bool vcs = g.d->vcs.kind != VcsKind::None && !g.d->vcs.toolMissing && !g.d->path.empty() && g.d->vcs.tracked;
    if (!vcs) {
        AppendMenuW(m, MF_STRING | MF_GRAYED, IDM_REV0 + kRevMenuMax, L"This file has no history");
    } else {
        if (g_rev.path != g.d->path || GetTickCount64() - g_rev.at > 30000) {  // read again after half a minute
            std::wstring err;
            const std::wstring path = g.d->path;
            const VcsKind kind = g.d->vcs.kind;
            std::vector<Revision> all;
            awaitWork(L"Reading the file's history", [&]() { return fileHistory(path, kind, all, err, 300); });
            g_rev.all = std::move(all);
            g_rev.path = path;
            g_rev.at = GetTickCount64();
        }
        const bool p4 = g.d->vcs.kind == VcsKind::Perforce;
        const std::wstring needle = lowerText(g_rev.filter);
        auto plain = [](const std::wstring& s, size_t max) {  // one line, no tabs, "&" shown as itself
            std::wstring o;
            for (wchar_t ch : s) {
                if (o.size() >= max) {
                    o += L'\x2026';
                    break;
                }
                if (ch == L'\t' || ch == L'\r' || ch == L'\n') ch = L' ';
                if (ch == L'&') o += L'&';
                o += ch;
            }
            return o;
        };
        AppendMenuW(m, MF_STRING, IDM_REV_FILTER,
                    needle.empty() ? L"&Filter..." : (L"&Filter: " + plain(g_rev.filter, 40) + L" ...").c_str());
        if (!needle.empty()) AppendMenuW(m, MF_STRING, IDM_REV_CLEAR, L"&Clear Filter");
        AppendMenuW(m, MF_SEPARATOR, 0, nullptr);
        int matches = 0;
        for (size_t i = 0; i < g_rev.all.size(); i++) {
            const Revision& r = g_rev.all[i];
            const std::wstring when = formatTime(r.time);
            if (!needle.empty()) {
                const std::wstring hay = lowerText(L"#" + r.rev + L" " + r.change + L" " + r.user + L" " + r.action + L" " + when + L" " + r.desc);
                if (hay.find(needle) == std::wstring::npos) continue;
            }
            matches++;
            if ((int)g_rev.shown.size() >= kRevMenuMax) continue;
            std::wstring label = (p4 ? L"#" + r.rev + L"   change " + r.change : r.rev) + L"   " + plain(r.user, 24) + L"   " +
                                 plain(firstLine(r.desc), 56) + L"\t" + when;
            AppendMenuW(m, MF_STRING, IDM_REV0 + (UINT)g_rev.shown.size(), label.c_str());
            g_rev.shown.push_back((int)i);
        }
        if (matches == 0)
            AppendMenuW(m, MF_STRING | MF_GRAYED, IDM_REV0 + kRevMenuMax, g_rev.all.empty() ? L"No revisions" : L"No revision matches the filter");
        if (matches > (int)g_rev.shown.size()) {
            AppendMenuW(m, MF_SEPARATOR, 0, nullptr);
            AppendMenuW(m, MF_STRING, IDM_VCS_HISTORY,
                        (std::to_wstring(matches - (int)g_rev.shown.size()) + L" more in File &History...").c_str());
        }
    }
}

// A revision picked in the menu.
void cmdGetRevisionAt(int k) {
    if (k < 0 || k >= (int)g_rev.shown.size() || g_rev.path != g.d->path) return;
    const size_t i = (size_t)g_rev.shown[(size_t)k];
    if (i >= g_rev.all.size()) return;
    const Revision r = g_rev.all[i];
    if (getRevision(g.frame, r)) g_rev.at = 0;  // read the list again next time
}

// Filter... / Clear Filter: the menu comes back at the mouse with what matches.
void cmdRevisionFilter(bool clear) {
    if (clear) {
        g_rev.filter.clear();
    } else {
        std::wstring f = g_rev.filter;
        if (!inputBox(g.frame, L"Filter Revisions", L"Show revisions that contain (number, user, date or description):", f)) return;
        g_rev.filter = f;
    }
    rebuildRevisionMenu();
    POINT pt;
    GetCursorPos(&pt);
    const UINT cmd = (UINT)trackMenu(g.revMenu, TPM_RETURNCMD | TPM_NONOTIFY | TPM_RIGHTBUTTON, pt.x, pt.y, g.frame, nullptr);
    if (cmd) onCommand((int)cmd);
}

void vcsRevertFile() {
    const bool git = g.d->vcs.kind == VcsKind::Git;
    if (!vcsReady(false)) return;
    std::wstring msg = L"Revert " + fileNameOf(g.d->path) + L"?\n\nEvery change to it, saved or not, is discarded and the " +
                       (git ? L"committed version" : L"depot version") + L" is restored" +
                       (git ? L"." : L" (the file is no longer checked out).") + L"\n\nThis cannot be undone.";
    if (msgBox(g.frame, msg.c_str(), kAppName, MB_YESNO | MB_ICONWARNING | MB_DEFBUTTON2) != IDYES) return;
    bool ok = git ? runVcs(gitCmd() + L" checkout HEAD -- " + quoted(nameOf(g.d->path))) : runVcs(p4Cmd(dirOf(g.d->path)) + L" revert " + quoted(g.d->path));
    if (ok) {
        g.d->choices.clear();
        openPath(g.d->path, true);
        refreshAllTabsVcs();
    }
}

void onP4Ask() {
    if (g.d->vcs.kind != VcsKind::Perforce || g.d->vcs.opened || g.d->vcs.toolMissing || g.d->checkingOut) return;
    // Which changelist it goes into is always asked; Cancel leaves the file not checked out.
    DocState* t = g.d;
    const std::wstring cl = pickChangelist(g.frame, dirOf(t->path), L"Check out " + fileNameOf(t->path) + L" into:");
    if (cl.empty() || g.d != t || t->vcs.opened || t->checkingOut) return;
    if (!vcsConnection().autoCheckout) {
        if (runVcs(p4Cmd(dirOf(g.d->path)) + L" edit" + p4Into(cl) + L" " + quoted(g.d->path))) startVcsQuery(true);
        return;
    }
    // Automatic: `p4 edit` runs in the background so typing never waits for
    // the server. The answer arrives as WM_APP_P4EDITED.
    g.d->checkingOut = true;
    updateStatus();
    std::wstring cmd = p4Cmd(dirOf(g.d->path)) + L" edit" + p4Into(cl) + L" " + quoted(g.d->path), dir = dirOf(g.d->path);
    unsigned gen = g.d->vcsGen;
    HWND frame = g.frame;
    std::thread([cmd, dir, gen, frame]() {
        RunResult* r = new RunResult(runProcess(cmd, dir, 30000, true, 1u << 20));
        if (!PostMessageW(frame, WM_APP_P4EDITED, (WPARAM)gen, (LPARAM)r)) delete r;
    }).detach();
}

void onP4Edited(unsigned gen, RunResult* raw) {
    std::unique_ptr<RunResult> r(raw);
    DocState* t = tabByVcsGen(gen);
    if (!t) return;  // closed, or a different file is open in it now
    t->checkingOut = false;
    DocState* active = g.d;
    g.d = t;
    if (!r->started || r->timedOut || r->exitCode != 0) {
        std::wstring msg = L"Could not check out " + fileNameOf(g.d->path) + L" from Perforce.\n\n" +
                           (!r->started ? std::wstring(L"p4.exe could not be started.") : r->timedOut ? std::wstring(L"The command timed out.") : widenUtf8(r->out)) +
                           L"\n\nUse Source Control > Refresh Status to try again.";
        g.d = active;
        msgBox(g.frame, msg.c_str(), kAppName, MB_OK | MB_ICONWARNING);
        updateStatus();
        return;
    }
    startVcsQuery(true);
    g.d = active;
}
// ---- connection dialog

// A connection of the settings could not be reached (not logged in, the
// server's key not trusted, the server away ...): said once, until the
// settings change, and not again while another such message is up.
std::vector<std::wstring> g_p4Told;
void p4Unreached(const std::wstring& what) {
    static bool showing = false;
    if (showing || std::find(g_p4Told.begin(), g_p4Told.end(), what) != g_p4Told.end()) return;
    g_p4Told.push_back(what);
    showing = true;
    const std::wstring msg = L"Could not connect to Perforce:\n\n" + what +
                             L"\n\nCheck the connection in Source Control > Connect (Test shows what the server says).";
    msgBox(g.frame, msg.c_str(), kAppName, MB_OK | MB_ICONWARNING);
    showing = false;
}

// The dialog's connections as they are being edited (the settings change only on OK).
struct ConnectEdit {
    VcsConnection c;
    int cur = -1;          // the connection the fields show
    bool filling = false;  // the fields are being set: not an edit
};
ConnectEdit g_connEdit;

std::wstring connLabel(const P4Connection& p, size_t count) {
    std::wstring s = p.client.empty() ? std::wstring(L"Default") : p.client;
    if (!p.port.empty()) s += L" @ " + p.port;
    if (!p.root.empty()) s += L"  \x2014  " + p.root;
    else if (count > 1) s += L"  \x2014  any other folder";
    return s;
}

void connList(HWND dlg) {
    HWND lb = GetDlgItem(dlg, IDC_P4_LIST);
    SendMessageW(lb, LB_RESETCONTENT, 0, 0);
    for (const P4Connection& p : g_connEdit.c.p4) SendMessageW(lb, LB_ADDSTRING, 0, (LPARAM)connLabel(p, g_connEdit.c.p4.size()).c_str());
    SendMessageW(lb, LB_SETCURSEL, (WPARAM)g_connEdit.cur, 0);
}

void connShow(HWND dlg) {
    const bool any = g_connEdit.cur >= 0 && g_connEdit.cur < (int)g_connEdit.c.p4.size();
    const P4Connection p = any ? g_connEdit.c.p4[(size_t)g_connEdit.cur] : P4Connection();
    g_connEdit.filling = true;
    SetDlgItemTextW(dlg, IDC_P4_PORT, p.port.c_str());
    SetDlgItemTextW(dlg, IDC_P4_USER, p.user.c_str());
    SetDlgItemTextW(dlg, IDC_P4_CLIENT, p.client.c_str());
    SetDlgItemTextW(dlg, IDC_P4_ROOT, p.root.c_str());
    g_connEdit.filling = false;
    for (int id : {IDC_P4_PORT, IDC_P4_USER, IDC_P4_CLIENT, IDC_P4_ROOT, IDC_P4_REMOVE}) EnableWindow(GetDlgItem(dlg, id), any);
}

void initConnectDialog(HWND dlg, const VcsConnection& c) {
    HWND kind = GetDlgItem(dlg, IDC_VCS_KIND);
    SendMessageW(kind, CB_ADDSTRING, 0, (LPARAM)L"Detect automatically (Git, then Perforce)");
    SendMessageW(kind, CB_ADDSTRING, 0, (LPARAM)L"Git only");
    SendMessageW(kind, CB_ADDSTRING, 0, (LPARAM)L"Perforce only");
    SendMessageW(kind, CB_SETCURSEL, c.only == VcsKind::Git ? 1 : c.only == VcsKind::Perforce ? 2 : 0, 0);
    SetDlgItemTextW(dlg, IDC_GIT_EXE, c.gitExe.c_str());
    SetDlgItemTextW(dlg, IDC_P4_EXE, c.p4Exe.c_str());
    // Empty means "detect": show what was found as the field's grey hint.
    std::wstring git = findGit(), p4 = findP4();
    std::wstring gitHint = git.empty() ? L"not found - enter the path" : L"detected: " + git;
    std::wstring p4Hint = p4.empty() ? L"not found - enter the path" : L"detected: " + p4;
    SendDlgItemMessageW(dlg, IDC_GIT_EXE, EM_SETCUEBANNER, TRUE, (LPARAM)gitHint.c_str());
    SendDlgItemMessageW(dlg, IDC_P4_EXE, EM_SETCUEBANNER, TRUE, (LPARAM)p4Hint.c_str());
    CheckDlgButton(dlg, IDC_AUTOCHECKOUT, c.autoCheckout ? BST_CHECKED : BST_UNCHECKED);
    g_connEdit = ConnectEdit();
    g_connEdit.c = c;
    if (g_connEdit.c.p4.empty()) g_connEdit.c.p4.push_back(P4Connection());  // (one to fill in: p4's own settings while it is empty)
    g_connEdit.cur = 0;
    connList(dlg);
    connShow(dlg);
}

std::wstring dlgText(HWND dlg, int id) {
    int len = GetWindowTextLengthW(GetDlgItem(dlg, id));
    std::wstring s((size_t)len + 1, L'\0');
    GetDlgItemTextW(dlg, id, &s[0], len + 1);
    s.resize((size_t)len);
    size_t a = s.find_first_not_of(L" \t"), b = s.find_last_not_of(L" \t");
    return a == std::wstring::npos ? L"" : s.substr(a, b - a + 1);
}

bool connEmpty(const P4Connection& p) { return p.port.empty() && p.user.empty() && p.client.empty() && p.root.empty(); }

VcsConnection readConnectDialog(HWND dlg) {
    VcsConnection c;
    LRESULT k = SendDlgItemMessageW(dlg, IDC_VCS_KIND, CB_GETCURSEL, 0, 0);
    c.only = k == 1 ? VcsKind::Git : k == 2 ? VcsKind::Perforce : VcsKind::None;
    c.gitExe = dlgText(dlg, IDC_GIT_EXE);
    c.p4Exe = dlgText(dlg, IDC_P4_EXE);
    for (const P4Connection& p : g_connEdit.c.p4)
        if (!connEmpty(p)) c.p4.push_back(p);
    c.autoCheckout = IsDlgButtonChecked(dlg, IDC_AUTOCHECKOUT) == BST_CHECKED;
    return c;
}

// `p4 info` of one connection, run where its files are (its folder, else the file in front's).
RunResult connInfo(const VcsConnection& all, P4Connection p, bool ztag) {
    VcsConnection one = all;
    std::wstring dir = p.root;
    if (dir.empty() && g.d && !g.d->path.empty()) dir = dirOf(g.d->path);
    p.root.clear();  // (the only one: it is used wherever the command runs)
    one.p4 = {p};
    VcsConnection saved = vcsConnection();
    setVcsConnection(one);
    const std::wstring cmd = p4Cmd(dir) + (ztag ? L" -ztag info" : L" info");
    setVcsConnection(saved);
    return runAwait(cmd, dir, 10000, !ztag, 1u << 16);
}

// The workspace's folder, as Perforce has it (empty: not known).
std::wstring connRoot(const VcsConnection& all, const P4Connection& p) {
    if (p.client.empty()) return L"";
    const RunResult r = connInfo(all, p, true);
    if (!r.started || r.timedOut || r.exitCode != 0) return L"";
    const std::vector<std::string> root = ztagAll(r.out, "clientRoot");
    const std::wstring w = root.empty() ? std::wstring() : widenUtf8(root[0]);
    return w == L"null" ? std::wstring() : w;
}

// Tries the settings in the dialog without keeping them: Git, and the selected Perforce connection.
void testConnection(HWND dlg) {
    VcsConnection c = readConnectDialog(dlg);
    std::wstring dir = g.d->path.empty() ? L"" : dirOf(g.d->path);
    std::wstring report;
    if (c.only != VcsKind::Perforce) {
        VcsConnection saved = vcsConnection();
        setVcsConnection(c);
        RunResult r = runAwait(gitCmd() + L" --version", dir, 5000, true, 1u << 16);
        setVcsConnection(saved);
        std::wstring exe = c.gitExe.empty() ? findGit() : c.gitExe;
        report += L"Git: " + (exe.empty() ? std::wstring(L"git.exe not found") : exe) + L"\n" +
                  (r.started && r.exitCode == 0 ? widenUtf8(r.out) : std::wstring(L"not available\n"));
    }
    if (c.only != VcsKind::Git) {
        const bool any = g_connEdit.cur >= 0 && g_connEdit.cur < (int)g_connEdit.c.p4.size();
        const P4Connection p = any ? g_connEdit.c.p4[(size_t)g_connEdit.cur] : P4Connection();
        RunResult r = connInfo(c, p, false);
        std::wstring exe = c.p4Exe.empty() ? findP4() : c.p4Exe;
        report += L"\nPerforce: " + (exe.empty() ? std::wstring(L"p4.exe not found") : exe) + L"\n";
        if (any) report += connLabel(p, 1) + L"\n";
        if (!r.started) report += L"p4.exe not available";
        else if (r.timedOut) report += L"the server did not answer";
        else {
            std::wstring out = widenUtf8(r.out);
            if (out.size() > 1500) out.resize(1500);
            report += (r.exitCode == 0 ? L"connected\n\n" : L"failed\n\n") + out;
            // Its folder, when it has none yet: as Perforce knows the workspace.
            if (any && r.exitCode == 0 && p.root.empty() && !p.client.empty()) {
                const std::wstring root = connRoot(c, p);
                if (!root.empty()) {
                    g_connEdit.c.p4[(size_t)g_connEdit.cur].root = root;
                    connShow(dlg);
                    connList(dlg);
                }
            }
        }
    }
    msgBox(dlg, report.c_str(), L"Test Connection", MB_OK | MB_ICONINFORMATION);
}

INT_PTR CALLBACK connectProc(HWND dlg, UINT msg, WPARAM wp, LPARAM lp) {
    if (INT_PTR br = dialogTheme(dlg, msg, wp, lp)) return br;
    switch (msg) {
    case WM_INITDIALOG: initConnectDialog(dlg, vcsConnection()); return TRUE;
    case WM_COMMAND:
        switch (LOWORD(wp)) {
        case IDC_VCS_TEST: testConnection(dlg); return TRUE;
        case IDC_P4_LIST:
            if (HIWORD(wp) == LBN_SELCHANGE) {
                g_connEdit.cur = (int)SendDlgItemMessageW(dlg, IDC_P4_LIST, LB_GETCURSEL, 0, 0);
                connShow(dlg);
            }
            return TRUE;
        case IDC_P4_ADD:
            g_connEdit.c.p4.push_back(P4Connection());
            g_connEdit.cur = (int)g_connEdit.c.p4.size() - 1;
            connList(dlg);
            connShow(dlg);
            SetFocus(GetDlgItem(dlg, IDC_P4_PORT));
            return TRUE;
        case IDC_P4_REMOVE:
            if (g_connEdit.cur >= 0 && g_connEdit.cur < (int)g_connEdit.c.p4.size()) {
                g_connEdit.c.p4.erase(g_connEdit.c.p4.begin() + g_connEdit.cur);
                g_connEdit.cur = std::min(g_connEdit.cur, (int)g_connEdit.c.p4.size() - 1);
                connList(dlg);
                connShow(dlg);
            }
            return TRUE;
        case IDC_P4_PORT:
        case IDC_P4_USER:
        case IDC_P4_CLIENT:
        case IDC_P4_ROOT:
            if (HIWORD(wp) == EN_CHANGE && !g_connEdit.filling && g_connEdit.cur >= 0 && g_connEdit.cur < (int)g_connEdit.c.p4.size()) {
                P4Connection& p = g_connEdit.c.p4[(size_t)g_connEdit.cur];
                const std::wstring t = dlgText(dlg, LOWORD(wp));
                (LOWORD(wp) == IDC_P4_PORT ? p.port : LOWORD(wp) == IDC_P4_USER ? p.user : LOWORD(wp) == IDC_P4_CLIENT ? p.client : p.root) = t;
                connList(dlg);
            }
            return TRUE;
        case IDOK: {
            VcsConnection c = readConnectDialog(dlg);
            // With more than one, each workspace needs its folder (which files are
            // its): those left empty are asked of Perforce.
            if (c.p4.size() > 1)
                for (P4Connection& p : c.p4)
                    if (p.root.empty() && !p.client.empty()) p.root = connRoot(c, p);
            setVcsConnection(c);
            g_p4Told.clear();  // (new settings: what cannot be reached is said again)
            marksReset();
            EndDialog(dlg, 1);
            return TRUE;
        }
        case IDCANCEL: EndDialog(dlg, 0); return TRUE;
        }
        break;
    }
    return FALSE;
}

void saveSettings();

void cmdConnect() {
    if (DialogBoxParamW(g.inst, MAKEINTRESOURCEW(IDD_VCSCONNECT), g.frame, connectProc, 0) != 1) return;
    saveSettings();
    startVcsQuery(false);  // look at the open file again with the new settings
}

// ---- updates (same flow as v1: Help > Check for Updates, GitHub latest release)

void cmdCheckUpdates() {
    if (Updater_IsBusy()) {
        msgBox(g.frame, L"An update check is already running.", kAppName, MB_OK | MB_ICONINFORMATION);
        return;
    }
    SetCursor(LoadCursorW(nullptr, IDC_APPSTARTING));
    Updater_CheckForUpdates(g.frame, false);
}

bool confirmDiscard();

void onUpdateReady(wchar_t* zip) {
    if (!zip) {
        Updater_Reset();
        return;
    }
    int r = msgBox(g.frame,
                   L"A new version has been downloaded.\r\n\r\n"
                   L"JustNotepad will close, install the update and start again.\r\n"
                   L"Continue?",
                   L"Update Ready", MB_OKCANCEL | MB_ICONQUESTION);
    if (r == IDOK && confirmDiscard()) {
        if (Updater_LaunchApplier(zip, g.frame)) {
            Updater_FreeString(zip);
            saveSettings();
            DestroyWindow(g.frame);
            return;
        }
        msgBox(g.frame, L"The update could not be started.", kAppName, MB_OK | MB_ICONWARNING);
    }
    Updater_FreeString(zip);
    Updater_Reset();
}

// ====================================================================== find / replace

bool isWordByte(u8 b) {
    return b >= 0x80 || (b >= '0' && b <= '9') || (b >= 'a' && b <= 'z') || (b >= 'A' && b <= 'Z') || b == '_';
}

bool wholeWordAt(u64 pos, u64 n) {
    if (pos > 0 && isWordByte(g.d->doc.at(pos - 1))) return false;
    if (pos + n < g.d->doc.size() && isWordByte(g.d->doc.at(pos + n))) return false;
    return true;
}

bool searchProgress(u64) { return (GetAsyncKeyState(VK_ESCAPE) & 0x8000) == 0; }

// ====================================================================== bars (find bar, data view search)
//
// A strip with one or two text boxes and flat square buttons, part of the main
// window: the editor's find / replace bar and the data view's search box.

struct BarButton {
    int id;
    const wchar_t* text;  // label, or nullptr for a glyph
    int glyph;            // Glyph when text is null
    bool toggle;          // stays pushed in while on
    bool on;
    int row;              // 0 first row, 1 replace row
    RECT rc;
    const wchar_t* tip;
    bool outside = false;  // compact bar: a button of its own right of the box (not inside it)
};

struct Bar {
    HWND wnd = nullptr, edit = nullptr, edit2 = nullptr;
    HWND tip = nullptr;            // tooltips for the buttons
    std::vector<RECT> tipRects;    // where each button's tooltip was last put
    size_t tipCount = 0;
    bool twoRows = false;  // find bar: the replace row is open
    std::vector<BarButton> buttons;
    int hot = -1, press = -1;
    std::wstring status;   // "3 of 12", "No results", ...
    bool noMatch = false;
    const wchar_t* label1 = L"";
    const wchar_t* label2 = L"";
    std::function<void(int)> action;      // a button, or Enter (id 1) / Shift+Enter (id 2) / Esc (id 3)
    std::function<void()> changed;        // the first box's text changed
    HWND tabTo = nullptr;                 // where Tab goes from the box (the editor when not set)
    bool compact = false;                 // one search box filling the bar: icon, placeholder, count inside
    bool spinning = false;                // compact: a spinner before the count (indexing, searching)
    int statusRight = 0;                  // compact: where the count ends (buttons to its right)
    const wchar_t* placeholder = nullptr; // grey text while the box is empty
};

Bar g_findBar, g_dataBar, g_fvBar;  // g_fvBar: the folder view's file search
Bar g_clBar, g_wsBar;                // the search boxes of the Changelists and Workspace Files windows
Bar g_spBar;                         // the Command Palette's filter
const wchar_t* const kBarClass = L"JustNotepadBar";
enum BarIds { BAR_ENTER = 1, BAR_SHIFTENTER = 2, BAR_ESC = 3, BAR_CASE = 10, BAR_WORD, BAR_PREV, BAR_NEXT, BAR_CLOSE,
              BAR_REPLMODE, BAR_REPLACE, BAR_REPLACEALL, BAR_GITHUB };

int barRowH() { return stripH(); }
// How far an edit control sits inside the text box drawn around it (at 100%).
const int kBoxInX = 6, kBoxInY = 2;
int barHeight(const Bar& b) { return b.wnd && IsWindowVisible(b.wnd) ? barRowH() * (b.twoRows ? 2 : 1) : 0; }

std::wstring editText(HWND e) {
    int n = GetWindowTextLengthW(e);
    std::wstring s((size_t)n + 1, L'\0');
    GetWindowTextW(e, &s[0], n + 1);
    s.resize((size_t)n);
    return s;
}

// A compact bar: the box, with the magnifier on its left and the count on its right.
RECT compactBox(const Bar& b) {
    RECT rc;
    GetClientRect(b.wnd, &rc);
    const int rh = barRowH(), pad = MulDiv(4, g.dpi, 96), bh = ctlH();
    int right = (int)rc.right - pad;
    for (const BarButton& bt : b.buttons)
        if (bt.outside) right -= bh + pad;  // square buttons beside the box
    return {pad, (rh - bh) / 2, std::max(pad + MulDiv(40, g.dpi, 96), right), (rh - bh) / 2 + bh};
}

int compactStatusW(const Bar& b) {
    if (b.status.empty()) return b.spinning ? spinnerW() + MulDiv(8, g.dpi, 96) : 0;
    HDC dc = GetDC(b.wnd);
    HGDIOBJ of = SelectObject(dc, g.uiFont);
    SIZE sz = {};
    GetTextExtentPoint32W(dc, b.status.c_str(), (int)b.status.size(), &sz);
    SelectObject(dc, of);
    ReleaseDC(b.wnd, dc);
    return sz.cx + MulDiv(8, g.dpi, 96) + (b.spinning ? spinnerW() + MulDiv(6, g.dpi, 96) : 0);
}

// The buttons' tooltips: one per button, moved along when the layout changes.
void barTips(Bar& b) {
    if (!b.tip) return;
    b.tipRects.resize(b.buttons.size(), RECT{-1, -1, -1, -1});
    for (size_t k = 0; k < b.buttons.size(); k++) {
        const BarButton& bt = b.buttons[k];
        RECT r = {};
        if (bt.tip && !(bt.row == 1 && !b.twoRows)) r = bt.rc;  // none for a hidden button
        if (k < b.tipCount && EqualRect(&r, &b.tipRects[k])) continue;
        TOOLINFOW ti = {};
        ti.cbSize = sizeof(ti);
        ti.uFlags = TTF_SUBCLASS;
        ti.hwnd = b.wnd;
        ti.uId = (UINT_PTR)(k + 1);
        ti.rect = r;
        ti.lpszText = const_cast<wchar_t*>(bt.tip ? bt.tip : L"");
        SendMessageW(b.tip, k < b.tipCount ? TTM_NEWTOOLRECTW : TTM_ADDTOOLW, 0, (LPARAM)&ti);
        b.tipRects[k] = r;
    }
    b.tipCount = b.buttons.size();
}

void barLayout(Bar& b) {
    RECT rc;
    GetClientRect(b.wnd, &rc);
    if (b.compact) {
        const RECT box = compactBox(b);
        const int inset = MulDiv(2, g.dpi, 96);  // between the box's edge and what is inside it
        int right = box.right - inset;
        int outX = box.right + MulDiv(4, g.dpi, 96);
        for (BarButton& bt : b.buttons) {
            if (bt.outside) {  // beside the box, as tall as it
                const int bs = box.bottom - box.top;
                bt.rc = {outX, box.top, outX + bs, box.bottom};
                outX += bs + MulDiv(4, g.dpi, 96);
                continue;
            }
            // small square buttons inside the box, on the right
            const int bs = box.bottom - box.top - 2 * inset;
            bt.rc = {right - bs, box.top + inset, right, box.top + inset + bs};
            right -= bs + inset;
        }
        b.statusRight = right;
        // The edit control is one line of text high: it draws its text at its
        // top, so any more height would push the text above the middle.
        const int icon = MulDiv(24, g.dpi, 96), sw = compactStatusW(b),
                  eh = std::min<int>(box.bottom - box.top - 2 * inset, g.uiTextH);
        const int ex = box.left + icon, ew = std::max(MulDiv(20, g.dpi, 96), right - inset - sw - ex);
        MoveWindow(b.edit, ex, box.top + (box.bottom - box.top - eh) / 2, ew, eh, TRUE);
        barTips(b);
        return;
    }
    // Buttons and text boxes are one height (ctlH); a row is one strip high.
    const int rh = barRowH(), bs = ctlH(), pad = MulDiv(8, g.dpi, 96), gap = MulDiv(4, g.dpi, 96);
    const int labelW = MulDiv(56, g.dpi, 96);
    // Buttons from the right, per row.
    int xr[2] = {(int)rc.right - pad, (int)rc.right - pad};
    const int statusW = MulDiv(88, g.dpi, 96);
    for (int k = (int)b.buttons.size() - 1; k >= 0; k--) {
        BarButton& bt = b.buttons[(size_t)k];
        HDC dc = GetDC(b.wnd);
        HGDIOBJ of = SelectObject(dc, g.uiFont);
        SIZE sz = {bs, bs};
        if (bt.text) {
            GetTextExtentPoint32W(dc, bt.text, lstrlenW(bt.text), &sz);
            sz.cx = std::max(bs, (int)sz.cx + MulDiv(16, g.dpi, 96));
        } else {
            sz.cx = bs;
        }
        SelectObject(dc, of);
        ReleaseDC(b.wnd, dc);
        int y = bt.row * rh + (rh - bs) / 2;
        bt.rc = {xr[bt.row] - (int)sz.cx, y, xr[bt.row], y + bs};
        xr[bt.row] -= (int)sz.cx + gap;
    }
    xr[0] -= statusW;  // room for "3 of 12" between the text box and the buttons
    // The edit control sits inside the box paintBar draws around it: kBoxInX
    // from its sides, one line of text high and in the middle of the row.
    const int inX = MulDiv(kBoxInX, g.dpi, 96), inY = MulDiv(kBoxInY, g.dpi, 96);
    const int ex = pad + labelW, eh = std::min(bs - 2 * inY, g.uiTextH);
    const int ew1 = std::max(MulDiv(60, g.dpi, 96), xr[0] - ex - gap);
    MoveWindow(b.edit, ex + inX, (rh - eh) / 2, ew1 - 2 * inX, eh, TRUE);
    if (b.edit2) {
        const int ew2 = std::max(MulDiv(60, g.dpi, 96), xr[1] - ex - gap);
        MoveWindow(b.edit2, ex + inX, rh + (rh - eh) / 2, ew2 - 2 * inX, eh, TRUE);
        ShowWindow(b.edit2, b.twoRows ? SW_SHOW : SW_HIDE);
    }
    barTips(b);
}

void paintBar(HWND hwnd) {
    Bar& b = *(Bar*)GetWindowLongPtrW(hwnd, GWLP_USERDATA);
    PAINTSTRUCT ps;
    HDC wdc = BeginPaint(hwnd, &ps);
    RECT rc;
    GetClientRect(hwnd, &rc);
    HDC dc = CreateCompatibleDC(wdc);
    HBITMAP bmp = CreateCompatibleBitmap(wdc, std::max(1, (int)rc.right), std::max(1, (int)rc.bottom));
    HGDIOBJ ob = SelectObject(dc, bmp);
    const int px = edgeW(), rh = barRowH(), pad = MulDiv(8, g.dpi, 96);
    fillRect(dc, 0, 0, rc.right, rc.bottom, g.pal.face);
    fillRect(dc, 0, rc.bottom - px, rc.right, rc.bottom, g.pal.border);
    HGDIOBJ of = SelectObject(dc, g.uiFont);
    SetBkMode(dc, TRANSPARENT);
    // Every text box is drawn the same: flat and square, its outline in the
    // accent while it has the focus.
    auto textBox = [&](const RECT& box, bool focus) {
        fillRect(dc, box.left, box.top, box.right, box.bottom, focus ? g.pal.accent : g.pal.ctlBorder);
        fillRect(dc, box.left + px, box.top + px, box.right - px, box.bottom - px, g.pal.bg);
    };
    if (b.compact) {
        barLayout(b);
        const RECT box = compactBox(b);
        textBox(box, GetFocus() == b.edit);
        // Magnifier.
        const COLORREF ic = g.pal.dim;
        const int r = MulDiv(5, g.dpi, 96), cx = box.left + MulDiv(12, g.dpi, 96), cy = (box.top + box.bottom) / 2 - px;
        HPEN pen = CreatePen(PS_SOLID, std::max(1, g.dpi * 3 / 192), ic);
        HGDIOBJ op = SelectObject(dc, pen), obr = SelectObject(dc, GetStockObject(NULL_BRUSH));
        Ellipse(dc, cx - r, cy - r, cx + r + 1, cy + r + 1);
        MoveToEx(dc, cx + r - px, cy + r - px, nullptr);
        LineTo(dc, cx + r + MulDiv(4, g.dpi, 96), cy + r + MulDiv(4, g.dpi, 96));
        SelectObject(dc, obr);
        SelectObject(dc, op);
        DeleteObject(pen);
        // Buttons inside the box: glyphs that get the hover fill under the mouse.
        for (size_t k = 0; k < b.buttons.size(); k++) {
            const BarButton& bt = b.buttons[k];
            const bool hot = b.hot == (int)k, held = hot && b.press == (int)k;
            drawGhostButton(dc, bt.rc, held ? BTN_PRESSED : hot ? BTN_HOT : BTN_NORMAL, g.pal);
            if (bt.id == BAR_GITHUB) {
                // A branch: two commits on a line and one off to the side, joined.
                const COLORREF c = hot ? g.pal.fg : ic;
                const int w = bt.rc.right - bt.rc.left, cxL = bt.rc.left + w * 2 / 5, cxR = bt.rc.left + w * 2 / 3;
                const int yT = bt.rc.top + w / 4, yB = bt.rc.bottom - w / 4, yM = (yT + yB) / 2, d = std::max(2, w / 9);
                HPEN bp = CreatePen(PS_SOLID, std::max(1, g.dpi * 3 / 192), c);
                HGDIOBJ op2 = SelectObject(dc, bp), ob2 = SelectObject(dc, GetStockObject(NULL_BRUSH));
                MoveToEx(dc, cxL, yT + d, nullptr);
                LineTo(dc, cxL, yB - d);
                MoveToEx(dc, cxR, yT + d, nullptr);
                LineTo(dc, cxR, yM);
                LineTo(dc, cxL, yM + (yB - yM) / 2);
                Ellipse(dc, cxL - d, yT - d, cxL + d + 1, yT + d + 1);
                Ellipse(dc, cxL - d, yB - d, cxL + d + 1, yB + d + 1);
                Ellipse(dc, cxR - d, yT - d, cxR + d + 1, yT + d + 1);
                SelectObject(dc, ob2);
                SelectObject(dc, op2);
                DeleteObject(bp);
                continue;
            }
            drawGlyph(dc, glyphBox(bt.rc), (Glyph)bt.glyph, hot ? g.pal.fg : ic, ic, false);
        }
        // The count, inside on the right (a spinner before it while busy).
        if (!b.status.empty() || b.spinning) {
            RECT sr = {box.left, box.top, b.statusRight - MulDiv(4, g.dpi, 96), box.bottom};
            SetTextColor(dc, b.noMatch ? g.pal.error : g.pal.dim);
            RECT calc = sr;
            DrawTextW(dc, b.status.c_str(), -1, &calc, DT_SINGLELINE | DT_NOPREFIX | DT_CALCRECT);
            DrawTextW(dc, b.status.c_str(), -1, &sr, DT_RIGHT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX);
            if (b.spinning)
                drawSpinner(dc, sr.right - (calc.right - calc.left) - MulDiv(6, g.dpi, 96) - spinnerW() / 2, (box.top + box.bottom) / 2, g.pal.bg);
        }
        SelectObject(dc, of);
        BitBlt(wdc, 0, 0, rc.right, rc.bottom, dc, 0, 0, SRCCOPY);
        SelectObject(dc, ob);
        DeleteObject(bmp);
        DeleteDC(dc);
        EndPaint(hwnd, &ps);
        return;
    }
    // Labels, and the box around each edit control.
    for (int row = 0; row < (b.twoRows ? 2 : 1); row++) {
        HWND e = row == 0 ? b.edit : b.edit2;
        if (!e) continue;
        RECT er;
        GetWindowRect(e, &er);
        MapWindowPoints(nullptr, hwnd, (POINT*)&er, 2);
        InflateRect(&er, MulDiv(kBoxInX, g.dpi, 96), 0);
        er.top = row * rh + (rh - ctlH()) / 2;  // the box is as high as the buttons beside it
        er.bottom = er.top + ctlH();
        textBox(er, GetFocus() == e);
        RECT lr = {pad, row * rh, er.left - MulDiv(4, g.dpi, 96), (row + 1) * rh};
        SetTextColor(dc, g.pal.faceText);
        const wchar_t* lab = row == 0 ? b.label1 : b.label2;
        DrawTextW(dc, lab, -1, &lr, DT_LEFT | DT_VCENTER | DT_SINGLELINE);
    }
    // Status ("3 of 12"), right after the first text box.
    if (!b.status.empty()) {
        RECT er;
        GetWindowRect(b.edit, &er);
        MapWindowPoints(nullptr, hwnd, (POINT*)&er, 2);
        int left = er.right + MulDiv(kBoxInX + 8, g.dpi, 96), right = left + MulDiv(80, g.dpi, 96);
        for (const BarButton& bt : b.buttons)
            if (bt.row == 0 && bt.rc.left >= left) right = std::min(right, (int)bt.rc.left - MulDiv(4, g.dpi, 96));
        RECT sr = {left, 0, right, rh};
        SetTextColor(dc, b.noMatch ? g.pal.error : g.pal.faceDim);
        DrawTextW(dc, b.status.c_str(), -1, &sr, DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_END_ELLIPSIS);
    }
    for (size_t k = 0; k < b.buttons.size(); k++) {
        const BarButton& bt = b.buttons[k];
        if (bt.row == 1 && !b.twoRows) continue;
        const bool hot = b.hot == (int)k, held = hot && b.press == (int)k;
        if (bt.id == BAR_CLOSE) {
            // Close is a glyph until the mouse is over it, like every other close button.
            drawGhostButton(dc, bt.rc, held ? BTN_PRESSED : hot ? BTN_HOT : BTN_NORMAL, g.pal);
            drawGlyph(dc, glyphBox(bt.rc), GLYPH_CLOSE, hot ? g.pal.faceText : g.pal.faceDim, 0, false);
            continue;
        }
        ButtonState st = held ? BTN_PRESSED : bt.on ? (hot ? BTN_LATCHED_HOT : BTN_LATCHED) : hot ? BTN_HOT : BTN_NORMAL;
        drawButton(dc, bt.rc, st, g.pal, g.pal.accent);
        if (bt.text) {
            RECT tr = bt.rc;
            SetTextColor(dc, g.pal.faceText);
            DrawTextW(dc, bt.text, -1, &tr, DT_CENTER | DT_VCENTER | DT_SINGLELINE);
        } else {
            drawGlyph(dc, glyphBox(bt.rc), (Glyph)bt.glyph, g.pal.faceText, g.pal.faceText, false);
        }
    }
    SelectObject(dc, of);
    BitBlt(wdc, 0, 0, rc.right, rc.bottom, dc, 0, 0, SRCCOPY);
    SelectObject(dc, ob);
    DeleteObject(bmp);
    DeleteDC(dc);
    EndPaint(hwnd, &ps);
}

int barButtonAt(Bar& b, POINT pt) {
    for (size_t k = 0; k < b.buttons.size(); k++) {
        if (b.buttons[k].row == 1 && !b.twoRows) continue;
        if (PtInRect(&b.buttons[k].rc, pt)) return (int)k;
    }
    return -1;
}

// Keys in the text boxes: Enter / Shift+Enter / Esc go to the bar's action,
// Tab moves between the boxes and back to the editor.
LRESULT CALLBACK barEditProc(HWND e, UINT msg, WPARAM wp, LPARAM lp, UINT_PTR, DWORD_PTR ref) {
    Bar& b = *(Bar*)ref;
    if (msg == WM_SETFOCUS || msg == WM_KILLFOCUS) InvalidateRect(b.wnd, nullptr, FALSE);  // the box shows the focus
    if (msg == WM_PAINT) {  // the box draws the placeholder itself (its cue banner): kept up to date here
        const wchar_t* want = b.placeholder ? b.placeholder : L"";
        if (GetPropW(e, L"jnCue") != (HANDLE)want) {
            SetPropW(e, L"jnCue", (HANDLE)want);
            SendMessageW(e, EM_SETCUEBANNER, TRUE, (LPARAM)want);
        }
    } else if (msg == WM_NCDESTROY) {
        RemovePropW(e, L"jnCue");
    }
    if (msg == WM_KEYDOWN) {
        const bool shift = GetKeyState(VK_SHIFT) < 0;
        if (wp == VK_RETURN) {
            if (b.action) b.action(e == b.edit2 ? (shift ? BAR_REPLACEALL : BAR_REPLACE) : shift ? BAR_SHIFTENTER : BAR_ENTER);
            return 0;
        }
        if (wp == VK_ESCAPE) {
            if (b.action) b.action(BAR_ESC);
            return 0;
        }
        if (wp == VK_DOWN && b.tabTo) {  // from a search box down into its results
            SetFocus(b.tabTo);
            return 0;
        }
        if (wp == VK_TAB) {
            if (e == b.edit && b.edit2 && b.twoRows && !shift) SetFocus(b.edit2);
            else if (e == b.edit2 && shift) SetFocus(b.edit);
            else SetFocus(b.tabTo ? b.tabTo : g.view);
            return 0;
        }
    }
    // Alt+C, Alt+W: match case, whole word (VS Code's keys), where the bar has them.
    if ((msg == WM_SYSKEYDOWN || msg == WM_SYSCHAR) && b.action) {
        const wchar_t k = (wchar_t)towupper((wint_t)wp);
        const int id = k == L'C' ? BAR_CASE : k == L'W' ? BAR_WORD : 0;
        for (const BarButton& bt : b.buttons)
            if (id && bt.id == id) {
                if (msg == WM_SYSKEYDOWN) b.action(id);
                return 0;  // (and no beep, no menu for the letter)
            }
    }
    if (msg == WM_CHAR && (wp == L'\r' || wp == 27 || wp == L'\t')) return 0;  // no beep
    if (msg == WM_CHAR && wp == 1) {  // Ctrl+A in a box: select all of it
        SendMessageW(e, EM_SETSEL, 0, -1);
        return 0;
    }
    return DefSubclassProc(e, msg, wp, lp);
}

LRESULT CALLBACK barProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {
    Bar* bp = (Bar*)GetWindowLongPtrW(hwnd, GWLP_USERDATA);
    if (msg >= WM_CTLCOLORMSGBOX && msg <= WM_CTLCOLORSTATIC && bp) {
        INT_PTR r = themeCtlColor(msg, wp, g.pal);
        if (msg == WM_CTLCOLOREDIT && (HWND)lp == bp->edit && bp->noMatch && !bp->compact)
            SetTextColor((HDC)wp, g.pal.error);
        return r;
    }
    switch (msg) {
    case WM_ERASEBKGND: return 1;
    case WM_PAINT: paintBar(hwnd); return 0;
    case WM_SIZE:
        if (bp) barLayout(*bp);
        return 0;
    case WM_COMMAND:
        if (bp && HIWORD(wp) == EN_CHANGE && (HWND)lp == bp->edit && bp->changed) bp->changed();
        return 0;
    case WM_MOUSEMOVE: {
        if (!bp) break;
        POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
        int h = barButtonAt(*bp, pt);
        if (h != bp->hot) {
            bp->hot = h;
            InvalidateRect(hwnd, nullptr, FALSE);
            TRACKMOUSEEVENT tme = {sizeof(tme), TME_LEAVE, hwnd, 0};
            TrackMouseEvent(&tme);
        }
        return 0;
    }
    case WM_MOUSELEAVE:
        if (bp && GetCapture() != hwnd && bp->hot >= 0) {
            bp->hot = -1;
            InvalidateRect(hwnd, nullptr, FALSE);
        }
        return 0;
    case WM_LBUTTONDOWN:
    case WM_LBUTTONDBLCLK:
        if (bp && bp->hot >= 0) {
            bp->press = bp->hot;
            SetCapture(hwnd);
            InvalidateRect(hwnd, nullptr, FALSE);
        }
        return 0;
    case WM_LBUTTONUP: {
        if (!bp || GetCapture() != hwnd) return 0;
        POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
        int k = barButtonAt(*bp, pt), p = bp->press;
        bp->press = -1;
        ReleaseCapture();
        InvalidateRect(hwnd, nullptr, FALSE);
        if (k == p && k >= 0 && bp->action) bp->action(bp->buttons[(size_t)k].id);
        return 0;
    }
    case WM_CAPTURECHANGED:
        if (bp && bp->press >= 0) {
            bp->press = -1;
            InvalidateRect(hwnd, nullptr, FALSE);
        }
        return 0;
    }
    return DefWindowProcW(hwnd, msg, wp, lp);
}

void createBar(Bar& b, HWND parent, bool withSecondBox) {
    b.wnd = CreateWindowExW(0, kBarClass, L"", WS_CHILD | WS_CLIPCHILDREN, 0, 0, 0, 0, parent, nullptr, g.inst, nullptr);
    SetWindowLongPtrW(b.wnd, GWLP_USERDATA, (LONG_PTR)&b);
    b.tip = CreateWindowExW(WS_EX_TOPMOST, UI_TIP, nullptr, WS_POPUP | TTS_NOPREFIX | TTS_ALWAYSTIP, CW_USEDEFAULT,
                            CW_USEDEFAULT, CW_USEDEFAULT, CW_USEDEFAULT, b.wnd, nullptr, g.inst, nullptr);
    auto box = [&](int id) {
        HWND e = CreateWindowExW(0, UI_EDIT, L"", WS_CHILD | WS_VISIBLE | WS_TABSTOP | ES_AUTOHSCROLL, 0, 0, 0, 0, b.wnd,
                                 (HMENU)(INT_PTR)id, g.inst, nullptr);
        SendMessageW(e, WM_SETFONT, (WPARAM)g.uiFont, FALSE);
        SetWindowSubclass(e, barEditProc, 1, (DWORD_PTR)&b);
        return e;
    };
    b.edit = box(100);
    if (withSecondBox) b.edit2 = box(101);
}

void themeBars() {
    for (Bar* b : {&g_findBar, &g_dataBar, &g_fvBar, &g_clBar, &g_wsBar, &g_spBar}) {
        if (!b->wnd) continue;
        if (b->edit) SendMessageW(b->edit, WM_SETFONT, (WPARAM)g.uiFont, TRUE);
        if (b->edit2) SendMessageW(b->edit2, WM_SETFONT, (WPARAM)g.uiFont, TRUE);
        barLayout(*b);
        InvalidateRect(b->wnd, nullptr, TRUE);
    }
}

// ====================================================================== source-control panels
//
// Changelists, Workspace Files and File History are panels like the folder
// view and the terminal: they dock on a side of the editor, share a group as
// tabs, or float in a window of their own (see "docking" further down). Each
// is one child window that holds everything of the panel. They are drawn
// like the main window: a search strip, lists without frames whose rows we
// draw (every file with an icon for its state), a status strip. There are no
// buttons in them: what can be done with a file is in its right-click menu,
// and on the keyboard.

const wchar_t* const kClClass = L"JustNotepadChangelists";
const wchar_t* const kWsClass = L"JustNotepadWorkspaceFiles";
const wchar_t* const kHiClass = L"JustNotepadFileHistory";
HWND g_clWnd = nullptr, g_wsWnd = nullptr, g_hiWnd = nullptr;  // each exists while its panel is open
HFONT g_scBold = nullptr;                        // the UI font, semibold: for the rows of changelists
const wchar_t* const kScFocusProp = L"JnLastFocus";
const UINT WM_APP_SCRELOAD = WM_APP + 62, WM_APP_CLDATA = WM_APP + 63;

// Keys a list hands to its window, as WM_COMMAND ids.
enum ScKey { SCK_ENTER = 9001, SCK_ESC, SCK_TAB, SCK_REFRESH, SCK_DELETE, SCK_COPY, SCK_FIND, SCK_LEFT, SCK_RIGHT };

// Whether `w` is one of these panels or inside one: most keys are their own
// there (see the message loop).
bool scOwns(HWND w) {
    for (; w; w = GetAncestor(w, GA_PARENT))
        if (w == g_clWnd || w == g_wsWnd || w == g_hiWnd) return true;
    return false;
}

int scRowH() { return g.statusH; }
int scPx(int n) { return MulDiv(n, g.dpi, 96); }

HFONT scBold() {
    if (!g_scBold) {
        LOGFONTW lf = {};
        GetObjectW(g.uiFont, sizeof(lf), &lf);
        lf.lfWeight = FW_SEMIBOLD;
        g_scBold = CreateFontIndirectW(&lf);
    }
    return g_scBold ? g_scBold : g.uiFont;
}

// The lists: Enter, Esc, Tab, Del, Ctrl+R ... go to the panel as commands.
bool scListSpinning(HWND lv);
std::wstring scListNote(HWND lv);

// How many rows a panel's list has (a list, or the Changelists' tree).
int scListRows(HWND lv) {
    wchar_t cls[32] = L"";
    GetClassNameW(lv, cls, 32);
    return lstrcmpW(cls, UI_TREE) == 0 ? (int)TreeView_GetCount(lv) : ListView_GetItemCount(lv);
}

LRESULT CALLBACK scListProc(HWND lv, UINT msg, WPARAM wp, LPARAM lp, UINT_PTR, DWORD_PTR) {
    // Something is being read for it while it has no rows: a spinner in the
    // middle; and why there is nothing, when there is a reason (the file is
    // not under source control, an error). (With rows, the spinner is in the
    // panel's status strip: the list then draws itself as always.)
    if ((msg == WM_ERASEBKGND || msg == WM_PAINT) && scListRows(lv) == 0) {
        const bool spin = scListSpinning(lv);
        const std::wstring note = scListNote(lv);
        if (spin || !note.empty()) {
            if (msg == WM_ERASEBKGND) return 1;
            PAINTSTRUCT ps;
            HDC dc = BeginPaint(lv, &ps);
            RECT rc;
            GetClientRect(lv, &rc);
            fillRect(dc, 0, 0, rc.right, rc.bottom, g.pal.bg);
            int y = rc.bottom / 3;
            if (spin) {
                drawSpinner(dc, rc.right / 2, y, g.pal.bg);
                y += MulDiv(18, g.dpi, 96);
            }
            if (!note.empty()) {
                const int pad = MulDiv(16, g.dpi, 96);
                RECT t = {pad, y, std::max<LONG>(pad, rc.right - pad), rc.bottom};
                HGDIOBJ of = SelectObject(dc, g.uiFont);
                SetBkMode(dc, TRANSPARENT);
                SetTextColor(dc, g.pal.faceDim);
                DrawTextW(dc, note.c_str(), (int)note.size(), &t, DT_CENTER | DT_WORDBREAK | DT_NOPREFIX);
                SelectObject(dc, of);
            }
            EndPaint(lv, &ps);
            return 0;
        }
    }
    if (msg == WM_KEYDOWN) {
        const bool ctrl = GetKeyState(VK_CONTROL) < 0;
        int cmd = 0;
        switch (wp) {
        case VK_RETURN: cmd = SCK_ENTER; break;
        case VK_ESCAPE: cmd = SCK_ESC; break;
        case VK_TAB: cmd = SCK_TAB; break;
        case VK_DELETE: cmd = SCK_DELETE; break;
        case VK_LEFT: cmd = SCK_LEFT; break;
        case VK_RIGHT: cmd = SCK_RIGHT; break;
        case 'C':
            if (ctrl) cmd = SCK_COPY;
            break;
        case 'F':
            if (ctrl) cmd = SCK_FIND;
            break;
        case 'R':
            if (ctrl) cmd = SCK_REFRESH;
            break;
        case 'A':
            if (ctrl && !(GetWindowLongW(lv, GWL_STYLE) & LVS_SINGLESEL)) {
                ListView_SetItemState(lv, -1, LVIS_SELECTED, LVIS_SELECTED);
                return 0;
            }
            break;
        }
        if (cmd) {
            SendMessageW(GetParent(lv), WM_COMMAND, MAKEWPARAM(cmd, 0), (LPARAM)lv);
            return 0;
        }
    }
    if (msg == WM_CHAR && wp < 32) return 0;  // Enter, Esc, Tab, Ctrl+letter: no beep
    if (msg == WM_SETFOCUS || msg == WM_KILLFOCUS) InvalidateRect(lv, nullptr, FALSE);  // the selection shows who has the keys
    // Back from somewhere else (the editor, mostly): what is listed may be out of date.
    if (msg == WM_SETFOCUS && (!wp || !IsChild(GetParent(lv), (HWND)wp))) PostMessageW(GetParent(lv), WM_APP_SCRELOAD, 0, 0);
    return DefSubclassProc(lv, msg, wp, lp);
}

void scThemeList(HWND lv, COLORREF back) {
    ListView_SetBkColor(lv, back);
    ListView_SetTextBkColor(lv, back);
    ListView_SetTextColor(lv, g.pal.fg);
    SendMessageW(lv, WM_SETFONT, (WPARAM)g.uiFont, TRUE);  // (the list asks for the height of its rows again)
}

// A list whose rows the window draws (WM_DRAWITEM): no header, no frame, one column.
HWND scList(HWND parent, int id, DWORD style, COLORREF back) {
    HWND lv = CreateWindowExW(0, UI_LIST, L"",
                              WS_CHILD | WS_VISIBLE | WS_TABSTOP | LVS_REPORT | LVS_NOCOLUMNHEADER | LVS_OWNERDRAWFIXED |
                                  LVS_SHOWSELALWAYS | style,
                              0, 0, 0, 0, parent, (HMENU)(INT_PTR)id, g.inst, nullptr);
    SetWindowSubclass(lv, scListProc, 1, 0);
    scThemeList(lv, back);
    return lv;
}

// A row's background: the selection where it is selected (fainter while the list does not have the keys).
void scRowBack(const DRAWITEMSTRUCT* di, COLORREF back) {
    const RECT& r = di->rcItem;
    COLORREF c = back;
    if (di->itemState & ODS_SELECTED) c = GetFocus() == di->hwndItem ? g.pal.selection : g.pal.hot;
    fillRect(di->hDC, r.left, r.top, r.right, r.bottom, c);
}

// One line of text in `r`, cut short with an ellipsis. Returns the width it took.
int scText(HDC dc, RECT r, const std::wstring& t, COLORREF c, UINT align = DT_LEFT) {
    if (r.right <= r.left || t.empty()) return 0;
    SIZE sz = {};
    GetTextExtentPoint32W(dc, t.c_str(), (int)t.size(), &sz);
    SetTextColor(dc, c);
    DrawTextW(dc, t.c_str(), (int)t.size(), &r, align | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX | DT_END_ELLIPSIS);
    return std::min((int)sz.cx, (int)(r.right - r.left));
}

// A file: its name and, after it and dimmer, the folder it is in.
void scDrawPath(HDC dc, RECT r, const std::wstring& path) {
    const size_t cut = path.find_last_of(L"\\/");
    const std::wstring name = cut == std::wstring::npos ? path : path.substr(cut + 1);
    r.left += scText(dc, r, name, g.pal.fg) + scPx(10);
    if (cut != std::wstring::npos && cut > 0) scText(dc, r, path.substr(0, cut), g.pal.dim);
}

// The square for an icon, `x` from the left of row `r`.
RECT scIconBox(const RECT& r, int x) {
    const int s = scPx(16), top = (r.top + r.bottom - s) / 2;
    return {r.left + x, top, r.left + x + s, top + s};
}

// The strip along the bottom: what is shown on the left, where it is from on the right.
void scStatusStrip(HDC dc, const RECT& r, const std::wstring& left, const std::wstring& right, bool spin = false) {
    fillRect(dc, r.left, r.top, r.right, r.bottom, g.pal.face);
    fillRect(dc, r.left, r.top, r.right, r.top + edgeW(), g.pal.border);
    HGDIOBJ of = SelectObject(dc, g.uiFont);
    SetBkMode(dc, TRANSPARENT);
    const int pad = scPx(8);
    RECT t = {r.left + pad, r.top + edgeW(), r.right - pad, r.bottom};
    if (!right.empty()) {
        SIZE sz = {};
        GetTextExtentPoint32W(dc, right.c_str(), (int)right.size(), &sz);
        const int w = std::min((int)sz.cx, (int)(t.right - t.left) / 2);
        RECT rr = {t.right - w, t.top, t.right, t.bottom};
        SetTextColor(dc, g.pal.faceDim);
        DrawTextW(dc, right.c_str(), (int)right.size(), &rr, DT_RIGHT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX | DT_PATH_ELLIPSIS);
        t.right -= w + 2 * pad;
    }
    if (spin) {  // something is being read: a spinner before the text
        const int rad = MulDiv(5, g.dpi, 96) + MulDiv(2, g.dpi, 96);
        drawSpinner(dc, t.left + rad, (t.top + t.bottom) / 2, g.pal.face);
        t.left += 2 * rad + pad;
    }
    scText(dc, t, left, g.pal.faceText);
    SelectObject(dc, of);
}

RECT scStatusRect(HWND w) {
    RECT rc;
    GetClientRect(w, &rc);
    rc.top = std::max(0, (int)rc.bottom - g.statusH);
    return rc;
}

// A right-click menu, drawn like the others. Returns the command chosen, 0 for none.
UINT scMenu(HWND owner, HMENU m, POINT screen) {
    const UINT cmd = (UINT)trackMenu(m, TPM_RETURNCMD | TPM_RIGHTBUTTON | TPM_NONOTIFY, screen.x, screen.y, owner, nullptr);
    DestroyMenu(m);
    return cmd;
}

// Where a list's menu opens: at the mouse or, from the keyboard, under the row that has the focus.
POINT scMenuPoint(HWND lv, LPARAM lp) {
    POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
    if (pt.x == -1 && pt.y == -1) {
        RECT r = {};
        const int i = ListView_GetNextItem(lv, -1, LVNI_FOCUSED);
        if (i < 0 || !ListView_GetItemRect(lv, i, &r, LVIR_BOUNDS)) r = RECT{0, 0, 0, 0};
        pt.x = r.left + scPx(24);
        pt.y = r.bottom;
        ClientToScreen(lv, &pt);
    }
    return pt;
}

// A menu label for any text: its ampersands stay ampersands.
std::wstring scMenuLabel(const std::wstring& s) {
    std::wstring out;
    for (wchar_t ch : s) {
        if (ch == L'&') out += L'&';
        out += ch;
    }
    return out;
}

// The words of a search box: lower case, split at spaces.
template <class Str>
std::vector<Str> scWords(const Str& text) {
    std::vector<Str> words;
    size_t pos = 0;
    while (pos < text.size()) {
        size_t sp = text.find(' ', pos);
        if (sp == Str::npos) sp = text.size();
        if (sp > pos) words.push_back(text.substr(pos, sp - pos));
        pos = sp + 1;
    }
    return words;
}

// Whether a path has every word: as it stands anywhere in the path, or its
// letters in order in the file name.
bool scPathHas(const std::wstring& path, const std::vector<std::wstring>& words) {
    if (words.empty()) return true;
    const size_t slash = path.find_last_of(L"\\/");
    const size_t name = slash == std::wstring::npos ? 0 : slash + 1;
    for (const std::wstring& w : words)
        if (findNoCase(path, 0, w) == std::wstring::npos && fuzzyScore(path, name, w) < 0) return false;
    return true;
}

// The icon for what a file is opened for: a Perforce action ("edit",
// "move/add" ...) or Git's two status letters (" M", "A ", "??" ...).
StatusIcon scActionIcon(const std::wstring& a, bool git) {
    const auto has = [&](const wchar_t* s) { return a.find(s) != std::wstring::npos; };
    if (git) {
        if (has(L"?")) return ICON_UNTRACKED;
        if (has(L"D")) return ICON_DELETE;
        if (has(L"A")) return ICON_ADD;
        if (has(L"R") || has(L"C")) return ICON_BRANCH;
        return ICON_EDIT;
    }
    if (has(L"delete")) return ICON_DELETE;
    if (has(L"add")) return ICON_ADD;
    if (has(L"branch") || has(L"integrate") || has(L"import")) return ICON_BRANCH;
    return ICON_EDIT;
}

std::wstring scGitState(const std::wstring& xy) {
    const auto has = [&](wchar_t ch) { return xy.find(ch) != std::wstring::npos; };
    if (has(L'?')) return L"untracked";
    if (has(L'U')) return L"conflict";
    if (has(L'D')) return L"deleted";
    if (has(L'A')) return L"added";
    if (has(L'R')) return L"renamed";
    if (has(L'C')) return L"copied";
    return L"modified";
}

// ---------------------------------------------------------------- files: one icon, one mark
//
// Wherever a file is listed (the folder view, the tabs, Changelists, Workspace
// Files, File History, the palette) it has the same icon: the one Windows has
// for its type, with a mark at the bottom right for its state in source
// control (see StatusIcon). The lists that asked source control themselves
// know the state; the others look it up in g_marks, which is read in the
// background: `git status` for a repository, `p4 opened` for a workspace.

int shellIcon(const std::wstring& p, bool dir, bool open);
void clRefreshSoon();

// The icons of every list: our own, drawn by the renderer as they are needed
// (no pictures are kept). Files get one for their type (drawFileTypeIcon),
// never the icon Windows has for it (which, for the files JustNotepad opens,
// is JustNotepad's); folders and drives get a drawing of a folder and of a
// drive. shellIcon gives a number for what is to be drawn: the trees keep it
// as an item's image, and paintFileIcon draws it.
// One size for a file's icon in every list: a little larger than Windows'
// small icons (20 pixels at 100%), so the type's label can be read.
int fileIconPx() { return MulDiv(20, g.dpi, 96); }

struct IconKind {
    int kind = 0;     // 0 a file of type `ext`, 1 a folder, 2 an open folder, 3 a drive
    std::wstring ext;
};
std::mutex g_iconsMu;
std::vector<IconKind> g_icons;  // shellIcon's numbers

void paintFileIcon(HDC dc, const RECT& box, int idx) {
    IconKind k;
    {
        std::lock_guard<std::mutex> lk(g_iconsMu);
        if (idx < 0 || idx >= (int)g_icons.size()) return;
        k = g_icons[(size_t)idx];
    }
    if (k.kind == 0) drawFileTypeIcon(dc, box, k.ext);
    else drawFolderIcon(dc, box, k.kind == 2, k.kind == 3, g.pal);
}

// A square `fileIconPx` across, `x` from the left of a row, in the middle of its height.
RECT scFileBox(const RECT& r, int x) {
    const int s = fileIconPx(), top = (r.top + r.bottom - s) / 2;
    return {r.left + x, top, r.left + x + s, top + s};
}

// The icon of the file's type in the square `box`, then its mark.
void drawFileIcon(HDC dc, const RECT& box, const std::wstring& path, StatusIcon mark) {
    if (box.right - box.left > 0) paintFileIcon(dc, box, shellIcon(path, false, false));
    if (mark != ICON_NONE && mark != ICON_FILE) drawStatusMark(dc, box, mark, g.pal);
}

struct MarkRepo {
    bool git = false;
    std::wstring root;  // lower case, no slash at the end: the repository's folder / the workspace's root
    std::wstring cwd;   // where git / p4 are run for it
    std::unordered_map<std::wstring, unsigned char> marks;  // file (full path, lower case) -> StatusIcon
    std::vector<std::wstring> newDirs;  // Git: folders untracked as a whole (lower case, ending in a backslash)
};

struct Marks {
    std::vector<MarkRepo> repos;
    std::unordered_map<std::wstring, int> dirs;  // folder (lower case) -> its repository; -1: none; -2: being found out
    std::vector<std::wstring> ask;               // folders to find out about
    bool reading = false, again = false;
    unsigned gen = 0;  // goes up when all of it is dropped: an answer from before is not taken
};
Marks g_marks;

struct MarksDone {
    unsigned gen = 0;
    std::vector<MarkRepo> repos;                     // every repository, read afresh
    std::vector<std::pair<std::wstring, int>> dirs;  // the folders asked about: index into repos, or -1
};

const UINT WM_APP_FILEMARKS = WM_APP + 64;
const UINT_PTR kTimerMarks = 26;

std::wstring markKey(std::wstring p) {
    for (wchar_t& ch : p)
        if (ch == L'/') ch = L'\\';
    if (!p.empty()) CharLowerBuffW(&p[0], (DWORD)p.size());
    return p;
}

// Whether folder `dir` is `root` or below it (both as markKey makes them).
bool marksBelow(const std::wstring& dir, const std::wstring& root) {
    if (root.empty() || dir.size() < root.size() || dir.compare(0, root.size(), root) != 0) return false;
    return dir.size() == root.size() || dir[root.size()] == L'\\';
}

// Off the UI thread: what is open or changed in one repository.
void marksRead(MarkRepo& r) {
    r.marks.clear();
    r.newDirs.clear();
    if (r.git) {
        // "XY path" per changed file (a rename is "XY old -> new"); a folder that is new as a whole ends in a slash.
        // --no-optional-locks: reading in the background must not hold up a git command the user runs meanwhile.
        const std::wstring tail = L" -c core.quotepath=off status --porcelain";
        RunResult st = runProcess(gitCmd() + L" --no-optional-locks" + tail, r.cwd, 30000, false, 8u << 20);
        if (st.started && !st.timedOut && st.exitCode != 0) st = runProcess(gitCmd() + tail, r.cwd, 30000, false, 8u << 20);  // a Git from before 2.15
        if (!st.started || st.timedOut || st.exitCode != 0) return;
        size_t pos = 0;
        while (pos < st.out.size()) {
            size_t e = st.out.find('\n', pos);
            if (e == std::string::npos) e = st.out.size();
            std::string line = st.out.substr(pos, e - pos);
            pos = e + 1;
            if (!line.empty() && line.back() == '\r') line.pop_back();
            if (line.size() < 4) continue;
            std::string path = line.substr(3);
            const size_t arrow = path.find(" -> ");
            if (arrow != std::string::npos) path = path.substr(arrow + 4);
            if (path.size() >= 2 && path.front() == '"' && path.back() == '"') path = path.substr(1, path.size() - 2);
            const std::wstring k = markKey(r.cwd + L"\\" + widenUtf8(path));
            if (k.back() == L'\\') r.newDirs.push_back(k);
            else r.marks[k] = (unsigned char)scActionIcon(widenUtf8(line.substr(0, 2)), true);
        }
        return;
    }
    const RunResult o = runProcess(p4Cmd(r.cwd) + L" -ztag opened", r.cwd, 30000, false, 8u << 20);
    if (!o.started || o.timedOut) return;
    for (const ZRec& rec : ztagRecords(o.out)) {
        // "//workspace/folder/file" is folder\file below the workspace's root.
        const std::wstring cf = widenUtf8(zget(rec, "clientFile"));
        const size_t cut = cf.size() > 2 ? cf.find(L'/', 2) : std::wstring::npos;
        if (cut == std::wstring::npos) continue;
        r.marks[markKey(r.root + L"\\" + cf.substr(cut + 1))] = (unsigned char)scActionIcon(widenUtf8(zget(rec, "action")), false);
    }
}

// Off the UI thread: the repository or workspace folder `dir` is in. False
// when there is none. `p4Away` is set once Perforce does not answer, and it
// is not asked again while it is.
bool marksFind(const std::wstring& dir, MarkRepo& r, bool& p4Away) {
    const VcsKind only = vcsConnection().only;
    if (only != VcsKind::Perforce) {
        for (std::wstring d = dir;;) {
            if (GetFileAttributesW((d + L"\\.git").c_str()) != INVALID_FILE_ATTRIBUTES) {
                r.git = true;
                r.cwd = d;
                r.root = markKey(d);
                return true;
            }
            const size_t i = d.find_last_of(L"\\/");
            if (i == std::wstring::npos || i < 2) break;
            d.resize(i);
        }
    }
    if (only == VcsKind::Git || p4Away || findP4().empty()) return false;
    const RunResult info = runProcess(p4CmdFind(dir) + L" -ztag info", dir, 6000, false, 1u << 16);
    const std::vector<std::string> name = ztagAll(info.out, "clientName"), root = ztagAll(info.out, "clientRoot");
    if (!info.started || info.timedOut || name.empty()) {
        p4Away = true;
        return false;
    }
    if (root.empty() || name[0] == "*unknown*") return false;
    std::wstring top = markKey(widenUtf8(root[0]));
    while (!top.empty() && top.back() == L'\\') top.pop_back();
    if (top.size() < 2 || !marksBelow(markKey(dir), top)) return false;
    r.git = false;
    r.root = top;
    r.cwd = dir;
    return true;
}

// Off the UI thread: finds out about the folders asked for, then reads every
// repository afresh. The answer goes to the editor's window.
void marksWork(HWND frame, unsigned gen, std::vector<MarkRepo> repos, const std::vector<std::wstring>& ask) {
    MarksDone* done = new MarksDone;
    done->gen = gen;
    bool p4Away = false;
    for (const std::wstring& dir : ask) {
        const std::wstring at = markKey(dir);
        int found = -1;
        for (size_t i = 0; i < repos.size() && found < 0; i++)
            if (marksBelow(at, repos[i].root)) found = (int)i;
        if (found < 0) {
            MarkRepo r;
            if (marksFind(dir, r, p4Away)) {
                for (size_t i = 0; i < repos.size() && found < 0; i++)
                    if (repos[i].git == r.git && repos[i].root == r.root) found = (int)i;
                if (found < 0) {
                    repos.push_back(r);
                    found = (int)repos.size() - 1;
                }
            }
        }
        done->dirs.push_back({at, found});
    }
    for (MarkRepo& r : repos) marksRead(r);
    done->repos = std::move(repos);
    if (!PostMessageW(frame, WM_APP_FILEMARKS, 0, (LPARAM)done)) delete done;
}

// The marks are read again, shortly: several reasons at once make one reading.
void marksRefreshSoon() {
    if (g.frame) SetTimer(g.frame, kTimerMarks, 400, nullptr);
}

// (kTimerMarks.) Starts a reading, unless one is under way: then another follows it.
void marksStart() {
    Marks& m = g_marks;
    if (m.reading) {
        m.again = true;
        return;
    }
    if (m.repos.empty() && m.ask.empty()) return;
    std::vector<MarkRepo> repos;
    for (const MarkRepo& r : m.repos) {
        MarkRepo c;
        c.git = r.git;
        c.root = r.root;
        c.cwd = r.cwd;
        repos.push_back(c);
    }
    std::vector<std::wstring> ask;
    ask.swap(m.ask);
    m.reading = true;
    m.again = false;
    const unsigned gen = m.gen;
    const HWND frame = g.frame;
    std::thread([frame, gen, repos, ask]() { marksWork(frame, gen, repos, ask); }).detach();
}

// (WM_APP_FILEMARKS.) A reading is in: the lists that show marks are drawn again.
void onFileMarks(MarksDone* raw) {
    std::unique_ptr<MarksDone> d(raw);
    Marks& m = g_marks;
    m.reading = false;
    if (d->gen == m.gen) {
        m.repos = std::move(d->repos);
        for (const auto& kv : d->dirs) m.dirs[kv.first] = kv.second;
        if (g_fv.tree) InvalidateRect(g_fv.tree, nullptr, FALSE);
        if (g_scriptsTree()) InvalidateRect(g_scriptsTree(), nullptr, FALSE);
        dockInvalidate();
    }
    if (m.again || !m.ask.empty()) marksRefreshSoon();
}

// Source control is reached differently now: nothing known holds any more.
void marksReset() {
    Marks& m = g_marks;
    m.gen++;
    m.repos.clear();
    m.dirs.clear();
    m.ask.clear();
    m.again = false;
    if (g_fv.tree) InvalidateRect(g_fv.tree, nullptr, FALSE);
    dockInvalidate();
}

// The repository a file on disk is in, as far as is known now (null: none, or not found out yet).
const MarkRepo* marksRepoOf(const std::wstring& path) {
    const Marks& m = g_marks;
    const std::wstring key = markKey(path);
    const size_t slash = key.find_last_of(L'\\');
    if (slash == std::wstring::npos) return nullptr;
    const std::wstring dir = key.substr(0, slash);
    for (const MarkRepo& r : m.repos)
        if (marksBelow(dir, r.root)) return &r;
    return nullptr;
}

// What a file on disk is under, as far as is known now. 1: Git; 2: Perforce; 0: neither; -1: not found out yet.
int marksKindOf(const std::wstring& path) {
    const Marks& m = g_marks;
    if (const MarkRepo* r = marksRepoOf(path)) return r->git ? 1 : 2;
    const std::wstring key = markKey(path);
    const size_t slash = key.find_last_of(L'\\');
    if (slash == std::wstring::npos) return 0;
    const auto it = m.dirs.find(key.substr(0, slash));
    return it != m.dirs.end() && it->second == -1 ? 0 : -1;
}

// The mark for a file anywhere on disk, from what is known now. A folder not
// seen before is found out about in the background, and the lists are drawn
// again when the answer is in.
StatusIcon fileMark(const std::wstring& path) {
    Marks& m = g_marks;
    if (path.size() < 4 || path[1] != L':') return ICON_NONE;
    const std::wstring key = markKey(path);
    const size_t slash = key.find_last_of(L'\\');
    if (slash == std::wstring::npos || slash < 2) return ICON_NONE;
    const std::wstring dir = key.substr(0, slash);
    auto it = m.dirs.find(dir);
    if (it == m.dirs.end()) {
        int found = -2;
        for (size_t i = 0; i < m.repos.size() && found < 0; i++)
            if (marksBelow(dir, m.repos[i].root)) found = (int)i;
        if (found < 0) {
            m.ask.push_back(path.substr(0, slash));
            marksRefreshSoon();
        }
        it = m.dirs.emplace(dir, found).first;
    }
    if (it->second < 0 || (size_t)it->second >= m.repos.size()) return ICON_NONE;
    const MarkRepo& r = m.repos[(size_t)it->second];
    const auto f = r.marks.find(key);
    if (f != r.marks.end()) return (StatusIcon)f->second;
    if (r.git) {
        for (const std::wstring& d : r.newDirs)
            if (key.compare(0, d.size(), d) == 0) return ICON_UNTRACKED;
        return ICON_NONE;
    }
    // Perforce, not checked out: read-only is how it should be; writable, it was changed (or made) behind Perforce's back.
    const DWORD a = GetFileAttributesW(path.c_str());
    return a != INVALID_FILE_ATTRIBUTES && !(a & (FILE_ATTRIBUTE_READONLY | FILE_ATTRIBUTE_DIRECTORY)) ? ICON_WRITABLE : ICON_NONE;
}

// The mark of an open file: its own query knows a check-out before the reading does.
StatusIcon docMark(const DocState* d) {
    if (!d || d->path.empty()) return ICON_NONE;
    if (d->vcs.kind == VcsKind::Perforce && d->vcs.opened) return scActionIcon(d->vcs.action, false);
    return fileMark(d->path);
}

// A tree that draws its own icons (the folder view, the scripts): the mark goes over the icon of the row just drawn.
void treeDrawMark(HWND tree, const NMTVCUSTOMDRAW* cd, const std::wstring& path) {
    const StatusIcon mark = fileMark(path);
    if (mark == ICON_NONE || mark == ICON_FILE) return;
    RECT tr;  // the text: the icon ends a little to the left of it
    if (!TreeView_GetItemRect(tree, (HTREEITEM)cd->nmcd.dwItemSpec, &tr, TRUE)) return;
    const int iw = fileIconPx(), ih = iw;  // (the size the trees draw icons at: UITVM_SETICONSIZE)
    const int right = tr.left - scPx(3), top = (tr.top + tr.bottom - ih) / 2;
    const RECT box = {right - iw, top, right, top + ih};
    drawStatusMark(cd->nmcd.hdc, box, mark, g.pal);
}

// What a tree answers to NM_CUSTOMDRAW so that treeDrawMark gets its turn
// after each row (`path`: the file of the row, empty when it is not a file).
LRESULT treeMarksDraw(HWND tree, NMHDR* h, const std::wstring& path) {
    const NMTVCUSTOMDRAW* cd = (const NMTVCUSTOMDRAW*)h;
    if (cd->nmcd.dwDrawStage == CDDS_PREPAINT) return CDRF_NOTIFYITEMDRAW;
    if (cd->nmcd.dwDrawStage == CDDS_ITEMPREPAINT) return CDRF_NOTIFYPOSTPAINT;
    if (cd->nmcd.dwDrawStage == CDDS_ITEMPOSTPAINT && !path.empty()) treeDrawMark(tree, cd, path);
    return CDRF_DODEFAULT;
}

// ---------------------------------------------------------------- Perforce: which changelist
//
// Checking a file out always asks where to: a box to type in over the list of
// the workspace's pending changelists (the default one first), which shows
// the ones that match what is typed. Up / Down choose, Enter takes, and the
// last line makes a new changelist (what was typed starts its description).

struct PickCl {
    std::wstring label;
    std::vector<ClList> lists;  // the default changelist first
    std::vector<int> shown;     // the rows: index into lists, -1 for "New changelist..."
    std::wstring picked;        // the answer: "default" or a number
    std::wstring typed;         // or a new one is wanted: what was in the box
    bool makeNew = false;
};

std::wstring g_lastChange;  // what was picked last: the list starts there the next time

std::wstring pickClText(HWND dlg) {
    HWND e = GetDlgItem(dlg, IDC_PICK_FIND);
    const int len = GetWindowTextLengthW(e);
    std::wstring text((size_t)len + 1, L'\0');
    GetWindowTextW(e, &text[0], len + 1);
    text.resize((size_t)len);
    return text;
}

// Fills the list with the changelists that match the box, best first.
// `select`: the id to start on ("" for the first row).
void pickClFill(HWND dlg, PickCl* d, const std::wstring& select) {
    HWND lb = GetDlgItem(dlg, IDC_PICK_LIST);
    const std::vector<std::wstring> words = scWords(lowerText(pickClText(dlg)));
    std::vector<std::pair<int, int>> hits;  // (how well it matches, which)
    for (size_t i = 0; i < d->lists.size(); i++) {
        const std::wstring t = lowerText(d->lists[i].title);
        int score = 0;
        bool ok = true;
        for (const std::wstring& w : words) {
            if (findNoCase(t, 0, w) != std::wstring::npos) {
                score += 1000;
                continue;
            }
            const int s = fuzzyScore(t, 0, w);
            if (s < 0) {
                ok = false;
                break;
            }
            score += s;
        }
        if (ok) hits.push_back({score, (int)i});
    }
    if (!words.empty())
        std::stable_sort(hits.begin(), hits.end(),
                         [](const std::pair<int, int>& a, const std::pair<int, int>& b) { return a.first > b.first; });
    d->shown.clear();
    for (const auto& h : hits) d->shown.push_back(h.second);
    d->shown.push_back(-1);
    SendMessageW(lb, WM_SETREDRAW, FALSE, 0);
    SendMessageW(lb, LB_RESETCONTENT, 0, 0);
    int sel = 0;
    for (size_t i = 0; i < d->shown.size(); i++) {
        const int li = d->shown[i];
        const std::wstring row = li < 0 ? std::wstring(L"New changelist...") : d->lists[(size_t)li].title;
        SendMessageW(lb, LB_ADDSTRING, 0, (LPARAM)row.c_str());
        if (li >= 0 && !select.empty() && d->lists[(size_t)li].id == select) sel = (int)i;
    }
    SendMessageW(lb, LB_SETCURSEL, (WPARAM)sel, 0);
    SendMessageW(lb, WM_SETREDRAW, TRUE, 0);
    InvalidateRect(lb, nullptr, TRUE);
}

// The box: the arrow keys move through the list below it.
LRESULT CALLBACK pickClEditProc(HWND e, UINT msg, WPARAM wp, LPARAM lp, UINT_PTR, DWORD_PTR) {
    if (msg == WM_KEYDOWN && (wp == VK_UP || wp == VK_DOWN || wp == VK_PRIOR || wp == VK_NEXT)) {
        HWND lb = GetDlgItem(GetParent(e), IDC_PICK_LIST);
        const int n = (int)SendMessageW(lb, LB_GETCOUNT, 0, 0), page = 8;
        int at = (int)SendMessageW(lb, LB_GETCURSEL, 0, 0);
        at += wp == VK_UP ? -1 : wp == VK_DOWN ? 1 : wp == VK_PRIOR ? -page : page;
        if (n > 0) SendMessageW(lb, LB_SETCURSEL, (WPARAM)std::clamp(at, 0, n - 1), 0);
        return 0;
    }
    if (msg == WM_NCDESTROY) RemoveWindowSubclass(e, pickClEditProc, 1);
    return DefSubclassProc(e, msg, wp, lp);
}

INT_PTR CALLBACK pickClProc(HWND dlg, UINT msg, WPARAM wp, LPARAM lp) {
    if (msg == WM_MEASUREITEM) {  // (asked while the list is being made, before WM_INITDIALOG)
        ((MEASUREITEMSTRUCT*)lp)->itemHeight = (UINT)scRowH();
        return TRUE;
    }
    if (msg == WM_DRAWITEM && ((const DRAWITEMSTRUCT*)lp)->CtlType == ODT_LISTBOX) {
        const DRAWITEMSTRUCT* di = (const DRAWITEMSTRUCT*)lp;
        const PickCl* d = (const PickCl*)GetWindowLongPtrW(dlg, DWLP_USER);
        HDC dc = di->hDC;
        const RECT rc = di->rcItem;
        const bool sel = (di->itemState & ODS_SELECTED) != 0;
        fillRect(dc, rc.left, rc.top, rc.right, rc.bottom, sel ? g.pal.selection : g.pal.bg);
        if (!d || di->itemID >= d->shown.size()) return TRUE;
        const int li = d->shown[di->itemID];
        HGDIOBJ of = SelectObject(dc, g.uiFont);
        SetBkMode(dc, TRANSPARENT);
        drawStatusIcon(dc, scIconBox(rc, scPx(6)), li < 0 ? ICON_ADD : ICON_CHANGELIST, g.pal);
        RECT r = {rc.left + scPx(28), rc.top, rc.right - scPx(8), rc.bottom};
        if (li < 0) {
            scText(dc, r, L"New changelist...", g.pal.fg);
        } else {
            const ClList& l = d->lists[(size_t)li];
            const std::wstring count = std::to_wstring(l.files.size()) + (l.files.size() == 1 ? L" file" : L" files");
            r.right -= scText(dc, r, count, g.pal.dim, DT_RIGHT) + scPx(8);
            scText(dc, r, l.title, g.pal.fg);
        }
        SelectObject(dc, of);
        return TRUE;
    }
    if (INT_PTR br = dialogTheme(dlg, msg, wp, lp)) return br;
    switch (msg) {
    case WM_INITDIALOG: {
        SetWindowLongPtrW(dlg, DWLP_USER, lp);
        PickCl* d = (PickCl*)lp;
        SetDlgItemTextW(dlg, IDC_PICK_LABEL, d->label.c_str());
        SetWindowSubclass(GetDlgItem(dlg, IDC_PICK_FIND), pickClEditProc, 1, 0);
        pickClFill(dlg, d, g_lastChange);
        return TRUE;  // the keys start in the box
    }
    case WM_COMMAND: {
        PickCl* d = (PickCl*)GetWindowLongPtrW(dlg, DWLP_USER);
        if (!d) break;
        if (LOWORD(wp) == IDC_PICK_FIND && HIWORD(wp) == EN_CHANGE) {
            pickClFill(dlg, d, std::wstring());
            return TRUE;
        }
        if (LOWORD(wp) == IDOK || (LOWORD(wp) == IDC_PICK_LIST && HIWORD(wp) == LBN_DBLCLK)) {
            const int at = (int)SendDlgItemMessageW(dlg, IDC_PICK_LIST, LB_GETCURSEL, 0, 0);
            if (at < 0 || at >= (int)d->shown.size()) return TRUE;
            const int li = d->shown[(size_t)at];
            if (li < 0) {
                d->makeNew = true;
                d->typed = pickClText(dlg);
            } else {
                d->picked = d->lists[(size_t)li].id;
            }
            EndDialog(dlg, 1);
            return TRUE;
        }
        if (LOWORD(wp) == IDCANCEL) {
            EndDialog(dlg, 0);
            return TRUE;
        }
        break;
    }
    }
    return FALSE;
}

// Asks which pending changelist of the workspace `cwd` is in: "default", a
// number, or "" when the question was cancelled. `label` says what for.
std::wstring pickChangelist(HWND owner, const std::wstring& cwd, const std::wstring& label) {
    PickCl d;
    d.label = label;
    {
        ClData data = awaitWork(L"Waiting for Perforce", [&]() { return clRead(false, std::wstring(), cwd); });
        d.lists = std::move(data.lists);
    }
    if (DialogBoxParamW(g.inst, MAKEINTRESOURCEW(IDD_PICKCL), owner, pickClProc, (LPARAM)&d) != 1) return std::wstring();
    if (d.makeNew) {
        std::wstring desc = d.typed;
        if (!inputBox(owner, L"New Changelist", L"Description:", desc) || desc.empty()) return std::wstring();
        d.picked = clNewChangelist(owner, desc, cwd);
        if (d.picked.empty()) return std::wstring();
        clRefreshSoon();  // the Changelists panel has one more to show
    }
    g_lastChange = d.picked;
    return d.picked;
}

// " -c 1234" for a command that opens files; nothing for the default changelist (where they go anyway).
std::wstring p4Into(const std::wstring& change) {
    return change.empty() || change == L"default" ? std::wstring() : L" -c " + change;
}

// Perforce: puts files into changelist `change`, whatever state they are in
// (as Reconcile would, and more): the depot's files are checked out into it
// (changed or not), those deleted from the disk are marked for delete in it,
// files open in another changelist move to it, and files the depot does not
// have are added to it.
bool p4OpenInto(HWND owner, const std::vector<std::wstring>& paths, const std::wstring& change, const std::wstring& cwd) {
    std::vector<std::wstring> edit, add, reopen, del;
    std::unordered_map<std::wstring, bool> gone;  // markKey -> not on disk
    for (size_t i = 0; i < paths.size(); i += 40) {
        std::wstring cmd = p4Cmd(cwd) + L" -ztag fstat";
        std::vector<std::wstring> batch;
        for (size_t k = i; k < paths.size() && k < i + 40; k++) {
            const DWORD a = GetFileAttributesW(paths[k].c_str());
            if (a != INVALID_FILE_ATTRIBUTES && (a & FILE_ATTRIBUTE_DIRECTORY)) continue;
            gone[markKey(paths[k])] = a == INVALID_FILE_ATTRIBUTES;
            batch.push_back(paths[k]);
            cmd += L" " + quoted(paths[k]);
        }
        if (batch.empty()) continue;
        const RunResult r = runAwait(cmd, cwd, 30000, false, 4u << 20);
        if (!r.started || r.timedOut) {
            msgBox(owner, L"Perforce did not answer.\n\nMake sure p4 is installed and the server can be reached.", kAppName,
                   MB_OK | MB_ICONERROR);
            return false;
        }
        std::unordered_map<std::wstring, int> state;  // 1: in the workspace, not open; 2: open in `change`; 3: open elsewhere
        for (const ZRec& rec : ztagRecords(r.out)) {
            const std::wstring local = markKey(widenUtf8(zget(rec, "clientFile")));
            if (local.empty()) continue;
            if (!zget(rec, "action").empty()) state[local] = widenUtf8(zget(rec, "change")) == change ? 2 : 3;
            else if (!zget(rec, "haveRev").empty()) state[local] = 1;
        }
        for (const std::wstring& p : batch) {
            const auto it = state.find(markKey(p));
            const bool missing = gone[markKey(p)];
            if (it == state.end()) {
                if (!missing) add.push_back(p);  // (not the depot's, and not on disk: nothing to do)
            } else if (it->second == 1) {
                (missing ? del : edit).push_back(p);
            } else if (it->second == 3) {
                reopen.push_back(p);
            }
        }
    }
    bool ok = true;
    if (!reopen.empty()) ok = clRunOn(owner, p4Cmd(cwd) + L" reopen -c " + change, reopen, cwd) && ok;
    if (!del.empty()) ok = clRunOn(owner, p4Cmd(cwd) + L" delete" + p4Into(change), del, cwd) && ok;
    if (!edit.empty()) ok = clRunOn(owner, p4Cmd(cwd) + L" edit" + p4Into(change), edit, cwd) && ok;
    if (!add.empty()) ok = clRunOn(owner, p4Cmd(cwd) + L" add" + p4Into(change), add, cwd) && ok;
    return ok;
}

// Opens the files a source-control window asked for, as tabs; the first of
// them comes to the front.
void openPicked(std::vector<std::wstring>& paths) {
    DocState* first = nullptr;
    for (const std::wstring& p : paths) {
        if (GetFileAttributesW(p.c_str()) == INVALID_FILE_ATTRIBUTES) continue;  // deleted files have nothing to open
        if (openInTab(p) && !first) first = g.d;
    }
    if (first && tabIndex(first) >= 0) activateTab(tabIndex(first));
    paths.clear();
}

void scToFront(HWND w) {
    if (IsIconic(w)) ShowWindow(w, SW_RESTORE);
    else ShowWindow(w, SW_SHOW);
    SetForegroundWindow(w);
}

// To the editor: its window in front, the keys in the text.
void scToEditor() {
    scToFront(g.frame);
    SetFocus(g.view);
}

// Opens files in the editor and goes there. Asks first when they are many.
// Every list of files works the same way: a click opens the file in the
// editor while the list keeps the keys (as VS Code's preview), a double click
// opens it with the program Windows has for it (as Explorer), Enter opens the
// selected ones in the editor. Ctrl / Shift clicks only pick.
void openWithDefault(const std::wstring& path) {
    if (path.empty() || GetFileAttributesW(path.c_str()) == INVALID_FILE_ATTRIBUTES) {
        MessageBeep(MB_OK);
        return;
    }
    const std::wstring dir = dirOf(path);
    SHELLEXECUTEINFOW sei = {sizeof(sei)};
    sei.hwnd = g.frame;
    sei.lpFile = path.c_str();
    sei.lpDirectory = dir.c_str();
    sei.nShow = SW_SHOWNORMAL;
    if (!ShellExecuteExW(&sei) && GetLastError() == ERROR_NO_ASSOCIATION) {  // no program for it: Windows asks which
        sei.lpVerb = L"openas";
        ShellExecuteExW(&sei);
    }
}

void scPreview(HWND list, const std::wstring& path) {
    if (path.empty() || GetFileAttributesW(path.c_str()) == INVALID_FILE_ATTRIBUTES) return;
    if (!openInTab(path)) return;
    if (list && IsWindowVisible(list)) SetFocus(list);
}

bool pickingClick() { return GetKeyState(VK_CONTROL) < 0 || GetKeyState(VK_SHIFT) < 0; }

void scOpenFiles(HWND owner, std::vector<std::wstring>& paths) {
    if (paths.empty()) return;
    if (paths.size() > 30 &&
        msgBox(owner, (L"Open " + std::to_wstring(paths.size()) + L" files as tabs?").c_str(), kAppName, MB_OKCANCEL | MB_ICONQUESTION) != IDOK)
        return;
    openPicked(paths);
    scToEditor();
}

void scShowInExplorer(HWND owner, const std::wstring& path) {
    if (path.empty()) return;
    ShellExecuteW(owner, L"open", L"explorer.exe", (L"/select,\"" + path + L"\"").c_str(), nullptr, SW_SHOWNORMAL);
}

void scCopyPaths(const std::vector<std::wstring>& paths) {
    std::wstring all;
    for (const std::wstring& p : paths) {
        if (!all.empty()) all += L"\r\n";
        all += p;
    }
    if (!all.empty()) setClipboard(all, false);
}

// Files were checked out, reverted, submitted ...: the tabs take a fresh look.
void scTabsChanged() {
    refreshAllTabsVcs();
    marksRefreshSoon();
    PostMessageW(g.frame, WM_APP_DISKCHECK, 0, 0);
}

// Creates a panel's window: a child of the editor's window until the docking puts it in its group.
HWND scCreate(const wchar_t* cls) {
    return CreateWindowExW(0, cls, L"", WS_CHILD | WS_CLIPCHILDREN | WS_CLIPSIBLINGS, 0, 0, 0, 0, g.frame, nullptr, g.inst, nullptr);
}

// Closes a panel: its window goes, and the docking closes the gap.
void scClose(HWND w) {
    if (!w) return;
    const bool hadFocus = GetFocus() == w || IsChild(w, GetFocus());
    DestroyWindow(w);
    layoutFrame();
    if (hadFocus) SetFocus(g.view);
}

// What every one of the panels does the same way. True when `res` is the answer.
bool scCommon(HWND w, UINT msg, WPARAM wp, LPARAM lp, LRESULT& res) {
    switch (msg) {
    case WM_MEASUREITEM: {  // the rows of the lists
        MEASUREITEMSTRUCT* mi = (MEASUREITEMSTRUCT*)lp;
        mi->itemHeight = (UINT)scRowH();
        res = TRUE;
        return true;
    }
    case WM_ERASEBKGND:
        res = 1;
        return true;
    case WM_CTLCOLOREDIT:
    case WM_CTLCOLORSTATIC:  // a read-only text box asks as a static
        res = (LRESULT)themeCtlColor(WM_CTLCOLOREDIT, wp, g.pal);
        return true;
    case WM_CLOSE:
        scClose(w);
        res = 0;
        return true;
    }
    return false;
}

// ---------------------------------------------------------------- Changelists
//
// The pending changelists as a tree, each with its files (Git: the changed
// and the untracked files). Files are dragged from one changelist onto
// another, as in P4V; everything else is in the right-click menu.

std::vector<std::wstring> g_clWords;  // what the filter box holds: lower case
ULONGLONG g_clLoaded = 0;             // when the lists were last read
std::atomic<unsigned> g_clGen{0};     // counts the readings: a result that is not the latest is dropped
bool g_clReading = false;             // a reading is under way in the background
bool g_clFirst = false;               // the first reading for the panel: it starts on the file's changelist
int g_clBusy = 0;                     // a menu or a question is open: the lists must not change under it
struct ClBusy {
    ClBusy() { g_clBusy++; }
    ~ClBusy() { g_clBusy--; }
};

HWND clTree(HWND w) { return GetDlgItem(w, IDC_CL_FILES); }

bool clCollapsed(const std::wstring& id) {
    return std::find(g_cl.opened.begin(), g_cl.opened.end(), id) == g_cl.opened.end();
}
// While a filter is on, every changelist is open: what matches has to be seen.
bool clFolded(const std::wstring& id) { return g_clWords.empty() && clCollapsed(id); }

bool clFileShown(const ClFile& f) { return scPathHas(f.name, g_clWords); }

// The selected lines of the tree, top to bottom.
std::vector<int> clSelectedRows(HWND w) {
    std::vector<int> v;
    HWND t = clTree(w);
    for (int i = ListView_GetNextItem(t, -1, LVNI_SELECTED); i >= 0; i = ListView_GetNextItem(t, i, LVNI_SELECTED))
        if (i < (int)g_cl.rows.size()) v.push_back(i);
    return v;
}

// The files the selection stands for, as (list, file): the selected files,
// and every file of a selected changelist (folded or not), as in P4V. With a
// filter on, a changelist stands for its files that match.
std::vector<std::pair<int, int>> clPickedFiles(HWND w) {
    const ClState& c = g_cl;
    std::vector<std::pair<int, int>> v;
    std::vector<char> whole(c.lists.size(), 0);
    const std::vector<int> sel = clSelectedRows(w);
    for (int r : sel) {
        const ClRow& row = c.rows[(size_t)r];
        if (row.file < 0) whole[(size_t)row.list] = 1;
    }
    for (size_t i = 0; i < c.lists.size(); i++)
        if (whole[i])
            for (size_t f = 0; f < c.lists[i].files.size(); f++)
                if (clFileShown(c.lists[i].files[f])) v.push_back({(int)i, (int)f});
    for (int r : sel) {
        const ClRow& row = c.rows[(size_t)r];
        if (row.file >= 0 && !whole[(size_t)row.list]) v.push_back({row.list, row.file});
    }
    return v;
}

// The changelist the focus is in: the focused line's, else the first
// selected line's. -1 when there is none.
int clFocusList(HWND w) {
    HWND t = clTree(w);
    int r = ListView_GetNextItem(t, -1, LVNI_FOCUSED);
    if (r < 0) r = ListView_GetNextItem(t, -1, LVNI_SELECTED);
    return r >= 0 && r < (int)g_cl.rows.size() ? g_cl.rows[(size_t)r].list : -1;
}

void clStatus(HWND w) {
    const RECT r = scStatusRect(w);
    InvalidateRect(w, &r, FALSE);
}

// Shows what clLoad read as a tree: each changelist, and under it (unless it
// is folded) its files. `focusList`, if given, gets the selection.
// The table's columns for the rows as they are and the list's width: the
// name as wide as the widest (at most 40%), the action as wide as the widest,
// the changelist (searching) as wide as the widest (at most 30%), the folder
// gets the rest.
std::wstring clActionText(const ClFile& f) { return g_cl.git ? scGitState(f.action) : f.action; }

// A changelist's row in the table: its number (Perforce; "default") and its description.
void clListParts(const ClList& l, std::wstring& change, std::wstring& desc) {
    change.clear();
    desc = l.title;
    if (g_cl.git) return;
    if (l.id == L"default") {
        change = L"default";
        return;
    }
    change = l.id;
    if (desc.compare(0, l.id.size(), l.id) == 0) {
        desc = desc.substr(l.id.size());
        while (!desc.empty() && desc[0] == L' ') desc.erase(0, 1);
    }
}

std::wstring clCountText(const ClList& l) {
    size_t shown = 0;
    for (const ClFile& f : l.files)
        if (clFileShown(f)) shown++;
    std::wstring count = std::to_wstring(shown);
    if (shown != l.files.size()) count += L" of " + std::to_wstring(l.files.size());
    return count + (l.files.size() == 1 ? L" file" : L" files");
}

// The table's columns, from everything there is to show (not only the rows
// open now, so that they do not move as changelists are opened and closed):
//   changelists:  [fold, icon] Change | Description      |        | Files
//   their files:          [icon]      | Name             | Folder | Action
//   searching:    [icon] Name | Folder | Changelist | Action
// Every column as wide as its widest entry (the long ones capped), the
// folder gets what is left.
void clColumns(HWND w) {
    ClState& c = g_cl;
    HWND t = clTree(w);
    RECT rc;
    GetClientRect(t, &rc);
    const int W = rc.right, pad = scPx(16);
    HDC dc = GetDC(t);
    HGDIOBJ of = SelectObject(dc, g.uiFont);
    auto width = [&](const std::wstring& s) {
        SIZE sz = {};
        GetTextExtentPoint32W(dc, s.c_str(), (int)s.size(), &sz);
        return (int)sz.cx;
    };
    int changeW = width(L"Change"), nameW = width(c.flat ? L"Name" : L"Description"), actW = width(c.git ? L"State" : L"Action"),
        listW = width(L"Changelist");
    for (const ClList& l : c.lists) {
        std::wstring change, desc;
        clListParts(l, change, desc);
        changeW = std::max(changeW, width(change));
        if (c.flat) listW = std::max(listW, width(l.title));
        actW = std::max(actW, width(clCountText(l)));
        for (const ClFile& f : l.files) {
            if (c.flat && !clFileShown(f)) continue;
            const size_t cut = f.name.find_last_of(L"\\/");
            nameW = std::max(nameW, width(cut == std::wstring::npos ? f.name : f.name.substr(cut + 1)));
            actW = std::max(actW, width(clActionText(f)));
        }
    }
    SelectObject(dc, scBold());
    if (!c.flat)
        for (const ClList& l : c.lists) {
            std::wstring change, desc;
            clListParts(l, change, desc);
            nameW = std::max(nameW, std::min(width(desc), W * 35 / 100));
        }
    SelectObject(dc, of);
    ReleaseDC(t, dc);
    c.right = W;
    c.xAct = std::max(scPx(120), W - actW - scPx(10));
    if (c.flat) {
        c.xChange = c.xName = scPx(32);
        c.xList = std::max(c.xName, c.xAct - std::min(listW + pad, W * 30 / 100));
    } else {
        c.xChange = scPx(46);
        c.xName = c.xChange + (c.git ? 0 : changeW + pad);
        c.xList = c.xAct;
    }
    c.xFolder = std::min(c.xName + std::min(nameW + pad, W * 45 / 100), c.xList);
}

void clFill(HWND w, int focusList = -1) {
    ClState& c = g_cl;
    // What the box holds is the filter, always (it stays when the lists are read again or kept ones come back).
    if (g_clBar.edit) g_clWords = scWords(lowerText(editText(g_clBar.edit)));
    HWND t = clTree(w);
    g_clFilling = true;
    SendMessageW(t, WM_SETREDRAW, FALSE, 0);
    ListView_DeleteAllItems(t);
    c.rows.clear();
    int focusRow = -1;
    size_t matches = 0;
    c.flat = !g_clWords.empty();
    if (c.flat) {
        // Searching: one flat list of the files that match, the changelist each is in as a column.
        for (size_t i = 0; i < c.lists.size(); i++) {
            const ClList& l = c.lists[i];
            for (size_t f = 0; f < l.files.size(); f++) {
                if (!clFileShown(l.files[f])) continue;
                LVITEMW fi = {};
                fi.mask = LVIF_TEXT;
                fi.iItem = (int)c.rows.size();
                fi.pszText = (LPWSTR)l.files[f].name.c_str();
                ListView_InsertItem(t, &fi);
                c.rows.push_back({(int)i, (int)f});
                matches++;
            }
        }
        if (!c.rows.empty()) {
            focusRow = 0;  // the first match, ready for Enter
            ListView_SetItemState(t, 0, LVIS_SELECTED | LVIS_FOCUSED, LVIS_SELECTED | LVIS_FOCUSED);
        }
        focusRow = -1;
    }
    for (size_t i = 0; i < c.lists.size() && !c.flat; i++) {
        const ClList& l = c.lists[i];
        std::vector<int> shown;
        for (size_t f = 0; f < l.files.size(); f++)
            if (clFileShown(l.files[f])) shown.push_back((int)f);
        if (!g_clWords.empty() && shown.empty()) continue;  // nothing in it matches the filter
        matches += shown.size();
        if ((int)i == focusList) focusRow = (int)c.rows.size();
        LVITEMW it = {};
        it.mask = LVIF_TEXT;
        it.iItem = (int)c.rows.size();
        it.pszText = (LPWSTR)l.title.c_str();
        ListView_InsertItem(t, &it);
        c.rows.push_back({(int)i, -1});
        if (clFolded(l.id)) continue;
        for (int f : shown) {
            LVITEMW fi = {};
            fi.mask = LVIF_TEXT;
            fi.iItem = (int)c.rows.size();
            fi.pszText = (LPWSTR)l.files[(size_t)f].name.c_str();
            ListView_InsertItem(t, &fi);
            c.rows.push_back({(int)i, f});
        }
    }
    if (focusRow >= 0) {
        ListView_SetItemState(t, focusRow, LVIS_SELECTED | LVIS_FOCUSED, LVIS_SELECTED | LVIS_FOCUSED);
        ListView_EnsureVisible(t, focusRow, FALSE);
    }
    clColumns(w);
    SendMessageW(t, WM_SETREDRAW, TRUE, 0);
    InvalidateRect(t, nullptr, TRUE);
    InvalidateRect(w, nullptr, FALSE);  // (the column heads)
    g_clFilling = false;
    g_clBar.status = g_clWords.empty() ? std::wstring() : matches ? std::to_wstring(matches) : std::wstring(L"No results");
    g_clBar.noMatch = !g_clWords.empty() && matches == 0;
    if (g_clBar.wnd) InvalidateRect(g_clBar.wnd, nullptr, FALSE);
    clStatus(w);
}

// A row by name, so that the selection survives reading the lists again: the
// changelist's id and the file's name ("" for the changelist's own row).
typedef std::pair<std::wstring, std::wstring> ClKey;
ClKey clRowKey(const ClRow& row) {
    const ClList& l = g_cl.lists[(size_t)row.list];
    return ClKey(l.id, row.file < 0 ? std::wstring() : l.files[(size_t)row.file].name);
}

std::vector<ClKey> clSelectionKeys(HWND w) {
    std::vector<ClKey> keys;
    for (int r : clSelectedRows(w)) keys.push_back(clRowKey(g_cl.rows[(size_t)r]));
    std::sort(keys.begin(), keys.end());
    return keys;
}

void clSelectKeys(HWND w, const std::vector<ClKey>& keys) {
    if (keys.empty()) return;
    HWND t = clTree(w);
    g_clFilling = true;
    bool first = true;
    for (size_t r = 0; r < g_cl.rows.size(); r++) {
        if (!std::binary_search(keys.begin(), keys.end(), clRowKey(g_cl.rows[r]))) continue;
        const UINT st = LVIS_SELECTED | (first ? LVIS_FOCUSED : 0);
        ListView_SetItemState(t, (int)r, st, st);
        first = false;
    }
    g_clFilling = false;
}

// Shows lists that were just read, keeping the place: the changelist
// `focusId` selected, or the selection (`keys`) and the part of the tree that
// was in view (`top`, `page`).
void clShown(HWND w, const std::vector<ClKey>& keys, const std::wstring& focusId, int top, int page) {
    ClState& c = g_cl;
    HWND t = clTree(w);
    g_clLoaded = GetTickCount64();
    int focus = -1;
    for (size_t i = 0; i < c.lists.size(); i++)
        if (!focusId.empty() && c.lists[i].id == focusId) focus = (int)i;
    clFill(w, focus);
    if (focus >= 0) return;
    clSelectKeys(w, keys);
    const int n = ListView_GetItemCount(t);
    if (n > 0) ListView_EnsureVisible(t, std::min(n - 1, top + std::max(0, page - 1)), FALSE);
}

// Reads everything again (waiting for it) and shows it.
void clReload(HWND w, const std::wstring& focusId = std::wstring()) {
    HWND t = clTree(w);
    const int top = ListView_GetTopIndex(t), page = ListView_GetCountPerPage(t);
    const std::vector<ClKey> keys = clSelectionKeys(w);
    ++g_clGen;  // whatever is being read in the background is older than this
    clLoad();
    clShown(w, keys, focusId, top, page);
}

void clReadThread(HWND w, unsigned gen, bool git, std::wstring top, std::wstring cwd) {
    ClData* d = new ClData(clRead(git, top, cwd));
    d->gen = gen;
    if (!PostMessageW(w, WM_APP_CLDATA, 0, (LPARAM)d)) delete d;
}

// Reads the lists again in the background and shows them when they arrive
// (WM_APP_CLDATA): something was checked out, saved or reverted in the
// editor, or the panel is looked at again after a while.
void clRefreshSoon() {
    HWND w = g_clWnd;
    if (!w || g_clBusy || g_clReading || g_cl.dragging || GetTickCount64() - g_clLoaded < 2000) return;
    g_clReading = true;
    spinKick();
    const unsigned gen = ++g_clGen;
    std::thread(clReadThread, w, gen, g_cl.git, g_cl.top, g_cl.cwd).detach();
}

// Folds or unfolds a changelist: `want` 1 folds, 0 unfolds, -1 toggles.
void clFold(HWND w, int list, int want) {
    ClState& c = g_cl;
    if (list < 0 || list >= (int)c.lists.size() || !g_clWords.empty()) return;
    const std::wstring id = c.lists[(size_t)list].id;
    const bool folded = clCollapsed(id), fold = want < 0 ? !folded : want == 1;
    if (fold == folded) return;
    if (fold) c.opened.erase(std::remove(c.opened.begin(), c.opened.end(), id), c.opened.end());
    else c.opened.push_back(id);
    clFill(w, list);
}

void clFoldAll(HWND w, bool fold) {
    ClState& c = g_cl;
    c.opened.clear();
    if (!fold)
        for (const ClList& l : c.lists) c.opened.push_back(l.id);
    clFill(w, clFocusList(w));
}

// Moves the picked files into the changelist `target`. Perforce: p4 reopen.
// Git: untracked files are added (nothing else can move).
void clMoveTo(HWND w, const std::vector<std::pair<int, int>>& files, const std::wstring& target) {
    ClState& c = g_cl;
    std::vector<std::wstring> names;
    for (const auto& f : files) {
        if (f.first < 0 || f.first >= (int)c.lists.size()) continue;
        const ClList& l = c.lists[(size_t)f.first];
        if (l.id == target || f.second < 0 || f.second >= (int)l.files.size()) continue;  // already there
        if (c.git && l.id != L"untracked") continue;
        names.push_back(l.files[(size_t)f.second].name);
    }
    if (names.empty()) return;
    if (c.git) clRunOn(w, gitCmd() + L" add --", names, c.top);
    else clRunOn(w, p4Cmd(g_cl.cwd) + L" reopen -c " + target, names, L"");
    scTabsChanged();
    clReload(w, target);  // and show where they went
}

// Files from another panel (as paths on disk) go into changelist `target`:
// Perforce checks out the depot's files into it, adds the new ones to it and
// moves there the ones open elsewhere. Git stages them.
void walkDisk(const std::wstring& root, std::vector<std::string>& paths, std::wstring& note, size_t max,
              bool (*keep)(const wchar_t* name));
std::wstring joinPath(const std::wstring& dir, const std::wstring& name);

void wsMarkOpened(const std::vector<std::wstring>& paths, const std::wstring& change);

void clTakeFiles(HWND w, const std::vector<std::wstring>& given, const std::wstring& target) {
    ClState& c = g_cl;
    // A folder stands for every file under it (found on disk, in the background).
    std::vector<std::wstring> paths;
    for (const std::wstring& p : given) {
        const DWORD a = GetFileAttributesW(p.c_str());
        if (a == INVALID_FILE_ATTRIBUTES || !(a & FILE_ATTRIBUTE_DIRECTORY)) {  // (a file deleted from the disk: marked for delete)
            paths.push_back(p);
            continue;
        }
        const std::vector<std::wstring> under = awaitWork(L"Looking for files", [p]() {
            std::vector<std::string> rel;
            std::wstring note;
            walkDisk(p, rel, note, 200000, nullptr);
            std::vector<std::wstring> out;
            out.reserve(rel.size());
            for (const std::string& r : rel) out.push_back(joinPath(p, widenUtf8(r)));
            return out;
        });
        paths.insert(paths.end(), under.begin(), under.end());
    }
    if (paths.empty()) return;
    if (paths.size() > 200 &&
        msgBox(w, (L"Put " + std::to_wstring(paths.size()) + L" files into this changelist?").c_str(), kAppName,
               MB_OKCANCEL | MB_ICONQUESTION) != IDOK)
        return;
    const ClBusy busy;
    if (c.git) clRunOn(w, gitCmd() + L" add --", paths, c.top);
    else p4OpenInto(w, paths, target, dirOf(paths[0]));
    wsMarkOpened(paths, target);  // Workspace Files shows them in the changelist now
    scTabsChanged();
    clReload(w, target);  // and show where they went
}

// Where the picked files are on disk. Perforce has to be asked, a batch at a time.
std::vector<std::wstring> clLocalPaths(const std::vector<std::pair<int, int>>& picked) {
    ClState& c = g_cl;
    std::vector<ClFile*> files;
    for (const auto& f : picked) files.push_back(&c.lists[(size_t)f.first].files[(size_t)f.second]);
    if (!c.git) {
        std::vector<ClFile*> ask;  // (those asked about before are known: a click on a file is quick the second time)
        for (ClFile* f : files)
            if (f->local.empty()) ask.push_back(f);
        HCURSOR old = GetCursor();
        for (size_t i = 0; i < ask.size(); i += 40) {
            std::wstring cmd = p4Cmd(g_cl.cwd) + L" -ztag where";
            size_t n = 0;
            for (size_t k = i; k < ask.size() && k < i + 40; k++, n++) cmd += L" " + quoted(ask[k]->name);
            const std::vector<std::string> paths = ztagAll(clOut(cmd), "path");
            if (paths.size() != n) continue;  // a file the workspace does not map: left out
            for (size_t k = 0; k < n; k++) ask[i + k]->local = widenUtf8(paths[k]);
        }
        SetCursor(old);
    }
    std::vector<std::wstring> out;
    for (const ClFile* f : files)
        if (!f->local.empty()) out.push_back(f->local);
    return out;
}

void clOpen(HWND w) {
    const ClBusy busy;
    std::vector<std::wstring> paths = clLocalPaths(clPickedFiles(w));
    scOpenFiles(w, paths);
}

void clMoveNew(HWND w, const std::vector<std::pair<int, int>>& files) {
    const ClBusy busy;
    std::wstring desc;
    if (!inputBox(w, L"New Changelist", L"Description:", desc) || desc.empty()) return;
    const std::wstring target = clNewChangelist(w, desc);
    if (target.empty()) return;
    if (files.empty()) clReload(w, target);
    else clMoveTo(w, files, target);
}

void clRevert(HWND w) {
    const ClBusy busy;
    ClState& c = g_cl;
    std::vector<std::wstring> names;
    for (const auto& f : clPickedFiles(w)) {
        const ClList& l = c.lists[(size_t)f.first];
        if (c.git && l.id == L"untracked") continue;  // nothing to go back to
        names.push_back(l.files[(size_t)f.second].name);
    }
    if (names.empty()) return;
    std::wstring msg = L"Revert " + (names.size() == 1 ? names[0] : std::to_wstring(names.size()) + L" files") + L"?\n\n";
    msg += names.size() == 1 ? L"Every change to it is discarded" : L"Every change to them is discarded";
    msg += c.git ? L"." : L" and the files are no longer checked out.";
    msg += L"\n\nThis cannot be undone.";
    if (msgBox(w, msg.c_str(), kAppName, MB_YESNO | MB_ICONWARNING | MB_DEFBUTTON2) != IDYES) return;
    if (c.git) clRunOn(w, gitCmd() + L" checkout HEAD --", names, c.top);
    else clRunOn(w, p4Cmd(g_cl.cwd) + L" revert", names, L"");
    scTabsChanged();
    clReload(w);
}

// Submitting goes through the editor's Submit window, which works from the
// file in front: that has to be a file of this workspace / repository.
bool clFront(HWND w) {
    const ClState& c = g_cl;
    const auto fits = [&](const DocState* d) -> bool {
        if (d->path.empty() || d->vcs.toolMissing) return false;
        if (!c.git) return d->vcs.kind == VcsKind::Perforce;
        return d->vcs.kind == VcsKind::Git && d->path.size() > c.top.size() &&
               _wcsnicmp(d->path.c_str(), c.top.c_str(), c.top.size()) == 0;
    };
    if (fits(g.d)) return true;
    for (size_t i = 0; i < g.tabs.size(); i++)
        if (fits(g.tabs[i].get())) {
            activateTab((int)i);
            return true;
        }
    msgBox(w, c.git ? L"Open a file of this repository in the editor first." : L"Open a file of this workspace in the editor first.",
           kAppName, MB_OK | MB_ICONINFORMATION);
    return false;
}

// Submit (Perforce: the changelist the focus is in) or commit (Git): tick the
// files, write the description.
void clSubmit(HWND w) {
    const ClBusy busy;
    ClState& c = g_cl;
    const int li = clFocusList(w);
    if (li < 0 || c.lists[(size_t)li].files.empty() || (c.git && c.lists[(size_t)li].id == L"untracked")) return;
    if (!clFront(w)) return;
    // What goes in is what is on disk.
    int unsaved = 0;
    for (auto& t : g.tabs)
        if (t.get() != g.d && !t->path.empty() && t->doc.modified()) unsaved++;
    if (unsaved) {
        std::wstring msg = std::to_wstring(unsaved) + (unsaved == 1 ? L" other open file has" : L" other open files have") +
                           L" unsaved changes. Files are submitted as they are on disk.\n\nContinue?";
        if (msgBox(w, msg.c_str(), kAppName, MB_OKCANCEL | MB_ICONWARNING) != IDOK) return;
    }
    const std::wstring id = c.lists[(size_t)li].id;
    if (vcsSubmit(w, c.git ? std::wstring() : id)) PostMessageW(g.frame, WM_APP_DISKCHECK, 0, 0);
    if (g_clWnd == w) clReload(w);
}

void clDelete(HWND w) {
    const ClBusy busy;
    const int li = clFocusList(w);
    if (li < 0 || g_cl.git) return;
    const ClList& l = g_cl.lists[(size_t)li];
    if (l.id == L"default" || !l.files.empty()) return;
    const std::wstring id = l.id;
    if (msgBox(w, (L"Delete changelist " + id + L"?").c_str(), kAppName, MB_OKCANCEL | MB_ICONQUESTION) != IDOK) return;
    clRun(w, p4Cmd(g_cl.cwd) + L" change -d " + id, L"");
    clReload(w);
}

// ---- dragging files onto a changelist, as in P4V
//
// The list tells us a drag has started; from then on the window has the
// mouse. The changelist under it lights up when the files can go there, and
// releasing the button moves them. Esc, or letting go anywhere else, does nothing.
// The drag itself is the one every list of files has (see fileDragRun): the
// files can as well be dropped on the editor, the terminal or a folder, and
// files from the other panels can be dropped on a changelist here.

// Whether any of the dragged files could move into changelist `list`.
bool clCanDrop(int list) {
    const ClState& c = g_cl;
    if (list < 0 || list >= (int)c.lists.size()) return false;
    if (c.git && c.lists[(size_t)list].id != L"changes") return false;
    if (c.dragged.empty()) return fileDragging();  // files from another panel: any changelist takes them
    for (const auto& f : c.dragged) {
        if (f.first == list) continue;  // already there
        if (c.git && c.lists[(size_t)f.first].id != L"untracked") continue;
        return true;
    }
    return false;
}

// Lights up changelist `list` as the place the files would go (-1: none).
void clDropMark(HWND w, int list) {
    ClState& c = g_cl;
    if (list == c.dropList) return;
    c.dropList = list;
    InvalidateRect(clTree(w), nullptr, FALSE);
    UpdateWindow(clTree(w));
}

// The changelist under a point of the screen (-1: none). Near the top or
// bottom edge the tree scrolls, so any changelist can be reached.
int clListAt(HWND w, POINT screen) {
    const ClState& c = g_cl;
    HWND t = clTree(w);
    POINT p = screen;
    ScreenToClient(t, &p);
    RECT tr;
    GetClientRect(t, &tr);
    if (!PtInRect(&tr, p)) return -1;
    const int edge = scPx(18);
    if (p.y < edge) SendMessageW(t, WM_VSCROLL, SB_LINEUP, 0);
    else if (p.y > tr.bottom - edge) SendMessageW(t, WM_VSCROLL, SB_LINEDOWN, 0);
    LVHITTESTINFO ht = {};
    ht.pt = p;
    const int row = ListView_HitTest(t, &ht);
    return row >= 0 && row < (int)c.rows.size() ? c.rows[(size_t)row].list : -1;
}

// A row of the tree. A changelist: fold mark, triangle, title, how many files.
// A file: its icon, name, folder, and on the right what it is opened for.
void clDrawRow(const DRAWITEMSTRUCT* di) {
    const ClState& c = g_cl;
    if (di->itemID >= c.rows.size()) return;
    const ClRow row = c.rows[di->itemID];
    if (row.list < 0 || row.list >= (int)c.lists.size()) return;
    const ClList& l = c.lists[(size_t)row.list];
    HDC dc = di->hDC;
    const RECT rc = di->rcItem;
    scRowBack(di, g.pal.bg);
    const int pad = scPx(8), px = edgeW();
    if (row.file < 0 && c.dragging && row.list == c.dropList) {  // the files would land here
        fillRect(dc, rc.left, rc.top, rc.right, rc.bottom, g.pal.accent);
        fillRect(dc, rc.left + px, rc.top + px, rc.right - px, rc.bottom - px, blend(g.pal.accent, g.pal.bg, 16));
    }
    SetBkMode(dc, TRANSPARENT);
    if (row.file < 0) {
        drawStatusIcon(dc, scIconBox(rc, scPx(4)), clFolded(l.id) ? ICON_FOLDED : ICON_UNFOLDED, g.pal);
        drawStatusIcon(dc, scIconBox(rc, scPx(22)), c.git && l.id == L"untracked" ? ICON_UNTRACKED : ICON_CHANGELIST, g.pal);
        std::wstring change, desc;
        clListParts(l, change, desc);
        const int gap = scPx(16);
        HGDIOBJ of = SelectObject(dc, scBold());
        if (!change.empty()) scText(dc, RECT{rc.left + c.xChange, rc.top, rc.left + c.xName - gap / 2, rc.bottom}, change, g.pal.fg);
        scText(dc, RECT{rc.left + c.xName, rc.top, rc.left + c.xAct - gap / 2, rc.bottom}, desc, g.pal.fg);
        SelectObject(dc, g.uiFont);
        scText(dc, RECT{rc.left + c.xAct, rc.top, rc.right - scPx(10), rc.bottom}, clCountText(l), g.pal.dim);
        SelectObject(dc, of);
        return;
    }
    if (row.file >= (int)l.files.size()) return;
    const ClFile& f = l.files[(size_t)row.file];
    // A row of the table: name | folder | (changelist, while searching) | action.
    drawFileIcon(dc, scFileBox(rc, c.flat ? scPx(8) : c.xName - fileIconPx() - scPx(6)), f.name, scActionIcon(f.action, c.git));
    HGDIOBJ of = SelectObject(dc, g.uiFont);
    const size_t cut = f.name.find_last_of(L"\\/");
    const std::wstring name = cut == std::wstring::npos ? f.name : f.name.substr(cut + 1);
    const std::wstring folder = cut == std::wstring::npos || cut == 0 ? std::wstring() : f.name.substr(0, cut);
    const int gap = scPx(16);
    scText(dc, RECT{rc.left + c.xName, rc.top, rc.left + c.xFolder - gap / 2, rc.bottom}, name, g.pal.fg);
    scText(dc, RECT{rc.left + c.xFolder, rc.top, rc.left + c.xList - gap / 2, rc.bottom}, folder, g.pal.dim);
    if (c.flat) scText(dc, RECT{rc.left + c.xList, rc.top, rc.left + c.xAct - gap / 2, rc.bottom}, l.title, g.pal.dim);
    scText(dc, RECT{rc.left + c.xAct, rc.top, rc.right - scPx(10), rc.bottom}, clActionText(f), g.pal.dim);
    SelectObject(dc, of);
}

enum ClMenuIds { CLM_OPEN = 1, CLM_ADD, CLM_REVERT, CLM_SUBMIT, CLM_NEW, CLM_DELETE, CLM_FOLDALL, CLM_UNFOLDALL,
                 CLM_REFRESH, CLM_MOVENEW, CLM_MOVE0 = 100 };

// The right-click menu: what can be done with the selected files and the
// changelist they are in.
void clMenu(HWND w, POINT pt) {
    const ClBusy busy;
    ClState& c = g_cl;
    const std::vector<std::pair<int, int>> files = clPickedFiles(w);
    const std::vector<int> sel = clSelectedRows(w);
    const int li = sel.empty() ? -1 : clFocusList(w);
    bool onList = false, tracked = false, untracked = false;
    for (int r : sel) onList = onList || c.rows[(size_t)r].file < 0;
    for (const auto& f : files) {
        if (c.git && c.lists[(size_t)f.first].id == L"untracked") untracked = true;
        else tracked = true;
    }
    const UINT none = files.empty() ? MF_GRAYED : 0;
    HMENU m = CreatePopupMenu();
    FileMenu fm;
    if (!sel.empty()) {
        AppendMenuW(m, MF_STRING | none, CLM_OPEN, onList ? L"&Open All Files\tEnter" : L"&Open\tEnter");
        if (c.git) {
            AppendMenuW(m, MF_STRING | (untracked ? 0 : MF_GRAYED), CLM_ADD, L"&Add to Changes");
        } else {
            HMENU mv = CreatePopupMenu();
            for (size_t i = 0; i < c.lists.size(); i++) {
                bool all = true;  // nothing to move into the changelist everything is already in
                for (const auto& f : files) all = all && f.first == (int)i;
                if (!all) AppendMenuW(mv, MF_STRING, (UINT)(CLM_MOVE0 + i), scMenuLabel(c.lists[i].title).c_str());
            }
            if (GetMenuItemCount(mv) > 0) AppendMenuW(mv, MF_SEPARATOR, 0, nullptr);
            AppendMenuW(mv, MF_STRING, CLM_MOVENEW, L"&New Changelist...");
            AppendMenuW(m, MF_POPUP | none, (UINT_PTR)mv, L"&Move to Changelist");
        }
        AppendMenuW(m, MF_STRING | (tracked ? 0 : MF_GRAYED), CLM_REVERT, L"Re&vert...\tDel");
        // What can be done with the files, as everywhere files are shown (source control is above, as Changelists has it).
        fm.count = files.size();
        fm.kind = c.git ? 1 : 2;
        fm.open = false;
        fm.vcs = false;
        fileMenuAdd(m, fm);
        AppendMenuW(m, MF_SEPARATOR, 0, nullptr);
        if (li >= 0) {
            const ClList& l = c.lists[(size_t)li];
            const bool can = !l.files.empty() && !(c.git && l.id == L"untracked");
            const std::wstring submit =
                c.git ? std::wstring(L"Co&mmit...")
                      : L"&Submit " + (l.id == L"default" ? std::wstring(L"Default Changelist") : L"Changelist " + l.id) + L"...";
            AppendMenuW(m, MF_STRING | (can ? 0 : MF_GRAYED), CLM_SUBMIT, submit.c_str());
            if (!c.git)
                AppendMenuW(m, MF_STRING | (l.id != L"default" && l.files.empty() ? 0 : MF_GRAYED), CLM_DELETE, L"&Delete Changelist");
        }
    }
    if (!c.git) AppendMenuW(m, MF_STRING, CLM_NEW, L"&New Changelist...");
    AppendMenuW(m, MF_SEPARATOR, 0, nullptr);
    AppendMenuW(m, MF_STRING | (g_clWords.empty() ? 0 : MF_GRAYED), CLM_UNFOLDALL, L"E&xpand All");
    AppendMenuW(m, MF_STRING | (g_clWords.empty() ? 0 : MF_GRAYED), CLM_FOLDALL, L"Co&llapse All");
    AppendMenuW(m, MF_SEPARATOR, 0, nullptr);
    AppendMenuW(m, MF_STRING, CLM_REFRESH, L"&Refresh\tCtrl+R");
    const UINT cmd = scMenu(w, m, pt);
    if (!cmd || g_clWnd != w) return;
    if (fileMenuRun(cmd, fm, [&files]() { return clLocalPaths(files); }, w, pt)) {
        if (cmd == FM_DELETE || cmd == FM_RENAME) clReload(w);
        return;
    }
    switch (cmd) {
    case CLM_OPEN: clOpen(w); break;
    case CLM_ADD: clMoveTo(w, files, L"changes"); break;
    case CLM_REVERT: clRevert(w); break;
    case CLM_SUBMIT: clSubmit(w); break;
    case CLM_NEW: clMoveNew(w, {}); break;
    case CLM_DELETE: clDelete(w); break;
    case CLM_FOLDALL: clFoldAll(w, true); break;
    case CLM_UNFOLDALL: clFoldAll(w, false); break;
    case CLM_REFRESH: clReload(w); break;
    case CLM_MOVENEW: clMoveNew(w, files); break;
    default:
        if (cmd >= CLM_MOVE0 && cmd - CLM_MOVE0 < c.lists.size()) {
            const std::wstring target = c.lists[cmd - CLM_MOVE0].id;
            clMoveTo(w, files, target);
        }
    }
}

// The heads of the table's columns, between the search box and the list.
RECT clHeadRect(HWND w) {
    RECT rc;
    GetClientRect(w, &rc);
    return {0, stripH(), rc.right, std::min<int>(rc.bottom, stripH() + g.statusH)};
}

void clLayout(HWND w) {
    RECT rc;
    GetClientRect(w, &rc);
    const int head = clHeadRect(w).bottom, bottom = std::max(head, (int)rc.bottom - g.statusH);
    if (g_clBar.wnd) MoveWindow(g_clBar.wnd, 0, 0, rc.right, stripH(), TRUE);
    MoveWindow(clTree(w), 0, head, rc.right, bottom - head, TRUE);
    clColumns(w);
    InvalidateRect(w, nullptr, FALSE);
}

void clPaintHead(HWND w, HDC dc) {
    const ClState& c = g_cl;
    const RECT h = clHeadRect(w);
    fillRect(dc, h.left, h.top, h.right, h.bottom, g.pal.face);
    fillRect(dc, h.left, h.bottom - edgeW(), h.right, h.bottom, g.pal.border);
    HGDIOBJ of = SelectObject(dc, g.uiFont);
    SetBkMode(dc, TRANSPARENT);
    const int gap = scPx(16), b = h.bottom - edgeW();
    auto head = [&](int x0, int x1, const wchar_t* t) {
        if (x1 - x0 > gap / 2) scText(dc, RECT{h.left + x0, h.top, h.left + x1 - gap / 2, b}, t, g.pal.faceDim);
    };
    if (c.flat) {
        head(c.xName, c.xFolder, L"Name");
        head(c.xFolder, c.xList, L"Folder");
        head(c.xList, c.xAct, L"Changelist");
    } else {
        if (!c.git) head(c.xChange, c.xName, L"Change");
        head(c.xName, c.xFolder, L"Description");
        head(c.xFolder, c.xAct, L"Folder");
    }
    head(c.xAct, c.right + gap, c.git ? L"State" : L"Action");
    SelectObject(dc, of);
}

LRESULT CALLBACK clProc(HWND w, UINT msg, WPARAM wp, LPARAM lp) {
    LRESULT res = 0;
    if (scCommon(w, msg, wp, lp, res)) return res;
    ClState& c = g_cl;
    switch (msg) {
    case WM_CREATE: {
        createBar(g_clBar, w, false);
        g_clBar.compact = true;
        g_clBar.placeholder = L"Filter files";
        g_clBar.changed = [w]() { clFill(w); };  // at once: the lists are short
        g_clBar.action = [w](int id) {
            if (id == BAR_ENTER) SetFocus(clTree(w));
            else if (id == BAR_ESC) {
                if (GetWindowTextLengthW(g_clBar.edit) > 0) SetWindowTextW(g_clBar.edit, L"");
                else scToEditor();
            }
        };
        ShowWindow(g_clBar.wnd, SW_SHOW);
        g_clBar.tabTo = scList(w, IDC_CL_FILES, 0, g.pal.bg);
        return 0;
    }
    case WM_SIZE: clLayout(w); return 0;
    case WM_SETFOCUS: SetFocus(clTree(w)); return 0;
    case WM_APP_SCRELOAD: clRefreshSoon(); return 0;
    case WM_APP_CLDATA: {  // the lists, read in the background
        std::unique_ptr<ClData> d((ClData*)lp);
        g_clReading = false;
        InvalidateRect(clTree(w), nullptr, FALSE);  // (the spinner goes)
        InvalidateRect(w, nullptr, FALSE);
        if (d->gen != g_clGen.load() || g_clBusy || c.dragging) return 0;  // not the latest, or in the way right now
        HWND t = clTree(w);
        const int top = ListView_GetTopIndex(t), page = ListView_GetCountPerPage(t);
        const std::vector<ClKey> keys = clSelectionKeys(w);
        c.where = d->where;
        c.lists = std::move(d->lists);
        if (g_clFirst) {  // start on the changelist the file in front is in
            g_clFirst = false;
            std::wstring mine;
            if (!c.git && g.d && g.d->vcs.opened) mine = g.d->vcs.change.empty() ? std::wstring(L"default") : g.d->vcs.change;
            g_clLoaded = GetTickCount64();
            int cur = c.lists.empty() ? -1 : 0;
            for (size_t i = 0; i < c.lists.size(); i++)
                if (!mine.empty() && c.lists[i].id == mine) cur = (int)i;
            clFill(w, cur);
        } else {
            clShown(w, keys, std::wstring(), top, page);
        }
        RedrawWindow(w, nullptr, nullptr, RDW_INVALIDATE | RDW_ERASE | RDW_ALLCHILDREN | RDW_UPDATENOW);
        return 0;
    }
    case WM_PAINT: {
        PAINTSTRUCT ps;
        HDC dc = BeginPaint(w, &ps);
        size_t files = 0;
        for (const ClList& l : c.lists) files += l.files.size();
        std::wstring left;
        if (c.git) left = std::to_wstring(files) + (files == 1 ? L" changed file" : L" changed files");
        else
            left = std::to_wstring(c.lists.size()) + (c.lists.size() == 1 ? L" changelist" : L" changelists") + L"   \x00B7   " +
                   std::to_wstring(files) + (files == 1 ? L" file checked out" : L" files checked out");
        if (!c.note.empty() && c.lists.empty()) left = firstLine(c.note);  // (in full in the list)
        scStatusStrip(dc, scStatusRect(w), left, c.where, scListSpinning(clTree(w)));
        clPaintHead(w, dc);
        EndPaint(w, &ps);
        return 0;
    }
    case WM_TIMER:
        if (wp == 1) {  // the filter changed, and typing has paused
            KillTimer(w, 1);
            g_clWords = scWords(lowerText(editText(g_clBar.edit)));
            clFill(w);
        }
        return 0;
    case WM_DRAWITEM:
        if (wp == IDC_CL_FILES) {
            clDrawRow((const DRAWITEMSTRUCT*)lp);
            return TRUE;
        }
        break;
    case WM_NOTIFY: {
        const NMHDR* nm = (const NMHDR*)lp;
        if (nm->idFrom == IDC_CL_FILES && nm->code == UILVN_ONCONTENT) {
            // A row's own part is its icon and name: a drag there moves its files; from the folder or the action on, a box selects.
            return ((const NMLISTVIEW*)lp)->ptAction.x < c.xFolder ? 1 : 2;
        }
        if (nm->idFrom != IDC_CL_FILES || g_clFilling) break;
        if (nm->code == LVN_BEGINDRAG) {
            fileDragStart(w, std::vector<std::wstring>(), clPickedFiles(w), false);
        } else if (nm->code == NM_DBLCLK || nm->code == NM_CLICK) {
            // A changelist folds and unfolds (a click on its mark is enough); a file opens.
            const NMITEMACTIVATE* ia = (const NMITEMACTIVATE*)lp;
            if (ia->iItem >= 0 && ia->iItem < (int)c.rows.size()) {
                const ClRow row = c.rows[(size_t)ia->iItem];
                const bool dbl = nm->code == NM_DBLCLK;
                if (row.file < 0) {
                    // (A double click on the mark is two clicks: the first has folded it already.)
                    if (dbl != (ia->ptAction.x < scPx(22))) clFold(w, row.list, -1);
                } else if (!pickingClick()) {
                    // A file: a click opens it in the editor, a double click with its program (see scPreview).
                    const ClBusy busy;
                    const std::vector<std::wstring> paths = clLocalPaths({{row.list, row.file}});
                    if (!paths.empty() && g_clWnd == w) {
                        if (dbl) openWithDefault(paths[0]);
                        else scPreview(clTree(w), paths[0]);
                    }
                }
            }
        }
        break;
    }
    case WM_COMMAND:
        switch (LOWORD(wp)) {
        case SCK_ENTER: {
            const std::vector<int> sel = clSelectedRows(w);
            if (sel.size() == 1 && c.rows[(size_t)sel[0]].file < 0) clFold(w, c.rows[(size_t)sel[0]].list, -1);
            else clOpen(w);
            return 0;
        }
        case SCK_ESC:
            scToEditor();
            return 0;
        case SCK_TAB:
        case SCK_FIND: SetFocus(g_clBar.edit); return 0;
        case SCK_REFRESH: clReload(w); return 0;
        case SCK_DELETE: clRevert(w); return 0;
        case SCK_COPY: scCopyPaths(clLocalPaths(clPickedFiles(w))); return 0;
        case SCK_LEFT:
        case SCK_RIGHT: clFold(w, clFocusList(w), LOWORD(wp) == SCK_LEFT ? 1 : 0); return 0;
        }
        break;
    case WM_CONTEXTMENU:
        if (!c.dragging) clMenu(w, scMenuPoint(clTree(w), lp));
        return 0;
    case WM_DESTROY:
        KillTimer(w, 1);
        // (A window that goes after another took its place, as when a layout is put in use, leaves the new one alone.)
        if (g_clWnd != w) return 0;
        ++g_clGen;  // what is still being read is no longer wanted
        g_clReading = false;
        g_clWnd = nullptr;
        g_cl = ClState();
        g_clWords.clear();
        return 0;
    case WM_NCDESTROY:
        // Only this window's search box (already gone with it): a newer window's box is in g_clBar now and stays.
        if (!g_clBar.wnd || !IsWindow(g_clBar.wnd)) g_clBar = Bar();
        break;
    }
    return DefWindowProcW(w, msg, wp, lp);
}

// Source Control > Changelists (Ctrl+Shift+O): opens the panel, or brings it
// to the front, and reads the lists again.
// Panels asked for while the file in front was still being looked up in
// source control (1: Changelists, 2: Workspace Files): they open when it is known.
unsigned g_scWhenKnown = 0;

// Why the source-control panels have nothing to read for the file in front
// (empty: they have). Shown in the panels: they open whatever the answer.
// Git had the file, but would not say its repository's folder: what it said instead.
std::wstring scGitWhy() {
    std::wstring s = L"Git could not say which repository this file is in.";
    const RunResult r = runAwait(gitCmd() + L" rev-parse --show-toplevel", dirOf(g.d->path), 20000, true, 1u << 16);
    std::wstring out = widenUtf8(r.out);
    while (!out.empty() && (out.back() == L'\n' || out.back() == L'\r' || out.back() == L' ')) out.pop_back();
    if (!r.started) out = L"git.exe could not be started.";
    if (!out.empty()) s += L"\n\nGit: " + out;
    if (!g.d->vcs.tracked && !g.d->vcs.why.empty()) s += L"\n\nPerforce: " + g.d->vcs.why;
    return s;
}

std::wstring scWhyNot() {
    if (!g.d || g.d->path.empty()) return L"This file has not been saved yet, so it is not under source control.";
    if (g.d->vcsPending) return L"Looking the file up in source control\x2026";
    if (g.d->vcs.toolMissing)
        return g.d->vcs.kind == VcsKind::Git ? L"git.exe was not found. Set where it is in Source Control > Connect."
                                             : L"p4.exe was not found. Set where it is in Source Control > Connect.";
    if (g.d->vcs.kind == VcsKind::None) {
        std::wstring s = L"This file is not in a Git repository or a Perforce workspace.";
        if (!g.d->vcs.why.empty()) s += L"\n\nPerforce: " + g.d->vcs.why;
        return s;
    }
    return L"";
}

void cmdChangelistFiles(bool show) {
    const bool git = g.d->vcs.kind == VcsKind::Git;
    std::wstring why = scWhyNot();
    const std::wstring top = why.empty() && git ? gitTop() : std::wstring();
    if (why.empty() && git && top.empty()) why = scGitWhy();
    if (!why.empty()) {
        if (!show) return;
        if (g.d->vcsPending) {  // it opens now, and reads as soon as the file is known
            g_scWhenKnown |= 1;
            spinKick();
        }
        if (!g_clWnd) {
            g_cl = ClState();
            g_clWnd = scCreate(kClClass);
            if (!g_clWnd) return;
            clFill(g_clWnd, -1);
        }
        g_cl.note = why;
        dockFront(DP_CHANGES);
        RedrawWindow(g_clWnd, nullptr, nullptr, RDW_INVALIDATE | RDW_ERASE | RDW_ALLCHILDREN);
        SetFocus(clTree(g_clWnd));
        return;
    }
    // Another kind of source control, or another repository: start afresh.
    // (The panel's window stays where it is docked; only what it shows starts over.)
    if (g_clWnd && (!show || g_cl.git != git || lstrcmpiW(g_cl.top.c_str(), top.c_str()) != 0)) g_cl = ClState();
    if (!g_clWnd) {
        g_cl = ClState();
        g_clWnd = scCreate(kClClass);
        if (!g_clWnd) return;
    }
    g_cl.git = git;
    g_cl.top = top;
    g_cl.cwd = dirOf(g.d->path);  // p4 finds its settings (P4CONFIG) from here
    g_cl.note.clear();
    // Shown at once, with a spinner; the lists follow from the background
    // (WM_APP_CLDATA), starting on the changelist the file in front is in.
    g_clFirst = true;
    g_clReading = true;
    g_clLoaded = 0;
    const unsigned gen = ++g_clGen;
    std::thread(clReadThread, g_clWnd, gen, g_cl.git, g_cl.top, g_cl.cwd).detach();
    spinKick();
    clFill(g_clWnd, -1);
    if (show) dockFront(DP_CHANGES);
    RedrawWindow(g_clWnd, nullptr, nullptr, RDW_INVALIDATE | RDW_ERASE | RDW_ALLCHILDREN | RDW_UPDATENOW);
    if (show) SetFocus(clTree(g_clWnd));
}

// ---------------------------------------------------------------- Workspace Files
//
// Every file source control manages below a folder, with a search box (fuzzy:
// the letters typed have to appear in the name in that order) and views for
// the files that need attention: changed but not checked out, writable but
// not checked out, missing. What can be done with the files is in their
// right-click menu.

std::vector<size_t> g_wsCounts;  // how many files each view holds

HWND wsViewList(HWND w) { return GetDlgItem(w, IDC_WS_VIEWS); }
HWND wsFileList(HWND w) { return GetDlgItem(w, IDC_WS_FILES); }

// The selected files, as indices into the files.
std::vector<int> wsSelected(HWND w) {
    std::vector<int> v;
    HWND fl = wsFileList(w);
    for (int i = ListView_GetNextItem(fl, -1, LVNI_SELECTED); i >= 0; i = ListView_GetNextItem(fl, i, LVNI_SELECTED))
        if ((size_t)i < g_ws.shown.size()) v.push_back(g_ws.shown[(size_t)i]);
    return v;
}

void wsStatus(HWND w) {
    const RECT r = scStatusRect(w);
    InvalidateRect(w, &r, FALSE);
}

// The views, as a row of icon buttons above the files; each one's name
// and how many files it holds are in its tooltip.
int wsStripH() { return scPx(30); }
RECT wsStripButton(int v) {
    const int bw = scPx(32), pad = scPx(4);
    return {pad + v * (bw + scPx(2)), scPx(2), pad + v * (bw + scPx(2)) + bw, wsStripH() - scPx(2)};
}
int g_wsStripHot = -1;

std::wstring wsViewTip(int v) {
    std::wstring t = g_ws.git ? kWsViewsGit[v] : kWsViewsP4[v];
    if (!g_ws.loading && (size_t)v < g_wsCounts.size()) t += L"  (" + std::to_wstring(g_wsCounts[(size_t)v]) + L")";
    return t;
}

// One tool per view, its rectangle the button's; the text is asked for when shown.
void wsStripTips(HWND strip) {
    HWND tip = (HWND)GetPropW(strip, L"jnTip");
    if (!tip) return;
    while (SendMessageW(tip, TTM_GETTOOLCOUNT, 0, 0) > 0) {
        TTTOOLINFOW ti = {sizeof(ti)};
        if (!SendMessageW(tip, TTM_ENUMTOOLSW, 0, (LPARAM)&ti)) break;
        SendMessageW(tip, TTM_DELTOOLW, 0, (LPARAM)&ti);
    }
    for (int v = 0; v < wsViewCount(); v++) {
        TTTOOLINFOW ti = {sizeof(ti)};
        ti.uFlags = TTF_SUBCLASS;
        ti.hwnd = strip;
        ti.uId = (UINT_PTR)v + 1;
        ti.rect = wsStripButton(v);
        ti.lpszText = LPSTR_TEXTCALLBACKW;
        SendMessageW(tip, TTM_ADDTOOLW, 0, (LPARAM)&ti);
    }
}

void wsApply(HWND w);
void wsPickView(HWND strip, int v) {
    if (v < 0 || v >= wsViewCount() || v == g_ws.view) return;
    g_ws.view = v;
    InvalidateRect(strip, nullptr, FALSE);
    wsApply(GetParent(strip));
}

LRESULT CALLBACK wsStripProc(HWND h, UINT msg, WPARAM wp, LPARAM lp) {
    switch (msg) {
    case WM_CREATE: {
        HWND tip = CreateWindowExW(WS_EX_TOPMOST, UI_TIP, nullptr, WS_POPUP | TTS_NOPREFIX | TTS_ALWAYSTIP, CW_USEDEFAULT,
                                   CW_USEDEFAULT, CW_USEDEFAULT, CW_USEDEFAULT, h, nullptr, g.inst, nullptr);
        SetPropW(h, L"jnTip", tip);
        wsStripTips(h);
        return 0;
    }
    case WM_NCDESTROY:
        RemovePropW(h, L"jnTip");
        break;
    case WM_NOTIFY: {
        NMHDR* nm = (NMHDR*)lp;
        if (nm->code == TTN_GETDISPINFOW) {
            static std::wstring text;
            auto* di = (NMTTDISPINFOW*)lp;
            const int v = (int)nm->idFrom - 1;
            text = v >= 0 && v < wsViewCount() ? wsViewTip(v) : std::wstring();
            di->lpszText = (LPWSTR)text.c_str();
            return 0;
        }
        break;
    }
    case WM_ERASEBKGND: return 1;
    case WM_PAINT: {
        PAINTSTRUCT ps;
        HDC screen = BeginPaint(h, &ps);
        RECT rc;
        GetClientRect(h, &rc);
        HDC dc = CreateCompatibleDC(screen);
        HBITMAP bmp = CreateCompatibleBitmap(screen, std::max(1, (int)rc.right), std::max(1, (int)rc.bottom));
        HGDIOBJ oldBmp = SelectObject(dc, bmp);
        fillRect(dc, 0, 0, rc.right, rc.bottom, g.pal.face);
        static const StatusIcon p4Icons[] = {ICON_FILES, ICON_CHANGED, ICON_WRITABLE, ICON_MISSING, ICON_EDIT};
        static const StatusIcon gitIcons[] = {ICON_FILES, ICON_EDIT, ICON_UNTRACKED};
        const bool focused = GetFocus() == h;
        for (int v = 0; v < wsViewCount(); v++) {
            const RECT b = wsStripButton(v);
            if (v == g_ws.view) {
                fillRect(dc, b.left, b.top, b.right, b.bottom, focused ? g.pal.selection : g.pal.pressed);
                fillRect(dc, b.left + scPx(6), b.bottom - scPx(2), b.right - scPx(6), b.bottom, g.pal.accent);  // the one in use
            } else if (v == g_wsStripHot) {
                fillRect(dc, b.left, b.top, b.right, b.bottom, g.pal.hot);
            }
            const int s = scPx(16);
            const RECT ib = {(b.left + b.right - s) / 2, (b.top + b.bottom - s) / 2, (b.left + b.right - s) / 2 + s, (b.top + b.bottom - s) / 2 + s};
            drawStatusIcon(dc, ib, g_ws.git ? gitIcons[v] : p4Icons[v], g.pal);
        }
        fillRect(dc, 0, rc.bottom - edgeW(), rc.right, rc.bottom, g.pal.border);
        BitBlt(screen, 0, 0, rc.right, rc.bottom, dc, 0, 0, SRCCOPY);
        SelectObject(dc, oldBmp);
        DeleteObject(bmp);
        DeleteDC(dc);
        EndPaint(h, &ps);
        return 0;
    }
    case WM_MOUSEMOVE: {
        const POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
        int hot = -1;
        for (int v = 0; v < wsViewCount(); v++) {
            const RECT b = wsStripButton(v);
            if (PtInRect(&b, pt)) hot = v;
        }
        if (hot != g_wsStripHot) {
            g_wsStripHot = hot;
            InvalidateRect(h, nullptr, FALSE);
            TRACKMOUSEEVENT tme = {sizeof(tme), TME_LEAVE, h, 0};
            TrackMouseEvent(&tme);
        }
        return 0;
    }
    case WM_MOUSELEAVE:
        g_wsStripHot = -1;
        InvalidateRect(h, nullptr, FALSE);
        return 0;
    case WM_LBUTTONDOWN: {
        const POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
        for (int v = 0; v < wsViewCount(); v++) {
            const RECT b = wsStripButton(v);
            if (PtInRect(&b, pt)) wsPickView(h, v);
        }
        return 0;
    }
    case WM_GETDLGCODE: return DLGC_WANTARROWS;
    case WM_SETFOCUS:
    case WM_KILLFOCUS:
        InvalidateRect(h, nullptr, FALSE);
        return 0;
    case WM_KEYDOWN:
        if (wp == VK_LEFT || wp == VK_UP) wsPickView(h, std::max(0, g_ws.view - 1));
        else if (wp == VK_RIGHT || wp == VK_DOWN) wsPickView(h, std::min(wsViewCount() - 1, g_ws.view + 1));
        else if (wp == VK_HOME) wsPickView(h, 0);
        else if (wp == VK_END) wsPickView(h, wsViewCount() - 1);
        else if (wp == VK_TAB) SetFocus(g_wsBar.edit);
        else if (wp == VK_ESCAPE) scToEditor();
        return 0;
    }
    return DefWindowProcW(h, msg, wp, lp);
}

HWND wsCreateStrip(HWND parent) {
    static bool registered = false;
    if (!registered) {
        WNDCLASSEXW c = {sizeof(c)};
        c.lpfnWndProc = wsStripProc;
        c.hInstance = g.inst;
        c.hCursor = LoadCursorW(nullptr, IDC_ARROW);
        c.lpszClassName = L"JustNotepadWsViews";
        RegisterClassExW(&c);
        registered = true;
    }
    return CreateWindowExW(0, L"JustNotepadWsViews", L"", WS_CHILD | WS_VISIBLE | WS_TABSTOP, 0, 0, 0, 0, parent,
                           (HMENU)(INT_PTR)IDC_WS_VIEWS, g.inst, nullptr);
}

void wsViews(HWND w) {
    const WsState& s = g_ws;
    std::vector<size_t> counts((size_t)wsViewCount(), 0);
    for (const WsFile& f : s.files)
        for (int v = 0; v < wsViewCount(); v++)
            if (wsInView(f, v)) counts[(size_t)v]++;
    g_wsCounts = counts;
    HWND vl = wsViewList(w);
    wsStripTips(vl);  // (Git and Perforce have different views)
    InvalidateRect(vl, nullptr, FALSE);
}

// Works out the rows: the files of the view that match every word in the
// search box, the best matches first.
void wsApply(HWND w) {
    WsState& s = g_ws;
    // What the box holds is the filter, in every view and after every reading (kept lists coming back included).
    if (g_wsBar.edit) {
        std::wstring t = editText(g_wsBar.edit);
        for (wchar_t& ch : t)
            if (ch == L'/') ch = L'\\';
        s.filter = wsLower(toUtf8(t));
    }
    const std::vector<std::string> words = scWords(s.filter);
    s.shown.clear();
    if (words.empty()) {
        for (size_t i = 0; i < s.files.size(); i++)
            if (wsInView(s.files[i], s.view)) s.shown.push_back((int)i);
    } else {
        std::vector<std::pair<int, int>> hits;  // (how good, which file)
        for (size_t i = 0; i < s.files.size(); i++) {
            const WsFile& f = s.files[i];
            if (!wsInView(f, s.view)) continue;
            int total = 0;
            bool ok = true;
            for (const std::string& word : words) {
                const int sc = fuzzyPathScore(f.rel, word);
                if (sc < 0) {
                    ok = false;
                    break;
                }
                total += sc;
            }
            if (ok) hits.push_back({total, (int)i});
        }
        std::stable_sort(hits.begin(), hits.end(),
                         [](const std::pair<int, int>& a, const std::pair<int, int>& b) { return a.first > b.first; });
        s.shown.reserve(hits.size());
        for (const auto& h : hits) s.shown.push_back(h.second);
    }
    HWND fl = wsFileList(w);
    g_wsFilling = true;
    ListView_SetItemState(fl, -1, 0, LVIS_SELECTED);
    ListView_SetItemCountEx(fl, (int)s.shown.size(), 0);
    if (!words.empty() && !s.shown.empty()) {  // the best match is ready for Enter
        ListView_SetItemState(fl, 0, LVIS_SELECTED | LVIS_FOCUSED, LVIS_SELECTED | LVIS_FOCUSED);
        ListView_EnsureVisible(fl, 0, FALSE);
    }
    g_wsFilling = false;
    InvalidateRect(fl, nullptr, TRUE);
    g_wsBar.status = words.empty() || s.loading ? std::wstring() : s.shown.empty() ? std::wstring(L"No results") : std::to_wstring(s.shown.size());
    g_wsBar.noMatch = !words.empty() && !s.loading && s.shown.empty();
    if (g_wsBar.wnd) InvalidateRect(g_wsBar.wnd, nullptr, FALSE);
    wsStatus(w);
}

// Starts reading the list for the folder in g_ws.root (Perforce: "" is the workspace's root).
void wsStart(HWND w) {
    WsState& s = g_ws;
    const unsigned gen = ++g_wsGen;
    s.loading = true;
    s.comparing = false;
    spinKick();
    s.note.clear();
    s.files.clear();
    s.extras.clear();
    wsViews(w);
    wsApply(w);
    std::thread(wsLoadThread, w, gen, s.git, s.tool, s.root, s.cwd).detach();
}

// At most this many files per command (checking out half a million files is a job for p4 itself).
const size_t kWsActionMax = 2000;

bool wsTooMany(HWND w, size_t n) {
    if (n <= kWsActionMax) return false;
    msgBox(w, (std::to_wstring(n) + L" files are selected. Select at most " + std::to_wstring(kWsActionMax) + L" at a time.").c_str(),
           kAppName, MB_OK | MB_ICONINFORMATION);
    return true;
}

std::vector<std::wstring> wsSelectedPaths(HWND w, bool onDiskOnly) {
    const WsState& s = g_ws;
    std::vector<std::wstring> paths;
    for (int i : wsSelected(w))
        if (!onDiskOnly || !(s.files[(size_t)i].flags & kWsMissing)) paths.push_back(wsLocal(s.files[(size_t)i]));
    return paths;
}

std::wstring lowerW(std::wstring s);

// Files dropped on the panel: shown in it (all files, the filter cleared), selected.
void wsReveal(const std::vector<std::wstring>& paths) {
    if (!g_wsWnd || paths.empty()) return;
    WsState& s = g_ws;
    std::vector<std::wstring> want;
    for (const std::wstring& p : paths) want.push_back(lowerW(p));
    std::sort(want.begin(), want.end());
    s.filter.clear();
    if (g_wsBar.edit) SetWindowTextW(g_wsBar.edit, L"");
    s.view = 0;
    wsViews(g_wsWnd);
    wsApply(g_wsWnd);
    HWND fl = wsFileList(g_wsWnd);
    ListView_SetItemState(fl, -1, 0, LVIS_SELECTED);
    int first = -1;
    for (size_t i = 0; i < s.shown.size(); i++) {
        if (!std::binary_search(want.begin(), want.end(), lowerW(wsLocal(s.files[(size_t)s.shown[i]])))) continue;
        ListView_SetItemState(fl, (int)i, LVIS_SELECTED, LVIS_SELECTED);
        if (first < 0) first = (int)i;
    }
    if (first >= 0) {
        ListView_SetItemState(fl, first, LVIS_FOCUSED, LVIS_FOCUSED);
        ListView_EnsureVisible(fl, first, FALSE);
    }
    dockFront(DP_WORKSPACE);
    SetFocus(fl);
}

void wsOpen(HWND w) {
    std::vector<std::wstring> paths = wsSelectedPaths(w, true);
    scOpenFiles(w, paths);
}

// Files were put into a changelist from elsewhere (dropped on it): the list
// shows them there without reading the workspace again.
void wsMarkOpened(const std::vector<std::wstring>& paths, const std::wstring& change) {
    if (!g_wsWnd || g_ws.git || g_ws.loading || paths.empty()) return;
    WsState& s = g_ws;
    std::vector<std::wstring> want;
    for (const std::wstring& p : paths) want.push_back(lowerW(p));
    std::sort(want.begin(), want.end());
    int edit = -1, del = -1;
    for (WsFile& f : s.files) {
        if (f.flags & (kWsOpened | kWsUntracked)) continue;
        if (!std::binary_search(want.begin(), want.end(), lowerW(wsLocal(f)))) continue;
        const bool gone = (f.flags & kWsMissing) != 0;
        int& e = gone ? del : edit;
        if (e < 0) {
            s.extras.push_back({gone ? L"delete" : L"edit", change});
            e = (int)s.extras.size() - 1;
        }
        f.flags = (unsigned char)((f.flags | kWsOpened | (gone ? 0 : kWsWritable)) & ~(kWsModified | kWsUnchecked));
        f.extra = e;
    }
    wsViews(g_wsWnd);
    wsApply(g_wsWnd);
}

// Reconcile: files changed or deleted outside Perforce are opened for edit or
// delete in the changelist that is picked (p4 reconcile -e -d).
void wsReconcile(HWND w) {
    WsState& s = g_ws;
    std::vector<int> pick;
    std::vector<std::wstring> names;
    for (int i : wsSelected(w)) {
        const WsFile& f = s.files[(size_t)i];
        if ((f.flags & (kWsOpened | kWsUntracked)) || !(f.flags & (kWsModified | kWsMissing | kWsUnchecked | kWsWritable))) continue;
        pick.push_back(i);
        names.push_back(wsLocal(f));
    }
    if (names.empty()) {
        msgBox(w, L"None of the selected files is changed or missing.", kAppName, MB_OK | MB_ICONINFORMATION);
        return;
    }
    if (wsTooMany(w, names.size())) return;
    const std::wstring cl = pickChangelist(
        w, s.cwd, L"Reconcile " + (names.size() == 1 ? fileNameOf(names[0]) : std::to_wstring(names.size()) + L" files") + L" into:");
    if (cl.empty()) return;
    if (!clRunOn(w, s.tool + L" reconcile -e -d" + p4Into(cl), names, s.cwd)) return;
    s.extras.push_back({L"edit", cl});
    const int asEdit = (int)s.extras.size() - 1;
    s.extras.push_back({L"delete", cl});
    const int asDelete = (int)s.extras.size() - 1;
    for (int i : pick) {
        if (i < 0 || (size_t)i >= s.files.size()) continue;  // (the list was read again meanwhile)
        WsFile& f = s.files[(size_t)i];
        if (f.flags & kWsMissing) {
            f.flags |= kWsOpened;
            f.extra = asDelete;
        } else if (f.flags & kWsModified) {
            f.flags = (unsigned char)((f.flags | kWsOpened) & ~kWsModified);
            f.extra = asEdit;
        }
        // Writable files that are the same as the depot are left alone by p4; the ones not compared: Refresh tells.
    }
    scTabsChanged();
    wsViews(w);
    wsApply(w);
}

// Make Read-Only: puts the flag back on writable files that are not checked
// out and are the same as the depot. Changed files keep it off: the flag is
// what shows they need attention.
void wsReadOnly(HWND w) {
    WsState& s = g_ws;
    int done = 0, skipped = 0;
    for (int i : wsSelected(w)) {
        WsFile& f = s.files[(size_t)i];
        if ((f.flags & (kWsOpened | kWsMissing | kWsUntracked)) || !(f.flags & kWsWritable)) continue;
        if ((f.flags & (kWsModified | kWsUnchecked)) || s.comparing) {
            skipped++;
            continue;
        }
        const std::wstring p = wsLocal(f);
        const DWORD at = GetFileAttributesW(p.c_str());
        if (at != INVALID_FILE_ATTRIBUTES && SetFileAttributesW(p.c_str(), at | FILE_ATTRIBUTE_READONLY)) {
            f.flags = (unsigned char)(f.flags & ~kWsWritable);
            done++;
        }
    }
    if (skipped)
        msgBox(w, (std::to_wstring(skipped) + (skipped == 1 ? L" file was" : L" files were") +
                   L" left writable: changed, or not compared with the depot yet.")
                      .c_str(),
               kAppName, MB_OK | MB_ICONINFORMATION);
    if (done) {
        scTabsChanged();
        wsViews(w);
        wsApply(w);
    }
}

// Perforce: lists another folder of the workspace (empty: all of it).
void wsChangeFolder(HWND w) {
    WsState& s = g_ws;
    if (s.git || s.loading) return;
    std::wstring t = s.root;
    if (!inputBox(w, L"Workspace Files", L"Folder (empty: the whole workspace):", t)) return;
    while (!t.empty() && (t.back() == L' ' || (t.size() > 3 && (t.back() == L'\\' || t.back() == L'/')))) t.pop_back();
    s.root = t;
    wsStart(w);
}

StatusIcon wsIcon(const WsFile& f) {
    const WsState& s = g_ws;
    if (f.flags & kWsUntracked) return ICON_UNTRACKED;
    if ((f.flags & kWsOpened) && f.extra >= 0 && f.extra < (int)s.extras.size()) return scActionIcon(s.extras[(size_t)f.extra].action, false);
    if (f.flags & kWsMissing) return ICON_MISSING;
    if (f.flags & kWsModified) return s.git ? ICON_EDIT : ICON_CHANGED;
    if (f.flags & (kWsUnchecked | kWsWritable)) return ICON_WRITABLE;
    return ICON_FILE;
}

// A file: icon, name, folder; on the right its state and the changelist it is in.
void wsDrawFile(const DRAWITEMSTRUCT* di) {
    const WsState& s = g_ws;
    if (di->itemID >= s.shown.size()) return;
    const int fi = s.shown[di->itemID];
    if (fi < 0 || (size_t)fi >= s.files.size()) return;
    const WsFile& f = s.files[(size_t)fi];
    HDC dc = di->hDC;
    const RECT rc = di->rcItem;
    scRowBack(di, g.pal.bg);
    drawFileIcon(dc, scFileBox(rc, scPx(8)), widenUtf8(f.rel), wsIcon(f));
    HGDIOBJ of = SelectObject(dc, g.uiFont);
    SetBkMode(dc, TRANSPARENT);
    const int pad = scPx(8);
    RECT r = {rc.left + scPx(36), rc.top, rc.right - pad, rc.bottom};
    std::wstring state = wsStateText(f);
    if ((f.flags & kWsOpened) && f.extra >= 0 && f.extra < (int)s.extras.size()) {
        const std::wstring& change = s.extras[(size_t)f.extra].change;
        if (!change.empty()) state += L"   \x00B7   " + (change == L"default" ? std::wstring(L"default changelist") : L"changelist " + change);
    }
    if (!state.empty()) {
        RECT sr = r;
        sr.left = std::max(r.left, r.right - (r.right - r.left) * 45 / 100);
        r.right -= scText(dc, sr, state, g.pal.dim, DT_RIGHT) + 2 * pad;
    }
    scDrawPath(dc, r, widenUtf8(f.rel));
    SelectObject(dc, of);
}

enum WsMenuIds { WSM_RECONCILE = 1, WSM_READONLY, WSM_FOLDER, WSM_REFRESH };

void wsMenu(HWND w, POINT pt, bool onFiles) {
    WsState& s = g_ws;
    const std::vector<int> sel = onFiles ? wsSelected(w) : std::vector<int>();
    HMENU m = CreatePopupMenu();
    FileMenu fm;  // what can be done with the files, as everywhere files are shown
    if (!sel.empty()) {
        bool onDisk = false, canEdit = false, canReconcile = false, canReadOnly = false;
        for (int i : sel) {
            const unsigned char fl = s.files[(size_t)i].flags;
            if (!(fl & kWsMissing)) onDisk = true;
            if (!(fl & (kWsOpened | kWsMissing | kWsUntracked))) canEdit = true;
            if (!(fl & (kWsOpened | kWsUntracked)) && (fl & (kWsModified | kWsMissing | kWsUnchecked | kWsWritable))) canReconcile = true;
            if (!(fl & (kWsOpened | kWsMissing | kWsUntracked)) && (fl & kWsWritable)) canReadOnly = true;
        }
        (void)canEdit;
        fm.count = sel.size();
        fm.first = wsLocal(s.files[(size_t)sel[0]]);
        fm.kind = s.git ? 1 : 2;
        fm.onDisk = onDisk;
        fileMenuAdd(m, fm);
        AppendMenuW(m, MF_SEPARATOR, 0, nullptr);
        if (!s.git) {
            AppendMenuW(m, MF_STRING | (canReconcile ? 0 : MF_GRAYED), WSM_RECONCILE, L"&Reconcile");
            AppendMenuW(m, MF_STRING | (canReadOnly ? 0 : MF_GRAYED), WSM_READONLY, L"Make Read-O&nly");
            AppendMenuW(m, MF_SEPARATOR, 0, nullptr);
        }
    }
    const UINT busy = s.loading ? MF_GRAYED : 0;
    if (!s.git) AppendMenuW(m, MF_STRING | busy, WSM_FOLDER, L"Chan&ge Folder...");
    AppendMenuW(m, MF_STRING | busy, WSM_REFRESH, L"Re&fresh\tCtrl+R");
    const UINT cmd = scMenu(w, m, pt);
    if (!cmd || g_wsWnd != w) return;
    if (cmd == FM_P4OPEN) {  // into a changelist as a drop on it would (deleted ones marked for delete), the list updated in place
        const std::vector<std::wstring> paths = wsSelectedPaths(w, false);
        if (paths.empty() || wsTooMany(w, paths.size())) return;
        const std::wstring change = pickChangelist(
            w, s.cwd, L"Put " + (paths.size() == 1 ? fileNameOf(paths[0]) : std::to_wstring(paths.size()) + L" files") + L" into:");
        if (change.empty()) return;
        p4OpenInto(w, paths, change, s.cwd);
        wsMarkOpened(paths, change);
        scTabsChanged();
        clRefreshSoon();
        return;
    }
    if (fileMenuRun(cmd, fm, [w, cmd]() { return wsSelectedPaths(w, cmd != FM_COPYPATH && cmd != FM_COPYNAME); }, w, pt)) {
        if (cmd == FM_P4OPEN || cmd == FM_REVERT || cmd == FM_DELETE || cmd == FM_RENAME) wsStart(w);  // (their states changed)
        return;
    }
    switch (cmd) {
    case WSM_RECONCILE: wsReconcile(w); break;
    case WSM_READONLY: wsReadOnly(w); break;
    case WSM_FOLDER: wsChangeFolder(w); break;
    case WSM_REFRESH:
        if (!s.loading) wsStart(w);
        break;
    }
}

// How wide the views are.
int wsSideW(HWND) { return 0; }  // the views are a row above the files now

void wsLayout(HWND w) {
    RECT rc;
    GetClientRect(w, &rc);
    const int top = stripH(), bottom = std::max(top, (int)rc.bottom - g.statusH), side = wsSideW(w), px = edgeW();
    if (g_wsBar.wnd) MoveWindow(g_wsBar.wnd, 0, 0, rc.right, top, TRUE);
    (void)side;
    (void)px;
    const int sh = std::min(wsStripH(), bottom - top);
    MoveWindow(wsViewList(w), 0, top, rc.right, sh, TRUE);
    MoveWindow(wsFileList(w), 0, top + sh, rc.right, std::max(0, bottom - top - sh), TRUE);
    InvalidateRect(w, nullptr, FALSE);
}

LRESULT CALLBACK wsProc(HWND w, UINT msg, WPARAM wp, LPARAM lp) {
    LRESULT res = 0;
    if (scCommon(w, msg, wp, lp, res)) return res;
    WsState& s = g_ws;
    switch (msg) {
    case WM_CREATE: {
        createBar(g_wsBar, w, false);
        g_wsBar.compact = true;
        g_wsBar.placeholder = L"Search files";
        g_wsBar.changed = [w]() { SetTimer(w, 1, 150, nullptr); };
        g_wsBar.action = [w](int id) {
            if (id == BAR_ENTER) {
                HWND fl = wsFileList(w);
                if (ListView_GetSelectedCount(fl) == 0 && !g_ws.shown.empty())
                    ListView_SetItemState(fl, 0, LVIS_SELECTED | LVIS_FOCUSED, LVIS_SELECTED | LVIS_FOCUSED);
                wsOpen(w);
            } else if (id == BAR_ESC) {
                if (GetWindowTextLengthW(g_wsBar.edit) > 0) SetWindowTextW(g_wsBar.edit, L"");
                else scToEditor();
            }
        };
        ShowWindow(g_wsBar.wnd, SW_SHOW);
        wsCreateStrip(w);
        g_wsBar.tabTo = scList(w, IDC_WS_FILES, LVS_OWNERDATA, g.pal.bg);
        return 0;
    }
    case WM_SIZE: wsLayout(w); return 0;
    case WM_SETFOCUS: SetFocus(g_wsBar.edit); return 0;
    case WM_PAINT: {
        PAINTSTRUCT ps;
        HDC dc = BeginPaint(w, &ps);
        RECT rc;
        GetClientRect(w, &rc);
        const RECT st = scStatusRect(w);
        std::wstring left;
        if (!s.loading) {
            left = std::to_wstring(s.shown.size()) + L" of " + std::to_wstring(s.files.size()) + L" files";
            if (!s.note.empty()) left += L"   \x00B7   " + firstLine(s.note);
        }
        scStatusStrip(dc, st, left, s.root, scListSpinning(wsFileList(w)));
        EndPaint(w, &ps);
        return 0;
    }
    case WM_APP_WSDATA: {
        std::unique_ptr<WsData> d((WsData*)lp);
        if (d->gen != g_wsGen.load()) return 0;  // an older load
        s.files = std::move(d->files);
        s.extras = std::move(d->extras);
        s.root = d->root;
        s.note = d->note;
        s.loading = false;
        s.comparing = !s.git;  // the comparison follows, even if only to say there was nothing to compare
        wsViews(w);
        wsApply(w);
        return 0;
    }
    case WM_APP_WSMARKS: {
        std::unique_ptr<WsMarks> m((WsMarks*)lp);
        if (m->gen != g_wsGen.load()) return 0;
        for (int i : m->modified)
            if (i >= 0 && (size_t)i < s.files.size() && !(s.files[(size_t)i].flags & kWsOpened)) s.files[(size_t)i].flags |= kWsModified;
        for (int i : m->unchecked)
            if (i >= 0 && (size_t)i < s.files.size() && !(s.files[(size_t)i].flags & kWsOpened)) s.files[(size_t)i].flags |= kWsUnchecked;
        s.comparing = false;
        InvalidateRect(w, nullptr, FALSE);  // (the spinner in the strip goes)
        wsViews(w);
        // The rows change only where the comparison decides who is in the view.
        if (s.view == 1) wsApply(w);
        else {
            InvalidateRect(wsFileList(w), nullptr, FALSE);
            wsStatus(w);
        }
        return 0;
    }
    case WM_TIMER:
        if (wp == 1) {  // the search box changed, and typing has paused
            KillTimer(w, 1);
            std::wstring t = editText(g_wsBar.edit);
            for (wchar_t& ch : t)
                if (ch == L'/') ch = L'\\';
            s.filter = wsLower(toUtf8(t));
            wsApply(w);
        }
        return 0;
    case WM_DRAWITEM:
        if (wp == IDC_WS_FILES) {
            wsDrawFile((const DRAWITEMSTRUCT*)lp);
            return TRUE;
        }
        break;
    case WM_NOTIFY: {
        NMHDR* nm = (NMHDR*)lp;
        if (nm->idFrom == IDC_WS_FILES && nm->code == LVN_GETDISPINFO) {
            // The list asks for the text of a row (for screen readers; we draw the rows ourselves).
            NMLVDISPINFOW* di = (NMLVDISPINFOW*)lp;
            if ((di->item.mask & LVIF_TEXT) && di->item.pszText && di->item.cchTextMax > 0) {
                std::wstring t;
                if (di->item.iItem >= 0 && (size_t)di->item.iItem < s.shown.size() && di->item.iSubItem == 0)
                    t = widenUtf8(s.files[(size_t)s.shown[(size_t)di->item.iItem]].rel);
                lstrcpynW(di->item.pszText, t.c_str(), di->item.cchTextMax);
            }
            return 0;
        }
        if (nm->idFrom == IDC_WS_FILES && nm->code == UILVN_ONCONTENT) {
            // A row's own part is its icon and the file's name (as Explorer's Name): a drag there moves
            // the files; from the folder after it on, a box selects.
            const NMLISTVIEW* q = (const NMLISTVIEW*)lp;
            if (q->iItem < 0 || (size_t)q->iItem >= s.shown.size()) return 2;
            const std::wstring rel = widenUtf8(s.files[(size_t)s.shown[(size_t)q->iItem]].rel);
            const size_t cut = rel.find_last_of(L"\\/");
            const std::wstring name = cut == std::wstring::npos ? rel : rel.substr(cut + 1);
            HDC dc = GetDC(nm->hwndFrom);
            HGDIOBJ of = SelectObject(dc, g.uiFont);
            SIZE sz = {};
            GetTextExtentPoint32W(dc, name.c_str(), (int)name.size(), &sz);
            SelectObject(dc, of);
            ReleaseDC(nm->hwndFrom, dc);
            return q->ptAction.x < scPx(36) + sz.cx + scPx(6) ? 1 : 2;
        }
        if (g_wsFilling) break;
        if (nm->idFrom == IDC_WS_VIEWS && nm->code == LVN_ITEMCHANGED) {
            const NMLISTVIEW* lv = (const NMLISTVIEW*)lp;
            if ((lv->uNewState & LVIS_SELECTED) && !(lv->uOldState & LVIS_SELECTED) && lv->iItem != s.view && lv->iItem >= 0 &&
                lv->iItem < wsViewCount()) {
                s.view = lv->iItem;
                wsApply(w);
            }
        } else if (nm->idFrom == IDC_WS_FILES && (nm->code == NM_CLICK || nm->code == NM_DBLCLK)) {
            // A click opens the file in the editor, a double click with its program (see scPreview).
            const NMITEMACTIVATE* ia = (const NMITEMACTIVATE*)lp;
            if (pickingClick() || ia->iItem < 0 || (size_t)ia->iItem >= s.shown.size()) break;
            const WsFile& f = s.files[(size_t)s.shown[(size_t)ia->iItem]];
            if (f.flags & kWsMissing) break;
            const std::wstring path = wsLocal(f);
            if (nm->code == NM_DBLCLK) openWithDefault(path);
            else scPreview(nm->hwndFrom, path);
        } else if (nm->idFrom == IDC_WS_FILES && nm->code == LVN_BEGINDRAG) {
            // The selected files can be dropped on a changelist, the editor, the terminal or a folder.
            if (ListView_GetSelectedCount(nm->hwndFrom) <= kWsActionMax)
                fileDragStart(w, wsSelectedPaths(w, false), std::vector<std::pair<int, int>>(), false);  // (deleted ones too: a changelist takes them)
        }
        break;
    }
    case WM_COMMAND: {
        const bool fromViews = (HWND)lp == wsViewList(w);
        switch (LOWORD(wp)) {
        case SCK_ENTER:
            if (fromViews) SetFocus(wsFileList(w));
            else wsOpen(w);
            return 0;
        case SCK_ESC: scToEditor(); return 0;
        case SCK_TAB: SetFocus(fromViews ? g_wsBar.edit : wsViewList(w)); return 0;
        case SCK_FIND:
            SetFocus(g_wsBar.edit);
            SendMessageW(g_wsBar.edit, EM_SETSEL, 0, -1);
            return 0;
        case SCK_REFRESH:
            if (!s.loading) wsStart(w);
            return 0;
        case SCK_COPY:
            if (!fromViews) scCopyPaths(wsSelectedPaths(w, false));
            return 0;
        }
        break;
    }
    case WM_CONTEXTMENU: {
        const bool onFiles = (HWND)wp == wsFileList(w);
        wsMenu(w, scMenuPoint(onFiles ? wsFileList(w) : wsViewList(w), lp), onFiles);
        return 0;
    }
    case WM_DESTROY:
        KillTimer(w, 1);
        if (g_wsWnd != w) return 0;  // (another window took its place already)
        ++g_wsGen;  // whatever is still being read is no longer wanted
        g_wsWnd = nullptr;
        g_ws = WsState();  // the list can be large: let it go
        g_wsCounts.clear();
        return 0;
    case WM_NCDESTROY:
        if (!g_wsBar.wnd || !IsWindow(g_wsBar.wnd)) g_wsBar = Bar();
        break;
    }
    return DefWindowProcW(w, msg, wp, lp);
}

// Source Control > Workspace Files (Ctrl+Shift+W).
void cmdWorkspaceFiles(bool show) {
    const bool git = g.d->vcs.kind == VcsKind::Git;
    std::wstring why = scWhyNot();
    const std::wstring top = why.empty() && git ? gitTop() : std::wstring();
    if (why.empty() && git && top.empty()) why = scGitWhy();
    if (!why.empty()) {
        if (!show) return;
        if (g.d->vcsPending) {
            g_scWhenKnown |= 2;
            spinKick();
        }
        if (!g_wsWnd) {
            g_ws = WsState();
            g_wsWnd = scCreate(kWsClass);
            if (!g_wsWnd) return;
            wsViews(g_wsWnd);
            wsApply(g_wsWnd);
        }
        g_ws.note = why;
        dockFront(DP_WORKSPACE);
        RedrawWindow(g_wsWnd, nullptr, nullptr, RDW_INVALIDATE | RDW_ERASE | RDW_ALLCHILDREN);
        SetFocus(g_wsBar.edit);
        return;
    }
    // The same workspace / repository as the panel shows: it only comes to the front, ready for a search.
    if (show && g_wsWnd && (g_ws.loading || !g_ws.files.empty()) && g_ws.git == git && (!git || lstrcmpiW(g_ws.cwd.c_str(), top.c_str()) == 0)) {
        dockFront(DP_WORKSPACE);
        SetFocus(g_wsBar.edit);
        SendMessageW(g_wsBar.edit, EM_SETSEL, 0, -1);
        return;
    }
    g_ws = WsState();  // (an open panel keeps its window: only what it shows starts over)
    g_ws.git = git;
    if (git) {
        g_ws.tool = gitCmd();
        g_ws.root = top;
        g_ws.cwd = top;
    } else {
        g_ws.tool = p4Cmd(dirOf(g.d->path));
        g_ws.cwd = dirOf(g.d->path);  // p4 finds its settings (P4CONFIG) from here
    }
    if (!g_wsWnd) g_wsWnd = scCreate(kWsClass);
    if (!g_wsWnd) return;
    if (g_wsBar.edit) SetWindowTextW(g_wsBar.edit, L"");
    wsStart(g_wsWnd);
    if (!show) return;
    dockFront(DP_WORKSPACE);
    SetFocus(g_wsBar.edit);
}

// ---------------------------------------------------------------- File History
//
// Every revision of a file, newest first, with the description of the one
// selected below. Enter (or a double click) diffs the file against that
// revision; getting it and the rest are in the right-click menu.

struct HiState {
    std::wstring path;  // the file the history is of
    VcsKind kind = VcsKind::None;
};
HiState g_hi;
bool g_hiFilling = false;

HWND hiList(HWND w) { return GetDlgItem(w, IDC_H_LIST); }
extern bool g_hiStale;
extern std::wstring g_hiAsked;
void hiFollow();
HWND hiDescBox(HWND w) { return GetDlgItem(w, IDC_H_DESC); }
int hiSelection(HWND w) { return ListView_GetNextItem(hiList(w), -1, LVNI_SELECTED); }

// The open tab of that file; nullptr when it has been closed.
DocState* hiDoc() {
    for (auto& t : g.tabs)
        if (!t->path.empty() && lstrcmpiW(t->path.c_str(), g_hi.path.c_str()) == 0) return t.get();
    return nullptr;
}

// Brings the file to the front in the editor (opening it again if its tab was
// closed): diffing and getting a revision work on the file in front.
bool hiFront(HWND w) {
    DocState* d = hiDoc();
    if (d) {
        if (d != g.d) activateTab(tabIndex(d));
    } else if (!openInTab(g_hi.path)) {
        return false;
    }
    if (lstrcmpiW(g.d->path.c_str(), g_hi.path.c_str()) != 0 || g.d->vcs.kind != g_hi.kind) {
        // Opened a moment ago: source control has not answered for it yet.
        msgBox(w, L"The file was opened again in the editor. Try once more in a moment.", kAppName, MB_OK | MB_ICONINFORMATION);
        return false;
    }
    return true;
}

// Where the columns start, from the left of a row.
struct HiCols {
    int rev, change, date, user, action, desc;
};
HiCols hiCols() {
    const bool p4 = g_hi.kind == VcsKind::Perforce;
    HiCols c;
    c.rev = scPx(36);  // after the icon
    c.change = c.rev + scPx(p4 ? 56 : 84);
    c.date = c.change + (p4 ? scPx(76) : 0);  // Git has no second number
    c.user = c.date + scPx(128);
    c.action = c.user + scPx(124);
    c.desc = c.action + scPx(88);
    return c;
}

// The description of the selected revision, in the box below the list.
void hiDesc(HWND w) {
    const int i = hiSelection(w);
    std::wstring out;
    if (i >= 0 && (size_t)i < g_history.size()) {
        const Revision& r = g_history[(size_t)i];
        const bool p4 = g_hi.kind == VcsKind::Perforce;
        std::wstring d = (p4 ? L"Change " + r.change + L"  \x00B7  #" + r.rev : L"Commit " + r.change) + L"  \x00B7  " + r.user + L"  \x00B7  " +
                         formatTime(r.time) + L"\n\n" + r.desc;
        for (wchar_t ch : d) {  // text boxes want \r\n
            if (ch == L'\r') continue;
            if (ch == L'\n') out += L'\r';
            out += ch;
        }
    }
    SetWindowTextW(hiDescBox(w), out.c_str());
}

void hiFill(HWND w) {
    HWND lv = hiList(w);
    const DocState* d = hiDoc();
    g_hiFilling = true;
    SendMessageW(lv, WM_SETREDRAW, FALSE, 0);
    ListView_DeleteAllItems(lv);
    int sel = 0;
    for (size_t i = 0; i < g_history.size(); i++) {
        const Revision& r = g_history[i];
        LVITEMW it = {};
        it.mask = LVIF_TEXT;
        it.iItem = (int)i;
        it.pszText = (LPWSTR)r.rev.c_str();
        ListView_InsertItem(lv, &it);
        if (d && !d->baseSpec.empty() && r.spec == d->baseSpec) sel = (int)i;  // the one being diffed against
    }
    if (!g_history.empty()) {
        ListView_SetItemState(lv, sel, LVIS_SELECTED | LVIS_FOCUSED, LVIS_SELECTED | LVIS_FOCUSED);
        ListView_EnsureVisible(lv, sel, FALSE);
    }
    SendMessageW(lv, WM_SETREDRAW, TRUE, 0);
    InvalidateRect(lv, nullptr, TRUE);
    g_hiFilling = false;
    hiDesc(w);
    InvalidateRect(w, nullptr, FALSE);
}

void hiDrawRow(const DRAWITEMSTRUCT* di) {
    if (di->itemID >= g_history.size()) return;
    const Revision& r = g_history[di->itemID];
    const bool p4 = g_hi.kind == VcsKind::Perforce;
    const DocState* d = hiDoc();
    const bool base = d && !d->baseSpec.empty() && d->baseSpec == r.spec;  // the editor is diffing against this one
    HDC dc = di->hDC;
    const RECT rc = di->rcItem;
    scRowBack(di, g.pal.bg);
    const HiCols c = hiCols();
    const int pad = scPx(8);
    drawFileIcon(dc, scFileBox(rc, scPx(8)), g_hi.path, scActionIcon(r.action, !p4));
    SetBkMode(dc, TRANSPARENT);
    const auto cell = [&](int from, int to, const std::wstring& t, COLORREF col) {
        RECT cr = {rc.left + from, rc.top, std::min((int)rc.right, (int)rc.left + to) - pad, rc.bottom};
        scText(dc, cr, t, col);
    };
    HGDIOBJ of = SelectObject(dc, base ? scBold() : g.uiFont);
    cell(c.rev, c.change, p4 ? L"#" + r.rev : r.rev, base && !(di->itemState & ODS_SELECTED) ? g.pal.accent : g.pal.fg);
    SelectObject(dc, g.uiFont);
    if (p4) cell(c.change, c.date, r.change, g.pal.dim);
    cell(c.date, c.user, formatTime(r.time), g.pal.dim);
    cell(c.user, c.action, r.user, g.pal.fg);
    cell(c.action, c.desc, r.action, g.pal.dim);
    cell(c.desc, (int)(rc.right - rc.left) + pad, firstLine(r.desc), g.pal.fg);
    SelectObject(dc, of);
}

// How high the description box is.
int hiDescH(HWND w) {
    RECT rc;
    GetClientRect(w, &rc);
    const int avail = std::max(0, (int)rc.bottom - 2 * g.statusH);
    return std::min(avail / 2, std::max(scRowH() * 4, avail * 28 / 100));
}

void hiLayout(HWND w) {
    RECT rc;
    GetClientRect(w, &rc);
    const int top = g.statusH, bottom = std::max(top, (int)rc.bottom - g.statusH), dh = hiDescH(w), px = edgeW(), pad = scPx(8);
    const int listH = std::max(0, bottom - top - dh - px);
    MoveWindow(hiList(w), 0, top, rc.right, listH, TRUE);
    MoveWindow(hiDescBox(w), pad, top + listH + px + pad, std::max(0, (int)rc.right - pad), std::max(0, dh - pad), TRUE);
    InvalidateRect(w, nullptr, FALSE);
}

enum HiMenuIds { HIM_DIFF = 1, HIM_GET, HIM_LATEST, HIM_COPYREV, HIM_COPYDESC, HIM_REFRESH };

void hiCommand(HWND w, UINT cmd) {
    const int i = hiSelection(w);
    const bool have = i >= 0 && (size_t)i < g_history.size();
    switch (cmd) {
    case HIM_DIFF:
        if (have && hiFront(w)) {
            const Revision r = g_history[(size_t)i];
            diffAgainstRevision(r);
            scToEditor();
        }
        break;
    case HIM_GET:
        if (have && hiFront(w)) {
            const Revision r = g_history[(size_t)i];
            if (getRevision(w, r)) scToEditor();
        }
        break;
    case HIM_LATEST:
        if (hiFront(w)) {
            diffAgainstLatest();
            scToEditor();
        }
        break;
    case HIM_COPYREV:
        if (have) setClipboard(g_history[(size_t)i].change, false);
        break;
    case HIM_COPYDESC:
        if (have) setClipboard(g_history[(size_t)i].desc, false);
        break;
    case HIM_REFRESH:  // read again, in the background
        g_hiStale = true;
        g_hiAsked.clear();
        hiFollow();
        spinKick();
        break;
    }
    if (g_hiWnd == w) InvalidateRect(hiList(w), nullptr, FALSE);  // the revision diffed against may be another now
}

void hiMenu(HWND w, POINT pt) {
    const int i = hiSelection(w);
    const UINT none = i >= 0 && (size_t)i < g_history.size() ? 0 : MF_GRAYED;
    const DocState* d = hiDoc();
    const bool p4 = g_hi.kind == VcsKind::Perforce;
    HMENU m = CreatePopupMenu();
    AppendMenuW(m, MF_STRING | none, HIM_DIFF, L"&Diff Against This Revision\tEnter");
    AppendMenuW(m, MF_STRING | none, HIM_GET, L"&Get This Revision...");
    AppendMenuW(m, MF_SEPARATOR, 0, nullptr);
    AppendMenuW(m, MF_STRING | (d && !d->baseSpec.empty() ? 0 : MF_GRAYED), HIM_LATEST, L"Diff Against &Latest");
    AppendMenuW(m, MF_SEPARATOR, 0, nullptr);
    AppendMenuW(m, MF_STRING | none, HIM_COPYREV, p4 ? L"&Copy Change Number\tCtrl+C" : L"&Copy Commit Hash\tCtrl+C");
    AppendMenuW(m, MF_STRING | none, HIM_COPYDESC, L"Copy D&escription");
    AppendMenuW(m, MF_SEPARATOR, 0, nullptr);
    AppendMenuW(m, MF_STRING, HIM_REFRESH, L"&Refresh\tCtrl+R");
    // The file whose history it is: what can be done with it, as everywhere files are shown.
    FileMenu fm;
    const std::wstring path = g_hi.path;
    if (!path.empty()) {
        fm.count = 1;
        fm.first = path;
        fm.kind = p4 ? 2 : 1;
        fm.onDisk = GetFileAttributesW(path.c_str()) != INVALID_FILE_ATTRIBUTES;
        HMENU file = CreatePopupMenu();
        fileMenuAdd(file, fm);
        AppendMenuW(m, MF_SEPARATOR, 0, nullptr);
        AppendMenuW(m, MF_POPUP, (UINT_PTR)file, L"Fi&le");
    }
    const UINT cmd = scMenu(w, m, pt);
    if (!path.empty() && fileMenuRun(cmd, fm, [path]() { return std::vector<std::wstring>(1, path); }, w, pt)) return;
    if (cmd && g_hiWnd == w) hiCommand(w, cmd);
}

// The description box: Tab, Esc and Ctrl+R are the panel's.
LRESULT CALLBACK scEditProc(HWND e, UINT msg, WPARAM wp, LPARAM lp, UINT_PTR, DWORD_PTR) {
    if (msg == WM_KEYDOWN && (wp == VK_TAB || wp == VK_ESCAPE || (wp == 'R' && GetKeyState(VK_CONTROL) < 0))) {
        const int cmd = wp == VK_TAB ? SCK_TAB : wp == VK_ESCAPE ? SCK_ESC : SCK_REFRESH;
        SendMessageW(GetParent(e), WM_COMMAND, MAKEWPARAM(cmd, 0), (LPARAM)e);
        return 0;
    }
    if (msg == WM_CHAR && (wp == L'\t' || wp == 27 || wp == 18)) return 0;  // 18: Ctrl+R
    if (msg == WM_CHAR && wp == 1) {  // Ctrl+A
        SendMessageW(e, EM_SETSEL, 0, -1);
        return 0;
    }
    return DefSubclassProc(e, msg, wp, lp);
}

LRESULT CALLBACK hiProc(HWND w, UINT msg, WPARAM wp, LPARAM lp) {
    LRESULT res = 0;
    if (scCommon(w, msg, wp, lp, res)) return res;
    switch (msg) {
    case WM_CREATE: {
        scList(w, IDC_H_LIST, LVS_SINGLESEL, g.pal.bg);
        HWND e = CreateWindowExW(0, UI_EDIT, L"", WS_CHILD | WS_VISIBLE | WS_TABSTOP | ES_MULTILINE | ES_READONLY | ES_AUTOVSCROLL, 0, 0, 0, 0,
                                 w, (HMENU)(INT_PTR)IDC_H_DESC, g.inst, nullptr);
        SendMessageW(e, WM_SETFONT, (WPARAM)g.uiFont, FALSE);
        SetWindowSubclass(e, scEditProc, 1, 0);
        return 0;
    }
    case WM_SIZE: hiLayout(w); return 0;
    case WM_SETFOCUS: SetFocus(hiList(w)); return 0;
    case WM_PAINT: {
        PAINTSTRUCT ps;
        HDC dc = BeginPaint(w, &ps);
        RECT rc;
        GetClientRect(w, &rc);
        const RECT st = scStatusRect(w);
        const int px = edgeW(), pad = scPx(8), dh = hiDescH(w);
        const bool p4 = g_hi.kind == VcsKind::Perforce;
        // The headings of the columns.
        fillRect(dc, 0, 0, rc.right, g.statusH, g.pal.face);
        fillRect(dc, 0, g.statusH - px, rc.right, g.statusH, g.pal.border);
        HGDIOBJ of = SelectObject(dc, g.uiFont);
        SetBkMode(dc, TRANSPARENT);
        const HiCols c = hiCols();
        const auto head = [&](int from, int to, const wchar_t* t) {
            RECT hr = {from, 0, std::min((int)rc.right, to) - pad, g.statusH - px};
            scText(dc, hr, t, g.pal.faceDim);
        };
        head(c.rev, c.change, p4 ? L"Rev" : L"Commit");
        if (p4) head(c.change, c.date, L"Change");
        head(c.date, c.user, L"Date");
        head(c.user, c.action, p4 ? L"User" : L"Author");
        head(c.action, c.desc, L"Action");
        head(c.desc, (int)rc.right + pad, L"Description");
        SelectObject(dc, of);
        // Around the description box.
        fillRect(dc, 0, st.top - dh - px, rc.right, st.top - dh, g.pal.border);
        fillRect(dc, 0, st.top - dh, rc.right, st.top, g.pal.bg);
        scStatusStrip(dc, st, std::to_wstring(g_history.size()) + (g_history.size() == 1 ? L" revision" : L" revisions"), g_hi.path, !g_hiAsked.empty());
        EndPaint(w, &ps);
        return 0;
    }
    case WM_DRAWITEM:
        if (wp == IDC_H_LIST) {
            hiDrawRow((const DRAWITEMSTRUCT*)lp);
            return TRUE;
        }
        break;
    case WM_NOTIFY: {
        const NMHDR* nm = (const NMHDR*)lp;
        if (nm->idFrom != IDC_H_LIST || g_hiFilling) break;
        if (nm->code == LVN_ITEMCHANGED) {
            const NMLISTVIEW* lv = (const NMLISTVIEW*)lp;
            if ((lv->uNewState & LVIS_SELECTED) && !(lv->uOldState & LVIS_SELECTED)) hiDesc(w);
        } else if (nm->code == NM_DBLCLK) {
            hiCommand(w, HIM_DIFF);
        }
        break;
    }
    case WM_COMMAND:
        switch (LOWORD(wp)) {
        case SCK_ENTER: hiCommand(w, HIM_DIFF); return 0;
        case SCK_ESC: scToEditor(); return 0;
        case SCK_TAB: SetFocus((HWND)lp == hiList(w) ? hiDescBox(w) : hiList(w)); return 0;
        case SCK_REFRESH: hiCommand(w, HIM_REFRESH); return 0;
        case SCK_COPY: hiCommand(w, HIM_COPYREV); return 0;
        }
        break;
    case WM_CONTEXTMENU:
        if ((HWND)wp != hiDescBox(w)) hiMenu(w, scMenuPoint(hiList(w), lp));
        return 0;
    case WM_DESTROY:
        if (g_hiWnd != w) return 0;  // (another window took its place already)
        g_hiWnd = nullptr;
        g_hi = HiState();
        g_history.clear();
        return 0;
    }
    return DefWindowProcW(w, msg, wp, lp);
}

// Source Control > File History: of the file in front.
void hiFollow();

void cmdHistory(bool show) {
    // The panel comes at once; the history is read in the background (hiFollow), with a spinner meanwhile.
    if (!g_hiWnd) {
        g_hiWnd = scCreate(kHiClass);
        if (!g_hiWnd) return;
        hiFill(g_hiWnd);
    }
    hiFollow();
    spinKick();
    if (!show) {
        dockInvalidate();  // the caption names the file
        return;
    }
    dockFront(DP_HISTORY);  // (also puts the file's name in the caption)
    SetFocus(hiList(g_hiWnd));
}

// ---- all three

// The theme, the fonts or the DPI changed.
void scTheme() {
    if (g_scBold) {
        DeleteObject(g_scBold);
        g_scBold = nullptr;
    }
    if (g_clWnd) scThemeList(clTree(g_clWnd), g.pal.bg);
    if (g_wsWnd) {
        InvalidateRect(wsViewList(g_wsWnd), nullptr, FALSE);
        scThemeList(wsFileList(g_wsWnd), g.pal.bg);
    }
    if (g_hiWnd) {
        scThemeList(hiList(g_hiWnd), g.pal.bg);
        SendMessageW(hiDescBox(g_hiWnd), WM_SETFONT, (WPARAM)g.uiFont, TRUE);
    }
    for (HWND w : {g_clWnd, g_wsWnd, g_hiWnd}) {
        if (!w) continue;
        SendMessageW(w, WM_SIZE, 0, 0);  // lay out again: the strips follow the font
        RedrawWindow(w, nullptr, nullptr, RDW_INVALIDATE | RDW_FRAME | RDW_ALLCHILDREN);
    }
}

// The editor is closing: the panels go first, while what they use is still there.
void scCloseAll() {
    for (HWND w : {g_clWnd, g_wsWnd, g_hiWnd})
        if (w) DestroyWindow(w);
}

u64 findFrom(const std::string& nd, u64 from, bool down, bool matchCase, bool word) {
    const u64 size = g.d->doc.size();
    for (;;) {
        u64 hit = down ? g.d->doc.searchFwd(nd, from, size, matchCase, searchProgress)
                       : g.d->doc.searchBack(nd, 0, from, matchCase, searchProgress);
        if (hit == NPOS || !word || wholeWordAt(hit, nd.size())) return hit;
        if (down) {
            from = hit + 1;
        } else {
            if (hit + nd.size() <= 1) return NPOS;
            from = hit + nd.size() - 1;
        }
    }
}

bool findNext(bool down) {
    std::string nd = toDocBytes(g.findBuf, lstrlenW(g.findBuf));
    if (nd.empty()) return false;
    HCURSOR old = SetCursor(LoadCursorW(nullptr, IDC_WAIT));
    u64 hit = findFrom(nd, down ? selMax() : selMin(), down, g.findCase, g.findWord);
    if (hit == NPOS) hit = findFrom(nd, down ? 0 : g.d->doc.size(), down, g.findCase, g.findWord);  // wrap around
    SetCursor(old);
    if (findBarOpen()) updateFindStatus(hit);
    if (hit == NPOS && findBarOpen()) return false;
    if (hit == NPOS) {
        std::wstring msg = std::wstring(L"Cannot find \"") + g.findBuf + L"\"";
        msgBox(g.frame, msg.c_str(), kAppName, MB_OK | MB_ICONINFORMATION);
        return false;
    }
    g.d->anchor = hit;
    g.d->caret = hit + nd.size();
    g.d->wantCol = -1;
    g.d->doc.breakCoalesce();
    g.revealCenter = true;
    refresh(true);
    return true;
}

bool selectionMatches(const std::string& nd) {
    if (!hasSel() || selMax() - selMin() != nd.size()) return false;
    return g.d->doc.searchFwd(nd, selMin(), selMax(), g.findCase) == selMin();
}

void replaceOne() {
    std::string nd = toDocBytes(g.findBuf, lstrlenW(g.findBuf));
    std::string rp = toDocBytes(g.replBuf, lstrlenW(g.replBuf));
    if (nd.empty()) return;
    if (selectionMatches(nd)) {
        g.d->doc.breakCoalesce();
        replaceSel((const u8*)rp.data(), rp.size(), false);
    }
    findNext(true);
}

void replaceAll() {
    std::string nd = toDocBytes(g.findBuf, lstrlenW(g.findBuf));
    std::string rp = toDocBytes(g.replBuf, lstrlenW(g.replBuf));
    if (nd.empty()) return;
    HCURSOR old = SetCursor(LoadCursorW(nullptr, IDC_WAIT));
    u64 pos = 0, count = 0;
    g.d->doc.beginGroup();
    for (;;) {
        u64 hit = findFrom(nd, pos, true, g.findCase, g.findWord);
        if (hit == NPOS) break;
        g.d->doc.erase(hit, nd.size());
        g.d->doc.insert(hit, (const u8*)rp.data(), rp.size());
        pos = hit + rp.size();
        count++;
    }
    g.d->doc.endGroup();
    SetCursor(old);
    afterEdit(std::min(g.d->caret, g.d->doc.size()));
    wchar_t b[96];
    swprintf(b, 96, L"Replaced %llu", (unsigned long long)count);
    if (findBarOpen()) {
        g_findBar.status = b;
        g_findBar.noMatch = count == 0;
        InvalidateRect(g_findBar.wnd, nullptr, FALSE);
    } else {
        msgBox(g.frame, b, kAppName, MB_OK | MB_ICONINFORMATION);
    }
}

// ---- the editor's find / replace bar

// The bar is the file's: it sits at the top of the file being edited, under
// its tab (see docAttach), and goes with it to whichever group or window it is in.
bool g_findOn = false;
bool findBarOpen() { return g_findBar.wnd && g_findOn; }

std::string findNeedle() { return toDocBytes(g.findBuf, lstrlenW(g.findBuf)); }

// "3 of 12": counts matches (files up to 16 MB; beyond that just found / not found).
void updateFindStatus(u64 hit) {
    std::string nd = findNeedle();
    g_findBar.noMatch = false;
    if (nd.empty()) {
        g_findBar.status.clear();
    } else if (hit == NPOS) {
        g_findBar.status = L"No results";
        g_findBar.noMatch = true;
    } else if (g.d->doc.size() <= (16u << 20)) {
        u64 total = 0, index = 0, pos = 0;
        for (;;) {
            u64 h = findFrom(nd, pos, true, g.findCase, g.findWord);
            if (h == NPOS || total > 999999) break;
            total++;
            if (h <= hit) index = total;
            pos = h + std::max<u64>(1, nd.size());
        }
        wchar_t b[64];
        swprintf(b, 64, L"%llu of %llu", (unsigned long long)index, (unsigned long long)total);
        g_findBar.status = b;
    } else {
        g_findBar.status = L"Found";
    }
    if (g_findBar.wnd) InvalidateRect(g_findBar.wnd, nullptr, FALSE);
    if (g_findBar.edit) InvalidateRect(g_findBar.edit, nullptr, TRUE);
}

// Searches from `from` (wrapping), selects the hit and keeps the focus where it is.
bool findAndSelect(u64 from, bool down) {
    std::string nd = findNeedle();
    if (nd.empty()) {
        updateFindStatus(NPOS);
        return false;
    }
    HCURSOR old = SetCursor(LoadCursorW(nullptr, IDC_WAIT));
    u64 hit = findFrom(nd, from, down, g.findCase, g.findWord);
    if (hit == NPOS) hit = findFrom(nd, down ? 0 : g.d->doc.size(), down, g.findCase, g.findWord);  // wrap around
    SetCursor(old);
    if (hit != NPOS) {
        g.d->anchor = hit;
        g.d->caret = hit + nd.size();
        g.d->wantCol = -1;
        g.d->doc.breakCoalesce();
        g.revealCenter = true;
        refresh(true);
    }
    updateFindStatus(hit);
    InvalidateRect(g.view, nullptr, FALSE);  // match highlights
    return hit != NPOS;
}

void openFindBar(bool replace) {
    // Start from the selection when it is short and on one line.
    if (hasSel() && selMax() - selMin() < 200) {
        std::string s = g.d->doc.text(selMin(), selMax() - selMin());
        if (s.find('\n') == std::string::npos && s.find('\r') == std::string::npos) {
            std::wstring w = fromDocBytes(s);
            lstrcpynW(g.findBuf, w.c_str(), 256);
            SetWindowTextW(g_findBar.edit, g.findBuf);
        }
    }
    g_findBar.twoRows = replace;
    for (BarButton& bt : g_findBar.buttons) {
        if (bt.id == BAR_CASE) bt.on = g.findCase;
        if (bt.id == BAR_WORD) bt.on = g.findWord;
        if (bt.id == BAR_REPLMODE) bt.on = replace;
    }
    g_findOn = true;
    layoutFrame();  // (the file's panel places it, and shows it)
    barLayout(g_findBar);
    SetFocus(replace && GetWindowTextLengthW(g_findBar.edit) > 0 ? g_findBar.edit2 : g_findBar.edit);
    SendMessageW(GetFocus(), EM_SETSEL, 0, -1);
    updateFindStatus(lstrlenW(g.findBuf) && hasSel() && selectionMatches(findNeedle()) ? selMin() : NPOS);
    if (!lstrlenW(g.findBuf)) g_findBar.status.clear();
    InvalidateRect(g_findBar.wnd, nullptr, FALSE);
    InvalidateRect(g.view, nullptr, FALSE);
}

void closeFindBar() {
    if (!findBarOpen()) return;
    g_findOn = false;
    ShowWindow(g_findBar.wnd, SW_HIDE);
    layoutFrame();
    SetFocus(g.view);
    InvalidateRect(g.view, nullptr, FALSE);
}

void showFind(bool replace) { openFindBar(replace); }

void onFindBarAction(int id) {
    switch (id) {
    case BAR_ENTER:
    case BAR_NEXT: findAndSelect(selMax(), true); break;
    case BAR_SHIFTENTER:
    case BAR_PREV: findAndSelect(selMin(), false); break;
    case BAR_ESC:
    case BAR_CLOSE: closeFindBar(); break;
    case BAR_CASE:
    case BAR_WORD:
        for (BarButton& bt : g_findBar.buttons)
            if (bt.id == id) {
                bt.on = !bt.on;
                (id == BAR_CASE ? g.findCase : g.findWord) = bt.on;
            }
        findAndSelect(selMin(), true);  // the current match may no longer count
        break;
    case BAR_REPLMODE: openFindBar(!g_findBar.twoRows); break;
    case BAR_REPLACE: {
        std::wstring r = editText(g_findBar.edit2);
        lstrcpynW(g.replBuf, r.c_str(), 256);
        replaceOne();
        break;
    }
    case BAR_REPLACEALL: {
        std::wstring r = editText(g_findBar.edit2);
        lstrcpynW(g.replBuf, r.c_str(), 256);
        replaceAll();
        break;
    }
    }
    if (findBarOpen() && GetFocus() == g.view && id != BAR_ESC && id != BAR_CLOSE) SetFocus(g_findBar.edit);
}

// Typing in the find box searches straight away, from where the current match starts.
void onFindBarChanged() {
    std::wstring t = editText(g_findBar.edit);
    lstrcpynW(g.findBuf, t.c_str(), 256);
    findAndSelect(hasSel() ? selMin() : g.d->caret, true);
}

void setupFindBar() {
    createBar(g_findBar, g.frame, true);
    g_findBar.label1 = L"Find";
    g_findBar.label2 = L"Replace";
    g_findBar.buttons = {
        {BAR_CASE, L"Aa", 0, true, g.findCase, 0, {}, L"Match case"},
        {BAR_WORD, L"ab", 0, true, g.findWord, 0, {}, L"Whole word"},
        {BAR_PREV, nullptr, GLYPH_UP, false, false, 0, {}, L"Previous (Shift+Enter)"},
        {BAR_NEXT, nullptr, GLYPH_DOWN, false, false, 0, {}, L"Next (Enter)"},
        {BAR_REPLMODE, L"Replace", 0, true, false, 0, {}, L"Show replace (Ctrl+H)"},
        {BAR_CLOSE, nullptr, GLYPH_CLOSE, false, false, 0, {}, L"Close (Esc)"},
        {BAR_REPLACE, L"Replace", 0, false, false, 1, {}, L"Replace (Enter)"},
        {BAR_REPLACEALL, L"Replace All", 0, false, false, 1, {}, L"Replace all (Shift+Enter)"},
    };
    g_findBar.action = onFindBarAction;
    g_findBar.changed = onFindBarChanged;
}

// What else in the file is the same as the selection (one line, not too
// long), or as the word at the caret: drawn behind those places, as VS Code
// does. Worked out again only when the text, the caret or the selection moved.
struct SameText {
    std::string nd;
    bool word = false;  // whole words only (the word at the caret)
};
const SameText& sameText() {
    static SameText st;
    static u64 ver = NPOS, ca = NPOS, an = NPOS;
    static const DocState* of = nullptr;
    if (g.d == of && g.d->doc.version() == ver && g.d->caret == ca && g.d->anchor == an) return st;
    of = g.d;
    ver = g.d->doc.version();
    ca = g.d->caret;
    an = g.d->anchor;
    st = SameText();
    if (multi()) return st;
    if (hasSel()) {
        if (selMax() - selMin() > 200) return st;
        std::string t = g.d->doc.text(selMin(), selMax() - selMin());
        if (t.find_first_of("\r\n") != std::string::npos || t.find_first_not_of(" \t") == std::string::npos) return st;
        st.nd = t;
    } else if (g.d->lang) {  // (in code, as VS Code: not in plain text)
        u64 a, b;
        wordAt(g.d->doc, g.d->caret, a, b);
        if (b <= a || b - a > 100 || !isWordByte(g.d->doc.at(a))) return st;
        st.nd = g.d->doc.text(a, b - a);
        st.word = true;
    }
    return st;
}

// Match highlights for one editor row (visible rows only, so this is cheap).
void paintRowMatches(HDC dc, const Row& r, int y, const LayoutCfg& c) {
    if (!findBarOpen()) {
        const SameText& st = sameText();
        const std::string& nd = st.nd;
        if (nd.empty() || r.end <= r.start || r.end - r.start > (1u << 16)) return;
        const COLORREF col = st.word ? blend(g.pal.fg, g.pal.bg, 16) : blend(RGB(173, 214, 255), g.pal.bg, g.pal.dark ? 15 : 30);
        const u64 from = r.start > nd.size() ? r.start - nd.size() + 1 : 0;
        const u64 to = std::min(g.d->doc.size(), r.end + nd.size() - 1);
        for (u64 pos = from; pos < to;) {
            const u64 h = g.d->doc.searchFwd(nd, pos, to, true);
            if (h == NPOS) break;
            pos = h + 1;
            if (st.word && !wholeWordAt(h, nd.size())) continue;
            if (hasSel() && h == selMin()) continue;  // (the selection itself is drawn as one)
            const u64 a = std::max(h, r.start), b = std::min(h + nd.size(), r.end);
            if (b <= a) continue;
            const int c0 = colOf(g.d->doc, r, a, c), c1 = colOf(g.d->doc, r, b, c);
            const int x0 = std::max(g.gutterPx, g.gutterPx + (c0 - g.d->hcol) * g.cw);
            const int x1 = std::min(g.cliW, g.gutterPx + (c1 - g.d->hcol) * g.cw);
            if (x1 > x0) fillRect(dc, x0, y, x1, y + g.ch, col);
        }
        return;
    }
    const std::string nd = findNeedle();
    if (nd.empty() || nd.size() > 255 || r.end <= r.start || r.end - r.start > (1u << 16)) return;
    // Search a little past the row so matches that cross its edge still show.
    const u64 from = r.start > nd.size() ? r.start - nd.size() + 1 : 0;
    u64 to = std::min(g.d->doc.size(), r.end + nd.size() - 1);
    u64 pos = from;
    while (pos < to) {
        u64 h = g.d->doc.searchFwd(nd, pos, to, g.findCase);
        if (h == NPOS) break;
        pos = h + 1;
        if (g.findWord && !wholeWordAt(h, nd.size())) continue;
        u64 a = std::max(h, r.start), b = std::min(h + nd.size(), r.end);
        if (b <= a) continue;
        int c0 = colOf(g.d->doc, r, a, c), c1 = colOf(g.d->doc, r, b, c);
        int x0 = std::max(g.gutterPx, g.gutterPx + (c0 - g.d->hcol) * g.cw);
        int x1 = std::min(g.cliW, g.gutterPx + (c1 - g.d->hcol) * g.cw);
        if (x1 > x0) fillRect(dc, x0, y, x1, y + g.ch, blend(RGB(255, 200, 40), g.pal.bg, g.pal.dark ? 35 : 45));
    }
}

INT_PTR CALLBACK gotoProc(HWND dlg, UINT msg, WPARAM wp, LPARAM lp) {
    if (INT_PTR br = dialogTheme(dlg, msg, wp, lp)) return br;
    switch (msg) {
    case WM_INITDIALOG:
        if (g.d->doc.linesKnown()) {
            wchar_t b[32];
            swprintf(b, 32, L"%llu", (unsigned long long)g.d->doc.lineOf(g.d->caret) + 1);
            SetDlgItemTextW(dlg, IDC_LINE, b);
            SendDlgItemMessageW(dlg, IDC_LINE, EM_SETSEL, 0, -1);
        }
        return TRUE;
    case WM_COMMAND:
        if (LOWORD(wp) == IDOK) {
            wchar_t b[32] = L"";
            GetDlgItemTextW(dlg, IDC_LINE, b, 32);
            g.gotoLine = wcstoull(b, nullptr, 10);
            EndDialog(dlg, 1);
            return TRUE;
        }
        if (LOWORD(wp) == IDCANCEL) {
            EndDialog(dlg, 0);
            return TRUE;
        }
        break;
    }
    return FALSE;
}

void cmdGoto() {
    if (!g.d->doc.linesKnown()) {
        msgBox(g.frame, L"Lines are still being counted for this file. Try again in a moment.", kAppName,
               MB_OK | MB_ICONINFORMATION);
        return;
    }
    if (DialogBoxParamW(g.inst, MAKEINTRESOURCEW(IDD_GOTO), g.frame, gotoProc, 0) != 1) return;
    u64 total = g.d->doc.newlineCount() + 1;
    u64 line = g.gotoLine < 1 ? 1 : (g.gotoLine > total ? total : g.gotoLine);
    g.revealCenter = true;
    moveCaret(g.d->doc.lineStart(line - 1), false);
}

// ====================================================================== settings

std::wstring settingsPath(bool create) {
    wchar_t dir[MAX_PATH];
    DWORD n = GetEnvironmentVariableW(L"APPDATA", dir, MAX_PATH);
    if (n == 0 || n >= MAX_PATH) return L"";
    std::wstring d = std::wstring(dir) + L"\\JustNotepad";
    if (create) CreateDirectoryW(d.c_str(), nullptr);
    return d + L"\\settings.ini";
}

RECT g_savedRect = {CW_USEDEFAULT, CW_USEDEFAULT, 0, 0};
bool g_savedMax = false;

int g_p4InFile = 0;  // how many Perforce connections the settings file has

void loadSettings() {
    std::wstring p = settingsPath(false);
    if (p.empty() || GetFileAttributesW(p.c_str()) == INVALID_FILE_ATTRIBUTES) return;
    const wchar_t* f = p.c_str();
    wchar_t face[LF_FACESIZE];
    GetPrivateProfileStringW(L"view", L"font", L"Consolas", face, LF_FACESIZE, f);
    g.fontFace = face;
    g.fontPt = (int)GetPrivateProfileIntW(L"view", L"size", 11, f);
    if (g.fontPt < 6 || g.fontPt > 72) g.fontPt = 11;
    g.wrap = GetPrivateProfileIntW(L"view", L"wrap", 0, f) != 0;
    g.lineNumbers = GetPrivateProfileIntW(L"view", L"lineNumbers", 1, f) != 0;
    g.themeMode = (int)GetPrivateProfileIntW(L"view", L"theme", 0, f);
    g.highlight = GetPrivateProfileIntW(L"view", L"highlight", 1, f) != 0;
    g.sideOn = GetPrivateProfileIntW(L"view", L"sidePane", 1, f) != 0;
    g.showWs = GetPrivateProfileIntW(L"view", L"whitespace", 0, f) != 0;
    g.minimap = GetPrivateProfileIntW(L"view", L"minimap", 1, f) != 0;
    g.mmChars = GetPrivateProfileIntW(L"view", L"minimapCharacters", 1, f) != 0;
    g.mmSliderAlways = GetPrivateProfileIntW(L"view", L"minimapSlider", 0, f) != 0;
    g_fv.split = std::clamp((int)GetPrivateProfileIntW(L"view", L"folderSplit", 200, f), 80, 600) / 1000.0;
    g_fvStartOn = GetPrivateProfileIntW(L"view", L"folderView", 0, f) != 0;
    loadDockSettings(f);
    g.termSplit = std::clamp((int)GetPrivateProfileIntW(L"view", L"terminalSplit", 320, f), 80, 850) / 1000.0;
    g.recent.clear();
    for (int i = 0; i < 12; i++) {
        wchar_t key[16], val[MAX_PATH * 4];
        swprintf(key, 16, L"f%d", i);
        GetPrivateProfileStringW(L"recent", key, L"", val, MAX_PATH * 4, f);
        if (val[0]) g.recent.push_back(val);
    }
    g.diffSplit = std::clamp((int)GetPrivateProfileIntW(L"view", L"diffSplit", 500, f), 50, 950) / 1000.0;
    g.sideSplit = std::clamp((int)GetPrivateProfileIntW(L"view", L"sideSplit", 420, f), 100, 900) / 1000.0;
    if (g.themeMode < 0 || g.themeMode > 2) g.themeMode = 0;
    int w = (int)GetPrivateProfileIntW(L"window", L"w", 0, f);
    int h = (int)GetPrivateProfileIntW(L"window", L"h", 0, f);
    if (w > 100 && h > 100) {
        g_savedRect.left = (int)GetPrivateProfileIntW(L"window", L"x", 0, f) - 100000;
        g_savedRect.top = (int)GetPrivateProfileIntW(L"window", L"y", 0, f) - 100000;
        g_savedRect.right = w;
        g_savedRect.bottom = h;
    }
    g_savedMax = GetPrivateProfileIntW(L"window", L"max", 0, f) != 0;

    VcsConnection c;
    wchar_t buf[1024];
    auto str = [&](const wchar_t* key) {
        GetPrivateProfileStringW(L"vcs", key, L"", buf, 1024, f);
        return std::wstring(buf);
    };
    std::wstring only = str(L"use");
    c.only = only == L"git" ? VcsKind::Git : only == L"perforce" ? VcsKind::Perforce : VcsKind::None;
    c.gitExe = str(L"gitExe");
    c.p4Exe = str(L"p4Exe");
    // Perforce connections: the first under p4Port, p4User ..., the others numbered from 2.
    const int n = std::clamp((int)GetPrivateProfileIntW(L"vcs", L"p4Count", 1, f), 0, 64);
    g_p4InFile = n;
    for (int i = 1; i <= n; i++) {
        const std::wstring k = i == 1 ? std::wstring() : std::to_wstring(i);
        P4Connection p;
        p.port = str((L"p4Port" + k).c_str());
        p.user = str((L"p4User" + k).c_str());
        p.client = str((L"p4Client" + k).c_str());
        p.root = str((L"p4Root" + k).c_str());
        if (!p.port.empty() || !p.user.empty() || !p.client.empty() || !p.root.empty()) c.p4.push_back(p);
    }
    c.autoCheckout = GetPrivateProfileIntW(L"vcs", L"autoCheckout", 1, f) != 0;
    setVcsConnection(c);
}

void putInt(const wchar_t* sec, const wchar_t* key, int v, const wchar_t* file) {
    wchar_t b[32];
    swprintf(b, 32, L"%d", v);
    WritePrivateProfileStringW(sec, key, b, file);
}

void saveSettings() {
    if (g_panelsPending) return;  // the panels are not open yet: what would be saved is not the layout
    std::wstring p = settingsPath(true);
    if (p.empty()) return;
    const wchar_t* f = p.c_str();
    WritePrivateProfileStringW(L"view", L"font", g.fontFace.c_str(), f);
    putInt(L"view", L"size", g.fontPt, f);
    putInt(L"view", L"wrap", (g.diffOn ? g.wrapBeforeDiff : g.wrap) ? 1 : 0, f);
    putInt(L"view", L"lineNumbers", g.lineNumbers ? 1 : 0, f);
    putInt(L"view", L"theme", g.themeMode, f);
    putInt(L"view", L"highlight", g.highlight ? 1 : 0, f);
    putInt(L"view", L"sidePane", g.sideOn ? 1 : 0, f);
    putInt(L"view", L"whitespace", g.showWs ? 1 : 0, f);
    putInt(L"view", L"minimap", g.minimap ? 1 : 0, f);
    putInt(L"view", L"minimapCharacters", g.mmChars ? 1 : 0, f);
    putInt(L"view", L"minimapSlider", g.mmSliderAlways ? 1 : 0, f);
    putInt(L"view", L"terminalSplit", (int)(g.termSplit * 1000 + 0.5), f);
    putInt(L"view", L"folderView", g_fv.on ? 1 : 0, f);
    saveDock();
    putInt(L"view", L"folderSplit", (int)(g_fv.split * 1000 + 0.5), f);

    putInt(L"view", L"diffSplit", (int)(g.diffSplit * 1000 + 0.5), f);
    putInt(L"view", L"sideSplit", (int)(g.sideSplit * 1000 + 0.5), f);
    WINDOWPLACEMENT wp = {};
    wp.length = sizeof(wp);
    if (GetWindowPlacement(g.frame, &wp)) {
        // Coordinates can be negative on multi-monitor setups; store them offset.
        putInt(L"window", L"x", wp.rcNormalPosition.left + 100000, f);
        putInt(L"window", L"y", wp.rcNormalPosition.top + 100000, f);
        putInt(L"window", L"w", wp.rcNormalPosition.right - wp.rcNormalPosition.left, f);
        putInt(L"window", L"h", wp.rcNormalPosition.bottom - wp.rcNormalPosition.top, f);
        putInt(L"window", L"max",
               wp.showCmd == SW_SHOWMAXIMIZED || (wp.showCmd == SW_SHOWMINIMIZED && (wp.flags & WPF_RESTORETOMAXIMIZED)) ? 1 : 0, f);
    }
    VcsConnection c = vcsConnection();
    WritePrivateProfileStringW(L"vcs", L"use",
                               c.only == VcsKind::Git ? L"git" : c.only == VcsKind::Perforce ? L"perforce" : L"auto", f);
    WritePrivateProfileStringW(L"vcs", L"gitExe", c.gitExe.c_str(), f);
    WritePrivateProfileStringW(L"vcs", L"p4Exe", c.p4Exe.c_str(), f);
    putInt(L"vcs", L"p4Count", (int)c.p4.size(), f);
    const int upTo = std::max(g_p4InFile, (int)c.p4.size());
    g_p4InFile = (int)c.p4.size();
    for (int i = 1; i <= upTo; i++) {
        const std::wstring k = i == 1 ? std::wstring() : std::to_wstring(i);
        const bool has = i <= (int)c.p4.size();
        const P4Connection p = has ? c.p4[(size_t)i - 1] : P4Connection();
        // (Those past the last are taken out of the file.)
        WritePrivateProfileStringW(L"vcs", (L"p4Port" + k).c_str(), has ? p.port.c_str() : nullptr, f);
        WritePrivateProfileStringW(L"vcs", (L"p4User" + k).c_str(), has ? p.user.c_str() : nullptr, f);
        WritePrivateProfileStringW(L"vcs", (L"p4Client" + k).c_str(), has ? p.client.c_str() : nullptr, f);
        WritePrivateProfileStringW(L"vcs", (L"p4Root" + k).c_str(), has ? p.root.c_str() : nullptr, f);
    }
    putInt(L"vcs", L"autoCheckout", c.autoCheckout ? 1 : 0, f);
}

// ====================================================================== line editing (Visual Studio keys)

void deleteLines() {
    u64 l0, l1;
    if (!selLines(l0, l1)) return;
    u64 a = g.d->doc.lineStart(l0), b = g.d->doc.lineStart(l1 + 1);
    if (l1 == lastLine() && l0 > 0) a = g.d->doc.lineStart(l0) - (g.d->crlf && a >= 2 && g.d->doc.at(a - 2) == '\r' ? 2 : 1);
    replaceRange(a, b, "", a, a);
}

void moveLines(bool up) {
    u64 l0, l1;
    if (!selLines(l0, l1)) return;
    if (up ? l0 == 0 : l1 >= lastLine()) return;
    const bool caretFirst = g.d->caret <= g.d->anchor;
    u64 sa = selMin(), sb = selMax();
    std::string block = linesText(l0, l1);
    if (up) {
        u64 p0 = g.d->doc.lineStart(l0 - 1), p1 = g.d->doc.lineStart(l0);
        std::string prev = g.d->doc.text(p0, p1 - p0);
        u64 end = g.d->doc.lineStart(l1 + 1);
        if (l1 == lastLine()) prev.erase(prev.size() - (g.d->crlf ? 2 : 1));  // block gained the break
        u64 shift = p1 - p0;
        u64 na = sa - shift, nb = sb - shift;
        replaceRange(p0, end, block + prev, caretFirst ? nb : na, caretFirst ? na : nb);
    } else {
        u64 b0 = g.d->doc.lineStart(l0), n0 = g.d->doc.lineStart(l1 + 1), n1 = g.d->doc.lineStart(l1 + 2);
        std::string next = g.d->doc.text(n0, n1 - n0);
        if (l1 + 1 == lastLine()) {  // next line is the last one: it gets the break, the block loses it
            next += eolStr();
            block.erase(block.size() - (g.d->crlf ? 2 : 1));
        }
        u64 shift = next.size();
        u64 na = sa + shift, nb = sb + shift;
        replaceRange(b0, n1, next + block, caretFirst ? nb : na, caretFirst ? na : nb);
    }
}

void duplicate() {
    if (hasSel()) {  // duplicate the selection right after itself and select the copy
        u64 a = selMin(), b = selMax();
        std::string t = g.d->doc.text(a, b - a);
        replaceRange(b, b, t, b, b + t.size());
        return;
    }
    u64 l0, l1;
    if (!selLines(l0, l1)) return;
    u64 ls = g.d->doc.lineStart(l0), off = g.d->caret - ls;
    std::string t = linesText(l0, l0);
    u64 at = g.d->doc.lineStart(l0 + 1);
    if (l0 == lastLine()) {  // last line has no break: put one before the copy
        std::string body = t.substr(0, t.size() - (g.d->crlf ? 2 : 1));
        t = eolStr() + body;
        replaceRange(at, at, t, at + strlen(eolStr()) + off, at + strlen(eolStr()) + off);
        return;
    }
    replaceRange(at, at, t, at + off, at + off);
}

// Ctrl+Enter: new line above, Ctrl+Shift+Enter: below; both keep the indent.
void openLine(bool below) {
    if (!g.d->doc.linesKnown()) return;
    u64 line = g.d->doc.lineOf(g.d->caret), ls = g.d->doc.lineStart(line);
    std::string indent;
    for (u64 p = ls; p < g.d->doc.size() && (g.d->doc.at(p) == ' ' || g.d->doc.at(p) == '\t'); p++) indent += (char)g.d->doc.at(p);
    if (below) {
        u64 next = g.d->doc.lineStart(line + 1);
        if (line == lastLine()) {
            std::string t = eolStr() + indent;
            replaceRange(g.d->doc.size(), g.d->doc.size(), t, g.d->doc.size() + t.size(), g.d->doc.size() + t.size());
        } else {
            std::string t = indent + eolStr();
            replaceRange(next, next, t, next + indent.size(), next + indent.size());
        }
    } else {
        std::string t = indent + eolStr();
        replaceRange(ls, ls, t, ls + indent.size(), ls + indent.size());
    }
}

// Tab with several lines selected indents them; Shift+Tab outdents.
void indentLines(bool out) {
    u64 l0, l1;
    if (!selLines(l0, l1)) return;
    const std::string unit = indentUnit();
    const size_t spaces = unit == "\t" ? (size_t)std::max(1, cfg().tabw) : unit.size();  // what one level of spaces is
    u64 a = g.d->doc.lineStart(l0), b = g.d->doc.lineStart(l1 + 1);
    std::string t = g.d->doc.text(a, b - a), r;
    bool atStart = true;
    for (size_t i = 0; i < t.size(); i++) {
        if (atStart) {
            atStart = false;
            if (!out) {
                if (t[i] != '\r' && t[i] != '\n') r += unit;  // (the file's own indent: a tab, or its spaces)
            } else if (t[i] == '\t') {
                continue;
            } else if (t[i] == ' ') {
                size_t k = 0;
                while (k < spaces && i + k < t.size() && t[i + k] == ' ') k++;
                i += k - 1;
                continue;
            }
        }
        r += t[i];
        if (t[i] == '\n') atStart = true;
    }
    if (r == t) return;
    // Keep the same lines selected.
    u64 end = a + r.size();
    if (l1 == lastLine()) replaceRange(a, b, r, a, end);
    else replaceRange(a, b, r, a, end);
}

// Ctrl+/: the selected lines (or the caret's) made comments with the
// language's line comment, or back again when they all are one already (as
// VS Code: the marker at the smallest indent of the lines, then a space;
// blank lines left alone). A language with only block comments gets the
// selection (or the lines) put in one, or taken out of it.
void toggleComment() {
    Doc& d = g.d->doc;
    if (multi() || !d.linesKnown()) return;
    const char* lc = langLineComment(g.d->lang);
    const char *bo = nullptr, *bc = nullptr;
    langBlockComment(g.d->lang, &bo, &bc);
    if (!lc && !bo) {
        MessageBeep(MB_OK);  // plain text: no comments
        return;
    }
    u64 l0, l1;
    if (!selLines(l0, l1)) return;
    const u64 a = d.lineStart(l0), b = std::min(d.size(), d.lineStart(l1 + 1));
    const std::string t = d.text(a, b - a);
    if (!lc) {  // a block comment around the selection, or the lines
        u64 sa = hasSel() ? selMin() : a, sb = hasSel() ? selMax() : b;
        while (sb > sa && (d.at(sb - 1) == '\n' || d.at(sb - 1) == '\r')) sb--;
        std::string x = d.text(sa, sb - sa);
        const std::string o = bo, cl = bc;
        size_t i = x.find_first_not_of(" \t\r\n"), j = x.find_last_not_of(" \t\r\n");
        std::string y;
        if (i != std::string::npos && x.compare(i, o.size(), o) == 0 && j + 1 >= cl.size() && j + 1 - cl.size() >= i + o.size() &&
            x.compare(j + 1 - cl.size(), cl.size(), cl) == 0) {  // out of it
            size_t i2 = i + o.size(), j2 = j + 1 - cl.size();
            if (i2 < j2 && x[i2] == ' ') i2++;
            if (j2 > i2 && x[j2 - 1] == ' ') j2--;
            y = x.substr(0, i) + x.substr(i2, j2 - i2) + x.substr(j + 1);
        } else {
            y = o + " " + x + " " + cl;
        }
        replaceRange(sa, sb, y, sa, sa + y.size());
        return;
    }
    const std::string mark = lc;
    // The lines, without their line breaks.
    struct L { size_t at, len, ws; bool blank; };
    std::vector<L> lines;
    size_t p = 0;
    for (u64 k = l0; k <= l1; k++) {  // (the last line may have no line break)
        size_t e = t.find('\n', p);
        if (e == std::string::npos) e = t.size();
        size_t len = e - p;
        if (len && t[p + len - 1] == '\r') len--;
        size_t ws = 0;
        while (ws < len && (t[p + ws] == ' ' || t[p + ws] == '\t')) ws++;
        lines.push_back({p, len, ws, ws == len});
        p = std::min(t.size(), e + 1);
    }
    size_t minWs = SIZE_MAX;
    bool all = true, anyText = false;
    for (const L& l : lines) {
        if (l.blank) continue;
        anyText = true;
        minWs = std::min(minWs, l.ws);
        if (t.compare(l.at + l.ws, mark.size(), mark) != 0) all = false;
    }
    if (!anyText) {  // only blank lines: they get the marker
        all = false;
        minWs = 0;
    }
    const bool remove = all;
    const std::string ins = mark + " ";
    // The new text, and for each line where it changed and by how much (to keep the selection on the same text).
    std::string r;
    std::vector<size_t> col(lines.size(), 0), rm(lines.size(), 0);
    std::vector<size_t> newAt(lines.size(), 0);
    size_t done = 0;
    for (size_t k = 0; k < lines.size(); k++) {
        const L& l = lines[k];
        r += t.substr(done, l.at - done);
        newAt[k] = r.size();
        std::string line = t.substr(l.at, l.len);
        if (remove && !l.blank) {
            size_t n = mark.size();
            if (l.ws + n < line.size() && line[l.ws + n] == ' ') n++;
            line.erase(l.ws, n);
            col[k] = l.ws;
            rm[k] = n;
        } else if (!remove && (!l.blank || !anyText)) {
            line.insert(std::min(minWs, line.size()), ins);
            col[k] = std::min(minWs, (size_t)l.len);
        }
        r += line;
        done = l.at + l.len;
    }
    r += t.substr(done);
    if (r == t) return;
    auto map = [&](u64 pos, bool start) -> u64 {
        if (pos < a) return pos;
        if (pos >= b) return pos + r.size() - t.size();
        const size_t o = (size_t)(pos - a);
        size_t k = lines.size() - 1;
        for (size_t i = 0; i + 1 < lines.size(); i++)
            if (o < lines[i + 1].at) {
                k = i;
                break;
            }
        size_t in = o - lines[k].at;
        if (remove) {
            if (rm[k] && in >= col[k] + rm[k]) in -= rm[k];
            else if (rm[k] && in > col[k]) in = col[k];
        } else if (!lines[k].blank || !anyText) {
            if (start ? in > col[k] : in >= col[k]) in += ins.size();
        }
        return a + newAt[k] + in;
    };
    const bool fwd = g.d->caret >= g.d->anchor;
    const u64 na = map(g.d->anchor, fwd && hasSel()), nc = map(g.d->caret, !fwd && hasSel());
    replaceRange(a, b, r, na, nc);
}

void changeCase(bool upper) {
    if (!hasSel()) {
        MessageBeep(MB_OK);
        return;
    }
    u64 a = selMin(), b = selMax();
    std::wstring w = fromDocBytes(g.d->doc.text(a, b - a));
    if (upper) CharUpperBuffW(&w[0], (DWORD)w.size());
    else CharLowerBuffW(&w[0], (DWORD)w.size());
    std::string t = toDocBytes(w.c_str(), (int)w.size());
    const bool caretFirst = g.d->caret < g.d->anchor;
    replaceRange(a, b, t, caretFirst ? a + t.size() : a, caretFirst ? a : a + t.size());
}

// The word at the caret, as [a, b).
bool wordAt(u64& a, u64& b) {
    a = b = g.d->caret;
    const u64 n = g.d->doc.size();
    while (a > 0 && g.d->caret - a < 4096 && isWordByte(g.d->doc.at(a - 1))) a--;
    while (b < n && b - g.d->caret < 4096 && isWordByte(g.d->doc.at(b))) b++;
    return b > a;
}

void selectWord() {
    u64 a, b;
    if (!wordAt(a, b)) return;
    g.d->anchor = a;
    g.d->caret = b;
    g.d->wantCol = -1;
    refresh(true);
}

// Ctrl+F3 / Ctrl+Shift+F3: find the next / previous place the selection (or
// the word at the caret) occurs.
void findWord(bool down) {
    std::string what;
    if (hasSel() && selMax() - selMin() < 255) {
        what = g.d->doc.text(selMin(), selMax() - selMin());
    } else {
        u64 a, b;
        if (!wordAt(a, b)) return;
        what = g.d->doc.text(a, b - a);
        g.d->anchor = a;
        g.d->caret = b;
    }
    std::wstring w = fromDocBytes(what);
    if (w.empty() || w.size() >= 255 || w.find(L'\n') != std::wstring::npos) return;
    wcscpy_s(g.findBuf, w.c_str());
    findNext(down);
}

// Ctrl+]: jump to the matching bracket; with Shift, select up to it.
void gotoBracket(bool select) {
    static const char open[] = "([{", close[] = ")]}";
    const u64 n = g.d->doc.size();
    u64 at = NPOS;
    if (g.d->caret < n && strchr("()[]{}", g.d->doc.at(g.d->caret)) && g.d->doc.at(g.d->caret)) at = g.d->caret;
    else if (g.d->caret > 0 && strchr("()[]{}", g.d->doc.at(g.d->caret - 1)) && g.d->doc.at(g.d->caret - 1)) at = g.d->caret - 1;
    if (at == NPOS) {
        MessageBeep(MB_OK);
        return;
    }
    char c = (char)g.d->doc.at(at);
    const char* o = strchr(open, c);
    int idx = o ? (int)(o - open) : (int)(strchr(close, c) - close);
    const char me = open[idx], other = close[idx];
    const bool forward = o != nullptr;
    int depth = 0;
    const u64 limit = 16ull << 20;  // give up after 16 MB
    u64 p = at, steps = 0;
    for (;;) {
        u8 ch = g.d->doc.at(p);
        if (ch == (u8)me) depth += forward ? 1 : -1;
        else if (ch == (u8)other) depth += forward ? -1 : 1;
        if (depth == 0) break;
        if (forward ? ++p >= n : p-- == 0) {
            MessageBeep(MB_OK);
            return;
        }
        if (++steps > limit) return;
    }
    // Land just after a closing bracket, on an opening one.
    u64 target = forward ? p + 1 : p;
    if (select) {
        u64 from = forward ? at : at + 1;
        g.d->anchor = std::min(from, target);
        g.d->caret = std::max(from, target);
        if (!forward) std::swap(g.d->anchor, g.d->caret);
    } else {
        g.d->caret = g.d->anchor = target;
    }
    g.d->wantCol = -1;
    refresh(true);
}

// ====================================================================== multiple carets
//
// The main caret is g.d->caret / anchor; any others are in g.d->extra. Edits
// apply to every one of them as a single undo step; the document's edit hook
// keeps all of them on the same text as it changes.

bool multi() { return !g.d->extra.empty(); }

void clearExtras() {
    g.boxActive = false;
    g.d->caretPad = 0;
    if (g.d->extra.empty()) return;
    g.d->extra.clear();
    InvalidateRect(g.view, nullptr, FALSE);
}

// Sorts the carets and merges ones that touch; the main caret stays main.
void normalizeSels() {
    if (g.d->extra.empty()) return;
    struct S { u64 caret, anchor; bool main; int pad; };
    std::vector<S> v;
    v.push_back({g.d->caret, g.d->anchor, true, g.d->caretPad});
    for (auto& e : g.d->extra) v.push_back({e.caret, e.anchor, false, e.pad});
    auto lo = [](const S& x) { return std::min(x.caret, x.anchor); };
    auto hi = [](const S& x) { return std::max(x.caret, x.anchor); };
    std::sort(v.begin(), v.end(), [&](const S& a, const S& b) { return lo(a) < lo(b); });
    std::vector<S> out;
    for (const S& x : v) {
        if (!out.empty() && (lo(x) < hi(out.back()) || (lo(x) == hi(out.back()) && (x.caret == x.anchor || out.back().caret == out.back().anchor)))) {
            S& m = out.back();
            const u64 a = std::min(lo(m), lo(x)), b = std::max(hi(m), hi(x));
            const bool fwd = m.caret >= m.anchor;
            m.anchor = fwd ? a : b;
            m.caret = fwd ? b : a;
            m.main = m.main || x.main;
            continue;
        }
        out.push_back(x);
    }
    g.d->extra.clear();
    for (const S& x : out) {
        if (x.main) {
            g.d->caret = x.caret;
            g.d->anchor = x.anchor;
            g.d->caretPad = x.pad;
        } else {
            g.d->extra.push_back({x.caret, x.anchor, x.pad});
        }
    }
}

// Runs `f` on every caret (the main one included), from the last in the text
// to the first, as one undo step. `f` gets the caret and its index in text
// order; it edits the document around it and may set where it ends up.
void editEach(const std::function<void(DocState::Sel&, size_t)>& f) {
    auto& ex = g.d->extra;
    ex.push_back({g.d->caret, g.d->anchor, g.d->caretPad});
    const size_t mainIdx = ex.size() - 1;
    std::vector<size_t> order(ex.size());
    for (size_t i = 0; i < order.size(); i++) order[i] = i;
    std::sort(order.begin(), order.end(), [&](size_t a, size_t b) {
        return std::min(ex[a].caret, ex[a].anchor) < std::min(ex[b].caret, ex[b].anchor);
    });
    g.d->doc.breakCoalesce();
    g.d->doc.beginGroup();
    for (size_t k = order.size(); k-- > 0;) f(ex[order[k]], k);
    g.d->doc.endGroup();
    g.d->doc.breakCoalesce();
    g.d->caret = ex[mainIdx].caret;
    g.d->anchor = ex[mainIdx].anchor;
    g.d->caretPad = ex[mainIdx].pad;
    ex.erase(ex.begin() + (std::ptrdiff_t)mainIdx);
    g.boxActive = false;  // the text moved under the box
    normalizeSels();
    g.d->wantCol = -1;
    g.caretOn = true;
    refresh(true);
}

// Moves every caret; `to` maps one caret to its new place.
void moveEach(bool extend, const std::function<u64(const DocState::Sel&)>& to) {
    auto one = [&](u64& caret, u64& anchor) {
        DocState::Sel s{caret, anchor};
        caret = std::min(to(s), g.d->doc.size());
        if (!extend) anchor = caret;
    };
    one(g.d->caret, g.d->anchor);
    for (auto& e : g.d->extra) {
        one(e.caret, e.anchor);
        e.pad = 0;
    }
    g.d->caretPad = 0;
    g.boxActive = false;
    normalizeSels();
    g.d->wantCol = -1;
    g.caretOn = true;
    g.d->doc.breakCoalesce();
    refresh(true);
}

void eraseSel(DocState::Sel& s) {
    const u64 a = std::min(s.caret, s.anchor), b = std::max(s.caret, s.anchor);
    if (b > a) g.d->doc.erase(a, b - a);
}

// Text for a caret: spaces first when it sits past the end of its line.
std::string padded(DocState::Sel& s, const std::string& t) {
    const int pad = s.caret == s.anchor ? s.pad : 0;
    s.pad = 0;
    if (t.empty() || pad <= 0) return t;
    return std::string((size_t)pad, ' ') + t;
}

void multiInsert(const std::string& t) {
    editEach([&](DocState::Sel& s, size_t) {
        const std::string u = padded(s, t);
        eraseSel(s);
        if (!u.empty()) g.d->doc.insert(s.caret, (const u8*)u.data(), u.size());
    });
}

// The arrow keys, Home, End, Backspace and Delete with several carets.
bool multiKey(WPARAM vk, bool ctrl, bool shift) {
    LayoutCfg c = cfg();
    Doc& d = g.d->doc;
    auto selLo = [](const DocState::Sel& s) { return std::min(s.caret, s.anchor); };
    auto selHi = [](const DocState::Sel& s) { return std::max(s.caret, s.anchor); };
    switch (vk) {
    case VK_LEFT:
        moveEach(shift, [&](const DocState::Sel& s) {
            if (s.caret != s.anchor && !shift && !ctrl) return selLo(s);
            return ctrl ? wordLeft(d, s.caret, c) : prevChar(d, s.caret, c);
        });
        return true;
    case VK_RIGHT:
        moveEach(shift, [&](const DocState::Sel& s) {
            if (s.caret != s.anchor && !shift && !ctrl) return selHi(s);
            return ctrl ? wordRight(d, s.caret, c) : nextChar(d, s.caret, c);
        });
        return true;
    case VK_UP:
    case VK_DOWN:
        if (ctrl) return false;
        moveEach(shift, [&](const DocState::Sel& s) {
            Row r = rowContaining(d, s.caret, c), o;
            const int col = colOf(d, r, s.caret, c);
            const bool ok = vk == VK_UP ? prevRow(d, r.start, c, o) : nextRow(d, r, c, o);
            return ok ? posOfCol(d, o, col, c) : s.caret;
        });
        return true;
    case VK_HOME:
        if (ctrl) return false;
        moveEach(shift, [&](const DocState::Sel& s) {
            Row r = rowContaining(d, s.caret, c);
            u64 p = r.start;
            while (p < r.end && (d.at(p) == ' ' || d.at(p) == '\t')) p++;
            return s.caret == p ? r.start : p;
        });
        return true;
    case VK_END:
        if (ctrl) return false;
        moveEach(shift, [&](const DocState::Sel& s) { return rowContaining(d, s.caret, c).end; });
        return true;
    case VK_BACK:
        editEach([&](DocState::Sel& s, size_t) {
            if (s.caret == s.anchor && s.pad > 0) {  // in the empty space past the line: just move back
                s.pad--;
                return;
            }
            if (s.caret != s.anchor) return eraseSel(s);
            if (s.caret == 0) return;
            const u64 p = ctrl ? wordLeft(d, s.caret, c) : prevChar(d, s.caret, c);
            d.erase(p, s.caret - p);
        });
        return true;
    case VK_DELETE:
        editEach([&](DocState::Sel& s, size_t) {
            if (s.caret == s.anchor && s.pad > 0) return;  // nothing to the right
            s.pad = 0;
            if (s.caret != s.anchor) return eraseSel(s);
            if (s.caret >= d.size()) return;
            const u64 p = ctrl ? wordRight(d, s.caret, c) : nextChar(d, s.caret, c);
            d.erase(s.caret, p - s.caret);
        });
        return true;
    }
    return false;
}

// All carets in text order, as [lo, hi) ranges.
std::vector<std::pair<u64, u64>> selRanges() {
    std::vector<std::pair<u64, u64>> v;
    v.push_back({selMin(), selMax()});
    for (auto& e : g.d->extra) v.push_back({std::min(e.caret, e.anchor), std::max(e.caret, e.anchor)});
    std::sort(v.begin(), v.end());
    return v;
}

// Copy with several carets: each selection on its own line.
bool multiCopy() {
    auto v = selRanges();
    std::string t;
    bool any = false;
    for (size_t i = 0; i < v.size(); i++) {
        if (i) t += eolStr();
        t += g.d->doc.text(v[i].first, v[i].second - v[i].first);
        any = any || v[i].second > v[i].first;
    }
    if (!any) return false;
    setClipboard(fromDocBytes(t), false);
    return true;
}

// Paste with several carets: one line each when the clipboard has exactly as
// many lines as there are carets, otherwise everything at every caret.
void multiPaste(std::string s) {
    normalizeEol(s, g.d->crlf);
    const std::string eol = eolStr();
    std::vector<std::string> parts;
    size_t at = 0;
    while (true) {
        size_t k = s.find(eol, at);
        if (k == std::string::npos) {
            parts.push_back(s.substr(at));
            break;
        }
        parts.push_back(s.substr(at, k - at));
        at = k + eol.size();
    }
    if (parts.size() > 1 && parts.back().empty()) parts.pop_back();
    const size_t n = g.d->extra.size() + 1;
    const bool spread = parts.size() == n;
    editEach([&](DocState::Sel& sel, size_t i) {
        const std::string t = padded(sel, spread ? parts[i] : s);
        eraseSel(sel);
        if (!t.empty()) g.d->doc.insert(sel.caret, (const u8*)t.data(), t.size());
    });
}

// Ctrl+Alt+click: another caret.
void addCaretAt(u64 p) {
    g.d->extra.push_back({g.d->caret, g.d->anchor, g.d->caretPad});
    g.d->caret = g.d->anchor = p;
    g.d->caretPad = 0;
    g.boxActive = false;
    normalizeSels();
    g.caretOn = true;
    g.d->doc.breakCoalesce();
    refresh(false);
}

// Shift+Alt+.: the next match of the selection gets a caret too (the first
// press selects the word at the caret). Shift+Alt+;: every match.
void addNextMatch(bool all) {
    Doc& d = g.d->doc;
    if (!hasSel()) {
        u64 a, b;
        wordAt(d, g.d->caret, a, b);
        if (a == b) {
            MessageBeep(MB_OK);
            return;
        }
        g.d->anchor = a;
        g.d->caret = b;
        if (!all) {
            refresh(true);
            return;
        }
    }
    const u64 len = selMax() - selMin();
    if (len > 4096) {
        MessageBeep(MB_OK);
        return;
    }
    const std::string needle = d.text(selMin(), len);
    if (all) {
        const u64 keepA = g.d->anchor, keepC = g.d->caret;
        g.d->extra.clear();
        u64 p = 0;
        for (int n = 0; n < 20000; n++) {
            u64 hit = d.searchFwd(needle, p, d.size(), true);
            if (hit == NPOS) break;
            if (hit != std::min(keepA, keepC)) g.d->extra.push_back({hit + len, hit});
            p = hit + std::max<u64>(len, 1);
        }
    } else {
        u64 from = selMax();
        for (auto& e : g.d->extra) from = std::max(from, std::max(e.caret, e.anchor));
        u64 hit = d.searchFwd(needle, from, d.size(), true);
        if (hit == NPOS) hit = d.searchFwd(needle, 0, d.size(), true);
        auto taken = [&](u64 h) {
            if (selMin() == h) return true;
            for (auto& e : g.d->extra)
                if (std::min(e.caret, e.anchor) == h) return true;
            return false;
        };
        if (hit == NPOS || taken(hit)) {
            MessageBeep(MB_OK);
            return;
        }
        g.d->extra.push_back({g.d->caret, g.d->anchor});
        g.d->anchor = hit;
        g.d->caret = hit + len;
    }
    g.boxActive = false;
    normalizeSels();
    g.d->doc.breakCoalesce();
    refresh(true);
}

// ---- column (box) selection: Alt+drag, Shift+Alt+arrows

void boxRebuild() {
    if (!g.d->doc.linesKnown()) return;
    LayoutCfg c = cfg();
    Doc& d = g.d->doc;
    const u64 last = d.newlineCount();
    g.boxL0 = std::min(g.boxL0, last);
    g.boxL1 = std::min(g.boxL1, last);
    const u64 l0 = std::min(g.boxL0, g.boxL1), l1 = std::max(g.boxL0, g.boxL1);
    g.d->extra.clear();
    const int cLo = std::min(g.boxC0, g.boxC1);
    for (u64 l = l0; l <= l1 && l - l0 < 20000; l++) {
        Row r = rowAt(d, d.lineStart(l), c);
        const int len = colOf(d, r, r.end, c);  // the line's width in columns
        const u64 a = posOfCol(d, r, g.boxC0, c), b = posOfCol(d, r, g.boxC1, c);
        // A box entirely past the end of this line: an empty caret in the
        // space after it, at the box's left edge.
        const int pad = cLo > len ? cLo - len : 0;
        if (l == g.boxL1) {
            g.d->anchor = a;
            g.d->caret = b;
            g.d->caretPad = pad;
        } else {
            g.d->extra.push_back({b, a, pad});
        }
    }
    g.boxActive = true;
    g.caretOn = true;
    g.d->doc.breakCoalesce();
}

// The box starts from the current selection: anchor and caret are its corners.
void boxStartAtCaret() {
    if (g.boxActive || !g.d->doc.linesKnown()) return;
    LayoutCfg c = cfg();
    Doc& d = g.d->doc;
    g.d->extra.clear();
    g.boxL0 = d.lineOf(g.d->anchor);
    g.boxL1 = d.lineOf(g.d->caret);
    g.boxC0 = colOf(d, rowContaining(d, g.d->anchor, c), g.d->anchor, c);
    g.boxC1 = colOf(d, rowContaining(d, g.d->caret, c), g.d->caret, c) + g.d->caretPad;
}

void boxMove(int dl, int dc) {
    if (!g.d->doc.linesKnown()) return;
    boxStartAtCaret();
    if (dl < 0 && g.boxL1 == 0) dl = 0;
    g.boxL1 = (u64)((i64)g.boxL1 + dl);
    g.boxC1 = std::max(0, g.boxC1 + dc);
    boxRebuild();
    refresh(true);
}

// Line and visual column under a point (the column may be past the line end).
bool boxPoint(int x, int y, u64& line, int& col) {
    if (g.rows.empty() || !g.d->doc.linesKnown()) return false;
    line = g.d->doc.lineOf(posFromPoint(x, y));
    col = g.d->hcol + std::max(0, (x - g.gutterPx + g.cw / 2) / g.cw);
    return true;
}

// ====================================================================== brackets and indentation

// The bracket at (or just before) the caret and its partner.
bool bracketPair(u64& a, u64& b) {
    // Every paint asks: the answer is kept until the text or the caret changes.
    static const Doc* cDoc = nullptr;
    static u64 cVer = NPOS, cCaret = NPOS, cA = NPOS, cB = NPOS;
    static bool cFound = false;
    if (cDoc == &g.d->doc && cVer == g.d->doc.version() && cCaret == g.d->caret) {
        a = cA;
        b = cB;
        return cFound;
    }
    cDoc = &g.d->doc;
    cVer = g.d->doc.version();
    cCaret = g.d->caret;
    cFound = false;
    cA = cB = NPOS;
    static const char open[] = "([{", close[] = ")]}";
    Doc& d = g.d->doc;
    const u64 n = d.size();
    u64 at = NPOS;
    auto isBr = [&](u64 p) { u8 ch = d.at(p); return ch && strchr("()[]{}", ch) != nullptr; };
    if (g.d->caret < n && isBr(g.d->caret)) at = g.d->caret;
    else if (g.d->caret > 0 && isBr(g.d->caret - 1)) at = g.d->caret - 1;
    if (at == NPOS) return false;
    const char ch = (char)d.at(at);
    const char* o = strchr(open, ch);
    const int idx = o ? (int)(o - open) : (int)(strchr(close, ch) - close);
    const u8 me = (u8)open[idx], other = (u8)close[idx];
    const bool fwd = o != nullptr;
    // Walk out from it in blocks (reading byte by byte is far slower).
    const u64 limit = 1ull << 20;  // enough for any block on screen
    const u64 kBlock = 64u << 10;
    std::vector<u8> buf((size_t)kBlock);
    int depth = 0;
    u64 done = 0;
    if (fwd) {
        for (u64 pos = at; pos < n && done < limit; pos += kBlock) {
            const u64 got = d.copy(pos, buf.data(), std::min(kBlock, n - pos));
            for (u64 i = 0; i < got; i++) {
                const u8 x = buf[(size_t)i];
                if (x == me) depth++;
                else if (x == other && --depth == 0) {
                    a = cA = at;
                    b = cB = pos + i;
                    return cFound = true;
                }
            }
            done += got;
        }
    } else {
        for (u64 end = at + 1; end > 0 && done < limit;) {
            const u64 len = std::min(kBlock, end), pos = end - len;
            const u64 got = d.copy(pos, buf.data(), len);
            for (u64 i = got; i-- > 0;) {
                const u8 x = buf[(size_t)i];
                if (x == other) depth++;  // the closing bracket we started on, and nested ones
                else if (x == me && --depth == 0) {
                    a = cA = at;
                    b = cB = pos + i;
                    return cFound = true;
                }
            }
            done += got;
            end = pos;
        }
    }
    return false;
}

// The file's indent: a tab, or the number of spaces most lines use.
std::string indentUnit() {
    Doc& d = g.d->doc;
    const u64 lim = std::min<u64>(d.size(), 256u << 10);
    std::string t = d.text(0, lim);
    int tabs = 0, spaces = 0, minSp = 99;
    bool atStart = true;
    for (size_t i = 0; i < t.size(); i++) {
        if (atStart) {
            if (t[i] == '\t') tabs++;
            else if (t[i] == ' ') {
                int k = 0;
                while (i + k < t.size() && t[i + k] == ' ') k++;
                if (k >= 2 && i + k < t.size() && t[i + k] != '\r' && t[i + k] != '\n') {
                    spaces++;
                    minSp = std::min(minSp, k);
                }
            }
        }
        atStart = t[i] == '\n';
    }
    if (spaces > tabs) return std::string((size_t)std::clamp(minSp, 2, 8), ' ');
    return "\t";
}

// What Enter inserts at `at`: a line break and the indent, one level deeper
// after an opening bracket (or a colon in Python); between a pair of brackets
// the closing one moves to a line of its own. `caretOff` is where the caret
// goes in it.
std::string newlineText(u64 at, size_t& caretOff) {
    LayoutCfg c = cfg();
    Doc& d = g.d->doc;
    const u64 ls = lineStartBefore(d, at, c);
    std::string lead;
    for (u64 p = ls; p < at && lead.size() < 256; p++) {
        const u8 ch = d.at(p);
        if (ch != ' ' && ch != '\t') break;
        lead += (char)ch;
    }
    const std::string eol = eolStr();
    u64 p = at;
    while (p > ls && (d.at(p - 1) == ' ' || d.at(p - 1) == '\t')) p--;
    const u8 before = p > ls ? d.at(p - 1) : 0;
    const u8 after = at < d.size() ? d.at(at) : 0;
    const bool python = g.d->lang && std::string(langName(g.d->lang)) == "Python";
    const bool opens = before == '{' || before == '[' || before == '(' || (python && before == ':');
    if (!opens) {
        caretOff = eol.size() + lead.size();
        return eol + lead;
    }
    const std::string inner = eol + lead + indentUnit();
    caretOff = inner.size();
    const bool pair = (before == '{' && after == '}') || (before == '[' && after == ']') || (before == '(' && after == ')');
    return pair ? inner + eol + lead : inner;
}

// Typing a closing bracket on a line that is blank so far lines it up with
// the line of its opening bracket.
bool outdentCloser(u32 cp) {
    if ((cp != '}' && cp != ']' && cp != ')') || hasSel() || multi()) return false;
    LayoutCfg c = cfg();
    Doc& d = g.d->doc;
    const u64 at = g.d->caret, ls = lineStartBefore(d, at, c);
    if (at == ls) return false;
    for (u64 p = ls; p < at; p++)
        if (d.at(p) != ' ' && d.at(p) != '\t') return false;
    const u8 me = (u8)cp, open = cp == '}' ? '{' : cp == ']' ? '[' : '(';
    int depth = 1;
    u64 p = ls;
    for (u64 steps = 0; p > 0 && steps < (1u << 20); steps++) {
        const u8 x = d.at(--p);
        if (x == me) depth++;
        else if (x == open && --depth == 0) break;
    }
    if (depth != 0) return false;
    const u64 ols = lineStartBefore(d, p, c);
    std::string lead;
    for (u64 q = ols; q < p; q++) {
        const u8 ch = d.at(q);
        if (ch != ' ' && ch != '\t') break;
        lead += (char)ch;
    }
    lead += (char)cp;
    replaceRange(ls, at, lead, ls + lead.size(), ls + lead.size());
    return true;
}

// ====================================================================== whole-file edits

// Replaces the whole text as one undo step; the caret keeps its line.
void replaceWhole(const std::string& t) {
    Doc& d = g.d->doc;
    const u64 line = d.linesKnown() ? d.lineOf(g.d->caret) : 0;
    clearExtras();
    d.breakCoalesce();
    d.beginGroup();
    if (d.size()) d.erase(0, d.size());
    if (!t.empty()) d.insert(0, (const u8*)t.data(), t.size());
    d.endGroup();
    d.breakCoalesce();
    u64 p = d.linesKnown() ? d.lineStart(std::min(line, d.newlineCount())) : 0;
    afterEdit(p);
}

// Marks the file as changed without changing the text (the encoding or line
// endings changed, which only shows when it is saved).
void markChanged() {
    Doc& d = g.d->doc;
    d.breakCoalesce();
    d.beginGroup();
    const u8 x = ' ';
    d.insert(0, &x, 1);
    d.erase(0, 1);
    d.endGroup();
    d.breakCoalesce();
}

const u64 kWholeFileMax = 256ull << 20;

bool wholeFileOk() {
    if (g.d->doc.size() <= kWholeFileMax) return true;
    msgBox(g.frame, L"This file is too large to convert (limit 256 MB).", kAppName, MB_OK | MB_ICONINFORMATION);
    return false;
}

// Encoding the file is saved with. Between ANSI and the Unicode ones the text
// is converted; the Unicode ones share the same text and differ only on disk.
void setEncoding(FileEnc e) {
    const FileEnc old = g.d->enc;
    if (e == old) return;
    const bool wasAnsi = old == FE_ANSI, toAnsi = e == FE_ANSI;
    if (wasAnsi != toAnsi) {
        if (!wholeFileOk()) return;
        ensureAnsiTable();
        const std::string t = g.d->doc.text(0, g.d->doc.size());
        std::wstring w;
        const UINT from = wasAnsi ? g.ansiCp : CP_UTF8, to = toAnsi ? g.ansiCp : CP_UTF8;
        int k = t.empty() ? 0 : MultiByteToWideChar(from, 0, t.data(), (int)t.size(), nullptr, 0);
        w.resize((size_t)k);
        if (k) MultiByteToWideChar(from, 0, t.data(), (int)t.size(), &w[0], k);
        BOOL lossy = FALSE;
        int m = w.empty() ? 0 : WideCharToMultiByte(to, 0, w.data(), (int)w.size(), nullptr, 0, nullptr, toAnsi ? &lossy : nullptr);
        std::string out((size_t)m, '\0');
        if (m) WideCharToMultiByte(to, 0, w.data(), (int)w.size(), &out[0], m, nullptr, toAnsi ? &lossy : nullptr);
        if (lossy && msgBox(g.frame,
                            L"Some characters in this file have no ANSI equivalent and will become \"?\".\n\nConvert anyway?",
                            kAppName, MB_OKCANCEL | MB_ICONWARNING) != IDOK)
            return;
        g.d->enc = e;  // first, so the new text is laid out with the right decoding
        if (out != t) replaceWhole(out);
        else markChanged();
    } else {
        g.d->enc = e;
        markChanged();
    }
    detectLang();
    refresh(true);
}

// Reads the same bytes as UTF-8 or as ANSI (for a file detected wrongly).
void reinterpretAs(FileEnc e) {
    if (g.d->enc == FE_UTF16LE || g.d->enc == FE_UTF16BE || g.d->enc == e) return;
    if (e == FE_ANSI) ensureAnsiTable();
    g.d->enc = e;
    clearExtras();
    refresh(true);
    InvalidateRect(g.view, nullptr, FALSE);
}

void setLineEndings(bool crlf) {
    if (!wholeFileOk()) return;
    const std::string t = g.d->doc.text(0, g.d->doc.size());
    std::string s = t;
    normalizeEol(s, crlf);
    const bool was = g.d->crlf;
    g.d->crlf = crlf;
    if (s != t) replaceWhole(s);
    else if (was != crlf) markChanged();
    refresh(true);
}

// Lines the line commands work on: the selected ones, or every line.
bool targetLines(u64& l0, u64& l1, bool& whole) {
    if (!g.d->doc.linesKnown()) return false;
    whole = !(hasSel() && selLines(l0, l1) && l1 > l0);
    if (whole) {
        l0 = 0;
        l1 = lastLine();
        // A final line break leaves an empty last line: not one to sort.
        if (l1 > 0 && g.d->doc.lineStart(l1) == g.d->doc.size()) l1--;
    }
    return true;
}

std::vector<std::string> splitLines(const std::string& t) {
    std::vector<std::string> v;
    size_t at = 0;
    while (at < t.size()) {
        size_t k = t.find('\n', at);
        if (k == std::string::npos) k = t.size();
        size_t e = k;
        if (e > at && t[e - 1] == '\r') e--;
        v.push_back(t.substr(at, e - at));
        at = k + 1;
    }
    return v;
}

// mode 0: sort A-Z, 1: sort Z-A, 2: remove duplicates (keeps the first).
void sortLines(int mode) {
    u64 l0, l1;
    bool whole;
    if (!targetLines(l0, l1, whole)) return;
    Doc& d = g.d->doc;
    const u64 a = d.lineStart(l0), b = d.lineStart(l1 + 1);
    if (b - a > kWholeFileMax) {
        wholeFileOk();
        return;
    }
    const std::string orig = d.text(a, b - a);
    const bool hadEol = !orig.empty() && orig.back() == '\n';
    std::vector<std::string> v = splitLines(orig);
    if (mode == 2) {
        std::vector<std::string> out;
        std::vector<size_t> idx(v.size());
        for (size_t i = 0; i < idx.size(); i++) idx[i] = i;
        std::sort(idx.begin(), idx.end(), [&](size_t x, size_t y) { return v[x] != v[y] ? v[x] < v[y] : x < y; });
        std::vector<bool> keep(v.size(), true);
        for (size_t i = 1; i < idx.size(); i++)
            if (v[idx[i]] == v[idx[i - 1]]) keep[idx[i]] = false;
        for (size_t i = 0; i < v.size(); i++)
            if (keep[i]) out.push_back(std::move(v[i]));
        v.swap(out);
    } else {
        auto lower = [](const std::string& s) {
            std::string r = s;
            for (char& ch : r) ch = (char)tolower((unsigned char)ch);
            return r;
        };
        std::vector<std::pair<std::string, size_t>> keys;
        for (size_t i = 0; i < v.size(); i++) keys.push_back({lower(v[i]), i});
        std::stable_sort(keys.begin(), keys.end(), [&](const auto& x, const auto& y) {
            if (x.first != y.first) return mode == 0 ? x.first < y.first : x.first > y.first;
            return mode == 0 ? v[x.second] < v[y.second] : v[x.second] > v[y.second];
        });
        std::vector<std::string> out;
        for (auto& k : keys) out.push_back(v[k.second]);
        v.swap(out);
    }
    std::string t;
    for (size_t i = 0; i < v.size(); i++) {
        t += v[i];
        if (i + 1 < v.size() || hadEol) t += eolStr();
    }
    if (t == orig) return;
    clearExtras();
    if (whole) replaceRange(a, b, t, std::min(g.d->caret, a + t.size()), std::min(g.d->caret, a + t.size()));
    else replaceRange(a, b, t, a, a + t.size());
}

// Spaces and tabs at the ends of lines (selected lines, or all of them).
void trimTrailing() {
    u64 l0, l1;
    bool whole;
    if (!targetLines(l0, l1, whole)) return;
    Doc& d = g.d->doc;
    if (whole) l1 = lastLine();
    clearExtras();
    // The main caret rides along with the edit hook like an extra one.
    g.d->extra.push_back({g.d->caret, g.d->anchor});
    d.breakCoalesce();
    d.beginGroup();
    bool any = false;
    for (u64 l = l1 + 1; l-- > l0;) {
        const u64 ls = d.lineStart(l);
        u64 e = l < lastLine() ? d.lineStart(l + 1) : d.size();
        if (e > ls && d.at(e - 1) == '\n') e--;
        if (e > ls && d.at(e - 1) == '\r') e--;
        u64 p = e;
        while (p > ls && (d.at(p - 1) == ' ' || d.at(p - 1) == '\t')) p--;
        if (p < e) {
            d.erase(p, e - p);
            any = true;
        }
    }
    d.endGroup();
    d.breakCoalesce();
    g.d->caret = g.d->extra.back().caret;
    g.d->anchor = g.d->extra.back().anchor;
    g.d->extra.clear();
    if (!any) MessageBeep(MB_OK);
    refresh(true);
}

// ====================================================================== outside changes to open files

bool statPath(const std::wstring& path, FILETIME& t, u64& size) {
    WIN32_FILE_ATTRIBUTE_DATA a;
    if (path.empty() || !GetFileAttributesExW(path.c_str(), GetFileExInfoStandard, &a)) return false;
    t = a.ftLastWriteTime;
    size = ((u64)a.nFileSizeHigh << 32) | a.nFileSizeLow;
    return true;
}

void noteDiskState() {
    g.d->diskKnown = statPath(g.d->path, g.d->diskTime, g.d->diskSize);
}

// The open file changed on disk (sync, checkout, another editor): reload it,
// asking first when it has unsaved edits here. Only the tab in front is
// checked; the others are when they come to the front.
void checkDisk(bool mayAsk) {
    static bool busy = false;
    if (busy || ::busy() || !g.d || g.d->path.empty() || !g.d->diskKnown) return;
    FILETIME t;
    u64 size;
    if (!statPath(g.d->path, t, size)) return;  // gone or locked for now
    if (CompareFileTime(&t, &g.d->diskTime) == 0 && size == g.d->diskSize) return;
    if (g.d->doc.modified()) {
        if (!mayAsk) return;
        busy = true;
        std::wstring msg = fileNameOf(g.d->path) +
                           L"\n\nThis file was changed outside JustNotepad. Reload it and lose the changes made here?";
        DocState* asked = g.d;
        int r = msgBox(g.frame, msg.c_str(), kAppName, MB_YESNO | MB_ICONWARNING);
        busy = false;
        if (g.d != asked) return;
        if (r != IDYES) {
            g.d->diskTime = t;  // keep ours; ask again only if it changes again
            g.d->diskSize = size;
            return;
        }
    }
    const u64 caret = g.d->caret, top = g.d->top;
    const int hcol = g.d->hcol;
    if (openPath(g.d->path, true)) {
        g.d->caret = g.d->anchor = std::min(caret, g.d->doc.size());
        g.d->top = std::min(top, g.d->doc.size());
        g.d->hcol = hcol;
        refresh(false);
        updateSidePane();
    } else {
        noteDiskState();  // could not read it: do not keep trying
    }
}

// ====================================================================== recent files

bool g_restoring = false;  // reopening the last session: not "recent" opens

void saveRecent() {
    std::wstring p = settingsPath(true);
    if (p.empty()) return;
    const wchar_t* f = p.c_str();
    WritePrivateProfileStringW(L"recent", nullptr, nullptr, f);
    for (size_t i = 0; i < g.recent.size(); i++) {
        wchar_t key[16];
        swprintf(key, 16, L"f%d", (int)i);
        WritePrivateProfileStringW(L"recent", key, g.recent[i].c_str(), f);
    }
}

void addRecent(const std::wstring& path) {
    if (path.empty() || g_restoring) return;
    auto& r = g.recent;
    r.erase(std::remove_if(r.begin(), r.end(), [&](const std::wstring& x) { return _wcsicmp(x.c_str(), path.c_str()) == 0; }), r.end());
    r.insert(r.begin(), path);
    if (r.size() > 12) r.resize(12);
    saveRecent();
}

void rebuildRecentMenu() {
    HMENU m = g.recentMenu;
    if (!m) return;
    while (GetMenuItemCount(m) > 0) DeleteMenu(m, 0, MF_BYPOSITION);
    if (g.recent.empty()) {
        AppendMenuW(m, MF_STRING | MF_GRAYED, IDM_RECENT0, L"No recent files");
    } else {
        for (size_t i = 0; i < g.recent.size(); i++) {
            std::wstring label = (i < 9 ? L"&" + std::to_wstring(i + 1) : std::wstring(L"1&") + std::to_wstring(i - 9)) + L"  ";
            std::wstring p = g.recent[i];
            if (p.size() > 90) p = p.substr(0, 30) + L"\x2026" + p.substr(p.size() - 58);
            for (wchar_t ch : p) {
                if (ch == L'&') label += L'&';  // not a mnemonic
                label += ch;
            }
            AppendMenuW(m, MF_STRING, IDM_RECENT0 + (UINT)i, label.c_str());
        }
        AppendMenuW(m, MF_SEPARATOR, 0, nullptr);
        AppendMenuW(m, MF_STRING, IDM_RECENTCLEAR, L"&Clear Recent Files");
    }
}

void openRecent(size_t i) {
    if (i >= g.recent.size()) return;
    const std::wstring p = g.recent[i];
    if (GetFileAttributesW(p.c_str()) == INVALID_FILE_ATTRIBUTES) {
        std::wstring msg = p + L"\n\nThis file no longer exists. Remove it from the list?";
        if (msgBox(g.frame, msg.c_str(), kAppName, MB_YESNO | MB_ICONQUESTION) == IDYES) {
            g.recent.erase(g.recent.begin() + (std::ptrdiff_t)i);
            saveRecent();
        }
        return;
    }
    openInTab(p);
}

// ====================================================================== printing

const UINT WM_APP_PRINTED = WM_APP + 87;  // lParam: new std::wstring, what went wrong (printing runs on a thread of its own)

void cmdPrint() {
    static UiPrint last;  // the printer and the copies chosen the last time
    UiPrint p = last;
    p.canSelection = hasSel();
    p.selectionOnly = false;
    if (!uiPrintDialog(g.frame, p)) return;
    last = p;
    Doc& d = g.d->doc;
    const u64 a = p.selectionOnly ? selMin() : 0, b = p.selectionOnly ? selMax() : d.size();
    const std::wstring text = fromDocBytes(d.text(a, std::min<u64>(b - a, kWholeFileMax)));
    const std::wstring heading = g.d->path.empty() ? L"Untitled" : g.d->path;
    const std::wstring title = fileNameOf(g.d->path);
    const std::wstring face = g.fontFace;
    const HWND frame = g.frame;
    // The pages are made and sent to the printer away from the window, which stays usable meanwhile.
    std::thread([p, text, heading, title, face, frame]() {
        std::wstring err;
        if (uiPrintText(p, title, heading, face, 10, 4, text, &err)) return;
        std::wstring* msg = new std::wstring(L"Printing failed: " + err + L".");
        if (!PostMessageW(frame, WM_APP_PRINTED, 0, (LPARAM)msg)) delete msg;
    }).detach();
}

// ====================================================================== encoding menu (File > Encoding, status bar)

void addEncodingItems(HMENU enc, HMENU eol) {
    AppendMenuW(enc, MF_STRING, IDM_ENC_UTF8, L"Save as &UTF-8");
    AppendMenuW(enc, MF_STRING, IDM_ENC_UTF8BOM, L"Save as UTF-8 with &BOM");
    AppendMenuW(enc, MF_STRING, IDM_ENC_UTF16LE, L"Save as UTF-16 &LE");
    AppendMenuW(enc, MF_STRING, IDM_ENC_UTF16BE, L"Save as UTF-16 B&E");
    AppendMenuW(enc, MF_STRING, IDM_ENC_ANSI, L"Save as &ANSI");
    AppendMenuW(enc, MF_SEPARATOR, 0, nullptr);
    AppendMenuW(enc, MF_STRING, IDM_REINTERP_UTF8, L"Reinterpret as U&TF-8");
    AppendMenuW(enc, MF_STRING, IDM_REINTERP_ANSI, L"Reinterpret as A&NSI");
    AppendMenuW(eol, MF_STRING, IDM_EOL_CRLF, L"&Windows (CRLF)");
    AppendMenuW(eol, MF_STRING, IDM_EOL_LF, L"&Unix (LF)");
}

void checkEncodingItems(HMENU m) {
    for (int k = 0; k < 5; k++)
        CheckMenuItem(m, IDM_ENC_UTF8 + k, MF_BYCOMMAND | (g.d->enc == (FileEnc)k ? MF_CHECKED : MF_UNCHECKED));
    CheckMenuItem(m, IDM_EOL_CRLF, MF_BYCOMMAND | (g.d->crlf ? MF_CHECKED : MF_UNCHECKED));
    CheckMenuItem(m, IDM_EOL_LF, MF_BYCOMMAND | (!g.d->crlf ? MF_CHECKED : MF_UNCHECKED));
    const bool raw = g.d->enc != FE_UTF16LE && g.d->enc != FE_UTF16BE;
    EnableMenuItem(m, IDM_REINTERP_UTF8, MF_BYCOMMAND | (raw && g.d->enc == FE_ANSI ? MF_ENABLED : MF_GRAYED));
    EnableMenuItem(m, IDM_REINTERP_ANSI, MF_BYCOMMAND | (raw && g.d->enc != FE_ANSI ? MF_ENABLED : MF_GRAYED));
}

void markEncodingRadios(HMENU m) {
    for (int k = 0; k < 5; k++) themeSetMenuRadio(m, IDM_ENC_UTF8 + k);
    themeSetMenuRadio(m, IDM_EOL_CRLF);
    themeSetMenuRadio(m, IDM_EOL_LF);
}

// A click on the status bar: encoding and line endings.
void showEncodingMenu(POINT screen) {
    HMENU m = CreatePopupMenu(), enc = CreatePopupMenu(), eol = CreatePopupMenu();
    addEncodingItems(enc, eol);
    AppendMenuW(m, MF_POPUP, (UINT_PTR)enc, L"&Encoding");
    AppendMenuW(m, MF_POPUP, (UINT_PTR)eol, L"&Line Endings");
    checkEncodingItems(m);
    markEncodingRadios(m);
    UINT cmd = (UINT)trackMenu(m, TPM_RETURNCMD | TPM_NONOTIFY | TPM_BOTTOMALIGN, screen.x, screen.y, g.frame, nullptr);
    DestroyMenu(m);
    if (cmd) onCommand((int)cmd);
}

// ====================================================================== side pane: data view and Markdown preview
//
// One pane to the right of the editor (View > Data View / Preview,
// Ctrl+Shift+V). JSON and XML show as a tree of their structure: clicking a
// node selects it in the editor, F2 or a double click edits a value in place.
// Markdown shows rendered, following the editor as you scroll and type.

enum SideKind { SIDE_NONE, SIDE_JSON, SIDE_XML, SIDE_MD, SIDE_HEX, SIDE_CSV };

const u64 kSideMax = 64ull << 20;  // larger files: no tree / preview

int sideKind() {
    if (!g.d) return SIDE_NONE;
    if (g.d->forceHex || g.d->binary) return SIDE_HEX;
    const std::wstring& p = g.d->path;
    auto ext = [&](const wchar_t* e) {
        size_t n = wcslen(e);
        return p.size() > n && _wcsicmp(p.c_str() + p.size() - n, e) == 0;
    };
    if (ext(L".csv") || ext(L".tsv")) return SIDE_CSV;
    if (!g.d->lang) return SIDE_NONE;
    const char* n = langName(g.d->lang);
    if (strcmp(n, "JSON") == 0) return SIDE_JSON;
    if (strcmp(n, "XML") == 0) return SIDE_XML;
    if (strcmp(n, "Markdown") == 0) return SIDE_MD;
    return SIDE_NONE;
}

bool sideVisible() { return g.sideOn && !g.diffOn && sideKind() != SIDE_NONE; }

// ---- data view (tree)

std::wstring nodePath(int id) {
    std::wstring p;
    while (id >= 0 && id < (int)g.data.nodes.size()) {
        p = fromDocBytes(g.data.nodes[(size_t)id].label) + L"/" + p;
        id = g.data.nodes[(size_t)id].parent;
    }
    return p;
}

std::wstring nodeLabel(const DataNode& n) {
    auto cut = [](std::wstring s) {
        for (wchar_t& c : s)
            if (c == L'\n' || c == L'\r' || c == L'\t') c = L' ';
        if (s.size() > 200) s = s.substr(0, 200) + L"\x2026";
        return s;
    };
    const std::wstring label = fromDocBytes(n.label), value = cut(fromDocBytes(n.value));
    switch (n.kind) {
    case DataNode::Object:
    case DataNode::Array: return label + L"  " + value;
    case DataNode::String: return label + L": \"" + value + L"\"";
    case DataNode::Element: return L"<" + label + L">" + (value.empty() ? L"" : L"  " + value);
    case DataNode::Attribute: return label + L" = \"" + value + L"\"";
    case DataNode::Text: return value;
    case DataNode::Comment: return L"<!--" + value + L"-->";
    default: return label + L": " + value;
    }
}

bool nodeEditable(const DataNode& n) {
    switch (n.kind) {
    case DataNode::String:
    case DataNode::Number:
    case DataNode::Bool:
    case DataNode::Null:
    case DataNode::Attribute:
    case DataNode::Text:
    case DataNode::Comment: return n.vend > n.vstart || n.kind == DataNode::Attribute || n.kind == DataNode::String;
    case DataNode::Element: return n.vend > n.vstart;  // an element holding only text
    default: return false;
    }
}

HTREEITEM insertNode(HTREEITEM parent, int id) {
    const DataNode& n = g.data.nodes[(size_t)id];
    std::wstring text = nodeLabel(n);
    TVINSERTSTRUCTW is = {};
    is.hParent = parent;
    is.hInsertAfter = TVI_LAST;
    is.item.mask = TVIF_TEXT | TVIF_PARAM | TVIF_CHILDREN;
    is.item.pszText = (LPWSTR)text.c_str();
    is.item.lParam = id;
    // Children are added only when the node is first expanded (huge files stay quick).
    is.item.cChildren = n.kids.empty() ? 0 : 1;
    return (HTREEITEM)SendMessageW(g.sideTree, TVM_INSERTITEMW, 0, (LPARAM)&is);
}

void fillKids(HTREEITEM item, int id) {
    if (id < 0 || (size_t)id >= g.dataFilled.size() || g.dataFilled[(size_t)id]) return;
    g.dataFilled[(size_t)id] = true;
    for (int k : g.data.nodes[(size_t)id].kids) insertNode(item, k);
}

// Re-reads the document into the tree, keeping what was expanded and selected.
void runDataSearch(bool keepPlace);

void rebuildDataView() {
    if (!g.sideTree) return;
    // Remember the open branches and the selection by path.
    std::vector<std::wstring> open;
    std::wstring selPath;
    std::function<void(HTREEITEM)> walk = [&](HTREEITEM it) {
        for (; it; it = TreeView_GetNextSibling(g.sideTree, it)) {
            TVITEMW tv = {};
            tv.mask = TVIF_PARAM | TVIF_STATE;
            tv.hItem = it;
            tv.stateMask = TVIS_EXPANDED;
            TreeView_GetItem(g.sideTree, &tv);
            if ((int)tv.lParam >= 0 && (tv.state & TVIS_EXPANDED)) {
                open.push_back(nodePath((int)tv.lParam));
                walk(TreeView_GetChild(g.sideTree, it));
            }
        }
    };
    if (g.dataDoc == g.d) {
        walk(TreeView_GetRoot(g.sideTree));
        if (HTREEITEM s = TreeView_GetSelection(g.sideTree)) {
            TVITEMW tv = {};
            tv.mask = TVIF_PARAM;
            tv.hItem = s;
            TreeView_GetItem(g.sideTree, &tv);
            if ((int)tv.lParam >= 0) selPath = nodePath((int)tv.lParam);
        }
    }
    g.treeUpdating = true;
    SendMessageW(g.sideTree, WM_SETREDRAW, FALSE, 0);
    TreeView_DeleteAllItems(g.sideTree);
    g.data = DataTree();
    g.dataFilled.clear();
    g.dataDoc = g.d;
    g.dataVersion = g.d->doc.version();
    const int kind = sideKind();
    if (g.d->doc.size() > kSideMax) {
        g.data.ok = false;
        g.data.error = "The file is too large for the data view (limit 64 MB)";
    } else {
        std::string text = g.d->doc.text(0, g.d->doc.size());
        g.data = kind == SIDE_XML ? parseXml(text.data(), text.size(), 20000000) : parseJson(text.data(), text.size(), 20000000);
    }
    g.dataFilled.assign(g.data.nodes.size(), false);
    if (!g.data.ok) {
        // The first error, on top; clicking it goes there.
        std::wstring m = L"\x26A0 " + widenUtf8(g.data.error);
        if (g.d->doc.linesKnown() && g.d->doc.size() <= kSideMax) {
            wchar_t b[64];
            swprintf(b, 64, L" (line %llu)", (unsigned long long)g.d->doc.lineOf(std::min(g.data.errorPos, g.d->doc.size())) + 1);
            m += b;
        }
        TVINSERTSTRUCTW is = {};
        is.hParent = TVI_ROOT;
        is.hInsertAfter = TVI_LAST;
        is.item.mask = TVIF_TEXT | TVIF_PARAM;
        is.item.pszText = (LPWSTR)m.c_str();
        is.item.lParam = -1;
        SendMessageW(g.sideTree, TVM_INSERTITEMW, 0, (LPARAM)&is);
    }
    if (!g.data.nodes.empty()) {
        // XML: the document node itself is not shown, its children are the top level.
        std::vector<int> top;
        if (kind == SIDE_XML) top = g.data.nodes[0].kids, g.dataFilled[0] = true;
        else top.push_back(0);
        std::function<void(HTREEITEM, int)> restore = [&](HTREEITEM it, int id) {
            const std::wstring path = nodePath(id);
            const bool wasOpen = std::find(open.begin(), open.end(), path) != open.end();
            const bool firstTime = open.empty() && g.data.nodes[(size_t)id].parent <= 0;  // a new file: open the top
            if ((wasOpen || firstTime) && !g.data.nodes[(size_t)id].kids.empty()) {
                fillKids(it, id);
                TreeView_Expand(g.sideTree, it, TVE_EXPAND);
                for (HTREEITEM c = TreeView_GetChild(g.sideTree, it); c; c = TreeView_GetNextSibling(g.sideTree, c)) {
                    TVITEMW tv = {};
                    tv.mask = TVIF_PARAM;
                    tv.hItem = c;
                    TreeView_GetItem(g.sideTree, &tv);
                    restore(c, (int)tv.lParam);
                }
            }
            if (!selPath.empty() && path == selPath) TreeView_SelectItem(g.sideTree, it);
        };
        for (int id : top) {
            HTREEITEM it = insertNode(TVI_ROOT, id);
            restore(it, id);
        }
    }
    if (g.data.truncated) {
        TVINSERTSTRUCTW is = {};
        is.hParent = TVI_ROOT;
        is.hInsertAfter = TVI_LAST;
        is.item.mask = TVIF_TEXT | TVIF_PARAM;
        is.item.pszText = (LPWSTR)L"\x2026 (too many nodes to show them all)";
        is.item.lParam = -1;
        SendMessageW(g.sideTree, TVM_INSERTITEMW, 0, (LPARAM)&is);
    }
    SendMessageW(g.sideTree, WM_SETREDRAW, TRUE, 0);
    InvalidateRect(g.sideTree, nullptr, TRUE);
    g.treeUpdating = false;
    if (g_dataBar.edit && GetWindowTextLengthW(g_dataBar.edit)) runDataSearch(true);
}

int treeNodeOf(HTREEITEM it) {
    if (!it) return -2;
    TVITEMW tv = {};
    tv.mask = TVIF_PARAM;
    tv.hItem = it;
    TreeView_GetItem(g.sideTree, &tv);
    return (int)tv.lParam;
}

// Selects a node's text in the editor (without taking the focus).
void showNodeInEditor(int id) {
    u64 a, b;
    if (id == -1) {  // the error line
        a = b = std::min(g.data.errorPos, g.d->doc.size());
    } else if (id >= 0 && (size_t)id < g.data.nodes.size()) {
        a = g.data.nodes[(size_t)id].start;
        b = g.data.nodes[(size_t)id].end;
    } else {
        return;
    }
    if (g.dataVersion != g.d->doc.version()) return;  // the tree is behind; it catches up shortly
    a = std::min(a, g.d->doc.size());
    b = std::min(b, g.d->doc.size());
    g.d->caret = a;  // caret on the start so it scrolls there; the selection covers the node
    g.d->anchor = b;
    g.d->wantCol = -1;
    refresh(true);
}

// Writes an edited value back into the document (one undo step).
bool applyNodeEdit(int id, const std::wstring& text) {
    if (id < 0 || (size_t)id >= g.data.nodes.size() || g.dataVersion != g.d->doc.version()) return false;
    const DataNode n = g.data.nodes[(size_t)id];
    std::string v = toDocBytes(text.c_str(), (int)text.size()), raw;
    switch (n.kind) {
    case DataNode::String: raw = jsonQuote(v); break;
    case DataNode::Number:
    case DataNode::Bool:
    case DataNode::Null: raw = jsonIsLiteral(v) ? v : jsonQuote(v); break;  // anything else becomes a string
    case DataNode::Attribute: raw = xmlEscape(v, true); break;
    case DataNode::Comment:
        if (v.find("--") != std::string::npos) {
            msgBox(g.frame, L"An XML comment cannot contain \"--\".", kAppName, MB_OK | MB_ICONINFORMATION);
            return false;
        }
        raw = v;
        break;
    default: raw = xmlEscape(v, false); break;
    }
    replaceRange(n.vstart, n.vend, raw, n.vstart, n.vstart + raw.size());
    rebuildDataView();
    return true;
}

// ---- data view search

std::vector<int> g_dataHits;  // nodes matching the search, in document order
int g_dataHit = -1;

std::string lowerAscii(std::string s) {
    for (char& c : s) c = (char)((c >= 'A' && c <= 'Z') ? c + 32 : c);
    return s;
}

// Finds the tree item for node `id`, opening its parents on the way (they
// are filled in lazily).
HTREEITEM revealNode(int id) {
    std::vector<int> chain;
    for (int k = id; k >= 0; k = g.data.nodes[(size_t)k].parent) chain.push_back(k);
    std::reverse(chain.begin(), chain.end());
    if (sideKind() == SIDE_XML && !chain.empty() && chain[0] == 0) chain.erase(chain.begin());  // the hidden document node
    HTREEITEM level = TreeView_GetRoot(g.sideTree), found = nullptr;
    for (size_t i = 0; i < chain.size(); i++) {
        found = nullptr;
        for (HTREEITEM it = level; it; it = TreeView_GetNextSibling(g.sideTree, it))
            if (treeNodeOf(it) == chain[i]) {
                found = it;
                break;
            }
        if (!found) return nullptr;
        if (i + 1 < chain.size()) {
            fillKids(found, chain[i]);
            TreeView_Expand(g.sideTree, found, TVE_EXPAND);
            level = TreeView_GetChild(g.sideTree, found);
        }
    }
    return found;
}

void showDataHit() {
    wchar_t b[64];
    if (g_dataHits.empty()) {
        g_dataBar.status = editText(g_dataBar.edit).empty() ? L"" : L"No results";
        g_dataBar.noMatch = !g_dataBar.status.empty();
    } else {
        swprintf(b, 64, L"%d of %d", g_dataHit + 1, (int)g_dataHits.size());
        g_dataBar.status = b;
        g_dataBar.noMatch = false;
        if (HTREEITEM it = revealNode(g_dataHits[(size_t)g_dataHit])) {
            g.treeUpdating = true;
            TreeView_SelectItem(g.sideTree, it);
            TreeView_EnsureVisible(g.sideTree, it);
            g.treeUpdating = false;
            showNodeInEditor(g_dataHits[(size_t)g_dataHit]);
        }
    }
    InvalidateRect(g_dataBar.wnd, nullptr, FALSE);
    InvalidateRect(g_dataBar.edit, nullptr, TRUE);
}

// Every key, name and value of the whole document, opened or not (ignores case).
void runDataSearch(bool keepPlace) {
    std::wstring w = editText(g_dataBar.edit);
    const std::string q = lowerAscii(toDocBytes(w.c_str(), (int)w.size()));
    const int before = g_dataHit;
    g_dataHits.clear();
    g_dataHit = -1;
    if (!q.empty()) {
        for (size_t i = 0; i < g.data.nodes.size(); i++) {
            const DataNode& n = g.data.nodes[i];
            if (sideKind() == SIDE_XML && i == 0) continue;
            const bool container = n.kind == DataNode::Object || n.kind == DataNode::Array;
            if (lowerAscii(n.label).find(q) != std::string::npos || (!container && lowerAscii(n.value).find(q) != std::string::npos))
                g_dataHits.push_back((int)i);
        }
        if (!g_dataHits.empty()) g_dataHit = keepPlace ? std::clamp(before, 0, (int)g_dataHits.size() - 1) : 0;
    }
    showDataHit();
}

void onDataBarAction(int id) {
    if (id == BAR_ESC) {
        SetWindowTextW(g_dataBar.edit, L"");
        SetFocus(g.sideTree);
        return;
    }
    if (g_dataHits.empty()) return;
    const int n = (int)g_dataHits.size();
    if (id == BAR_ENTER || id == BAR_NEXT) g_dataHit = (g_dataHit + 1) % n;
    if (id == BAR_SHIFTENTER || id == BAR_PREV) g_dataHit = (g_dataHit + n - 1) % n;
    showDataHit();
}

void setupDataBar() {
    createBar(g_dataBar, g.frame, false);
    g_dataBar.label1 = L"Search";
    g_dataBar.buttons = {
        {BAR_PREV, nullptr, GLYPH_UP, false, false, 0, {}, L"Previous (Shift+Enter)"},
        {BAR_NEXT, nullptr, GLYPH_DOWN, false, false, 0, {}, L"Next (Enter)"},
    };
    g_dataBar.action = onDataBarAction;
    g_dataBar.changed = []() { runDataSearch(false); };
}

// ---- Markdown preview

enum MdFont { MF_BODY = 0, MF_BOLD = 1, MF_ITALIC = 2, MF_BOLDITALIC = 3, MF_CODE = 4, MF_H1 = 5 };  // H1..H6 = 5..10

struct MdOp {
    enum Kind : u8 { Text, Fill, Box };
    Kind kind = Text;
    RECT rc = {};
    std::wstring text;
    int font = MF_BODY;
    COLORREF color = 0;
    bool strike = false, underline = false;
    std::string url;
};

struct MdLayout {
    std::vector<MdOp> ops;
    std::vector<int> blockTop;  // y of each block
    int height = 0, width = -1;
    u64 version = NPOS;
    const DocState* doc = nullptr;
};
MdLayout g_md;
std::vector<MdBlock> g_mdBlocks;
HFONT g_mdFonts[11] = {};
int g_mdFontDpi = 0, g_mdFontPt = 0;

void makeMdFonts() {
    if (g_mdFontDpi == g.dpi && g_mdFontPt == g.fontPt && g_mdFonts[0]) return;
    for (HFONT& f : g_mdFonts)
        if (f) DeleteObject(f), f = nullptr;
    g_mdFontDpi = g.dpi;
    g_mdFontPt = g.fontPt;
    const int body = -MulDiv(g.fontPt, g.dpi, 72);
    auto mk = [&](int h, int weight, bool italic, const wchar_t* face) {
        return CreateFontW(h, 0, 0, 0, weight, italic, 0, 0, DEFAULT_CHARSET, 0, 0, CLEARTYPE_QUALITY, 0, face);
    };
    g_mdFonts[MF_BODY] = mk(body, FW_NORMAL, false, L"Segoe UI");
    g_mdFonts[MF_BOLD] = mk(body, FW_SEMIBOLD, false, L"Segoe UI");
    g_mdFonts[MF_ITALIC] = mk(body, FW_NORMAL, true, L"Segoe UI");
    g_mdFonts[MF_BOLDITALIC] = mk(body, FW_SEMIBOLD, true, L"Segoe UI");
    g_mdFonts[MF_CODE] = mk(body * 92 / 100, FW_NORMAL, false, g.fontFace.c_str());
    static const int scale[6] = {200, 160, 135, 115, 100, 90};
    for (int k = 0; k < 6; k++) g_mdFonts[MF_H1 + k] = mk(body * scale[k] / 100, FW_BOLD, false, L"Segoe UI");
}

int fontHeight(HDC dc, int f) {
    TEXTMETRICW tm;
    SelectObject(dc, g_mdFonts[f]);
    GetTextMetricsW(dc, &tm);
    return tm.tmHeight;
}

void layoutMarkdown(int width) {
    makeMdFonts();
    HDC dc = GetDC(g.sidePreview);
    HGDIOBJ oldFont = SelectObject(dc, g_mdFonts[MF_BODY]);
    MdLayout L;
    L.width = width;
    L.version = g.d->doc.version();
    L.doc = g.d;
    const int px = MulDiv(1, g.dpi, 96);
    const int pad = MulDiv(16, g.dpi, 96), maxX = std::max(pad + MulDiv(40, g.dpi, 96), width - pad);
    const COLORREF fg = g.pal.fg, bg = g.pal.bg, dim = g.pal.dim, codeBg = blend(fg, bg, g.pal.dark ? 9 : 6);
    const COLORREF heading = g.pal.dark ? RGB(240, 240, 240) : RGB(10, 10, 10);
    const int bodyH = fontHeight(dc, MF_BODY);
    int y = pad;

    auto measure = [&](const std::wstring& s, int f) {
        SIZE sz = {};
        SelectObject(dc, g_mdFonts[f]);
        GetTextExtentPoint32W(dc, s.c_str(), (int)s.size(), &sz);
        return (int)sz.cx;
    };
    auto fontFor = [&](const MdRun& r, int base) {
        if (r.style & MdRun::Code) return (int)MF_CODE;
        if (base >= MF_H1) return base;
        int f = MF_BODY;
        if (r.style & MdRun::Bold) f |= MF_BOLD;
        if (r.style & MdRun::Italic) f |= MF_ITALIC;
        return f;
    };
    // Lays out runs from x0 to maxX starting at y; returns the y below the last line.
    auto flow = [&](const std::vector<MdRun>& runs, int x0, int top, int baseFont, COLORREF color) {
        const int lh = fontHeight(dc, baseFont) * 135 / 100;
        int x = x0, yy = top;
        for (const MdRun& r : runs) {
            const int f = fontFor(r, baseFont);
            const std::wstring w = fromDocBytes(r.text);
            size_t i = 0;
            while (i < w.size()) {
                if (w[i] == L'\n') {  // hard line break
                    x = x0;
                    yy += lh;
                    i++;
                    continue;
                }
                // A token: a word with the spaces after it.
                size_t e = i;
                while (e < w.size() && w[e] != L' ' && w[e] != L'\n') e++;
                while (e < w.size() && w[e] == L' ') e++;
                std::wstring tok = w.substr(i, e - i);
                int tw = measure(tok, f);
                if (x + tw > maxX && x > x0) {
                    x = x0;
                    yy += lh;
                    while (!tok.empty() && tok[0] == L' ') tok.erase(0, 1);
                    tw = measure(tok, f);
                }
                if (r.style & MdRun::Code) {
                    std::wstring core = tok;
                    while (!core.empty() && core.back() == L' ') core.pop_back();
                    MdOp b;
                    b.kind = MdOp::Fill;
                    b.rc = {x - MulDiv(2, g.dpi, 96), yy, x + measure(core, f) + MulDiv(2, g.dpi, 96), yy + lh - MulDiv(2, g.dpi, 96)};
                    b.color = codeBg;
                    L.ops.push_back(b);
                }
                MdOp t;
                t.kind = MdOp::Text;
                t.rc = {x, yy + (lh - fontHeight(dc, f)) / 2, x + tw, yy + lh};
                t.text = tok;
                t.font = f;
                t.color = (r.style & MdRun::Link) ? g.pal.accent : color;
                t.strike = (r.style & MdRun::Strike) != 0;
                t.underline = (r.style & MdRun::Link) != 0;
                t.url = r.url;
                L.ops.push_back(std::move(t));
                x += tw;
                i = e;
            }
        }
        return yy + lh;
    };

    L.blockTop.resize(g_mdBlocks.size());
    for (size_t bi = 0; bi < g_mdBlocks.size(); bi++) {
        const MdBlock& b = g_mdBlocks[bi];
        const int qx = pad + b.quote * MulDiv(16, g.dpi, 96);
        const int blockY = y;
        L.blockTop[bi] = y;
        switch (b.kind) {
        case MdBlock::Heading: {
            const int f = MF_H1 + std::clamp(b.level, 1, 6) - 1;
            y += (b.level <= 2 ? 14 : 8) * px;
            L.blockTop[bi] = y;
            y = flow(b.runs, qx, y, f, heading);
            if (b.level <= 2) {  // a rule under the big headings
                MdOp r;
                r.kind = MdOp::Fill;
                r.rc = {qx, y + MulDiv(2, g.dpi, 96), maxX, y + MulDiv(3, g.dpi, 96)};
                r.color = g.pal.border;
                L.ops.push_back(r);
                y += MulDiv(6, g.dpi, 96);
            }
            y += MulDiv(6, g.dpi, 96);
            break;
        }
        case MdBlock::Paragraph: y = flow(b.runs, qx, y, MF_BODY, fg) + bodyH * 6 / 10; break;
        case MdBlock::ListItem: {
            const int ind = qx + b.level * MulDiv(22, g.dpi, 96), textX = ind + MulDiv(20, g.dpi, 96);
            const int lh = bodyH * 135 / 100;
            if (b.task >= 0) {  // a square check box
                const int s = bodyH * 7 / 10;
                MdOp box;
                box.kind = MdOp::Box;
                box.rc = {ind + MulDiv(2, g.dpi, 96), y + (lh - s) / 2, ind + MulDiv(2, g.dpi, 96) + s, y + (lh - s) / 2 + s};
                box.color = b.task ? g.pal.accent : dim;
                box.strike = b.task == 1;  // "checked"
                L.ops.push_back(box);
            } else {
                MdOp m;
                m.kind = MdOp::Text;
                m.text = b.ordered ? std::to_wstring(b.number) + L"." : (b.level % 2 ? L"\x25E6" : L"\x2022");
                m.font = MF_BODY;
                m.color = dim;
                m.rc = {ind, y + (lh - bodyH) / 2, textX, y + lh};
                L.ops.push_back(m);
            }
            y = flow(b.runs, textX, y, MF_BODY, b.task == 1 ? dim : fg);
            // A small gap after the last item of a list.
            bool lastInList = bi + 1 == g_mdBlocks.size() || g_mdBlocks[bi + 1].kind != MdBlock::ListItem;
            y += lastInList ? bodyH * 6 / 10 : MulDiv(2, g.dpi, 96);
            break;
        }
        case MdBlock::CodeBlock: {
            const int lh = fontHeight(dc, MF_CODE) * 125 / 100, ip = MulDiv(10, g.dpi, 96);
            MdOp box;
            box.kind = MdOp::Fill;
            box.rc = {qx, y, maxX, y + (int)b.code.size() * lh + 2 * ip};
            box.color = codeBg;
            L.ops.push_back(box);
            int yy = y + ip;
            for (const std::string& line : b.code) {
                std::wstring w = fromDocBytes(line);
                for (size_t k = 0; k < w.size(); k++)  // tabs as 4 spaces
                    if (w[k] == L'\t') w.replace(k, 1, L"    ");
                MdOp t;
                t.kind = MdOp::Text;
                t.text = w;
                t.font = MF_CODE;
                t.color = fg;
                t.rc = {qx + ip, yy, maxX - ip, yy + lh};
                L.ops.push_back(std::move(t));
                yy += lh;
            }
            y = yy + ip + bodyH * 6 / 10;
            break;
        }
        case MdBlock::Rule: {
            MdOp r;
            r.kind = MdOp::Fill;
            r.rc = {qx, y + bodyH / 2, maxX, y + bodyH / 2 + MulDiv(2, g.dpi, 96)};
            r.color = g.pal.border;
            L.ops.push_back(r);
            y += bodyH + bodyH * 6 / 10;
            break;
        }
        case MdBlock::Table: {
            const size_t cols = b.align.size();
            const int cp = MulDiv(8, g.dpi, 96), lh = bodyH * 150 / 100;
            std::vector<int> w(cols, 0);
            auto cellText = [&](const std::vector<MdRun>& runs) {
                std::wstring s;
                for (const MdRun& r : runs) s += fromDocBytes(r.text);
                return s;
            };
            for (size_t r = 0; r < b.rows.size(); r++)
                for (size_t c = 0; c < cols && c < b.rows[r].size(); c++)
                    w[c] = std::max(w[c], measure(cellText(b.rows[r][c]), r == 0 ? MF_BOLD : MF_BODY) + 2 * cp);
            int total = 0;
            for (int v : w) total += v;
            const int avail = maxX - qx;
            if (total > avail && total > 0)  // too wide: shrink the columns in proportion
                for (int& v : w) v = std::max(MulDiv(24, g.dpi, 96), v * avail / total);
            for (size_t r = 0; r < b.rows.size(); r++) {
                int x = qx;
                if (r == 0) {
                    MdOp h;
                    h.kind = MdOp::Fill;
                    h.rc = {qx, y, qx + std::min(total, avail), y + lh};
                    h.color = codeBg;
                    L.ops.push_back(h);
                }
                for (size_t c = 0; c < cols; c++) {
                    std::wstring s = c < b.rows[r].size() ? cellText(b.rows[r][c]) : L"";
                    const int f = r == 0 ? MF_BOLD : MF_BODY, tw = measure(s, f);
                    int tx = x + cp;
                    if (b.align[c] == 0) tx = x + (w[c] - tw) / 2;
                    else if (b.align[c] == 1) tx = x + w[c] - cp - tw;
                    MdOp t;
                    t.kind = MdOp::Text;
                    t.text = s;
                    t.font = f;
                    t.color = fg;
                    t.rc = {std::max(tx, x + cp), y + (lh - bodyH) / 2, x + w[c] - cp, y + lh};
                    L.ops.push_back(std::move(t));
                    // Cell border: square, one pixel.
                    MdOp e;
                    e.kind = MdOp::Box;
                    e.rc = {x, y, x + w[c] + 1, y + lh + 1};
                    e.color = g.pal.border;
                    L.ops.push_back(e);
                    x += w[c];
                }
                y += lh;
            }
            y += bodyH * 6 / 10;
            break;
        }
        }
        if (b.quote > 0) {  // the quote bar, the height of the block
            for (int q = 0; q < b.quote; q++) {
                MdOp bar;
                bar.kind = MdOp::Fill;
                bar.rc = {pad + q * MulDiv(16, g.dpi, 96), blockY, pad + q * MulDiv(16, g.dpi, 96) + MulDiv(3, g.dpi, 96), y - bodyH * 4 / 10};
                bar.color = g.pal.faint;
                L.ops.push_back(bar);
            }
        }
    }
    L.height = y + pad;
    SelectObject(dc, oldFont);
    ReleaseDC(g.sidePreview, dc);
    g_md = std::move(L);
}

void reparseMarkdown() {
    if (g.d->doc.size() > kSideMax) g_mdBlocks.clear();
    else g_mdBlocks = parseMarkdown(g.d->doc.text(0, g.d->doc.size()));
    g_md.width = -1;  // lay out again on the next paint
}

void updatePreviewScrollbar() {
    RECT rc;
    GetClientRect(g.sidePreview, &rc);
    SCROLLINFO si = {sizeof(si), SIF_RANGE | SIF_PAGE | SIF_POS};
    si.nMax = std::max(0, g_md.height);
    si.nPage = (UINT)rc.bottom;
    g.mdScroll = std::clamp(g.mdScroll, 0, std::max(0, g_md.height - (int)rc.bottom));
    si.nPos = g.mdScroll;
    SetScrollInfo(g.sidePreview, SB_VERT, &si, TRUE);
}

// Scrolls the preview to where the editor is: the block holding the editor's
// top line, plus how far into that block it is.
// The preview and the editor are tied by blocks: block i covers source lines
// [line_i, line_(i+1)) and preview rows [top_i, top_(i+1)); inside a block the
// two are interpolated. Used both ways, so they scroll together like the diff.
double previewYForLine(double line) {
    const size_t n = g_mdBlocks.size();
    if (!n) return 0;
    for (size_t i = 0; i < n; i++) {
        const double l0 = g_mdBlocks[i].line, l1 = i + 1 < n ? g_mdBlocks[i + 1].line : std::max<double>(l0 + 1, g_mdBlocks[i].lineEnd);
        const double y0 = g_md.blockTop[i], y1 = i + 1 < n ? g_md.blockTop[i + 1] : g_md.height;
        if (line < l0) return i == 0 ? y0 * (line / std::max(1.0, l0)) : y0;  // before the first block
        if (line < l1) return y0 + (y1 - y0) * (line - l0) / std::max(1.0, l1 - l0);
    }
    return g_md.height;
}

double previewLineForY(double y) {
    const size_t n = g_mdBlocks.size();
    if (!n) return 0;
    for (size_t i = 0; i < n; i++) {
        const double y0 = g_md.blockTop[i], y1 = i + 1 < n ? g_md.blockTop[i + 1] : g_md.height;
        const double l0 = g_mdBlocks[i].line, l1 = i + 1 < n ? g_mdBlocks[i + 1].line : std::max<double>(l0 + 1, g_mdBlocks[i].lineEnd);
        if (y < y0) return i == 0 ? l0 * (y / std::max(1.0, y0)) : l0;
        if (y < y1) return l0 + (l1 - l0) * (y - y0) / std::max(1.0, y1 - y0);
    }
    return g_mdBlocks.back().lineEnd;
}

// Editor moved: the preview follows.
void syncPreviewToEditor() {
    if (!g.sidePreview || !IsWindowVisible(g.sidePreview) || !g.d->doc.linesKnown() || g_md.blockTop.empty()) return;
    const u64 top = g.d->doc.lineOf(g.d->top);
    if (top == g.mdSyncedTop) return;  // already level (or the preview just moved the editor here)
    g.mdSyncedTop = top;
    g.mdScroll = std::max(0, (int)std::lround(previewYForLine((double)top)));
    updatePreviewScrollbar();
    InvalidateRect(g.sidePreview, nullptr, FALSE);
}

// Preview moved (wheel, scroll bar): the editor follows.
void syncEditorToPreview() {
    if (!g.d->doc.linesKnown() || g_md.blockTop.empty()) return;
    const u64 last = g.d->doc.newlineCount();
    const u64 line = std::min<u64>((u64)std::max(0.0, previewLineForY(g.mdScroll)), last);
    g.mdSyncedTop = line;  // so the editor does not push the preview back
    g.d->top = g.d->doc.lineStart(line);
    g.d->topFill = 0;
    refresh(false);
}

void paintPreview(HWND hwnd) {
    PAINTSTRUCT ps;
    HDC wdc = BeginPaint(hwnd, &ps);
    RECT rc;
    GetClientRect(hwnd, &rc);
    const int W = rc.right, H = rc.bottom;
    if (W <= 0 || H <= 0) {
        EndPaint(hwnd, &ps);
        return;
    }
    if (g_md.width != W || g_md.version != g.d->doc.version() || g_md.doc != g.d) {
        if (g_md.version != g.d->doc.version() || g_md.doc != g.d) reparseMarkdown();
        layoutMarkdown(W);
        updatePreviewScrollbar();
    }
    HDC dc = CreateCompatibleDC(wdc);
    HBITMAP bmp = CreateCompatibleBitmap(wdc, W, H);
    HGDIOBJ oldBmp = SelectObject(dc, bmp);
    fillRect(dc, 0, 0, W, H, g.pal.bg);
    fillRect(dc, 0, 0, edgeW(), H, g.pal.border);  // a line between editor and preview
    SetBkMode(dc, TRANSPARENT);
    HGDIOBJ oldFont = SelectObject(dc, g_mdFonts[MF_BODY]);
    const int s = g.mdScroll;
    for (const MdOp& op : g_md.ops) {
        if (op.rc.bottom - s < 0 || op.rc.top - s > H) continue;
        RECT r = op.rc;
        OffsetRect(&r, 0, -s);
        if (op.kind == MdOp::Fill) {
            fillRect(dc, r.left, r.top, r.right, r.bottom, op.color);
        } else if (op.kind == MdOp::Box) {
            HBRUSH b = CreateSolidBrush(op.color);
            FrameRect(dc, &r, b);
            if (op.strike) {  // a ticked task box: filled inside
                RECT in = r;
                InflateRect(&in, -3, -3);
                FillRect(dc, &in, b);
            }
            DeleteObject(b);
        } else {
            SelectObject(dc, g_mdFonts[op.font]);
            SetTextColor(dc, op.color);
            ExtTextOutW(dc, r.left, r.top, ETO_CLIPPED, &r, op.text.c_str(), (UINT)op.text.size(), nullptr);
            if (op.strike || op.underline) {
                SIZE sz = {};
                std::wstring t = op.text;
                while (!t.empty() && t.back() == L' ') t.pop_back();
                GetTextExtentPoint32W(dc, t.c_str(), (int)t.size(), &sz);
                TEXTMETRICW tm;
                GetTextMetricsW(dc, &tm);
                int ly = op.strike ? r.top + tm.tmAscent * 6 / 10 : r.top + tm.tmAscent + 1;
                fillRect(dc, r.left, ly, r.left + sz.cx, ly + std::max(1, MulDiv(1, g.dpi, 96)), op.color);
            }
        }
    }
    if (g_mdBlocks.empty()) {
        SelectObject(dc, g.uiFont);
        SetTextColor(dc, g.pal.dim);
        RECT t = rc;
        DrawTextW(dc, g.d->doc.size() > kSideMax ? L"The file is too large to preview (limit 64 MB)." : L"Nothing to preview yet.",
                  -1, &t, DT_CENTER | DT_VCENTER | DT_SINGLELINE);
    }
    SelectObject(dc, oldFont);
    BitBlt(wdc, 0, 0, W, H, dc, 0, 0, SRCCOPY);
    SelectObject(dc, oldBmp);
    DeleteObject(bmp);
    DeleteDC(dc);
    EndPaint(hwnd, &ps);
}

const MdOp* linkAt(int x, int y) {
    for (const MdOp& op : g_md.ops) {
        if (op.kind != MdOp::Text || op.url.empty()) continue;
        RECT r = op.rc;
        OffsetRect(&r, 0, -g.mdScroll);
        POINT pt = {x, y};
        if (PtInRect(&r, pt)) return &op;
    }
    return nullptr;
}

void openLink(const std::string& url) {
    std::wstring u = widenUtf8(url);
    if (u.rfind(L"http://", 0) == 0 || u.rfind(L"https://", 0) == 0 || u.rfind(L"mailto:", 0) == 0) {
        ShellExecuteW(nullptr, L"open", u.c_str(), nullptr, nullptr, SW_SHOWNORMAL);
        return;
    }
    if (u.empty() || u[0] == L'#') return;
    // A relative link to another file: open it in a tab.
    for (wchar_t& c : u)
        if (c == L'/') c = L'\\';
    std::wstring path = dirOf(g.d->path) + L"\\" + u;
    if (GetFileAttributesW(path.c_str()) != INVALID_FILE_ATTRIBUTES) openInTab(path);
}

// The divider between the editor and the side pane: drag it, double-click to reset.
LRESULT CALLBACK splitProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {
    switch (msg) {
    case WM_ERASEBKGND: return 1;
    case WM_PAINT: {
        PAINTSTRUCT ps;
        HDC dc = BeginPaint(hwnd, &ps);
        RECT rc;
        GetClientRect(hwnd, &rc);
        fillRect(dc, 0, 0, rc.right, rc.bottom, g.pal.face);
        // Grip: three small squares in the middle.
        const int cx = rc.right / 2, cy = rc.bottom / 2, k = std::max(2, MulDiv(2, g.dpi, 96));
        for (int n = -1; n <= 1; n++) fillRect(dc, cx - k / 2, cy + n * 3 * k, cx - k / 2 + k, cy + n * 3 * k + k, g.pal.faceFaint);
        EndPaint(hwnd, &ps);
        return 0;
    }
    case WM_SETCURSOR: SetCursor(LoadCursorW(nullptr, IDC_SIZEWE)); return TRUE;
    case WM_LBUTTONDBLCLK:
        if (GetWindowLongPtrW(hwnd, GWLP_USERDATA) == 1) g_fv.split = 0.2;  // the folder view's
        else g.sideSplit = 0.42;
        layoutFrame();
        saveSettings();
        return 0;
    case WM_LBUTTONDOWN:
        g.dragSplit = 2;
        g.dragOffset = GET_X_LPARAM(lp);
        SetCapture(hwnd);
        return 0;
    case WM_MOUSEMOVE:
        if (g.dragSplit == 2 && GetCapture() == hwnd) {
            POINT f = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
            MapWindowPoints(hwnd, g.frame, &f, 1);
            RECT rc;
            GetClientRect(g.frame, &rc);
            // Where the divider's left edge goes; the pane gets everything right of it.
            const int x = f.x - g.dragOffset;
            if (rc.right > 0 && GetWindowLongPtrW(hwnd, GWLP_USERDATA) == 1)
                g_fv.split = std::clamp((double)x / rc.right, 0.08, 0.6);  // the folder view: everything left of it
            else if (rc.right > 0)
                g.sideSplit = std::clamp((double)(rc.right - x - splitW()) / rc.right, 0.1, 0.9);
            layoutFrame();
            UpdateWindow(g.frame);
        }
        return 0;
    case WM_LBUTTONUP:
        if (GetCapture() == hwnd) {
            ReleaseCapture();
            saveSettings();
            SetFocus(g.view);
        }
        g.dragSplit = 0;
        return 0;
    case WM_CAPTURECHANGED: g.dragSplit = 0; return 0;
    }
    return DefWindowProcW(hwnd, msg, wp, lp);
}

LRESULT CALLBACK previewProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {
    switch (msg) {
    case WM_ERASEBKGND: return 1;
    case WM_PAINT: paintPreview(hwnd); return 0;
    case WM_SIZE:
        g_md.width = -1;
        InvalidateRect(hwnd, nullptr, FALSE);
        return 0;
    case WM_MOUSEWHEEL: {
        int lines = 3;
        SystemParametersInfoW(SPI_GETWHEELSCROLLLINES, 0, &lines, 0);
        const int step = MulDiv(g.ch, lines, 1);
        g.mdScroll -= GET_WHEEL_DELTA_WPARAM(wp) * step / WHEEL_DELTA;
        updatePreviewScrollbar();
        InvalidateRect(hwnd, nullptr, FALSE);
        syncEditorToPreview();
        return 0;
    }
    case WM_VSCROLL: {
        RECT rc;
        GetClientRect(hwnd, &rc);
        SCROLLINFO si = {sizeof(si), SIF_ALL};
        GetScrollInfo(hwnd, SB_VERT, &si);
        switch (LOWORD(wp)) {
        case SB_LINEUP: g.mdScroll -= g.ch * 2; break;
        case SB_LINEDOWN: g.mdScroll += g.ch * 2; break;
        case SB_PAGEUP: g.mdScroll -= rc.bottom * 9 / 10; break;
        case SB_PAGEDOWN: g.mdScroll += rc.bottom * 9 / 10; break;
        case SB_THUMBTRACK:
        case SB_THUMBPOSITION: g.mdScroll = si.nTrackPos; break;
        case SB_TOP: g.mdScroll = 0; break;
        case SB_BOTTOM: g.mdScroll = g_md.height; break;
        default: return 0;
        }
        updatePreviewScrollbar();
        InvalidateRect(hwnd, nullptr, FALSE);
        syncEditorToPreview();
        UpdateWindow(g.view);  // both move in the same frame while the thumb is dragged
        return 0;
    }
    case WM_SETCURSOR: {
        POINT pt;
        GetCursorPos(&pt);
        ScreenToClient(hwnd, &pt);
        if (LOWORD(lp) == HTCLIENT && linkAt(pt.x, pt.y)) {
            SetCursor(LoadCursorW(nullptr, IDC_HAND));
            return TRUE;
        }
        break;
    }
    case WM_LBUTTONUP:
        if (const MdOp* op = linkAt(GET_X_LPARAM(lp), GET_Y_LPARAM(lp))) openLink(op->url);
        return 0;
    }
    return DefWindowProcW(hwnd, msg, wp, lp);
}

// ---- hex view (binary files, or View > Show as Hex)
//
// Offset | 16 bytes in hex | the same bytes as text. Reads only the rows on
// screen, so it works on files of any size. Typing hex digits (or text in the
// right column) overwrites bytes; Delete removes one; Save writes the bytes.

struct HexState {
    u64 top = 0;          // first row shown
    u64 caret = 0;        // byte under the caret
    int nibble = 0;       // 0: high digit next, 1: low digit
    bool ascii = false;   // caret in the text column
    u64 syncedTop = NPOS; // editor top line the view last followed
};
HexState g_hex;

u64 hexRows() { return g.d->doc.size() / 16 + 1; }  // +1: room to type after the end
int hexOffDigits() { return g.d->doc.size() > 0xFFFFFFFFull ? 16 : 8; }
int hexX(int i, bool ascii) {
    const int pad = g.cw, hexStart = pad + (hexOffDigits() + 2) * g.cw;
    if (!ascii) return hexStart + (i * 3 + (i >= 8 ? 1 : 0)) * g.cw;
    return hexStart + (16 * 3 + 3) * g.cw + i * g.cw;
}
int hexVisibleRows() {
    if (g.ch <= 0) return 1;
    RECT rc;
    GetClientRect(g.sideHex, &rc);
    return std::max(1, (int)rc.bottom / g.ch);
}

void hexScrollbar() {
    if (!g.d || !g.sideHex || g.ch <= 0) return;  // not ready during window creation
    SCROLLINFO si = {sizeof(si), SIF_RANGE | SIF_PAGE | SIF_POS};
    const u64 rows = hexRows();
    int sh = 0;
    while ((rows >> sh) > 0x3FFFFFFFull) sh++;
    g.hexShift = sh;
    si.nMax = (int)(rows >> sh);
    si.nPage = (UINT)std::max(1, hexVisibleRows() >> sh);
    si.nPos = (int)(g_hex.top >> sh);
    SetScrollInfo(g.sideHex, SB_VERT, &si, TRUE);
}

void hexEnsureCaretVisible() {
    const u64 row = g_hex.caret / 16, vis = (u64)hexVisibleRows();
    if (row < g_hex.top) g_hex.top = row;
    else if (row >= g_hex.top + vis) g_hex.top = row - vis + 1;
}

// The hex view moved: the editor goes to the same bytes.
void hexSyncEditor(bool caretToo) {
    if (caretToo) {
        g.d->caret = g.d->anchor = std::min(g_hex.caret, g.d->doc.size());
        g.d->wantCol = -1;
    }
    g.d->top = std::min(g_hex.top * 16, g.d->doc.size());
    g.d->topFill = 0;
    g_hex.syncedTop = g.d->doc.linesKnown() ? g.d->doc.lineOf(g.d->top) : NPOS;
    refresh(false);
}

// The editor moved: the hex view follows.
void syncHexToEditor() {
    if (!g.sideHex || !IsWindowVisible(g.sideHex) || !g.d->doc.linesKnown()) return;
    const u64 line = g.d->doc.lineOf(g.d->top);
    if (line == g_hex.syncedTop) return;
    g_hex.syncedTop = line;
    g_hex.top = std::min(g.d->top / 16, hexRows() - 1);
    hexScrollbar();
    InvalidateRect(g.sideHex, nullptr, FALSE);
}

void paintHex(HWND hwnd) {
    PAINTSTRUCT ps;
    HDC wdc = BeginPaint(hwnd, &ps);
    RECT rc;
    GetClientRect(hwnd, &rc);
    const int W = rc.right, H = rc.bottom;
    HDC dc = CreateCompatibleDC(wdc);
    HBITMAP bmp = CreateCompatibleBitmap(wdc, std::max(1, W), std::max(1, H));
    HGDIOBJ ob = SelectObject(dc, bmp);
    const COLORREF bg = g.pal.bg, fg = g.pal.fg, dim = g.pal.dim, sel = g.pal.selection;
    fillRect(dc, 0, 0, W, H, bg);
    HGDIOBJ of = SelectObject(dc, g.font);
    SetBkMode(dc, TRANSPARENT);
    const u64 size = g.d->doc.size(), s0 = selMin(), s1 = selMax();
    const bool focused = GetFocus() == hwnd;
    u8 buf[16];
    for (int r = 0; r * g.ch < H; r++) {
        const u64 row = g_hex.top + (u64)r;
        const u64 off = row * 16;
        if (off > size) break;
        const int y = r * g.ch;
        const u64 n = std::min<u64>(16, size - off);
        g.d->doc.copy(off, buf, n);
        wchar_t t[24];
        swprintf(t, 24, hexOffDigits() == 16 ? L"%016llX" : L"%08llX", (unsigned long long)off);
        SetTextColor(dc, dim);
        TextOutW(dc, g.cw, y, t, hexOffDigits());
        for (int i = 0; i < 16; i++) {
            const u64 at = off + (u64)i;
            const bool isCaret = at == g_hex.caret;
            const bool inSel = at >= s0 && at < s1;
            if ((u64)i >= n && !isCaret) continue;
            const int xh = hexX(i, false), xa = hexX(i, true);
            if (inSel) {
                fillRect(dc, xh, y, xh + 2 * g.cw, y + g.ch, sel);
                fillRect(dc, xa, y, xa + g.cw, y + g.ch, sel);
            }
            if (isCaret) {
                // The active column gets a filled caret cell; the other one an outline.
                const COLORREF cc = focused ? g.pal.accent : blend(g.pal.accent, bg, 50);
                const int ax = g_hex.ascii ? xa : xh + g_hex.nibble * g.cw, aw = g.cw;
                fillRect(dc, ax, y, ax + aw, y + g.ch, blend(cc, bg, 45));
                fillRect(dc, ax, y + g.ch - 2, ax + aw, y + g.ch, cc);
                const int ox = g_hex.ascii ? xh : xa, ow = g_hex.ascii ? 2 * g.cw : g.cw;
                fillRect(dc, ox, y, ox + ow, y + 1, cc);
                fillRect(dc, ox, y + g.ch - 1, ox + ow, y + g.ch, cc);
            }
            if ((u64)i >= n) continue;
            const u8 b = buf[i];
            swprintf(t, 4, L"%02X", b);
            SetTextColor(dc, b == 0 ? dim : fg);
            TextOutW(dc, xh, y, t, 2);
            wchar_t ch = (b >= 0x20 && b < 0x7F) ? (wchar_t)b : L'\x00B7';
            SetTextColor(dc, (b >= 0x20 && b < 0x7F) ? fg : dim);
            TextOutW(dc, xa, y, &ch, 1);
        }
    }
    // Column separators.
    const int sx = hexX(0, false) - g.cw, ax = hexX(0, true) - g.cw;
    fillRect(dc, sx, 0, sx + 1, H, g.pal.border);
    fillRect(dc, ax, 0, ax + 1, H, g.pal.border);
    fillRect(dc, 0, 0, edgeW(), H, g.pal.border);
    SelectObject(dc, of);
    BitBlt(wdc, 0, 0, W, H, dc, 0, 0, SRCCOPY);
    SelectObject(dc, ob);
    DeleteObject(bmp);
    DeleteDC(dc);
    EndPaint(hwnd, &ps);
}

// Writes one byte at `at` (appends at the end), as its own undo step.
void hexPutByte(u64 at, u8 b) {
    const u64 size = g.d->doc.size();
    g.d->doc.breakCoalesce();
    g.d->doc.beginGroup();
    if (at < size) g.d->doc.erase(at, 1);
    g.d->doc.insert(std::min(at, size), &b, 1);
    g.d->doc.endGroup();
}

void hexMove(i64 delta, bool toAscii = false) {
    (void)toAscii;
    const i64 c = (i64)g_hex.caret + delta;
    g_hex.caret = (u64)std::clamp<i64>(c, 0, (i64)g.d->doc.size());
    g_hex.nibble = 0;
    hexEnsureCaretVisible();
    hexScrollbar();
    hexSyncEditor(true);
    InvalidateRect(g.sideHex, nullptr, FALSE);
}

int hexDigit(wchar_t c) {
    if (c >= L'0' && c <= L'9') return c - L'0';
    if (c >= L'a' && c <= L'f') return c - L'a' + 10;
    if (c >= L'A' && c <= L'F') return c - L'A' + 10;
    return -1;
}

LRESULT CALLBACK hexProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {
    switch (msg) {
    case WM_ERASEBKGND: return 1;
    case WM_PAINT: paintHex(hwnd); return 0;
    case WM_SIZE: hexScrollbar(); return 0;
    case WM_SETFOCUS:
    case WM_KILLFOCUS: InvalidateRect(hwnd, nullptr, FALSE); return 0;
    case WM_GETDLGCODE: return DLGC_WANTALLKEYS | DLGC_WANTCHARS;
    case WM_MOUSEWHEEL: {
        int lines = 3;
        SystemParametersInfoW(SPI_GETWHEELSCROLLLINES, 0, &lines, 0);
        i64 t = (i64)g_hex.top - (i64)GET_WHEEL_DELTA_WPARAM(wp) * lines / WHEEL_DELTA;
        g_hex.top = (u64)std::clamp<i64>(t, 0, (i64)hexRows() - 1);
        hexScrollbar();
        InvalidateRect(hwnd, nullptr, FALSE);
        hexSyncEditor(false);
        return 0;
    }
    case WM_VSCROLL: {
        SCROLLINFO si = {sizeof(si), SIF_ALL};
        GetScrollInfo(hwnd, SB_VERT, &si);
        i64 t = (i64)g_hex.top, page = std::max(1, hexVisibleRows() - 1);
        switch (LOWORD(wp)) {
        case SB_LINEUP: t--; break;
        case SB_LINEDOWN: t++; break;
        case SB_PAGEUP: t -= page; break;
        case SB_PAGEDOWN: t += page; break;
        case SB_TOP: t = 0; break;
        case SB_BOTTOM: t = (i64)hexRows(); break;
        case SB_THUMBTRACK:
        case SB_THUMBPOSITION: t = (i64)((u64)(unsigned)si.nTrackPos << g.hexShift); break;
        default: return 0;
        }
        g_hex.top = (u64)std::clamp<i64>(t, 0, (i64)hexRows() - 1);
        hexScrollbar();
        InvalidateRect(hwnd, nullptr, FALSE);
        hexSyncEditor(false);
        UpdateWindow(g.view);
        return 0;
    }
    case WM_LBUTTONDOWN: {
        SetFocus(hwnd);
        const int x = GET_X_LPARAM(lp), y = GET_Y_LPARAM(lp);
        const u64 row = g_hex.top + (u64)std::max(0, y / g.ch);
        int best = -1;
        bool ascii = x >= hexX(0, true) - g.cw / 2;
        for (int i = 0; i < 16; i++) {
            const int x0 = hexX(i, ascii), w = ascii ? g.cw : 3 * g.cw;
            if (x >= x0 - (ascii ? 0 : g.cw / 2) && x < x0 + w) best = i;
        }
        if (best < 0) best = x < hexX(0, ascii) ? 0 : 15;
        g_hex.ascii = ascii;
        g_hex.caret = std::min(row * 16 + (u64)best, g.d->doc.size());
        g_hex.nibble = (!ascii && x >= hexX(best, false) + g.cw) ? 1 : 0;
        hexSyncEditor(true);
        InvalidateRect(hwnd, nullptr, FALSE);
        return 0;
    }
    case WM_KEYDOWN: {
        const bool ctrl = GetKeyState(VK_CONTROL) < 0;
        const i64 page = (i64)std::max(1, hexVisibleRows() - 1) * 16;
        switch (wp) {
        case VK_LEFT: hexMove(-1); return 0;
        case VK_RIGHT: hexMove(1); return 0;
        case VK_UP: hexMove(-16); return 0;
        case VK_DOWN: hexMove(16); return 0;
        case VK_PRIOR: hexMove(-page); return 0;
        case VK_NEXT: hexMove(page); return 0;
        case VK_HOME: hexMove(ctrl ? -(i64)g_hex.caret : -(i64)(g_hex.caret % 16)); return 0;
        case VK_END: hexMove(ctrl ? (i64)(g.d->doc.size() - g_hex.caret) : (i64)(15 - g_hex.caret % 16)); return 0;
        case VK_TAB:
            g_hex.ascii = !g_hex.ascii;
            g_hex.nibble = 0;
            InvalidateRect(hwnd, nullptr, FALSE);
            return 0;
        case VK_BACK: hexMove(-1); return 0;
        case VK_DELETE:
            if (g_hex.caret < g.d->doc.size()) {
                g.d->doc.breakCoalesce();
                g.d->doc.erase(g_hex.caret, 1);
                hexSyncEditor(true);
                InvalidateRect(hwnd, nullptr, FALSE);
            }
            return 0;
        }
        return 0;
    }
    case WM_CHAR: {
        const wchar_t c = (wchar_t)wp;
        if (c < 0x20) return 0;
        if (g_hex.ascii) {
            if (c > 0xFF) {
                MessageBeep(MB_OK);
                return 0;
            }
            hexPutByte(g_hex.caret, (u8)c);
            hexMove(1);
            return 0;
        }
        const int d = hexDigit(c);
        if (d < 0) {
            MessageBeep(MB_OK);
            return 0;
        }
        u8 b = 0;
        if (g_hex.caret < g.d->doc.size()) g.d->doc.copy(g_hex.caret, &b, 1);
        b = g_hex.nibble == 0 ? (u8)((d << 4) | (b & 0x0F)) : (u8)((b & 0xF0) | d);
        hexPutByte(g_hex.caret, b);
        if (g_hex.nibble == 0) {
            g_hex.nibble = 1;
            hexSyncEditor(true);
            InvalidateRect(hwnd, nullptr, FALSE);
        } else {
            hexMove(1);
        }
        return 0;
    }
    }
    return DefWindowProcW(hwnd, msg, wp, lp);
}

// ---- CSV / TSV table

struct CsvState {
    std::vector<u64> rows;       // row starts + end
    std::vector<int> widths;     // column widths in pixels
    char delim = ',';
    bool truncated = false;
    u64 version = NPOS;
    const DocState* doc = nullptr;
    u64 top = 1;                 // first body row shown (row 0 is the header)
    int scrollX = 0;
    u64 row = 1;                 // selected cell
    int col = 0;
    HWND edit = nullptr;         // in-place cell editor
    u64 syncedTop = NPOS;
    int dragCol = -1, dragX = 0, dragW = 0;  // resizing a column
};
CsvState g_csv;

bool isTsvPath() {
    const std::wstring& p = g.d->path;
    return p.size() > 4 && _wcsicmp(p.c_str() + p.size() - 4, L".tsv") == 0;
}

// Row r's text, without its line break.
std::string csvRowText(u64 r) {
    if (r + 1 >= g_csv.rows.size()) return std::string();
    u64 a = g_csv.rows[(size_t)r], b = std::min(g_csv.rows[(size_t)r + 1], g.d->doc.size());
    if (b <= a) return std::string();
    std::string t = g.d->doc.text(a, std::min<u64>(b - a, 1u << 20));
    while (!t.empty() && (t.back() == '\n' || t.back() == '\r')) t.pop_back();
    return t;
}

std::vector<CsvField> csvRowFields(u64 r, std::string& text) {
    text = csvRowText(r);
    std::vector<CsvField> f;
    csvFields(text.data(), text.size(), 0, g_csv.delim, f);
    return f;
}

std::wstring csvCell(const std::string& text, const CsvField& f) {
    std::wstring w = fromDocBytes(csvValue(text.data() + f.start, (size_t)(f.end - f.start)));
    for (wchar_t& c : w)
        if (c == L'\n') c = L'\x21B5';  // line breaks inside a cell: shown as ↵
    w.erase(std::remove(w.begin(), w.end(), L'\r'), w.end());
    return w;
}

int csvRowH() { return g.ch + MulDiv(6, g.dpi, 96); }
int csvGutterW() {
    wchar_t b[32];
    int n = swprintf(b, 32, L"%llu", (unsigned long long)std::max<size_t>(1, g_csv.rows.size()));
    return (n + 2) * g.cw;
}

void rebuildCsv() {
    g_csv.doc = g.d;
    g_csv.version = g.d->doc.version();
    g_csv.rows.clear();
    if (g.d->doc.size() > kSideMax) return;
    std::string text = g.d->doc.text(0, g.d->doc.size());
    g_csv.delim = csvSniff(text.data(), text.size(), isTsvPath());
    g_csv.rows = csvRows(text.data(), text.size(), 5000000, g_csv.truncated);
    // Column widths from the header and the first rows, kept if already set.
    HDC dc = GetDC(g.sideCsv);
    HGDIOBJ of = SelectObject(dc, g.font);
    std::vector<int> w;
    const u64 sample = std::min<u64>(g_csv.rows.size() ? g_csv.rows.size() - 1 : 0, 300);
    for (u64 r = 0; r < sample; r++) {
        std::string t;
        std::vector<CsvField> f = csvRowFields(r, t);
        if (w.size() < f.size()) w.resize(f.size(), 0);
        for (size_t c = 0; c < f.size(); c++) {
            std::wstring v = csvCell(t, f[c]);
            SIZE sz = {};
            GetTextExtentPoint32W(dc, v.c_str(), (int)std::min<size_t>(v.size(), 60), &sz);
            w[c] = std::max(w[c], (int)sz.cx);
        }
    }
    SelectObject(dc, of);
    ReleaseDC(g.sideCsv, dc);
    const int pad = 2 * g.cw;
    for (size_t c = 0; c < w.size(); c++) {
        int v = std::clamp(w[c] + pad, 5 * g.cw, 40 * g.cw);
        if (c < g_csv.widths.size() && g_csv.widths[c] > 0) v = g_csv.widths[c];  // the user resized it
        w[c] = v;
    }
    g_csv.widths = w;
    if (g_csv.widths.empty()) g_csv.widths.push_back(10 * g.cw);
    const u64 body = g_csv.rows.size() > 2 ? g_csv.rows.size() - 2 : 0;  // rows minus header, minus the end entry
    g_csv.top = std::clamp<u64>(g_csv.top, 1, std::max<u64>(1, body));
    g_csv.row = std::clamp<u64>(g_csv.row, 1, std::max<u64>(1, body));
    g_csv.col = std::clamp(g_csv.col, 0, (int)g_csv.widths.size() - 1);
}

u64 csvBodyRows() { return g_csv.rows.size() > 2 ? g_csv.rows.size() - 2 : 0; }
int csvVisibleRows() {
    RECT rc;
    GetClientRect(g.sideCsv, &rc);
    if (csvRowH() <= 0) return 1;
    return std::max(1, ((int)rc.bottom - csvRowH()) / csvRowH());
}
int csvColX(int c) {
    int x = csvGutterW() - g_csv.scrollX;
    for (int k = 0; k < c && k < (int)g_csv.widths.size(); k++) x += g_csv.widths[(size_t)k];
    return x;
}
int csvTotalW() {
    int w = csvGutterW();
    for (int v : g_csv.widths) w += v;
    return w;
}

void csvScrollbars() {
    if (!g.d || !g.sideCsv || g.ch <= 0) return;  // not ready during window creation
    RECT rc;
    GetClientRect(g.sideCsv, &rc);
    SCROLLINFO si = {sizeof(si), SIF_RANGE | SIF_PAGE | SIF_POS};
    si.nMin = 1;
    si.nMax = (int)std::min<u64>(std::max<u64>(1, csvBodyRows()), 0x7FFFFFFF);
    si.nPage = (UINT)csvVisibleRows();
    si.nPos = (int)g_csv.top;
    SetScrollInfo(g.sideCsv, SB_VERT, &si, TRUE);
    si.nMin = 0;
    si.nMax = csvTotalW();
    si.nPage = (UINT)rc.right;
    g_csv.scrollX = std::clamp(g_csv.scrollX, 0, std::max(0, csvTotalW() - (int)rc.right));
    si.nPos = g_csv.scrollX;
    SetScrollInfo(g.sideCsv, SB_HORZ, &si, TRUE);
}

void paintCsv(HWND hwnd) {
    if (g_csv.doc != g.d || g_csv.version != g.d->doc.version()) rebuildCsv();
    PAINTSTRUCT ps;
    HDC wdc = BeginPaint(hwnd, &ps);
    RECT rc;
    GetClientRect(hwnd, &rc);
    const int W = rc.right, H = rc.bottom, rh = csvRowH(), gut = csvGutterW(), px = MulDiv(1, g.dpi, 96);
    HDC dc = CreateCompatibleDC(wdc);
    HBITMAP bmp = CreateCompatibleBitmap(wdc, std::max(1, W), std::max(1, H));
    HGDIOBJ ob = SelectObject(dc, bmp);
    const COLORREF bg = g.pal.bg, fg = g.pal.fg, grid = g.pal.border, head = g.pal.face, dim = g.pal.dim;
    fillRect(dc, 0, 0, W, H, bg);
    HGDIOBJ of = SelectObject(dc, g.font);
    SetBkMode(dc, TRANSPARENT);
    const bool focused = GetFocus() == hwnd || (g_csv.edit && GetFocus() == g_csv.edit);
    auto drawRow = [&](u64 r, int y, bool header) {
        std::string t;
        std::vector<CsvField> f = csvRowFields(r, t);
        if (header) fillRect(dc, 0, y, W, y + rh, head);
        else if (r % 2 == 0) fillRect(dc, gut, y, W, y + rh, blend(fg, bg, g.pal.dark ? 4 : 3));  // zebra rows
        // Row number.
        wchar_t b[32];
        int k = header ? 0 : swprintf(b, 32, L"%llu", (unsigned long long)r);
        RECT nr = {0, y, gut - g.cw / 2, y + rh};
        fillRect(dc, 0, y, gut, y + rh, head);
        SetTextColor(dc, dim);
        if (k) DrawTextW(dc, b, k, &nr, DT_RIGHT | DT_VCENTER | DT_SINGLELINE);
        for (size_t c = 0; c < g_csv.widths.size(); c++) {
            const int x = csvColX((int)c), w = g_csv.widths[c];
            if (x > W) break;
            if (x + w < gut) continue;
            RECT cr = {std::max(x, gut), y, x + w, y + rh};
            const bool isSel = !header && r == g_csv.row && (int)c == g_csv.col;
            if (isSel) fillRect(dc, cr.left, cr.top, cr.right, cr.bottom, focused ? blend(g.pal.accent, bg, 30) : g.pal.selection);
            if (c < f.size()) {
                std::wstring v = csvCell(t, f[c]);
                RECT tr = {x + g.cw, y, x + w - g.cw / 2, y + rh};
                IntersectClipRect(dc, cr.left, cr.top, cr.right, cr.bottom);
                SetTextColor(dc, fg);
                HGDIOBJ hf = nullptr;
                DrawTextW(dc, v.c_str(), (int)v.size(), &tr, DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX | DT_END_ELLIPSIS);
                SelectClipRgn(dc, nullptr);
                (void)hf;
            }
            fillRect(dc, x + w - 1, y, x + w, y + rh, grid);  // column line
            if (isSel) {  // a square frame around the selected cell
                HBRUSH fb = CreateSolidBrush(g.pal.accent);
                RECT fr = {x, y, x + w, y + rh};
                FrameRect(dc, &fr, fb);
                InflateRect(&fr, -px, -px);
                FrameRect(dc, &fr, fb);
                DeleteObject(fb);
            }
        }
        fillRect(dc, 0, y + rh - 1, W, y + rh, grid);  // row line
        fillRect(dc, gut - 1, y, gut, y + rh, grid);
    };
    if (g_csv.rows.size() >= 2) {
        drawRow(0, 0, true);  // the header stays on top
        int y = rh;
        for (u64 r = g_csv.top; r + 1 < g_csv.rows.size() && y < H; r++, y += rh) drawRow(r, y, false);
    } else {
        RECT t = rc;
        SetTextColor(dc, dim);
        DrawTextW(dc, g.d->doc.size() > kSideMax ? L"The file is too large for the table (limit 64 MB)." : L"Empty",
                  -1, &t, DT_CENTER | DT_VCENTER | DT_SINGLELINE);
    }
    fillRect(dc, 0, 0, edgeW(), H, grid);
    SelectObject(dc, of);
    BitBlt(wdc, 0, 0, W, H, dc, 0, 0, SRCCOPY);
    SelectObject(dc, ob);
    DeleteObject(bmp);
    DeleteDC(dc);
    EndPaint(hwnd, &ps);
}

// Selects the current cell's text in the editor (keeps the focus in the table).
void csvShowInEditor() {
    if (g_csv.row + 1 >= g_csv.rows.size()) return;
    std::string t;
    std::vector<CsvField> f = csvRowFields(g_csv.row, t);
    const u64 base = g_csv.rows[(size_t)g_csv.row];
    u64 a = base, b = base;
    if (g_csv.col < (int)f.size()) {
        a = base + f[(size_t)g_csv.col].start;
        b = base + f[(size_t)g_csv.col].end;
    }
    g.d->caret = std::min(a, g.d->doc.size());
    g.d->anchor = std::min(b, g.d->doc.size());
    g.d->wantCol = -1;
    g_csv.syncedTop = NPOS;
    refresh(true);
}

void csvEnsureVisible() {
    const u64 vis = (u64)csvVisibleRows();
    if (g_csv.row < g_csv.top) g_csv.top = g_csv.row;
    else if (g_csv.row >= g_csv.top + vis) g_csv.top = g_csv.row - vis + 1;
    RECT rc;
    GetClientRect(g.sideCsv, &rc);
    const int x = csvColX(g_csv.col) + g_csv.scrollX, w = g_csv.widths[(size_t)g_csv.col], gut = csvGutterW();
    if (x - g_csv.scrollX < gut) g_csv.scrollX = std::max(0, x - gut);
    else if (x + w - g_csv.scrollX > rc.right) g_csv.scrollX = x + w - (int)rc.right;
}

void csvMove(i64 dr, int dc) {
    const u64 body = csvBodyRows();
    if (!body) return;
    g_csv.row = (u64)std::clamp<i64>((i64)g_csv.row + dr, 1, (i64)body);
    g_csv.col = std::clamp(g_csv.col + dc, 0, (int)g_csv.widths.size() - 1);
    csvEnsureVisible();
    csvScrollbars();
    InvalidateRect(g.sideCsv, nullptr, FALSE);
    csvShowInEditor();
}

// The editor moved: the table follows (the row holding the editor's top line).
void syncCsvToEditor() {
    if (!g.sideCsv || !IsWindowVisible(g.sideCsv) || !g.d->doc.linesKnown() || g_csv.rows.size() < 3) return;
    const u64 line = g.d->doc.lineOf(g.d->top);
    if (line == g_csv.syncedTop) return;
    g_csv.syncedTop = line;
    const u64 off = g.d->top;
    auto it = std::upper_bound(g_csv.rows.begin(), g_csv.rows.end() - 1, off);
    u64 r = (u64)(it - g_csv.rows.begin());
    r = r ? r - 1 : 0;
    g_csv.top = std::clamp<u64>(r, 1, std::max<u64>(1, csvBodyRows()));
    csvScrollbars();
    InvalidateRect(g.sideCsv, nullptr, FALSE);
}

// The table moved: the editor follows.
void csvSyncEditor() {
    if (g_csv.top + 1 >= g_csv.rows.size()) return;
    g.d->top = std::min(g_csv.rows[(size_t)g_csv.top], g.d->doc.size());
    g.d->topFill = 0;
    g_csv.syncedTop = g.d->doc.linesKnown() ? g.d->doc.lineOf(g.d->top) : NPOS;
    refresh(false);
}

void csvCommitEdit(bool keep) {
    if (!g_csv.edit) return;
    HWND e = g_csv.edit;
    g_csv.edit = nullptr;
    if (keep) {
        if (g_csv.version != g.d->doc.version()) rebuildCsv();
        std::string t;
        std::vector<CsvField> f = csvRowFields(g_csv.row, t);
        const u64 base = g_csv.rows[(size_t)g_csv.row];
        std::wstring w = editText(e);
        std::replace(w.begin(), w.end(), L'\x21B5', L'\n');  // ↵ back to a line break
        std::string raw = csvQuote(toDocBytes(w.c_str(), (int)w.size()), g_csv.delim);
        if (g_csv.col < (int)f.size()) {
            const u64 a = base + f[(size_t)g_csv.col].start, b = base + f[(size_t)g_csv.col].end;
            if (g.d->doc.text(a, b - a) != raw) replaceRange(a, b, raw, a, a + raw.size());
        } else {
            // A cell past the row's last field: add the missing delimiters.
            std::string add(1, g_csv.delim);
            for (int k = (int)f.size(); k < g_csv.col; k++) add += g_csv.delim;
            const u64 at = base + t.size();
            replaceRange(at, at, add + raw, at, at + add.size() + raw.size());
        }
        rebuildCsv();
    }
    DestroyWindow(e);
    SetFocus(g.sideCsv);
    InvalidateRect(g.sideCsv, nullptr, FALSE);
}

LRESULT CALLBACK csvEditProc(HWND e, UINT msg, WPARAM wp, LPARAM lp, UINT_PTR, DWORD_PTR) {
    if (msg == WM_KEYDOWN) {
        if (wp == VK_RETURN) {
            csvCommitEdit(true);
            csvMove(1, 0);
            return 0;
        }
        if (wp == VK_ESCAPE) {
            csvCommitEdit(false);
            return 0;
        }
        if (wp == VK_TAB) {
            csvCommitEdit(true);
            csvMove(0, GetKeyState(VK_SHIFT) < 0 ? -1 : 1);
            return 0;
        }
    }
    if (msg == WM_CHAR && (wp == L'\r' || wp == 27 || wp == L'\t')) return 0;
    if (msg == WM_KILLFOCUS && g_csv.edit == e) {
        csvCommitEdit(true);
        return 0;
    }
    return DefSubclassProc(e, msg, wp, lp);
}

void csvBeginEdit() {
    if (g_csv.edit || g_csv.row + 1 >= g_csv.rows.size()) return;
    csvEnsureVisible();
    csvScrollbars();
    std::string t;
    std::vector<CsvField> f = csvRowFields(g_csv.row, t);
    std::wstring v = g_csv.col < (int)f.size() ? csvCell(t, f[(size_t)g_csv.col]) : L"";
    const int rh = csvRowH(), x = csvColX(g_csv.col), y = rh + (int)(g_csv.row - g_csv.top) * rh;
    g_csv.edit = CreateWindowExW(0, UI_EDIT, v.c_str(), WS_CHILD | WS_VISIBLE | ES_AUTOHSCROLL, x + 1, y + 1,
                                 g_csv.widths[(size_t)g_csv.col] - 2, rh - 2, g.sideCsv, nullptr, g.inst, nullptr);
    SendMessageW(g_csv.edit, WM_SETFONT, (WPARAM)g.font, TRUE);
    SetWindowSubclass(g_csv.edit, csvEditProc, 1, 0);
    SetFocus(g_csv.edit);
    SendMessageW(g_csv.edit, EM_SETSEL, 0, -1);
}

bool csvHit(int x, int y, u64& row, int& col, bool& onBorder) {
    const int rh = csvRowH();
    onBorder = false;
    col = -1;
    for (int c = 0; c < (int)g_csv.widths.size(); c++) {
        const int x0 = csvColX(c), x1 = x0 + g_csv.widths[(size_t)c];
        if (y < rh && std::abs(x - x1) <= 3) {  // the header's column edge: resize
            onBorder = true;
            col = c;
            return true;
        }
        if (x >= x0 && x < x1) col = c;
    }
    if (col < 0 || x < csvGutterW()) return false;
    if (y < rh) return false;  // header
    row = g_csv.top + (u64)((y - rh) / rh);
    return row >= 1 && row <= csvBodyRows();
}

LRESULT CALLBACK csvProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {
    if (msg >= WM_CTLCOLORMSGBOX && msg <= WM_CTLCOLORSTATIC) return themeCtlColor(msg, wp, g.pal);
    switch (msg) {
    case WM_ERASEBKGND: return 1;
    case WM_PAINT: paintCsv(hwnd); return 0;
    case WM_SIZE: csvScrollbars(); return 0;
    case WM_SETFOCUS:
    case WM_KILLFOCUS: InvalidateRect(hwnd, nullptr, FALSE); return 0;
    case WM_GETDLGCODE: return DLGC_WANTALLKEYS;
    case WM_MOUSEWHEEL: {
        int lines = 3;
        SystemParametersInfoW(SPI_GETWHEELSCROLLLINES, 0, &lines, 0);
        csvCommitEdit(true);
        i64 t = (i64)g_csv.top - (i64)GET_WHEEL_DELTA_WPARAM(wp) * lines / WHEEL_DELTA;
        g_csv.top = (u64)std::clamp<i64>(t, 1, std::max<i64>(1, (i64)csvBodyRows()));
        csvScrollbars();
        InvalidateRect(hwnd, nullptr, FALSE);
        csvSyncEditor();
        return 0;
    }
    case WM_VSCROLL:
    case WM_HSCROLL: {
        csvCommitEdit(true);
        const bool v = msg == WM_VSCROLL;
        SCROLLINFO si = {sizeof(si), SIF_ALL};
        GetScrollInfo(hwnd, v ? SB_VERT : SB_HORZ, &si);
        i64 pos = v ? (i64)g_csv.top : g_csv.scrollX, page = v ? csvVisibleRows() - 1 : (i64)si.nPage * 9 / 10,
            line = v ? 1 : g.cw * 4;
        switch (LOWORD(wp)) {
        case SB_LINEUP: pos -= line; break;
        case SB_LINEDOWN: pos += line; break;
        case SB_PAGEUP: pos -= std::max<i64>(1, page); break;
        case SB_PAGEDOWN: pos += std::max<i64>(1, page); break;
        case SB_THUMBTRACK:
        case SB_THUMBPOSITION: pos = si.nTrackPos; break;
        default: return 0;
        }
        if (v) g_csv.top = (u64)std::clamp<i64>(pos, 1, std::max<i64>(1, (i64)csvBodyRows()));
        else g_csv.scrollX = (int)std::max<i64>(0, pos);
        csvScrollbars();
        InvalidateRect(hwnd, nullptr, FALSE);
        if (v) {
            csvSyncEditor();
            UpdateWindow(g.view);
        }
        return 0;
    }
    case WM_SETCURSOR: {
        POINT pt;
        GetCursorPos(&pt);
        ScreenToClient(hwnd, &pt);
        u64 r;
        int c;
        bool border;
        csvHit(pt.x, pt.y, r, c, border);
        if (border || g_csv.dragCol >= 0) {
            SetCursor(LoadCursorW(nullptr, IDC_SIZEWE));
            return TRUE;
        }
        break;
    }
    case WM_LBUTTONDOWN:
    case WM_LBUTTONDBLCLK: {
        csvCommitEdit(true);
        SetFocus(hwnd);
        u64 r = 0;
        int c;
        bool border;
        const int x = GET_X_LPARAM(lp), y = GET_Y_LPARAM(lp);
        if (csvHit(x, y, r, c, border)) {
            if (border) {  // drag a column edge
                g_csv.dragCol = c;
                g_csv.dragX = x;
                g_csv.dragW = g_csv.widths[(size_t)c];
                SetCapture(hwnd);
                return 0;
            }
            g_csv.row = r;
            g_csv.col = c;
            InvalidateRect(hwnd, nullptr, FALSE);
            csvShowInEditor();
            if (msg == WM_LBUTTONDBLCLK) csvBeginEdit();
        }
        return 0;
    }
    case WM_MOUSEMOVE:
        if (g_csv.dragCol >= 0 && GetCapture() == hwnd) {
            g_csv.widths[(size_t)g_csv.dragCol] = std::max(3 * g.cw, g_csv.dragW + GET_X_LPARAM(lp) - g_csv.dragX);
            csvScrollbars();
            InvalidateRect(hwnd, nullptr, FALSE);
        }
        return 0;
    case WM_LBUTTONUP:
        if (g_csv.dragCol >= 0) {
            g_csv.dragCol = -1;
            ReleaseCapture();
        }
        return 0;
    case WM_KEYDOWN: {
        const bool ctrl = GetKeyState(VK_CONTROL) < 0, shift = GetKeyState(VK_SHIFT) < 0;
        switch (wp) {
        case VK_UP: csvMove(-1, 0); return 0;
        case VK_DOWN: csvMove(1, 0); return 0;
        case VK_LEFT: csvMove(0, -1); return 0;
        case VK_RIGHT: csvMove(0, 1); return 0;
        case VK_TAB: csvMove(0, shift ? -1 : 1); return 0;
        case VK_PRIOR: csvMove(-(csvVisibleRows() - 1), 0); return 0;
        case VK_NEXT: csvMove(csvVisibleRows() - 1, 0); return 0;
        case VK_HOME: csvMove(ctrl ? -(i64)g_csv.row : 0, -g_csv.col); return 0;
        case VK_END: csvMove(ctrl ? (i64)csvBodyRows() : 0, (int)g_csv.widths.size()); return 0;
        case VK_RETURN:
        case VK_F2: csvBeginEdit(); return 0;
        case VK_DELETE:  // empties the cell
            csvBeginEdit();
            if (g_csv.edit) {
                SetWindowTextW(g_csv.edit, L"");
                csvCommitEdit(true);
            }
            return 0;
        }
        return 0;
    }
    case WM_CHAR:
        // Typing starts editing the cell with that character.
        if (wp >= 0x20 && !g_csv.edit) {
            csvBeginEdit();
            if (g_csv.edit) {
                wchar_t s[2] = {(wchar_t)wp, 0};
                SetWindowTextW(g_csv.edit, s);
                SendMessageW(g_csv.edit, EM_SETSEL, 1, 1);
            }
        }
        return 0;
    }
    return DefWindowProcW(hwnd, msg, wp, lp);
}

// ---- the pane as a whole

// A tree as the lists look: rows as high as the lists' (scRowH), no lines
// between the rows, a whole row lit under the mouse and when selected, and
// Windows' current chevrons that fade in.
void treeModern(HWND t) {
    if (!t) return;
    const int h = g.statusH & ~1;  // (a tree's rows are an even number of pixels high)
    if (TreeView_GetItemHeight(t) != h) TreeView_SetItemHeight(t, h);
    TreeView_SetIndent(t, MulDiv(16, g.dpi, 96));
    if (t != g.sideTree) SendMessageW(t, UITVM_SETICONSIZE, (WPARAM)fileIconPx(), 0);  // (the icons follow the DPI)
    LONG st = GetWindowLongW(t, GWL_STYLE);
    const LONG want = (st & ~TVS_HASLINES) | TVS_FULLROWSELECT;
    if (want != st) SetWindowLongW(t, GWL_STYLE, want);
}

void themeSidePane() {
    if (!g.sideTree) return;
    treeModern(g.sideTree);
    TreeView_SetBkColor(g.sideTree, g.pal.bg);
    TreeView_SetTextColor(g.sideTree, g.pal.fg);
    SendMessageW(g.sideTree, WM_SETFONT, (WPARAM)g.font, TRUE);
    for (HWND w : {g.sideHex, g.sideCsv}) {
        InvalidateRect(w, nullptr, FALSE);
    }
    g_md.width = -1;
}

// Brings the pane up to date with the open tab (after switching tab, opening,
// toggling, or an edit settled).
void updateSidePane() {
    if (!g.sideTree) return;
    const bool vis = sideVisible();
    const int kind = sideKind();
    const bool shown = vis && dockShowing(DP_SIDE);  // and in front in its dock group
    ShowWindow(g.sideTree, shown && (kind == SIDE_JSON || kind == SIDE_XML) ? SW_SHOW : SW_HIDE);
    if (g_dataBar.wnd) ShowWindow(g_dataBar.wnd, shown && (kind == SIDE_JSON || kind == SIDE_XML) ? SW_SHOW : SW_HIDE);
    ShowWindow(g.sidePreview, shown && kind == SIDE_MD ? SW_SHOW : SW_HIDE);
    ShowWindow(g.sideHex, shown && kind == SIDE_HEX ? SW_SHOW : SW_HIDE);
    ShowWindow(g.sideCsv, shown && kind == SIDE_CSV ? SW_SHOW : SW_HIDE);
    dockSideChanged();  // its caption names the view, which may have changed
    if (vis && kind == SIDE_HEX) {
        g_hex.caret = std::min(g.d->caret, g.d->doc.size());
        g_hex.syncedTop = NPOS;
        syncHexToEditor();
        hexScrollbar();
        InvalidateRect(g.sideHex, nullptr, FALSE);
        return;
    }
    if (vis && kind == SIDE_CSV) {
        if (g_csv.doc != g.d || g_csv.version != g.d->doc.version()) {
            if (g_csv.doc != g.d) g_csv = CsvState();  // another file: fresh widths and selection
            rebuildCsv();
        }
        g_csv.syncedTop = NPOS;
        syncCsvToEditor();
        csvScrollbars();
        InvalidateRect(g.sideCsv, nullptr, FALSE);
        return;
    }
    if (!vis) return;
    if (kind == SIDE_MD) {
        g.mdSyncedTop = NPOS;
        InvalidateRect(g.sidePreview, nullptr, FALSE);
        syncPreviewToEditor();
    } else if (g.dataDoc != g.d || g.dataVersion != g.d->doc.version()) {
        rebuildDataView();
    }
}

void toggleSidePane() {
    if (sideKind() == SIDE_NONE) {
        MessageBeep(MB_OK);
        return;
    }
    g.sideOn = !(g.sideOn && !g.diffOn);
    if (g.sideOn && g.diffOn) toggleDiff();  // one or the other beside the editor
    layoutFrame();
    updateSidePane();
    saveSettings();
}

// WM_NOTIFY from the tree.
LRESULT onTreeNotify(NMHDR* nm) {
    switch (nm->code) {
    case TVN_ITEMEXPANDINGW: {
        NMTREEVIEWW* tv = (NMTREEVIEWW*)nm;
        if (tv->action == TVE_EXPAND) fillKids(tv->itemNew.hItem, (int)tv->itemNew.lParam);
        return FALSE;
    }
    case TVN_SELCHANGEDW: {
        NMTREEVIEWW* tv = (NMTREEVIEWW*)nm;
        if (!g.treeUpdating && tv->action != TVC_UNKNOWN) showNodeInEditor((int)tv->itemNew.lParam);
        return 0;
    }
    case TVN_KEYDOWN: {
        NMTVKEYDOWN* k = (NMTVKEYDOWN*)nm;
        if (k->wVKey == VK_F2) {
            if (HTREEITEM s = TreeView_GetSelection(g.sideTree)) TreeView_EditLabel(g.sideTree, s);
            return TRUE;
        }
        if (k->wVKey == VK_RETURN) {
            showNodeInEditor(treeNodeOf(TreeView_GetSelection(g.sideTree)));
            SetFocus(g.view);
            return TRUE;
        }
        return 0;
    }
    case NM_DBLCLK: {
        // Leaves: double click edits the value. Branches open and close as usual.
        HTREEITEM s = TreeView_GetSelection(g.sideTree);
        int id = treeNodeOf(s);
        if (id >= 0 && (size_t)id < g.data.nodes.size() && g.data.nodes[(size_t)id].kids.empty() &&
            nodeEditable(g.data.nodes[(size_t)id])) {
            TreeView_EditLabel(g.sideTree, s);
            return TRUE;
        }
        return 0;
    }
    case TVN_BEGINLABELEDITW: {
        NMTVDISPINFOW* di = (NMTVDISPINFOW*)nm;
        int id = (int)di->item.lParam;
        if (g.dataVersion != g.d->doc.version()) {  // the tree is behind the text: catch up first
            rebuildDataView();
            return TRUE;
        }
        if (id < 0 || (size_t)id >= g.data.nodes.size() || !nodeEditable(g.data.nodes[(size_t)id])) return TRUE;
        if (HWND e = TreeView_GetEditControl(g.sideTree))
            SetWindowTextW(e, fromDocBytes(g.data.nodes[(size_t)id].value).c_str());
        return FALSE;
    }
    case TVN_ENDLABELEDITW: {
        NMTVDISPINFOW* di = (NMTVDISPINFOW*)nm;
        if (di->item.pszText) applyNodeEdit((int)di->item.lParam, di->item.pszText);
        return FALSE;  // the tree is rebuilt from the new text, labels included
    }
    }
    return 0;
}

// ====================================================================== theme

bool wantDark() { return g.themeMode == 2 || (g.themeMode == 0 && systemUsesDarkMode()); }

void dxColors();  // (below, with the DirectX drawing)

void applyTheme() {
    const bool dark = wantDark();
    g.pal = makePalette(dark);
    themeSetAppDark(dark);
    if (!g.frame) return;
    themeWindow(g.frame, dark);
    themeSidePane();
    themeBars();
    scTheme();
    if (g.term) termSetStyle(g.font, g.uiFont, g.cw, g.ch, 0, g.pal);
    fvTheme();
    dockTheme();
    uiTheme(g.pal, g.uiFont, g.dpi);
    if (g.sidePreview) InvalidateRect(g.sidePreview, nullptr, FALSE);
    RedrawWindow(g.frame, nullptr, nullptr, RDW_INVALIDATE | RDW_FRAME | RDW_ALLCHILDREN);
    dxColors();
}

// Shared by our dialogs: dark controls on WM_INITDIALOG, colours on WM_CTLCOLOR*.
INT_PTR dialogTheme(HWND dlg, UINT msg, WPARAM wp, LPARAM lp) {
    if (msg == WM_INITDIALOG) themeDialog(dlg, g.pal);
    if (msg >= WM_CTLCOLORMSGBOX && msg <= WM_CTLCOLORSTATIC) return themeCtlColor(msg, wp, g.pal);
    return 0;
}

// ---- message boxes
//
// Windows' own message box stays light in the dark theme, so this is ours: a
// small dialog drawn like the others. It takes the same arguments and gives
// the same answers as MessageBoxW; the buttons it knows are OK, OK / Cancel,
// Yes / No and Yes / No / Cancel.

struct MsgBoxData {
    const wchar_t* text;
    const wchar_t* title;
    UINT flags;
};

// Whether a message box of this type has the button `id`.
bool msgBoxHas(UINT type, int id) {
    switch (type) {
    case MB_OKCANCEL: return id == IDOK || id == IDCANCEL;
    case MB_YESNO: return id == IDYES || id == IDNO;
    case MB_YESNOCANCEL: return id == IDYES || id == IDNO || id == IDCANCEL;
    default: return id == IDOK;
    }
}

INT_PTR CALLBACK msgBoxProc(HWND dlg, UINT msg, WPARAM wp, LPARAM lp) {
    if (msg != WM_INITDIALOG) {  // on WM_INITDIALOG the buttons are set up first, then the dialog is themed
        if (INT_PTR br = dialogTheme(dlg, msg, wp, lp)) return br;
    }
    switch (msg) {
    case WM_INITDIALOG: {
        const MsgBoxData* d = (const MsgBoxData*)lp;
        const wchar_t* text = d->text ? d->text : L"";
        const UINT type = d->flags & MB_TYPEMASK;
        SetWindowLongPtrW(dlg, DWLP_USER, (LONG_PTR)type);
        SetWindowTextW(dlg, d->title ? d->title : kAppName);
        SetDlgItemTextW(dlg, IDC_MESSAGE_TEXT, text);

        // Which buttons, left to right, and which one Enter presses.
        const int order[4] = {IDOK, IDYES, IDNO, IDCANCEL};
        int ids[4] = {IDOK, 0, 0, 0}, n = 0;
        for (int id : order)
            if (msgBoxHas(type, id)) ids[n++] = id;
        int def = 0;
        if ((d->flags & MB_DEFMASK) == MB_DEFBUTTON2 && n > 1) def = 1;
        if ((d->flags & MB_DEFMASK) == MB_DEFBUTTON3 && n > 2) def = 2;
        for (int id : order) {
            HWND b = GetDlgItem(dlg, id);
            const bool used = msgBoxHas(type, id);
            ShowWindow(b, used ? SW_SHOW : SW_HIDE);
            // Cancel stays enabled even when hidden: Esc and the close box arrive as Cancel.
            EnableWindow(b, used || id == IDCANCEL);
            SendMessageW(b, BM_SETSTYLE, id == ids[def] ? BS_DEFPUSHBUTTON : BS_PUSHBUTTON, FALSE);
        }
        SendMessageW(dlg, DM_SETDEFID, (WPARAM)ids[def], 0);

        const UINT ic = d->flags & MB_ICONMASK;
        HICON icon = LoadIconW(nullptr, ic == MB_ICONERROR ? IDI_ERROR : ic == MB_ICONWARNING ? IDI_WARNING
                                        : ic == MB_ICONQUESTION ? IDI_QUESTION : IDI_INFORMATION);
        SendDlgItemMessageW(dlg, IDC_MESSAGE_ICON, STM_SETICON, (WPARAM)icon, 0);

        // Size the text, then the window around it, centred on its owner.
        HWND owner = GetWindow(dlg, GW_OWNER);
        MONITORINFO mi = {sizeof(mi)};
        GetMonitorInfoW(MonitorFromWindow(owner ? owner : dlg, MONITOR_DEFAULTTONEAREST), &mi);
        const RECT work = mi.rcWork;
        const int workW = (int)(work.right - work.left), workH = (int)(work.bottom - work.top);
        RECT u = {8, 14, 36, 8};  // dialog units: side margin, button height, where the text starts, top margin
        MapDialogRect(dlg, &u);
        RECT bu = {50, 0, 6, 0};  // dialog units: button width, gap between buttons
        MapDialogRect(dlg, &bu);
        const int mx = (int)u.left, btnH = (int)u.top, textX = (int)u.right, my = (int)u.bottom;
        const int btnW = (int)bu.left, gap = (int)bu.right;
        HWND label = GetDlgItem(dlg, IDC_MESSAGE_TEXT);
        HDC dc = GetDC(dlg);
        HGDIOBJ of = SelectObject(dc, (HFONT)SendMessageW(label, WM_GETFONT, 0, 0));
        RECT tr = {0, 0, std::min(btnW * 9, workW * 2 / 3), 0};
        DrawTextW(dc, text, -1, &tr, DT_CALCRECT | DT_WORDBREAK | DT_NOPREFIX | DT_EXPANDTABS);
        SelectObject(dc, of);
        ReleaseDC(dlg, dc);
        const int btnsW = n * btnW + (n - 1) * gap;
        const int textW = std::max((int)tr.right + 2, btnsW - (textX - mx));
        const int textH = std::min((int)tr.bottom, workH * 2 / 3);
        const int bodyH = std::max(textH, GetSystemMetrics(SM_CYICON));
        const int cw = textX + textW + mx, chh = my + bodyH + my + btnH + my;
        MoveWindow(label, textX, my + (bodyH - textH) / 2, textW, textH, FALSE);
        int x = cw - mx - btnsW;
        for (int k = 0; k < n; k++) {
            MoveWindow(GetDlgItem(dlg, ids[k]), x, my + bodyH + my, btnW, btnH, FALSE);
            x += btnW + gap;
        }
        RECT wr = {0, 0, cw, chh};
        AdjustWindowRectExForDpi(&wr, (DWORD)GetWindowLongW(dlg, GWL_STYLE), FALSE, (DWORD)GetWindowLongW(dlg, GWL_EXSTYLE),
                                 GetDpiForWindow(dlg));
        const int W = (int)(wr.right - wr.left), H = (int)(wr.bottom - wr.top);
        RECT orc = work;
        if (owner && !IsIconic(owner)) GetWindowRect(owner, &orc);
        int X = (int)orc.left + ((int)(orc.right - orc.left) - W) / 2, Y = (int)orc.top + ((int)(orc.bottom - orc.top) - H) / 2;
        X = std::max((int)work.left, std::min(X, (int)work.right - W));
        Y = std::max((int)work.top, std::min(Y, (int)work.bottom - H));
        SetWindowPos(dlg, nullptr, X, Y, W, H, SWP_NOZORDER | SWP_NOACTIVATE);

        themeDialog(dlg, g.pal);
        MessageBeep(ic);
        SetFocus(GetDlgItem(dlg, ids[def]));
        return FALSE;
    }
    case WM_COMMAND: {
        int id = LOWORD(wp);
        if (id != IDOK && id != IDYES && id != IDNO && id != IDCANCEL) break;
        const UINT type = (UINT)GetWindowLongPtrW(dlg, DWLP_USER);
        // Enter presses the button that has the focus, not always the default one.
        if (GetKeyState(VK_RETURN) < 0) {
            HWND f = GetFocus();
            const int fid = f && GetParent(f) == dlg ? GetDlgCtrlID(f) : 0;
            if (fid && msgBoxHas(type, fid)) id = fid;
        }
        if (!msgBoxHas(type, id)) {
            // Esc or the close box where there is no Cancel: OK for a plain notice, nothing for Yes / No.
            if (id == IDCANCEL && type == MB_OK) id = IDOK;
            else return TRUE;
        }
        EndDialog(dlg, id);
        return TRUE;
    }
    }
    return FALSE;
}

int msgBox(HWND owner, const wchar_t* text, const wchar_t* title, UINT flags) {
    MsgBoxData d = {text, title, flags};
    const INT_PTR r = DialogBoxParamW(g.inst, MAKEINTRESOURCEW(IDD_MESSAGE), owner, msgBoxProc, (LPARAM)&d);
    if (r <= 0) return ::MessageBoxW(owner, text, title, flags);  // the dialog could not be shown
    return (int)r;
}

// ====================================================================== session
//
// Like Notepad: closing the window never asks about unsaved work. Every tab
// (files, edits not yet saved, Untitled text) is written to
// %APPDATA%\JustNotepad\session and comes back on the next start. The same
// is written every few seconds while you work, so a crash loses little.

std::wstring sessionDir(bool create) {
    std::wstring sp = settingsPath(create);
    if (sp.empty()) return L"";
    std::wstring d = dirOf(sp) + L"\\session";
    if (create) CreateDirectoryW(d.c_str(), nullptr);
    return d;
}

bool needsBackup(const DocState* t) { return t->doc.modified() || (t->path.empty() && t->doc.size() > 0); }

bool writeBackup(DocState* t, const std::wstring& file) {
    std::wstring tmp = file + L".tmp";
    HANDLE h = CreateFileW(tmp.c_str(), GENERIC_WRITE, 0, nullptr, CREATE_ALWAYS, FILE_ATTRIBUTE_NORMAL, nullptr);
    if (h == INVALID_HANDLE_VALUE) return false;
    bool ok = true;
    t->doc.forEachPiece([&](const u8* p, u64 n) {
        while (n && ok) {
            DWORD chunk = (DWORD)std::min<u64>(n, 1u << 30), put = 0;
            ok = WriteFile(h, p, chunk, &put, nullptr) && put == chunk;
            p += chunk;
            n -= chunk;
        }
        return ok;
    });
    CloseHandle(h);
    if (!ok || !MoveFileExW(tmp.c_str(), file.c_str(), MOVEFILE_REPLACE_EXISTING)) {
        DeleteFileW(tmp.c_str());
        return false;
    }
    return true;
}

void putU64(const wchar_t* sec, const wchar_t* key, u64 v, const wchar_t* file) {
    wchar_t b[32];
    swprintf(b, 32, L"%llu", (unsigned long long)v);
    WritePrivateProfileStringW(sec, key, b, file);
}

u64 getU64(const wchar_t* sec, const wchar_t* key, const wchar_t* file) {
    wchar_t b[32];
    GetPrivateProfileStringW(sec, key, L"0", b, 32, file);
    return wcstoull(b, nullptr, 10);
}

void saveSession() {
    std::wstring dir = sessionDir(true);
    if (dir.empty()) return;
    const std::wstring ini = dir + L"\\session.ini";
    std::wstring tmpIni = ini + L".tmp";
    DeleteFileW(tmpIni.c_str());
    const wchar_t* f = tmpIni.c_str();
    std::vector<std::wstring> keep;
    int n = 0, active = 0;
    for (DocState* t : dockTabOrder()) {  // in the order they are on screen: group by group, tab by tab
        if (t->path.empty() && !needsBackup(t)) continue;  // empty Untitled: nothing to keep
        wchar_t sec[16];
        swprintf(sec, 16, L"tab%d", n);
        WritePrivateProfileStringW(sec, L"path", t->path.c_str(), f);
        if (needsBackup(t)) {
            if (t->backupName.empty()) {
                wchar_t b[64];
                swprintf(b, 64, L"%lu-%llu-%u.txt", GetCurrentProcessId(), (unsigned long long)GetTickCount64(), ++g_gen);
                t->backupName = b;
            }
            // Rewrite only when the text changed since the last backup.
            std::wstring file = dir + L"\\" + t->backupName;
            if (t->backupVersion != t->doc.version() || GetFileAttributesW(file.c_str()) == INVALID_FILE_ATTRIBUTES) {
                if (writeBackup(t, file)) t->backupVersion = t->doc.version();
            }
            WritePrivateProfileStringW(sec, L"backup", t->backupName.c_str(), f);
            keep.push_back(t->backupName);
        }
        putU64(sec, L"caret", t == g.d ? g.d->caret : t->caret, f);
        putU64(sec, L"anchor", t->anchor, f);
        putU64(sec, L"top", t->top, f);
        putInt(sec, L"enc", (int)t->enc, f);
        putInt(sec, L"crlf", t->crlf ? 1 : 0, f);
        // Where it is in the layout: the number of its group among the groups
        // that hold files, and whether it is the tab in front there.
        putInt(sec, L"group", docGroupOrdinal(t), f);
        putInt(sec, L"front", docIsFront(t) ? 1 : 0, f);
        if (t == g.d) active = n;
        n++;
    }
    putInt(L"session", L"count", n, f);
    putInt(L"session", L"active", active, f);
    MoveFileExW(tmpIni.c_str(), ini.c_str(), MOVEFILE_REPLACE_EXISTING);
    // Backups that no tab needs any more.
    WIN32_FIND_DATAW fd;
    HANDLE fh = FindFirstFileW((dir + L"\\*.txt").c_str(), &fd);
    if (fh != INVALID_HANDLE_VALUE) {
        do {
            if (std::find(keep.begin(), keep.end(), std::wstring(fd.cFileName)) == keep.end())
                DeleteFileW((dir + L"\\" + fd.cFileName).c_str());
        } while (FindNextFileW(fh, &fd));
        FindClose(fh);
    }
}

// A cheap fingerprint of everything saveSession writes, to skip idle saves.
u64 sessionStamp() {
    u64 k = 1469598103934665603ull;
    auto mix = [&](u64 v) { k = (k ^ v) * 1099511628211ull; };
    mix(g.tabs.size());
    for (auto& t : g.tabs) {
        mix(t->doc.version());
        mix(t->doc.modified());
        mix(t->caret);
        mix(t->top);
        mix(std::hash<std::wstring>()(t->path));
    }
    mix((u64)(uintptr_t)g.d);
    return k;
}
u64 g_lastSessionStamp = 0;

void autosaveSession() {
    u64 st = sessionStamp();
    if (st == g_lastSessionStamp) return;
    g_lastSessionStamp = st;
    saveSession();
}

bool readFileBytes(const std::wstring& file, std::string& out) {
    HANDLE h = CreateFileW(file.c_str(), GENERIC_READ, FILE_SHARE_READ, nullptr, OPEN_EXISTING, 0, nullptr);
    if (h == INVALID_HANDLE_VALUE) return false;
    LARGE_INTEGER sz;
    bool ok = GetFileSizeEx(h, &sz) && sz.QuadPart < (1ll << 40);
    if (ok) {
        out.resize((size_t)sz.QuadPart);
        u64 done = 0;
        while (ok && done < out.size()) {
            DWORD chunk = (DWORD)std::min<u64>(out.size() - done, 1u << 30), got = 0;
            ok = ReadFile(h, &out[done], chunk, &got, nullptr) && got > 0;
            done += got;
        }
    }
    CloseHandle(h);
    return ok;
}

// Reopens the tabs of the last session. Returns true if any came back.
bool restoreSession() {
    std::wstring dir = sessionDir(false);
    if (dir.empty()) return false;
    const std::wstring ini = dir + L"\\session.ini";
    const wchar_t* f = ini.c_str();
    int n = (int)GetPrivateProfileIntW(L"session", L"count", 0, f);
    int active = (int)GetPrivateProfileIntW(L"session", L"active", 0, f);
    int activeTab = -1, restored = 0;
    std::vector<DocState*> fronts;  // the tab in front of each group
    for (int i = 0; i < n; i++) {
        wchar_t sec[16], path[32768], bak[128];
        swprintf(sec, 16, L"tab%d", i);
        dockOpenIn((int)GetPrivateProfileIntW(sec, L"group", -1, f));  // it opens in the group it was in
        GetPrivateProfileStringW(sec, L"path", L"", path, 32768, f);
        GetPrivateProfileStringW(sec, L"backup", L"", bak, 128, f);
        const bool exists = path[0] && GetFileAttributesW(path) != INVALID_FILE_ATTRIBUTES;
        std::string text;
        const bool haveBak = bak[0] && readFileBytes(dir + L"\\" + bak, text);
        if (!exists && !haveBak) continue;  // a file that is gone, with nothing unsaved
        if (exists) {
            if (!openInTab(path)) continue;
        } else {
            if (!isPristine(g.d)) addTab();
            g.d->path = path;  // Untitled, or a file deleted since: Save recreates it
            g.d->enc = (FileEnc)std::clamp((int)GetPrivateProfileIntW(sec, L"enc", 0, f), 0, (int)FE_ANSI);
            g.d->crlf = GetPrivateProfileIntW(sec, L"crlf", 1, f) != 0;
        }
        if (haveBak) {
            // Put the unsaved text back as one edit, so it shows as modified
            // and Undo returns to what is on disk.
            g.d->doc.breakCoalesce();
            g.d->doc.beginGroup();
            if (g.d->doc.size()) g.d->doc.erase(0, g.d->doc.size());
            if (!text.empty()) g.d->doc.insert(0, (const u8*)text.data(), text.size());
            g.d->doc.endGroup();
            g.d->doc.breakCoalesce();
            g.d->backupName = bak;
            detectLang();  // Untitled tabs may have a "#!" line
            g.d->backupVersion = g.d->doc.version();
        }
        const u64 size = g.d->doc.size();
        g.d->caret = std::min(getU64(sec, L"caret", f), size);
        g.d->anchor = std::min(getU64(sec, L"anchor", f), size);
        g.d->top = std::min(getU64(sec, L"top", f), size);
        docPlace(g.d);  // (an empty tab that was used for it may sit in another group)
        if (GetPrivateProfileIntW(sec, L"front", 0, f)) fronts.push_back(g.d);
        if (i == active) activeTab = tabIndex(g.d);
        restored++;
    }
    dockOpenIn(-1);
    for (DocState* d : fronts)
        if (tabIndex(d) >= 0) docToFront(d);
    if (activeTab >= 0) activateTab(activeTab);
    if (restored) {
        recomputeDiff();
        refresh(false);
        invalidateTabs();
    }
    return restored > 0;
}

// ====================================================================== menu and commands

HMENU buildMenu() {
    HMENU bar = CreateMenu();
    HMENU file = CreatePopupMenu();
    AppendMenuW(file, MF_STRING, IDM_NEW, L"&New\tCtrl+N");
    AppendMenuW(file, MF_STRING, IDM_OPEN, L"&Open...\tCtrl+O");
    AppendMenuW(file, MF_STRING, IDM_SAVE, L"&Save\tCtrl+S");
    AppendMenuW(file, MF_STRING, IDM_SAVEAS, L"Save &As...\tCtrl+Shift+S");
    g.recentMenu = CreatePopupMenu();
    AppendMenuW(g.recentMenu, MF_STRING | MF_GRAYED, IDM_RECENT0, L"No recent files");
    AppendMenuW(file, MF_POPUP, (UINT_PTR)g.recentMenu, L"Open &Recent");
    AppendMenuW(file, MF_SEPARATOR, 0, nullptr);
    g.encMenu = CreatePopupMenu();
    g.eolMenu = CreatePopupMenu();
    addEncodingItems(g.encMenu, g.eolMenu);
    AppendMenuW(file, MF_POPUP, (UINT_PTR)g.encMenu, L"&Encoding");
    AppendMenuW(file, MF_POPUP, (UINT_PTR)g.eolMenu, L"&Line Endings");
    AppendMenuW(file, MF_SEPARATOR, 0, nullptr);
    AppendMenuW(file, MF_STRING, IDM_PRINT, L"&Print...\tCtrl+P");
    AppendMenuW(file, MF_SEPARATOR, 0, nullptr);
    HMENU tabsMenu = CreatePopupMenu();
    AppendMenuW(tabsMenu, MF_STRING, IDM_NEWTAB, L"&New Tab\tCtrl+T");
    AppendMenuW(tabsMenu, MF_STRING, IDM_CLOSETAB, L"&Close Tab\tCtrl+W");
    AppendMenuW(tabsMenu, MF_STRING, IDM_CLOSEOTHERS, L"Close &Other Tabs");
    AppendMenuW(tabsMenu, MF_STRING, IDM_REOPENTAB, L"&Reopen Closed Tab\tCtrl+Shift+T");
    AppendMenuW(tabsMenu, MF_SEPARATOR, 0, nullptr);
    AppendMenuW(tabsMenu, MF_STRING, IDM_NEXTTAB, L"Ne&xt Tab\tCtrl+Tab");
    AppendMenuW(tabsMenu, MF_STRING, IDM_PREVTAB, L"&Previous Tab\tCtrl+Shift+Tab");
    AppendMenuW(tabsMenu, MF_STRING, IDM_MOVETABLEFT, L"Move Tab &Left\tCtrl+Shift+PgUp");
    AppendMenuW(tabsMenu, MF_STRING, IDM_MOVETABRIGHT, L"Move Tab Ri&ght\tCtrl+Shift+PgDn");
    AppendMenuW(file, MF_POPUP, (UINT_PTR)tabsMenu, L"&Tabs");
    AppendMenuW(file, MF_SEPARATOR, 0, nullptr);
    AppendMenuW(file, MF_STRING, IDM_EXIT, L"E&xit");
    HMENU edit = CreatePopupMenu();
    AppendMenuW(edit, MF_STRING, IDM_UNDO, L"&Undo\tCtrl+Z");
    AppendMenuW(edit, MF_STRING, IDM_REDO, L"&Redo\tCtrl+Y");
    AppendMenuW(edit, MF_SEPARATOR, 0, nullptr);
    AppendMenuW(edit, MF_STRING, IDM_CUT, L"Cu&t\tCtrl+X");
    AppendMenuW(edit, MF_STRING, IDM_COPY, L"&Copy\tCtrl+C");
    AppendMenuW(edit, MF_STRING, IDM_PASTE, L"&Paste\tCtrl+V");
    AppendMenuW(edit, MF_STRING, IDM_DELETE, L"De&lete\tDel");
    AppendMenuW(edit, MF_SEPARATOR, 0, nullptr);
    AppendMenuW(edit, MF_STRING, IDM_FIND, L"&Find...\tCtrl+F");
    AppendMenuW(edit, MF_STRING, IDM_FINDNEXT, L"Find &Next\tF3");
    AppendMenuW(edit, MF_STRING, IDM_FINDPREV, L"Find Pre&vious\tShift+F3");
    AppendMenuW(edit, MF_STRING, IDM_REPLACE, L"R&eplace...\tCtrl+H");
    AppendMenuW(edit, MF_STRING, IDM_GOTO, L"&Go To Line...\tCtrl+G");
    AppendMenuW(edit, MF_SEPARATOR, 0, nullptr);
    AppendMenuW(edit, MF_STRING, IDM_SELECTALL, L"Select &All\tCtrl+A");
    AppendMenuW(edit, MF_STRING, IDM_SELECTWORD, L"Select &Word");
    AppendMenuW(edit, MF_STRING, IDM_TOGGLECOMMENT, L"Toggle C&omment\tCtrl+/");
    AppendMenuW(edit, MF_SEPARATOR, 0, nullptr);
    HMENU line = CreatePopupMenu();
    AppendMenuW(line, MF_STRING, IDM_LINE_CUT, L"Cu&t Line\tCtrl+L");
    AppendMenuW(line, MF_STRING, IDM_LINE_DELETE, L"&Delete Line\tCtrl+Shift+L");
    AppendMenuW(line, MF_STRING, IDM_LINE_DUP, L"D&uplicate\tCtrl+D");
    AppendMenuW(line, MF_SEPARATOR, 0, nullptr);
    AppendMenuW(line, MF_STRING, IDM_LINE_UP, L"Move U&p\tAlt+Up");
    AppendMenuW(line, MF_STRING, IDM_LINE_DOWN, L"Move Dow&n\tAlt+Down");
    AppendMenuW(line, MF_SEPARATOR, 0, nullptr);
    AppendMenuW(line, MF_STRING, IDM_LINE_ABOVE, L"Insert Line &Above\tCtrl+Enter");
    AppendMenuW(line, MF_STRING, IDM_LINE_BELOW, L"Insert Line &Below\tCtrl+Shift+Enter");
    AppendMenuW(line, MF_SEPARATOR, 0, nullptr);
    AppendMenuW(line, MF_STRING, IDM_OUTDENT, L"&Outdent\tShift+Tab");
    AppendMenuW(line, MF_SEPARATOR, 0, nullptr);
    AppendMenuW(line, MF_STRING, IDM_SORT_ASC, L"&Sort Lines");
    AppendMenuW(line, MF_STRING, IDM_SORT_DESC, L"Sort Lines Des&cending");
    AppendMenuW(line, MF_STRING, IDM_DEDUPE, L"Remove Duplicate &Lines");
    AppendMenuW(line, MF_STRING, IDM_TRIM, L"T&rim Trailing Whitespace");
    AppendMenuW(edit, MF_POPUP, (UINT_PTR)line, L"L&ine");
    HMENU carets = CreatePopupMenu();
    AppendMenuW(carets, MF_STRING, IDM_ADDNEXT, L"Add Caret at &Next Match\tShift+Alt+.");
    AppendMenuW(carets, MF_STRING, IDM_ADDALL, L"Add Carets at &All Matches\tShift+Alt+;");
    AppendMenuW(carets, MF_SEPARATOR, 0, nullptr);
    AppendMenuW(carets, MF_STRING, IDM_BOX_UP, L"Column Select &Up\tShift+Alt+Up");
    AppendMenuW(carets, MF_STRING, IDM_BOX_DOWN, L"Column Select &Down\tShift+Alt+Down");
    AppendMenuW(carets, MF_STRING, IDM_BOX_LEFT, L"Column Select &Left\tShift+Alt+Left");
    AppendMenuW(carets, MF_STRING, IDM_BOX_RIGHT, L"Column Select &Right\tShift+Alt+Right");
    AppendMenuW(edit, MF_POPUP, (UINT_PTR)carets, L"&Multiple Carets");
    HMENU adv = CreatePopupMenu();
    AppendMenuW(adv, MF_STRING, IDM_UPPER, L"Make &Uppercase\tCtrl+Shift+U");
    AppendMenuW(adv, MF_STRING, IDM_LOWER, L"Make &Lowercase\tCtrl+U");
    AppendMenuW(adv, MF_SEPARATOR, 0, nullptr);
    AppendMenuW(adv, MF_STRING, IDM_SWITCHHEADER, L"Switch &Header / Source\tAlt+O");
    AppendMenuW(adv, MF_STRING, IDM_BRACKET, L"Go To Matching &Bracket\tCtrl+]");
    AppendMenuW(adv, MF_STRING, IDM_BRACKET_SEL, L"&Select to Matching Bracket\tCtrl+Shift+]");
    AppendMenuW(adv, MF_SEPARATOR, 0, nullptr);
    AppendMenuW(adv, MF_STRING, IDM_FINDWORD, L"Find &Next Occurrence\tCtrl+F3");
    AppendMenuW(adv, MF_STRING, IDM_FINDWORD_PREV, L"Find &Previous Occurrence\tCtrl+Shift+F3");
    AppendMenuW(edit, MF_POPUP, (UINT_PTR)adv, L"A&dvanced");
    HMENU view = CreatePopupMenu();
    AppendMenuW(view, MF_STRING, IDM_WRAP, L"&Word Wrap\tAlt+Z");
    AppendMenuW(view, MF_STRING, IDM_LINENUMBERS, L"&Line Numbers");
    AppendMenuW(view, MF_STRING, IDM_HIGHLIGHT, L"Syntax &Highlighting");
    AppendMenuW(view, MF_STRING, IDM_SHOWWS, L"Show White&space");
    AppendMenuW(view, MF_STRING, IDM_MINIMAP, L"&Minimap");
    AppendMenuW(view, MF_STRING, IDM_SIDEVIEW, L"Data &View / Preview\tCtrl+Shift+V");
    AppendMenuW(view, MF_STRING, IDM_HEXVIEW, L"Show as He&x");
    AppendMenuW(view, MF_STRING, IDM_TERMINAL_SHOW, L"&Terminal\tF5");
    AppendMenuW(view, MF_STRING, IDM_SCRIPTS, L"&Command Palette");
    AppendMenuW(view, MF_STRING, IDM_PALETTE, L"&Search\tCtrl+Shift+F");
    AppendMenuW(view, MF_STRING, IDM_FOLDERVIEW, L"Fol&der View\tF6");
    AppendMenuW(view, MF_SEPARATOR, 0, nullptr);
    AppendMenuW(view, MF_STRING, IDM_FONT, L"&Font...");
    AppendMenuW(view, MF_STRING, IDM_ZOOMIN, L"Zoom &In\tCtrl+Plus");
    AppendMenuW(view, MF_STRING, IDM_ZOOMOUT, L"Zoom &Out\tCtrl+Minus");
    AppendMenuW(view, MF_STRING, IDM_ZOOMRESET, L"&Reset Zoom\tCtrl+0");
    AppendMenuW(view, MF_SEPARATOR, 0, nullptr);
    HMENU theme = CreatePopupMenu();
    AppendMenuW(theme, MF_STRING, IDM_THEME_SYSTEM, L"Use &System Setting");
    AppendMenuW(theme, MF_STRING, IDM_THEME_LIGHT, L"&Light");
    AppendMenuW(theme, MF_STRING, IDM_THEME_DARK, L"&Dark");
    AppendMenuW(view, MF_POPUP, (UINT_PTR)theme, L"The&me");
    g.layoutMenu = CreatePopupMenu();
    AppendMenuW(g.layoutMenu, MF_STRING, IDM_LAYOUTS, L"&Manage Layouts...");  // filled when it opens
    AppendMenuW(view, MF_POPUP, (UINT_PTR)g.layoutMenu, L"La&yout");
    HMENU sc = CreatePopupMenu();
    // This file: compare, look back, go back. Then everything checked out, in one window.
    AppendMenuW(sc, MF_STRING, IDM_DIFF, L"&Diff\tF8");
    AppendMenuW(sc, MF_STRING, IDM_VCS_HISTORY, L"File &History...\tCtrl+Shift+H");
    g.revMenu = CreatePopupMenu();
    AppendMenuW(g.revMenu, MF_STRING | MF_GRAYED, IDM_REV0 + kRevMenuMax, L"No revisions");  // filled when it opens
    AppendMenuW(sc, MF_POPUP, (UINT_PTR)g.revMenu, L"&Get Revision");
    AppendMenuW(sc, MF_STRING, IDM_VCS_REVERTFILE, L"&Revert Changes...");
    AppendMenuW(sc, MF_SEPARATOR, 0, nullptr);
    AppendMenuW(sc, MF_STRING, IDM_VCS_FILES, L"Change&lists...\tCtrl+Shift+O");
    AppendMenuW(sc, MF_STRING, IDM_VCS_WORKSPACE, L"&Workspace Files...\tCtrl+Shift+W");
    AppendMenuW(sc, MF_SEPARATOR, 0, nullptr);
    AppendMenuW(sc, MF_STRING, IDM_VCS_REFRESH, L"Re&fresh Status");
    AppendMenuW(sc, MF_STRING, IDM_VCS_CONNECT, L"&Connect...");
    HMENU help = CreatePopupMenu();
    AppendMenuW(help, MF_STRING, IDM_CHECKUPDATES, L"Check for &Updates...");
    AppendMenuW(help, MF_SEPARATOR, 0, nullptr);
    AppendMenuW(help, MF_STRING, IDM_ABOUT, L"&About JustNotepad");
    AppendMenuW(bar, MF_POPUP, (UINT_PTR)file, L"&File");
    AppendMenuW(bar, MF_POPUP, (UINT_PTR)edit, L"&Edit");
    AppendMenuW(bar, MF_POPUP, (UINT_PTR)view, L"&View");
    AppendMenuW(bar, MF_POPUP, (UINT_PTR)sc, L"&Source Control");
    AppendMenuW(bar, MF_POPUP, (UINT_PTR)help, L"&Help");
    return bar;
}

HACCEL buildAccelerators() {
    static ACCEL a[] = {
        {FVIRTKEY | FCONTROL, 'N', IDM_NEW},
        {FVIRTKEY | FCONTROL, 'O', IDM_OPEN},
        {FVIRTKEY | FCONTROL, VK_F4, IDM_CLOSETAB},
        {FVIRTKEY | FCONTROL, VK_TAB, IDM_NEXTTAB},
        {FVIRTKEY | FCONTROL | FSHIFT, VK_TAB, IDM_PREVTAB},
        {FVIRTKEY | FCONTROL | FSHIFT, 'O', IDM_VCS_FILES},
        {FVIRTKEY | FCONTROL | FSHIFT, 'W', IDM_VCS_WORKSPACE},
        {FVIRTKEY | FCONTROL | FSHIFT, 'V', IDM_SIDEVIEW},
        {FVIRTKEY | FCONTROL | FSHIFT, 'H', IDM_VCS_HISTORY},
        {FVIRTKEY | FCONTROL, 'S', IDM_SAVE},
        {FVIRTKEY | FCONTROL | FSHIFT, 'S', IDM_SAVEAS},
        {FVIRTKEY | FCONTROL, 'Z', IDM_UNDO},
        {FVIRTKEY | FALT, VK_BACK, IDM_UNDO},
        {FVIRTKEY | FALT | FSHIFT, VK_BACK, IDM_REDO},
        {FVIRTKEY | FCONTROL, 'Y', IDM_REDO},
        {FVIRTKEY | FCONTROL | FSHIFT, 'Z', IDM_REDO},
        {FVIRTKEY | FCONTROL, 'X', IDM_CUT},
        {FVIRTKEY | FCONTROL, 'C', IDM_COPY},
        {FVIRTKEY | FCONTROL, 'V', IDM_PASTE},
        {FVIRTKEY | FCONTROL, 'A', IDM_SELECTALL},
        {FVIRTKEY | FCONTROL, 'L', IDM_LINE_CUT},
        {FVIRTKEY | FCONTROL | FSHIFT, 'L', IDM_LINE_DELETE},
        {FVIRTKEY | FCONTROL | FSHIFT, 'K', IDM_LINE_DELETE},  // (VS Code's key for it)
        {FVIRTKEY | FCONTROL, VK_OEM_2, IDM_TOGGLECOMMENT},    // Ctrl+/
        {FVIRTKEY | FCONTROL, VK_DIVIDE, IDM_TOGGLECOMMENT},
        {FVIRTKEY | FCONTROL, 'D', IDM_LINE_DUP},
        {FVIRTKEY | FALT, VK_UP, IDM_LINE_UP},
        {FVIRTKEY | FALT, VK_DOWN, IDM_LINE_DOWN},
        {FVIRTKEY | FCONTROL, VK_RETURN, IDM_LINE_ABOVE},
        {FVIRTKEY | FCONTROL | FSHIFT, VK_RETURN, IDM_LINE_BELOW},
        {FVIRTKEY | FCONTROL | FSHIFT, 'U', IDM_UPPER},
        {FVIRTKEY | FCONTROL, 'U', IDM_LOWER},
        {FVIRTKEY | FCONTROL, 'W', IDM_CLOSETAB},
        {FVIRTKEY | FCONTROL, 'T', IDM_NEWTAB},
        {FVIRTKEY | FCONTROL | FSHIFT, 'T', IDM_REOPENTAB},
        {FVIRTKEY | FCONTROL, VK_PRIOR, IDM_PREVTAB},
        {FVIRTKEY | FCONTROL, VK_NEXT, IDM_NEXTTAB},
        {FVIRTKEY | FCONTROL | FSHIFT, VK_PRIOR, IDM_MOVETABLEFT},
        {FVIRTKEY | FCONTROL | FSHIFT, VK_NEXT, IDM_MOVETABRIGHT},
        {FVIRTKEY | FCONTROL, '1', IDM_TAB1 + 0},
        {FVIRTKEY | FCONTROL, '2', IDM_TAB1 + 1},
        {FVIRTKEY | FCONTROL, '3', IDM_TAB1 + 2},
        {FVIRTKEY | FCONTROL, '4', IDM_TAB1 + 3},
        {FVIRTKEY | FCONTROL, '5', IDM_TAB1 + 4},
        {FVIRTKEY | FCONTROL, '6', IDM_TAB1 + 5},
        {FVIRTKEY | FCONTROL, '7', IDM_TAB1 + 6},
        {FVIRTKEY | FCONTROL, '8', IDM_TAB1 + 7},
        {FVIRTKEY | FCONTROL, '9', IDM_TAB1 + 8},
        {FVIRTKEY | FCONTROL, VK_OEM_6, IDM_BRACKET},
        {FVIRTKEY | FCONTROL | FSHIFT, VK_OEM_6, IDM_BRACKET_SEL},
        {FVIRTKEY | FCONTROL, VK_F3, IDM_FINDWORD},
        {FVIRTKEY | FCONTROL | FSHIFT, VK_F3, IDM_FINDWORD_PREV},
        {FVIRTKEY | FCONTROL, 'F', IDM_FIND},
        {FVIRTKEY | FCONTROL, 'H', IDM_REPLACE},
        {FVIRTKEY | FCONTROL, 'G', IDM_GOTO},
        {FVIRTKEY, VK_F3, IDM_FINDNEXT},
        {FVIRTKEY | FSHIFT, VK_F3, IDM_FINDPREV},
        {FVIRTKEY | FALT, 'Z', IDM_WRAP},
        {FVIRTKEY | FCONTROL, VK_OEM_PLUS, IDM_ZOOMIN},
        {FVIRTKEY | FCONTROL, VK_ADD, IDM_ZOOMIN},
        {FVIRTKEY | FCONTROL, VK_OEM_MINUS, IDM_ZOOMOUT},
        {FVIRTKEY | FCONTROL, VK_SUBTRACT, IDM_ZOOMOUT},
        {FVIRTKEY | FCONTROL, '0', IDM_ZOOMRESET},
        {FVIRTKEY, VK_F8, IDM_DIFF},
        {FVIRTKEY, VK_F7, IDM_NEXTCHANGE},
        {FVIRTKEY | FSHIFT, VK_F7, IDM_PREVCHANGE},
        {FVIRTKEY | FCONTROL, 'R', IDM_REVERTCHANGE},
        {FVIRTKEY, VK_F5, IDM_TERMINAL_SHOW},
        {FVIRTKEY, VK_F6, IDM_FOLDERVIEW},
        {FVIRTKEY | FCONTROL | FSHIFT, 'F', IDM_PALETTE},
        {FVIRTKEY | FCONTROL | FSHIFT, 'P', IDM_PALETTE},
        {FVIRTKEY | FALT, 'O', IDM_SWITCHHEADER},
        {FVIRTKEY | FCONTROL, 'P', IDM_PRINT},
        {FVIRTKEY | FCONTROL, VK_OEM_3, IDM_TERMINAL},
        {FVIRTKEY | FALT | FSHIFT, VK_OEM_PERIOD, IDM_ADDNEXT},
        {FVIRTKEY | FALT | FSHIFT, VK_OEM_1, IDM_ADDALL},
        {FVIRTKEY | FALT | FSHIFT, VK_UP, IDM_BOX_UP},
        {FVIRTKEY | FALT | FSHIFT, VK_DOWN, IDM_BOX_DOWN},
        {FVIRTKEY | FALT | FSHIFT, VK_LEFT, IDM_BOX_LEFT},
        {FVIRTKEY | FALT | FSHIFT, VK_RIGHT, IDM_BOX_RIGHT},
    };
    return CreateAcceleratorTableW(a, (int)(sizeof(a) / sizeof(a[0])));
}

// ====================================================================== docking
//
// Everything that shows something is a panel: every open file, the folder
// view, the side view (data / Markdown / hex / table), the terminal,
// Changelists, Workspace Files and File History. Panels sit in groups; a
// group shows its panels as tabs along its top, one of them in front.
//
// The groups of a window form a tree: a node either is a group or splits its
// space between its children, side by side or one above the other, with a
// divider between them that can be dragged. The editor's window has one such
// tree and so has every floating window.
//
// Drag a tab (or the empty part of a group's tab row for the whole group, or
// a floating window by its title bar) and guides show where it can go: onto
// a group as one more tab, to the left, right, top or bottom of any group,
// or along an edge of the whole window. Dropped anywhere else it floats in a
// window of its own.

struct DockGroup;
struct DockNode;
struct DockRoot;

struct DockPanel {
    int id = -1;                                 // DP_* for the built-in panels, -1 for a file
    DocState* doc = nullptr;                     // the file, when it is one
    std::function<std::wstring()> title;
    std::function<std::vector<HWND>()> windows;  // what it is made of (those that exist)
    std::function<void(const RECT&)> place;      // lays them out in the group and shows them
    std::function<bool()> wanted;                // open right now
    std::function<void()> close;                 // the × on its tab
    DockGroup* group = nullptr;
};

struct DockGroup {
    HWND wnd = nullptr;        // the group: the tab row, and below it the panel in front
    DockNode* node = nullptr;  // its place in the tree
    std::vector<DockPanel*> panels;
    int active = 0;
    int first = 0;             // the first tab shown, when they do not all fit
    // the tab row as last painted
    std::vector<RECT> tabRc, tabCloseRc;
    std::vector<DockPanel*> tabPanels;
    RECT listRc = {};          // the ▾ listing every tab (empty when all fit)
    DockPanel* hot = nullptr;  // the tab under the mouse
    bool hotClose = false, listHot = false;
    DockPanel* pressClose = nullptr;  // the tab whose × is held down
};

struct DockNode {
    DockNode* parent = nullptr;
    std::unique_ptr<DockGroup> group;             // a leaf has a group ...
    std::vector<std::unique_ptr<DockNode>> kids;  // ... anything else splits its space between these
    bool horizontal = true;                       // side by side (else one above the other)
    double weight = 1;                            // its share among its siblings
    RECT rc = {};                                 // as last laid out, in its window
};

// A window that holds a tree of groups: the editor's window, or a floating one.
struct DockRoot {
    HWND host = nullptr;
    std::unique_ptr<DockNode> node;  // null when there is nothing in it
    RECT area = {};                  // where the tree is laid out, in the window
    RECT floatRect = {};             // a floating window: where it is (screen)
    std::vector<HWND> bars;          // the dividers, as many as were ever needed
    struct BarInfo { DockNode *a, *b; bool horizontal; };
    std::vector<BarInfo> barInfo;    // what each divider in use is between
};

// (The editor's window used to draw the dividers itself; what it still asks is answered with "none".)
struct DockSplit {
    RECT rc;
    bool vertical;
};

struct Dock {
    DockRoot main;                                 // the editor's window
    std::vector<std::unique_ptr<DockRoot>> floats; // the floating windows
    DockPanel panels[DP_COUNT];                    // the built-in panels (files have their own, see DocState)
    DockGroup* lastDocs = nullptr;                 // where files open: the group a file was last used in
    // While a layout is being built from text: its groups for files, in the
    // order they were read (a file knows the number of its group), and the
    // one the file being put back belongs in.
    std::vector<DockGroup*> docGroups;
    DockGroup* openIn = nullptr;
    bool restoring = false;                        // being built: nothing is saved meanwhile
    std::wstring noted;                            // the layout as the autosave last saw it
    std::wstring savedTree;                        // from settings, applied once the panels exist
    std::vector<std::wstring> savedFloats;
    HWND back = nullptr;                           // fills the editor's window when nothing is docked in it
    bool ready = false;
    // What the layout last built from text says of each built-in panel: open
    // (1), closed (0), or nothing (-1: it was saved before this was kept);
    // and the panels it had in front of their groups.
    int readOpen[DP_COUNT] = {};
    std::vector<int> readFront;
    int openLater = 0;  // source-control panels to open once the file in front is known to source control (bits by panel number)
    std::vector<DockSplit> splits;
    int dragSplit = -1;
};
Dock D;

const wchar_t* const kDockGroupClass = L"JustNotepadDockGroup";
const wchar_t* const kDockFloatClass = L"JustNotepadDockFloat";
const wchar_t* const kDockOverlayClass = L"JustNotepadDockGuides";
const wchar_t* const kDockBarClass = L"JustNotepadDockDivider";
const wchar_t* const kDockBackClass = L"JustNotepadDockEmpty";
// A floating window is an ordinary window: title bar, minimise, maximise, close,
// its own button on the taskbar.
const DWORD kFloatStyle = WS_OVERLAPPEDWINDOW | WS_CLIPCHILDREN, kFloatEx = WS_EX_ACCEPTFILES;

const UINT_PTR kTimerDockSave = 24;  // the layout changed: it is saved once things have stopped moving

void layoutFrame();
void saveDock();
void dockNoteChange();
std::wstring tabTitle(const DocState* d);
void showTabMenu(int tab, POINT screen);
bool closeTab(int i);

// A dialog stops its owner. With several windows of ours open it has to stop
// all of them, or the editor could be used (tabs closed, files saved) in the
// middle of a question a floating window asked, and the other way round. So
// when one of our windows is disabled or enabled again, the others follow.
bool g_enabling = false;
void enableOurWindows(HWND from, bool enable) {
    if (g_enabling) return;
    g_enabling = true;
    if (g.frame && g.frame != from) EnableWindow(g.frame, enable);
    for (auto& r : D.floats)
        if (r->host && r->host != from) EnableWindow(r->host, enable);
    g_enabling = false;
}

int dockPx(int n) { return MulDiv(n, g.dpi, 96); }

bool panelWanted(const DockPanel* p) { return p->wanted && p->wanted(); }

// Whether a built-in panel is open, as a layout keeps it. (The side view goes
// by its switch: whether it shows depends on the file in front too.)
bool dockPanelOpen(int id) { return id == DP_SIDE ? g.sideOn : panelWanted(&D.panels[id]); }

std::vector<DockPanel*> wantedPanels(const DockGroup* gr) {
    std::vector<DockPanel*> v;
    for (DockPanel* p : gr->panels)
        if (panelWanted(p)) v.push_back(p);
    return v;
}

DockPanel* activePanel(DockGroup* gr) {
    if (gr->panels.empty()) return nullptr;
    gr->active = std::clamp(gr->active, 0, (int)gr->panels.size() - 1);
    if (panelWanted(gr->panels[(size_t)gr->active])) return gr->panels[(size_t)gr->active];
    for (size_t i = 0; i < gr->panels.size(); i++)
        if (panelWanted(gr->panels[i])) {
            gr->active = (int)i;
            return gr->panels[i];
        }
    return nullptr;
}

// The panel is open and is the tab in front of its group.
bool dockShowing(int id) {
    if (!D.ready) return true;
    DockPanel* p = &D.panels[id];
    return p->group && panelWanted(p) && activePanel(p->group) == p;
}

void hideWindows(DockPanel* p) {
    for (HWND w : p->windows()) ShowWindow(w, SW_HIDE);
}

// The tab row: as high as the old tab row where the group holds files, as a
// panel's caption where it holds only panels.
int groupTabH(const DockGroup*) { return stripH(); }  // one height for every tab row, as VS Code's 35 px

// Lays out the panel in front below the tab row; the others are hidden.
void groupLayout(DockGroup* gr) {
    RECT rc;
    GetClientRect(gr->wnd, &rc);
    DockPanel* front = activePanel(gr);
    RECT content = {0, groupTabH(gr), rc.right, rc.bottom};
    if (content.bottom < content.top) content.bottom = content.top;
    for (DockPanel* p : gr->panels)
        if (p != front) hideWindows(p);
    if (front) {
        for (HWND w : front->windows())
            if (GetParent(w) != gr->wnd) SetParent(w, gr->wnd);
        front->place(content);
        // Everything in it drawn again, children included: a window that was
        // moved here, shown or filled while hidden would otherwise show what
        // was there before until it is clicked.
        for (HWND w : front->windows()) RedrawWindow(w, nullptr, nullptr, RDW_INVALIDATE | RDW_FRAME | RDW_ALLCHILDREN);
    }
    InvalidateRect(gr->wnd, nullptr, FALSE);
}

// ---- the tree

bool nodeVisible(const DockNode* n) {
    if (n->group) return !wantedPanels(n->group.get()).empty();
    for (const auto& k : n->kids)
        if (nodeVisible(k.get())) return true;
    return false;
}

template <class F>
void eachGroup(DockNode* n, F&& f) {
    if (!n) return;
    if (n->group) {
        f(n->group.get());
        return;
    }
    for (auto& k : n->kids) eachGroup(k.get(), f);
}

std::vector<DockGroup*> allGroups() {
    std::vector<DockGroup*> v;
    const auto add = [&](DockGroup* gr) { v.push_back(gr); };
    eachGroup(D.main.node.get(), add);
    for (auto& r : D.floats) eachGroup(r->node.get(), add);
    return v;
}

DockRoot* rootOf(DockNode* n) {
    if (!n) return nullptr;
    while (n->parent) n = n->parent;
    if (D.main.node.get() == n) return &D.main;
    for (auto& r : D.floats)
        if (r->node.get() == n) return r.get();
    return nullptr;
}

DockRoot* rootOfHost(HWND host) {
    if (!host) return nullptr;
    if (host == D.main.host) return &D.main;
    for (auto& r : D.floats)
        if (r->host == host) return r.get();
    return nullptr;
}

DockGroup* firstVisibleGroup(DockRoot* root) {
    DockGroup* found = nullptr;
    eachGroup(root->node.get(), [&](DockGroup* gr) {
        if (!found && !wantedPanels(gr).empty()) found = gr;
    });
    return found;
}

// A new, empty group in the window `host`.
std::unique_ptr<DockNode> newLeaf(HWND host) {
    auto n = std::make_unique<DockNode>();
    n->group = std::make_unique<DockGroup>();
    n->group->node = n.get();
    n->group->wnd = CreateWindowExW(0, kDockGroupClass, L"", WS_CHILD | WS_CLIPCHILDREN | WS_CLIPSIBLINGS, 0, 0, 0, 0, host, nullptr, g.inst,
                                    nullptr);
    SetWindowLongPtrW(n->group->wnd, GWLP_USERDATA, (LONG_PTR)n->group.get());
    return n;
}

// The groups of a subtree become children of the window they are in now.
void adoptNode(DockRoot* root, DockNode* n) {
    eachGroup(n, [&](DockGroup* gr) {
        if (GetParent(gr->wnd) != root->host) SetParent(gr->wnd, root->host);
    });
}

// Destroys a subtree that holds no panels any more.
void freeNode(std::unique_ptr<DockNode> n) {
    eachGroup(n.get(), [](DockGroup* gr) {
        for (DockPanel* p : gr->panels) p->group = nullptr;
        gr->panels.clear();
        if (D.lastDocs == gr) D.lastDocs = nullptr;
        if (D.openIn == gr) D.openIn = nullptr;
        for (DockGroup*& x : D.docGroups)
            if (x == gr) x = nullptr;
        // Nothing of a panel may go down with the group's window (the diff's
        // panes, for one, move between groups): what is still in it is taken out.
        while (HWND c = GetWindow(gr->wnd, GW_CHILD)) {
            ShowWindow(c, SW_HIDE);
            if (!SetParent(c, g.frame)) break;
        }
        SetWindowLongPtrW(gr->wnd, GWLP_USERDATA, 0);
        DestroyWindow(gr->wnd);
        gr->wnd = nullptr;
    });
    n.reset();
}

// Keeps the tree in its simplest form: a split inside a split of the same
// direction is taken up into it, a split with one child gives way to the child.
void flattenNode(DockNode* n) {
    if (n->group) return;
    for (size_t i = 0; i < n->kids.size();) {
        DockNode* k = n->kids[i].get();
        flattenNode(k);
        if (k->group) {
            i++;
        } else if (k->kids.empty()) {
            n->kids.erase(n->kids.begin() + (std::ptrdiff_t)i);
        } else if (k->kids.size() == 1) {
            std::unique_ptr<DockNode> dead = std::move(n->kids[i]);
            std::unique_ptr<DockNode> only = std::move(dead->kids[0]);
            only->weight = dead->weight;
            only->parent = n;
            n->kids[i] = std::move(only);  // looked at again: it may be a split like this one
        } else if (k->horizontal == n->horizontal) {
            std::unique_ptr<DockNode> dead = std::move(n->kids[i]);
            n->kids.erase(n->kids.begin() + (std::ptrdiff_t)i);
            double sum = 0;
            for (auto& x : dead->kids) sum += x->weight;
            size_t at = i;
            for (auto& x : dead->kids) {
                x->weight = sum > 0 ? dead->weight * x->weight / sum : dead->weight;
                x->parent = n;
                n->kids.insert(n->kids.begin() + (std::ptrdiff_t)at, std::move(x));
                at++;
            }
            i = at;
        } else {
            i++;
        }
    }
}

void tidyRoot(DockRoot* root) {
    for (;;) {
        if (!root->node) return;
        flattenNode(root->node.get());
        DockNode* top = root->node.get();
        if (top->group || top->kids.size() > 1) break;
        if (top->kids.empty()) {
            root->node.reset();
            return;
        }
        std::unique_ptr<DockNode> only = std::move(top->kids[0]);
        only->parent = nullptr;
        only->weight = 1;
        root->node = std::move(only);
    }
    root->node->parent = nullptr;
}

// Takes a node (with everything below it) out of its tree.
std::unique_ptr<DockNode> takeNode(DockNode* n) {
    std::unique_ptr<DockNode> out;
    DockRoot* root = rootOf(n);
    if (!root) return out;
    if (!n->parent) {
        out = std::move(root->node);
    } else {
        auto& ks = n->parent->kids;
        for (size_t i = 0; i < ks.size(); i++)
            if (ks[i].get() == n) {
                out = std::move(ks[i]);
                ks.erase(ks.begin() + (std::ptrdiff_t)i);
                break;
            }
    }
    if (out) out->parent = nullptr;
    tidyRoot(root);
    return out;
}

// Puts `n` on one side (DS_LEFT ...) of `target`: the two share what the target had.
void insertBeside(DockNode* target, int side, std::unique_ptr<DockNode> n) {
    DockRoot* root = rootOf(target);
    if (!root || !n) return;
    const bool hz = side == DS_LEFT || side == DS_RIGHT, before = side == DS_LEFT || side == DS_TOP;
    DockNode* added = n.get();
    DockNode* par = target->parent;
    size_t idx = 0;
    if (par)
        for (size_t i = 0; i < par->kids.size(); i++)
            if (par->kids[i].get() == target) idx = i;
    if (par && par->horizontal == hz) {
        target->weight /= 2;
        n->weight = target->weight;
        n->parent = par;
        par->kids.insert(par->kids.begin() + (std::ptrdiff_t)(idx + (before ? 0 : 1)), std::move(n));
    } else {
        // A new split takes the target's place and holds the two.
        auto split = std::make_unique<DockNode>();
        split->horizontal = hz;
        split->weight = target->weight;
        split->parent = par;
        std::unique_ptr<DockNode>& slot = par ? par->kids[idx] : root->node;
        std::unique_ptr<DockNode> old = std::move(slot);
        old->weight = 1;
        n->weight = 1;
        old->parent = split.get();
        n->parent = split.get();
        if (before) {
            split->kids.push_back(std::move(n));
            split->kids.push_back(std::move(old));
        } else {
            split->kids.push_back(std::move(old));
            split->kids.push_back(std::move(n));
        }
        slot = std::move(split);
    }
    adoptNode(root, added);
    tidyRoot(root);
}

// Puts `n` along one edge of a whole window; it gets `share` of the space.
void insertAtEdge(DockRoot* root, int side, std::unique_ptr<DockNode> n, double share = 0.25) {
    if (!root || !n) return;
    const bool hz = side == DS_LEFT || side == DS_RIGHT, before = side == DS_LEFT || side == DS_TOP;
    DockNode* added = n.get();
    if (!root->node) {
        n->parent = nullptr;
        n->weight = 1;
        root->node = std::move(n);
    } else if (!root->node->group && root->node->horizontal == hz) {
        DockNode* top = root->node.get();
        double sum = 0;
        for (auto& k : top->kids)
            if (nodeVisible(k.get())) sum += k->weight;
        if (sum <= 0) sum = 1;
        n->weight = sum * share / (1 - share);
        n->parent = top;
        if (before) top->kids.insert(top->kids.begin(), std::move(n));
        else top->kids.push_back(std::move(n));
    } else {
        auto split = std::make_unique<DockNode>();
        split->horizontal = hz;
        std::unique_ptr<DockNode> old = std::move(root->node);
        old->weight = 1 - share;
        n->weight = share;
        old->parent = split.get();
        n->parent = split.get();
        if (before) {
            split->kids.push_back(std::move(n));
            split->kids.push_back(std::move(old));
        } else {
            split->kids.push_back(std::move(old));
            split->kids.push_back(std::move(n));
        }
        root->node = std::move(split);
    }
    adoptNode(root, added);
    tidyRoot(root);
}

// ---- floating windows

DockRoot* newFloat(RECT screen) {
    auto r = std::make_unique<DockRoot>();
    r->floatRect = screen;
    r->host = CreateWindowExW(kFloatEx, kDockFloatClass, L"", kFloatStyle, screen.left, screen.top, screen.right - screen.left,
                              screen.bottom - screen.top, nullptr, nullptr, g.inst, nullptr);
    SetWindowLongPtrW(r->host, GWLP_USERDATA, (LONG_PTR)r.get());
    themeWindow(r->host, g.pal.dark);
    DockRoot* raw = r.get();
    D.floats.push_back(std::move(r));
    return raw;
}

// Closes a floating window. What is still in its tree goes with it: move or
// take out first whatever should stay.
void destroyRoot(DockRoot* root) {
    if (!root || root == &D.main) return;
    if (root->node) freeNode(std::move(root->node));
    HWND h = root->host;
    root->host = nullptr;
    if (h) SetWindowLongPtrW(h, GWLP_USERDATA, 0);
    for (size_t i = 0; i < D.floats.size(); i++)
        if (D.floats[i].get() == root) {
            D.floats.erase(D.floats.begin() + (std::ptrdiff_t)i);
            break;
        }
    if (h) DestroyWindow(h);
}

void dropRootIfEmpty(DockRoot* root) {
    if (root && root != &D.main && !root->node) destroyRoot(root);
}

// ---- panels in groups

void attachPanel(DockPanel* p, DockGroup* gr, int at = -1) {
    p->group = gr;
    if (at < 0 || at > (int)gr->panels.size()) at = (int)gr->panels.size();
    gr->panels.insert(gr->panels.begin() + at, p);
    for (HWND w : p->windows()) SetParent(w, gr->wnd);
}

// Takes a panel out of its group. The group goes when nothing is left in it
// (unless it is to be kept for what comes next), and a floating window when
// nothing is left in that.
void detachPanel(DockPanel* p, bool keepEmpty = false) {
    DockGroup* gr = p->group;
    if (!gr) return;
    for (HWND w : p->windows()) {
        ShowWindow(w, SW_HIDE);
        SetParent(w, g.frame);
    }
    DockPanel* front = gr->panels.empty() ? nullptr : gr->panels[(size_t)std::clamp(gr->active, 0, (int)gr->panels.size() - 1)];
    size_t was = 0;
    for (size_t i = 0; i < gr->panels.size(); i++)
        if (gr->panels[i] == p) was = i;
    gr->panels.erase(std::remove(gr->panels.begin(), gr->panels.end(), p), gr->panels.end());
    p->group = nullptr;
    if (gr->hot == p) gr->hot = nullptr;
    if (gr->pressClose == p) gr->pressClose = nullptr;
    if (gr->panels.empty()) {
        gr->active = 0;
        if (keepEmpty || D.restoring) return;  // (a layout being built keeps its groups until every file is in)
        DockRoot* root = rootOf(gr->node);
        freeNode(takeNode(gr->node));
        dropRootIfEmpty(root);
        return;
    }
    // The tab in front stays in front; when it was this one, its neighbour is.
    gr->active = (int)std::min(was, gr->panels.size() - 1);
    for (size_t i = 0; i < gr->panels.size(); i++)
        if (front != p && gr->panels[i] == front) gr->active = (int)i;
}

// ---- layout

void hideNode(DockNode* n) {
    eachGroup(n, [](DockGroup* gr) { ShowWindow(gr->wnd, SW_HIDE); });
}

HWND rootBar(DockRoot* root, size_t i) {
    while (root->bars.size() <= i)
        root->bars.push_back(CreateWindowExW(0, kDockBarClass, L"", WS_CHILD | WS_CLIPSIBLINGS, 0, 0, 0, 0, root->host, nullptr, g.inst, nullptr));
    return root->bars[i];
}

void layoutNode(DockRoot* root, DockNode* n, RECT r) {
    n->rc = r;
    if (n->group) {
        MoveWindow(n->group->wnd, r.left, r.top, std::max(0, (int)(r.right - r.left)), std::max(0, (int)(r.bottom - r.top)), TRUE);
        ShowWindow(n->group->wnd, SW_SHOWNA);
        groupLayout(n->group.get());
        return;
    }
    std::vector<DockNode*> vis;
    for (auto& k : n->kids) {
        if (nodeVisible(k.get())) vis.push_back(k.get());
        else hideNode(k.get());
    }
    if (vis.empty()) return;
    const bool hz = n->horizontal;
    const int gap = splitW();
    const int len = std::max(0, (int)(hz ? r.right - r.left : r.bottom - r.top) - gap * ((int)vis.size() - 1));
    double sum = 0;
    for (DockNode* k : vis) sum += std::max(0.02, k->weight);
    int at = hz ? r.left : r.top;
    const int end = hz ? r.right : r.bottom;
    for (size_t i = 0; i < vis.size(); i++) {
        int size = i + 1 == vis.size() ? end - at : (int)(len * std::max(0.02, vis[i]->weight) / sum);
        size = std::max(0, std::min(size, end - at));
        const RECT kr = hz ? RECT{at, r.top, at + size, r.bottom} : RECT{r.left, at, r.right, at + size};
        layoutNode(root, vis[i], kr);
        at += size;
        if (i + 1 < vis.size()) {
            const int bw = std::max(0, std::min(gap, end - at));
            const RECT br = hz ? RECT{at, r.top, at + bw, r.bottom} : RECT{r.left, at, r.right, at + bw};
            const size_t bi = root->barInfo.size();
            root->barInfo.push_back({vis[i], vis[i + 1], hz});
            HWND b = rootBar(root, bi);
            SetWindowLongPtrW(b, GWLP_USERDATA, (LONG_PTR)bi);
            MoveWindow(b, br.left, br.top, br.right - br.left, br.bottom - br.top, TRUE);
            ShowWindow(b, SW_SHOWNA);
            InvalidateRect(b, nullptr, FALSE);
            at += bw;
        }
    }
}

// A floating window is named after the panel in front of its first group.
void floatTitle(DockRoot* root) {
    if (!root->host || root == &D.main) return;
    std::wstring t = kAppName;
    if (DockGroup* gr = firstVisibleGroup(root))
        if (DockPanel* p = activePanel(gr)) t = p->title();
    wchar_t cur[300] = L"";
    GetWindowTextW(root->host, cur, 300);
    if (t != cur) SetWindowTextW(root->host, t.c_str());
}

int floatCapH();

void layoutRoot(DockRoot* root) {
    if (!root->host) return;
    root->barInfo.clear();
    const bool on = root->node && nodeVisible(root->node.get());
    if (root != &D.main) {
        if (!on) {
            ShowWindow(root->host, SW_HIDE);  // only closed panels in it: it comes back with them
            return;
        }
        GetClientRect(root->host, &root->area);
        root->area.top = std::min<LONG>(root->area.bottom, root->area.top + floatCapH());  // (below its title bar)
        InvalidateRect(root->host, nullptr, FALSE);
    }
    if (on) layoutNode(root, root->node.get(), root->area);
    else hideNode(root->node.get());
    for (size_t i = root->barInfo.size(); i < root->bars.size(); i++) ShowWindow(root->bars[i], SW_HIDE);
    if (root == &D.main) {
        // Everything floats: the window is not left unpainted.
        if (!D.back) D.back = CreateWindowExW(0, kDockBackClass, L"", WS_CHILD, 0, 0, 0, 0, g.frame, nullptr, g.inst, nullptr);
        if (!on) MoveWindow(D.back, root->area.left, root->area.top, std::max(0, (int)(root->area.right - root->area.left)),
                            std::max(0, (int)(root->area.bottom - root->area.top)), TRUE);
        ShowWindow(D.back, on ? SW_HIDE : SW_SHOWNA);
    } else {
        floatTitle(root);
        if (!IsWindowVisible(root->host)) ShowWindow(root->host, SW_SHOWNA);
    }
}

void layoutAllRoots() {
    layoutRoot(&D.main);
    // (By index: laying out does not add or remove windows, but stay safe.)
    for (size_t i = 0; i < D.floats.size(); i++) layoutRoot(D.floats[i].get());
    dockNoteChange();  // whatever changed the layout ends up here: it is saved by itself
}

// A divider between two parts of a split: drag it to share their space anew.
LRESULT CALLBACK dockBarProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {
    DockRoot* root = rootOfHost(GetParent(hwnd));
    const size_t i = (size_t)GetWindowLongPtrW(hwnd, GWLP_USERDATA);
    const bool ok = root && i < root->barInfo.size();
    switch (msg) {
    case WM_ERASEBKGND: return 1;
    case WM_PAINT: {
        PAINTSTRUCT ps;
        HDC dc = BeginPaint(hwnd, &ps);
        RECT r;
        GetClientRect(hwnd, &r);
        fillRect(dc, 0, 0, r.right, r.bottom, g.pal.face);
        const bool vertical = r.bottom > r.right;  // a bar between two side-by-side parts stands upright
        const int k = std::max(2, dockPx(2)), cx = r.right / 2, cy = r.bottom / 2;
        for (int n = -1; n <= 1; n++) {  // grip: three small squares
            const int x = vertical ? cx - k / 2 : cx + n * 3 * k, y = vertical ? cy + n * 3 * k : cy - k / 2;
            fillRect(dc, x, y, x + k, y + k, g.pal.faceFaint);
        }
        EndPaint(hwnd, &ps);
        return 0;
    }
    case WM_SETCURSOR: {
        RECT r;
        GetClientRect(hwnd, &r);
        SetCursor(LoadCursorW(nullptr, r.bottom > r.right ? IDC_SIZEWE : IDC_SIZENS));
        return TRUE;
    }
    case WM_LBUTTONDOWN:
        SetCapture(hwnd);
        return 0;
    case WM_MOUSEMOVE:
        if (GetCapture() == hwnd && ok) {
            const DockRoot::BarInfo bi = root->barInfo[i];
            POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
            MapWindowPoints(hwnd, root->host, &pt, 1);
            const int from = bi.horizontal ? bi.a->rc.left : bi.a->rc.top, to = bi.horizontal ? bi.b->rc.right : bi.b->rc.bottom;
            const int v = bi.horizontal ? pt.x : pt.y;
            if (to > from) {
                const double w = bi.a->weight + bi.b->weight, f = std::clamp((double)(v - from) / (to - from), 0.06, 0.94);
                bi.a->weight = w * f;
                bi.b->weight = w * (1 - f);
                layoutRoot(root);
                UpdateWindow(root->host);
            }
        }
        return 0;
    case WM_LBUTTONUP:
        if (GetCapture() == hwnd) {
            ReleaseCapture();
            dockNoteChange();
        }
        return 0;
    }
    return DefWindowProcW(hwnd, msg, wp, lp);
}

LRESULT CALLBACK dockBackProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {
    if (msg == WM_ERASEBKGND) return 1;
    if (msg == WM_PAINT) {
        PAINTSTRUCT ps;
        HDC dc = BeginPaint(hwnd, &ps);
        RECT r;
        GetClientRect(hwnd, &r);
        fillRect(dc, 0, 0, r.right, r.bottom, g.pal.face);
        EndPaint(hwnd, &ps);
        return 0;
    }
    return DefWindowProcW(hwnd, msg, wp, lp);
}

// The editor's window no longer has dividers of its own (see DockSplit).
void paintDockSplits(HDC) {}
int dockSplitAt(POINT) { return -1; }
void dockSplitDrag(POINT) {}

// ---- showing and focusing panels

void docCurrent(DocState* was);
void docFocus();

// Gives the keyboard to the panel in front of a group.
void groupFocus(DockGroup* gr) {
    DockPanel* p = activePanel(gr);
    if (!p) return;
    if (p->doc && p->doc == g.d && g.view) {
        SetFocus(g.view);
        return;
    }
    HWND to = nullptr;
    for (HWND w : p->windows())
        if (IsWindowVisible(w)) to = w;  // the last one: the content, below any search bar
    if (to) SetFocus(to);
}

// Brings a panel's tab to the front of its group and goes to it. A file
// becomes the file being edited.
void dockShowPanel(DockPanel* p) {
    DockGroup* gr = p->group;
    if (!gr) return;
    for (size_t i = 0; i < gr->panels.size(); i++)
        if (gr->panels[i] == p) gr->active = (int)i;
    if (p->doc && p->doc != g.d) {
        activateTab(tabIndex(p->doc));  // lays out and takes the keyboard there
        if (p->doc != g.d) groupLayout(gr);  // refused (a wait is under way): shown at least
        return;
    }
    if (p->doc) docCurrent(nullptr);  // the file in front already; its group may be another now
    layoutFrame();
    if (p->doc) docFocus();
    else groupFocus(gr);
}

// Moves a tab one place left (-1) or right (+1) among the tabs of its group.
void dockMoveTab(DockPanel* p, int dir) {
    DockGroup* gr = p ? p->group : nullptr;
    if (!gr) return;
    int at = -1;
    for (size_t i = 0; i < gr->panels.size(); i++)
        if (gr->panels[i] == p) at = (int)i;
    int to = at + dir;
    while (to >= 0 && to < (int)gr->panels.size() && !panelWanted(gr->panels[(size_t)to])) to += dir;  // over closed panels
    if (at < 0 || to < 0 || to >= (int)gr->panels.size()) return;
    DockPanel* front = activePanel(gr);
    std::swap(gr->panels[(size_t)at], gr->panels[(size_t)to]);
    for (size_t i = 0; i < gr->panels.size(); i++)
        if (gr->panels[i] == front) gr->active = (int)i;
    InvalidateRect(gr->wnd, nullptr, FALSE);
    dockNoteChange();
}

// The tab rows (names, the dot of unsaved changes) and the files that are on
// screen without being the one edited are drawn again.
void dockInvalidate() {
    if (!D.ready) return;
    for (DockGroup* gr : allGroups()) {
        RECT r;
        GetClientRect(gr->wnd, &r);
        r.bottom = groupTabH(gr);
        InvalidateRect(gr->wnd, &r, FALSE);
        DockPanel* p = activePanel(gr);
        if (p && p->doc && p->doc != g.d && p->doc->view) InvalidateRect(p->doc->view, nullptr, FALSE);
    }
    for (auto& r : D.floats) floatTitle(r.get());
}

// The icon on a panel's tab (and nothing for a file's: it has its file icon).
UiIcon panelIcon(int id) {
    switch (id) {
    case DP_FOLDER: return UI_FOLDER;
    case DP_SIDE: return UI_SIDE;
    case DP_TERMINAL: return UI_TERMINAL;
    case DP_CHANGES: return UI_CHANGES;
    case DP_WORKSPACE: return UI_WORKSPACE;
    case DP_HISTORY: return UI_HISTORY;
    case DP_SCRIPTS: return UI_SCRIPTS;
    }
    return UI_NONE;
}

// ---- the group window: a row of tabs, the panel in front below it

void paintGroup(DockGroup* gr) {
    PAINTSTRUCT ps;
    HDC wdc = BeginPaint(gr->wnd, &ps);
    RECT rc;
    GetClientRect(gr->wnd, &rc);
    const int H = groupTabH(gr);
    HDC dc = CreateCompatibleDC(wdc);
    HBITMAP bmp = CreateCompatibleBitmap(wdc, std::max(1, (int)rc.right), std::max(1, H));
    HGDIOBJ ob = SelectObject(dc, bmp);
    HGDIOBJ of = SelectObject(dc, g.uiFont);
    SetBkMode(dc, TRANSPARENT);
    const int pad = dockPx(12), gap = dockPx(1), xpad = dockPx(4), xw = std::min(dockPx(20), H - dockPx(4));
    const int fic = std::min(fileIconPx(), H - dockPx(6)), ficGap = dockPx(6);  // a file's icon before its name
    HWND f = GetFocus();
    const bool focused = f && (f == gr->wnd || IsChild(gr->wnd, f));
    // The row is part of the chrome; a line closes it at the bottom, and the tab in front breaks that line.
    fillRect(dc, 0, 0, rc.right, H, g.pal.face);
    fillRect(dc, 0, H - edgeW(), rc.right, H, g.pal.border);
    const std::vector<DockPanel*> vis = wantedPanels(gr);
    DockPanel* front = activePanel(gr);
    gr->tabRc.clear();
    gr->tabCloseRc.clear();
    gr->tabPanels.clear();
    SetRectEmpty(&gr->listRc);
    const int n = (int)vis.size();
    const int maxW = dockPx(240), minW = dockPx(H >= stripH() ? 90 : 64);
    // Each tab's width for its name; when they do not all fit they shrink
    // (down to minW), and past that the row scrolls to keep the tab in front
    // in view, with a list of every tab at the right end.
    std::vector<std::wstring> titles((size_t)n);
    std::vector<int> w((size_t)n);
    std::vector<char> busyTab((size_t)n, 0);
    int total = 0, act = -1;
    for (int i = 0; i < n; i++) {
        DockPanel* p = vis[(size_t)i];
        if (p == front) act = i;
        titles[(size_t)i] = p->title();
        if (!p->doc) CharUpperBuffW(&titles[(size_t)i][0], (DWORD)titles[(size_t)i].size());  // panels: "FOLDER VIEW", "TERMINAL" (files keep their names)
        SIZE sz = {};
        GetTextExtentPoint32W(dc, titles[(size_t)i].c_str(), (int)titles[(size_t)i].size(), &sz);
        busyTab[(size_t)i] = p->doc && g.term && termBusy((UINT_PTR)p->doc) ? 1 : 0;
        w[(size_t)i] = std::clamp((int)sz.cx + 2 * pad + xw + (busyTab[(size_t)i] ? dockPx(16) : 0) + (p->doc || panelIcon(p->id) != UI_NONE ? fic + ficGap : 0), minW, maxW);
        total += w[(size_t)i] + gap;
    }
    int avail = rc.right;
    if (total > avail) {
        const int listW = H;
        avail = std::max(minW, (int)rc.right - listW - gap);
        gr->listRc = {(int)rc.right - listW, 0, (int)rc.right, H};
        // Shrink the wide ones first: cap every tab at the same width until it fits.
        int lo = minW, hi = maxW;
        while (lo < hi) {
            const int mid = (lo + hi + 1) / 2;
            int t = 0;
            for (int x : w) t += std::min(x, mid) + gap;
            if (t <= avail) lo = mid;
            else hi = mid - 1;
        }
        for (int& x : w) x = std::min(x, lo);
        // Still too many: scroll so the tab in front shows.
        gr->first = std::clamp(gr->first, 0, std::max(0, n - 1));
        if (act >= 0 && act < gr->first) gr->first = act;
        const auto endOf = [&](int last) {
            int e = 0;
            for (int i = gr->first; i <= last; i++) e += w[(size_t)i] + gap;
            return e;
        };
        while (act >= 0 && gr->first < act && endOf(act) > avail) gr->first++;
        // No empty space at the end when tabs were closed.
        while (gr->first > 0 && endOf(n - 1) + w[(size_t)(gr->first - 1)] + gap <= avail) gr->first--;
    } else {
        gr->first = 0;
    }
    int x = 0;
    for (int i = 0; i < n; i++) {
        if (i < gr->first || x >= avail) continue;  // scrolled out of the row
        DockPanel* p = vis[(size_t)i];
        const bool active = p == front, hot = p == gr->hot;
        const int tw = std::min(w[(size_t)i], avail - x);
        const RECT r = {x, 0, x + tw, H};
        if (active) fillRect(dc, r.left, r.top, r.right, r.bottom, g.pal.bg);
        else if (hot) fillRect(dc, r.left, r.top, r.right, r.bottom - edgeW(), g.pal.hot);
        // The line on the tab in front: in the accent where the keyboard is, quiet elsewhere.
        if (active) fillRect(dc, r.left, r.top, r.right, r.top + dockPx(2), focused ? g.pal.accent : g.pal.ctlBorder);
        RECT tr = {r.left + pad, 0, r.right - xpad - xw, H};
        const int iw = dockPx(12), igap = dockPx(5);
        if (busyTab[(size_t)i]) tr.right -= iw + igap;
        if (p->doc && tr.right - tr.left > fic + ficGap) {  // a file: the icon it has everywhere, with its state in source control
            const RECT ib = {tr.left, (H - fic) / 2, tr.left + fic, (H - fic) / 2 + fic};
            drawFileIcon(dc, ib, p->doc->path, docMark(p->doc));
            tr.left += fic + ficGap;
        } else if (!p->doc && panelIcon(p->id) != UI_NONE && tr.right - tr.left > fic + ficGap) {  // a panel: its icon
            const RECT ib = {tr.left, (H - fic) / 2, tr.left + fic, (H - fic) / 2 + fic};
            drawUiIcon(dc, ib, panelIcon(p->id), active ? g.pal.fg : g.pal.faceDim);
            tr.left += fic + ficGap;
        }
        const std::wstring& title = titles[(size_t)i];
        SetTextColor(dc, active ? g.pal.fg : g.pal.faceDim);
        DrawTextW(dc, title.c_str(), (int)title.size(), &tr, DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX | DT_END_ELLIPSIS);
        if (busyTab[(size_t)i]) {
            // A command running in this file's terminal: a small terminal window with ">_" after the name.
            RECT m = tr;
            DrawTextW(dc, title.c_str(), (int)title.size(), &m, DT_LEFT | DT_SINGLELINE | DT_NOPREFIX | DT_END_ELLIPSIS | DT_CALCRECT);
            const int ix = std::min<int>(m.right, tr.right) + igap, iy = (H - iw) / 2, one = std::max(1, dockPx(1));
            const COLORREF ac = g.pal.accent;
            fillRect(dc, ix, iy, ix + iw, iy + one, ac);
            fillRect(dc, ix, iy + iw - one, ix + iw, iy + iw, ac);
            fillRect(dc, ix, iy, ix + one, iy + iw, ac);
            fillRect(dc, ix + iw - one, iy, ix + iw, iy + iw, ac);
            const int k = std::max(1, iw / 6);
            for (int d = 0; d < k + 1; d++) {  // ">"
                fillRect(dc, ix + 2 * one + d, iy + 2 * one + d, ix + 3 * one + d, iy + 3 * one + d, ac);
                fillRect(dc, ix + 2 * one + d, iy + iw - 4 * one - d, ix + 3 * one + d, iy + iw - 3 * one - d, ac);
            }
            fillRect(dc, ix + iw / 2, iy + iw - 4 * one, ix + iw - 2 * one, iy + iw - 3 * one, ac);  // "_"
        }
        // Close button: shown on the tab in front and the one under the mouse.
        const RECT xr = {r.right - xpad - xw, (H - xw) / 2, r.right - xpad, (H - xw) / 2 + xw};
        if (active || hot) {
            const bool xhot = hot && gr->hotClose, xheld = gr->pressClose == p && xhot;
            drawGhostButton(dc, xr, xheld ? BTN_PRESSED : xhot ? BTN_HOT : BTN_NORMAL, g.pal);
            drawGlyph(dc, glyphBox(xr), GLYPH_CLOSE, xhot ? g.pal.faceText : g.pal.faceDim, 0, false);
        }
        gr->tabRc.push_back(r);
        gr->tabCloseRc.push_back(xr);
        gr->tabPanels.push_back(p);
        x += tw + gap;
    }
    // The list of all tabs, when they do not fit.
    if (!IsRectEmpty(&gr->listRc)) {
        RECT lr = gr->listRc;
        InflateRect(&lr, -dockPx(4), -dockPx(4));
        drawGhostButton(dc, lr, gr->listHot ? BTN_HOT : BTN_NORMAL, g.pal);
        drawGlyph(dc, glyphBox(lr), GLYPH_DOWN, gr->listHot ? g.pal.faceText : g.pal.faceDim, 0, false);
    }
    SelectObject(dc, of);
    BitBlt(wdc, 0, 0, rc.right, H, dc, 0, 0, SRCCOPY);
    SelectObject(dc, ob);
    DeleteObject(bmp);
    DeleteDC(dc);
    // Below the row: whatever the panel's windows leave uncovered.
    fillRect(wdc, 0, H, rc.right, rc.bottom, g.pal.bg);
    EndPaint(gr->wnd, &ps);
}

// The tab at a point of the row (as last painted); null on its empty part.
DockPanel* groupTabAt(DockGroup* gr, POINT pt, bool* onClose) {
    for (size_t i = 0; i < gr->tabRc.size(); i++)
        if (PtInRect(&gr->tabRc[i], pt)) {
            if (onClose) *onClose = PtInRect(&gr->tabCloseRc[i], pt) != 0;
            return gr->tabPanels[i];
        }
    if (onClose) *onClose = false;
    return nullptr;
}

// The ▾ at the end of a full tab row: every tab of the group, the one in front ticked.
void groupList(DockGroup* gr) {
    const std::vector<DockPanel*> vis = wantedPanels(gr);
    DockPanel* front = activePanel(gr);
    HMENU m = CreatePopupMenu();
    for (size_t i = 0; i < vis.size(); i++) {
        std::wstring label = vis[i]->title();
        if (vis[i]->doc && !vis[i]->doc->path.empty()) label += L"\t" + parentFolder(vis[i]->doc->path);
        std::wstring safe;
        for (wchar_t c : label) {
            if (c == L'&') safe += L'&';
            safe += c;
        }
        AppendMenuW(m, MF_STRING | (vis[i] == front ? MF_CHECKED : 0), (UINT)(i + 1), safe.c_str());
    }
    POINT pt = {gr->listRc.right, gr->listRc.bottom};
    ClientToScreen(gr->wnd, &pt);
    const UINT cmd = (UINT)trackMenu(m, TPM_RETURNCMD | TPM_RIGHTALIGN | TPM_TOPALIGN | TPM_NONOTIFY, pt.x, pt.y, g.frame, nullptr);
    DestroyMenu(m);
    if (cmd >= 1 && cmd <= vis.size()) dockShowPanel(vis[cmd - 1]);
}

void floatGroupNow(DockGroup* gr);

// Right-click on the tab of a built-in panel.
void panelTabMenu(DockGroup* gr, DockPanel* p, POINT screen) {
    HMENU m = CreatePopupMenu();
    AppendMenuW(m, MF_STRING, 1, L"&Close");
    AppendMenuW(m, MF_STRING, 2, L"&Float");
    const UINT cmd = (UINT)trackMenu(m, TPM_RETURNCMD | TPM_RIGHTBUTTON | TPM_NONOTIFY, screen.x, screen.y, g.frame, nullptr);
    DestroyMenu(m);
    if (cmd == 1) {
        if (p->close) p->close();
    } else if (cmd == 2) {
        if (p->group == gr) {
            dockShowPanel(p);
            floatGroupNow(gr);
        }
    }
}

// ---- dragging tabs, groups and floating windows, with the dock guides

struct DockDrag {
    DockGroup* src = nullptr;   // the group whose tab row was pressed
    DockPanel* tab = nullptr;   // the tab pressed (null: the empty part of the row, which is the whole group)
    DockRoot* root = nullptr;   // the floating window being moved (once the drag is on, or pressed on its title bar)
    HWND capture = nullptr;
    POINT start = {};           // screen
    POINT grab = {};            // where it is held: in the group at first, in the floating window once it moves
    bool active = false;
    int kind = 0;               // target: 0 none, 1 an edge of a window, 2 a group's tabs, 3 a side of a group, 5 an empty window
    int side = 0;
    DockRoot* targetRoot = nullptr;
    DockGroup* target = nullptr;
    RECT preview = {};          // screen
    int hotGuide = -1;
    HWND overlay = nullptr;
    bool sliding = false;       // a tab is being moved along its own row (it changes place among the tabs)
};
DockDrag g_dd;
bool g_ddReparenting = false;  // capture moves while a group changes windows

// A tab held and moved along its row: it takes the place of the tab under
// the mouse once the mouse is far enough over it that, moved, it would still
// be under the mouse (no going back and forth between tabs of other widths).
void dockSlideTab(DockGroup* gr, DockPanel* p, int x) {
    int from = -1, to = -1;
    for (size_t i = 0; i < gr->tabPanels.size(); i++) {
        if (gr->tabPanels[i] == p) from = (int)i;
        if (x >= gr->tabRc[i].left && x < gr->tabRc[i].right) to = (int)i;
    }
    if (from < 0 || to < 0 || from == to) return;
    const RECT& pr = gr->tabRc[(size_t)from];
    const RECT& tr = gr->tabRc[(size_t)to];
    const int pw = pr.right - pr.left;
    if (to > from ? x < tr.right - pw : x >= tr.left + pw) return;
    DockPanel* t = gr->tabPanels[(size_t)to];
    DockPanel* front = activePanel(gr);
    auto at = std::find(gr->panels.begin(), gr->panels.end(), p);
    if (at == gr->panels.end()) return;
    gr->panels.erase(at);
    auto ta = std::find(gr->panels.begin(), gr->panels.end(), t);
    if (ta == gr->panels.end()) {
        gr->panels.push_back(p);
    } else {
        gr->panels.insert(to > from ? ta + 1 : ta, p);
    }
    for (size_t i = 0; i < gr->panels.size(); i++)
        if (gr->panels[i] == front) gr->active = (int)i;
    // (The tabs' places are measured as the row is drawn: drawn now, the next move sees where they are.)
    InvalidateRect(gr->wnd, nullptr, FALSE);
    dxui::drawNow(GetAncestor(gr->wnd, GA_ROOT));
    dockNoteChange();
}

void dragReset() {
    const HWND ov = g_dd.overlay;
    g_dd = DockDrag();
    g_dd.overlay = ov;
}

struct Guide {
    RECT rc;  // screen
    int kind, side;
    DockGroup* gr;
    int icon;  // 0..3 a side, 4 tabs
};

// The window of ours under a point, the one being dragged aside; front to back.
DockRoot* rootUnder(POINT pt, const DockRoot* except) {
    for (HWND w = GetTopWindow(nullptr); w; w = GetWindow(w, GW_HWNDNEXT)) {
        if (!IsWindowVisible(w) || IsIconic(w)) continue;
        DockRoot* r = rootOfHost(w);
        if (!r || r == except) continue;
        RECT wr;
        GetWindowRect(w, &wr);
        if (PtInRect(&wr, pt)) return r;
    }
    return nullptr;
}

std::vector<Guide> dockGuides(DockRoot* over, POINT pt) {
    std::vector<Guide> v;
    RECT a = over->area;
    MapWindowPoints(over->host, nullptr, (POINT*)&a, 2);
    const int G = dockPx(30), m = dockPx(12);
    const int cx = (a.left + a.right) / 2, cy = (a.top + a.bottom) / 2;
    if (!over->node || !nodeVisible(over->node.get())) {  // nothing in it yet: it takes all of it
        v.push_back({{cx - G / 2, cy - G / 2, cx + G / 2, cy + G / 2}, 5, 0, nullptr, 4});
        return v;
    }
    // The edges of the whole window.
    v.push_back({{a.left + m, cy - G / 2, a.left + m + G, cy + G / 2}, 1, DS_LEFT, nullptr, DS_LEFT});
    v.push_back({{a.right - m - G, cy - G / 2, a.right - m, cy + G / 2}, 1, DS_RIGHT, nullptr, DS_RIGHT});
    v.push_back({{cx - G / 2, a.top + m, cx + G / 2, a.top + m + G}, 1, DS_TOP, nullptr, DS_TOP});
    v.push_back({{cx - G / 2, a.bottom - m - G, cx + G / 2, a.bottom - m}, 1, DS_BOTTOM, nullptr, DS_BOTTOM});
    // The group under the mouse: as one more tab of it, or on one of its four sides.
    DockGroup* under = nullptr;
    eachGroup(over->node.get(), [&](DockGroup* gr) {
        RECT r;
        if (IsWindowVisible(gr->wnd) && GetWindowRect(gr->wnd, &r) && PtInRect(&r, pt)) under = gr;
    });
    if (under) {
        RECT r;
        GetWindowRect(under->wnd, &r);
        const int gx = (r.left + r.right) / 2, gy = (r.top + r.bottom) / 2, d = G + dockPx(4);
        v.push_back({{gx - G / 2, gy - G / 2, gx + G / 2, gy + G / 2}, 2, 0, under, 4});
        v.push_back({{gx - d - G / 2, gy - G / 2, gx - d + G / 2, gy + G / 2}, 3, DS_LEFT, under, DS_LEFT});
        v.push_back({{gx + d - G / 2, gy - G / 2, gx + d + G / 2, gy + G / 2}, 3, DS_RIGHT, under, DS_RIGHT});
        v.push_back({{gx - G / 2, gy - d - G / 2, gx + G / 2, gy - d + G / 2}, 3, DS_TOP, under, DS_TOP});
        v.push_back({{gx - G / 2, gy + d - G / 2, gx + G / 2, gy + d + G / 2}, 3, DS_BOTTOM, under, DS_BOTTOM});
    }
    return v;
}

// Where what is dragged would land.
RECT previewFor(DockRoot* over, const Guide& gd) {
    RECT a = over->area;
    MapWindowPoints(over->host, nullptr, (POINT*)&a, 2);
    if (gd.kind == 5) return a;
    RECT r = a;
    if (gd.kind != 1 && gd.gr) GetWindowRect(gd.gr->wnd, &r);
    if (gd.kind == 2) return r;
    const int w = r.right - r.left, h = r.bottom - r.top;
    const double f = gd.kind == 1 ? 0.25 : 0.5;
    switch (gd.side) {
    case DS_LEFT: return {r.left, r.top, r.left + (int)(w * f), r.bottom};
    case DS_RIGHT: return {r.right - (int)(w * f), r.top, r.right, r.bottom};
    case DS_TOP: return {r.left, r.top, r.right, r.top + (int)(h * f)};
    default: return {r.left, r.bottom - (int)(h * f), r.right, r.bottom};
    }
}

// The guides and the preview, drawn into a see-through window over the window they belong to.
void paintOverlay(DockRoot* over, const std::vector<Guide>& guides) {
    if (!g_dd.overlay) return;
    if (!over || !over->host) {
        ShowWindow(g_dd.overlay, SW_HIDE);
        return;
    }
    RECT fr;
    GetWindowRect(over->host, &fr);
    const int W = fr.right - fr.left, H = fr.bottom - fr.top;
    if (W <= 0 || H <= 0) return;
    // A see-through window over the target, its picture drawn by the renderer
    // and shown by DirectComposition (gfx::targetSeeThrough).
    static gfx::Target* target = nullptr;
    static HWND targetOf = nullptr;
    if (targetOf != g_dd.overlay) {
        if (target) gfx::release(target);
        target = nullptr;
        targetOf = g_dd.overlay;
    }
    SetWindowPos(g_dd.overlay, HWND_TOP, fr.left, fr.top, W, H, SWP_NOACTIVATE);
    if (!target) target = gfx::targetSeeThrough(g_dd.overlay, W, H);
    else gfx::resize(target, W, H);
    if (!target) return;
    gfx::DrawList L;
    auto fill = [&](RECT r, COLORREF c, int alpha) {  // screen rect
        OffsetRect(&r, -fr.left, -fr.top);
        if (r.right <= r.left || r.bottom <= r.top) return;
        L.rect((float)r.left, (float)r.top, (float)(r.right - r.left), (float)(r.bottom - r.top), c, (float)alpha / 255.0f);
    };
    if (g_dd.kind) {
        RECT p = g_dd.preview;
        const int b = dockPx(2);
        RECT inner = p;
        InflateRect(&inner, -b, -b);
        fill(inner, g.pal.accent, 70);
        fill({p.left, p.top, p.right, p.top + b}, g.pal.accent, 220);
        fill({p.left, p.bottom - b, p.right, p.bottom}, g.pal.accent, 220);
        fill({p.left, p.top + b, p.left + b, p.bottom - b}, g.pal.accent, 220);
        fill({p.right - b, p.top + b, p.right, p.bottom - b}, g.pal.accent, 220);
    }
    const int one = std::max(1, dockPx(1));
    for (size_t i = 0; i < guides.size(); i++) {
        const Guide& gd = guides[i];
        const bool hot = (int)i == g_dd.hotGuide;
        RECT r = gd.rc;
        fill(r, g.pal.ctlBorder, 255);
        InflateRect(&r, -one, -one);
        fill(r, hot ? g.pal.hot : g.pal.face, 255);
        // A small window with the part it docks to filled in.
        RECT w = r;
        InflateRect(&w, -dockPx(6), -dockPx(6));
        fill(w, g.pal.faceText, 255);
        RECT in = w;
        InflateRect(&in, -one, -one);
        fill(in, g.pal.bg, 255);
        const int q = std::max(3, (int)(w.right - w.left) / 3);
        RECT part = in;
        switch (gd.icon) {
        case DS_LEFT: part.right = part.left + q; break;
        case DS_RIGHT: part.left = part.right - q; break;
        case DS_TOP: part.bottom = part.top + q; break;
        case DS_BOTTOM: part.top = part.bottom - q; break;
        default: InflateRect(&part, -dockPx(3), -dockPx(3)); break;
        }
        fill(part, g.pal.accent, 255);
    }
    gfx::render(target, L, RGB(0, 0, 0), false);
    if (!IsWindowVisible(g_dd.overlay)) ShowWindow(g_dd.overlay, SW_SHOWNA);
}

bool fdPanelAt(POINT scr);

// A file's tab torn out and held over a panel that takes files (Changelists,
// Workspace Files, the terminal, the folder view, History): it goes back to its
// group, and what goes on is a drag of the file (see fileDragRun).
bool dragToFileDrag(POINT scr) {
    DockPanel* p = g_dd.tab;
    DockGroup* back = g_dd.src;
    DockRoot* fr = g_dd.root;
    if (!p || !p->doc || p->doc->path.empty() || !back || !fr || fr == &D.main || p->group == back) return false;
    const std::vector<DockGroup*> all = allGroups();
    if (std::find(all.begin(), all.end(), back) == all.end()) return false;
    if (!p->group || rootOf(p->group->node) != fr || !fdPanelAt(scr)) return false;
    g_ddReparenting = true;
    detachPanel(p, true);
    attachPanel(p, back);
    for (size_t i = 0; i < back->panels.size(); i++)
        if (back->panels[i] == p) back->active = (int)i;
    destroyRoot(fr);
    if (p->doc == g.d) docCurrent(nullptr);
    layoutFrame();
    g_ddReparenting = false;
    const HWND cap = g_dd.capture;
    g_dd.capture = nullptr;  // (so that losing the mouse does not end a drag that is over)
    if (g_dd.overlay) ShowWindow(g_dd.overlay, SW_HIDE);
    dragReset();
    if (cap && GetCapture() == cap) ReleaseCapture();
    fileDragStart(back->wnd, std::vector<std::wstring>(1, p->doc->path), std::vector<std::pair<int, int>>(), false);
    return true;
}

void dragMove(POINT scr) {
    DockRoot* r = g_dd.root;
    if (!r || !r->host) return;
    if (dragToFileDrag(scr)) return;
    RECT wr;
    GetWindowRect(r->host, &wr);
    // Keep the point that was grabbed under the mouse. It is measured from the
    // top left of the content, which sits this far inside the window.
    POINT org = {0, 0};
    ClientToScreen(r->host, &org);
    SetWindowPos(r->host, nullptr, scr.x - g_dd.grab.x + (wr.left - org.x), scr.y - g_dd.grab.y + (wr.top - org.y), 0, 0,
                 SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE);
    DockRoot* over = rootUnder(scr, r);
    std::vector<Guide> guides;
    if (over) guides = dockGuides(over, scr);
    int hot = -1;
    for (size_t i = 0; i < guides.size(); i++)
        if (PtInRect(&guides[i].rc, scr)) hot = (int)i;
    g_dd.hotGuide = hot;
    g_dd.kind = hot >= 0 ? guides[(size_t)hot].kind : 0;
    g_dd.targetRoot = over;
    g_dd.target = nullptr;
    if (hot >= 0) {
        g_dd.side = guides[(size_t)hot].side;
        g_dd.target = guides[(size_t)hot].gr;
        g_dd.preview = previewFor(over, guides[(size_t)hot]);
    }
    paintOverlay(over, guides);
}

// The drag passed the threshold: what is dragged floats in a window that
// follows the mouse, and the guides appear.
void dragBegin(POINT scr) {
    if (!g_dd.root) {
        DockGroup* gr = g_dd.src;
        if (!gr || !gr->node) return;
        DockRoot* from = rootOf(gr->node);
        const bool tear = g_dd.tab && wantedPanels(gr).size() > 1;
        if (!tear && from && from != &D.main && from->node.get() == gr->node) {
            // All there is in its floating window: the window only starts to move.
            MapWindowPoints(gr->wnd, from->host, &g_dd.grab, 1);
            g_dd.root = from;
        } else {
            RECT cur;
            GetWindowRect(gr->wnd, &cur);
            const int w = std::clamp((int)(cur.right - cur.left), dockPx(260), dockPx(900)),
                      h = std::clamp((int)(cur.bottom - cur.top), dockPx(180), dockPx(600));
            g_dd.grab.x = std::min<LONG>(g_dd.grab.x, tear ? w / 2 : w - dockPx(40));
            g_dd.grab.y = floatCapH() / 2;  // the new window is held by its title bar (the top of its client area)
            RECT adj = {0, 0, w, h};
            AdjustWindowRectEx(&adj, kFloatStyle, FALSE, kFloatEx);
            RECT fr = {scr.x - g_dd.grab.x + adj.left, scr.y - g_dd.grab.y, 0, 0};
            fr.right = fr.left + (adj.right - adj.left);
            fr.bottom = fr.top + (adj.bottom - adj.top);
            g_ddReparenting = true;
            DockRoot* nr = newFloat(fr);
            if (tear) {
                // A tab torn out of its group: a group of its own.
                DockPanel* p = g_dd.tab;
                std::unique_ptr<DockNode> leaf = newLeaf(nr->host);
                DockGroup* ng = leaf->group.get();
                detachPanel(p);
                attachPanel(p, ng);
                nr->node = std::move(leaf);
                if (p->doc && p->doc == g.d) docCurrent(nullptr);
            } else {
                std::unique_ptr<DockNode> leaf = takeNode(gr->node);
                if (leaf) {
                    adoptNode(nr, leaf.get());
                    nr->node = std::move(leaf);
                }
                dropRootIfEmpty(from);
            }
            g_dd.root = nr;
            layoutFrame();
            g_ddReparenting = false;
        }
    }
    g_dd.active = true;
    if (!g_dd.overlay)
    {
        g_dd.overlay = CreateWindowExW(WS_EX_NOREDIRECTIONBITMAP | WS_EX_TRANSPARENT | WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW, kDockOverlayClass,
                                       L"", WS_POPUP, 0, 0, 0, 0, g.frame, nullptr, g.inst, nullptr);
        if (g_dd.overlay) dxui::leaveAlone(g_dd.overlay, true);  // (drawn by paintOverlay alone)
    }
    if (g_dd.capture) SetCapture(g_dd.capture);
    dragMove(scr);
}

// Everything of a subtree becomes tabs of `dst`; `front`, if it is among them, ends up in front.
void mergeInto(DockGroup* dst, std::unique_ptr<DockNode> n, DockPanel* front) {
    std::vector<DockPanel*> moving;
    eachGroup(n.get(), [&](DockGroup* gr) {
        for (DockPanel* p : gr->panels) moving.push_back(p);
        gr->panels.clear();
    });
    for (DockPanel* p : moving) {
        p->group = nullptr;
        attachPanel(p, dst);
    }
    for (size_t i = 0; i < dst->panels.size(); i++)
        if (dst->panels[i] == front) dst->active = (int)i;
    freeNode(std::move(n));
}

void dragEnd(bool drop) {
    if (g_dd.overlay) ShowWindow(g_dd.overlay, SW_HIDE);
    const DockDrag dd = g_dd;
    dragReset();
    if (!dd.active) return;
    DockRoot* src = dd.root;
    // (The windows are the ones the last move saw: nothing was closed in between.)
    if (drop && dd.kind && src && src->node && dd.targetRoot && dd.targetRoot != src) {
        DockPanel* front = nullptr;  // what the user had hold of stays in front
        eachGroup(src->node.get(), [&](DockGroup* gr) {
            if (!front) front = activePanel(gr);
        });
        std::unique_ptr<DockNode> n = std::move(src->node);
        n->parent = nullptr;
        if (dd.kind == 2 && dd.target) mergeInto(dd.target, std::move(n), front);
        else if (dd.kind == 3 && dd.target) insertBeside(dd.target->node, dd.side, std::move(n));
        else if (dd.kind == 1) insertAtEdge(dd.targetRoot, dd.side, std::move(n));
        else insertAtEdge(dd.targetRoot, DS_LEFT, std::move(n), 0.5);
        destroyRoot(src);
        layoutFrame();
        if (front && front->group) dockShowPanel(front);
    } else if (src && src->host) {
        GetWindowRect(src->host, &src->floatRect);
        if (DockGroup* gr = firstVisibleGroup(src)) {  // dropped where it floats: it is used there
            SetForegroundWindow(src->host);
            if (DockPanel* p = activePanel(gr)) dockShowPanel(p);
        }
    }
    layoutFrame();
    saveDock();
}

// Floats a docked group where it is (double click on the empty part of its tab row).
void floatGroupNow(DockGroup* gr) {
    DockRoot* from = rootOf(gr->node);
    if (!from || (from != &D.main && from->node.get() == gr->node)) return;  // floats alone already
    RECT r;
    GetWindowRect(gr->wnd, &r);
    OffsetRect(&r, dockPx(40), dockPx(40));
    AdjustWindowRectEx(&r, kFloatStyle, FALSE, kFloatEx);
    DockPanel* front = activePanel(gr);
    DockRoot* nr = newFloat(r);
    std::unique_ptr<DockNode> leaf = takeNode(gr->node);
    if (leaf) {
        adoptNode(nr, leaf.get());
        nr->node = std::move(leaf);
    }
    dropRootIfEmpty(from);
    layoutFrame();
    SetForegroundWindow(nr->host);
    if (front && front->group) dockShowPanel(front);
    saveDock();
}

LRESULT CALLBACK dockGroupProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {
    DockGroup* gr = (DockGroup*)GetWindowLongPtrW(hwnd, GWLP_USERDATA);
    switch (msg) {
    // What the panels' controls tell their parent goes to the editor's window, as before.
    case WM_NOTIFY:
    case WM_COMMAND:
    case WM_CTLCOLOREDIT:
    case WM_CTLCOLORSTATIC:
    case WM_CTLCOLORLISTBOX:
        return SendMessageW(g.frame, msg, wp, lp);
    case WM_ERASEBKGND: return 1;
    case WM_PAINT:
        if (gr) paintGroup(gr);
        else ValidateRect(hwnd, nullptr);
        return 0;
    case WM_SIZE:
        if (gr) groupLayout(gr);
        return 0;
    case WM_MOUSEMOVE: {
        if (!gr) return 0;
        POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
        if (g_dd.capture == hwnd && (wp & MK_LBUTTON)) {
            POINT scr = pt;
            ClientToScreen(hwnd, &scr);
            if (!g_dd.active) {
                // A tab moved along its row changes place among the tabs; out of the row (up or
                // down, or past either end) it is torn out, and the guides show where it can go.
                RECT cr;
                GetClientRect(hwnd, &cr);
                const int slack = dockPx(14);
                const bool canSlide = g_dd.tab && g_dd.src == gr && wantedPanels(gr).size() > 1;
                const bool inRow = pt.y >= -slack && pt.y < groupTabH(gr) + slack && pt.x >= 0 && pt.x < cr.right;
                if (canSlide && inRow) {
                    if (g_dd.sliding || std::abs(scr.x - g_dd.start.x) >= GetSystemMetrics(SM_CXDRAG) * 2) {
                        g_dd.sliding = true;
                        dockSlideTab(gr, g_dd.tab, pt.x);
                    }
                } else if (g_dd.sliding || std::abs(scr.x - g_dd.start.x) >= GetSystemMetrics(SM_CXDRAG) * 2 ||
                           std::abs(scr.y - g_dd.start.y) >= GetSystemMetrics(SM_CYDRAG) * 2) {
                    g_dd.sliding = false;
                    dragBegin(scr);
                }
            } else {
                dragMove(scr);
            }
            return 0;
        }
        bool onX = false;
        DockPanel* hot = groupTabAt(gr, pt, &onX);
        const bool list = PtInRect(&gr->listRc, pt) != 0;
        if (hot != gr->hot || onX != gr->hotClose || list != gr->listHot) {
            gr->hot = hot;
            gr->hotClose = onX;
            gr->listHot = list;
            InvalidateRect(hwnd, nullptr, FALSE);
            TRACKMOUSEEVENT tme = {sizeof(tme), TME_LEAVE, hwnd, 0};
            TrackMouseEvent(&tme);
        }
        return 0;
    }
    case WM_MOUSELEAVE:
        if (gr && (gr->hot || gr->listHot)) {
            gr->hot = nullptr;
            gr->hotClose = gr->listHot = false;
            InvalidateRect(hwnd, nullptr, FALSE);
        }
        return 0;
    case WM_LBUTTONDOWN: {
        if (!gr) return 0;
        POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
        if (pt.y >= groupTabH(gr)) return 0;
        if (PtInRect(&gr->listRc, pt)) {
            groupList(gr);
            return 0;
        }
        bool onX = false;
        DockPanel* tab = groupTabAt(gr, pt, &onX);
        if (tab && onX) {  // the ×: closes when the button comes up on it
            gr->pressClose = tab;
            SetCapture(hwnd);
            InvalidateRect(hwnd, nullptr, FALSE);
            return 0;
        }
        // A tab comes to the front; the empty part of the row stands for the group.
        if (tab) dockShowPanel(tab);
        else groupFocus(gr);
        if (!IsWindow(hwnd) || (DockGroup*)GetWindowLongPtrW(hwnd, GWLP_USERDATA) != gr) return 0;
        // And either may be the start of a drag.
        dragReset();
        g_dd.src = gr;
        g_dd.tab = tab;
        g_dd.capture = hwnd;
        GetCursorPos(&g_dd.start);
        g_dd.grab = pt;
        SetCapture(hwnd);
        return 0;
    }
    case WM_LBUTTONUP: {
        if (gr && gr->pressClose) {
            DockPanel* p = gr->pressClose;
            gr->pressClose = nullptr;
            POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
            bool onX = false;
            const bool same = groupTabAt(gr, pt, &onX) == p && onX;
            ReleaseCapture();
            InvalidateRect(hwnd, nullptr, FALSE);
            if (same && p->close) p->close();  // (the group may be gone after this)
            return 0;
        }
        if (g_dd.capture == hwnd) {
            g_dd.capture = nullptr;
            ReleaseCapture();
            dragEnd(true);
        }
        return 0;
    }
    case WM_CAPTURECHANGED:
        if (gr && gr->pressClose && (HWND)lp != hwnd) {
            gr->pressClose = nullptr;
            InvalidateRect(hwnd, nullptr, FALSE);
        }
        if (g_dd.capture == hwnd && (HWND)lp != hwnd && !g_ddReparenting) {
            g_dd.capture = nullptr;
            dragEnd(true);
        }
        return 0;
    case WM_MBUTTONUP: {  // middle click on a tab closes it
        if (!gr) return 0;
        POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
        if (DockPanel* p = groupTabAt(gr, pt, nullptr))
            if (p->close) p->close();
        return 0;
    }
    case WM_RBUTTONUP: {
        if (!gr) return 0;
        POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
        if (pt.y >= groupTabH(gr)) return 0;
        POINT sp = pt;
        ClientToScreen(hwnd, &sp);
        DockPanel* p = groupTabAt(gr, pt, nullptr);
        if (p && p->doc) showTabMenu(tabIndex(p->doc), sp);
        else if (p) panelTabMenu(gr, p, sp);
        else if (groupTabH(gr) >= stripH()) showTabMenu(-1, sp);  // the empty part of a row of files
        return 0;
    }
    case WM_LBUTTONDBLCLK: {
        if (!gr) return 0;
        POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
        if (pt.y < groupTabH(gr) && !groupTabAt(gr, pt, nullptr) && !PtInRect(&gr->listRc, pt)) floatGroupNow(gr);
        return 0;
    }
    case WM_KEYDOWN:
        if (wp == VK_ESCAPE && g_dd.active) {  // cancel: it stays where it floats now
            g_dd.kind = 0;
            ReleaseCapture();
        }
        return 0;
    }
    return DefWindowProcW(hwnd, msg, wp, lp);
}

// A floating window: an ordinary window around a tree of groups. We move it
// ourselves when it is dragged by its title bar, so that it can be dropped on
// a dock guide.
int frameBorder(HWND hwnd);

// A floating window's title bar is the app's, as the main window's is
// (Windows keeps the frame: resize borders, shadow, snapping): its name and a
// close button, in the top `floatCapH` of the client area.
int floatCapH() { return MulDiv(30, g.dpi, 96); }

RECT floatCloseRect(HWND h) {
    RECT rc;
    GetClientRect(h, &rc);
    return {rc.right - MulDiv(46, g.dpi, 96), 0, rc.right, floatCapH()};
}

void paintFloatCaption(HWND hwnd, HDC dc) {
    RECT rc;
    GetClientRect(hwnd, &rc);
    const int H = floatCapH();
    fillRect(dc, rc.left, rc.top, rc.right, rc.bottom, g.pal.face);
    const bool active = GetActiveWindow() == hwnd;
    const RECT cb = floatCloseRect(hwnd);
    const bool hot = GetPropW(hwnd, L"jnCapHot") != nullptr, press = GetPropW(hwnd, L"jnCapPress") != nullptr;
    if (hot) fillRect(dc, cb.left, cb.top, cb.right, cb.bottom, press ? RGB(241, 112, 122) : RGB(232, 17, 35));
    const int gs = MulDiv(16, g.dpi, 96);
    const RECT gb = {(cb.left + cb.right - gs) / 2, (cb.top + cb.bottom - gs) / 2, (cb.left + cb.right - gs) / 2 + gs,
                     (cb.top + cb.bottom - gs) / 2 + gs};
    const COLORREF ink = hot ? RGB(255, 255, 255) : active ? g.pal.faceText : g.pal.faceDim;
    drawGlyph(dc, gb, GLYPH_CLOSE, ink, ink, false);
    wchar_t t[300] = L"";
    GetWindowTextW(hwnd, t, 300);
    HGDIOBJ of = SelectObject(dc, g.uiFont);
    SetBkMode(dc, TRANSPARENT);
    SetTextColor(dc, active ? g.pal.faceText : g.pal.faceDim);
    RECT tr = {MulDiv(12, g.dpi, 96), 0, cb.left - MulDiv(8, g.dpi, 96), H};
    DrawTextW(dc, t, -1, &tr, DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_END_ELLIPSIS | DT_NOPREFIX);
    SelectObject(dc, of);
}

LRESULT CALLBACK dockFloatProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {
    DockRoot* root = (DockRoot*)GetWindowLongPtrW(hwnd, GWLP_USERDATA);
    switch (msg) {
    case WM_NCCALCSIZE:
        if (wp) {  // the client area takes the caption; the other three borders stay for resizing
            RECT& r = ((NCCALCSIZE_PARAMS*)lp)->rgrc[0];
            const int b = frameBorder(hwnd);
            r.left += b;
            r.right -= b;
            r.bottom -= b;
            if (IsZoomed(hwnd)) r.top += b;
            return 0;
        }
        break;
    case WM_NCACTIVATE:
        InvalidateRect(hwnd, nullptr, FALSE);
        return DefWindowProcW(hwnd, msg, wp, -1);  // (-1: Windows draws no caption)
    case WM_SETTEXT: {
        const LRESULT r = DefWindowProcW(hwnd, msg, wp, lp);
        InvalidateRect(hwnd, nullptr, FALSE);
        return r;
    }
    case WM_NCHITTEST: {
        const LRESULT hit = DefWindowProcW(hwnd, msg, wp, lp);
        if (hit != HTCLIENT) return hit;
        POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
        ScreenToClient(hwnd, &pt);
        RECT rc;
        GetClientRect(hwnd, &rc);
        const int b = frameBorder(hwnd);
        if (!IsZoomed(hwnd) && pt.y < b) return pt.x < 2 * b ? HTTOPLEFT : pt.x >= rc.right - 2 * b ? HTTOPRIGHT : HTTOP;
        if (pt.y >= floatCapH()) return HTCLIENT;
        const RECT cb = floatCloseRect(hwnd);
        return PtInRect(&cb, pt) ? HTCLOSE : HTCAPTION;
    }
    case WM_NCMOUSEMOVE: {
        const bool hot = wp == HTCLOSE, was = GetPropW(hwnd, L"jnCapHot") != nullptr;
        if (hot != was) {
            if (hot) SetPropW(hwnd, L"jnCapHot", (HANDLE)1);
            else RemovePropW(hwnd, L"jnCapHot");
            InvalidateRect(hwnd, nullptr, FALSE);
        }
        TRACKMOUSEEVENT tme = {sizeof(tme), TME_LEAVE | TME_NONCLIENT, hwnd, 0};
        TrackMouseEvent(&tme);
        if (hot) return 0;
        break;
    }
    case WM_NCMOUSELEAVE:
        if (GetPropW(hwnd, L"jnCapHot") || GetPropW(hwnd, L"jnCapPress")) {
            RemovePropW(hwnd, L"jnCapHot");
            RemovePropW(hwnd, L"jnCapPress");
            InvalidateRect(hwnd, nullptr, FALSE);
        }
        break;
    case WM_NCLBUTTONDBLCLK:
        if (wp == HTCLOSE) return 0;
        break;
    case WM_NCLBUTTONUP:
        if (wp == HTCLOSE) {
            const bool pressed = GetPropW(hwnd, L"jnCapPress") != nullptr;
            RemovePropW(hwnd, L"jnCapPress");
            InvalidateRect(hwnd, nullptr, FALSE);
            if (pressed) PostMessageW(hwnd, WM_SYSCOMMAND, SC_CLOSE, 0);
            return 0;
        }
        break;
    case WM_NOTIFY:
    case WM_COMMAND:
    case WM_DROPFILES: return SendMessageW(g.frame, msg, wp, lp);
    case WM_ERASEBKGND: return 1;
    case WM_PAINT: {  // the title bar (the groups and dividers cover the rest)
        PAINTSTRUCT ps;
        HDC dc = BeginPaint(hwnd, &ps);
        paintFloatCaption(hwnd, dc);
        EndPaint(hwnd, &ps);
        return 0;
    }
    case WM_GETMINMAXINFO: {
        MINMAXINFO* mm = (MINMAXINFO*)lp;
        mm->ptMinTrackSize.x = dockPx(260);
        mm->ptMinTrackSize.y = dockPx(160);
        return 0;
    }
    case WM_SIZE:
        if (root && root->host == hwnd && wp != SIZE_MINIMIZED) layoutRoot(root);
        return 0;
    case WM_NCLBUTTONDOWN:
        if (wp == HTCLOSE) {
            SetPropW(hwnd, L"jnCapPress", (HANDLE)1);
            InvalidateRect(hwnd, nullptr, FALSE);
            return 0;
        }
        if (wp == HTCAPTION && root && root->node && !IsZoomed(hwnd) && !IsIconic(hwnd)) {
            DockGroup* any = firstVisibleGroup(root);
            if (!any) break;
            POINT scr = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
            POINT grab = scr;
            ScreenToClient(hwnd, &grab);  // in the title bar, at the top of the client area
            dragReset();
            g_dd.root = root;
            g_dd.capture = any->wnd;
            g_dd.start = scr;
            g_dd.grab = grab;
            SetCapture(any->wnd);
            return 0;
        }
        break;
    case WM_ACTIVATE:  // the keys go back to where they were when the window is used again
        if (LOWORD(wp) == WA_INACTIVE) {
            HWND f = GetFocus();
            if (f && IsChild(hwnd, f)) SetPropW(hwnd, kScFocusProp, (HANDLE)f);
        }
        break;
    case WM_SETFOCUS: {
        HWND f = (HWND)GetPropW(hwnd, kScFocusProp);
        if (f && IsWindow(f) && IsChild(hwnd, f) && IsWindowVisible(f)) {
            SetFocus(f);
            return 0;
        }
        if (root)
            if (DockGroup* gr = firstVisibleGroup(root)) {
                DockPanel* p = activePanel(gr);
                if (p && p->doc && p->doc != g.d) dockShowPanel(p);
                else groupFocus(gr);
            }
        return 0;
    }
    case WM_ENABLE: enableOurWindows(hwnd, wp != 0); break;
    case WM_EXITSIZEMOVE:
        if (root) {
            GetWindowRect(hwnd, &root->floatRect);
            dockNoteChange();
        }
        return 0;
    case WM_CLOSE: {  // its × (or Alt+F4): what is in it is closed; a file that cannot be goes back to the editor's window
        if (!root) return 0;
        std::vector<int> ids;
        std::vector<DocState*> docs;
        eachGroup(root->node.get(), [&](DockGroup* gr) {
            for (DockPanel* p : wantedPanels(gr)) {
                if (p->doc) docs.push_back(p->doc);
                else ids.push_back(p->id);
            }
        });
        for (int id : ids)
            if (id >= 0 && id < DP_COUNT && D.panels[id].close) D.panels[id].close();
        for (DocState* d : docs) {
            const int i = tabIndex(d);
            if (i < 0) continue;
            if (g.tabs.size() == 1) break;  // the last file is never closed (it would only be replaced by an empty one here)
            if (!closeTab(i)) return 0;     // cancelled: the window stays
        }
        // Still there (closing does not destroy the window by itself unless it emptied)?
        DockRoot* still = rootOfHost(hwnd);
        if (still && still->node && nodeVisible(still->node.get())) {
            std::unique_ptr<DockNode> n = std::move(still->node);
            n->parent = nullptr;
            DockPanel* front = nullptr;
            eachGroup(n.get(), [&](DockGroup* gr) {
                if (!front) front = activePanel(gr);
            });
            if (D.lastDocs && rootOf(D.lastDocs->node) == &D.main) mergeInto(D.lastDocs, std::move(n), front);
            else insertAtEdge(&D.main, DS_RIGHT, std::move(n), 0.5);
            destroyRoot(still);
            layoutFrame();
            if (front && front->group) dockShowPanel(front);
        } else {
            layoutFrame();
        }
        saveDock();
        return 0;
    }
    case WM_NCDESTROY:
        RemovePropW(hwnd, kScFocusProp);
        RemovePropW(hwnd, L"jnCapHot");
        RemovePropW(hwnd, L"jnCapPress");
        break;
    }
    return DefWindowProcW(hwnd, msg, wp, lp);
}

LRESULT CALLBACK dockOverlayProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {
    if (msg == WM_NCHITTEST) return HTTRANSPARENT;
    if (msg == WM_PAINT) {  // (what it shows is DirectComposition's)
        ValidateRect(hwnd, nullptr);
        return 0;
    }
    if (msg == WM_ERASEBKGND) return 1;
    return DefWindowProcW(hwnd, msg, wp, lp);
}

void dockRegister(HINSTANCE inst) {
    WNDCLASSEXW c = {sizeof(c)};
    c.style = CS_DBLCLKS;
    c.lpfnWndProc = dockGroupProc;
    c.hInstance = inst;
    c.hCursor = LoadCursorW(nullptr, IDC_ARROW);
    c.lpszClassName = kDockGroupClass;
    RegisterClassExW(&c);
    c.style = 0;
    c.lpfnWndProc = dockBarProc;
    c.lpszClassName = kDockBarClass;
    RegisterClassExW(&c);
    c.lpfnWndProc = dockBackProc;
    c.lpszClassName = kDockBackClass;
    RegisterClassExW(&c);
    c.lpfnWndProc = dockOverlayProc;
    c.lpszClassName = kDockOverlayClass;
    RegisterClassExW(&c);
    c.lpfnWndProc = dockFloatProc;
    c.lpszClassName = kDockFloatClass;
    c.hIcon = LoadIconW(inst, MAKEINTRESOURCEW(IDI_APP));
    c.hIconSm = c.hIcon;
    RegisterClassExW(&c);
}

// ---- files as panels
//
// Every open file has a view (a window of the editor's class) and a panel
// for it. One file at a time is the one being edited: g.d, shown in g.view,
// with the caret, the diff, the find bar, the side view. The other files
// that are on screen (the tab in front of another group) are drawn from
// their own place in the text, and become the one being edited when clicked.

bool isDocView(HWND w) {
    if (!w) return false;
    for (auto& t : g.tabs)
        if (t->view == w) return true;
    return false;
}

// The group a new file opens in: where a file was last used; else any group
// with a file; else a new one in the editor's window.
DockGroup* docGroupFor() {
    if (D.openIn) return D.openIn;  // a layout is being built: this file's place in it
    if (D.lastDocs) return D.lastDocs;
    for (auto& t : g.tabs)
        if (t->panel && t->panel->group) return D.lastDocs = t->panel->group;
    std::unique_ptr<DockNode> leaf = newLeaf(g.frame);
    DockGroup* gr = leaf->group.get();
    insertAtEdge(&D.main, DS_RIGHT, std::move(leaf), 0.6);
    return D.lastDocs = gr;
}

// g.d is another file now (for good, not for the length of a function): its
// view is the editor, its tab is in front of its group, and the keyboard
// follows if it was in a file's view. `was`, if given, is drawn again.
void docCurrent(DocState* was) {
    g.acPos.clear();  // (the closing brackets typed in pairs were the other file's)
    if (!g.d) return;
    g.view = g.d->view;
    if (g.d->panel && g.d->panel->group) {
        DockGroup* gr = g.d->panel->group;
        for (size_t i = 0; i < gr->panels.size(); i++)
            if (gr->panels[i] == g.d->panel) gr->active = (int)i;
        D.lastDocs = gr;
    }
    if (!g.view) return;
    // The horizontal scroll bar follows Word Wrap (touched only when it differs: showing or hiding it resizes the view).
    const bool hasBar = (GetWindowLongW(g.view, GWL_STYLE) & WS_HSCROLL) != 0;
    if (hasBar == g.wrap) ShowScrollBar(g.view, SB_HORZ, g.wrap ? FALSE : TRUE);
    HWND f = GetFocus();
    if (f && f != g.view && isDocView(f)) SetFocus(g.view);
    if (was && was != g.d && was->view) InvalidateRect(was->view, nullptr, FALSE);
}

// The keyboard goes to the file being edited, in whichever window it is.
void docFocus() {
    if (!g.d || !g.view) return;
    DockRoot* root = g.d->panel && g.d->panel->group ? rootOf(g.d->panel->group->node) : nullptr;
    HWND top = root && root != &D.main ? root->host : g.frame;
    if (top && IsWindowVisible(top)) {
        if (IsIconic(top)) ShowWindow(top, SW_RESTORE);
        if (GetActiveWindow() != top) SetActiveWindow(top);
    }
    SetFocus(g.view);
}

// A file was opened: it gets its view and its panel, as a tab of the group
// files open in.
void docAttach(DocState* d) {
    if (!d->view) {
        d->view = CreateWindowExW(0, kViewClass, L"", WS_CHILD | WS_VSCROLL | WS_HSCROLL, 0, 0, 0, 0, g.frame, nullptr, g.inst, nullptr);
        SetWindowLongPtrW(d->view, GWLP_USERDATA, (LONG_PTR)d);
    }
    if (!d->panel) {
        DockPanel* p = new DockPanel();
        p->doc = d;
        p->title = [d]() { return tabTitle(d); };
        // The diff's two panes belong to the file being edited, whichever that is.
        p->windows = [d]() {
            std::vector<HWND> v;
            if (d == g.d && g_findBar.wnd) v.push_back(g_findBar.wnd);
            if (d == g.d && g.diffPane && g.strip) {
                v.push_back(g.diffPane);
                v.push_back(g.strip);
                if (g.diffHead) v.push_back(g.diffHead);
            }
            if (d->view) v.push_back(d->view);
            return v;
        };
        p->place = [d](const RECT& whole) {
            RECT r = whole;
            // Find / replace first, right under the file's tab, across the whole file (both sides of a diff).
            if (d == g.d && g_findBar.wnd) {
                if (g_findOn) {
                    const int fb = std::min<int>(barRowH() * (g_findBar.twoRows ? 2 : 1), std::max(0, (int)(r.bottom - r.top)));
                    MoveWindow(g_findBar.wnd, r.left, r.top, std::max(0, (int)(r.right - r.left)), fb, TRUE);
                    ShowWindow(g_findBar.wnd, SW_SHOWNA);
                    barLayout(g_findBar);
                    r.top += fb;
                } else {
                    ShowWindow(g_findBar.wnd, SW_HIDE);
                }
            }
            // A diff: its header, across both sides.
            if (d == g.d && g.diffHead) {
                if (g.diffOn) {
                    const int hh = std::min<int>(headerH(), std::max(0, (int)(r.bottom - r.top)));
                    MoveWindow(g.diffHead, r.left, r.top, std::max(0, (int)(r.right - r.left)), hh, TRUE);
                    ShowWindow(g.diffHead, SW_SHOWNA);
                    r.top += hh;
                } else {
                    ShowWindow(g.diffHead, SW_HIDE);
                }
            }
            int left = r.left;
            const int h = std::max(0, (int)(r.bottom - r.top));
            if (d == g.d && g.diffPane && g.strip) {
                if (g.diffOn) {
                    // The strip in the middle can be dragged: the left side gets diffSplit of the rest.
                    const int sw = stripW(), avail = std::max(0, (int)(r.right - r.left) - sw), min = dockPx(120);
                    left = r.left + std::clamp((int)(avail * g.diffSplit), std::min(min, avail / 2), std::max(0, avail - min));
                    MoveWindow(g.diffPane, r.left, r.top, left - r.left, h, TRUE);
                    MoveWindow(g.strip, left, r.top, sw, h, TRUE);
                    ShowWindow(g.diffPane, SW_SHOWNA);
                    ShowWindow(g.strip, SW_SHOWNA);
                    left += sw;
                } else {
                    ShowWindow(g.diffPane, SW_HIDE);
                    ShowWindow(g.strip, SW_HIDE);
                }
            }
            if (!d->view) return;
            MoveWindow(d->view, left, r.top, std::max(0, (int)r.right - left), h, TRUE);
            ShowWindow(d->view, SW_SHOWNA);
        };
        p->wanted = []() { return true; };
        p->close = [d]() { closeTab(tabIndex(d)); };
        d->panel = p;
    }
    if (D.ready && !d->panel->group) attachPanel(d->panel, docGroupFor());
    if (d == g.d) docCurrent(nullptr);
}

// A file is being closed: its tab and its view go.
void docDetach(DocState* d) {
    if (d->panel) {
        detachPanel(d->panel);
        delete d->panel;
        d->panel = nullptr;
    }
    if (d->view) {
        HWND v = d->view;
        d->view = nullptr;
        SetWindowLongPtrW(v, GWLP_USERDATA, 0);
        if (g.view == v) g.view = nullptr;
        DestroyWindow(v);
    }
}

// The file whose tab is next to this one in its group (the one after it, else
// the one before): what comes to the front when this one is closed.
DocState* docNeighbor(const DocState* d) {
    DockGroup* gr = d->panel ? d->panel->group : nullptr;
    if (!gr) return nullptr;
    int at = -1;
    for (size_t i = 0; i < gr->panels.size(); i++)
        if (gr->panels[i] == d->panel) at = (int)i;
    for (int i = at + 1; i < (int)gr->panels.size(); i++)
        if (gr->panels[(size_t)i]->doc) return gr->panels[(size_t)i]->doc;
    for (int i = at - 1; i >= 0; i--)
        if (gr->panels[(size_t)i]->doc) return gr->panels[(size_t)i]->doc;
    return nullptr;
}

// Paints a file that is on screen but is not the one being edited. What the
// editor keeps for the file in front (its rows, its sizes) is worked out for
// this one for the length of the paint, and put back after.
void paintPassive(DocState* d) {
    if (!d || !d->view) return;
    DocState* d0 = g.d;
    const HWND v0 = g.view;
    const bool diff0 = g.diffOn, focus0 = g.focused;
    const int fill0 = d->topFill;
    g.d = d;
    g.view = d->view;
    g.diffOn = false;  // the comparison is shown for the file being edited only
    g.focused = false; // no caret here
    // Its minimap is not the editor's: the mouse goes by what g_mm was last laid
    // out for, and every frame paints every file that is on screen.
    static Minimap passive;
    std::swap(g_mm, passive);
    relayout();
    updateScrollbars();
    paintView(d->view);
    std::swap(g_mm, passive);
    d->topFill = fill0;
    g.d = d0;
    g.view = v0;
    g.diffOn = diff0;
    g.focused = focus0;
    if (g.d && g.view) relayout();
}

// The wheel over a file that is shown but is not the one being edited: it
// scrolls, and everything else stays as it is.
void passiveWheel(DocState* d, int delta) {
    if (!d || !d->view) return;
    static int acc = 0;
    acc += delta;
    UINT lines = 3;
    SystemParametersInfoW(SPI_GETWHEELSCROLLLINES, 0, &lines, 0);
    if (lines == WHEEL_PAGESCROLL || lines > 100) lines = 20;
    const int rows = acc * (int)lines / WHEEL_DELTA;
    if (!rows) return;
    acc -= rows * WHEEL_DELTA / (int)lines;
    DocState* d0 = g.d;
    const HWND v0 = g.view;
    const bool diff0 = g.diffOn;
    const int fill0 = d->topFill;
    g.d = d;
    g.view = d->view;
    g.diffOn = false;
    relayout();
    scrollRows(-rows);
    d->topFill = fill0;
    g.d = d0;
    g.view = v0;
    g.diffOn = diff0;
    if (g.d && g.view) relayout();
    InvalidateRect(d->view, nullptr, FALSE);
}

// ---- the built-in panels

void placeSide(const RECT& r) {
    const int kind = sideKind();
    const bool data = kind == SIDE_JSON || kind == SIDE_XML;
    const int sb = data ? barRowH() : 0;
    const int w = r.right - r.left, h = r.bottom - r.top;
    if (g_dataBar.wnd) MoveWindow(g_dataBar.wnd, r.left, r.top, w, sb, TRUE);
    MoveWindow(g.sideTree, r.left, r.top + sb, w, std::max(0, h - sb), TRUE);
    MoveWindow(g.sidePreview, r.left, r.top, w, h, TRUE);
    MoveWindow(g.sideHex, r.left, r.top, w, h, TRUE);
    MoveWindow(g.sideCsv, r.left, r.top, w, h, TRUE);
    ShowWindow(g.sideTree, data ? SW_SHOWNA : SW_HIDE);
    if (g_dataBar.wnd) ShowWindow(g_dataBar.wnd, data ? SW_SHOWNA : SW_HIDE);
    ShowWindow(g.sidePreview, kind == SIDE_MD ? SW_SHOWNA : SW_HIDE);
    ShowWindow(g.sideHex, kind == SIDE_HEX ? SW_SHOWNA : SW_HIDE);
    ShowWindow(g.sideCsv, kind == SIDE_CSV ? SW_SHOWNA : SW_HIDE);
}

void dockSideChanged() {
    if (!D.ready || !D.panels[DP_SIDE].group) return;
    layoutFrame();
    InvalidateRect(D.panels[DP_SIDE].group->wnd, nullptr, FALSE);
}

void hideTerminalPanel() {
    if (!g.termOn) return;
    g.termOn = false;
    layoutFrame();
    SetFocus(g.view);
    refresh(false);
}

void dockInitPanels() {
    DockPanel& fv = D.panels[DP_FOLDER];
    fv.id = DP_FOLDER;
    fv.title = []() { return std::wstring(L"Folder View"); };
    fv.windows = []() {
        std::vector<HWND> v;
        if (g_fvBar.wnd) v.push_back(g_fvBar.wnd);
        if (g_fv.tree) v.push_back(g_fv.tree);
        return v;
    };
    fv.place = [](const RECT& r) {
        const int bh = barRowH();
        if (g_fvBar.wnd) MoveWindow(g_fvBar.wnd, r.left, r.top, r.right - r.left, bh, TRUE);
        MoveWindow(g_fv.tree, r.left, r.top + bh, r.right - r.left, std::max<int>(0, r.bottom - r.top - bh), TRUE);
        if (g_fvBar.wnd) ShowWindow(g_fvBar.wnd, SW_SHOWNA);
        ShowWindow(g_fv.tree, SW_SHOWNA);
    };
    fv.wanted = []() { return g_fv.on && g_fv.tree != nullptr; };
    fv.close = []() {
        if (g_fv.on) toggleFolderView();
    };

    DockPanel& sd = D.panels[DP_SIDE];
    sd.id = DP_SIDE;
    sd.title = []() {
        const int k = sideKind();
        return std::wstring(k == SIDE_MD ? L"Markdown Preview" : k == SIDE_HEX ? L"Hex View" : k == SIDE_CSV ? L"Table View" : L"Data View");
    };
    sd.windows = []() {
        std::vector<HWND> v;
        for (HWND w : {g_dataBar.wnd, g.sideTree, g.sidePreview, g.sideHex, g.sideCsv})
            if (w) v.push_back(w);
        return v;
    };
    sd.place = placeSide;
    sd.wanted = []() { return g.sideTree != nullptr && sideVisible(); };
    sd.close = []() {
        g.sideOn = false;
        saveSettings();
        layoutFrame();
        updateSidePane();
        SetFocus(g.view);
    };

    DockPanel& tm = D.panels[DP_TERMINAL];
    tm.id = DP_TERMINAL;
    tm.title = []() { return std::wstring(L"Terminal"); };
    tm.windows = []() {
        std::vector<HWND> v;
        if (g.term) v.push_back(g.term);
        return v;
    };
    tm.place = [](const RECT& r) {
        MoveWindow(g.term, r.left, r.top, r.right - r.left, r.bottom - r.top, TRUE);
        ShowWindow(g.term, SW_SHOWNA);
    };
    tm.wanted = []() { return g.termOn && g.term != nullptr; };
    tm.close = hideTerminalPanel;

    // The source-control panels: each is one window, there while the panel is open.
    DockPanel& cl = D.panels[DP_CHANGES];
    cl.id = DP_CHANGES;
    cl.title = []() { return std::wstring(g_cl.git ? L"Pending Changes" : L"Changelists"); };
    cl.windows = []() { return g_clWnd ? std::vector<HWND>{g_clWnd} : std::vector<HWND>(); };
    cl.place = [](const RECT& r) {
        MoveWindow(g_clWnd, r.left, r.top, r.right - r.left, r.bottom - r.top, TRUE);
        ShowWindow(g_clWnd, SW_SHOWNA);
    };
    cl.wanted = []() { return g_clWnd != nullptr; };
    cl.close = []() { scClose(g_clWnd); };

    DockPanel& ws = D.panels[DP_WORKSPACE];
    ws.id = DP_WORKSPACE;
    ws.title = []() { return std::wstring(g_ws.git ? L"Repository Files" : L"Workspace Files"); };
    ws.windows = []() { return g_wsWnd ? std::vector<HWND>{g_wsWnd} : std::vector<HWND>(); };
    ws.place = [](const RECT& r) {
        MoveWindow(g_wsWnd, r.left, r.top, r.right - r.left, r.bottom - r.top, TRUE);
        ShowWindow(g_wsWnd, SW_SHOWNA);
    };
    ws.wanted = []() { return g_wsWnd != nullptr; };
    ws.close = []() { scClose(g_wsWnd); };

    DockPanel& hi = D.panels[DP_HISTORY];
    hi.id = DP_HISTORY;
    hi.title = []() { return g_hi.path.empty() ? std::wstring(L"File History") : L"History  \x2013  " + fileNameOf(g_hi.path); };
    hi.windows = []() { return g_hiWnd ? std::vector<HWND>{g_hiWnd} : std::vector<HWND>(); };
    hi.place = [](const RECT& r) {
        MoveWindow(g_hiWnd, r.left, r.top, r.right - r.left, r.bottom - r.top, TRUE);
        ShowWindow(g_hiWnd, SW_SHOWNA);
    };
    hi.wanted = []() { return g_hiWnd != nullptr; };
    hi.close = []() { scClose(g_hiWnd); };

    DockPanel& sp = D.panels[DP_SCRIPTS];
    sp.id = DP_SCRIPTS;
    sp.title = []() { return std::wstring(L"Command Palette"); };
    sp.windows = []() {
        std::vector<HWND> v;
        if (g_spBar.wnd) v.push_back(g_spBar.wnd);
        if (g_scriptsTree()) v.push_back(g_scriptsTree());
        return v;
    };
    sp.place = [](const RECT& r) {
        const int bh = g_spBar.wnd ? barRowH() : 0;
        if (g_spBar.wnd) {
            MoveWindow(g_spBar.wnd, r.left, r.top, r.right - r.left, bh, TRUE);
            ShowWindow(g_spBar.wnd, SW_SHOWNA);
        }
        MoveWindow(g_scriptsTree(), r.left, r.top + bh, r.right - r.left, std::max<int>(0, r.bottom - r.top - bh), TRUE);
        ShowWindow(g_scriptsTree(), SW_SHOWNA);
    };
    sp.wanted = []() { return g_scriptsOn(); };
    sp.close = []() {
        if (g_scriptsOn()) toggleScripts();
    };
}

// Shows a built-in panel that is open: in front of the others in its group,
// and its window on top when it floats.
void dockFront(int id) {
    if (!D.ready) return;
    DockPanel* p = &D.panels[id];
    DockGroup* gr = p->group;
    if (gr)
        for (size_t i = 0; i < gr->panels.size(); i++)
            if (gr->panels[i] == p) gr->active = (int)i;
    layoutFrame();
    DockRoot* root = gr ? rootOf(gr->node) : nullptr;
    if (root && root != &D.main && root->host) {
        if (IsIconic(root->host)) ShowWindow(root->host, SW_RESTORE);
        SetForegroundWindow(root->host);
    } else if (GetActiveWindow() != g.frame) {
        SetActiveWindow(g.frame);  // asked for from a floating window: the docked panel is in the editor's window
    }
}

// ---- the layout, kept in the settings
//
// A tree is written as text: G(...) is a group with its panels (their
// numbers, each with "+" when it is open and "-" when it is closed; "d" stands
// for the files, which all open in the first group that has it; "*" marks the
// tab in front), H[...] and V[...] are splits, side by side or one above the
// other, each part with its share in front:
//   H[190:G(0+*),590:V[680:G(d),320:G(2+*,4-,5-)],220:G(1+*,3-)]
// So a layout is all of it: which panels are open, where each one is, how the
// space is shared, what floats and where.
// "tree" is the editor's window; "float0" ... are the floating windows, each
// with where it is in front ("x y w h|tree").

const wchar_t* const kDefaultTree = L"H[190:G(0*,6),590:V[680:G(d),320:G(2*,4,5)],220:G(1*,3)]";

void dockWrite(DockNode* n, std::wstring& out) {
    if (n->group) {
        DockGroup* gr = n->group.get();
        DockPanel* front = gr->panels.empty() ? nullptr : gr->panels[(size_t)std::clamp(gr->active, 0, (int)gr->panels.size() - 1)];
        out += L"G(";
        bool first = true, files = false;
        for (DockPanel* p : gr->panels) {
            if (p->doc && files) continue;  // the files are written once
            if (!first) out += L',';
            first = false;
            if (p->doc) {
                files = true;
                out += L'd';
            } else {
                out += std::to_wstring(p->id);
                out += (dockPanelOpen(p->id) || (D.openLater & (1 << p->id))) ? L'+' : L'-';  // (open, or waiting to be: see dockOpenLater)
                if (p == front) out += L'*';
            }
        }
        out += L')';
        return;
    }
    double sum = 0;
    for (auto& k : n->kids) sum += std::max(0.0, k->weight);
    out += n->horizontal ? L"H[" : L"V[";
    for (size_t i = 0; i < n->kids.size(); i++) {
        if (i) out += L',';
        out += std::to_wstring(std::max(1, (int)(sum > 0 ? n->kids[i]->weight * 1000 / sum : 1000)));
        out += L':';
        dockWrite(n->kids[i].get(), out);
    }
    out += L']';
}

// Reads a tree; `s` moves past what was read. Null when the text is not one.
std::unique_ptr<DockNode> dockRead(const wchar_t*& s, HWND host, int depth = 0) {
    if (depth > 24) return nullptr;
    if (*s == L'G') {
        if (s[1] != L'(') return nullptr;
        s += 2;
        std::unique_ptr<DockNode> n = newLeaf(host);
        DockGroup* gr = n->group.get();
        while (*s && *s != L')') {
            if (*s == L'd') {
                if (D.docGroups.empty() || D.docGroups.back() != gr) D.docGroups.push_back(gr);
                if (!D.lastDocs) D.lastDocs = gr;
                s++;
            } else if (*s >= L'0' && *s <= L'9') {
                int id = 0;
                while (*s >= L'0' && *s <= L'9') id = id * 10 + (*s++ - L'0');
                int open = -1;  // not said
                if (*s == L'+' || *s == L'-') open = *s++ == L'+' ? 1 : 0;
                if (id < DP_COUNT && !D.panels[id].group) {
                    attachPanel(&D.panels[id], gr);
                    D.readOpen[id] = open;
                    if (*s == L'*') {
                        gr->active = (int)gr->panels.size() - 1;
                        D.readFront.push_back(id);
                    }
                }
                if (*s == L'*') s++;
            } else if (*s == L',') {
                s++;
            } else {
                break;
            }
        }
        if (*s != L')') {
            freeNode(std::move(n));
            return nullptr;
        }
        s++;
        return n;
    }
    if ((*s == L'H' || *s == L'V') && s[1] == L'[') {
        auto n = std::make_unique<DockNode>();
        n->horizontal = *s == L'H';
        s += 2;
        bool ok = true;
        while (ok && *s && *s != L']') {
            int w = 0;
            while (*s >= L'0' && *s <= L'9') w = w * 10 + (*s++ - L'0');
            if (*s != L':') {
                ok = false;
                break;
            }
            s++;
            std::unique_ptr<DockNode> k = dockRead(s, host, depth + 1);
            if (!k) {
                ok = false;
                break;
            }
            k->weight = std::max(1, w);
            k->parent = n.get();
            n->kids.push_back(std::move(k));
            if (*s == L',') s++;
        }
        if (!ok || *s != L']' || n->kids.empty()) {
            freeNode(std::move(n));
            return nullptr;
        }
        s++;
        return n;
    }
    return nullptr;
}

// Groups with nothing in them go (but not the one files open in, nor those
// that wait for the files of a layout being built).
void dockPrune(DockRoot* root) {
    for (;;) {
        DockGroup* empty = nullptr;
        eachGroup(root->node.get(), [&](DockGroup* gr) {
            if (!empty && gr->panels.empty() && gr != D.lastDocs && std::find(D.docGroups.begin(), D.docGroups.end(), gr) == D.docGroups.end())
                empty = gr;
        });
        if (!empty) break;
        freeNode(takeNode(empty->node));
    }
}

// The trees as text (see above): the editor's window, and one entry per floating window.
void dockCapture(std::wstring& tree, std::vector<std::wstring>& floats) {
    tree.clear();
    floats.clear();
    if (D.main.node) dockWrite(D.main.node.get(), tree);
    for (auto& r : D.floats) {
        if (!r->node || !r->host) continue;
        RECT fr = r->floatRect;
        WINDOWPLACEMENT wpl = {};  // where it is when it is neither minimised nor maximised
        wpl.length = sizeof(wpl);
        if (GetWindowPlacement(r->host, &wpl)) fr = wpl.rcNormalPosition;
        wchar_t b[96];
        swprintf(b, 96, L"%d %d %d %d|", (int)fr.left, (int)fr.top, (int)(fr.right - fr.left), (int)(fr.bottom - fr.top));
        std::wstring v = b;
        dockWrite(r->node.get(), v);
        floats.push_back(v);
    }
}

void saveDock() {
    if (g_panelsPending) return;
    if (!D.ready || D.restoring) return;
    std::wstring p = settingsPath(true);
    if (p.empty()) return;
    const wchar_t* f = p.c_str();
    std::wstring tree;
    std::vector<std::wstring> floats;
    dockCapture(tree, floats);
    WritePrivateProfileStringW(L"dock", L"tree", tree.c_str(), f);
    for (size_t i = 0; i < floats.size(); i++) {
        wchar_t key[16];
        swprintf(key, 16, L"float%d", (int)i);
        WritePrivateProfileStringW(L"dock", key, floats[i].c_str(), f);
    }
    putInt(L"dock", L"floats", (int)floats.size(), f);
}

// ---- layouts saved under a name (View > Layout)

struct SavedLayout {
    std::wstring name, tree;
    std::vector<std::wstring> floats;
    // Which files were in each group for files (in the order the groups are
    // written), as full paths in the order of their tabs; the one in front
    // has "*" before it. Loading puts the files that are open back there.
    std::vector<std::vector<std::wstring>> files;
    // The main window: "x y w h state" (its normal place; state 0 windowed,
    // 1 maximised). Empty in layouts saved before this was kept.
    std::wstring window;
};
std::vector<SavedLayout> g_layouts;

// The main window's place and state, for a layout.
std::wstring layoutCaptureWindow() {
    WINDOWPLACEMENT wp = {};
    wp.length = sizeof(wp);
    if (!GetWindowPlacement(g.frame, &wp)) return std::wstring();
    const RECT r = wp.rcNormalPosition;
    const bool max = wp.showCmd == SW_SHOWMAXIMIZED || (wp.showCmd == SW_SHOWMINIMIZED && (wp.flags & WPF_RESTORETOMAXIMIZED));
    wchar_t b[96];
    swprintf(b, 96, L"%d %d %d %d %d", (int)r.left, (int)r.top, (int)(r.right - r.left), (int)(r.bottom - r.top), max ? 1 : 0);
    return b;
}

// Puts the main window where the layout had it (kept on a screen that is there now).
void layoutApplyWindow(const std::wstring& v) {
    int x, y, w, h, st;
    if (v.empty() || swscanf_s(v.c_str(), L"%d %d %d %d %d", &x, &y, &w, &h, &st) != 5 || w < 100 || h < 100) return;
    RECT r = {x, y, x + w, y + h};
    MONITORINFO mi = {sizeof(mi)};
    if (GetMonitorInfoW(MonitorFromRect(&r, MONITOR_DEFAULTTONEAREST), &mi)) {
        const RECT& wa = mi.rcWork;
        w = std::min(w, (int)(wa.right - wa.left));
        h = std::min(h, (int)(wa.bottom - wa.top));
        x = std::clamp(x, (int)wa.left, (int)wa.right - w);
        y = std::clamp(y, (int)wa.top, (int)wa.bottom - h);
        r = {x, y, x + w, y + h};
    }
    WINDOWPLACEMENT wp = {};
    wp.length = sizeof(wp);
    GetWindowPlacement(g.frame, &wp);
    wp.flags = 0;
    wp.rcNormalPosition = r;
    wp.showCmd = st == 1 ? SW_SHOWMAXIMIZED : SW_SHOWNORMAL;
    SetWindowPlacement(g.frame, &wp);
}
const size_t kLayoutMax = 20;

// One layout is one line in the settings: name;tree;floating window;... and
// then, for each group for files, "f|path|path|..." (see SavedLayout::files).
void saveLayouts() {
    std::wstring p = settingsPath(true);
    if (p.empty()) return;
    const wchar_t* f = p.c_str();
    WritePrivateProfileStringW(L"layouts", nullptr, nullptr, f);  // the section anew
    putInt(L"layouts", L"count", (int)g_layouts.size(), f);
    for (size_t i = 0; i < g_layouts.size(); i++) {
        std::wstring v = g_layouts[i].name + L";" + g_layouts[i].tree;
        for (const std::wstring& fl : g_layouts[i].floats) v += L";" + fl;
        for (const std::vector<std::wstring>& group : g_layouts[i].files) {
            v += L";f";
            for (const std::wstring& path : group) v += L"|" + path;
            if (group.empty()) v += L"|";
        }
        if (!g_layouts[i].window.empty()) v += L";w|" + g_layouts[i].window;
        wchar_t key[16];
        swprintf(key, 16, L"layout%d", (int)i);
        WritePrivateProfileStringW(L"layouts", key, v.c_str(), f);
    }
}

void loadDockSettings(const wchar_t* f) {
    std::vector<wchar_t> buf(32760);
    GetPrivateProfileStringW(L"dock", L"tree", L"", buf.data(), (DWORD)buf.size(), f);
    D.savedTree = buf.data();
    D.savedFloats.clear();
    const int n = std::clamp((int)GetPrivateProfileIntW(L"dock", L"floats", 0, f), 0, 32);
    for (int i = 0; i < n; i++) {
        wchar_t key[16];
        swprintf(key, 16, L"float%d", i);
        GetPrivateProfileStringW(L"dock", key, L"", buf.data(), (DWORD)buf.size(), f);
        if (buf[0]) D.savedFloats.push_back(buf.data());
    }
    g_layouts.clear();
    const int ln = std::clamp((int)GetPrivateProfileIntW(L"layouts", L"count", 0, f), 0, (int)kLayoutMax);
    for (int i = 0; i < ln; i++) {
        wchar_t key[16];
        swprintf(key, 16, L"layout%d", i);
        GetPrivateProfileStringW(L"layouts", key, L"", buf.data(), (DWORD)buf.size(), f);
        const std::wstring v = buf.data();
        std::vector<std::wstring> parts;
        size_t pos = 0;
        for (;;) {
            const size_t e = v.find(L';', pos);
            parts.push_back(v.substr(pos, e == std::wstring::npos ? std::wstring::npos : e - pos));
            if (e == std::wstring::npos) break;
            pos = e + 1;
        }
        if (parts.size() < 2 || parts[0].empty() || parts[1].empty()) continue;
        SavedLayout l;
        l.name = parts[0];
        l.tree = parts[1];
        for (size_t k = 2; k < parts.size(); k++) {
            const std::wstring& part = parts[k];
            if (part.empty()) continue;
            if (part.compare(0, 2, L"w|") == 0) {
                l.window = part.substr(2);
                continue;
            }
            if (part.compare(0, 2, L"f|") != 0) {
                l.floats.push_back(part);
                continue;
            }
            std::vector<std::wstring> group;  // the files of one group
            size_t at = 2;
            while (at < part.size()) {
                size_t e = part.find(L'|', at);
                if (e == std::wstring::npos) e = part.size();
                if (e > at) group.push_back(part.substr(at, e - at));
                at = e + 1;
            }
            l.files.push_back(group);
        }
        g_layouts.push_back(l);
    }
}

// Whether a text is a tree as dockRead takes it (checked before a layout in use is taken apart for it).
bool dockValidNode(const wchar_t*& s, int depth) {
    if (depth > 24) return false;
    if (*s == L'G' && s[1] == L'(') {
        s += 2;
        while (*s && *s != L')') {
            if (*s != L'd' && *s != L'*' && *s != L',' && *s != L'+' && *s != L'-' && !(*s >= L'0' && *s <= L'9')) return false;
            s++;
        }
        if (*s != L')') return false;
        s++;
        return true;
    }
    if ((*s == L'H' || *s == L'V') && s[1] == L'[') {
        s += 2;
        int n = 0;
        while (*s && *s != L']') {
            if (!(*s >= L'0' && *s <= L'9')) return false;
            while (*s >= L'0' && *s <= L'9') s++;
            if (*s != L':') return false;
            s++;
            if (!dockValidNode(s, depth + 1)) return false;
            n++;
            if (*s == L',') s++;
        }
        if (*s != L']' || !n) return false;
        s++;
        return true;
    }
    return false;
}

bool dockValid(const std::wstring& tree) {
    const wchar_t* s = tree.c_str();
    return dockValidNode(s, 0);
}

// Builds the trees from text. Nothing may be left of the old ones. False
// (and nothing built) when the text for the editor's window is not a tree.
bool dockBuild(const std::wstring& tree, const std::vector<std::wstring>& floats) {
    D.docGroups.clear();
    D.lastDocs = nullptr;
    D.openIn = nullptr;
    for (int& o : D.readOpen) o = -1;
    D.readFront.clear();
    const wchar_t* s = tree.c_str();
    D.main.node = *s ? dockRead(s, g.frame) : nullptr;
    if (!D.main.node) {
        for (DockPanel& p : D.panels) p.group = nullptr;
        D.docGroups.clear();
        D.lastDocs = nullptr;
        return false;
    }
    D.main.node->parent = nullptr;
    for (const std::wstring& fl : floats) {
        int x = 0, y = 0, w = 0, h = 0;
        const size_t bar = fl.find(L'|');
        if (bar == std::wstring::npos || swscanf_s(fl.c_str(), L"%d %d %d %d", &x, &y, &w, &h) != 4) continue;
        RECT r = {x, y, x + std::max(260, w), y + std::max(160, h)};
        // Back on screen if the monitor it was on is gone.
        if (!MonitorFromRect(&r, MONITOR_DEFAULTTONULL)) OffsetRect(&r, 100 - x, 100 - y);
        DockRoot* root = newFloat(r);
        const wchar_t* t = fl.c_str() + bar + 1;
        root->node = dockRead(t, root->host);
        if (root->node) root->node->parent = nullptr;
        dropRootIfEmpty(root);
    }
    return true;
}

// After dockBuild: there is a group for files, groups that came out empty are
// gone (those for files stay until the files are in), and every built-in
// panel has a place, also one the text did not mention.
void dockFinishBuild() {
    D.docGroups.erase(std::remove(D.docGroups.begin(), D.docGroups.end(), (DockGroup*)nullptr), D.docGroups.end());
    if (D.docGroups.empty()) {
        std::unique_ptr<DockNode> leaf = newLeaf(g.frame);
        D.docGroups.push_back(leaf->group.get());
        insertAtEdge(&D.main, DS_TOP, std::move(leaf), 0.6);
    }
    D.lastDocs = D.docGroups[0];
    for (size_t i = D.floats.size(); i-- > 0;) {
        DockRoot* r = D.floats[i].get();
        dockPrune(r);
        tidyRoot(r);
        dropRootIfEmpty(r);
    }
    dockPrune(&D.main);
    tidyRoot(&D.main);
    const int defSide[DP_COUNT] = {DS_LEFT, DS_RIGHT, DS_BOTTOM, DS_RIGHT, DS_BOTTOM, DS_BOTTOM, DS_LEFT};
    for (int i = 0; i < DP_COUNT; i++) {
        if (D.panels[i].group) continue;
        // The Command Palette, new to a saved layout: a tab beside the folder view.
        if (i == DP_SCRIPTS && D.panels[DP_FOLDER].group) {
            attachPanel(&D.panels[i], D.panels[DP_FOLDER].group);
            continue;
        }
        std::unique_ptr<DockNode> leaf = newLeaf(g.frame);
        attachPanel(&D.panels[i], leaf->group.get());
        insertAtEdge(&D.main, defSide[i], std::move(leaf), 0.25);
    }
}

// The files are in their groups: the groups for files that got none go, and
// so do floating windows left with nothing.
void dockSettle() {
    D.docGroups.clear();
    D.openIn = nullptr;
    D.lastDocs = g.d && g.d->panel ? g.d->panel->group : nullptr;  // files open beside the one being edited
    for (size_t i = D.floats.size(); i-- > 0;) {
        DockRoot* r = D.floats[i].get();
        dockPrune(r);
        tidyRoot(r);
        dropRootIfEmpty(r);
    }
    dockPrune(&D.main);
    tidyRoot(&D.main);
}

// Builds the trees as the program starts: the saved layout, or the folder
// view on the left, the side view and Changelists on the right, the terminal
// with Workspace Files and File History at the bottom, the files in the middle.
void dockInit() {
    dockInitPanels();
    D.main.host = g.frame;
    D.restoring = true;  // until the files of the last session are back (dockRestoreDone)
    if (!dockBuild(D.savedTree, D.savedFloats)) dockBuild(kDefaultTree, std::vector<std::wstring>());
    dockFinishBuild();
    D.ready = true;
    for (auto& t : g.tabs) docAttach(t.get());  // files opened before this (none, as the program starts)
}

// ---- which group a file is in, for the session

// The groups that hold files, in the order the layout is written.
std::vector<DockGroup*> fileGroups() {
    std::vector<DockGroup*> v;
    const auto add = [&](DockGroup* gr) {
        for (DockPanel* p : gr->panels)
            if (p->doc) {
                v.push_back(gr);
                return;
            }
    };
    eachGroup(D.main.node.get(), add);
    for (auto& r : D.floats)
        if (r->node && r->host) eachGroup(r->node.get(), add);
    return v;
}

// The number of a file's group among those: what the session keeps for it. -1 when it has none.
int docGroupOrdinal(const DocState* d) {
    if (!d->panel || !d->panel->group) return -1;
    const std::vector<DockGroup*> v = fileGroups();
    for (size_t i = 0; i < v.size(); i++)
        if (v[i] == d->panel->group) return (int)i;
    return -1;
}

int docIndexInGroup(const DocState* d) {
    if (!d->panel || !d->panel->group) return -1;
    const DockGroup* gr = d->panel->group;
    for (size_t i = 0; i < gr->panels.size(); i++)
        if (gr->panels[i] == d->panel) return (int)i;
    return -1;
}

// Whether a file is the tab in front of its group.
bool docIsFront(const DocState* d) {
    const int i = docIndexInGroup(d);
    return i >= 0 && i == d->panel->group->active;
}

// The open files in the order they are on screen: group by group, tab by tab.
// (The session is written in that order, so that is how they come back.)
std::vector<DocState*> dockTabOrder() {
    const std::vector<DockGroup*> groups = fileGroups();
    std::vector<std::pair<std::pair<int, int>, DocState*>> order;
    for (auto& t : g.tabs) {
        DocState* d = t.get();
        int gi = (int)groups.size();
        if (d->panel && d->panel->group)
            for (size_t k = 0; k < groups.size(); k++)
                if (groups[k] == d->panel->group) gi = (int)k;
        order.push_back({{gi, docIndexInGroup(d)}, d});
    }
    std::stable_sort(order.begin(), order.end(),
                     [](const std::pair<std::pair<int, int>, DocState*>& a, const std::pair<std::pair<int, int>, DocState*>& b) { return a.first < b.first; });
    std::vector<DocState*> out;
    for (const auto& o : order) out.push_back(o.second);
    return out;
}

// While the last session's files come back: the next one opened belongs in
// the group for files with this number (-1: wherever files open).
void dockOpenIn(int ordinal) {
    D.openIn = ordinal >= 0 && (size_t)ordinal < D.docGroups.size() ? D.docGroups[(size_t)ordinal] : nullptr;
}

// A file that was opened into another group than the one it belongs in (an
// empty tab was used for it) moves there.
void docPlace(DocState* d) {
    if (!D.openIn || !d->panel || d->panel->group == D.openIn) return;
    detachPanel(d->panel, true);
    attachPanel(d->panel, D.openIn);
    if (d == g.d) docCurrent(nullptr);
}

// Makes a file the tab in front of its group, without making it the file being edited.
void docToFront(DocState* d) {
    const int i = docIndexInGroup(d);
    if (i >= 0) d->panel->group->active = i;
}

// ---- the layout is saved whenever it changes

// Everything about the layout that is kept: the trees, and where each file is.
std::wstring dockSignature() {
    std::wstring s;
    std::vector<std::wstring> floats;
    dockCapture(s, floats);
    for (const std::wstring& fl : floats) s += L";" + fl;
    for (auto& t : g.tabs)
        s += L"/" + std::to_wstring(docGroupOrdinal(t.get())) + L"." + std::to_wstring(docIndexInGroup(t.get())) + (docIsFront(t.get()) ? L"*" : L"");
    return s;
}

// Called wherever the layout may have changed. When it has, it is written to
// the settings (and the session, which knows the group of every file) a
// moment later, once things have stopped moving.
void dockNoteChange() {
    if (!D.ready || D.restoring || !g.frame) return;
    std::wstring sig = dockSignature();
    if (sig == D.noted) return;
    D.noted = std::move(sig);
    SetTimer(g.frame, kTimerDockSave, 500, nullptr);
}

// The files of the last session are back (or there were none): the layout is complete.
void dockRestoreDone() {
    dockSettle();
    D.restoring = false;
    if (g.d) docCurrent(nullptr);
    layoutFrame();
    D.noted = dockSignature();
}

// Which files are in which group for files right now, for a layout saved under a name (see SavedLayout::files).
void layoutCaptureFiles(std::vector<std::vector<std::wstring>>& out) {
    out.clear();
    for (DockGroup* gr : fileGroups()) {
        std::vector<std::wstring> group;
        DockPanel* front = activePanel(gr);
        for (DockPanel* p : gr->panels) {
            if (!p->doc || p->doc->path.empty()) continue;
            if (p->doc->path.find_first_of(L";|") != std::wstring::npos) continue;  // (what the line in the settings is split at)
            group.push_back((p == front ? L"*" : L"") + p->doc->path);
        }
        out.push_back(group);
    }
}

// ---- which panels are open is part of a layout
//
// The text of a layout says of every built-in panel whether it is open ("+")
// or closed ("-"), and dockRead keeps that in D.readOpen. Once the layout is
// built, the panels are opened and closed to match. The source-control panels
// need to know the file in front: when source control has not answered for it
// yet (always so as the program starts), they are opened when it has.

// Puts the panels a layout had in front of their groups in front again
// (opening a panel brings it to the front of its group).
void dockRefront() {
    for (int id : D.readFront) {
        if (id < 0 || id >= DP_COUNT) continue;
        DockPanel* p = &D.panels[id];
        DockGroup* gr = p->group;
        if (!gr || !panelWanted(p)) continue;
        if (g.d && g.d->panel && g.d->panel->group == gr) continue;  // the file being edited stays in front of its group
        for (size_t i = 0; i < gr->panels.size(); i++)
            if (gr->panels[i] == p) gr->active = (int)i;
    }
    layoutFrame();
}

// Opens the source-control panels in `mask` (bits by panel number) for the file in front, if it is under source control.
void dockOpenScPanels(int mask) {
    if (!g.d || g.d->path.empty() || g.d->vcs.kind == VcsKind::None || g.d->vcs.toolMissing) return;
    if ((mask & (1 << DP_CHANGES)) && !g_clWnd) cmdChangelistFiles();
    if ((mask & (1 << DP_WORKSPACE)) && !g_wsWnd) cmdWorkspaceFiles();
    if ((mask & (1 << DP_HISTORY)) && !g_hiWnd && g.d->vcs.tracked) cmdHistory();  // (a file without history would only bring a message)
}

// The layout that was just built: its panels are opened and closed as it says.
// `starting`: the program is starting (source control has not been asked yet).
void dockApplyOpen(bool starting) {
    if (!D.ready) return;
    HWND keys = GetFocus();
    int later = 0;
    for (int id = 0; id < DP_COUNT; id++) {
        const int want = D.readOpen[id];
        if (want < 0 || (want != 0) == dockPanelOpen(id)) continue;  // not said, or so already
        const bool open = want != 0;
        switch (id) {
        case DP_FOLDER: toggleFolderView(); break;
        case DP_SCRIPTS: toggleScripts(); break;
        case DP_SIDE:
            g.sideOn = open;
            layoutFrame();
            updateSidePane();
            break;
        case DP_TERMINAL:
            if (open && !g.term) {
                g.term = termCreate(g.frame, g.inst);
                termSetStyle(g.font, g.uiFont, g.cw, g.ch, 0, g.pal);
            }
            g.termOn = open;
            layoutFrame();
            if (open) termFollowFile();
            break;
        default:  // the source-control panels
            if (open) later |= 1 << id;
            else if (D.panels[id].close) D.panels[id].close();
            break;
        }
    }
    D.openLater = 0;
    if (later) {
        if (starting || (g.d && g.d->vcsPending)) D.openLater = later;  // see dockOpenLater
        else dockOpenScPanels(later);
    }
    dockRefront();
    if (g.view) refresh(false);
    if (keys && IsWindow(keys) && IsWindowVisible(keys) && GetFocus() != keys) SetFocus(keys);
}

// (After every answer from source control.) The panels that waited for the file in front to be known are opened.
void dockOpenLater() {
    if (!D.openLater || !D.ready || D.restoring || !g.d || g.d->vcsPending) return;
    const int mask = D.openLater;
    D.openLater = 0;  // first: opening them waits for git / p4, and more answers arrive meanwhile
    HWND keys = GetFocus();
    const bool triedHistory = g.d->vcs.kind != VcsKind::None && !g.d->vcs.toolMissing && !g.d->path.empty() && g.d->vcs.tracked;
    dockOpenScPanels(mask);
    // What could not be opened for this file (it is not under source control,
    // or has no history) stays wanted: it opens with the first file in front
    // that it can show, and until then the layout is saved with it open.
    if ((mask & (1 << DP_CHANGES)) && !g_clWnd) D.openLater |= 1 << DP_CHANGES;
    if ((mask & (1 << DP_WORKSPACE)) && !g_wsWnd) D.openLater |= 1 << DP_WORKSPACE;
    if ((mask & (1 << DP_HISTORY)) && !g_hiWnd && !triedHistory) D.openLater |= 1 << DP_HISTORY;
    dockRefront();
    if (keys && IsWindow(keys) && IsWindowVisible(keys) && GetFocus() != keys) SetFocus(keys);
}

// Takes the layout in use apart and builds another from text, with the same
// files in it, and its panels open or closed as it says. The files of the first group that holds files go to
// the first such group of the new layout, those of the second to the second,
// and so on (to the last one when the new layout has fewer). False when the
// text is not a layout; nothing changes then.
// `files`, when given (a layout saved under a name): where each file was; the
// ones that are open go back to their group, in the order they had.
bool dockApply(const std::wstring& tree, const std::vector<std::wstring>& floats,
               const std::vector<std::vector<std::wstring>>* files = nullptr) {
    if (!D.ready || D.restoring || g_dd.active || !dockValid(tree)) return false;
    const bool hadKeys = GetFocus() && GetFocus() == g.view;
    const std::vector<DocState*> docs = dockTabOrder();  // as they are on screen: they keep that order
    std::vector<int> ord;
    std::vector<DocState*> fronts;
    for (DocState* d : docs) {
        ord.push_back(std::max(0, docGroupOrdinal(d)));
        if (docIsFront(d)) fronts.push_back(d);
    }
    // Everything out of the old layout: its groups and floating windows go with what they held.
    for (auto& t : g.tabs)
        if (t->panel) detachPanel(t->panel);
    for (DockPanel& p : D.panels) detachPanel(&p);
    if (D.main.node) freeNode(std::move(D.main.node));
    while (!D.floats.empty()) destroyRoot(D.floats.back().get());
    D.restoring = true;  // from here until the files are in: nothing is saved, no group goes for being empty
    if (!dockBuild(tree, floats)) dockBuild(kDefaultTree, std::vector<std::wstring>());
    dockFinishBuild();
    // Which files go into which of the new groups for files: first the ones
    // the layout knows, where and in the order it had them; then the others,
    // by the number of the group they were in.
    const size_t groups = std::max<size_t>(1, D.docGroups.size());
    std::vector<std::vector<DocState*>> into(groups);
    std::vector<char> placed(docs.size(), 0);
    std::vector<DocState*> savedFronts;
    if (files) {
        for (size_t gi = 0; gi < files->size(); gi++)
            for (const std::wstring& entry : (*files)[gi]) {
                const bool front = !entry.empty() && entry[0] == L'*';
                const std::wstring path = front ? entry.substr(1) : entry;
                for (size_t i = 0; i < docs.size(); i++) {
                    if (placed[i] || !docs[i]->panel || docs[i]->path.empty() || _wcsicmp(docs[i]->path.c_str(), path.c_str()) != 0) continue;
                    placed[i] = 1;
                    into[std::min(gi, groups - 1)].push_back(docs[i]);
                    if (front) savedFronts.push_back(docs[i]);
                    break;
                }
            }
    }
    for (size_t i = 0; i < docs.size(); i++)
        if (!placed[i] && docs[i]->panel) into[std::min((size_t)ord[i], groups - 1)].push_back(docs[i]);
    for (size_t gi = 0; gi < groups; gi++)
        for (DocState* d : into[gi]) {
            D.openIn = gi < D.docGroups.size() ? D.docGroups[gi] : nullptr;
            attachPanel(d->panel, docGroupFor());
        }
    D.openIn = nullptr;
    for (DocState* d : fronts) docToFront(d);
    for (DocState* d : savedFronts) docToFront(d);  // (as the layout had them, where it says)
    dockSettle();
    D.restoring = false;
    if (g.d) docCurrent(nullptr);  // the file being edited is in front of its group
    layoutFrame();
    dockApplyOpen(false);  // the panels it has open are opened, the others closed
    // Asked for from a dialog of ours (the Layouts window): the floating windows made just now wait like the others.
    if (!IsWindowEnabled(g.frame)) enableOurWindows(g.frame, false);
    if (hadKeys) docFocus();
    else if (!GetFocus()) SetFocus(g.view);
    dockNoteChange();
    return true;
}

std::wstring menuSafe(const std::wstring& s) {
    std::wstring out;
    for (wchar_t c : s) {
        if (c == L'&') out += L'&';
        out += c;
    }
    return out;
}

// View > Layout, filled each time it opens: the saved layouts (a click loads
// one), and the window where they are saved, renamed and deleted.
void rebuildLayoutMenu() {
    HMENU m = g.layoutMenu;
    if (!m) return;
    while (GetMenuItemCount(m) > 0) DeleteMenu(m, 0, MF_BYPOSITION);
    for (size_t i = 0; i < g_layouts.size(); i++) {
        const std::wstring name = menuSafe(g_layouts[i].name);
        AppendMenuW(m, MF_STRING, IDM_LAYOUT0 + (UINT)i, ((i < 9 ? L"&" + std::to_wstring(i + 1) : std::to_wstring(i + 1)) + L"  " + name).c_str());
    }
    if (!g_layouts.empty()) AppendMenuW(m, MF_SEPARATOR, 0, nullptr);
    AppendMenuW(m, MF_STRING, IDM_LAYOUTS, L"&Manage Layouts...");
}

// A name for a layout: one line, no ";" (a layout is one line in the settings, its parts split at ";").
void layoutCleanName(std::wstring& name) {
    for (wchar_t& c : name)
        if (c == L';' || c < 32) c = L' ';
    while (!name.empty() && name.back() == L' ') name.pop_back();
    while (!name.empty() && name.front() == L' ') name.erase(0, 1);
}

// Save As: the layout in use (which panels are open, where everything is,
// the floating windows) under a name; an existing name is replaced after a
// question. Returns which layout that is, -1 when nothing was saved.
int layoutSaveAs(HWND owner) {
    std::wstring name = L"Layout " + std::to_wstring(g_layouts.size() + 1);
    if (!inputBox(owner, L"Save Layout", L"Name:", name)) return -1;
    layoutCleanName(name);
    if (name.empty()) return -1;
    SavedLayout l;
    l.name = name;
    dockCapture(l.tree, l.floats);
    layoutCaptureFiles(l.files);
    l.window = layoutCaptureWindow();
    for (size_t i = 0; i < g_layouts.size(); i++)
        if (lstrcmpiW(g_layouts[i].name.c_str(), name.c_str()) == 0) {
            if (msgBox(owner, (L"Replace the layout \"" + g_layouts[i].name + L"\"?").c_str(), kAppName, MB_OKCANCEL | MB_ICONQUESTION) != IDOK)
                return -1;
            g_layouts[i] = l;
            saveLayouts();
            return (int)i;
        }
    if (g_layouts.size() >= kLayoutMax) {
        msgBox(owner, (L"There are " + std::to_wstring(kLayoutMax) + L" saved layouts already. Delete one first.").c_str(), kAppName,
               MB_OK | MB_ICONINFORMATION);
        return -1;
    }
    g_layouts.push_back(l);
    saveLayouts();
    return (int)g_layouts.size() - 1;
}

void cmdLayoutSave() { layoutSaveAs(g.frame); }

void cmdLayoutLoad(size_t i) {
    if (i >= g_layouts.size()) return;
    const SavedLayout l = g_layouts[i];  // (a copy: applying it may run messages)
    layoutApplyWindow(l.window);
    if (!dockApply(l.tree, l.floats, &l.files))
        msgBox(g.frame, (L"The layout \"" + l.name + L"\" could not be applied.").c_str(), kAppName, MB_OK | MB_ICONWARNING);
}

void cmdLayoutDelete(size_t i) {
    if (i >= g_layouts.size()) return;
    if (msgBox(g.frame, (L"Delete the layout \"" + g_layouts[i].name + L"\"?").c_str(), kAppName, MB_OKCANCEL | MB_ICONQUESTION) != IDOK) return;
    g_layouts.erase(g_layouts.begin() + (std::ptrdiff_t)i);
    saveLayouts();
}

void cmdLayoutReset() { dockApply(kDefaultTree, std::vector<std::wstring>()); }

// ---- the Layouts window (View > Layout > Manage Layouts)
//
// The saved layouts in a list, and what can be done with them: Load puts the
// selected one in use (the window stays, so several can be tried), Save
// keeps the layout in use in the selected one, Save As New under a new name.

// What a saved layout holds, for its row: how many panels it opens, how many windows float.
std::wstring layoutSummary(const SavedLayout& l) {
    int open = 0;
    bool known = false;
    const auto count = [&](const std::wstring& t, size_t from) {
        for (size_t i = from; i < t.size(); i++) {
            if (t[i] == L'+') open++;
            if (t[i] == L'+' || t[i] == L'-') known = true;
        }
    };
    count(l.tree, 0);
    for (const std::wstring& f : l.floats) {
        const size_t bar = f.find(L'|');  // (before it: where the window is, which may have a minus)
        if (bar != std::wstring::npos) count(f, bar + 1);
    }
    std::wstring s = known ? std::to_wstring(open) + (open == 1 ? L" panel open" : L" panels open") : std::wstring(L"places only");
    if (!l.floats.empty()) s += L", " + std::to_wstring(l.floats.size()) + L" floating";
    return s;
}

// Load, Save, Rename and Delete need a layout to be selected.
void layoutsButtons(HWND dlg) {
    const bool has = SendDlgItemMessageW(dlg, IDC_LAY_LIST, LB_GETCURSEL, 0, 0) != LB_ERR;
    for (int id : {IDC_LAY_LOAD, IDC_LAY_SAVE, IDC_LAY_RENAME, IDC_LAY_DELETE}) EnableWindow(GetDlgItem(dlg, id), has);
}

void layoutsFill(HWND dlg, int sel) {
    HWND lb = GetDlgItem(dlg, IDC_LAY_LIST);
    SendMessageW(lb, WM_SETREDRAW, FALSE, 0);
    SendMessageW(lb, LB_RESETCONTENT, 0, 0);
    for (const SavedLayout& l : g_layouts) SendMessageW(lb, LB_ADDSTRING, 0, (LPARAM)l.name.c_str());
    if (!g_layouts.empty()) SendMessageW(lb, LB_SETCURSEL, (WPARAM)std::clamp(sel, 0, (int)g_layouts.size() - 1), 0);
    SendMessageW(lb, WM_SETREDRAW, TRUE, 0);
    InvalidateRect(lb, nullptr, TRUE);
    layoutsButtons(dlg);
}

INT_PTR CALLBACK layoutsProc(HWND dlg, UINT msg, WPARAM wp, LPARAM lp) {
    if (msg == WM_MEASUREITEM) {  // (asked while the list is being made, before WM_INITDIALOG)
        ((MEASUREITEMSTRUCT*)lp)->itemHeight = (UINT)scRowH();
        return TRUE;
    }
    if (msg == WM_DRAWITEM && ((const DRAWITEMSTRUCT*)lp)->CtlType == ODT_LISTBOX) {
        const DRAWITEMSTRUCT* di = (const DRAWITEMSTRUCT*)lp;
        HDC dc = di->hDC;
        const RECT rc = di->rcItem;
        fillRect(dc, rc.left, rc.top, rc.right, rc.bottom, (di->itemState & ODS_SELECTED) ? g.pal.selection : g.pal.bg);
        if (di->itemID >= g_layouts.size()) return TRUE;
        const SavedLayout& l = g_layouts[di->itemID];
        HGDIOBJ of = SelectObject(dc, g.uiFont);
        SetBkMode(dc, TRANSPARENT);
        RECT r = {rc.left + scPx(8), rc.top, rc.right - scPx(8), rc.bottom};
        r.right -= scText(dc, r, layoutSummary(l), g.pal.dim, DT_RIGHT) + scPx(12);
        scText(dc, r, l.name, g.pal.fg);
        SelectObject(dc, of);
        return TRUE;
    }
    if (INT_PTR br = dialogTheme(dlg, msg, wp, lp)) return br;
    switch (msg) {
    case WM_INITDIALOG:
        layoutsFill(dlg, 0);
        return TRUE;
    case WM_COMMAND: {
        HWND lb = GetDlgItem(dlg, IDC_LAY_LIST);
        const int at = (int)SendMessageW(lb, LB_GETCURSEL, 0, 0);
        const bool has = at >= 0 && at < (int)g_layouts.size();
        UINT id = LOWORD(wp);
        if (id == IDC_LAY_LIST) {
            if (HIWORD(wp) == LBN_SELCHANGE) layoutsButtons(dlg);
            if (HIWORD(wp) != LBN_DBLCLK) return TRUE;
            id = IDC_LAY_LOAD;  // a double click loads
        }
        switch (id) {
        case IDOK:
        case IDC_LAY_LOAD: {
            if (!has) return TRUE;
            const SavedLayout l = g_layouts[(size_t)at];  // (a copy: applying it may run messages)
            layoutApplyWindow(l.window);
            if (!dockApply(l.tree, l.floats, &l.files))
                msgBox(dlg, (L"The layout \"" + l.name + L"\" could not be applied.").c_str(), kAppName, MB_OK | MB_ICONWARNING);
            SetActiveWindow(dlg);  // the windows were made anew: this one stays in front, with the keys
            SetFocus(lb);
            return TRUE;
        }
        case IDC_LAY_SAVE: {
            if (!has) return TRUE;
            const std::wstring q = L"Save the layout in use as \"" + g_layouts[(size_t)at].name + L"\"?\n\nWhat it held is replaced.";
            if (msgBox(dlg, q.c_str(), kAppName, MB_OKCANCEL | MB_ICONQUESTION) != IDOK) return TRUE;
            dockCapture(g_layouts[(size_t)at].tree, g_layouts[(size_t)at].floats);
            layoutCaptureFiles(g_layouts[(size_t)at].files);
            g_layouts[(size_t)at].window = layoutCaptureWindow();
            saveLayouts();
            layoutsFill(dlg, at);
            return TRUE;
        }
        case IDC_LAY_SAVEAS: {
            const int i = layoutSaveAs(dlg);
            if (i >= 0) layoutsFill(dlg, i);
            SetFocus(lb);
            return TRUE;
        }
        case IDC_LAY_RENAME: {
            if (!has) return TRUE;
            std::wstring name = g_layouts[(size_t)at].name;
            if (!inputBox(dlg, L"Rename Layout", L"Name:", name)) return TRUE;
            layoutCleanName(name);
            if (name.empty()) return TRUE;
            for (size_t i = 0; i < g_layouts.size(); i++)
                if ((int)i != at && lstrcmpiW(g_layouts[i].name.c_str(), name.c_str()) == 0) {
                    msgBox(dlg, (L"There is a layout called \"" + g_layouts[i].name + L"\" already.").c_str(), kAppName, MB_OK | MB_ICONINFORMATION);
                    return TRUE;
                }
            g_layouts[(size_t)at].name = name;
            saveLayouts();
            layoutsFill(dlg, at);
            return TRUE;
        }
        case IDC_LAY_DELETE: {
            if (!has) return TRUE;
            if (msgBox(dlg, (L"Delete the layout \"" + g_layouts[(size_t)at].name + L"\"?").c_str(), kAppName, MB_OKCANCEL | MB_ICONQUESTION) != IDOK)
                return TRUE;
            g_layouts.erase(g_layouts.begin() + (std::ptrdiff_t)at);
            saveLayouts();
            layoutsFill(dlg, at);
            SetFocus(lb);  // (the button may be disabled now)
            return TRUE;
        }
        case IDC_LAY_RESET:
            dockApply(kDefaultTree, std::vector<std::wstring>());
            SetActiveWindow(dlg);
            SetFocus(lb);
            return TRUE;
        case IDCANCEL:
            EndDialog(dlg, 0);
            return TRUE;
        }
        break;
    }
    }
    return FALSE;
}

void cmdLayouts() { DialogBoxParamW(g.inst, MAKEINTRESOURCEW(IDD_LAYOUTS), g.frame, layoutsProc, 0); }

void dockTheme() {
    for (auto& r : D.floats)
        if (r->host) {
            themeWindow(r->host, g.pal.dark);
            RedrawWindow(r->host, nullptr, nullptr, RDW_INVALIDATE | RDW_FRAME | RDW_ALLCHILDREN);
        }
    for (auto& t : g.tabs)
        if (t->view) {
        }
    if (D.ready) layoutAllRoots();  // the tab rows follow the font
    for (DockGroup* gr : allGroups()) InvalidateRect(gr->wnd, nullptr, TRUE);
    if (D.back) InvalidateRect(D.back, nullptr, TRUE);
}


void layoutFrame() {
    if (!g.d) return;  // no tab yet (the window is still being set up)
    RECT rc;
    GetClientRect(g.frame, &rc);
    const int statusTop = std::max<int>(0, rc.bottom - g.statusH);
    const int headerTop = titleH() + tabBarH();  // (the diff's header is the file's: see docAttach)
    const int fb = 0;  // (the find bar is the file's: see docAttach)
    SetRectEmpty(&g.sideSplitRect);
    g.sideShown = sideVisible();
    // Everything between the bars and the status bar is the docking's.
    D.main.area = {0, headerTop + fb, rc.right, std::max<int>(headerTop + fb, statusTop)};
    if (D.ready) layoutAllRoots();
    RECT s = {0, statusTop, rc.right, rc.bottom};
    InvalidateRect(g.frame, &s, FALSE);
    RECT hd = {0, 0, rc.right, headerTop};
    InvalidateRect(g.frame, &hd, FALSE);
}

// ====================================================================== tabs

DocState* tabByVcsGen(unsigned gen) {
    for (auto& t : g.tabs)
        if (t->vcsGen == gen) return t.get();
    return nullptr;
}

int tabIndex(const DocState* d) {
    for (size_t i = 0; i < g.tabs.size(); i++)
        if (g.tabs[i].get() == d) return (int)i;
    return -1;
}

void invalidateTabs() {
    if (!g.frame) return;
    RECT r = {0, 0, 32767, titleH() + tabBarH()};
    InvalidateRect(g.frame, &r, FALSE);
    dockInvalidate();  // the tabs themselves, and the files shown beside the one being edited
}

std::wstring tabTitle(const DocState* d) {
    std::wstring t = d->path.empty() ? L"Untitled" : fileNameOf(d->path);
    return d->doc.modified() ? t + L" \x2022" : t;
}

// Shows tab `i`: the view state lives in each tab, so this is just a pointer swap.
void activateTab(int i) {
    if (i < 0 || i >= (int)g.tabs.size()) return;
    if (g.tabs[(size_t)i].get() != g.d && busy()) {  // the wait belongs to the tab in front: this one follows it
        DocState* want = g.tabs[(size_t)i].get();
        deferWhileBusy([want]() {
            for (size_t k = 0; k < g.tabs.size(); k++)
                if (g.tabs[k].get() == want) activateTab((int)k);
        });
        return;
    }
    if (g.tabs[(size_t)i].get() == g.d) return;
    DocState* was = g.d;
    g.d = g.tabs[(size_t)i].get();
    docCurrent(was);  // its view is the editor now, its tab comes to the front of its group
    KillTimer(g.frame, kTimerIndex);
    if (g.d->indexing) SetTimer(g.frame, kTimerIndex, 200, nullptr);
    g.hoverHunk = g.hoverChoice = -1;
    g.hint.clear();
    recomputeDiff();
    relayout();
    refresh(false);
    invalidateTabs();
    InvalidateRect(g.diffPane, nullptr, FALSE);
    InvalidateRect(g.strip, nullptr, FALSE);
    layoutFrame();
    updateSidePane();
    docFocus();
    PostMessageW(g.frame, WM_APP_DISKCHECK, 0, 0);  // changed on disk while in the background?
    termFollowFile();
    dockOpenLater();  // source-control panels of the layout that wait for a file they can show
    scFollowFile();
}

// A new empty tab, made active.
void addTab() {
    DocState* was = g.d;
    g.tabs.push_back(std::make_unique<DocState>());
    g.d = g.tabs.back().get();
    docAttach(g.d);  // its view and its tab, in the group files open in
    if (was && was->view) InvalidateRect(was->view, nullptr, FALSE);
    newDocument();
    layoutFrame();
    invalidateTabs();
}

bool isPristine(const DocState* d) { return d->path.empty() && !d->doc.modified() && d->doc.size() == 0; }

// Opens `path` in a tab: switches to it if it is already open, reuses an
// empty Untitled tab, otherwise adds one.
bool openInTab(const std::wstring& path) {
    if (deferWhileBusy([path]() { openInTab(path); })) return false;  // opened as soon as the wait is over
    for (size_t i = 0; i < g.tabs.size(); i++)
        if (_wcsicmp(g.tabs[i]->path.c_str(), path.c_str()) == 0) {
            activateTab((int)i);
            return true;
        }
    DocState* prev = g.d;
    bool added = false;
    if (!isPristine(g.d)) {
        g.tabs.push_back(std::make_unique<DocState>());
        g.d = g.tabs.back().get();
        docAttach(g.d);
        newDocument();
        added = true;
    }
    if (!openPath(path, false)) {
        if (added) {
            docDetach(g.tabs.back().get());
            g.tabs.pop_back();
            g.d = prev;
            docCurrent(nullptr);
            layoutFrame();
            refresh(false);
        }
        invalidateTabs();
        return false;
    }
    addRecent(path);
    // An empty Untitled tab was reused: its terminal, if it had one, belongs to no file.
    if (!added && g.term) termClose((UINT_PTR)g.d);
    termFollowFile();
    if (prev && prev != g.d && prev->view) InvalidateRect(prev->view, nullptr, FALSE);
    layoutFrame();
    invalidateTabs();
    InvalidateRect(g.diffPane, nullptr, FALSE);
    return true;
}

// Closes tab `i`, asking to save first. Returns false if cancelled.
bool closeTab(int i) {
    if (i < 0 || i >= (int)g.tabs.size()) return true;
    DocState* keep = g.d;
    g.d = g.tabs[(size_t)i].get();
    const bool ok = confirmDiscard();
    if (!ok) {
        g.d = keep;
        return false;
    }
    const bool wasActive = keep == g.d;
    g.d = keep;
    if (g.tabs.size() == 1) {  // the last tab becomes an empty Untitled
        if (g.term) termClose((UINT_PTR)g.d);  // and gets a new terminal when it needs one
        newDocument();
        termFollowFile();
        invalidateTabs();
        return true;
    }
    if (!g.tabs[(size_t)i]->path.empty()) {
        const DocState* t = g.tabs[(size_t)i].get();
        g.closed.push_back({t->path, t->caret, t->top});
        if (g.closed.size() > 30) g.closed.erase(g.closed.begin());
    }
    DocState* beside = docNeighbor(g.tabs[(size_t)i].get());  // the tab next to it in its group
    const bool hadKeys = GetFocus() == g.tabs[(size_t)i]->view;
    std::unique_ptr<DocState> dead = std::move(g.tabs[(size_t)i]);
    g.tabs.erase(g.tabs.begin() + i);
    docDetach(dead.get());  // its tab and its view go (and its group, if that was all it held)
    if (wasActive) {
        g.d = nullptr;
        int next = std::min(i, (int)g.tabs.size() - 1);
        g.d = beside ? beside : g.tabs[(size_t)next].get();
        docCurrent(nullptr);
        KillTimer(g.frame, kTimerIndex);
        if (g.d->indexing) SetTimer(g.frame, kTimerIndex, 200, nullptr);
        recomputeDiff();
        layoutFrame();
        refresh(false);
        if (hadKeys || !GetFocus()) docFocus();
    } else {
        layoutFrame();
    }
    dead->index.reset();  // stop its worker before the file it reads is released
    if (g.term) termClose((UINT_PTR)dead.get());  // its terminal goes with it
    dead.reset();
    termFollowFile();
    invalidateTabs();
    InvalidateRect(g.diffPane, nullptr, FALSE);
    InvalidateRect(g.strip, nullptr, FALSE);
    return true;
}

// The editor's window has no tab row of its own any more: every dock group
// draws the tabs of what is in it (paintGroup). What the window still asks
// about tabs of its own finds none.
void paintTabs(HDC) {
    g.tabRects.clear();
    g.tabCloseRects.clear();
    SetRectEmpty(&g.tabListRect);
}

// The ▾ at the end of a full tab row: every tab, the open one ticked.
void showTabList() {
    HMENU m = CreatePopupMenu();
    for (size_t i = 0; i < g.tabs.size(); i++) {
        const DocState* t = g.tabs[i].get();
        std::wstring label = tabTitle(t);
        if (!t->path.empty()) label += L"\t" + parentFolder(t->path);
        std::wstring safe;
        for (wchar_t c : label) {
            if (c == L'&') safe += L'&';
            safe += c;
        }
        AppendMenuW(m, MF_STRING | (t == g.d ? MF_CHECKED : 0), (UINT)(i + 1), safe.c_str());
    }
    POINT pt = {g.tabListRect.right, g.tabListRect.bottom};
    ClientToScreen(g.frame, &pt);
    g.tabListPress = true;
    InvalidateRect(g.frame, &g.tabListRect, FALSE);
    UINT cmd = (UINT)trackMenu(m, TPM_RETURNCMD | TPM_RIGHTALIGN | TPM_TOPALIGN | TPM_NONOTIFY, pt.x, pt.y, g.frame, nullptr);
    g.tabListPress = false;
    InvalidateRect(g.frame, &g.tabListRect, FALSE);
    DestroyMenu(m);
    if (cmd) activateTab((int)cmd - 1);
}

void fvReveal(const std::wstring& file);

// Right-click on a tab, or on the empty part of the tab row (`tab` is -1 then).
void showTabMenu(int tab, POINT screen) {
    enum { T_CLOSE = 1, T_CLOSEOTHERS, T_CLOSERIGHT, T_CLOSEALL, T_REOPEN, T_NEW, T_SAVE, T_LEFT, T_RIGHT };
    const int n = (int)g.tabs.size();
    const DocState* t = tab >= 0 && tab < n ? g.tabs[(size_t)tab].get() : nullptr;
    const bool file = t && !t->path.empty();
    const std::wstring path = t ? t->path : std::wstring();
    HMENU m = CreatePopupMenu();
    auto item = [&](UINT id, const wchar_t* text, bool enabled = true) {
        AppendMenuW(m, MF_STRING | (enabled ? 0 : MF_GRAYED), id, text);
    };
    auto sep = [&]() { AppendMenuW(m, MF_SEPARATOR, 0, nullptr); };
    if (t) {
        item(T_CLOSE, L"&Close\tCtrl+W");
        item(T_CLOSEOTHERS, L"Close &Other Tabs", n > 1);
        item(T_CLOSERIGHT, L"Close Tabs to the &Right", tab < n - 1);
    }
    item(T_CLOSEALL, L"Close &All Tabs");
    item(T_REOPEN, L"Reopen Closed &Tab\tCtrl+Shift+T", !g.closed.empty());
    item(T_NEW, L"&New Tab\tCtrl+T");
    if (t) {
        sep();
        item(T_SAVE, L"&Save\tCtrl+S", t->doc.modified() || t->path.empty());
    }
    // What can be done with the file, as everywhere files are shown.
    FileMenu fm;
    if (file) {
        fm.count = 1;
        fm.first = path;
        fm.open = false;
        fm.onDisk = GetFileAttributesW(path.c_str()) != INVALID_FILE_ATTRIBUTES;
        if (t->vcs.kind == VcsKind::Git) fm.kind = 1;
        else if (t->vcs.kind == VcsKind::Perforce) fm.kind = 2;
        else if (!t->vcsPending) fm.kind = 0;
        fileMenuAdd(m, fm);
    }
    if (t) {
        sep();
        item(T_LEFT, L"Move &Left\tCtrl+Shift+PgUp", tab > 0);
        item(T_RIGHT, L"Move Ri&ght\tCtrl+Shift+PgDn", tab < n - 1);
    }
    const UINT cmd = (UINT)trackMenu(m, TPM_RETURNCMD | TPM_RIGHTBUTTON | TPM_NONOTIFY, screen.x, screen.y, g.frame, nullptr);
    DestroyMenu(m);
    if (file && fileMenuRun(cmd, fm, [path]() { return std::vector<std::wstring>(1, path); }, g.frame, screen)) return;
    switch (cmd) {
    case 0: break;
    case T_CLOSE: closeTab(tab); break;
    case T_CLOSERIGHT:
        for (int i = (int)g.tabs.size() - 1; i > tab; i--)
            if (!closeTab(i)) break;
        break;
    case T_CLOSEALL:
        for (int i = (int)g.tabs.size() - 1; i >= 0; i--)
            if (!closeTab(i)) break;
        break;
    case T_NEW: onCommand(IDM_NEWTAB); break;
    case T_REOPEN: onCommand(IDM_REOPENTAB); break;
    default:
        // The rest are commands on the file in front: the clicked tab comes to the front first.
        activateTab(tab);
        if (cmd == T_CLOSEOTHERS) onCommand(IDM_CLOSEOTHERS);
        else if (cmd == T_SAVE) onCommand(IDM_SAVE);
        else if (cmd == T_LEFT) onCommand(IDM_MOVETABLEFT);
        else if (cmd == T_RIGHT) onCommand(IDM_MOVETABRIGHT);
        break;
    }
}

int tabAt(POINT pt, bool* onClose) {
    for (size_t i = 0; i < g.tabRects.size(); i++)
        if (PtInRect(&g.tabRects[i], pt)) {
            if (onClose) *onClose = PtInRect(&g.tabCloseRects[i], pt) != 0;
            return (int)i;
        }
    return -1;
}

void setZoom(int pt) {
    pt = std::max(6, std::min(72, pt));
    if (pt == g.fontPt) return;
    g.fontPt = pt;
    makeFonts();
    themeBars();  // the UI font was made anew: everything that holds it gets the new one
    scTheme();
    if (g.term) termSetStyle(g.font, g.uiFont, g.cw, g.ch, 0, g.pal);
    fvTheme();
    dockTheme();
    themeSidePane();
    refresh(false);  // the view stays where it is (the top line stays the top line), as in VS Code; the caret need not be on screen
}

void setWrap(bool on) {
    g.wrap = on;
    g.d->hcol = 0;
    ShowScrollBar(g.view, SB_HORZ, on ? FALSE : TRUE);
    refresh(false);  // (the top line stays where it is)
}

void cmdFont() {
    std::wstring face = g.fontFace;
    int pt = g.fontPt;
    if (!uiFontDialog(g.frame, face, pt)) return;
    g.fontFace = face;
    g.fontPt = std::max(6, std::min(72, pt));
    makeFonts();
    themeBars();
    scTheme();
    themeSidePane();
    refresh(false);
}

INT_PTR CALLBACK aboutProc(HWND dlg, UINT msg, WPARAM wp, LPARAM lp) {
    if (INT_PTR br = dialogTheme(dlg, msg, wp, lp)) return br;
    static HFONT titleFont = nullptr;
    switch (msg) {
    case WM_INITDIALOG: {
        // The name in a larger, bold version of the UI font.
        LOGFONTW lf = {};
        GetObjectW(g.uiFont, sizeof(lf), &lf);
        lf.lfHeight = lf.lfHeight * 16 / 10;
        lf.lfWeight = FW_BOLD;
        if (titleFont) DeleteObject(titleFont);
        titleFont = CreateFontIndirectW(&lf);
        SendDlgItemMessageW(dlg, IDC_ABOUT_TITLE, WM_SETFONT, (WPARAM)titleFont, TRUE);
        // A big, sharp icon.
        int sz = MulDiv(32, (int)GetDpiForWindow(dlg), 96);
        HICON icon = nullptr;
        LoadIconWithScaleDown(g.inst, MAKEINTRESOURCEW(IDI_APP), sz, sz, &icon);
        if (icon) SendDlgItemMessageW(dlg, IDC_ABOUT_ICON, STM_SETICON, (WPARAM)icon, 0);
        SetDlgItemTextW(dlg, IDC_ABOUT_VERSION, L"Version " JN_WIDEN(APP_VERSION_STRING));
        return TRUE;
    }
    case WM_NOTIFY: {
        NMHDR* nm = (NMHDR*)lp;
        if (nm->idFrom == IDC_ABOUT_LINK && (nm->code == NM_CLICK || nm->code == NM_RETURN)) {
            ShellExecuteW(nullptr, L"open", ((PNMLINK)lp)->item.szUrl, nullptr, nullptr, SW_SHOWNORMAL);
            return TRUE;
        }
        break;
    }
    case WM_COMMAND:
        if (LOWORD(wp) == IDC_ABOUT_UPDATE) {
            EndDialog(dlg, IDOK);
            PostMessageW(g.frame, WM_COMMAND, IDM_CHECKUPDATES, 0);
            return TRUE;
        }
        if (LOWORD(wp) == IDOK || LOWORD(wp) == IDCANCEL) {
            EndDialog(dlg, LOWORD(wp));
            return TRUE;
        }
        break;
    }
    return FALSE;
}

// Where the caret is drawn, in view coordinates (for the keyboard context menu).
POINT caretPoint() {
    POINT pt = {g.gutterPx, 0};
    for (size_t i = 0; i < g.rows.size(); i++) {
        if (!g.rowFill[i] && rowHas(g.d->doc, g.rows[i], g.d->caret)) {
            int col = colOf(g.d->doc, g.rows[i], g.d->caret, cfg());
            pt.x = std::max(g.gutterPx, g.gutterPx + (col - g.d->hcol) * g.cw);
            pt.y = (int)(i + 1) * g.ch;
            break;
        }
    }
    return pt;
}

// The right-click menu: everything that applies to the selection or the caret.
void showEditorMenu(POINT screen) {
    const bool sel = hasSel(), ro = false;
    (void)ro;
    HMENU m = CreatePopupMenu();
    auto item = [&](HMENU into, UINT id, const wchar_t* text, bool enabled = true) {
        AppendMenuW(into, MF_STRING | (enabled ? 0 : MF_GRAYED), id, text);
    };
    auto sep = [&](HMENU into) { AppendMenuW(into, MF_SEPARATOR, 0, nullptr); };
    item(m, IDM_UNDO, L"&Undo\tCtrl+Z", g.d->doc.canUndo());
    item(m, IDM_REDO, L"&Redo\tCtrl+Y", g.d->doc.canRedo());
    sep(m);
    item(m, IDM_CUT, sel ? L"Cu&t\tCtrl+X" : L"Cu&t Line\tCtrl+X");
    item(m, IDM_COPY, sel ? L"&Copy\tCtrl+C" : L"&Copy Line\tCtrl+C");
    item(m, IDM_PASTE, L"&Paste\tCtrl+V", IsClipboardFormatAvailable(CF_UNICODETEXT) != 0);
    item(m, IDM_DELETE, L"&Delete\tDel", sel);
    sep(m);
    item(m, IDM_SELECTALL, L"Select &All\tCtrl+A");
    item(m, IDM_SELECTWORD, L"Select &Word");
    item(m, IDM_TOGGLECOMMENT, L"Toggle C&omment\tCtrl+/", g.d->lang != nullptr);
    sep(m);
    // Selection: case, find more of it.
    item(m, IDM_UPPER, L"Make Upperca&se\tCtrl+Shift+U", sel);
    item(m, IDM_LOWER, L"Make &Lowercase\tCtrl+U", sel);
    item(m, IDM_FINDWORD, sel ? L"Find &Next of Selection\tCtrl+F3" : L"Find &Next of Word\tCtrl+F3");
    item(m, IDM_FINDWORD_PREV, sel ? L"Find Pre&vious of Selection\tCtrl+Shift+F3" : L"Find Pre&vious of Word\tCtrl+Shift+F3");
    sep(m);
    HMENU line = CreatePopupMenu();
    item(line, IDM_LINE_DUP, sel ? L"D&uplicate Selection\tCtrl+D" : L"D&uplicate Line\tCtrl+D");
    item(line, IDM_LINE_DELETE, L"&Delete Line\tCtrl+Shift+L");
    sep(line);
    item(line, IDM_LINE_UP, L"Move U&p\tAlt+Up");
    item(line, IDM_LINE_DOWN, L"Move Dow&n\tAlt+Down");
    sep(line);
    item(line, IDM_OUTDENT, L"&Outdent\tShift+Tab");
    item(line, IDM_LINE_ABOVE, L"Insert Line &Above\tCtrl+Enter");
    item(line, IDM_LINE_BELOW, L"Insert Line &Below\tCtrl+Shift+Enter");
    AppendMenuW(m, MF_POPUP, (UINT_PTR)line, sel ? L"L&ines" : L"L&ine");
    item(m, IDM_BRACKET, L"Go To Matching &Bracket\tCtrl+]");
    // Version control and views, when they apply to this file.
    const bool vcs = g.d->vcs.kind != VcsKind::None && !g.d->vcs.toolMissing;
    if (vcs || sideKind() != SIDE_NONE) sep(m);
    if (vcs) {
        item(m, IDM_DIFF, g.diffOn ? L"Hide Di&ff\tF8" : L"Show Di&ff\tF8");
        item(m, IDM_VCS_HISTORY, L"File &History...\tCtrl+Shift+H", g.d->vcs.tracked);
        if (g.diffOn) item(m, IDM_REVERTCHANGE, L"Use Depot Version of This Chan&ge\tCtrl+R", !g.d->hunks.empty());
    }
    if (sideKind() == SIDE_MD) item(m, IDM_SIDEVIEW, sideVisible() ? L"Hide Mar&kdown Preview\tCtrl+Shift+V" : L"Mar&kdown Preview\tCtrl+Shift+V");
    else if (sideKind() != SIDE_NONE) item(m, IDM_SIDEVIEW, sideVisible() ? L"Hide Data Vi&ew\tCtrl+Shift+V" : L"Data Vi&ew\tCtrl+Shift+V");

    // The file itself: what can be done with it, as everywhere files are shown.
    FileMenu fm;
    const std::wstring path = g.d->path;
    if (!path.empty()) {
        fm.count = 1;
        fm.first = path;
        fm.open = false;
        fm.onDisk = GetFileAttributesW(path.c_str()) != INVALID_FILE_ATTRIBUTES;
        if (g.d->vcs.kind == VcsKind::Git) fm.kind = 1;
        else if (g.d->vcs.kind == VcsKind::Perforce) fm.kind = 2;
        else if (!g.d->vcsPending) fm.kind = 0;
        HMENU file = CreatePopupMenu();
        fileMenuAdd(file, fm);
        sep(m);
        AppendMenuW(m, MF_POPUP, (UINT_PTR)file, L"Fi&le");
    }
    UINT cmd = (UINT)trackMenu(m, TPM_RETURNCMD | TPM_RIGHTBUTTON | TPM_NONOTIFY, screen.x, screen.y, g.frame, nullptr);
    DestroyMenu(m);
    if (!path.empty() && fileMenuRun(cmd, fm, [path]() { return std::vector<std::wstring>(1, path); }, g.frame, screen)) return;
    if (cmd) onCommand((int)cmd);
}

// ====================================================================== folder view (F6)
//
// The folders and files around the current file, on the left. ".." goes up a
// folder, expanding a folder goes down, a click on a file opens it, a double
// click (or Enter) on a folder shows that folder instead. It follows the file
// in front: switching tabs selects that file, going to another folder when
// the file is not below the one shown.


const UINT WM_APP_FOLDER = WM_APP + 50;  // wParam: node to act on (after a click)

std::wstring parentFolder(const std::wstring& p) {
    std::wstring s = p;
    while (s.size() > 3 && (s.back() == L'\\' || s.back() == L'/')) s.pop_back();
    if (s.size() <= 3 && s.size() >= 2 && s[1] == L':') return L"";  // a drive: nothing above
    size_t k = s.find_last_of(L"\\/");
    if (k == std::wstring::npos) return L"";
    if (k == 2 && s[1] == L':') return s.substr(0, 3);  // "C:\"
    if (k == 0) return L"";
    return s.substr(0, k);
}

std::wstring joinPath(const std::wstring& dir, const std::wstring& name) {
    if (!dir.empty() && (dir.back() == L'\\' || dir.back() == L'/')) return dir + name;
    return dir + L"\\" + name;
}

std::wstring leafName(const std::wstring& p) {
    std::wstring s = p;
    while (s.size() > 3 && (s.back() == L'\\' || s.back() == L'/')) s.pop_back();
    size_t k = s.find_last_of(L"\\/");
    return k == std::wstring::npos || s.size() <= 3 ? s : s.substr(k + 1);
}

// The number of a path's icon (paintFileIcon draws it). Files: one per
// extension; folders, open folders and drives one each.
int shellIcon(const std::wstring& p, bool dir, bool open) {
    const bool drive = p.size() <= 3 && p.size() >= 2 && p[1] == L':';
    IconKind k;
    if (drive) {
        k.kind = 3;
    } else if (dir) {
        k.kind = open ? 2 : 1;
    } else {
        const size_t slash = p.find_last_of(L"\\/"), dot = p.find_last_of(L'.');
        const size_t from = slash == std::wstring::npos ? 0 : slash + 1;
        // ".gitignore": the whole name is the type
        if (dot != std::wstring::npos && dot >= from && dot + 1 < p.size()) k.ext = p.substr(dot + 1);
        if (!k.ext.empty()) CharLowerBuffW(&k.ext[0], (DWORD)k.ext.size());
    }
    std::lock_guard<std::mutex> lk(g_iconsMu);
    for (size_t i = 0; i < g_icons.size(); i++)
        if (g_icons[i].kind == k.kind && g_icons[i].ext == k.ext) return (int)i;
    g_icons.push_back(k);
    return (int)g_icons.size() - 1;
}

HTREEITEM fvAdd(HTREEITEM parent, const std::wstring& label, const std::wstring& path, int kind) {
    g_fv.nodes.push_back({path, kind, false});
    TVINSERTSTRUCTW is = {};
    is.hParent = parent;
    is.hInsertAfter = TVI_LAST;
    is.item.mask = TVIF_TEXT | TVIF_PARAM | TVIF_CHILDREN | TVIF_IMAGE | TVIF_SELECTEDIMAGE;
    is.item.pszText = (LPWSTR)label.c_str();
    is.item.lParam = (LPARAM)(g_fv.nodes.size() - 1);
    is.item.cChildren = kind == 1 ? 1 : 0;
    is.item.iImage = shellIcon(path, kind != 0, false);
    is.item.iSelectedImage = kind == 1 ? shellIcon(path, true, true) : is.item.iImage;
    return TreeView_InsertItem(g_fv.tree, &is);
}

// Folders first, then files, each by name; hidden and system ones left out.
void fvFill(HTREEITEM item, size_t node) {
    if (fvFillProject(item, node)) return;  // a project: its own list, not the disk
    g_fv.nodes[node].filled = true;
    const std::wstring dir = g_fv.nodes[node].path;
    struct E { std::wstring name; bool dir; u64 size; };
    std::vector<E> list;
    WIN32_FIND_DATAW fd;
    HANDLE h = FindFirstFileExW(joinPath(dir, L"*").c_str(), FindExInfoBasic, &fd, FindExSearchNameMatch, nullptr, FIND_FIRST_EX_LARGE_FETCH);
    if (h != INVALID_HANDLE_VALUE) {
        do {
            if (!wcscmp(fd.cFileName, L".") || !wcscmp(fd.cFileName, L"..")) continue;
            if (fd.dwFileAttributes & (FILE_ATTRIBUTE_HIDDEN | FILE_ATTRIBUTE_SYSTEM)) continue;
            list.push_back({fd.cFileName, (fd.dwFileAttributes & FILE_ATTRIBUTE_DIRECTORY) != 0,
                            ((u64)fd.nFileSizeHigh << 32) | fd.nFileSizeLow});
        } while (list.size() < 20000 && FindNextFileW(h, &fd));
        FindClose(h);
    }
    std::sort(list.begin(), list.end(), [](const E& a, const E& b) {
        if (a.dir != b.dir) return a.dir;
        return CompareStringOrdinal(a.name.c_str(), -1, b.name.c_str(), -1, TRUE) == CSTR_LESS_THAN;
    });
    for (const E& e : list) {
        // Files show their size: "main.cpp (1.5 MB)".
        std::wstring label = e.name;
        if (!e.dir) label += L"  (" + (e.size < 1024 ? std::to_wstring(e.size) + L" B" : humanSize(e.size)) + L")";
        fvAdd(item, label, joinPath(dir, e.name), e.dir ? 1 : 0);
    }
    if (list.empty()) {
        TVITEMW it = {};
        it.mask = TVIF_CHILDREN;
        it.hItem = item;
        it.cChildren = 0;
        TreeView_SetItem(g_fv.tree, &it);
    }
}

size_t fvNodeOf(HTREEITEM item) {
    TVITEMW it = {};
    it.mask = TVIF_PARAM;
    it.hItem = item;
    TreeView_GetItem(g_fv.tree, &it);
    return (size_t)it.lParam;
}

// Opens a folder in the tree, listing it first if needed.
void fvOpen(HTREEITEM item) {
    const size_t n = fvNodeOf(item);
    if (n < g_fv.nodes.size() && !g_fv.nodes[n].filled) fvFill(item, n);
    TreeView_Expand(g_fv.tree, item, TVE_EXPAND);
}

// Drawing of the folder view off / on again. Counted: a rebuild that turns
// it off around steps that turn it off and on themselves stays off until the
// rebuild is done, so the tree never shows half-built (no flashing when
// files change on disk).
int g_fvFrozen = 0;
void fvRedraw(bool on) {
    if (!g_fv.tree) return;
    if (!on) {
        if (g_fvFrozen++ == 0) SendMessageW(g_fv.tree, WM_SETREDRAW, FALSE, 0);
    } else if (g_fvFrozen > 0 && --g_fvFrozen == 0) {
        SendMessageW(g_fv.tree, WM_SETREDRAW, TRUE, 0);
    }
}

// The tree: ".." to go up, then every drive (closed), except the one holding
// `root`, which is opened down to it. `root` is the folder searches look in;
// it shows in bold.
void fvSetRoot(const std::wstring& root) {
    if (g_fv.proj) {
        if (_wcsicmp(root.c_str(), projRoot(g_fv.proj).c_str()) == 0) {
            fvShowProject();
            return;
        }
        g_fv.proj = nullptr;  // somewhere else: folders on disk
        g_fvBar.placeholder = L"Search files";
    }
    g_fv.root = root;
    fvRedraw(false);
    g_fv.revealing = true;
    TreeView_DeleteAllItems(g_fv.tree);
    g_fv.nodes.clear();
    const std::wstring up = parentFolder(root);
    if (!up.empty()) fvAdd(TVI_ROOT, L"..", up, 2);
    HTREEITEM drive = nullptr;
    wchar_t buf[512] = {};
    const DWORD n = GetLogicalDriveStringsW(511, buf);
    for (const wchar_t* d = buf; n && *d; d += wcslen(d) + 1) {
        const std::wstring path = d;  // "C:\"
        HTREEITEM it = fvAdd(TVI_ROOT, path.substr(0, 2), path, 1);
        if (root.size() >= 2 && _wcsnicmp(root.c_str(), path.c_str(), 2) == 0) drive = it;
    }
    HTREEITEM item = drive;
    if (item) {
        std::wstring rest = root.size() > 3 ? root.substr(3) : L"";
        while (item && !rest.empty()) {
            size_t k = rest.find_first_of(L"\\/");
            const std::wstring part = rest.substr(0, k);
            rest = k == std::wstring::npos ? L"" : rest.substr(k + 1);
            if (part.empty()) continue;
            fvOpen(item);
            HTREEITEM c = TreeView_GetChild(g_fv.tree, item), found = nullptr;
            for (; c; c = TreeView_GetNextSibling(g_fv.tree, c))
                if (_wcsicmp(leafName(g_fv.nodes[fvNodeOf(c)].path).c_str(), part.c_str()) == 0) {
                    found = c;
                    break;
                }
            item = found;
        }
    }
    if (!item) item = fvAdd(TVI_ROOT, leafName(root), root, 1);  // not on a drive letter (\\server\share)
    g_fv.rootItem = item;
    fvOpen(item);
    TreeView_SetItemState(g_fv.tree, item, TVIS_BOLD, TVIS_BOLD);
    g_fv.revealing = false;
    fvRedraw(true);
    TreeView_SelectSetFirstVisible(g_fv.tree, item);  // the folder at the top; its drive and parents above it
    InvalidateRect(g_fv.tree, nullptr, TRUE);
}

bool isUnder(const std::wstring& path, const std::wstring& folder) {
    if (folder.empty() || path.size() <= folder.size()) return false;
    if (_wcsnicmp(path.c_str(), folder.c_str(), folder.size()) != 0) return false;
    const wchar_t c = path[folder.size()];
    return c == L'\\' || c == L'/' || folder.back() == L'\\';
}

// Shows `file` in the tree (opening the folders on the way) and selects it.
void fvReveal(const std::wstring& file) {
    if (!g_fv.tree || file.empty()) return;
    if (!isUnder(file, g_fv.root)) fvSetRoot(parentFolder(file));
    HTREEITEM item = g_fv.rootItem;
    std::wstring rest = file.substr(g_fv.root.size());
    while (!rest.empty() && (rest[0] == L'\\' || rest[0] == L'/')) rest.erase(0, 1);
    g_fv.revealing = true;
    while (item && !rest.empty()) {
        size_t k = rest.find_first_of(L"\\/");
        const std::wstring part = rest.substr(0, k);
        rest = k == std::wstring::npos ? L"" : rest.substr(k + 1);
        fvOpen(item);
        HTREEITEM c = TreeView_GetChild(g_fv.tree, item), found = nullptr;
        for (; c; c = TreeView_GetNextSibling(g_fv.tree, c))
            if (_wcsicmp(leafName(g_fv.nodes[fvNodeOf(c)].path).c_str(), part.c_str()) == 0) {
                found = c;
                break;
            }
        item = found;
    }
    if (item) {
        TreeView_SelectItem(g_fv.tree, item);
        TreeView_EnsureVisible(g_fv.tree, item);
    }
    g_fv.revealing = false;
}

void fvTheme() {
    scriptsTheme();
    if (!g_fv.tree) return;
    treeModern(g_fv.tree);
    TreeView_SetBkColor(g_fv.tree, g.pal.bg);
    TreeView_SetTextColor(g_fv.tree, g.pal.fg);
    SendMessageW(g_fv.tree, WM_SETFONT, (WPARAM)g.uiFont, TRUE);
    InvalidateRect(g_fv.tree, nullptr, TRUE);
    if (g_fv.splitter) InvalidateRect(g_fv.splitter, nullptr, FALSE);
}

// What a click, Enter or a double click does to node `n`.
void fvActivate(size_t n, bool open, bool withProgram = false) {
    if (n >= g_fv.nodes.size()) return;
    const FolderView::Node node = g_fv.nodes[n];
    if (node.kind == 2) {  // "..": the folder above, with the one we came from selected
        const std::wstring from = g_fv.root;
        fvSetRoot(node.path);
        g_fv.revealing = true;
        for (HTREEITEM c = TreeView_GetChild(g_fv.tree, g_fv.rootItem); c; c = TreeView_GetNextSibling(g_fv.tree, c))
            if (_wcsicmp(g_fv.nodes[fvNodeOf(c)].path.c_str(), from.c_str()) == 0) {
                TreeView_SelectItem(g_fv.tree, c);
                TreeView_EnsureVisible(g_fv.tree, c);
            }
        g_fv.revealing = false;
        if (g_fv.searching) fvStartSearch();
    } else if (node.kind == 1 && g_fv.proj) {
        // A project's folders open and close in place: the project stays the root.
        HTREEITEM it = TreeView_GetSelection(g_fv.tree);
        if (open && it && fvNodeOf(it) == n) {
            if (!g_fv.nodes[n].filled) fvFill(it, n);
            TreeView_Expand(g_fv.tree, it, TVE_TOGGLE);
        }
    } else if (node.kind == 1) {
        if (open) fvSetRoot(node.path);  // into that folder
        if (open && g_fv.searching) fvStartSearch();
    } else if (withProgram) {
        openWithDefault(node.path);
    } else {
        openInTab(node.path);
    }
}

// Right click: the Windows context menu for that file or folder (Open with,
// Send to, Copy, Delete, Properties, whatever the shell offers).
IContextMenu2* g_shellMenu2 = nullptr;
IContextMenu3* g_shellMenu3 = nullptr;

// Right-click on a file or folder of the folder view: what JustNotepad does
// with it, and at the bottom Windows' own menu for it.
extern std::vector<std::wstring> g_fvPicked;
bool fvPicked(const std::wstring& path);

void fvMenu(size_t n, POINT screen) {
    if (n >= g_fv.nodes.size()) return;
    const std::wstring path = g_fv.nodes[n].path;
    const bool folder = g_fv.nodes[n].kind == 1;
    enum { F_OPEN = 1, F_GITHUB };
    // The files picked (Ctrl / Shift / a box) when the row is one of them; else this row.
    std::vector<std::wstring> paths(1, path);
    if (!folder && g_fvPicked.size() > 1 && fvPicked(path)) paths = g_fvPicked;
    HMENU m = CreatePopupMenu();
    AppendMenuW(m, MF_STRING, F_OPEN, folder ? L"&Open" : paths.size() > 1 ? L"&Open All" : L"&Open\tEnter");
    FileMenu fm;
    fm.count = paths.size();
    fm.first = path;
    fm.folder = folder;
    fm.open = false;  // (above: a folder opens in the tree)
    fileMenuAdd(m, fm);
    if (folder) {
        AppendMenuW(m, MF_SEPARATOR, 0, nullptr);
        AppendMenuW(m, MF_STRING, F_GITHUB, L"Create &GitHub Repository Here...");
    }
    const UINT cmd = scMenu(g.frame, m, screen);
    if (fileMenuRun(cmd, fm, [paths]() { return paths; }, g.frame, screen)) return;
    switch (cmd) {
    case F_OPEN:
        if (paths.size() > 1) {
            for (const std::wstring& p : paths) openInTab(p);
        } else {
            PostMessageW(g.frame, WM_APP_FOLDER, (WPARAM)n, 1);
        }
        break;
    case F_GITHUB: fvInitGitHub(path); break;
    }
}

void fvShellMenu(const std::wstring& path, POINT screen) {
    PIDLIST_ABSOLUTE pidl = nullptr;
    if (FAILED(SHParseDisplayName(path.c_str(), nullptr, &pidl, 0, nullptr))) return;
    IShellFolder* folder = nullptr;
    PCUITEMID_CHILD child = nullptr;
    if (FAILED(SHBindToParent(pidl, IID_IShellFolder, (void**)&folder, &child))) {
        CoTaskMemFree(pidl);
        return;
    }
    IContextMenu* cm = nullptr;
    folder->GetUIObjectOf(g.frame, 1, &child, IID_IContextMenu, nullptr, (void**)&cm);
    folder->Release();
    if (!cm) {
        CoTaskMemFree(pidl);
        return;
    }
    HMENU m = CreatePopupMenu();
    const UINT first = 1, last = 0x7FFF, kGitHubCmd = 0x7FFF + 1;
    const DWORD at = GetFileAttributesW(path.c_str());
    const bool folderItem = at != INVALID_FILE_ATTRIBUTES && (at & FILE_ATTRIBUTE_DIRECTORY);
    if (SUCCEEDED(cm->QueryContextMenu(m, 0, first, last, CMF_NORMAL | CMF_EXPLORE | (GetKeyState(VK_SHIFT) < 0 ? CMF_EXTENDEDVERBS : 0)))) {
        // Submenus such as "Open with" and "Send to" are drawn by the shell.
        cm->QueryInterface(IID_IContextMenu3, (void**)&g_shellMenu3);
        if (!g_shellMenu3) cm->QueryInterface(IID_IContextMenu2, (void**)&g_shellMenu2);
        if (folderItem) {  // ours, above the shell's
            InsertMenuW(m, 0, MF_BYPOSITION | MF_SEPARATOR, 0, nullptr);
            InsertMenuW(m, 0, MF_BYPOSITION | MF_STRING, kGitHubCmd, L"Create &GitHub Repository Here...");
        }
        // In the app's own menus (the shell fills its submenus through WM_INITMENUPOPUP, see shellMenuMessage).
        UINT cmd = trackMenu(m, TPM_RETURNCMD | TPM_RIGHTBUTTON, screen.x, screen.y, g.frame, nullptr);
        if (g_shellMenu3) g_shellMenu3->Release();
        if (g_shellMenu2) g_shellMenu2->Release();
        g_shellMenu3 = nullptr;
        g_shellMenu2 = nullptr;
        if (cmd == kGitHubCmd) {
            const std::wstring folderPath = path;
            DestroyMenu(m);
            cm->Release();
            CoTaskMemFree(pidl);
            fvInitGitHub(folderPath);
            return;
        }
        if (cmd >= first) {
            CMINVOKECOMMANDINFOEX ci = {};
            ci.cbSize = sizeof(ci);
            ci.fMask = CMIC_MASK_UNICODE | CMIC_MASK_PTINVOKE;
            ci.hwnd = g.frame;
            ci.lpVerb = MAKEINTRESOURCEA(cmd - first);
            ci.lpVerbW = MAKEINTRESOURCEW(cmd - first);
            ci.nShow = SW_SHOWNORMAL;
            ci.ptInvoke = screen;
            cm->InvokeCommand((LPCMINVOKECOMMANDINFO)&ci);
            // It may have renamed, deleted or added something: show the folder again.
            const std::wstring sel = path;
            if (g_fv.tree && !g_fv.root.empty() && !g_fv.proj) {
                fvSetRoot(g_fv.root);
                if (GetFileAttributesW(sel.c_str()) != INVALID_FILE_ATTRIBUTES) fvReveal(sel);
            }
            scTabsChanged();
            clRefreshSoon();
        }
    }
    DestroyMenu(m);
    cm->Release();
    CoTaskMemFree(pidl);
}

// While the shell's menu is up, its owner-drawn items are the shell's to draw.
bool shellMenuMessage(UINT msg, WPARAM wp, LPARAM lp, LRESULT& out) {
    if (!g_shellMenu3 && !g_shellMenu2) return false;
    if (msg != WM_INITMENUPOPUP && msg != WM_DRAWITEM && msg != WM_MEASUREITEM && msg != WM_MENUCHAR) return false;
    if (g_shellMenu3) return SUCCEEDED(g_shellMenu3->HandleMenuMsg2(msg, wp, lp, &out));
    out = 0;
    return msg != WM_MENUCHAR && SUCCEEDED(g_shellMenu2->HandleMenuMsg(msg, wp, lp));
}

// ---- several files picked in the folder view
//
// Ctrl+click adds a file to those picked or takes it out; Shift+click picks
// every file from the row the keyboard is on to the one clicked. A click
// without either, or moving with the keyboard, is one file again. What is
// picked is dragged together. (The tree is Windows' own and knows one selected
// row only: the picked rows are kept here, by path, and coloured as it draws.)
std::vector<std::wstring> g_fvPicked;

bool fvPicked(const std::wstring& path) {
    for (const std::wstring& p : g_fvPicked)
        if (_wcsicmp(p.c_str(), path.c_str()) == 0) return true;
    return false;
}

void fvPickClear() {
    if (g_fvPicked.empty()) return;
    g_fvPicked.clear();
    if (g_fv.tree) InvalidateRect(g_fv.tree, nullptr, FALSE);
}

// The file of a row (empty: a folder, or no row).
std::wstring fvFileAt(HTREEITEM item) {
    if (!item) return std::wstring();
    const size_t n = fvNodeOf(item);
    return n < g_fv.nodes.size() && g_fv.nodes[n].kind == 0 ? g_fv.nodes[n].path : std::wstring();
}

LRESULT CALLBACK fvTreeProc(HWND tree, UINT msg, WPARAM wp, LPARAM lp, UINT_PTR, DWORD_PTR) {
    if (msg == WM_LBUTTONDOWN) {
        TVHITTESTINFO ht = {};
        ht.pt.x = GET_X_LPARAM(lp);
        ht.pt.y = GET_Y_LPARAM(lp);
        HTREEITEM item = TreeView_HitTest(tree, &ht);
        const bool onRow = item && (ht.flags & (TVHT_ONITEM | TVHT_ONITEMRIGHT));
        const std::wstring file = onRow ? fvFileAt(item) : std::wstring();
        const bool ctrl = (wp & MK_CONTROL) != 0, shift = (wp & MK_SHIFT) != 0;
        if ((ctrl || shift) && !file.empty()) {
            HTREEITEM at = TreeView_GetSelection(tree);
            if (g_fvPicked.empty()) {  // the file the keyboard is on was the one picked so far
                const std::wstring first = fvFileAt(at);
                if (!first.empty()) g_fvPicked.push_back(first);
            }
            if (shift) {
                // Every file between the two rows, in the order they are shown (whichever of them is higher).
                HTREEITEM from = at ? at : item;
                std::vector<std::wstring> range;
                bool found = false;
                for (int pass = 0; pass < 2 && !found; pass++) {
                    range.clear();
                    HTREEITEM a = pass == 0 ? from : item, b = pass == 0 ? item : from;
                    for (HTREEITEM it = a; it; it = TreeView_GetNextVisible(tree, it)) {
                        const std::wstring f = fvFileAt(it);
                        if (!f.empty()) range.push_back(f);
                        if (it == b) {
                            found = true;
                            break;
                        }
                    }
                }
                if (found) {
                    if (!ctrl) g_fvPicked.clear();
                    for (const std::wstring& f : range)
                        if (!fvPicked(f)) g_fvPicked.push_back(f);
                }
            } else if (fvPicked(file)) {
                for (size_t i = 0; i < g_fvPicked.size(); i++)
                    if (_wcsicmp(g_fvPicked[i].c_str(), file.c_str()) == 0) {
                        g_fvPicked.erase(g_fvPicked.begin() + (ptrdiff_t)i);
                        break;
                    }
            } else {
                g_fvPicked.push_back(file);
            }
            SetFocus(tree);
            InvalidateRect(tree, nullptr, FALSE);
            return 0;  // (the tree's own selected row stays where it is)
        }
        // Elsewhere: one file again. (On a picked one: they may be dragged. Ctrl beside the rows: a box adds to them.)
        if (!(ctrl && !onRow) && (file.empty() || !fvPicked(file))) fvPickClear();
    } else if (msg == WM_KEYDOWN && (wp == VK_UP || wp == VK_DOWN || wp == VK_HOME || wp == VK_END || wp == VK_PRIOR || wp == VK_NEXT)) {
        fvPickClear();
    } else if (msg == WM_NCDESTROY) {
        RemoveWindowSubclass(tree, fvTreeProc, 2);
    }
    return DefSubclassProc(tree, msg, wp, lp);
}

LRESULT onFolderNotify(NMHDR* h) {
    switch (h->code) {
    case UITVN_BOX: {  // a box drawn over the rows: its files are picked (with Ctrl, as well as those picked before)
        static bool boxing = false;
        static std::vector<std::wstring> base;
        const NMUIBOX* b = (const NMUIBOX*)h;
        if (!boxing) {
            boxing = true;
            base = b->add ? g_fvPicked : std::vector<std::wstring>();
        }
        g_fvPicked = base;
        for (int i = 0; i < b->count; i++) {
            const std::wstring f = fvFileAt(b->items[i]);
            if (!f.empty() && !fvPicked(f)) g_fvPicked.push_back(f);
        }
        if (b->done) {
            boxing = false;
            base.clear();
        }
        InvalidateRect(g_fv.tree, nullptr, FALSE);
        return 0;
    }
    case NM_CUSTOMDRAW: {  // a file's state in source control, over its icon
        NMTVCUSTOMDRAW* cd = (NMTVCUSTOMDRAW*)h;
        const size_t n = (size_t)cd->nmcd.lItemlParam;
        const bool file = cd->nmcd.dwDrawStage == CDDS_ITEMPOSTPAINT && n < g_fv.nodes.size() && g_fv.nodes[n].kind == 0;
        LRESULT res = treeMarksDraw(g_fv.tree, h, file ? g_fv.nodes[n].path : std::wstring());
        if (cd->nmcd.dwDrawStage == CDDS_ITEMPREPAINT && !g_fvPicked.empty() && n < g_fv.nodes.size() && g_fv.nodes[n].kind == 0 &&
            fvPicked(g_fv.nodes[n].path) && cd->nmcd.rc.bottom > cd->nmcd.rc.top) {
            // One of the files picked: its whole row in the colour of a selection.
            fillRect(cd->nmcd.hdc, cd->nmcd.rc.left, cd->nmcd.rc.top, cd->nmcd.rc.right, cd->nmcd.rc.bottom, g.pal.selection);
            cd->clrTextBk = g.pal.selection;
            cd->clrText = g.pal.fg;
            res |= CDRF_NEWFONT;
        }
        return res;
    }
    case TVN_BEGINDRAGW: {  // a file (or a folder) is picked up: see fileDragRun for where it can go
        const auto* nm = (const NMTREEVIEWW*)h;
        const size_t n = (size_t)nm->itemNew.lParam;
        if (n < g_fv.nodes.size() && g_fv.nodes[n].kind != 2 && !g_fv.nodes[n].path.empty()) {
            std::vector<std::wstring> paths(1, g_fv.nodes[n].path);
            // One of several files picked: all of them go along.
            if (g_fv.nodes[n].kind == 0 && g_fvPicked.size() > 1 && fvPicked(g_fv.nodes[n].path)) paths = g_fvPicked;
            fileDragStart(g_fv.tree, paths, std::vector<std::pair<int, int>>(), g_fv.nodes[n].kind == 1);
        }
        return 0;
    }
    case TVN_ITEMEXPANDINGW: {
        auto* nm = (NMTREEVIEWW*)h;
        const size_t n = (size_t)nm->itemNew.lParam;
        if ((nm->action & TVE_EXPAND) && n < g_fv.nodes.size() && !g_fv.nodes[n].filled) fvFill(nm->itemNew.hItem, n);
        return 0;
    }
    case NM_CLICK:
    case NM_DBLCLK: {
        fvPickClear();  // a click that picked nothing more and dragged nothing: one file again
        TVHITTESTINFO ht = {};
        GetCursorPos(&ht.pt);
        ScreenToClient(g_fv.tree, &ht.pt);
        HTREEITEM item = TreeView_HitTest(g_fv.tree, &ht);
        if (!item || !(ht.flags & (TVHT_ONITEM | TVHT_ONITEMRIGHT))) return 0;
        const size_t n = fvNodeOf(item);
        if (n >= g_fv.nodes.size()) return 0;
        const int kind = g_fv.nodes[n].kind;
        if (h->code == NM_CLICK && kind == 1) return 0;  // a folder: the click selects it, its button opens it
        // Act after the tree has finished with the click (acting can rebuild it). A file double-clicked: with its program (see scPreview).
        PostMessageW(g.frame, WM_APP_FOLDER, (WPARAM)n, h->code == NM_DBLCLK ? (kind == 0 ? 2 : 1) : 0);
        return h->code == NM_DBLCLK ? 1 : 0;
    }
    case NM_RCLICK: {
        TVHITTESTINFO ht = {};
        GetCursorPos(&ht.pt);
        POINT screen = ht.pt;
        ScreenToClient(g_fv.tree, &ht.pt);
        HTREEITEM item = TreeView_HitTest(g_fv.tree, &ht);
        if (!item || !(ht.flags & (TVHT_ONITEM | TVHT_ONITEMRIGHT))) return 0;
        const size_t n = fvNodeOf(item);
        if (n >= g_fv.nodes.size() || g_fv.nodes[n].kind == 2) return 1;
        TreeView_SelectItem(g_fv.tree, item);
        fvMenu(n, screen);
        return 1;  // handled: no WM_CONTEXTMENU
    }
    case TVN_KEYDOWN: {
        auto* k = (NMTVKEYDOWN*)h;
        HTREEITEM sel = TreeView_GetSelection(g_fv.tree);
        if (k->wVKey == VK_RETURN && sel) PostMessageW(g.frame, WM_APP_FOLDER, (WPARAM)fvNodeOf(sel), 1);
        else if (k->wVKey == VK_BACK && !g_fv.nodes.empty() && g_fv.nodes[0].kind == 2) PostMessageW(g.frame, WM_APP_FOLDER, 0, 1);
        else if ((k->wVKey == VK_F2 || k->wVKey == VK_DELETE) && sel) {  // rename, delete: Explorer's and VS Code's keys (see the file menu)
            const size_t n = fvNodeOf(sel);
            if (n >= g_fv.nodes.size() || g_fv.nodes[n].kind != 0) return 0;
            std::vector<std::wstring> paths(1, g_fv.nodes[n].path);
            if (k->wVKey == VK_DELETE && g_fvPicked.size() > 1 && fvPicked(paths[0])) paths = g_fvPicked;
            FileMenu fm;
            fm.count = paths.size();
            fm.first = paths[0];
            fileMenuRun(k->wVKey == VK_F2 ? FM_RENAME : FM_DELETE, fm, [paths]() { return paths; }, g.frame, POINT{});
        }
        return 0;
    }
    }
    return 0;
}

// ---- searching for files below the folder shown
//
// Fast: the folder's files are listed once into an index (several threads
// walk the folders at the same time), and every keystroke only filters that
// list in memory. The index is refreshed in the background each time a new
// search starts, so it does not go stale.

std::atomic<unsigned> g_fvSearchGen{0};
const UINT WM_APP_FVINDEX = WM_APP + 51;
const UINT_PTR kTimerFvSearch = 8;

struct FileIndex {
    struct Entry { std::wstring path, lowerName; u64 size; };
    std::wstring root;
    std::vector<Entry> files;
    bool capped = false, stopped = false;
    unsigned gen = 0;
};
std::unique_ptr<FileIndex> g_fvIndex;  // the last one finished (or stopped)
std::atomic<bool> g_fvStop{false};       // the × in the box while indexing
std::atomic<size_t> g_fvIndexCount{0};   // files listed so far, for the progress
const UINT_PTR kTimerFvProgress = 9;
bool g_fvIndexing = false;
std::wstring g_fvIndexingRoot;

std::wstring lowerW(std::wstring s) {
    if (!s.empty()) CharLowerBuffW(&s[0], (DWORD)s.size());
    return s;
}

// Lists every file below `root` with a few threads, then posts the index.
void buildFileIndex(std::wstring root, unsigned gen, HWND frame) {
    auto* idx = new FileIndex;
    idx->root = root;
    idx->gen = gen;
    std::mutex mu;
    std::condition_variable cv;
    std::vector<std::wstring> dirs{root};
    int busy = 0;
    std::atomic<size_t> count{0};
    const size_t kMax = 3000000;
    auto worker = [&]() {
        std::vector<FileIndex::Entry> mine;
        for (;;) {
            std::wstring dir;
            {
                std::unique_lock<std::mutex> lk(mu);
                cv.wait(lk, [&] { return !dirs.empty() || busy == 0; });
                if (dirs.empty()) break;  // nothing queued and nobody can add more
                dir = std::move(dirs.back());
                dirs.pop_back();
                busy++;
            }
            if (g_fvStop.load() || g_fvSearchGen.load() != gen) {  // stopped, or a newer index started
                std::lock_guard<std::mutex> lk(mu);
                dirs.clear();
                busy--;
                cv.notify_all();
                continue;
            }
            std::vector<std::wstring> found;
            WIN32_FIND_DATAW fd;
            HANDLE h = FindFirstFileExW(joinPath(dir, L"*").c_str(), FindExInfoBasic, &fd, FindExSearchNameMatch, nullptr,
                                        FIND_FIRST_EX_LARGE_FETCH);
            if (h != INVALID_HANDLE_VALUE) {
                do {
                    const wchar_t* n = fd.cFileName;
                    if (n[0] == L'.' && (!n[1] || (n[1] == L'.' && !n[2]))) continue;
                    if (fd.dwFileAttributes & (FILE_ATTRIBUTE_HIDDEN | FILE_ATTRIBUTE_SYSTEM)) continue;
                    if (fd.dwFileAttributes & FILE_ATTRIBUTE_DIRECTORY) {
                        // Never worth searching: tool caches; links could loop.
                        if (fd.dwFileAttributes & FILE_ATTRIBUTE_REPARSE_POINT) continue;
                        if (!_wcsicmp(n, L"node_modules") || !_wcsicmp(n, L".git") || !_wcsicmp(n, L".vs") ||
                            !_wcsicmp(n, L".svn") || !_wcsicmp(n, L".hg"))
                            continue;
                        found.push_back(joinPath(dir, n));
                        continue;
                    }
                    if (count.fetch_add(1) >= kMax) break;
                    g_fvIndexCount.store(count.load(), std::memory_order_relaxed);
                    mine.push_back({joinPath(dir, n), lowerW(n), ((u64)fd.nFileSizeHigh << 32) | fd.nFileSizeLow});
                } while (FindNextFileW(h, &fd));
                FindClose(h);
            }
            {
                std::lock_guard<std::mutex> lk(mu);
                busy--;
                for (auto& f : found) dirs.push_back(std::move(f));
            }
            cv.notify_all();
        }
        std::lock_guard<std::mutex> lk(mu);
        for (auto& e : mine) idx->files.push_back(std::move(e));
    };
    const unsigned n = std::clamp(std::thread::hardware_concurrency(), 2u, 8u);
    std::vector<std::thread> pool;
    for (unsigned i = 0; i < n; i++) pool.emplace_back(worker);
    for (auto& t : pool) t.join();
    idx->capped = count.load() >= kMax;
    idx->stopped = g_fvStop.load();
    if (g_fvSearchGen.load() != gen) {  // replaced by a newer one
        delete idx;
        return;
    }
    if (!PostMessageW(frame, WM_APP_FVINDEX, 0, (LPARAM)idx)) delete idx;
}

void fvStartIndex() {
    if (g_fvIndexing && _wcsicmp(g_fvIndexingRoot.c_str(), g_fv.root.c_str()) == 0) return;
    g_fvIndexing = true;
    g_fvIndexingRoot = g_fv.root;
    g_fvStop = false;
    g_fvIndexCount = 0;
    // While it runs: the count goes up in the box, and × stops it.
    auto& bb = g_fvBar.buttons;
    bb.erase(std::remove_if(bb.begin(), bb.end(), [](const BarButton& x) { return x.id == BAR_CLOSE; }), bb.end());
    bb.insert(bb.begin(), BarButton{BAR_CLOSE, nullptr, GLYPH_CLOSE, false, false, 0, {}, L"Stop indexing"});
    SetTimer(g.frame, kTimerFvProgress, 200, nullptr);
    spinKick();
    std::thread(buildFileIndex, g_fv.root, ++g_fvSearchGen, g.frame).detach();
}

bool indexCovers(const FileIndex* x, const std::wstring& root) {
    return x && (_wcsicmp(x->root.c_str(), root.c_str()) == 0 || isUnder(root, x->root));
}

std::wstring g_fvQuery;  // what the results show

// Filters the index for the text in the box and shows the matches.
void fvFilter() {
    const std::wstring q = g_fvQuery;
    const FileIndex* x = g_fvIndex.get();
    if (!indexCovers(x, g_fv.root)) {
        g_fvBar.noMatch = false;
        g_fvBar.status = L"Indexing\x2026 " + std::to_wstring(g_fvIndexCount.load());
        InvalidateRect(g_fvBar.wnd, nullptr, FALSE);
        return;
    }
    // Best first: name starts with it, contains it, has its letters in order; then shorter names, then by path.
    struct Hit { const FileIndex::Entry* e; int rank; };
    std::vector<Hit> hits;
    const bool sameRoot = _wcsicmp(x->root.c_str(), g_fv.root.c_str()) == 0;
    for (const auto& e : x->files) {
        // The text as it stands first (at the start of the name, then anywhere
        // in it), then names that have its letters in order: fuzzy, best first.
        const size_t at = e.lowerName.find(q);
        int rank = at == 0 ? 0 : 1;
        if (at == std::wstring::npos) {
            const int s = fuzzyScore(e.lowerName, 0, q);
            if (s < 0) continue;
            rank = 100000 - s;
        }
        if (!sameRoot && !isUnder(e.path, g_fv.root)) continue;
        hits.push_back({&e, rank});
    }
    const size_t total = hits.size(), shown = std::min<size_t>(total, 2000);
    std::partial_sort(hits.begin(), hits.begin() + (std::ptrdiff_t)shown, hits.end(), [](const Hit& a, const Hit& b) {
        if (a.rank != b.rank) return a.rank < b.rank;
        if (a.e->lowerName.size() != b.e->lowerName.size()) return a.e->lowerName.size() < b.e->lowerName.size();
        return CompareStringOrdinal(a.e->path.c_str(), -1, b.e->path.c_str(), -1, TRUE) == CSTR_LESS_THAN;
    });
    fvRedraw(false);
    g_fv.revealing = true;
    TreeView_DeleteAllItems(g_fv.tree);
    g_fv.nodes.clear();
    g_fv.rootItem = nullptr;
    for (size_t i = 0; i < shown; i++) {
        const auto& e = *hits[i].e;
        std::wstring rel = e.path.substr(std::min(e.path.size(), g_fv.root.size()));
        while (!rel.empty() && (rel[0] == L'\\' || rel[0] == L'/')) rel.erase(0, 1);
        rel += L"  (" + (e.size < 1024 ? std::to_wstring(e.size) + L" B" : humanSize(e.size)) + L")";
        fvAdd(TVI_ROOT, rel, e.path, 0);
    }
    if (shown) TreeView_SelectItem(g_fv.tree, TreeView_GetRoot(g_fv.tree));
    g_fv.revealing = false;
    fvRedraw(true);
    InvalidateRect(g_fv.tree, nullptr, TRUE);
    g_fvBar.noMatch = total == 0;
    g_fvBar.status = total == 0 ? L"No files" : total == 1 ? L"1 file" : std::to_wstring(total) + L" files";
    if (g_fvIndexing) g_fvBar.status += L" \x2026";  // a fresh list is still coming
    else if (x->stopped) g_fvBar.status += L" (stopped)";
    InvalidateRect(g_fvBar.wnd, nullptr, FALSE);
}

void fvIndexingDone() {
    g_fvIndexing = false;
    auto& bb = g_fvBar.buttons;
    bb.erase(std::remove_if(bb.begin(), bb.end(), [](const BarButton& x) { return x.id == BAR_CLOSE; }), bb.end());
    KillTimer(g.frame, kTimerFvProgress);
    InvalidateRect(g_fvBar.wnd, nullptr, FALSE);
}

void fvIndexReady(FileIndex* r) {
    std::unique_ptr<FileIndex> idx(r);
    if (_wcsicmp(r->root.c_str(), g_fvIndexingRoot.c_str()) == 0) fvIndexingDone();
    // Keep it if it is for this folder (or one above it).
    if (indexCovers(r, g_fv.root) || !indexCovers(g_fvIndex.get(), g_fv.root)) g_fvIndex = std::move(idx);
    if (g_fv.searching && !g_fv.proj) fvFilter();
}

// The box changed: filter, or back to the folder tree.
void fvStartSearch() {
    if (g_fv.proj) {
        fvProjectSearch();
        return;
    }
    std::wstring q = editText(g_fvBar.edit);
    while (!q.empty() && q.back() == L' ') q.pop_back();
    while (!q.empty() && q[0] == L' ') q.erase(0, 1);
    g_fvBar.noMatch = false;
    if (q.empty()) {
        g_fvQuery.clear();
        g_fvBar.status.clear();
        InvalidateRect(g_fvBar.wnd, nullptr, FALSE);
        InvalidateRect(g_fvBar.edit, nullptr, TRUE);
        if (g_fv.searching) {
            g_fv.searching = false;
            fvSetRoot(g_fv.root);
            fvReveal(g.d->path);
        }
        return;
    }
    if (!g_fv.searching || !indexCovers(g_fvIndex.get(), g_fv.root)) fvStartIndex();  // a fresh list for this search
    g_fv.searching = true;
    g_fvQuery = lowerW(q);
    fvFilter();  // at once, from the last index
}

// ---- folder view: put a folder on GitHub
//
// The button next to the search box (or "Create GitHub Repository Here" on a
// folder's right-click menu): makes the folder a git repository if it is not
// one, commits what is in it, creates the repository on GitHub with the
// GitHub CLI (gh) and pushes. gh does the signing in: once, with
// "gh auth login".

std::wstring findGh() {
    wchar_t buf[MAX_PATH];
    if (SearchPathW(nullptr, L"gh.exe", nullptr, MAX_PATH, buf, nullptr)) return buf;
    for (const wchar_t* env : {L"ProgramFiles", L"ProgramFiles(x86)", L"LOCALAPPDATA"}) {
        wchar_t base[MAX_PATH];
        if (!GetEnvironmentVariableW(env, base, MAX_PATH)) continue;
        for (const wchar_t* sub : {L"\\GitHub CLI\\gh.exe", L"\\Programs\\GitHub CLI\\gh.exe"}) {
            std::wstring p = std::wstring(base) + sub;
            if (GetFileAttributesW(p.c_str()) != INVALID_FILE_ATTRIBUTES) return p;
        }
    }
    return L"";
}

// A name GitHub takes: letters, digits, '-', '_' and '.'.
std::wstring repoName(const std::wstring& folder) {
    std::wstring n;
    for (wchar_t c : leafName(folder)) n += (iswalnum(c) || c == L'-' || c == L'_' || c == L'.') && c < 128 ? c : L'-';
    while (!n.empty() && n.back() == L'-') n.pop_back();
    while (!n.empty() && n[0] == L'-') n.erase(0, 1);
    return n.empty() ? std::wstring(L"repository") : n;
}

// Which folder the button means: the selected one, else the one shown.
std::wstring fvTargetFolder() {
    if (HTREEITEM sel = g_fv.tree ? TreeView_GetSelection(g_fv.tree) : nullptr) {
        const size_t n = fvNodeOf(sel);
        if (n < g_fv.nodes.size() && g_fv.nodes[n].kind == 1) return g_fv.nodes[n].path;
    }
    return g_fv.root;
}

void fvInitGitHub(const std::wstring& folder) {
    if (folder.empty() || refuseWhileBusy()) return;
    const std::wstring git = gitCmd();
    if (git.empty()) {
        msgBox(g.frame, L"Git is not installed (git.exe was not found).\n\nInstall it from https://git-scm.com, then try again.",
               kAppName, MB_OK | MB_ICONINFORMATION);
        return;
    }
    const std::wstring ghExe = findGh();
    bool localOnly = false;
    if (ghExe.empty()) {
        const int r = msgBox(g.frame,
                             L"Creating the repository on GitHub uses the GitHub CLI (gh), which is not installed.\n\n"
                             L"Yes: open its download page (install it, then run \"gh auth login\" once).\n"
                             L"No: only make the folder a local git repository for now.",
                             kAppName, MB_YESNOCANCEL | MB_ICONQUESTION);
        if (r == IDYES) ShellExecuteW(g.frame, L"open", L"https://cli.github.com", nullptr, nullptr, SW_SHOWNORMAL);
        if (r != IDNO) return;
        localOnly = true;
    }
    std::wstring name = repoName(folder);
    bool priv = true;
    if (!localOnly) {
        if (!inputBox(g.frame, L"Create GitHub Repository", (L"Repository name for " + folder + L":").c_str(), name)) return;
        name = repoName(name);
        const int v = msgBox(g.frame, (L"Make \"" + name + L"\" private?\n\nYes: private (only you and people you invite).\nNo: public.").c_str(),
                             kAppName, MB_YESNOCANCEL | MB_ICONQUESTION);
        if (v == IDCANCEL) return;
        priv = v == IDYES;
    }
    const std::wstring gh = ghExe.empty() ? L"" : quoted(ghExe);
    struct Out { bool ok = false; std::wstring log, url; };
    // Every step on a worker thread: the window stays usable meanwhile.
    Out res = awaitWork(localOnly ? L"Creating the repository" : L"Creating the repository on GitHub", [&]() {
        Out o;
        auto run = [&](const std::wstring& cmd, unsigned long ms = 120000) {
            RunResult r = runProcess(cmd, folder, ms, true, 4u << 20);
            const std::wstring out = widenUtf8(r.out);
            o.log += L"> " + cmd + L"\n" + out + (out.empty() || out.back() == L'\n' ? L"" : L"\n");
            if (!r.started) o.log += L"(could not be started)\n";
            return r.started && !r.timedOut && r.exitCode == 0;
        };
        const bool isRepo = runProcess(git + L" rev-parse --is-inside-work-tree", folder, 15000, true, 1 << 16).exitCode == 0;
        if (!isRepo && !run(git + L" init -b main")) return o;
        // A first commit, if there is none yet (GitHub needs something to push).
        if (runProcess(git + L" rev-parse --verify HEAD", folder, 15000, true, 1 << 16).exitCode != 0) {
            if (!run(git + L" add -A")) return o;
            if (!run(git + L" commit -m \"Initial commit\"")) return o;
        }
        if (localOnly) {
            o.ok = true;
            return o;
        }
        if (!run(gh + L" auth status", 30000)) {
            o.log += L"\nNot signed in to GitHub: run \"gh auth login\" once (in the terminal, F5), then try again.\n";
            return o;
        }
        if (!run(gh + L" repo create " + quoted(name) + (priv ? L" --private" : L" --public") +
                 L" --source . --remote origin --push", 300000))
            return o;
        // gh prints the new repository's address.
        const size_t at = o.log.rfind(L"https://github.com/");
        if (at != std::wstring::npos) o.url = o.log.substr(at, o.log.find_first_of(L" \r\n", at) - at);
        o.ok = true;
        return o;
    });
    refreshAllTabsVcs();  // files in that folder are now tracked
    std::wstring log = res.log;
    if (log.size() > 3000) log = L"\x2026" + log.substr(log.size() - 3000);
    if (!res.ok) {
        msgBox(g.frame, (L"The repository could not be created.\n\n" + log).c_str(), kAppName, MB_OK | MB_ICONERROR);
        return;
    }
    if (localOnly) {
        msgBox(g.frame, (folder + L"\n\nis now a git repository with its files committed.").c_str(), kAppName, MB_OK | MB_ICONINFORMATION);
        return;
    }
    const std::wstring where = res.url.empty() ? L"github.com/" + name : res.url;
    if (msgBox(g.frame, (L"Created " + where + L" and pushed the folder to it.\n\nOpen it in the browser?").c_str(), kAppName,
               MB_YESNO | MB_ICONINFORMATION) == IDYES && !res.url.empty())
        ShellExecuteW(g.frame, L"open", res.url.c_str(), nullptr, nullptr, SW_SHOWNORMAL);
}

void onFvBarAction(int id) {
    if (id == BAR_GITHUB) {
        fvInitGitHub(fvTargetFolder());
        return;
    }
    if (id == BAR_CLOSE) {  // stop indexing: search what was listed so far
        g_fvStop = true;
        return;
    }
    if (id == BAR_ESC) {
        SetWindowTextW(g_fvBar.edit, L"");
        fvStartSearch();
        SetFocus(g_fv.tree);
        return;
    }
    if ((id == BAR_ENTER || id == BAR_SHIFTENTER) && g_fv.proj) {
        // A project is searched while typing: Enter opens the selected result.
        if (!g_fv.searching) fvProjectSearch();
        HTREEITEM it = g_fv.searching ? TreeView_GetSelection(g_fv.tree) : nullptr;
        if (!it && g_fv.searching) it = TreeView_GetRoot(g_fv.tree);
        if (it) PostMessageW(g.frame, WM_APP_FOLDER, (WPARAM)fvNodeOf(it), 1);
        return;
    }
    if (id == BAR_ENTER || id == BAR_SHIFTENTER) {
        // Enter searches; Enter again (same text) opens the selected result.
        std::wstring q = lowerW(editText(g_fvBar.edit));
        while (!q.empty() && q.back() == L' ') q.pop_back();
        while (!q.empty() && q[0] == L' ') q.erase(0, 1);
        if (q != g_fvQuery || !g_fv.searching) {
            fvStartSearch();
            return;
        }
        HTREEITEM it = TreeView_GetSelection(g_fv.tree);
        if (!it) it = TreeView_GetRoot(g_fv.tree);
        if (it) PostMessageW(g.frame, WM_APP_FOLDER, (WPARAM)fvNodeOf(it), 1);
    }
}

// ---- the project view
//
// When the file in front belongs to a Git repository or a Perforce workspace,
// the folder view shows that project: its root folder, holding only the files
// the project has (Git: tracked files and untracked ones that are not ignored;
// Perforce: what the workspace has, and files opened for add). The list is
// read in the background as soon as a file of the project is opened, whether
// the view is showing or not, and is then kept current: a watcher on the root
// folder notices files that are added, deleted or renamed. The search runs on
// every keystroke over the index in memory.

const UINT WM_APP_PROJLIST = WM_APP + 52, WM_APP_PROJROOT = WM_APP + 53, WM_APP_PROJCHANGED = WM_APP + 54;
const UINT_PTR kTimerProj = 20;
const ULONGLONG kProjMinGap = 2000;          // ms between two reads of the same list
const ULONGLONG kProjP4Stale = 10 * 60000;   // Perforce: read again on coming back after this long
const size_t kProjMax = 8;                   // projects kept indexed at once

// The watcher thread's findings, handed over under the mutex.
struct ProjWatch {
    unsigned id = 0;
    std::wstring root;
    HWND frame = nullptr;
    HANDLE stop = nullptr;
    std::mutex mu;
    std::vector<std::pair<DWORD, std::wstring>> changes;  // FILE_ACTION_*, path below the root
    bool overflow = false, posted = false;
    ~ProjWatch() {
        if (stop) CloseHandle(stop);
    }
};

struct Project {
    unsigned id = 0;
    VcsKind kind = VcsKind::None;
    std::wstring root;    // no slash at the end (unless a drive: "C:\")
    std::wstring tool;    // "git ..." / "p4 -p ..." as configured
    std::wstring cwd;     // where to run it (Perforce finds its settings from there)
    std::wstring client;  // Perforce: the workspace
    std::wstring label;   // the top of the tree
    std::shared_ptr<const ProjectIndex> idx;
    unsigned gen = 0;     // the latest read; older answers are dropped
    bool loading = false, again = false;
    ULONGLONG loadedAt = 0;
    std::wstring note;
    std::shared_ptr<ProjWatch> watch;
};

const std::wstring& projRoot(const Project* p) { return p->root; }

std::vector<std::unique_ptr<Project>> g_projects;
unsigned g_projIds = 0;
std::vector<std::wstring> g_projAsked;  // folders Perforce was asked about (lower case)

struct ProjList {  // a list read (or changed) in the background
    unsigned id = 0, gen = 0;
    bool full = true;
    std::shared_ptr<const ProjectIndex> idx;
    std::wstring note;
};

struct ProjRoot {  // `p4 info` for a folder
    std::wstring dir, root, client, tool;
};

// Watches the root folder for files and folders added, removed and renamed
// (not for edits: they do not change the list).
void projWatchThread(std::shared_ptr<ProjWatch> w) {
    HANDLE dir = CreateFileW(w->root.c_str(), FILE_LIST_DIRECTORY, FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE, nullptr,
                             OPEN_EXISTING, FILE_FLAG_BACKUP_SEMANTICS | FILE_FLAG_OVERLAPPED, nullptr);
    if (dir == INVALID_HANDLE_VALUE) return;
    OVERLAPPED ov = {};
    ov.hEvent = CreateEventW(nullptr, TRUE, FALSE, nullptr);
    std::vector<DWORD> buf(16384);  // 64 KB, DWORD-aligned as the API wants
    for (;;) {
        ResetEvent(ov.hEvent);
        if (!ReadDirectoryChangesW(dir, buf.data(), (DWORD)(buf.size() * sizeof(DWORD)), TRUE,
                                   FILE_NOTIFY_CHANGE_FILE_NAME | FILE_NOTIFY_CHANGE_DIR_NAME, nullptr, &ov, nullptr))
            break;
        HANDLE hs[2] = {ov.hEvent, w->stop};
        if (WaitForMultipleObjects(2, hs, FALSE, INFINITE) != WAIT_OBJECT_0) {
            CancelIoEx(dir, &ov);
            DWORD dummy = 0;
            GetOverlappedResult(dir, &ov, &dummy, TRUE);
            break;
        }
        DWORD got = 0;
        bool over = false;
        if (!GetOverlappedResult(dir, &ov, &got, FALSE)) {
            if (GetLastError() != ERROR_NOTIFY_ENUM_DIR) break;
            over = true;
        }
        bool post = false;
        {
            std::lock_guard<std::mutex> lk(w->mu);
            if (over || got == 0) {
                w->overflow = true;  // too much at once: the whole list is read again
                w->changes.clear();
            } else {
                const BYTE* p = (const BYTE*)buf.data();
                for (;;) {
                    const auto* fi = (const FILE_NOTIFY_INFORMATION*)p;
                    if (fi->Action != FILE_ACTION_MODIFIED)
                        w->changes.push_back({fi->Action, std::wstring(fi->FileName, fi->FileNameLength / sizeof(wchar_t))});
                    if (!fi->NextEntryOffset) break;
                    p += fi->NextEntryOffset;
                }
                if (w->changes.size() > 20000) {
                    w->overflow = true;
                    w->changes.clear();
                }
            }
            if (!w->posted && (w->overflow || !w->changes.empty())) post = w->posted = true;
        }
        if (post) PostMessageW(w->frame, WM_APP_PROJCHANGED, w->id, 0);
    }
    CloseHandle(ov.hEvent);
    CloseHandle(dir);
}

void projStart(Project* p, bool full, std::vector<std::wstring> removed = {}, std::vector<std::wstring> added = {});

// Every file below `root` on disk, as "sub\file" (UTF-8), walked by several
// threads at once. Hidden and system files, links, and the folders of tools
// and builds that are never worth listing (.git, .vs, node_modules, Unreal's
// Intermediate and DerivedDataCache) are left out. Stops at `max` files.
void walkDisk(const std::wstring& root, std::vector<std::string>& paths, std::wstring& note, size_t max = 5000000,
              bool (*keep)(const wchar_t* name) = nullptr) {
    struct Dir { std::wstring abs; std::string rel; };  // rel: "" or "sub\"
    std::mutex mu;
    std::condition_variable cv;
    std::vector<Dir> dirs{{root, std::string()}};
    int busy = 0;
    std::atomic<size_t> count{0};
    std::vector<std::vector<std::string>> parts;
    auto skipDir = [](const wchar_t* n) {
        static const wchar_t* const kSkip[] = {L".git", L".vs", L".svn", L".hg", L".idea", L"node_modules", L"Intermediate",
                                               L"DerivedDataCache", L"__pycache__"};
        for (const wchar_t* k : kSkip)
            if (_wcsicmp(n, k) == 0) return true;
        return false;
    };
    auto worker = [&](std::vector<std::string>& mine) {
        std::string nameU8;
        for (;;) {
            Dir d;
            {
                std::unique_lock<std::mutex> lk(mu);
                cv.wait(lk, [&] { return !dirs.empty() || busy == 0; });
                if (dirs.empty()) return;
                d = std::move(dirs.back());
                dirs.pop_back();
                busy++;
            }
            std::vector<Dir> found;
            WIN32_FIND_DATAW fd;
            HANDLE h = FindFirstFileExW(joinPath(d.abs, L"*").c_str(), FindExInfoBasic, &fd, FindExSearchNameMatch, nullptr,
                                        FIND_FIRST_EX_LARGE_FETCH);
            if (h != INVALID_HANDLE_VALUE) {
                do {
                    const wchar_t* n = fd.cFileName;
                    if (n[0] == L'.' && (!n[1] || (n[1] == L'.' && !n[2]))) continue;
                    if (fd.dwFileAttributes & (FILE_ATTRIBUTE_HIDDEN | FILE_ATTRIBUTE_SYSTEM | FILE_ATTRIBUTE_REPARSE_POINT)) continue;
                    const int len = (int)wcslen(n);
                    const int k = WideCharToMultiByte(CP_UTF8, 0, n, len, nullptr, 0, nullptr, nullptr);
                    nameU8.resize((size_t)k);
                    if (k) WideCharToMultiByte(CP_UTF8, 0, n, len, &nameU8[0], k, nullptr, nullptr);
                    if (fd.dwFileAttributes & FILE_ATTRIBUTE_DIRECTORY) {
                        if (!skipDir(n)) found.push_back({joinPath(d.abs, n), d.rel + nameU8 + "\\"});
                        continue;
                    }
                    if (keep && !keep(n)) continue;
                    if (count.fetch_add(1) >= max) break;
                    mine.push_back(d.rel + nameU8);
                } while (FindNextFileW(h, &fd));
                FindClose(h);
            }
            {
                std::lock_guard<std::mutex> lk(mu);
                busy--;
                if (count.load() < max)
                    for (auto& f : found) dirs.push_back(std::move(f));
            }
            cv.notify_all();
        }
    };
    // Disks answer best with a few requests in flight at once.
    const unsigned n = std::clamp(std::thread::hardware_concurrency() * 2, 4u, 16u);
    parts.resize(n);
    std::vector<std::thread> pool;
    for (unsigned i = 0; i < n; i++) pool.emplace_back(worker, std::ref(parts[i]));
    for (auto& t : pool) t.join();
    size_t total = 0;
    for (auto& v : parts) total += v.size();
    paths.reserve(paths.size() + total);
    for (auto& v : parts)
        for (auto& s : v) paths.push_back(std::move(s));
    if (count.load() >= max) note = L"Too many files: the list is not complete.";
}

// Reads the list again (at most every kProjMinGap; a read asked for meanwhile follows the current one).
void projLoad(Project* p) {
    if (p->loading || (p->loadedAt && GetTickCount64() - p->loadedAt < kProjMinGap)) {
        p->again = true;
        SetTimer(g.frame, kTimerProj, (UINT)kProjMinGap, nullptr);
        return;
    }
    projStart(p, true);
}

void projStart(Project* p, bool full, std::vector<std::wstring> removed, std::vector<std::wstring> added) {
    p->loading = true;
    p->again = false;
    const unsigned gen = ++p->gen;
    std::thread([id = p->id, gen, full, kind = p->kind, tool = p->tool, root = p->root, cwd = p->cwd, client = p->client, old = p->idx,
                 removed = std::move(removed), added = std::move(added), frame = g.frame]() {
        auto* r = new ProjList();
        r->id = id;
        r->gen = gen;
        r->full = full;
        // The files on disk below the project's root (not what the depot or
        // the repository says is there): quick, and exactly what is there.
        std::vector<std::string> paths;
        r->full = true;
        walkDisk(root, paths, r->note);
        auto idx = std::make_shared<ProjectIndex>();
        idx->build(std::move(paths));
        r->idx = std::move(idx);
        if (!PostMessageW(frame, WM_APP_PROJLIST, 0, (LPARAM)r)) delete r;
    }).detach();
}

Project* projFind(const std::wstring& path) {
    for (auto& p : g_projects)
        if (isUnder(path, p->root) || _wcsicmp(path.c_str(), p->root.c_str()) == 0) return p.get();
    return nullptr;
}

Project* projById(unsigned id) {
    for (auto& p : g_projects)
        if (p->id == id) return p.get();
    return nullptr;
}

Project* projAdd(VcsKind kind, const std::wstring& root, const std::wstring& tool, const std::wstring& cwd, const std::wstring& client) {
    auto np = std::make_unique<Project>();
    Project* p = np.get();
    p->id = ++g_projIds;
    p->kind = kind;
    p->root = root;
    p->tool = tool;
    p->cwd = cwd;
    p->client = client;
    p->label = leafName(root) + (kind == VcsKind::Git ? std::wstring(L"  \x00B7  Git") : L"  \x00B7  Perforce: " + client);
    auto w = std::make_shared<ProjWatch>();
    w->id = p->id;
    w->root = root;
    w->frame = g.frame;
    w->stop = CreateEventW(nullptr, TRUE, FALSE, nullptr);
    p->watch = w;
    std::thread(projWatchThread, w).detach();
    g_projects.push_back(std::move(np));
    // Too many: the oldest that is neither shown nor holding an open file goes.
    while (g_projects.size() > kProjMax) {
        size_t drop = g_projects.size();
        for (size_t i = 0; i < g_projects.size() && drop == g_projects.size(); i++) {
            Project* q = g_projects[i].get();
            if (q == p || q == g_fv.proj) continue;
            bool used = false;
            for (auto& t : g.tabs) used = used || isUnder(t->path, q->root);
            if (!used) drop = i;
        }
        if (drop == g_projects.size()) break;
        SetEvent(g_projects[drop]->watch->stop);
        g_projects.erase(g_projects.begin() + (std::ptrdiff_t)drop);
    }
    projStart(p, true);
    return p;
}

// The folder holding ".git" at or above `dir` ("" when none).
std::wstring gitRootOf(std::wstring dir) {
    while (!dir.empty()) {
        if (GetFileAttributesW(joinPath(dir, L".git").c_str()) != INVALID_FILE_ATTRIBUTES) return dir.size() == 2 && dir[1] == L':' ? dir + L"\\" : dir;
        const std::wstring up = parentFolder(dir);
        if (up.empty() || _wcsicmp(up.c_str(), dir.c_str()) == 0) break;
        dir = up;
    }
    return std::wstring();
}

// The project a tab's file belongs to: one already indexed that holds it,
// or (with `create`) a new one for the repository / workspace its version
// control answer names. Perforce first has to say where the workspace's root
// is; the project arrives with that answer.
Project* projectOf(const DocState* d, bool create) {
    if (!d || d->path.empty()) return nullptr;
    if (Project* p = projFind(d->path)) return p;
    if (!create || d->vcs.kind == VcsKind::None || d->vcs.toolMissing) return nullptr;
    const std::wstring dir = dirOf(d->path);
    if (d->vcs.kind == VcsKind::Git) {
        const std::wstring root = gitRootOf(dir);
        return root.empty() ? nullptr : projAdd(VcsKind::Git, root, gitCmd(), root, L"");
    }
    const std::wstring key = lowerW(dir);
    if (std::find(g_projAsked.begin(), g_projAsked.end(), key) != g_projAsked.end()) return nullptr;
    g_projAsked.push_back(key);
    std::thread([dir, frame = g.frame]() {
        const std::wstring tool = p4CmdFind(dir);  // (the connection whose workspace it is)
        auto* r = new ProjRoot{dir, L"", L"", tool};
        const RunResult info = runProcess(tool + L" -ztag info", dir, 30000, false, 1u << 20);
        if (info.started && !info.timedOut) {
            const std::vector<std::string> root = ztagAll(info.out, "clientRoot"), client = ztagAll(info.out, "clientName");
            if (!root.empty()) r->root = widenUtf8(root[0]);
            if (!client.empty()) r->client = widenUtf8(client[0]);
        }
        if (!PostMessageW(frame, WM_APP_PROJROOT, 0, (LPARAM)r)) delete r;
    }).detach();
    return nullptr;
}

// The workspace a path is in, as a key ("" while not known): Git, the
// repository's folder; Perforce, the root of the project that holds it.
std::wstring scWorkspaceOf(bool git, const std::wstring& path) {
    if (path.empty()) return std::wstring();
    if (git) {
        const DWORD at = GetFileAttributesW(path.c_str());
        const bool dir = at != INVALID_FILE_ATTRIBUTES && (at & FILE_ATTRIBUTE_DIRECTORY);
        return lowerW(gitRootOf(dir ? path : dirOf(path)));
    }
    if (Project* p = projFind(path)) return lowerW(p->root);
    return std::wstring();
}

// ---- what the source-control panels show is kept
//
// The panels are tied to the file in front: Changelists and Workspace Files
// show its workspace, History its history. Going to a file of a workspace that
// was shown before reads nothing: the panels show what they showed then, as
// they were left. Things are read when the app starts, when a file comes to
// the front whose workspace (or history) has not been shown yet, when
// something done here changes them, and on Source Control > Refresh.
std::map<std::wstring, ClState> g_scKeptCl;  // by workspace (scKeyOf): the ones not shown now
std::map<std::wstring, WsState> g_scKeptWs;
std::map<std::wstring, std::vector<Revision>> g_hiKept;  // by file (lower case)
bool g_hiStale = false;  // Refresh was chosen: the history shown is read again

// What a file, or the folder a panel reads from, belongs to: the Git
// repository, the Perforce workspace when its root is known, the folder until then.
std::wstring scKeyOf(bool git, const std::wstring& path) {
    const std::wstring root = scWorkspaceOf(git, path);
    if (!root.empty()) return (git ? L"g:" : L"p:") + root;
    const DWORD at = GetFileAttributesW(path.c_str());
    const bool dir = at != INVALID_FILE_ATTRIBUTES && (at & FILE_ATTRIBUTE_DIRECTORY);
    return L"d:" + lowerW(dir ? path : dirOf(path));
}

// The History panel shows the history of the file in front. It is read on a
// worker thread (it can take a moment) and shown when it arrives, if that file
// is still in front. A file that has no history leaves the panel as it is.
const UINT WM_APP_HISTORY = WM_APP + 66;
struct HiDone {
    unsigned gen = 0;
    std::wstring path;
    VcsKind kind = VcsKind::None;
    bool ok = false;
    std::vector<Revision> revs;
};
unsigned g_hiFollowGen = 0;
std::wstring g_hiAsked;  // the file whose history is being read: asked for once

void hiFollow() {
    if (!g_hiWnd || !g.d || g.d->vcsPending) return;
    const VcsInfo& v = g.d->vcs;
    if (g.d->path.empty() || v.kind == VcsKind::None || v.toolMissing || !v.tracked) {
        // No history for this file: the panel shows none (what it showed is kept for coming back), and why.
        std::wstring why = scWhyNot();
        if (why.empty()) why = L"This file is not in source control yet, so it has no history.";
        if (g_hi.path.empty() && g_hiNote == why) return;
        if (!g_hi.path.empty() && !g_history.empty()) g_hiKept[lowerW(g_hi.path)] = g_history;
        g_hi = HiState();
        g_history.clear();
        ++g_hiFollowGen;  // (what is being read for another file is not wanted any more)
        g_hiAsked.clear();
        g_hiNote = why;
        hiFill(g_hiWnd);
        InvalidateRect(g_hiWnd, nullptr, FALSE);
        dockInvalidate();  // the caption names the file
        return;
    }
    g_hiNote.clear();
    if (!g_hiStale) {
        if (g_hi.kind == v.kind && lstrcmpiW(g_hi.path.c_str(), g.d->path.c_str()) == 0) return;  // shown already
        const auto kept = g_hiKept.find(lowerW(g.d->path));
        if (kept != g_hiKept.end()) {  // shown before: as it was then
            if (!g_hi.path.empty() && !g_history.empty()) g_hiKept[lowerW(g_hi.path)] = g_history;
            g_hi.path = g.d->path;
            g_hi.kind = v.kind;
            g_history = g_hiKept[lowerW(g.d->path)];
            ++g_hiFollowGen;  // (what is being read for another file is not wanted any more)
            g_hiAsked.clear();
            hiFill(g_hiWnd);
            dockInvalidate();  // the caption names the file
            return;
        }
    }
    if (lstrcmpiW(g_hiAsked.c_str(), g.d->path.c_str()) == 0) return;  // on its way
    g_hiAsked = g.d->path;
    const unsigned gen = ++g_hiFollowGen;
    const std::wstring path = g.d->path;
    const VcsKind kind = v.kind;
    const HWND frame = g.frame;
    std::thread([gen, path, kind, frame]() {
        HiDone* d = new HiDone;
        d->gen = gen;
        d->path = path;
        d->kind = kind;
        std::wstring err;
        d->ok = fileHistory(path, kind, d->revs, err);
        if (!PostMessageW(frame, WM_APP_HISTORY, 0, (LPARAM)d)) delete d;
    }).detach();
}

void onHistoryRead(HiDone* raw) {
    std::unique_ptr<HiDone> d(raw);
    if (d->gen != g_hiFollowGen) return;  // another file came to the front since, and was asked for
    g_hiAsked.clear();
    if (g_hiWnd) InvalidateRect(g_hiWnd, nullptr, FALSE);  // (the spinner goes)
    if (!d->ok || !g_hiWnd || !g.d || lstrcmpiW(g.d->path.c_str(), d->path.c_str()) != 0) return;
    g_hiStale = false;
    if (!g_hi.path.empty() && !g_history.empty()) g_hiKept[lowerW(g_hi.path)] = g_history;  // what it showed, for coming back
    g_hi.path = d->path;
    g_hi.kind = d->kind;
    g_history = std::move(d->revs);
    hiFill(g_hiWnd);
    dockInvalidate();  // the caption names the file
}

// Source Control > Refresh: nothing that was kept is trusted any more, and what is shown is read again.
void scRefreshAsked() {
    g_scKeptCl.clear();
    g_scKeptWs.clear();
    g_hiKept.clear();
    g_hiAsked.clear();
    g_hiStale = true;
    g_scRefreshAsked = true;  // (the Changelists panel and History follow when source control has answered for the file)
    if (g_wsWnd && !g_ws.loading && !g_ws.cwd.empty()) wsStart(g_wsWnd);
}

// The file in front changed (or what source control says about it came, or
// which workspace it belongs to): the Changelists and Workspace panels that
// show another workspace than the file's read the file's one instead, and the
// History panel reads the file's history, all without taking the focus. Two keys that are
// not both known count as the same (nothing is read again on a guess).
// A file with no source control came to the front: the panels show nothing
// for it, and why (what they showed is kept, for coming back to it).
void scShowNothing(const std::wstring& why) {
    if (g_clWnd && !g_clBusy && !g_cl.dragging && g_cl.note != why) {
        if (!g_clReading && !g_cl.lists.empty()) g_scKeptCl[scKeyOf(g_cl.git, g_cl.git ? g_cl.top : g_cl.cwd)] = std::move(g_cl);
        ++g_clGen;  // (what is still being read is not wanted here)
        g_clReading = false;
        g_cl = ClState();
        g_cl.note = why;
        clFill(g_clWnd, -1);
        RedrawWindow(g_clWnd, nullptr, nullptr, RDW_INVALIDATE | RDW_ERASE | RDW_ALLCHILDREN);
    }
    if (g_wsWnd && g_ws.note != why) {
        if (!g_ws.loading && !g_ws.comparing && !g_ws.files.empty()) g_scKeptWs[scKeyOf(g_ws.git, g_ws.cwd)] = std::move(g_ws);
        ++g_wsGen;
        g_ws = WsState();
        g_ws.note = why;
        if (g_wsBar.edit) SetWindowTextW(g_wsBar.edit, L"");
        wsViews(g_wsWnd);
        wsApply(g_wsWnd);
        RedrawWindow(g_wsWnd, nullptr, nullptr, RDW_INVALIDATE | RDW_ERASE | RDW_ALLCHILDREN);
    }
}

void scFollowFile() {
    if (!g.d || g.d->vcsPending) return;  // (again when source control has answered)
    if (const std::wstring why = scWhyNot(); !why.empty()) {
        scShowNothing(why);
        hiFollow();
        return;
    }
    const VcsInfo& v = g.d->vcs;
    const bool git = v.kind == VcsKind::Git;
    const std::wstring mine = scWorkspaceOf(git, g.d->path);
    auto other = [&](bool panelGit, const std::wstring& panelPath) {
        if (panelGit != git) return true;
        const std::wstring theirs = scWorkspaceOf(panelGit, panelPath);
        if (!mine.empty() && !theirs.empty()) return mine != theirs;
        // Which workspace is not known for one of them (Perforce, before its
        // root is found, or where it has none): the folder decides. The same
        // folder is the same connection; another one is read anew.
        const DWORD at = GetFileAttributesW(panelPath.c_str());
        const bool dir = at != INVALID_FILE_ATTRIBUTES && (at & FILE_ATTRIBUTE_DIRECTORY);
        return lstrcmpiW(dirOf(g.d->path).c_str(), (dir ? panelPath : dirOf(panelPath)).c_str()) != 0;
    };
    const std::wstring now = scKeyOf(git, g.d->path);
    if (g_clWnd && other(g_cl.git, g_cl.git ? g_cl.top : g_cl.cwd)) {
        // What it shows is kept for coming back (unless it is still being read, or something is open over it).
        if (!g_clReading && !g_clBusy && !g_cl.dragging && !g_cl.lists.empty())
            g_scKeptCl[scKeyOf(g_cl.git, g_cl.git ? g_cl.top : g_cl.cwd)] = std::move(g_cl);
        const auto kept = g_scKeptCl.find(now);
        if (kept != g_scKeptCl.end() && kept->second.git == git) {
            ++g_clGen;  // (what is still being read for the other workspace is not wanted here)
            g_clReading = false;
            g_cl = std::move(kept->second);
            g_scKeptCl.erase(kept);
            g_cl.dragging = false;
            g_cl.dragged.clear();
            g_cl.dropList = -1;
            g_clFirst = false;
            g_clLoaded = GetTickCount64();
            clFill(g_clWnd, -1);
            RedrawWindow(g_clWnd, nullptr, nullptr, RDW_INVALIDATE | RDW_ERASE | RDW_ALLCHILDREN);
        } else {
            cmdChangelistFiles(false);  // not shown before: read
        }
    }
    if (g_wsWnd && other(g_ws.git, g_ws.cwd)) {
        if (!g_ws.loading && !g_ws.comparing && !g_ws.files.empty()) g_scKeptWs[scKeyOf(g_ws.git, g_ws.cwd)] = std::move(g_ws);
        const auto kept = g_scKeptWs.find(now);
        if (kept != g_scKeptWs.end() && kept->second.git == git) {
            ++g_wsGen;
            g_ws = std::move(kept->second);
            g_scKeptWs.erase(kept);
            g_ws.loading = false;
            g_ws.comparing = false;
            g_ws.filter.clear();
            if (g_wsBar.edit) SetWindowTextW(g_wsBar.edit, L"");
            wsViews(g_wsWnd);
            wsApply(g_wsWnd);
            RedrawWindow(g_wsWnd, nullptr, nullptr, RDW_INVALIDATE | RDW_ERASE | RDW_ALLCHILDREN);
        } else {
            cmdWorkspaceFiles(false);
        }
    }
    hiFollow();
}

void fvRebuildKeep();
void fvProjectSearch();

void onProjRoot(ProjRoot* raw) {
    std::unique_ptr<ProjRoot> r(raw);
    std::wstring root = r->root;
    for (wchar_t& c : root)
        if (c == L'/') c = L'\\';
    while (root.size() > 3 && root.back() == L'\\') root.pop_back();
    if (root.size() == 2 && root[1] == L':') root += L'\\';
    // No single root folder ("null"), no workspace, or the folder is not below
    // the root (alternate roots): no project.
    const bool drive = root.size() >= 3 && root[1] == L':', unc = root.size() > 2 && root[0] == L'\\' && root[1] == L'\\';
    if ((!drive && !unc) || r->client.empty() || r->client == L"*unknown*") return;
    if (!(isUnder(r->dir, root) || _wcsicmp(r->dir.c_str(), root.c_str()) == 0)) return;
    if (!projFind(r->dir)) projAdd(VcsKind::Perforce, root, r->tool, r->dir, r->client);
    fvFollow(false);
    scFollowFile();  // which workspace the file in front belongs to may be known only now
}

void onProjList(ProjList* raw) {
    std::unique_ptr<ProjList> r(raw);
    Project* p = projById(r->id);
    if (!p || r->gen != p->gen) return;  // gone, or a newer read is on its way
    p->loading = false;
    p->note = r->note;
    if (r->full) p->loadedAt = GetTickCount64();
    if (p->again) SetTimer(g.frame, kTimerProj, 300, nullptr);
    // Often nothing changed (a file saved, a build's output, which is ignored): the tree stays as it is.
    const bool same = p->idx && r->idx && p->idx->sameFiles(*r->idx);
    if (same) return;
    p->idx = r->idx;
    scriptsRefresh(false);  // its scripts may have changed
    if (p == g_fv.proj && g_fv.on && g_fv.tree) {
        if (g_fv.searching) fvProjectSearch();
        else fvRebuildKeep();
    }
}

// The watchers said something changed: wait for things to settle (a build or
// a sync changes many files in a row), then bring the lists up to date.
void onProjChanged() { SetTimer(g.frame, kTimerProj, 700, nullptr); }

void onProjTimer() {
    KillTimer(g.frame, kTimerProj);
    for (auto& up : g_projects) {
        Project* p = up.get();
        std::vector<std::pair<DWORD, std::wstring>> ch;
        bool over = false;
        {
            std::lock_guard<std::mutex> lk(p->watch->mu);
            ch.swap(p->watch->changes);
            over = p->watch->overflow;
            p->watch->overflow = false;
            p->watch->posted = false;
        }
        if (over) {
            projLoad(p);
        } else if (!ch.empty()) {
            if (p->kind == VcsKind::Git) {
                // Any file added, removed or renamed; inside .git only the index (git add, rm,
                // checkout) and HEAD count. Git's own list says what is in the project.
                bool relevant = false;
                for (const auto& c : ch) {
                    const std::wstring& n = c.second;
                    if (n.size() >= 4 && _wcsnicmp(n.c_str(), L".git", 4) == 0 && (n.size() == 4 || n[4] == L'\\')) {
                        relevant = relevant || !_wcsicmp(n.c_str(), L".git\\index") || !_wcsicmp(n.c_str(), L".git\\HEAD");
                        continue;
                    }
                    relevant = true;
                }
                if (relevant) projLoad(p);
            } else {
                std::vector<std::wstring> removed, added;
                for (const auto& c : ch) {
                    if (c.first == FILE_ACTION_ADDED || c.first == FILE_ACTION_RENAMED_NEW_NAME) added.push_back(c.second);
                    else if (c.first == FILE_ACTION_REMOVED || c.first == FILE_ACTION_RENAMED_OLD_NAME) removed.push_back(c.second);
                }
                if (removed.empty() && added.empty()) continue;
                if (p->loading || !p->idx) {
                    p->again = true;  // a whole new list is coming; read once more after it
                    continue;
                }
                projStart(p, false, std::move(removed), std::move(added));
            }
        }
        if (p->again && !p->loading) projLoad(p);
    }
}

// Coming back to the app: Perforce lists change on the server too (sync,
// submit from elsewhere), so an old one is read again.
void projOnActivate() {
    for (auto& p : g_projects)
        if (p->kind == VcsKind::Perforce && !p->loading && p->loadedAt && GetTickCount64() - p->loadedAt > kProjP4Stale) projLoad(p.get());
}

// ---- the folder view in a project

// The tree for the project: its root, open, listing from the index (from the
// disk until the index is there).
void fvShowProject() {
    Project* p = g_fv.proj;
    g_fv.root = p->root;
    fvRedraw(false);
    g_fv.revealing = true;
    TreeView_DeleteAllItems(g_fv.tree);
    g_fv.nodes.clear();
    HTREEITEM item = fvAdd(TVI_ROOT, p->label, p->root, 1);
    g_fv.rootItem = item;
    fvOpen(item);
    TreeView_SetItemState(g_fv.tree, item, TVIS_BOLD, TVIS_BOLD);
    g_fv.revealing = false;
    fvRedraw(true);
    TreeView_SelectSetFirstVisible(g_fv.tree, item);
    InvalidateRect(g_fv.tree, nullptr, TRUE);
}

// Lists a folder of the project from its index. False when there is no index yet
// (or the folder is not in the project): the disk is listed instead.
bool fvFillProject(HTREEITEM item, size_t node) {
    Project* p = g_fv.proj;
    if (!p || !p->idx) return false;
    const std::wstring dir = g_fv.nodes[node].path;
    std::wstring rel;
    if (_wcsicmp(dir.c_str(), p->root.c_str()) != 0) {
        if (!isUnder(dir, p->root)) return false;
        rel = dir.substr(p->root.size());
        while (!rel.empty() && rel[0] == L'\\') rel.erase(0, 1);
    }
    std::shared_ptr<const ProjectIndex> x = p->idx;  // stays alive while the tree is filled
    g_fv.nodes[node].filled = true;
    const u32 f = x->findFolder(toUtf8(rel));
    if (f == ProjectIndex::NONE || (x->folder(f).folders.empty() && x->folder(f).files.empty())) {
        TVITEMW it = {};
        it.mask = TVIF_CHILDREN;
        it.hItem = item;
        it.cChildren = 0;
        TreeView_SetItem(g_fv.tree, &it);
        return true;
    }
    const ProjectIndex::Folder fo = x->folder(f);  // a copy: adding items can move the nodes
    for (u32 c : fo.folders) {
        const std::wstring name = widenUtf8(x->folder(c).name);
        fvAdd(item, name, joinPath(dir, name), 1);
    }
    const bool sizes = fo.files.size() <= 3000;  // the size of each file, unless there are very many
    for (u32 i : fo.files) {
        const std::wstring name = widenUtf8(std::string(x->name(i)));
        const std::wstring full = joinPath(dir, name);
        std::wstring label = name;
        WIN32_FILE_ATTRIBUTE_DATA fa;
        if (sizes && GetFileAttributesExW(full.c_str(), GetFileExInfoStandard, &fa)) {
            const u64 sz = ((u64)fa.nFileSizeHigh << 32) | fa.nFileSizeLow;
            label += L"  (" + (sz < 1024 ? std::to_wstring(sz) + L" B" : humanSize(sz)) + L")";
        }
        fvAdd(item, label, full, 0);
    }
    return true;
}

// Opens the folders down to `path` and returns its item (nullptr when it is not in the tree).
HTREEITEM fvWalkTo(const std::wstring& path) {
    HTREEITEM item = g_fv.rootItem;
    if (!item) return nullptr;
    if (_wcsicmp(path.c_str(), g_fv.root.c_str()) == 0) return item;
    if (!isUnder(path, g_fv.root)) return nullptr;
    std::wstring rest = path.substr(g_fv.root.size());
    while (!rest.empty() && (rest[0] == L'\\' || rest[0] == L'/')) rest.erase(0, 1);
    while (item && !rest.empty()) {
        const size_t k = rest.find_first_of(L"\\/");
        const std::wstring part = rest.substr(0, k);
        rest = k == std::wstring::npos ? L"" : rest.substr(k + 1);
        fvOpen(item);
        HTREEITEM c = TreeView_GetChild(g_fv.tree, item), found = nullptr;
        for (; c; c = TreeView_GetNextSibling(g_fv.tree, c))
            if (_wcsicmp(leafName(g_fv.nodes[fvNodeOf(c)].path).c_str(), part.c_str()) == 0) {
                found = c;
                break;
            }
        item = found;
    }
    return item;
}

// The project's list changed: the tree again, with the same folders open,
// the same item selected and the same part scrolled into view.
void fvRebuildKeep() {
    std::vector<std::wstring> open;
    std::function<void(HTREEITEM)> walk = [&](HTREEITEM it) {
        for (; it; it = TreeView_GetNextSibling(g_fv.tree, it))
            if (TreeView_GetItemState(g_fv.tree, it, TVIS_EXPANDED) & TVIS_EXPANDED) {
                open.push_back(g_fv.nodes[fvNodeOf(it)].path);
                walk(TreeView_GetChild(g_fv.tree, it));
            }
    };
    walk(TreeView_GetRoot(g_fv.tree));
    std::wstring sel, top;
    if (HTREEITEM s = TreeView_GetSelection(g_fv.tree)) sel = g_fv.nodes[fvNodeOf(s)].path;
    if (HTREEITEM t = TreeView_GetFirstVisible(g_fv.tree)) top = g_fv.nodes[fvNodeOf(t)].path;
    fvRedraw(false);  // before the tree is emptied: it is shown again only when rebuilt as it was
    fvSetRoot(g_fv.root);
    g_fv.revealing = true;
    for (const std::wstring& f : open)
        if (HTREEITEM it = fvWalkTo(f)) fvOpen(it);
    if (!sel.empty())
        if (HTREEITEM it = fvWalkTo(sel)) TreeView_SelectItem(g_fv.tree, it);
    if (!top.empty())
        if (HTREEITEM it = fvWalkTo(top)) TreeView_SelectSetFirstVisible(g_fv.tree, it);
    g_fv.revealing = false;
    fvRedraw(true);
    InvalidateRect(g_fv.tree, nullptr, FALSE);
}

// The search over the project, on every keystroke. Typing on narrows the
// last matches instead of going through the whole project again.
struct FvProjQuery {
    std::shared_ptr<const ProjectIndex> idx;
    std::string q;
    std::vector<u32> all;
} g_fvPq;

// The search runs on a worker thread (the list is in memory and never
// changes once made, so it can be read from there): typing is never held up
// by it. Each keystroke asks again; an answer to an older question is dropped.
const UINT WM_APP_FVPQ = WM_APP + 85;
struct FvPqDone {
    unsigned gen = 0;
    std::shared_ptr<const ProjectIndex> idx;
    std::string q;
    std::vector<ProjectIndex::Hit> hits;
    std::vector<u32> all;
    size_t total = 0;
};
unsigned g_fvPqGen = 0;
bool g_fvPqBusy = false;  // a search is under way: the box's spinner turns
const size_t kFvHitsShown = 300;  // rows put in the tree (the count says how many match)

void fvProjectSearch() {
    Project* p = g_fv.proj;
    std::wstring q = editText(g_fvBar.edit);
    while (!q.empty() && q.back() == L' ') q.pop_back();
    while (!q.empty() && q[0] == L' ') q.erase(0, 1);
    g_fvBar.noMatch = false;
    if (q.empty()) {
        ++g_fvPqGen;
        g_fvPqBusy = false;
        g_fvPq = FvProjQuery();
        g_fvBar.status.clear();
        InvalidateRect(g_fvBar.wnd, nullptr, FALSE);
        InvalidateRect(g_fvBar.edit, nullptr, TRUE);
        if (g_fv.searching) {
            g_fv.searching = false;
            fvSetRoot(g_fv.root);
            fvReveal(g.d->path);
        }
        return;
    }
    g_fv.searching = true;
    g_fvQuery = lowerW(q);
    if (!p->idx) {
        g_fvBar.status = p->note.empty() ? L"Indexing\x2026" : p->note;
        InvalidateRect(g_fvBar.wnd, nullptr, FALSE);
        return;  // searched when the list arrives
    }
    const std::string qq = toUtf8(q);
    const bool narrow = g_fvPq.idx == p->idx && !g_fvPq.q.empty() && qq.size() > g_fvPq.q.size() && qq.compare(0, g_fvPq.q.size(), g_fvPq.q) == 0;
    const unsigned gen = ++g_fvPqGen;
    g_fvPqBusy = true;
    spinKick();
    std::vector<u32> within;
    if (narrow) within = g_fvPq.all;
    std::thread([gen, idx = p->idx, qq, narrow, within = std::move(within), frame = g.frame]() {
        auto* d = new FvPqDone();
        d->gen = gen;
        d->idx = idx;
        d->q = qq;
        d->hits = idx->search(qq, kFvHitsShown, &d->total, narrow ? &within : nullptr, &d->all);
        if (!PostMessageW(frame, WM_APP_FVPQ, 0, (LPARAM)d)) delete d;
    }).detach();
}

void onFvProjectHits(FvPqDone* raw) {
    std::unique_ptr<FvPqDone> d(raw);
    if (d->gen != g_fvPqGen) return;  // typed on since
    g_fvPqBusy = false;
    Project* p = g_fv.proj;
    if (!p || p->idx != d->idx || !g_fv.searching || !g_fv.tree) return;
    g_fvPq.idx = d->idx;
    g_fvPq.q = d->q;
    g_fvPq.all.swap(d->all);
    const size_t total = d->total;
    fvRedraw(false);
    g_fv.revealing = true;
    TreeView_DeleteAllItems(g_fv.tree);
    g_fv.nodes.clear();
    g_fv.rootItem = nullptr;
    for (const ProjectIndex::Hit& h : d->hits) {
        // "main.cpp    src\win": the name first, where it is after it.
        const std::wstring name = widenUtf8(std::string(d->idx->name(h.file)));
        const std::wstring dir = widenUtf8(std::string(d->idx->dir(h.file)));
        fvAdd(TVI_ROOT, dir.empty() ? name : name + L"    " + dir, joinPath(p->root, widenUtf8(std::string(d->idx->path(h.file)))), 0);
    }
    if (!d->hits.empty()) TreeView_SelectItem(g_fv.tree, TreeView_GetRoot(g_fv.tree));
    g_fv.revealing = false;
    fvRedraw(true);
    InvalidateRect(g_fv.tree, nullptr, FALSE);
    g_fvBar.noMatch = total == 0;
    g_fvBar.status = total == 0 ? L"No files" : total == 1 ? L"1 file" : std::to_wstring(total) + L" files";
    if (p->loading) g_fvBar.status += L" \x2026";
    InvalidateRect(g_fvBar.wnd, nullptr, FALSE);
}

// The file in front changed (another tab, a file opened, its version control
// answered): show its project, or its folder when it has none. Untitled tabs
// leave the view as it is. `force`: build the tree again even if the project
// is the one shown (the view was hidden while its list changed).
// What the folder view had open, selected and at its top, for every place it
// has shown (a project, or a folder on disk): coming back to a place finds it
// as it was left.
struct FvKeep {
    std::vector<std::wstring> open;
    std::wstring sel, top;
};
std::map<std::wstring, FvKeep> g_fvKeep;

std::wstring fvKeepKey() {
    if (g_fv.proj) return L"p:" + lowerW(projRoot(g_fv.proj));
    return g_fv.root.empty() ? std::wstring() : L"d:" + lowerW(g_fv.root);
}

FvKeep fvCapture() {
    FvKeep k;
    std::function<void(HTREEITEM)> walk = [&](HTREEITEM it) {
        for (; it; it = TreeView_GetNextSibling(g_fv.tree, it))
            if (TreeView_GetItemState(g_fv.tree, it, TVIS_EXPANDED) & TVIS_EXPANDED) {
                k.open.push_back(g_fv.nodes[fvNodeOf(it)].path);
                walk(TreeView_GetChild(g_fv.tree, it));
            }
    };
    walk(TreeView_GetRoot(g_fv.tree));
    if (HTREEITEM s = TreeView_GetSelection(g_fv.tree)) k.sel = g_fv.nodes[fvNodeOf(s)].path;
    if (HTREEITEM t = TreeView_GetFirstVisible(g_fv.tree)) k.top = g_fv.nodes[fvNodeOf(t)].path;
    return k;
}

void fvRestore(const FvKeep& k) {
    g_fv.revealing = true;
    for (const std::wstring& f : k.open)
        if (HTREEITEM it = fvWalkTo(f)) fvOpen(it);
    if (!k.sel.empty())
        if (HTREEITEM it = fvWalkTo(k.sel)) TreeView_SelectItem(g_fv.tree, it);
    if (!k.top.empty())
        if (HTREEITEM it = fvWalkTo(k.top)) TreeView_SelectSetFirstVisible(g_fv.tree, it);
    g_fv.revealing = false;
    InvalidateRect(g_fv.tree, nullptr, FALSE);
}

void fvFollow(bool force) {
    Project* p = projectOf(g.d, true);  // indexed whether or not the view shows
    if (!g_fv.on || !g_fv.tree || g_fv.revealing || g.d->path.empty()) return;
    // Neither this file nor the one before is in a project, and this one is not below the folder shown: its folder.
    const bool moved = !p && !g_fv.proj && !g_fv.root.empty() && !isUnder(g.d->path, g_fv.root);
    if (p != g_fv.proj || force || moved) {
        const std::wstring was = fvKeepKey();
        if (!was.empty() && TreeView_GetRoot(g_fv.tree)) g_fvKeep[was] = fvCapture();
        g_fv.proj = p;
        g_fvBar.placeholder = p ? L"Search project files" : L"Search files";
        InvalidateRect(g_fvBar.edit, nullptr, TRUE);
        g_fvPq = FvProjQuery();
        if (p) fvSetRoot(p->root);
        else fvSetRoot(parentFolder(g.d->path));
        const auto kept = g_fvKeep.find(fvKeepKey());
        if (kept != g_fvKeep.end() && !g_fv.searching) fvRestore(kept->second);
        if (g_fv.searching) {
            fvStartSearch();  // the same words, in the new place
            return;
        }
    }
    if (!g_fv.searching) fvReveal(g.d->path);
}

void setupFvBar() {
    createBar(g_fvBar, g.frame, false);
    g_fvBar.compact = true;
    BarButton gh{BAR_GITHUB, nullptr, 0, false, false, 0, {}, L"Create a GitHub repository from this folder"};
    gh.outside = true;
    g_fvBar.buttons.push_back(gh);
    g_fvBar.placeholder = L"Search files";
    g_fvBar.action = onFvBarAction;
    g_fvBar.changed = []() {
        InvalidateRect(g_fvBar.edit, nullptr, TRUE);  // the placeholder goes or comes back
        // A project's index is in memory: it is searched on every keystroke.
        if (g_fv.proj) {
            fvProjectSearch();
            return;
        }
        // Folders on disk: searching waits for Enter; an emptied box goes back to the folder tree at once.
        if (GetWindowTextLengthW(g_fvBar.edit) == 0) fvStartSearch();
    };
}

void toggleFolderView() {
    if (!g_fv.tree) {
        g_fv.tree = CreateWindowExW(0, UI_TREE, L"",
                                    WS_CHILD | WS_TABSTOP | TVS_HASBUTTONS | TVS_LINESATROOT | TVS_SHOWSELALWAYS | TVS_FULLROWSELECT |
                                        TVS_TRACKSELECT,
                                    0, 0, 0, 0, g.frame, (HMENU)(INT_PTR)2, g.inst, nullptr);
        SetWindowSubclass(g_fv.tree, fvTreeProc, 2, 0);  // Ctrl+click and Shift+click pick several files
        SendMessageW(g_fv.tree, UITVM_SETBOX, 1, 0);       // and so does a box (UITVN_BOX)
        SendMessageW(g_fv.tree, UITVM_SETICONSIZE, (WPARAM)fileIconPx(), 0);
        g_fv.splitter = CreateWindowExW(0, kSplitClass, L"", WS_CHILD, 0, 0, 0, 0, g.frame, nullptr, g.inst, nullptr);
        SetWindowLongPtrW(g_fv.splitter, GWLP_USERDATA, 1);  // the folder view's divider
        setupFvBar();
        g_fvBar.tabTo = g_fv.tree;  // Down (and Tab) from the search box go to the results
        fvTheme();
    dockTheme();
    }
    g_fv.on = !g_fv.on;
    if (g_fv.on && !g.d->path.empty()) {
        fvFollow(true);  // the file's project, or its folder
    } else if (g_fv.on && g_fv.root.empty()) {
        wchar_t home[MAX_PATH];
        if (GetEnvironmentVariableW(L"USERPROFILE", home, MAX_PATH)) fvSetRoot(home);
    }
    layoutFrame();
    SetFocus(g_fv.on ? g_fv.tree : g.view);
    if (IsWindowVisible(g.frame)) saveSettings();  // not while starting up (the window is not placed yet)
}

// The folder of the file in front ("" for Untitled).
std::wstring fileFolder() {
    if (g.d->path.empty()) return L"";
    size_t k = g.d->path.find_last_of(L"\\/");
    return k == std::wstring::npos ? std::wstring() : g.d->path.substr(0, k);
}

// Every tab has a terminal of its own, started in its file's folder (the
// home folder for Untitled) the first time it is shown. The panel shows the
// one of the file in front; the folder view follows that file too.
void termFollowFile() {
    scriptsRefresh(false);  // the Command Palette follows the file's project too
    if (g.term && g.termOn) {
        std::wstring folder = fileFolder();
        if (folder.empty()) {
            wchar_t home[MAX_PATH];
            if (GetEnvironmentVariableW(L"USERPROFILE", home, MAX_PATH)) folder = home;
        }
        termSelect((UINT_PTR)g.d, folder);
    }
    fvFollow(false);
}

// ====================================================================== Command Palette (PowerShell scripts)
//
// A panel listing every .ps1 script of the project (the Git repository or
// Perforce workspace of the file in front; without one, the scripts below
// the file's folder), by folder. Double click (or Enter) runs one in the
// terminal. They are in the search (Ctrl+Shift+F) too, as "Run …".

struct Scripts {
    HWND tree = nullptr;
    bool on = false;
    std::wstring root;                // what they are below
    std::vector<std::wstring> paths;  // full paths, sorted
    const void* from = nullptr;       // the project index (or folder) they were read from
    std::vector<std::wstring> words;  // the filter, lower case: every word in the name (or the folder)
} g_scripts;

HWND g_scriptsTree() { return g_scripts.tree; }
bool g_scriptsOn() { return g_scripts.on && g_scripts.tree != nullptr; }

bool isPs1(const std::wstring& p) { return p.size() > 4 && _wcsicmp(p.c_str() + p.size() - 4, L".ps1") == 0; }

// The scripts of the file in front's project, or below its folder.
void scriptsGather(std::vector<std::wstring>& out, std::wstring& root) {
    out.clear();
    root.clear();
    if (Project* p = projectOf(g.d, true); p && p->idx) {
        root = projRoot(p);
        const auto& idx = *p->idx;
        for (u32 i = 0; i < (u32)idx.size(); i++) {
            const std::string_view rel = idx.path(i);
            if (rel.size() > 4 && _strnicmp(rel.data() + rel.size() - 4, ".ps1", 4) == 0)
                out.push_back(joinPath(root, widenUtf8(std::string(rel))));
        }
        return;
    }
    root = fileFolder();
}

// The scripts of a folder that is no project, found in the background
// (WM_APP_SCRIPTS); the panel's box spins meanwhile.
const UINT WM_APP_SCRIPTS = WM_APP + 81;
struct ScriptsFound {
    unsigned gen = 0;
    std::wstring root;
    std::vector<std::wstring> paths;
};
std::atomic<unsigned> g_scriptsGen{0};
bool g_scriptsLoading = false;

void scriptsWalk(const std::wstring& start) {
    const unsigned gen = ++g_scriptsGen;
    g_scriptsLoading = true;
    g_spBar.spinning = true;
    if (g_spBar.wnd) barLayout(g_spBar);
    spinKick();
    std::thread([start, gen, frame = g.frame]() {
        std::vector<std::string> rel;
        std::wstring note;
        walkDisk(start, rel, note, 20000, [](const wchar_t* n) { return isPs1(n); });
        auto* r = new ScriptsFound();
        r->gen = gen;
        r->root = start;
        r->paths.reserve(rel.size());
        for (const std::string& x : rel) r->paths.push_back(joinPath(start, widenUtf8(x)));
        if (!PostMessageW(frame, WM_APP_SCRIPTS, 0, (LPARAM)r)) delete r;
    }).detach();
}

void scriptsFill();
void onScriptsFound(ScriptsFound* raw) {
    std::unique_ptr<ScriptsFound> r(raw);
    if (r->gen != g_scriptsGen.load()) return;  // an older walk
    g_scriptsLoading = false;
    g_spBar.spinning = false;
    if (g_spBar.wnd) barLayout(g_spBar);
    g_scripts.root = r->root;
    g_scripts.paths = std::move(r->paths);
    std::sort(g_scripts.paths.begin(), g_scripts.paths.end(), [](const std::wstring& a, const std::wstring& b) {
        return CompareStringOrdinal(a.c_str(), -1, b.c_str(), -1, TRUE) == CSTR_LESS_THAN;
    });
    scriptsFill();
}

std::wstring relTo(const std::wstring& path, const std::wstring& root) {
    if (!root.empty() && path.size() > root.size() && _wcsnicmp(path.c_str(), root.c_str(), root.size()) == 0) {
        std::wstring r = path.substr(root.size());
        while (!r.empty() && (r[0] == L'\\' || r[0] == L'/')) r.erase(0, 1);
        return r;
    }
    return path;
}

// Runs a script in the terminal of the file in front, from the script's own folder.
void runScript(const std::wstring& path) {
    if (GetFileAttributesW(path.c_str()) == INVALID_FILE_ATTRIBUTES) {
        MessageBeep(MB_OK);
        return;
    }
    if (!g.termOn || !g.term || !dockShowing(DP_TERMINAL)) showHideTerminal();  // open it, in front
    else termFollowFile();
    auto q = [](const std::wstring& s) {
        std::wstring r = L"'";
        for (wchar_t c : s) {
            if (c == L'\'' || c == L'\x2018' || c == L'\x2019') r += c;  // doubled, as PowerShell wants
            r += c;
        }
        return r + L"'";
    };
    termRun(L"Set-Location -LiteralPath " + q(parentFolder(path)) + L"; & " + q(path));
    SetFocus(g.term);
}

void scriptsFill() {
    HWND t = g_scripts.tree;
    if (!t) return;
    SendMessageW(t, WM_SETREDRAW, FALSE, 0);
    TreeView_DeleteAllItems(t);
    auto add = [&](const std::wstring& label, LPARAM data, int icon) {
        TVINSERTSTRUCTW is = {};
        is.hParent = TVI_ROOT;
        is.hInsertAfter = TVI_LAST;
        is.item.mask = TVIF_TEXT | TVIF_PARAM | TVIF_IMAGE | TVIF_SELECTEDIMAGE;
        is.item.pszText = (LPWSTR)label.c_str();
        is.item.lParam = data;
        is.item.iImage = is.item.iSelectedImage = icon;
        return TreeView_InsertItem(t, &is);
    };
    if (g_scripts.paths.empty() && !g_scriptsLoading)
        add(g_scripts.root.empty() ? L"No project: open a file in one" : L"No PowerShell scripts here", -1, -1);
    // Just the commands, by name; where each one lives is in its tooltip.
    const int fileIcon = shellIcon(L"x.ps1", false, false);
    std::vector<size_t> order(g_scripts.paths.size());
    for (size_t i = 0; i < order.size(); i++) order[i] = i;
    auto nameOf = [](const std::wstring& p) { const size_t k = p.find_last_of(L"\\/"); return k == std::wstring::npos ? p : p.substr(k + 1); };
    std::stable_sort(order.begin(), order.end(), [&](size_t x, size_t y) {
        return CompareStringOrdinal(nameOf(g_scripts.paths[x]).c_str(), -1, nameOf(g_scripts.paths[y]).c_str(), -1, TRUE) == CSTR_LESS_THAN;
    });
    size_t shown = 0;
    for (size_t i : order) {
        if (!g_scripts.words.empty()) {
            const std::wstring hay = lowerW(relTo(g_scripts.paths[i], g_scripts.root));
            bool all = true;
            for (const std::wstring& wd : g_scripts.words)
                if (hay.find(wd) == std::wstring::npos) all = false;
            if (!all) continue;
        }
        shown++;
        std::wstring n = nameOf(g_scripts.paths[i]);
        if (n.size() > 4) n.resize(n.size() - 4);  // no ".ps1"
        add(n, (LPARAM)i, fileIcon);
    }
    if (!g_scripts.words.empty()) {
        if (HTREEITEM first = TreeView_GetRoot(t)) TreeView_SelectItem(t, first);
        g_spBar.status = shown ? std::to_wstring(shown) : std::wstring(L"No results");
        g_spBar.noMatch = shown == 0;
    } else {
        g_spBar.status.clear();
        g_spBar.noMatch = false;
    }
    if (g_spBar.wnd) InvalidateRect(g_spBar.wnd, nullptr, FALSE);
    SendMessageW(t, WM_SETREDRAW, TRUE, 0);
    InvalidateRect(t, nullptr, TRUE);
}

// Reads the list again when the project (or folder) behind it changed.
void scriptsRefresh(bool force) {
    if (!g_scripts.on || !g_scripts.tree) return;
    Project* p = projectOf(g.d, true);
    const void* from = p && p->idx ? (const void*)p->idx.get() : nullptr;
    const std::wstring folder = fileFolder();
    if (!force && from && from == g_scripts.from) return;
    if (!force && !from && !g_scripts.from && _wcsicmp(folder.c_str(), g_scripts.root.c_str()) == 0) return;
    if (!from) {
        // A project whose list is still coming: it is shown when it comes (onProjList).
        // No project: the folder is walked in the background.
        g_scripts.from = nullptr;
        g_scripts.paths.clear();
        g_scripts.root = p ? projRoot(p) : folder;
        scriptsFill();
        if (p) {
            ++g_scriptsGen;  // (a walk under way is not wanted any more)
            g_scriptsLoading = true;
            g_spBar.spinning = true;
            if (g_spBar.wnd) barLayout(g_spBar);
            spinKick();
        } else if (!folder.empty()) {
            scriptsWalk(folder);
        }
        return;
    }
    ++g_scriptsGen;
    if (g_scriptsLoading) {
        g_scriptsLoading = false;
        g_spBar.spinning = false;
        if (g_spBar.wnd) barLayout(g_spBar);
    }
    scriptsGather(g_scripts.paths, g_scripts.root);
    std::sort(g_scripts.paths.begin(), g_scripts.paths.end(), [](const std::wstring& a, const std::wstring& b) {
        return CompareStringOrdinal(a.c_str(), -1, b.c_str(), -1, TRUE) == CSTR_LESS_THAN;
    });
    g_scripts.from = from;
    scriptsFill();
}

LRESULT onScriptsNotify(NMHDR* h) {
    if (h->code == NM_CUSTOMDRAW) {  // a script's state in source control, over its icon
        const LPARAM n = ((const NMTVCUSTOMDRAW*)h)->nmcd.lItemlParam;
        const bool file = ((const NMTVCUSTOMDRAW*)h)->nmcd.dwDrawStage == CDDS_ITEMPOSTPAINT && n >= 0 && (size_t)n < g_scripts.paths.size();
        return treeMarksDraw(g_scripts.tree, h, file ? g_scripts.paths[(size_t)n] : std::wstring());
    }
    if (h->code == TVN_BEGINDRAGW) {  // a script is picked up: it can be dropped on the editor, the terminal, a changelist
        const LPARAM n = ((const NMTREEVIEWW*)h)->itemNew.lParam;
        if (n >= 0 && (size_t)n < g_scripts.paths.size())
            fileDragStart(g_scripts.tree, std::vector<std::wstring>(1, g_scripts.paths[(size_t)n]), std::vector<std::pair<int, int>>(), false);
        return 0;
    }
    if (h->code == TVN_GETINFOTIPW) {  // the full path of the script under the mouse
        auto* tip = (NMTVGETINFOTIPW*)h;
        if (tip->lParam >= 0 && (size_t)tip->lParam < g_scripts.paths.size() && tip->pszText && tip->cchTextMax > 0)
            lstrcpynW(tip->pszText, g_scripts.paths[(size_t)tip->lParam].c_str(), tip->cchTextMax);
        return 0;
    }
    auto runSel = [](HTREEITEM it) {
        if (!it) return;
        TVITEMW tv = {};
        tv.mask = TVIF_PARAM;
        tv.hItem = it;
        TreeView_GetItem(g_scripts.tree, &tv);
        if (tv.lParam >= 0 && (size_t)tv.lParam < g_scripts.paths.size()) runScript(g_scripts.paths[(size_t)tv.lParam]);
    };
    if (h->code == NM_DBLCLK) {
        TVHITTESTINFO ht = {};
        GetCursorPos(&ht.pt);
        ScreenToClient(g_scripts.tree, &ht.pt);
        HTREEITEM it = TreeView_HitTest(g_scripts.tree, &ht);
        if (it && (ht.flags & (TVHT_ONITEM | TVHT_ONITEMRIGHT))) runSel(it);
        return 1;
    }
    if (h->code == NM_RCLICK) {  // a script: run, edit, ... and Windows' menu for it
        TVHITTESTINFO ht = {};
        GetCursorPos(&ht.pt);
        const POINT screen = ht.pt;
        ScreenToClient(g_scripts.tree, &ht.pt);
        HTREEITEM it = TreeView_HitTest(g_scripts.tree, &ht);
        if (!it || !(ht.flags & (TVHT_ONITEM | TVHT_ONITEMRIGHT))) return 1;
        TreeView_SelectItem(g_scripts.tree, it);
        TVITEMW tv = {};
        tv.mask = TVIF_PARAM;
        tv.hItem = it;
        TreeView_GetItem(g_scripts.tree, &tv);
        if (tv.lParam < 0 || (size_t)tv.lParam >= g_scripts.paths.size()) return 1;
        const std::wstring path = g_scripts.paths[(size_t)tv.lParam];
        enum { S_RUN = 1, S_EDIT };
        HMENU m = CreatePopupMenu();
        AppendMenuW(m, MF_STRING, S_RUN, L"&Run\tEnter");
        AppendMenuW(m, MF_STRING, S_EDIT, L"&Edit");
        FileMenu fm;  // what can be done with the file, as everywhere files are shown
        fm.count = 1;
        fm.first = path;
        fm.open = false;
        fileMenuAdd(m, fm);
        const UINT cmd = scMenu(g.frame, m, screen);
        if (fileMenuRun(cmd, fm, [path]() { return std::vector<std::wstring>(1, path); }, g.frame, screen)) {
            if (cmd == FM_DELETE || cmd == FM_RENAME) scriptsRefresh(true);
            return 1;
        }
        switch (cmd) {
        case S_RUN: runScript(path); break;
        case S_EDIT: openInTab(path); break;
        }
        return 1;
    }
    if (h->code == TVN_KEYDOWN) {
        const auto* k = (NMTVKEYDOWN*)h;
        if (k->wVKey == VK_RETURN) runSel(TreeView_GetSelection(g_scripts.tree));
        if (k->wVKey == VK_F5) scriptsRefresh(true);  // the list again
        return 0;
    }
    return 0;
}

void scriptsTheme() {
    if (!g_scripts.tree) return;
    treeModern(g_scripts.tree);
    TreeView_SetBkColor(g_scripts.tree, g.pal.bg);
    TreeView_SetTextColor(g_scripts.tree, g.pal.fg);
    SendMessageW(g_scripts.tree, WM_SETFONT, (WPARAM)g.uiFont, TRUE);
    InvalidateRect(g_scripts.tree, nullptr, TRUE);
}

void toggleScripts() {
    if (!g_scripts.tree) {
        g_scripts.tree = CreateWindowExW(0, UI_TREE, L"",
                                         WS_CHILD | WS_TABSTOP | TVS_SHOWSELALWAYS | TVS_FULLROWSELECT | TVS_INFOTIP,
                                         0, 0, 0, 0, g.frame, (HMENU)(INT_PTR)3, g.inst, nullptr);
        SendMessageW(g_scripts.tree, UITVM_SETICONSIZE, (WPARAM)fileIconPx(), 0);
        createBar(g_spBar, g.frame, false);
        g_spBar.compact = true;
        g_spBar.placeholder = L"Filter";
        g_spBar.tabTo = g_scripts.tree;
        g_spBar.changed = []() {
            InvalidateRect(g_spBar.edit, nullptr, TRUE);  // the placeholder goes or comes back
            g_scripts.words.clear();
            const std::wstring q = lowerW(editText(g_spBar.edit));
            size_t at = 0;
            while (at < q.size()) {
                const size_t e = q.find(L' ', at);
                const std::wstring wd = q.substr(at, e == std::wstring::npos ? std::wstring::npos : e - at);
                if (!wd.empty()) g_scripts.words.push_back(wd);
                if (e == std::wstring::npos) break;
                at = e + 1;
            }
            scriptsFill();
        };
        g_spBar.action = [](int id) {
            if (id == BAR_ENTER) {  // runs the one selected (the first match)
                HTREEITEM it = TreeView_GetSelection(g_scripts.tree);
                if (!it) it = TreeView_GetRoot(g_scripts.tree);
                TVITEMW tv = {};
                tv.mask = TVIF_PARAM;
                tv.hItem = it;
                if (it && TreeView_GetItem(g_scripts.tree, &tv) && tv.lParam >= 0 && (size_t)tv.lParam < g_scripts.paths.size())
                    runScript(g_scripts.paths[(size_t)tv.lParam]);
            } else if (id == BAR_ESC) {
                if (GetWindowTextLengthW(g_spBar.edit) > 0) SetWindowTextW(g_spBar.edit, L"");
                else scToEditor();
            }
        };
        themeBars();
        scriptsTheme();
    }
    g_scripts.on = !g_scripts.on;
    if (g_scripts.on) {
        g_scripts.from = nullptr;
        scriptsRefresh(true);
        dockFront(DP_SCRIPTS);
        SetFocus(g_spBar.edit ? g_spBar.edit : g_scripts.tree);
    } else {
        layoutFrame();
        SetFocus(g.view);
    }
}

// Ctrl+`: shows the terminal of the file in front (starting PowerShell in
// its folder the first time), goes to it, or hides it when it already has focus.
void toggleTerminal() {
    if (!g.term) {
        g.term = termCreate(g.frame, g.inst);
        termSetStyle(g.font, g.uiFont, g.cw, g.ch, 0, g.pal);
    }
    if (g.termOn && GetFocus() != g.term) {
        termFollowFile();
        SetFocus(g.term);
        return;
    }
    g.termOn = !g.termOn;
    layoutFrame();
    if (g.termOn) {
        termFollowFile();
        SetFocus(g.term);
    } else {
        SetFocus(g.view);
    }
    refresh(false);
}

// F5 (and View > Terminal): shows the terminal of the file in front and goes
// to it, or hides it when it is showing, wherever the keys are.
void showHideTerminal() {
    if (g.termOn && g.term && dockShowing(DP_TERMINAL)) {
        hideTerminalPanel();
        return;
    }
    if (!g.term) {
        g.term = termCreate(g.frame, g.inst);
        termSetStyle(g.font, g.uiFont, g.cw, g.ch, 0, g.pal);
    }
    g.termOn = true;
    dockFront(DP_TERMINAL);  // open, and in front of the panels it shares a group with
    termFollowFile();
    SetFocus(g.term);
    refresh(false);
}

// ---- Alt+O: between a source file and its header (C, C++, Objective-C, CUDA)

const wchar_t* const kSourceExts[] = {L".c", L".cpp", L".cc", L".cxx", L".c++", L".m", L".mm", L".cu"};
const wchar_t* const kHeaderExts[] = {L".h", L".hpp", L".hh", L".hxx", L".h++", L".inl", L".ipp", L".tpp", L".cuh"};

bool hasExtIn(const std::wstring& ext, const wchar_t* const* list, size_t n) {
    for (size_t i = 0; i < n; i++)
        if (_wcsicmp(ext.c_str(), list[i]) == 0) return true;
    return false;
}

// Alt+O. Never waits: what is quick (beside it, open already, the project's
// list) is looked at at once; the slow look over the disk runs in the
// background, and the file opens when it is found, if the same file is
// still in front. What was found is kept for next time.
const UINT WM_APP_COUNTERPART = WM_APP + 84;
struct CounterpartFound {
    unsigned gen = 0;
    std::wstring from, found;
};
unsigned g_cpGen = 0;
std::unordered_map<std::wstring, std::wstring> g_cpKept;  // file (lower case) -> its counterpart

void switchHeaderSource() {
    // Only the same folder: a file of the same name with the other kind of
    // extension. Nothing found, nothing happens (no searching, no waiting).
    if (!g.d || g.d->path.empty()) return;
    const std::wstring path = g.d->path;
    const size_t slash = path.find_last_of(L"\\/"), dot = path.find_last_of(L'.');
    if (dot == std::wstring::npos || (slash != std::wstring::npos && dot < slash)) return;
    const std::wstring ext = path.substr(dot), dir = slash == std::wstring::npos ? L"" : path.substr(0, slash),
                       base = path.substr(slash == std::wstring::npos ? 0 : slash + 1, dot - (slash == std::wstring::npos ? 0 : slash + 1));
    const bool isSrc = hasExtIn(ext, kSourceExts, std::size(kSourceExts)), isHdr = hasExtIn(ext, kHeaderExts, std::size(kHeaderExts));
    if (!isSrc && !isHdr) return;
    const wchar_t* const* want = isSrc ? kHeaderExts : kSourceExts;
    const size_t nWant = isSrc ? std::size(kHeaderExts) : std::size(kSourceExts);
    for (size_t i = 0; i < nWant; i++) {
        const std::wstring cand = joinPath(dir, base + want[i]);
        // Open already: straight to its tab, without touching the disk.
        for (size_t k = 0; k < g.tabs.size(); k++)
            if (_wcsicmp(g.tabs[k]->path.c_str(), cand.c_str()) == 0) {
                activateTab((int)k);
                return;
            }
        const DWORD a = GetFileAttributesW(cand.c_str());
        if (a != INVALID_FILE_ATTRIBUTES && !(a & FILE_ATTRIBUTE_DIRECTORY)) {
            openInTab(cand);
            return;
        }
    }
}

void onCounterpartFound(CounterpartFound* raw) {
    std::unique_ptr<CounterpartFound> r(raw);
    if (r->gen != g_cpGen) return;  // asked again since
    g.hint.clear();
    if (!r->found.empty()) g_cpKept[lowerW(r->from)] = r->found;
    if (!g.d || _wcsicmp(g.d->path.c_str(), r->from.c_str()) != 0) {  // another file is in front now: not taken away from it
        updateStatus();
        return;
    }
    if (r->found.empty()) {
        g.hint = L"No matching header or source file found";
        updateStatus();
        g.hint.clear();
        return;
    }
    updateStatus();
    openInTab(r->found);
}

// What can still be done during a wait: editing, finding, the view.
bool allowedWhileBusy(int id) {
    return (id >= IDM_UNDO && id < IDM_SWITCHHEADER) || (id >= IDM_WRAP && id < 1300) || id == IDM_ABOUT;
}

// ====================================================================== dragging files between the panels
//
// A file can be picked up wherever files are listed (the folder view,
// Changelists, Workspace Files, the scripts) and dropped wherever one is
// expected:
//   a changelist          it goes into it: checked out, added, or moved from the
//                         changelist it was in (Git: staged)
//   a file, or its tabs   it opens there
//   the terminal          its path is typed at the prompt
//   a folder of the folder view   it moves there, after a question
//   the rest of the folder view   it is shown there
//   Workspace Files       it is shown there (the list shows all files, with them selected)
// A file's tab can be dragged onto the panels the same way (see dragMove).
// The cursor says no everywhere else. Esc, or the right button, calls it off.
// The drag is a loop of its own (fileDragRun), started by a posted message:
// by then the list the drag began in has finished with the mouse.

enum FdTarget { FDROP_NONE, FDROP_CHANGELIST, FDROP_EDITOR, FDROP_TERMINAL, FDROP_FOLDER, FDROP_SHOWFOLDER, FDROP_WORKSPACE };

struct FileDrag {
    bool waiting = false, on = false;
    HWND from = nullptr;
    std::vector<std::wstring> paths;           // on disk
    std::vector<std::pair<int, int>> clFiles;  // from Changelists: (list, file); where they are on disk is asked only when needed
    bool folder = false;                       // a folder is dragged, not files
    int target = FDROP_NONE;                      // what is under the mouse
    int list = -1;                             // FDROP_CHANGELIST: which
    DockGroup* group = nullptr;                // FDROP_EDITOR: the group of files there (null: where files open anyway)
    HTREEITEM item = nullptr;                  // FDROP_FOLDER: its row in the folder view
    std::wstring dest;                         // FDROP_FOLDER: the folder
    DockPanel* hoverTab = nullptr;             // the tab of a panel the mouse rests on (it comes to the front after a moment)
    ULONGLONG hoverSince = 0;
};
const UINT_PTR kTimerFdHover = 27;  // while dragging: what is under a mouse that rests is looked at again
FileDrag g_fd;
const UINT WM_APP_FILEDRAG = WM_APP + 65, WM_APP_STARTPANELS = WM_APP + 82;

bool fileDragging() { return g_fd.on; }

// A list calls this when files in it start being dragged.
void fileDragStart(HWND from, const std::vector<std::wstring>& paths, const std::vector<std::pair<int, int>>& clFiles, bool folder) {
    if (g_fd.waiting || g_fd.on || busy() || (paths.empty() && clFiles.empty())) return;
    g_fd = FileDrag();
    g_fd.waiting = true;
    g_fd.from = from;
    g_fd.paths = paths;
    g_fd.clFiles = clFiles;
    g_fd.folder = folder;
    if (!clFiles.empty()) {  // the Changelists panel keeps its rows as they are until the drag is over
        g_cl.dragging = true;
        g_cl.dragged = clFiles;
        g_cl.dropList = -1;
    }
    if (!PostMessageW(g.frame, WM_APP_FILEDRAG, 0, 0)) {
        g_fd = FileDrag();
        g_cl.dragging = false;
        g_cl.dragged.clear();
    }
}

// The group a window belongs to (itself, or one of its parents).
DockGroup* fdGroupOf(HWND w) {
    const std::vector<DockGroup*> all = allGroups();
    for (; w; w = GetParent(w))
        for (DockGroup* gr : all)
            if (gr->wnd == w) return gr;
    return nullptr;
}

bool fdGroupHasFiles(const DockGroup* gr) {
    for (const DockPanel* p : gr->panels)
        if (p->doc) return true;
    return false;
}

// The folder a drop at this point of the folder view would go into: the one
// under the mouse, or the one that holds the file under it.
HTREEITEM fdFolderAt(POINT screen, std::wstring& path) {
    if (!g_fv.tree || g_fv.proj || g_fv.searching) return nullptr;  // (a project's list and search results are not folders on disk)
    TVHITTESTINFO ht = {};
    ht.pt = screen;
    ScreenToClient(g_fv.tree, &ht.pt);
    HTREEITEM item = TreeView_HitTest(g_fv.tree, &ht);
    if (!item || !(ht.flags & (TVHT_ONITEM | TVHT_ONITEMRIGHT | TVHT_ONITEMINDENT | TVHT_ONITEMBUTTON))) return nullptr;
    size_t n = fvNodeOf(item);
    if (n < g_fv.nodes.size() && g_fv.nodes[n].kind == 0) {
        item = TreeView_GetParent(g_fv.tree, item);
        if (!item) return nullptr;
        n = fvNodeOf(item);
    }
    if (n >= g_fv.nodes.size() || g_fv.nodes[n].kind != 1 || g_fv.nodes[n].path.empty()) return nullptr;
    path = g_fv.nodes[n].path;
    return item;
}

// Whether any of the dragged files is not in `folder` already.
bool fdCanMoveTo(const std::wstring& folder) {
    const FileDrag& d = g_fd;
    if (!d.clFiles.empty()) return true;  // where they are is not known yet
    for (const std::wstring& p : d.paths)
        if (_wcsicmp(dirOf(p).c_str(), folder.c_str()) != 0) return true;
    return false;
}

// Is there a panel at this point of the screen that takes files (other than
// the editor)? For a file's tab being dragged: it becomes a drag of the file.
bool fdPanelAt(POINT scr) {
    for (HWND w : {g_clWnd, g_wsWnd, g_hiWnd, g.term, g_fv.tree}) {
        if (!w || !IsWindowVisible(w)) continue;
        RECT r;
        GetWindowRect(w, &r);
        if (PtInRect(&r, scr)) return true;
    }
    return false;
}

// The mouse moved: what is under it, and the signs of where the files would land.
void fdOver(POINT scr) {
    FileDrag& d = g_fd;
    int target = FDROP_NONE, list = -1;
    DockGroup* group = nullptr;
    HTREEITEM item = nullptr;
    std::wstring dest;
    HWND w = dxui::windowAt(scr);
    if (w && GetWindowThreadProcessId(w, nullptr) != GetCurrentThreadId()) w = nullptr;  // not ours
    // On a panel's tab: after a moment the panel comes to the front (to drop on what it shows); dropped
    // on the tab itself, the files go where they would on the panel (Changelists: the default changelist).
    DockPanel* tab = nullptr;
    if (DockGroup* tg = w ? fdGroupOf(w) : nullptr; tg && w == tg->wnd) {
        POINT cp = scr;
        ScreenToClient(tg->wnd, &cp);
        if (cp.y >= 0 && cp.y < groupTabH(tg)) tab = groupTabAt(tg, cp, nullptr);
        if (tab && tab == d.hoverTab && activePanel(tg) != tab && GetTickCount64() - d.hoverSince >= 600) {
            dockShowPanel(tab);
            d.hoverSince = GetTickCount64();
        }
    }
    if (tab != d.hoverTab) {
        d.hoverTab = tab;
        d.hoverSince = GetTickCount64();
    }
    if (tab && tab == &D.panels[DP_CHANGES] && g_clWnd && !g_cl.lists.empty() && d.clFiles.empty()) {
        for (size_t i = 0; i < g_cl.lists.size(); i++)
            if (g_cl.lists[i].id == (g_cl.git ? L"changes" : L"default")) list = (int)i;
        if (list >= 0 && clCanDrop(list)) target = FDROP_CHANGELIST;
        else list = -1;
    } else if (tab && tab->doc && !d.folder) {  // a file's tab: they open in its group
        group = tab->group;
        target = FDROP_EDITOR;
    } else if (tab) {
        // (another panel's tab: nothing lands there; it comes to the front to be dropped on)
    } else if (w) {
        if (g_clWnd && (w == g_clWnd || IsChild(g_clWnd, w)) && !g_cl.lists.empty()) {
            list = clListAt(g_clWnd, scr);
            if (list < 0 && d.clFiles.empty()) {
                // Below the rows (or on the strip): the default changelist / Git's changes.
                for (size_t i = 0; i < g_cl.lists.size(); i++)
                    if (g_cl.lists[i].id == (g_cl.git ? L"changes" : L"default")) list = (int)i;
            }
            if (list >= 0 && clCanDrop(list)) target = FDROP_CHANGELIST;
            else list = -1;
        } else if (g.term && (w == g.term || IsChild(g.term, w))) {
            if (termRunning()) target = FDROP_TERMINAL;
        } else if (g_fv.tree && w == g_fv.tree) {
            if (!d.folder) item = fdFolderAt(scr, dest);
            if (item && fdCanMoveTo(dest)) {
                target = FDROP_FOLDER;
            } else {
                item = nullptr;
                if (d.from != g_fv.tree) target = FDROP_SHOWFOLDER;  // (not on a folder: shown in the tree)
            }
        } else if (g_wsWnd && (w == g_wsWnd || IsChild(g_wsWnd, w)) && !d.folder) {
            if (d.from != g_wsWnd) target = FDROP_WORKSPACE;  // shown in the list
        } else if (!d.folder) {
            // Anywhere else of ours: the files open, in the group under the mouse if it holds files.
            group = fdGroupOf(w);
            if (group && !fdGroupHasFiles(group)) group = nullptr;
            target = FDROP_EDITOR;
        } else if (w != g_fv.tree) {
            target = FDROP_SHOWFOLDER;  // a folder anywhere else: shown in the folder view
        }
    }
    if (g_clWnd) clDropMark(g_clWnd, list);
    if (g_fv.tree && item != d.item) TreeView_SelectDropTarget(g_fv.tree, item);
    d.target = target;
    d.list = list;
    d.group = group;
    d.item = item;
    d.dest = dest;
    SetCursor(LoadCursorW(nullptr, target == FDROP_NONE ? IDC_NO : IDC_ARROW));
}

// Where the dragged files are on disk.
std::vector<std::wstring> fdPaths(const FileDrag& d) {
    if (d.clFiles.empty() || !g_clWnd) return d.paths;
    std::vector<std::pair<int, int>> ok;  // (the lists as they are now)
    for (const auto& f : d.clFiles)
        if (f.first >= 0 && f.first < (int)g_cl.lists.size() && f.second >= 0 &&
            f.second < (int)g_cl.lists[(size_t)f.first].files.size())
            ok.push_back(f);
    const ClBusy busy;
    return clLocalPaths(ok);
}

// A file moved or renamed: its tab (if it is open) follows it.
void fileMoved(const std::wstring& from, const std::wstring& to) {
    for (auto& t : g.tabs) {
        if (_wcsicmp(t->path.c_str(), from.c_str()) != 0) continue;
        t->path = to;
        if (t.get() == g.d) {
            startVcsQuery(false);
            updateStatus();
        }
    }
    dockInvalidate();
}

void moveFiles(const std::vector<std::pair<std::wstring, std::wstring>>& moves);

// Files into a folder of the folder view (see moveFiles).
void fdMoveFiles(const std::wstring& folder, const std::vector<std::wstring>& from) {
    std::vector<std::pair<std::wstring, std::wstring>> moves;
    std::wstring taken;
    for (const std::wstring& p : from) {
        const DWORD a = GetFileAttributesW(p.c_str());
        if (a == INVALID_FILE_ATTRIBUTES || (a & FILE_ATTRIBUTE_DIRECTORY)) continue;
        if (_wcsicmp(dirOf(p).c_str(), folder.c_str()) == 0) continue;  // there already
        const std::wstring to = folder + L"\\" + fileNameOf(p);
        if (GetFileAttributesW(to.c_str()) != INVALID_FILE_ATTRIBUTES) {
            taken += L"\n" + fileNameOf(p);
            continue;
        }
        moves.push_back({p, to});
    }
    if (!taken.empty())
        msgBox(g.frame, (L"There is a file of the same name in\n" + folder + L"\n\nNot moved:" + taken).c_str(), kAppName,
               MB_OK | MB_ICONINFORMATION);
    if (moves.empty()) return;
    const std::wstring what = moves.size() == 1 ? fileNameOf(moves[0].first) : std::to_wstring(moves.size()) + L" files";
    if (msgBox(g.frame, (L"Move " + what + L" to\n" + folder + L"?").c_str(), kAppName, MB_OKCANCEL | MB_ICONQUESTION) != IDOK) return;
    moveFiles(moves);
}

// Moves (or renames) files: Perforce's are moved by Perforce (checked out
// first, into a changelist that is asked for), so the depot follows; the
// others on disk. Tabs of the files follow them.
void moveFiles(const std::vector<std::pair<std::wstring, std::wstring>>& moves) {
    if (moves.empty()) return;
    const std::wstring what = moves.size() == 1 ? fileNameOf(moves[0].first) : std::to_wstring(moves.size()) + L" files";
    // Which of them are Perforce's, and whether those are checked out.
    std::vector<int> state(moves.size(), 0);  // 0: just a file; 1: Perforce's, not open; 2: Perforce's, open
    // (Where that is not known yet, Perforce is asked: it knows its own.)
    const int kind = marksKindOf(moves[0].first);
    const bool p4 = kind == 2 || (kind < 0 && vcsConnection().only != VcsKind::Git && !findP4().empty());
    const std::wstring cwd = dirOf(moves[0].first);
    if (p4) {
        for (size_t i = 0; i < moves.size(); i += 40) {
            std::wstring cmd = p4Cmd(cwd) + L" -ztag fstat";
            for (size_t k = i; k < moves.size() && k < i + 40; k++) cmd += L" " + quoted(moves[k].first);
            const RunResult r = runAwait(cmd, cwd, 30000, false, 4u << 20);
            if (!r.started || r.timedOut) {
                msgBox(g.frame, L"Perforce did not answer: nothing was moved.", kAppName, MB_OK | MB_ICONERROR);
                return;
            }
            for (const ZRec& rec : ztagRecords(r.out)) {
                const std::wstring local = markKey(widenUtf8(zget(rec, "clientFile")));
                const int st = !zget(rec, "action").empty() ? 2 : !zget(rec, "haveRev").empty() ? 1 : 0;
                for (size_t k = i; k < moves.size() && k < i + 40; k++)
                    if (markKey(moves[k].first) == local) state[k] = st;
            }
        }
    }
    std::wstring change;
    for (size_t i = 0; i < moves.size(); i++)
        if (state[i] == 1 && change.empty()) {
            change = pickChangelist(g.frame, cwd, L"Check out " + what + L" (to move) into:");
            if (change.empty()) return;
        }
    std::wstring failed;
    std::wstring shown;
    for (size_t i = 0; i < moves.size(); i++) {
        const std::wstring& a = moves[i].first;
        const std::wstring& b = moves[i].second;
        bool ok = false;
        if (state[i] == 0) {
            ok = MoveFileExW(a.c_str(), b.c_str(), MOVEFILE_COPY_ALLOWED) != 0;
            if (!ok) failed += L"\n" + fileNameOf(a);
        } else {
            ok = (state[i] == 2 || clRun(g.frame, p4Cmd(cwd) + L" edit" + p4Into(change) + L" " + quoted(a), cwd)) &&
                 clRun(g.frame, p4Cmd(cwd) + L" move " + quoted(a) + L" " + quoted(b), cwd);
            if (!ok) break;  // (Perforce said why)
        }
        if (ok && shown.empty()) shown = b;
        if (ok) fileMoved(a, b);
    }
    if (!failed.empty()) msgBox(g.frame, (L"Could not move:" + failed).c_str(), kAppName, MB_OK | MB_ICONWARNING);
    // The folder view shows where they are now; the tabs and the panels take a fresh look.
    if (g_fv.tree && !g_fv.proj && !g_fv.root.empty()) {
        fvSetRoot(g_fv.root);
        if (!shown.empty()) fvReveal(shown);
    }
    scTabsChanged();
    clRefreshSoon();
}

// ---- the file menu (see FileMenu)

// What source control a file is under: 0 none, 1 Git, 2 Perforce (as far as
// can be told without asking: the marks, a .git folder, p4 being there).
int fileKindOf(const std::wstring& path) {
    if (path.empty()) return 0;
    const int k = marksKindOf(path);
    if (k >= 0) return k;
    const DWORD at = GetFileAttributesW(path.c_str());
    const std::wstring dir = at != INVALID_FILE_ATTRIBUTES && (at & FILE_ATTRIBUTE_DIRECTORY) ? path : dirOf(path);
    if (vcsConnection().only != VcsKind::Perforce && !gitRootOf(dir).empty()) return 1;
    if (vcsConnection().only != VcsKind::Git && !findP4().empty()) return 2;
    return 0;
}

void fileMenuAdd(HMENU m, FileMenu& f) {
    if (f.kind < 0) f.kind = fileKindOf(f.first);
    const bool one = f.count == 1, any = f.count > 0;
    auto item = [&](UINT id, const wchar_t* text, bool on) { AppendMenuW(m, MF_STRING | (on ? 0 : MF_GRAYED), id, text); };
    auto sep = [&]() {
        const int n = GetMenuItemCount(m);
        if (n > 0 && !(GetMenuState(m, (UINT)(n - 1), MF_BYPOSITION) & MF_SEPARATOR)) AppendMenuW(m, MF_SEPARATOR, 0, nullptr);
    };
    sep();
    if (f.open) item(FM_OPEN, f.folder ? L"&Open" : L"&Open\tEnter", any && f.onDisk);
    if (!f.folder && f.vcs && f.kind > 0) {
        sep();
        item(FM_DIFF, f.kind == 2 ? L"&Diff with the Depot" : L"&Diff with the Last Commit", one);
        item(FM_HISTORY, L"File &History", one);
        if (f.kind == 2) item(FM_P4OPEN, L"Check Out / &Add to Changelist...", any);
        else item(FM_GITADD, L"&Stage (Add to Changes)", any);
        item(FM_REVERT, L"Re&vert...", any);
    }
    if (!f.folder) {
        sep();
        item(FM_RENAME, L"Re&name...", one && f.onDisk);
        item(FM_DELETE, L"De&lete...", any && f.onDisk);
    }
    sep();
    item(FM_COPYPATH, L"Copy Full &Path", any);
    item(FM_COPYNAME, f.folder ? L"Copy Folder Na&me" : L"Copy File Na&me", any);
    sep();
    item(FM_FOLDERVIEW, L"Show in &Folder View", one && f.onDisk);
    item(FM_EXPLORER, L"Show in File &Explorer", one && f.onDisk);
    item(FM_TERMINAL, L"Open Term&inal Here", one && f.onDisk);
    item(FM_SHELL, L"&Windows Context Menu...", one && f.onDisk);
}

// Perforce's state of files: "" not its, "have" in the depot and not open, else what it is open for (edit, add ...).
// False: Perforce did not answer.
bool p4States(const std::vector<std::wstring>& paths, const std::wstring& cwd, std::vector<std::string>& state) {
    state.assign(paths.size(), std::string());
    for (size_t i = 0; i < paths.size(); i += 40) {
        std::wstring cmd = p4Cmd(cwd) + L" -ztag fstat";
        for (size_t k = i; k < paths.size() && k < i + 40; k++) cmd += L" " + quoted(paths[k]);
        const RunResult r = runAwait(cmd, cwd, 30000, false, 4u << 20);
        if (!r.started || r.timedOut) return false;
        for (const ZRec& rec : ztagRecords(r.out)) {
            const std::wstring local = markKey(widenUtf8(zget(rec, "clientFile")));
            const std::string action = zget(rec, "action");
            const std::string st = !action.empty() ? action : !zget(rec, "haveRev").empty() ? std::string("have") : std::string();
            for (size_t k = i; k < paths.size() && k < i + 40; k++)
                if (markKey(paths[k]) == local) state[k] = st;
        }
    }
    return true;
}

// Into the Recycle Bin.
bool recycle(const std::vector<std::wstring>& paths) {
    if (paths.empty()) return true;
    std::wstring list;
    for (const std::wstring& p : paths) list += p + L'\0';
    list += L'\0';
    SHFILEOPSTRUCTW op = {};
    op.hwnd = g.frame;
    op.wFunc = FO_DELETE;
    op.pFrom = list.c_str();
    op.fFlags = FOF_ALLOWUNDO | FOF_NOCONFIRMATION | FOF_SILENT;
    return SHFileOperationW(&op) == 0 && !op.fAnyOperationsAborted;
}

void fileDelete(HWND owner, const std::vector<std::wstring>& paths, int kind) {
    if (paths.empty()) return;
    const std::wstring what = paths.size() == 1 ? fileNameOf(paths[0]) : std::to_wstring(paths.size()) + L" files";
    const std::wstring ask = L"Delete " + what + L"?\n\n" +
                             (kind == 2 ? L"Files in the depot are marked for delete in a changelist; the others go to the Recycle Bin."
                                        : L"They go to the Recycle Bin.");
    if (msgBox(owner, ask.c_str(), kAppName, MB_OKCANCEL | MB_ICONQUESTION) != IDOK) return;
    std::vector<std::wstring> bin;
    if (kind == 2) {
        const std::wstring cwd = dirOf(paths[0]);
        std::vector<std::string> st;
        if (!p4States(paths, cwd, st)) {
            msgBox(owner, L"Perforce did not answer: nothing was deleted.", kAppName, MB_OK | MB_ICONERROR);
            return;
        }
        std::vector<std::wstring> depot, revertFirst;
        for (size_t i = 0; i < paths.size(); i++) {
            if (st[i].empty()) bin.push_back(paths[i]);              // not Perforce's
            else if (st[i] == "add") revertFirst.push_back(paths[i]), bin.push_back(paths[i]);  // never submitted: let go of, then binned
            else if (st[i] == "have") depot.push_back(paths[i]);
            else revertFirst.push_back(paths[i]), depot.push_back(paths[i]);  // open for edit ...: its changes go, then it is deleted
        }
        if (!revertFirst.empty() && !clRunOn(owner, p4Cmd(cwd) + L" revert", revertFirst, cwd)) return;
        if (!depot.empty()) {
            const std::wstring change = pickChangelist(owner, cwd, L"Mark " + std::to_wstring(depot.size()) + (depot.size() == 1 ? L" file" : L" files") + L" for delete in:");
            if (change.empty()) return;
            if (!clRunOn(owner, p4Cmd(cwd) + L" delete" + p4Into(change), depot, cwd)) return;
        }
    } else {
        bin = paths;
    }
    if (!recycle(bin)) msgBox(owner, L"Some of the files could not be deleted.", kAppName, MB_OK | MB_ICONWARNING);
    if (g_fv.tree && !g_fv.proj && !g_fv.root.empty()) fvSetRoot(g_fv.root);
    scTabsChanged();
    clRefreshSoon();
    marksRefreshSoon();
}

bool fileMenuRun(UINT cmd, const FileMenu& f, const std::function<std::vector<std::wstring>()>& getPaths, HWND owner, POINT screen) {
    if (cmd < FM_FIRST || cmd >= FM_LAST) return false;
    const std::vector<std::wstring> paths = getPaths();
    if (paths.empty()) return true;
    const std::wstring& p0 = paths[0];
    const std::wstring cwd = f.folder ? p0 : dirOf(p0);
    const int kind = f.kind >= 0 ? f.kind : fileKindOf(p0);
    switch (cmd) {
    case FM_OPEN:
        if (f.folder) {
            if (!g_fv.on) toggleFolderView();
            fvSetRoot(p0);
            dockFront(DP_FOLDER);
            break;
        }
        if (paths.size() > 30 && msgBox(owner, (L"Open " + std::to_wstring(paths.size()) + L" files as tabs?").c_str(), kAppName,
                                        MB_OKCANCEL | MB_ICONQUESTION) != IDOK)
            break;
        for (const std::wstring& p : paths) openInTab(p);
        break;
    case FM_DIFF:
    case FM_HISTORY:
        if (!openInTab(p0)) break;
        if (g.d->vcsPending) {  // when source control has answered for it (see WM_APP_VCS)
            g_scWhenKnown |= cmd == FM_DIFF ? 4u : 8u;
            spinKick();
        } else if (cmd == FM_HISTORY) {
            cmdHistory();
        } else if (!g.diffOn) {
            onCommand(IDM_DIFF);
        }
        break;
    case FM_P4OPEN: {
        const std::wstring change = pickChangelist(owner, cwd, L"Check out or add " + (paths.size() == 1 ? fileNameOf(p0) : std::to_wstring(paths.size()) + L" files") + L" into:");
        if (change.empty()) break;
        p4OpenInto(owner, paths, change, cwd);
        scTabsChanged();
        clRefreshSoon();
        marksRefreshSoon();
        break;
    }
    case FM_GITADD:
        clRunOn(owner, gitCmd() + L" add --", paths, cwd);
        scTabsChanged();
        clRefreshSoon();
        marksRefreshSoon();
        break;
    case FM_REVERT: {
        const std::wstring what = paths.size() == 1 ? fileNameOf(p0) : std::to_wstring(paths.size()) + L" files";
        if (msgBox(owner, (L"Revert " + what + L"?\n\nTheir changes are lost.").c_str(), kAppName, MB_OKCANCEL | MB_ICONWARNING) != IDOK) break;
        if (kind == 2) clRunOn(owner, p4Cmd(cwd) + L" revert", paths, cwd);
        else clRunOn(owner, gitCmd() + L" checkout HEAD --", paths, cwd);
        scTabsChanged();
        clRefreshSoon();
        marksRefreshSoon();
        break;
    }
    case FM_RENAME: {
        std::wstring name = fileNameOf(p0);
        if (!inputBox(owner, L"Rename", L"New name:", name) || name.empty() || name == fileNameOf(p0)) break;
        if (name.find_first_of(L"\\/:*?\"<>|") != std::wstring::npos) {
            msgBox(owner, L"A file name cannot have any of these in it:  \\ / : * ? \" < > |", kAppName, MB_OK | MB_ICONINFORMATION);
            break;
        }
        const std::wstring to = joinPath(dirOf(p0), name);
        if (GetFileAttributesW(to.c_str()) != INVALID_FILE_ATTRIBUTES && _wcsicmp(to.c_str(), p0.c_str()) != 0) {
            msgBox(owner, (L"There is already a file called " + name + L" there.").c_str(), kAppName, MB_OK | MB_ICONINFORMATION);
            break;
        }
        moveFiles({{p0, to}});
        break;
    }
    case FM_DELETE: fileDelete(owner, paths, kind); break;
    case FM_COPYPATH: scCopyPaths(paths); break;
    case FM_COPYNAME: {
        std::vector<std::wstring> names;
        for (const std::wstring& p : paths) names.push_back(leafName(p));
        scCopyPaths(names);
        break;
    }
    case FM_FOLDERVIEW:
        if (!g_fv.on) toggleFolderView();
        fvReveal(p0);
        dockFront(DP_FOLDER);
        break;
    case FM_EXPLORER: scShowInExplorer(owner, p0); break;
    case FM_TERMINAL: {
        if (!g.termOn) showHideTerminal();
        std::wstring q;
        for (wchar_t c : cwd) q += c == L'\'' ? std::wstring(L"''") : std::wstring(1, c);
        termRun(L"Set-Location -LiteralPath '" + q + L"'");
        SetFocus(g.term);
        break;
    }
    case FM_SHELL: fvShellMenu(p0, screen); break;
    }
    return true;
}

// The button was let go over something that takes files.
void fileDrop(const FileDrag& d) {
    switch (d.target) {
    case FDROP_CHANGELIST: {
        if (!g_clWnd || d.list < 0 || d.list >= (int)g_cl.lists.size()) return;
        const std::wstring id = g_cl.lists[(size_t)d.list].id;
        if (!d.clFiles.empty()) clMoveTo(g_clWnd, d.clFiles, id);
        else clTakeFiles(g_clWnd, d.paths, id);
        return;
    }
    case FDROP_EDITOR: {
        const std::vector<std::wstring> paths = fdPaths(d);
        if (paths.size() > 30 &&
            msgBox(g.frame, (L"Open " + std::to_wstring(paths.size()) + L" files as tabs?").c_str(), kAppName,
                   MB_OKCANCEL | MB_ICONQUESTION) != IDOK)
            return;
        DocState* first = nullptr;
        for (const std::wstring& p : paths) {
            const DWORD a = GetFileAttributesW(p.c_str());
            if (a == INVALID_FILE_ATTRIBUTES || (a & FILE_ATTRIBUTE_DIRECTORY)) continue;
            DockGroup* into = nullptr;  // (looked up each time: opening a file can change the groups)
            for (DockGroup* gr : allGroups())
                if (gr == d.group) into = gr;
            bool wasOpen = false;
            for (auto& t : g.tabs)
                if (_wcsicmp(t->path.c_str(), p.c_str()) == 0) wasOpen = true;
            D.openIn = wasOpen ? nullptr : into;  // a new tab is made in the group it was dropped on
            const bool ok = openInTab(p);
            D.openIn = nullptr;
            if (!ok) continue;
            // (An empty Untitled tab that was used for it may be in another group.)
            if (!wasOpen && into && g.d && g.d->panel && g.d->panel->group && g.d->panel->group != into) {
                detachPanel(g.d->panel);
                attachPanel(g.d->panel, into);
                docCurrent(nullptr);
                layoutFrame();
            }
            if (!first) first = g.d;
        }
        if (first && tabIndex(first) >= 0) {
            activateTab(tabIndex(first));
            docFocus();
        }
        return;
    }
    case FDROP_TERMINAL: {
        std::wstring text;
        for (const std::wstring& p : fdPaths(d)) {
            if (!text.empty()) text += L' ';
            text += p.find(L' ') == std::wstring::npos ? p : quoted(p);
        }
        if (text.empty() || !g.term) return;
        termType(text);
        SetFocus(g.term);
        return;
    }
    case FDROP_FOLDER:
        if (!d.dest.empty()) fdMoveFiles(d.dest, fdPaths(d));
        return;
    case FDROP_SHOWFOLDER: {
        const std::vector<std::wstring> paths = fdPaths(d);
        if (paths.empty()) return;
        if (!g_fv.on) toggleFolderView();
        fvReveal(paths[0]);
        dockFront(DP_FOLDER);
        return;
    }
    case FDROP_WORKSPACE: wsReveal(fdPaths(d)); return;
    default: return;
    }
}

// (WM_APP_FILEDRAG.) The drag itself: follows the mouse until the button is let go.
void fileDragRun() {
    FileDrag& d = g_fd;
    if (!d.waiting) return;
    d.waiting = false;
    bool drop = false;
    if (GetKeyState(VK_LBUTTON) < 0 && !busy()) {
        d.on = true;
        g_cl.dragging = true;
        g_cl.dragged = d.clFiles;
        g_cl.dropList = -1;
        SetCapture(g.frame);
        SetTimer(g.frame, kTimerFdHover, 100, nullptr);
        POINT at;
        GetCursorPos(&at);
        fdOver(at);
        MSG m;
        while (GetCapture() == g.frame) {
            const BOOL got = GetMessageW(&m, nullptr, 0, 0);
            if (got <= 0) {
                if (got == 0) PostQuitMessage((int)m.wParam);  // the app is closing: the loop outside sees it too
                break;
            }
            if (m.message == WM_LBUTTONUP) {
                drop = true;
                break;
            }
            if (m.message == WM_MOUSEMOVE || (m.message == WM_TIMER && m.hwnd == g.frame && m.wParam == kTimerFdHover)) {
                GetCursorPos(&at);
                fdOver(at);
                dxui::touch();  // a frame: what is dragged is drawn beside the mouse
                continue;
            }
            if (m.message == WM_RBUTTONDOWN) break;
            if ((m.message == WM_KEYDOWN || m.message == WM_SYSKEYDOWN) && m.wParam == VK_ESCAPE) break;
            if ((m.message >= WM_MOUSEFIRST && m.message <= WM_MOUSELAST) || (m.message >= WM_KEYFIRST && m.message <= WM_KEYLAST))
                continue;  // nothing else is clicked or typed meanwhile
            DispatchMessageW(&m);
        }
        if (GetCapture() == g.frame) ReleaseCapture();
        KillTimer(g.frame, kTimerFdHover);
    }
    // The signs of where it would land are put away, then it lands.
    const FileDrag done = d;
    if (g_clWnd) clDropMark(g_clWnd, -1);
    // (A tree lights up the row a drag began on, and leaves putting that out to whoever runs the drag.)
    if (g_fv.tree) TreeView_SelectDropTarget(g_fv.tree, nullptr);
    if (g_scriptsTree()) TreeView_SelectDropTarget(g_scriptsTree(), nullptr);
    g_cl.dragging = false;
    g_cl.dragged.clear();
    g_fd = FileDrag();
    SetCursor(LoadCursorW(nullptr, IDC_ARROW));
    if (drop && done.target != FDROP_NONE) fileDrop(done);
}

// Files dropped from another program (Explorer ...): they land where the
// mouse is, as a drag inside would (a changelist, the terminal, a folder of
// the folder view, a folder shown there); anywhere else they open.
void fileDropFromOutside(const std::vector<std::wstring>& files) {
    if (files.empty()) return;
    if (busy() || g_fd.on || g_fd.waiting) {
        for (const std::wstring& f : files) openInTab(f);
        return;
    }
    bool allDirs = true;
    for (const std::wstring& f : files) {
        const DWORD a = GetFileAttributesW(f.c_str());
        if (a == INVALID_FILE_ATTRIBUTES || !(a & FILE_ATTRIBUTE_DIRECTORY)) allDirs = false;
    }
    g_fd = FileDrag();
    g_fd.paths = files;
    g_fd.folder = allDirs && files.size() == 1;
    g_fd.on = true;  // (so that the changelists take files from outside)
    POINT at;
    GetCursorPos(&at);
    fdOver(at);
    const FileDrag done = g_fd;
    if (g_clWnd) clDropMark(g_clWnd, -1);
    if (g_fv.tree) TreeView_SelectDropTarget(g_fv.tree, nullptr);
    g_fd = FileDrag();
    SetCursor(LoadCursorW(nullptr, IDC_ARROW));
    if (done.target != FDROP_NONE) fileDrop(done);
    else
        for (const std::wstring& f : files) openInTab(f);
}

// ====================================================================== the palette (Ctrl+Shift+F)
//
// One box in the middle at the top of the window: type, and it finds the
// project's files (the Git repository or Perforce workspace of the file in
// front; without one, the open files) and every command in the menus, best
// matches first. Up / Down choose, Enter opens or runs, Esc closes. Starting
// with ">" lists only commands.

const wchar_t* const kPaletteClass = L"JustNotepadPalette";

struct PaletteItem {
    bool command = false;
    std::wstring title, detail, keys;  // name; folder or menu path; shortcut
    std::wstring path;                 // a file
    UINT id = 0;                       // a command
    int score = 0;
    int icon = -1;                     // system image list index, files
    bool content = false;              // a line inside a file: off / len are the match, in the file's bytes
    bool script = false;               // a PowerShell script: run in the terminal
    u64 off = 0;
    u32 len = 0;
};

// Searching inside the files runs on worker threads; matches come back in batches.
const UINT WM_APP_PALGREP = WM_APP + 70;
const UINT_PTR kPalGrepTimer = 1;
std::atomic<unsigned> g_grepGen{0};
struct GrepBatch {
    unsigned gen = 0;
    std::vector<PaletteItem> hits;
    bool done = false;
    size_t files = 0;  // files searched (with `done`)
};

struct CmdPalette {
    HWND wnd = nullptr, edit = nullptr;
    std::vector<PaletteItem> items, commands;
    int sel = 0, top = 0, hot = -1;
    std::wstring note;  // shown instead of results ("Indexing the project…")
    bool icons = false;  // (files show their icons)
    std::vector<PaletteItem> named;  // files and commands by name, best first
    std::vector<PaletteItem> found;  // matches inside files, as they arrive
    bool grepping = false;
    std::wstring grepNote;           // "Searching in files…", "24 matches in files"
} g_pal;  // (not to be mixed up with g.pal, the colours)

int palRowH() { return std::max(MulDiv(30, g.dpi, 96), g.uiTextH + MulDiv(12, g.dpi, 96)); }
int palBoxH() { return std::max(MulDiv(38, g.dpi, 96), g.uiTextH + MulDiv(18, g.dpi, 96)); }
const int kPalRows = 12;

// Every command in the menus, as "File › Tabs › Close Tab" with its keys.
void palCollect(HMENU m, const std::wstring& path, std::vector<PaletteItem>& out) {
    const int n = GetMenuItemCount(m);
    for (int i = 0; i < n; i++) {
        MENUITEMINFOW mii = {sizeof(mii)};
        mii.fMask = MIIM_ID | MIIM_SUBMENU | MIIM_FTYPE | MIIM_STATE;
        if (!GetMenuItemInfoW(m, (UINT)i, TRUE, &mii) || (mii.fType & MFT_SEPARATOR)) continue;
        std::wstring text = themeMenuItemText(m, i), keys;
        if (size_t tab = text.find(L'\t'); tab != std::wstring::npos) {
            keys = text.substr(tab + 1);
            text.resize(tab);
        }
        std::wstring clean;
        for (size_t k = 0; k < text.size(); k++) {
            if (text[k] == L'&') {
                if (k + 1 < text.size() && text[k + 1] == L'&') clean += L'&', k++;
                continue;
            }
            clean += text[k];
        }
        while (!clean.empty() && (clean.back() == L'.' || clean.back() == L'\x2026')) clean.pop_back();  // "Open..."
        if (clean.empty()) continue;
        if (mii.hSubMenu) {
            palCollect(mii.hSubMenu, path.empty() ? clean : path + L" \x203A " + clean, out);
            continue;
        }
        // Lists that change (recent files, revisions, tabs) are not commands.
        if ((mii.wID >= IDM_RECENT0 && mii.wID <= IDM_RECENTCLEAR) || (mii.wID >= IDM_REV0 && mii.wID < IDM_REV0 + 1000) ||
            (mii.wID >= IDM_TAB1 && mii.wID < IDM_TAB1 + 9) || mii.wID == IDM_PALETTE ||
            (mii.wID >= IDM_LAYOUT0 && mii.wID < IDM_LAYOUT_DEL0 + 20))
            continue;
        if (mii.fState & MFS_DISABLED) continue;  // not now
        PaletteItem it;
        it.command = true;
        it.title = clean;
        it.detail = path;
        it.keys = keys;
        it.id = mii.wID;
        out.push_back(it);
    }
}

std::string lowerUtf8(const std::wstring& w) {
    std::wstring l = w;
    if (!l.empty()) CharLowerBuffW(&l[0], (DWORD)l.size());
    return toUtf8(l);
}

// The words of the query, lower case: every one must match.
std::vector<std::string> palWords(const std::wstring& q) {
    std::vector<std::string> v;
    std::wstring cur;
    for (wchar_t c : q + L" ") {
        if (c == L' ') {
            if (!cur.empty()) v.push_back(lowerUtf8(cur));
            cur.clear();
        } else {
            cur += c;
        }
    }
    return v;
}

int palScore(const std::wstring& text, const std::vector<std::string>& words) {
    const std::string t = lowerUtf8(text);
    int total = 0;
    for (const std::string& w : words) {
        const int s = pathMatchScore(t, w);
        if (s < 0) return -1;
        total += s;
    }
    return total;
}

PaletteItem palFile(const std::wstring& path, const std::wstring& root) {
    PaletteItem it;
    it.path = path;
    it.title = fileNameOf(path);
    std::wstring dir = parentFolder(path);
    if (!root.empty() && dir.size() >= root.size() && _wcsnicmp(dir.c_str(), root.c_str(), root.size()) == 0) {
        dir = dir.substr(root.size());
        while (!dir.empty() && (dir[0] == L'\\' || dir[0] == L'/')) dir.erase(0, 1);
    }
    it.detail = dir;
    it.icon = shellIcon(path, false, false);
    return it;
}

void palLayout();

// Every file of the list that contains `needle` (ASCII case ignored), up to a
// few matches per file and a few hundred in all, with the line each is on.
// Files never worth reading for text: images, builds, archives, game assets.
bool skipForText(const std::wstring& path) {
    static const wchar_t* const kSkip[] = {
        L".png", L".jpg", L".jpeg", L".gif", L".bmp", L".ico", L".tga", L".dds", L".psd", L".exr", L".hdr", L".tif", L".tiff",
        L".exe", L".dll", L".pdb", L".obj", L".o", L".lib", L".a", L".so", L".dylib", L".exp", L".ilk", L".idb", L".pch",
        L".zip", L".7z", L".rar", L".gz", L".tar", L".pak", L".utoc", L".ucas", L".uasset", L".umap", L".ubulk", L".uexp",
        L".mp3", L".wav", L".ogg", L".flac", L".mp4", L".mov", L".avi", L".mkv", L".bank", L".wem", L".bnk",
        L".fbx", L".blend", L".max", L".ma", L".mb", L".abc", L".glb", L".ttf", L".otf", L".woff", L".woff2",
        L".pdf", L".doc", L".docx", L".xls", L".xlsx", L".ppt", L".pptx", L".bin", L".dat", L".db", L".sqlite", L".class", L".jar"};
    const size_t dot = path.find_last_of(L'.'), slash = path.find_last_of(L"\\/");
    if (dot == std::wstring::npos || (slash != std::wstring::npos && dot < slash)) return false;
    const wchar_t* ext = path.c_str() + dot;
    for (const wchar_t* k : kSkip)
        if (_wcsicmp(ext, k) == 0) return true;
    return false;
}

// ASCII lower case, by table (faster than tolower per byte).
const struct LowerTable {
    char t[256];
    LowerTable() {
        for (int i = 0; i < 256; i++) t[i] = (char)(i >= 'A' && i <= 'Z' ? i + 32 : i);
    }
    char operator[](unsigned char c) const { return t[c]; }
} kLower;

void grepWorker(std::vector<std::wstring> files, std::string needle, unsigned gen, HWND to) {
    // Only what can hold text.
    files.erase(std::remove_if(files.begin(), files.end(), skipForText), files.end());
    std::atomic<size_t> next{0}, total{0}, searched{0};
    const size_t kPerFile = 20, kTotal = 500;
    const u64 kMaxFile = 16u << 20;
    for (char& c : needle) c = (char)tolower((unsigned char)c);
    auto work = [&]() {
        std::vector<char> buf, low;
        for (;;) {
            const size_t i = next.fetch_add(1);
            if (i >= files.size() || g_grepGen.load() != gen || total.load() >= kTotal) return;
            const std::wstring& path = files[i];
            HANDLE h = CreateFileW(path.c_str(), GENERIC_READ, FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE, nullptr,
                                   OPEN_EXISTING, FILE_FLAG_SEQUENTIAL_SCAN, nullptr);
            if (h == INVALID_HANDLE_VALUE) continue;
            LARGE_INTEGER sz = {};
            if (!GetFileSizeEx(h, &sz) || sz.QuadPart <= 0 || (u64)sz.QuadPart > kMaxFile) {
                CloseHandle(h);
                continue;
            }
            // The start first: a binary file (or UTF-16) is left after 4 KB, not read whole.
            buf.resize((size_t)sz.QuadPart);
            DWORD got = 0;
            const DWORD head = (DWORD)std::min<u64>(buf.size(), 4096);
            BOOL ok = ReadFile(h, buf.data(), head, &got, nullptr) && got == head;
            if (ok && memchr(buf.data(), 0, got)) ok = FALSE;
            if (ok && buf.size() > head) {
                DWORD more = 0;
                ok = ReadFile(h, buf.data() + head, (DWORD)(buf.size() - head), &more, nullptr);
                got += more;
            }
            CloseHandle(h);
            searched++;
            if (!ok) continue;
            buf.resize(got);
            // Cheap first: is it in there at all? (Case ignored: both cases of the first byte.)
            const char f0 = needle[0], f1 = (char)toupper((unsigned char)needle[0]);
            if (!memchr(buf.data(), f0, buf.size()) && (f0 == f1 || !memchr(buf.data(), f1, buf.size()))) continue;
            low.resize(buf.size());
            for (size_t k = 0; k < buf.size(); k++) low[k] = kLower[(unsigned char)buf[k]];
            const std::string_view hay(low.data(), low.size());
            auto* b = new GrepBatch;
            b->gen = gen;
            size_t at = 0, lineNo = 0, counted = 0;
            while (b->hits.size() < kPerFile && (at = hay.find(needle, at)) != std::string_view::npos) {
                lineNo += (size_t)std::count(low.begin() + (std::ptrdiff_t)counted, low.begin() + (std::ptrdiff_t)at, '\n');
                counted = at;
                size_t ls = hay.rfind('\n', at);
                ls = ls == std::string_view::npos ? 0 : ls + 1;
                size_t le = hay.find('\n', at);
                if (le == std::string_view::npos) le = hay.size();
                // The line, from its first non-blank character, cut to a readable length.
                size_t t0 = ls;
                while (t0 < at && (buf[t0] == ' ' || buf[t0] == '\t')) t0++;
                if (at - t0 > 60) t0 = at - 40;
                size_t t1 = std::min(le, t0 + 220);
                while (t1 > t0 && (buf[t1 - 1] == '\r' || buf[t1 - 1] == ' ')) t1--;
                PaletteItem it;
                it.content = true;
                it.path = path;
                it.off = at;
                it.len = (u32)needle.size();
                it.title = fileNameOf(path) + L":" + std::to_wstring(lineNo + 1);
                it.detail = widenUtf8(std::string(buf.data() + t0, t1 - t0));
                for (wchar_t& c : it.detail)
                    if (c == L'\t') c = L' ';
                b->hits.push_back(std::move(it));
                at += std::max<size_t>(1, needle.size());
                if (total.fetch_add(1) + 1 >= kTotal) break;
            }
            if (b->hits.empty() || !PostMessageW(to, WM_APP_PALGREP, 0, (LPARAM)b)) delete b;
        }
    };
    const unsigned n = std::clamp(std::thread::hardware_concurrency(), 2u, 8u);
    std::vector<std::thread> pool;
    for (unsigned i = 0; i < n; i++) pool.emplace_back(work);
    for (auto& t : pool) t.join();
    auto* end = new GrepBatch;
    end->gen = gen;
    end->done = true;
    end->files = searched.load();
    if (!PostMessageW(to, WM_APP_PALGREP, 0, (LPARAM)end)) delete end;
}

// Puts the two lists together: names first, then the matches inside files.
void palMerge(bool keepSel) {
    std::wstring curPath;
    u64 curOff = 0;
    UINT curId = 0;
    if (keepSel && g_pal.sel >= 0 && g_pal.sel < (int)g_pal.items.size()) {
        curPath = g_pal.items[(size_t)g_pal.sel].path;
        curOff = g_pal.items[(size_t)g_pal.sel].off;
        curId = g_pal.items[(size_t)g_pal.sel].id;
    }
    g_pal.items = g_pal.named;
    g_pal.items.insert(g_pal.items.end(), g_pal.found.begin(), g_pal.found.end());
    if (keepSel)
        for (size_t i = 0; i < g_pal.items.size(); i++)
            if (g_pal.items[i].path == curPath && g_pal.items[i].off == curOff && g_pal.items[i].id == curId) g_pal.sel = (int)i;
    g_pal.sel = std::clamp(g_pal.sel, 0, std::max(0, (int)g_pal.items.size() - 1));
    if (!g_pal.items.empty() && g_pal.note == L"Nothing matches") g_pal.note.clear();
    palLayout();
}

// After a pause in typing: search inside the files (the project's, or the open ones).
void palStartGrep() {
    std::wstring q = editText(g_pal.edit);
    while (!q.empty() && q.back() == L' ') q.pop_back();
    while (!q.empty() && q[0] == L' ') q.erase(0, 1);
    const unsigned gen = ++g_grepGen;
    g_pal.found.clear();
    if (q.size() < 2 || q[0] == L'>') {
        g_pal.grepping = false;
        g_pal.grepNote.clear();
        palMerge(true);
        return;
    }
    std::vector<std::wstring> files;
    if (Project* p = projectOf(g.d, true); p && p->idx) {
        const std::wstring root = projRoot(p);
        files.reserve(p->idx->size());
        for (u32 i = 0; i < (u32)p->idx->size(); i++) files.push_back(joinPath(root, widenUtf8(std::string(p->idx->path(i)))));
    } else {
        for (auto& t : g.tabs)
            if (!t->path.empty()) files.push_back(t->path);
    }
    // The folder of the file in front first: its matches come in soonest.
    if (const std::wstring here = parentFolder(g.d->path); !here.empty())
        std::stable_partition(files.begin(), files.end(), [&](const std::wstring& f) { return isUnder(f, here); });
    g_pal.grepping = true;
    g_pal.grepNote = L"Searching in files\x2026";
    InvalidateRect(g_pal.wnd, nullptr, FALSE);
    spinKick();
    std::thread(grepWorker, std::move(files), toUtf8(q), gen, g_pal.wnd).detach();
}

void palGrepBatch(GrepBatch* b) {
    std::unique_ptr<GrepBatch> keep(b);
    if (b->gen != g_grepGen.load()) return;
    if (b->done) {
        KillTimer(g_pal.wnd, 2);
        palMerge(true);  // the last ones
        g_pal.grepping = false;
        const size_t n = g_pal.found.size();
        g_pal.grepNote = n == 0 ? L"No matches in files" : std::to_wstring(n) + (n == 1 ? L" match in files" : L" matches in files");
        InvalidateRect(g_pal.wnd, nullptr, FALSE);
        return;
    }
    for (PaletteItem& it : b->hits) {
        it.icon = shellIcon(it.path, false, false);
        g_pal.found.push_back(std::move(it));
    }
    SetTimer(g_pal.wnd, 2, 80, nullptr);  // shown with the next ones (see WM_TIMER 2)
}

void palSearch() {
    std::wstring q = editText(g_pal.edit);
    const bool onlyCommands = !q.empty() && q[0] == L'>';
    if (onlyCommands) q.erase(0, 1);
    const std::vector<std::string> words = palWords(q);
    g_pal.items.clear();
    g_pal.note.clear();
    // Files.
    if (!onlyCommands) {
        Project* const p = projectOf(g.d, true);
        if (p) {
            const std::shared_ptr<const ProjectIndex> idx = p->idx;
            const std::wstring root = projRoot(p);
            if (!idx) {
                g_pal.note = L"Reading the project's files\x2026";
            } else if (!words.empty()) {
                std::string query;
                for (const std::string& w : words) query += (query.empty() ? "" : " ") + w;
                for (const auto& h : idx->search(query, 60)) {
                    PaletteItem it = palFile(joinPath(root, widenUtf8(std::string(idx->path(h.file)))), root);
                    it.score = h.score;
                    g_pal.items.push_back(it);
                }
            }
        }
        // The open files: listed while the box is empty, and searched when
        // there is no project (then they are all there is).
        if (words.empty() || !p)
            for (auto& t : g.tabs) {
                if (t->path.empty()) continue;
                const int sc = words.empty() ? (t.get() == g.d ? 1 : 0) : palScore(t->path, words);
                if (sc < 0) continue;
                PaletteItem it = palFile(t->path, p ? projRoot(p) : std::wstring());
                it.score = sc;
                g_pal.items.push_back(it);
            }
    }
    // PowerShell scripts of the project: "Run build.ps1", with the commands.
    if (!words.empty()) {
        std::vector<std::wstring> scripts;
        std::wstring sroot;
        if (Project* sp = projectOf(g.d, true); sp && sp->idx) scriptsGather(scripts, sroot);  // from the project's list: quick
        for (const std::wstring& sc : scripts) {
            PaletteItem it;
            it.script = true;
            it.path = sc;
            it.title = L"Run " + fileNameOf(sc);
            it.icon = shellIcon(sc, false, false);
            std::wstring rel = relTo(sc, sroot);
            const size_t sl = rel.find_last_of(L"\\/");
            it.detail = L"Script" + (sl == std::wstring::npos ? std::wstring() : L" \x203A " + rel.substr(0, sl));
            const int s = palScore(it.title + L" " + rel, words);
            if (s < 0) continue;
            it.score = s;
            g_pal.items.push_back(it);
        }
    }
    // Commands.
    if (!words.empty() || onlyCommands)
        for (const PaletteItem& c : g_pal.commands) {
            const int s = words.empty() ? 0 : palScore(c.title + L" " + c.detail, words);
            if (s < 0) continue;
            PaletteItem it = c;
            it.score = s;
            g_pal.items.push_back(it);
        }
    std::stable_sort(g_pal.items.begin(), g_pal.items.end(), [](const PaletteItem& a, const PaletteItem& b) { return a.score > b.score; });
    if (g_pal.items.size() > 200) g_pal.items.resize(200);
    if (g_pal.items.empty() && g_pal.note.empty() && !words.empty()) g_pal.note = L"Nothing matches";
    g_pal.named = std::move(g_pal.items);
    // The matches inside files were for other words: they go, and come back
    // for these once typing pauses.
    ++g_grepGen;
    g_pal.found.clear();
    g_pal.grepping = false;
    g_pal.grepNote.clear();
    KillTimer(g_pal.wnd, kPalGrepTimer);
    if (!onlyCommands && q.size() >= 2) {
        SetTimer(g_pal.wnd, kPalGrepTimer, 150, nullptr);
        g_pal.grepNote = L"Searching in files\x2026";
        spinKick();
    }
    if (!g_pal.note.empty()) spinKick();  // reading the project's list
    g_pal.sel = 0;
    g_pal.top = 0;
    palMerge(false);
}

// The palette's shadow: the menus' (see themeShadow), made again when the palette moves or changes size.
HWND g_palShadow = nullptr;
RECT g_palShadowAt = {};

void palShadow(bool on) {
    RECT wr = {};
    if (on && g_pal.wnd && IsWindowVisible(g_pal.wnd)) GetWindowRect(g_pal.wnd, &wr);
    else on = false;
    if (g_palShadow && (!on || !EqualRect(&wr, &g_palShadowAt))) {
        DestroyWindow(g_palShadow);
        g_palShadow = nullptr;
    }
    if (on && !g_palShadow) {
        g_palShadow = themeShadow(wr, g_pal.wnd, g.pal.dark);
        g_palShadowAt = wr;
    }
}

void palClose() {
    if (!g_pal.wnd || !IsWindowVisible(g_pal.wnd)) return;
    ++g_grepGen;  // any search still running stops
    KillTimer(g_pal.wnd, kPalGrepTimer);
    ShowWindow(g_pal.wnd, SW_HIDE);
    palShadow(false);
    SetFocus(g.view);
}

void palRun(int i) {
    if (i < 0 || i >= (int)g_pal.items.size()) return;
    const PaletteItem it = g_pal.items[(size_t)i];
    palClose();
    if (it.command) {
        PostMessageW(g.frame, WM_COMMAND, it.id, 0);
        return;
    }
    if (it.script) {
        runScript(it.path);
        return;
    }
    if (!openInTab(it.path) || !it.content || _wcsicmp(g.d->path.c_str(), it.path.c_str()) != 0) return;
    // The match is at a byte offset in the file; the text starts after any BOM.
    const u64 n = g.d->doc.size();
    const u64 pos = std::min(n, it.off >= g.d->bomSkip ? it.off - g.d->bomSkip : 0);
    g.d->anchor = pos;
    g.d->caret = std::min(n, pos + it.len);
    g.d->wantCol = -1;
    refresh(true);
}

// Places the window: centred near the top of the editor, as tall as its rows.
void palLayout() {
    if (!g_pal.wnd) return;
    RECT fr;
    GetClientRect(g.frame, &fr);
    const int W = std::min<int>(MulDiv(640, g.dpi, 96), std::max<int>(MulDiv(300, g.dpi, 96), (int)fr.right - MulDiv(80, g.dpi, 96)));
    const int rows = std::min<int>(kPalRows, (int)g_pal.items.size() + (g_pal.note.empty() ? 0 : 1));
    const int pad = MulDiv(6, g.dpi, 96);
    const int H = palBoxH() + pad * 2 + rows * palRowH() + (rows ? pad : 0);
    // In the middle of the window. Its top stays put as the results come and
    // go: it is placed as if it were full.
    const int Hfull = palBoxH() + pad * 3 + kPalRows * palRowH();
    POINT pt = {((int)fr.right - W) / 2, std::max<int>(titleH(), ((int)fr.bottom - Hfull) / 2)};
    ClientToScreen(g.frame, &pt);
    SetWindowPos(g_pal.wnd, HWND_TOP, pt.x, pt.y, W, H, SWP_NOACTIVATE);
    const int eh = g.uiTextH;
    MoveWindow(g_pal.edit, pad + MulDiv(34, g.dpi, 96), pad + (palBoxH() - eh) / 2, W - 2 * pad - MulDiv(44 + 150, g.dpi, 96), eh, TRUE);
    InvalidateRect(g_pal.wnd, nullptr, FALSE);
    palShadow(true);
}

void palEnsureVisible() {
    if (g_pal.sel < g_pal.top) g_pal.top = g_pal.sel;
    if (g_pal.sel >= g_pal.top + kPalRows) g_pal.top = g_pal.sel - kPalRows + 1;
    InvalidateRect(g_pal.wnd, nullptr, FALSE);
}

// The palette is waiting: on the search inside files, or for the project's list.
bool palSpinning() {
    if (!g_pal.wnd || !IsWindowVisible(g_pal.wnd)) return false;
    return g_pal.grepping || (g_pal.items.empty() && g_pal.note.find(L"Reading") == 0) ||
           (!g_pal.grepNote.empty() && g_pal.grepNote.find(L"Searching") == 0);
}

void paintPalette(HWND hwnd) {
    PAINTSTRUCT ps;
    HDC wdc = BeginPaint(hwnd, &ps);
    RECT rc;
    GetClientRect(hwnd, &rc);
    HDC dc = CreateCompatibleDC(wdc);
    HBITMAP bmp = CreateCompatibleBitmap(wdc, std::max(1, (int)rc.right), std::max(1, (int)rc.bottom));
    HGDIOBJ ob = SelectObject(dc, bmp);
    const int one = std::max(1, MulDiv(1, g.dpi, 96)), pad = MulDiv(6, g.dpi, 96);
    // A panel lifted off the window by its shadow (no edges anywhere): its
    // own face, the text field a shade apart.
    fillRect(dc, 0, 0, rc.right, rc.bottom, g.pal.face);
    RECT box = {pad, pad, rc.right - pad, pad + palBoxH()};
    fillRect(dc, box.left, box.top, box.right, box.bottom, g.pal.bg);
    // Searching inside files: how it is going, at the right of the box.
    if (!g_pal.grepNote.empty() || palSpinning()) {
        HGDIOBJ of0 = SelectObject(dc, g.uiFont);
        SetBkMode(dc, TRANSPARENT);
        SetTextColor(dc, g.pal.dim);
        RECT nr = {box.left, box.top, box.right - MulDiv(10, g.dpi, 96), box.bottom};
        DrawTextW(dc, g_pal.grepNote.c_str(), -1, &nr, DT_RIGHT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX);
        if (palSpinning()) {
            SIZE ns = {};
            GetTextExtentPoint32W(dc, g_pal.grepNote.c_str(), (int)g_pal.grepNote.size(), &ns);
            drawSpinner(dc, nr.right - ns.cx - MulDiv(8, g.dpi, 96) - spinnerW() / 2, (box.top + box.bottom) / 2, g.pal.bg);
        }
        SelectObject(dc, of0);
    }
    {
        const int r = MulDiv(6, g.dpi, 96), cx = box.left + MulDiv(17, g.dpi, 96), cy = (box.top + box.bottom) / 2 - one;
        HPEN pen = CreatePen(PS_SOLID, std::max(1, g.dpi * 3 / 192), g.pal.dim);
        HGDIOBJ op = SelectObject(dc, pen), obr = SelectObject(dc, GetStockObject(NULL_BRUSH));
        Ellipse(dc, cx - r, cy - r, cx + r + 1, cy + r + 1);
        MoveToEx(dc, cx + r - one, cy + r - one, nullptr);
        LineTo(dc, cx + r + MulDiv(5, g.dpi, 96), cy + r + MulDiv(5, g.dpi, 96));
        SelectObject(dc, obr);
        SelectObject(dc, op);
        DeleteObject(pen);
    }
    HGDIOBJ of = SelectObject(dc, g.uiFont);
    SetBkMode(dc, TRANSPARENT);
    // The rows.
    const int rh = palRowH(), y0 = box.bottom + pad, x0 = pad, x1 = rc.right - pad;
    const int isz = MulDiv(16, g.dpi, 96), gap = MulDiv(10, g.dpi, 96);
    int y = y0;
    if (!g_pal.note.empty() && g_pal.items.empty()) {
        RECT t = {x0 + gap, y, x1 - gap, y + rh};
        SetTextColor(dc, g.pal.dim);
        DrawTextW(dc, g_pal.note.c_str(), -1, &t, DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX);
    }
    for (int i = g_pal.top; i < (int)g_pal.items.size() && i < g_pal.top + kPalRows; i++, y += rh) {
        const PaletteItem& it = g_pal.items[(size_t)i];
        const bool sel = i == g_pal.sel, hot = i == g_pal.hot;
        if (sel) fillRect(dc, x0, y, x1, y + rh, g.pal.selection);
        else if (hot) fillRect(dc, x0, y, x1, y + rh, g.pal.hot);
        const int ix = x0 + gap, iy = y + (rh - isz) / 2;
        if (!it.command && g_pal.icons && it.icon >= 0) {
            const int fs = fileIconPx(), fx = ix + (isz - fs) / 2, fy = y + (rh - fs) / 2;  // a file's icon: the size it has everywhere
            const RECT ib = {fx, fy, fx + fs, fy + fs};
            drawFileIcon(dc, ib, it.path, fileMark(it.path));
        } else if (it.command && themeMenuIcon(it.id) != UI_NONE) {  // a command that opens a window: that window's icon
            drawUiIcon(dc, RECT{ix, iy, ix + isz, iy + isz}, themeMenuIcon(it.id), sel ? g.pal.fg : g.pal.accent);
        } else if (it.script) {
            drawUiIcon(dc, RECT{ix, iy, ix + isz, iy + isz}, UI_SCRIPTS, g.pal.accent);
        } else {
            // A command: a chevron in the accent colour.
            const COLORREF ac = g.pal.accent;
            const int k = isz / 3, t = std::max(2, MulDiv(2, g.dpi, 96)), cx0 = ix + isz / 3;
            for (int d = 0; d <= k; d++) {
                fillRect(dc, cx0 + d, iy + isz / 2 - k + d, cx0 + d + t, iy + isz / 2 - k + d + one, ac);
                fillRect(dc, cx0 + d, iy + isz / 2 + k - d, cx0 + d + t, iy + isz / 2 + k - d + one, ac);
            }
        }
        int tx = ix + isz + gap;
        // Shortcut on the right, in small key caps.
        int right = x1 - gap;
        if (!it.keys.empty()) {
            SIZE ks = {};
            GetTextExtentPoint32W(dc, it.keys.c_str(), (int)it.keys.size(), &ks);
            const int kw = ks.cx + MulDiv(10, g.dpi, 96), kh = g.uiTextH + MulDiv(4, g.dpi, 96);
            RECT kr = {right - kw, y + (rh - kh) / 2, right, y + (rh - kh) / 2 + kh};
            fillRect(dc, kr.left, kr.top, kr.right, kr.bottom, sel ? g.pal.face : g.pal.bg);  // a key cap: just a shade
            SetTextColor(dc, g.pal.dim);
            DrawTextW(dc, it.keys.c_str(), -1, &kr, DT_CENTER | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX);
            right = kr.left - gap;
        }
        // Name, then where it is (dimmer).
        SIZE ts = {};
        GetTextExtentPoint32W(dc, it.title.c_str(), (int)it.title.size(), &ts);
        RECT t1 = {tx, y, std::min<int>(right, tx + ts.cx), y + rh};
        SetTextColor(dc, g.pal.fg);
        DrawTextW(dc, it.title.c_str(), -1, &t1, DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX | DT_END_ELLIPSIS);
        if (!it.detail.empty() && t1.right + gap < right) {
            RECT t2 = {t1.right + gap, y, right, y + rh};
            SetTextColor(dc, g.pal.dim);
            DrawTextW(dc, it.detail.c_str(), -1, &t2, DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX | (it.content ? DT_END_ELLIPSIS : DT_PATH_ELLIPSIS));
        }
    }
    SelectObject(dc, of);
    BitBlt(wdc, 0, 0, rc.right, rc.bottom, dc, 0, 0, SRCCOPY);
    SelectObject(dc, ob);
    DeleteObject(bmp);
    DeleteDC(dc);
    EndPaint(hwnd, &ps);
}

int palRowAt(int y) {
    const int y0 = MulDiv(6, g.dpi, 96) * 2 + palBoxH();
    if (y < y0) return -1;
    const int i = g_pal.top + (y - y0) / palRowH();
    return i < (int)g_pal.items.size() && i < g_pal.top + kPalRows ? i : -1;
}

LRESULT CALLBACK palEditProc(HWND e, UINT msg, WPARAM wp, LPARAM lp, UINT_PTR, DWORD_PTR) {
    if (msg == WM_KEYDOWN) {
        const int n = (int)g_pal.items.size();
        switch (wp) {
        case VK_ESCAPE: palClose(); return 0;
        case VK_RETURN: palRun(g_pal.sel); return 0;
        case VK_DOWN:
        case VK_UP:
            if (n) {
                g_pal.sel = (g_pal.sel + (wp == VK_DOWN ? 1 : n - 1)) % n;
                palEnsureVisible();
            }
            return 0;
        case VK_NEXT:
        case VK_PRIOR:
            if (n) {
                g_pal.sel = std::clamp(g_pal.sel + (wp == VK_NEXT ? kPalRows : -kPalRows), 0, n - 1);
                palEnsureVisible();
            }
            return 0;
        }
    }
    if (msg == WM_PAINT && GetWindowTextLengthW(e) == 0) {  // the hint while it is empty
        LRESULT r = DefSubclassProc(e, msg, wp, lp);
        HDC dc = GetDC(e);
        RECT rc;
        GetClientRect(e, &rc);
        rc.left += LOWORD(SendMessageW(e, EM_GETMARGINS, 0, 0)) + 1;
        HGDIOBJ of = SelectObject(dc, g.uiFont);
        SetBkMode(dc, TRANSPARENT);
        SetTextColor(dc, g.pal.dim);
        DrawTextW(dc, L"Search files, commands and text in files  (> for commands only)", -1, &rc,
                  DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX | DT_END_ELLIPSIS);
        SelectObject(dc, of);
        ReleaseDC(e, dc);
        return r;
    }
    if (msg == WM_CHAR && (wp == L'\r' || wp == 27)) return 0;  // no beep
    if (msg == WM_CHAR && wp == 1) {  // Ctrl+A
        SendMessageW(e, EM_SETSEL, 0, -1);
        return 0;
    }
    if (msg == WM_KILLFOCUS && (HWND)wp != g_pal.wnd) {  // clicked elsewhere: gone
        LRESULT r = DefSubclassProc(e, msg, wp, lp);
        if (!wp || (GetParent((HWND)wp) != g_pal.wnd && (HWND)wp != g_pal.wnd)) PostMessageW(g_pal.wnd, WM_CLOSE, 0, 0);
        return r;
    }
    return DefSubclassProc(e, msg, wp, lp);
}

LRESULT CALLBACK paletteProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {
    switch (msg) {
    case WM_ERASEBKGND: return 1;
    case WM_PAINT: paintPalette(hwnd); return 0;
    case WM_MOUSEACTIVATE: return MA_NOACTIVATE;  // the box keeps the keyboard
    case WM_CTLCOLOREDIT:
        SetTextColor((HDC)wp, g.pal.fg);
        SetBkColor((HDC)wp, g.pal.bg);
        return (LRESULT)themeCtlColor(msg, wp, g.pal);
    case WM_COMMAND:
        if ((HWND)lp == g_pal.edit && HIWORD(wp) == EN_CHANGE) {
            InvalidateRect(g_pal.edit, nullptr, TRUE);  // the hint goes or comes back
            palSearch();
        }
        return 0;
    case WM_MOUSEMOVE: {
        const int i = palRowAt(GET_Y_LPARAM(lp));
        if (i != g_pal.hot) {
            g_pal.hot = i;
            InvalidateRect(hwnd, nullptr, FALSE);
            TRACKMOUSEEVENT tme = {sizeof(tme), TME_LEAVE, hwnd, 0};
            TrackMouseEvent(&tme);
        }
        return 0;
    }
    case WM_MOUSELEAVE:
        g_pal.hot = -1;
        InvalidateRect(hwnd, nullptr, FALSE);
        return 0;
    case WM_LBUTTONDOWN: {
        const int i = palRowAt(GET_Y_LPARAM(lp));
        if (i >= 0) palRun(i);
        else SetFocus(g_pal.edit);
        return 0;
    }
    case WM_MOUSEWHEEL: {
        const int n = (int)g_pal.items.size();
        g_pal.top = std::clamp(g_pal.top - GET_WHEEL_DELTA_WPARAM(wp) / WHEEL_DELTA * 3, 0, std::max(0, n - kPalRows));
        InvalidateRect(hwnd, nullptr, FALSE);
        return 0;
    }
    case WM_CLOSE: palClose(); return 0;
    case WM_TIMER:
        if (wp == kPalGrepTimer) {
            KillTimer(hwnd, kPalGrepTimer);
            palStartGrep();
        } else if (wp == 2) {  // matches inside files that came in since the last time
            KillTimer(hwnd, 2);
            palMerge(true);
        }
        return 0;
    case WM_APP_PALGREP: palGrepBatch((GrepBatch*)lp); return 0;
    }
    return DefWindowProcW(hwnd, msg, wp, lp);
}

// Ctrl+Shift+F: opens it (again: closes it).
void showPalette() {
    if (g_pal.wnd && IsWindowVisible(g_pal.wnd)) {
        palClose();
        return;
    }
    if (!g_pal.wnd) {
        WNDCLASSEXW wc = {sizeof(wc)};
        wc.lpfnWndProc = paletteProc;
        wc.hInstance = g.inst;
        wc.hCursor = LoadCursorW(nullptr, IDC_ARROW);
        wc.lpszClassName = kPaletteClass;
        wc.style = 0;  // (its shadow is the app's own: palShadow)
        RegisterClassExW(&wc);
        g_pal.wnd = CreateWindowExW(WS_EX_TOOLWINDOW, kPaletteClass, L"", WS_POPUP | WS_CLIPCHILDREN, 0, 0, 0, 0, g.frame, nullptr,
                                    g.inst, nullptr);
        g_pal.edit = CreateWindowExW(0, UI_EDIT, L"", WS_CHILD | WS_VISIBLE | ES_AUTOHSCROLL, 0, 0, 0, 0, g_pal.wnd, nullptr, g.inst,
                                     nullptr);
        SetWindowSubclass(g_pal.edit, palEditProc, 1, 0);
        g_pal.icons = true;
    }
    SendMessageW(g_pal.edit, WM_SETFONT, (WPARAM)g.uiFont, FALSE);
    // The commands, as they stand now (enabled or not).
    updateMenu();
    g_pal.commands.clear();
    palCollect(g.menu, L"", g_pal.commands);
    projectOf(g.d, true);  // starts reading the project's files if it has not yet
    // A selection on one line becomes what to search for (as in VS Code).
    std::wstring start;
    if (hasSel() && !multi() && selMax() - selMin() <= 1000) {
        start = fromDocBytes(g.d->doc.text(selMin(), selMax() - selMin()));
        if (start.find_first_of(L"\r\n") != std::wstring::npos) start.clear();
    }
    SetWindowTextW(g_pal.edit, start.c_str());  // its EN_CHANGE runs the search
    if (start.empty()) palSearch();
    dxui::drawNow(g_pal.wnd);  // (its first frame before it shows)
    ShowWindow(g_pal.wnd, SW_SHOWNA);
    palShadow(true);
    SetFocus(g_pal.edit);
    SendMessageW(g_pal.edit, EM_SETSEL, 0, -1);  // typing replaces it
}

// Background work for the file in front, as the status bar names it (or null).
const wchar_t* bgWork() {
    if (!g.d) return nullptr;
    if (g.d->vcsPending) return g.d->vcs.kind == VcsKind::Perforce ? L"Checking Perforce" : L"Checking version control";
    if (g.d->blamePending) return L"Loading who changed what";
    return nullptr;
}

void spinKick() {
    if (g.frame) SetTimer(g.frame, kTimerSpin, 90, nullptr);
}

// The lists of the source-control panels while something is read for them.
std::wstring scListNote(HWND lv) {
    if (!lv) return L"";
    if (g_clWnd && lv == clTree(g_clWnd)) return g_cl.note;
    if (g_wsWnd && lv == wsFileList(g_wsWnd)) return g_ws.note;
    if (g_hiWnd && lv == hiList(g_hiWnd)) return g_hiNote;
    return L"";
}

bool scListSpinning(HWND lv) {
    if (!lv) return false;
    if (g_clWnd && lv == clTree(g_clWnd)) return g_clReading || g_clWaiting || (g_scWhenKnown & 1);
    if (g_wsWnd && lv == wsFileList(g_wsWnd)) return g_ws.loading || g_ws.comparing || (g_scWhenKnown & 2);
    if (g_hiWnd && lv == hiList(g_hiWnd)) return !g_hiAsked.empty();
    return false;
}

// Is any spinner on screen? (Asked by the renderer every tick: frames while it is.)
bool spinnersOn() {
    if (busy() || bgWork() || palSpinning() || (g_spBar.spinning && g_spBar.wnd) || (g_fvBar.spinning && g_fv.on)) return true;
    for (HWND pw : {g_clWnd, g_wsWnd, g_hiWnd})
        if (pw && scListSpinning(pw == g_clWnd ? clTree(pw) : pw == g_wsWnd ? wsFileList(pw) : hiList(pw))) return true;
    return false;
}

// Every ~90 ms while anything is under way: the spinners turn; when nothing
// is, the timer stops.
void spinTick() {
    bool any = busy();
    const wchar_t* bg = bgWork();
    if (bg) {
        if (!g_bgSince) g_bgSince = GetTickCount64();
        any = true;
    } else if (g_bgSince) {
        g_bgSince = 0;
        invalidateStatus();
    }
    if (bg || busy()) invalidateStatus();
    // The folder view's box: indexing, or a project's list still coming.
    const bool fvSpin = g_fv.on && g_fvBar.wnd && (g_fvIndexing || g_fvPqBusy || (g_fv.searching && g_fv.proj && !g_fv.proj->idx));
    if (fvSpin != g_fvBar.spinning) {
        g_fvBar.spinning = fvSpin;
        barLayout(g_fvBar);
    }
    if (fvSpin) {
        InvalidateRect(g_fvBar.wnd, nullptr, FALSE);
        any = true;
    }
    if (palSpinning()) {
        RECT r;
        GetClientRect(g_pal.wnd, &r);
        r.bottom = palBoxH() + MulDiv(12, g.dpi, 96);
        InvalidateRect(g_pal.wnd, &r, FALSE);
        any = true;
    }
    if (g_spBar.spinning && g_spBar.wnd) {
        InvalidateRect(g_spBar.wnd, nullptr, FALSE);
        any = true;
    }
    for (HWND pw : {g_clWnd, g_wsWnd, g_hiWnd}) {
        if (!pw) continue;
        HWND lv = pw == g_clWnd ? clTree(pw) : pw == g_wsWnd ? wsFileList(pw) : hiList(pw);
        if (!scListSpinning(lv)) continue;
        const RECT st = scStatusRect(pw);
        InvalidateRect(pw, &st, FALSE);
        if (ListView_GetItemCount(lv) == 0) InvalidateRect(lv, nullptr, FALSE);
        any = true;
    }
    if (!any) {
        KillTimer(g.frame, kTimerSpin);
        return;
    }
    // A frame for the turn. Invalidating is not enough: the canvas covers
    // every window (see dxui), so nothing asks to be painted, and in a wait
    // (awaitWork) or an open menu no one calls touch after the message.
    dxui::touch();
}

void onCommand(int id) {
    if (busy() && !allowedWhileBusy(id)) {
        deferWhileBusy([id]() { onCommand(id); });  // done when the wait is over (no beep)
        return;
    }
    // Commands that work with several carets keep them; the rest go back to one.
    switch (id) {
    case IDM_COPY:
    case IDM_CUT:
    case IDM_PASTE:
    case IDM_DELETE:
    case IDM_ADDNEXT:
    case IDM_ADDALL:
    case IDM_BOX_UP:
    case IDM_BOX_DOWN:
    case IDM_BOX_LEFT:
    case IDM_BOX_RIGHT:
    case IDM_SHOWWS:
    case IDM_MINIMAP:
    case IDM_MINIMAP_CHARS:
    case IDM_MINIMAP_SLIDER_HOVER:
    case IDM_MINIMAP_SLIDER_ALWAYS:
    case IDM_ZOOMIN:
    case IDM_ZOOMOUT:
    case IDM_ZOOMRESET: break;
    default:
        if (multi()) clearExtras();
        g.boxActive = false;
    }
    if (id >= IDM_REV0 && id < IDM_REV0 + kRevMenuMax) {
        cmdGetRevisionAt(id - IDM_REV0);
        return;
    }
    if (id == IDM_REV_FILTER || id == IDM_REV_CLEAR) {
        cmdRevisionFilter(id == IDM_REV_CLEAR);
        return;
    }
    if (id >= IDM_RECENT0 && id < IDM_RECENT0 + 12) {
        openRecent((size_t)(id - IDM_RECENT0));
        return;
    }
    if (id == IDM_LAYOUTS) {
        cmdLayouts();
        return;
    }
    if (id == IDM_LAYOUT_SAVE || id == IDM_LAYOUT_RESET) {
        if (id == IDM_LAYOUT_SAVE) cmdLayoutSave();
        else cmdLayoutReset();
        return;
    }
    if (id >= IDM_LAYOUT0 && id < IDM_LAYOUT0 + 20) {
        cmdLayoutLoad((size_t)(id - IDM_LAYOUT0));
        return;
    }
    if (id >= IDM_LAYOUT_DEL0 && id < IDM_LAYOUT_DEL0 + 20) {
        cmdLayoutDelete((size_t)(id - IDM_LAYOUT_DEL0));
        return;
    }
    if (id >= IDM_TAB1 && id < IDM_TAB1 + 9) {
        // Ctrl+1..8: that tab; Ctrl+9: the last one, as in browsers.
        int i = id - IDM_TAB1;
        activateTab(i == 8 ? (int)g.tabs.size() - 1 : i);
        return;
    }
    switch (id) {
    case IDM_NEW:
        if (!isPristine(g.d)) addTab();
        break;
    case IDM_OPEN: cmdOpen(); break;
    case IDM_CLOSETAB: closeTab(tabIndex(g.d)); break;
    case IDM_NEWTAB: addTab(); break;
    case IDM_CLOSEOTHERS:
        for (int i = (int)g.tabs.size() - 1; i >= 0; i--)
            if (g.tabs[(size_t)i].get() != g.d && !closeTab(i)) break;
        break;
    case IDM_REOPENTAB:
        // The most recently closed file that still exists.
        while (!g.closed.empty()) {
            ClosedTab c = g.closed.back();
            g.closed.pop_back();
            if (GetFileAttributesW(c.path.c_str()) == INVALID_FILE_ATTRIBUTES) continue;
            if (openInTab(c.path)) {
                g.d->caret = g.d->anchor = std::min(c.caret, g.d->doc.size());
                g.d->top = std::min(c.top, g.d->doc.size());
                refresh(false);
            }
            break;
        }
        break;
    case IDM_MOVETABLEFT:
    case IDM_MOVETABRIGHT: {
        dockMoveTab(g.d->panel, id == IDM_MOVETABLEFT ? -1 : 1);  // among the tabs of its group
        break;
    }
    case IDM_NEXTTAB:
    case IDM_PREVTAB: {
        int n = (int)g.tabs.size(), i = tabIndex(g.d);
        if (n > 1) activateTab((i + (id == IDM_NEXTTAB ? 1 : n - 1)) % n);
        break;
    }
    case IDM_SAVE: cmdSave(); break;
    case IDM_SAVEAS: cmdSaveAs(); break;
    case IDM_EXIT: SendMessageW(g.frame, WM_CLOSE, 0, 0); break;
    case IDM_UNDO: {
        u64 c;
        if (g.d->doc.undo(c)) afterEdit(c);
        break;
    }
    case IDM_REDO: {
        u64 c;
        if (g.d->doc.redo(c)) afterEdit(c);
        break;
    }
    case IDM_CUT:
        if (multi()) {
            if (multiCopy()) multiInsert("");
            break;
        }
        if (!hasSel()) {  // no selection: cut the whole line, like Visual Studio
            copyLines(true);
            break;
        }
        doCopy();
        if (hasSel() && selMax() - selMin() <= kMaxClipboard) deleteSel();
        break;
    case IDM_LINE_CUT: copyLines(true); break;
    case IDM_LINE_DELETE: deleteLines(); break;
    case IDM_TOGGLECOMMENT: toggleComment(); break;
    case IDM_LINE_DUP: duplicate(); break;
    case IDM_LINE_UP: moveLines(true); break;
    case IDM_LINE_DOWN: moveLines(false); break;
    case IDM_LINE_ABOVE: openLine(false); break;
    case IDM_LINE_BELOW: openLine(true); break;
    case IDM_OUTDENT: indentLines(true); break;
    case IDM_UPPER: changeCase(true); break;
    case IDM_LOWER: changeCase(false); break;
    case IDM_SELECTWORD: selectWord(); break;
    case IDM_BRACKET: gotoBracket(false); break;
    case IDM_BRACKET_SEL: gotoBracket(true); break;
    case IDM_FINDWORD: findWord(true); break;
    case IDM_FINDWORD_PREV: findWord(false); break;
    case IDM_COPY: doCopy(); break;
    case IDM_PASTE: doPaste(); break;
    case IDM_DELETE: deleteSel(); break;
    case IDM_SELECTALL:
        g.d->anchor = 0;
        g.d->caret = g.d->doc.size();
        g.d->doc.breakCoalesce();
        refresh(false);
        break;
    case IDM_FIND: showFind(false); break;
    case IDM_REPLACE: showFind(true); break;
    case IDM_FINDNEXT:
        if (g.findBuf[0]) findNext(true);
        else showFind(false);
        break;
    case IDM_FINDPREV:
        if (g.findBuf[0]) findNext(false);
        else showFind(false);
        break;
    case IDM_GOTO: cmdGoto(); break;
    case IDM_WRAP:
        if (!g.diffOn) setWrap(!g.wrap);
        break;
    case IDM_DIFF: toggleDiff(); break;
    case IDM_NEXTCHANGE: gotoChange(true); break;
    case IDM_PREVCHANGE: gotoChange(false); break;
    case IDM_REVERTCHANGE: revertChange(); break;
    case IDM_VCS_PREPARE: vcsPrepare(); break;
    case IDM_VCS_COMMIT: vcsCommit(); break;
    case IDM_VCS_REVERTFILE: vcsRevertFile(); break;
    case IDM_VCS_CONNECT: cmdConnect(); break;
    case IDM_CHECKUPDATES: cmdCheckUpdates(); break;
    case IDM_VCS_REFRESH:
        g.d->p4Asked = false;  // a failed automatic checkout is tried again on the next edit
        scRefreshAsked();
        if (!g.d->path.empty()) startVcsQuery(true);
        break;
    case IDM_SIDEVIEW: toggleSidePane(); break;
    case IDM_HEXVIEW:
        g.d->forceHex = !g.d->forceHex;
        if (g.d->forceHex) {
            g.sideOn = true;
            if (g.diffOn) toggleDiff();
        }
        layoutFrame();
        updateSidePane();
        break;
    case IDM_HIGHLIGHT:
        g.highlight = !g.highlight;
        saveSettings();
        InvalidateRect(g.view, nullptr, FALSE);
        InvalidateRect(g.diffPane, nullptr, FALSE);
        updateStatus();
        break;
    case IDM_LINENUMBERS:
        g.lineNumbers = !g.lineNumbers;
        refresh(false);
        break;
    case IDM_FONT: cmdFont(); break;
    case IDM_ZOOMIN: setZoom(g.fontPt + 1); break;
    case IDM_ZOOMOUT: setZoom(g.fontPt - 1); break;
    case IDM_ZOOMRESET: setZoom(11); break;
    case IDM_THEME_SYSTEM:
    case IDM_THEME_LIGHT:
    case IDM_THEME_DARK:
        g.themeMode = id - IDM_THEME_SYSTEM;
        applyTheme();
        saveSettings();
        break;
    case IDM_VCS_FILES: cmdChangelistFiles(); break;
    case IDM_VCS_WORKSPACE: cmdWorkspaceFiles(); break;
    case IDM_VCS_HISTORY: cmdHistory(); break;
    case IDM_ABOUT: DialogBoxParamW(g.inst, MAKEINTRESOURCEW(IDD_ABOUT), g.frame, aboutProc, 0); break;
    case IDM_PRINT: cmdPrint(); break;
    case IDM_TERMINAL: toggleTerminal(); break;
    case IDM_TERMINAL_SHOW: showHideTerminal(); break;
    case IDM_FOLDERVIEW: toggleFolderView(); break;
    case IDM_PALETTE: showPalette(); break;
    case IDM_SCRIPTS: toggleScripts(); break;
    case IDM_SWITCHHEADER: switchHeaderSource(); break;
    case IDM_TERMINAL_FOCUS:  // a tab's "Open Terminal Here": open the terminal, or go to it; never hides it
        if (g.termOn && g.term) {
            termFollowFile();
            SetFocus(g.term);
        } else {
            toggleTerminal();
        }
        break;
    case IDM_RECENTCLEAR:
        g.recent.clear();
        saveRecent();
        break;
    case IDM_ENC_UTF8:
    case IDM_ENC_UTF8BOM:
    case IDM_ENC_UTF16LE:
    case IDM_ENC_UTF16BE:
    case IDM_ENC_ANSI: setEncoding((FileEnc)(id - IDM_ENC_UTF8)); break;
    case IDM_REINTERP_UTF8: reinterpretAs(FE_UTF8); break;
    case IDM_REINTERP_ANSI: reinterpretAs(FE_ANSI); break;
    case IDM_EOL_CRLF: setLineEndings(true); break;
    case IDM_EOL_LF: setLineEndings(false); break;
    case IDM_SORT_ASC: sortLines(0); break;
    case IDM_SORT_DESC: sortLines(1); break;
    case IDM_DEDUPE: sortLines(2); break;
    case IDM_TRIM: trimTrailing(); break;
    case IDM_ADDNEXT: addNextMatch(false); break;
    case IDM_ADDALL: addNextMatch(true); break;
    case IDM_BOX_UP: boxMove(-1, 0); break;
    case IDM_BOX_DOWN: boxMove(1, 0); break;
    case IDM_BOX_LEFT: boxMove(0, -1); break;
    case IDM_BOX_RIGHT: boxMove(0, 1); break;
    case IDM_SHOWWS:
        g.showWs = !g.showWs;
        saveSettings();
        InvalidateRect(g.view, nullptr, FALSE);
        break;
    case IDM_MINIMAP:
        g.minimap = !g.minimap;
        g_mm.hover = g_mm.overSlider = false;
        saveSettings();
        refresh(false);
        break;
    case IDM_MINIMAP_CHARS:
        g.mmChars = !g.mmChars;
        saveSettings();
        InvalidateRect(g.view, nullptr, FALSE);
        break;
    case IDM_MINIMAP_SLIDER_HOVER:
    case IDM_MINIMAP_SLIDER_ALWAYS:
        g.mmSliderAlways = id == IDM_MINIMAP_SLIDER_ALWAYS;
        saveSettings();
        InvalidateRect(g.view, nullptr, FALSE);
        break;
    }
}

void updateMenu() {
    auto en = [](UINT id, bool on) { EnableMenuItem(g.menu, id, MF_BYCOMMAND | (on ? MF_ENABLED : MF_GRAYED)); };
    en(IDM_UNDO, g.d->doc.canUndo());
    en(IDM_REDO, g.d->doc.canRedo());
    en(IDM_CUT, true);
    en(IDM_COPY, true);
    en(IDM_DELETE, hasSel());
    en(IDM_PASTE, IsClipboardFormatAvailable(CF_UNICODETEXT) != 0);
    CheckMenuItem(g.menu, IDM_WRAP, MF_BYCOMMAND | (g.wrap ? MF_CHECKED : MF_UNCHECKED));
    CheckMenuItem(g.menu, IDM_LINENUMBERS, MF_BYCOMMAND | (g.lineNumbers ? MF_CHECKED : MF_UNCHECKED));
    CheckMenuItem(g.menu, IDM_MINIMAP, MF_BYCOMMAND | (g.minimap ? MF_CHECKED : MF_UNCHECKED));
    CheckMenuItem(g.menu, IDM_HIGHLIGHT, MF_BYCOMMAND | (g.highlight ? MF_CHECKED : MF_UNCHECKED));
    {
        const int k = sideKind();
        themeSetMenuText(g.menu, IDM_SIDEVIEW, k == SIDE_MD                     ? L"Markdown Pre&view\tCtrl+Shift+V"
                                               : k == SIDE_JSON || k == SIDE_XML ? L"Data &View\tCtrl+Shift+V"
                                               : k == SIDE_HEX                   ? L"Hex &View\tCtrl+Shift+V"
                                               : k == SIDE_CSV                   ? L"Table &View\tCtrl+Shift+V"
                                                                                 : L"Data &View / Preview\tCtrl+Shift+V");
        CheckMenuItem(g.menu, IDM_HEXVIEW, MF_BYCOMMAND | (g.d->forceHex || g.d->binary ? MF_CHECKED : MF_UNCHECKED));
        en(IDM_HEXVIEW, !g.d->binary);
        en(IDM_SIDEVIEW, k != SIDE_NONE);
        CheckMenuItem(g.menu, IDM_SIDEVIEW, MF_BYCOMMAND | (sideVisible() ? MF_CHECKED : MF_UNCHECKED));
    }
    en(IDM_WRAP, !g.diffOn);
    CheckMenuItem(g.menu, IDM_DIFF, MF_BYCOMMAND | (g.diffOn ? MF_CHECKED : MF_UNCHECKED));
    const bool p4 = g.d->vcs.kind == VcsKind::Perforce;
    const bool vcs = g.d->vcs.kind != VcsKind::None && !g.d->vcs.toolMissing;
    themeSetMenuText(g.menu, IDM_VCS_FILES, p4 || !vcs ? L"Change&lists...\tCtrl+Shift+O" : L"&Pending Changes...\tCtrl+Shift+O");
    en(IDM_VCS_REVERTFILE, vcs && g.d->vcs.tracked);
    en(IDM_VCS_REFRESH, !g.d->path.empty());
    en(IDM_VCS_FILES, vcs);
    themeSetMenuText(g.menu, IDM_VCS_WORKSPACE, p4 || !vcs ? L"&Workspace Files...\tCtrl+Shift+W" : L"Repositor&y Files...\tCtrl+Shift+W");
    en(IDM_VCS_WORKSPACE, vcs);
    en(IDM_VCS_HISTORY, vcs && g.d->vcs.tracked);
    for (int k = 0; k < 3; k++)
        CheckMenuItem(g.menu, IDM_THEME_SYSTEM + k, MF_BYCOMMAND | (g.themeMode == k ? MF_CHECKED : MF_UNCHECKED));
    CheckMenuItem(g.menu, IDM_SHOWWS, MF_BYCOMMAND | (g.showWs ? MF_CHECKED : MF_UNCHECKED));
    CheckMenuItem(g.menu, IDM_TERMINAL_SHOW, MF_BYCOMMAND | (g.termOn ? MF_CHECKED : MF_UNCHECKED));
    CheckMenuItem(g.menu, IDM_FOLDERVIEW, MF_BYCOMMAND | (g_fv.on ? MF_CHECKED : MF_UNCHECKED));
    checkEncodingItems(g.menu);
}

// ====================================================================== view window

void onKeyDown(WPARAM vk) {
    const bool ctrl = GetKeyState(VK_CONTROL) < 0;
    const bool shift = GetKeyState(VK_SHIFT) < 0;
    LayoutCfg c = cfg();
    if (multi()) {
        if (vk == VK_ESCAPE) {
            clearExtras();
            refresh(false);
            return;
        }
        if (multiKey(vk, ctrl, shift)) return;
        // Typed characters arrive as WM_CHAR after this; only moves that
        // several carets do not do go back to one.
        if (vk == VK_PRIOR || vk == VK_NEXT || vk == VK_HOME || vk == VK_END || vk == VK_UP || vk == VK_DOWN) clearExtras();
    }
    switch (vk) {
    case VK_LEFT:
        if (hasSel() && !shift && !ctrl) moveCaret(selMin(), false);
        else moveCaret(ctrl ? wordLeft(g.d->doc, g.d->caret, c) : prevChar(g.d->doc, g.d->caret, c), shift);
        break;
    case VK_RIGHT:
        if (hasSel() && !shift && !ctrl) moveCaret(selMax(), false);
        else moveCaret(ctrl ? wordRight(g.d->doc, g.d->caret, c) : nextChar(g.d->doc, g.d->caret, c), shift);
        break;
    case VK_UP:
        if (ctrl) {
            scrollRows(-1);
            refresh(false);
        } else {
            moveVertical(-1, shift, false);
        }
        break;
    case VK_DOWN:
        if (ctrl) {
            scrollRows(1);
            refresh(false);
        } else {
            moveVertical(1, shift, false);
        }
        break;
    case VK_PRIOR: moveVertical(-std::max(1, g.visRows - 1), shift, true); break;
    case VK_NEXT: moveVertical(std::max(1, g.visRows - 1), shift, true); break;
    case VK_HOME:
        if (ctrl) {
            moveCaret(0, shift);
        } else {
            // First press goes to the first non-blank character, second to column 0.
            Row r = rowContaining(g.d->doc, g.d->caret, c);
            u64 p = r.start;
            while (p < r.end && (g.d->doc.at(p) == ' ' || g.d->doc.at(p) == '\t')) p++;
            moveCaret(g.d->caret == p ? r.start : p, shift);
        }
        break;
    case VK_END:
        if (ctrl) moveCaret(g.d->doc.size(), shift);
        else moveCaret(rowContaining(g.d->doc, g.d->caret, c).end, shift);
        break;
    case VK_BACK:
        if (hasSel()) {
            deleteSel();
        } else if (g.d->caret > 0) {
            Doc& d = g.d->doc;
            const u64 at = g.d->caret;
            u64 p = ctrl ? wordLeft(d, at, c) : prevChar(d, at, c);
            acSync();
            if (!ctrl && at < d.size() && acTracked(at)) {  // between a pair the editor typed, nothing in it: both go
                const char* o = strchr(kAcOpen, (int)d.at(at - 1));
                if (o && *o && (u8)kAcClose[o - kAcOpen] == d.at(at)) {
                    d.erase(at - 1, 2, true);
                    afterEdit(at - 1);
                    acNoteEdit(at - 1, -2);
                    break;
                }
            }
            // In the indent of a line indented with spaces: back to the tab stop before (VS Code's useTabStops).
            if (!ctrl && d.at(at - 1) == ' ') {
                const Row r = rowContaining(d, at, c);
                bool lead = true;
                for (u64 q = r.start; q < at && lead; q++) lead = d.at(q) == ' ';
                const std::string unit = lead ? indentUnit() : std::string();
                if (lead && unit != "\t" && !unit.empty()) {
                    const int col = colOf(d, r, at, c), w = (int)unit.size();
                    const int back = col % w == 0 ? w : col % w;
                    p = at - std::min<u64>((u64)back, at - r.start);
                }
            }
            d.erase(p, at - p, !ctrl);
            afterEdit(p);
            acNoteEdit(p, -(i64)(at - p));
        }
        break;
    case VK_DELETE:
        if (shift && !ctrl) {  // Shift+Delete: cut (Windows' old key, as in VS Code)
            onCommand(IDM_CUT);
            break;
        }
        if (hasSel()) {
            deleteSel();
        } else if (g.d->caret < g.d->doc.size()) {
            u64 p = ctrl ? wordRight(g.d->doc, g.d->caret, c) : nextChar(g.d->doc, g.d->caret, c);
            g.d->doc.erase(g.d->caret, p - g.d->caret, !ctrl);
            afterEdit(g.d->caret);
        }
        break;
    case VK_ESCAPE:
        if (findBarOpen()) closeFindBar();
        else if (hasSel()) moveCaret(g.d->caret, false);  // the selection goes, the caret stays (VS Code)
        else if (g.termOn) PostMessageW(g.frame, WM_APP_TERM, TERM_CLOSE, 0);
        break;
    case VK_INSERT:
        if (ctrl) doCopy();
        else if (shift) doPaste();
        break;
    }
}

void onChar(wchar_t ch) {
    if (ch == L'\r') {
        typeNewline();
        return;
    }
    if (ch == L'\t' && multi()) {
        typeChar('\t');
        return;
    }
    if (ch == L'\t') {
        // Shift+Tab outdents; Tab with a multi-line selection indents it.
        const bool shift = GetKeyState(VK_SHIFT) < 0;
        u64 l0, l1;
        if (shift || (hasSel() && selLines(l0, l1) && l1 > l0)) indentLines(shift);
        else typeTab();
        return;
    }
    if (ch < 0x20 || ch == 0x7F) return;  // other control codes arrive via accelerators
    if (ch >= 0xD800 && ch <= 0xDBFF) {
        g.pendingHigh = ch;
        return;
    }
    u32 cp = ch;
    if (ch >= 0xDC00 && ch <= 0xDFFF) {
        if (!g.pendingHigh) return;
        cp = 0x10000 + (((u32)g.pendingHigh - 0xD800) << 10) + ((u32)ch - 0xDC00);
    }
    g.pendingHigh = 0;
    typeChar(cp);
}

// Past the top or bottom of the text, or (without word wrap) its left or
// right edge: the view scrolls, more the further out the mouse is.
bool dragScroll(int x, int y) {
    bool moved = false;
    const int bottom = g.visRows * g.ch;
    if (y < 0 || y >= bottom) {
        const int out = y < 0 ? -y : y - bottom + 1;
        const int rows = std::clamp(1 + out / std::max(1, g.ch * 2), 1, 20);
        scrollRows(y < 0 ? -rows : rows);
        moved = true;
    }
    if (!g.wrap) {
        const int right = g.gutterPx + g.visCols * g.cw;
        if (x < g.gutterPx && g.d->hcol > 0) {
            g.d->hcol = std::max(0, g.d->hcol - std::clamp(1 + (g.gutterPx - x) / std::max(1, g.cw), 1, 20));
            moved = true;
        } else if (x > right) {
            g.d->hcol += std::clamp(1 + (x - right) / std::max(1, g.cw), 1, 20);
            moved = true;
        }
    }
    if (moved) relayout();
    return moved;
}

// The start of the line a position is on; with `next`, the start of the line after it (or the end).
u64 lineStartAt(u64 p, bool next) {
    const Doc& d = g.d->doc;
    if (!d.linesKnown()) {  // (a big file still being indexed: as far as the bytes go)
        if (!next) {
            while (p > 0 && d.text(p - 1, 1) != "\n") p--;
            return p;
        }
        while (p < d.size() && d.text(p, 1) != "\n") p++;
        return std::min(d.size(), p + 1);
    }
    const u64 line = d.lineOf(p);
    return next ? std::min(d.size(), d.lineStart(line + 1)) : d.lineStart(line);
}

// The selection as the mouse at (x, y) makes it: from what the first click
// took to where the mouse is, whole words or lines when that is the unit.
void dragTo(int x, int y, bool scroll = true) {
    if (scroll) dragScroll(x, y);
    const u64 p = posFromPoint(x, y);
    if (g.selUnit == 0) {
        g.d->caret = p;
    } else {
        u64 a = p, b = p;
        if (g.selUnit == 1) wordAt(g.d->doc, p, a, b);
        else {
            a = lineStartAt(p, false);
            b = lineStartAt(p, true);
        }
        if (a < g.selOrigA) {  // before what was taken first: it is held from its end
            g.d->anchor = g.selOrigB;
            g.d->caret = a;
        } else {
            g.d->anchor = g.selOrigA;
            g.d->caret = std::max(b, g.selOrigB);
        }
    }
    g.d->wantCol = -1;
    g.caretOn = true;
    refresh(false);
}

// Dragging the selection: where it would land follows the mouse.
void dndTo(int x, int y, bool scroll = true) {
    if (scroll) dragScroll(x, y);
    g.dndAt = posFromPoint(x, y);
    refresh(false);
}

// The selection was dropped at g.dndAt: moved there (copied, with Ctrl), as one step to undo.
void dndDrop(bool copy) {
    const u64 a = selMin(), b = selMax(), at = g.dndAt;
    if (a == b || (at >= a && at <= b && !copy)) return;  // onto itself: nothing
    const std::string t = g.d->doc.text(a, b - a);
    const u64 n = t.size();
    g.d->doc.beginGroup();
    u64 to = at;
    if (copy) {
        g.d->doc.insert(at, (const u8*)t.data(), n);
    } else if (at > b) {
        g.d->doc.insert(at, (const u8*)t.data(), n);
        g.d->doc.erase(a, n);
        to = at - n;
    } else {
        g.d->doc.erase(a, n);
        g.d->doc.insert(at, (const u8*)t.data(), n);
    }
    g.d->doc.endGroup();
    g.d->doc.breakCoalesce();
    g.d->anchor = to;  // what was dropped stays selected
    g.d->caret = to + n;
    g.d->wantCol = -1;
    refresh(true);
}

// The view of the file being edited (g.d in g.view).
LRESULT CALLBACK viewProcActive(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {
    switch (msg) {
    case WM_ERASEBKGND: return 1;
    case WM_PAINT: paintView(hwnd); return 0;
    case WM_SIZE:
        if (g.view) refresh(false);
        return 0;
    case WM_SETFOCUS: {
        g.focused = true;
        g.caretOn = true;
        UINT t = GetCaretBlinkTime();
        if (t != INFINITE && t != 0) SetTimer(hwnd, kTimerBlink, t, nullptr);
        InvalidateRect(hwnd, nullptr, FALSE);
        return 0;
    }
    case WM_KILLFOCUS:
        g.focused = false;
        KillTimer(hwnd, kTimerBlink);
        InvalidateRect(hwnd, nullptr, FALSE);
        return 0;
    case WM_TIMER:
        if (wp == kTimerBlink) {
            g.caretOn = !g.caretOn;
            InvalidateRect(hwnd, nullptr, FALSE);
        } else if (wp == kTimerDrag && (g.selecting || g.dndOn)) {  // the mouse held past an edge: the view goes on scrolling
            POINT pt;
            GetCursorPos(&pt);
            ScreenToClient(hwnd, &pt);
            const int right = g.gutterPx + g.visCols * g.cw;
            if (pt.y < 0 || pt.y >= g.visRows * g.ch || (!g.wrap && (pt.x < g.gutterPx || pt.x > right))) {
                if (g.dndOn) dndTo(pt.x, pt.y);
                else dragTo(pt.x, pt.y);
            }
        }
        return 0;
    case WM_KEYDOWN: onKeyDown(wp); return 0;
    case WM_CHAR: onChar((wchar_t)wp); return 0;
    case WM_IME_STARTCOMPOSITION:
    case WM_IME_COMPOSITION:
        // Typing through an input method (Chinese, Japanese, Korean ...): what is being composed shows
        // at the caret, in the editor's font, and the list of candidates under it. (The caret is the
        // view's own drawing, not Windows' caret, so the input method has to be told where it is.)
        if (HIMC imc = ImmGetContext(hwnd)) {
            POINT pt = caretPoint();
            pt.y -= g.ch;  // (caretPoint gives the bottom of its row)
            COMPOSITIONFORM cf = {};
            cf.dwStyle = CFS_POINT;
            cf.ptCurrentPos = pt;
            ImmSetCompositionWindow(imc, &cf);
            CANDIDATEFORM cand = {};
            cand.dwStyle = CFS_CANDIDATEPOS;
            cand.ptCurrentPos = {pt.x, pt.y + g.ch};
            ImmSetCandidateWindow(imc, &cand);
            LOGFONTW lf = {};
            if (GetObjectW(g.font, sizeof(lf), &lf)) ImmSetCompositionFontW(imc, &lf);
            ImmReleaseContext(hwnd, imc);
        }
        return DefWindowProcW(hwnd, msg, wp, lp);
    case WM_LBUTTONDOWN: {
        const int mx = GET_X_LPARAM(lp), my = GET_Y_LPARAM(lp);
        if (mmHit(mx, my)) {  // the minimap scrolls; the caret and the focus stay where they are
            mmMouseDown(hwnd, mx, my);
            return 0;
        }
        SetFocus(hwnd);
        const bool alt = GetKeyState(VK_MENU) < 0;
        u64 p = posFromPoint(mx, my);
        if (alt && (wp & MK_CONTROL)) {  // Ctrl+Alt+click: one more caret
            g.altClicked = true;
            addCaretAt(p);
            return 0;
        }
        if (alt) {  // Alt+drag: column selection
            u64 line;
            int col;
            g.altClicked = true;
            if (boxPoint(mx, my, line, col)) {
                g.boxL0 = g.boxL1 = line;
                g.boxC0 = g.boxC1 = col;
                g.boxDrag = true;
                SetCapture(hwnd);
                boxRebuild();
                refresh(false);
            }
            return 0;
        }
        const bool shift = (wp & MK_SHIFT) != 0;
        // A click soon after a double click, near it: a triple click (the line).
        const bool triple = GetTickCount64() - g.dblAt <= GetDoubleClickTime() &&
                            std::abs(mx - g.dblPt.x) <= GetSystemMetrics(SM_CXDOUBLECLK) &&
                            std::abs(my - g.dblPt.y) <= GetSystemMetrics(SM_CYDOUBLECLK);
        g.dblAt = 0;
        // In the selection (not on its edges): it may be dragged; a click without moving puts the caret there.
        if (!shift && !triple && hasSel() && !multi() && p > selMin() && p < selMax() && mx >= g.gutterPx) {
            g.dndPending = true;
            g.dndOn = false;
            g.dndDown = {mx, my};
            g.dndAt = p;
            SetCapture(hwnd);
            return 0;
        }
        clearExtras();
        g.selecting = true;
        SetCapture(hwnd);
        SetTimer(hwnd, kTimerDrag, 50, nullptr);
        if (triple || mx < g.gutterPx) {  // a triple click, or the line numbers: whole lines
            g.selUnit = 2;
            const u64 a = lineStartAt(p, false), b = lineStartAt(p, true);
            if (shift && mx < g.gutterPx) {  // Shift on the numbers: from the selection's start to this line
                g.selOrigA = g.selOrigB = g.d->anchor;
            } else {
                g.selOrigA = a;
                g.selOrigB = b;
                g.d->anchor = a;
                g.d->caret = b;
            }
            g.d->doc.breakCoalesce();
            dragTo(mx, my, false);
            return 0;
        }
        g.selUnit = 0;
        moveCaret(p, shift);
        return 0;
    }
    case WM_MBUTTONDOWN: {  // the middle button dragged: a column selection, as in VS Code (Alt + drag does the same)
        const int mx = GET_X_LPARAM(lp), my = GET_Y_LPARAM(lp);
        if (mmHit(mx, my)) return 0;
        SetFocus(hwnd);
        u64 line;
        int col;
        if (boxPoint(mx, my, line, col)) {
            g.boxL0 = g.boxL1 = line;
            g.boxC0 = g.boxC1 = col;
            g.boxDrag = true;
            SetCapture(hwnd);
            boxRebuild();
            refresh(false);
        }
        return 0;
    }
    case WM_MBUTTONUP:
        if (g.boxDrag) {
            g.boxDrag = false;
            ReleaseCapture();
        }
        return 0;
    case WM_RBUTTONDOWN: {
        if (mmHit(GET_X_LPARAM(lp), GET_Y_LPARAM(lp))) return 0;
        // A right click outside the selection moves the caret there first.
        SetFocus(hwnd);
        u64 p = posFromPoint(GET_X_LPARAM(lp), GET_Y_LPARAM(lp));
        if (!(hasSel() && p >= selMin() && p <= selMax())) moveCaret(p, false);
        return 0;
    }
    case WM_CONTEXTMENU: {
        POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
        if (pt.x == -1 && pt.y == -1) {  // Shift+F10 / menu key: at the caret
            pt = caretPoint();
            ClientToScreen(hwnd, &pt);
        } else {
            POINT cp = pt;
            ScreenToClient(hwnd, &cp);
            if (mmHit(cp.x, cp.y)) {
                showMinimapMenu(pt);
                return 0;
            }
        }
        showEditorMenu(pt);
        return 0;
    }
    case WM_SETCURSOR:
        if (LOWORD(lp) == HTCLIENT) {
            POINT pt;
            GetCursorPos(&pt);
            ScreenToClient(hwnd, &pt);
            if (g_mm.drag || mmHit(pt.x, pt.y)) {
                SetCursor(LoadCursorW(nullptr, IDC_ARROW));
                return TRUE;
            }
        }
        return DefWindowProcW(hwnd, msg, wp, lp);
    case WM_MOUSELEAVE:
        if (g_mm.hover) {
            g_mm.hover = g_mm.overSlider = false;
            mmInvalidate();
        }
        return 0;
    case WM_LBUTTONDBLCLK: {
        if (mmHit(GET_X_LPARAM(lp), GET_Y_LPARAM(lp))) {  // the second click of a double click is just a click
            mmMouseDown(hwnd, GET_X_LPARAM(lp), GET_Y_LPARAM(lp));
            return 0;
        }
        clearExtras();
        const int mx = GET_X_LPARAM(lp), my = GET_Y_LPARAM(lp);
        g.dblAt = GetTickCount64();
        g.dblPt = {mx, my};
        if (mx < g.gutterPx) {  // on the line numbers: as a click there (the line)
            SendMessageW(hwnd, WM_LBUTTONDOWN, wp, lp);
            g.dblAt = 0;
            return 0;
        }
        u64 p = posFromPoint(mx, my);
        u64 a, b;
        wordAt(g.d->doc, p, a, b);
        g.d->anchor = a;
        g.d->caret = b;
        g.d->doc.breakCoalesce();
        // Held and dragged, it goes on by whole words.
        g.selUnit = 1;
        g.selOrigA = a;
        g.selOrigB = b;
        g.selecting = true;
        SetCapture(hwnd);
        SetTimer(hwnd, kTimerDrag, 50, nullptr);
        refresh(false);
        return 0;
    }
    case WM_MOUSEMOVE:
        if (g_mm.drag) {
            mmDragTo(GET_X_LPARAM(lp), GET_Y_LPARAM(lp));
            return 0;
        }
        mmTrackHover(hwnd, GET_X_LPARAM(lp), GET_Y_LPARAM(lp));
        if (g.boxDrag && (wp & (MK_LBUTTON | MK_MBUTTON))) {
            u64 line;
            int col;
            const int my = GET_Y_LPARAM(lp);
            if (my < 0 || my >= g.visRows * g.ch) {  // past the top or bottom: scroll along
                scrollRows(my < 0 ? -1 : 1);
                relayout();
            }
            if (boxPoint(GET_X_LPARAM(lp), GET_Y_LPARAM(lp), line, col) && (line != g.boxL1 || col != g.boxC1)) {
                g.boxL1 = line;
                g.boxC1 = col;
                boxRebuild();
                refresh(false);
            }
            return 0;
        }
        if (g.dndPending && (wp & MK_LBUTTON)) {
            const int mx = GET_X_LPARAM(lp), my = GET_Y_LPARAM(lp);
            if (!g.dndOn && (std::abs(mx - g.dndDown.x) > GetSystemMetrics(SM_CXDRAG) || std::abs(my - g.dndDown.y) > GetSystemMetrics(SM_CYDRAG))) {
                g.dndOn = true;
                SetTimer(hwnd, kTimerDrag, 50, nullptr);
            }
            if (g.dndOn) dndTo(mx, my);
            return 0;
        }
        if (g.selecting && (wp & MK_LBUTTON)) dragTo(GET_X_LPARAM(lp), GET_Y_LPARAM(lp));
        return 0;
    case WM_SYSKEYUP:
        // Releasing Alt after Alt+click must not open the menu bar.
        if (wp == VK_MENU && g.altClicked) {
            g.altClicked = false;
            return 0;
        }
        return DefWindowProcW(hwnd, msg, wp, lp);
    case WM_SYSKEYDOWN:
        if (wp != VK_MENU) g.altClicked = false;
        return DefWindowProcW(hwnd, msg, wp, lp);
    case WM_LBUTTONUP:
    case WM_CAPTURECHANGED:
        if (g_mm.drag) {
            mmEndDrag(msg == WM_LBUTTONUP);
            return 0;
        }
        if (g.boxDrag) {
            g.boxDrag = false;
            if (msg == WM_LBUTTONUP) ReleaseCapture();
        }
        if (g.dndPending) {
            const bool on = g.dndOn;
            g.dndPending = g.dndOn = false;
            KillTimer(hwnd, kTimerDrag);
            if (msg == WM_LBUTTONUP) {
                ReleaseCapture();
                if (on) dndDrop(GetKeyState(VK_CONTROL) < 0);
                else moveCaret(posFromPoint(GET_X_LPARAM(lp), GET_Y_LPARAM(lp)), false);  // a click in the selection
            }
            refresh(false);
            return 0;
        }
        if (g.selecting) {
            g.selecting = false;
            g.selUnit = 0;
            KillTimer(hwnd, kTimerDrag);
            if (msg == WM_LBUTTONUP) ReleaseCapture();
        }
        return 0;
    case WM_MOUSEHWHEEL:  // tilting the wheel, or two fingers sideways on a touchpad
        if (!g.wrap) {
            g.hwheelAcc += GET_WHEEL_DELTA_WPARAM(wp);
            const int cols = g.hwheelAcc * 6 / WHEEL_DELTA;  // (six columns a notch)
            if (cols) {
                g.hwheelAcc -= cols * WHEEL_DELTA / 6;
                g.d->hcol = std::max(0, g.d->hcol + cols);
                refresh(false);
            }
        }
        return 0;
    case WM_MOUSEWHEEL: {
        if (GET_KEYSTATE_WPARAM(wp) & MK_CONTROL) {  // zoom, a step a whole notch (a touchpad's parts of one add up)
            g.zoomAcc += GET_WHEEL_DELTA_WPARAM(wp);
            const int steps = g.zoomAcc / WHEEL_DELTA;
            if (steps) {
                g.zoomAcc -= steps * WHEEL_DELTA;
                setZoom(g.fontPt + steps);
            }
            return 0;
        }
        if (GET_KEYSTATE_WPARAM(wp) & MK_SHIFT) {  // Shift + wheel: sideways, as in VS Code
            return SendMessageW(hwnd, WM_MOUSEHWHEEL, MAKEWPARAM(0, (WORD)(short)-GET_WHEEL_DELTA_WPARAM(wp)), lp);
        }
        g.wheelAcc += GET_WHEEL_DELTA_WPARAM(wp);
        UINT lines = 3;
        SystemParametersInfoW(SPI_GETWHEELSCROLLLINES, 0, &lines, 0);
        if (lines == WHEEL_PAGESCROLL || lines > 100) lines = (UINT)std::max(1, g.visRows - 1);
        if (GetKeyState(VK_MENU) < 0) {  // Alt + wheel: five times as fast (VS Code's fast scroll)
            lines *= 5;
            g.altClicked = true;  // (letting go of Alt then does not open the menu bar)
        }
        // Accumulate, so fractional notches from precision touchpads add up.
        int rowsToScroll = (g.wheelAcc * (int)lines) / WHEEL_DELTA;
        if (rowsToScroll != 0) {
            g.wheelAcc -= rowsToScroll * WHEEL_DELTA / (int)lines;
            scrollRows(-rowsToScroll);
            refresh(false);
            if (g.selecting || g.dndOn) {  // selecting while it scrolls: the selection follows the mouse
                POINT pt;
                GetCursorPos(&pt);
                ScreenToClient(hwnd, &pt);
                relayout();
                if (g.dndOn) dndTo(pt.x, pt.y, false);
                else dragTo(pt.x, pt.y, false);
            }
        }
        return 0;
    }
    case WM_VSCROLL: {
        switch (LOWORD(wp)) {
        case SB_LINEUP: scrollRows(-1); break;
        case SB_LINEDOWN: scrollRows(1); break;
        case SB_PAGEUP: scrollRows(-std::max(1, g.visRows - 1)); break;
        case SB_PAGEDOWN: scrollRows(std::max(1, g.visRows - 1)); break;
        case SB_TOP:
            g.d->top = 0;
            g.d->topFill = 1 << 30;  // clamped to the fillers above line 1
            break;
        case SB_BOTTOM:
            if (alignOn() && g.d->doc.linesKnown()) setTopRow(alignedTotal() > (u64)g.visRows ? alignedTotal() - g.visRows : 0);
            else g.d->top = g.d->doc.size();
            break;
        case SB_THUMBTRACK:
        case SB_THUMBPOSITION: {
            SCROLLINFO si = {};
            si.cbSize = sizeof(si);
            si.fMask = SIF_TRACKPOS;
            GetScrollInfo(hwnd, SB_VERT, &si);
            if (alignOn() && g.d->doc.linesKnown()) {
                setTopRow((u64)(unsigned)si.nTrackPos);
                break;
            }
            u64 off = (u64)(unsigned)si.nTrackPos << g.vshift;
            g.d->top = std::min(off, g.d->doc.size());
            g.d->topFill = 0;
            break;
        }
        default: return 0;
        }
        refresh(false);
        return 0;
    }
    case WM_HSCROLL: {
        if (g.wrap) return 0;
        switch (LOWORD(wp)) {
        case SB_LINELEFT: g.d->hcol -= 4; break;
        case SB_LINERIGHT: g.d->hcol += 4; break;
        case SB_PAGELEFT: g.d->hcol -= std::max(1, g.visCols - 4); break;
        case SB_PAGERIGHT: g.d->hcol += std::max(1, g.visCols - 4); break;
        case SB_THUMBTRACK:
        case SB_THUMBPOSITION: {
            SCROLLINFO si = {};
            si.cbSize = sizeof(si);
            si.fMask = SIF_TRACKPOS;
            GetScrollInfo(hwnd, SB_HORZ, &si);
            g.d->hcol = si.nTrackPos;
            break;
        }
        default: return 0;
        }
        if (g.d->hcol < 0) g.d->hcol = 0;
        refresh(false);
        return 0;
    }
    }
    return DefWindowProcW(hwnd, msg, wp, lp);
}

// Every open file has a view. The one of the file being edited works as
// above. Another one that is on screen (the tab in front of another group)
// is only painted, until it is used: then its file becomes the one being
// edited, and the message goes on as for that.
LRESULT CALLBACK viewProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {
    DocState* own = (DocState*)GetWindowLongPtrW(hwnd, GWLP_USERDATA);
    if (!own) return DefWindowProcW(hwnd, msg, wp, lp);  // being made, or going away
    if (own != g.d || hwnd != g.view) {
        switch (msg) {
        case WM_ERASEBKGND: return 1;
        case WM_PAINT: paintPassive(own); return 0;
        case WM_KILLFOCUS:
        case WM_TIMER:  // what it started while it was the one edited
            KillTimer(hwnd, kTimerBlink);
            KillTimer(hwnd, kTimerDrag);
            return 0;
        case WM_MOUSEWHEEL:
            if (!(GET_KEYSTATE_WPARAM(wp) & MK_CONTROL)) {  // scrolls without becoming the file being edited
                passiveWheel(own, GET_WHEEL_DELTA_WPARAM(wp));
                return 0;
            }
            [[fallthrough]];
        case WM_LBUTTONDOWN:
        case WM_LBUTTONDBLCLK:
        case WM_RBUTTONDOWN:
        case WM_MBUTTONDOWN:
        case WM_VSCROLL:
        case WM_HSCROLL:
        case WM_SETFOCUS:
        case WM_KEYDOWN:
        case WM_CHAR:
        case WM_CONTEXTMENU: {
            const int i = tabIndex(own);
            if (i < 0) return 0;
            activateTab(i);
            if (own != g.d || hwnd != g.view) return 0;  // refused: something is still running in the file in front
            break;
        }
        default: return DefWindowProcW(hwnd, msg, wp, lp);
        }
    }
    return viewProcActive(hwnd, msg, wp, lp);
}

// ====================================================================== title bar
//
// Our own, as in Visual Studio: icon, the menus, the file name and the window
// buttons in one strip at the top. Windows still provides the frame (resize
// borders, shadow, snapping): WM_NCCALCSIZE gives the caption area to the
// client, and WM_NCHITTEST tells Windows which parts of it act as caption,
// buttons or resize edge.

int titleH() { return std::max(MulDiv(32, g.dpi, 96), stripH()); }  // follows the UI font

int frameBorder(HWND hwnd) {
    const UINT dpi = GetDpiForWindow(hwnd);
    return GetSystemMetricsForDpi(SM_CXFRAME, dpi) + GetSystemMetricsForDpi(SM_CXPADDEDBORDER, dpi);
}

struct TitleBar {
    std::vector<RECT> menus;  // top-level menu names
    RECT icon{}, minB{}, maxB{}, closeB{};
    int menuHover = -1, menuOpen = -1, menuNext = -1;
    bool menuInTop = true, menuSelPopup = false, menuKeys = false;
    int capHot = 0, capPress = 0;  // HTMINBUTTON / HTMAXBUTTON / HTCLOSE
    bool active = true;
    HICON smallIcon = nullptr;
    int iconDpi = 0;
};
TitleBar g_tb;

std::wstring menuName(int i) {
    wchar_t b[64] = {};
    GetMenuStringW(g.menu, (UINT)i, b, 64, MF_BYPOSITION);
    return b;
}

void layoutTitle() {
    RECT rc;
    GetClientRect(g.frame, &rc);
    const int H = titleH(), bw = MulDiv(46, g.dpi, 96), pad = MulDiv(8, g.dpi, 96);
    g_tb.closeB = {rc.right - bw, 0, rc.right, H};
    g_tb.maxB = {rc.right - 2 * bw, 0, rc.right - bw, H};
    g_tb.minB = {rc.right - 3 * bw, 0, rc.right - 2 * bw, H};
    g_tb.icon = {0, 0, H + MulDiv(4, g.dpi, 96), H};
    const int n = g.menu ? GetMenuItemCount(g.menu) : 0;
    g_tb.menus.assign((size_t)std::max(0, n), RECT{});
    HDC dc = GetDC(g.frame);
    HGDIOBJ of = SelectObject(dc, g.uiFont);
    int x = g_tb.icon.right;
    for (int i = 0; i < n; i++) {
        std::wstring t = menuName(i);
        RECT m = {0, 0, 0, 0};
        DrawTextW(dc, t.c_str(), (int)t.size(), &m, DT_CALCRECT | DT_SINGLELINE);
        const int w = m.right + 2 * pad;
        g_tb.menus[(size_t)i] = {x, 0, x + w, H};
        x += w;
    }
    SelectObject(dc, of);
    ReleaseDC(g.frame, dc);
}

int menuAt(POINT pt) {
    for (size_t i = 0; i < g_tb.menus.size(); i++)
        if (PtInRect(&g_tb.menus[i], pt)) return (int)i;
    return -1;
}

void invalidateTitle() {
    if (!g.frame) return;
    RECT r = {0, 0, 32767, titleH()};
    InvalidateRect(g.frame, &r, FALSE);
}

void line(HDC dc, int x0, int y0, int x1, int y1) {
    MoveToEx(dc, x0, y0, nullptr);
    LineTo(dc, x1, y1);
}

void paintTitle(HDC dc) {
    layoutTitle();
    RECT rc;
    GetClientRect(g.frame, &rc);
    const int H = titleH();
    const COLORREF face = g.pal.face;
    const COLORREF text = g_tb.active ? g.pal.faceText : g.pal.faceDim;
    fillRect(dc, 0, 0, rc.right, H, face);

    // The app's icon.
    if (!g_tb.smallIcon || g_tb.iconDpi != g.dpi) {
        if (g_tb.smallIcon) DestroyIcon(g_tb.smallIcon);
        const int sz = MulDiv(16, g.dpi, 96);
        g_tb.smallIcon = nullptr;
        LoadIconWithScaleDown(g.inst, MAKEINTRESOURCEW(IDI_APP), sz, sz, &g_tb.smallIcon);
        g_tb.iconDpi = g.dpi;
    }
    if (g_tb.smallIcon) {
        const int sz = MulDiv(16, g.dpi, 96);
        DrawIconEx(dc, (g_tb.icon.right - sz) / 2, (H - sz) / 2, g_tb.smallIcon, sz, sz, 0, nullptr, DI_NORMAL);
    }

    // Menus.
    HGDIOBJ of = SelectObject(dc, g.uiFont);
    SetBkMode(dc, TRANSPARENT);
    for (size_t i = 0; i < g_tb.menus.size(); i++) {
        RECT r = g_tb.menus[i];
        const bool open = (int)i == g_tb.menuOpen, hot = (int)i == g_tb.menuHover;
        if (open || hot) fillRect(dc, r.left, r.top + MulDiv(4, g.dpi, 96), r.right, r.bottom - MulDiv(4, g.dpi, 96), g.pal.hot);
        SetTextColor(dc, open || hot ? g.pal.faceText : text);
        std::wstring t = menuName((int)i);
        DrawTextW(dc, t.c_str(), (int)t.size(), &r, DT_CENTER | DT_VCENTER | DT_SINGLELINE | (g_tb.menuKeys ? 0 : DT_HIDEPREFIX));
    }

    // File name and app, centred on the window if there is room.
    {
        const int pad = MulDiv(16, g.dpi, 96);
        const int l = (g_tb.menus.empty() ? g_tb.icon.right : g_tb.menus.back().right) + pad, r = g_tb.minB.left - pad;
        if (r > l) {
            SIZE sz = {};
            GetTextExtentPoint32W(dc, g.title.c_str(), (int)g.title.size(), &sz);
            int x = (int)(rc.right - sz.cx) / 2;
            x = std::clamp(x, l, std::max(l, r - (int)sz.cx));
            RECT tr = {x, 0, r, H};
            SetTextColor(dc, g_tb.active ? g.pal.faceDim : g.pal.faceFaint);
            DrawTextW(dc, g.title.c_str(), (int)g.title.size(), &tr, DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX | DT_END_ELLIPSIS);
        }
    }

    // Window buttons: minimise, maximise / restore, close.
    const int g1 = std::max(1, MulDiv(1, g.dpi, 96)), gs = MulDiv(10, g.dpi, 96);
    auto button = [&](const RECT& r, int code) {
        const bool hot = g_tb.capHot == code, down = hot && g_tb.capPress == code;
        COLORREF bg = face, fg = text;
        if (code == HTCLOSE && hot) {
            bg = down ? RGB(241, 112, 122) : RGB(232, 17, 35);
            fg = RGB(255, 255, 255);
        } else if (hot) {
            bg = down ? g.pal.pressed : g.pal.hot;
        }
        fillRect(dc, r.left, r.top, r.right, r.bottom, bg);
        HPEN pen = CreatePen(PS_SOLID, g1, fg);
        HGDIOBJ op = SelectObject(dc, pen);
        HGDIOBJ ob = SelectObject(dc, GetStockObject(NULL_BRUSH));
        const int cx = (r.left + r.right) / 2, cy = (r.top + r.bottom) / 2, x0 = cx - gs / 2, y0 = cy - gs / 2;
        if (code == HTMINBUTTON) {
            line(dc, x0, cy, x0 + gs, cy);
        } else if (code == HTMAXBUTTON) {
            if (IsZoomed(g.frame)) {  // restore: two squares
                const int k = MulDiv(2, g.dpi, 96);
                Rectangle(dc, x0, y0 + k, x0 + gs - k, y0 + gs);
                line(dc, x0 + k, y0 + k, x0 + k, y0);
                line(dc, x0 + k, y0, x0 + gs, y0);
                line(dc, x0 + gs - g1, y0, x0 + gs - g1, y0 + gs - k);
                line(dc, x0 + gs - g1, y0 + gs - k, x0 + gs - k, y0 + gs - k);
            } else {
                Rectangle(dc, x0, y0, x0 + gs, y0 + gs);
            }
        } else {
            line(dc, x0, y0, x0 + gs + 1, y0 + gs + 1);
            line(dc, x0 + gs, y0, x0 - 1, y0 + gs + 1);
        }
        SelectObject(dc, ob);
        SelectObject(dc, op);
        DeleteObject(pen);
    };
    button(g_tb.minB, HTMINBUTTON);
    button(g_tb.maxB, HTMAXBUTTON);
    button(g_tb.closeB, HTCLOSE);
    SelectObject(dc, of);
}

// ---- menus dropping down from the title bar

void openMenu(int i, bool keyboard) {
    if (!g.menu) return;
    const int n = GetMenuItemCount(g.menu);
    g_tb.menuKeys = keyboard;
    while (i >= 0 && i < n && i < (int)g_tb.menus.size()) {
        g_tb.menuOpen = i;
        g_tb.menuNext = -1;
        g_tb.menuInTop = true;
        g_tb.menuSelPopup = false;
        g_tb.menuHover = -1;
        invalidateTitle();
        UpdateWindow(g.frame);
        RECT r = g_tb.menus[(size_t)i];
        MapWindowPoints(g.frame, nullptr, (POINT*)&r, 2);
        TPMPARAMS tp = {sizeof(tp)};
        tp.rcExclude = r;
        (void)tp;
        // The app's own menu (themeTrackMenu): under the name, Left / Right and sliding along the bar go to the next one.
        MenuTrack t;
        t.owner = g.frame;
        t.at = {r.left, r.bottom};
        t.exclude = r;
        t.keyboard = g_tb.menuKeys;
        t.font = g.uiFont;
        t.barIndex = i;
        t.barCount = std::min(n, (int)g_tb.menus.size());
        t.barAt = [](POINT s) {
            POINT pt = s;
            ScreenToClient(g.frame, &pt);
            return menuAt(pt);
        };
        const UINT cmd = themeTrackMenu(GetSubMenu(g.menu, i), t, g.pal);
        if (cmd) {
            g_tb.menuOpen = -1;
            g_tb.menuKeys = false;
            invalidateTitle();
            SendMessageW(g.frame, WM_COMMAND, MAKEWPARAM(cmd, 0), 0);
            return;
        }
        g_tb.menuNext = t.next;
        if (t.nextByKeys) g_tb.menuKeys = true;
        else if (t.next >= 0) g_tb.menuKeys = false;
        i = g_tb.menuNext;
    }
    g_tb.menuOpen = -1;
    g_tb.menuKeys = false;
    invalidateTitle();
}

// Alt+letter: the menu with that underlined letter. Alt alone or F10: the first.
bool openMenuByKey(wchar_t ch) {
    if (!ch) {
        openMenu(0, true);
        return true;
    }
    for (size_t i = 0; i < g_tb.menus.size(); i++) {
        std::wstring t = menuName((int)i);
        size_t k = t.find(L'&');
        if (k != std::wstring::npos && k + 1 < t.size() && towlower(t[k + 1]) == towlower(ch)) {
            openMenu((int)i, true);
            return true;
        }
    }
    return false;
}

// Frame messages for the title bar; true when handled.
bool titleMessage(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp, LRESULT& out) {
    if (!g.frame && msg != WM_NCCALCSIZE) return false;  // still being created
    switch (msg) {
    case WM_NCCALCSIZE:
        if (wp) {
            // The client area takes the caption; the other three borders stay
            // for resizing. Maximised, Windows puts the border off screen.
            RECT& r = ((NCCALCSIZE_PARAMS*)lp)->rgrc[0];
            const int b = frameBorder(hwnd);
            r.left += b;
            r.right -= b;
            r.bottom -= b;
            if (IsZoomed(hwnd)) r.top += b;
            out = 0;
            return true;
        }
        return false;
    case WM_NCACTIVATE:
        g_tb.active = wp != 0;
        invalidateTitle();
        out = DefWindowProcW(hwnd, msg, wp, -1);  // -1: do not repaint the (hidden) caption
        return true;
    case WM_NCHITTEST: {
        LRESULT hit = DefWindowProcW(hwnd, msg, wp, lp);
        if (hit != HTCLIENT) {
            out = hit;
            return true;
        }
        POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
        ScreenToClient(hwnd, &pt);
        RECT rc;
        GetClientRect(hwnd, &rc);
        const int b = frameBorder(hwnd);
        if (!IsZoomed(hwnd) && pt.y < b) {
            out = pt.x < 2 * b ? HTTOPLEFT : pt.x >= rc.right - 2 * b ? HTTOPRIGHT : HTTOP;
            return true;
        }
        if (pt.y >= titleH()) {
            out = HTCLIENT;
            return true;
        }
        layoutTitle();
        if (PtInRect(&g_tb.closeB, pt)) out = HTCLOSE;
        else if (PtInRect(&g_tb.maxB, pt)) out = HTMAXBUTTON;  // also brings up Snap layouts on Windows 11
        else if (PtInRect(&g_tb.minB, pt)) out = HTMINBUTTON;
        else if (PtInRect(&g_tb.icon, pt)) out = HTSYSMENU;
        else if (menuAt(pt) >= 0) out = HTCLIENT;
        else out = HTCAPTION;
        return true;
    }
    case WM_NCMOUSEMOVE: {
        const int hot = wp == HTMINBUTTON || wp == HTMAXBUTTON || wp == HTCLOSE ? (int)wp : 0;
        if (hot != g_tb.capHot || g_tb.menuHover >= 0) {
            g_tb.capHot = hot;
            g_tb.menuHover = -1;
            invalidateTitle();
        }
        TRACKMOUSEEVENT tme = {sizeof(tme), TME_LEAVE | TME_NONCLIENT, hwnd, 0};
        TrackMouseEvent(&tme);
        if (!hot) return false;
        out = 0;
        return true;
    }
    case WM_NCMOUSELEAVE:
        if (g_tb.capHot || g_tb.capPress) {
            g_tb.capHot = g_tb.capPress = 0;
            invalidateTitle();
        }
        return false;
    case WM_NCLBUTTONDOWN:
    case WM_NCLBUTTONDBLCLK:
        if (wp == HTMINBUTTON || wp == HTMAXBUTTON || wp == HTCLOSE) {
            g_tb.capPress = (int)wp;
            invalidateTitle();
            out = 0;
            return true;
        }
        return false;
    case WM_NCLBUTTONUP:
        if (wp == HTMINBUTTON || wp == HTMAXBUTTON || wp == HTCLOSE) {
            const int pressed = g_tb.capPress;
            g_tb.capPress = 0;
            invalidateTitle();
            if (pressed == (int)wp) {
                const WPARAM cmd = wp == HTCLOSE ? SC_CLOSE : wp == HTMINBUTTON ? SC_MINIMIZE : IsZoomed(hwnd) ? SC_RESTORE : SC_MAXIMIZE;
                PostMessageW(hwnd, WM_SYSCOMMAND, cmd, 0);
            }
            out = 0;
            return true;
        }
        return false;
    case WM_MENUSELECT:
        if (g_tb.menuOpen >= 0) {
            g_tb.menuInTop = (HMENU)lp == GetSubMenu(g.menu, g_tb.menuOpen);
            g_tb.menuSelPopup = (HIWORD(wp) & MF_POPUP) != 0;
        }
        return false;
    case WM_SYSCOMMAND:
        if ((wp & 0xFFF0) == SC_KEYMENU && lp != ' ') {
            if (!openMenuByKey((wchar_t)lp)) MessageBeep(0);
            out = 0;
            return true;
        }
        return false;
    case WM_SIZE:
        invalidateTitle();  // the maximise button's shape, the centred title
        return false;
    }
    return false;
}

// ====================================================================== frame window

// ====================================================================== drawing with DirectX
//
// The app's windows are shown by the DirectX renderer (dxui.h): every frame is
// the whole window, built from the paint code of every window in it, which
// runs on a virtual device context (vgdi.h). A frame follows every message
// that is handled, so nothing on the screen is older than the state it shows.

void dxColors() {
    dxui::Colors c;
    c.back = g.pal.face;
    c.track = g.pal.bg;
    // The thin rounded thumb, in the greys it had before the palette became Visual Studio Code's.
    c.thumb = g.pal.dark ? RGB(92, 92, 92) : RGB(188, 188, 188);
    c.thumbHot = g.pal.dark ? RGB(140, 140, 140) : RGB(118, 118, 118);
    c.caret = g.pal.fg;
    c.inset = RGB(0, 0, 0);
    c.insetAlpha = g.pal.dark ? 0.45f : 0.12f;  // the shadows inside edges with more to scroll to
    dxui::colors(c);
}

// Drawn over everything in every frame: the files being dragged, beside the
// mouse, with an edge in the accent colour where they can be dropped.
void dxOverlay(HWND top, HDC dc) {
    const FileDrag& d = g_fd;
    if (!d.on) return;
    POINT pt;
    GetCursorPos(&pt);
    ScreenToClient(top, &pt);
    RECT cr;
    GetClientRect(top, &cr);
    if (!PtInRect(&cr, pt)) return;
    const size_t count = d.paths.empty() ? d.clFiles.size() : d.paths.size();
    if (!count) return;
    std::wstring text = count == 1 && !d.paths.empty() ? fileNameOf(d.paths[0]) : std::to_wstring(count) + (count == 1 ? L" file" : L" files");
    HGDIOBJ of = SelectObject(dc, g.uiFont);
    SIZE sz = {};
    GetTextExtentPoint32W(dc, text.c_str(), (int)text.size(), &sz);
    const int pad = MulDiv(8, g.dpi, 96), icon = d.paths.empty() ? 0 : fileIconPx();
    const int w = pad + (icon ? icon + pad / 2 : 0) + (int)sz.cx + pad, h = std::max((int)sz.cy, icon) + pad;
    int x = pt.x + MulDiv(16, g.dpi, 96), y = pt.y + MulDiv(18, g.dpi, 96);
    if (x + w > cr.right) x = std::max(0, (int)cr.right - w);
    if (y + h > cr.bottom) y = std::max(0, (int)pt.y - h - MulDiv(6, g.dpi, 96));
    fillRect(dc, x, y, x + w, y + h, d.target == FDROP_NONE ? g.pal.ctlBorder : g.pal.accent);
    fillRect(dc, x + 1, y + 1, x + w - 1, y + h - 1, g.pal.ctl);
    int tx = x + pad;
    if (icon) {
        const RECT ib = {tx, y + (h - icon) / 2, tx + icon, y + (h - icon) / 2 + icon};
        drawFileIcon(dc, ib, d.paths[0], ICON_NONE);
        tx += icon + pad / 2;
    }
    SetBkMode(dc, TRANSPARENT);
    SetTextColor(dc, g.pal.faceText);
    RECT tr = {tx, y, x + w - pad, y + h};
    DrawTextW(dc, text.c_str(), -1, &tr, DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX);
    SelectObject(dc, of);
}

// (Before the first window: each is taken over when it is first measured or painted.)
bool dxStart() {
    std::wstring err;
    if (dxui::start(&err)) {
        dxui::overlay(dxOverlay);
        dxui::moving(spinnersOn);
        return true;
    }
    MessageBoxW(nullptr, (L"JustNotepad draws with DirectX 11, and that could not be started.\n\n" + err).c_str(), L"JustNotepad",
                MB_OK | MB_ICONERROR);
    return false;
}

LRESULT CALLBACK frameProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {
    LRESULT handled = 0;
    if (shellMenuMessage(msg, wp, lp, handled)) return handled;
    if (titleMessage(hwnd, msg, wp, lp, handled)) return handled;
    switch (msg) {
    case WM_CREATE:
        g.frame = hwnd;
        g.dpi = (int)GetDpiForWindow(hwnd);
        makeFonts();
        // (No view here: every file gets its own when it is opened, see docAttach.)
        g.diffPane = CreateWindowExW(0, kDiffClass, L"", WS_CHILD, 0, 0, 0, 0, hwnd, nullptr, g.inst, nullptr);
        g.strip = CreateWindowExW(0, kStripClass, L"", WS_CHILD, 0, 0, 0, 0, hwnd, nullptr, g.inst, nullptr);
        g.diffHead = CreateWindowExW(0, kDiffHeadClass, L"", WS_CHILD, 0, 0, 0, 0, hwnd, nullptr, g.inst, nullptr);
        g.sideTree = CreateWindowExW(0, UI_TREE, L"",
                                     WS_CHILD | WS_TABSTOP | TVS_HASBUTTONS | TVS_LINESATROOT | TVS_FULLROWSELECT |
                                         TVS_SHOWSELALWAYS | TVS_EDITLABELS | TVS_INFOTIP,
                                     0, 0, 0, 0, hwnd, (HMENU)(INT_PTR)1, g.inst, nullptr);
        setupFindBar();
        setupDataBar();
        g.sideHex = CreateWindowExW(0, kHexClass, L"", WS_CHILD | WS_VSCROLL | WS_TABSTOP, 0, 0, 0, 0, hwnd, nullptr, g.inst, nullptr);
        g.sideCsv = CreateWindowExW(0, kCsvClass, L"", WS_CHILD | WS_VSCROLL | WS_HSCROLL | WS_TABSTOP | WS_CLIPCHILDREN, 0, 0, 0, 0,
                                    hwnd, nullptr, g.inst, nullptr);
        g.sideSplitter = CreateWindowExW(0, kSplitClass, L"", WS_CHILD, 0, 0, 0, 0, hwnd, nullptr, g.inst, nullptr);
        g.sidePreview = CreateWindowExW(0, kPreviewClass, L"", WS_CHILD | WS_VSCROLL, 0, 0, 0, 0, hwnd, nullptr, g.inst, nullptr);
        SetTimer(hwnd, kTimerDisk, 2000, nullptr);
        dockInit();
        return 0;
    case WM_ERASEBKGND: return 1;
    case WM_PAINT: paintStatus(hwnd); return 0;
    case WM_SIZE:
        // Minimized, the client area is 0 x 0: the panels keep their sizes
        // (squeezing the terminal to nothing would make its shell reflow).
        if (g.view && wp != SIZE_MINIMIZED) layoutFrame();
        return 0;
    case WM_ACTIVATE:  // where the keys were (a docked panel, the terminal, a search box): they go back there
        if (LOWORD(wp) == WA_INACTIVE) {
            HWND f = GetFocus();
            if (f && IsChild(hwnd, f)) SetPropW(hwnd, kScFocusProp, (HANDLE)f);
        }
        break;
    case WM_SETFOCUS: {
        HWND f = (HWND)GetPropW(hwnd, kScFocusProp);
        if (f && IsWindow(f) && IsChild(hwnd, f) && IsWindowVisible(f)) SetFocus(f);
        else if (g.view) SetFocus(g.view);
        return 0;
    }
    case WM_DPICHANGED: {
        g.dpi = HIWORD(wp);
        makeFonts();
        const RECT* r = (const RECT*)lp;
        SetWindowPos(hwnd, nullptr, r->left, r->top, r->right - r->left, r->bottom - r->top,
                     SWP_NOZORDER | SWP_NOACTIVATE);
        themeBars();
        scTheme();
        layoutFrame();
        refresh(false);
        return 0;
    }
    case WM_INITMENUPOPUP:
        if ((HMENU)wp == g.recentMenu) rebuildRecentMenu();
        if ((HMENU)wp == g.revMenu) rebuildRevisionMenu();
        if ((HMENU)wp == g.layoutMenu) rebuildLayoutMenu();
        updateMenu();
        return 0;
    case WM_SETCURSOR:
        if ((HWND)wp == hwnd && LOWORD(lp) == HTCLIENT) {
            POINT pt;
            GetCursorPos(&pt);
            ScreenToClient(hwnd, &pt);
            const int ds = D.dragSplit >= 0 ? D.dragSplit : dockSplitAt(pt);
            if (ds >= 0 && ds < (int)D.splits.size()) {
                SetCursor(LoadCursorW(nullptr, D.splits[(size_t)ds].vertical ? IDC_SIZEWE : IDC_SIZENS));
                return TRUE;
            }
            if (PtInRect(&g.sideSplitRect, pt) || g.dragSplit == 2) {
                SetCursor(LoadCursorW(nullptr, IDC_SIZEWE));
                return TRUE;
            }
        }
        return DefWindowProcW(hwnd, msg, wp, lp);
    case WM_MBUTTONUP: {
        POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
        int i = tabAt(pt, nullptr);
        if (i >= 0) closeTab(i);
        return 0;
    }
    case WM_RBUTTONUP: {
        // The tab row: a menu for the tab under the mouse, or for the row itself.
        POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
        if (pt.y >= titleH() && pt.y < titleH() + tabBarH()) {
            POINT sp = pt;
            ClientToScreen(hwnd, &sp);
            showTabMenu(tabAt(pt, nullptr), sp);
            return 0;
        }
        return DefWindowProcW(hwnd, msg, wp, lp);
    }
    case WM_MOUSEMOVE: {
        POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
        if (D.dragSplit >= 0) {  // moving a dock divider
            dockSplitDrag(pt);
            return 0;
        }
        if (g.dragSplit == 2) {  // moving the side divider
            RECT rc;
            GetClientRect(hwnd, &rc);
            if (rc.right > 0) g.sideSplit = std::clamp((double)(rc.right - pt.x - splitW() / 2) / rc.right, 0.1, 0.9);
            layoutFrame();
            UpdateWindow(hwnd);
            return 0;
        }
        // Menu names in the title bar light up under the mouse.
        const int mh = pt.y < titleH() ? menuAt(pt) : -1;
        if (mh != g_tb.menuHover || g_tb.capHot) {
            g_tb.menuHover = mh;
            g_tb.capHot = 0;
            invalidateTitle();
            TRACKMOUSEEVENT tm = {sizeof(tm), TME_LEAVE, hwnd, 0};
            TrackMouseEvent(&tm);
        }
        const bool listHot = PtInRect(&g.tabListRect, pt) != 0;
        if (listHot != g.tabListHot) {
            g.tabListHot = listHot;
            InvalidateRect(hwnd, &g.tabListRect, FALSE);
            TRACKMOUSEEVENT tl = {sizeof(tl), TME_LEAVE, hwnd, 0};
            TrackMouseEvent(&tl);
        }
        bool onX = false;
        int i = tabAt(pt, &onX);
        int x = onX ? i : -1;
        const int nav = 0;  // (the diff's header has its own window now)
        if (i != g.tabHover || x != g.tabCloseHover || nav != g.navHover) {
            g.tabHover = i;
            g.tabCloseHover = x;
            g.navHover = nav;
            RECT r = {0, 0, 32767, titleH() + tabBarH() + headerH()};
            InvalidateRect(hwnd, &r, FALSE);
            TRACKMOUSEEVENT tme = {sizeof(tme), TME_LEAVE, hwnd, 0};
            TrackMouseEvent(&tme);
        }
        return 0;
    }
    case WM_MOUSELEAVE:
        if (g.tabListHot) {
            g.tabListHot = false;
            InvalidateRect(hwnd, &g.tabListRect, FALSE);
        }
        if (g_tb.menuHover >= 0) {
            g_tb.menuHover = -1;
            invalidateTitle();
        }
        if (GetCapture() == hwnd) return 0;
        if (g.tabHover >= 0 || g.navHover) {
            g.tabHover = g.tabCloseHover = -1;
            g.navHover = 0;
            RECT r = {0, 0, 32767, titleH() + tabBarH() + headerH()};
            InvalidateRect(hwnd, &r, FALSE);
        }
        return 0;
    case WM_LBUTTONDOWN:
    case WM_LBUTTONDBLCLK: {
        POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
        if (const int ds = dockSplitAt(pt); ds >= 0 && msg == WM_LBUTTONDOWN) {
            D.dragSplit = ds;
            SetCapture(hwnd);
            return 0;
        }
        if (pt.y < titleH()) {
            const int j = menuAt(pt);
            if (j >= 0 && msg == WM_LBUTTONDOWN) openMenu(j, false);
            return 0;
        }
        if (PtInRect(&g.sideSplitRect, pt)) {
            if (msg == WM_LBUTTONDBLCLK) {  // double click: back to the usual width
                g.sideSplit = 0.42;
                layoutFrame();
                saveSettings();
            } else {
                g.dragSplit = 2;
                SetCapture(hwnd);
            }
            return 0;
        }
        if (msg == WM_LBUTTONDOWN && PtInRect(&g.tabListRect, pt)) {
            showTabList();
            return 0;
        }
        bool onX = false;
        int ti = tabAt(pt, &onX);
        if (ti >= 0 && !onX) {
            activateTab(ti);
            return 0;
        }
        // Buttons go in while held and act on release over the same button.
        if (ti >= 0 && onX) g.tabClosePress = ti;
        else {
            RECT cr;
            GetClientRect(hwnd, &cr);
            if (msg == WM_LBUTTONDOWN && pt.y >= cr.bottom - g.statusH) {  // status bar: encoding, line endings
                POINT sp = pt;
                ClientToScreen(hwnd, &sp);
                showEncodingMenu(sp);
                return 0;
            }
            SetFocus(g.view);
            return 0;
        }
        SetCapture(hwnd);
        RECT r = {0, 0, 32767, titleH() + tabBarH() + headerH()};
        InvalidateRect(hwnd, &r, FALSE);
        return 0;
    }
    case WM_LBUTTONUP: {
        if (GetCapture() != hwnd) return 0;
        if (D.dragSplit >= 0) {
            D.dragSplit = -1;
            ReleaseCapture();
            saveDock();
            SetFocus(g.view);
            return 0;
        }
        if (g.dragSplit == 2) {
            g.dragSplit = 0;
            ReleaseCapture();
            saveSettings();
            SetFocus(g.view);
            return 0;
        }
        POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
        const int closeTabIdx = g.tabClosePress, nav = g.navPress;
        g.tabClosePress = -1;
        g.navPress = 0;
        ReleaseCapture();
        bool onX = false;
        int ti = tabAt(pt, &onX);
        if (closeTabIdx >= 0 && ti == closeTabIdx && onX) closeTab(closeTabIdx);
        (void)nav;
        SetFocus(g.view);
        RECT r = {0, 0, 32767, titleH() + tabBarH() + headerH()};
        InvalidateRect(hwnd, &r, FALSE);
        return 0;
    }
    case WM_CAPTURECHANGED:
        D.dragSplit = -1;
        if (g.dragSplit == 2) g.dragSplit = 0;
        if (g.tabClosePress >= 0 || g.navPress) {
            g.tabClosePress = -1;
            g.navPress = 0;
            RECT r = {0, 0, 32767, titleH() + tabBarH() + headerH()};
            InvalidateRect(hwnd, &r, FALSE);
        }
        return 0;
    case WM_COMMAND:
        if (lp == 0 || HIWORD(wp) <= 1) onCommand(LOWORD(wp));
        return 0;
    case WM_DROPFILES: {
        HDROP drop = (HDROP)wp;
        wchar_t file[32768];
        std::vector<std::wstring> files;
        UINT n = DragQueryFileW(drop, 0xFFFFFFFF, nullptr, 0);
        for (UINT k = 0; k < n; k++)
            if (DragQueryFileW(drop, k, file, 32768)) files.push_back(file);
        DragFinish(drop);
        SetForegroundWindow(hwnd);
        fileDropFromOutside(files);
        return 0;
    }
    case WM_APP_INDEX:
        for (auto& t : g.tabs)
            if ((unsigned)wp == t->indexGen && t->index && t->index->ready()) {
                t->indexing = false;
                t->doc.indexReady();
                if (t.get() == g.d) {
                    KillTimer(hwnd, kTimerIndex);
                    refresh(false);
                }
            }
        return 0;
    case WM_APP_VCS: {
        const std::wstring unreached = ((VcsInfo*)lp)->connError;
        onVcsResult((unsigned)wp, (VcsInfo*)lp);
        if (g_vcsStateChanged || g_scRefreshAsked) clRefreshSoon();  // the file's state changed (or Refresh): the Changelists panel is behind
        g_scRefreshAsked = false;
        marksRefreshSoon();  // and the marks on the icons
        dockOpenLater();  // source-control panels of the layout that waited for this
        scFollowFile();   // the file's workspace is known now
        if (g_scWhenKnown && !g.d->vcsPending) {  // panels asked for meanwhile
            const unsigned m = g_scWhenKnown;
            g_scWhenKnown = 0;
            if (m & 1) cmdChangelistFiles();
            if (m & 2) cmdWorkspaceFiles();
            if ((m & 4) && g.d->vcs.kind != VcsKind::None && !g.diffOn) onCommand(IDM_DIFF);  // (asked from a file menu)
            if (m & 8) cmdHistory();
        }
        if (!unreached.empty()) p4Unreached(unreached);
        return 0;
    }
    case WM_APP_FILEMARKS: onFileMarks((MarksDone*)lp); return 0;
    case WM_APP_FILEDRAG: fileDragRun(); return 0;
    case WM_APP_HISTORY: onHistoryRead((HiDone*)lp); return 0;
    case WM_APP_SCRIPTS: onScriptsFound((ScriptsFound*)lp); return 0;
    case WM_APP_LATER: runLater(); return 0;
    case WM_APP_FVPQ: onFvProjectHits((FvPqDone*)lp); return 0;
    case WM_APP_COUNTERPART: onCounterpartFound((CounterpartFound*)lp); return 0;
    case WM_APP_PRINTED: {
        std::unique_ptr<std::wstring> why((std::wstring*)lp);
        if (why) msgBox(g.frame, why->c_str(), kAppName, MB_OK | MB_ICONWARNING);
        return 0;
    }
    case WM_APP_STARTPANELS: {
        // Right after the first frame: the panels of the layout open (each
        // shows a spinner until what it shows is read), the file stays in front.
        HWND keys = GetFocus();
        g_panelsPending = false;
        if (g_fvStartOn) toggleFolderView();
        dockApplyOpen(true);
        if (keys && IsWindow(keys) && IsWindowVisible(keys)) SetFocus(keys);
        else if (g.view) SetFocus(g.view);
        return 0;
    }
    case WM_APP_BLAME: onBlame((unsigned)wp, (Blame*)lp); return 0;
    case WM_COPYDATA:
        onOpenFromOtherCopy((const COPYDATASTRUCT*)lp);
        return TRUE;
    case WM_NOTIFY:
        if (((NMHDR*)lp)->hwndFrom == g.sideTree) return onTreeNotify((NMHDR*)lp);
        if (g_fv.tree && ((NMHDR*)lp)->hwndFrom == g_fv.tree) return onFolderNotify((NMHDR*)lp);
        if (g_scriptsTree() && ((NMHDR*)lp)->hwndFrom == g_scriptsTree()) return onScriptsNotify((NMHDR*)lp);
        return DefWindowProcW(hwnd, msg, wp, lp);
    case WM_APP_P4ASK: onP4Ask(); return 0;
    case WM_APP_DISKCHECK: checkDisk(IsWindowEnabled(hwnd) != 0); return 0;
    case WM_APP_FOLDER: fvActivate((size_t)wp, lp != 0, lp == 2); return 0;
    case WM_APP_FVINDEX: fvIndexReady((FileIndex*)lp); return 0;
    case WM_APP_PROJLIST: onProjList((ProjList*)lp); return 0;
    case WM_APP_PROJROOT: onProjRoot((ProjRoot*)lp); return 0;
    case WM_APP_PROJCHANGED: onProjChanged(); return 0;
    case WM_APP_TERM:
        if (wp == TERM_BUSY) {  // a command started or finished in some file's terminal: its tab shows it
            invalidateTabs();
            return 0;
        }
        if (wp == TERM_CLOSE || wp == TERM_TOGGLE) {
            if (g.termOn) {
                g.termOn = false;
                layoutFrame();
                SetFocus(g.view);
                refresh(false);
            }
        } else if (wp == TERM_RESIZE) {
            RECT rc;
            GetClientRect(hwnd, &rc);
            if (rc.bottom > 0) g.termSplit = std::clamp((double)(int)lp / rc.bottom, 0.08, 0.85);
            layoutFrame();
            UpdateWindow(hwnd);
        }
        return 0;
    case WM_ACTIVATEAPP:
        if (wp) PostMessageW(hwnd, WM_APP_DISKCHECK, 0, 0);
        if (wp) marksRefreshSoon();  // git / p4 may have been used elsewhere meanwhile
        if (wp) projOnActivate();
        return 0;
    case WM_APP_P4EDITED:
        onP4Edited((unsigned)wp, (RunResult*)lp);
        clRefreshSoon();
        return 0;
    case WM_UPDATE_STATUS:
        g.updatePct = (int)(INT_PTR)wp;
        updateStatus();
        return 0;
    case WM_UPDATE_DONE: {
        wchar_t* m = (wchar_t*)lp;
        if (m) {
            msgBox(hwnd, m, kAppName, MB_OK | (wp == UPDATE_FAILED ? MB_ICONWARNING : MB_ICONINFORMATION));
            Updater_FreeString(m);
        }
        Updater_Reset();
        return 0;
    }
    case WM_UPDATE_READY: onUpdateReady((wchar_t*)lp); return 0;
    case WM_TIMER:
        if (wp == kTimerSide) {
            KillTimer(hwnd, kTimerSide);
            updateSidePane();
            return 0;
        }
        if (wp == kTimerSession) {
            autosaveSession();
            dockNoteChange();  // (a change of the layout that did not come by here is noticed now)
            return 0;
        }
        if (wp == kTimerMarks) {
            KillTimer(hwnd, kTimerMarks);
            marksStart();
            return 0;
        }
        if (wp == kTimerDockSave) {
            if (g_dd.active) return 0;  // still being dragged: once it has landed
            KillTimer(hwnd, kTimerDockSave);
            saveDock();
            saveSession();  // (it knows which group every file is in)
            g_lastSessionStamp = sessionStamp();
            return 0;
        }
        if (wp == kTimerHl) {
            // Colouring far into a big file: carry on towards what is on screen.
            bool doneAll = true;
            if (hlOn() && g.d->doc.linesKnown()) {
                hlSync(g.d->doc, g.d->hl);
                const u64 need = std::min<u64>(g.d->doc.lineOf(g.d->top) + (u64)g.visRows, g.d->doc.newlineCount()) / kHlStep;
                doneAll = hlAdvance(g.d->doc, g.d->lang, g.d->hl, need, 12.0);
                if (doneAll && g.diffOn && g.d->baseDoc.linesKnown() && g.d->baseDoc.size()) {
                    hlSync(g.d->baseDoc, g.d->hlBase);
                    const u64 bneed = std::min<u64>(need, g.d->baseDoc.newlineCount() / kHlStep);
                    doneAll = hlAdvance(g.d->baseDoc, g.d->lang, g.d->hlBase, bneed, 12.0);
                }
            }
            if (doneAll) {
                KillTimer(hwnd, kTimerHl);
                InvalidateRect(g.view, nullptr, FALSE);
                if (g.diffOn && g.diffPane) InvalidateRect(g.diffPane, nullptr, FALSE);
            }
            return 0;
        }
        if (wp == kTimerBusy) {
            invalidateStatus();  // the throbber turns with kTimerSpin
            return 0;
        }
        if (wp == kTimerSpin) {
            spinTick();
            return 0;
        }
        if (wp == kTimerFvProgress) {
            if (g_fv.searching && !g_fv.proj && !indexCovers(g_fvIndex.get(), g_fv.root)) fvFilter();  // the count so far
            return 0;
        }
        if (wp == kTimerProj) {
            onProjTimer();
            return 0;
        }
        if (wp == kTimerFvSearch) {
            KillTimer(hwnd, kTimerFvSearch);
            fvStartSearch();
            return 0;
        }
        if (wp == kTimerDisk) {
            // Unsaved edits are only asked about while this window is in front.
            checkDisk(GetForegroundWindow() == hwnd && IsWindowEnabled(hwnd));
            return 0;
        }
        if (wp == kTimerIndex) {
            if (g.d->indexing) updateStatus();
            else KillTimer(hwnd, kTimerIndex);
        } else if (wp == kTimerDiff) {
            KillTimer(hwnd, kTimerDiff);
            recomputeDiff();
            relayout();
            InvalidateRect(g.view, nullptr, FALSE);
            if (g.diffOn) {
                InvalidateRect(g.diffPane, nullptr, FALSE);
                InvalidateRect(g.strip, nullptr, FALSE);
                RECT hd = {0, 0, 32767, titleH() + tabBarH() + headerH()};
                if (g.diffHead) InvalidateRect(g.diffHead, nullptr, FALSE);  // (the diff's header is its own window)
                InvalidateRect(hwnd, &hd, FALSE);
            }
            updateStatus();
        }
        return 0;
    case WM_CLOSE:
        if (busy()) {  // after the wait (it may be writing the file)
            g_busy.closeWanted = true;
            return 0;
        }
        // Nothing to ask: unsaved work is kept in the session (see saveSession).
        saveSession();
        saveSettings();
        scCloseAll();  // the source-control windows go with the editor
        DestroyWindow(hwnd);
        return 0;
    case WM_SETTINGCHANGE:
        // Windows light/dark switch, when following the system setting.
        if (g.themeMode == 0 && lp && lstrcmpiW((LPCWSTR)lp, L"ImmersiveColorSet") == 0) applyTheme();
        return DefWindowProcW(hwnd, msg, wp, lp);
    case WM_ENABLE:  // a dialog of ours opened or closed: the floating panels wait with us
        enableOurWindows(hwnd, wp != 0);
        break;
    case WM_DESTROY:
        scCloseAll();
        termShutdown();
        for (auto& t : g.tabs) t->index.reset();
        // The floating panels are windows of their own: they go with the editor.
        for (auto& r : D.floats) {
            HWND fw = r->host;
            r->host = nullptr;
            if (fw) {
                SetWindowLongPtrW(fw, GWLP_USERDATA, 0);
                DestroyWindow(fw);
            }
        }
        RemovePropW(hwnd, kScFocusProp);
        PostQuitMessage(0);
        return 0;
    }
    return DefWindowProcW(hwnd, msg, wp, lp);
}

}  // namespace

// One window: a second copy started with files (double-clicking a file, "Open
// with", the command line) hands them to the running window as tabs and quits.
const ULONG_PTR kCopyDataOpen = 0x4A4E4F50;  // "JNOP"

bool handToRunningCopy() {
    // The mutex closes the gap between "is one running?" and its window appearing.
    HANDLE mutex = CreateMutexW(nullptr, FALSE, L"Local\\JustNotepad.SingleWindow");
    const bool another = mutex && GetLastError() == ERROR_ALREADY_EXISTS;
    if (!another) return false;  // we are the first: keep the mutex for our lifetime
    HWND w = nullptr;
    for (int i = 0; i < 40 && !(w = FindWindowW(kFrameClass, nullptr)); i++) Sleep(50);
    if (!w) return false;
    // Full paths, so the other window does not depend on our working folder.
    std::wstring list;
    for (int i = 1; i < __argc; i++) {
        if (!__wargv[i][0]) continue;
        wchar_t full[32768];
        DWORD n = GetFullPathNameW(__wargv[i], 32768, full, nullptr);
        list += (n && n < 32768 ? full : __wargv[i]);
        list += L'\n';
    }
    DWORD pid = 0;
    GetWindowThreadProcessId(w, &pid);
    AllowSetForegroundWindow(pid);  // let it come to the front
    COPYDATASTRUCT cd = {kCopyDataOpen, (DWORD)((list.size() + 1) * sizeof(wchar_t)), (void*)list.c_str()};
    DWORD_PTR res = 0;
    return SendMessageTimeoutW(w, WM_COPYDATA, 0, (LPARAM)&cd, SMTO_ABORTIFHUNG, 5000, &res) != 0;
}

// The running window receives files from another copy.
void onOpenFromOtherCopy(const COPYDATASTRUCT* cd) {
    if (!cd || cd->dwData != kCopyDataOpen || !cd->lpData) return;
    std::wstring list((const wchar_t*)cd->lpData, cd->cbData / sizeof(wchar_t));
    size_t a = 0;
    while (a < list.size()) {
        size_t b = list.find(L'\n', a);
        if (b == std::wstring::npos) b = list.size();
        std::wstring f = list.substr(a, b - a);
        while (!f.empty() && f.back() == L'\0') f.pop_back();
        if (!f.empty()) openInTab(f);
        a = b + 1;
    }
    if (IsIconic(g.frame)) ShowWindow(g.frame, SW_RESTORE);
    SetForegroundWindow(g.frame);
    SetFocus(g.view);
}

// Windows' text boxes type a box character on Ctrl+Backspace and do nothing
// on Ctrl+Delete. In every one of ours both delete a word instead (as the
// editor does): the selection if there is one, else up to the start of the
// word on the left / the end of the word on the right.
bool isTextBox(HWND h) {
    wchar_t cls[32] = L"";
    if (!h || !GetClassNameW(h, cls, 32)) return false;
    return lstrcmpiW(cls, UI_EDIT) == 0 || lstrcmpiW(cls, L"Edit") == 0 || _wcsnicmp(cls, L"RichEdit", 8) == 0;
}

void textBoxDeleteWord(HWND h, bool left) {
    if (GetWindowLongW(h, GWL_STYLE) & ES_READONLY) return;
    DWORD a = 0, b = 0;
    SendMessageW(h, EM_GETSEL, (WPARAM)&a, (LPARAM)&b);
    if (a == b) {
        const int n = GetWindowTextLengthW(h);
        std::wstring t((size_t)n + 1, L'\0');
        GetWindowTextW(h, &t[0], n + 1);
        t.resize((size_t)n);
        auto kind = [&](size_t i) {  // 0 space, 1 word, 2 punctuation
            const wchar_t c = t[i];
            if (c == L' ' || c == L'\t' || c == L'\r' || c == L'\n') return 0;
            return (iswalnum(c) || c == L'_') ? 1 : 2;
        };
        size_t p = a;
        if (left) {
            while (p > 0 && kind(p - 1) == 0) p--;
            if (p > 0) {
                const int k = kind(p - 1);
                while (p > 0 && kind(p - 1) == k) p--;
            }
            a = (DWORD)p;
        } else {
            p = b;
            if (p < t.size()) {
                const int k = kind(p);
                while (p < t.size() && kind(p) == k) p++;
            }
            while (p < t.size() && kind(p) == 0) p++;
            b = (DWORD)p;
        }
        if (a == b) return;
        SendMessageW(h, EM_SETSEL, a, b);
    }
    SendMessageW(h, EM_REPLACESEL, TRUE, (LPARAM)L"");  // can be undone
}

// One message of the app's loop: shortcuts, the keys each kind of window
// keeps for itself, then the window. Waits (see awaitWork) run it too.
void dispatchAppMessage(MSG& msg) {
    if (dxui::paint(msg)) return;  // a window asking to be painted: answered with a frame of the whole window
    if ((msg.message == WM_KEYDOWN || msg.message == WM_CHAR) && isTextBox(msg.hwnd)) {
        if (msg.message == WM_CHAR && msg.wParam == 0x7F) return;  // the box character of Ctrl+Backspace
        if (msg.message == WM_KEYDOWN && (msg.wParam == VK_BACK || msg.wParam == VK_DELETE) && GetKeyState(VK_CONTROL) < 0 &&
            GetKeyState(VK_MENU) >= 0) {
            textBoxDeleteWord(msg.hwnd, msg.wParam == VK_BACK);
            return;
        }
    }
    static HWND lastFocus = nullptr;
    if (HWND f = GetFocus(); f != lastFocus) {  // the focused panel's caption shows it
        lastFocus = f;
        for (DockGroup* gr : allGroups()) {  // (its tab row)
            RECT tr;
            GetClientRect(gr->wnd, &tr);
            tr.bottom = groupTabH(gr);
            InvalidateRect(gr->wnd, &tr, FALSE);
        }
    }
    // In the source-control panels most keys belong to their lists and text
    // boxes (Enter, Del, Ctrl+C, Ctrl+A, Ctrl+F ...). Of the editor's
    // shortcuts only those that cannot mean anything there get through:
    // the function keys, Ctrl+Shift+letter, Ctrl+Tab, Ctrl+` and Alt.
    if (scOwns(msg.hwnd)) {
        bool ours = msg.message == WM_SYSKEYDOWN;
        if (msg.message == WM_KEYDOWN) {
            const bool ctrl = GetKeyState(VK_CONTROL) < 0, shift = GetKeyState(VK_SHIFT) < 0;
            ours = (msg.wParam >= VK_F1 && msg.wParam <= VK_F12) || (ctrl && shift && msg.wParam >= 'A' && msg.wParam <= 'Z') ||
                   (ctrl && (msg.wParam == VK_TAB || msg.wParam == VK_OEM_3));
        }
        if (!(ours && TranslateAcceleratorW(g.frame, g.accel, &msg))) {
            TranslateMessage(&msg);
            DispatchMessageW(&msg);
        }
        return;
    }
    // Text boxes (find bar, data search, a tree value being edited) get
    // their own keys: Ctrl+V, Ctrl+Z, Ctrl+A ... must not reach the editor.
    // Only find-related shortcuts still work from them.
    if (msg.message == WM_KEYDOWN || msg.message == WM_SYSKEYDOWN || msg.message == WM_CHAR) {
        wchar_t cls[8] = L"";
        HWND f = GetFocus();
        // The terminal takes every key (Ctrl+C, Ctrl+V, Tab ... belong to the shell),
        // except F5, which hides it again.
        if (f && f == g.term) {
            if (msg.message == WM_KEYDOWN && msg.wParam == VK_F5 && GetKeyState(VK_CONTROL) >= 0 && GetKeyState(VK_SHIFT) >= 0 &&
                GetKeyState(VK_MENU) >= 0 && TranslateAcceleratorW(g.frame, g.accel, &msg))
                return;
            TranslateMessage(&msg);
            DispatchMessageW(&msg);
            return;
        }
        if (f && GetClassNameW(f, cls, 8) && (lstrcmpiW(cls, UI_EDIT) == 0 || lstrcmpiW(cls, L"Edit") == 0)) {
            const bool ctrl = GetKeyState(VK_CONTROL) < 0, alt = GetKeyState(VK_MENU) < 0;
            // The app's keys that a text box has no use for still work from one (Ctrl+S saves
            // while the find bar has the keys, as in VS Code); the box keeps its own
            // (Ctrl+A, C, V, X, Z, Y, the arrows ...) and Ctrl+L, Ctrl+U ... do not touch the file behind it.
            const WPARAM k = msg.wParam;
            const bool appKey = (msg.message == WM_KEYDOWN || msg.message == WM_SYSKEYDOWN) &&
                                ((k >= VK_F1 && k <= VK_F24) ||
                                 (ctrl && !alt &&
                                  (k == 'S' || k == 'W' || k == 'N' || k == 'O' || k == 'T' || k == 'G' || k == 'P' || k == 'F' ||
                                   k == 'H' || k == VK_TAB || k == VK_PRIOR || k == VK_NEXT || k == VK_OEM_3 || (k >= '1' && k <= '9'))));
            if (!(appKey && TranslateAcceleratorW(g.frame, g.accel, &msg))) {
                TranslateMessage(&msg);
                DispatchMessageW(&msg);
            }
            return;
        }
    }
    if (TranslateAcceleratorW(g.frame, g.accel, &msg)) return;
    TranslateMessage(&msg);
    DispatchMessageW(&msg);
}

int WINAPI wWinMain(HINSTANCE inst, HINSTANCE, PWSTR, int show) {
    g.inst = inst;
    if (const int gfxDone = gfxCommandLine()) return gfxDone - 1;  // --gfxtest, --gfxwindow: the DirectX renderer on its own (gfx.h)
    if (handToRunningCopy()) return 0;
    if (!dxStart()) return 1;
    loadSettings();
    themeInit();
    g.pal = makePalette(wantDark());
    themeSetAppDark(g.pal.dark);
    // The app's own controls (ui.h): text boxes, lists, trees, tooltips, dialogs.
    uiRegister(inst);
    uiIconPainter(paintFileIcon);
    uiFileIcons([](HDC dc, const RECT& box, const std::wstring& path, bool folder) {
        if (folder) drawFolderIcon(dc, box, false, path.size() <= 3 && path.size() >= 2 && path[1] == L':', g.pal);
        else paintFileIcon(dc, box, shellIcon(path, false, false));
    });
    uiMenuShower([](HMENU m, HWND owner, const RECT& under) -> UINT {
        MenuTrack t;
        t.owner = owner;
        t.at = {under.left, under.bottom};
        if (under.right > under.left || under.bottom > under.top) t.exclude = under;
        t.font = g.uiFont;
        return themeTrackMenu(m, t, g.pal);
    });

    WNDCLASSEXW fc = {};
    fc.cbSize = sizeof(fc);
    fc.lpfnWndProc = frameProc;
    fc.style = CS_DBLCLKS;
    fc.hInstance = inst;
    fc.hIcon = LoadIconW(inst, MAKEINTRESOURCEW(IDI_APP));
    fc.hIconSm = fc.hIcon;
    fc.hCursor = LoadCursorW(nullptr, IDC_ARROW);
    fc.lpszClassName = kFrameClass;
    RegisterClassExW(&fc);

    // Changelists, Workspace Files, File History: windows of their own.
    WNDCLASSEXW scc = fc;
    scc.lpfnWndProc = clProc;
    scc.lpszClassName = kClClass;
    RegisterClassExW(&scc);
    scc.lpfnWndProc = wsProc;
    scc.lpszClassName = kWsClass;
    RegisterClassExW(&scc);
    scc.lpfnWndProc = hiProc;
    scc.lpszClassName = kHiClass;
    RegisterClassExW(&scc);

    WNDCLASSEXW vc = {};
    vc.cbSize = sizeof(vc);
    vc.style = CS_DBLCLKS;
    vc.lpfnWndProc = viewProc;
    vc.hInstance = inst;
    vc.hCursor = LoadCursorW(nullptr, IDC_IBEAM);
    vc.lpszClassName = kViewClass;
    RegisterClassExW(&vc);

    WNDCLASSEXW dcl = {};
    dcl.cbSize = sizeof(dcl);
    dcl.lpfnWndProc = diffProc;
    dcl.hInstance = inst;
    dcl.hCursor = LoadCursorW(nullptr, IDC_ARROW);
    dcl.lpszClassName = kDiffClass;
    RegisterClassExW(&dcl);
    dcl.lpfnWndProc = diffHeadProc;
    dcl.lpszClassName = kDiffHeadClass;
    RegisterClassExW(&dcl);
    dcl.lpfnWndProc = stripProc;
    dcl.lpszClassName = kStripClass;
    dcl.style = CS_DBLCLKS;
    RegisterClassExW(&dcl);
    dcl.style = 0;
    dcl.lpfnWndProc = previewProc;
    dcl.lpszClassName = kPreviewClass;
    RegisterClassExW(&dcl);
    dcl.lpfnWndProc = splitProc;
    dcl.lpszClassName = kSplitClass;
    dcl.style = CS_DBLCLKS;
    RegisterClassExW(&dcl);
    dcl.lpfnWndProc = hexProc;
    dcl.lpszClassName = kHexClass;
    dcl.hCursor = LoadCursorW(nullptr, IDC_IBEAM);
    RegisterClassExW(&dcl);
    dcl.lpfnWndProc = csvProc;
    dcl.lpszClassName = kCsvClass;
    dcl.hCursor = LoadCursorW(nullptr, IDC_ARROW);
    RegisterClassExW(&dcl);
    dcl.style = 0;
    dcl.lpfnWndProc = barProc;
    dcl.lpszClassName = kBarClass;
    dcl.style = CS_DBLCLKS;
    RegisterClassExW(&dcl);

    g_uiThread = GetCurrentThreadId();
    OleInitialize(nullptr);  // the shell's context menus need COM on this thread
    dockRegister(inst);
    g.menu = buildMenu();
    // The icons of the windows, in the menus and the Search palette (and on the panels' tabs: panelIcon).
    themeSetMenuIcon(IDM_PALETTE, UI_SEARCH);
    themeSetMenuIcon(IDM_FIND, UI_SEARCH);
    themeSetMenuIcon(IDM_FOLDERVIEW, UI_FOLDER);
    themeSetMenuIcon(IDM_VCS_FILES, UI_CHANGES);
    themeSetMenuIcon(IDM_VCS_WORKSPACE, UI_WORKSPACE);
    themeSetMenuIcon(IDM_VCS_HISTORY, UI_HISTORY);
    themeSetMenuIcon(IDM_TERMINAL, UI_TERMINAL);
    themeSetMenuIcon(IDM_TERMINAL_FOCUS, UI_TERMINAL);
    themeSetMenuIcon(IDM_TERMINAL_SHOW, UI_TERMINAL);
    themeSetMenuIcon(IDM_SCRIPTS, UI_SCRIPTS);
    themeSetMenuIcon(IDM_SIDEVIEW, UI_SIDE);
    themeSetMenuIcon(IDM_DIFF, UI_DIFF);
    themeSetMenuIcon(IDM_LAYOUTS, UI_LAYOUT);
    markEncodingRadios(g.menu);
    for (int k = 0; k < 3; k++) themeSetMenuRadio(g.menu, IDM_THEME_SYSTEM + k);
    g.accel = buildAccelerators();

    int x = CW_USEDEFAULT, y = CW_USEDEFAULT, w = CW_USEDEFAULT, h = CW_USEDEFAULT;
    if (g_savedRect.right > 0) {
        x = g_savedRect.left;
        y = g_savedRect.top;
        w = g_savedRect.right;
        h = g_savedRect.bottom;
        // Ignore a saved position that is no longer on any monitor.
        RECT probe = {x, y, x + w, y + h};
        if (!MonitorFromRect(&probe, MONITOR_DEFAULTTONULL)) x = y = CW_USEDEFAULT;
    }
    CreateWindowExW(WS_EX_ACCEPTFILES, kFrameClass, kAppName, WS_OVERLAPPEDWINDOW | WS_CLIPCHILDREN, x, y, w, h,
                    nullptr, nullptr, inst, nullptr);  // the menus live in our title bar
    if (!g.frame) return 1;  // (the first view comes with the first file, below)

    // Load the document before the window is shown, so the first frame the
    // user sees already has the text in it.
    addTab();
    g_restoring = true;
    restoreSession();
    g_restoring = false;
    for (int i = 1; i < __argc; i++)
        if (__wargv[i][0]) openInTab(__wargv[i]);
    dockRestoreDone();  // every file is in its group: the layout is complete, and saved from here on

    applyTheme();
    g_panelsPending = true;
    g_lastSessionStamp = sessionStamp();
    SetTimer(g.frame, kTimerSession, 5000, nullptr);
    // Maximised again if it was. Started from Explorer or a shortcut, `show`
    // is SW_SHOWDEFAULT (and the first ShowWindow may take the shortcut's own
    // setting instead), so it is shown first and then maximised.
    ShowWindow(g.frame, show);
    if (g_savedMax && show != SW_SHOWMINIMIZED && show != SW_MINIMIZE && show != SW_SHOWMINNOACTIVE && show != SW_HIDE &&
        !IsZoomed(g.frame))
        ShowWindow(g.frame, SW_SHOWMAXIMIZED);
    UpdateWindow(g.frame);
    SetFocus(g.view);
    // The panels the working layout had open come after the file is on screen.
    PostMessageW(g.frame, WM_APP_STARTPANELS, 0, 0);

    MSG msg;
    while (GetMessageW(&msg, nullptr, 0, 0) > 0) {
        dispatchAppMessage(msg);
        dxui::touch(&msg);  // whatever the message changed is in the next frame
    }
    return (int)msg.wParam;
}
