#pragma once
// Light / dark theme, and what JustNotepad draws everywhere: the palette,
// buttons, glyphs, icons, the menus (themeTrackMenu) and their shadows.
//
// The installer builds this file too (THEME_GDI_ONLY): it draws with GDI and
// GDI+, and has Windows' own controls in its dialog, which themeDialog and
// themeDrawDialogButton make flat and dark. The dark mode of Windows' parts
// uses the uxtheme.dll entry points Explorer and Notepad use (looked up by
// ordinal, so on systems without them it simply stays light).
#include <windows.h>
#include <string>
#include <functional>

struct Palette {
    bool dark = false;
    COLORREF bg, fg;            // text area
    COLORREF face, faceText;    // title bar, tab row, status bar, bars, dialogs
    COLORREF border;            // lines between areas
    COLORREF hot, pressed;      // under the mouse / held down: buttons, tabs, menu items
    COLORREF accent;            // focus, the open tab, a toggle that is on, the default button
    COLORREF accentText;        // text and glyphs on an accent fill
    COLORREF selection;         // selected text background
    COLORREF error;             // "no results" and other failures, as text
    // Secondary text. Two levels per background and nothing in between.
    COLORREF dim, faint;            // on bg: line numbers, placeholders / whitespace marks, guides
    COLORREF faceDim, faceFaint;    // on face: idle tabs and glyphs / disabled text, grips
    // Controls: buttons and text boxes share one fill and one outline.
    COLORREF ctl, ctlBorder;
    // Diff: kinds of change, and the two sides.
    COLORREF added, changed, removed;
    COLORREF depot, yours;
};

enum class ThemeMode { System = 0, Light = 1, Dark = 2 };

Palette makePalette(bool dark);
bool systemUsesDarkMode();

// Call once at startup, before any window exists.
void themeInit();
// The display's DPI, so outlines stay one device-independent pixel wide.
void themeSetDpi(int dpi);
// Switches menus (and the app as a whole) between light and dark.
void themeSetAppDark(bool dark);
// Title bar, scroll bars, and the frame's menu bar for a top-level window.
void themeWindow(HWND hwnd, bool dark);
// A dialog: square corners, dark mode (and in the installer, its Windows controls); call from WM_INITDIALOG.
void themeDialog(HWND dlg, const Palette& p);

#ifdef THEME_GDI_ONLY
// The installer: GDI+ (anti-aliased drawing). Start once before drawing, stop at exit.
void gdiplusStart();
void gdiplusStop();
#endif

// A file type's icon, drawn into the renderer's frame in the square `box`: a
// page with a folded corner in the type's colour, the extension on it (`ext`
// without the dot, any case; "" for none).
void drawFileTypeIcon(HDC dc, const RECT& box, const std::wstring& ext);
struct Palette;
// A folder (open or not) or a drive, drawn in the square `box`.
void drawFolderIcon(HDC dc, const RECT& box, bool open, bool drive, const Palette& p);
// The menus' soft shadow round `r` (screen), just behind the window `above`:
// a window of its own (see-through, shown by DirectComposition). DestroyWindow it with its window.
HWND themeShadow(const RECT& r, HWND above, bool dark);

// The diff band joining rows [a0, a1) on the left to [b0, b1) on the right:
// filled between two S-curves, with a smooth border `penW` pixels wide that
// matches the border lines drawn along the changes in the panes.
void drawDiffBand(HDC dc, int W, float a0, float a1, float b0, float b1, COLORREF fill, COLORREF edge, float penW);

// ---- buttons: flat and square
enum ButtonState { BTN_NORMAL, BTN_HOT, BTN_PRESSED, BTN_LATCHED, BTN_LATCHED_HOT };
enum Glyph { GLYPH_LEFT, GLYPH_BOTH, GLYPH_RIGHT, GLYPH_UP, GLYPH_DOWN, GLYPH_CLOSE };

// ---- icons of the app's windows and commands: thin line drawings in the
// manner of Visual Studio Code's icons, drawn at any size in one colour.
enum UiIcon {
    UI_NONE = -1,
    UI_SEARCH,      // the Search palette, Find
    UI_FOLDER,      // the folder view
    UI_CHANGES,     // Changelists (source control)
    UI_WORKSPACE,   // Workspace Files
    UI_HISTORY,     // File History
    UI_TERMINAL,    // the terminal
    UI_SCRIPTS,     // the Command Palette (scripts)
    UI_SIDE,        // the side view (preview, data, hex ...)
    UI_DIFF,        // the diff
    UI_LAYOUT,      // layouts
};
void drawUiIcon(HDC dc, const RECT& r, UiIcon icon, COLORREF c);
// The icon a menu command shows before its name (and the Search palette beside it).
void themeSetMenuIcon(UINT id, UiIcon icon);
UiIcon themeMenuIcon(UINT id);

// ---- menus drawn by the app (in place of TrackPopupMenu): the same HMENU,
// shown in the app's own windows, colours and fonts, without Windows' frame.
struct MenuTrack {
    HWND owner = nullptr;          // gets WM_INITMENUPOPUP for each menu before it shows
    POINT at = {0, 0};             // where it opens (screen)
    UINT flags = 0;                // TPM_RIGHTALIGN, TPM_BOTTOMALIGN
    RECT exclude = {0, 0, 0, 0};   // a menu bar's name it drops from: below it, or above when there is no room
    bool keyboard = false;         // opened from the keyboard: the first item is selected
    HFONT font = nullptr;
    std::function<int(POINT)> barAt;  // menu bar: which name is at a point of the screen (-1: none)
    int barIndex = -1;             // menu bar: the one this menu belongs to
    int barCount = 0;              // menu bar: how many menus it has (Left / Right go round)
    int next = -1;                 // out (menu bar): another menu to open now
    bool nextByKeys = false;       // out: asked for with Left / Right
};
// The command chosen (0: none). Returns when the menu is closed.
UINT themeTrackMenu(HMENU menu, MenuTrack& t, const Palette& p);

// A button that is always visible: a one-pixel outline and a fill that changes
// with the state. Latched (a toggle that is on) is tinted with `tint` and
// outlined in it.
void drawButton(HDC dc, const RECT& r, ButtonState st, const Palette& p, COLORREF tint);
// A button that is only a glyph until the mouse is over it (close, list, the
// buttons inside a search box): nothing at rest, the hover / pressed fill otherwise.
void drawGhostButton(HDC dc, const RECT& r, ButtonState st, const Palette& p);
// A symbol centred in `r` (optically: triangles sit on their visual centre).
// `c1` / `c2` are its colours (GLYPH_BOTH uses both halves). `pushed` is kept
// for callers; flat buttons do not move their glyph.
void drawGlyph(HDC dc, const RECT& r, Glyph gl, COLORREF c1, COLORREF c2, bool pushed);

// ---- status icons: a file with a mark for its state, in the manner of P4V
enum StatusIcon {
    ICON_NONE,
    ICON_FILE,       // nothing to say about it
    ICON_EDIT,       // checked out for edit / modified and tracked
    ICON_ADD,        // opened for add
    ICON_DELETE,     // opened for delete
    ICON_BRANCH,     // branched, integrated, moved or renamed
    ICON_CHANGED,    // changed on disk without being checked out
    ICON_WRITABLE,   // writable although it is not checked out
    ICON_MISSING,    // not on disk
    ICON_UNTRACKED,  // not under source control
    ICON_FILES,      // several files (a list of them)
    ICON_CHANGELIST, // a pending changelist
    ICON_FOLDED,     // the mark of a folded branch of a tree: points right
    ICON_UNFOLDED,   // ... of an open one: points down
};
// Drawn anti-aliased into the square in the middle of `r` (16 px at 100%).
void drawStatusIcon(HDC dc, const RECT& r, StatusIcon icon, const Palette& p);
// Only the mark of the state (the disc at the bottom right), over an icon drawn already in the same square.
void drawStatusMark(HDC dc, const RECT& r, StatusIcon icon, const Palette& p);

// ---- menus: plain HMENUs, shown by themeTrackMenu
// The text of item `pos` of `m` ("label\tshortcut").
std::wstring themeMenuItemText(HMENU m, int pos);
// The text of command `id` anywhere in `bar` and its submenus.
void themeSetMenuText(HMENU bar, UINT id, const wchar_t* text);
void themeSetMenuRadio(HMENU bar, UINT id);  // checked shows a dot instead of a tick

#ifdef THEME_GDI_ONLY
// ---- the installer's dialog: push buttons drawn with drawButton, the default one filled with the
// accent; text boxes and lists get the same flat outline (themeDialog sets all of it up)
bool themeDrawDialogButton(DRAWITEMSTRUCT* di, const Palette& p);
#endif

// WM_CTLCOLOR* for dialogs. Returns the brush to use, or 0 to let Windows decide.
INT_PTR themeCtlColor(UINT msg, WPARAM wp, const Palette& p);
