#pragma once
// Light / dark theme for everything JustNotepad draws, plus the parts Windows
// draws for us: title bar, menu bar and menus, scroll bars and our dialogs.
//
// Windows has no public switch for dark menus or dark dialog controls. This
// uses the same uxtheme.dll entry points Explorer and Notepad use (looked up
// by ordinal, so on systems without them the app simply stays light there).
#include <windows.h>
#include <string>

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
// Child controls of a dialog; call from WM_INITDIALOG.
void themeDialog(HWND dlg, const Palette& p);

// Paints the menu bar in the palette's colours. Call first in the frame's
// window procedure; returns true when the message was handled.
bool themeMenuBarMessage(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp, LRESULT* result, const Palette& p);

// GDI+ (anti-aliased drawing). Start once before drawing, stop at exit.
void gdiplusStart();
void gdiplusStop();

// A file type's icon, drawn on the fly: a page with a folded corner and a
// coloured band carrying the extension (`ext` without the dot, any case;
// "" for none). `size` is the square's side in pixels. The caller owns it.
HICON themeFileTypeIcon(const std::wstring& ext, int size);

// The diff band joining rows [a0, a1) on the left to [b0, b1) on the right:
// filled between two S-curves, with a smooth border `penW` pixels wide that
// matches the border lines drawn along the changes in the panes.
void drawDiffBand(HDC dc, int W, float a0, float a1, float b0, float b1, COLORREF fill, COLORREF edge, float penW);

// ---- buttons: flat and square
enum ButtonState { BTN_NORMAL, BTN_HOT, BTN_PRESSED, BTN_LATCHED, BTN_LATCHED_HOT };
enum Glyph { GLYPH_LEFT, GLYPH_BOTH, GLYPH_RIGHT, GLYPH_UP, GLYPH_DOWN, GLYPH_CLOSE };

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

// ---- menus: drawn by us, square, full-width hover fill, padded text
// Turns every item below the menu bar into an owner-drawn one (keeps its text).
void themeOwnerDrawMenu(HMENU bar);
void themeSetMenuText(HMENU bar, UINT id, const wchar_t* text);
// The text of item `pos` of `m` ("label\tshortcut"), owner-drawn or not.
#include <string>
std::wstring themeMenuItemText(HMENU m, int pos);
// The same for a context menu (a popup on its own) and its submenus.
void themeOwnerDrawPopup(HMENU popup);
void themePopupColors(HMENU popup, const Palette& p);
// Frees what themeOwnerDrawPopup attached to a popup; call before DestroyMenu.
void themeReleasePopup(HMENU popup);
void themeSetMenuRadio(HMENU bar, UINT id);  // checked shows a dot instead of a tick
void themeMenuColors(HMENU bar, const Palette& p);
void themeMeasureMenuItem(HWND hwnd, MEASUREITEMSTRUCT* mi, HFONT font);
void themeDrawMenuItem(DRAWITEMSTRUCT* di, HFONT font, const Palette& p);
// WM_MENUCHAR: owner-drawn items still open with their underlined letter.
LRESULT themeMenuChar(HMENU menu, wchar_t ch);

// ---- dialogs: push buttons drawn with drawButton, the default one filled with the
// accent; text boxes and lists get the same flat outline (themeDialog sets all of it up)
bool themeDrawDialogButton(DRAWITEMSTRUCT* di, const Palette& p);

// WM_CTLCOLOR* for dialogs. Returns the brush to use, or 0 to let Windows decide.
INT_PTR themeCtlColor(UINT msg, WPARAM wp, const Palette& p);
