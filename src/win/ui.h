#pragma once
// The app's own controls, drawn by the DirectX renderer like everything else.
//
// They stand in for Windows' controls (EDIT, SysListView32, SysTreeView32,
// LISTBOX, BUTTON, STATIC, COMBOBOX, SysLink, tooltips) behind the messages
// the app already sends them (EM_*, LVM_*, TVM_*, LB_*, BM_*, CB_*, TTM_*)
// and with the notifications it already handles (EN_CHANGE, LVN_*, TVN_*,
// NM_*, BN_CLICKED ...). Each is a window of the app's own class, so its
// painting goes into the frame (dxui.h) on a virtual device context: nothing
// of them is drawn by GDI. Only what the app uses is there.
//
// Dialogs from resources use them by name (CONTROL "", id, "JNEdit", ...)
// and the class JNDialog (CLASS "JNDialog"): a dialog without Windows'
// frame, with a title bar of its own, drawn like the rest.
#include <windows.h>

#include <string>
#include <vector>

#include "theme.h"

#define UI_EDIT L"JNEdit"
#define UI_LIST L"JNList"        // a list-view (report, one column)
#define UI_TREE L"JNTree"        // a tree-view
#define UI_LISTBOX L"JNListBox"  // a list box
#define UI_BUTTON L"JNButton"    // push button, check box, option button, group box
#define UI_STATIC L"JNStatic"    // text or an icon
#define UI_COMBO L"JNCombo"      // a drop-down list
#define UI_LINK L"JNLink"        // SysLink
#define UI_TIP L"JNTip"          // a tooltip (TOOLTIPS_CLASS)
#define UI_DIALOG L"JNDialog"    // the class of the app's dialogs

void uiRegister(HINSTANCE inst);
// Colours, the UI font and the DPI everything is drawn with.
void uiTheme(const Palette& p, HFONT font, int dpi);
// How an item's image number (TVITEM::iImage, LVITEM::iImage) is drawn: the app's icons.
void uiIconPainter(void (*paint)(HDC dc, const RECT& box, int image));
// How a menu is shown (for drop-down lists): the app's own menus.
void uiMenuShower(UINT (*show)(HMENU menu, HWND owner, const RECT& under));

// A tree's icons (TVITEM::iImage) are drawn this many pixels square (wParam); 0: none.
#define UITVM_SETICONSIZE (0x1100 + 0x70)

// Box selection: a drag that starts on the empty part of a list (or of a
// row, see below) draws a box, and the rows it touches are selected (Ctrl:
// added to the selection). A list asks its parent (WM_NOTIFY, an NMLISTVIEW
// with iItem and ptAction) whether a press on a row is on what the row shows:
// 1 yes (a drag from there is the row's own: LVN_BEGINDRAG), 2 no (a box);
// 0, not answered: the whole row is its own. A tree draws a box from the
// empty part beside or below its rows and tells its parent the rows it
// touches (UITVN_BOX, an NMUIBOX) as the box changes.
#define UILVN_ONCONTENT (LVN_FIRST - 90)
#define UITVM_SETBOX (0x1100 + 0x71)  // wParam 1: the tree draws boxes (its parent takes UITVN_BOX)
#define UITVN_BOX (TVN_FIRST - 90)
struct NMUIBOX {
    NMHDR hdr;
    struct _TREEITEM* const* items;  // top to bottom (HTREEITEMs: commctrl.h need not be included before this)
    int count;
    bool add;      // Ctrl was held: they are added to what was picked before
    bool done;     // the button was let go
};

// How a file or a folder is drawn in the file dialog (the app's file icons).
void uiFileIcons(void (*paint)(HDC dc, const RECT& box, const std::wstring& path, bool folder));
// The colour of a JNStatic's text (CLR_INVALID: the palette's again).
void uiSetInk(HWND h, COLORREF c);

// The dialogs Windows would show, the app's own.
// Open / Save As: `path` in: where to start (a file or a folder); out: the file chosen.
bool uiFileDialog(HWND owner, bool save, std::wstring& path);
// A font (fixed-pitch ones first) and its size in points.
bool uiFontDialog(HWND owner, std::wstring& face, int& points);
// A question with two answers (or one: `no` null). True: the first.
bool uiAsk(HWND owner, const std::wstring& title, const std::wstring& text, const wchar_t* yes, const wchar_t* no);
// Printing: which printer, how many copies, all or the selection.
struct UiPrint {
    std::wstring printer;
    int copies = 1;
    bool selectionOnly = false;
    bool canSelection = false;
};
bool uiPrintDialog(HWND owner, UiPrint& p);
// Prints text: wrapped to the page, a heading at the top of every page and
// its number at the bottom. The pages are drawn with Direct2D and go to the
// printer as an XPS document. `points`: the size of `face`. Takes a while
// for long text: may be called from another thread.
bool uiPrintText(const UiPrint& p, const std::wstring& title, const std::wstring& heading, const std::wstring& face, int points,
                 int tabWidth, const std::wstring& text, std::wstring* err);
