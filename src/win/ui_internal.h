#pragma once
// Shared by the files of the app's own controls (ui_*.cpp). Not for the rest of the app.
#include <windows.h>
#include <windowsx.h>
#include <commctrl.h>

#include <algorithm>
#include <string>
#include <vector>

#include "theme.h"
#include "ui.h"
#include "gfx.h"
#include "dxui.h"
#include "vgdi.h"  // (last: from here on the GDI names draw into the frame)

namespace ui {

extern Palette P;          // the colours
extern HFONT font;         // the UI font
extern HFONT bold;         // the same, semibold
extern int dpi;
extern HINSTANCE inst;
extern void (*iconPainter)(HDC, const RECT&, int);
extern UINT (*menuShower)(HMENU, HWND, const RECT&);
extern void (*fileIcons)(HDC, const RECT&, const std::wstring&, bool);

inline int px(int n) { return MulDiv(n, dpi, 96); }
inline int edge() { return std::max(1, px(1)); }
int textH();   // the UI font's line height
int rowH();    // a row of a list or tree

COLORREF blendc(COLORREF a, COLORREF b, float t);  // t of a
void fill(HDC dc, int l, int t, int r, int b, COLORREF c);
void frame(HDC dc, const RECT& r, COLORREF c, int w = 0);
// One line of text in `r` (cut with an ellipsis), vertically centred. Returns its width.
int text(HDC dc, const RECT& r, const std::wstring& s, COLORREF c, UINT align = DT_LEFT, HFONT f = nullptr);
int textWidth(const std::wstring& s, HFONT f = nullptr);
// A chevron: pointing right (0), down (1), left (2), up (3).
void chevron(HDC dc, float cx, float cy, float size, int dir, COLORREF c);
void tick(HDC dc, const RECT& box, COLORREF c);

// WM_NOTIFY to the parent; fills in hwndFrom, idFrom and code.
LRESULT notify(HWND h, UINT code, NMHDR* nm);
// WM_COMMAND to the parent, as a control's notification.
void command(HWND h, UINT code);
// Asks for the window to be drawn again (it is drawn with the next frame).
inline void redraw(HWND h) { InvalidateRect(h, nullptr, FALSE); }

// The text of a window, as a string.
std::wstring windowText(HWND h);
// What WM_PAINT does for every control: a buffer the size of the window, `draw`, then onto the screen.
template <class F>
void paint(HWND h, F&& draw) {
    PAINTSTRUCT ps;
    HDC dc = BeginPaint(h, &ps);
    RECT rc;
    GetClientRect(h, &rc);
    draw(dc, rc);
    EndPaint(h, &ps);
}

// The tooltip each list and tree has of its own: shown after the mouse rests over a place.
struct HoverTip {
    HWND tip = nullptr;
    void show(HWND owner, const std::wstring& text, POINT screen);
    void hide();
};

LRESULT CALLBACK editProc(HWND, UINT, WPARAM, LPARAM);
LRESULT CALLBACK listProc(HWND, UINT, WPARAM, LPARAM);
LRESULT CALLBACK treeProc(HWND, UINT, WPARAM, LPARAM);
LRESULT CALLBACK listBoxProc(HWND, UINT, WPARAM, LPARAM);
LRESULT CALLBACK buttonProc(HWND, UINT, WPARAM, LPARAM);
LRESULT CALLBACK staticProc(HWND, UINT, WPARAM, LPARAM);
LRESULT CALLBACK comboProc(HWND, UINT, WPARAM, LPARAM);
LRESULT CALLBACK linkProc(HWND, UINT, WPARAM, LPARAM);
LRESULT CALLBACK tipProc(HWND, UINT, WPARAM, LPARAM);
LRESULT CALLBACK dialogProc(HWND, UINT, WPARAM, LPARAM);

// Windows' frame styles (WS_BORDER, WS_EX_CLIENTEDGE ...) on a control: taken
// off at WM_NCCREATE (Windows would draw that frame with GDI); true when there
// was one, and the control draws a one-pixel outline of its own instead.
bool takeFrame(HWND h);

// Scrolling in rows (lists, trees, list boxes): the scroll bar's range and page.
void setVScroll(HWND h, int total, int page, int pos);
// The position a WM_VSCROLL asks for (`pos`: now; `page`: rows on screen; `total`: rows).
int vscrollTo(HWND h, WPARAM wp, int pos, int page, int total);

}  // namespace ui
