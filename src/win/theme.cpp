#ifndef UNICODE
#define UNICODE
#endif
#define WIN32_LEAN_AND_MEAN
#ifndef NOMINMAX
#define NOMINMAX
#endif
#include "theme.h"

#include <dwmapi.h>
#include <uxtheme.h>
#include <vssym32.h>
#include <commctrl.h>
#include <string>
#include <utility>
#include <vector>

#include <algorithm>
#include <cmath>
namespace Gdiplus {
using std::max;
using std::min;
}  // namespace Gdiplus
#include <objidl.h>
#include <gdiplus.h>

#include <memory>

#ifdef THEME_GDI_ONLY
// The setup program uses this file too, and draws with GDI alone: there is no
// renderer in it, and no virtual device context ever comes this way.
namespace gfx {
struct DrawList {
    template <class... A> void triangle(A&&...) {}
    template <class... A> void line(A&&...) {}
    template <class... A> void disc(A&&...) {}
    template <class... A> void ring(A&&...) {}
    template <class... A> void rect(A&&...) {}
};
}  // namespace gfx
namespace vg {
inline bool isVirtual(HDC) { return false; }
inline gfx::DrawList* target(HDC, int*, int*) { return nullptr; }
}  // namespace vg
#else
#include "gfx.h"
#include "vgdi.h"  // (last: from here on the GDI names are vgdi's)
#endif
#pragma comment(lib, "gdiplus.lib")

#pragma comment(lib, "dwmapi.lib")
#pragma comment(lib, "uxtheme.lib")

namespace {

// uxtheme.dll, by ordinal (Windows 10 1809 and later).
enum PreferredAppMode { AppModeDefault, AllowDark, ForceDark, ForceLight };
using SetPreferredAppModeFn = PreferredAppMode(WINAPI*)(PreferredAppMode);
using AllowDarkModeForWindowFn = BOOL(WINAPI*)(HWND, BOOL);
using FlushMenuThemesFn = void(WINAPI*)();
using RefreshPolicyFn = void(WINAPI*)();

SetPreferredAppModeFn pSetPreferredAppMode = nullptr;
AllowDarkModeForWindowFn pAllowDarkModeForWindow = nullptr;
FlushMenuThemesFn pFlushMenuThemes = nullptr;
RefreshPolicyFn pRefreshPolicy = nullptr;

HBRUSH g_faceBrush = nullptr, g_bgBrush = nullptr, g_hotBrush = nullptr;
int g_edge = 1;    // outline width: one device-independent pixel on this display
Palette g_dlgPal;  // what the dialogs' outlined controls are drawn with
const wchar_t* const kHotProp = L"JustNotepadHot";  // set on a dialog button while the mouse is over it
COLORREF g_faceCol = CLR_INVALID, g_bgCol = CLR_INVALID, g_hotCol = CLR_INVALID;

HBRUSH brushFor(HBRUSH& b, COLORREF& have, COLORREF want) {
    if (!b || have != want) {
        if (b) DeleteObject(b);
        b = CreateSolidBrush(want);
        have = want;
    }
    return b;
}

// Undocumented messages Windows sends to let an app draw its own menu bar.
const UINT WM_UAHDRAWMENU = 0x0091, WM_UAHDRAWMENUITEM = 0x0092;
struct UAHMENU {
    HMENU hmenu;
    HDC hdc;
    DWORD dwFlags;
};
union UAHMENUITEMMETRICS {
    struct { DWORD cx, cy; } rgsizeBar[2];
    struct { DWORD cx, cy; } rgsizePopup[4];
};
struct UAHMENUPOPUPMETRICS {
    DWORD rgcx[4];
    DWORD fUpdateMaxWidths : 2;
};
struct UAHMENUITEM {
    int iPosition;
    UAHMENUITEMMETRICS umim;
    UAHMENUPOPUPMETRICS umpm;
};
struct UAHDRAWMENUITEM {
    DRAWITEMSTRUCT dis;
    UAHMENU um;
    UAHMENUITEM umi;
};

// The menu bar area in window coordinates.
bool menuBarRect(HWND hwnd, RECT& r) {
    MENUBARINFO mbi = {sizeof(mbi)};
    if (!GetMenuBarInfo(hwnd, OBJID_MENU, 0, &mbi)) return false;
    RECT wr;
    GetWindowRect(hwnd, &wr);
    r = mbi.rcBar;
    OffsetRect(&r, -wr.left, -wr.top);
    return true;
}

// Windows draws a one-pixel light line under the menu bar; cover it.
void paintMenuBarLine(HWND hwnd, const Palette& p) {
    RECT rc;
    GetClientRect(hwnd, &rc);
    MapWindowPoints(hwnd, nullptr, (POINT*)&rc, 2);
    RECT wr;
    GetWindowRect(hwnd, &wr);
    OffsetRect(&rc, -wr.left, -wr.top);
    RECT line = rc;
    line.bottom = line.top;
    line.top--;
    HDC dc = GetWindowDC(hwnd);
    FillRect(dc, &line, brushFor(g_faceBrush, g_faceCol, p.face));
    ReleaseDC(hwnd, dc);
}

// Windows 11 rounds the corners of windows and menus; ask for square ones.
// (33 = DWMWA_WINDOW_CORNER_PREFERENCE, 1 = DWMWCP_DONOTROUND; ignored before Windows 11.)
void squareCorners(HWND hwnd) {
    DWORD pref = 1;
    DwmSetWindowAttribute(hwnd, 33, &pref, sizeof(pref));
}

// Menus are windows of class "#32768" that Windows creates on our thread;
// catch each one as it is created and square it too.
HHOOK g_menuHook = nullptr;
LRESULT CALLBACK menuHookProc(int code, WPARAM wp, LPARAM lp) {
    if (code == HC_ACTION) {
        const CWPRETSTRUCT* m = (const CWPRETSTRUCT*)lp;
        if (m->message == WM_CREATE) {
            wchar_t cls[16] = {};
            GetClassNameW(m->hwnd, cls, 16);
            if (lstrcmpW(cls, L"#32768") == 0) squareCorners(m->hwnd);
        }
    }
    return CallNextHookEx(g_menuHook, code, wp, lp);
}

}  // namespace

Palette makePalette(bool dark) {
    Palette p;
    p.dark = dark;
    if (dark) {
        p.bg = RGB(30, 30, 30);
        p.fg = RGB(212, 212, 212);
        p.face = RGB(43, 43, 43);
        p.faceText = RGB(222, 222, 222);
        p.border = RGB(64, 64, 64);
        p.hot = RGB(68, 68, 68);
        p.pressed = RGB(84, 84, 84);
        p.accent = RGB(76, 160, 255);
        p.accentText = RGB(0, 0, 0);  // the dark theme's accent is light: white on it is unreadable
        p.selection = RGB(38, 79, 120);
        p.error = RGB(255, 120, 110);
        p.dim = RGB(140, 140, 140);
        p.faint = RGB(88, 88, 88);
        p.faceDim = RGB(160, 160, 160);
        p.faceFaint = RGB(110, 110, 110);
        p.ctl = RGB(54, 54, 54);
        p.ctlBorder = RGB(92, 92, 92);
        p.added = RGB(70, 180, 95);
        p.changed = RGB(235, 145, 55);
        p.removed = RGB(230, 90, 90);
        p.depot = RGB(86, 150, 240);
    } else {
        p.bg = RGB(255, 255, 255);
        p.fg = RGB(28, 28, 28);
        p.face = RGB(243, 243, 243);
        p.faceText = RGB(28, 28, 28);
        p.border = RGB(214, 214, 214);
        p.hot = RGB(229, 229, 229);
        p.pressed = RGB(204, 204, 204);
        p.accent = RGB(0, 103, 192);
        p.accentText = RGB(255, 255, 255);
        p.selection = RGB(173, 214, 255);
        p.error = RGB(190, 30, 30);
        p.dim = RGB(118, 118, 118);
        p.faint = RGB(176, 176, 176);
        p.faceDim = RGB(96, 96, 96);
        p.faceFaint = RGB(150, 150, 150);
        p.ctl = RGB(253, 253, 253);
        p.ctlBorder = RGB(188, 188, 188);
        p.added = RGB(40, 160, 70);
        p.changed = RGB(222, 130, 0);
        p.removed = RGB(210, 60, 60);
        p.depot = RGB(40, 110, 220);
    }
    p.yours = p.added;  // your side of the diff is the green of added lines
    return p;
}

bool systemUsesDarkMode() {
    DWORD v = 1, size = sizeof(v);
    if (RegGetValueW(HKEY_CURRENT_USER, L"Software\\Microsoft\\Windows\\CurrentVersion\\Themes\\Personalize",
                     L"AppsUseLightTheme", RRF_RT_REG_DWORD, nullptr, &v, &size) != ERROR_SUCCESS)
        return false;
    return v == 0;
}

void themeInit() {
    HMODULE ux = LoadLibraryExW(L"uxtheme.dll", nullptr, LOAD_LIBRARY_SEARCH_SYSTEM32);
    if (!ux) return;
    pRefreshPolicy = (RefreshPolicyFn)(void*)GetProcAddress(ux, MAKEINTRESOURCEA(104));
    pAllowDarkModeForWindow = (AllowDarkModeForWindowFn)(void*)GetProcAddress(ux, MAKEINTRESOURCEA(133));
    pSetPreferredAppMode = (SetPreferredAppModeFn)(void*)GetProcAddress(ux, MAKEINTRESOURCEA(135));
    pFlushMenuThemes = (FlushMenuThemesFn)(void*)GetProcAddress(ux, MAKEINTRESOURCEA(136));
    if (!g_menuHook) g_menuHook = SetWindowsHookExW(WH_CALLWNDPROCRET, menuHookProc, nullptr, GetCurrentThreadId());
}

void themeSetDpi(int dpi) { g_edge = dpi >= 144 ? MulDiv(1, dpi, 96) : 1; }

void themeSetAppDark(bool dark) {
    if (pSetPreferredAppMode) pSetPreferredAppMode(dark ? ForceDark : ForceLight);
    if (pRefreshPolicy) pRefreshPolicy();
    if (pFlushMenuThemes) pFlushMenuThemes();
}

void themeWindow(HWND hwnd, bool dark) {
    if (pAllowDarkModeForWindow) pAllowDarkModeForWindow(hwnd, dark);
    BOOL on = dark;
    // 20 = DWMWA_USE_IMMERSIVE_DARK_MODE; 19 on Windows 10 before 20H1.
    if (FAILED(DwmSetWindowAttribute(hwnd, 20, &on, sizeof(on)))) DwmSetWindowAttribute(hwnd, 19, &on, sizeof(on));
    squareCorners(hwnd);
    SetWindowTheme(hwnd, dark ? L"DarkMode_Explorer" : nullptr, nullptr);
    SendMessageW(hwnd, WM_THEMECHANGED, 0, 0);
}

namespace {

// A text box or list in a dialog: Windows' sunken edge is replaced by a border
// one pixel wide, which this draws in our colours (accent while it has the focus).
LRESULT CALLBACK outlineProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp, UINT_PTR id, DWORD_PTR) {
    switch (msg) {
    case WM_NCPAINT: {
        LRESULT r = DefSubclassProc(hwnd, msg, wp, lp);  // scroll bars
        RECT wr;
        GetWindowRect(hwnd, &wr);
        OffsetRect(&wr, -wr.left, -wr.top);
        HDC dc = GetWindowDC(hwnd);
        HBRUSH b = CreateSolidBrush(GetFocus() == hwnd ? g_dlgPal.accent : g_dlgPal.ctlBorder);
        FrameRect(dc, &wr, b);
        DeleteObject(b);
        ReleaseDC(hwnd, dc);
        return r;
    }
    case WM_SETFOCUS:
    case WM_KILLFOCUS: {
        LRESULT r = DefSubclassProc(hwnd, msg, wp, lp);
        RedrawWindow(hwnd, nullptr, nullptr, RDW_FRAME | RDW_INVALIDATE);
        return r;
    }
    case WM_NCDESTROY: RemoveWindowSubclass(hwnd, outlineProc, id); break;
    }
    return DefSubclassProc(hwnd, msg, wp, lp);
}

void outlineControl(HWND c) {
    const LONG ex = GetWindowLongW(c, GWL_EXSTYLE);
    if (ex & WS_EX_CLIENTEDGE) {
        SetWindowLongW(c, GWL_EXSTYLE, ex & ~WS_EX_CLIENTEDGE);
        SetWindowLongW(c, GWL_STYLE, GetWindowLongW(c, GWL_STYLE) | WS_BORDER);
        SetWindowPos(c, nullptr, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_FRAMECHANGED);
    }
    SetWindowSubclass(c, outlineProc, 1, 0);
}

// A push button in a dialog: owner-drawn buttons are not told about the mouse,
// so this notes when it is over one and has it repainted.
LRESULT CALLBACK hoverProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp, UINT_PTR id, DWORD_PTR) {
    switch (msg) {
    case WM_MOUSEMOVE:
        if (!GetPropW(hwnd, kHotProp)) {
            SetPropW(hwnd, kHotProp, (HANDLE)(INT_PTR)1);
            TRACKMOUSEEVENT tme = {sizeof(tme), TME_LEAVE, hwnd, 0};
            TrackMouseEvent(&tme);
            InvalidateRect(hwnd, nullptr, FALSE);
        }
        break;
    case WM_MOUSELEAVE:
        RemovePropW(hwnd, kHotProp);
        InvalidateRect(hwnd, nullptr, FALSE);
        break;
    case WM_NCDESTROY:
        RemovePropW(hwnd, kHotProp);
        RemoveWindowSubclass(hwnd, hoverProc, id);
        break;
    }
    return DefSubclassProc(hwnd, msg, wp, lp);
}

}  // namespace

void themeDialog(HWND dlg, const Palette& p) {
    g_dlgPal = p;
    themeWindow(dlg, p.dark);
    squareCorners(dlg);
    for (HWND c = GetWindow(dlg, GW_CHILD); c; c = GetWindow(c, GW_HWNDNEXT)) {
        wchar_t cls[32] = {};
        GetClassNameW(c, cls, 32);
        LONG style = GetWindowLongW(c, GWL_STYLE);
        if (pAllowDarkModeForWindow) pAllowDarkModeForWindow(c, p.dark);
        if (lstrcmpiW(cls, L"Button") == 0) {
            LONG kind = style & BS_TYPEMASK;
            bool textual = kind == BS_CHECKBOX || kind == BS_AUTOCHECKBOX || kind == BS_RADIOBUTTON ||
                           kind == BS_AUTORADIOBUTTON || kind == BS_GROUPBOX || kind == BS_3STATE ||
                           kind == BS_AUTO3STATE;
            // Themed check boxes ignore WM_CTLCOLORSTATIC text colour, so in
            // dark mode they are drawn unthemed (still crisp, and readable).
            // Classic (unthemed) controls are square in every Windows version.
            if (textual) {
                SetWindowTheme(c, L"", L"");
            } else if (kind == BS_PUSHBUTTON || kind == BS_DEFPUSHBUTTON) {
                // Push buttons are drawn by themeDrawDialogButton; remember which is the default.
                SetWindowLongPtrW(c, GWLP_USERDATA, kind == BS_DEFPUSHBUTTON ? 1 : 0);
                SetWindowLongW(c, GWL_STYLE, (style & ~BS_TYPEMASK) | BS_OWNERDRAW);
                SetWindowSubclass(c, hoverProc, 1, 0);
            }
        } else if (lstrcmpiW(cls, L"ComboBox") == 0) {
            SetWindowTheme(c, L"", L"");
        } else if (lstrcmpiW(cls, L"Edit") == 0) {
            SetWindowTheme(c, L"", L"");
            outlineControl(c);
        } else if (lstrcmpiW(cls, L"SysListView32") == 0) {
            outlineControl(c);
            SetWindowTheme(c, p.dark ? L"DarkMode_Explorer" : L"Explorer", nullptr);
            SendMessageW(c, LVM_SETBKCOLOR, 0, (LPARAM)p.bg);
            SendMessageW(c, LVM_SETTEXTBKCOLOR, 0, (LPARAM)p.bg);
            SendMessageW(c, LVM_SETTEXTCOLOR, 0, (LPARAM)p.fg);
            HWND hdr = (HWND)SendMessageW(c, LVM_GETHEADER, 0, 0);
            if (hdr) SetWindowTheme(hdr, p.dark ? L"DarkMode_ItemsView" : nullptr, nullptr);
        } else {
            SetWindowTheme(c, p.dark ? L"DarkMode_Explorer" : nullptr, nullptr);
        }
        SendMessageW(c, WM_THEMECHANGED, 0, 0);
    }
    InvalidateRect(dlg, nullptr, TRUE);
}

INT_PTR themeCtlColor(UINT msg, WPARAM wp, const Palette& p) {
    HDC dc = (HDC)wp;
    switch (msg) {
    case WM_CTLCOLORDLG:
    case WM_CTLCOLORSTATIC:
    case WM_CTLCOLORBTN:
        SetTextColor(dc, p.faceText);
        SetBkColor(dc, p.face);
        return (INT_PTR)brushFor(g_faceBrush, g_faceCol, p.face);
    case WM_CTLCOLOREDIT:
    case WM_CTLCOLORLISTBOX:
        SetTextColor(dc, p.fg);
        SetBkColor(dc, p.bg);
        return (INT_PTR)brushFor(g_bgBrush, g_bgCol, p.bg);
    }
    return 0;
}

bool themeMenuBarMessage(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp, LRESULT* result, const Palette& p) {
    switch (msg) {
    case WM_UAHDRAWMENU: {
        UAHMENU* m = (UAHMENU*)lp;
        RECT r;
        if (menuBarRect(hwnd, r)) FillRect(m->hdc, &r, brushFor(g_faceBrush, g_faceCol, p.face));
        *result = 0;
        return true;
    }
    case WM_UAHDRAWMENUITEM: {
        UAHDRAWMENUITEM* d = (UAHDRAWMENUITEM*)lp;
        wchar_t text[256] = {};
        MENUITEMINFOW mii = {sizeof(mii)};
        mii.fMask = MIIM_STRING;
        mii.dwTypeData = text;
        mii.cch = 255;
        GetMenuItemInfoW(d->um.hmenu, d->umi.iPosition, TRUE, &mii);
        const UINT st = d->dis.itemState;
        const bool hot = (st & (ODS_HOTLIGHT | ODS_SELECTED)) != 0;
        FillRect(d->um.hdc, &d->dis.rcItem,
                 hot ? brushFor(g_hotBrush, g_hotCol, p.hot) : brushFor(g_faceBrush, g_faceCol, p.face));
        SetBkMode(d->um.hdc, TRANSPARENT);
        SetTextColor(d->um.hdc, (st & (ODS_GRAYED | ODS_DISABLED)) ? p.faceFaint : p.faceText);
        DrawTextW(d->um.hdc, text, -1, &d->dis.rcItem,
                  DT_CENTER | DT_SINGLELINE | DT_VCENTER | ((st & ODS_NOACCEL) ? DT_HIDEPREFIX : 0));
        *result = 0;
        return true;
    }
    case WM_NCPAINT:
    case WM_NCACTIVATE:
        *result = DefWindowProcW(hwnd, msg, wp, lp);
        paintMenuBarLine(hwnd, p);
        return true;
    }
    return false;
}

namespace {
ULONG_PTR g_gdiplusToken = 0;
}

void gdiplusStart() {
    Gdiplus::GdiplusStartupInput in;
    Gdiplus::GdiplusStartup(&g_gdiplusToken, &in, nullptr);
}

void gdiplusStop() {
    if (g_gdiplusToken) Gdiplus::GdiplusShutdown(g_gdiplusToken);
    g_gdiplusToken = 0;
}

// The colour of a file type: families share one (C and C++ blue, scripts
// green ...); any other extension gets a hue of its own from its letters.
// ---------------------------------------------------------------- shapes with smooth edges
//
// What the glyphs and icons below are made of, on either kind of device
// context: GDI+ draws them on a real one, the DirectX renderer on a virtual
// one (vgdi.h). Coordinates are pixels with (0, 0) at the corner of the first.

namespace {

struct Fpt {
    float x, y;
};

class Shapes {
public:
    // `half`: (0, 0) is the corner of the first pixel; false: its middle (GDI+ as it comes).
    explicit Shapes(HDC dc, bool half = true) {
        if (vg::isVirtual(dc)) {
            int ox = 0, oy = 0;
            list_ = vg::target(dc, &ox, &oy);
            ox_ = (float)ox + (half ? 0.0f : 0.5f);
            oy_ = (float)oy + (half ? 0.0f : 0.5f);
        } else if (g_gdiplusToken) {
            gr_.reset(new Gdiplus::Graphics(dc));
            gr_->SetSmoothingMode(Gdiplus::SmoothingModeAntiAlias);
            if (half) gr_->SetPixelOffsetMode(Gdiplus::PixelOffsetModeHalf);
        }
    }
    bool ok() const { return list_ || gr_; }

    // A filled shape without dents (the corners in order).
    void fill(const Fpt* p, int n, COLORREF c) {
        if (n < 3) return;
        if (gr_) {
            Gdiplus::SolidBrush b(color(c));
            gr_->FillPolygon(&b, (const Gdiplus::PointF*)p, n);
            return;
        }
        if (!list_) return;
        for (int i = 1; i + 1 < n; i++)
            list_->triangle(ox_ + p[0].x, oy_ + p[0].y, ox_ + p[i].x, oy_ + p[i].y, ox_ + p[i + 1].x, oy_ + p[i + 1].y, c);
        // The edges again as smooth lines, half a pixel inside, so that they are not jagged.
        float mx = 0, my = 0;
        for (int i = 0; i < n; i++) {
            mx += p[i].x;
            my += p[i].y;
        }
        mx /= (float)n;
        my /= (float)n;
        for (int i = 0; i < n; i++) {
            const Fpt a = p[i], b = p[(i + 1) % n];
            float nx = -(b.y - a.y), ny = b.x - a.x;
            const float len = sqrtf(nx * nx + ny * ny);
            if (len < 0.01f) continue;
            nx /= len;
            ny /= len;
            if ((mx - a.x) * nx + (my - a.y) * ny < 0) {
                nx = -nx;
                ny = -ny;
            }
            list_->line(ox_ + a.x + nx * 0.5f, oy_ + a.y + ny * 0.5f, ox_ + b.x + nx * 0.5f, oy_ + b.y + ny * 0.5f, 1.0f, c);
        }
    }
    // Lines from point to point, `w` thick; `closed`: and back to the first; `round`: with round ends and corners.
    void stroke(const Fpt* p, int n, COLORREF c, float w, bool closed, bool round) {
        if (n < 2) return;
        if (gr_) {
            Gdiplus::Pen pen(color(c), w);
            if (round) {
                pen.SetStartCap(Gdiplus::LineCapRound);
                pen.SetEndCap(Gdiplus::LineCapRound);
                pen.SetLineJoin(Gdiplus::LineJoinRound);
            }
            if (closed) gr_->DrawPolygon(&pen, (const Gdiplus::PointF*)p, n);
            else gr_->DrawLines(&pen, (const Gdiplus::PointF*)p, n);
            return;
        }
        if (!list_) return;
        const int segments = closed ? n : n - 1;
        for (int i = 0; i < segments; i++) {
            const Fpt a = p[i], b = p[(i + 1) % n];
            list_->line(ox_ + a.x, oy_ + a.y, ox_ + b.x, oy_ + b.y, w, c);
        }
        // Where two lines meet, a disc fills the notch between them.
        for (int i = 0; i < n; i++) {
            const bool end = !closed && (i == 0 || i == n - 1);
            if (end && !round) continue;
            list_->disc(ox_ + p[i].x, oy_ + p[i].y, w / 2.0f, c);
        }
    }
    void line(float x0, float y0, float x1, float y1, COLORREF c, float w) {
        const Fpt p[2] = {{x0, y0}, {x1, y1}};
        stroke(p, 2, c, w, false, false);
    }
    void disc(float cx, float cy, float r, COLORREF c) {
        if (gr_) {
            Gdiplus::SolidBrush b(color(c));
            gr_->FillEllipse(&b, cx - r, cy - r, 2 * r, 2 * r);
        } else if (list_) {
            list_->disc(ox_ + cx, oy_ + cy, r, c);
        }
    }
    // A circle's outline, `w` thick, its middle at `r` from the centre.
    void ring(float cx, float cy, float r, float w, COLORREF c) {
        if (gr_) {
            Gdiplus::Pen pen(color(c), w);
            gr_->DrawEllipse(&pen, cx - r, cy - r, 2 * r, 2 * r);
        } else if (list_) {
            list_->ring(ox_ + cx, oy_ + cy, r + w / 2.0f, w, c);
        }
    }
    void box(float x, float y, float w, float h, COLORREF c) {
        if (gr_) {
            Gdiplus::SolidBrush b(color(c));
            gr_->FillRectangle(&b, x, y, w, h);
        } else if (list_) {
            list_->rect(ox_ + x, oy_ + y, w, h, c);
        }
    }
    // The band between two curves that run from the left edge to the right
    // one, each an S: `top` from (x0, a0) to (x1, b0), `bottom` from (x0, a1)
    // to (x1, b1); filled, with a line `penW` thick just inside either curve.
    void band(float x0, float x1, float a0, float a1, float b0, float b1, COLORREF fillC, COLORREF edgeC, float penW) {
        const float mid = (x0 + x1) / 2.0f, h = penW / 2.0f;
        if (gr_) {
            Gdiplus::GraphicsPath path;
            path.AddBezier(x0, a0, mid, a0, mid, b0, x1, b0);
            path.AddLine(x1, b0, x1, b1);
            path.AddBezier(x1, b1, mid, b1, mid, a1, x0, a1);
            path.CloseFigure();
            Gdiplus::SolidBrush br(color(fillC));
            gr_->FillPath(&br, &path);
            Gdiplus::Pen pen(color(edgeC), penW);
            gr_->DrawBezier(&pen, x0, a0 + h, mid, a0 + h, mid, b0 + h, x1, b0 + h);
            gr_->DrawBezier(&pen, x0, a1 - h, mid, a1 - h, mid, b1 - h, x1, b1 - h);
            return;
        }
        if (!list_) return;
        // Both curves have the same x at the same step, so the band is a row of upright strips.
        const int steps = 32;
        Fpt top[steps + 1], bottom[steps + 1];
        for (int i = 0; i <= steps; i++) {
            const float t = (float)i / (float)steps, u = 1.0f - t;
            const float k0 = u * u * u, k1 = 3 * u * u * t, k2 = 3 * u * t * t, k3 = t * t * t;
            const float x = k0 * x0 + (k1 + k2) * mid + k3 * x1;
            top[i] = {x, (k0 + k1) * a0 + (k2 + k3) * b0};
            bottom[i] = {x, (k0 + k1) * a1 + (k2 + k3) * b1};
        }
        for (int i = 0; i < steps; i++) {
            const Fpt q[4] = {top[i], top[i + 1], bottom[i + 1], bottom[i]};
            list_->triangle(ox_ + q[0].x, oy_ + q[0].y, ox_ + q[1].x, oy_ + q[1].y, ox_ + q[2].x, oy_ + q[2].y, fillC);
            list_->triangle(ox_ + q[0].x, oy_ + q[0].y, ox_ + q[2].x, oy_ + q[2].y, ox_ + q[3].x, oy_ + q[3].y, fillC);
        }
        for (int i = 0; i <= steps; i++) {
            top[i].y += h;
            bottom[i].y -= h;
        }
        stroke(top, steps + 1, edgeC, penW, false, false);
        stroke(bottom, steps + 1, edgeC, penW, false, false);
    }

private:
    static Gdiplus::Color color(COLORREF c) { return Gdiplus::Color(255, GetRValue(c), GetGValue(c), GetBValue(c)); }
    gfx::DrawList* list_ = nullptr;
    float ox_ = 0, oy_ = 0;
    std::unique_ptr<Gdiplus::Graphics> gr_;
};

}  // namespace

static COLORREF fileTypeColor(const std::wstring& e) {
    struct Fam { const wchar_t* exts; COLORREF c; };
    static const Fam kFams[] = {
        {L" c h ", RGB(0x55, 0x6B, 0xC8)},
        {L" cpp cc cxx hpp hh hxx inl ipp tpp ", RGB(0x3E, 0x7B, 0xD6)},
        {L" cs csx ", RGB(0x2E, 0x9E, 0x5B)},
        {L" js mjs cjs jsx ", RGB(0xD4, 0xA0, 0x17)},
        {L" ts tsx ", RGB(0x31, 0x78, 0xC6)},
        {L" py pyw pyi ", RGB(0x37, 0x76, 0xAB)},
        {L" ps1 psm1 psd1 ", RGB(0x2B, 0x5E, 0xA8)},
        {L" bat cmd sh bash zsh ", RGB(0x4E, 0x9A, 0x06)},
        {L" json jsonc json5 ", RGB(0xE0, 0x8A, 0x1E)},
        {L" xml xaml xsd xsl config csproj vcxproj props targets filters sln ", RGB(0xC0, 0x5A, 0x2C)},
        {L" html htm xhtml ", RGB(0xE3, 0x4F, 0x26)},
        {L" css scss sass less ", RGB(0x8E, 0x4E, 0xC6)},
        {L" md markdown rst ", RGB(0x50, 0x5A, 0x66)},
        {L" txt log text ", RGB(0x7A, 0x80, 0x88)},
        {L" ini cfg conf toml yaml yml env editorconfig gitignore gitattributes ", RGB(0x6B, 0x75, 0x85)},
        {L" png jpg jpeg gif bmp ico svg webp tga dds psd ", RGB(0xC2, 0x3B, 0x8A)},
        {L" uasset umap uproject uplugin ", RGB(0x30, 0x30, 0x38)},
        {L" rs ", RGB(0xB7, 0x41, 0x0E)},
        {L" go ", RGB(0x00, 0x9C, 0xC8)},
        {L" java kt kts ", RGB(0xB0, 0x72, 0x19)},
        {L" lua ", RGB(0x00, 0x00, 0x80)},
        {L" sql ", RGB(0xCC, 0x64, 0x2C)},
        {L" csv tsv xlsx xls ", RGB(0x21, 0x73, 0x46)},
        {L" pdf ", RGB(0xD0, 0x2A, 0x2A)},
        {L" zip 7z rar gz tar ", RGB(0x8A, 0x6D, 0x3B)},
        {L" exe dll lib obj pdb ", RGB(0x55, 0x55, 0x60)},
        {L" hlsl glsl shader usf ush fx ", RGB(0x2A, 0x8A, 0x8A)},
    };
    const std::wstring key = L" " + e + L" ";
    for (const Fam& f : kFams)
        if (wcsstr(f.exts, key.c_str())) return f.c;
    if (e.empty()) return RGB(0x8A, 0x90, 0x98);
    unsigned h = 2166136261u;
    for (wchar_t ch : e) h = (h ^ (unsigned)ch) * 16777619u;
    const float hue = (float)(h % 360), s = 0.55f, l = 0.45f;  // HSL to RGB
    auto f = [&](float n) {
        const float k = fmodf(n + hue / 30.0f, 12.0f), a = s * std::min(l, 1 - l);
        return (BYTE)(255 * (l - a * std::max(-1.0f, std::min({k - 3, 9 - k, 1.0f}))));
    };
    return RGB(f(0), f(8), f(4));
}

// What a type's icon says: a short label (three characters at most, so it
// stays readable at list size) or, for pictures and plain text, a drawing.
static std::wstring fileTypeLabel(const std::wstring& e) {
    struct Lab { const wchar_t* exts; const wchar_t* label; };
    static const Lab kLabels[] = {
        {L" c ", L"C"},
        {L" h hh hpp hxx ", L"H"},
        {L" cpp cc cxx c++ ", L"C++"},
        {L" cs csx ", L"C#"},
        {L" js mjs cjs jsx ", L"JS"},
        {L" ts tsx ", L"TS"},
        {L" py pyw pyi ", L"PY"},
        {L" ps1 psm1 psd1 ", L"PS"},
        {L" bat cmd sh bash zsh ", L">_"},
        {L" json jsonc json5 ", L"{}"},
        {L" xml xaml xsd xsl config csproj vcxproj props targets filters resx manifest ", L"</>"},
        {L" html htm xhtml ", L"<>"},
        {L" css scss sass less ", L"#"},
        {L" md markdown ", L"M\x2193"},
        {L" yaml yml ", L"YML"},
        {L" toml ", L"TML"},
        {L" uasset umap uproject uplugin ", L"UE"},
        {L" java ", L"J"},
        {L" kt kts ", L"KT"},
        {L" hlsl glsl shader usf ush fx ", L"FX"},
        {L" sln ", L"SLN"},
    };
    const std::wstring key = L" " + e + L" ";
    for (const Lab& l : kLabels)
        if (wcsstr(l.exts, key.c_str())) return l.label;
    std::wstring s = e.size() > 3 ? e.substr(0, 3) : e;
    for (wchar_t& ch : s) ch = (wchar_t)towupper(ch);
    return s;
}

static bool fileTypeIsPicture(const std::wstring& e) {
    return wcsstr(L" png jpg jpeg gif bmp ico svg webp tga dds psd tif tiff exr hdr ", (L" " + e + L" ").c_str()) != nullptr;
}

static bool fileTypeIsText(const std::wstring& e) {
    return e.empty() || wcsstr(L" txt log text ", (L" " + e + L" ").c_str()) != nullptr;
}

HICON themeFileTypeIcon(const std::wstring& extIn, int size) {
    using namespace Gdiplus;
    if (!g_gdiplusToken || size < 8) return nullptr;
    std::wstring ext = extIn;
    for (wchar_t& ch : ext) ch = (wchar_t)towlower(ch);
    const COLORREF c = fileTypeColor(ext);
    // Light colours (JavaScript's yellow) take dark ink, the rest white.
    const float lum = (0.299f * GetRValue(c) + 0.587f * GetGValue(c) + 0.114f * GetBValue(c)) / 255.0f;
    const Color inkCol = lum > 0.62f ? Color(255, 32, 32, 36) : Color(255, 255, 255, 255);
    auto shade = [&](COLORREF to, float t) {  // t of `to`
        return Color(255, (BYTE)(GetRValue(c) * (1 - t) + GetRValue(to) * t), (BYTE)(GetGValue(c) * (1 - t) + GetGValue(to) * t),
                     (BYTE)(GetBValue(c) * (1 - t) + GetBValue(to) * t));
    };
    Bitmap bmp(size, size, PixelFormat32bppARGB);
    {
        Graphics gr(&bmp);
        gr.Clear(Color(0, 0, 0, 0));
        gr.SetSmoothingMode(SmoothingModeAntiAlias);
        gr.SetPixelOffsetMode(PixelOffsetModeHalf);
        gr.SetTextRenderingHint(TextRenderingHintAntiAliasGridFit);
        const float S = (float)size, u = S / 16.0f;
        // The page, in the type's colour, its top right corner folded over.
        const float l = 1.5f * u, r = 14.5f * u, t = 0.5f * u, b = 15.5f * u, fold = 4.5f * u;
        GraphicsPath page;
        page.AddLine(l, t, r - fold, t);
        page.AddLine(r - fold, t, r, t + fold);
        page.AddLine(r, t + fold, r, b);
        page.AddLine(r, b, l, b);
        page.CloseFigure();
        SolidBrush fill(shade(RGB(0, 0, 0), 0.0f));
        gr.FillPath(&fill, &page);
        // The outline: darker than the page, or lighter for very dark types (so they still stand out on a dark theme).
        Pen edge(lum < 0.28f ? shade(RGB(255, 255, 255), 0.40f) : shade(RGB(0, 0, 0), 0.30f), std::max(1.0f, 0.8f * u));
        edge.SetLineJoin(LineJoinRound);
        gr.DrawPath(&edge, &page);
        GraphicsPath dog;
        dog.AddLine(r - fold, t, r - fold, t + fold);
        dog.AddLine(r - fold, t + fold, r, t + fold);
        dog.CloseFigure();
        SolidBrush dogFill(shade(RGB(255, 255, 255), 0.45f));
        gr.FillPath(&dogFill, &dog);
        gr.DrawPath(&edge, &dog);
        SolidBrush ink(inkCol);
        // The lower part of the page carries the label or the drawing; the top
        // right is left to the source-control mark (drawStatusMark), which
        // sits there over the folded corner.
        const float ax = l + 1.0f * u, aw = (r - l) - 2.0f * u, ay = t + fold + 3.0f * u, ah = b - 0.8f * u - ay;
        if (fileTypeIsPicture(ext)) {
            // A picture: a sun (on the left, away from the mark) over two hills.
            gr.FillEllipse(&ink, ax + aw * 0.04f, ay, aw * 0.30f, aw * 0.30f);
            PointF hills[5] = {{ax, ay + ah}, {ax + aw * 0.32f, ay + ah * 0.38f}, {ax + aw * 0.55f, ay + ah * 0.72f},
                               {ax + aw * 0.75f, ay + ah * 0.52f}, {ax + aw, ay + ah}};
            gr.FillPolygon(&ink, hills, 5);
        } else if (fileTypeIsText(ext)) {
            // Plain text: lines of it.
            const float th = std::max(1.0f, 1.3f * u);
            for (int i = 0; i < 4; i++) {
                const float y = ay + ah * (0.12f + 0.27f * i);
                const float w = i == 3 ? aw * 0.6f : aw;
                gr.FillRectangle(&ink, ax, y - th / 2, w, th);
            }
        } else {
            const std::wstring label = fileTypeLabel(ext);
            FontFamily fam(L"Segoe UI");
            StringFormat sf(StringFormat::GenericTypographic());
            sf.SetAlignment(StringAlignmentCenter);
            sf.SetLineAlignment(StringAlignmentCenter);
            sf.SetFormatFlags(StringFormatFlagsNoWrap | StringFormatFlagsNoClip | StringFormatFlagsMeasureTrailingSpaces);
            const float wide = aw + 1.5f * u;  // letters may reach the page's edge
            // One size for every label at this icon size, so the letters are
            // the same height from type to type: the largest at which the
            // two-character labels fit. Kept per icon size.
            static std::vector<std::pair<int, float>> emBySize;
            float em = 0;
            for (const auto& e : emBySize)
                if (e.first == size) em = e.second;
            if (em <= 0) {
                static const wchar_t* const kWidest[] = {L"C#", L"PS", L"JS", L"TS", L"PY", L"UE", L"GO", L"RS", L"KT", L"FX",
                                                         L"{}", L"<>", L">_", L"M\x2193"};
                em = ah * 1.15f;
                RectF box;
                for (; em > 3.0f; em -= 0.25f) {
                    Font probe(&fam, em, FontStyleBold, UnitPixel);
                    bool fits = true;
                    for (const wchar_t* w : kWidest) {
                        gr.MeasureString(w, -1, &probe, PointF(0, 0), &sf, &box);
                        if (box.Width > wide) {
                            fits = false;
                            break;
                        }
                    }
                    if (fits) break;
                }
                emBySize.push_back({size, em});
            }
            Font font(&fam, em, FontStyleBold, UnitPixel);
            // Wider labels (three characters: C++, YML, EXE) are narrowed to fit, never made shorter.
            RectF box;
            gr.MeasureString(label.c_str(), -1, &font, PointF(0, 0), &sf, &box);
            const float squeeze = box.Width > wide ? wide / box.Width : 1.0f;
            const float cx = (l + r) / 2.0f;
            gr.TranslateTransform(cx, 0);
            gr.ScaleTransform(squeeze, 1.0f);
            gr.TranslateTransform(-cx, 0);
            // Segoe's cap height sits a little high in its line: nudge it down to look centred.
            gr.DrawString(label.c_str(), -1, &font, RectF(l - 1.0f * u, ay + 0.06f * em, (r - l) + 2.0f * u, ah), &sf, &ink);
            gr.ResetTransform();
        }
    }
    HICON icon = nullptr;
    bmp.GetHICON(&icon);
    return icon;
}

void drawDiffBand(HDC dc, int W, float a0, float a1, float b0, float b1, COLORREF fill, COLORREF edge, float penW) {
    if (W < 2) return;
    Shapes sh(dc);
    if (!sh.ok()) return;
    if (a1 < a0 + penW) a1 = a0 + penW;
    if (b1 < b0 + penW) b1 = b0 + penW;
    // Run a little past both sides so the curves meet the panes' lines cleanly;
    // the borders sit just inside the band, exactly where the panes draw theirs.
    sh.band(-1.0f, (float)W + 1.0f, a0, a1, b0, b1, fill, edge, penW);
}

// ---------------------------------------------------------------- buttons

namespace {

COLORREF mixc(COLORREF a, COLORREF b, float t) {  // t of a
    return RGB((int)(GetRValue(a) * t + GetRValue(b) * (1 - t)), (int)(GetGValue(a) * t + GetGValue(b) * (1 - t)),
               (int)(GetBValue(a) * t + GetBValue(b) * (1 - t)));
}


}  // namespace

// Flat and square: an outline one pixel wide and a fill. The fill is what
// changes: lighter or darker under the mouse, more so while held, tinted for a
// toggle that is on.
void drawButton(HDC dc, const RECT& rc, ButtonState st, const Palette& p, COLORREF tint) {
    auto fill = [&](int l, int t, int r, int b, COLORREF c) {
        if (r <= l || b <= t) return;
        RECT x = {l, t, r, b};
        SetBkColor(dc, c);
        ExtTextOutW(dc, 0, 0, ETO_OPAQUE, &x, L"", 0, nullptr);
    };
    COLORREF face = p.ctl, edge = p.ctlBorder;
    switch (st) {
    case BTN_HOT: face = p.hot; break;
    case BTN_PRESSED: face = p.pressed; break;
    case BTN_LATCHED:
        face = mixc(tint, p.ctl, 0.20f);
        edge = tint;
        break;
    case BTN_LATCHED_HOT:
        face = mixc(tint, p.ctl, 0.32f);
        edge = tint;
        break;
    default: break;
    }
    fill(rc.left, rc.top, rc.right, rc.bottom, edge);
    fill(rc.left + g_edge, rc.top + g_edge, rc.right - g_edge, rc.bottom - g_edge, face);
}

void drawGhostButton(HDC dc, const RECT& rc, ButtonState st, const Palette& p) {
    if (st != BTN_HOT && st != BTN_PRESSED) return;
    SetBkColor(dc, st == BTN_PRESSED ? p.pressed : p.hot);
    ExtTextOutW(dc, 0, 0, ETO_OPAQUE, &rc, L"", 0, nullptr);
}

void drawGlyph(HDC dc, const RECT& rc, Glyph gl, COLORREF c1, COLORREF c2, bool pushed) {
    Shapes sh(dc);
    if (!sh.ok()) return;
    const float w = (float)(rc.right - rc.left), h = (float)(rc.bottom - rc.top);
    (void)pushed;  // flat buttons do not move their glyph
    const float cx = rc.left + w / 2.0f, cy = rc.top + h / 2.0f;
    const float s = (w < h ? w : h) * 0.40f;  // half the glyph's size
    // Triangles: the bounding box is centred, then nudged a little toward the
    // point, because the eye puts a triangle's middle nearer its flat side.
    const float nudge = s * 0.18f;
    switch (gl) {
    case GLYPH_LEFT: {
        Fpt pt[3] = {{cx + s * 0.85f - nudge, cy - s}, {cx + s * 0.85f - nudge, cy + s}, {cx - s * 0.85f - nudge, cy}};
        sh.fill(pt, 3, c1);
        break;
    }
    case GLYPH_RIGHT: {
        Fpt pt[3] = {{cx - s * 0.85f + nudge, cy - s}, {cx - s * 0.85f + nudge, cy + s}, {cx + s * 0.85f + nudge, cy}};
        sh.fill(pt, 3, c1);
        break;
    }
    case GLYPH_BOTH: {
        Fpt l[3] = {{cx, cy - s}, {cx, cy + s}, {cx - s, cy}};
        Fpt r[3] = {{cx, cy - s}, {cx + s, cy}, {cx, cy + s}};
        sh.fill(l, 3, c1);
        sh.fill(r, 3, c2);
        break;
    }
    case GLYPH_UP: {
        Fpt pt[3] = {{cx - s, cy + s * 0.6f - nudge}, {cx + s, cy + s * 0.6f - nudge}, {cx, cy - s * 0.6f - nudge}};
        sh.fill(pt, 3, c1);
        break;
    }
    case GLYPH_DOWN: {
        Fpt pt[3] = {{cx - s, cy - s * 0.6f + nudge}, {cx + s, cy - s * 0.6f + nudge}, {cx, cy + s * 0.6f + nudge}};
        sh.fill(pt, 3, c1);
        break;
    }
    case GLYPH_CLOSE: {
        const float pen = w < 16 ? 1.3f : w / 11.0f;  // square ends
        float k = s * 0.75f;
        sh.line(cx - k, cy - k, cx + k, cy + k, c1, pen);
        sh.line(cx + k, cy - k, cx - k, cy + k, c1, pen);
        break;
    }
    }
}

// ---------------------------------------------------------------- status icons

// `markOnly`: just the mark of the state, for over an icon that is drawn already.
static void statusIconDraw(HDC dc, const RECT& rc, StatusIcon icon, const Palette& p, bool markOnly) {
    if (icon == ICON_NONE) return;
    if (markOnly && (icon == ICON_FILE || icon == ICON_FILES || icon == ICON_CHANGELIST || icon == ICON_FOLDED || icon == ICON_UNFOLDED)) return;
    Shapes sh(dc);
    if (!sh.ok()) return;
    const float w = (float)(rc.right - rc.left), h = (float)(rc.bottom - rc.top);
    const float s = w < h ? w : h, u = s / 16.0f;  // one unit: a pixel at 100%
    const float x = rc.left + (w - s) / 2.0f, y = rc.top + (h - s) / 2.0f;
    const float line = u < 1.0f ? 1.0f : u;

    if (icon == ICON_FOLDED || icon == ICON_UNFOLDED) {
        const float cx = x + 8 * u, cy = y + 8 * u, a = 2.5f * u, b = 4.5f * u;
        Fpt right[3] = {{cx - a * 0.6f, cy - b}, {cx + a, cy}, {cx - a * 0.6f, cy + b}};
        Fpt down[3] = {{cx - b, cy - a * 0.6f}, {cx, cy + a}, {cx + b, cy - a * 0.6f}};
        sh.stroke(icon == ICON_FOLDED ? right : down, 3, p.dim, 1.3f * line, false, true);
        return;
    }
    if (icon == ICON_CHANGELIST) {
        // P4V's sign for a pending changelist: a triangle.
        Fpt t[3] = {{x + 8 * u, y + 2.5f * u}, {x + 14 * u, y + 13.5f * u}, {x + 2 * u, y + 13.5f * u}};
        sh.fill(t, 3, mixc(p.depot, p.bg, 0.28f));
        sh.stroke(t, 3, p.depot, 1.4f * line, true, false);
        return;
    }

    // The sheet of paper, corner folded; two of them for "several files".
    const bool ghost = icon == ICON_MISSING;
    auto sheet = [&](float dx, float dy) {
        Fpt pg[5] = {{x + dx + 3 * u, y + dy + 1.5f * u},
                        {x + dx + 9 * u, y + dy + 1.5f * u},
                        {x + dx + 12.5f * u, y + dy + 5 * u},
                        {x + dx + 12.5f * u, y + dy + 14.5f * u},
                        {x + dx + 3 * u, y + dy + 14.5f * u}};
        const COLORREF edge = ghost ? p.faint : p.dim;
        if (!ghost) sh.fill(pg, 5, p.bg);
        sh.stroke(pg, 5, edge, line, true, false);
        Fpt fold[3] = {{x + dx + 9 * u, y + dy + 1.5f * u}, {x + dx + 9 * u, y + dy + 5 * u}, {x + dx + 12.5f * u, y + dy + 5 * u}};
        sh.stroke(fold, 3, edge, line, false, false);
    };
    if (icon == ICON_FILES) {
        sheet(-1.5f * u, -1.0f * u);
        sheet(1.5f * u, 1.0f * u);
        return;
    }
    if (!markOnly) sheet(0, 0);
    if (icon == ICON_FILE) return;

    // The mark: a disc in the top right corner, over the folded corner, in the
    // colour of the state, with a sign in it. File icons keep their label in
    // the lower part of the page, so the two never meet.
    COLORREF col = p.dim;
    switch (icon) {
    case ICON_EDIT: col = p.accent; break;
    case ICON_ADD: col = p.added; break;
    case ICON_DELETE: col = p.removed; break;
    case ICON_BRANCH: col = p.depot; break;
    case ICON_CHANGED: col = p.changed; break;
    case ICON_MISSING: col = p.removed; break;
    default: break;
    }
    const float r = 3.5f * u, cx = x + 16 * u - r - 0.5f * line, cy = y + r;
    const float v = u * (3.5f / 4.5f);  // the sign's unit: drawn for a disc of 4.5, scaled to this one
    sh.disc(cx, cy, r + line, p.bg);  // a gap between the mark and the sheet
    if (icon == ICON_WRITABLE) {  // open circle: nothing is wrong yet
        sh.ring(cx, cy, r - line * 0.7f, 1.4f * line, col);
        return;
    }
    sh.disc(cx, cy, r, col);
    const COLORREF sign = p.bg;
    const float signW = 1.4f * line;
    const float k = 2.2f * v;
    switch (icon) {
    case ICON_EDIT: {  // a tick
        Fpt t[3] = {{cx - k, cy + 0.1f * v}, {cx - 0.5f * v, cy + k * 0.8f}, {cx + k, cy - k * 0.8f}};
        sh.stroke(t, 3, sign, signW, false, false);
        break;
    }
    case ICON_ADD:  // a plus
        sh.line(cx - k, cy, cx + k, cy, sign, signW);
        sh.line(cx, cy - k, cx, cy + k, sign, signW);
        break;
    case ICON_DELETE:  // a minus
        sh.line(cx - k, cy, cx + k, cy, sign, signW);
        break;
    case ICON_MISSING:  // a cross
        sh.line(cx - k * 0.8f, cy - k * 0.8f, cx + k * 0.8f, cy + k * 0.8f, sign, signW);
        sh.line(cx + k * 0.8f, cy - k * 0.8f, cx - k * 0.8f, cy + k * 0.8f, sign, signW);
        break;
    case ICON_BRANCH: {  // an arrow to the right
        sh.line(cx - k, cy, cx + k, cy, sign, signW);
        Fpt t[3] = {{cx + 0.3f * v, cy - k * 0.8f}, {cx + k, cy}, {cx + 0.3f * v, cy + k * 0.8f}};
        sh.stroke(t, 3, sign, signW, false, false);
        break;
    }
    case ICON_CHANGED: {  // an exclamation mark
        sh.line(cx, cy - k, cx, cy + 0.4f * v, sign, signW);
        sh.disc(cx, cy + 2.2f * v, 0.8f * v, sign);
        break;
    }
    case ICON_UNTRACKED: {  // a dot: unknown to source control
        sh.disc(cx, cy, 1.3f * v, sign);
        break;
    }
    default: break;
    }
}

void drawStatusIcon(HDC dc, const RECT& rc, StatusIcon icon, const Palette& p) { statusIconDraw(dc, rc, icon, p, false); }
void drawStatusMark(HDC dc, const RECT& rc, StatusIcon icon, const Palette& p) { statusIconDraw(dc, rc, icon, p, true); }

// ---------------------------------------------------------------- menus

namespace {

struct MenuItem {
    std::wstring text;  // "label\tshortcut"
    bool radio = false, sub = false, separator = false, bar = false;
};

HBRUSH g_menuBrush = nullptr;
COLORREF g_menuBrushCol = CLR_INVALID;

void ownerDrawPopup(HMENU m) {
    int n = GetMenuItemCount(m);
    for (int i = 0; i < n; i++) {
        wchar_t text[256] = {};
        MENUITEMINFOW mii = {sizeof(mii)};
        mii.fMask = MIIM_FTYPE | MIIM_STRING | MIIM_SUBMENU | MIIM_DATA;
        mii.dwTypeData = text;
        mii.cch = 255;
        if (!GetMenuItemInfoW(m, i, TRUE, &mii)) continue;
        if (mii.fType & MFT_OWNERDRAW) continue;
        MenuItem* it = new MenuItem();  // lives as long as the menu (the whole run)
        it->text = text;
        it->separator = (mii.fType & MFT_SEPARATOR) != 0;
        it->radio = (mii.fType & MFT_RADIOCHECK) != 0;
        it->sub = mii.hSubMenu != nullptr;
        MENUITEMINFOW set = {sizeof(set)};
        set.fMask = MIIM_FTYPE | MIIM_DATA;
        set.fType = (mii.fType & ~MFT_STRING) | MFT_OWNERDRAW;
        set.dwItemData = (ULONG_PTR)it;
        SetMenuItemInfoW(m, i, TRUE, &set);
        if (mii.hSubMenu) ownerDrawPopup(mii.hSubMenu);
    }
}

MenuItem* itemFor(HMENU bar, UINT id) {
    MENUITEMINFOW mii = {sizeof(mii)};
    mii.fMask = MIIM_DATA | MIIM_FTYPE;
    if (!GetMenuItemInfoW(bar, id, FALSE, &mii) || !(mii.fType & MFT_OWNERDRAW)) return nullptr;
    return (MenuItem*)mii.dwItemData;
}

void applyMenuBrush(HMENU m, HBRUSH b) {
    MENUINFO mi = {sizeof(mi)};
    mi.fMask = MIM_BACKGROUND;
    mi.hbrBack = b;
    SetMenuInfo(m, &mi);
    int n = GetMenuItemCount(m);
    for (int i = 0; i < n; i++)
        if (HMENU s = GetSubMenu(m, i)) applyMenuBrush(s, b);
}

}  // namespace

void themeOwnerDrawMenu(HMENU bar) {
    int n = GetMenuItemCount(bar);
    for (int i = 0; i < n; i++)
        if (HMENU s = GetSubMenu(bar, i)) ownerDrawPopup(s);  // the bar itself is drawn by the UAH messages
}

void themeOwnerDrawPopup(HMENU popup) { ownerDrawPopup(popup); }

void themeReleasePopup(HMENU m) {
    int n = GetMenuItemCount(m);
    for (int i = 0; i < n; i++) {
        MENUITEMINFOW mii = {sizeof(mii)};
        mii.fMask = MIIM_FTYPE | MIIM_DATA | MIIM_SUBMENU;
        if (!GetMenuItemInfoW(m, i, TRUE, &mii)) continue;
        if (mii.hSubMenu) themeReleasePopup(mii.hSubMenu);
        if ((mii.fType & MFT_OWNERDRAW) && mii.dwItemData) delete (MenuItem*)mii.dwItemData;
    }
}

void themePopupColors(HMENU popup, const Palette& p) { applyMenuBrush(popup, brushFor(g_menuBrush, g_menuBrushCol, p.face)); }

std::wstring themeMenuItemText(HMENU m, int pos) {
    MENUITEMINFOW mii = {sizeof(mii)};
    mii.fMask = MIIM_FTYPE | MIIM_DATA;
    if (GetMenuItemInfoW(m, (UINT)pos, TRUE, &mii) && (mii.fType & MFT_OWNERDRAW) && mii.dwItemData)
        return ((const MenuItem*)mii.dwItemData)->text;
    wchar_t b[256] = {};
    GetMenuStringW(m, (UINT)pos, b, 256, MF_BYPOSITION);
    return b;
}

void themeSetMenuText(HMENU bar, UINT id, const wchar_t* text) {
    if (MenuItem* it = itemFor(bar, id)) it->text = text;
}

void themeSetMenuRadio(HMENU bar, UINT id) {
    if (MenuItem* it = itemFor(bar, id)) it->radio = true;
}

void themeMenuColors(HMENU bar, const Palette& p) {
    HBRUSH b = brushFor(g_menuBrush, g_menuBrushCol, p.face);
    int n = GetMenuItemCount(bar);
    for (int i = 0; i < n; i++)
        if (HMENU s = GetSubMenu(bar, i)) applyMenuBrush(s, b);
}

void themeMeasureMenuItem(HWND hwnd, MEASUREITEMSTRUCT* mi, HFONT font) {
    if (mi->CtlType != ODT_MENU) return;
    const MenuItem* it = (const MenuItem*)mi->itemData;
    const UINT dpi = GetDpiForWindow(hwnd);
    if (!it || it->separator) {
        mi->itemWidth = 0;
        mi->itemHeight = MulDiv(7, dpi, 96);
        return;
    }
    HDC dc = GetDC(hwnd);
    HGDIOBJ of = SelectObject(dc, font);
    std::wstring label = it->text, keys;
    size_t tab = label.find(L'\t');
    if (tab != std::wstring::npos) {
        keys = label.substr(tab + 1);
        label.resize(tab);
    }
    RECT a = {}, b = {};
    DrawTextW(dc, label.c_str(), -1, &a, DT_CALCRECT | DT_SINGLELINE);
    if (!keys.empty()) DrawTextW(dc, keys.c_str(), -1, &b, DT_CALCRECT | DT_SINGLELINE);
    TEXTMETRICW tm;
    GetTextMetricsW(dc, &tm);
    SelectObject(dc, of);
    ReleaseDC(hwnd, dc);
    // Padding: room for a check mark on the left, the shortcut on the right.
    const int check = MulDiv(28, dpi, 96), padR = MulDiv(24, dpi, 96), gap = MulDiv(32, dpi, 96);
    mi->itemWidth = check + (a.right - a.left) + (keys.empty() ? 0 : gap + (b.right - b.left)) + padR;
    mi->itemHeight = tm.tmHeight + MulDiv(10, dpi, 96);
}

void themeDrawMenuItem(DRAWITEMSTRUCT* di, HFONT font, const Palette& p) {
    if (di->CtlType != ODT_MENU) return;
    const MenuItem* it = (const MenuItem*)di->itemData;
    HDC dc = di->hDC;
    RECT r = di->rcItem;  // the whole item: the highlight fills it edge to edge
    const UINT dpi = GetDpiForWindow(WindowFromDC(dc) ? WindowFromDC(dc) : GetDesktopWindow());
    auto fill = [&](const RECT& x, COLORREF c) {
        SetBkColor(dc, c);
        ExtTextOutW(dc, 0, 0, ETO_OPAQUE, &x, L"", 0, nullptr);
    };
    if (!it || it->separator) {
        fill(r, p.face);
        // One line in the separator colour, edge to edge.
        const int y = (r.top + r.bottom) / 2, lw = std::max(1, MulDiv(1, (int)dpi, 96));
        RECT a = {r.left, y, r.right, y + lw};
        fill(a, p.border);
        return;
    }
    const bool sel = (di->itemState & ODS_SELECTED) != 0;
    const bool off = (di->itemState & (ODS_GRAYED | ODS_DISABLED)) != 0;
    const bool checked = (di->itemState & ODS_CHECKED) != 0;
    // Under the mouse (or the keyboard highlight): the same hover fill as everywhere else.
    const COLORREF bg = sel && !off ? p.hot : p.face;
    const COLORREF fg = off ? p.faceFaint : p.faceText;
    fill(r, bg);

    const int check = MulDiv(28, dpi, 96), padR = MulDiv(24, dpi, 96);
    if (checked) {
        // A tick, or a dot for one-of choices; square ends, centred in the check column.
        RECT cr = {r.left, r.top, r.left + check, r.bottom};
        Shapes sh(dc, false);
        if (sh.ok()) {
            const float cx = (cr.left + cr.right) / 2.0f, cy = (cr.top + cr.bottom) / 2.0f, s = (float)MulDiv(4, dpi, 96);
            if (it->radio) {
                sh.box(cx - s * 0.6f, cy - s * 0.6f, s * 1.2f, s * 1.2f, fg);  // square dot
            } else {
                const Fpt pts[3] = {{cx - s, cy}, {cx - s * 0.3f, cy + s * 0.7f}, {cx + s, cy - s * 0.8f}};
                sh.stroke(pts, 3, fg, MulDiv(2, dpi, 96) * 0.9f, false, false);
            }
        }
    }
    std::wstring label = it->text, keys;
    size_t tab = label.find(L'\t');
    if (tab != std::wstring::npos) {
        keys = label.substr(tab + 1);
        label.resize(tab);
    }
    HGDIOBJ of = SelectObject(dc, font);
    SetBkMode(dc, TRANSPARENT);
    SetTextColor(dc, fg);
    const UINT pre = (di->itemState & ODS_NOACCEL) ? DT_HIDEPREFIX : 0;
    RECT t = {r.left + check, r.top, r.right - padR, r.bottom};
    DrawTextW(dc, label.c_str(), -1, &t, DT_LEFT | DT_VCENTER | DT_SINGLELINE | pre);
    if (!keys.empty()) DrawTextW(dc, keys.c_str(), -1, &t, DT_RIGHT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX);
    SelectObject(dc, of);
    if (it->sub) {
        Shapes sh(dc, false);
        const float cx = (float)r.right - padR / 2.0f, cy = (r.top + r.bottom) / 2.0f, s = (float)MulDiv(3, dpi, 96);
        const Fpt pts[3] = {{cx - s * 0.6f, cy - s * 1.2f}, {cx - s * 0.6f, cy + s * 1.2f}, {cx + s * 0.8f, cy}};
        sh.fill(pts, 3, fg);
    }
    // Stop Windows from drawing its own submenu arrow over ours.
    ExcludeClipRect(dc, r.left, r.top, r.right, r.bottom);
}

// ---------------------------------------------------------------- dialog buttons

bool themeDrawDialogButton(DRAWITEMSTRUCT* di, const Palette& p) {
    if (di->CtlType != ODT_BUTTON) return false;
    HDC dc = di->hDC;
    RECT r = di->rcItem;
    const bool pressed = (di->itemState & ODS_SELECTED) != 0;
    const bool off = (di->itemState & ODS_DISABLED) != 0;
    const bool def = GetWindowLongPtrW(di->hwndItem, GWLP_USERDATA) == 1;
    const bool hot = GetPropW(di->hwndItem, kHotProp) != nullptr;
    const bool focus = (di->itemState & ODS_FOCUS) != 0 && (di->itemState & ODS_NOFOCUSRECT) == 0;
    auto fill = [&](const RECT& x, COLORREF c) {
        SetBkColor(dc, c);
        ExtTextOutW(dc, 0, 0, ETO_OPAQUE, &x, L"", 0, nullptr);
    };
    COLORREF text = p.faceText;
    if (off) {
        // Disabled: an outline in the separator colour on the dialog's own face.
        RECT in = r;
        InflateRect(&in, -g_edge, -g_edge);
        fill(r, p.border);
        fill(in, p.face);
        text = p.faceFaint;
    } else if (def) {
        // The default button (what Enter does) is filled with the accent.
        fill(r, pressed ? mixc(p.accent, p.accentText, 0.75f) : hot ? mixc(p.accent, p.accentText, 0.88f) : p.accent);
        text = p.accentText;
    } else {
        drawButton(dc, r, pressed ? BTN_PRESSED : hot ? BTN_HOT : BTN_NORMAL, p, 0);
    }
    wchar_t label[128] = {};
    GetWindowTextW(di->hwndItem, label, 128);
    HFONT font = (HFONT)SendMessageW(di->hwndItem, WM_GETFONT, 0, 0);
    HGDIOBJ of = SelectObject(dc, font);
    SetBkMode(dc, TRANSPARENT);
    SetTextColor(dc, text);
    RECT t = r;
    const UINT pre = (di->itemState & ODS_NOACCEL) ? DT_HIDEPREFIX : 0;
    DrawTextW(dc, label, -1, &t, DT_CENTER | DT_VCENTER | DT_SINGLELINE | pre);
    SelectObject(dc, of);
    if (focus && !off) {
        // Keyboard focus: a second outline, just inside the first.
        RECT fr = r;
        InflateRect(&fr, -2 * g_edge, -2 * g_edge);
        HBRUSH b = CreateSolidBrush(def ? p.accentText : p.accent);
        for (int k = 0; k < g_edge; k++) {
            FrameRect(dc, &fr, b);
            InflateRect(&fr, -1, -1);
        }
        DeleteObject(b);
    }
    return true;
}

LRESULT themeMenuChar(HMENU menu, wchar_t ch) {
    wchar_t want = (wchar_t)(UINT_PTR)CharLowerW((LPWSTR)(UINT_PTR)ch);
    int n = GetMenuItemCount(menu);
    for (int i = 0; i < n; i++) {
        MENUITEMINFOW mii = {sizeof(mii)};
        mii.fMask = MIIM_FTYPE | MIIM_DATA | MIIM_STATE;
        if (!GetMenuItemInfoW(menu, i, TRUE, &mii) || !(mii.fType & MFT_OWNERDRAW) || !mii.dwItemData) continue;
        const std::wstring& t = ((const MenuItem*)mii.dwItemData)->text;
        size_t a = t.find(L'&');
        if (a == std::wstring::npos || a + 1 >= t.size()) continue;
        wchar_t k = (wchar_t)(UINT_PTR)CharLowerW((LPWSTR)(UINT_PTR)t[a + 1]);
        if (k == want) return MAKELRESULT(i, MNC_EXECUTE);
    }
    return MAKELRESULT(0, MNC_IGNORE);
}
