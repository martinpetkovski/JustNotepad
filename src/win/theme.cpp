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
#include <memory>
#include <unordered_map>

#ifdef THEME_GDI_ONLY
// The installer draws with GDI and GDI+. The app itself uses neither: there
// everything below draws into the DirectX renderer's frame (vgdi.h).
namespace Gdiplus {
using std::max;
using std::min;
}  // namespace Gdiplus
#include <objidl.h>
#include <gdiplus.h>
#pragma comment(lib, "gdiplus.lib")
#endif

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
#include "dxui.h"
#include "vgdi.h"  // (last: from here on the GDI names are vgdi's)
#endif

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

HBRUSH g_faceBrush = nullptr, g_bgBrush = nullptr;
int g_edge = 1;    // outline width: one device-independent pixel on this display
Palette g_dlgPal;  // what the dialogs' outlined controls are drawn with
const wchar_t* const kHotProp = L"JustNotepadHot";  // set on a dialog button while the mouse is over it
COLORREF g_faceCol = CLR_INVALID, g_bgCol = CLR_INVALID;

HBRUSH brushFor(HBRUSH& b, COLORREF& have, COLORREF want) {
    if (!b || have != want) {
        if (b) DeleteObject(b);
        b = CreateSolidBrush(want);
        have = want;
    }
    return b;
}

// Windows 11 rounds the corners of windows and menus; ask for square ones.
// (33 = DWMWA_WINDOW_CORNER_PREFERENCE, 1 = DWMWCP_DONOTROUND; ignored before Windows 11.)
void squareCorners(HWND hwnd) {
    DWORD pref = 1;
    DwmSetWindowAttribute(hwnd, 33, &pref, sizeof(pref));
}

}  // namespace

// The colours of Visual Studio Code's own themes, Dark Modern and Light
// Modern (its workbench colours: editor, side bar, tabs, inputs, lists,
// buttons), so the app looks like it rather than like Windows' defaults.
Palette makePalette(bool dark) {
    Palette p;
    p.dark = dark;
    if (dark) {
        p.bg = RGB(0x1F, 0x1F, 0x1F);         // editor.background
        p.fg = RGB(0xCC, 0xCC, 0xCC);         // editor.foreground
        p.face = RGB(0x18, 0x18, 0x18);       // sideBar / titleBar / statusBar / tabs
        p.faceText = RGB(0xCC, 0xCC, 0xCC);
        p.border = RGB(0x2B, 0x2B, 0x2B);     // the lines between areas
        p.hot = RGB(0x2A, 0x2D, 0x2E);        // list.hoverBackground
        p.pressed = RGB(0x37, 0x37, 0x3D);    // list.inactiveSelectionBackground
        p.accent = RGB(0x00, 0x78, 0xD4);     // focusBorder, button.background
        p.accentText = RGB(0xFF, 0xFF, 0xFF);
        p.selection = RGB(0x26, 0x4F, 0x78);  // editor.selectionBackground
        p.error = RGB(0xF8, 0x51, 0x49);
        p.dim = RGB(0x6E, 0x76, 0x81);        // editorLineNumber.foreground
        p.faint = RGB(0x40, 0x40, 0x40);      // whitespace, guides
        p.faceDim = RGB(0x9D, 0x9D, 0x9D);    // tab.inactiveForeground
        p.faceFaint = RGB(0x6E, 0x6E, 0x6E);
        p.ctl = RGB(0x31, 0x31, 0x31);        // input.background
        p.ctlBorder = RGB(0x3C, 0x3C, 0x3C);  // input.border
        p.added = RGB(0x2E, 0xA0, 0x43);
        p.changed = RGB(0xD2, 0x99, 0x22);
        p.removed = RGB(0xF8, 0x51, 0x49);
        p.depot = RGB(0x4F, 0xA3, 0xE8);
    } else {
        p.bg = RGB(0xFF, 0xFF, 0xFF);
        p.fg = RGB(0x3B, 0x3B, 0x3B);
        p.face = RGB(0xF8, 0xF8, 0xF8);
        p.faceText = RGB(0x3B, 0x3B, 0x3B);
        p.border = RGB(0xE5, 0xE5, 0xE5);
        p.hot = RGB(0xE8, 0xE8, 0xE8);
        p.pressed = RGB(0xDA, 0xDA, 0xDA);
        p.accent = RGB(0x00, 0x5F, 0xB8);
        p.accentText = RGB(0xFF, 0xFF, 0xFF);
        p.selection = RGB(0xAD, 0xD6, 0xFF);
        p.error = RGB(0xD1, 0x24, 0x2F);
        p.dim = RGB(0x6E, 0x76, 0x81);
        p.faint = RGB(0xD3, 0xD3, 0xD3);
        p.faceDim = RGB(0x6F, 0x6F, 0x6F);
        p.faceFaint = RGB(0xA0, 0xA0, 0xA0);
        p.ctl = RGB(0xFF, 0xFF, 0xFF);
        p.ctlBorder = RGB(0xCE, 0xCE, 0xCE);
        p.added = RGB(0x2E, 0xA0, 0x43);
        p.changed = RGB(0xBF, 0x87, 0x00);
        p.removed = RGB(0xD1, 0x24, 0x2F);
        p.depot = RGB(0x00, 0x5F, 0xB8);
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

#ifdef THEME_GDI_ONLY
// ---- Windows' own controls in a dialog (the installer's: the app's dialogs have the app's controls, ui.h)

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

namespace {
LRESULT CALLBACK checkProc(HWND, UINT, WPARAM, LPARAM, UINT_PTR, DWORD_PTR);
LRESULT CALLBACK groupProc(HWND, UINT, WPARAM, LPARAM, UINT_PTR, DWORD_PTR);
LRESULT CALLBACK comboProc(HWND, UINT, WPARAM, LPARAM, UINT_PTR, DWORD_PTR);
}  // namespace

#endif

void themeDialog(HWND dlg, const Palette& p) {
    g_dlgPal = p;
    themeWindow(dlg, p.dark);
    squareCorners(dlg);
#ifdef THEME_GDI_ONLY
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
            // Check boxes, option buttons and group boxes are drawn here
            // (checkProc, groupProc): flat, in the palette's colours, never
            // Windows' classic 3-D ones.
            if (kind == BS_GROUPBOX) {
                SetWindowSubclass(c, groupProc, 1, 0);
            } else if (textual) {
                SetWindowSubclass(c, checkProc, 1, 0);
            } else if (kind == BS_PUSHBUTTON || kind == BS_DEFPUSHBUTTON) {
                // Push buttons are drawn by themeDrawDialogButton; remember which is the default.
                SetWindowLongPtrW(c, GWLP_USERDATA, kind == BS_DEFPUSHBUTTON ? 1 : 0);
                SetWindowLongW(c, GWL_STYLE, (style & ~BS_TYPEMASK) | BS_OWNERDRAW);
                SetWindowSubclass(c, hoverProc, 1, 0);
            }
        } else if (lstrcmpiW(cls, L"ComboBox") == 0) {
            // A flat box with a chevron (comboProc); its list, when open, with the same one-pixel outline.
            SetWindowTheme(c, p.dark ? L"DarkMode_CFD" : L"Explorer", nullptr);
            SetWindowSubclass(c, comboProc, 1, 0);
            COMBOBOXINFO ci = {sizeof(ci)};
            if (GetComboBoxInfo(c, &ci) && ci.hwndList) {
                SetWindowTheme(ci.hwndList, p.dark ? L"DarkMode_Explorer" : L"Explorer", nullptr);
                outlineControl(ci.hwndList);
            }
        } else if (lstrcmpiW(cls, L"Edit") == 0) {
            // Multi-line boxes have scroll bars: Windows' current ones (dark in
            // the dark theme), not the classic grey ones an unthemed box gets.
            SetWindowTheme(c, (style & ES_MULTILINE) ? (p.dark ? L"DarkMode_Explorer" : L"Explorer") : L"", nullptr);
            outlineControl(c);
        } else if (lstrcmpiW(cls, L"SysListView32") == 0) {
            outlineControl(c);
            SetWindowTheme(c, p.dark ? L"DarkMode_Explorer" : L"Explorer", nullptr);
            SendMessageW(c, LVM_SETBKCOLOR, 0, (LPARAM)p.bg);
            SendMessageW(c, LVM_SETTEXTBKCOLOR, 0, (LPARAM)p.bg);
            SendMessageW(c, LVM_SETTEXTCOLOR, 0, (LPARAM)p.fg);
            HWND hdr = (HWND)SendMessageW(c, LVM_GETHEADER, 0, 0);
            if (hdr) SetWindowTheme(hdr, p.dark ? L"DarkMode_ItemsView" : nullptr, nullptr);
        } else if (lstrcmpiW(cls, L"ListBox") == 0) {
            // Current scroll bars, and the one-pixel outline instead of Windows' black frame.
            SetWindowTheme(c, p.dark ? L"DarkMode_Explorer" : L"Explorer", nullptr);
            outlineControl(c);
        } else {
            SetWindowTheme(c, p.dark ? L"DarkMode_Explorer" : nullptr, nullptr);
        }
        SendMessageW(c, WM_THEMECHANGED, 0, 0);
    }
#endif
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

#ifdef THEME_GDI_ONLY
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
#endif

// ---------------------------------------------------------------- shapes with smooth edges
//
// What the glyphs and icons below are made of: in the app the DirectX
// renderer draws them (vgdi.h); in the installer, GDI+. Coordinates are pixels with (0, 0) at the corner of the first.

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
        }
#ifdef THEME_GDI_ONLY
        else if (g_gdiplusToken) {
            gr_.reset(new Gdiplus::Graphics(dc));
            gr_->SetSmoothingMode(Gdiplus::SmoothingModeAntiAlias);
            if (half) gr_->SetPixelOffsetMode(Gdiplus::PixelOffsetModeHalf);
        }
#endif
    }
#ifdef THEME_GDI_ONLY
    bool ok() const { return list_ || gr_; }
#else
    bool ok() const { return list_ != nullptr; }
#endif

    // A filled shape without dents (the corners in order).
    void fill(const Fpt* p, int n, COLORREF c) {
        if (n < 3) return;
#ifdef THEME_GDI_ONLY
        if (gr_) {
            Gdiplus::SolidBrush b(color(c));
            gr_->FillPolygon(&b, (const Gdiplus::PointF*)p, n);
            return;
        }
#endif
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
#ifdef THEME_GDI_ONLY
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
#endif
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
#ifdef THEME_GDI_ONLY
        if (gr_) {
            Gdiplus::SolidBrush b(color(c));
            gr_->FillEllipse(&b, cx - r, cy - r, 2 * r, 2 * r);
        } else
#endif
        if (list_) {
            list_->disc(ox_ + cx, oy_ + cy, r, c);
        }
    }
    // A circle's outline, `w` thick, its middle at `r` from the centre.
    void ring(float cx, float cy, float r, float w, COLORREF c) {
#ifdef THEME_GDI_ONLY
        if (gr_) {
            Gdiplus::Pen pen(color(c), w);
            gr_->DrawEllipse(&pen, cx - r, cy - r, 2 * r, 2 * r);
        } else
#endif
        if (list_) {
            list_->ring(ox_ + cx, oy_ + cy, r + w / 2.0f, w, c);
        }
    }
    void box(float x, float y, float w, float h, COLORREF c) {
#ifdef THEME_GDI_ONLY
        if (gr_) {
            Gdiplus::SolidBrush b(color(c));
            gr_->FillRectangle(&b, x, y, w, h);
        } else
#endif
        if (list_) {
            list_->rect(ox_ + x, oy_ + y, w, h, c);
        }
    }
    // The band between two curves that run from the left edge to the right
    // one, each an S: `top` from (x0, a0) to (x1, b0), `bottom` from (x0, a1)
    // to (x1, b1); filled, with a line `penW` thick just inside either curve.
    void band(float x0, float x1, float a0, float a1, float b0, float b1, COLORREF fillC, COLORREF edgeC, float penW) {
        const float mid = (x0 + x1) / 2.0f, h = penW / 2.0f;
#ifdef THEME_GDI_ONLY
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
#endif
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
    gfx::DrawList* list_ = nullptr;
    float ox_ = 0, oy_ = 0;
#ifdef THEME_GDI_ONLY
    static Gdiplus::Color color(COLORREF c) { return Gdiplus::Color(255, GetRValue(c), GetGValue(c), GetBValue(c)); }
    std::unique_ptr<Gdiplus::Graphics> gr_;
#endif
};

}  // namespace

#ifndef THEME_GDI_ONLY  // (the file icons are the app's alone)
// The colour of a file type: families share one (C and C++ blue, scripts
// green ...); any other extension gets a hue of its own from its letters.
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

// A file type's icon, drawn into the frame: a page in the type's colour with a
// folded corner, and the label (or a drawing) on it, in a bold face sized to fit.
void drawFileTypeIcon(HDC dc, const RECT& box, const std::wstring& extIn) {
    const int size = std::min<int>(box.right - box.left, box.bottom - box.top);
    if (size < 8) return;
    Shapes sh(dc);
    if (!sh.ok()) return;
    std::wstring ext = extIn;
    for (wchar_t& ch : ext) ch = (wchar_t)towlower(ch);
    const COLORREF c = fileTypeColor(ext);
    const float lum = (0.299f * GetRValue(c) + 0.587f * GetGValue(c) + 0.114f * GetBValue(c)) / 255.0f;
    const COLORREF ink = lum > 0.62f ? RGB(32, 32, 36) : RGB(255, 255, 255);
    auto shade = [&](COLORREF to, float t) {  // t of `to`
        return RGB((BYTE)(GetRValue(c) * (1 - t) + GetRValue(to) * t), (BYTE)(GetGValue(c) * (1 - t) + GetGValue(to) * t),
                   (BYTE)(GetBValue(c) * (1 - t) + GetBValue(to) * t));
    };
    const float S = (float)size, u = S / 16.0f, bx = (float)box.left, by = (float)box.top;
    const float l = bx + 1.5f * u, r = bx + 14.5f * u, t = by + 0.5f * u, b = by + 15.5f * u, fold = 4.5f * u;
    const COLORREF edgeC = lum < 0.28f ? shade(RGB(255, 255, 255), 0.40f) : shade(RGB(0, 0, 0), 0.30f);
    const float ew = std::max(1.0f, 0.8f * u);
    const Fpt page[5] = {{l, t}, {r - fold, t}, {r, t + fold}, {r, b}, {l, b}};
    sh.fill(page, 5, c);
    sh.stroke(page, 5, edgeC, ew, true, true);
    const Fpt dog[3] = {{r - fold, t}, {r - fold, t + fold}, {r, t + fold}};
    sh.fill(dog, 3, shade(RGB(255, 255, 255), 0.45f));
    sh.stroke(dog, 3, edgeC, ew, true, true);
    const float ax = l + 1.0f * u, aw = (r - l) - 2.0f * u, ay = t + fold + 3.0f * u, ah = b - 0.8f * u - ay;
    if (fileTypeIsPicture(ext)) {
        sh.disc(ax + aw * 0.19f, ay + aw * 0.15f, aw * 0.15f, ink);
        const Fpt hills[5] = {{ax, ay + ah}, {ax + aw * 0.32f, ay + ah * 0.38f}, {ax + aw * 0.55f, ay + ah * 0.72f}, {ax + aw * 0.75f, ay + ah * 0.52f},
                              {ax + aw, ay + ah}};
        // (Not convex: two pieces that are.)
        const Fpt left[4] = {hills[0], hills[1], hills[2], {hills[2].x, ay + ah}};
        const Fpt right[4] = {{hills[2].x, ay + ah}, hills[2], hills[3], hills[4]};
        sh.fill(left, 4, ink);
        sh.fill(right, 4, ink);
        return;
    }
    if (fileTypeIsText(ext)) {
        const float th = std::max(1.0f, 1.3f * u);
        for (int i = 0; i < 4; i++) {
            const float y = ay + ah * (0.12f + 0.27f * i);
            sh.box(ax, y - th / 2, i == 3 ? aw * 0.6f : aw, th, ink);
        }
        return;
    }
    // The label: one height for the two-letter labels at this size; longer ones in a smaller face until they fit.
    const std::wstring label = fileTypeLabel(ext);
    const float wide = aw + 1.5f * u;
    struct Face {
        int px;
        HFONT f;
    };
    static std::vector<Face> faces;
    auto faceOf = [&](int px) {
        for (const Face& x : faces)
            if (x.px == px) return x.f;
        HFONT f = CreateFontW(-px, 0, 0, 0, FW_BOLD, FALSE, FALSE, FALSE, DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS,
                              CLEARTYPE_QUALITY, VARIABLE_PITCH | FF_SWISS, L"Segoe UI");
        faces.push_back({px, f});
        return f;
    };
    HDC m = vg::measuring();
    auto widthAt = [&](int px, const std::wstring& s) {
        HGDIOBJ of = SelectObject(m, faceOf(px));
        SIZE z = {};
        GetTextExtentPoint32W(m, s.c_str(), (int)s.size(), &z);
        SelectObject(m, of);
        return (float)z.cx;
    };
    static std::vector<std::pair<int, int>> emBySize;  // icon size -> the pixel size of its labels
    int em = 0;
    for (const auto& e : emBySize)
        if (e.first == size) em = e.second;
    if (em <= 0) {
        static const wchar_t* const kWidest[] = {L"C#", L"PS", L"JS", L"TS", L"PY", L"UE", L"KT", L"FX", L"{}", L"<>", L">_"};
        for (em = std::max(4, (int)(ah * 1.15f)); em > 4; em--) {
            bool fits = true;
            for (const wchar_t* w : kWidest)
                if (widthAt(em, w) > wide) {
                    fits = false;
                    break;
                }
            if (fits) break;
        }
        emBySize.push_back({size, em});
    }
    int fem = em;
    while (fem > 4 && widthAt(fem, label) > wide) fem--;
    HGDIOBJ of = SelectObject(dc, faceOf(fem));
    SetBkMode(dc, TRANSPARENT);
    SetTextColor(dc, ink);
    // Segoe's capitals sit a little high in their line: down a touch, to look centred.
    RECT tr = {(LONG)(l - 1.0f * u), (LONG)(ay + 0.06f * fem), (LONG)(r + 1.0f * u + 0.5f), (LONG)(ay + ah + 0.5f)};
    DrawTextW(dc, label.c_str(), (int)label.size(), &tr, DT_CENTER | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX | DT_NOCLIP);
    SelectObject(dc, of);
}
#endif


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

void drawFolderIcon(HDC dc, const RECT& box, bool open, bool drive, const Palette& p) {
    const int size = std::min<int>(box.right - box.left, box.bottom - box.top);
    if (size < 8) return;
    Shapes sh(dc);
    if (!sh.ok()) return;
    const float u = (float)size / 16.0f, x = (float)box.left + ((box.right - box.left) - size) / 2.0f,
                y = (float)box.top + ((box.bottom - box.top) - size) / 2.0f;
    if (drive) {  // a drive from the front, with its light
        const COLORREF body = p.dark ? RGB(0x8A, 0x8F, 0x98) : RGB(0x6E, 0x74, 0x7E);
        const COLORREF face = p.dark ? RGB(0x4E, 0x53, 0x5C) : RGB(0xD0, 0xD4, 0xDA);
        sh.box(x + 1.0f * u, y + 4.5f * u, 14.0f * u, 7.5f * u, body);
        sh.box(x + 2.0f * u, y + 5.5f * u, 12.0f * u, 5.5f * u, face);
        sh.disc(x + 12.0f * u, y + 8.25f * u, 1.1f * u, RGB(0x4C, 0xC2, 0x5A));
        return;
    }
    const COLORREF back = RGB(0xC2, 0x96, 0x4E), front = RGB(0xE6, 0xB6, 0x5C);
    // The back with its tab (two pieces, each without dents), then the front.
    const Fpt tab[4] = {{x + 1.0f * u, y + 2.5f * u}, {x + 6.0f * u, y + 2.5f * u}, {x + 7.5f * u, y + 4.0f * u}, {x + 1.0f * u, y + 4.0f * u}};
    sh.fill(tab, 4, back);
    sh.box(x + 1.0f * u, y + 4.0f * u, 14.0f * u, 9.5f * u, back);
    if (open) {
        const Fpt f[4] = {{x + 3.5f * u, y + 6.5f * u}, {x + 16.0f * u, y + 6.5f * u}, {x + 14.0f * u, y + 13.5f * u}, {x + 1.0f * u, y + 13.5f * u}};
        sh.fill(f, 4, front);
    } else {
        sh.box(x + 1.0f * u, y + 5.5f * u, 14.0f * u, 8.0f * u, front);
    }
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

// ---------------------------------------------------------------- icons of windows and commands

// Drawn on a 16-unit grid, lines 1.25 units thick with round ends, the way
// Visual Studio Code's icons are.
void drawUiIcon(HDC dc, const RECT& r, UiIcon icon, COLORREF c) {
    if (icon == UI_NONE) return;
    Shapes sh(dc);
    if (!sh.ok()) return;
    const float S = (float)std::min(r.right - r.left, r.bottom - r.top);
    const float u = S / 16.0f, ox = (float)r.left + ((float)(r.right - r.left) - S) / 2, oy = (float)r.top + ((float)(r.bottom - r.top) - S) / 2;
    const float w = std::max(1.0f, 1.25f * u);
    auto P = [&](float x, float y) { return Fpt{ox + x * u, oy + y * u}; };
    auto line = [&](std::initializer_list<Fpt> pts, bool closed = false) {
        std::vector<Fpt> v(pts);
        sh.stroke(v.data(), (int)v.size(), c, w, closed, true);
    };
    auto ring = [&](float x, float y, float rr) { sh.ring(ox + x * u, oy + y * u, rr * u - w / 2, w, c); };
    auto rectO = [&](float x0, float y0, float x1, float y1) { line({P(x0, y0), P(x1, y0), P(x1, y1), P(x0, y1)}, true); };
    switch (icon) {
    case UI_SEARCH:
        ring(6.5f, 6.5f, 5.0f);
        line({P(10.2f, 10.2f), P(14.5f, 14.5f)});
        break;
    case UI_FOLDER:
        line({P(1.5f, 3.0f), P(6.0f, 3.0f), P(7.5f, 4.8f), P(14.5f, 4.8f), P(14.5f, 13.5f), P(1.5f, 13.5f)}, true);
        line({P(1.5f, 6.8f), P(14.5f, 6.8f)});
        break;
    case UI_CHANGES:  // a branch: two commits on a line, one beside it, joined
        ring(4.5f, 3.2f, 1.9f);
        ring(4.5f, 12.8f, 1.9f);
        ring(11.5f, 5.2f, 1.9f);
        line({P(4.5f, 5.1f), P(4.5f, 10.9f)});
        line({P(11.5f, 7.1f), P(11.5f, 8.2f), P(9.8f, 9.6f), P(6.2f, 10.6f)});
        break;
    case UI_WORKSPACE:  // files, one over another
        line({P(5.5f, 1.5f), P(11.0f, 1.5f), P(14.0f, 4.5f), P(14.0f, 12.0f)});
        line({P(2.0f, 4.0f), P(8.0f, 4.0f), P(11.0f, 7.0f), P(11.0f, 14.5f), P(2.0f, 14.5f)}, true);
        line({P(8.0f, 4.0f), P(8.0f, 7.0f), P(11.0f, 7.0f)});
        break;
    case UI_HISTORY:  // a clock
        ring(8.0f, 8.0f, 6.8f);
        line({P(8.0f, 4.3f), P(8.0f, 8.2f), P(10.8f, 10.0f)});
        break;
    case UI_TERMINAL:
        rectO(1.5f, 2.5f, 14.5f, 13.5f);
        line({P(4.2f, 6.0f), P(6.6f, 8.0f), P(4.2f, 10.0f)});
        line({P(8.2f, 10.4f), P(11.8f, 10.4f)});
        break;
    case UI_SCRIPTS: {  // a script being run: a page with a play mark
        line({P(2.5f, 1.5f), P(9.5f, 1.5f), P(13.5f, 5.5f), P(13.5f, 14.5f), P(2.5f, 14.5f)}, true);
        const Fpt tri[3] = {P(6.0f, 7.0f), P(6.0f, 12.0f), P(10.2f, 9.5f)};
        sh.fill(tri, 3, c);
        break;
    }
    case UI_SIDE:  // the window with a pane on its right
        rectO(1.5f, 2.5f, 14.5f, 13.5f);
        line({P(9.5f, 2.5f), P(9.5f, 13.5f)});
        break;
    case UI_DIFF:  // two pages side by side
        rectO(1.5f, 2.0f, 7.0f, 14.0f);
        rectO(9.0f, 2.0f, 14.5f, 14.0f);
        line({P(3.2f, 6.0f), P(5.3f, 6.0f)});
        line({P(10.7f, 6.0f), P(12.8f, 6.0f)});
        line({P(11.75f, 4.95f), P(11.75f, 7.05f)});
        break;
    case UI_LAYOUT:
        rectO(1.5f, 2.5f, 14.5f, 13.5f);
        line({P(6.5f, 2.5f), P(6.5f, 13.5f)});
        line({P(6.5f, 8.0f), P(14.5f, 8.0f)});
        break;
    default: break;
    }
}

namespace {
std::vector<std::pair<UINT, UiIcon>> g_menuIcons;
}

void themeSetMenuIcon(UINT id, UiIcon icon) {
    for (auto& e : g_menuIcons)
        if (e.first == id) {
            e.second = icon;
            return;
        }
    g_menuIcons.push_back({id, icon});
}

UiIcon themeMenuIcon(UINT id) {
    for (const auto& e : g_menuIcons)
        if (e.first == id) return e.second;
    return UI_NONE;
}

// ---------------------------------------------------------------- menus
//
// Menus are plain HMENUs (text, check marks, submenus as Windows keeps them):
// themeTrackMenu shows them in the app's own windows.

std::wstring themeMenuItemText(HMENU m, int pos) {
    wchar_t b[256] = {};
    GetMenuStringW(m, (UINT)pos, b, 256, MF_BYPOSITION);
    return b;
}

void themeSetMenuText(HMENU bar, UINT id, const wchar_t* text) {
    MENUITEMINFOW mii = {sizeof(mii)};
    mii.fMask = MIIM_STRING;
    mii.dwTypeData = (LPWSTR)text;
    SetMenuItemInfoW(bar, id, FALSE, &mii);
}

void themeSetMenuRadio(HMENU bar, UINT id) {
    MENUITEMINFOW mii = {sizeof(mii)};
    mii.fMask = MIIM_FTYPE;
    if (!GetMenuItemInfoW(bar, id, FALSE, &mii)) return;
    mii.fType |= MFT_RADIOCHECK;
    SetMenuItemInfoW(bar, id, FALSE, &mii);
}

#ifdef THEME_GDI_ONLY
// ---------------------------------------------------------------- check boxes, groups, drop-down lists in dialogs
//
// Windows draws these in its classic style once their theme is taken away
// (which the dark theme needs: themed ones ignore the text colour). So they
// are drawn here instead, flat like the buttons: a square box with an outline
// one pixel wide, filled with the accent and ticked when on; a round one for
// option buttons; a group's name as a heading with a line after it; a
// drop-down list as a text box with a chevron. Windows still does what they
// do (clicks, keys, the check state); after anything it may have drawn in
// its own style, the control is drawn again at once.

namespace {

bool cuesHidden(HWND h, WPARAM which) { return (SendMessageW(h, WM_QUERYUISTATE, 0, 0) & which) != 0; }

// Draws into a bitmap first, then puts it up in one go (no flicker).
template <class F>
void buffered(HWND h, HDC target, F&& draw) {
    RECT rc;
    GetClientRect(h, &rc);
    if (rc.right <= 0 || rc.bottom <= 0) return;
    HDC mem = CreateCompatibleDC(target);
    HBITMAP bmp = CreateCompatibleBitmap(target, rc.right, rc.bottom);
    HGDIOBJ old = SelectObject(mem, bmp);
    draw(mem, rc);
    BitBlt(target, 0, 0, rc.right, rc.bottom, mem, 0, 0, SRCCOPY);
    SelectObject(mem, old);
    DeleteObject(bmp);
    DeleteDC(mem);
}

void solid(HDC dc, int l, int t, int r, int b, COLORREF c) {
    if (r <= l || b <= t) return;
    RECT x = {l, t, r, b};
    SetBkColor(dc, c);
    ExtTextOutW(dc, 0, 0, ETO_OPAQUE, &x, L"", 0, nullptr);
}

void paintCheck(HWND h, HDC dc, const RECT& rc) {
    const Palette& p = g_dlgPal;
    const LONG kind = GetWindowLongW(h, GWL_STYLE) & BS_TYPEMASK;
    const bool radio = kind == BS_RADIOBUTTON || kind == BS_AUTORADIOBUTTON;
    const LRESULT state = SendMessageW(h, BM_GETSTATE, 0, 0);
    const LRESULT check = SendMessageW(h, BM_GETCHECK, 0, 0);
    const bool on = check == BST_CHECKED, mixed = check == BST_INDETERMINATE;
    const bool enabled = IsWindowEnabled(h) != 0, hot = enabled && GetPropW(h, kHotProp) != nullptr;
    const bool held = enabled && (state & BST_PUSHED) != 0;
    const bool focus = GetFocus() == h && !cuesHidden(h, UISF_HIDEFOCUS);
    const int dpi = (int)GetDpiForWindow(h);
    solid(dc, rc.left, rc.top, rc.right, rc.bottom, p.face);
    const int box = MulDiv(16, dpi, 96), x = 0, y = (rc.bottom - box) / 2;
    COLORREF fill = on || mixed ? p.accent : held ? p.pressed : hot ? p.hot : p.ctl;
    COLORREF edge = on || mixed ? p.accent : focus || hot ? p.accent : p.ctlBorder;
    if (!enabled) {
        fill = on || mixed ? p.faceFaint : p.face;
        edge = p.border;
    }
    {
        Shapes sh(dc);
        const float B = (float)box, X = (float)x, Y = (float)y, u = B / 16.0f;
        if (radio) {
            const float cx = X + B / 2, cy = Y + B / 2;
            sh.disc(cx, cy, B / 2, edge);
            sh.disc(cx, cy, B / 2 - std::max(1.0f, u), on ? p.accent : fill);
            if (on) sh.disc(cx, cy, B * 0.22f, enabled ? p.accentText : p.face);
        } else {
            sh.box(X, Y, B, B, edge);
            const float e = (float)g_edge;
            if (!on && !mixed) sh.box(X + e, Y + e, B - 2 * e, B - 2 * e, fill);
            const COLORREF ink = enabled ? p.accentText : p.face;
            if (on) {
                const Fpt tick[3] = {{X + 4.0f * u, Y + 8.3f * u}, {X + 6.8f * u, Y + 11.0f * u}, {X + 12.2f * u, Y + 5.2f * u}};
                sh.stroke(tick, 3, ink, 1.7f * u, false, true);
            } else if (mixed) {
                sh.box(X + 4.0f * u, Y + 7.2f * u, 8.0f * u, 1.6f * u, ink);
            }
        }
    }
    if (focus) {  // keyboard focus: a second outline around the box
        HBRUSH b = CreateSolidBrush(p.accent);
        RECT fr = {x - 2 * g_edge, y - 2 * g_edge, x + box + 2 * g_edge, y + box + 2 * g_edge};
        if (fr.left < 0) OffsetRect(&fr, -fr.left, 0);
        FrameRect(dc, &fr, b);
        DeleteObject(b);
    }
    wchar_t text[512] = {};
    GetWindowTextW(h, text, 512);
    HGDIOBJ of = SelectObject(dc, (HFONT)SendMessageW(h, WM_GETFONT, 0, 0));
    SetBkMode(dc, TRANSPARENT);
    SetTextColor(dc, enabled ? p.faceText : p.faceFaint);
    RECT t = {x + box + MulDiv(8, dpi, 96), rc.top, rc.right, rc.bottom};
    DrawTextW(dc, text, -1, &t, DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_END_ELLIPSIS | (cuesHidden(h, UISF_HIDEACCEL) ? DT_HIDEPREFIX : 0));
    SelectObject(dc, of);
}

// Messages after which Windows may have drawn the control its own way.
bool drawsItself(UINT msg) {
    switch (msg) {
    case BM_SETCHECK:
    case BM_SETSTATE:
    case BM_CLICK:
    case WM_SETFOCUS:
    case WM_KILLFOCUS:
    case WM_ENABLE:
    case WM_SETTEXT:
    case WM_LBUTTONDOWN:
    case WM_LBUTTONUP:
    case WM_LBUTTONDBLCLK:
    case WM_KEYDOWN:
    case WM_KEYUP:
    case WM_CHAR:
    case WM_CAPTURECHANGED:
    case WM_UPDATEUISTATE:
    case WM_CHANGEUISTATE:
    case WM_STYLECHANGED:
    case CB_SETCURSEL:
    case CB_SELECTSTRING:
    case CB_SHOWDROPDOWN:
        return true;
    }
    return false;
}

// The mouse over a control: kHotProp while it is, repainted as it comes and goes.
void trackHot(HWND h, UINT msg) {
    if (msg == WM_MOUSEMOVE && !GetPropW(h, kHotProp)) {
        SetPropW(h, kHotProp, (HANDLE)(INT_PTR)1);
        TRACKMOUSEEVENT tme = {sizeof(tme), TME_LEAVE, h, 0};
        TrackMouseEvent(&tme);
        InvalidateRect(h, nullptr, FALSE);
    } else if (msg == WM_MOUSELEAVE) {
        RemovePropW(h, kHotProp);
        InvalidateRect(h, nullptr, FALSE);
    }
}

LRESULT CALLBACK checkProc(HWND h, UINT msg, WPARAM wp, LPARAM lp, UINT_PTR id, DWORD_PTR) {
    switch (msg) {
    case WM_ERASEBKGND: return 1;
    case WM_PAINT: {
        PAINTSTRUCT ps;
        HDC dc = BeginPaint(h, &ps);
        buffered(h, dc, [&](HDC m, const RECT& rc) { paintCheck(h, m, rc); });
        EndPaint(h, &ps);
        return 0;
    }
    case WM_PRINTCLIENT: {
        RECT rc;
        GetClientRect(h, &rc);
        paintCheck(h, (HDC)wp, rc);
        return 0;
    }
    case WM_NCDESTROY:
        RemovePropW(h, kHotProp);
        RemoveWindowSubclass(h, checkProc, id);
        break;
    }
    trackHot(h, msg);
    const LRESULT r = DefSubclassProc(h, msg, wp, lp);
    if (drawsItself(msg)) RedrawWindow(h, nullptr, nullptr, RDW_INVALIDATE | RDW_UPDATENOW);
    return r;
}

// A group box: its name as a heading (semibold), a line after it, no frame.
LRESULT CALLBACK groupProc(HWND h, UINT msg, WPARAM wp, LPARAM lp, UINT_PTR id, DWORD_PTR) {
    switch (msg) {
    case WM_ERASEBKGND: return 1;  // (only the heading is drawn: what is inside stays the dialog's)
    case WM_PAINT:
    case WM_PRINTCLIENT: {
        PAINTSTRUCT ps = {};
        HDC dc = msg == WM_PAINT ? BeginPaint(h, &ps) : (HDC)wp;
        const Palette& p = g_dlgPal;
        RECT rc;
        GetClientRect(h, &rc);
        HFONT base = (HFONT)SendMessageW(h, WM_GETFONT, 0, 0);
        HFONT bold = (HFONT)GetPropW(h, L"JustNotepadBold");
        if (!bold) {
            LOGFONTW lf = {};
            GetObjectW(base ? (HGDIOBJ)base : GetStockObject(DEFAULT_GUI_FONT), sizeof(lf), &lf);
            lf.lfWeight = FW_SEMIBOLD;
            bold = CreateFontIndirectW(&lf);
            SetPropW(h, L"JustNotepadBold", bold);
        }
        wchar_t text[256] = {};
        GetWindowTextW(h, text, 256);
        HGDIOBJ of = SelectObject(dc, bold);
        TEXTMETRICW tm = {};
        GetTextMetricsW(dc, &tm);
        const int lineH = tm.tmHeight;
        solid(dc, rc.left, rc.top, rc.right, rc.top + lineH, p.face);
        SetBkMode(dc, TRANSPARENT);
        SetTextColor(dc, p.faceText);
        RECT t = {rc.left, rc.top, rc.right, rc.top + lineH};
        RECT m = t;
        DrawTextW(dc, text, -1, &m, DT_LEFT | DT_SINGLELINE | DT_CALCRECT | DT_HIDEPREFIX);
        DrawTextW(dc, text, -1, &t, DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_HIDEPREFIX);
        const int dpi = (int)GetDpiForWindow(h);
        const int lx = m.right + (text[0] ? MulDiv(8, dpi, 96) : 0), ly = rc.top + lineH / 2;
        solid(dc, lx, ly, rc.right, ly + g_edge, p.border);
        SelectObject(dc, of);
        if (msg == WM_PAINT) EndPaint(h, &ps);
        return 0;
    }
    case WM_NCDESTROY:
        if (HFONT f = (HFONT)RemovePropW(h, L"JustNotepadBold")) DeleteObject(f);
        RemoveWindowSubclass(h, groupProc, id);
        break;
    }
    const LRESULT r = DefSubclassProc(h, msg, wp, lp);
    if (msg == WM_SETTEXT || msg == WM_ENABLE || msg == WM_UPDATEUISTATE) RedrawWindow(h, nullptr, nullptr, RDW_INVALIDATE | RDW_UPDATENOW);
    return r;
}

void paintCombo(HWND h, HDC dc, const RECT& rc) {
    const Palette& p = g_dlgPal;
    const bool enabled = IsWindowEnabled(h) != 0;
    const bool open = SendMessageW(h, CB_GETDROPPEDSTATE, 0, 0) != 0;
    const bool focus = GetFocus() == h || open;
    const bool hot = enabled && GetPropW(h, kHotProp) != nullptr;
    const int dpi = (int)GetDpiForWindow(h);
    solid(dc, rc.left, rc.top, rc.right, rc.bottom, !enabled ? p.face : focus ? p.bg : hot ? p.hot : p.ctl);
    HBRUSH b = CreateSolidBrush(!enabled ? p.border : focus ? p.accent : p.ctlBorder);
    RECT fr = rc;
    for (int k = 0; k < g_edge; k++) {
        FrameRect(dc, &fr, b);
        InflateRect(&fr, -1, -1);
    }
    DeleteObject(b);
    std::wstring text;
    const LRESULT sel = SendMessageW(h, CB_GETCURSEL, 0, 0);
    if (sel != CB_ERR) {
        const LRESULT n = SendMessageW(h, CB_GETLBTEXTLEN, (WPARAM)sel, 0);
        if (n > 0 && n < 4096) {
            text.resize((size_t)n + 1);
            SendMessageW(h, CB_GETLBTEXT, (WPARAM)sel, (LPARAM)&text[0]);
            text.resize((size_t)n);
        }
    }
    const int pad = MulDiv(8, dpi, 96), arrow = MulDiv(24, dpi, 96);
    HGDIOBJ of = SelectObject(dc, (HFONT)SendMessageW(h, WM_GETFONT, 0, 0));
    SetBkMode(dc, TRANSPARENT);
    SetTextColor(dc, enabled ? (focus ? p.fg : p.faceText) : p.faceFaint);
    RECT t = {rc.left + pad, rc.top, rc.right - arrow, rc.bottom};
    DrawTextW(dc, text.c_str(), (int)text.size(), &t, DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_END_ELLIPSIS | DT_NOPREFIX);
    SelectObject(dc, of);
    Shapes sh(dc);
    const float cx = (float)rc.right - arrow / 2.0f, cy = (rc.top + rc.bottom) / 2.0f, s = (float)MulDiv(4, dpi, 96);
    const Fpt v[3] = {{cx - s, cy - s * 0.5f}, {cx, cy + s * 0.5f}, {cx + s, cy - s * 0.5f}};
    sh.stroke(v, 3, enabled ? p.faceDim : p.faceFaint, std::max(1.0f, (float)MulDiv(3, dpi, 192)), false, true);
}

// A drop-down list (CBS_DROPDOWNLIST): drawn as a flat box; Windows still opens its list.
LRESULT CALLBACK comboProc(HWND h, UINT msg, WPARAM wp, LPARAM lp, UINT_PTR id, DWORD_PTR) {
    const bool list = (GetWindowLongW(h, GWL_STYLE) & 3) == CBS_DROPDOWNLIST;
    if (!list) return DefSubclassProc(h, msg, wp, lp);
    switch (msg) {
    case WM_ERASEBKGND: return 1;
    case WM_PAINT: {
        PAINTSTRUCT ps;
        HDC dc = BeginPaint(h, &ps);
        buffered(h, dc, [&](HDC m, const RECT& rc) { paintCombo(h, m, rc); });
        EndPaint(h, &ps);
        return 0;
    }
    case WM_PRINTCLIENT: {
        RECT rc;
        GetClientRect(h, &rc);
        paintCombo(h, (HDC)wp, rc);
        return 0;
    }
    case WM_NCDESTROY:
        RemovePropW(h, kHotProp);
        RemoveWindowSubclass(h, comboProc, id);
        break;
    }
    trackHot(h, msg);
    const LRESULT r = DefSubclassProc(h, msg, wp, lp);
    if (drawsItself(msg)) RedrawWindow(h, nullptr, nullptr, RDW_INVALIDATE | RDW_UPDATENOW);
    return r;
}

}  // namespace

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

#endif  // THEME_GDI_ONLY

// ---------------------------------------------------------------- menus drawn by the app
//
// Windows' menus keep a frame of their own (a raised edge, a light line in
// the dark theme) that cannot be taken away reliably. So the app shows its
// menus itself: the same HMENU (its items, states and submenus, made ready
// by the owner's WM_INITMENUPOPUP as for Windows' menus), in popup windows
// of its own with the app's colours and fonts, a shadow and no frame. The
// keys are those of Windows' menus: Up / Down, Right / Enter into a submenu,
// Left / Esc out of it, Home / End, the underlined letter; Left / Right on a
// menu of the menu bar go to the next menu.

namespace {

const wchar_t* const kMenuClass = L"JustNotepadMenu";

struct TmItem {
    UINT id = 0;
    HMENU sub = nullptr;
    std::wstring label, keys;
    bool sep = false, disabled = false, checked = false, radio = false;
    UiIcon icon = UI_NONE;
    wchar_t mnem = 0;
    int y = 0, h = 0;
};

struct TmLevel {
    HMENU menu = nullptr;
    HWND wnd = nullptr;
    HWND shadow = nullptr;  // the soft shadow round it (a see-through window just behind it)
    // A submenu: the side it hangs from (its parent's item), and where that item is, in its own coordinates.
    bool fromLeft = true;  // the parent is on its left (false: it opened to the left of it)
    int linkY = 0, linkH = 0;
    std::vector<TmItem> items;
    int sel = -1;
    int scroll = 0;     // how far the items are scrolled up (a menu taller than the screen)
    int contentH = 0;   // all the items, with the padding
    // Where the text starts and how far before the right edge it ends: the
    // column for checks and icons, and the one for submenu chevrons, only
    // when some item has one (otherwise just padding); a submenu's accent
    // edge on the side it hangs from besides.
    int textL = 0, textR = 0;
    int pad = 0;  // above the first item and below the last: none in a submenu (see tmPad)
    RECT rc = {};       // on the screen
};

struct TmState {
    MenuTrack* t = nullptr;
    Palette p;
    HFONT font = nullptr;
    int dpi = 96, textH = 16;
    std::vector<TmLevel> levels;
    bool keys = false, done = false;
    UINT result = 0;
};
TmState* g_tm = nullptr;

int tmPx(int n) { return MulDiv(n, g_tm ? g_tm->dpi : 96, 96); }
// Compact: rows as high as the text and a little; the highlight and the
// separators run edge to edge (no margin at the sides, only padding inside).
int tmPad() { return tmPx(3); }  // (a menu of its own; a submenu has none: its first item is level with its parent's)
int tmItemH() { return std::max(tmPx(22), g_tm->textH + tmPx(6)); }
int tmSepH() { return tmPx(7); }
int tmCheckW() { return tmPx(26); }
int tmArrowW() { return tmPx(20); }
// How far a submenu reaches in under the menu it opens from: none. (It was
// 4 px, but what is under the parent is not always hidden by it: then it
// showed as a strip of the menu outside the accent edge.)
int tmSubOverlap() { return 0; }
int tmEdgeW() { return tmPx(3); }       // a submenu's accent edge
int tmSidePad() { return tmPx(10); }    // text from the side when there is no column there

bool tmSelectable(const TmItem& it) { return !it.sep && !it.disabled; }

// The items of a menu, as the owner has just made them ready; returns the menu's size.
SIZE tmBuild(TmLevel& L) {
    if (g_tm->t->owner) SendMessageW(g_tm->t->owner, WM_INITMENUPOPUP, (WPARAM)L.menu, MAKELPARAM(0, FALSE));
    L.items.clear();
    const int n = GetMenuItemCount(L.menu);
    HDC dc = GetDC(nullptr);
    HGDIOBJ of = SelectObject(dc, g_tm->font);
    int maxL = 0, maxK = 0, y = L.pad;
    for (int i = 0; i < n; i++) {
        MENUITEMINFOW mii = {sizeof(mii)};
        mii.fMask = MIIM_FTYPE | MIIM_STATE | MIIM_ID | MIIM_SUBMENU;
        if (!GetMenuItemInfoW(L.menu, (UINT)i, TRUE, &mii)) continue;
        TmItem it;
        it.id = mii.wID;
        it.sub = mii.hSubMenu;
        it.sep = (mii.fType & MFT_SEPARATOR) != 0;
        it.radio = (mii.fType & MFT_RADIOCHECK) != 0;
        it.disabled = (mii.fState & (MFS_DISABLED | MFS_GRAYED)) != 0;
        it.checked = (mii.fState & MFS_CHECKED) != 0;
        if (!it.sep) {
            std::wstring text = themeMenuItemText(L.menu, i);
            const size_t tab = text.find(L'\t');
            if (tab != std::wstring::npos) {
                it.keys = text.substr(tab + 1);
                text.resize(tab);
            }
            it.label = text;
            for (size_t k = 0; k + 1 < text.size(); k++)
                if (text[k] == L'&') {
                    if (text[k + 1] == L'&') {
                        k++;
                        continue;
                    }
                    it.mnem = (wchar_t)towlower(text[k + 1]);
                    break;
                }
            if (!it.sub) it.icon = themeMenuIcon(it.id);
            RECT a = {};
            DrawTextW(dc, it.label.c_str(), -1, &a, DT_CALCRECT | DT_SINGLELINE);
            maxL = std::max(maxL, (int)(a.right - a.left));
            if (!it.keys.empty()) {
                RECT b = {};
                DrawTextW(dc, it.keys.c_str(), -1, &b, DT_CALCRECT | DT_SINGLELINE | DT_NOPREFIX);
                maxK = std::max(maxK, (int)(b.right - b.left));
            }
        }
        it.y = y;
        it.h = it.sep ? tmSepH() : tmItemH();
        y += it.h;
        L.items.push_back(it);
    }
    SelectObject(dc, of);
    ReleaseDC(nullptr, dc);
    if (L.items.empty()) {  // (an empty menu still shows, as one greyed line)
        TmItem it;
        it.label = L"(empty)";
        it.disabled = true;
        it.y = y;
        it.h = tmItemH();
        y += it.h;
        L.items.push_back(it);
    }
    L.contentH = y + L.pad;
    bool marks = false, subs = false;
    for (const TmItem& it : L.items) {
        if (it.checked || it.radio || it.icon != UI_NONE) marks = true;
        if (it.sub) subs = true;
    }
    L.textL = marks ? tmCheckW() : tmSidePad();
    L.textR = subs ? tmArrowW() : tmSidePad();
    const int w = std::max(tmPx(150), L.textL + maxL + (maxK ? tmPx(24) + maxK : 0) + L.textR);
    return SIZE{w, L.contentH};
}

void tmPaint(TmLevel& L, HDC dc, const RECT& rc) {
    const Palette& p = g_tm->p;
    auto fill = [&](int l, int t, int r, int b, COLORREF c) {
        if (r <= l || b <= t) return;
        RECT x = {l, t, r, b};
        SetBkColor(dc, c);
        ExtTextOutW(dc, 0, 0, ETO_OPAQUE, &x, L"", 0, nullptr);
    };
    fill(rc.left, rc.top, rc.right, rc.bottom, p.bg);
    // A submenu: an edge of the accent all the way down the side it hangs
    // from (just past where the menu above it covers it), so the parent's
    // highlighted item runs straight into it.
    if (L.linkH > 0) {
        const int w = tmEdgeW(), o = tmSubOverlap();
        if (L.fromLeft) fill(rc.left + o, rc.top, rc.left + o + w, rc.bottom, p.accent);
        else fill(rc.right - o - w, rc.top, rc.right - o, rc.bottom, p.accent);
    }
    HGDIOBJ of = SelectObject(dc, g_tm->font);
    SetBkMode(dc, TRANSPARENT);
    for (int i = 0; i < (int)L.items.size(); i++) {
        const TmItem& it = L.items[(size_t)i];
        const int y = it.y - L.scroll;
        if (y + it.h <= 0 || y >= rc.bottom) continue;
        if (it.sep) {
            const int ly = y + it.h / 2;
            fill(rc.left, ly, rc.right, ly + std::max(1, tmPx(1)), p.border);
            continue;
        }
        const bool sel = i == L.sel && !it.disabled;
        if (sel) fill(rc.left, y, rc.right, y + it.h, p.accent);  // edge to edge
        const COLORREF fg = it.disabled ? p.faceFaint : sel ? p.accentText : p.fg;
        const RECT box = {L.textL - tmCheckW(), y, L.textL, y + it.h};
        if (it.checked) {
            Shapes sh(dc, false);
            if (sh.ok()) {
                const float cx = (box.left + box.right) / 2.0f, cy = (box.top + box.bottom) / 2.0f, s = (float)tmPx(4);
                if (it.radio) {
                    sh.disc(cx, cy, s * 0.75f, fg);
                } else {
                    const Fpt pts[3] = {{cx - s, cy}, {cx - s * 0.3f, cy + s * 0.75f}, {cx + s, cy - s * 0.8f}};
                    sh.stroke(pts, 3, fg, (float)tmPx(2) * 0.8f, false, true);
                }
            }
        } else if (it.icon != UI_NONE) {
            const int s = tmPx(16), cx = (box.left + box.right - s) / 2, cy = (box.top + box.bottom - s) / 2;
            drawUiIcon(dc, RECT{cx, cy, cx + s, cy + s}, it.icon, fg);
        }
        SetTextColor(dc, fg);
        RECT t = {L.textL, y, rc.right - L.textR, y + it.h};
        DrawTextW(dc, it.label.c_str(), -1, &t, DT_LEFT | DT_VCENTER | DT_SINGLELINE | (g_tm->keys ? 0 : DT_HIDEPREFIX));
        if (!it.keys.empty()) {
            SetTextColor(dc, it.disabled ? p.faceFaint : sel ? p.accentText : p.faceDim);
            DrawTextW(dc, it.keys.c_str(), -1, &t, DT_RIGHT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX);
        }
        if (it.sub) {  // a chevron
            Shapes sh(dc, false);
            if (sh.ok()) {
                const float cx = (float)(rc.right - L.textR) + tmArrowW() / 2.0f, cy = y + it.h / 2.0f, s = (float)tmPx(3);
                const Fpt v[3] = {{cx - s * 0.6f, cy - s * 1.3f}, {cx + s * 0.7f, cy}, {cx - s * 0.6f, cy + s * 1.3f}};
                sh.stroke(v, 3, fg, std::max(1.0f, (float)tmPx(3) * 0.45f), false, true);
            }
        }
    }
    // A menu taller than the screen: marks at the ends that there is more.
    if (L.scroll > 0) fill(rc.left, rc.top, rc.right, rc.top + tmPx(2), p.accent);
    if (L.scroll + (rc.bottom - rc.top) < L.contentH) fill(rc.left, rc.bottom - tmPx(2), rc.right, rc.bottom, p.accent);
    SelectObject(dc, of);
}

LRESULT CALLBACK tmProc(HWND h, UINT msg, WPARAM wp, LPARAM lp) {
    switch (msg) {
    case WM_MOUSEACTIVATE: return MA_NOACTIVATE;
    case WM_ERASEBKGND: return 1;
    case WM_PAINT: {
        PAINTSTRUCT ps;
        HDC dc = BeginPaint(h, &ps);
        RECT rc;
        GetClientRect(h, &rc);
        TmLevel* L = nullptr;
        if (g_tm)
            for (auto& l : g_tm->levels)
                if (l.wnd == h) L = &l;
        if (L && rc.right > 0 && rc.bottom > 0) {
#ifdef THEME_GDI_ONLY
            HDC mem = CreateCompatibleDC(dc);
            HBITMAP bmp = CreateCompatibleBitmap(dc, rc.right, rc.bottom);
            HGDIOBJ old = SelectObject(mem, bmp);
            tmPaint(*L, mem, rc);
            BitBlt(dc, 0, 0, rc.right, rc.bottom, mem, 0, 0, SRCCOPY);
            SelectObject(mem, old);
            DeleteObject(bmp);
            DeleteDC(mem);
#else
            tmPaint(*L, dc, rc);  // (into the frame: the renderer shows the whole menu at once)
#endif
        }
        EndPaint(h, &ps);
        return 0;
    }
    }
    return DefWindowProcW(h, msg, wp, lp);
}

void tmRedraw(TmLevel& L) {
    if (L.wnd) {
        InvalidateRect(L.wnd, nullptr, FALSE);
        UpdateWindow(L.wnd);
    }
}

// A soft shadow round a menu: a see-through window just behind it, a little
// larger, dark at the menu's edge and fading out, a touch more below than above.
const wchar_t* const kMenuShadowClass = L"JustNotepadMenuShadow";

#ifndef THEME_GDI_ONLY
// In the app the shadow is a picture with alpha shown by DirectComposition
// (gfx::targetSeeThrough): no layered window, no GDI.
struct ShadowPic {
    gfx::Target* target = nullptr;
    gfx::Sheet* sheet = nullptr;
};
std::unordered_map<HWND, ShadowPic> g_shadowPics;

LRESULT CALLBACK tmShadowProc(HWND h, UINT msg, WPARAM wp, LPARAM lp) {
    switch (msg) {
    case WM_NCHITTEST: return HTTRANSPARENT;
    case WM_MOUSEACTIVATE: return MA_NOACTIVATE;
    case WM_ERASEBKGND: return 1;
    case WM_PAINT: ValidateRect(h, nullptr); return 0;
    case WM_NCDESTROY: {
        const auto it = g_shadowPics.find(h);
        if (it != g_shadowPics.end()) {
            gfx::release(it->second.target);
            gfx::sheetFree(it->second.sheet);
            g_shadowPics.erase(it);
        }
        dxui::leaveAlone(h, false);
        break;
    }
    }
    return DefWindowProcW(h, msg, wp, lp);
}
#endif

HWND tmShadow(const RECT& menu, HWND above, bool dark) {
    static bool registered = false;
    if (!registered) {
        WNDCLASSEXW c = {sizeof(c)};
#ifdef THEME_GDI_ONLY
        c.lpfnWndProc = DefWindowProcW;
#else
        c.lpfnWndProc = tmShadowProc;
#endif
        c.hInstance = GetModuleHandleW(nullptr);
        c.lpszClassName = kMenuShadowClass;
        RegisterClassExW(&c);
        registered = true;
    }
    // Two shadows in one, as light falls in current designs: a wide soft one
    // all round (ambient) and a closer, darker one moved down (key).
    const int S = tmPx(44);                       // how far the wide one reaches out (past three of its sigmas: no visible edge)
    const RECT r = {menu.left - S, menu.top - S, menu.right + S, menu.bottom + S};
    const int W = r.right - r.left, H = r.bottom - r.top;
    if (W <= 0 || H <= 0) return nullptr;
#ifndef THEME_GDI_ONLY
    HWND w = CreateWindowExW(WS_EX_NOREDIRECTIONBITMAP | WS_EX_TRANSPARENT | WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE | WS_EX_TOPMOST,
                             kMenuShadowClass, L"", WS_POPUP, r.left, r.top, W, H, nullptr, nullptr, GetModuleHandleW(nullptr), nullptr);
    if (!w) return nullptr;
    dxui::leaveAlone(w, true);  // (drawn here, once: not a window the frames are for)
    std::vector<unsigned char> bits((size_t)W * (size_t)H * 4, 0);
    {
        const float ambPeak = dark ? 0.32f : 0.10f, keyPeak = dark ? 0.45f : 0.16f;
        const float ambSigma = (float)tmPx(14), keySigma = (float)tmPx(6), keyDy = (float)tmPx(6);
        // The menu inside the picture (a little inside its edge: the shadow is already there at the edge).
        const float in = (float)tmPx(2);
        const float l = (float)S + in, t = (float)S + in, rr = (float)(W - S) - in, b = (float)(H - S) - in;
        auto dist = [&](float x, float y, float oy) {
            const float dx = std::max({l - x, 0.0f, x - rr}), dy = std::max({t + oy - y, 0.0f, y - (b + oy)});
            return std::sqrt(dx * dx + dy * dy);
        };
        unsigned* px = (unsigned*)bits.data();
        for (int y = 0; y < H; y++)
            for (int x = 0; x < W; x++) {
                const float fx = (float)x + 0.5f, fy = (float)y + 0.5f;
                const float da = dist(fx, fy, 0.0f), dk = dist(fx, fy, keyDy);
                const float aa = ambPeak * std::exp(-(da * da) / (2.0f * ambSigma * ambSigma));
                const float ak = keyPeak * std::exp(-(dk * dk) / (2.0f * keySigma * keySigma));
                const float a = 1.0f - (1.0f - aa) * (1.0f - ak);
                px[(size_t)y * W + x] = (unsigned)(std::min(1.0f, a) * 255.0f + 0.5f) << 24;  // black, the colour multiplied by alpha already
            }
    }
    ShadowPic pic;
    pic.sheet = gfx::sheetMake();
    gfx::sheetSetBgra(pic.sheet, bits.data(), W, H);
    pic.target = gfx::targetSeeThrough(w, W, H);
    if (!pic.target) {  // (no DirectComposition: no shadow)
        gfx::sheetFree(pic.sheet);
        DestroyWindow(w);
        return nullptr;
    }
    gfx::DrawList list;
    list.sheet(pic.sheet, 0, 0);
    gfx::render(pic.target, list, RGB(0, 0, 0), false);
    g_shadowPics[w] = pic;
#else
    HWND w = CreateWindowExW(WS_EX_LAYERED | WS_EX_TRANSPARENT | WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE | WS_EX_TOPMOST, kMenuShadowClass, L"",
                             WS_POPUP, r.left, r.top, W, H, nullptr, nullptr, GetModuleHandleW(nullptr), nullptr);
    if (!w) return nullptr;
    BITMAPINFO bi = {};
    bi.bmiHeader.biSize = sizeof(bi.bmiHeader);
    bi.bmiHeader.biWidth = W;
    bi.bmiHeader.biHeight = -H;
    bi.bmiHeader.biPlanes = 1;
    bi.bmiHeader.biBitCount = 32;
    bi.bmiHeader.biCompression = BI_RGB;
    void* bits = nullptr;
    HDC screen = GetDC(nullptr);
    HBITMAP bmp = CreateDIBSection(screen, &bi, DIB_RGB_COLORS, &bits, nullptr, 0);
    if (bmp && bits) {
        const float ambPeak = dark ? 0.32f : 0.10f, keyPeak = dark ? 0.45f : 0.16f;
        const float ambSigma = (float)tmPx(14), keySigma = (float)tmPx(6), keyDy = (float)tmPx(6);
        // The menu inside the picture (a little inside its edge: the shadow is already there at the edge).
        const float in = (float)tmPx(2);
        const float l = (float)S + in, t = (float)S + in, rr = (float)(W - S) - in, b = (float)(H - S) - in;
        auto dist = [&](float x, float y, float oy) {
            const float dx = std::max({l - x, 0.0f, x - rr}), dy = std::max({t + oy - y, 0.0f, y - (b + oy)});
            return std::sqrt(dx * dx + dy * dy);
        };
        unsigned* px = (unsigned*)bits;
        for (int y = 0; y < H; y++)
            for (int x = 0; x < W; x++) {
                const float fx = (float)x + 0.5f, fy = (float)y + 0.5f;
                const float da = dist(fx, fy, 0.0f), dk = dist(fx, fy, keyDy);
                const float aa = ambPeak * std::exp(-(da * da) / (2.0f * ambSigma * ambSigma));
                const float ak = keyPeak * std::exp(-(dk * dk) / (2.0f * keySigma * keySigma));
                const float a = 1.0f - (1.0f - aa) * (1.0f - ak);
                px[(size_t)y * W + x] = (unsigned)(std::min(1.0f, a) * 255.0f + 0.5f) << 24;  // black, the colour multiplied by alpha already
            }
        HDC mem = CreateCompatibleDC(screen);
        HGDIOBJ old = SelectObject(mem, bmp);
        POINT src = {0, 0}, dst = {r.left, r.top};
        SIZE sz = {W, H};
        BLENDFUNCTION bf = {AC_SRC_OVER, 0, 255, AC_SRC_ALPHA};
        UpdateLayeredWindow(w, screen, &dst, &sz, mem, &src, 0, &bf, ULW_ALPHA);
        SelectObject(mem, old);
        DeleteDC(mem);
    }
    if (bmp) DeleteObject(bmp);
    ReleaseDC(nullptr, screen);
#endif
    // Just behind the menu.
    SetWindowPos(w, above, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE | SWP_SHOWWINDOW);
    return w;
}

// Shows a menu at a place: `beside` is the item it opens from (a submenu), or null for the first menu.
bool tmOpen(HMENU menu, const RECT* beside) {
    TmLevel L;
    L.menu = menu;
    L.pad = beside ? 0 : tmPad();
    SIZE sz = tmBuild(L);
    // A submenu is wider by what of it is under its parent and its accent
    // edge, so that its items keep their columns beside them.
    const int edge = beside ? tmSubOverlap() + tmEdgeW() : 0;
    sz.cx += edge;
    POINT at = g_tm->t->at;
    const RECT& ex = g_tm->t->exclude;
    MONITORINFO mi = {sizeof(mi)};
    POINT probe = beside ? POINT{beside->right, beside->top} : at;
    GetMonitorInfoW(MonitorFromPoint(probe, MONITOR_DEFAULTTONEAREST), &mi);
    const RECT wa = mi.rcWork;
    const int H = std::min<int>(sz.cy, wa.bottom - wa.top), W = std::min<int>(sz.cx, wa.right - wa.left);
    int x, y;
    bool fromLeft = true;
    if (beside) {  // flush against the parent's side, its first item level with the item it opens from; on the other side when there is no room
        const int overlap = tmSubOverlap();  // (see tmSubOverlap)
        x = beside->right - overlap;
        if (x + W > wa.right) {
            x = beside->left - W + overlap;
            fromLeft = false;
        }
        y = beside->top;
    } else if (!IsRectEmpty(&ex)) {  // a menu bar's menu: under its name, or above it
        x = ex.left;
        y = ex.bottom;
        if (y + H > wa.bottom && ex.top - H >= wa.top) y = ex.top - H;
    } else {
        x = (g_tm->t->flags & TPM_RIGHTALIGN) ? at.x - W : (g_tm->t->flags & TPM_CENTERALIGN) ? at.x - W / 2 : at.x;
        y = (g_tm->t->flags & TPM_BOTTOMALIGN) ? at.y - H : (g_tm->t->flags & TPM_VCENTERALIGN) ? at.y - H / 2 : at.y;
        if (!(g_tm->t->flags & TPM_BOTTOMALIGN) && y + H > wa.bottom && at.y - H >= wa.top) y = at.y - H;  // flipped up, as Windows does
        if (!(g_tm->t->flags & TPM_RIGHTALIGN) && x + W > wa.right && at.x - W >= wa.left) x = at.x - W;
    }
    x = std::clamp<int>(x, wa.left, std::max<int>(wa.left, wa.right - W));
    y = std::clamp<int>(y, wa.top, std::max<int>(wa.top, wa.bottom - H));
    static bool registered = false;
    if (!registered) {
        WNDCLASSEXW c = {sizeof(c)};
        c.lpfnWndProc = tmProc;
        c.hInstance = GetModuleHandleW(nullptr);
        c.hCursor = LoadCursorW(nullptr, IDC_HAND);
        c.lpszClassName = kMenuClass;
        RegisterClassExW(&c);
        registered = true;
    }
    L.wnd = CreateWindowExW(WS_EX_TOOLWINDOW | WS_EX_TOPMOST | WS_EX_NOACTIVATE, kMenuClass, L"", WS_POPUP, x, y, W, H, g_tm->t->owner,
                            nullptr, GetModuleHandleW(nullptr), nullptr);
    if (!L.wnd) return false;
    squareCorners(L.wnd);
    const COLORREF none = 0xFFFFFFFE;  // DWMWA_COLOR_NONE: no Windows 11 border line
    DwmSetWindowAttribute(L.wnd, 34, &none, sizeof(none));
    L.rc = {x, y, x + W, y + H};
    if (beside) {
        L.fromLeft = fromLeft;
        (fromLeft ? L.textL : L.textR) += edge;
        L.linkY = beside->top - y;
        L.linkH = beside->bottom - beside->top;
    }
    if (g_tm->keys)
        for (int i = 0; i < (int)L.items.size(); i++)
            if (tmSelectable(L.items[(size_t)i])) {
                L.sel = i;
                break;
            }
    g_tm->levels.push_back(std::move(L));
    TmLevel& shown = g_tm->levels.back();
#ifndef THEME_GDI_ONLY
    dxui::drawNow(shown.wnd);  // (its first frame before it shows: never an empty window)
#endif
    ShowWindow(shown.wnd, SW_SHOWNOACTIVATE);
    UpdateWindow(shown.wnd);
    shown.shadow = tmShadow(shown.rc, shown.wnd, g_tm->p.dark);
    // The first menu on top, each submenu under the menu it opens from (it
    // comes out from underneath it), and all the shadows under every menu.
    HWND prev = HWND_TOPMOST;
    for (size_t i = 0; i < g_tm->levels.size(); i++) {
        SetWindowPos(g_tm->levels[i].wnd, prev, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE | SWP_NOOWNERZORDER);
        prev = g_tm->levels[i].wnd;
    }
    for (size_t i = g_tm->levels.size(); i-- > 0;)
        if (HWND sh = g_tm->levels[i].shadow) {
            SetWindowPos(sh, prev, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE | SWP_NOOWNERZORDER);
            prev = sh;
        }
    return true;
}

void tmRedraw(TmLevel& L);

void tmCloseFrom(size_t level) {
    const bool closed = g_tm->levels.size() > level;
    while (g_tm->levels.size() > level) {
        HWND w = g_tm->levels.back().wnd;
        if (HWND sh = g_tm->levels.back().shadow) DestroyWindow(sh);
        g_tm->levels.pop_back();
        if (w) DestroyWindow(w);
    }
    if (closed && !g_tm->levels.empty() && level > 0) tmRedraw(g_tm->levels.back());  // (its item's highlight goes back to its own width)
}

// Keeps the selected item of a tall menu in view.
void tmReveal(TmLevel& L) {
    if (L.sel < 0) return;
    const TmItem& it = L.items[(size_t)L.sel];
    const int H = L.rc.bottom - L.rc.top;
    if (it.y - L.scroll < L.pad) L.scroll = std::max(0, it.y - L.pad);
    else if (it.y + it.h - L.scroll > H - L.pad) L.scroll = std::min(L.contentH - H, it.y + it.h - H + L.pad);
}

// The item of a level at a point of the screen (-1: none, or not on that menu).
int tmItemAt(const TmLevel& L, POINT s) {
    if (!PtInRect(&L.rc, s)) return -1;
    const int y = s.y - L.rc.top + L.scroll;
    for (int i = 0; i < (int)L.items.size(); i++)
        if (y >= L.items[(size_t)i].y && y < L.items[(size_t)i].y + L.items[(size_t)i].h) return i;
    return -1;
}

void tmOpenSub(size_t level, bool fromKeys) {
    TmLevel& L = g_tm->levels[level];
    if (L.sel < 0) return;
    const TmItem& it = L.items[(size_t)L.sel];
    if (!it.sub || it.disabled) return;
    tmCloseFrom(level + 1);
    RECT r = {g_tm->levels[level].rc.left, g_tm->levels[level].rc.top + it.y - g_tm->levels[level].scroll, g_tm->levels[level].rc.right,
              g_tm->levels[level].rc.top + it.y - g_tm->levels[level].scroll + it.h};
    const bool keys = g_tm->keys;
    g_tm->keys = fromKeys || keys;
    tmOpen(it.sub, &r);
    g_tm->keys = keys || fromKeys;
    if (level < g_tm->levels.size()) tmRedraw(g_tm->levels[level]);
}

// An item was chosen (Enter, a click): a submenu opens, a command ends the menu.
void tmChoose(size_t level, bool fromKeys) {
    TmLevel& L = g_tm->levels[level];
    if (L.sel < 0) return;
    const TmItem& it = L.items[(size_t)L.sel];
    if (!tmSelectable(it)) return;
    if (it.sub) {
        tmOpenSub(level, fromKeys);
        return;
    }
    g_tm->result = it.id;
    g_tm->done = true;
}

void tmMove(TmLevel& L, int dir) {
    const int n = (int)L.items.size();
    if (n == 0) return;
    int i = L.sel;
    for (int k = 0; k < n; k++) {
        i = i < 0 ? (dir > 0 ? 0 : n - 1) : (i + dir + n) % n;
        if (tmSelectable(L.items[(size_t)i])) {
            L.sel = i;
            tmReveal(L);
            tmRedraw(L);
            return;
        }
    }
}

void tmKey(WPARAM vk) {
    g_tm->keys = true;
    const size_t top = g_tm->levels.size() - 1;
    TmLevel& L = g_tm->levels[top];
    MenuTrack& t = *g_tm->t;
    switch (vk) {
    case VK_UP: tmMove(L, -1); break;
    case VK_DOWN: tmMove(L, 1); break;
    case VK_HOME:
        L.sel = -1;
        tmMove(L, 1);
        break;
    case VK_END:
        L.sel = -1;
        tmMove(L, -1);
        break;
    case VK_RIGHT:
        if (L.sel >= 0 && L.items[(size_t)L.sel].sub && !L.items[(size_t)L.sel].disabled) tmOpenSub(top, true);
        else if (t.barIndex >= 0) {
            t.next = t.barCount > 0 ? (t.barIndex + 1) % t.barCount : t.barIndex + 1;
            t.nextByKeys = true;
            g_tm->done = true;
        }
        break;
    case VK_LEFT:
        if (top > 0) {
            tmCloseFrom(top);
            tmRedraw(g_tm->levels.back());
        } else if (t.barIndex >= 0) {
            t.next = t.barCount > 0 ? (t.barIndex + t.barCount - 1) % t.barCount : -1;
            t.nextByKeys = true;
            g_tm->done = true;
        }
        break;
    case VK_ESCAPE:
        if (top > 0) tmCloseFrom(top);
        else g_tm->done = true;
        break;
    case VK_RETURN:
    case VK_SPACE: tmChoose(top, true); break;
    case VK_MENU:
    case VK_F10: g_tm->done = true; break;
    default: {
        // The underlined letter: chosen when it is the only one with it, selected otherwise.
        const UINT ch = MapVirtualKeyW((UINT)vk, MAPVK_VK_TO_CHAR);
        if (!ch) break;
        const wchar_t want = (wchar_t)towlower((wchar_t)ch);
        int found = -1, count = 0;
        for (int i = 0; i < (int)L.items.size(); i++)
            if (tmSelectable(L.items[(size_t)i]) && L.items[(size_t)i].mnem == want) {
                if (found < 0) found = i;
                count++;
            }
        if (found >= 0) {
            L.sel = found;
            tmRedraw(L);
            if (count == 1) tmChoose(top, true);
        }
    }
    }
}

}  // namespace

UINT themeTrackMenu(HMENU menu, MenuTrack& t, const Palette& p) {
    if (!menu || g_tm) return 0;  // (one at a time)
    TmState st;
    st.t = &t;
    st.p = p;
    st.font = t.font ? t.font : (HFONT)GetStockObject(DEFAULT_GUI_FONT);
    st.dpi = t.owner ? (int)GetDpiForWindow(t.owner) : 96;
    st.keys = t.keyboard;
    {
        HDC dc = GetDC(nullptr);
        HGDIOBJ of = SelectObject(dc, st.font);
        TEXTMETRICW tm = {};
        GetTextMetricsW(dc, &tm);
        st.textH = tm.tmHeight;
        SelectObject(dc, of);
        ReleaseDC(nullptr, dc);
    }
    t.next = -1;
    t.nextByKeys = false;
    g_tm = &st;
    if (!tmOpen(menu, nullptr)) {
        g_tm = nullptr;
        return 0;
    }
    HWND cap = st.levels[0].wnd;
    SetCapture(cap);
    {
        POINT at;
        GetCursorPos(&at);
        SetCursor(LoadCursorW(nullptr, PtInRect(&st.levels[0].rc, at) ? IDC_HAND : IDC_ARROW));
    }
    POINT last = {-100000, -100000};
    bool moved = false;
    while (!st.done) {
        if (GetCapture() != cap) {  // taken away (another window, the app left): the menu goes
            if (GetCapture() == nullptr && IsWindow(cap)) SetCapture(cap);
            else break;
        }
        if (t.owner && GetForegroundWindow() != t.owner && GetForegroundWindow() != GetAncestor(t.owner, GA_ROOT)) {
            HWND fg = GetForegroundWindow();
            DWORD pid = 0;
            GetWindowThreadProcessId(fg, &pid);
            if (pid != GetCurrentProcessId()) break;
        }
        MSG m;
        if (!GetMessageW(&m, nullptr, 0, 0)) {
            PostQuitMessage((int)m.wParam);
            break;
        }
        const POINT s = m.pt;
        switch (m.message) {
        case WM_MOUSEMOVE:
        case WM_NCMOUSEMOVE: {
            if (s.x == last.x && s.y == last.y) break;
            if (last.x != -100000) moved = true;
            last = s;
            {  // the pointing hand over a menu, the arrow elsewhere (the menu has the mouse: Windows does not ask)
                bool overMenu = false;
                for (const auto& L : st.levels)
                    if (PtInRect(&L.rc, s)) overMenu = true;
                SetCursor(LoadCursorW(nullptr, overMenu ? IDC_HAND : IDC_ARROW));
            }
            // Over which menu? The one on top first: a menu covers the edge of its submenu.
            bool over = false;
            for (size_t lv = 0; lv < st.levels.size(); lv++) {
                TmLevel& L = st.levels[lv];
                if (!PtInRect(&L.rc, s)) continue;
                over = true;
                const int i = tmItemAt(L, s);
                if (i != L.sel && (i < 0 || tmSelectable(L.items[(size_t)i]))) {
                    L.sel = i;
                    tmRedraw(L);
                    tmCloseFrom(lv + 1);
                    if (i >= 0 && L.items[(size_t)i].sub) tmOpenSub(lv, false);
                } else if (lv + 1 < st.levels.size() && i >= 0 && !L.items[(size_t)i].sub) {
                    tmCloseFrom(lv + 1);
                }
                break;
            }
            if (!over && t.barAt && moved) {  // sliding along the menu bar
                const int j = t.barAt(s);
                if (j >= 0 && j != t.barIndex) {
                    t.next = j;
                    st.done = true;
                }
            }
            break;
        }
        case WM_MOUSEWHEEL: {
            TmLevel& L = st.levels.back();
            const int H = L.rc.bottom - L.rc.top;
            if (L.contentH > H) {
                L.scroll = std::clamp(L.scroll - GET_WHEEL_DELTA_WPARAM(m.wParam) / WHEEL_DELTA * tmItemH() * 3, 0, L.contentH - H);
                tmRedraw(L);
            }
            break;
        }
        case WM_LBUTTONDOWN:
        case WM_RBUTTONDOWN:
        case WM_NCLBUTTONDOWN:
        case WM_NCRBUTTONDOWN: {
            bool inside = false;
            for (const auto& L : st.levels)
                if (PtInRect(&L.rc, s)) inside = true;
            if (!inside) {
                // On the menu bar's name of this menu: closed; on another: that one opens; elsewhere: closed.
                if (t.barAt) {
                    const int j = t.barAt(s);
                    if (j >= 0 && j != t.barIndex) t.next = j;
                }
                st.done = true;
            }
            break;
        }
        case WM_LBUTTONUP:
        case WM_RBUTTONUP:
        case WM_NCLBUTTONUP:
        case WM_NCRBUTTONUP: {
            for (size_t lv = 0; lv < st.levels.size(); lv++) {  // (the one on top first)
                TmLevel& L = st.levels[lv];
                if (!PtInRect(&L.rc, s)) continue;
                const int i = tmItemAt(L, s);
                if (i >= 0 && tmSelectable(L.items[(size_t)i]) && !L.items[(size_t)i].sub) {
                    L.sel = i;
                    tmChoose(lv, false);
                }
                break;
            }
            break;
        }
        case WM_KEYDOWN:
        case WM_SYSKEYDOWN:
            if ((m.wParam == VK_MENU || m.wParam == VK_F10) && (m.lParam & (1 << 30))) break;  // (held down since before: not a new press)
            tmKey(m.wParam);
            break;
        case WM_CHAR:
        case WM_SYSCHAR:
        case WM_KEYUP:
        case WM_SYSKEYUP:
        case WM_LBUTTONDBLCLK:
        case WM_RBUTTONDBLCLK:
            break;  // (the menu has them)
        case WM_CANCELMODE: st.done = true; break;
        default:
            TranslateMessage(&m);
            DispatchMessageW(&m);
            break;
        }
    }
    if (GetCapture() == cap) ReleaseCapture();
    tmCloseFrom(0);
    g_tm = nullptr;
    return st.result;
}


#ifndef THEME_GDI_ONLY
HWND themeShadow(const RECT& r, HWND above, bool dark) { return tmShadow(r, above, dark); }
#endif
