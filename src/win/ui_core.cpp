// The app's own controls: what they share, and the small ones (buttons,
// static text, links, drop-down lists, tooltips) and the dialog class.
#ifndef UNICODE
#define UNICODE
#endif
#define WIN32_LEAN_AND_MEAN
#ifndef NOMINMAX
#define NOMINMAX
#endif
#include <windows.h>
#include <dwmapi.h>

#include <unordered_map>

#include "ui_internal.h"

namespace ui {

Palette P = makePalette(true);
HFONT font = nullptr, bold = nullptr;
int dpi = 96;
HINSTANCE inst = nullptr;
void (*iconPainter)(HDC, const RECT&, int) = nullptr;
UINT (*menuShower)(HMENU, HWND, const RECT&) = nullptr;
void (*fileIcons)(HDC, const RECT&, const std::wstring&, bool) = nullptr;

namespace {
int g_textH = 16;

HFONT fontOf(HWND h) {
    HFONT f = (HFONT)GetPropW(h, L"JNFont");
    return f ? f : font;
}
}  // namespace

int textH() { return g_textH; }
int rowH() { return std::max(px(22), g_textH + px(6)); }

void fill(HDC dc, int l, int t, int r, int b, COLORREF c) {
    if (r <= l || b <= t) return;
    RECT x = {l, t, r, b};
    SetBkColor(dc, c);
    ExtTextOutW(dc, 0, 0, ETO_OPAQUE, &x, L"", 0, nullptr);
}

void frame(HDC dc, const RECT& r, COLORREF c, int w) {
    if (w <= 0) w = edge();
    fill(dc, r.left, r.top, r.right, r.top + w, c);
    fill(dc, r.left, r.bottom - w, r.right, r.bottom, c);
    fill(dc, r.left, r.top + w, r.left + w, r.bottom - w, c);
    fill(dc, r.right - w, r.top + w, r.right, r.bottom - w, c);
}

int text(HDC dc, const RECT& r, const std::wstring& s, COLORREF c, UINT align, HFONT f) {
    if (s.empty() || r.right <= r.left) return 0;
    HGDIOBJ of = SelectObject(dc, f ? f : font);
    SetBkMode(dc, TRANSPARENT);
    SetTextColor(dc, c);
    RECT x = r;
    DrawTextW(dc, s.c_str(), (int)s.size(), &x, align | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX | DT_END_ELLIPSIS);
    SIZE sz = {};
    GetTextExtentPoint32W(dc, s.c_str(), (int)s.size(), &sz);
    SelectObject(dc, of);
    return std::min((int)sz.cx, (int)(r.right - r.left));
}

int textWidth(const std::wstring& s, HFONT f) {
    if (s.empty()) return 0;
    HDC m = vg::measuring();
    HGDIOBJ of = SelectObject(m, f ? f : font);
    SIZE sz = {};
    GetTextExtentPoint32W(m, s.c_str(), (int)s.size(), &sz);
    SelectObject(m, of);
    return (int)sz.cx;
}

void chevron(HDC dc, float cx, float cy, float s, int dir, COLORREF c) {
    int ox = 0, oy = 0;
    gfx::DrawList* L = vg::target(dc, &ox, &oy);
    if (!L) return;
    const float w = std::max(1.0f, s * 0.32f);
    float x0, y0, x1, y1, x2, y2;
    switch (dir) {
    case 0: x0 = cx - s * 0.3f, y0 = cy - s * 0.6f, x1 = cx + s * 0.3f, y1 = cy, x2 = cx - s * 0.3f, y2 = cy + s * 0.6f; break;
    case 1: x0 = cx - s * 0.6f, y0 = cy - s * 0.3f, x1 = cx, y1 = cy + s * 0.3f, x2 = cx + s * 0.6f, y2 = cy - s * 0.3f; break;
    case 2: x0 = cx + s * 0.3f, y0 = cy - s * 0.6f, x1 = cx - s * 0.3f, y1 = cy, x2 = cx + s * 0.3f, y2 = cy + s * 0.6f; break;
    default: x0 = cx - s * 0.6f, y0 = cy + s * 0.3f, x1 = cx, y1 = cy - s * 0.3f, x2 = cx + s * 0.6f, y2 = cy + s * 0.3f; break;
    }
    L->line(ox + x0, oy + y0, ox + x1, oy + y1, w, c);
    L->line(ox + x1, oy + y1, ox + x2, oy + y2, w, c);
    L->disc(ox + x1, oy + y1, w / 2, c);
}

void tick(HDC dc, const RECT& b, COLORREF c) {
    int ox = 0, oy = 0;
    gfx::DrawList* L = vg::target(dc, &ox, &oy);
    if (!L) return;
    const float u = (float)(b.right - b.left) / 16.0f, x = (float)(ox + b.left), y = (float)(oy + b.top), w = std::max(1.0f, 1.7f * u);
    L->line(x + 4.0f * u, y + 8.3f * u, x + 6.8f * u, y + 11.0f * u, w, c);
    L->line(x + 6.8f * u, y + 11.0f * u, x + 12.2f * u, y + 5.2f * u, w, c);
    L->disc(x + 6.8f * u, y + 11.0f * u, w / 2, c);
}

LRESULT notify(HWND h, UINT code, NMHDR* nm) {
    nm->hwndFrom = h;
    nm->idFrom = (UINT_PTR)GetDlgCtrlID(h);
    nm->code = code;
    return SendMessageW(GetParent(h), WM_NOTIFY, nm->idFrom, (LPARAM)nm);
}

void command(HWND h, UINT code) { SendMessageW(GetParent(h), WM_COMMAND, MAKEWPARAM(GetDlgCtrlID(h), code), (LPARAM)h); }

std::wstring windowText(HWND h) {
    const int n = GetWindowTextLengthW(h);
    std::wstring s((size_t)n + 1, L'\0');
    GetWindowTextW(h, &s[0], n + 1);
    s.resize((size_t)n);
    return s;
}

bool takeFrame(HWND h) {
    const LONG st = GetWindowLongW(h, GWL_STYLE), ex = GetWindowLongW(h, GWL_EXSTYLE);
    const LONG exMask = WS_EX_CLIENTEDGE | WS_EX_STATICEDGE | WS_EX_WINDOWEDGE | WS_EX_DLGMODALFRAME;
    const bool had = (st & (WS_BORDER | WS_DLGFRAME)) || (ex & exMask);
    if (had) {
        SetWindowLongW(h, GWL_STYLE, st & ~(WS_BORDER | WS_DLGFRAME));
        SetWindowLongW(h, GWL_EXSTYLE, ex & ~exMask);
    }
    return had;
}

void setVScroll(HWND h, int total, int page, int pos) {
    SCROLLINFO si = {sizeof(si), SIF_RANGE | SIF_PAGE | SIF_POS | SIF_DISABLENOSCROLL};
    si.nMin = 0;
    si.nMax = std::max(0, total - 1);
    si.nPage = (UINT)std::max(1, page);
    si.nPos = pos;
    const bool need = total > page;
    if (!need) si.fMask &= ~SIF_DISABLENOSCROLL;
    SetScrollInfo(h, SB_VERT, &si, TRUE);
    ShowScrollBar(h, SB_VERT, need);
}

int vscrollTo(HWND h, WPARAM wp, int pos, int page, int total) {
    switch (LOWORD(wp)) {
    case SB_LINEUP: pos -= 1; break;
    case SB_LINEDOWN: pos += 1; break;
    case SB_PAGEUP: pos -= std::max(1, page - 1); break;
    case SB_PAGEDOWN: pos += std::max(1, page - 1); break;
    case SB_TOP: pos = 0; break;
    case SB_BOTTOM: pos = total; break;
    case SB_THUMBTRACK:
    case SB_THUMBPOSITION: {
        SCROLLINFO si = {sizeof(si), SIF_TRACKPOS};
        GetScrollInfo(h, SB_VERT, &si);
        pos = si.nTrackPos;
        break;
    }
    default: break;
    }
    return std::clamp(pos, 0, std::max(0, total - page));
}

// ---------------------------------------------------------------- tooltips

namespace {

struct TipTool {
    UINT flags = 0;
    HWND hwnd = nullptr;
    UINT_PTR id = 0;
    RECT rect = {};
    std::wstring text;
    bool callback = false;
};

struct TipState {
    std::vector<TipTool> tools;
    int pending = -1, shown = -1;
    std::wstring text;
};
std::unordered_map<HWND, TipState> g_tips;
const UINT_PTR kTipShow = 1, kTipHide = 2;

// Where a tool is under the mouse (window coordinates of the tool's window), -1: none.
int tipToolAt(TipState& t, HWND hwnd, POINT pt) {
    for (size_t i = 0; i < t.tools.size(); i++) {
        const TipTool& k = t.tools[i];
        if (k.hwnd != hwnd && !((k.flags & TTF_IDISHWND) && (HWND)k.id == hwnd)) continue;
        if (k.flags & TTF_IDISHWND) return (int)i;
        if (PtInRect(&k.rect, pt)) return (int)i;
    }
    return -1;
}

void tipPlace(HWND tip, const std::wstring& s, POINT screen) {
    const bool wasShown = IsWindowVisible(tip) != 0;
    const int padX = px(8), padY = px(4);
    const int maxW = px(480);
    const int w = std::min(maxW, textWidth(s) + 2 * padX), h = textH() + 2 * padY;
    MONITORINFO mi = {sizeof(mi)};
    GetMonitorInfoW(MonitorFromPoint(screen, MONITOR_DEFAULTTONEAREST), &mi);
    int x = screen.x, y = screen.y + px(20);
    x = std::clamp<int>(x, mi.rcWork.left, std::max<int>(mi.rcWork.left, mi.rcWork.right - w));
    if (y + h > mi.rcWork.bottom) y = screen.y - h - px(4);
    SetWindowPos(tip, HWND_TOPMOST, x, y, w, h, SWP_NOACTIVATE);
    redraw(tip);
    if (!wasShown) dxui::drawNow(tip);  // (drawn before it shows: never an empty box)
    ShowWindow(tip, SW_SHOWNOACTIVATE);
}

void tipHide(HWND tip) {
    auto it = g_tips.find(tip);
    if (it != g_tips.end()) it->second.shown = -1;
    KillTimer(tip, kTipShow);
    KillTimer(tip, kTipHide);
    if (IsWindowVisible(tip)) ShowWindow(tip, SW_HIDE);
}

LRESULT CALLBACK tipToolProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp, UINT_PTR id, DWORD_PTR) {
    HWND tip = (HWND)id;
    auto it = g_tips.find(tip);
    if (it == g_tips.end()) {
        if (msg == WM_NCDESTROY) RemoveWindowSubclass(hwnd, tipToolProc, id);
        return DefSubclassProc(hwnd, msg, wp, lp);
    }
    TipState& t = it->second;
    switch (msg) {
    case WM_MOUSEMOVE: {
        const POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
        const int k = tipToolAt(t, hwnd, pt);
        if (k != t.pending && k != t.shown) {
            tipHide(tip);
            t.pending = k;
            if (k >= 0) SetTimer(tip, kTipShow, 500, nullptr);
        } else if (k < 0) {
            tipHide(tip);
            t.pending = -1;
        }
        TRACKMOUSEEVENT tme = {sizeof(tme), TME_LEAVE, hwnd, 0};
        TrackMouseEvent(&tme);
        break;
    }
    case WM_MOUSELEAVE:
    case WM_LBUTTONDOWN:
    case WM_RBUTTONDOWN:
    case WM_MOUSEWHEEL:
    case WM_KEYDOWN:
        tipHide(tip);
        t.pending = -1;
        break;
    case WM_NCDESTROY: RemoveWindowSubclass(hwnd, tipToolProc, id); break;
    }
    return DefSubclassProc(hwnd, msg, wp, lp);
}

}  // namespace

void HoverTip::show(HWND owner, const std::wstring& s, POINT screen) {
    if (s.empty()) {
        hide();
        return;
    }
    if (!tip) {
        tip = CreateWindowExW(WS_EX_TOPMOST | WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE, UI_TIP, L"", WS_POPUP, 0, 0, 0, 0,
                              GetAncestor(owner, GA_ROOT), nullptr, inst, nullptr);
        if (!tip) return;
    }
    TipState& t = g_tips[tip];
    t.text = s;
    t.shown = 0;
    tipPlace(tip, s, screen);
    SetTimer(tip, kTipHide, 8000, nullptr);
}

void HoverTip::hide() {
    if (tip) tipHide(tip);
}

LRESULT CALLBACK tipProc(HWND h, UINT msg, WPARAM wp, LPARAM lp) {
    switch (msg) {
    case WM_CREATE: g_tips[h] = TipState(); return 0;
    case WM_NCDESTROY: {
        auto it = g_tips.find(h);
        if (it != g_tips.end()) {
            for (const TipTool& k : it->second.tools)
                if ((k.flags & TTF_SUBCLASS) && IsWindow(k.hwnd)) RemoveWindowSubclass(k.hwnd, tipToolProc, (UINT_PTR)h);
            g_tips.erase(it);
        }
        break;
    }
    case WM_NCHITTEST: return HTTRANSPARENT;
    case WM_MOUSEACTIVATE: return MA_NOACTIVATE;
    case WM_ERASEBKGND: return 1;
    case WM_PAINT: {
        TipState& t = g_tips[h];
        paint(h, [&](HDC dc, const RECT& rc) {
            fill(dc, rc.left, rc.top, rc.right, rc.bottom, P.bg);
            frame(dc, rc, P.dark ? RGB(0x45, 0x45, 0x45) : P.ctlBorder);
            RECT r = {rc.left + px(8), rc.top, rc.right - px(8), rc.bottom};
            text(dc, r, t.text, P.fg);
        });
        return 0;
    }
    case WM_TIMER: {
        TipState& t = g_tips[h];
        if (wp == kTipShow) {
            KillTimer(h, kTipShow);
            if (t.pending < 0 || t.pending >= (int)t.tools.size()) return 0;
            const TipTool& k = t.tools[(size_t)t.pending];
            std::wstring s = k.text;
            if (k.callback) {
                NMTTDISPINFOW di = {};
                di.hdr.hwndFrom = h;
                di.hdr.idFrom = k.id;
                di.hdr.code = TTN_GETDISPINFOW;
                di.lpszText = di.szText;
                SendMessageW(k.hwnd, WM_NOTIFY, k.id, (LPARAM)&di);
                if (di.hinst && IS_INTRESOURCE(di.lpszText)) {
                    wchar_t b[512] = {};
                    LoadStringW(di.hinst, (UINT)(UINT_PTR)di.lpszText, b, 512);
                    s = b;
                } else if (di.lpszText) {
                    s = di.lpszText;
                }
            }
            if (s.empty()) return 0;
            t.text = s;
            t.shown = t.pending;
            POINT pt;
            GetCursorPos(&pt);
            tipPlace(h, s, pt);
            SetTimer(h, kTipHide, 8000, nullptr);
        } else if (wp == kTipHide) {
            tipHide(h);
        }
        return 0;
    }
    case TTM_ADDTOOLW: {
        const TTTOOLINFOW* ti = (const TTTOOLINFOW*)lp;
        if (!ti) return FALSE;
        TipTool k;
        k.flags = ti->uFlags;
        k.hwnd = ti->hwnd;
        k.id = ti->uId;
        k.rect = ti->rect;
        k.callback = ti->lpszText == LPSTR_TEXTCALLBACKW;
        if (!k.callback && ti->lpszText && !IS_INTRESOURCE(ti->lpszText)) k.text = ti->lpszText;
        TipState& t = g_tips[h];
        t.tools.push_back(k);
        HWND sub = (k.flags & TTF_IDISHWND) ? (HWND)k.id : k.hwnd;
        if ((k.flags & TTF_SUBCLASS) && sub) SetWindowSubclass(sub, tipToolProc, (UINT_PTR)h, 0);
        return TRUE;
    }
    case TTM_DELTOOLW: {
        const TTTOOLINFOW* ti = (const TTTOOLINFOW*)lp;
        TipState& t = g_tips[h];
        if (!ti) return 0;
        t.tools.erase(std::remove_if(t.tools.begin(), t.tools.end(), [&](const TipTool& k) { return k.hwnd == ti->hwnd && k.id == ti->uId; }),
                      t.tools.end());
        tipHide(h);
        t.pending = -1;
        return 0;
    }
    case TTM_NEWTOOLRECTW: {
        const TTTOOLINFOW* ti = (const TTTOOLINFOW*)lp;
        if (!ti) return 0;
        for (TipTool& k : g_tips[h].tools)
            if (k.hwnd == ti->hwnd && k.id == ti->uId) k.rect = ti->rect;
        return 0;
    }
    case TTM_GETTOOLCOUNT: return (LRESULT)g_tips[h].tools.size();
    case TTM_ENUMTOOLSW: {
        TipState& t = g_tips[h];
        TTTOOLINFOW* ti = (TTTOOLINFOW*)lp;
        if (!ti || wp >= t.tools.size()) return FALSE;
        const TipTool& k = t.tools[wp];
        ti->uFlags = k.flags;
        ti->hwnd = k.hwnd;
        ti->uId = k.id;
        ti->rect = k.rect;
        ti->lpszText = k.callback ? LPSTR_TEXTCALLBACKW : nullptr;
        return TRUE;
    }
    }
    return DefWindowProcW(h, msg, wp, lp);
}

// ---------------------------------------------------------------- buttons: push, check, option, group

namespace {

struct BtnState {
    bool hot = false, pressed = false, captured = false;
    LRESULT check = BST_UNCHECKED;
};
std::unordered_map<HWND, BtnState> g_btns;

LONG btnKind(HWND h) { return GetWindowLongW(h, GWL_STYLE) & BS_TYPEMASK; }
bool isPush(LONG k) { return k == BS_PUSHBUTTON || k == BS_DEFPUSHBUTTON || k == BS_OWNERDRAW; }
bool isRadio(LONG k) { return k == BS_RADIOBUTTON || k == BS_AUTORADIOBUTTON; }
bool cuesHidden(HWND h, WPARAM which) { return (SendMessageW(h, WM_QUERYUISTATE, 0, 0) & which) != 0; }

void btnClick(HWND h) {
    BtnState& b = g_btns[h];
    const LONG k = btnKind(h);
    if (k == BS_AUTOCHECKBOX) b.check = b.check == BST_CHECKED ? BST_UNCHECKED : BST_CHECKED;
    else if (k == BS_AUTO3STATE) b.check = (b.check + 1) % 3;
    else if (k == BS_AUTORADIOBUTTON) {
        for (HWND s = GetWindow(GetParent(h), GW_CHILD); s; s = GetWindow(s, GW_HWNDNEXT)) {
            wchar_t cls[32] = {};
            GetClassNameW(s, cls, 32);
            if (s != h && lstrcmpiW(cls, UI_BUTTON) == 0 && btnKind(s) == BS_AUTORADIOBUTTON) {
                g_btns[s].check = BST_UNCHECKED;
                redraw(s);
            }
        }
        b.check = BST_CHECKED;
    }
    redraw(h);
    command(h, BN_CLICKED);
}

void btnPaint(HWND h, HDC dc, const RECT& rc) {
    BtnState& b = g_btns[h];
    const LONG k = btnKind(h);
    const bool enabled = IsWindowEnabled(h) != 0, focus = GetFocus() == h && !cuesHidden(h, UISF_HIDEFOCUS);
    const std::wstring label = windowText(h);
    const UINT pre = cuesHidden(h, UISF_HIDEACCEL) ? DT_HIDEPREFIX : 0;
    HFONT f = fontOf(h);
    SetBkMode(dc, TRANSPARENT);
    if (k == BS_GROUPBOX) {  // a heading with a line after it (nothing under it: it lies over the controls it groups)
        HGDIOBJ of = SelectObject(dc, bold);
        SetTextColor(dc, P.faceText);
        RECT t = {rc.left, rc.top, rc.right, rc.top + textH()};
        DrawTextW(dc, label.c_str(), -1, &t, DT_LEFT | DT_SINGLELINE | DT_VCENTER | DT_HIDEPREFIX);
        const int tw = textWidth(label, bold) + (label.empty() ? 0 : px(8));
        fill(dc, rc.left + tw, rc.top + textH() / 2, rc.right, rc.top + textH() / 2 + edge(), P.border);
        SelectObject(dc, of);
        return;
    }
    fill(dc, rc.left, rc.top, rc.right, rc.bottom, P.face);
    if (isPush(k)) {
        const bool def = k == BS_DEFPUSHBUTTON;
        COLORREF face = def ? P.accent : P.ctl, edgeC = def ? P.accent : P.ctlBorder, ink = def ? P.accentText : P.faceText;
        if (!enabled) {
            face = P.face;
            edgeC = P.border;
            ink = P.faceFaint;
        } else if (b.pressed) {
            face = def ? blendc(P.accent, RGB(0, 0, 0), 0.8f) : P.pressed;
        } else if (b.hot) {
            face = def ? blendc(P.accent, RGB(255, 255, 255), 0.88f) : P.hot;
        }
        fill(dc, rc.left, rc.top, rc.right, rc.bottom, edgeC);
        fill(dc, rc.left + edge(), rc.top + edge(), rc.right - edge(), rc.bottom - edge(), face);
        if (focus && enabled) {
            RECT fr = rc;
            InflateRect(&fr, -2 * edge(), -2 * edge());
            frame(dc, fr, def ? P.accentText : P.accent);
        }
        HGDIOBJ of = SelectObject(dc, f);
        SetTextColor(dc, ink);
        RECT t = rc;
        DrawTextW(dc, label.c_str(), -1, &t, DT_CENTER | DT_VCENTER | DT_SINGLELINE | pre);
        SelectObject(dc, of);
        return;
    }
    // A check box or an option button: the box, then the text.
    const bool radio = isRadio(k), on = b.check == BST_CHECKED, mixed = b.check == BST_INDETERMINATE;
    const int box = px(16), y = (rc.bottom - box) / 2;
    COLORREF fillC = on || mixed ? P.accent : b.pressed ? P.pressed : b.hot ? P.hot : P.ctl;
    COLORREF edgeC = on || mixed || b.hot || focus ? P.accent : P.ctlBorder;
    if (!enabled) {
        fillC = on || mixed ? P.faceFaint : P.face;
        edgeC = P.border;
    }
    int ox = 0, oy = 0;
    gfx::DrawList* L = vg::target(dc, &ox, &oy);
    if (radio && L) {
        const float cx = (float)(ox + box / 2), cy = (float)(oy + y + box / 2);
        L->disc(cx, cy, box / 2.0f, edgeC);
        L->disc(cx, cy, box / 2.0f - (float)edge(), on ? P.accent : fillC);
        if (on) L->disc(cx, cy, box * 0.22f, enabled ? P.accentText : P.face);
    } else {
        fill(dc, 0, y, box, y + box, edgeC);
        if (!on && !mixed) fill(dc, edge(), y + edge(), box - edge(), y + box - edge(), fillC);
        if (on) tick(dc, RECT{0, y, box, y + box}, enabled ? P.accentText : P.face);
        if (mixed) fill(dc, box / 4, y + box / 2 - edge(), box - box / 4, y + box / 2 + edge(), enabled ? P.accentText : P.face);
    }
    if (focus) frame(dc, RECT{0, y - 2 * edge(), box + 2 * edge(), y + box + 2 * edge()}, P.accent);
    HGDIOBJ of = SelectObject(dc, f);
    SetTextColor(dc, enabled ? P.faceText : P.faceFaint);
    RECT t = {box + px(8), rc.top, rc.right, rc.bottom};
    DrawTextW(dc, label.c_str(), -1, &t, DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_END_ELLIPSIS | pre);
    SelectObject(dc, of);
}

}  // namespace

COLORREF blendc(COLORREF a, COLORREF b, float t) {
    return RGB((int)(GetRValue(a) * t + GetRValue(b) * (1 - t)), (int)(GetGValue(a) * t + GetGValue(b) * (1 - t)),
               (int)(GetBValue(a) * t + GetBValue(b) * (1 - t)));
}

LRESULT CALLBACK buttonProc(HWND h, UINT msg, WPARAM wp, LPARAM lp) {
    switch (msg) {
    case WM_CREATE: g_btns[h] = BtnState(); return 0;
    case WM_NCDESTROY: g_btns.erase(h); break;
    case WM_ERASEBKGND: return 1;
    case WM_PAINT: paint(h, [&](HDC dc, const RECT& rc) { btnPaint(h, dc, rc); }); return 0;
    case WM_SETFONT:
        SetPropW(h, L"JNFont", (HANDLE)wp);
        if (lp) redraw(h);
        return 0;
    case WM_GETFONT: return (LRESULT)fontOf(h);
    case WM_GETDLGCODE: {
        const LONG k = btnKind(h);
        if (k == BS_GROUPBOX) return DLGC_STATIC;
        if (isPush(k)) return DLGC_BUTTON | (k == BS_DEFPUSHBUTTON ? DLGC_DEFPUSHBUTTON : DLGC_UNDEFPUSHBUTTON);
        return DLGC_BUTTON | (isRadio(k) ? DLGC_RADIOBUTTON : 0);
    }
    case WM_NCHITTEST:
        if (btnKind(h) == BS_GROUPBOX) return HTTRANSPARENT;
        break;
    case WM_SETTEXT:
    case WM_ENABLE:
    case WM_UPDATEUISTATE:
    case WM_SETFOCUS:
    case WM_KILLFOCUS: {
        const LRESULT r = DefWindowProcW(h, msg, wp, lp);
        if (msg == WM_KILLFOCUS) g_btns[h].pressed = false;
        redraw(h);
        return r;
    }
    case WM_MOUSEMOVE: {
        BtnState& b = g_btns[h];
        if (!b.hot) {
            b.hot = true;
            TRACKMOUSEEVENT tme = {sizeof(tme), TME_LEAVE, h, 0};
            TrackMouseEvent(&tme);
            redraw(h);
        }
        if (b.captured) {
            RECT rc;
            GetClientRect(h, &rc);
            const POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
            const bool in = PtInRect(&rc, pt) != 0;
            if (in != b.pressed) {
                b.pressed = in;
                redraw(h);
            }
        }
        return 0;
    }
    case WM_MOUSELEAVE:
        g_btns[h].hot = false;
        redraw(h);
        return 0;
    case WM_LBUTTONDOWN:
    case WM_LBUTTONDBLCLK: {
        BtnState& b = g_btns[h];
        if (btnKind(h) == BS_GROUPBOX) return 0;
        SetFocus(h);
        SetCapture(h);
        b.captured = b.pressed = true;
        redraw(h);
        return 0;
    }
    case WM_LBUTTONUP: {
        BtnState& b = g_btns[h];
        if (!b.captured) return 0;
        const bool click = b.pressed;
        b.captured = b.pressed = false;
        ReleaseCapture();
        redraw(h);
        if (click) btnClick(h);
        return 0;
    }
    case WM_CAPTURECHANGED: {
        BtnState& b = g_btns[h];
        b.captured = b.pressed = false;
        redraw(h);
        return 0;
    }
    case WM_KEYDOWN:
        if (wp == VK_SPACE) {
            g_btns[h].pressed = true;
            redraw(h);
            return 0;
        }
        break;
    case WM_KEYUP:
        if (wp == VK_SPACE && g_btns[h].pressed) {
            g_btns[h].pressed = false;
            btnClick(h);
            return 0;
        }
        break;
    case WM_CHAR:
        if (wp == L' ') return 0;
        break;
    case BM_GETCHECK: return g_btns[h].check;
    case BM_SETCHECK:
        g_btns[h].check = (LRESULT)wp;
        redraw(h);
        return 0;
    case BM_GETSTATE: {
        BtnState& b = g_btns[h];
        return b.check | (b.pressed ? BST_PUSHED : 0) | (GetFocus() == h ? BST_FOCUS : 0) | (b.hot ? BST_HOT : 0);
    }
    case BM_SETSTATE:
        g_btns[h].pressed = wp != 0;
        redraw(h);
        return 0;
    case BM_CLICK: btnClick(h); return 0;
    case BM_SETSTYLE: {
        const LONG st = GetWindowLongW(h, GWL_STYLE);
        SetWindowLongW(h, GWL_STYLE, (st & ~BS_TYPEMASK) | ((LONG)wp & BS_TYPEMASK));
        if (lp) redraw(h);
        return 0;
    }
    }
    return DefWindowProcW(h, msg, wp, lp);
}

// ---------------------------------------------------------------- static text and icons

LRESULT CALLBACK staticProc(HWND h, UINT msg, WPARAM wp, LPARAM lp) {
    switch (msg) {
    case WM_ERASEBKGND: return 1;
    case WM_NCHITTEST: return HTTRANSPARENT;
    case WM_GETDLGCODE: return DLGC_STATIC;
    case WM_SETFONT:
        SetPropW(h, L"JNFont", (HANDLE)wp);
        if (lp) redraw(h);
        return 0;
    case WM_GETFONT: return (LRESULT)fontOf(h);
    case STM_SETICON: {
        HANDLE old = GetPropW(h, L"JNIcon");
        SetPropW(h, L"JNIcon", (HANDLE)wp);
        redraw(h);
        return (LRESULT)old;
    }
    case WM_NCDESTROY:
        RemovePropW(h, L"JNIcon");
        RemovePropW(h, L"JNFont");
        RemovePropW(h, L"JNInk");
        break;
    case WM_SETTEXT:
    case WM_ENABLE:
    case WM_UPDATEUISTATE: {
        const LRESULT r = DefWindowProcW(h, msg, wp, lp);
        redraw(h);
        return r;
    }
    case WM_PAINT:
        paint(h, [&](HDC dc, const RECT& rc) {
            fill(dc, rc.left, rc.top, rc.right, rc.bottom, P.face);
            const LONG st = GetWindowLongW(h, GWL_STYLE);
            if ((st & SS_TYPEMASK) == SS_ICON) {
                if (HICON icon = (HICON)GetPropW(h, L"JNIcon")) {
                    const int s = std::min(rc.right - rc.left, rc.bottom - rc.top);
                    DrawIconEx(dc, 0, 0, icon, s, s, 0, nullptr, DI_NORMAL);
                }
                return;
            }
            const std::wstring s = windowText(h);
            HGDIOBJ of = SelectObject(dc, fontOf(h));
            SetBkMode(dc, TRANSPARENT);
            COLORREF ink = IsWindowEnabled(h) ? P.faceText : P.faceFaint;
            if (HANDLE c = GetPropW(h, L"JNInk")) ink = (COLORREF)((UINT_PTR)c - 1);  // (uiSetInk)
            SetTextColor(dc, ink);
            UINT f = DT_WORDBREAK | DT_EXPANDTABS;
            if ((st & SS_TYPEMASK) == SS_CENTER) f |= DT_CENTER;
            else if ((st & SS_TYPEMASK) == SS_RIGHT) f |= DT_RIGHT;
            if (st & SS_NOPREFIX) f |= DT_NOPREFIX;
            else if (cuesHidden(h, UISF_HIDEACCEL)) f |= DT_HIDEPREFIX;
            RECT t = rc;
            DrawTextW(dc, s.c_str(), (int)s.size(), &t, f);
            SelectObject(dc, of);
        });
        return 0;
    }
    return DefWindowProcW(h, msg, wp, lp);
}

// ---------------------------------------------------------------- links (SysLink)

namespace {
// "before <a href="url">label</a> after"
void linkParts(const std::wstring& s, std::wstring& before, std::wstring& label, std::wstring& after, std::wstring& url) {
    const size_t a = s.find(L"<a"), gt = a == std::wstring::npos ? a : s.find(L'>', a), end = gt == std::wstring::npos ? gt : s.find(L"</a>", gt);
    if (end == std::wstring::npos) {
        before = s;
        label.clear();
        after.clear();
        url.clear();
        return;
    }
    before = s.substr(0, a);
    label = s.substr(gt + 1, end - gt - 1);
    after = s.substr(end + 4);
    url.clear();
    const size_t h = s.find(L"href=", a);
    if (h != std::wstring::npos && h < gt) {
        size_t q = h + 5;
        const wchar_t quote = q < s.size() && (s[q] == L'"' || s[q] == L'\'') ? s[q++] : 0;
        const size_t e = quote ? s.find(quote, q) : s.find_first_of(L" >", q);
        url = s.substr(q, e == std::wstring::npos ? std::wstring::npos : e - q);
    }
}

RECT linkRect(HWND h) {
    std::wstring before, label, after, url;
    linkParts(windowText(h), before, label, after, url);
    const int x = textWidth(before, fontOf(h));
    RECT rc;
    GetClientRect(h, &rc);
    return {x, rc.top, x + textWidth(label, fontOf(h)), rc.bottom};
}

void linkFollow(HWND h, UINT code) {
    std::wstring before, label, after, url;
    linkParts(windowText(h), before, label, after, url);
    NMLINK nl = {};
    nl.item.mask = LIF_ITEMINDEX | LIF_URL;
    lstrcpynW(nl.item.szUrl, url.c_str(), L_MAX_URL_LENGTH);
    notify(h, code, &nl.hdr);
}
}  // namespace

LRESULT CALLBACK linkProc(HWND h, UINT msg, WPARAM wp, LPARAM lp) {
    switch (msg) {
    case WM_ERASEBKGND: return 1;
    case WM_GETDLGCODE: return DLGC_WANTCHARS | (lp && ((MSG*)lp)->message == WM_KEYDOWN && ((MSG*)lp)->wParam == VK_RETURN ? DLGC_WANTMESSAGE : 0);
    case WM_SETFONT:
        SetPropW(h, L"JNFont", (HANDLE)wp);
        return 0;
    case WM_NCDESTROY: RemovePropW(h, L"JNFont"); break;
    case WM_SETCURSOR: {
        POINT pt;
        GetCursorPos(&pt);
        ScreenToClient(h, &pt);
        const RECT lr = linkRect(h);
        SetCursor(LoadCursorW(nullptr, PtInRect(&lr, pt) ? IDC_HAND : IDC_ARROW));
        return TRUE;
    }
    case WM_LBUTTONUP: {
        const POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
        const RECT lr = linkRect(h);
        if (PtInRect(&lr, pt)) linkFollow(h, NM_CLICK);
        return 0;
    }
    case WM_KEYDOWN:
        if (wp == VK_RETURN || wp == VK_SPACE) {
            linkFollow(h, NM_RETURN);
            return 0;
        }
        break;
    case WM_SETFOCUS:
    case WM_KILLFOCUS: redraw(h); break;
    case WM_PAINT:
        paint(h, [&](HDC dc, const RECT& rc) {
            fill(dc, rc.left, rc.top, rc.right, rc.bottom, P.face);
            std::wstring before, label, after, url;
            linkParts(windowText(h), before, label, after, url);
            HFONT f = fontOf(h);
            RECT r = rc;
            r.left += text(dc, r, before, P.faceText, DT_LEFT, f);
            const int lw = text(dc, r, label, P.accent, DT_LEFT, f);
            const int base = (rc.top + rc.bottom + textH()) / 2 - edge();
            fill(dc, r.left, base, r.left + lw, base + edge(), P.accent);
            if (GetFocus() == h) frame(dc, RECT{r.left - px(2), rc.top, r.left + lw + px(2), rc.bottom}, P.accent);
            r.left += lw;
            text(dc, r, after, P.faceText, DT_LEFT, f);
        });
        return 0;
    }
    return DefWindowProcW(h, msg, wp, lp);
}

// ---------------------------------------------------------------- drop-down lists

namespace {
struct ComboState {
    std::vector<std::wstring> items;
    int sel = -1;
    bool hot = false, open = false;
};
std::unordered_map<HWND, ComboState> g_combos;

void comboSelect(HWND h, int i, bool tell) {
    ComboState& c = g_combos[h];
    if (i < -1 || i >= (int)c.items.size() || i == c.sel) return;
    c.sel = i;
    redraw(h);
    if (tell) command(h, CBN_SELCHANGE);
}

void comboOpen(HWND h) {
    ComboState& c = g_combos[h];
    if (c.items.empty() || !menuShower) return;
    HMENU m = CreatePopupMenu();
    for (size_t i = 0; i < c.items.size(); i++) {
        std::wstring s;
        for (wchar_t ch : c.items[i]) {
            if (ch == L'&') s += L'&';
            s += ch;
        }
        AppendMenuW(m, MF_STRING | ((int)i == c.sel ? MF_CHECKED : 0), (UINT)(i + 1), s.c_str());
    }
    RECT r;
    GetWindowRect(h, &r);
    c.open = true;
    redraw(h);
    command(h, CBN_DROPDOWN);
    const UINT got = menuShower(m, h, r);
    DestroyMenu(m);
    auto it = g_combos.find(h);
    if (it == g_combos.end()) return;
    it->second.open = false;
    redraw(h);
    command(h, CBN_CLOSEUP);
    if (got) comboSelect(h, (int)got - 1, true);
}
}  // namespace

LRESULT CALLBACK comboProc(HWND h, UINT msg, WPARAM wp, LPARAM lp) {
    switch (msg) {
    case WM_CREATE: g_combos[h] = ComboState(); return 0;
    case WM_NCDESTROY:
        g_combos.erase(h);
        RemovePropW(h, L"JNFont");
        break;
    case WM_ERASEBKGND: return 1;
    case WM_SETFONT: SetPropW(h, L"JNFont", (HANDLE)wp); return 0;
    case WM_GETFONT: return (LRESULT)fontOf(h);
    case WM_GETDLGCODE: return DLGC_WANTARROWS | DLGC_WANTCHARS;
    case WM_SETFOCUS:
    case WM_KILLFOCUS: redraw(h); return 0;
    case WM_ENABLE: redraw(h); return 0;
    case WM_MOUSEMOVE:
        if (!g_combos[h].hot) {
            g_combos[h].hot = true;
            TRACKMOUSEEVENT tme = {sizeof(tme), TME_LEAVE, h, 0};
            TrackMouseEvent(&tme);
            redraw(h);
        }
        return 0;
    case WM_MOUSELEAVE:
        g_combos[h].hot = false;
        redraw(h);
        return 0;
    case WM_LBUTTONDOWN:
        SetFocus(h);
        comboOpen(h);
        return 0;
    case WM_KEYDOWN:
    case WM_SYSKEYDOWN: {
        ComboState& c = g_combos[h];
        if (wp == VK_F4 || (msg == WM_SYSKEYDOWN && (wp == VK_DOWN || wp == VK_UP))) {
            comboOpen(h);
            return 0;
        }
        if (msg == WM_KEYDOWN) {
            if (wp == VK_DOWN || wp == VK_RIGHT) comboSelect(h, std::min((int)c.items.size() - 1, c.sel + 1), true);
            else if (wp == VK_UP || wp == VK_LEFT) comboSelect(h, std::max(0, c.sel - 1), true);
            else if (wp == VK_HOME) comboSelect(h, 0, true);
            else if (wp == VK_END) comboSelect(h, (int)c.items.size() - 1, true);
            return 0;
        }
        break;
    }
    case CB_ADDSTRING: {
        ComboState& c = g_combos[h];
        c.items.push_back(lp ? (const wchar_t*)lp : L"");
        return (LRESULT)c.items.size() - 1;
    }
    case CB_GETCURSEL: return g_combos[h].sel;
    case CB_SETCURSEL: {
        ComboState& c = g_combos[h];
        const int i = (int)wp < (int)c.items.size() ? (int)wp : -1;
        c.sel = i;
        redraw(h);
        return i < 0 ? CB_ERR : i;
    }
    case WM_PAINT:
        paint(h, [&](HDC dc, const RECT& rc) {
            ComboState& c = g_combos[h];
            const bool enabled = IsWindowEnabled(h) != 0, focus = GetFocus() == h || c.open;
            fill(dc, rc.left, rc.top, rc.right, rc.bottom, !enabled ? P.face : focus ? P.bg : c.hot ? P.hot : P.ctl);
            frame(dc, rc, !enabled ? P.border : focus ? P.accent : P.ctlBorder);
            const int arrow = px(24);
            RECT t = {rc.left + px(8), rc.top, rc.right - arrow, rc.bottom};
            if (c.sel >= 0 && c.sel < (int)c.items.size())
                text(dc, t, c.items[(size_t)c.sel], enabled ? (focus ? P.fg : P.faceText) : P.faceFaint, DT_LEFT, fontOf(h));
            chevron(dc, (float)rc.right - arrow / 2.0f, (rc.top + rc.bottom) / 2.0f, (float)px(8), 1, enabled ? P.faceDim : P.faceFaint);
        });
        return 0;
    }
    return DefWindowProcW(h, msg, wp, lp);
}

// ---------------------------------------------------------------- the dialog class

namespace {
struct DlgState {
    bool hotClose = false, pressClose = false;
    bool fitted = false;
};
std::unordered_map<HWND, DlgState> g_dlgs;

int capH() { return px(34); }

RECT closeRect(HWND h) {
    RECT rc;
    GetClientRect(h, &rc);
    return {rc.right - px(46), 0, rc.right, capH()};
}

// After the dialog is made: Windows sized it for its own frame and title bar,
// and put the controls at the top. The frame goes (WM_NCCALCSIZE), the
// window becomes exactly the template's size plus our title bar, the
// controls move down under it, and Windows' shadow stays (the frame is
// extended into the window by a pixel).
void fit(HWND h) {
    DlgState& d = g_dlgs[h];
    if (d.fitted) return;
    d.fitted = true;
    const DWORD style = (DWORD)GetWindowLongW(h, GWL_STYLE), ex = (DWORD)GetWindowLongW(h, GWL_EXSTYLE);
    RECT fr = {0, 0, 0, 0};
    AdjustWindowRectExForDpi(&fr, style, FALSE, ex, GetDpiForWindow(h));
    RECT wr;
    GetWindowRect(h, &wr);
    const int cw = (wr.right - wr.left) - (fr.right - fr.left), ch = (wr.bottom - wr.top) - (fr.bottom - fr.top);
    const int H = capH();
    for (HWND c = GetWindow(h, GW_CHILD); c; c = GetWindow(c, GW_HWNDNEXT)) {
        RECT r;
        GetWindowRect(c, &r);
        MapWindowPoints(nullptr, h, (POINT*)&r, 2);
        // (Measured in the old client area: Windows' frame is still there until the window is sized below.)
        SetWindowPos(c, nullptr, r.left, r.top + H, 0, 0, SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE);
    }
    const int W = cw, Hh = ch + H;
    const int x = wr.left + ((wr.right - wr.left) - W) / 2, y = wr.top + ((wr.bottom - wr.top) - Hh) / 2;
    SetWindowPos(h, nullptr, x, y, W, Hh, SWP_NOZORDER | SWP_NOACTIVATE | SWP_FRAMECHANGED);
    const MARGINS m = {0, 0, 0, 1};
    DwmExtendFrameIntoClientArea(h, &m);
    dxui::drawNow(h);  // (its first frame before Windows shows it)
}
}  // namespace

LRESULT CALLBACK dialogProc(HWND h, UINT msg, WPARAM wp, LPARAM lp) {
    switch (msg) {
    case WM_NCCREATE: g_dlgs[h] = DlgState(); break;
    case WM_NCDESTROY: g_dlgs.erase(h); break;
    case WM_NCCALCSIZE:
        if (wp && g_dlgs[h].fitted) return 0;  // no frame: the whole window is ours
        break;
    case WM_NCPAINT:
        if (g_dlgs[h].fitted) return 0;
        break;
    case WM_NCACTIVATE: {
        redraw(h);
        if (g_dlgs[h].fitted) return DefWindowProcW(h, msg, wp, -1);  // (-1: Windows draws no frame)
        break;
    }
    case WM_INITDIALOG: {
        const LRESULT r = DefDlgProcW(h, msg, wp, lp);
        fit(h);
        return r;
    }
    case WM_NCHITTEST: {
        if (!g_dlgs[h].fitted) break;
        POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
        ScreenToClient(h, &pt);
        const RECT cr = closeRect(h);
        if (pt.y >= 0 && pt.y < capH() && !PtInRect(&cr, pt)) return HTCAPTION;
        return HTCLIENT;
    }
    case WM_ERASEBKGND: return 1;
    case WM_SETTEXT: {
        const LRESULT r = DefDlgProcW(h, msg, wp, lp);
        redraw(h);
        return r;
    }
    case WM_MOUSEMOVE: {
        DlgState& d = g_dlgs[h];
        const POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
        const RECT cr = closeRect(h);
        const bool hot = PtInRect(&cr, pt) != 0;
        if (hot != d.hotClose) {
            d.hotClose = hot;
            TRACKMOUSEEVENT tme = {sizeof(tme), TME_LEAVE, h, 0};
            TrackMouseEvent(&tme);
            redraw(h);
        }
        break;
    }
    case WM_MOUSELEAVE:
        g_dlgs[h].hotClose = false;
        redraw(h);
        break;
    case WM_LBUTTONDOWN: {
        const POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
        const RECT cr = closeRect(h);
        if (PtInRect(&cr, pt)) {
            g_dlgs[h].pressClose = true;
            SetCapture(h);
            redraw(h);
            return 0;
        }
        break;
    }
    case WM_LBUTTONUP: {
        DlgState& d = g_dlgs[h];
        if (d.pressClose) {
            d.pressClose = false;
            ReleaseCapture();
            const POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
            const RECT cr = closeRect(h);
            redraw(h);
            if (PtInRect(&cr, pt)) PostMessageW(h, WM_SYSCOMMAND, SC_CLOSE, 0);
            return 0;
        }
        break;
    }
    case WM_PAINT:
        paint(h, [&](HDC dc, const RECT& rc) {
            DlgState& d = g_dlgs[h];
            fill(dc, rc.left, rc.top, rc.right, rc.bottom, P.face);
            if (!d.fitted) return;
            // The title bar: the dialog's name, and a close button.
            const bool active = GetActiveWindow() == h;
            const RECT cr = closeRect(h);
            if (d.hotClose) fill(dc, cr.left, cr.top, cr.right, cr.bottom, d.pressClose ? RGB(241, 112, 122) : RGB(232, 17, 35));
            drawGlyph(dc, RECT{(cr.left + cr.right) / 2 - px(8), (cr.top + cr.bottom) / 2 - px(8), (cr.left + cr.right) / 2 + px(8),
                               (cr.top + cr.bottom) / 2 + px(8)},
                      GLYPH_CLOSE, d.hotClose ? RGB(255, 255, 255) : (active ? P.faceText : P.faceDim), 0, false);
            RECT t = {px(14), 0, cr.left - px(8), capH()};
            text(dc, t, windowText(h), active ? P.faceText : P.faceDim, DT_LEFT, font);
            fill(dc, rc.left, capH() - edge(), rc.right, capH(), P.border);
        });
        return 0;
    case WM_CTLCOLORDLG: return (LRESULT)GetStockObject(NULL_BRUSH);
    }
    return DefDlgProcW(h, msg, wp, lp);
}

}  // namespace ui

// ---------------------------------------------------------------- the API

void uiRegister(HINSTANCE inst) {
    ui::inst = inst;
    struct C {
        const wchar_t* name;
        WNDPROC proc;
        LPCWSTR cursor;
        int extra;
        UINT style;
    };
    const C classes[] = {
        {UI_EDIT, ui::editProc, IDC_IBEAM, 0, CS_DBLCLKS},        {UI_LIST, ui::listProc, IDC_ARROW, 0, CS_DBLCLKS},
        {UI_TREE, ui::treeProc, IDC_ARROW, 0, CS_DBLCLKS},        {UI_LISTBOX, ui::listBoxProc, IDC_ARROW, 0, CS_DBLCLKS},
        {UI_BUTTON, ui::buttonProc, IDC_ARROW, 0, CS_DBLCLKS},    {UI_STATIC, ui::staticProc, IDC_ARROW, 0, 0},
        {UI_COMBO, ui::comboProc, IDC_ARROW, 0, 0},               {UI_LINK, ui::linkProc, IDC_ARROW, 0, 0},
        {UI_TIP, ui::tipProc, IDC_ARROW, 0, 0},                   {UI_DIALOG, ui::dialogProc, IDC_ARROW, DLGWINDOWEXTRA, CS_DBLCLKS},
    };
    for (const C& c : classes) {
        WNDCLASSEXW wc = {sizeof(wc)};
        wc.style = c.style;
        wc.lpfnWndProc = c.proc;
        wc.cbWndExtra = c.extra;
        wc.hInstance = inst;
        wc.hCursor = LoadCursorW(nullptr, c.cursor);
        wc.lpszClassName = c.name;
        RegisterClassExW(&wc);
    }
}

void uiTheme(const Palette& p, HFONT font, int dpi) {
    ui::P = p;
    ui::font = font;
    ui::dpi = dpi > 0 ? dpi : 96;
    if (ui::bold) DeleteObject(ui::bold);
    LOGFONTW lf = {};
    GetObjectW(font, sizeof(lf), &lf);
    lf.lfWeight = FW_SEMIBOLD;
    ui::bold = CreateFontIndirectW(&lf);
    HDC m = vg::measuring();
    HGDIOBJ of = SelectObject(m, font);
    TEXTMETRICW tm = {};
    GetTextMetricsW(m, &tm);
    SelectObject(m, of);
    ui::g_textH = std::max<int>(1, tm.tmHeight);
}

void uiIconPainter(void (*paint)(HDC, const RECT&, int)) { ui::iconPainter = paint; }
void uiFileIcons(void (*paint)(HDC, const RECT&, const std::wstring&, bool)) { ui::fileIcons = paint; }
void uiSetInk(HWND h, COLORREF c) {
    if (c == CLR_INVALID) RemovePropW(h, L"JNInk");
    else SetPropW(h, L"JNInk", (HANDLE)(UINT_PTR)(c + 1));
    InvalidateRect(h, nullptr, FALSE);
}
void uiMenuShower(UINT (*show)(HMENU, HWND, const RECT&)) { ui::menuShower = show; }
