// The app's lists: a list-view (report, one column; drawn by its parent row
// by row, or as text with check boxes) and a list box, in place of Windows'.
#ifndef UNICODE
#define UNICODE
#endif
#define WIN32_LEAN_AND_MEAN
#ifndef NOMINMAX
#define NOMINMAX
#endif
#include <windows.h>

#include <climits>
#include <unordered_map>

#include "ui_internal.h"

namespace ui {

namespace {

// ---------------------------------------------------------------- list-view

struct LvItem {
    std::wstring text;
    LPARAM param = 0;
    UINT state = 0;  // LVIS_SELECTED, LVIS_FOCUSED, the check (state image)
};

struct Lv {
    std::vector<LvItem> items;  // (owner data: only the states are kept, in `items`)
    int top = 0;
    int anchor = -1;
    int rowH = 0;
    DWORD ex = 0;
    COLORREF bk = CLR_INVALID, fg = CLR_INVALID;
    // The mouse: a press that may become a drag, or a click on a selected row that selects only it when let go.
    bool down = false, dragged = false, deferSelect = false;
    bool bordered = false;
    POINT downPt = {};
    int downItem = -1;
    // A box being drawn (box selection): its corners in content coordinates
    // (y from the top of the first row), the rows it covered last, and what
    // was selected before (Ctrl: the box adds to it).
    bool boxing = false, boxMoved = false, boxAdd = false;
    POINT boxFrom = {}, boxTo = {}, boxLast = {};  // boxLast: the mouse, in the window
    int boxA = -1, boxB = -2;
    std::vector<bool> boxBase;
};
std::unordered_map<HWND, Lv> g_lvs;
const UINT_PTR kBoxTimer = 0x4A42;  // the box scrolls the list while the mouse is past its top or bottom

LONG lvStyle(HWND h) { return GetWindowLongW(h, GWL_STYLE); }
bool ownerData(HWND h) { return (lvStyle(h) & LVS_OWNERDATA) != 0; }
bool ownerDraw(HWND h) { return (lvStyle(h) & LVS_OWNERDRAWFIXED) != 0; }
bool single(HWND h) { return (lvStyle(h) & LVS_SINGLESEL) != 0; }
int count(Lv& l) { return (int)l.items.size(); }

int lvRowH(HWND h, Lv& l) {
    if (l.rowH > 0) return l.rowH;
    l.rowH = rowH();
    if (ownerDraw(h)) {  // the parent says how high (WM_MEASUREITEM), as for Windows' owner-drawn list
        MEASUREITEMSTRUCT mi = {};
        mi.CtlType = ODT_LISTVIEW;
        mi.CtlID = (UINT)GetDlgCtrlID(h);
        mi.itemHeight = (UINT)l.rowH;
        SendMessageW(GetParent(h), WM_MEASUREITEM, mi.CtlID, (LPARAM)&mi);
        if (mi.itemHeight > 0) l.rowH = (int)mi.itemHeight;
    }
    return l.rowH;
}

int perPage(HWND h, Lv& l) {
    RECT rc;
    GetClientRect(h, &rc);
    return std::max(1, (int)rc.bottom / lvRowH(h, l));
}

void lvScrollbar(HWND h, Lv& l) {
    const int page = perPage(h, l);
    l.top = std::clamp(l.top, 0, std::max(0, count(l) - page));
    setVScroll(h, count(l), page, l.top);
}

void lvNotifyChange(HWND h, int i, UINT oldState, UINT newState) {
    NMLISTVIEW nm = {};
    nm.iItem = i;
    nm.uChanged = LVIF_STATE;
    nm.uOldState = oldState;
    nm.uNewState = newState;
    notify(h, LVN_ITEMCHANGED, &nm.hdr);
}

// Sets the state bits in `mask` of item i (-1: all) to `state`; tells the parent what changed.
void lvSetState(HWND h, Lv& l, int i, UINT state, UINT mask) {
    if (i < 0) {
        bool any = false;
        for (LvItem& it : l.items) {
            const UINT ns = (it.state & ~mask) | (state & mask);
            if (ns != it.state) {
                it.state = ns;
                any = true;
            }
        }
        if (any) lvNotifyChange(h, -1, 0, state & mask);
        redraw(h);
        return;
    }
    if (i >= count(l)) return;
    LvItem& it = l.items[(size_t)i];
    if ((mask & LVIS_FOCUSED) && (state & LVIS_FOCUSED))  // only one row has the focus
        for (int k = 0; k < count(l); k++)
            if (k != i && (l.items[(size_t)k].state & LVIS_FOCUSED)) {
                const UINT old = l.items[(size_t)k].state;
                l.items[(size_t)k].state &= ~LVIS_FOCUSED;
                lvNotifyChange(h, k, old, l.items[(size_t)k].state);
            }
    if ((mask & LVIS_SELECTED) && (state & LVIS_SELECTED) && single(h))
        for (int k = 0; k < count(l); k++)
            if (k != i && (l.items[(size_t)k].state & LVIS_SELECTED)) {
                const UINT old = l.items[(size_t)k].state;
                l.items[(size_t)k].state &= ~LVIS_SELECTED;
                lvNotifyChange(h, k, old, l.items[(size_t)k].state);
            }
    const UINT old = it.state, ns = (old & ~mask) | (state & mask);
    if (ns == old) return;
    it.state = ns;
    redraw(h);
    lvNotifyChange(h, i, old, ns);
}

int lvFocus(Lv& l) {
    for (int i = 0; i < count(l); i++)
        if (l.items[(size_t)i].state & LVIS_FOCUSED) return i;
    return -1;
}

void lvEnsure(HWND h, Lv& l, int i) {
    if (i < 0 || i >= count(l)) return;
    const int page = perPage(h, l);
    if (i < l.top) l.top = i;
    else if (i >= l.top + page) l.top = i - page + 1;
    lvScrollbar(h, l);
    redraw(h);
}

// Selects only i (with the focus), or from the anchor to i.
void lvPick(HWND h, Lv& l, int i, bool range, bool toggle) {
    if (i < 0 || i >= count(l)) return;
    if (toggle && !single(h)) {
        lvSetState(h, l, i, (l.items[(size_t)i].state & LVIS_SELECTED) ? 0 : LVIS_SELECTED, LVIS_SELECTED);
        lvSetState(h, l, i, LVIS_FOCUSED, LVIS_FOCUSED);
        l.anchor = i;
    } else if (range && !single(h) && l.anchor >= 0) {
        const int a = std::min(l.anchor, i), b = std::max(l.anchor, i);
        for (int k = 0; k < count(l); k++) {
            const bool want = k >= a && k <= b;
            if (((l.items[(size_t)k].state & LVIS_SELECTED) != 0) != want) lvSetState(h, l, k, want ? LVIS_SELECTED : 0, LVIS_SELECTED);
        }
        lvSetState(h, l, i, LVIS_FOCUSED, LVIS_FOCUSED);
    } else {
        for (int k = 0; k < count(l); k++)
            if (k != i && (l.items[(size_t)k].state & LVIS_SELECTED)) lvSetState(h, l, k, 0, LVIS_SELECTED);
        lvSetState(h, l, i, LVIS_SELECTED | LVIS_FOCUSED, LVIS_SELECTED | LVIS_FOCUSED);
        l.anchor = i;
    }
    lvEnsure(h, l, i);
}

// The rows the box covers, selected (on top of what was, with Ctrl); those it left, as they were.
void lvBoxApply(HWND h, Lv& l) {
    const int rh = lvRowH(h, l), n = count(l);
    const int y0 = std::min(l.boxFrom.y, l.boxTo.y), y1 = std::max(l.boxFrom.y, l.boxTo.y);
    int a = std::max(0, y0 / rh), b = std::min(n - 1, y1 / rh);
    if (y1 < 0 || a > n - 1) {
        a = -1;
        b = -2;
    }
    const int lo = std::min(a >= 0 ? a : INT_MAX, l.boxA >= 0 ? l.boxA : INT_MAX);
    const int hi = std::max(b, l.boxB);
    for (int k = std::max(0, lo); k <= hi && k < n; k++) {
        const bool base = l.boxAdd && k < (int)l.boxBase.size() && l.boxBase[(size_t)k];
        const bool in = k >= a && k <= b;
        const bool want = in ? true : base;
        if (((l.items[(size_t)k].state & LVIS_SELECTED) != 0) != want) lvSetState(h, l, k, want ? LVIS_SELECTED : 0, LVIS_SELECTED);
    }
    l.boxA = a;
    l.boxB = b;
    redraw(h);
}

void lvBoxMove(HWND h, Lv& l, POINT pt) {
    l.boxLast = pt;
    const int rh = lvRowH(h, l);
    l.boxTo = {pt.x, pt.y + l.top * rh};
    if (!l.boxMoved && (abs(l.boxTo.x - l.boxFrom.x) > GetSystemMetrics(SM_CXDRAG) || abs(l.boxTo.y - l.boxFrom.y) > GetSystemMetrics(SM_CYDRAG)))
    {
        l.boxMoved = true;
        // A row was pressed and the box starts now: only what it covers (unless Ctrl or Shift add to it).
        if (!l.boxAdd && GetKeyState(VK_SHIFT) >= 0 && l.downItem >= 0) lvSetState(h, l, -1, 0, LVIS_SELECTED);
    }
    if (l.boxMoved) lvBoxApply(h, l);
}

int lvHit(HWND h, Lv& l, POINT pt);

void lvBoxEnd(HWND h, Lv& l, bool click, bool shift, bool ctrl) {
    if (!l.boxing) return;
    l.boxing = false;
    KillTimer(h, kBoxTimer);
    if (GetCapture() == h) ReleaseCapture();
    if (l.boxMoved) {
        if (l.boxA >= 0) {  // the keyboard goes on from the row the box ended on
            const int rh = lvRowH(h, l);
            const int to = std::clamp((int)(l.boxTo.y / rh), l.boxA, l.boxB), from = std::clamp((int)(l.boxFrom.y / rh), l.boxA, l.boxB);
            lvSetState(h, l, to, LVIS_FOCUSED, LVIS_FOCUSED);
            l.anchor = from;
        }
    } else if (click && l.downItem >= 0) {  // no box after all: a click on the row
        lvPick(h, l, l.downItem, shift, ctrl);
        NMITEMACTIVATE na = {};
        na.iItem = l.downItem;
        na.ptAction = l.downPt;
        notify(h, NM_CLICK, &na.hdr);
    }
    l.boxBase.clear();
    redraw(h);
}

int lvHit(HWND h, Lv& l, POINT pt) {
    RECT rc;
    GetClientRect(h, &rc);
    if (pt.x < 0 || pt.x >= rc.right || pt.y < 0) return -1;
    const int i = l.top + pt.y / lvRowH(h, l);
    return i < count(l) ? i : -1;
}

std::wstring lvText(HWND h, Lv& l, int i) {
    if (!ownerData(h)) return l.items[(size_t)i].text;
    NMLVDISPINFOW di = {};
    wchar_t buf[1024] = {};
    di.item.mask = LVIF_TEXT;
    di.item.iItem = i;
    di.item.pszText = buf;
    di.item.cchTextMax = 1024;
    notify(h, LVN_GETDISPINFOW, &di.hdr);
    return di.item.pszText ? di.item.pszText : L"";
}

bool checks(Lv& l) { return (l.ex & LVS_EX_CHECKBOXES) != 0; }
bool checked(const LvItem& it) { return ((it.state & LVIS_STATEIMAGEMASK) >> 12) == 2; }

void lvToggleCheck(HWND h, Lv& l, int i) {
    if (i < 0 || i >= count(l)) return;
    lvSetState(h, l, i, INDEXTOSTATEIMAGEMASK(checked(l.items[(size_t)i]) ? 1 : 2), LVIS_STATEIMAGEMASK);
}

void lvPaint(HWND h, Lv& l, HDC dc, const RECT& rc) {
    const COLORREF bk = l.bk != CLR_INVALID && l.bk != CLR_NONE ? l.bk : P.bg;
    fill(dc, rc.left, rc.top, rc.right, rc.bottom, bk);
    const int rh = lvRowH(h, l), page = perPage(h, l) + 1;
    const bool focus = GetFocus() == h;
    for (int i = l.top; i < count(l) && i < l.top + page; i++) {
        const LvItem& it = l.items[(size_t)i];
        const RECT r = {rc.left, (i - l.top) * rh, rc.right, (i - l.top + 1) * rh};
        if (ownerDraw(h)) {
            DRAWITEMSTRUCT di = {};
            di.CtlType = ODT_LISTVIEW;
            di.CtlID = (UINT)GetDlgCtrlID(h);
            di.itemID = (UINT)i;
            di.itemAction = ODA_DRAWENTIRE;
            di.itemState = ((it.state & LVIS_SELECTED) ? ODS_SELECTED : 0) | ((it.state & LVIS_FOCUSED) && focus ? ODS_FOCUS : 0);
            di.hwndItem = h;
            di.hDC = dc;
            di.rcItem = r;
            di.itemData = (ULONG_PTR)it.param;
            SendMessageW(GetParent(h), WM_DRAWITEM, di.CtlID, (LPARAM)&di);
            continue;
        }
        const bool sel = (it.state & LVIS_SELECTED) != 0;
        if (sel) fill(dc, r.left, r.top, r.right, r.bottom, focus ? P.selection : P.hot);
        int x = r.left + px(6);
        if (checks(l)) {  // the check box
            const int b = px(14), y = (r.top + r.bottom - b) / 2;
            const bool on = checked(it);
            fill(dc, x, y, x + b, y + b, on ? P.accent : P.ctlBorder);
            if (!on) fill(dc, x + edge(), y + edge(), x + b - edge(), y + b - edge(), P.ctl);
            else tick(dc, RECT{x, y, x + b, y + b}, P.accentText);
            x += b + px(8);
        }
        text(dc, RECT{x, r.top, r.right - px(6), r.bottom}, lvText(h, l, i), l.fg != CLR_INVALID ? l.fg : P.fg);
    }
    if (l.boxing && l.boxMoved) {  // the box: see-through, with an edge
        int ox = 0, oy = 0;
        if (gfx::DrawList* L = vg::target(dc, &ox, &oy)) {
            const float x0 = (float)std::min(l.boxFrom.x, l.boxTo.x), x1 = (float)std::max(l.boxFrom.x, l.boxTo.x);
            const float y0 = (float)(std::min(l.boxFrom.y, l.boxTo.y) - l.top * rh), y1 = (float)(std::max(l.boxFrom.y, l.boxTo.y) - l.top * rh);
            const float w = std::max(1.0f, x1 - x0), hh = std::max(1.0f, y1 - y0), e = (float)edge();
            L->pushClip(RECT{ox + rc.left, oy + rc.top, ox + rc.right, oy + rc.bottom});
            L->rect(ox + x0, oy + y0, w, hh, P.accent, 0.18f);
            L->rect(ox + x0, oy + y0, w, e, P.accent);
            L->rect(ox + x0, oy + y1 - e, w, e, P.accent);
            L->rect(ox + x0, oy + y0, e, hh, P.accent);
            L->rect(ox + x1 - e, oy + y0, e, hh, P.accent);
            L->popClip();
        }
    }
    if (l.bordered) frame(dc, rc, P.ctlBorder);
}

}  // namespace

LRESULT CALLBACK listProc(HWND h, UINT msg, WPARAM wp, LPARAM lp) {
    if (msg == WM_NCCREATE) {
        g_lvs[h] = Lv();
        g_lvs[h].bordered = takeFrame(h);
    }
    auto f = g_lvs.find(h);
    if (f == g_lvs.end()) return DefWindowProcW(h, msg, wp, lp);
    Lv& l = f->second;
    const bool ctrl = GetKeyState(VK_CONTROL) < 0, shift = GetKeyState(VK_SHIFT) < 0;
    switch (msg) {
    case WM_NCDESTROY:
        g_lvs.erase(h);
        return DefWindowProcW(h, msg, wp, lp);
    case WM_ERASEBKGND: return 1;
    case WM_PAINT: paint(h, [&](HDC dc, const RECT& rc) { lvPaint(h, l, dc, rc); }); return 0;
    case WM_SIZE: lvScrollbar(h, l); redraw(h); return 0;
    case WM_SETFONT: l.rowH = 0; return 0;
    case WM_GETDLGCODE: return DLGC_WANTARROWS | DLGC_WANTCHARS;
    case WM_SETFOCUS:
    case WM_KILLFOCUS: {
        NMHDR nm = {};
        notify(h, msg == WM_SETFOCUS ? NM_SETFOCUS : NM_KILLFOCUS, &nm);
        redraw(h);
        return 0;
    }
    case WM_VSCROLL:
        l.top = vscrollTo(h, wp, l.top, perPage(h, l), count(l));
        lvScrollbar(h, l);
        redraw(h);
        return 0;
    case WM_MOUSEWHEEL: {
        UINT lines = 3;
        SystemParametersInfoW(SPI_GETWHEELSCROLLLINES, 0, &lines, 0);
        l.top -= GET_WHEEL_DELTA_WPARAM(wp) * (int)std::max(1u, lines) / WHEEL_DELTA;
        lvScrollbar(h, l);
        redraw(h);
        return 0;
    }
    case WM_LBUTTONDOWN:
    case WM_LBUTTONDBLCLK: {
        SetFocus(h);
        const POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
        const int i = lvHit(h, l, pt);
        if (msg == WM_LBUTTONDBLCLK) {
            if (checks(l) && i >= 0 && pt.x < px(26)) {
                lvToggleCheck(h, l, i);
                return 0;
            }
            NMITEMACTIVATE na = {};
            na.iItem = i;
            na.ptAction = pt;
            notify(h, NM_DBLCLK, &na.hdr);
            return 0;
        }
        if (i >= 0 && checks(l) && pt.x < px(26)) {
            lvToggleCheck(h, l, i);
            return 0;
        }
        // The empty part, or a row beside what it shows (its parent says): a box.
        bool box = i < 0;
        if (i >= 0 && !single(h)) {
            NMLISTVIEW q = {};
            q.iItem = i;
            q.ptAction = pt;
            box = notify(h, UILVN_ONCONTENT, &q.hdr) == 2;
            if (g_lvs.find(h) == g_lvs.end()) return 0;
            if (l.items[(size_t)i].state & LVIS_SELECTED) box = false;  // a selected row is picked up from anywhere on it (with the others)
        }
        if (box && single(h)) {  // (one row at a time: no box; the empty part selects nothing)
            if (!ctrl && !shift) lvSetState(h, l, -1, 0, LVIS_SELECTED);
            return 0;
        }
        if (box) {
            l.boxing = true;
            l.boxMoved = false;
            l.boxAdd = ctrl;
            l.downItem = i;
            l.downPt = pt;
            l.boxA = -1;
            l.boxB = -2;
            l.boxBase.clear();
            if (ctrl)
                for (const LvItem& it : l.items) l.boxBase.push_back((it.state & LVIS_SELECTED) != 0);
            else if (!shift && i < 0)
                lvSetState(h, l, -1, 0, LVIS_SELECTED);  // (on a row it is a click if the box never comes: decided when let go)
            l.boxFrom = {pt.x, pt.y + l.top * lvRowH(h, l)};
            l.boxTo = l.boxFrom;
            l.boxLast = pt;
            SetCapture(h);
            SetTimer(h, kBoxTimer, 40, nullptr);
            return 0;
        }
        l.deferSelect = !ctrl && !shift && (l.items[(size_t)i].state & LVIS_SELECTED) && !single(h);
        if (!l.deferSelect) lvPick(h, l, i, shift, ctrl);
        else lvSetState(h, l, i, LVIS_FOCUSED, LVIS_FOCUSED);
        l.down = true;
        l.dragged = false;
        l.downPt = pt;
        l.downItem = i;
        SetCapture(h);
        return 0;
    }
    case WM_TIMER:
        if (wp == kBoxTimer && l.boxing) {  // past the top or the bottom: the list scrolls under the box
            RECT rc;
            GetClientRect(h, &rc);
            const int was = l.top;
            if (l.boxLast.y < 0) l.top--;
            else if (l.boxLast.y >= rc.bottom) l.top++;
            lvScrollbar(h, l);
            if (l.top != was) lvBoxMove(h, l, l.boxLast);
            return 0;
        }
        break;
    case WM_MOUSEMOVE:
        if (l.boxing) {
            lvBoxMove(h, l, POINT{GET_X_LPARAM(lp), GET_Y_LPARAM(lp)});
            return 0;
        }
        if (l.down && !l.dragged) {
            const POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
            if (abs(pt.x - l.downPt.x) > GetSystemMetrics(SM_CXDRAG) || abs(pt.y - l.downPt.y) > GetSystemMetrics(SM_CYDRAG)) {
                l.dragged = true;
                l.down = false;
                l.deferSelect = false;
                ReleaseCapture();
                NMLISTVIEW nm = {};
                nm.iItem = l.downItem;
                nm.ptAction = l.downPt;
                notify(h, LVN_BEGINDRAG, &nm.hdr);
            }
        }
        return 0;
    case WM_LBUTTONUP: {
        if (l.boxing) {
            lvBoxEnd(h, l, true, shift, ctrl);
            return 0;
        }
        if (!l.down) return 0;
        l.down = false;
        ReleaseCapture();
        if (l.deferSelect) lvPick(h, l, l.downItem, false, false);
        l.deferSelect = false;
        NMITEMACTIVATE na = {};
        na.iItem = l.downItem;
        na.ptAction = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
        notify(h, NM_CLICK, &na.hdr);
        return 0;
    }
    case WM_CAPTURECHANGED:
        l.down = false;
        if (l.boxing && (HWND)lp != h) lvBoxEnd(h, l, false, false, false);
        return 0;
    case WM_RBUTTONDOWN: {
        SetFocus(h);
        const POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
        const int i = lvHit(h, l, pt);
        if (i >= 0 && !(l.items[(size_t)i].state & LVIS_SELECTED)) lvPick(h, l, i, false, false);
        return 0;
    }
    case WM_RBUTTONUP: {
        NMITEMACTIVATE na = {};
        na.ptAction = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
        na.iItem = lvHit(h, l, na.ptAction);
        if (notify(h, NM_RCLICK, &na.hdr)) return 0;
        break;  // (Windows makes WM_CONTEXTMENU of it)
    }
    case WM_KEYDOWN: {
        NMLVKEYDOWN kd = {};
        kd.wVKey = (WORD)wp;
        notify(h, LVN_KEYDOWN, &kd.hdr);
        auto again = g_lvs.find(h);
        if (again == g_lvs.end()) return 0;
        const int n = count(l), cur = lvFocus(l), page = perPage(h, l);
        int to = -1;
        switch (wp) {
        case VK_UP: to = cur < 0 ? 0 : std::max(0, cur - 1); break;
        case VK_DOWN: to = cur < 0 ? 0 : std::min(n - 1, cur + 1); break;
        case VK_PRIOR: to = std::max(0, (cur < 0 ? 0 : cur) - (page - 1)); break;
        case VK_NEXT: to = std::min(n - 1, (cur < 0 ? 0 : cur) + (page - 1)); break;
        case VK_HOME: to = 0; break;
        case VK_END: to = n - 1; break;
        case VK_SPACE:
            if (checks(l) && cur >= 0) {
                for (int k = 0; k < n; k++)  // the selected rows (or the one in focus) all take the new check
                    if ((l.items[(size_t)k].state & LVIS_SELECTED) || k == cur) lvToggleCheck(h, l, k);
            } else if (cur >= 0) {
                lvPick(h, l, cur, false, ctrl);
            }
            return 0;
        default: return 0;
        }
        if (to >= 0 && n > 0) {
            if (ctrl && !shift) {  // the focus moves, the selection stays
                lvSetState(h, l, to, LVIS_FOCUSED, LVIS_FOCUSED);
                lvEnsure(h, l, to);
            } else {
                lvPick(h, l, to, shift, false);
            }
        }
        return 0;
    }
    case WM_CHAR: return 0;
    // ---- the messages of Windows' list-view the app sends
    case LVM_INSERTITEMW: {
        const LVITEMW* it = (const LVITEMW*)lp;
        if (!it) return -1;
        LvItem x;
        if ((it->mask & LVIF_TEXT) && it->pszText && it->pszText != LPSTR_TEXTCALLBACKW) x.text = it->pszText;
        if (it->mask & LVIF_PARAM) x.param = it->lParam;
        if (it->mask & LVIF_STATE) x.state = it->state & it->stateMask;
        if (checks(l) && !(x.state & LVIS_STATEIMAGEMASK)) x.state |= INDEXTOSTATEIMAGEMASK(1);
        const int at = std::clamp(it->iItem, 0, count(l));
        l.items.insert(l.items.begin() + at, x);
        lvScrollbar(h, l);
        redraw(h);
        return at;
    }
    case LVM_DELETEALLITEMS:
        l.items.clear();
        l.top = 0;
        l.anchor = -1;
        lvScrollbar(h, l);
        redraw(h);
        return TRUE;
    case LVM_GETITEMCOUNT: return count(l);
    case LVM_SETITEMCOUNT: {  // owner data: how many rows (the rows kept keep their states); otherwise only a hint
        if (!ownerData(h)) return TRUE;
        const size_t n = (size_t)std::max(0, (int)wp), had = l.items.size();
        l.items.resize(n);
        if (checks(l))
            for (size_t i = had; i < n; i++) l.items[i].state = INDEXTOSTATEIMAGEMASK(1);
        if (l.anchor >= (int)n) l.anchor = -1;
        if (!(lp & LVSICF_NOSCROLL) && had == 0) l.top = 0;
        lvScrollbar(h, l);
        redraw(h);
        return TRUE;
    }
    case LVM_SETITEMSTATE: {
        const LVITEMW* it = (const LVITEMW*)lp;
        if (it) lvSetState(h, l, (int)wp, it->state, it->stateMask);
        return TRUE;
    }
    case LVM_GETITEMSTATE:
        if ((int)wp < 0 || (int)wp >= count(l)) return 0;
        return l.items[(size_t)wp].state & (UINT)lp;
    case LVM_GETNEXTITEM: {
        const UINT want = LOWORD(lp);
        for (int i = (int)wp + 1; i < count(l); i++) {
            const UINT s = l.items[(size_t)i].state;
            if ((want & LVNI_SELECTED) && !(s & LVIS_SELECTED)) continue;
            if ((want & LVNI_FOCUSED) && !(s & LVIS_FOCUSED)) continue;
            return i;
        }
        return -1;
    }
    case LVM_GETSELECTEDCOUNT: {
        int n = 0;
        for (const LvItem& it : l.items)
            if (it.state & LVIS_SELECTED) n++;
        return n;
    }
    case LVM_ENSUREVISIBLE: lvEnsure(h, l, (int)wp); return TRUE;
    case LVM_GETTOPINDEX: return l.top;
    case LVM_GETCOUNTPERPAGE: return perPage(h, l);
    case LVM_HITTEST: {
        LVHITTESTINFO* ht = (LVHITTESTINFO*)lp;
        if (!ht) return -1;
        ht->iItem = lvHit(h, l, ht->pt);
        ht->flags = ht->iItem >= 0 ? LVHT_ONITEM : LVHT_NOWHERE;
        return ht->iItem;
    }
    case LVM_GETITEMRECT: {
        RECT* r = (RECT*)lp;
        if (!r || (int)wp < 0 || (int)wp >= count(l)) return FALSE;
        RECT rc;
        GetClientRect(h, &rc);
        const int rh = lvRowH(h, l), y = ((int)wp - l.top) * rh;
        *r = {0, y, rc.right, y + rh};
        return TRUE;
    }
    case LVM_SETEXTENDEDLISTVIEWSTYLE: {
        const DWORD old = l.ex, mask = wp ? (DWORD)wp : 0xFFFFFFFF;
        l.ex = (l.ex & ~mask) | ((DWORD)lp & mask);
        if (checks(l))
            for (LvItem& x : l.items)
                if (!(x.state & LVIS_STATEIMAGEMASK)) x.state |= INDEXTOSTATEIMAGEMASK(1);
        redraw(h);
        return old;
    }
    case LVM_SETBKCOLOR: l.bk = (COLORREF)lp; redraw(h); return TRUE;
    case LVM_SETTEXTCOLOR: l.fg = (COLORREF)lp; redraw(h); return TRUE;
    case LVM_SETTEXTBKCOLOR: return TRUE;  // (the rows are drawn on the list's own colour)
    }
    return DefWindowProcW(h, msg, wp, lp);
}

// ---------------------------------------------------------------- list box

namespace {
struct LbItem {
    std::wstring text;
    LPARAM data = 0;
};
struct Lb {
    std::vector<LbItem> items;
    int sel = -1, top = 0, itemH = 0;
    bool down = false;
};
std::unordered_map<HWND, Lb> g_lbs;

int lbItemH(HWND h, Lb& b) {
    if (b.itemH > 0) return b.itemH;
    b.itemH = rowH();
    if (GetWindowLongW(h, GWL_STYLE) & (LBS_OWNERDRAWFIXED | LBS_OWNERDRAWVARIABLE)) {
        MEASUREITEMSTRUCT mi = {};
        mi.CtlType = ODT_LISTBOX;
        mi.CtlID = (UINT)GetDlgCtrlID(h);
        mi.itemHeight = (UINT)b.itemH;
        SendMessageW(GetParent(h), WM_MEASUREITEM, mi.CtlID, (LPARAM)&mi);
        if (mi.itemHeight > 0) b.itemH = (int)mi.itemHeight;
    }
    return b.itemH;
}

int lbPage(HWND h, Lb& b) {
    RECT rc;
    GetClientRect(h, &rc);
    return std::max(1, (int)(rc.bottom - 2 * edge()) / lbItemH(h, b));
}

void lbScroll(HWND h, Lb& b) {
    const int page = lbPage(h, b);
    b.top = std::clamp(b.top, 0, std::max(0, (int)b.items.size() - page));
    setVScroll(h, (int)b.items.size(), page, b.top);
}

void lbSelect(HWND h, Lb& b, int i, bool tell) {
    if (i < -1 || i >= (int)b.items.size()) return;
    const bool change = i != b.sel;
    b.sel = i;
    if (i >= 0) {
        const int page = lbPage(h, b);
        if (i < b.top) b.top = i;
        else if (i >= b.top + page) b.top = i - page + 1;
    }
    lbScroll(h, b);
    redraw(h);
    if (change && tell && (GetWindowLongW(h, GWL_STYLE) & LBS_NOTIFY)) command(h, LBN_SELCHANGE);
}

int lbHit(HWND h, Lb& b, POINT pt) {
    if (pt.y < edge()) return -1;
    const int i = b.top + (pt.y - edge()) / lbItemH(h, b);
    return i < (int)b.items.size() ? i : -1;
}
}  // namespace

LRESULT CALLBACK listBoxProc(HWND h, UINT msg, WPARAM wp, LPARAM lp) {
    if (msg == WM_NCCREATE) g_lbs[h] = Lb();
    auto f = g_lbs.find(h);
    if (f == g_lbs.end()) return DefWindowProcW(h, msg, wp, lp);
    Lb& b = f->second;
    switch (msg) {
    case WM_NCDESTROY:
        g_lbs.erase(h);
        return DefWindowProcW(h, msg, wp, lp);
    case WM_ERASEBKGND: return 1;
    case WM_GETDLGCODE: return DLGC_WANTARROWS | DLGC_WANTCHARS;
    case WM_SETFOCUS:
    case WM_KILLFOCUS: redraw(h); return 0;
    case WM_SIZE: lbScroll(h, b); return 0;
    case WM_VSCROLL:
        b.top = vscrollTo(h, wp, b.top, lbPage(h, b), (int)b.items.size());
        lbScroll(h, b);
        redraw(h);
        return 0;
    case WM_MOUSEWHEEL:
        b.top -= GET_WHEEL_DELTA_WPARAM(wp) / WHEEL_DELTA * 3;
        lbScroll(h, b);
        redraw(h);
        return 0;
    case WM_LBUTTONDOWN: {
        SetFocus(h);
        const POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
        lbSelect(h, b, lbHit(h, b, pt), true);
        b.down = true;
        SetCapture(h);
        return 0;
    }
    case WM_MOUSEMOVE:
        if (b.down) {
            const POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
            const int i = lbHit(h, b, pt);
            if (i >= 0) lbSelect(h, b, i, true);
        }
        return 0;
    case WM_LBUTTONUP:
        if (b.down) {
            b.down = false;
            ReleaseCapture();
        }
        return 0;
    case WM_LBUTTONDBLCLK: {
        const POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
        const int i = lbHit(h, b, pt);
        if (i >= 0) {
            lbSelect(h, b, i, true);
            if (GetWindowLongW(h, GWL_STYLE) & LBS_NOTIFY) command(h, LBN_DBLCLK);
        }
        return 0;
    }
    case WM_KEYDOWN: {
        const int n = (int)b.items.size(), page = lbPage(h, b);
        int to = b.sel;
        switch (wp) {
        case VK_UP: to = std::max(0, b.sel - 1); break;
        case VK_DOWN: to = std::min(n - 1, b.sel + 1); break;
        case VK_PRIOR: to = std::max(0, b.sel - (page - 1)); break;
        case VK_NEXT: to = std::min(n - 1, b.sel + (page - 1)); break;
        case VK_HOME: to = 0; break;
        case VK_END: to = n - 1; break;
        default: return 0;
        }
        if (n > 0) lbSelect(h, b, std::max(0, to), true);
        return 0;
    }
    case WM_CHAR: return 0;
    case LB_ADDSTRING:
    case LB_INSERTSTRING: {
        LbItem x;
        if (lp) x.text = (const wchar_t*)lp;
        const int at = msg == LB_ADDSTRING || (int)wp < 0 || (int)wp > (int)b.items.size() ? (int)b.items.size() : (int)wp;
        b.items.insert(b.items.begin() + at, x);
        if (b.sel >= at && msg == LB_INSERTSTRING) b.sel++;
        lbScroll(h, b);
        redraw(h);
        return at;
    }
    case LB_RESETCONTENT:
        b.items.clear();
        b.sel = -1;
        b.top = 0;
        lbScroll(h, b);
        redraw(h);
        return 0;
    case LB_GETCOUNT: return (LRESULT)b.items.size();
    case LB_GETCURSEL: return b.sel;
    case LB_SETCURSEL:
        lbSelect(h, b, (int)wp < (int)b.items.size() ? (int)wp : -1, false);
        return b.sel < 0 ? LB_ERR : b.sel;
    case WM_PAINT:
        paint(h, [&](HDC dc, const RECT& rc) {
            fill(dc, rc.left, rc.top, rc.right, rc.bottom, P.bg);
            frame(dc, rc, GetFocus() == h ? P.accent : P.ctlBorder);
            const int ih = lbItemH(h, b), page = lbPage(h, b) + 1;
            const bool od = (GetWindowLongW(h, GWL_STYLE) & (LBS_OWNERDRAWFIXED | LBS_OWNERDRAWVARIABLE)) != 0;
            IntersectClipRect(dc, edge(), edge(), rc.right - edge(), rc.bottom - edge());
            for (int i = b.top; i < (int)b.items.size() && i < b.top + page; i++) {
                const RECT r = {edge(), edge() + (i - b.top) * ih, rc.right - edge(), edge() + (i - b.top + 1) * ih};
                if (od) {
                    DRAWITEMSTRUCT di = {};
                    di.CtlType = ODT_LISTBOX;
                    di.CtlID = (UINT)GetDlgCtrlID(h);
                    di.itemID = (UINT)i;
                    di.itemAction = ODA_DRAWENTIRE;
                    di.itemState = (i == b.sel ? ODS_SELECTED : 0) | (i == b.sel && GetFocus() == h ? ODS_FOCUS : 0);
                    di.hwndItem = h;
                    di.hDC = dc;
                    di.rcItem = r;
                    di.itemData = (ULONG_PTR)b.items[(size_t)i].data;
                    SendMessageW(GetParent(h), WM_DRAWITEM, di.CtlID, (LPARAM)&di);
                } else {
                    if (i == b.sel) fill(dc, r.left, r.top, r.right, r.bottom, GetFocus() == h ? P.selection : P.hot);
                    text(dc, RECT{r.left + px(6), r.top, r.right - px(6), r.bottom}, b.items[(size_t)i].text, P.fg);
                }
            }
        });
        return 0;
    }
    return DefWindowProcW(h, msg, wp, lp);
}

}  // namespace ui
