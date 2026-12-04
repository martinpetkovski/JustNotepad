// The app's text box (in place of Windows' EDIT): one line or several
// (wrapped), read-only or not, with the selection, the clipboard, undo, the
// mouse and the keys of Windows' own, and the messages the app sends it.
#ifndef UNICODE
#define UNICODE
#endif
#define WIN32_LEAN_AND_MEAN
#ifndef NOMINMAX
#define NOMINMAX
#endif
#include <windows.h>

#include <unordered_map>

#include "ui_internal.h"

namespace ui {

namespace {

struct Line {
    size_t start, end;  // [start, end) in the text, without the line break
};

struct Undo {
    std::wstring text;
    size_t caret, anchor;
};

struct Edit {
    std::wstring text;
    size_t caret = 0, anchor = 0;
    int scrollX = 0;     // one line: how far the text is moved left (pixels)
    int top = 0;         // several lines: the first line shown
    int wantX = -1;      // Up / Down keep to this x
    std::vector<Line> lines;
    bool laidOut = false;
    std::vector<Undo> undo;
    bool typing = false;  // the last change was typing (one undo step for a run of it)
    size_t limit = 0x7FFFFFFE;
    std::wstring cue;
    bool cueFocused = false;
    bool dragging = false;
    bool bordered = false;  // an outline of its own (it had Windows' frame style)
    HFONT font = nullptr;
    int marginL = 0, marginR = 0;
    std::unordered_map<wchar_t, int> widths;  // of the characters, in the font
};
std::unordered_map<HWND, Edit> g_edits;

LONG style(HWND h) { return GetWindowLongW(h, GWL_STYLE); }
bool multi(HWND h) { return (style(h) & ES_MULTILINE) != 0; }
bool readOnly(HWND h) { return (style(h) & ES_READONLY) != 0; }
bool wraps(HWND h) { return multi(h) && !(style(h) & ES_AUTOHSCROLL) && !(style(h) & WS_HSCROLL); }
HFONT fontFor(const Edit& e) { return e.font ? e.font : ui::font; }

int charW(Edit& e, wchar_t c) {
    if (c == L'\t') return charW(e, L' ') * 4;
    auto it = e.widths.find(c);
    if (it != e.widths.end()) return it->second;
    HDC m = vg::measuring();
    HGDIOBJ of = SelectObject(m, fontFor(e));
    SIZE sz = {};
    GetTextExtentPoint32W(m, &c, 1, &sz);
    SelectObject(m, of);
    e.widths[c] = (int)sz.cx;
    return (int)sz.cx;
}

int widthOf(Edit& e, size_t a, size_t b) {
    int w = 0;
    for (size_t i = a; i < b && i < e.text.size(); i++) w += charW(e, e.text[i]);
    return w;
}

int lineH() { return textH(); }

RECT area(HWND h, Edit& e) {
    RECT rc;
    GetClientRect(h, &rc);
    if (e.bordered) InflateRect(&rc, -edge(), -edge());
    rc.left += e.marginL;
    rc.right -= e.marginR;
    if (multi(h)) {
        rc.top += px(2);
        rc.bottom -= px(2);
    }
    return rc;
}

// The lines as shown: split at line breaks, and (wrapping boxes) at the last space that fits.
void layout(HWND h, Edit& e) {
    e.lines.clear();
    const std::wstring& t = e.text;
    if (!multi(h)) {
        e.lines.push_back({0, t.size()});
        e.laidOut = true;
        return;
    }
    const RECT a = area(h, e);
    const int W = std::max(1, (int)(a.right - a.left));
    const bool wrap = wraps(h);
    size_t s = 0;
    for (;;) {
        size_t nl = t.find(L'\n', s);
        size_t end = nl == std::wstring::npos ? t.size() : nl;
        size_t lineEnd = end > s && t[end - 1] == L'\r' ? end - 1 : end;
        if (!wrap) {
            e.lines.push_back({s, lineEnd});
        } else {
            size_t from = s;
            for (;;) {
                int w = 0;
                size_t i = from, lastSpace = std::wstring::npos;
                while (i < lineEnd) {
                    const int cw = charW(e, t[i]);
                    if (w + cw > W && i > from) break;
                    w += cw;
                    if (t[i] == L' ' || t[i] == L'\t') lastSpace = i;
                    i++;
                }
                if (i >= lineEnd) {
                    e.lines.push_back({from, lineEnd});
                    break;
                }
                const size_t cut = lastSpace != std::wstring::npos && lastSpace >= from ? lastSpace + 1 : i;
                e.lines.push_back({from, cut});
                from = cut;
            }
        }
        if (nl == std::wstring::npos) break;
        s = nl + 1;
    }
    if (e.lines.empty()) e.lines.push_back({0, 0});
    e.laidOut = true;
}

void ensureLayout(HWND h, Edit& e) {
    if (!e.laidOut) layout(h, e);
}

int lineOf(HWND h, Edit& e, size_t pos) {
    ensureLayout(h, e);
    for (size_t i = 0; i < e.lines.size(); i++) {
        const Line& l = e.lines[i];
        const bool last = i + 1 == e.lines.size();
        if (pos < l.end || (pos == l.end && (last || e.lines[i + 1].start > pos))) return (int)i;
        if (pos >= l.start && pos <= l.end && (last || e.lines[i + 1].start > l.end)) return (int)i;
    }
    return (int)e.lines.size() - 1;
}

int visibleLines(HWND h, Edit& e) {
    const RECT a = area(h, e);
    return std::max(1, (int)(a.bottom - a.top) / lineH());
}

// Where a character position is drawn (client coordinates of its left edge, line top).
POINT posOf(HWND h, Edit& e, size_t pos) {
    ensureLayout(h, e);
    const RECT a = area(h, e);
    const int li = lineOf(h, e, pos);
    const Line& l = e.lines[(size_t)li];
    POINT p;
    p.x = a.left + widthOf(e, l.start, std::min(pos, l.end)) - e.scrollX;
    if (multi(h)) p.y = a.top + (li - e.top) * lineH();
    else p.y = a.top + ((a.bottom - a.top) - lineH()) / 2;
    return p;
}

size_t posAt(HWND h, Edit& e, POINT pt) {
    ensureLayout(h, e);
    const RECT a = area(h, e);
    int li = 0;
    if (multi(h)) li = std::clamp(e.top + (int)((pt.y - a.top) / std::max(1, lineH())) - (pt.y < a.top ? 1 : 0), 0, (int)e.lines.size() - 1);
    const Line& l = e.lines[(size_t)li];
    int x = a.left - e.scrollX;
    for (size_t i = l.start; i < l.end; i++) {
        const int cw = charW(e, e.text[i]);
        if (pt.x < x + cw / 2) return i;
        x += cw;
    }
    return l.end;
}

void placeCaret(HWND h, Edit& e) {
    if (GetFocus() != h) return;
    const POINT p = posOf(h, e, e.caret);
    SetCaretPos(p.x, p.y);
}

void updateScroll(HWND h, Edit& e) {
    ensureLayout(h, e);
    if (multi(h)) {
        const int vis = visibleLines(h, e), n = (int)e.lines.size();
        e.top = std::clamp(e.top, 0, std::max(0, n - vis));
        if (style(h) & WS_VSCROLL) setVScroll(h, n, vis, e.top);
    }
}

// Keeps the caret in view.
void reveal(HWND h, Edit& e) {
    ensureLayout(h, e);
    const RECT a = area(h, e);
    if (multi(h)) {
        const int li = lineOf(h, e, e.caret), vis = visibleLines(h, e);
        if (li < e.top) e.top = li;
        else if (li >= e.top + vis) e.top = li - vis + 1;
    }
    if (!wraps(h)) {
        const Line& l = e.lines[(size_t)lineOf(h, e, e.caret)];
        const int x = widthOf(e, l.start, e.caret), W = a.right - a.left;
        if (x - e.scrollX < 0) e.scrollX = std::max(0, x - W / 3);
        else if (x - e.scrollX > W - px(2)) e.scrollX = x - W + W / 3;
        if (!multi(h)) {  // no empty room at the end while the text is wider than the box
            const int total = widthOf(e, 0, e.text.size());
            e.scrollX = std::clamp(e.scrollX, 0, std::max(0, total - W + px(2)));
        }
    } else {
        e.scrollX = 0;
    }
    updateScroll(h, e);
    placeCaret(h, e);
    redraw(h);
}

void changed(HWND h, Edit& e) {
    e.laidOut = false;
    e.wantX = -1;
    reveal(h, e);
    command(h, EN_CHANGE);
}

void pushUndo(Edit& e, bool typing) {
    if (typing && e.typing && !e.undo.empty()) return;  // the same run of typing
    e.undo.push_back({e.text, e.caret, e.anchor});
    if (e.undo.size() > 200) e.undo.erase(e.undo.begin());
    e.typing = typing;
}

size_t selMin(const Edit& e) { return std::min(e.caret, e.anchor); }
size_t selMax(const Edit& e) { return std::max(e.caret, e.anchor); }

// Puts `s` where the selection is. False when it could not (read-only, the limit, not a number).
bool putText(HWND h, Edit& e, std::wstring s, bool typing, bool fromUser = true) {
    if (fromUser && readOnly(h)) return false;
    if (!multi(h)) {  // one line: line breaks become spaces
        std::wstring o;
        for (size_t i = 0; i < s.size(); i++) {
            if (s[i] == L'\r') continue;
            o += s[i] == L'\n' ? L' ' : s[i];
        }
        s = o;
    }
    if ((style(h) & ES_NUMBER) && fromUser)
        for (wchar_t c : s)
            if (c < L'0' || c > L'9') {
                MessageBeep(MB_OK);
                return false;
            }
    const size_t a = selMin(e), b = selMax(e);
    const size_t keep = e.text.size() - (b - a), room = e.limit > keep ? e.limit - keep : 0;
    if (s.size() > room) s.resize(room);
    if (a == b && s.empty()) return false;
    pushUndo(e, typing);
    e.text.replace(a, b - a, s);
    e.caret = e.anchor = a + s.size();
    changed(h, e);
    return true;
}

bool isWordChar(wchar_t c) { return iswalnum(c) || c == L'_'; }
int kind(wchar_t c) { return c == L' ' || c == L'\t' || c == L'\r' || c == L'\n' ? 0 : isWordChar(c) ? 1 : 2; }

size_t wordLeft(const Edit& e, size_t p) {
    while (p > 0 && kind(e.text[p - 1]) == 0) p--;
    if (p > 0) {
        const int k = kind(e.text[p - 1]);
        while (p > 0 && kind(e.text[p - 1]) == k) p--;
    }
    return p;
}

size_t wordRight(const Edit& e, size_t p) {
    if (p < e.text.size()) {
        const int k = kind(e.text[p]);
        while (p < e.text.size() && kind(e.text[p]) == k) p++;
    }
    while (p < e.text.size() && kind(e.text[p]) == 0) p++;
    return p;
}

// One step left or right, over a line break as one step.
size_t stepLeft(const Edit& e, size_t p) {
    if (p == 0) return 0;
    if (p >= 2 && e.text[p - 1] == L'\n' && e.text[p - 2] == L'\r') return p - 2;
    return p - 1;
}

size_t stepRight(const Edit& e, size_t p) {
    if (p >= e.text.size()) return e.text.size();
    if (e.text[p] == L'\r' && p + 1 < e.text.size() && e.text[p + 1] == L'\n') return p + 2;
    return p + 1;
}

void copySel(HWND h, Edit& e) {
    if (selMin(e) == selMax(e) || !OpenClipboard(h)) return;
    const std::wstring s = e.text.substr(selMin(e), selMax(e) - selMin(e));
    EmptyClipboard();
    HGLOBAL g = GlobalAlloc(GMEM_MOVEABLE, (s.size() + 1) * sizeof(wchar_t));
    if (g) {
        memcpy(GlobalLock(g), s.c_str(), (s.size() + 1) * sizeof(wchar_t));
        GlobalUnlock(g);
        SetClipboardData(CF_UNICODETEXT, g);
    }
    CloseClipboard();
}

void paste(HWND h, Edit& e) {
    if (!OpenClipboard(h)) return;
    std::wstring s;
    if (HANDLE g = GetClipboardData(CF_UNICODETEXT)) {
        if (const wchar_t* p = (const wchar_t*)GlobalLock(g)) {
            s = p;
            GlobalUnlock(g);
        }
    }
    CloseClipboard();
    if (!s.empty()) putText(h, e, s, false);
}

void undoOnce(HWND h, Edit& e) {
    if (e.undo.empty() || readOnly(h)) return;
    const Undo u = e.undo.back();
    e.undo.pop_back();
    e.text = u.text;
    e.caret = u.caret;
    e.anchor = u.anchor;
    e.typing = false;
    changed(h, e);
}

void moveTo(HWND h, Edit& e, size_t p, bool extend) {
    e.caret = std::min(p, e.text.size());
    if (!extend) e.anchor = e.caret;
    reveal(h, e);
}

void verticalMove(HWND h, Edit& e, int lines, bool extend) {
    ensureLayout(h, e);
    const POINT p = posOf(h, e, e.caret);
    if (e.wantX < 0) e.wantX = p.x;
    const int li = std::clamp(lineOf(h, e, e.caret) + lines, 0, (int)e.lines.size() - 1);
    const RECT a = area(h, e);
    const POINT at = {e.wantX, a.top + (li - e.top) * lineH() + lineH() / 2};
    const int keep = e.wantX;
    moveTo(h, e, posAt(h, e, at), extend);
    e.wantX = keep;
}

void contextMenu(HWND h, Edit& e, POINT screen) {
    if (!menuShower) return;
    enum { M_UNDO = 1, M_CUT, M_COPY, M_PASTE, M_DELETE, M_ALL };
    const bool sel = selMin(e) != selMax(e), ro = readOnly(h);
    HMENU m = CreatePopupMenu();
    AppendMenuW(m, MF_STRING | (!e.undo.empty() && !ro ? 0 : MF_GRAYED), M_UNDO, L"&Undo\tCtrl+Z");
    AppendMenuW(m, MF_SEPARATOR, 0, nullptr);
    AppendMenuW(m, MF_STRING | (sel && !ro ? 0 : MF_GRAYED), M_CUT, L"Cu&t\tCtrl+X");
    AppendMenuW(m, MF_STRING | (sel ? 0 : MF_GRAYED), M_COPY, L"&Copy\tCtrl+C");
    AppendMenuW(m, MF_STRING | (!ro && IsClipboardFormatAvailable(CF_UNICODETEXT) ? 0 : MF_GRAYED), M_PASTE, L"&Paste\tCtrl+V");
    AppendMenuW(m, MF_STRING | (sel && !ro ? 0 : MF_GRAYED), M_DELETE, L"&Delete\tDel");
    AppendMenuW(m, MF_SEPARATOR, 0, nullptr);
    AppendMenuW(m, MF_STRING | (e.text.empty() ? MF_GRAYED : 0), M_ALL, L"Select &All\tCtrl+A");
    const RECT under = {screen.x, screen.y, screen.x, screen.y};
    const UINT cmd = menuShower(m, h, under);
    DestroyMenu(m);
    auto it = g_edits.find(h);
    if (it == g_edits.end()) return;
    Edit& x = it->second;
    switch (cmd) {
    case M_UNDO: undoOnce(h, x); break;
    case M_CUT:
        copySel(h, x);
        putText(h, x, L"", false);
        break;
    case M_COPY: copySel(h, x); break;
    case M_PASTE: paste(h, x); break;
    case M_DELETE: putText(h, x, L"", false); break;
    case M_ALL:
        x.anchor = 0;
        moveTo(h, x, x.text.size(), true);
        break;
    }
}

void paintEdit(HWND h, Edit& e, HDC dc, const RECT& rc) {
    ensureLayout(h, e);
    // The colours: as the parent says (WM_CTLCOLOREDIT / WM_CTLCOLORSTATIC for a read-only box), the palette otherwise.
    COLORREF fg = P.fg, bg = P.bg;
    {
        HDC m = vg::measuring();
        SetTextColor(m, P.fg);
        const UINT ask = readOnly(h) || !IsWindowEnabled(h) ? WM_CTLCOLORSTATIC : WM_CTLCOLOREDIT;
        HBRUSH br = (HBRUSH)SendMessageW(GetParent(h), ask, (WPARAM)m, (LPARAM)h);
        // (A parent that does not answer gets Windows' answer: black on white. That one is not taken.)
        const bool answered = br && br != GetSysColorBrush(COLOR_WINDOW) && br != GetSysColorBrush(COLOR_BTNFACE);
        LOGBRUSH lb = {};
        if (answered) {
            fg = GetTextColor(m);
            if (GetObjectW(br, sizeof(lb), &lb) && lb.lbStyle == BS_SOLID) bg = lb.lbColor;
        }
    }
    if (!IsWindowEnabled(h)) fg = P.faceFaint;
    fill(dc, rc.left, rc.top, rc.right, rc.bottom, bg);
    const RECT a = area(h, e);
    HGDIOBJ of = SelectObject(dc, fontFor(e));
    SetBkMode(dc, TRANSPARENT);
    const bool focus = GetFocus() == h;
    if (e.text.empty() && !e.cue.empty() && (!focus || e.cueFocused)) {
        SetTextColor(dc, P.dim);
        RECT t = a;
        DrawTextW(dc, e.cue.c_str(), (int)e.cue.size(), &t, DT_LEFT | (multi(h) ? DT_TOP : DT_VCENTER) | DT_SINGLELINE | DT_NOPREFIX | DT_END_ELLIPSIS);
    }
    const size_t s0 = selMin(e), s1 = selMax(e);
    const int vis = multi(h) ? visibleLines(h, e) + 1 : 1;
    IntersectClipRect(dc, a.left, rc.top, a.right, rc.bottom);
    for (int i = multi(h) ? e.top : 0; i < (int)e.lines.size() && i < (multi(h) ? e.top + vis : 1); i++) {
        const Line& l = e.lines[(size_t)i];
        const int y = multi(h) ? a.top + (i - e.top) * lineH() : a.top + ((a.bottom - a.top) - lineH()) / 2;
        const int x0 = a.left - e.scrollX;
        // The selection under the text.
        if (s0 != s1 && s1 > l.start && s0 <= l.end) {
            const size_t from = std::max(s0, l.start), to = std::min(s1, l.end);
            int sx = x0 + widthOf(e, l.start, from), ex = x0 + widthOf(e, l.start, to);
            if (s1 > l.end && multi(h)) ex += charW(e, L' ');  // the line break is selected too
            fill(dc, sx, y, ex, y + lineH(), focus ? P.selection : blendc(P.selection, bg, 0.5f));
        }
        // The text, with tabs as four spaces.
        std::wstring s = e.text.substr(l.start, l.end - l.start);
        if (style(h) & ES_PASSWORD)
            for (wchar_t& c : s) c = L'\x2022';
        std::wstring shown;
        for (wchar_t c : s) {
            if (c == L'\t') shown += L"    ";
            else shown += c;
        }
        SetTextColor(dc, fg);
        ExtTextOutW(dc, x0, y, 0, nullptr, shown.c_str(), (UINT)shown.size(), nullptr);
    }
    SelectObject(dc, of);
    if (e.bordered) {
        SelectClipRgn(dc, nullptr);
        frame(dc, rc, focus && !readOnly(h) ? P.accent : P.ctlBorder);
    }
}

}  // namespace

LRESULT CALLBACK editProc(HWND h, UINT msg, WPARAM wp, LPARAM lp) {
    if (msg == WM_NCCREATE) {
        g_edits[h] = Edit();
        g_edits[h].marginL = g_edits[h].marginR = px(2);
        const CREATESTRUCTW* cs = (const CREATESTRUCTW*)lp;
        if (cs->lpszName && !IS_INTRESOURCE(cs->lpszName)) g_edits[h].text = cs->lpszName;
        g_edits[h].bordered = takeFrame(h);
        if (g_edits[h].bordered) g_edits[h].marginL = g_edits[h].marginR = px(5);
        return DefWindowProcW(h, msg, wp, lp);
    }
    auto it = g_edits.find(h);
    if (it == g_edits.end()) return DefWindowProcW(h, msg, wp, lp);
    Edit& e = it->second;
    const bool ctrl = GetKeyState(VK_CONTROL) < 0, shift = GetKeyState(VK_SHIFT) < 0;
    switch (msg) {
    case WM_NCDESTROY:
        g_edits.erase(h);
        return DefWindowProcW(h, msg, wp, lp);
    case WM_ERASEBKGND: return 1;
    case WM_PAINT: paint(h, [&](HDC dc, const RECT& rc) { paintEdit(h, e, dc, rc); }); return 0;
    case WM_SIZE:
        e.laidOut = false;
        reveal(h, e);
        return 0;
    case WM_SETFONT:
        e.font = (HFONT)wp;
        e.widths.clear();
        e.laidOut = false;
        if (lp) redraw(h);
        return 0;
    case WM_GETFONT: return (LRESULT)e.font;
    case WM_GETDLGCODE: {
        LRESULT r = DLGC_WANTCHARS | DLGC_WANTARROWS | DLGC_HASSETSEL;
        const MSG* m = (const MSG*)lp;
        if (m && m->message == WM_KEYDOWN && m->wParam == VK_RETURN && multi(h) && (style(h) & ES_WANTRETURN)) r |= DLGC_WANTMESSAGE;
        return r;
    }
    case WM_SETFOCUS:
        // (Not shown: Windows would draw it with GDI. Windows only keeps where it is; the frame draws it, see dxui.)
        CreateCaret(h, nullptr, std::max(1, px(1)), lineH());
        placeCaret(h, e);
        redraw(h);
        command(h, EN_SETFOCUS);
        return 0;
    case WM_KILLFOCUS:
        DestroyCaret();
        e.dragging = false;
        redraw(h);
        command(h, EN_KILLFOCUS);
        return 0;
    case WM_ENABLE: redraw(h); return 0;
    case WM_SETTEXT: {
        e.text = lp ? (const wchar_t*)lp : L"";
        if (!multi(h)) {
            std::wstring o;
            for (wchar_t c : e.text)
                if (c != L'\r' && c != L'\n') o += c;
            e.text = o;
        }
        e.caret = e.anchor = 0;
        e.scrollX = 0;
        e.top = 0;
        e.undo.clear();
        e.typing = false;
        e.laidOut = false;
        reveal(h, e);
        command(h, EN_CHANGE);
        return TRUE;
    }
    case WM_GETTEXT: {
        if (!lp || wp == 0) return 0;
        const size_t n = std::min<size_t>(e.text.size(), wp - 1);
        memcpy((wchar_t*)lp, e.text.c_str(), n * sizeof(wchar_t));
        ((wchar_t*)lp)[n] = 0;
        return (LRESULT)n;
    }
    case WM_GETTEXTLENGTH: return (LRESULT)e.text.size();
    case EM_GETSEL: {
        if (wp) *(DWORD*)wp = (DWORD)selMin(e);
        if (lp) *(DWORD*)lp = (DWORD)selMax(e);
        return MAKELRESULT(std::min<size_t>(selMin(e), 0xFFFF), std::min<size_t>(selMax(e), 0xFFFF));
    }
    case EM_SETSEL: {
        const int a = (int)wp, b = (int)lp;
        if (a < 0) {
            e.anchor = e.caret;
        } else {
            e.anchor = std::min((size_t)a, e.text.size());
            e.caret = b < 0 ? e.text.size() : std::min((size_t)b, e.text.size());
        }
        e.typing = false;
        reveal(h, e);
        return 0;
    }
    case EM_REPLACESEL: putText(h, e, lp ? (const wchar_t*)lp : L"", false, false); return 0;
    case EM_LIMITTEXT: e.limit = wp ? (size_t)wp : 0x7FFFFFFE; return 0;
    case EM_SETCUEBANNER:
        e.cue = lp ? (const wchar_t*)lp : L"";
        e.cueFocused = wp != 0;
        redraw(h);
        return TRUE;
    case EM_GETMARGINS: return MAKELRESULT(e.marginL, e.marginR);
    case WM_UNDO: undoOnce(h, e); return TRUE;
    case WM_CUT:
        copySel(h, e);
        putText(h, e, L"", false);
        return 0;
    case WM_COPY: copySel(h, e); return 0;
    case WM_PASTE: paste(h, e); return 0;
    case WM_CLEAR: putText(h, e, L"", false); return 0;
    case WM_VSCROLL: {
        ensureLayout(h, e);
        e.top = vscrollTo(h, wp, e.top, visibleLines(h, e), (int)e.lines.size());
        updateScroll(h, e);
        placeCaret(h, e);
        redraw(h);
        return 0;
    }
    case WM_MOUSEWHEEL:
        if (multi(h)) {
            ensureLayout(h, e);
            e.top -= GET_WHEEL_DELTA_WPARAM(wp) / WHEEL_DELTA * 3;
            updateScroll(h, e);
            placeCaret(h, e);
            redraw(h);
            return 0;
        }
        break;
    case WM_LBUTTONDOWN: {
        SetFocus(h);
        const POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
        e.typing = false;
        e.wantX = -1;
        moveTo(h, e, posAt(h, e, pt), shift);
        e.dragging = true;
        SetCapture(h);
        return 0;
    }
    case WM_LBUTTONDBLCLK: {  // a word
        const POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
        const size_t p = posAt(h, e, pt);
        size_t a = p, b = p;
        if (p < e.text.size() && kind(e.text[p]) != 0) {
            const int k = kind(e.text[p]);
            while (a > 0 && kind(e.text[a - 1]) == k) a--;
            while (b < e.text.size() && kind(e.text[b]) == k) b++;
        }
        e.anchor = a;
        moveTo(h, e, b, true);
        return 0;
    }
    case WM_MOUSEMOVE:
        if (e.dragging) {
            const POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
            moveTo(h, e, posAt(h, e, pt), true);
        }
        return 0;
    case WM_LBUTTONUP:
        if (e.dragging) {
            e.dragging = false;
            ReleaseCapture();
        }
        return 0;
    case WM_CAPTURECHANGED: e.dragging = false; return 0;
    case WM_CONTEXTMENU: {
        POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
        if (pt.x == -1 && pt.y == -1) {
            pt = posOf(h, e, e.caret);
            pt.y += lineH();
            ClientToScreen(h, &pt);
        }
        contextMenu(h, e, pt);
        return 0;
    }
    case WM_KEYDOWN: {
        switch (wp) {
        case VK_LEFT:
            e.wantX = -1;
            if (!shift && selMin(e) != selMax(e)) moveTo(h, e, selMin(e), false);
            else moveTo(h, e, ctrl ? wordLeft(e, e.caret) : stepLeft(e, e.caret), shift);
            return 0;
        case VK_RIGHT:
            e.wantX = -1;
            if (!shift && selMin(e) != selMax(e)) moveTo(h, e, selMax(e), false);
            else moveTo(h, e, ctrl ? wordRight(e, e.caret) : stepRight(e, e.caret), shift);
            return 0;
        case VK_HOME:
            e.wantX = -1;
            if (ctrl || !multi(h)) moveTo(h, e, 0, shift);
            else moveTo(h, e, e.lines[(size_t)lineOf(h, e, e.caret)].start, shift);
            return 0;
        case VK_END:
            e.wantX = -1;
            if (ctrl || !multi(h)) moveTo(h, e, e.text.size(), shift);
            else moveTo(h, e, e.lines[(size_t)lineOf(h, e, e.caret)].end, shift);
            return 0;
        case VK_UP:
            if (multi(h)) verticalMove(h, e, -1, shift);
            return 0;
        case VK_DOWN:
            if (multi(h)) verticalMove(h, e, 1, shift);
            return 0;
        case VK_PRIOR:
            if (multi(h)) verticalMove(h, e, -visibleLines(h, e), shift);
            return 0;
        case VK_NEXT:
            if (multi(h)) verticalMove(h, e, visibleLines(h, e), shift);
            return 0;
        case VK_DELETE:
            if (shift && !ctrl) {  // Shift+Del: cut
                copySel(h, e);
                putText(h, e, L"", false);
            } else if (selMin(e) == selMax(e)) {
                const size_t to = ctrl ? wordRight(e, e.caret) : stepRight(e, e.caret);
                if (to > e.caret) {
                    e.anchor = to;
                    putText(h, e, L"", false);
                }
            } else {
                putText(h, e, L"", false);
            }
            return 0;
        case VK_BACK:
            if (selMin(e) == selMax(e)) {
                const size_t from = ctrl ? wordLeft(e, e.caret) : stepLeft(e, e.caret);
                if (from < e.caret) {
                    e.anchor = from;
                    putText(h, e, L"", !ctrl);
                }
            } else {
                putText(h, e, L"", false);
            }
            return 0;
        case VK_INSERT:
            if (ctrl) copySel(h, e);
            else if (shift) paste(h, e);
            return 0;
        case VK_RETURN:
            if (multi(h) && (style(h) & ES_WANTRETURN || GetParent(h) == nullptr || !(GetWindowLongW(GetParent(h), GWL_STYLE) & DS_MODALFRAME)))
                putText(h, e, L"\r\n", false);
            return 0;
        }
        if (ctrl) {
            switch (wp) {
            case 'A':
                e.anchor = 0;
                moveTo(h, e, e.text.size(), true);
                return 0;
            case 'C': copySel(h, e); return 0;
            case 'X':
                copySel(h, e);
                putText(h, e, L"", false);
                return 0;
            case 'V': paste(h, e); return 0;
            case 'Z': undoOnce(h, e); return 0;
            }
        }
        break;
    }
    case WM_CHAR: {
        const wchar_t c = (wchar_t)wp;
        if (c < 32 && c != L'\t') return 0;  // (keys of their own: see WM_KEYDOWN)
        if (c == 0x7F) return 0;               // (Ctrl+Backspace's character)
        if (c == L'\t' && !multi(h)) return 0;
        putText(h, e, std::wstring(1, c), true);
        return 0;
    }
    case WM_SYSCHAR: break;
    case WM_TIMER: break;
    }
    return DefWindowProcW(h, msg, wp, lp);
}

}  // namespace ui
