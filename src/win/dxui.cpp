// Whole windows drawn by the DirectX renderer: see dxui.h.
#define VGDI_NO_RENAME
#include "dxui.h"

#include <commctrl.h>

#include <algorithm>
#include <memory>
#include <unordered_map>
#include <vector>

#include "vgdi.h"

namespace dxui {

namespace {

const UINT_PTR kSubclass = 0x4A4E4458;  // "JNDX": ours among a window's subclasses, and among its timers
const UINT kTickMs = 100;
const ULONGLONG kIdleMs = 250;    // a frame at least this often while the app is in front ...
const ULONGLONG kAwayMs = 1000;   // ... and this often while another program is

// A top-level window that is drawn here.
struct Root {
    HWND hwnd = nullptr;
    // What the frames are shown in: a window of its own that covers the whole
    // inside of `hwnd`, over every other window in it, and lets the mouse
    // through to them. (A swap chain on `hwnd` itself is shown only where no
    // child window is: the children cut holes in it.)
    HWND canvas = nullptr;
    gfx::Target* target = nullptr;
    gfx::DrawList list;  // the frame as last drawn
    int w = 0, h = 0;
    bool inFrame = false;
    bool asked = false;  // a frame is on its way (Windows was told to send WM_PAINT)
    bool again = false;  // one was asked for while one was being drawn
    ULONGLONG lastFrame = 0;
    double askedAt = 0;  // (in milliseconds, as nowMs)
    double drawnAt = 0;  // when the last frame was finished
    double cost = 0;     // how long it took
    // The text cursor of an edit box inside: Windows draws it with GDI, so it is drawn here.
    HWND caretWnd = nullptr;
    RECT caretAt = {};
    ULONGLONG caretSince = 0;  // when it last moved: it shows for one blink from then
    bool caretShown = false;
};

// One of Windows' own controls inside a root: shown as a picture of itself.
struct Bridge {
    gfx::Sheet* sheet = nullptr;
    int w = 0, h = 0;
    bool dirty = true;
    bool printing = false;
    ULONGLONG at = 0;  // when the picture was taken
};

bool g_on = false;
HINSTANCE g_inst = nullptr;
Colors g_colors;
void (*g_overlay)(HWND, HDC) = nullptr;
std::vector<std::unique_ptr<Root>> g_roots;
std::vector<HWND> g_refused;  // top-level windows that could not be given a swap chain: not tried again
std::unordered_map<HWND, Bridge> g_bridges;

const wchar_t kCanvasClass[] = L"JustNotepadCanvas";

LRESULT CALLBACK canvasProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {
    switch (msg) {
    case WM_NCHITTEST: return HTTRANSPARENT;  // the mouse is for whatever window is underneath
    case WM_ERASEBKGND: return 1;
    case WM_PAINT:
        ValidateRect(hwnd, nullptr);  // (what it shows is the last frame; Windows keeps that)
        return 0;
    default: return DefWindowProcW(hwnd, msg, wp, lp);
    }
}

double nowMs() {
    static LARGE_INTEGER freq = {};
    if (!freq.QuadPart) QueryPerformanceFrequency(&freq);
    LARGE_INTEGER t;
    QueryPerformanceCounter(&t);
    return (double)t.QuadPart * 1000.0 / (double)freq.QuadPart;
}

Root* rootOf(HWND top) {
    for (auto& r : g_roots)
        if (r->hwnd == top) return r.get();
    return nullptr;
}

// One of the app's own window classes (not a control of Windows, not a dialog).
bool ours(HWND hwnd) { return (HINSTANCE)GetClassLongPtrW(hwnd, GCLP_HMODULE) == g_inst; }

void ask(Root& r) {
    if (r.inFrame) {
        r.again = true;
        return;
    }
    // (Asked already, and not long ago. A request can get lost: a loop that takes messages without handing them on.)
    if (r.asked && nowMs() - r.askedAt < 200.0) return;
    r.asked = true;
    r.askedAt = nowMs();
    // (Not InvalidateRect: what is covered by child windows does not count as the parent's, and nearly all of it is.)
    RedrawWindow(r.hwnd, nullptr, nullptr, RDW_INTERNALPAINT);
}

// ---------------------------------------------------------------- Windows' own controls

// Messages after which a control may look different.
bool changes(UINT msg) {
    if (msg >= WM_KEYFIRST && msg <= WM_KEYLAST) return true;
    if (msg >= WM_MOUSEFIRST && msg <= WM_MOUSELAST) return true;
    if (msg >= 0x00B0 && msg <= 0x00DF) return true;  // EM_...
    if (msg >= 0x1000 && msg < 0x1400) return true;   // LVM_..., TVM_..., HDM_...
    switch (msg) {
    case WM_NCPAINT:
    case WM_SETFOCUS:
    case WM_KILLFOCUS:
    case WM_SETTEXT:
    case WM_ENABLE:
    case WM_SIZE:
    case WM_CUT:
    case WM_PASTE:
    case WM_CLEAR:
    case WM_UNDO:
    case WM_VSCROLL:
    case WM_HSCROLL:
    case WM_MOUSELEAVE:
    case WM_NCMOUSEMOVE:
    case WM_NCMOUSELEAVE:
    case WM_NCLBUTTONDOWN:
    case WM_CAPTURECHANGED:
    case WM_TIMER:
    case WM_SETFONT:
    case WM_SETREDRAW:
    case WM_STYLECHANGED:
    case WM_THEMECHANGED: return true;
    default: return false;
    }
}

LRESULT CALLBACK bridgeProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp, UINT_PTR, DWORD_PTR) {
    auto it = g_bridges.find(hwnd);
    if (it == g_bridges.end()) return DefSubclassProc(hwnd, msg, wp, lp);
    if (msg == WM_NCDESTROY) {
        gfx::sheetFree(it->second.sheet);
        g_bridges.erase(it);
        RemoveWindowSubclass(hwnd, bridgeProc, kSubclass);
        return DefSubclassProc(hwnd, msg, wp, lp);
    }
    if (it->second.printing) return DefSubclassProc(hwnd, msg, wp, lp);
    if (msg == WM_PAINT && !wp) {
        // What it would draw now would not be seen: the next frame takes a picture of it instead.
        ValidateRect(hwnd, nullptr);
        it->second.dirty = true;
        request(hwnd);
        return 0;
    }
    const LRESULT res = DefSubclassProc(hwnd, msg, wp, lp);
    if (changes(msg)) {
        it = g_bridges.find(hwnd);  // (the message may have been its last)
        if (it != g_bridges.end()) it->second.dirty = true;
        // (No frame is asked for here: one follows every message the app handles, and a
        // message the app sends the control while it draws must not start another.)
    }
    return res;
}

// The control as it would draw itself now, its frame and scroll bars included.
void capture(HWND c, Bridge& b, int w, int h) {
    BITMAPINFO bi = {};
    bi.bmiHeader.biSize = sizeof(bi.bmiHeader);
    bi.bmiHeader.biWidth = w;
    bi.bmiHeader.biHeight = -h;
    bi.bmiHeader.biPlanes = 1;
    bi.bmiHeader.biBitCount = 32;
    bi.bmiHeader.biCompression = BI_RGB;
    void* bits = nullptr;
    HBITMAP bmp = CreateDIBSection(nullptr, &bi, DIB_RGB_COLORS, &bits, nullptr, 0);
    if (!bmp || !bits) return;
    HDC mem = CreateCompatibleDC(nullptr);
    HGDIOBJ old = SelectObject(mem, bmp);
    const RECT all = {0, 0, w, h};
    HBRUSH back = CreateSolidBrush(g_colors.back);
    FillRect(mem, &all, back);
    DeleteObject(back);
    b.printing = true;
    SendMessageW(c, WM_PRINT, (WPARAM)mem, PRF_CLIENT | PRF_NONCLIENT | PRF_CHILDREN | PRF_ERASEBKGND);
    GdiFlush();
    // (The control may be gone by now, and `b` with it: found again before it is touched.)
    const auto it = g_bridges.find(c);
    if (it != g_bridges.end()) {
        it->second.printing = false;
        gfx::sheetSet(it->second.sheet, (const unsigned char*)bits, w, h);
        it->second.w = w;
        it->second.h = h;
    }
    SelectObject(mem, old);
    DeleteDC(mem);
    DeleteObject(bmp);
}

void bridged(Root& r, HWND c, const RECT& wr, const RECT& vis) {
    const int w = wr.right - wr.left, h = wr.bottom - wr.top;
    if (w <= 0 || h <= 0) return;
    auto it = g_bridges.find(c);
    if (it == g_bridges.end()) {
        it = g_bridges.emplace(c, Bridge()).first;
        it->second.sheet = gfx::sheetMake();
        SetWindowSubclass(c, bridgeProc, kSubclass, 0);
    }
    const ULONGLONG now = GetTickCount64();
    if (it->second.dirty || it->second.w != w || it->second.h != h || now - it->second.at >= kIdleMs) {
        it->second.dirty = false;
        it->second.at = now;
        capture(c, it->second, w, h);
        it = g_bridges.find(c);
        if (it == g_bridges.end()) return;
    }
    r.list.pushClip(vis);
    r.list.sheet(it->second.sheet, (float)wr.left, (float)wr.top);
    r.list.popClip();
}

// ---------------------------------------------------------------- a frame

// The window's own paint code, drawing at (ox, oy) of the root and no further than `clip`.
void paintWindow(Root& r, HWND hwnd, int ox, int oy, const RECT& clip) {
    r.list.pushClip(clip);
    HDC dc = vg::begin(&r.list, ox, oy);
    vg::paintWith(hwnd, dc);
    SendMessageW(hwnd, WM_PAINT, 0, 0);
    vg::paintWith(hwnd, nullptr);
    vg::end(dc);
    r.list.popClip();
    ValidateRect(hwnd, nullptr);
}

// What Windows draws around a window's inside: the scroll bars of a window that has them (WS_VSCROLL, WS_HSCROLL).
// They still work as Windows' own (the mouse on them is Windows' business); only how they look is ours.
void nonClient(Root& r, HWND c, const RECT& wr, const RECT& cl, const RECT& vis) {
    gfx::DrawList& L = r.list;
    L.pushClip(vis);
    auto fill = [&](LONG l, LONG t, LONG rr, LONG b, COLORREF col) {
        if (rr > l && b > t) L.rect((float)l, (float)t, (float)(rr - l), (float)(b - t), col);
    };
    fill(wr.left, wr.top, wr.right, cl.top, g_colors.track);
    fill(wr.left, cl.bottom, wr.right, wr.bottom, g_colors.track);
    fill(wr.left, cl.top, cl.left, cl.bottom, g_colors.track);
    fill(cl.right, cl.top, wr.right, cl.bottom, g_colors.track);
    POINT mouse = {0, 0};
    GetCursorPos(&mouse);
    MapWindowPoints(nullptr, r.hwnd, &mouse, 1);
    const LONG ids[2] = {(LONG)OBJID_VSCROLL, (LONG)OBJID_HSCROLL};
    for (int i = 0; i < 2; i++) {
        SCROLLBARINFO sbi = {};
        sbi.cbSize = sizeof(sbi);
        if (!GetScrollBarInfo(c, ids[i], &sbi)) continue;
        if (sbi.rgstate[0] & (STATE_SYSTEM_INVISIBLE | STATE_SYSTEM_OFFSCREEN | STATE_SYSTEM_UNAVAILABLE)) continue;
        if (sbi.xyThumbBottom <= sbi.xyThumbTop) continue;
        RECT bar = sbi.rcScrollBar;
        MapWindowPoints(nullptr, r.hwnd, (POINT*)&bar, 2);
        const bool vertical = i == 0;
        const LONG thick = vertical ? bar.right - bar.left : bar.bottom - bar.top;
        const bool over = PtInRect(&bar, mouse) != 0, held = (sbi.rgstate[3] & STATE_SYSTEM_PRESSED) != 0;
        const LONG inset = over || held ? std::max<LONG>(1, thick / 6) : std::max<LONG>(1, thick / 4);
        const COLORREF col = over || held ? g_colors.thumbHot : g_colors.thumb;
        if (vertical) fill(bar.left + inset, bar.top + sbi.xyThumbTop, bar.right - inset, bar.top + sbi.xyThumbBottom, col);
        else fill(bar.left + sbi.xyThumbTop, bar.top + inset, bar.left + sbi.xyThumbBottom, bar.bottom - inset, col);
        // The arrows at the two ends.
        const float a = (float)sbi.dxyLineButton, k = (float)thick * 0.18f;
        if (a > 2) {
            const float cx = (float)(bar.left + bar.right) / 2.0f, cy = (float)(bar.top + bar.bottom) / 2.0f;
            if (vertical) {
                const float y0 = (float)bar.top + a / 2.0f, y1 = (float)bar.bottom - a / 2.0f;
                L.triangle(cx - k, y0 + k * 0.6f, cx + k, y0 + k * 0.6f, cx, y0 - k * 0.6f, col);
                L.triangle(cx - k, y1 - k * 0.6f, cx + k, y1 - k * 0.6f, cx, y1 + k * 0.6f, col);
            } else {
                const float x0 = (float)bar.left + a / 2.0f, x1 = (float)bar.right - a / 2.0f;
                L.triangle(x0 + k * 0.6f, cy - k, x0 + k * 0.6f, cy + k, x0 - k * 0.6f, cy, col);
                L.triangle(x1 - k * 0.6f, cy - k, x1 - k * 0.6f, cy + k, x1 + k * 0.6f, cy, col);
            }
        }
    }
    L.popClip();
}

// The windows inside `parent`, those at the back first.
void children(Root& r, HWND parent, const RECT& clip, int depth) {
    if (depth > 16) return;
    std::vector<HWND> kids;  // (collected first: painting may change their order)
    for (HWND c = GetWindow(parent, GW_CHILD); c && kids.size() < 512; c = GetWindow(c, GW_HWNDNEXT)) kids.push_back(c);
    for (size_t i = kids.size(); i-- > 0;) {
        HWND c = kids[i];
        if (c == r.canvas || !IsWindow(c) || !(GetWindowLongPtrW(c, GWL_STYLE) & WS_VISIBLE)) continue;
        RECT wr;
        GetWindowRect(c, &wr);
        MapWindowPoints(nullptr, r.hwnd, (POINT*)&wr, 2);
        RECT vis;
        if (!IntersectRect(&vis, &wr, &clip)) continue;
        if (!ours(c)) {
            bridged(r, c, wr, vis);
            continue;
        }
        RECT cr;
        GetClientRect(c, &cr);
        POINT o = {0, 0};
        MapWindowPoints(c, r.hwnd, &o, 1);
        const RECT cl = {o.x, o.y, o.x + cr.right, o.y + cr.bottom};
        if (!EqualRect(&cl, &wr)) nonClient(r, c, wr, cl, vis);
        RECT cvis;
        if (!IntersectRect(&cvis, &cl, &clip)) continue;
        paintWindow(r, c, o.x, o.y, cvis);
        if (IsWindow(c)) children(r, c, cvis, depth + 1);
    }
}

bool caretPhase(const Root& r) {
    const UINT blink = GetCaretBlinkTime();
    if (blink == 0 || blink == INFINITE) return true;
    return ((GetTickCount64() - r.caretSince) / blink) % 2 == 0;
}

void caret(Root& r) {
    GUITHREADINFO gi = {};
    gi.cbSize = sizeof(gi);
    if (!GetGUIThreadInfo(GetCurrentThreadId(), &gi) || !gi.hwndCaret || GetAncestor(gi.hwndCaret, GA_ROOT) != r.hwnd) {
        r.caretWnd = nullptr;
        return;
    }
    if (gi.hwndCaret != r.caretWnd || !EqualRect(&gi.rcCaret, &r.caretAt)) {
        r.caretWnd = gi.hwndCaret;
        r.caretAt = gi.rcCaret;
        r.caretSince = GetTickCount64();
    }
    r.caretShown = caretPhase(r);
    if (!r.caretShown) return;
    RECT c = gi.rcCaret, in;
    GetClientRect(gi.hwndCaret, &in);
    MapWindowPoints(gi.hwndCaret, r.hwnd, (POINT*)&c, 2);
    MapWindowPoints(gi.hwndCaret, r.hwnd, (POINT*)&in, 2);
    r.list.pushClip(in);
    r.list.rect((float)c.left, (float)c.top, (float)std::max<LONG>(1, c.right - c.left), (float)(c.bottom - c.top), g_colors.caret);
    r.list.popClip();
}

void frame(Root& r) {
    if (r.inFrame || !r.target) return;
    r.asked = false;
    RedrawWindow(r.hwnd, nullptr, nullptr, RDW_NOINTERNALPAINT);
    ValidateRect(r.hwnd, nullptr);
    RECT rc;
    GetClientRect(r.hwnd, &rc);
    if (IsIconic(r.hwnd) || rc.right <= 0 || rc.bottom <= 0) return;
    if (rc.right != r.w || rc.bottom != r.h) {
        SetWindowPos(r.canvas, HWND_TOP, 0, 0, rc.right, rc.bottom, SWP_NOACTIVATE);
        gfx::resize(r.target, rc.right, rc.bottom);
        r.w = rc.right;
        r.h = rc.bottom;
    } else if (GetWindow(r.canvas, GW_HWNDPREV)) {  // a window was made since, or brought forward: the canvas stays over all
        SetWindowPos(r.canvas, HWND_TOP, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE);
    }
    const double began = nowMs();
    r.inFrame = true;
    r.again = false;
    r.list.clear();
    vg::frame(true);
    paintWindow(r, r.hwnd, 0, 0, rc);
    children(r, r.hwnd, rc, 0);
    caret(r);
    if (g_overlay) {
        r.list.pushClip(rc);
        HDC dc = vg::begin(&r.list, 0, 0);
        g_overlay(r.hwnd, dc);
        vg::end(dc);
        r.list.popClip();
    }
    r.inFrame = false;
    r.lastFrame = GetTickCount64();
    gfx::render(r.target, r.list, g_colors.back, false);
    vg::frame(false);
    r.drawnAt = nowMs();
    r.cost = r.drawnAt - began;
    if (r.again) ask(r);
}

// ---------------------------------------------------------------- the top-level windows

void detach(HWND top) {
    for (size_t i = 0; i < g_roots.size(); i++) {
        if (g_roots[i]->hwnd != top) continue;
        KillTimer(top, kSubclass);
        gfx::release(g_roots[i]->target);
        if (g_roots[i]->canvas && IsWindow(g_roots[i]->canvas)) DestroyWindow(g_roots[i]->canvas);
        g_roots.erase(g_roots.begin() + (ptrdiff_t)i);
        return;
    }
}

LRESULT CALLBACK rootProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp, UINT_PTR, DWORD_PTR) {
    Root* r = rootOf(hwnd);
    if (!r) return DefSubclassProc(hwnd, msg, wp, lp);
    switch (msg) {
    case WM_PAINT:
        if (vg::painting(hwnd)) break;  // the frame asking the window for its own part
        frame(*r);
        return 0;
    case WM_ERASEBKGND: return 1;
    case WM_SIZE: {
        const LRESULT res = DefSubclassProc(hwnd, msg, wp, lp);  // (the app lays the window out anew)
        r = rootOf(hwnd);
        if (r && wp != SIZE_MINIMIZED && IsWindowVisible(hwnd)) frame(*r);  // at once: the edge that is dragged shows the new size
        return res;
    }
    case WM_TIMER:
        if (wp == kSubclass) {
            if (!IsWindowVisible(hwnd) || IsIconic(hwnd)) return 0;
            DWORD pid = 0;
            GetWindowThreadProcessId(GetForegroundWindow(), &pid);
            const ULONGLONG every = pid == GetCurrentProcessId() ? kIdleMs : kAwayMs;
            if (GetTickCount64() - r->lastFrame >= every || (r->caretWnd && caretPhase(*r) != r->caretShown)) ask(*r);
            return 0;
        }
        break;
    case WM_DESTROY:  // (while the canvas still exists: the swap chain goes before its window)
        gfx::release(r->target);
        r->target = nullptr;
        break;
    case WM_NCDESTROY:
        RemoveWindowSubclass(hwnd, rootProc, kSubclass);
        detach(hwnd);
        break;
    default: break;
    }
    return DefSubclassProc(hwnd, msg, wp, lp);
}

Root* attach(HWND top) {
    if (!g_on || !top || !ours(top)) return nullptr;
    if (GetWindowLongPtrW(top, GWL_EXSTYLE) & WS_EX_LAYERED) return nullptr;  // (drawn with UpdateLayeredWindow: not through a swap chain)
    if (std::find(g_refused.begin(), g_refused.end(), top) != g_refused.end()) return nullptr;
    RECT rc;
    GetClientRect(top, &rc);
    const int w = std::max<LONG>(1, rc.right), h = std::max<LONG>(1, rc.bottom);
    HWND canvas = CreateWindowExW(WS_EX_NOPARENTNOTIFY, kCanvasClass, L"", WS_CHILD | WS_VISIBLE, 0, 0, w, h, top, nullptr, g_inst, nullptr);
    gfx::Target* t = canvas ? gfx::targetForWindow(canvas) : nullptr;
    if (!t) {
        if (canvas) DestroyWindow(canvas);
        g_refused.push_back(top);
        return nullptr;
    }
    g_roots.push_back(std::make_unique<Root>());
    Root* r = g_roots.back().get();
    r->hwnd = top;
    r->canvas = canvas;
    r->target = t;
    r->w = w;
    r->h = h;
    SetWindowSubclass(top, rootProc, kSubclass, 0);
    SetTimer(top, kSubclass, kTickMs, nullptr);
    ask(*r);
    return r;
}

// (For vgdi.) Is this window inside a top-level window that is drawn here?
bool drawn(HWND hwnd) {
    if (!g_on || !hwnd || GetWindowThreadProcessId(hwnd, nullptr) != GetCurrentThreadId()) return false;
    HWND top = GetAncestor(hwnd, GA_ROOT);
    if (!top) return false;
    return rootOf(top) || attach(top);
}

void stray(HWND hwnd) { request(hwnd); }

}  // namespace

bool start(std::wstring* err) {
    if (g_on) return true;
    if (!gfx::init(err)) return false;
    g_inst = GetModuleHandleW(nullptr);
    WNDCLASSEXW wc = {};
    wc.cbSize = sizeof(wc);
    wc.lpfnWndProc = canvasProc;
    wc.hInstance = g_inst;
    wc.lpszClassName = kCanvasClass;
    RegisterClassExW(&wc);
    g_on = true;
    vg::hooks(drawn, stray);
    return true;
}

void stop() {
    if (!g_on) return;
    vg::hooks(nullptr, nullptr);
    while (!g_roots.empty()) {
        const HWND top = g_roots.back()->hwnd;
        RemoveWindowSubclass(top, rootProc, kSubclass);
        detach(top);
    }
    g_on = false;
    vg::forget();
    gfx::shutdown();
}

bool on() { return g_on; }

void colors(const Colors& c) {
    g_colors = c;
    touch();
}

bool paint(const MSG& m) {
    if (!g_on || m.message != WM_PAINT || !m.hwnd) return false;
    const HWND top = GetAncestor(m.hwnd, GA_ROOT);
    Root* r = rootOf(top);
    if (!r) return false;
    if (m.hwnd != top) {
        // A window inside wants to be painted. Its paint code is not run for
        // that (nothing it drew would be seen): the frame runs it.
        ValidateRect(m.hwnd, nullptr);
        for (HWND w = m.hwnd; w && w != top; w = GetParent(w)) {  // a control of Windows (or a part of one): its picture is taken anew
            const auto it = g_bridges.find(w);
            if (it != g_bridges.end()) it->second.dirty = true;
        }
        if (m.hwnd == r->canvas) return true;
    }
    if (r->inFrame) r->again = true;
    else frame(*r);
    return true;
}

void touch(const MSG* handled) {
    if (handled) {
        if (handled->message == WM_PAINT) return;  // (a frame itself)
        if (handled->message == WM_TIMER && handled->wParam == kSubclass) return;  // (our own tick: it asks when it is time)
    }
    const double now = nowMs();
    for (size_t i = 0; i < g_roots.size(); i++) {
        Root& r = *g_roots[i];
        ask(r);
        // Not only when the messages have run out: while the mouse is dragged
        // there is always one more, and nothing would be seen to move. A frame
        // now if the last one is long enough ago, so that frames take at most
        // about a third of the time.
        if (r.inFrame || !r.target || !IsWindowVisible(r.hwnd)) continue;
        if (now - r.drawnAt >= std::max(8.0, 2.0 * r.cost)) frame(r);
    }
}

void request(HWND inside) {
    if (!g_on || !inside) return;
    if (Root* r = rootOf(GetAncestor(inside, GA_ROOT))) ask(*r);
}

void overlay(void (*draw)(HWND top, HDC dc)) { g_overlay = draw; }

HWND windowAt(POINT screen) {
    HWND w = WindowFromPoint(screen);
    for (auto& r : g_roots) {
        if (w != r->canvas) continue;
        HWND at = r->hwnd;
        for (int depth = 0; depth < 16; depth++) {
            HWND found = nullptr;
            for (HWND k = GetWindow(at, GW_CHILD); k && !found; k = GetWindow(k, GW_HWNDNEXT)) {
                if (k == r->canvas || !(GetWindowLongPtrW(k, GWL_STYLE) & WS_VISIBLE)) continue;
                RECT wr;
                GetWindowRect(k, &wr);
                if (PtInRect(&wr, screen)) found = k;
            }
            if (!found) break;
            at = found;
        }
        return at;
    }
    return w;
}

const gfx::DrawList* frameNow(HWND top) {
    Root* r = rootOf(top);
    if (!r) return nullptr;
    frame(*r);
    return &r->list;
}

}  // namespace dxui
