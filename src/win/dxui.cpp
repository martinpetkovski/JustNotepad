// Whole windows drawn by the DirectX renderer: see dxui.h.
#define VGDI_NO_RENAME
#include "dxui.h"

#include <commctrl.h>

#include <algorithm>
#include <cmath>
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

bool g_on = false;
HINSTANCE g_inst = nullptr;
Colors g_colors;
void (*g_overlay)(HWND, HDC) = nullptr;
bool (*g_moving)() = nullptr;  // something on screen moves by itself (see moving)
std::vector<std::unique_ptr<Root>> g_roots;
std::vector<HWND> g_refused;  // top-level windows that could not be given a swap chain: not tried again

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

void scrollBars(Root& r, HWND c, const RECT& wr, const RECT& cl, const RECT& vis, bool wholeFrame);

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

// Scroll bars, as current apps draw them: no arrows, no grooves; a thin
// rounded thumb on a quiet track, wider while the mouse is over the bar.
// They still work as Windows' own (the mouse on them is Windows' business);
// only how they look is ours. `wholeFrame`: the whole of the frame around the
// inside is covered (the app's own windows); otherwise only the bars (a
// control of Windows' with an outline of its own, shown as its picture).
void scrollBars(Root& r, HWND c, const RECT& wr, const RECT& cl, const RECT& vis, bool wholeFrame) {
    gfx::DrawList& L = r.list;
    L.pushClip(vis);
    auto fill = [&](LONG l, LONG t, LONG rr, LONG b, COLORREF col) {
        if (rr > l && b > t) L.rect((float)l, (float)t, (float)(rr - l), (float)(b - t), col);
    };
    if (wholeFrame) {
        fill(wr.left, wr.top, wr.right, cl.top, g_colors.track);
        fill(wr.left, cl.bottom, wr.right, wr.bottom, g_colors.track);
        fill(wr.left, cl.top, cl.left, cl.bottom, g_colors.track);
        fill(cl.right, cl.top, wr.right, cl.bottom, g_colors.track);
    }
    POINT mouse = {0, 0};
    GetCursorPos(&mouse);
    MapWindowPoints(nullptr, r.hwnd, &mouse, 1);
    const LONG ids[2] = {(LONG)OBJID_VSCROLL, (LONG)OBJID_HSCROLL};
    RECT bars[2] = {};
    bool shown[2] = {false, false};
    for (int i = 0; i < 2; i++) {
        SCROLLBARINFO sbi = {};
        sbi.cbSize = sizeof(sbi);
        if (!GetScrollBarInfo(c, ids[i], &sbi)) continue;
        if (sbi.rgstate[0] & (STATE_SYSTEM_INVISIBLE | STATE_SYSTEM_OFFSCREEN)) continue;
        RECT bar = sbi.rcScrollBar;
        MapWindowPoints(nullptr, r.hwnd, (POINT*)&bar, 2);
        bars[i] = bar;
        shown[i] = true;
        if (!wholeFrame) fill(bar.left, bar.top, bar.right, bar.bottom, g_colors.track);
        if ((sbi.rgstate[0] & STATE_SYSTEM_UNAVAILABLE) || sbi.xyThumbBottom <= sbi.xyThumbTop) continue;
        const bool vertical = i == 0;
        const float thick = (float)(vertical ? bar.right - bar.left : bar.bottom - bar.top);
        const bool over = PtInRect(&bar, mouse) != 0, held = (sbi.rgstate[3] & STATE_SYSTEM_PRESSED) != 0;
        // A thin rounded thumb: a quarter of the bar's width at rest, half of it while the mouse is over the bar.
        const float w = over || held ? std::max(3.0f, thick * 0.5f) : std::max(2.0f, thick * 0.25f);
        const COLORREF col = over || held ? g_colors.thumbHot : g_colors.thumb;
        // Exactly where Windows has the thumb (the mouse drags Windows' own:
        // drawn anywhere else it would not keep up with the mouse, and a press
        // on what looks like the thumb could land on the track or an arrow).
        const float span = (float)(vertical ? bar.bottom - bar.top : bar.right - bar.left);
        const float pad = std::max(1.0f, thick * 0.1f);
        float p0 = (float)sbi.xyThumbTop + pad, p1 = (float)sbi.xyThumbBottom - pad;
        if (p1 - p0 < w * 2) {  // never shorter than a round dot and a bit
            const float mid = ((float)sbi.xyThumbTop + (float)sbi.xyThumbBottom) / 2;
            p0 = std::max(0.0f, mid - w);
            p1 = std::min(span, p0 + w * 2);
        }
        const float rad = w / 2;
        if (vertical) {
            const float cx = (float)(bar.left + bar.right) / 2, y0 = (float)bar.top + p0, y1 = (float)bar.top + p1;
            L.rect(cx - rad, y0 + rad, w, std::max(0.0f, y1 - y0 - w), col);
            L.disc(cx, y0 + rad, rad, col);
            L.disc(cx, y1 - rad, rad, col);
        } else {
            const float cy = (float)(bar.top + bar.bottom) / 2, x0 = (float)bar.left + p0, x1 = (float)bar.left + p1;
            L.rect(x0 + rad, cy - rad, std::max(0.0f, x1 - x0 - w), w, col);
            L.disc(x0 + rad, cy, rad, col);
            L.disc(x1 - rad, cy, rad, col);
        }
    }
    if (!wholeFrame && shown[0] && shown[1])  // the square where the two bars meet
        fill(bars[0].left, bars[1].top, bars[0].right, bars[1].bottom, g_colors.track);
    L.popClip();
}

void nonClient(Root& r, HWND c, const RECT& wr, const RECT& cl, const RECT& vis) { scrollBars(r, c, wr, cl, vis, true); }

// Shadows inside the edges past which a window's content goes on (it can be
// scrolled that way): a soft band at the top when it is scrolled down, at
// the bottom when there is more below, and the same at the sides.
void insetShadows(Root& r, HWND c, const RECT& cl, const RECT& vis) {
    if (g_colors.insetAlpha <= 0.0f) return;
    const LONG st = GetWindowLongW(c, GWL_STYLE);
    if (!(st & (WS_VSCROLL | WS_HSCROLL))) return;
    RECT in;
    if (!IntersectRect(&in, &cl, &vis)) return;
    const int dpi = (int)GetDpiForWindow(c);
    // Wide and soft: it reaches 24 px in, strongest on the very edge pixel and
    // fading off like light (exponentially), so there is no line where it ends.
    const int depth = std::max(8, MulDiv(24, dpi ? dpi : 96, 96));
    gfx::DrawList& L = r.list;
    L.pushClip(in);
    // A band `depth` deep inside one edge, darkest at the edge.
    auto band = [&](int edge) {  // 0 top, 1 bottom, 2 left, 3 right
        const float tail = std::exp(-4.0f);
        for (int k = 0; k < depth; k++) {
            const float t = ((float)k + 0.5f) / (float)depth;
            const float a = g_colors.insetAlpha * (std::exp(-4.0f * t) - tail) / (1.0f - tail);
            switch (edge) {
            case 0: L.rect((float)cl.left, (float)(cl.top + k), (float)(cl.right - cl.left), 1.0f, g_colors.inset, a); break;
            case 1: L.rect((float)cl.left, (float)(cl.bottom - 1 - k), (float)(cl.right - cl.left), 1.0f, g_colors.inset, a); break;
            case 2: L.rect((float)(cl.left + k), (float)cl.top, 1.0f, (float)(cl.bottom - cl.top), g_colors.inset, a); break;
            default: L.rect((float)(cl.right - 1 - k), (float)cl.top, 1.0f, (float)(cl.bottom - cl.top), g_colors.inset, a); break;
            }
        }
    };
    const int bars[2] = {SB_VERT, SB_HORZ};
    const LONG flags[2] = {WS_VSCROLL, WS_HSCROLL};
    for (int i = 0; i < 2; i++) {
        if (!(st & flags[i])) continue;
        SCROLLINFO si = {sizeof(si), SIF_ALL};
        if (!GetScrollInfo(c, bars[i], &si) || si.nPage == 0 || si.nMax - si.nMin + 1 <= (int)si.nPage) continue;
        if (si.nPos > si.nMin) band(i == 0 ? 0 : 2);
        if (si.nPos + (int)si.nPage <= si.nMax) band(i == 0 ? 1 : 3);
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
        if (!ours(c)) continue;  // (a window that is not the app's: there are none, nothing of Windows' is drawn)
        RECT cr;
        GetClientRect(c, &cr);
        POINT o = {0, 0};
        MapWindowPoints(c, r.hwnd, &o, 1);
        const RECT cl = {o.x, o.y, o.x + cr.right, o.y + cr.bottom};
        if (!EqualRect(&cl, &wr)) nonClient(r, c, wr, cl, vis);
        RECT cvis;
        if (!IntersectRect(&cvis, &cl, &clip)) continue;
        paintWindow(r, c, o.x, o.y, cvis);
        if (IsWindow(c)) insetShadows(r, c, cl, cvis);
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
            if (GetTickCount64() - r->lastFrame >= every || (r->caretWnd && caretPhase(*r) != r->caretShown) ||
                (g_moving && g_moving()))
                ask(*r);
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

bool drawNow(HWND top) {
    if (!g_on || !top) return false;
    Root* r = rootOf(top);
    if (!r) r = attach(top);
    if (!r) return false;
    frame(*r);
    return true;
}

void leaveAlone(HWND top, bool on) {
    g_refused.erase(std::remove(g_refused.begin(), g_refused.end(), top), g_refused.end());
    if (on) g_refused.push_back(top);
}

// Dragging a scroll bar's thumb runs a loop of Windows' own, which the app's
// message loop never sees: no frame would follow the scrolling but the slow
// tick. Every scroll a window handles (WM_VSCROLL, WM_HSCROLL, the wheel) is
// caught here and followed by a frame, as often as frames can be drawn.
HHOOK g_scrollHook = nullptr;
LRESULT CALLBACK scrollHook(int code, WPARAM wp, LPARAM lp) {
    if (code == HC_ACTION && g_on) {
        const CWPRETSTRUCT* m = (const CWPRETSTRUCT*)lp;
        if (m->message == WM_VSCROLL || m->message == WM_HSCROLL || m->message == WM_MOUSEWHEEL || m->message == WM_MOUSEHWHEEL) {
            if (Root* r = rootOf(GetAncestor(m->hwnd, GA_ROOT))) {
                if (!r->inFrame && r->target && nowMs() - r->drawnAt >= std::max(8.0, 2.0 * r->cost)) frame(*r);
                else ask(*r);
            }
        }
    }
    return CallNextHookEx(g_scrollHook, code, wp, lp);
}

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
    if (!g_scrollHook) g_scrollHook = SetWindowsHookExW(WH_CALLWNDPROCRET, scrollHook, nullptr, GetCurrentThreadId());
    return true;
}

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

void moving(bool (*anything)()) { g_moving = anything; }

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

}  // namespace dxui
