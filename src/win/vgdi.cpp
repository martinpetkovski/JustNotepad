// GDI drawn by the DirectX renderer: see vgdi.h.
#define VGDI_NO_RENAME
#include "vgdi.h"

#include <math.h>
#include <string.h>

#include <algorithm>
#include <string>
#include <unordered_map>
#include <vector>

namespace vg {

// A virtual device context: where it draws, and what GDI keeps in one.
struct Dc {
    gfx::DrawList* list = nullptr;  // null: it only measures
    gfx::DrawList own;              // a memory DC draws here; BitBlt puts it where it belongs
    bool memory = false;
    int ox = 0, oy = 0;
    COLORREF text = RGB(0, 0, 0), bk = RGB(255, 255, 255);
    int bkMode = OPAQUE;
    HFONT font = nullptr;
    HPEN pen = nullptr;
    HBRUSH brush = nullptr;
    HBITMAP bitmap = nullptr;
    POINT at = {0, 0};
    int clips = 0;  // pushed by IntersectClipRect, taken off by SelectClipRgn(null) and at the end
    bool copied = false;  // a memory DC that was copied from: what is drawn on it next starts it anew
    bool stray = false;   // made by BeginPaint outside a frame; EndPaint ends it
};

namespace {

std::vector<Dc*> g_dcs;  // the ones in use: a handful at a time
Dc g_measure;
std::unordered_map<HFONT, gfx::Font*> g_fonts;
std::unordered_map<ULONG_PTR, int> g_icons;  // icon (and the size it is drawn at) -> picture in the atlas

Dc* find(HDC h) {
    if (!h) return nullptr;
    if ((HDC)&g_measure == h) return &g_measure;
    for (Dc* d : g_dcs)
        if ((HDC)d == h) return d;
    return nullptr;
}

COLORREF brushColor(HBRUSH b, bool* none) {
    *none = false;
    if ((ULONG_PTR)b <= 64) return GetSysColor((int)(ULONG_PTR)b - 1);  // (HBRUSH)(COLOR_... + 1)
    LOGBRUSH lb = {};
    if (!b || !GetObjectW(b, sizeof(lb), &lb) || lb.lbStyle == BS_NULL) {
        *none = true;
        return 0;
    }
    return lb.lbColor;
}

COLORREF penColor(HPEN p, float* width, bool* none) {
    *none = false;
    *width = 1;
    LOGPEN lp = {};
    if (!p || !GetObjectW(p, sizeof(lp), &lp) || lp.lopnStyle == PS_NULL) {
        *none = true;
        return 0;
    }
    *width = (float)std::max<LONG>(1, lp.lopnWidth.x);
    return lp.lopnColor;
}

// Where a device context's drawing goes (null: nowhere). A memory DC keeps
// what was drawn on it for as long as it is only copied from (a picture kept
// for later); the first drawing after a copy is the start of a new picture.
gfx::DrawList* out(Dc* d) {
    if (d->memory && d->copied) {
        d->copied = false;
        if (d->own.clips.empty()) {
            d->own.clear();
            d->clips = 0;
        }
    }
    return d->list;
}

// Pictures taken of bitmaps and of real device contexts that were copied onto
// a virtual one. Each copy gets a picture of its own (the same bitmap may be
// copied twice in a frame with other pixels in it: the minimaps of two files),
// from a row of them that is started over with every frame.
std::vector<gfx::Sheet*> g_shots;
size_t g_shotsUsed = 0;
bool g_building = false;

// Which way up each DIB section made here is (true: its first row is the top
// one). Windows does not say afterwards: the height it reports is positive
// either way.
std::unordered_map<HBITMAP, bool> g_dibTopDown;

gfx::Sheet* shot() {
    if (g_shotsUsed == g_shots.size()) g_shots.push_back(gfx::sheetMake());
    return g_shots[g_shotsUsed++];
}

// The pixels of a DIB section of 32 bits a pixel, as they are now. Null for any other bitmap.
gfx::Sheet* sheetOfDib(HBITMAP b) {
    DIBSECTION ds = {};
    if (!b || GetObjectW(b, sizeof(ds), &ds) != sizeof(ds) || !ds.dsBm.bmBits || ds.dsBm.bmBitsPixel != 32) return nullptr;
    const int w = ds.dsBm.bmWidth, h = ds.dsBm.bmHeight;
    if (w <= 0 || h <= 0) return nullptr;
    gfx::Sheet* s = shot();
    const auto known = g_dibTopDown.find(b);
    const bool topDown = known != g_dibTopDown.end() ? known->second : ds.dsBmih.biHeight < 0;
    if (topDown) {
        gfx::sheetSet(s, (const unsigned char*)ds.dsBm.bmBits, w, h);
    } else {  // rows from the bottom: turned over
        std::vector<unsigned char> px((size_t)w * (size_t)h * 4);
        const unsigned char* from = (const unsigned char*)ds.dsBm.bmBits;
        for (int y = 0; y < h; y++) memcpy(px.data() + (size_t)y * w * 4, from + (size_t)(h - 1 - y) * w * 4, (size_t)w * 4);
        gfx::sheetSet(s, px.data(), w, h);
    }
    return s;
}

// A part of what a real device context shows, as it is now.
gfx::Sheet* sheetOfDc(HDC src, int sx, int sy, int w, int h) {
    if (w <= 0 || h <= 0 || w > 16384 || h > 16384) return nullptr;
    BITMAPINFO bi = {};
    bi.bmiHeader.biSize = sizeof(bi.bmiHeader);
    bi.bmiHeader.biWidth = w;
    bi.bmiHeader.biHeight = -h;
    bi.bmiHeader.biPlanes = 1;
    bi.bmiHeader.biBitCount = 32;
    bi.bmiHeader.biCompression = BI_RGB;
    void* bits = nullptr;
    HBITMAP bmp = CreateDIBSection(nullptr, &bi, DIB_RGB_COLORS, &bits, nullptr, 0);
    if (!bmp || !bits) return nullptr;
    HDC mem = CreateCompatibleDC(nullptr);
    HGDIOBJ old = SelectObject(mem, bmp);
    BitBlt(mem, 0, 0, w, h, src, sx, sy, SRCCOPY);
    GdiFlush();
    gfx::Sheet* s = shot();
    gfx::sheetSet(s, (const unsigned char*)bits, w, h);
    SelectObject(mem, old);
    DeleteDC(mem);
    DeleteObject(bmp);
    return s;
}

gfx::Font* fontIn(Dc* d) { return fontOf(d->font ? d->font : (HFONT)GetStockObject(DEFAULT_GUI_FONT)); }

void fill(Dc* d, int l, int t, int r, int b, COLORREF c) {
    if (d->list && r > l && b > t) out(d)->rect((float)(d->ox + l), (float)(d->oy + t), (float)(r - l), (float)(b - t), c);
}

float widthOf(gfx::Font* f, const wchar_t* s, size_t n) { return gfx::textWidth(f, s, n); }

// "&File" as DrawText shows it: the text without the marks, and which character is underlined (-1: none).
std::wstring withoutPrefix(const wchar_t* s, size_t n, int* underlined) {
    std::wstring out;
    *underlined = -1;
    for (size_t i = 0; i < n; i++) {
        if (s[i] == L'&' && i + 1 < n) {
            if (s[i + 1] != L'&') *underlined = (int)out.size();
            out += s[++i];
            continue;
        }
        if (s[i] != L'&') out += s[i];
    }
    return out;
}

// A line cut short to fit `maxW`: at its end, or in the middle of a path so that the file's name stays.
std::wstring shortened(gfx::Font* f, const std::wstring& s, float maxW, bool path) {
    if (widthOf(f, s.c_str(), s.size()) <= maxW) return s;
    const wchar_t dots = 0x2026;
    const float dw = widthOf(f, &dots, 1);
    std::wstring tail;
    if (path) {
        const size_t cut = s.find_last_of(L"\\/");
        if (cut != std::wstring::npos && cut > 0) tail = s.substr(cut);
        if (dw + widthOf(f, tail.c_str(), tail.size()) > maxW) tail.clear();  // not even the name fits: cut at the end
    }
    const std::wstring head = s.substr(0, s.size() - tail.size());
    const float room = maxW - dw - widthOf(f, tail.c_str(), tail.size());
    size_t n = 0;
    float w = 0;
    while (n < head.size()) {
        const float cw = widthOf(f, head.c_str() + n, 1);
        if (w + cw > room) break;
        w += cw;
        n++;
    }
    return head.substr(0, n) + dots + tail;
}

// The lines of a text for DrawText: at line breaks, and (wrap) where a line would be wider than `maxW`.
std::vector<std::wstring> linesOf(gfx::Font* f, const std::wstring& s, bool wrap, float maxW) {
    std::vector<std::wstring> out;
    size_t pos = 0;
    for (;;) {
        size_t e = s.find(L'\n', pos);
        std::wstring line = s.substr(pos, e == std::wstring::npos ? std::wstring::npos : e - pos);
        if (!line.empty() && line.back() == L'\r') line.pop_back();
        while (wrap && maxW > 0 && widthOf(f, line.c_str(), line.size()) > maxW) {
            // The longest start that fits, back to the last space in it.
            size_t n = 0, space = 0;
            float w = 0;
            while (n < line.size()) {
                const float cw = widthOf(f, line.c_str() + n, 1);
                if (w + cw > maxW && n > 0) break;
                w += cw;
                if (line[n] == L' ') space = n;
                n++;
            }
            if (n >= line.size()) break;
            const size_t cut = space > 0 ? space : n;
            out.push_back(line.substr(0, cut));
            line = line.substr(space > 0 ? cut + 1 : cut);
        }
        out.push_back(line);
        if (e == std::wstring::npos) break;
        pos = e + 1;
    }
    return out;
}

int pictureOf(HICON icon, int size) {
    const ULONG_PTR key = (ULONG_PTR)icon * 131 + (ULONG_PTR)size;
    const auto it = g_icons.find(key);
    if (it != g_icons.end()) return it->second;
    const int id = gfx::addIcon(icon, size);
    g_icons.emplace(key, id);
    return id;
}

}  // namespace

HDC begin(gfx::DrawList* list, int ox, int oy) {
    Dc* d = new Dc;
    d->list = list;
    d->ox = ox;
    d->oy = oy;
    g_dcs.push_back(d);
    return (HDC)d;
}

void end(HDC dc) {
    Dc* d = find(dc);
    if (!d || d == &g_measure) return;
    while (d->list && d->clips > 0) {
        out(d)->popClip();
        d->clips--;
    }
    g_dcs.erase(std::remove(g_dcs.begin(), g_dcs.end(), d), g_dcs.end());
    delete d;
}

HDC measuring() { return (HDC)&g_measure; }

bool isVirtual(HDC dc) { return find(dc) != nullptr; }

gfx::DrawList* target(HDC dc, int* ox, int* oy) {
    Dc* d = find(dc);
    if (!d || !d->list) return nullptr;
    if (ox) *ox = d->ox;
    if (oy) *oy = d->oy;
    return out(d);
}

gfx::Font* fontOf(HFONT f) {
    const auto it = g_fonts.find(f);
    if (it != g_fonts.end()) return it->second;
    gfx::Font* made = nullptr;
    LOGFONTW lf = {};
    if (f && GetObjectW(f, sizeof(lf), &lf)) {
        // A negative height is the size of the letters; a positive one is the line, which is about a fifth more.
        float px = lf.lfHeight < 0 ? (float)-lf.lfHeight : lf.lfHeight > 0 ? floorf((float)lf.lfHeight * 0.83f + 0.5f) : 12.0f;
        made = gfx::font(lf.lfFaceName, std::max(1.0f, px), lf.lfWeight > 0 ? (int)lf.lfWeight : 400, lf.lfItalic != 0);
    }
    if (made) g_fonts.emplace(f, made);
    return made;
}

void forget() {
    g_fonts.clear();
    g_icons.clear();
}

namespace {
bool (*g_drawn)(HWND) = nullptr;
void (*g_stray)(HWND) = nullptr;
HWND g_paintWnd = nullptr;
HDC g_paintDc = nullptr;
gfx::DrawList g_scratch;  // where painting outside a frame goes: nowhere
int g_strays = 0;         // how many device contexts draw there now
size_t g_strayShots = 0;  // the pictures taken before the first of them began
}  // namespace

void frame(bool building) {
    g_building = building;
    if (building) g_shotsUsed = 0;
}

void hooks(bool (*drawn)(HWND), void (*stray)(HWND)) {
    g_drawn = drawn;
    g_stray = stray;
}

bool painting(HWND hwnd) { return g_paintDc && hwnd == g_paintWnd; }

void paintWith(HWND hwnd, HDC dc) {
    g_paintWnd = dc ? hwnd : nullptr;
    g_paintDc = dc;
}

}  // namespace vg

using vg::Dc;

HDC vCreateCompatibleDC(HDC dc) {
    Dc* src = vg::find(dc);
    if (!src) return CreateCompatibleDC(dc);
    Dc* d = new Dc;
    d->memory = true;
    d->list = &d->own;  // (also when it is made from one that only measures: what is drawn on it may be copied to a frame later)
    vg::g_dcs.push_back(d);
    return (HDC)d;
}

BOOL vDeleteDC(HDC dc) {
    Dc* d = vg::find(dc);
    if (!d) return DeleteDC(dc);
    if (d == &vg::g_measure) return TRUE;
    vg::g_dcs.erase(std::remove(vg::g_dcs.begin(), vg::g_dcs.end(), d), vg::g_dcs.end());
    delete d;
    return TRUE;
}

HBITMAP vCreateCompatibleBitmap(HDC dc, int w, int h) {
    if (!vg::find(dc)) return CreateCompatibleBitmap(dc, w, h);
    return CreateBitmap(1, 1, 1, 1, nullptr);  // something to select and delete; nothing is drawn into it
}

// (A real bitmap either way: its pixels are written straight into memory. Windows only cannot be given a virtual DC.)
HBITMAP vCreateDIBSection(HDC dc, const BITMAPINFO* bi, UINT usage, void** bits, HANDLE section, DWORD offset) {
    HBITMAP b = CreateDIBSection(vg::find(dc) ? nullptr : dc, bi, usage, bits, section, offset);
    if (b && bi) vg::g_dibTopDown[b] = bi->bmiHeader.biHeight < 0;
    return b;
}

HGDIOBJ vSelectObject(HDC dc, HGDIOBJ obj) {
    Dc* d = vg::find(dc);
    if (!d) return SelectObject(dc, obj);
    HGDIOBJ old = nullptr;
    switch (GetObjectType(obj)) {
    case OBJ_FONT:
        old = d->font ? (HGDIOBJ)d->font : GetStockObject(DEFAULT_GUI_FONT);
        d->font = (HFONT)obj;
        break;
    case OBJ_PEN:
    case OBJ_EXTPEN:
        old = d->pen ? (HGDIOBJ)d->pen : GetStockObject(BLACK_PEN);
        d->pen = (HPEN)obj;
        break;
    case OBJ_BRUSH:
        old = d->brush ? (HGDIOBJ)d->brush : GetStockObject(WHITE_BRUSH);
        d->brush = (HBRUSH)obj;
        break;
    case OBJ_BITMAP: {
        static HBITMAP first = CreateBitmap(1, 1, 1, 1, nullptr);  // what a new memory DC has in it
        old = d->bitmap ? (HGDIOBJ)d->bitmap : (HGDIOBJ)first;
        d->bitmap = (HBITMAP)obj;
        break;
    }
    default: break;
    }
    return old;
}

BOOL vDeleteObject(HGDIOBJ obj) {
    const DWORD type = obj ? GetObjectType(obj) : 0;
    if (type == OBJ_FONT) vg::g_fonts.erase((HFONT)obj);  // (its handle may name another font later)
    if (type == OBJ_BITMAP) vg::g_dibTopDown.erase((HBITMAP)obj);
    return DeleteObject(obj);
}

COLORREF vGetTextColor(HDC dc) {
    vg::Dc* d = vg::find(dc);
    return d ? d->text : GetTextColor(dc);
}

COLORREF vSetTextColor(HDC dc, COLORREF c) {
    Dc* d = vg::find(dc);
    if (!d) return SetTextColor(dc, c);
    const COLORREF old = d->text;
    d->text = c;
    return old;
}

COLORREF vSetBkColor(HDC dc, COLORREF c) {
    Dc* d = vg::find(dc);
    if (!d) return SetBkColor(dc, c);
    const COLORREF old = d->bk;
    d->bk = c;
    return old;
}

int vSetBkMode(HDC dc, int mode) {
    Dc* d = vg::find(dc);
    if (!d) return SetBkMode(dc, mode);
    const int old = d->bkMode;
    d->bkMode = mode;
    return old;
}

BOOL vExtTextOutW(HDC dc, int x, int y, UINT options, const RECT* r, LPCWSTR s, UINT n, const INT* dx) {
    Dc* d = vg::find(dc);
    if (!d) return ExtTextOutW(dc, x, y, options, r, s, n, dx);
    if (!d->list) return TRUE;
    if ((options & ETO_OPAQUE) && r) vg::fill(d, r->left, r->top, r->right, r->bottom, d->bk);
    if (!s || n == 0) return TRUE;
    gfx::Font* f = vg::fontIn(d);
    if (!f) return TRUE;
    const bool clip = (options & ETO_CLIPPED) && r;
    if (clip) {
        const RECT c = {d->ox + r->left, d->oy + r->top, d->ox + r->right, d->oy + r->bottom};
        vg::out(d)->pushClip(c);
    }
    if (d->bkMode == OPAQUE && !(options & ETO_OPAQUE)) {  // GDI fills behind the letters
        float w = 0;
        if (dx) {
            for (UINT i = 0; i < n; i++) w += (float)dx[i];
        } else {
            w = vg::widthOf(f, s, n);
        }
        vg::fill(d, x, y, x + (int)w, y + (int)(gfx::ascent(f) + gfx::descent(f)), d->bk);
    }
    if (dx) vg::out(d)->textDx(f, (float)(d->ox + x), (float)(d->oy + y), s, n, dx, d->text);
    else vg::out(d)->text(f, (float)(d->ox + x), (float)(d->oy + y), s, n, d->text);
    if (clip) vg::out(d)->popClip();
    return TRUE;
}

BOOL vTextOutW(HDC dc, int x, int y, LPCWSTR s, int n) {
    if (!vg::find(dc)) return TextOutW(dc, x, y, s, n);
    return vExtTextOutW(dc, x, y, 0, nullptr, s, (UINT)std::max(n, 0), nullptr);
}

BOOL vGetTextExtentPoint32W(HDC dc, LPCWSTR s, int n, LPSIZE size) {
    Dc* d = vg::find(dc);
    if (!d) return GetTextExtentPoint32W(dc, s, n, size);
    gfx::Font* f = vg::fontIn(d);
    if (!f || !size) return FALSE;
    size->cx = (LONG)vg::widthOf(f, s, (size_t)std::max(n, 0));
    size->cy = (LONG)(gfx::ascent(f) + gfx::descent(f));
    return TRUE;
}

BOOL vGetTextMetricsW(HDC dc, LPTEXTMETRICW tm) {
    Dc* d = vg::find(dc);
    if (!d) return GetTextMetricsW(dc, tm);
    gfx::Font* f = vg::fontIn(d);
    if (!f || !tm) return FALSE;
    memset(tm, 0, sizeof(*tm));
    tm->tmAscent = (LONG)gfx::ascent(f);
    tm->tmDescent = (LONG)gfx::descent(f);
    tm->tmHeight = tm->tmAscent + tm->tmDescent;
    tm->tmExternalLeading = (LONG)std::max(0.0f, gfx::lineHeight(f) - gfx::ascent(f) - gfx::descent(f));
    tm->tmAveCharWidth = (LONG)vg::widthOf(f, L"x", 1);
    tm->tmMaxCharWidth = (LONG)vg::widthOf(f, L"W", 1);
    tm->tmWeight = FW_NORMAL;
    return TRUE;
}

int vDrawTextW(HDC dc, LPCWSTR s, int n, LPRECT r, UINT flags) {
    Dc* d = vg::find(dc);
    if (!d) return DrawTextW(dc, s, n, r, flags);
    gfx::Font* f = vg::fontIn(d);
    if (!f || !s || !r) return 0;
    const size_t len = n < 0 ? wcslen(s) : (size_t)n;
    const int lineH = (int)(gfx::ascent(f) + gfx::descent(f));
    int underlined = -1;
    std::wstring text = (flags & DT_NOPREFIX) ? std::wstring(s, len) : vg::withoutPrefix(s, len, &underlined);
    if (flags & DT_EXPANDTABS)
        for (size_t i = 0; i < text.size(); i++)
            if (text[i] == L'\t') text.replace(i, 1, L"        ");
    const float boxW = (float)(r->right - r->left);
    std::vector<std::wstring> lines;
    if (flags & DT_SINGLELINE) {
        for (wchar_t& ch : text)
            if (ch == L'\n' || ch == L'\r') ch = L' ';
        lines.push_back(text);
    } else {
        lines = vg::linesOf(f, text, (flags & DT_WORDBREAK) != 0, boxW);
    }
    float widest = 0;
    for (const std::wstring& l : lines) widest = std::max(widest, vg::widthOf(f, l.c_str(), l.size()));
    const int height = lineH * (int)lines.size();
    if (flags & DT_CALCRECT) {
        if (!(flags & DT_WORDBREAK) || widest > boxW || lines.size() == 1) r->right = r->left + (LONG)ceilf(widest);
        r->bottom = r->top + height;
        return height;
    }
    if (!d->list) return height;
    const bool clip = !(flags & DT_NOCLIP);
    if (clip) {
        const RECT c = {d->ox + r->left, d->oy + r->top, d->ox + r->right, d->oy + r->bottom};
        vg::out(d)->pushClip(c);
    }
    int y = r->top;
    if (flags & DT_VCENTER) y = r->top + ((int)(r->bottom - r->top) - height) / 2;
    else if (flags & DT_BOTTOM) y = r->bottom - height;
    for (std::wstring l : lines) {
        if (flags & (DT_END_ELLIPSIS | DT_PATH_ELLIPSIS)) l = vg::shortened(f, l, boxW, (flags & DT_PATH_ELLIPSIS) != 0);
        const float w = vg::widthOf(f, l.c_str(), l.size());
        float x = (float)r->left;
        if (flags & DT_CENTER) x = (float)r->left + floorf((boxW - w) / 2);
        else if (flags & DT_RIGHT) x = (float)r->right - w;
        if (d->bkMode == OPAQUE) vg::fill(d, (int)x, y, (int)(x + w), y + lineH, d->bk);
        vg::out(d)->text(f, (float)d->ox + x, (float)(d->oy + y), l, d->text);
        if (underlined >= 0 && underlined < (int)l.size() && !(flags & DT_HIDEPREFIX) && lines.size() == 1) {
            const float ux = x + vg::widthOf(f, l.c_str(), (size_t)underlined), uw = vg::widthOf(f, l.c_str() + underlined, 1);
            vg::out(d)->rect((float)d->ox + ux, (float)(d->oy + y) + gfx::ascent(f) + 1, uw, 1, d->text);
        }
        y += lineH;
    }
    if (clip) vg::out(d)->popClip();
    return height;
}

int vFillRect(HDC dc, const RECT* r, HBRUSH b) {
    Dc* d = vg::find(dc);
    if (!d) return FillRect(dc, r, b);
    bool none = false;
    const COLORREF c = vg::brushColor(b, &none);
    if (!none && r) vg::fill(d, r->left, r->top, r->right, r->bottom, c);
    return 1;
}

int vFrameRect(HDC dc, const RECT* r, HBRUSH b) {
    Dc* d = vg::find(dc);
    if (!d) return FrameRect(dc, r, b);
    bool none = false;
    const COLORREF c = vg::brushColor(b, &none);
    if (none || !r) return 1;
    vg::fill(d, r->left, r->top, r->right, r->top + 1, c);
    vg::fill(d, r->left, r->bottom - 1, r->right, r->bottom, c);
    vg::fill(d, r->left, r->top, r->left + 1, r->bottom, c);
    vg::fill(d, r->right - 1, r->top, r->right, r->bottom, c);
    return 1;
}

BOOL vRectangle(HDC dc, int l, int t, int r, int b) {
    Dc* d = vg::find(dc);
    if (!d) return Rectangle(dc, l, t, r, b);
    bool noBrush = false, noPen = false;
    float pw = 1;
    const COLORREF bc = vg::brushColor(d->brush ? d->brush : (HBRUSH)GetStockObject(WHITE_BRUSH), &noBrush);
    const COLORREF pc = vg::penColor(d->pen ? d->pen : (HPEN)GetStockObject(BLACK_PEN), &pw, &noPen);
    if (!noBrush) vg::fill(d, l, t, r, b, bc);
    if (!noPen) {
        const int w = (int)pw;
        vg::fill(d, l, t, r, t + w, pc);
        vg::fill(d, l, b - w, r, b, pc);
        vg::fill(d, l, t, l + w, b, pc);
        vg::fill(d, r - w, t, r, b, pc);
    }
    return TRUE;
}

BOOL vEllipse(HDC dc, int l, int t, int r, int b) {
    Dc* d = vg::find(dc);
    if (!d) return Ellipse(dc, l, t, r, b);
    if (!d->list) return TRUE;
    bool noBrush = false, noPen = false;
    float pw = 1;
    const COLORREF bc = vg::brushColor(d->brush ? d->brush : (HBRUSH)GetStockObject(WHITE_BRUSH), &noBrush);
    const COLORREF pc = vg::penColor(d->pen ? d->pen : (HPEN)GetStockObject(BLACK_PEN), &pw, &noPen);
    // (Circles: GDI's box has the last column and row outside.)
    const float cx = (float)d->ox + (float)(l + r - 1) / 2.0f + 0.5f, cy = (float)d->oy + (float)(t + b - 1) / 2.0f + 0.5f;
    const float rad = (float)std::min(r - l, b - t) / 2.0f;
    if (!noBrush) vg::out(d)->disc(cx, cy, rad, bc);
    if (!noPen) vg::out(d)->ring(cx, cy, rad, pw, pc);
    return TRUE;
}

BOOL vMoveToEx(HDC dc, int x, int y, LPPOINT old) {
    Dc* d = vg::find(dc);
    if (!d) return MoveToEx(dc, x, y, old);
    if (old) *old = d->at;
    d->at = {x, y};
    return TRUE;
}

BOOL vLineTo(HDC dc, int x, int y) {
    Dc* d = vg::find(dc);
    if (!d) return LineTo(dc, x, y);
    bool none = false;
    float pw = 1;
    const COLORREF c = vg::penColor(d->pen ? d->pen : (HPEN)GetStockObject(BLACK_PEN), &pw, &none);
    if (d->list && !none) {
        const POINT a = d->at;
        if (a.x == x || a.y == y) {  // straight: whole pixels, as GDI (the end point is not drawn)
            const int w = (int)pw, back = w / 2;
            if (a.y == y) vg::fill(d, std::min<int>(a.x, x), y - back, std::max<int>(a.x, x), y - back + w, c);
            else vg::fill(d, x - back, std::min<int>(a.y, y), x - back + w, std::max<int>(a.y, y), c);
        } else {
            vg::out(d)->line((float)(d->ox + a.x) + 0.5f, (float)(d->oy + a.y) + 0.5f, (float)(d->ox + x) + 0.5f, (float)(d->oy + y) + 0.5f, pw, c);
        }
    }
    d->at = {x, y};
    return TRUE;
}

BOOL vBitBlt(HDC dst, int x, int y, int w, int h, HDC src, int sx, int sy, DWORD rop) {
    Dc* to = vg::find(dst);
    Dc* from = vg::find(src);
    if (!to && !from) return BitBlt(dst, x, y, w, h, src, sx, sy, rop);
    if (!to || !to->list) return TRUE;  // (onto a real one from a virtual one: there are no pixels to copy)
    gfx::DrawList* list = vg::out(to);
    // What is copied goes where the copy puts it, and no further than the copy's rectangle.
    const RECT c = {to->ox + x, to->oy + y, to->ox + x + w, to->oy + y + h};
    list->pushClip(c);
    if (!from) {  // from a real device context: its pixels, as a picture
        if (gfx::Sheet* s = vg::sheetOfDc(src, sx, sy, w, h)) list->sheet(s, (float)(to->ox + x), (float)(to->oy + y));
    } else if (from->memory) {
        // Pixels written straight into the memory DC's bitmap come first; what was drawn on it is over them.
        if (gfx::Sheet* s = vg::sheetOfDib(from->bitmap)) list->sheet(s, (float)(to->ox + x - sx), (float)(to->oy + y - sy));
        list->append(from->own, (float)(to->ox + x - sx), (float)(to->oy + y - sy));
        from->copied = true;
    }
    list->popClip();
    return TRUE;
}

int vIntersectClipRect(HDC dc, int l, int t, int r, int b) {
    Dc* d = vg::find(dc);
    if (!d) return IntersectClipRect(dc, l, t, r, b);
    if (d->list) {
        const RECT c = {d->ox + l, d->oy + t, d->ox + r, d->oy + b};
        vg::out(d)->pushClip(c);
        d->clips++;
    }
    return SIMPLEREGION;
}

int vExcludeClipRect(HDC dc, int l, int t, int r, int b) {
    if (!vg::find(dc)) return ExcludeClipRect(dc, l, t, r, b);
    return SIMPLEREGION;  // (a hole in the clip is not something the renderer has; what was to be spared is drawn over)
}

int vSelectClipRgn(HDC dc, HRGN rgn) {
    Dc* d = vg::find(dc);
    if (!d) return SelectClipRgn(dc, rgn);
    if (!rgn)  // back to no clip: what IntersectClipRect put on comes off
        while (d->list && d->clips > 0) {
            vg::out(d)->popClip();
            d->clips--;
        }
    return SIMPLEREGION;
}

BOOL vDrawIconEx(HDC dc, int x, int y, HICON icon, int w, int h, UINT step, HBRUSH flicker, UINT flags) {
    Dc* d = vg::find(dc);
    if (!d) return DrawIconEx(dc, x, y, icon, w, h, step, flicker, flags);
    if (!d->list || !icon || w <= 0 || h <= 0) return TRUE;
    vg::out(d)->image(vg::pictureOf(icon, std::max(w, h)), (float)(d->ox + x), (float)(d->oy + y), (float)w, (float)h);
    return TRUE;
}

BOOL vImageList_Draw(HIMAGELIST il, int i, HDC dc, int x, int y, UINT style) {
    Dc* d = vg::find(dc);
    if (!d) return ImageList_Draw(il, i, dc, x, y, style);
    if (!d->list || !il) return TRUE;
    int w = 0, h = 0;
    if (!ImageList_GetIconSize(il, &w, &h)) return TRUE;
    // One picture for each icon of the list (the system's list keeps its numbers).
    const ULONG_PTR key = ((ULONG_PTR)il * 131 + (ULONG_PTR)i) * 131 + 7;
    auto it = vg::g_icons.find(key);
    if (it == vg::g_icons.end()) {
        HICON icon = ImageList_GetIcon(il, i, ILD_TRANSPARENT);
        it = vg::g_icons.emplace(key, icon ? gfx::addIcon(icon, w) : -1).first;
        if (icon) DestroyIcon(icon);
    }
    vg::out(d)->image(it->second, (float)(d->ox + x), (float)(d->oy + y), (float)w, (float)h);
    return TRUE;
}

HDC vBeginPaint(HWND hwnd, LPPAINTSTRUCT ps) {
    HDC dc = nullptr;
    if (vg::painting(hwnd)) {
        dc = vg::g_paintDc;
    } else if (vg::g_drawn && vg::g_drawn(hwnd)) {
        // A window the renderer draws, painting at another time than for a
        // frame (Windows asked, or UpdateWindow did). Nothing reaches the screen
        // from here: a frame is asked for, and that draws the window. The paint
        // code still runs, into a list that is thrown away, so that whatever it
        // keeps for later (sizes, pictures) is as it expects.
        ValidateRect(hwnd, nullptr);
        if (vg::g_stray) vg::g_stray(hwnd);
        dc = vg::begin(&vg::g_scratch, 0, 0);
        vg::find(dc)->stray = true;
        if (vg::g_strays++ == 0) vg::g_strayShots = vg::g_shotsUsed;
    } else {
        return BeginPaint(hwnd, ps);
    }
    if (ps) {
        memset(ps, 0, sizeof(*ps));
        ps->hdc = dc;
        GetClientRect(hwnd, &ps->rcPaint);
    }
    return dc;
}

BOOL vEndPaint(HWND hwnd, const PAINTSTRUCT* ps) {
    vg::Dc* d = ps ? vg::find(ps->hdc) : nullptr;
    if (!d) return EndPaint(hwnd, ps);
    if (d->stray) {
        vg::end(ps->hdc);
        if (--vg::g_strays <= 0) {
            vg::g_strays = 0;
            vg::g_scratch.clear();
            if (!vg::g_building) vg::g_shotsUsed = vg::g_strayShots;  // (the pictures it took were for nothing)
        }
    }
    return TRUE;
}

HDC vGetDC(HWND hwnd) {
    if (hwnd && vg::g_drawn && vg::g_drawn(hwnd)) return vg::measuring();
    return GetDC(hwnd);
}

int vReleaseDC(HWND hwnd, HDC dc) {
    if (vg::find(dc)) return 1;
    return ReleaseDC(hwnd, dc);
}
