// The dialogs Windows would show (Open, Save As, Font, Print), the app's
// own: JNDialog windows made in code, with the app's controls, drawn by the
// renderer like everything else.
#ifndef UNICODE
#define UNICODE
#endif
#define WIN32_LEAN_AND_MEAN
#ifndef NOMINMAX
#define NOMINMAX
#endif
#include <windows.h>
#include <dwrite_1.h>
#include <knownfolders.h>
#include <shlobj.h>
#include <winspool.h>
#include <wchar.h>

#include <atomic>
#include <cmath>
#include <memory>
#include <thread>

#include "ui_internal.h"  // (last: the GDI names draw into the frame from here on)

#pragma comment(lib, "winspool.lib")
#pragma comment(lib, "dwrite.lib")

namespace ui {

namespace {

// ---------------------------------------------------------------- making a dialog in code

// A template with no controls: the class JNDialog, a title. The procedure sizes it and makes the controls.
INT_PTR runDialog(HWND owner, const std::wstring& title, DLGPROC proc, void* state) {
    std::vector<WORD> t;
    auto dword = [&](DWORD v) {
        t.push_back(LOWORD(v));
        t.push_back(HIWORD(v));
    };
    auto str = [&](const wchar_t* s) {
        for (; *s; s++) t.push_back((WORD)*s);
        t.push_back(0);
    };
    dword(WS_POPUP | WS_CAPTION | WS_SYSMENU | DS_MODALFRAME);  // style
    dword(0);                                                   // extended style
    t.push_back(0);                                             // no controls
    t.push_back(0);                                             // x, y, cx, cy: set in WM_INITDIALOG
    t.push_back(0);
    t.push_back(100);
    t.push_back(50);
    t.push_back(0);  // no menu
    str(UI_DIALOG);
    str(title.c_str());
    return DialogBoxIndirectParamW(inst, (LPCDLGTEMPLATEW)t.data(), owner, proc, (LPARAM)state);
}

// The dialog's inside `W` x `H` pixels (below its title bar), centred on its owner.
void place(HWND dlg, int W, int H) {
    const DWORD style = (DWORD)GetWindowLongW(dlg, GWL_STYLE), ex = (DWORD)GetWindowLongW(dlg, GWL_EXSTYLE);
    RECT r = {0, 0, W, H};
    AdjustWindowRectExForDpi(&r, style, FALSE, ex, GetDpiForWindow(dlg));
    const int ww = r.right - r.left, wh = r.bottom - r.top;
    RECT around;
    HWND owner = GetWindow(dlg, GW_OWNER);
    MONITORINFO mi = {sizeof(mi)};
    GetMonitorInfoW(MonitorFromWindow(owner ? owner : dlg, MONITOR_DEFAULTTONEAREST), &mi);
    if (owner && IsWindowVisible(owner) && !IsIconic(owner)) GetWindowRect(owner, &around);
    else around = mi.rcWork;
    int x = (around.left + around.right - ww) / 2, y = (around.top + around.bottom - wh) / 2;
    x = std::clamp<int>(x, mi.rcWork.left, std::max<int>(mi.rcWork.left, mi.rcWork.right - ww));
    y = std::clamp<int>(y, mi.rcWork.top, std::max<int>(mi.rcWork.top, mi.rcWork.bottom - wh - px(34)));
    SetWindowPos(dlg, nullptr, x, y, ww, wh, SWP_NOZORDER | SWP_NOACTIVATE);
}

HWND add(HWND dlg, const wchar_t* cls, const wchar_t* text, DWORD style, int x, int y, int w, int h, int id, DWORD ex = 0) {
    HWND c = CreateWindowExW(ex, cls, text, WS_CHILD | WS_VISIBLE | style, x, y, w, h, dlg, (HMENU)(INT_PTR)id, inst, nullptr);
    if (c) SendMessageW(c, WM_SETFONT, (WPARAM)font, FALSE);
    return c;
}

// A spinning arc (something is on its way), turned by the clock.
void spinner(HDC dc, float cx, float cy, float r, COLORREF c) {
    int ox = 0, oy = 0;
    gfx::DrawList* L = vg::target(dc, &ox, &oy);
    if (!L) return;
    const float a0 = (float)(GetTickCount64() % 1000) / 1000.0f * 6.2831853f;
    const int steps = 18;
    const float w = std::max(1.5f, r / 4.0f);
    for (int i = 0; i < steps; i++) {
        const float t0 = a0 + (float)i / steps * 4.4f, t1 = a0 + (float)(i + 1) / steps * 4.4f;
        L->line(ox + cx + r * cosf(t0), oy + cy + r * sinf(t0), ox + cx + r * cosf(t1), oy + cy + r * sinf(t1), w, c,
                0.25f + 0.75f * (float)i / steps);
    }
}

std::wstring trim(std::wstring s) {
    while (!s.empty() && (s.back() == L' ' || s.back() == L'\t')) s.pop_back();
    size_t i = 0;
    while (i < s.size() && (s[i] == L' ' || s[i] == L'\t')) i++;
    s.erase(0, i);
    if (s.size() >= 2 && s.front() == L'"' && s.back() == L'"') s = s.substr(1, s.size() - 2);
    return s;
}

// ---------------------------------------------------------------- a question

struct Ask {
    std::wstring text;
    const wchar_t* yes;
    const wchar_t* no;
};

INT_PTR CALLBACK askProc(HWND h, UINT msg, WPARAM wp, LPARAM lp) {
    switch (msg) {
    case WM_INITDIALOG: {
        Ask* a = (Ask*)lp;
        const int W = px(400), pad = px(16), bw = px(92), bh = px(28);
        // As high as the text needs.
        HDC m = vg::measuring();
        HGDIOBJ of = SelectObject(m, font);
        RECT tr = {0, 0, W - 2 * pad, 0};
        DrawTextW(m, a->text.c_str(), -1, &tr, DT_CALCRECT | DT_WORDBREAK | DT_NOPREFIX);
        SelectObject(m, of);
        const int th = std::max<int>(textH(), tr.bottom);
        const int H = pad + th + pad + bh + pad;
        place(h, W, H);
        add(h, UI_STATIC, a->text.c_str(), SS_NOPREFIX, pad, pad, W - 2 * pad, th, -1);
        int x = W - pad - bw;
        if (a->no) {
            add(h, UI_BUTTON, a->no, WS_TABSTOP | BS_PUSHBUTTON, x, H - pad - bh, bw, bh, IDCANCEL);
            x -= bw + px(8);
        }
        HWND yes = add(h, UI_BUTTON, a->yes, WS_TABSTOP | BS_DEFPUSHBUTTON, x, H - pad - bh, bw, bh, IDOK);
        SetFocus(yes);
        return FALSE;
    }
    case WM_COMMAND:
        if (LOWORD(wp) == IDOK || LOWORD(wp) == IDCANCEL) {
            EndDialog(h, LOWORD(wp));
            return TRUE;
        }
        break;
    }
    return FALSE;
}

// ---------------------------------------------------------------- Open / Save As

const UINT WM_LISTED = WM_APP + 70;
const int ID_UP = 100, ID_PATH = 101, ID_PLACES = 102, ID_FILES = 103, ID_NAME = 104, ID_PROBLEM = 105;
const UINT_PTR kSpin = 1;

struct FEntry {
    std::wstring name;
    bool dir = false;
    ULONGLONG size = 0;
    FILETIME mod = {};
};

struct Listed {
    unsigned gen = 0;
    std::vector<FEntry> entries;
    std::wstring problem;
};

struct Place {
    std::wstring label, path;  // path empty: This PC (the drives)
};

struct FileDlg {
    bool save = false;
    std::wstring folder, startName, result;
    std::vector<FEntry> entries;
    std::wstring problem;
    bool loading = false;
    unsigned gen = 0;
    std::vector<Place> places;
    HWND up = nullptr, path = nullptr, placesList = nullptr, list = nullptr, name = nullptr, problemText = nullptr;
};

bool isAbsolute(const std::wstring& s) { return (s.size() >= 2 && s[1] == L':') || (s.size() >= 2 && s[0] == L'\\' && s[1] == L'\\'); }

std::wstring join(const std::wstring& folder, const std::wstring& name) {
    if (folder.empty()) return name.size() == 2 && name[1] == L':' ? name + L"\\" : name;
    if (folder.back() == L'\\') return folder + name;
    return folder + L"\\" + name;
}

std::wstring parentOf(const std::wstring& p) {
    if (p.empty()) return p;
    if (p.size() <= 3 && p.size() >= 2 && p[1] == L':') return std::wstring();  // a drive: This PC
    const size_t k = p.find_last_of(L'\\');
    if (k == std::wstring::npos) return std::wstring();
    if (k == 2 && p[1] == L':') return p.substr(0, 3);
    if (k < 2 && p.size() > 2 && p[0] == L'\\') return std::wstring();  // \\server: nothing above it to show
    return p.substr(0, k);
}

std::wstring leafOf(const std::wstring& p) {
    const size_t k = p.find_last_of(L"\\/");
    return k == std::wstring::npos ? p : p.substr(k + 1);
}

bool isDir(const std::wstring& p) {
    const DWORD a = GetFileAttributesW(p.c_str());
    return a != INVALID_FILE_ATTRIBUTES && (a & FILE_ATTRIBUTE_DIRECTORY);
}

std::wstring sizeText(ULONGLONG n) {
    const wchar_t* units[] = {L"bytes", L"KB", L"MB", L"GB", L"TB"};
    if (n < 1024) return std::to_wstring(n) + L" " + units[0];
    double v = (double)n;
    int u = 0;
    while (v >= 1024.0 && u < 4) {
        v /= 1024.0;
        u++;
    }
    wchar_t b[32];
    swprintf_s(b, v < 10 ? L"%.1f %s" : L"%.0f %s", v, units[u]);
    return b;
}

std::wstring dateText(const FILETIME& ft) {
    if (!ft.dwLowDateTime && !ft.dwHighDateTime) return std::wstring();
    FILETIME local;
    SYSTEMTIME st;
    if (!FileTimeToLocalFileTime(&ft, &local) || !FileTimeToSystemTime(&local, &st)) return std::wstring();
    wchar_t d[64] = {}, t[64] = {};
    GetDateFormatEx(LOCALE_NAME_USER_DEFAULT, DATE_SHORTDATE, &st, nullptr, d, 64, nullptr);
    GetTimeFormatEx(LOCALE_NAME_USER_DEFAULT, TIME_NOSECONDS, &st, nullptr, t, 64);
    return std::wstring(d) + L"  " + t;
}

bool before(const FEntry& a, const FEntry& b) {
    if (a.dir != b.dir) return a.dir;
    return CompareStringEx(LOCALE_NAME_USER_DEFAULT, NORM_IGNORECASE | SORT_DIGITSASNUMBERS, a.name.c_str(), -1, b.name.c_str(), -1, nullptr,
                           nullptr, 0) == CSTR_LESS_THAN;
}

// Lists a folder on a thread of its own (a slow drive or share does not hold the dialog up).
void listFolder(HWND dlg, unsigned gen, std::wstring folder) {
    std::thread([dlg, gen, folder]() {
        std::unique_ptr<Listed> r(new Listed);
        r->gen = gen;
        WIN32_FIND_DATAW fd;
        const std::wstring pattern = folder.back() == L'\\' ? folder + L"*" : folder + L"\\*";
        HANDLE f = FindFirstFileExW(pattern.c_str(), FindExInfoBasic, &fd, FindExSearchNameMatch, nullptr, FIND_FIRST_EX_LARGE_FETCH);
        if (f == INVALID_HANDLE_VALUE) {
            const DWORD e = GetLastError();
            if (e == ERROR_ACCESS_DENIED) r->problem = L"You may not look into this folder.";
            else if (e != ERROR_FILE_NOT_FOUND && e != ERROR_NO_MORE_FILES) r->problem = L"This folder cannot be read.";
        } else {
            do {
                if (fd.cFileName[0] == L'.' && (!fd.cFileName[1] || (fd.cFileName[1] == L'.' && !fd.cFileName[2]))) continue;
                if (fd.dwFileAttributes & (FILE_ATTRIBUTE_HIDDEN | FILE_ATTRIBUTE_SYSTEM)) continue;
                FEntry e;
                e.name = fd.cFileName;
                e.dir = (fd.dwFileAttributes & FILE_ATTRIBUTE_DIRECTORY) != 0;
                e.size = ((ULONGLONG)fd.nFileSizeHigh << 32) | fd.nFileSizeLow;
                e.mod = fd.ftLastWriteTime;
                r->entries.push_back(std::move(e));
            } while (FindNextFileW(f, &fd));
            FindClose(f);
        }
        std::sort(r->entries.begin(), r->entries.end(), before);
        if (PostMessageW(dlg, WM_LISTED, 0, (LPARAM)r.get())) r.release();
    }).detach();
}

std::vector<FEntry> drives() {
    std::vector<FEntry> out;
    wchar_t buf[512] = {};
    const DWORD n = GetLogicalDriveStringsW(511, buf);
    for (const wchar_t* p = buf; n && *p; p += wcslen(p) + 1) {
        FEntry e;
        e.name = std::wstring(p, 2);  // "C:"
        e.dir = true;
        out.push_back(e);
    }
    return out;
}

void showProblem(FileDlg& d, const std::wstring& s) { SetWindowTextW(d.problemText, s.c_str()); }

void refreshList(HWND dlg, FileDlg& d) {
    const int n = d.loading || d.entries.empty() ? 1 : (int)d.entries.size();
    SendMessageW(d.list, LVM_SETITEMCOUNT, (WPARAM)n, 0);
    SendMessageW(d.list, LVM_ENSUREVISIBLE, 0, FALSE);
    (void)dlg;
}

void go(HWND dlg, FileDlg& d, std::wstring to) {
    to = trim(to);
    if (!to.empty()) {
        wchar_t full[MAX_PATH * 4] = {};
        if (GetFullPathNameW(to.c_str(), MAX_PATH * 4, full, nullptr)) to = full;
        while (to.size() > 3 && to.back() == L'\\') to.pop_back();
        if (to.size() == 2 && to[1] == L':') to += L'\\';
    }
    d.folder = to;
    SetWindowTextW(d.path, to.c_str());
    SendMessageW(d.path, EM_SETSEL, (WPARAM)to.size(), (LPARAM)to.size());
    EnableWindow(d.up, !to.empty());
    showProblem(d, L"");
    d.entries.clear();
    d.problem.clear();
    d.gen++;
    {  // nothing selected in a folder just opened
        LVITEMW it = {};
        it.stateMask = LVIS_SELECTED | LVIS_FOCUSED;
        SendMessageW(d.list, LVM_SETITEMSTATE, (WPARAM)-1, (LPARAM)&it);
    }
    if (to.empty()) {
        d.entries = drives();
        d.loading = false;
        KillTimer(dlg, kSpin);
    } else {
        d.loading = true;
        SetTimer(dlg, kSpin, 40, nullptr);
        listFolder(dlg, d.gen, to);
    }
    refreshList(dlg, d);
}

int selectedFile(FileDlg& d) {
    if (d.loading || d.entries.empty()) return -1;
    const int i = (int)SendMessageW(d.list, LVM_GETNEXTITEM, (WPARAM)-1, LVNI_SELECTED);
    return i >= 0 && i < (int)d.entries.size() ? i : -1;
}

void acceptFile(HWND dlg, FileDlg& d) {
    HWND f = GetFocus();
    if (f == d.path) {
        go(dlg, d, windowText(d.path));
        return;
    }
    const int sel = selectedFile(d);
    if (f == d.list && sel >= 0 && d.entries[(size_t)sel].dir) {
        go(dlg, d, join(d.folder, d.entries[(size_t)sel].name));
        return;
    }
    const std::wstring n = trim(windowText(d.name));
    if (n.empty()) {
        if (sel >= 0 && d.entries[(size_t)sel].dir) go(dlg, d, join(d.folder, d.entries[(size_t)sel].name));
        else MessageBeep(MB_OK);
        return;
    }
    if (d.folder.empty() && !isAbsolute(n)) {
        showProblem(d, L"Pick a folder first.");
        return;
    }
    const std::wstring full = isAbsolute(n) ? n : join(d.folder, n);
    if (isDir(full)) {
        SetWindowTextW(d.name, L"");
        go(dlg, d, full);
        return;
    }
    const DWORD a = GetFileAttributesW(full.c_str());
    if (!d.save) {
        if (a == INVALID_FILE_ATTRIBUTES) {
            showProblem(d, L"There is no file called \x201C" + leafOf(full) + L"\x201D here.");
            return;
        }
    } else {
        if (!isDir(parentOf(full)) && !parentOf(full).empty()) {
            showProblem(d, L"The folder \x201C" + parentOf(full) + L"\x201D is not there.");
            return;
        }
        if (a != INVALID_FILE_ATTRIBUTES) {
            if (!uiAsk(dlg, L"Save As", L"\x201C" + leafOf(full) + L"\x201D is there already. Replace it?", L"Replace", L"Cancel")) return;
        }
    }
    d.result = full;
    EndDialog(dlg, IDOK);
}

void drawFileRow(FileDlg& d, const DRAWITEMSTRUCT* di) {
    HDC dc = di->hDC;
    const RECT r = di->rcItem;
    const int pad = px(8), icon = px(20), sizeW = px(90), dateW = px(150);
    if (d.loading) {
        spinner(dc, (float)(r.left + pad + icon / 2), (float)(r.top + r.bottom) / 2.0f, (float)px(7), P.accent);
        text(dc, RECT{r.left + pad + icon + px(8), r.top, r.right, r.bottom}, L"Loading\x2026", P.dim);
        return;
    }
    if (d.entries.empty()) {
        text(dc, RECT{r.left + pad, r.top, r.right, r.bottom}, d.problem.empty() ? L"This folder is empty." : d.problem,
             d.problem.empty() ? P.dim : P.error);
        return;
    }
    if (di->itemID >= d.entries.size()) return;
    const FEntry& e = d.entries[di->itemID];
    const bool sel = (di->itemState & ODS_SELECTED) != 0, focus = GetFocus() == di->hwndItem;
    if (sel) fill(dc, r.left, r.top, r.right, r.bottom, focus ? P.selection : blendc(P.selection, P.bg, 0.55f));
    const RECT box = {r.left + pad, (r.top + r.bottom - icon) / 2, r.left + pad + icon, (r.top + r.bottom - icon) / 2 + icon};
    if (fileIcons) fileIcons(dc, box, join(d.folder, e.name), e.dir);
    else drawUiIcon(dc, box, UI_FOLDER, P.dim);
    const int nameRight = r.right - sizeW - dateW - px(8);
    text(dc, RECT{box.right + px(8), r.top, nameRight, r.bottom}, e.name, P.fg);
    if (!d.folder.empty()) {
        text(dc, RECT{nameRight + px(8), r.top, r.right - sizeW, r.bottom}, dateText(e.mod), P.dim);
        if (!e.dir) text(dc, RECT{r.right - sizeW, r.top, r.right - pad, r.bottom}, sizeText(e.size), P.dim, DT_RIGHT);
    }
}

void drawPlaceRow(FileDlg& d, const DRAWITEMSTRUCT* di) {
    HDC dc = di->hDC;
    const RECT r = di->rcItem;
    if (di->itemID >= d.places.size()) return;
    const Place& p = d.places[di->itemID];
    const bool here = _wcsicmp(p.path.c_str(), d.folder.c_str()) == 0;
    if (here) fill(dc, r.left, r.top, r.right, r.bottom, P.hot);
    if (here) fill(dc, r.left, r.top, r.left + px(3), r.bottom, P.accent);
    const int icon = px(16), x = r.left + px(10);
    const RECT box = {x, (r.top + r.bottom - icon) / 2, x + icon, (r.top + r.bottom - icon) / 2 + icon};
    drawUiIcon(dc, box, p.path.empty() ? UI_WORKSPACE : UI_FOLDER, here ? P.fg : P.dim);
    text(dc, RECT{box.right + px(8), r.top, r.right - px(6), r.bottom}, p.label, here ? P.fg : P.faceText);
}

std::wstring knownFolder(REFKNOWNFOLDERID id) {
    PWSTR p = nullptr;
    std::wstring s;
    if (SUCCEEDED(SHGetKnownFolderPath(id, 0, nullptr, &p)) && p) s = p;
    CoTaskMemFree(p);
    return s;
}

void layoutFileDlg(HWND h, FileDlg& d, int W, int H) {
    const int pad = px(12), ch = px(26), bw = px(92), bh = px(28), placesW = px(170);
    d.up = add(h, UI_BUTTON, L"\x2191", WS_TABSTOP | BS_PUSHBUTTON, pad, pad, px(32), ch, ID_UP);
    d.path = add(h, UI_EDIT, L"", WS_TABSTOP | ES_AUTOHSCROLL, pad + px(40), pad, W - 2 * pad - px(40), ch, ID_PATH);
    SendMessageW(d.path, EM_SETCUEBANNER, TRUE, (LPARAM)L"This PC");
    const int top = pad + ch + px(10), bottom = H - pad - bh - px(12);
    d.placesList = add(h, UI_LIST, L"", WS_TABSTOP | LVS_REPORT | LVS_SINGLESEL | LVS_OWNERDATA | LVS_OWNERDRAWFIXED | LVS_NOCOLUMNHEADER,
                       pad, top, placesW, bottom - top, ID_PLACES);
    const int lx = pad + placesW + px(10), lw = W - lx - pad;
    // The headings over the columns.
    const int sizeW = px(90), dateW = px(150);
    add(h, UI_STATIC, L"Name", SS_NOPREFIX, lx + px(36), top, lw - sizeW - dateW - px(44), textH(), -1);
    add(h, UI_STATIC, L"Date modified", SS_NOPREFIX, lx + lw - sizeW - dateW, top, dateW, textH(), -1);
    add(h, UI_STATIC, L"Size", SS_NOPREFIX | SS_RIGHT, lx + lw - sizeW, top, sizeW - px(8), textH(), -1);
    const int listTop = top + textH() + px(6);
    d.list = add(h, UI_LIST, L"", WS_TABSTOP | WS_VSCROLL | LVS_REPORT | LVS_SINGLESEL | LVS_OWNERDATA | LVS_OWNERDRAWFIXED |
                                     LVS_NOCOLUMNHEADER | LVS_SHOWSELALWAYS,
                 lx, listTop, lw, bottom - listTop, ID_FILES);
    d.problemText = add(h, UI_STATIC, L"", SS_NOPREFIX, lx, bottom + px(2), lw, textH(), ID_PROBLEM);
    uiSetInk(d.problemText, P.error);
    const int by = H - pad - bh;
    add(h, UI_STATIC, L"File name", SS_NOPREFIX, pad, by + (bh - textH()) / 2, px(80), textH(), -1);
    d.name = add(h, UI_EDIT, d.startName.c_str(), WS_TABSTOP | ES_AUTOHSCROLL, pad + px(84), by + (bh - ch) / 2,
                 W - 2 * pad - px(84) - 2 * bw - px(24), ch, ID_NAME);
    add(h, UI_BUTTON, d.save ? L"Save" : L"Open", WS_TABSTOP | BS_DEFPUSHBUTTON, W - pad - 2 * bw - px(8), by, bw, bh, IDOK);
    add(h, UI_BUTTON, L"Cancel", WS_TABSTOP | BS_PUSHBUTTON, W - pad - bw, by, bw, bh, IDCANCEL);
}

INT_PTR CALLBACK fileProc(HWND h, UINT msg, WPARAM wp, LPARAM lp) {
    FileDlg* dp = (FileDlg*)GetWindowLongPtrW(h, DWLP_USER);
    switch (msg) {
    case WM_INITDIALOG: {
        dp = (FileDlg*)lp;
        SetWindowLongPtrW(h, DWLP_USER, (LONG_PTR)dp);
        FileDlg& d = *dp;
        const int W = px(780), H = px(480);
        place(h, W, H);
        d.places.push_back({L"Home", knownFolder(FOLDERID_Profile)});
        d.places.push_back({L"Desktop", knownFolder(FOLDERID_Desktop)});
        d.places.push_back({L"Documents", knownFolder(FOLDERID_Documents)});
        d.places.push_back({L"Downloads", knownFolder(FOLDERID_Downloads)});
        d.places.erase(std::remove_if(d.places.begin(), d.places.end(), [](const Place& p) { return p.path.empty(); }), d.places.end());
        d.places.push_back({L"This PC", L""});
        for (const FEntry& e : drives()) d.places.push_back({e.name + L"\\", e.name + L"\\"});
        layoutFileDlg(h, d, W, H);
        SendMessageW(d.placesList, LVM_SETITEMCOUNT, (WPARAM)d.places.size(), 0);
        go(h, d, d.folder);
        SetFocus(d.name);
        SendMessageW(d.name, EM_SETSEL, 0, -1);
        return FALSE;
    }
    case WM_LISTED: {
        std::unique_ptr<Listed> r((Listed*)lp);
        if (!dp || r->gen != dp->gen) return TRUE;
        dp->entries = std::move(r->entries);
        dp->problem = r->problem;
        dp->loading = false;
        KillTimer(h, kSpin);
        refreshList(h, *dp);
        // The file the dialog started with, selected when it is here.
        if (!dp->startName.empty())
            for (size_t i = 0; i < dp->entries.size(); i++)
                if (_wcsicmp(dp->entries[i].name.c_str(), dp->startName.c_str()) == 0) {
                    LVITEMW it = {};
                    it.stateMask = it.state = LVIS_SELECTED | LVIS_FOCUSED;
                    SendMessageW(dp->list, LVM_SETITEMSTATE, i, (LPARAM)&it);
                    SendMessageW(dp->list, LVM_ENSUREVISIBLE, i, FALSE);
                    break;
                }
        return TRUE;
    }
    case WM_TIMER:
        if (wp == kSpin && dp) dxui::request(h);  // a frame: the spinner draws itself by the clock
        return TRUE;
    case WM_DRAWITEM: {
        const DRAWITEMSTRUCT* di = (const DRAWITEMSTRUCT*)lp;
        if (!dp) return FALSE;
        if (di->CtlID == ID_FILES) drawFileRow(*dp, di);
        else if (di->CtlID == ID_PLACES) drawPlaceRow(*dp, di);
        return TRUE;
    }
    case WM_NOTIFY: {
        if (!dp) return FALSE;
        FileDlg& d = *dp;
        const NMHDR* nm = (const NMHDR*)lp;
        if (nm->idFrom == ID_PLACES && nm->code == NM_CLICK) {  // (the place already selected, clicked again)
            const int i = ((const NMITEMACTIVATE*)lp)->iItem;
            if (i >= 0 && i < (int)d.places.size() && _wcsicmp(d.places[(size_t)i].path.c_str(), d.folder.c_str()) != 0) {
                go(h, d, d.places[(size_t)i].path);
                InvalidateRect(d.placesList, nullptr, FALSE);
            }
            return TRUE;
        }
        if (nm->idFrom == ID_PLACES && nm->code == LVN_ITEMCHANGED) {
            const NMLISTVIEW* lv = (const NMLISTVIEW*)lp;
            if (lv->iItem >= 0 && lv->iItem < (int)d.places.size() && (lv->uNewState & LVIS_SELECTED) && !(lv->uOldState & LVIS_SELECTED)) {
                go(h, d, d.places[(size_t)lv->iItem].path);
                InvalidateRect(d.placesList, nullptr, FALSE);
            }
            return TRUE;
        }
        if (nm->idFrom == ID_FILES) {
            if (nm->code == LVN_ITEMCHANGED) {
                const NMLISTVIEW* lv = (const NMLISTVIEW*)lp;
                const int i = lv->iItem;
                if (!d.loading && i >= 0 && i < (int)d.entries.size() && (lv->uNewState & LVIS_SELECTED) && !(lv->uOldState & LVIS_SELECTED) &&
                    !d.entries[(size_t)i].dir && !d.folder.empty())
                    SetWindowTextW(d.name, d.entries[(size_t)i].name.c_str());
                return TRUE;
            }
            if (nm->code == NM_DBLCLK) {
                const int i = ((const NMITEMACTIVATE*)lp)->iItem;
                if (d.loading || i < 0 || i >= (int)d.entries.size()) return TRUE;
                const FEntry& e = d.entries[(size_t)i];
                if (e.dir) {
                    go(h, d, join(d.folder, e.name));
                } else {
                    SetWindowTextW(d.name, e.name.c_str());
                    SetFocus(d.name);
                    acceptFile(h, d);
                }
                return TRUE;
            }
            if (nm->code == LVN_KEYDOWN && ((const NMLVKEYDOWN*)lp)->wVKey == VK_BACK) {
                if (!d.folder.empty()) go(h, d, parentOf(d.folder));
                return TRUE;
            }
        }
        return FALSE;
    }
    case WM_COMMAND:
        if (!dp) return FALSE;
        switch (LOWORD(wp)) {
        case IDOK: acceptFile(h, *dp); return TRUE;
        case IDCANCEL: EndDialog(h, IDCANCEL); return TRUE;
        case ID_UP:
            if (!dp->folder.empty()) go(h, *dp, parentOf(dp->folder));
            return TRUE;
        case ID_NAME:
            if (HIWORD(wp) == EN_CHANGE) showProblem(*dp, L"");
            return TRUE;
        }
        return FALSE;
    case WM_DESTROY:
        KillTimer(h, kSpin);
        return FALSE;
    }
    return FALSE;
}

// ---------------------------------------------------------------- Font

const int ID_FILTER = 200, ID_FAMILIES = 201, ID_SIZE = 202, ID_SIZES = 203, ID_MONO = 204, ID_SAMPLE = 205;

struct Family {
    std::wstring name;
    bool mono = false;
};

struct FontDlg {
    std::wstring face;
    int points = 11;
    std::vector<Family> families;
    std::vector<int> shown;
    HFONT sample = nullptr;
    HWND filter = nullptr, list = nullptr, size = nullptr, sizes = nullptr, mono = nullptr, sampleText = nullptr;
    bool quiet = false;  // (filling: the notifications that brings are not the user's)
};

const int kSizes[] = {6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 18, 20, 22, 24, 26, 28, 32, 36, 40, 48, 56, 64, 72};

std::vector<Family> fontFamilies() {
    std::vector<Family> out;
    IDWriteFactory* f = nullptr;
    if (FAILED(DWriteCreateFactory(DWRITE_FACTORY_TYPE_SHARED, __uuidof(IDWriteFactory), (IUnknown**)&f)) || !f) return out;
    IDWriteFontCollection* c = nullptr;
    if (SUCCEEDED(f->GetSystemFontCollection(&c, FALSE)) && c) {
        const UINT32 n = c->GetFontFamilyCount();
        for (UINT32 i = 0; i < n; i++) {
            IDWriteFontFamily* fam = nullptr;
            if (FAILED(c->GetFontFamily(i, &fam)) || !fam) continue;
            Family x;
            IDWriteLocalizedStrings* names = nullptr;
            if (SUCCEEDED(fam->GetFamilyNames(&names)) && names) {
                UINT32 at = 0;
                BOOL found = FALSE;
                names->FindLocaleName(L"en-us", &at, &found);
                if (!found) at = 0;
                UINT32 len = 0;
                if (SUCCEEDED(names->GetStringLength(at, &len))) {
                    x.name.resize(len + 1);
                    if (SUCCEEDED(names->GetString(at, &x.name[0], len + 1))) x.name.resize(len);
                    else x.name.clear();
                }
                names->Release();
            }
            IDWriteFont* font0 = nullptr;
            if (SUCCEEDED(fam->GetFont(0, &font0)) && font0) {
                IDWriteFont1* f1 = nullptr;
                if (SUCCEEDED(font0->QueryInterface(__uuidof(IDWriteFont1), (void**)&f1)) && f1) {
                    x.mono = f1->IsMonospacedFont() != FALSE;
                    f1->Release();
                }
                if (font0->IsSymbolFont()) x.name.clear();
                font0->Release();
            }
            fam->Release();
            if (!x.name.empty() && x.name[0] != L'@') out.push_back(x);
        }
        c->Release();
    }
    f->Release();
    std::sort(out.begin(), out.end(), [](const Family& a, const Family& b) { return lstrcmpiW(a.name.c_str(), b.name.c_str()) < 0; });
    return out;
}

void updateSample(FontDlg& d) {
    if (d.sample) DeleteObject(d.sample);
    d.sample = nullptr;
    if (d.face.empty() || d.points <= 0) return;
    d.sample = CreateFontW(-MulDiv(d.points, dpi, 72), 0, 0, 0, FW_NORMAL, FALSE, FALSE, FALSE, DEFAULT_CHARSET, OUT_DEFAULT_PRECIS,
                           CLIP_DEFAULT_PRECIS, CLEARTYPE_QUALITY, FIXED_PITCH | FF_MODERN, d.face.c_str());
    SendMessageW(d.sampleText, WM_SETFONT, (WPARAM)d.sample, TRUE);
}

void fillFamilies(FontDlg& d) {
    const std::wstring want = trim(windowText(d.filter));
    const bool monoOnly = SendMessageW(d.mono, BM_GETCHECK, 0, 0) == BST_CHECKED;
    d.quiet = true;
    SendMessageW(d.list, LVM_DELETEALLITEMS, 0, 0);
    d.shown.clear();
    int selAt = -1;
    for (size_t i = 0; i < d.families.size(); i++) {
        const Family& f = d.families[i];
        if (monoOnly && !f.mono && _wcsicmp(f.name.c_str(), d.face.c_str()) != 0) continue;
        if (!want.empty()) {
            std::wstring a = f.name, b = want;
            CharLowerBuffW(&a[0], (DWORD)a.size());
            CharLowerBuffW(&b[0], (DWORD)b.size());
            if (a.find(b) == std::wstring::npos) continue;
        }
        LVITEMW it = {};
        it.mask = LVIF_TEXT | LVIF_PARAM;
        it.iItem = (int)d.shown.size();
        it.pszText = (LPWSTR)f.name.c_str();
        it.lParam = (LPARAM)i;
        SendMessageW(d.list, LVM_INSERTITEMW, 0, (LPARAM)&it);
        if (_wcsicmp(f.name.c_str(), d.face.c_str()) == 0) selAt = (int)d.shown.size();
        d.shown.push_back((int)i);
    }
    if (selAt >= 0) {
        LVITEMW it = {};
        it.stateMask = it.state = LVIS_SELECTED | LVIS_FOCUSED;
        SendMessageW(d.list, LVM_SETITEMSTATE, (WPARAM)selAt, (LPARAM)&it);
        SendMessageW(d.list, LVM_ENSUREVISIBLE, (WPARAM)selAt, FALSE);
    }
    d.quiet = false;
}

INT_PTR CALLBACK fontProc(HWND h, UINT msg, WPARAM wp, LPARAM lp) {
    FontDlg* dp = (FontDlg*)GetWindowLongPtrW(h, DWLP_USER);
    switch (msg) {
    case WM_INITDIALOG: {
        dp = (FontDlg*)lp;
        SetWindowLongPtrW(h, DWLP_USER, (LONG_PTR)dp);
        FontDlg& d = *dp;
        const int W = px(560), H = px(470), pad = px(12), ch = px(26), bw = px(92), bh = px(28);
        place(h, W, H);
        d.families = fontFamilies();
        const int listW = W - 3 * pad - px(110);
        add(h, UI_STATIC, L"Font", SS_NOPREFIX, pad, pad, listW, textH(), -1);
        d.filter = add(h, UI_EDIT, L"", WS_TABSTOP | ES_AUTOHSCROLL, pad, pad + textH() + px(4), listW, ch, ID_FILTER);
        SendMessageW(d.filter, EM_SETCUEBANNER, TRUE, (LPARAM)L"Search");
        const int listTop = pad + textH() + px(4) + ch + px(6), listH = px(250);
        d.list = add(h, UI_LIST, L"", WS_TABSTOP | WS_VSCROLL | LVS_REPORT | LVS_SINGLESEL | LVS_NOCOLUMNHEADER | LVS_SHOWSELALWAYS, pad,
                     listTop, listW, listH, ID_FAMILIES);
        const int sx = pad + listW + pad, sw = W - sx - pad;
        add(h, UI_STATIC, L"Size", SS_NOPREFIX, sx, pad, sw, textH(), -1);
        d.size = add(h, UI_EDIT, std::to_wstring(d.points).c_str(), WS_TABSTOP | ES_NUMBER | ES_AUTOHSCROLL, sx, pad + textH() + px(4), sw, ch,
                     ID_SIZE);
        d.sizes = add(h, UI_LISTBOX, L"", WS_TABSTOP | WS_VSCROLL | LBS_NOTIFY, sx, listTop, sw, listH, ID_SIZES);
        for (int s : kSizes) {
            const int at = (int)SendMessageW(d.sizes, LB_ADDSTRING, 0, (LPARAM)std::to_wstring(s).c_str());
            if (s == d.points) SendMessageW(d.sizes, LB_SETCURSEL, (WPARAM)at, 0);
        }
        d.mono = add(h, UI_BUTTON, L"Fixed-pitch fonts only", WS_TABSTOP | BS_AUTOCHECKBOX, pad, listTop + listH + px(8), listW, ch, ID_MONO);
        SendMessageW(d.mono, BM_SETCHECK, BST_CHECKED, 0);
        const int sy = listTop + listH + px(8) + ch + px(8);
        d.sampleText = add(h, UI_STATIC, L"The quick brown fox jumps over the lazy dog  0123456789 {}[]()<>=!", SS_NOPREFIX, pad, sy,
                           W - 2 * pad, H - pad - bh - px(10) - sy, ID_SAMPLE);
        add(h, UI_BUTTON, L"OK", WS_TABSTOP | BS_DEFPUSHBUTTON, W - pad - 2 * bw - px(8), H - pad - bh, bw, bh, IDOK);
        add(h, UI_BUTTON, L"Cancel", WS_TABSTOP | BS_PUSHBUTTON, W - pad - bw, H - pad - bh, bw, bh, IDCANCEL);
        fillFamilies(d);
        updateSample(d);
        SetFocus(d.list);
        return FALSE;
    }
    case WM_NOTIFY: {
        if (!dp || dp->quiet) return FALSE;
        const NMHDR* nm = (const NMHDR*)lp;
        if (nm->idFrom == ID_FAMILIES && nm->code == LVN_ITEMCHANGED) {
            const NMLISTVIEW* lv = (const NMLISTVIEW*)lp;
            if (lv->iItem >= 0 && lv->iItem < (int)dp->shown.size() && (lv->uNewState & LVIS_SELECTED)) {
                dp->face = dp->families[(size_t)dp->shown[(size_t)lv->iItem]].name;
                updateSample(*dp);
            }
            return TRUE;
        }
        if (nm->idFrom == ID_FAMILIES && nm->code == NM_DBLCLK) {
            PostMessageW(h, WM_COMMAND, IDOK, 0);
            return TRUE;
        }
        return FALSE;
    }
    case WM_COMMAND: {
        if (!dp) return FALSE;
        FontDlg& d = *dp;
        switch (LOWORD(wp)) {
        case ID_FILTER:
            if (HIWORD(wp) == EN_CHANGE && !d.quiet) fillFamilies(d);
            return TRUE;
        case ID_MONO:
            if (HIWORD(wp) == BN_CLICKED) fillFamilies(d);
            return TRUE;
        case ID_SIZE:
            if (HIWORD(wp) == EN_CHANGE && !d.quiet) {
                const int v = _wtoi(windowText(d.size).c_str());
                if (v >= 4 && v <= 144) {
                    d.points = v;
                    updateSample(d);
                }
            }
            return TRUE;
        case ID_SIZES:
            if (HIWORD(wp) == LBN_SELCHANGE || HIWORD(wp) == LBN_DBLCLK) {
                const int i = (int)SendMessageW(d.sizes, LB_GETCURSEL, 0, 0);
                if (i >= 0 && i < (int)(sizeof(kSizes) / sizeof(kSizes[0]))) {
                    d.quiet = true;
                    SetWindowTextW(d.size, std::to_wstring(kSizes[i]).c_str());
                    d.quiet = false;
                    d.points = kSizes[i];
                    updateSample(d);
                }
                if (HIWORD(wp) == LBN_DBLCLK) PostMessageW(h, WM_COMMAND, IDOK, 0);
            }
            return TRUE;
        case IDOK: {
            const int v = _wtoi(windowText(d.size).c_str());
            if (d.face.empty() || v < 4 || v > 144) {
                MessageBeep(MB_OK);
                return TRUE;
            }
            d.points = v;
            EndDialog(h, IDOK);
            return TRUE;
        }
        case IDCANCEL: EndDialog(h, IDCANCEL); return TRUE;
        }
        return FALSE;
    }
    case WM_DESTROY:
        if (dp && dp->sampleText) SendMessageW(dp->sampleText, WM_SETFONT, 0, FALSE);
        return FALSE;
    }
    return FALSE;
}

// ---------------------------------------------------------------- Print

const int ID_PRINTER = 300, ID_COPIES = 301, ID_ALL = 302, ID_SELECTION = 303;

struct PrintDlg {
    UiPrint* p = nullptr;
    std::vector<std::wstring> printers;
    HWND printer = nullptr, copies = nullptr, all = nullptr, selection = nullptr;
};

std::vector<std::wstring> printerNames() {
    std::vector<std::wstring> out;
    DWORD need = 0, n = 0;
    EnumPrintersW(PRINTER_ENUM_LOCAL | PRINTER_ENUM_CONNECTIONS, nullptr, 4, nullptr, 0, &need, &n);
    if (!need) return out;
    std::vector<BYTE> buf(need);
    if (!EnumPrintersW(PRINTER_ENUM_LOCAL | PRINTER_ENUM_CONNECTIONS, nullptr, 4, buf.data(), need, &need, &n)) return out;
    const PRINTER_INFO_4W* pi = (const PRINTER_INFO_4W*)buf.data();
    for (DWORD i = 0; i < n; i++)
        if (pi[i].pPrinterName) out.push_back(pi[i].pPrinterName);
    return out;
}

INT_PTR CALLBACK printProc(HWND h, UINT msg, WPARAM wp, LPARAM lp) {
    PrintDlg* dp = (PrintDlg*)GetWindowLongPtrW(h, DWLP_USER);
    switch (msg) {
    case WM_INITDIALOG: {
        dp = (PrintDlg*)lp;
        SetWindowLongPtrW(h, DWLP_USER, (LONG_PTR)dp);
        PrintDlg& d = *dp;
        const int W = px(440), H = px(210), pad = px(14), ch = px(26), bw = px(92), bh = px(28);
        place(h, W, H);
        add(h, UI_STATIC, L"Printer", SS_NOPREFIX, pad, pad, W - 2 * pad, textH(), -1);
        d.printer = add(h, UI_COMBO, L"", WS_TABSTOP, pad, pad + textH() + px(4), W - 2 * pad, ch, ID_PRINTER);
        d.printers = printerNames();
        std::wstring want = d.p->printer;
        if (want.empty()) {
            wchar_t def[512] = {};
            DWORD n = 512;
            if (GetDefaultPrinterW(def, &n)) want = def;
        }
        int sel = 0;
        for (size_t i = 0; i < d.printers.size(); i++) {
            SendMessageW(d.printer, CB_ADDSTRING, 0, (LPARAM)d.printers[i].c_str());
            if (_wcsicmp(d.printers[i].c_str(), want.c_str()) == 0) sel = (int)i;
        }
        SendMessageW(d.printer, CB_SETCURSEL, (WPARAM)sel, 0);
        const int y2 = pad + textH() + px(4) + ch + px(14);
        add(h, UI_STATIC, L"Copies", SS_NOPREFIX, pad, y2 + (ch - textH()) / 2, px(70), textH(), -1);
        d.copies = add(h, UI_EDIT, std::to_wstring(std::max(1, d.p->copies)).c_str(), WS_TABSTOP | ES_NUMBER, pad + px(74), y2, px(60), ch,
                       ID_COPIES);
        SendMessageW(d.copies, EM_LIMITTEXT, 3, 0);
        d.all = add(h, UI_BUTTON, L"All", WS_TABSTOP | WS_GROUP | BS_AUTORADIOBUTTON, pad + px(170), y2, px(70), ch, ID_ALL);
        d.selection = add(h, UI_BUTTON, L"Selection", BS_AUTORADIOBUTTON, pad + px(250), y2, px(120), ch, ID_SELECTION);
        EnableWindow(d.selection, d.p->canSelection);
        const bool selOnly = d.p->canSelection && d.p->selectionOnly;
        SendMessageW(d.all, BM_SETCHECK, selOnly ? BST_UNCHECKED : BST_CHECKED, 0);
        SendMessageW(d.selection, BM_SETCHECK, selOnly ? BST_CHECKED : BST_UNCHECKED, 0);
        HWND ok = add(h, UI_BUTTON, L"Print", WS_TABSTOP | BS_DEFPUSHBUTTON, W - pad - 2 * bw - px(8), H - pad - bh, bw, bh, IDOK);
        add(h, UI_BUTTON, L"Cancel", WS_TABSTOP | BS_PUSHBUTTON, W - pad - bw, H - pad - bh, bw, bh, IDCANCEL);
        EnableWindow(ok, !d.printers.empty());
        if (d.printers.empty()) {
            SendMessageW(d.printer, CB_ADDSTRING, 0, (LPARAM)L"No printer is set up");
            SendMessageW(d.printer, CB_SETCURSEL, 0, 0);
        }
        SetFocus(ok);
        return FALSE;
    }
    case WM_COMMAND:
        if (!dp) return FALSE;
        if (LOWORD(wp) == IDOK) {
            PrintDlg& d = *dp;
            const int i = (int)SendMessageW(d.printer, CB_GETCURSEL, 0, 0);
            if (i < 0 || i >= (int)d.printers.size()) {
                MessageBeep(MB_OK);
                return TRUE;
            }
            d.p->printer = d.printers[(size_t)i];
            d.p->copies = std::clamp(_wtoi(windowText(d.copies).c_str()), 1, 999);
            d.p->selectionOnly = d.p->canSelection && SendMessageW(d.selection, BM_GETCHECK, 0, 0) == BST_CHECKED;
            EndDialog(h, IDOK);
            return TRUE;
        }
        if (LOWORD(wp) == IDCANCEL) {
            EndDialog(h, IDCANCEL);
            return TRUE;
        }
        return FALSE;
    }
    return FALSE;
}

}  // namespace
}  // namespace ui

// ---------------------------------------------------------------- the API

bool uiAsk(HWND owner, const std::wstring& title, const std::wstring& text, const wchar_t* yes, const wchar_t* no) {
    ui::Ask a = {text, yes ? yes : L"OK", no};
    return ui::runDialog(owner, title, ui::askProc, &a) == IDOK;
}

bool uiFileDialog(HWND owner, bool save, std::wstring& path) {
    ui::FileDlg d;
    d.save = save;
    std::wstring start = ui::trim(path);
    if (!start.empty() && ui::isDir(start)) {
        d.folder = start;
    } else if (!start.empty()) {
        d.folder = ui::parentOf(start);
        d.startName = ui::leafOf(start);
        if (!d.folder.empty() && !ui::isDir(d.folder)) d.folder.clear();
    }
    if (d.folder.empty()) d.folder = ui::knownFolder(FOLDERID_Documents);
    if (ui::runDialog(owner, save ? L"Save As" : L"Open", ui::fileProc, &d) != IDOK || d.result.empty()) return false;
    path = d.result;
    return true;
}

bool uiFontDialog(HWND owner, std::wstring& face, int& points) {
    ui::FontDlg d;
    d.face = face;
    d.points = points > 0 ? points : 11;
    const bool ok = ui::runDialog(owner, L"Font", ui::fontProc, &d) == IDOK;
    if (d.sample) DeleteObject(d.sample);
    if (!ok) return false;
    face = d.face;
    points = d.points;
    return true;
}

bool uiPrintDialog(HWND owner, UiPrint& p) {
    ui::PrintDlg d;
    d.p = &p;
    return ui::runDialog(owner, L"Print", ui::printProc, &d) == IDOK;
}
