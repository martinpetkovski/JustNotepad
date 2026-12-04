// Terminal panel: see terminal.h.
//
// The shell runs on a pseudo console (CreatePseudoConsole, Windows 10 1809+).
// Its output is a stream of UTF-8 text with VT escape sequences, which a small
// emulator here turns into a grid of cells; keys go back as VT sequences.
#ifndef NOMINMAX
#define NOMINMAX
#endif
#include "terminal.h"

#include <windowsx.h>
#include <shellapi.h>

#include <algorithm>
#include <cstdio>
#include <cstdlib>
#include <cstring>
#include <cwchar>
#include <atomic>
#include <memory>
#include <mutex>
#include <string>
#include <thread>
#include <vector>

#include "vgdi.h"  // (last: from here on the GDI names are vgdi's)

namespace {

// ---- pseudo console API, looked up at run time (older Windows lacks it)

typedef void* HPCON_;
typedef HRESULT(WINAPI* CreatePC)(COORD, HANDLE, HANDLE, DWORD, HPCON_*);
typedef HRESULT(WINAPI* ResizePC)(HPCON_, COORD);
typedef void(WINAPI* ClosePC)(HPCON_);
const DWORD_PTR kAttrPseudoConsole = 0x00020016;  // PROC_THREAD_ATTRIBUTE_PSEUDOCONSOLE

CreatePC pCreate = nullptr;
ResizePC pResize = nullptr;
ClosePC pClose = nullptr;

bool loadApi() {
    if (pCreate) return true;
    HMODULE k = GetModuleHandleW(L"kernel32.dll");
    pCreate = (CreatePC)GetProcAddress(k, "CreatePseudoConsole");
    pResize = (ResizePC)GetProcAddress(k, "ResizePseudoConsole");
    pClose = (ClosePC)GetProcAddress(k, "ClosePseudoConsole");
    return pCreate && pResize && pClose;
}

const UINT WM_TERM_OUTPUT = WM_APP + 41, WM_TERM_EXITED = WM_APP + 42;
const wchar_t* const kTermClass = L"JustNotepadTerminal";

// ---- the screen

// A colour: default, one of 256 indexed, or 24-bit.
const uint32_t kDefault = 0xFF000000u;
inline uint32_t indexed(int i) { return 0x01000000u | (uint32_t)i; }
inline uint32_t rgbColor(int r, int g, int b) { return 0x02000000u | RGB(r, g, b); }

enum { F_BOLD = 1, F_UNDER = 2, F_INVERSE = 4, F_DIM = 8 };

struct Cell {
    wchar_t ch = L' ';
    uint32_t fg = kDefault, bg = kDefault;
    uint8_t fl = 0;
};

struct Line {
    std::vector<Cell> c;
    bool wrapped = false;  // continues on the next line (no line break when copied)
};

struct Screen {
    std::vector<Line> lines;
    int cx = 0, cy = 0;
    bool wrapPending = false;
    int top = 0, bot = 0;  // scrolling region, inclusive
    int savedX = 0, savedY = 0;
};

// A file or folder suggested for the word being typed.
struct Suggestion {
    std::wstring name;
    bool dir = false;
    int rank = 0;  // 0: the name starts with what was typed; 1: it has it further in
};

// The panel: one window, shared by every terminal.
struct Panel {
    HWND wnd = nullptr, parent = nullptr;
    HFONT font = nullptr, bold = nullptr, uiFont = nullptr;
    int cw = 8, ch = 16, headerH = 22;
    Palette pal{};

    // header: drag to resize, × to close
    bool dragging = false;
    int dragStartY = 0, dragStartH = 0;
    RECT closeRc{};
    bool closeHot = false;

    bool focused = false, cursorOn = true;
    bool eatEsc = false;  // Esc closed the panel or the suggestions: its WM_CHAR is not for the shell
    bool eatTab = false;  // Tab took a suggestion: its WM_CHAR is not for the shell
};

// One terminal: a shell with its own screen, scrollback and history. Every
// file has its own (see termSelect); the panel shows one at a time.
struct Term {
    UINT_PTR key = 0;  // whose terminal this is
    int cols = 80, rows = 24;

    Screen mainScr, altScr;
    Screen* scr = &mainScr;
    bool alt = false;
    std::vector<Line> scrollback;
    int viewOff = 0;  // lines scrolled back from the bottom
    Cell pen;         // current colours and attributes (ch unused)

    // modes
    bool appCursor = false, cursorVisible = true, autowrap = true, bracketedPaste = false, focusEvents = false;

    // parser
    int state = 0;  // 0 ground, 1 ESC, 2 CSI, 3 OSC, 4 OSC got ESC, 5 skip one char (charset)
    std::string params;
    char csiPrivate = 0;
    std::string osc;
    uint32_t u8cp = 0;
    int u8need = 0;

    // selection, in absolute line numbers (scrollback first, then the screen)
    bool selecting = false, hasSel = false;
    long long selA = 0, selB = 0;  // line
    int selAc = 0, selBc = 0;       // column

    // the process
    HPCON_ hpc = nullptr;
    HANDLE inWrite = nullptr, outRead = nullptr, process = nullptr;
    bool running = false, started = false;  // started: a shell was launched here at least once
    std::wstring title, shellName;
    std::mutex mu;
    std::string pending;  // output read but not yet parsed
    unsigned gen = 0;     // which shell a reply belongs to (unique across terminals)
    std::wstring folder;  // where the shell was started

    // What is being typed at the prompt, as far as it can be followed from
    // the keys (history and the shell's own completion change the line
    // without telling us: then it is unknown until the next Enter).
    std::wstring typed;
    bool typedKnown = true;
    std::wstring cwd;              // the shell's current folder: reported by the prompt, or followed from cd
    std::vector<Suggestion> sug;   // file names for the word being typed
    int sugSel = 0;
    bool sugOff = false;           // dismissed with Esc, until the word changes

    // A command is running: Enter was pressed at the prompt, and the prompt
    // (which reports itself with OSC 9;9, see kShellInit) has not come back.
    bool busy = false;
};

Panel W;
std::vector<std::shared_ptr<Term>> g_terms;
Term* S = nullptr;   // the terminal on show; never null once the panel exists
unsigned g_gen = 0;  // source of Term::gen

Term* termByGen(unsigned gen) {
    for (auto& p : g_terms)
        if (p->gen == gen) return p.get();
    return nullptr;
}

std::shared_ptr<Term> termShared(Term* t) {
    for (auto& p : g_terms)
        if (p.get() == t) return p;
    return nullptr;
}

void resetScreen(Screen& s) {
    s.lines.assign((size_t)S->rows, Line());
    for (auto& l : s.lines) l.c.assign((size_t)S->cols, Cell());
    s.cx = s.cy = 0;
    s.wrapPending = false;
    s.top = 0;
    s.bot = S->rows - 1;
}

Cell blank() {
    Cell c;
    c.bg = S->pen.bg;  // erased cells keep the background colour, as consoles do
    return c;
}

void clearSel() { S->hasSel = false; }

// ---- sending to the shell

void send(const std::string& s) {
    if (!S->running || !S->inWrite || s.empty()) return;
    DWORD put = 0;
    WriteFile(S->inWrite, s.data(), (DWORD)s.size(), &put, nullptr);
}

std::string utf8(const std::wstring& w) {
    if (w.empty()) return {};
    int n = WideCharToMultiByte(CP_UTF8, 0, w.data(), (int)w.size(), nullptr, 0, nullptr, nullptr);
    std::string s((size_t)n, '\0');
    WideCharToMultiByte(CP_UTF8, 0, w.data(), (int)w.size(), &s[0], n, nullptr, nullptr);
    return s;
}

// ---- what is being typed, and file names for it
//
// The shell echoes what is typed, but only the keys say what the line is. So
// the line is followed from the keys: characters and Backspace are known;
// history, cursor keys and the shell's own Tab completion change the line in
// ways that are not, and then nothing is suggested until the next Enter.
//
// Names are offered for the last word of the line, whatever the command in
// front of it: "cd sr", "git add ma", "notepad rea". After commands that take
// files or folders ("cd ", "ls ", "del " ...) the list opens with the space.

const int kSugRows = 8;  // names shown at once

void invalidate();

void setBusy(Term* t, bool on) {
    if (t->busy == on) return;
    t->busy = on;
    PostMessageW(W.parent, WM_APP_TERM, TERM_BUSY, (LPARAM)t->key);
}

void sugClear() {
    S->sug.clear();
    S->sugSel = 0;
}

void typedReset() {
    S->typed.clear();
    S->typedKnown = true;
    S->sugOff = false;
    sugClear();
}

void typedLost() {
    S->typedKnown = false;
    sugClear();
}

// The word being typed: what follows the last space outside quotes. `quote`
// is the quote it opens with (not part of the word), or 0.
std::wstring typedWord(wchar_t& quote) {
    const std::wstring& t = S->typed;
    size_t start = 0;
    wchar_t q = 0;
    for (size_t i = 0; i < t.size(); i++) {
        const wchar_t c = t[i];
        if (q) {
            if (c == q) q = 0;
        } else if (c == L'\'' || c == L'"') {
            q = c;
        } else if (c == L' ') {
            start = i + 1;
        }
    }
    quote = 0;
    std::wstring w = t.substr(start);
    if (!w.empty() && (w[0] == L'\'' || w[0] == L'"')) {
        quote = w[0];
        w.erase(0, 1);
    }
    return w;
}

// Where `dirPart` (the folders typed before the name, "" or ending in a
// slash) leads from the shell's current folder. Ends in a backslash; "" when
// it cannot be told.
std::wstring sugFolder(const std::wstring& dirPart) {
    std::wstring d = dirPart;
    for (wchar_t& c : d)
        if (c == L'/') c = L'\\';
    if (d.size() >= 2 && d[0] == L'~' && d[1] == L'\\') {  // PowerShell's home folder
        wchar_t home[MAX_PATH];
        if (!GetEnvironmentVariableW(L"USERPROFILE", home, MAX_PATH)) return L"";
        return std::wstring(home) + d.substr(1);
    }
    if ((d.size() >= 2 && d[1] == L':') || (!d.empty() && d[0] == L'\\')) return d;  // a full path
    std::wstring base = S->cwd.empty() ? S->folder : S->cwd;
    if (base.empty()) return L"";
    if (base.back() != L'\\') base += L'\\';
    return base + d;
}

// The command the word being typed is an argument of: the first word of the
// line, or of its last part after a | ; & ( or {. Lower case; "" while the
// command itself is still being typed.
std::wstring typedCommand() {
    const std::wstring& t = S->typed;
    size_t start = 0;
    wchar_t q = 0;
    for (size_t i = 0; i < t.size(); i++) {
        const wchar_t c = t[i];
        if (q) {
            if (c == q) q = 0;
        } else if (c == L'\'' || c == L'"') {
            q = c;
        } else if (c == L'|' || c == L';' || c == L'&' || c == L'(' || c == L'{') {
            start = i + 1;
        }
    }
    size_t a = start;
    while (a < t.size() && t[a] == L' ') a++;
    size_t b = a;
    while (b < t.size() && t[b] != L' ') b++;
    if (b >= t.size()) return L"";  // no space after it yet
    std::wstring cmd = t.substr(a, b - a);
    if (!cmd.empty()) CharLowerBuffW(&cmd[0], (DWORD)cmd.size());
    return cmd;
}

bool oneOf(const std::wstring& s, const wchar_t* const* list, size_t n) {
    for (size_t i = 0; i < n; i++)
        if (s == list[i]) return true;
    return false;
}

// Commands that go to a folder: only folders are offered for them.
const wchar_t* const kFolderCmds[] = {L"cd", L"chdir", L"sl", L"set-location", L"pushd", L"rd", L"rmdir"};
// Commands whose arguments are files and folders: for these the list opens as
// soon as the space after the command is typed, before any letter of a name.
// (After other commands a name has to be started first: listing the folder
// after every space of "git commit -m" would only be in the way.)
const wchar_t* const kPathCmds[] = {
    L"cd", L"chdir", L"sl", L"set-location", L"pushd", L"rd", L"rmdir", L"ls", L"dir", L"gci", L"get-childitem", L"cat", L"type", L"gc",
    L"get-content", L"more", L"rm", L"del", L"erase", L"ri", L"remove-item", L"cp", L"copy", L"cpi", L"copy-item", L"mv", L"move", L"mi",
    L"move-item", L"ren", L"rni", L"rename-item", L"ii", L"invoke-item", L"start", L"saps", L"start-process", L"notepad", L"code",
    L"explorer", L"tree", L"md", L"mkdir", L"ni", L"new-item", L"attrib", L"icacls", L"tar", L"python", L"py", L"node"};

// Fills the list for the word being typed (empty when there is nothing to
// offer): the names in the folder that start with it, then those that have it
// further in. Right after "cd " and the like, everything in the folder.
void sugUpdate() {
    sugClear();
    if (!S->running || S->alt || !S->typedKnown || S->sugOff) return;
    wchar_t quote = 0;
    const std::wstring word = typedWord(quote);
    const std::wstring cmd = typedCommand();
    const bool foldersOnly = oneOf(cmd, kFolderCmds, sizeof(kFolderCmds) / sizeof(kFolderCmds[0]));
    if (word.empty() && !oneOf(cmd, kPathCmds, sizeof(kPathCmds) / sizeof(kPathCmds[0]))) return;
    const size_t cut = word.find_last_of(L"\\/");
    const std::wstring dirPart = cut == std::wstring::npos ? std::wstring() : word.substr(0, cut + 1);
    const std::wstring prefix = cut == std::wstring::npos ? word : word.substr(cut + 1);
    if (prefix.find_first_of(L"*?<>|\"'") != std::wstring::npos) return;
    const std::wstring dir = sugFolder(dirPart);
    if (dir.empty()) return;
    std::wstring lowPrefix = prefix;
    if (!lowPrefix.empty()) CharLowerBuffW(&lowPrefix[0], (DWORD)lowPrefix.size());
    // One pass for the names that start with what was typed, a second for
    // those that only contain it (when the first left room).
    for (int rank = 0; rank < 2; rank++) {
        if (rank == 1 && (prefix.empty() || S->sug.size() >= 100)) break;
        WIN32_FIND_DATAW fd;
        HANDLE h = FindFirstFileExW((dir + (rank ? L"*" : L"") + prefix + L"*").c_str(), FindExInfoBasic, &fd, FindExSearchNameMatch, nullptr,
                                    FIND_FIRST_EX_LARGE_FETCH);
        if (h == INVALID_HANDLE_VALUE) continue;
        int seen = 0;
        do {
            const std::wstring name = fd.cFileName;
            if (name == L"." || name == L"..") continue;
            const bool isDir = (fd.dwFileAttributes & FILE_ATTRIBUTE_DIRECTORY) != 0;
            if (foldersOnly && !isDir) continue;
            // With nothing typed of the name yet, hidden things stay out of the way.
            if (prefix.empty() && ((fd.dwFileAttributes & (FILE_ATTRIBUTE_HIDDEN | FILE_ATTRIBUTE_SYSTEM)) || name[0] == L'.')) continue;
            // The search also matches short (8.3) names: keep what really has the text.
            const bool starts = name.size() >= prefix.size() && _wcsnicmp(name.c_str(), prefix.c_str(), prefix.size()) == 0;
            if (rank == 0 && !starts) continue;
            if (rank == 1) {
                if (starts) continue;  // listed by the first pass
                std::wstring low = name;
                CharLowerBuffW(&low[0], (DWORD)low.size());
                if (low.find(lowPrefix) == std::wstring::npos) continue;
            }
            Suggestion g;
            g.name = name;
            g.dir = isDir;
            g.rank = rank;
            S->sug.push_back(g);
        } while (++seen < 4000 && S->sug.size() < 300 && FindNextFileW(h, &fd));
        FindClose(h);
    }
    const bool foldersFirst = prefix.empty();  // a listing of the folder: its folders, then its files
    std::sort(S->sug.begin(), S->sug.end(), [foldersFirst](const Suggestion& a, const Suggestion& b) {
        if (a.rank != b.rank) return a.rank < b.rank;
        if (foldersFirst && a.dir != b.dir) return a.dir;
        return _wcsicmp(a.name.c_str(), b.name.c_str()) < 0;
    });
    // Nothing to add when the one match is already typed in full.
    if (S->sug.size() == 1 && !S->sug[0].dir && S->sug[0].name.size() == prefix.size()) sugClear();
}

// Tab: the chosen name replaces what was typed of it. A folder gets its
// backslash, so the next names can follow; a name with spaces is quoted.
void sugAccept() {
    if (S->sug.empty()) return;
    const Suggestion pick = S->sug[(size_t)std::clamp(S->sugSel, 0, (int)S->sug.size() - 1)];
    wchar_t quote = 0;
    const std::wstring word = typedWord(quote);
    const size_t cut = word.find_last_of(L"\\/");
    const std::wstring dirPart = cut == std::wstring::npos ? std::wstring() : word.substr(0, cut + 1);
    const std::wstring prefix = cut == std::wstring::npos ? word : word.substr(cut + 1);
    const bool plain = pick.name.find_first_of(L" '\"`$&()[]{};,@#%") == std::wstring::npos;
    std::wstring name = pick.name;
    size_t back = prefix.size();  // characters to take back before typing the name
    std::wstring text;
    if (quote || plain) {
        if (quote == L'\'') {  // inside single quotes a quote is doubled
            std::wstring n2;
            for (wchar_t c : name) {
                if (c == L'\'') n2 += c;
                n2 += c;
            }
            name = n2;
        }
        text = name;
        if (pick.dir) text += L'\\';
        else if (quote) text += quote;
    } else {
        // Needs quotes and has none yet: the whole word is typed again, quoted.
        back = word.size();
        std::wstring n2;
        for (wchar_t c : dirPart + name) {
            if (c == L'\'') n2 += c;
            n2 += c;
        }
        text = L"'" + n2 + (pick.dir ? L"\\" : L"'");
    }
    if (back > S->typed.size()) return;
    S->typed.erase(S->typed.size() - back);
    S->typed += text;
    std::string out(back, '\x7f');
    out += utf8(text);
    S->viewOff = 0;
    send(out);
    sugUpdate();
}

// Enter: the line is run. Where the prompt does not report the folder, plain
// cd commands are followed here.
void typedEntered() {
    if (S->typedKnown) {
        std::wstring t = S->typed;
        while (!t.empty() && t.back() == L' ') t.pop_back();
        size_t a = 0;
        while (a < t.size() && t[a] == L' ') a++;
        t.erase(0, a);
        static const wchar_t* const cmds[] = {L"cd", L"chdir", L"sl", L"set-location", L"pushd"};
        for (const wchar_t* cmd : cmds) {
            const size_t n = wcslen(cmd);
            if (t.size() <= n + 1 || _wcsnicmp(t.c_str(), cmd, n) != 0 || t[n] != L' ') continue;
            std::wstring arg = t.substr(n + 1);
            while (!arg.empty() && arg[0] == L' ') arg.erase(0, 1);
            if (arg.size() >= 2 && (arg[0] == L'\'' || arg[0] == L'"') && arg.back() == arg[0]) arg = arg.substr(1, arg.size() - 2);
            if (arg.empty()) break;
            if (arg.back() != L'\\' && arg.back() != L'/') arg += L'\\';
            std::wstring to = sugFolder(arg);
            wchar_t full[1024];
            const DWORD k = to.empty() ? 0 : GetFullPathNameW(to.c_str(), 1024, full, nullptr);
            if (k > 0 && k < 1024) {
                const DWORD at = GetFileAttributesW(full);
                if (at != INVALID_FILE_ATTRIBUTES && (at & FILE_ATTRIBUTE_DIRECTORY)) S->cwd = full;
            }
            break;
        }
    }
    typedReset();
}

// ---- screen operations

void scrollUp(int n) {
    Screen& s = *S->scr;
    for (int k = 0; k < n; k++) {
        if (s.top == 0 && !S->alt) {
            S->scrollback.push_back(std::move(s.lines[0]));
            if (S->scrollback.size() > 5000) {
                S->scrollback.erase(S->scrollback.begin(), S->scrollback.begin() + 500);
                clearSel();
            }
            if (S->viewOff > 0) S->viewOff = std::min<int>(S->viewOff + 1, (int)S->scrollback.size());
        }
        s.lines.erase(s.lines.begin() + s.top);
        Line l;
        l.c.assign((size_t)S->cols, blank());
        s.lines.insert(s.lines.begin() + s.bot, std::move(l));
    }
}

void scrollDown(int n) {
    Screen& s = *S->scr;
    for (int k = 0; k < n; k++) {
        s.lines.erase(s.lines.begin() + s.bot);
        Line l;
        l.c.assign((size_t)S->cols, blank());
        s.lines.insert(s.lines.begin() + s.top, std::move(l));
    }
}

void lineFeed() {
    Screen& s = *S->scr;
    s.wrapPending = false;
    if (s.cy == s.bot) scrollUp(1);
    else if (s.cy < S->rows - 1) s.cy++;
}

void putChar(wchar_t ch) {
    Screen& s = *S->scr;
    if (s.wrapPending) {
        if (S->autowrap) {
            s.lines[(size_t)s.cy].wrapped = true;
            s.cx = 0;
            lineFeed();
        }
        s.wrapPending = false;
    }
    Cell c = S->pen;
    c.ch = ch;
    s.lines[(size_t)s.cy].c[(size_t)s.cx] = c;
    if (s.cx == S->cols - 1) s.wrapPending = true;
    else s.cx++;
}

void eraseCells(Line& l, int from, int to) {
    from = std::clamp(from, 0, S->cols);
    to = std::clamp(to, 0, S->cols);
    for (int i = from; i < to; i++) l.c[(size_t)i] = blank();
}

int param(const std::vector<int>& p, size_t i, int def) { return i < p.size() && p[i] > 0 ? p[i] : def; }

void sgr(const std::vector<int>& p) {
    if (p.empty()) {
        S->pen = Cell();
        return;
    }
    for (size_t i = 0; i < p.size(); i++) {
        const int v = p[i] < 0 ? 0 : p[i];
        if (v == 0) S->pen = Cell();
        else if (v == 1) S->pen.fl |= F_BOLD;
        else if (v == 2) S->pen.fl |= F_DIM;
        else if (v == 4) S->pen.fl |= F_UNDER;
        else if (v == 7) S->pen.fl |= F_INVERSE;
        else if (v == 22) S->pen.fl &= (uint8_t)~(F_BOLD | F_DIM);
        else if (v == 24) S->pen.fl &= (uint8_t)~F_UNDER;
        else if (v == 27) S->pen.fl &= (uint8_t)~F_INVERSE;
        else if (v >= 30 && v <= 37) S->pen.fg = indexed(v - 30);
        else if (v == 39) S->pen.fg = kDefault;
        else if (v >= 40 && v <= 47) S->pen.bg = indexed(v - 40);
        else if (v == 49) S->pen.bg = kDefault;
        else if (v >= 90 && v <= 97) S->pen.fg = indexed(v - 90 + 8);
        else if (v >= 100 && v <= 107) S->pen.bg = indexed(v - 100 + 8);
        else if (v == 38 || v == 48) {
            uint32_t col = kDefault;
            if (i + 2 < p.size() && p[i + 1] == 5) {
                col = indexed(std::clamp(p[i + 2], 0, 255));
                i += 2;
            } else if (i + 4 < p.size() && p[i + 1] == 2) {
                col = rgbColor(std::clamp(p[i + 2], 0, 255), std::clamp(p[i + 3], 0, 255), std::clamp(p[i + 4], 0, 255));
                i += 4;
            } else {
                break;
            }
            (v == 38 ? S->pen.fg : S->pen.bg) = col;
        }
    }
}

void setAlt(bool on) {
    if (on == S->alt) return;
    S->alt = on;
    S->scr = on ? &S->altScr : &S->mainScr;
    if (on) {
        resetScreen(S->altScr);
        S->viewOff = 0;
    }
    clearSel();
}

void csi(char fin) {
    Screen& s = *S->scr;
    std::vector<int> p;
    {
        int cur = -1;
        for (char ch : S->params) {
            if (ch >= '0' && ch <= '9') cur = (cur < 0 ? 0 : cur) * 10 + (ch - '0');
            else if (ch == ';' || ch == ':') {
                p.push_back(cur);
                cur = -1;
            }
        }
        if (cur >= 0 || !S->params.empty()) p.push_back(cur);
    }
    if (S->csiPrivate == '?') {
        if (fin == 'h' || fin == 'l') {
            const bool on = fin == 'h';
            for (int m : p) {
                if (m == 1) S->appCursor = on;
                else if (m == 7) S->autowrap = on;
                else if (m == 25) S->cursorVisible = on;
                else if (m == 47 || m == 1047 || m == 1049) setAlt(on);
                else if (m == 2004) S->bracketedPaste = on;
                else if (m == 1004) S->focusEvents = on;
            }
        }
        return;
    }
    if (S->csiPrivate) return;  // '>' and '=' requests: nothing to answer
    const int n1 = param(p, 0, 1);
    auto clampCursor = [&]() {
        s.cx = std::clamp(s.cx, 0, S->cols - 1);
        s.cy = std::clamp(s.cy, 0, S->rows - 1);
        s.wrapPending = false;
    };
    switch (fin) {
    case 'A': s.cy = std::max(s.cy - n1, s.cy >= s.top ? s.top : 0); clampCursor(); break;
    case 'B': s.cy = std::min(s.cy + n1, s.cy <= s.bot ? s.bot : S->rows - 1); clampCursor(); break;
    case 'C': s.cx += n1; clampCursor(); break;
    case 'D': s.cx -= n1; clampCursor(); break;
    case 'E': s.cy += n1; s.cx = 0; clampCursor(); break;
    case 'F': s.cy -= n1; s.cx = 0; clampCursor(); break;
    case 'G': case '`': s.cx = n1 - 1; clampCursor(); break;
    case 'd': s.cy = n1 - 1; clampCursor(); break;
    case 'H': case 'f': s.cy = param(p, 0, 1) - 1; s.cx = param(p, 1, 1) - 1; clampCursor(); break;
    case 'J': {
        const int m = p.empty() || p[0] < 0 ? 0 : p[0];
        if (m == 0) {
            eraseCells(s.lines[(size_t)s.cy], s.cx, S->cols);
            for (int y = s.cy + 1; y < S->rows; y++) eraseCells(s.lines[(size_t)y], 0, S->cols);
        } else if (m == 1) {
            eraseCells(s.lines[(size_t)s.cy], 0, s.cx + 1);
            for (int y = 0; y < s.cy; y++) eraseCells(s.lines[(size_t)y], 0, S->cols);
        } else if (m == 2) {
            for (auto& l : s.lines) {
                eraseCells(l, 0, S->cols);
                l.wrapped = false;
            }
        } else if (m == 3) {
            S->scrollback.clear();
            S->viewOff = 0;
            clearSel();
        }
        break;
    }
    case 'K': {
        const int m = p.empty() || p[0] < 0 ? 0 : p[0];
        Line& l = s.lines[(size_t)s.cy];
        if (m == 0) eraseCells(l, s.cx, S->cols);
        else if (m == 1) eraseCells(l, 0, s.cx + 1);
        else eraseCells(l, 0, S->cols);
        if (m != 1) l.wrapped = false;
        break;
    }
    case 'X': eraseCells(s.lines[(size_t)s.cy], s.cx, s.cx + n1); break;
    case 'P': {
        auto& c = s.lines[(size_t)s.cy].c;
        const int k = std::min(n1, S->cols - s.cx);
        c.erase(c.begin() + s.cx, c.begin() + s.cx + k);
        c.insert(c.end(), (size_t)k, blank());
        break;
    }
    case '@': {
        auto& c = s.lines[(size_t)s.cy].c;
        const int k = std::min(n1, S->cols - s.cx);
        c.insert(c.begin() + s.cx, (size_t)k, blank());
        c.resize((size_t)S->cols);
        break;
    }
    case 'L':
    case 'M':
        if (s.cy >= s.top && s.cy <= s.bot) {
            const int saveTop = s.top;
            s.top = s.cy;
            const bool wasAlt = S->alt;
            S->alt = true;  // lines pushed out here never go to the scrollback
            if (fin == 'L') scrollDown(std::min(n1, s.bot - s.cy + 1));
            else scrollUp(std::min(n1, s.bot - s.cy + 1));
            S->alt = wasAlt;
            s.top = saveTop;
        }
        break;
    case 'S': scrollUp(n1); break;
    case 'T': scrollDown(n1); break;
    case 'r': {
        int t = param(p, 0, 1) - 1, b = param(p, 1, S->rows) - 1;
        t = std::clamp(t, 0, S->rows - 1);
        b = std::clamp(b, 0, S->rows - 1);
        if (t < b) {
            s.top = t;
            s.bot = b;
        } else {
            s.top = 0;
            s.bot = S->rows - 1;
        }
        s.cx = s.cy = 0;
        s.wrapPending = false;
        break;
    }
    case 'm': sgr(p); break;
    case 's': s.savedX = s.cx; s.savedY = s.cy; break;
    case 'u': s.cx = s.savedX; s.cy = s.savedY; clampCursor(); break;
    case 'n':
        if (param(p, 0, 0) == 6) {
            char b[32];
            snprintf(b, sizeof(b), "\x1b[%d;%dR", s.cy + 1, s.cx + 1);
            send(b);
        } else if (param(p, 0, 0) == 5) {
            send("\x1b[0n");
        }
        break;
    case 'c': send("\x1b[?1;0c"); break;
    }
}

void escFinal(char ch) {
    Screen& s = *S->scr;
    switch (ch) {
    case '7': s.savedX = s.cx; s.savedY = s.cy; break;
    case '8': s.cx = s.savedX; s.cy = s.savedY; s.wrapPending = false; break;
    case 'M':  // reverse index
        if (s.cy == s.top) scrollDown(1);
        else if (s.cy > 0) s.cy--;
        break;
    case 'D': lineFeed(); break;
    case 'E': s.cx = 0; lineFeed(); break;
    case 'c':
        S->pen = Cell();
        resetScreen(*S->scr);
        break;
    }
}

void oscDone() {
    // "0;title" or "2;title": the window title, shown in the header.
    size_t semi = S->osc.find(';');
    if (semi != std::string::npos) {
        std::string code = S->osc.substr(0, semi);
        if (code == "0" || code == "2") {
            std::string t = S->osc.substr(semi + 1);
            int n = MultiByteToWideChar(CP_UTF8, 0, t.data(), (int)t.size(), nullptr, 0);
            std::wstring w((size_t)n, L'\0');
            if (n) MultiByteToWideChar(CP_UTF8, 0, t.data(), (int)t.size(), &w[0], n);
            S->title = w;
        } else if (code == "9" && S->osc.compare(semi + 1, 2, "9;") == 0) {
            // "9;9;folder": the shell's current folder, sent by the prompt (see findShell).
            std::string f = S->osc.substr(semi + 3);
            if (f.size() >= 2 && f.front() == '"' && f.back() == '"') f = f.substr(1, f.size() - 2);
            int n = MultiByteToWideChar(CP_UTF8, 0, f.data(), (int)f.size(), nullptr, 0);
            std::wstring w((size_t)n, L'\0');
            if (n) MultiByteToWideChar(CP_UTF8, 0, f.data(), (int)f.size(), &w[0], n);
            if (!w.empty()) S->cwd = w;
            setBusy(S, false);  // the prompt is back: the command is done
        }
    }
    S->osc.clear();
}

void feedChar(uint32_t cp) {
    switch (S->state) {
    case 0:
        if (cp == 0x1b) {
            S->state = 1;
        } else if (cp == '\r') {
            S->scr->cx = 0;
            S->scr->wrapPending = false;
        } else if (cp == '\n' || cp == 0x0b || cp == 0x0c) {
            lineFeed();
        } else if (cp == '\b') {
            if (S->scr->cx > 0) S->scr->cx--;
            S->scr->wrapPending = false;
        } else if (cp == '\t') {
            S->scr->cx = std::min(S->cols - 1, (S->scr->cx / 8 + 1) * 8);
        } else if (cp >= 0x20 && cp != 0x7f) {
            putChar(cp < 0x10000 ? (wchar_t)cp : L'\xFFFD');
        }
        break;
    case 1:
        if (cp == '[') {
            S->state = 2;
            S->params.clear();
            S->csiPrivate = 0;
        } else if (cp == ']') {
            S->state = 3;
            S->osc.clear();
        } else if (cp == '(' || cp == ')' || cp == '*' || cp == '+') {
            S->state = 5;
        } else {
            escFinal((char)cp);
            S->state = 0;
        }
        break;
    case 2:
        if (cp >= 0x40 && cp <= 0x7e) {
            csi((char)cp);
            S->state = 0;
        } else if ((cp == '?' || cp == '>' || cp == '=' || cp == '<') && S->params.empty()) {
            S->csiPrivate = (char)cp;
        } else if (cp >= 0x20 && cp < 0x40) {
            if (S->params.size() < 256) S->params += (char)cp;
        } else {
            S->state = 0;  // malformed
        }
        break;
    case 3:
        if (cp == 0x07) {
            oscDone();
            S->state = 0;
        } else if (cp == 0x1b) {
            S->state = 4;
        } else if (S->osc.size() < 4096) {
            // keep it as UTF-8
            char b[4];
            int n = 0;
            if (cp < 0x80) b[n++] = (char)cp;
            else if (cp < 0x800) {
                b[n++] = (char)(0xC0 | (cp >> 6));
                b[n++] = (char)(0x80 | (cp & 0x3F));
            } else {
                b[n++] = (char)(0xE0 | (cp >> 12));
                b[n++] = (char)(0x80 | ((cp >> 6) & 0x3F));
                b[n++] = (char)(0x80 | (cp & 0x3F));
            }
            S->osc.append(b, (size_t)n);
        }
        break;
    case 4:  // ESC \ ends the OSC
        oscDone();
        S->state = 0;
        if (cp != '\\') feedChar(cp);
        break;
    case 5: S->state = 0; break;
    }
}

void feed(const std::string& bytes) {
    for (unsigned char b : bytes) {
        if (S->u8need) {
            if ((b & 0xC0) == 0x80) {
                S->u8cp = (S->u8cp << 6) | (b & 0x3F);
                if (--S->u8need == 0) feedChar(S->u8cp);
                continue;
            }
            S->u8need = 0;
            feedChar(0xFFFD);
        }
        if (b < 0x80) feedChar(b);
        else if ((b & 0xE0) == 0xC0) {
            S->u8cp = b & 0x1F;
            S->u8need = 1;
        } else if ((b & 0xF0) == 0xE0) {
            S->u8cp = b & 0x0F;
            S->u8need = 2;
        } else if ((b & 0xF8) == 0xF0) {
            S->u8cp = b & 0x07;
            S->u8need = 3;
        } else {
            feedChar(0xFFFD);
        }
    }
}

// ---- size

void computeSize(int& cols, int& rows) {
    RECT rc;
    GetClientRect(W.wnd, &rc);
    const int pad = W.cw / 2;
    cols = std::max(10, (int)(rc.right - 2 * pad) / std::max(1, W.cw));
    rows = std::max(2, (int)(rc.bottom - W.headerH - pad) / std::max(1, W.ch));
}

void resizeScreen(Screen& s, int cols, int rows) {
    // Keep the bottom of the screen (where the prompt is) when it gets shorter.
    if ((int)s.lines.size() > rows) {
        const int drop = std::min((int)s.lines.size() - rows, std::max(0, s.cy - rows + 1));
        for (int i = 0; i < drop; i++) {
            if (&s == &S->mainScr) S->scrollback.push_back(std::move(s.lines[(size_t)i]));
        }
        s.lines.erase(s.lines.begin(), s.lines.begin() + drop);
        s.cy -= drop;
        s.lines.resize((size_t)rows);
    }
    while ((int)s.lines.size() < rows) s.lines.push_back(Line());
    for (auto& l : s.lines) l.c.resize((size_t)cols, Cell());
    s.cx = std::clamp(s.cx, 0, cols - 1);
    s.cy = std::clamp(s.cy, 0, rows - 1);
    s.top = 0;
    s.bot = rows - 1;
    s.wrapPending = false;
}

void applySize() {
    // A minimized window (or a panel laid out with no room) has an empty
    // client area. Shrinking to the minimum size then would make the pseudo
    // console reflow everything to 10 columns and come back full of blank
    // lines when restored, so the size stays as it was until there is room.
    RECT rc;
    GetClientRect(W.wnd, &rc);
    if (IsIconic(GetAncestor(W.wnd, GA_ROOT)) || rc.right <= W.cw || rc.bottom <= W.headerH + W.ch) return;
    int cols, rows;
    computeSize(cols, rows);
    if (cols == S->cols && rows == S->rows) return;
    resizeScreen(S->mainScr, cols, rows);
    resizeScreen(S->altScr, cols, rows);
    S->cols = cols;
    S->rows = rows;
    S->viewOff = std::min<int>(S->viewOff, (int)S->scrollback.size());
    clearSel();
    if (S->running && S->hpc) pResize(S->hpc, COORD{(SHORT)cols, (SHORT)rows});
}

// ---- the shell process

// Run when the shell starts: the prompt (whatever the profile made it) also
// reports the current folder, as "ESC ] 9 ; 9 ; folder BEL", which is what
// the suggestions list files from. No double quotes in it: it is passed
// inside a quoted argument.
const wchar_t* const kShellInit =
    L"$global:__jnPrompt = $function:prompt; function global:prompt { "
    L"$l = $executionContext.SessionState.Path.CurrentLocation; $o = ''; "
    L"if ($l.Provider.Name -eq 'FileSystem') { $o = [string][char]27 + ']9;9;' + $l.ProviderPath + [string][char]7 }; "
    L"$o + (& $global:__jnPrompt) }";

std::wstring findShell() {
    const std::wstring args = std::wstring(L" -NoLogo -NoExit -Command \"") + kShellInit + L"\"";
    wchar_t buf[MAX_PATH];
    if (SearchPathW(nullptr, L"pwsh.exe", nullptr, MAX_PATH, buf, nullptr)) {
        S->shellName = L"PowerShell";
        return std::wstring(L"\"") + buf + L"\"" + args;
    }
    wchar_t sys[MAX_PATH];
    GetSystemDirectoryW(sys, MAX_PATH);
    S->shellName = L"Windows PowerShell";
    return std::wstring(L"\"") + sys + L"\\WindowsPowerShell\\v1.0\\powershell.exe\"" + args;
}

void stopShell() {
    if (!S->running && !S->hpc) return;
    S->running = false;
    S->gen = ++g_gen;  // replies from the old shell are ignored from now on
    if (S->inWrite) CloseHandle(S->inWrite);
    S->inWrite = nullptr;
    // Closing the pseudo console ends the shell and breaks the output pipe,
    // which ends the reader thread. It can wait for that pipe to be drained,
    // so it runs on a thread of its own.
    HPCON_ h = S->hpc;
    S->hpc = nullptr;
    if (h) std::thread([h]() { pClose(h); }).detach();
    if (S->process) {
        TerminateProcess(S->process, 0);
        CloseHandle(S->process);
        S->process = nullptr;
    }
}

bool startShell() {
    if (!loadApi()) {
        std::string msg = "\x1b[31mThe terminal needs Windows 10 version 1809 or later.\x1b[0m\r\n";
        feed(msg);
        return false;
    }
    stopShell();
    applySize();
    HANDLE inRead = nullptr, inWrite = nullptr, outRead = nullptr, outWrite = nullptr;
    if (!CreatePipe(&inRead, &inWrite, nullptr, 0) || !CreatePipe(&outRead, &outWrite, nullptr, 0)) return false;
    HPCON_ hpc = nullptr;
    if (FAILED(pCreate(COORD{(SHORT)S->cols, (SHORT)S->rows}, inRead, outWrite, 0, &hpc))) {
        CloseHandle(inRead);
        CloseHandle(inWrite);
        CloseHandle(outRead);
        CloseHandle(outWrite);
        return false;
    }
    SIZE_T sz = 0;
    InitializeProcThreadAttributeList(nullptr, 1, 0, &sz);
    std::vector<unsigned char> attrBuf(sz);
    auto* attrs = (LPPROC_THREAD_ATTRIBUTE_LIST)attrBuf.data();
    InitializeProcThreadAttributeList(attrs, 1, 0, &sz);
    UpdateProcThreadAttribute(attrs, 0, kAttrPseudoConsole, hpc, sizeof(hpc), nullptr, nullptr);
    STARTUPINFOEXW si = {};
    si.StartupInfo.cb = sizeof(si);
    si.lpAttributeList = attrs;
    PROCESS_INFORMATION pi = {};
    std::wstring cmd = findShell();
    const wchar_t* dir = !S->folder.empty() && GetFileAttributesW(S->folder.c_str()) != INVALID_FILE_ATTRIBUTES ? S->folder.c_str() : nullptr;
    BOOL ok = CreateProcessW(nullptr, &cmd[0], nullptr, nullptr, FALSE, EXTENDED_STARTUPINFO_PRESENT, nullptr, dir,
                             &si.StartupInfo, &pi);
    DeleteProcThreadAttributeList(attrs);
    // The pseudo console holds its own copies of these.
    CloseHandle(inRead);
    CloseHandle(outWrite);
    if (!ok) {
        pClose(hpc);
        CloseHandle(inWrite);
        CloseHandle(outRead);
        feed("\x1b[31mCould not start PowerShell.\x1b[0m\r\n");
        return false;
    }
    CloseHandle(pi.hThread);
    S->hpc = hpc;
    S->inWrite = inWrite;
    S->process = pi.hProcess;
    S->running = true;
    S->started = true;
    S->typed.clear();
    S->typedKnown = true;
    S->sug.clear();
    S->cwd = dir ? S->folder : std::wstring();
    const unsigned gen = S->gen = ++g_gen;
    HWND wnd = W.wnd;

    // Reader: output goes into this terminal's `pending`, the window parses
    // it. The thread keeps the terminal alive until the pipe closes, so a tab
    // closed in the meantime is no problem.
    std::shared_ptr<Term> self = termShared(S);
    std::thread([outRead, wnd, gen, self]() {
        char buf[16384];
        for (;;) {
            DWORD got = 0;
            if (!ReadFile(outRead, buf, sizeof(buf), &got, nullptr) || got == 0) break;
            bool first;
            {
                std::lock_guard<std::mutex> lk(self->mu);
                first = self->pending.empty();
                self->pending.append(buf, got);
            }
            if (first) PostMessageW(wnd, WM_TERM_OUTPUT, gen, 0);
        }
        CloseHandle(outRead);
    }).detach();
    // Watcher: tells the window when the shell exits.
    HANDLE proc = nullptr;
    DuplicateHandle(GetCurrentProcess(), pi.hProcess, GetCurrentProcess(), &proc, SYNCHRONIZE, FALSE, 0);
    if (proc)
        std::thread([proc, wnd, gen]() {
            WaitForSingleObject(proc, INFINITE);
            CloseHandle(proc);
            PostMessageW(wnd, WM_TERM_EXITED, gen, 0);
        }).detach();
    return true;
}

// ---- colours

COLORREF ansi(int i) {
    static const COLORREF dark[16] = {RGB(12, 12, 12),    RGB(197, 15, 31),  RGB(19, 161, 14),   RGB(193, 156, 0),
                                      RGB(0, 55, 218),    RGB(136, 23, 152), RGB(58, 150, 221),  RGB(204, 204, 204),
                                      RGB(118, 118, 118), RGB(231, 72, 86),  RGB(22, 198, 12),   RGB(249, 241, 165),
                                      RGB(59, 120, 255),  RGB(180, 0, 158),  RGB(97, 214, 214),  RGB(242, 242, 242)};
    static const COLORREF light[16] = {RGB(56, 58, 66),   RGB(228, 86, 73),  RGB(80, 161, 79),   RGB(193, 131, 1),
                                       RGB(1, 132, 188),  RGB(166, 38, 164), RGB(9, 151, 179),   RGB(160, 161, 167),
                                       RGB(79, 82, 93),   RGB(202, 18, 67),  RGB(56, 130, 55),   RGB(152, 104, 1),
                                       RGB(64, 120, 242), RGB(166, 38, 164), RGB(1, 132, 188),   RGB(9, 10, 11)};
    if (i < 16) return (W.pal.dark ? dark : light)[i];
    if (i < 232) {
        i -= 16;
        static const int lv[6] = {0, 95, 135, 175, 215, 255};
        return RGB(lv[(i / 36) % 6], lv[(i / 6) % 6], lv[i % 6]);
    }
    const int v = 8 + (i - 232) * 10;
    return RGB(v, v, v);
}

COLORREF resolve(uint32_t c, bool fg, bool bold) {
    if (c == kDefault) return fg ? W.pal.fg : W.pal.bg;
    if ((c >> 24) == 1) {
        int i = (int)(c & 0xFF);
        if (fg && bold && i < 8) i += 8;  // bold shows as the bright colour
        return ansi(i);
    }
    return (COLORREF)(c & 0xFFFFFF);
}

COLORREF mix(COLORREF a, COLORREF b, int pctA) {
    return RGB((GetRValue(a) * pctA + GetRValue(b) * (100 - pctA)) / 100,
               (GetGValue(a) * pctA + GetGValue(b) * (100 - pctA)) / 100,
               (GetBValue(a) * pctA + GetBValue(b) * (100 - pctA)) / 100);
}

// ---- drawing

const Line* lineAt(long long abs) {
    const long long sb = (long long)S->scrollback.size();
    if (abs < 0) return nullptr;
    if (abs < sb && !S->alt) return &S->scrollback[(size_t)abs];
    const long long r = S->alt ? abs - sb : abs - sb;
    if (r >= 0 && r < (long long)S->scr->lines.size()) return &S->scr->lines[(size_t)r];
    return nullptr;
}

long long topAbs() { return (long long)S->scrollback.size() - (S->alt ? 0 : S->viewOff); }

bool inSel(long long line, int col) {
    if (!S->hasSel) return false;
    long long a = S->selA, b = S->selB;
    int ac = S->selAc, bc = S->selBc;
    if (a > b || (a == b && ac > bc)) {
        std::swap(a, b);
        std::swap(ac, bc);
    }
    if (line < a || line > b) return false;
    if (line == a && col < ac) return false;
    if (line == b && col >= bc) return false;
    return true;
}

void paint() {
    PAINTSTRUCT ps;
    HDC wdc = BeginPaint(W.wnd, &ps);
    RECT rc;
    GetClientRect(W.wnd, &rc);
    HDC dc = CreateCompatibleDC(wdc);
    HBITMAP bmp = CreateCompatibleBitmap(wdc, std::max(1, (int)rc.right), std::max(1, (int)rc.bottom));
    HGDIOBJ ob = SelectObject(dc, bmp);

    auto fill = [&](int l, int t, int r, int b, COLORREF c) {
        RECT x = {l, t, r, b};
        SetBkColor(dc, c);
        ExtTextOutW(dc, 0, 0, ETO_OPAQUE, &x, L"", 0, nullptr);
    };
    fill(0, 0, rc.right, rc.bottom, W.pal.bg);

    // No header: a thin edge on top, which drags to resize.
    const int hh = W.headerH;
    fill(0, 0, rc.right, 1, W.pal.border);
    HGDIOBJ of = SelectObject(dc, W.font);
    W.closeRc = {};

    // The grid.
    SetBkMode(dc, OPAQUE);
    const int x0 = W.cw / 2, y0 = hh + W.cw / 4;
    std::vector<INT> dx((size_t)S->cols, W.cw);
    const long long top = topAbs();
    const Screen& s = *S->scr;
    const bool cursorHere = S->cursorVisible && (S->alt || S->viewOff == 0);
    for (int r = 0; r < S->rows; r++) {
        const Line* l = lineAt(top + r);
        if (!l) continue;
        const int y = y0 + r * W.ch;
        int c = 0;
        const int n = std::min<int>((int)l->c.size(), S->cols);
        while (c < n) {
            const Cell& first = l->c[(size_t)c];
            const bool sel = inSel(top + r, c);
            int e = c + 1;
            while (e < n) {
                const Cell& x = l->c[(size_t)e];
                if (x.fg != first.fg || x.bg != first.bg || x.fl != first.fl || inSel(top + r, e) != sel) break;
                e++;
            }
            COLORREF fg = resolve(first.fg, true, (first.fl & F_BOLD) != 0), bg = resolve(first.bg, false, false);
            if (first.fl & F_INVERSE) std::swap(fg, bg);
            if (first.fl & F_DIM) fg = mix(fg, bg, 60);
            if (sel) bg = W.pal.selection, fg = W.pal.fg;
            std::wstring text;
            for (int i = c; i < e; i++) text += l->c[(size_t)i].ch ? l->c[(size_t)i].ch : L' ';
            SelectObject(dc, (first.fl & F_BOLD) && W.bold ? W.bold : W.font);
            SetTextColor(dc, fg);
            SetBkColor(dc, bg);
            RECT cr = {x0 + c * W.cw, y, x0 + e * W.cw, y + W.ch};
            ExtTextOutW(dc, cr.left, y, ETO_OPAQUE | ETO_CLIPPED, &cr, text.c_str(), (UINT)text.size(), dx.data());
            if (first.fl & F_UNDER) fill(cr.left, y + W.ch - 1, cr.right, y + W.ch, fg);
            c = e;
        }
        // The cursor: a block when focused, an outline when not.
        if (cursorHere && top + r - (long long)S->scrollback.size() == s.cy && !S->alt ? true : (S->alt && cursorHere && r == s.cy)) {
            const int cx = x0 + std::min(s.cx, S->cols - 1) * W.cw;
            const COLORREF cc = W.pal.fg;
            if (W.focused && W.cursorOn) {
                const Cell& under = l->c[(size_t)std::min(s.cx, n - 1)];
                RECT cr = {cx, y, cx + W.cw, y + W.ch};
                SetBkColor(dc, cc);
                SetTextColor(dc, W.pal.bg);
                SelectObject(dc, W.font);
                wchar_t ch = under.ch ? under.ch : L' ';
                ExtTextOutW(dc, cx, y, ETO_OPAQUE | ETO_CLIPPED, &cr, &ch, 1, nullptr);
            } else if (!W.focused) {
                fill(cx, y, cx + W.cw, y + 1, cc);
                fill(cx, y + W.ch - 1, cx + W.cw, y + W.ch, cc);
                fill(cx, y, cx + 1, y + W.ch, cc);
                fill(cx + W.cw - 1, y, cx + W.cw, y + W.ch, cc);
            }
        }
    }
    // Names for the word being typed: a list under the cursor, or above it
    // when there is no room below.
    if (!S->sug.empty() && !S->alt && S->viewOff == 0) {
        const int count = (int)S->sug.size(), shown = std::min(count, kSugRows);
        const int first = std::clamp(S->sugSel - shown + 1, 0, count - shown);  // scrolls to keep the chosen one in view
        int chars = 12;
        for (int i = 0; i < shown; i++) {
            const Suggestion& g = S->sug[(size_t)(first + i)];
            chars = std::max(chars, (int)g.name.size() + (g.dir ? 1 : 0));
        }
        chars = std::min(chars, std::max(12, S->cols - 4));
        const int bw = (chars + 2) * W.cw + 2, bh = shown * W.ch + 2 + (count > shown ? W.ch : 0);
        int bx = x0 + std::min(s.cx, S->cols - 1) * W.cw - W.cw;
        bx = std::max(0, std::min(bx, (int)rc.right - bw));
        int by = y0 + (s.cy + 1) * W.ch;
        if (by + bh > rc.bottom) by = std::max(0, y0 + s.cy * W.ch - bh);
        fill(bx, by, bx + bw, by + bh, W.pal.ctlBorder);
        fill(bx + 1, by + 1, bx + bw - 1, by + bh - 1, W.pal.face);
        SetBkMode(dc, TRANSPARENT);
        SelectObject(dc, W.font);
        for (int i = 0; i < shown; i++) {
            const Suggestion& g = S->sug[(size_t)(first + i)];
            const int y = by + 1 + i * W.ch;
            if (first + i == S->sugSel) fill(bx + 1, y, bx + bw - 1, y + W.ch, W.pal.hot);
            std::wstring label = g.name;
            if (g.dir) label += L'\\';
            if ((int)label.size() > chars) {
                label.resize((size_t)chars - 1);
                label += L'\x2026';
            }
            SetTextColor(dc, g.dir ? W.pal.accent : W.pal.faceText);
            RECT tr = {bx + 1 + W.cw, y, bx + bw - 1, y + W.ch};
            ExtTextOutW(dc, tr.left, y, ETO_CLIPPED, &tr, label.c_str(), (UINT)label.size(), nullptr);
        }
        if (count > shown) {
            wchar_t more[48];
            swprintf(more, 48, L"%d of %d", S->sugSel + 1, count);
            SetTextColor(dc, W.pal.faceDim);
            RECT tr = {bx + 1 + W.cw, by + 1 + shown * W.ch, bx + bw - 1, by + bh - 1};
            ExtTextOutW(dc, tr.left, tr.top, ETO_CLIPPED, &tr, more, (UINT)wcslen(more), nullptr);
        }
        SetBkMode(dc, OPAQUE);
    }
    SelectObject(dc, of);
    BitBlt(wdc, 0, 0, rc.right, rc.bottom, dc, 0, 0, SRCCOPY);
    SelectObject(dc, ob);
    DeleteObject(bmp);
    DeleteDC(dc);
    EndPaint(W.wnd, &ps);
}

void invalidate() { InvalidateRect(W.wnd, nullptr, FALSE); }

// ---- selection and clipboard

bool cellAt(int x, int y, long long& line, int& col) {
    const int x0 = W.cw / 2, y0 = W.headerH + W.cw / 4;
    int r = (y - y0) / std::max(1, W.ch);
    if (y < y0) r = -1;
    r = std::clamp(r, 0, S->rows - 1);
    col = std::clamp((x - x0 + W.cw / 2) / std::max(1, W.cw), 0, S->cols);
    line = topAbs() + r;
    return true;
}

std::wstring selectedText() {
    long long a = S->selA, b = S->selB;
    int ac = S->selAc, bc = S->selBc;
    if (a > b || (a == b && ac > bc)) {
        std::swap(a, b);
        std::swap(ac, bc);
    }
    std::wstring out;
    for (long long ln = a; ln <= b; ln++) {
        const Line* l = lineAt(ln);
        if (!l) continue;
        const int from = ln == a ? ac : 0, to = ln == b ? bc : (int)l->c.size();
        std::wstring part;
        for (int i = from; i < to && i < (int)l->c.size(); i++) part += l->c[(size_t)i].ch ? l->c[(size_t)i].ch : L' ';
        if (!(l->wrapped && ln != b)) {
            while (!part.empty() && part.back() == L' ') part.pop_back();
        }
        out += part;
        if (ln != b && !l->wrapped) out += L"\r\n";
    }
    return out;
}

void copySelection() {
    std::wstring w = selectedText();
    if (w.empty() || !OpenClipboard(W.wnd)) return;
    EmptyClipboard();
    HGLOBAL h = GlobalAlloc(GMEM_MOVEABLE, (w.size() + 1) * sizeof(wchar_t));
    if (h) {
        memcpy(GlobalLock(h), w.c_str(), (w.size() + 1) * sizeof(wchar_t));
        GlobalUnlock(h);
        if (!SetClipboardData(CF_UNICODETEXT, h)) GlobalFree(h);
    }
    CloseClipboard();
}

void paste() {
    if (!OpenClipboard(W.wnd)) return;
    std::wstring w;
    if (HANDLE h = GetClipboardData(CF_UNICODETEXT)) {
        if (const wchar_t* p = (const wchar_t*)GlobalLock(h)) {
            w = p;
            GlobalUnlock(h);
        }
    }
    CloseClipboard();
    if (w.empty()) return;
    // Line breaks as Enter presses.
    std::wstring t;
    for (size_t i = 0; i < w.size(); i++) {
        if (w[i] == L'\r' && i + 1 < w.size() && w[i + 1] == L'\n') continue;
        t += w[i] == L'\n' ? L'\r' : w[i];
    }
    std::string s = utf8(t);
    if (S->bracketedPaste) s = "\x1b[200~" + s + "\x1b[201~";
    S->viewOff = 0;
    // One line of pasted text is part of what is being typed; more than one is not followed.
    if (t.find(L'\r') != std::wstring::npos || !S->typedKnown) typedLost();
    else S->typed += t;
    send(s);
    sugUpdate();
    invalidate();
}

// ---- keys

bool key(WPARAM vk) {
    const bool ctrl = GetKeyState(VK_CONTROL) < 0, shift = GetKeyState(VK_SHIFT) < 0, alt = GetKeyState(VK_MENU) < 0;
    const int mod = 1 + (shift ? 1 : 0) + (alt ? 2 : 0) + (ctrl ? 4 : 0);
    auto csiKey = [&](char fin) {
        char b[16];
        if (mod > 1) snprintf(b, sizeof(b), "\x1b[1;%d%c", mod, fin);
        else snprintf(b, sizeof(b), S->appCursor ? "\x1bO%c" : "\x1b[%c", fin);
        send(b);
    };
    auto tilde = [&](int n) {
        char b[16];
        if (mod > 1) snprintf(b, sizeof(b), "\x1b[%d;%d~", n, mod);
        else snprintf(b, sizeof(b), "\x1b[%d~", n);
        send(b);
    };
    if (vk != VK_TAB) W.eatTab = false;
    // While names are listed: Tab takes the chosen one, Up / Down choose, Esc puts the list away.
    if (!S->sug.empty() && !ctrl && !shift && !alt) {
        if (vk == VK_TAB) {
            sugAccept();
            W.eatTab = true;
            invalidate();
            return true;
        }
        if (vk == VK_DOWN || vk == VK_UP) {
            const int n = (int)S->sug.size();
            S->sugSel = (S->sugSel + (vk == VK_DOWN ? 1 : n - 1)) % n;
            invalidate();
            return true;
        }
        if (vk == VK_ESCAPE) {
            S->sugOff = true;
            sugClear();
            W.eatEsc = true;
            invalidate();
            return true;
        }
    }
    // Esc hides the panel (full-screen programs such as vim still get it).
    if (vk == VK_ESCAPE && !S->alt && !ctrl && !shift && !alt) {
        W.eatEsc = true;
        PostMessageW(W.parent, WM_APP_TERM, TERM_CLOSE, 0);
        return true;
    }
    // Scrolling back through output.
    if (shift && !ctrl && (vk == VK_PRIOR || vk == VK_NEXT) && !S->alt) {
        const int page = std::max(1, S->rows - 1);
        S->viewOff = std::clamp(S->viewOff + (vk == VK_PRIOR ? page : -page), 0, (int)S->scrollback.size());
        invalidate();
        return true;
    }
    if (ctrl && (vk == VK_OEM_3)) {  // Ctrl+`: the editor
        PostMessageW(W.parent, WM_APP_TERM, TERM_TOGGLE, 0);
        return true;
    }
    if (ctrl && shift && vk == 'C') {
        if (S->hasSel) copySelection();
        return true;
    }
    if (ctrl && (vk == 'V' || (shift && vk == 'V'))) {
        paste();
        return true;
    }
    if (ctrl && vk == 'C' && S->hasSel) {  // with a selection Ctrl+C copies; otherwise it interrupts
        copySelection();
        clearSel();
        invalidate();
        return true;
    }
    if (ctrl && vk == VK_INSERT) {
        if (S->hasSel) copySelection();
        return true;
    }
    if (shift && vk == VK_INSERT) {
        paste();
        return true;
    }
    // History, cursor and function keys change the line in ways the keys do not tell.
    if ((vk >= VK_PRIOR && vk <= VK_DOWN) || vk == VK_INSERT || vk == VK_DELETE || (vk >= VK_F1 && vk <= VK_F12)) {
        if (!S->sug.empty()) invalidate();
        typedLost();
    }
    switch (vk) {
    case VK_UP: csiKey('A'); return true;
    case VK_DOWN: csiKey('B'); return true;
    case VK_RIGHT: csiKey('C'); return true;
    case VK_LEFT: csiKey('D'); return true;
    case VK_HOME: csiKey('H'); return true;
    case VK_END: csiKey('F'); return true;
    case VK_INSERT: tilde(2); return true;
    case VK_DELETE: tilde(3); return true;
    case VK_PRIOR: tilde(5); return true;
    case VK_NEXT: tilde(6); return true;
    case VK_F1: case VK_F2: case VK_F3: case VK_F4: {
        char b[16];
        if (mod > 1) snprintf(b, sizeof(b), "\x1b[1;%d%c", mod, (char)('P' + (vk - VK_F1)));
        else snprintf(b, sizeof(b), "\x1bO%c", (char)('P' + (vk - VK_F1)));
        send(b);
        return true;
    }
    case VK_F5: tilde(15); return true;
    case VK_F6: tilde(17); return true;
    case VK_F7: tilde(18); return true;
    case VK_F8: tilde(19); return true;
    case VK_F9: tilde(20); return true;
    case VK_F10: tilde(21); return true;
    case VK_F11: tilde(23); return true;
    case VK_F12: tilde(24); return true;
    }
    return false;
}

void onChar(wchar_t ch, bool alt) {
    static wchar_t high = 0;
    if (ch == 0x1b && W.eatEsc) {
        W.eatEsc = false;
        return;
    }
    if (ch == L'\t' && W.eatTab) {
        W.eatTab = false;
        return;
    }
    if (!S->running) {
        if (ch == L'\r') startShell();
        return;
    }
    if (ch >= 0xD800 && ch <= 0xDBFF) {
        high = ch;
        return;
    }
    std::wstring w;
    if (ch >= 0xDC00 && ch <= 0xDFFF) {
        if (!high) return;
        w += high;
        high = 0;
    }
    w += ch == L'\b' ? L'\x7f' : ch;  // Backspace is DEL, as in other terminals
    if (ch == 0x7f) w = L"\x08";          // Ctrl+Backspace: delete a word
    std::string s = utf8(w);
    if (alt) s = "\x1b" + s;
    if (S->viewOff) {
        S->viewOff = 0;
        invalidate();
    }
    if (S->hasSel) {
        clearSel();
        invalidate();
    }
    // Follow the line being typed (see "what is being typed" above).
    const bool listed = !S->sug.empty();
    if (alt) {
        typedLost();
    } else if (ch == L'\r') {
        typedEntered();
        setBusy(S, true);
    } else if (ch == 0x03 || ch == 0x1b) {  // Ctrl+C and Esc clear the line
        typedReset();
    } else if (ch == L'\b') {
        if (S->typedKnown && !S->typed.empty()) {
            S->typed.pop_back();
            if (!S->typed.empty() && S->typed.back() >= 0xD800 && S->typed.back() <= 0xDBFF) S->typed.pop_back();
        }
        S->sugOff = false;
    } else if (ch >= 0x20 && ch != 0x7f) {
        if (S->typedKnown) S->typed += w;
        S->sugOff = false;
    } else if (ch == 0x16) {
        // Ctrl+V: what was pasted is followed in paste().
    } else {
        typedLost();  // Tab (the shell completes), Ctrl+Backspace and the other control keys
    }
    send(s);
    sugUpdate();
    if (listed || !S->sug.empty()) invalidate();
}

// ---- window

const UINT_PTR kBlinkTimer = 1;

LRESULT CALLBACK termProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {
    switch (msg) {
    case WM_ERASEBKGND: return 1;
    case WM_PAINT: paint(); return 0;
    case WM_SIZE:
        if (W.font) applySize();
        invalidate();
        return 0;
    case WM_GETDLGCODE: return DLGC_WANTALLKEYS | DLGC_WANTCHARS | DLGC_WANTTAB | DLGC_WANTARROWS;
    case WM_SETFOCUS: {
        W.focused = true;
        W.cursorOn = true;
        UINT t = GetCaretBlinkTime();
        if (t != INFINITE && t) SetTimer(hwnd, kBlinkTimer, t, nullptr);
        if (S->focusEvents) send("\x1b[I");
        invalidate();
        return 0;
    }
    case WM_KILLFOCUS:
        W.focused = false;
        KillTimer(hwnd, kBlinkTimer);
        if (S->focusEvents) send("\x1b[O");
        invalidate();
        return 0;
    case WM_TIMER:
        if (wp == kBlinkTimer) {
            W.cursorOn = !W.cursorOn;
            invalidate();
        }
        return 0;
    case WM_KEYDOWN:
        if (key(wp)) return 0;
        return 0;  // characters arrive as WM_CHAR
    case WM_SYSKEYDOWN:
        if (wp != VK_MENU && wp != VK_F4 && key(wp)) return 0;
        return DefWindowProcW(hwnd, msg, wp, lp);
    case WM_CHAR: onChar((wchar_t)wp, false); return 0;
    case WM_SYSCHAR: onChar((wchar_t)wp, true); return 0;  // Alt+letter: ESC then the letter
    case WM_TERM_OUTPUT: {
        // Output of any terminal, on show or not: it is parsed into its own screen.
        Term* t = termByGen((unsigned)wp);
        if (!t) return 0;
        std::string data;
        {
            std::lock_guard<std::mutex> lk(t->mu);
            data.swap(t->pending);
        }
        Term* shown = S;
        S = t;
        feed(data);
        S = shown;
        if (t == shown) {
            W.cursorOn = true;
            invalidate();
        }
        return 0;
    }
    case WM_TERM_EXITED: {
        Term* t = termByGen((unsigned)wp);
        if (!t) return 0;
        Term* shown = S;
        S = t;
        stopShell();
        setBusy(S, false);
        S->title.clear();
        S->typed.clear();
        S->sug.clear();
        feed("\r\n\x1b[90m[The shell has exited. Press Enter to start a new one.]\x1b[0m\r\n");
        S = shown;
        invalidate();
        return 0;
    }
    case WM_MOUSEWHEEL: {
        if (S->alt) {  // full-screen programs: the wheel is arrow keys
            const int n = GET_WHEEL_DELTA_WPARAM(wp) / WHEEL_DELTA * 3;
            for (int i = 0; i < std::abs(n); i++) send(n > 0 ? (S->appCursor ? "\x1bOA" : "\x1b[A") : (S->appCursor ? "\x1bOB" : "\x1b[B"));
            return 0;
        }
        int lines = 3;
        SystemParametersInfoW(SPI_GETWHEELSCROLLLINES, 0, &lines, 0);
        const int d = GET_WHEEL_DELTA_WPARAM(wp) * lines / WHEEL_DELTA;
        S->viewOff = std::clamp(S->viewOff + d, 0, (int)S->scrollback.size());
        invalidate();
        return 0;
    }
    case WM_SETCURSOR:
        if (LOWORD(lp) == HTCLIENT) {
            POINT pt;
            GetCursorPos(&pt);
            ScreenToClient(hwnd, &pt);
            const bool header = pt.y < W.headerH && !PtInRect(&W.closeRc, pt);
            SetCursor(LoadCursorW(nullptr, header || W.dragging ? IDC_SIZENS : pt.y < W.headerH ? IDC_ARROW : IDC_IBEAM));
            return TRUE;
        }
        break;
    case WM_LBUTTONDOWN: {
        SetFocus(hwnd);
        POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
        if (pt.y < W.headerH) {
            if (PtInRect(&W.closeRc, pt)) {
                PostMessageW(W.parent, WM_APP_TERM, TERM_CLOSE, 0);
                return 0;
            }
            RECT wr;
            GetWindowRect(hwnd, &wr);
            POINT sp = pt;
            ClientToScreen(hwnd, &sp);
            W.dragging = true;
            W.dragStartY = sp.y;
            W.dragStartH = wr.bottom - wr.top;
            SetCapture(hwnd);
            return 0;
        }
        long long line;
        int col;
        cellAt(pt.x, pt.y, line, col);
        S->selA = S->selB = line;
        S->selAc = S->selBc = col;
        S->selecting = true;
        S->hasSel = false;
        SetCapture(hwnd);
        invalidate();
        return 0;
    }
    case WM_LBUTTONDBLCLK: {  // a word
        POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
        if (pt.y < W.headerH) return 0;
        long long line;
        int col;
        cellAt(pt.x, pt.y, line, col);
        const Line* l = lineAt(line);
        if (!l) return 0;
        auto word = [&](int i) { wchar_t c = l->c[(size_t)i].ch; return c && c != L' ' && !wcschr(L"\"'()[]{}<>,;|", c); };
        int a = std::min(col, (int)l->c.size() - 1), b = a;
        if (a < 0 || !word(a)) return 0;
        while (a > 0 && word(a - 1)) a--;
        while (b < (int)l->c.size() && word(b)) b++;
        S->selA = S->selB = line;
        S->selAc = a;
        S->selBc = b;
        S->hasSel = true;
        invalidate();
        return 0;
    }
    case WM_MOUSEMOVE: {
        POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
        if (W.dragging) {
            POINT sp = pt;
            ClientToScreen(hwnd, &sp);
            PostMessageW(W.parent, WM_APP_TERM, TERM_RESIZE, W.dragStartH + (W.dragStartY - sp.y));
            return 0;
        }
        if (S->selecting) {
            if (pt.y < W.headerH && S->viewOff < (int)S->scrollback.size() && !S->alt) S->viewOff++;
            long long line;
            int col;
            cellAt(pt.x, pt.y, line, col);
            S->selB = line;
            S->selBc = col;
            S->hasSel = S->selA != S->selB || S->selAc != S->selBc;
            invalidate();
            return 0;
        }
        const bool hot = PtInRect(&W.closeRc, pt) != 0;
        if (hot != W.closeHot) {
            W.closeHot = hot;
            invalidate();
            TRACKMOUSEEVENT tme = {sizeof(tme), TME_LEAVE, hwnd, 0};
            TrackMouseEvent(&tme);
        }
        return 0;
    }
    case WM_MOUSELEAVE:
        if (W.closeHot) {
            W.closeHot = false;
            invalidate();
        }
        return 0;
    case WM_LBUTTONUP:
    case WM_CAPTURECHANGED:
        W.dragging = false;
        S->selecting = false;
        if (msg == WM_LBUTTONUP && GetCapture() == hwnd) ReleaseCapture();
        return 0;
    case WM_RBUTTONUP:  // as in the Windows console: copy the selection, or paste
        if (S->hasSel) {
            copySelection();
            clearSel();
            invalidate();
        } else {
            paste();
        }
        return 0;
    case WM_DROPFILES: {
        // Files and folders dropped here are typed at the prompt, quoted for PowerShell.
        HDROP drop = (HDROP)wp;
        std::wstring text;
        const UINT n = DragQueryFileW(drop, 0xFFFFFFFF, nullptr, 0);
        for (UINT i = 0; i < n; i++) {
            wchar_t path[32768];
            if (!DragQueryFileW(drop, i, path, 32768)) continue;
            std::wstring p = path;
            const bool plain = p.find_first_of(L" '\"`$&()[]{};,@#%") == std::wstring::npos;
            if (!text.empty()) text += L' ';
            if (plain) {
                text += p;
            } else {
                text += L'\'';
                for (wchar_t c : p) {
                    if (c == L'\'') text += c;
                    text += c;
                }
                text += L'\'';
            }
        }
        DragFinish(drop);
        if (!text.empty() && S->running) {
            S->viewOff = 0;
            if (S->typedKnown) S->typed += text;
            send(utf8(text));
            sugUpdate();
            invalidate();
        }
        SetForegroundWindow(W.parent);
        SetFocus(hwnd);
        return 0;
    }
    case WM_DESTROY: termShutdown(); return 0;
    }
    return DefWindowProcW(hwnd, msg, wp, lp);
}

}  // namespace

HWND termCreate(HWND parent, HINSTANCE inst) {
    if (W.wnd) return W.wnd;
    WNDCLASSEXW wc = {sizeof(wc)};
    wc.style = CS_DBLCLKS;
    wc.lpfnWndProc = termProc;
    wc.hInstance = inst;
    wc.hCursor = LoadCursorW(nullptr, IDC_IBEAM);
    wc.lpszClassName = kTermClass;
    RegisterClassExW(&wc);
    // An empty terminal is on show until a file's own is selected.
    g_terms.push_back(std::make_shared<Term>());
    S = g_terms.back().get();
    resetScreen(S->mainScr);
    resetScreen(S->altScr);
    W.parent = parent;
    W.wnd = CreateWindowExW(0, kTermClass, L"", WS_CHILD | WS_CLIPSIBLINGS, 0, 0, 0, 0, parent, nullptr, inst, nullptr);
    DragAcceptFiles(W.wnd, TRUE);
    return W.wnd;
}

void termSetStyle(HFONT font, HFONT uiFont, int cw, int ch, int headerH, const Palette& pal) {
    W.font = font;
    W.uiFont = uiFont;
    W.cw = std::max(1, cw);
    W.ch = std::max(1, ch);
    W.headerH = headerH;
    W.pal = pal;
    if (W.bold) DeleteObject(W.bold);
    LOGFONTW lf = {};
    GetObjectW(font, sizeof(lf), &lf);
    lf.lfWeight = FW_BOLD;
    W.bold = CreateFontIndirectW(&lf);
    if (W.wnd) {
        applySize();
        invalidate();
    }
}

void termSelect(UINT_PTR key, const std::wstring& folder) {
    if (!W.wnd || !S) return;
    Term* t = nullptr;
    for (auto& p : g_terms)
        if (p->key == key) t = p.get();
    if (!t) {
        g_terms.push_back(std::make_shared<Term>());
        t = g_terms.back().get();
        t->key = key;
        t->cols = S->cols;
        t->rows = S->rows;
        Term* shown = S;
        S = t;
        resetScreen(S->mainScr);
        resetScreen(S->altScr);
        S = shown;
    }
    if (t != S) {
        if (W.focused && S->focusEvents) send("\x1b[O");
        S->selecting = false;
        S = t;
        if (W.font) applySize();  // the panel may have been resized while this one was away
        if (W.focused && S->focusEvents) send("\x1b[I");
    }
    // The first time, the shell starts in the file's folder. One that has
    // exited stays as it is: its last words say how to start another.
    if (!S->started) {
        S->folder = folder;
        startShell();
    }
    W.cursorOn = true;
    invalidate();
}

void termClose(UINT_PTR key) {
    if (!S) return;
    for (size_t i = 0; i < g_terms.size(); i++) {
        if (g_terms[i]->key != key || key == 0) continue;
        Term* shown = S;
        S = g_terms[i].get();
        stopShell();
        const bool wasShown = S == shown;
        S = wasShown ? g_terms[0].get() : shown;  // back to the empty one until another is selected
        g_terms.erase(g_terms.begin() + (std::ptrdiff_t)i);
        if (wasShown && W.wnd) {
            if (W.font) applySize();
            invalidate();
        }
        return;
    }
}

bool termRunning() { return S && S->running; }

void termRun(const std::wstring& line) {
    if (!S || !S->running) return;
    S->viewOff = 0;
    typedReset();
    send("\x1b" + utf8(line) + "\r");  // Esc clears what was typed first
    setBusy(S, true);
    invalidate();
}

void termType(const std::wstring& text) {
    if (!S || !S->running || text.empty()) return;
    S->viewOff = 0;
    if (!S->typedKnown) typedLost();
    else S->typed += text;
    send(utf8(text));
    sugUpdate();
    invalidate();
}

bool termBusy(UINT_PTR key) {
    for (auto& p : g_terms)
        if (p->key == key) return p->running && p->busy;
    return false;
}

void termShutdown() {
    if (!S) return;
    Term* shown = S;
    for (auto& p : g_terms) {
        S = p.get();
        stopShell();
    }
    S = shown;
}
