// The app's tree (in place of Windows' SysTreeView32): the same messages
// (TVM_*) and notifications (TVN_*, NM_*, custom draw), drawn by the renderer.
// Rows are as high as the lists' rows, the whole row is lit when selected or
// under the mouse, branches open with a chevron, and an item's image number
// is drawn by the app's icon painter (uiIconPainter) at the size UITVM_SETICONSIZE gave.
#ifndef UNICODE
#define UNICODE
#endif
#define WIN32_LEAN_AND_MEAN
#ifndef NOMINMAX
#define NOMINMAX
#endif
#include <windows.h>

#include <unordered_map>
#include <unordered_set>
#include <wchar.h>

#include "ui_internal.h"

namespace ui {

namespace {

struct Node {
    Node* parent = nullptr;
    Node* first = nullptr;  // the first child
    Node* last = nullptr;
    Node* next = nullptr;
    Node* prev = nullptr;
    std::wstring text;
    LPARAM param = 0;
    UINT state = 0;
    int image = -1, selImage = -1;
    int children = 0;  // cChildren as given: 1 means "has children" even before they are there
};

struct Tree {
    std::unordered_set<Node*> all;
    Node* first = nullptr;  // the first item at the root
    Node* last = nullptr;
    Node* sel = nullptr;
    Node* drop = nullptr;
    Node* hot = nullptr;
    std::vector<Node*> vis;  // the rows shown when scrolled to the top: items whose parents are all open
    std::unordered_map<Node*, int> visAt;
    bool visDirty = true;
    int top = 0;
    int itemH = 0, indent = 0, iconSize = 0;
    COLORREF bk = CLR_INVALID, fg = CLR_INVALID;
    HFONT font = nullptr, boldFont = nullptr;
    // the mouse
    bool down = false, dragged = false;
    POINT downPt = {};
    Node* downNode = nullptr;
    bool tracking = false;
    // typing to find a row
    std::wstring typed;
    DWORD typedAt = 0;
    // editing a label
    HWND edit = nullptr;
    Node* editing = nullptr;
    // the info tip
    HoverTip tip;
    Node* tipFor = nullptr;
    bool bordered = false;
    // box selection (UITVM_SETBOX): corners in content coordinates (y from the top of the first row)
    bool boxOn = false, boxing = false, boxMoved = false, boxAdd = false;
    POINT boxFrom = {}, boxTo = {}, boxLast = {};
    Node* boxDown = nullptr;  // the row pressed beside (a click on it if no box comes)
    int boxA = -1, boxB = -2;
};
std::unordered_map<HWND, Tree> g_trees;
const UINT_PTR kTipTimer = 7;
const UINT_PTR kBoxTimer = 0x4A42;

LONG tvStyle(HWND h) { return GetWindowLongW(h, GWL_STYLE); }
Tree* treeOf(HWND h) {
    auto it = g_trees.find(h);
    return it == g_trees.end() ? nullptr : &it->second;
}
Node* valid(Tree& t, HTREEITEM i) {
    Node* n = (Node*)i;
    return n && t.all.count(n) ? n : nullptr;
}
HFONT tvFont(Tree& t) { return t.font ? t.font : ui::font; }
HFONT tvBold(Tree& t) {
    if (!t.font) return ui::bold ? ui::bold : ui::font;
    if (!t.boldFont) {
        LOGFONTW lf = {};
        GetObjectW(t.font, sizeof(lf), &lf);
        lf.lfWeight = FW_BOLD;
        t.boldFont = CreateFontIndirectW(&lf);
    }
    return t.boldFont ? t.boldFont : t.font;
}
int itemH(Tree& t) { return t.itemH > 0 ? t.itemH : rowH(); }
int indentW(Tree& t) { return t.indent > 0 ? t.indent : px(16); }
bool hasKids(const Node* n) { return n->first || n->children > 0; }
bool expanded(const Node* n) { return (n->state & TVIS_EXPANDED) != 0; }
int level(const Node* n) {
    int l = 0;
    for (const Node* p = n->parent; p; p = p->parent) l++;
    return l;
}

void buildVis(Tree& t) {
    if (!t.visDirty) return;
    t.vis.clear();
    t.visAt.clear();
    // Depth first, children only below open items.
    std::vector<Node*> stack;
    for (Node* n = t.last; n; n = n->prev) stack.push_back(n);
    while (!stack.empty()) {
        Node* n = stack.back();
        stack.pop_back();
        t.visAt[n] = (int)t.vis.size();
        t.vis.push_back(n);
        if (expanded(n))
            for (Node* k = n->last; k; k = k->prev) stack.push_back(k);
    }
    t.visDirty = false;
}

int visIndex(Tree& t, Node* n) {
    buildVis(t);
    auto it = t.visAt.find(n);
    return it == t.visAt.end() ? -1 : it->second;
}

int page(HWND h, Tree& t) {
    RECT rc;
    GetClientRect(h, &rc);
    return std::max(1, (int)rc.bottom / itemH(t));
}

void scrollbar(HWND h, Tree& t) {
    buildVis(t);
    const int pg = page(h, t), n = (int)t.vis.size();
    t.top = std::clamp(t.top, 0, std::max(0, n - pg));
    setVScroll(h, n, pg, t.top);
}

void changedShape(HWND h, Tree& t) {
    t.visDirty = true;
    scrollbar(h, t);
    redraw(h);
}

// The column of an item's content (its icon or text), in indents from the left.
int column(HWND h, const Node* n) {
    const LONG st = tvStyle(h);
    const int l = level(n);
    if (st & TVS_HASBUTTONS) return (st & TVS_LINESATROOT) ? l + 1 : l;
    return l;
}

int contentX(HWND h, Tree& t, const Node* n) { return px(4) + column(h, n) * indentW(t); }

int textX(HWND h, Tree& t, const Node* n) {
    int x = contentX(h, t, n);
    if (t.iconSize > 0 && (n->image >= 0 || n->selImage >= 0)) x += t.iconSize + px(3);
    else x += px(2);
    return x;
}

int labelW(Tree& t, const Node* n) { return textWidth(n->text, (n->state & TVIS_BOLD) ? tvBold(t) : tvFont(t)) + px(6); }

void fillItem(const Node* n, TVITEMW& it, UINT mask) {
    it.hItem = (HTREEITEM)n;
    if (mask & TVIF_PARAM) it.lParam = n->param;
    if (mask & TVIF_STATE) it.state = n->state & (it.stateMask ? it.stateMask : 0xFFFF);
    if (mask & TVIF_IMAGE) it.iImage = n->image;
    if (mask & TVIF_SELECTEDIMAGE) it.iSelectedImage = n->selImage;
    if (mask & TVIF_CHILDREN) it.cChildren = n->first ? 1 : n->children;
    if ((mask & TVIF_TEXT) && it.pszText && it.cchTextMax > 0) lstrcpynW(it.pszText, n->text.c_str(), it.cchTextMax);
}

void nmItem(const Node* n, TVITEMW& it) {
    it.mask = TVIF_HANDLE | TVIF_PARAM | TVIF_STATE;
    it.stateMask = 0xFFFF;
    if (n) {
        it.hItem = (HTREEITEM)n;
        it.lParam = n->param;
        it.state = n->state;
    }
}

void ensureVisible(HWND h, Tree& t, Node* n);

// Opens or closes a branch. `user`: the mouse or the keyboard asked (always notified);
// otherwise TVM_EXPAND, which notifies only the first time (as Windows does).
bool expand(HWND h, Tree& t, Node* n, UINT action, bool user) {
    if (!n) return false;
    const UINT what = action & 3;
    bool open = expanded(n);
    bool want = what == TVE_EXPAND ? true : what == TVE_COLLAPSE ? false : what == TVE_TOGGLE ? !open : open;
    if (want == open && !(action & TVE_COLLAPSERESET)) return true;
    const bool tell = user || !(n->state & TVIS_EXPANDEDONCE);
    if (tell && !(action & TVE_COLLAPSERESET)) {
        NMTREEVIEWW nm = {};
        nm.action = want ? TVE_EXPAND : TVE_COLLAPSE;
        nmItem(n, nm.itemNew);
        if (notify(h, TVN_ITEMEXPANDINGW, &nm.hdr)) return false;
        if (!treeOf(h) || !valid(*treeOf(h), (HTREEITEM)n)) return false;
    }
    if (want) {
        n->state |= TVIS_EXPANDED | TVIS_EXPANDEDONCE;
    } else {
        n->state &= ~TVIS_EXPANDED;
        // The selection inside a branch that closes goes to the branch.
        for (Node* p = t.sel ? t.sel->parent : nullptr; p; p = p->parent)
            if (p == n) {
                Node* old = t.sel;
                t.sel = n;
                NMTREEVIEWW sc = {};
                sc.action = TVC_UNKNOWN;
                nmItem(old, sc.itemOld);
                nmItem(n, sc.itemNew);
                notify(h, TVN_SELCHANGEDW, &sc.hdr);
                break;
            }
        if (action & TVE_COLLAPSERESET) {
            // The children go, and the branch is as new.
            std::vector<Node*> gone;
            std::vector<Node*> stack;
            for (Node* k = n->first; k; k = k->next) stack.push_back(k);
            while (!stack.empty()) {
                Node* k = stack.back();
                stack.pop_back();
                gone.push_back(k);
                for (Node* c = k->first; c; c = c->next) stack.push_back(c);
            }
            for (Node* k : gone) {
                if (t.sel == k) t.sel = nullptr;
                if (t.drop == k) t.drop = nullptr;
                if (t.hot == k) t.hot = nullptr;
                if (t.tipFor == k) t.tipFor = nullptr;
                t.all.erase(k);
                delete k;
            }
            n->first = n->last = nullptr;
            n->state &= ~TVIS_EXPANDEDONCE;
        }
    }
    changedShape(h, t);
    if (tell && !(action & TVE_COLLAPSERESET)) {
        NMTREEVIEWW nm = {};
        nm.action = want ? TVE_EXPAND : TVE_COLLAPSE;
        nmItem(n, nm.itemNew);
        notify(h, TVN_ITEMEXPANDEDW, &nm.hdr);
    }
    return true;
}

void ensureVisible(HWND h, Tree& t, Node* n) {
    if (!n) return;
    for (Node* p = n->parent; p; p = p->parent)
        if (!expanded(p)) {
            std::vector<Node*> chain;
            for (Node* q = n->parent; q; q = q->parent) chain.push_back(q);
            for (size_t i = chain.size(); i-- > 0;) expand(h, t, chain[i], TVE_EXPAND, false);
            break;
        }
    Tree* tt = treeOf(h);
    if (!tt) return;
    const int i = visIndex(*tt, n), pg = page(h, *tt);
    if (i < 0) return;
    if (i < tt->top) tt->top = i;
    else if (i >= tt->top + pg) tt->top = i - pg + 1;
    scrollbar(h, *tt);
    redraw(h);
}

// Selects n (null: none). False when the parent said no (TVN_SELCHANGING).
bool selectNode(HWND h, Tree& t, Node* n, UINT how) {
    if (n == t.sel) {
        if (n) ensureVisible(h, t, n);
        return true;
    }
    NMTREEVIEWW nm = {};
    nm.action = how;
    nmItem(t.sel, nm.itemOld);
    nmItem(n, nm.itemNew);
    if (notify(h, TVN_SELCHANGINGW, &nm.hdr)) return false;
    Tree* tt = treeOf(h);
    if (!tt) return false;
    if (n && !valid(*tt, (HTREEITEM)n)) return false;
    Node* old = tt->sel && valid(*tt, (HTREEITEM)tt->sel) ? tt->sel : nullptr;
    if (old) old->state &= ~TVIS_SELECTED;
    tt->sel = n;
    if (n) n->state |= TVIS_SELECTED;
    if (n) ensureVisible(h, *tt, n);
    redraw(h);
    nmItem(old, nm.itemOld);
    nmItem(n, nm.itemNew);
    notify(h, TVN_SELCHANGEDW, &nm.hdr);
    return true;
}

void unlink(Tree& t, Node* n) {
    Node*& head = n->parent ? n->parent->first : t.first;
    Node*& tail = n->parent ? n->parent->last : t.last;
    if (n->prev) n->prev->next = n->next;
    else head = n->next;
    if (n->next) n->next->prev = n->prev;
    else tail = n->prev;
    n->prev = n->next = nullptr;
}

void deleteNode(HWND h, Tree& t, Node* n) {
    std::vector<Node*> gone;
    std::vector<Node*> stack = {n};
    while (!stack.empty()) {
        Node* k = stack.back();
        stack.pop_back();
        gone.push_back(k);
        for (Node* c = k->first; c; c = c->next) stack.push_back(c);
    }
    unlink(t, n);
    for (Node* k : gone) {
        if (t.sel == k) t.sel = nullptr;
        if (t.drop == k) t.drop = nullptr;
        if (t.hot == k) t.hot = nullptr;
        if (t.downNode == k) t.downNode = nullptr;
        if (t.tipFor == k) t.tipFor = nullptr;
        if (t.editing == k && t.edit) {
            t.editing = nullptr;
            DestroyWindow(t.edit);
            t.edit = nullptr;
        }
        t.all.erase(k);
        delete k;
    }
    changedShape(h, t);
}

void deleteAll(HWND h, Tree& t) {
    if (t.edit) {
        HWND e = t.edit;
        t.edit = nullptr;
        t.editing = nullptr;
        DestroyWindow(e);
    }
    for (Node* n : t.all) delete n;
    t.all.clear();
    t.first = t.last = t.sel = t.drop = t.hot = t.downNode = t.tipFor = nullptr;
    t.top = 0;
    t.tip.hide();
    changedShape(h, t);
}

Node* insert(HWND h, Tree& t, const TVINSERTSTRUCTW& is) {
    Node* parent = is.hParent == TVI_ROOT || !is.hParent ? nullptr : valid(t, is.hParent);
    if (is.hParent && is.hParent != TVI_ROOT && !parent) return nullptr;
    Node* n = new Node;
    const TVITEMW& it = is.item;
    if ((it.mask & TVIF_TEXT) && it.pszText && it.pszText != LPSTR_TEXTCALLBACKW) n->text = it.pszText;
    if (it.mask & TVIF_PARAM) n->param = it.lParam;
    if (it.mask & TVIF_IMAGE) n->image = it.iImage;
    n->selImage = (it.mask & TVIF_SELECTEDIMAGE) ? it.iSelectedImage : n->image;
    if (it.mask & TVIF_CHILDREN) n->children = it.cChildren == I_CHILDRENCALLBACK ? 1 : it.cChildren;
    if (it.mask & TVIF_STATE) n->state = it.state & it.stateMask & ~TVIS_SELECTED;
    n->parent = parent;
    Node*& head = parent ? parent->first : t.first;
    Node*& tail = parent ? parent->last : t.last;
    Node* after = nullptr;  // null: first
    if (is.hInsertAfter == TVI_FIRST) {
        after = nullptr;
    } else if (is.hInsertAfter == TVI_LAST || !is.hInsertAfter) {
        after = tail;
    } else if (is.hInsertAfter == TVI_SORT) {
        after = nullptr;
        for (Node* k = head; k; k = k->next) {
            if (lstrcmpiW(k->text.c_str(), n->text.c_str()) > 0) break;
            after = k;
        }
    } else {
        after = valid(t, is.hInsertAfter);
        if (!after || after->parent != parent) after = tail;
    }
    n->prev = after;
    n->next = after ? after->next : head;
    if (n->next) n->next->prev = n;
    else tail = n;
    if (after) after->next = n;
    else head = n;
    t.all.insert(n);
    // Only what is shown changes the rows: a child of a closed branch does not.
    bool shown = true;
    for (Node* p = parent; p; p = p->parent)
        if (!expanded(p)) shown = false;
    t.visDirty = true;
    if (shown) {
        scrollbar(h, t);
        redraw(h);
    } else if (parent) {
        redraw(h);  // (its chevron)
    }
    return n;
}

Node* nextItem(HWND h, Tree& t, UINT how, Node* n) {
    buildVis(t);
    switch (how) {
    case TVGN_ROOT: return t.first;
    case TVGN_NEXT: return n ? n->next : nullptr;
    case TVGN_PREVIOUS: return n ? n->prev : nullptr;
    case TVGN_PARENT: return n ? n->parent : nullptr;
    case TVGN_CHILD: return n ? n->first : t.first;
    case TVGN_FIRSTVISIBLE: return t.top < (int)t.vis.size() ? t.vis[(size_t)t.top] : nullptr;
    case TVGN_LASTVISIBLE: return t.vis.empty() ? nullptr : t.vis.back();
    case TVGN_NEXTVISIBLE: {
        const int i = n ? visIndex(t, n) : -1;
        return i >= 0 && i + 1 < (int)t.vis.size() ? t.vis[(size_t)i + 1] : nullptr;
    }
    case TVGN_PREVIOUSVISIBLE: {
        const int i = n ? visIndex(t, n) : -1;
        return i > 0 ? t.vis[(size_t)i - 1] : nullptr;
    }
    case TVGN_CARET: return t.sel;
    case TVGN_DROPHILITE: return t.drop;
    }
    (void)h;
    return nullptr;
}

// What is at a point of the window.
Node* hit(HWND h, Tree& t, POINT pt, UINT* flags) {
    RECT rc;
    GetClientRect(h, &rc);
    UINT f = 0;
    Node* n = nullptr;
    if (pt.y < 0) f = TVHT_ABOVE;
    else if (pt.y >= rc.bottom) f = TVHT_BELOW;
    else if (pt.x < 0) f = TVHT_TOLEFT;
    else if (pt.x >= rc.right) f = TVHT_TORIGHT;
    else {
        buildVis(t);
        const int i = t.top + pt.y / itemH(t);
        if (i >= 0 && i < (int)t.vis.size()) {
            n = t.vis[(size_t)i];
            const int cx = contentX(h, t, n), tx = textX(h, t, n);
            const int ind = indentW(t);
            const bool button = (tvStyle(h) & TVS_HASBUTTONS) && hasKids(n) && column(h, n) > 0;
            if (button && pt.x >= cx - ind && pt.x < cx) f = TVHT_ONITEMBUTTON;
            else if (pt.x < cx) f = TVHT_ONITEMINDENT;
            else if (pt.x < tx) f = TVHT_ONITEMICON;
            else if (pt.x < tx + labelW(t, n)) f = TVHT_ONITEMLABEL;
            else f = TVHT_ONITEMRIGHT;
        } else {
            f = TVHT_NOWHERE;
        }
    }
    if (flags) *flags = f;
    return n;
}

// ---- editing a label

void endEdit(HWND h, bool cancel);

LRESULT CALLBACK labelEditProc(HWND e, UINT msg, WPARAM wp, LPARAM lp, UINT_PTR id, DWORD_PTR) {
    HWND tree = (HWND)id;
    switch (msg) {
    case WM_GETDLGCODE: return DLGC_WANTALLKEYS | DefSubclassProc(e, msg, wp, lp);
    case WM_KEYDOWN:
        if (wp == VK_RETURN || wp == VK_ESCAPE) {
            endEdit(tree, wp == VK_ESCAPE);
            return 0;
        }
        break;
    case WM_CHAR:
        if (wp == VK_RETURN || wp == VK_ESCAPE) return 0;
        break;
    case WM_KILLFOCUS: {
        const LRESULT r = DefSubclassProc(e, msg, wp, lp);
        PostMessageW(tree, TVM_ENDEDITLABELNOW, FALSE, 0);
        return r;
    }
    case WM_NCDESTROY: RemoveWindowSubclass(e, labelEditProc, id); break;
    }
    return DefSubclassProc(e, msg, wp, lp);
}

HWND beginEdit(HWND h, Tree& t, Node* n) {
    if (!n) return nullptr;
    if (t.edit) endEdit(h, false);
    Tree* tt = treeOf(h);
    if (!tt || !valid(*tt, (HTREEITEM)n)) return nullptr;
    ensureVisible(h, *tt, n);
    const int i = visIndex(*tt, n);
    if (i < 0) return nullptr;
    RECT rc;
    GetClientRect(h, &rc);
    const int ih = itemH(*tt), y = (i - tt->top) * ih, x = textX(h, *tt, n) - px(2);
    HWND e = CreateWindowExW(0, UI_EDIT, n->text.c_str(), WS_CHILD | ES_AUTOHSCROLL, x, y, std::max<int>(px(60), rc.right - x - px(2)), ih,
                             h, (HMENU)(UINT_PTR)1, inst, nullptr);
    if (!e) return nullptr;
    SendMessageW(e, WM_SETFONT, (WPARAM)tvFont(*tt), FALSE);
    tt->edit = e;
    tt->editing = n;
    NMTVDISPINFOW di = {};
    di.item.mask = TVIF_HANDLE | TVIF_PARAM | TVIF_TEXT | TVIF_STATE;
    di.item.hItem = (HTREEITEM)n;
    di.item.lParam = n->param;
    di.item.state = n->state;
    di.item.pszText = (LPWSTR)n->text.c_str();
    di.item.cchTextMax = (int)n->text.size() + 1;
    if (notify(h, TVN_BEGINLABELEDITW, &di.hdr)) {  // not this one
        Tree* again = treeOf(h);
        if (again && again->edit == e) {
            again->edit = nullptr;
            again->editing = nullptr;
        }
        DestroyWindow(e);
        return nullptr;
    }
    if (!IsWindow(e)) return nullptr;
    SetWindowSubclass(e, labelEditProc, (UINT_PTR)h, 0);
    SendMessageW(e, EM_SETSEL, 0, -1);
    ShowWindow(e, SW_SHOW);
    SetFocus(e);
    return e;
}

void endEdit(HWND h, bool cancel) {
    Tree* t = treeOf(h);
    if (!t || !t->edit) return;
    HWND e = t->edit;
    Node* n = t->editing && valid(*t, (HTREEITEM)t->editing) ? t->editing : nullptr;
    t->edit = nullptr;
    t->editing = nullptr;
    std::wstring s = windowText(e);
    if (n) {
        NMTVDISPINFOW di = {};
        di.item.mask = TVIF_HANDLE | TVIF_PARAM | TVIF_TEXT;
        di.item.hItem = (HTREEITEM)n;
        di.item.lParam = n->param;
        di.item.pszText = cancel ? nullptr : &s[0];
        di.item.cchTextMax = (int)s.size() + 1;
        if (cancel) s.clear();
        const bool keep = notify(h, TVN_ENDLABELEDITW, &di.hdr) != 0;
        Tree* again = treeOf(h);
        if (keep && !cancel && again && valid(*again, (HTREEITEM)n)) n->text = s.c_str();
    }
    const bool hadFocus = GetFocus() == e;
    DestroyWindow(e);
    if (hadFocus && IsWindow(h)) SetFocus(h);
    redraw(h);
}

// ---- drawing

void paintTree(HWND h, Tree& t, HDC dc, const RECT& rc) {
    buildVis(t);
    const COLORREF bk = t.bk != CLR_INVALID && t.bk != CLR_NONE ? t.bk : P.bg;
    const COLORREF fg = t.fg != CLR_INVALID && t.fg != CLR_NONE ? t.fg : P.fg;
    fill(dc, rc.left, rc.top, rc.right, rc.bottom, bk);
    const LONG st = tvStyle(h);
    const bool focus = GetFocus() == h || (t.edit && GetFocus() == t.edit);
    const bool showSel = focus || (st & TVS_SHOWSELALWAYS);
    NMTVCUSTOMDRAW cd = {};
    cd.nmcd.dwDrawStage = CDDS_PREPAINT;
    cd.nmcd.hdc = dc;
    cd.nmcd.rc = rc;
    const LRESULT whole = notify(h, NM_CUSTOMDRAW, &cd.nmcd.hdr);
    Tree* tt = treeOf(h);
    if (!tt || (whole & CDRF_SKIPDEFAULT)) return;
    const int ih = itemH(*tt), ind = indentW(*tt);
    const int rows = page(h, *tt) + 1;
    for (int i = tt->top; i < (int)tt->vis.size() && i < tt->top + rows; i++) {
        Node* n = tt->vis[(size_t)i];
        const RECT row = {rc.left, (i - tt->top) * ih, rc.right, (i - tt->top + 1) * ih};
        const bool sel = n == tt->sel, hot = n == tt->hot && (st & TVS_TRACKSELECT), drop = n == tt->drop;
        // The row's fill first: what the parent draws in its turn goes over it.
        if ((sel && showSel) || drop) fill(dc, row.left, row.top, row.right, row.bottom, focus || drop ? P.selection : blendc(P.selection, bk, 0.55f));
        else if (hot) fill(dc, row.left, row.top, row.right, row.bottom, P.hot);
        UINT itemState = 0;
        if (sel) itemState |= CDIS_SELECTED;
        if (sel && focus) itemState |= CDIS_FOCUS;
        if (hot) itemState |= CDIS_HOT;
        LRESULT res = CDRF_DODEFAULT;
        cd.clrText = fg;
        cd.clrTextBk = bk;
        if (whole & CDRF_NOTIFYITEMDRAW) {
            cd.nmcd.dwDrawStage = CDDS_ITEMPREPAINT;
            cd.nmcd.rc = row;
            cd.nmcd.dwItemSpec = (DWORD_PTR)n;
            cd.nmcd.uItemState = itemState;
            cd.nmcd.lItemlParam = n->param;
            cd.iLevel = level(n);
            res = notify(h, NM_CUSTOMDRAW, &cd.nmcd.hdr);
            tt = treeOf(h);
            if (!tt || !valid(*tt, (HTREEITEM)n)) return;
            if (res & CDRF_SKIPDEFAULT) continue;
        }
        const int cx = contentX(h, *tt, n);
        // The chevron of a branch.
        if ((st & TVS_HASBUTTONS) && hasKids(n) && column(h, n) > 0) {
            const float mx = (float)(cx - ind / 2) - (float)px(1), my = (float)(row.top + row.bottom) / 2.0f;
            chevron(dc, mx, my, (float)px(8), expanded(n) ? 1 : 0, P.dim);
        }
        int x = cx;
        if (tt->iconSize > 0 && (n->image >= 0 || n->selImage >= 0)) {
            const int img = sel && n->selImage >= 0 ? n->selImage : (expanded(n) && n->selImage >= 0 && hasKids(n) ? n->selImage : n->image);
            const int s = tt->iconSize, y = (row.top + row.bottom - s) / 2;
            if (iconPainter && img >= 0) iconPainter(dc, RECT{x, y, x + s, y + s}, img);
            x += s + px(3);
        } else {
            x += px(2);
        }
        if (!(tt->edit && tt->editing == n)) {
            const HFONT f = (n->state & TVIS_BOLD) ? tvBold(*tt) : tvFont(*tt);
            const COLORREF tc = (n->state & TVIS_CUT) ? blendc(cd.clrText, bk, 0.5f) : cd.clrText;
            text(dc, RECT{x, row.top, row.right - px(4), row.bottom}, n->text, tc, DT_LEFT, f);
        }
        if (res & CDRF_NOTIFYPOSTPAINT) {
            cd.nmcd.dwDrawStage = CDDS_ITEMPOSTPAINT;
            cd.nmcd.rc = row;
            cd.nmcd.dwItemSpec = (DWORD_PTR)n;
            cd.nmcd.uItemState = itemState;
            cd.nmcd.lItemlParam = n->param;
            notify(h, NM_CUSTOMDRAW, &cd.nmcd.hdr);
            tt = treeOf(h);
            if (!tt) return;
        }
    }
    if (tt->boxing && tt->boxMoved) {  // the box: see-through, with an edge
        int ox = 0, oy = 0;
        if (gfx::DrawList* L = vg::target(dc, &ox, &oy)) {
            const int ih = itemH(*tt);
            const float x0 = (float)std::min(tt->boxFrom.x, tt->boxTo.x), x1 = (float)std::max(tt->boxFrom.x, tt->boxTo.x);
            const float y0 = (float)(std::min(tt->boxFrom.y, tt->boxTo.y) - tt->top * ih), y1 = (float)(std::max(tt->boxFrom.y, tt->boxTo.y) - tt->top * ih);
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
    if (tt->bordered) frame(dc, rc, P.ctlBorder);
}

// The rows the box covers go to the parent (UITVN_BOX).
void boxTell(HWND h, Tree& t, bool done) {
    buildVis(t);
    const int ih = itemH(t), n = (int)t.vis.size();
    const int y0 = std::min(t.boxFrom.y, t.boxTo.y), y1 = std::max(t.boxFrom.y, t.boxTo.y);
    int a = std::max(0, y0 / ih), b = std::min(n - 1, y1 / ih);
    if (y1 < 0 || a > n - 1) {
        a = -1;
        b = -2;
    }
    if (!done && a == t.boxA && b == t.boxB) {
        redraw(h);
        return;
    }
    t.boxA = a;
    t.boxB = b;
    std::vector<HTREEITEM> items;
    for (int k = std::max(0, a); k <= b; k++) items.push_back((HTREEITEM)t.vis[(size_t)k]);
    NMUIBOX nm = {};
    nm.items = items.data();
    nm.count = (int)items.size();
    nm.add = t.boxAdd;
    nm.done = done;
    notify(h, UITVN_BOX, &nm.hdr);
    redraw(h);
}

void boxMove(HWND h, Tree& t, POINT pt) {
    t.boxLast = pt;
    t.boxTo = {pt.x, pt.y + t.top * itemH(t)};
    if (!t.boxMoved && (abs(t.boxTo.x - t.boxFrom.x) > GetSystemMetrics(SM_CXDRAG) || abs(t.boxTo.y - t.boxFrom.y) > GetSystemMetrics(SM_CYDRAG)))
        t.boxMoved = true;
    if (t.boxMoved) boxTell(h, t, false);
}

void setHot(HWND h, Tree& t, Node* n) {
    if (n == t.hot) return;
    t.hot = n;
    if (tvStyle(h) & TVS_TRACKSELECT) redraw(h);
}

// Typing finds the next row whose label starts with what was typed (within a second).
void typeToFind(HWND h, Tree& t, wchar_t c) {
    const DWORD now = GetTickCount();
    if (now - t.typedAt > 1000) t.typed.clear();
    t.typedAt = now;
    t.typed += c;
    buildVis(t);
    if (t.vis.empty()) return;
    const int n = (int)t.vis.size();
    int from = t.sel ? visIndex(t, t.sel) : 0;
    if (from < 0) from = 0;
    if (t.typed.size() == 1) from++;  // a new search starts after the selected row
    for (int k = 0; k < n; k++) {
        Node* x = t.vis[(size_t)((from + k) % n)];
        if (x->text.size() >= t.typed.size() && _wcsnicmp(x->text.c_str(), t.typed.c_str(), t.typed.size()) == 0) {
            selectNode(h, t, x, TVC_BYKEYBOARD);
            return;
        }
    }
}

}  // namespace

LRESULT CALLBACK treeProc(HWND h, UINT msg, WPARAM wp, LPARAM lp) {
    if (msg == WM_NCCREATE) {
        g_trees[h] = Tree();
        g_trees[h].bordered = takeFrame(h);
    }
    Tree* tp = treeOf(h);
    if (!tp) return DefWindowProcW(h, msg, wp, lp);
    Tree& t = *tp;
    switch (msg) {
    case WM_NCDESTROY: {
        for (Node* n : t.all) delete n;
        if (t.boldFont) DeleteObject(t.boldFont);
        if (t.tip.tip) DestroyWindow(t.tip.tip);
        g_trees.erase(h);
        return DefWindowProcW(h, msg, wp, lp);
    }
    case WM_ERASEBKGND: return 1;
    case WM_PAINT: paint(h, [&](HDC dc, const RECT& rc) { paintTree(h, t, dc, rc); }); return 0;
    case WM_SIZE: scrollbar(h, t); redraw(h); return 0;
    case WM_SETFONT:
        t.font = (HFONT)wp;
        if (t.boldFont) DeleteObject(t.boldFont);
        t.boldFont = nullptr;
        if (lp) redraw(h);
        return 0;
    case WM_GETFONT: return (LRESULT)t.font;
    case WM_GETDLGCODE: return DLGC_WANTARROWS | DLGC_WANTCHARS;
    case WM_SETFOCUS:
    case WM_KILLFOCUS: {
        NMHDR nm = {};
        notify(h, msg == WM_SETFOCUS ? NM_SETFOCUS : NM_KILLFOCUS, &nm);
        redraw(h);
        return 0;
    }
    case WM_VSCROLL:
        buildVis(t);
        t.top = vscrollTo(h, wp, t.top, page(h, t), (int)t.vis.size());
        scrollbar(h, t);
        redraw(h);
        return 0;
    case WM_MOUSEWHEEL: {
        UINT lines = 3;
        SystemParametersInfoW(SPI_GETWHEELSCROLLLINES, 0, &lines, 0);
        if (t.edit) endEdit(h, false);
        t.top -= GET_WHEEL_DELTA_WPARAM(wp) * (int)std::max(1u, lines) / WHEEL_DELTA;
        scrollbar(h, t);
        t.tip.hide();
        redraw(h);
        return 0;
    }
    case WM_MOUSEMOVE: {
        const POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
        if (t.boxing) {
            boxMove(h, t, pt);
            return 0;
        }
        if (!t.tracking) {
            TRACKMOUSEEVENT tme = {sizeof(tme), TME_LEAVE, h, 0};
            TrackMouseEvent(&tme);
            t.tracking = true;
        }
        UINT f = 0;
        Node* n = hit(h, t, pt, &f);
        setHot(h, t, (f & (TVHT_ONITEM | TVHT_ONITEMRIGHT | TVHT_ONITEMINDENT | TVHT_ONITEMBUTTON)) ? n : nullptr);
        if (n != t.tipFor) {
            t.tip.hide();
            t.tipFor = n;
            KillTimer(h, kTipTimer);
            if (n && (tvStyle(h) & TVS_INFOTIP) && !t.down) SetTimer(h, kTipTimer, 600, nullptr);
        }
        if (t.down && !t.dragged && t.downNode) {
            if (abs(pt.x - t.downPt.x) > GetSystemMetrics(SM_CXDRAG) || abs(pt.y - t.downPt.y) > GetSystemMetrics(SM_CYDRAG)) {
                t.dragged = true;
                t.down = false;
                ReleaseCapture();
                if (!(tvStyle(h) & TVS_DISABLEDRAGDROP)) {
                    NMTREEVIEWW nm = {};
                    nm.action = 0;
                    nmItem(t.downNode, nm.itemNew);
                    nm.ptDrag = t.downPt;
                    notify(h, TVN_BEGINDRAGW, &nm.hdr);
                }
            }
        }
        return 0;
    }
    case WM_MOUSELEAVE:
        t.tracking = false;
        setHot(h, t, nullptr);
        KillTimer(h, kTipTimer);
        t.tipFor = nullptr;
        t.tip.hide();
        return 0;
    case WM_TIMER:
        if (wp == kBoxTimer && t.boxing) {  // past the top or the bottom: the tree scrolls under the box
            RECT rc;
            GetClientRect(h, &rc);
            const int was = t.top;
            if (t.boxLast.y < 0) t.top--;
            else if (t.boxLast.y >= rc.bottom) t.top++;
            scrollbar(h, t);
            if (t.top != was) boxMove(h, t, t.boxLast);
            return 0;
        }
        if (wp == kTipTimer) {
            KillTimer(h, kTipTimer);
            if (!t.tipFor || !valid(t, (HTREEITEM)t.tipFor)) return 0;
            wchar_t buf[1024] = {};
            NMTVGETINFOTIPW it = {};
            it.pszText = buf;
            it.cchTextMax = 1024;
            it.hItem = (HTREEITEM)t.tipFor;
            it.lParam = t.tipFor->param;
            notify(h, TVN_GETINFOTIPW, &it.hdr);
            POINT pt;
            GetCursorPos(&pt);
            Tree* again = treeOf(h);
            if (again && buf[0]) again->tip.show(h, buf, pt);
            return 0;
        }
        break;
    case WM_LBUTTONDOWN:
    case WM_LBUTTONDBLCLK: {
        if (t.edit) endEdit(h, false);
        Tree* tt = treeOf(h);
        if (!tt) return 0;
        SetFocus(h);
        tt = treeOf(h);
        if (!tt) return 0;
        t.tip.hide();
        KillTimer(h, kTipTimer);
        const POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
        UINT f = 0;
        Node* n = hit(h, *tt, pt, &f);
        if (msg == WM_LBUTTONDBLCLK) {
            NMHDR nm = {};
            const LRESULT handled = notify(h, NM_DBLCLK, &nm);
            tt = treeOf(h);
            if (!handled && tt && n && valid(*tt, (HTREEITEM)n) && hasKids(n) && (f & (TVHT_ONITEM | TVHT_ONITEMRIGHT)))
                expand(h, *tt, n, TVE_TOGGLE, true);
            return 0;
        }
        if (n && (f & TVHT_ONITEMBUTTON)) {
            expand(h, *tt, n, TVE_TOGGLE, true);
            return 0;
        }
        // Beside a row's label, or below the rows: a box (a click, if it never comes).
        if (tt->boxOn && (!n || (f & (TVHT_ONITEMRIGHT | TVHT_ONITEMINDENT)))) {
            tt->boxing = true;
            tt->boxMoved = false;
            tt->boxAdd = GetKeyState(VK_CONTROL) < 0;
            tt->boxDown = n;
            tt->boxA = -1;
            tt->boxB = -2;
            tt->boxFrom = {pt.x, pt.y + tt->top * itemH(*tt)};
            tt->boxTo = tt->boxFrom;
            tt->boxLast = pt;
            SetCapture(h);
            SetTimer(h, kBoxTimer, 40, nullptr);
            return 0;
        }
        if (n && (f & (TVHT_ONITEM | TVHT_ONITEMRIGHT | TVHT_ONITEMINDENT))) {
            selectNode(h, *tt, n, TVC_BYMOUSE);
            tt = treeOf(h);
            if (!tt || !valid(*tt, (HTREEITEM)n)) return 0;
            tt->down = true;
            tt->dragged = false;
            tt->downPt = pt;
            tt->downNode = n;
            SetCapture(h);
            return 0;
        }
        // Nowhere: a click all the same (the parent may want to know).
        NMHDR nm = {};
        notify(h, NM_CLICK, &nm);
        return 0;
    }
    case WM_LBUTTONUP:
        if (t.boxing) {
            t.boxing = false;
            KillTimer(h, kBoxTimer);
            if (GetCapture() == h) ReleaseCapture();
            if (t.boxMoved) {
                boxTell(h, t, true);
            } else {
                Node* n = t.boxDown && valid(t, (HTREEITEM)t.boxDown) ? t.boxDown : nullptr;
                if (n) selectNode(h, t, n, TVC_BYMOUSE);
                if (Tree* tt = treeOf(h)) {
                    NMHDR nm = {};
                    notify(h, NM_CLICK, &nm);
                    if ((tt = treeOf(h))) redraw(h);
                }
            }
            return 0;
        }
        if (t.down) {
            t.down = false;
            ReleaseCapture();
            NMHDR nm = {};
            notify(h, NM_CLICK, &nm);
        }
        return 0;
    case WM_CAPTURECHANGED:
        t.down = false;
        if (t.boxing && (HWND)lp != h) {
            t.boxing = false;
            KillTimer(h, kBoxTimer);
            if (t.boxMoved) boxTell(h, t, true);
            redraw(h);
        }
        return 0;
    case WM_RBUTTONDOWN:
        if (t.edit) endEdit(h, false);
        if (IsWindow(h)) SetFocus(h);
        return 0;
    case WM_RBUTTONUP: {
        Tree* tt = treeOf(h);
        if (!tt) return 0;
        const POINT pt = {GET_X_LPARAM(lp), GET_Y_LPARAM(lp)};
        UINT f = 0;
        Node* n = hit(h, *tt, pt, &f);
        // While the parent decides, the row clicked on shows as the drop target (as Windows does).
        Node* oldDrop = tt->drop;
        if (n) {
            tt->drop = n;
            redraw(h);
        }
        NMHDR nm = {};
        const LRESULT handled = notify(h, NM_RCLICK, &nm);
        tt = treeOf(h);
        if (!tt) return 0;
        if (tt->drop == n) tt->drop = oldDrop && valid(*tt, (HTREEITEM)oldDrop) ? oldDrop : nullptr;
        redraw(h);
        if (!handled) {
            POINT s = pt;
            ClientToScreen(h, &s);
            SendMessageW(h, WM_CONTEXTMENU, (WPARAM)h, MAKELPARAM(s.x, s.y));
        }
        return 0;
    }
    case WM_KEYDOWN: {
        NMTVKEYDOWN kd = {};
        kd.wVKey = (WORD)wp;
        notify(h, TVN_KEYDOWN, &kd.hdr);
        Tree* tt = treeOf(h);
        if (!tt) return 0;
        buildVis(*tt);
        const int n = (int)tt->vis.size();
        if (!n) return 0;
        int cur = tt->sel ? visIndex(*tt, tt->sel) : -1;
        const int pg = page(h, *tt);
        Node* to = nullptr;
        switch (wp) {
        case VK_UP: to = tt->vis[(size_t)std::max(0, cur - 1)]; break;
        case VK_DOWN: to = tt->vis[(size_t)std::min(n - 1, cur + 1)]; break;
        case VK_PRIOR: to = tt->vis[(size_t)std::max(0, cur - (pg - 1))]; break;
        case VK_NEXT: to = tt->vis[(size_t)std::min(n - 1, std::max(0, cur) + (pg - 1))]; break;
        case VK_HOME: to = tt->vis.front(); break;
        case VK_END: to = tt->vis.back(); break;
        case VK_LEFT:
            if (tt->sel && expanded(tt->sel) && hasKids(tt->sel)) expand(h, *tt, tt->sel, TVE_COLLAPSE, true);
            else if (tt->sel && tt->sel->parent) to = tt->sel->parent;
            break;
        case VK_RIGHT:
            if (tt->sel && hasKids(tt->sel)) {
                if (!expanded(tt->sel)) expand(h, *tt, tt->sel, TVE_EXPAND, true);
                else if (tt->sel->first) to = tt->sel->first;
            }
            break;
        case VK_ADD:
            if (tt->sel) expand(h, *tt, tt->sel, TVE_EXPAND, true);
            break;
        case VK_SUBTRACT:
            if (tt->sel) expand(h, *tt, tt->sel, TVE_COLLAPSE, true);
            break;
        case VK_RETURN: {
            NMHDR nm = {};
            notify(h, NM_RETURN, &nm);
            return 0;
        }
        case VK_F2:
            if ((tvStyle(h) & TVS_EDITLABELS) && tt->sel) beginEdit(h, *tt, tt->sel);
            return 0;
        default: return 0;
        }
        tt = treeOf(h);
        if (tt && to && valid(*tt, (HTREEITEM)to)) selectNode(h, *tt, to, TVC_BYKEYBOARD);
        return 0;
    }
    case WM_CHAR:
        if (wp > L' ' && !(GetKeyState(VK_CONTROL) < 0)) typeToFind(h, t, (wchar_t)wp);
        return 0;
    // ---- the messages of Windows' tree-view the app sends
    case TVM_INSERTITEMW: {
        const TVINSERTSTRUCTW* is = (const TVINSERTSTRUCTW*)lp;
        return is ? (LRESULT)insert(h, t, *is) : 0;
    }
    case TVM_GETCOUNT: return (LRESULT)t.all.size();
    case TVM_DELETEITEM: {
        if ((HTREEITEM)lp == TVI_ROOT || !lp) {
            deleteAll(h, t);
            return TRUE;
        }
        Node* n = valid(t, (HTREEITEM)lp);
        if (!n) return FALSE;
        deleteNode(h, t, n);
        return TRUE;
    }
    case TVM_EXPAND: return expand(h, t, valid(t, (HTREEITEM)lp), (UINT)wp, false);
    case TVM_GETITEMRECT: {
        RECT* r = (RECT*)lp;
        if (!r) return FALSE;
        Node* n = valid(t, *(HTREEITEM*)r);
        if (!n) return FALSE;
        const int i = visIndex(t, n);
        if (i < 0) return FALSE;
        RECT rc;
        GetClientRect(h, &rc);
        const int ih = itemH(t), y = (i - t.top) * ih;
        if (wp) {
            const int x = textX(h, t, n);
            *r = {x, y, x + labelW(t, n), y + ih};
        } else {
            *r = {0, y, rc.right, y + ih};
        }
        return TRUE;
    }
    case TVM_SETINDENT:
        t.indent = (int)wp;
        redraw(h);
        return 0;
    case TVM_GETNEXTITEM: return (LRESULT)nextItem(h, t, (UINT)wp, valid(t, (HTREEITEM)lp));
    case TVM_SELECTITEM: {
        Node* n = valid(t, (HTREEITEM)lp);
        if (lp && !n) return FALSE;
        switch (wp & 0xFF) {
        case TVGN_CARET: return selectNode(h, t, n, TVC_UNKNOWN);
        case TVGN_DROPHILITE:
            t.drop = n;
            redraw(h);
            return TRUE;
        case TVGN_FIRSTVISIBLE: {
            if (!n) return FALSE;
            ensureVisible(h, t, n);
            Tree* tt = treeOf(h);
            if (!tt) return FALSE;
            tt->top = visIndex(*tt, n);
            scrollbar(h, *tt);
            redraw(h);
            return TRUE;
        }
        }
        return FALSE;
    }
    case TVM_GETITEMW: {
        TVITEMW* it = (TVITEMW*)lp;
        if (!it) return FALSE;
        Node* n = valid(t, it->hItem);
        if (!n) return FALSE;
        fillItem(n, *it, it->mask);
        return TRUE;
    }
    case TVM_SETITEMW: {
        const TVITEMW* it = (const TVITEMW*)lp;
        if (!it) return FALSE;
        Node* n = valid(t, it->hItem);
        if (!n) return FALSE;
        if ((it->mask & TVIF_TEXT) && it->pszText && it->pszText != LPSTR_TEXTCALLBACKW) n->text = it->pszText;
        if (it->mask & TVIF_PARAM) n->param = it->lParam;
        if (it->mask & TVIF_IMAGE) n->image = it->iImage;
        if (it->mask & TVIF_SELECTEDIMAGE) n->selImage = it->iSelectedImage;
        if (it->mask & TVIF_CHILDREN) {
            n->children = it->cChildren == I_CHILDRENCALLBACK ? 1 : it->cChildren;
        }
        if (it->mask & TVIF_STATE) {
            const UINT mask = it->stateMask & ~TVIS_SELECTED;  // (selecting is TVM_SELECTITEM's)
            const bool wasOpen = expanded(n);
            n->state = (n->state & ~mask) | (it->state & mask);
            if (expanded(n) != wasOpen) t.visDirty = true;
            if ((it->stateMask & TVIS_SELECTED) && (it->state & TVIS_SELECTED) && t.sel != n) selectNode(h, t, n, TVC_UNKNOWN);
        }
        Tree* tt = treeOf(h);
        if (tt) changedShape(h, *tt);
        return TRUE;
    }
    case TVM_GETITEMSTATE: {
        Node* n = valid(t, (HTREEITEM)wp);
        return n ? (n->state & (UINT)lp) : 0;
    }
    case TVM_EDITLABELW: return (LRESULT)beginEdit(h, t, valid(t, (HTREEITEM)lp));
    case TVM_GETEDITCONTROL: return (LRESULT)t.edit;
    case TVM_ENDEDITLABELNOW: endEdit(h, wp != 0); return TRUE;
    case TVM_HITTEST: {
        TVHITTESTINFO* ht = (TVHITTESTINFO*)lp;
        if (!ht) return 0;
        ht->hItem = (HTREEITEM)hit(h, t, ht->pt, &ht->flags);
        return (LRESULT)ht->hItem;
    }
    case TVM_ENSUREVISIBLE: {
        Node* n = valid(t, (HTREEITEM)lp);
        if (n) ensureVisible(h, t, n);
        return n != nullptr;
    }
    case TVM_SETBKCOLOR: {
        const COLORREF old = t.bk;
        t.bk = (COLORREF)lp;
        redraw(h);
        return (LRESULT)(old == CLR_INVALID ? (COLORREF)-1 : old);
    }
    case TVM_SETTEXTCOLOR: {
        const COLORREF old = t.fg;
        t.fg = (COLORREF)lp;
        redraw(h);
        return (LRESULT)(old == CLR_INVALID ? (COLORREF)-1 : old);
    }
    case TVM_SETITEMHEIGHT: {
        const int old = itemH(t);
        t.itemH = (int)(short)wp <= 0 ? 0 : (int)wp;
        scrollbar(h, t);
        redraw(h);
        return old;
    }
    case TVM_GETITEMHEIGHT: return itemH(t);
    case UITVM_SETICONSIZE:
        t.iconSize = (int)wp;
        redraw(h);
        return 0;
    case UITVM_SETBOX: t.boxOn = wp != 0; return 0;
    }
    return DefWindowProcW(h, msg, wp, lp);
}

}  // namespace ui
