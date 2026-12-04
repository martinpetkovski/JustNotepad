#pragma once
// GDI, as the app's paint code calls it, drawn by the DirectX renderer — and
// nothing of it done by Windows' GDI: JustNotepad does not use gdi32 at all.
//
// The paint code was written for GDI: a device context, objects selected into
// it, DrawText, ExtTextOut, FillRect, BitBlt from a memory DC. It stays as it
// is. After this header the GDI names it uses are the v... functions below.
// A device context is always a virtual one (vg::begin, or the measuring one),
// which records what is drawn on it into a gfx::DrawList; fonts, brushes,
// pens and bitmaps are the app's own objects (a font is a LOGFONT the
// renderer makes its glyphs from; a memory DC's bitmap is what was drawn on
// it). Text is measured by what will draw it.
//
// Handles that come from Windows (a dialog's font, a system colour brush) are
// understood where that makes sense: an unknown font is the default font
// (vg::defaultFont), a system colour brush is its colour.
#include <windows.h>

#include <commctrl.h>

#include "gfx.h"

namespace vg {

// A device context that draws into `list`; its (0, 0) is at (ox, oy) of the picture.
HDC begin(gfx::DrawList* list, int ox, int oy);
void end(HDC dc);
// A device context that only measures text (it is always there).
HDC measuring();
bool isVirtual(HDC dc);
// Where a virtual device context draws (null: it is not one, or it only measures), and its origin.
gfx::DrawList* target(HDC dc, int* ox, int* oy);
// The renderer's font for a font handle (an unknown one: the default font's).
gfx::Font* fontOf(HFONT f);
// The font used where none was chosen, or where the one chosen is not the app's (a dialog's).
void defaultFont(HFONT f);
// Which windows the renderer draws is somebody else's knowledge (dxui.h):
// `drawn` says whether a window is one of them; `stray` is told when such a
// window paints at another time than for a frame. GetDC gives the measuring
// device context, and BeginPaint outside a frame gives one whose drawing goes
// nowhere.
void hooks(bool (*drawn)(HWND), void (*stray)(HWND));
// From here until paintWith(hwnd, null), BeginPaint(hwnd) gives `dc`: the
// window's own paint code then draws its part of a frame.
void paintWith(HWND hwnd, HDC dc);
bool painting(HWND hwnd);

}  // namespace vg

// Objects
HFONT vCreateFontIndirectW(const LOGFONTW* lf);
HFONT vCreateFontW(int height, int width, int escapement, int orientation, int weight, DWORD italic, DWORD underline, DWORD strikeOut,
                   DWORD charSet, DWORD outPrecision, DWORD clipPrecision, DWORD quality, DWORD pitchAndFamily, LPCWSTR face);
HBRUSH vCreateSolidBrush(COLORREF c);
HPEN vCreatePen(int style, int width, COLORREF c);
HGDIOBJ vGetStockObject(int i);
int vGetObjectW(HANDLE h, int size, LPVOID out);
BOOL vDeleteObject(HGDIOBJ obj);
HBITMAP vCreateCompatibleBitmap(HDC dc, int w, int h);
// Device contexts
HDC vCreateCompatibleDC(HDC dc);
BOOL vDeleteDC(HDC dc);
HGDIOBJ vSelectObject(HDC dc, HGDIOBJ obj);
COLORREF vSetTextColor(HDC dc, COLORREF c);
COLORREF vGetTextColor(HDC dc);
COLORREF vSetBkColor(HDC dc, COLORREF c);
int vSetBkMode(HDC dc, int mode);
// Drawing and measuring
int vDrawTextW(HDC dc, LPCWSTR s, int n, LPRECT r, UINT flags);
BOOL vExtTextOutW(HDC dc, int x, int y, UINT options, const RECT* r, LPCWSTR s, UINT n, const INT* dx);
BOOL vTextOutW(HDC dc, int x, int y, LPCWSTR s, int n);
BOOL vGetTextExtentPoint32W(HDC dc, LPCWSTR s, int n, LPSIZE size);
BOOL vGetTextMetricsW(HDC dc, LPTEXTMETRICW tm);
int vFillRect(HDC dc, const RECT* r, HBRUSH b);
int vFrameRect(HDC dc, const RECT* r, HBRUSH b);
BOOL vRectangle(HDC dc, int l, int t, int r, int b);
BOOL vEllipse(HDC dc, int l, int t, int r, int b);
BOOL vMoveToEx(HDC dc, int x, int y, LPPOINT old);
BOOL vLineTo(HDC dc, int x, int y);
BOOL vBitBlt(HDC dst, int x, int y, int w, int h, HDC src, int sx, int sy, DWORD rop);
int vIntersectClipRect(HDC dc, int l, int t, int r, int b);
int vSelectClipRgn(HDC dc, HRGN rgn);
BOOL vDrawIconEx(HDC dc, int x, int y, HICON icon, int w, int h, UINT step, HBRUSH flicker, UINT flags);
// Windows' device contexts: never handed out (the measuring one, or one for the frame, instead).
// (Of GDI, only what the app's paint code calls is here: anything else fails the link, see build.ps1.)
HDC vBeginPaint(HWND hwnd, LPPAINTSTRUCT ps);
BOOL vEndPaint(HWND hwnd, const PAINTSTRUCT* ps);
HDC vGetDC(HWND hwnd);
int vReleaseDC(HWND hwnd, HDC dc);

#ifndef VGDI_NO_RENAME
#define CreateFontIndirectW vCreateFontIndirectW
#define CreateFontW vCreateFontW
#define CreateSolidBrush vCreateSolidBrush
#define CreatePen vCreatePen
#define GetStockObject vGetStockObject
#define GetObjectW vGetObjectW
#define DeleteObject vDeleteObject
#define CreateCompatibleBitmap vCreateCompatibleBitmap
#define CreateCompatibleDC vCreateCompatibleDC
#define DeleteDC vDeleteDC
#define SelectObject vSelectObject
#define SetTextColor vSetTextColor
#define GetTextColor vGetTextColor
#define SetBkColor vSetBkColor
#define SetBkMode vSetBkMode
#define DrawTextW vDrawTextW
#define ExtTextOutW vExtTextOutW
#define TextOutW vTextOutW
#define GetTextExtentPoint32W vGetTextExtentPoint32W
#define GetTextMetricsW vGetTextMetricsW
#define FillRect vFillRect
#define FrameRect vFrameRect
#define Rectangle vRectangle
#define Ellipse vEllipse
#define MoveToEx vMoveToEx
#define LineTo vLineTo
#define BitBlt vBitBlt
#define IntersectClipRect vIntersectClipRect
#define SelectClipRgn vSelectClipRgn
#define DrawIconEx vDrawIconEx
#define BeginPaint vBeginPaint
#define EndPaint vEndPaint
#define GetDC vGetDC
#define ReleaseDC vReleaseDC
#endif
