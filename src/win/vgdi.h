#pragma once
// GDI, as the editor's paint code calls it, drawn by the DirectX renderer.
//
// The paint code was written for GDI: a device context, objects selected into
// it, DrawText, ExtTextOut, FillRect, BitBlt from a memory DC. It stays as it
// is. A *virtual* device context (vg::begin) records what is drawn on it into
// a gfx::DrawList instead; after this header the GDI names the paint code
// uses are the v... functions below, which do that for a virtual device
// context and hand every other one to Windows unchanged. So the same function
// paints with GDI when given a window's DC and with DirectX when given a
// virtual one, and text is measured by whichever will draw it.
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
// The renderer's font for a GDI font.
gfx::Font* fontOf(HFONT f);
// The renderer was started anew: what was made from GDI's fonts and icons is made again when next used.
void forget();
// Which windows the renderer draws is somebody else's knowledge (dxui.h):
// `drawn` says whether a window is one of them; `stray` is told when such a
// window paints at another time than for a frame. For a drawn window GetDC
// gives the measuring device context, so that text is measured the way it will
// be drawn, and BeginPaint outside a frame gives one whose drawing goes nowhere.
void hooks(bool (*drawn)(HWND), void (*stray)(HWND));
// From here until paintWith(hwnd, null), BeginPaint(hwnd) gives `dc`: the
// window's own paint code then draws its part of a frame.
void paintWith(HWND hwnd, HDC dc);
bool painting(HWND hwnd);
// A frame is being built from here (true) until it has been drawn (false).
// Pictures taken of bitmaps while it is built are kept that long, and the
// room they take is used again for the next frame.
void frame(bool building);

}  // namespace vg

HDC vCreateCompatibleDC(HDC dc);
BOOL vDeleteDC(HDC dc);
HBITMAP vCreateCompatibleBitmap(HDC dc, int w, int h);
HBITMAP vCreateDIBSection(HDC dc, const BITMAPINFO* bi, UINT usage, void** bits, HANDLE section, DWORD offset);
HGDIOBJ vSelectObject(HDC dc, HGDIOBJ obj);
BOOL vDeleteObject(HGDIOBJ obj);
COLORREF vSetTextColor(HDC dc, COLORREF c);
COLORREF vGetTextColor(HDC dc);
COLORREF vSetBkColor(HDC dc, COLORREF c);
int vSetBkMode(HDC dc, int mode);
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
int vExcludeClipRect(HDC dc, int l, int t, int r, int b);
int vSelectClipRgn(HDC dc, HRGN rgn);
BOOL vDrawIconEx(HDC dc, int x, int y, HICON icon, int w, int h, UINT step, HBRUSH flicker, UINT flags);
BOOL vImageList_Draw(HIMAGELIST il, int i, HDC dc, int x, int y, UINT style);
HDC vBeginPaint(HWND hwnd, LPPAINTSTRUCT ps);
BOOL vEndPaint(HWND hwnd, const PAINTSTRUCT* ps);
HDC vGetDC(HWND hwnd);
int vReleaseDC(HWND hwnd, HDC dc);

#ifndef VGDI_NO_RENAME
#define CreateCompatibleDC vCreateCompatibleDC
#define DeleteDC vDeleteDC
#define CreateCompatibleBitmap vCreateCompatibleBitmap
#define CreateDIBSection vCreateDIBSection
#define SelectObject vSelectObject
#define DeleteObject vDeleteObject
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
#define ExcludeClipRect vExcludeClipRect
#define SelectClipRgn vSelectClipRgn
#define DrawIconEx vDrawIconEx
#define ImageList_Draw vImageList_Draw
#define BeginPaint vBeginPaint
#define EndPaint vEndPaint
#define GetDC vGetDC
#define ReleaseDC vReleaseDC
#endif
