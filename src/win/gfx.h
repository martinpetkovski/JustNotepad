#pragma once
// The DirectX 11 renderer (the plan is in the project docs: dx11-plan).
//
// One Direct3D 11 device draws everything as batches of rectangles: plain
// ones, and glyphs out of an atlas that DirectWrite fills. A frame is a
// DrawList, built whole from the state of the app and handed to render();
// nothing is ever repainted in part.
//
// So far this is the foundation only: the editor does not use it yet. It is
// reached from the command line (gfxCommandLine), for the self-test that
// writes pictures and timings, and for a test window.
#include <windows.h>

#include <string>
#include <vector>

namespace gfx {

struct Info {
    std::wstring adapter;        // the graphics card, as Windows names it
    bool software = false;       // WARP: no usable graphics card (or asked for)
    int featureLevel = 0;        // 0xb000 = 11.0, 0xa100 = 10.1, 0xa000 = 10.0
    double msDevice = 0, msShaders = 0, msText = 0;  // what starting up took, in milliseconds
};

// Makes the device, the shaders and the atlas. False (with why in `err`) when
// that is not possible. `software`: use WARP even where there is a card.
bool init(std::wstring* err, bool software = false);
void shutdown();
const Info& info();

// A font at a size: `px` is the height of the em square in pixels (what GDI
// calls a negative lfHeight). Glyphs are measured and drawn the way GDI does
// it (whole-pixel widths, hinted), so text looks and fits as it did with GDI.
struct Font;
Font* font(const wchar_t* family, float px, int weight = 400, bool italic = false);
float lineHeight(const Font* f);
float ascent(const Font* f);   // from the top of a line to the baseline
float descent(const Font* f);  // from the baseline to the bottom of the letters
float textWidth(Font* f, const wchar_t* s, size_t n);
// The width of a character cell of a fixed-pitch font, in whole pixels (what textGrid is given).
float cellWidth(Font* f);

// A picture kept in the atlas: `bgra` is rows of B, G, R, A from the top, the
// colours multiplied by A already. Returns its number for DrawList::image, -1
// when there is no room. addIcon draws an icon at `size` pixels and adds that.
int addImage(const unsigned char* bgra, int w, int h);
int addIcon(HICON icon, int size);

// A picture of its own (not in the atlas), of any size, that can be given new
// content at any time: pixels made in memory (the minimap, a DIB section's
// copy) shown in a frame. sheetSet takes rows of B, G, R and an unused byte, from the top.
struct Sheet;
Sheet* sheetMake();
void sheetSet(Sheet* s, const unsigned char* bgrx, int w, int h);
void sheetFree(Sheet* s);
// The same with its own alpha: rows of B, G, R, A, the colours multiplied by A already.
void sheetSetBgra(Sheet* s, const unsigned char* bgra, int w, int h);

// What a frame draws, in order. Coordinates are pixels from the top left.
struct DrawList {
    struct Cut {
        size_t at;   // from this vertex on ...
        bool on;     // ... drawing is cut to `clip` (or not cut)
        RECT clip;
    };
    std::vector<unsigned char> data;  // the vertices, three to a triangle
    std::vector<Cut> cuts;
    std::vector<RECT> clips;          // the clips in force, the innermost last
    struct Skin {
        size_t at;           // from this vertex on ...
        const Sheet* sheet;  // ... pictures are taken from this sheet (null: from the atlas)
    };
    std::vector<Skin> skins;
    void clear() {
        data.clear();
        cuts.clear();
        clips.clear();
        skins.clear();
    }
    size_t vertices() const;

    void rect(float x, float y, float w, float h, COLORREF c, float alpha = 1.0f);
    void triangle(float x0, float y0, float x1, float y1, float x2, float y2, COLORREF c, float alpha = 1.0f);
    // With smooth edges: a line `width` thick, a filled circle, and a circle's outline (`width` thick, inside `r`).
    void line(float x0, float y0, float x1, float y1, float width, COLORREF c, float alpha = 1.0f);
    void disc(float cx, float cy, float r, COLORREF c, float alpha = 1.0f);
    void ring(float cx, float cy, float r, float width, COLORREF c, float alpha = 1.0f);
    void image(int id, float x, float y, float w, float h, float alpha = 1.0f);
    void sheet(const Sheet* s, float x, float y);  // at its own size

    // One line of text, its top at `y`. Returns how far it went to the right.
    float text(Font* f, float x, float y, const wchar_t* s, size_t n, COLORREF c);
    float text(Font* f, float x, float y, const std::wstring& s, COLORREF c) { return text(f, x, y, s.c_str(), s.size(), c); }
    // The same, cut short with an ellipsis when it is wider than `maxW`.
    float textFit(Font* f, float x, float y, float maxW, const std::wstring& s, COLORREF c);
    // Text on a grid: character i starts at x + i * cell (the editor, the terminal).
    void textGrid(Font* f, float x, float y, float cell, const wchar_t* s, size_t n, COLORREF c);
    // Text with the width of every UTF-16 unit given (as ExtTextOut takes it).
    void textDx(Font* f, float x, float y, const wchar_t* s, size_t n, const int* dx, COLORREF c);
    // Everything of another list, moved by (dx, dy), inside the clip in force here.
    void append(const DrawList& other, float dx, float dy);

    // Nothing is drawn outside `r` until popClip (within the clip in force, if there is one).
    void pushClip(const RECT& r);
    void popClip();
};

// Where frames go: a window (through a swap chain) or a picture in memory.
struct Target;
Target* targetForWindow(HWND hwnd);
Target* targetOffscreen(int w, int h);
// A window that shows only what is drawn on it, everything else see-through
// (shadows): shown by DirectComposition, the window made with
// WS_EX_NOREDIRECTIONBITMAP. Drawn over nothing (render's `clear` is not used).
Target* targetSeeThrough(HWND hwnd, int w, int h);
void resize(Target* t, int w, int h);
void release(Target* t);
// Draws the list over a background of `clear`. For a window the frame is then
// shown; `vsync` waits for the display (false: at once).
void render(Target* t, const DrawList& list, COLORREF clear, bool vsync = true);
// The picture of an off-screen target, as rows of B, G, R, A from the top.
bool readPixels(Target* t, std::vector<unsigned char>& bgra, int& w, int& h);

}  // namespace gfx

// Writes a picture (rows of B, G, R, A from the top) as a .bmp file.
bool gfxWriteBmp(const std::wstring& path, const std::vector<unsigned char>& bgra, int w, int h);

// JustNotepad.exe --gfxtest <folder>   renders fixed scenes on the graphics
//                                      card and with WARP, writes them as .bmp and the
//                                      timings as report.txt into the folder
// JustNotepad.exe --gfxwindow          a window drawn by the renderer
// Returns 0 when the command line asks for neither; otherwise 1 + the exit code.
int gfxCommandLine();
