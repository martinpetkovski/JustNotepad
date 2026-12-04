#pragma once
// Whole windows drawn by the DirectX renderer (the plan is in the project docs: dx11-plan).
//
// Once this is started, a top-level window of the app's own classes is shown
// by the renderer alone: Windows no longer shows anything that GDI draws in
// it. Every frame is the whole window, built anew: the window's own painting,
// then that of every window inside it, each one's paint code run on a virtual
// device context (vgdi.h) that puts it where the window is. Nothing is
// repainted in part, so nothing that is shown can be older than the frame.
//
// A frame is drawn when anything asked for one: a message was handled
// (touch), a window inside asked to be painted, or a quarter of a second
// passed without one. Frames do not wait for the messages to run out (as
// WM_PAINT does): while the mouse is dragged they keep coming, a few
// milliseconds apart, and at most a third of the time goes into them.
//
// The frames are shown in a window of their own (the canvas) that lies over
// everything else inside the top-level window and lets the mouse through.
//
// The windows inside stay what they are (they have their places, the
// keyboard, the mouse): only their drawing is taken over. Every one of them is
// of the app's own classes (src/win/ui.h has its controls): a window of
// another kind would not be drawn at all.
#include <windows.h>

#include <string>

#include "gfx.h"

namespace dxui {

struct Colors {
    COLORREF back = RGB(255, 255, 255);   // where nothing draws
    COLORREF track = RGB(240, 240, 240);  // a scroll bar
    COLORREF thumb = RGB(190, 190, 190);  // what is dragged in it
    COLORREF thumbHot = RGB(150, 150, 150);
    COLORREF caret = RGB(0, 0, 0);        // the text cursor of an edit box
    // A list or text that runs on past an edge has a soft shadow inside that edge (there is more to scroll to).
    COLORREF inset = RGB(0, 0, 0);
    float insetAlpha = 0.3f;              // at the very edge; 0: none
};

// Starts the renderer and takes over the drawing of the app's top-level
// windows (each from the first time it is measured or painted). False, with
// why in `err`, when DirectX cannot be used: then nothing changes.
bool start(std::wstring* err);
void colors(const Colors& c);
// Before a message from the queue is handed to its window. True: it was a
// request to paint from a window drawn here, and has been answered with a
// frame; it is not to be dispatched.
bool paint(const MSG& m);
// After a message was handled: whatever it changed is in the next frame.
// (`handled`: the message, when it came from the queue; some are no reason for a frame.)
void touch(const MSG* handled = nullptr);
// A frame for the top-level window that `inside` is in, once the messages at hand are done.
void request(HWND inside);
// Something drawn over everything else in every frame of every top-level
// window (what is being dragged, beside the mouse): `draw` gets the window
// and a virtual device context at the window's own origin.
void overlay(void (*draw)(HWND top, HDC dc));
// While `anything` says so, every top-level window gets a frame each tick
// (100 ms): for what moves by itself, such as the spinners, which draw
// themselves by the clock and need nothing but frames.
void moving(bool (*anything)());
// The window at a point of the screen, as WindowFromPoint, but never the
// canvas the frames are shown in: the window that lies under it there.
HWND windowAt(POINT screen);
// A top-level window of the app that shows itself through DirectComposition
// (shadows, the dock guides) and is not to be given a canvas: `on` false when it is gone.
void leaveAlone(HWND top, bool on);
// Takes a top-level window of the app on now (if it is not yet) and draws a
// frame of it at once: for a popup about to be shown, so that its first
// look is already its own. False: not a window drawn here.
bool drawNow(HWND top);

}  // namespace dxui
