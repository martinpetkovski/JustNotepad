#pragma once
// A terminal panel: PowerShell running on a Windows pseudo console (ConPTY),
// drawn by us. The shell is a real console program, so colours, the prompt,
// Tab completion, history and interactive tools all work as in a console.
// While a file or folder name is being typed, the names that match in the
// shell's current folder are listed: Tab takes one, Up / Down choose, Esc
// puts the list away.
#include <windows.h>

#include <string>

#include "theme.h"

// Posted to the parent window: wParam is one of these, lParam the new height
// for TERM_RESIZE.
const UINT WM_APP_TERM = WM_APP + 40;
enum { TERM_CLOSE = 1, TERM_RESIZE = 2, TERM_TOGGLE = 3, TERM_BUSY = 4 };  // TERM_BUSY: lParam is the key

// Registers the window class and creates the (hidden) panel.
HWND termCreate(HWND parent, HINSTANCE inst);
// Font (fixed pitch), its cell size and colours. Call again when they change.
void termSetStyle(HFONT font, HFONT uiFont, int cw, int ch, int headerH, const Palette& pal);
// Every file has a terminal of its own: its shell, screen and history. `key`
// names it (any value that stays the same for as long as the file's tab
// lives). Shows that terminal in the panel; the first time, its shell is
// started in `folder`.
void termSelect(UINT_PTR key, const std::wstring& folder);
// Ends the terminal of `key` (its tab was closed).
void termClose(UINT_PTR key);
// Whether the terminal on show has a shell running.
bool termRunning();
// Whether a command is running in the terminal of `key`: from the Enter that
// started it until its shell shows the prompt again. TERM_BUSY is posted
// whenever this changes.
bool termBusy(UINT_PTR key);
// Types `line` at the prompt of the terminal on show (clearing what was
// there) and runs it.
void termRun(const std::wstring& line);
// Types `text` at the prompt of the terminal on show, after what is there, without running it.
void termType(const std::wstring& text);
// Stops every shell (when the app closes).
void termShutdown();
