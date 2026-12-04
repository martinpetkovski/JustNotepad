# JustNotepad

Yeah, I got genuinely tired of ::certain companies:: shoving LLM "AI" into the most basic things like file editing using Notepad, so I figured the best way to retaliate is to vibe code Just Notepad using LLMs.

Just Notepad is just a notepad. Version 2 is a rewrite from scratch: one small exe, no installer, no plugins. It starts instantly and stays instant at any file size, 1 KB or 10 GB. Won't freeze, won't do anything other than what you ask it to do, it's just a notepad and always will be. (Okay, it also does diffs now. You'll like it.)

## Download

[Download the installer](https://github.com/martinpetkovski/JustNotepad/releases/latest/download/JustNotepad-Setup.exe)

Installs for you only, no admin rights needed. You get a Start menu entry, an optional desktop shortcut, and an entry in Settings > Apps to remove it like any other app. Running it again updates JustNotepad; the app also updates itself (Help > Check for Updates).

JustNotepad is not code-signed, so the first time Windows says "Windows protected your PC": click **More info**, then **Run anyway**. That is Windows being careful with any unsigned download, not something wrong with the file. Every download has a `.sha256` checksum next to it on the [releases page](https://github.com/martinpetkovski/JustNotepad/releases/latest) if you want to verify it.

Prefer no installer? [Download the zip](https://github.com/martinpetkovski/JustNotepad/releases/latest) and run `JustNotepad.exe` from anywhere.

## Just Notepad vs Windows Notepad

| | Just Notepad | Windows Notepad |
| :--- | :--- | :--- |
| **Startup** | Instant | Noticeable |
| **Huge files (GBs)** | Open instantly, edit, scroll, search | Slow or refuses |
| **Responsiveness** | Same at any file size | Can lag with large files |
| **AI Integration** | None. Ever. | Built-in |
| **Architecture** | Native Win32, single exe | UWP / WinUI |

## What it does

- **Any file, any size.** Big files are memory-mapped, so opening one copies nothing; only what is on screen is ever laid out. Line numbers are counted in the background while you already scroll and edit.
- **Tabs.** Ctrl+T new, Ctrl+W close, Ctrl+Shift+T reopen, Ctrl+Tab / Ctrl+PgUp / Ctrl+PgDn to switch, Ctrl+1..9 to jump, Ctrl+Shift+PgUp / PgDn to move a tab within its group. Right-click a tab to close it, the others or those to its right, copy its path, show it in File Explorer or the folder view, or open its terminal.
- **Never asks to save on exit.** Like Notepad: close it and every tab comes back next time, unsaved edits and Untitled text included. Saved every few seconds too, so a crash loses little.
- **Syntax highlighting** for 47 languages, Unreal C++ and shaders included. View > Syntax Highlighting turns it off.
- **Light and dark**, following Windows or chosen in View > Theme. Flat and square: one-pixel outlines, no bevels, no rounded corners. Anywhere.
- **Visual Studio keys**: Ctrl+X / Ctrl+C on nothing takes the whole line, Alt+Up / Down moves lines, Ctrl+D duplicates, Ctrl+L / Ctrl+Shift+L cut / delete a line, Ctrl+Enter / Ctrl+Shift+Enter open a line above / below, Tab / Shift+Tab indent, Ctrl+U / Ctrl+Shift+U change case, Ctrl+] matching bracket, Ctrl+F3 next occurrence.
- UTF-8, UTF-16 and ANSI files, binary data preserved byte for byte, CRLF / LF kept as found, unlimited undo, find and replace, go to line, word wrap, zoom, any font.
- **Multiple carets**: Ctrl+Alt+click adds one, Shift+Alt+. adds the next match, Shift+Alt+; every match. Alt+drag or Shift+Alt+arrows select a column. Typing, Backspace, Delete, arrows, Home / End, copy, cut and paste work on all of them; Esc goes back to one.
- **Brackets and indent**: the bracket at the caret and its partner are boxed. Enter after `{`, `[`, `(` (or `:` in Python) indents one level and puts a closing bracket on its own line; typing a closing bracket on a blank line lines it up with its opening one.
- **Minimap** (View > Minimap), as in VS Code: the file in miniature on the right, in its syntax colours, with the selection, find matches and version-control changes. The slider shows what is on screen while the mouse is over it: drag it to scroll, click anywhere else to bring that line to the middle. Long files scroll the minimap along. Right-click it to draw blocks instead of characters or to always show the slider.
- **Reloads files changed on disk** (sync, checkout, another editor); asks first if you have unsaved edits.
- **Encoding and line endings**: click the status bar or use File > Encoding / Line Endings to save as UTF-8, UTF-8 with BOM, UTF-16 LE / BE or ANSI, reinterpret a misdetected file, or convert CRLF / LF.
- **Terminal** (View > Terminal, F5 shows and hides it from anywhere, Ctrl+` goes to it and back): PowerShell in a panel below the editor (PowerShell 7 if installed, else Windows PowerShell). Every file has a terminal of its own, started in that file's folder, with its own screen and history; switching tabs switches terminals and types nothing into them. While you type the last word of a line, whatever the command before it (`cd sr`, `git add ma`), the names in the shell's current folder that start with it are listed, then those that contain it: Tab takes one, Up / Down choose, Esc puts the list away. After `cd`, `ls`, `del`, `copy` and other commands that take files or folders the list opens as soon as the space is typed; `cd`, `pushd` and `rmdir` are offered folders only. A real console on Windows' pseudo console, so colours, Tab completion, history and interactive tools work. Drag its header to resize; select to copy (Ctrl+C with a selection, or right-click), Ctrl+V or right-click to paste, Shift+PgUp / PgDn or the wheel to scroll back. Ctrl+` again goes back to the editor.
- **Folder view and project view** (View > Folder View, F6): the folders and files around the file in front. When that file is in a Git repository or a Perforce workspace, it becomes the project view: the project's root at the top, holding only the project's files (Git: tracked files and untracked ones that are not ignored; Perforce: what the workspace has and files opened for add). Every project you open a file from is indexed in the background, view showing or not, and kept current as files are added, deleted or renamed. Its search box searches as you type, across the whole project, in milliseconds even for hundreds of thousands of files: words in any order, letters in order (`mcpp` finds `main.cpp`), `/` to match folders. Down goes to the results, Enter opens one.
- **Docking**: everything is a panel that can be put anywhere: every open file, the folder view, the side view (data / Markdown / hex / table), the terminal, Changelists, Workspace Files and File History. Panels sit in groups; a group shows what is in it as tabs along its top. Drag a tab (or the empty part of a tab row for the whole group, or a floating window by its title bar) and guides appear over the group under the mouse: its middle makes it one more tab there, its left, right, top or bottom splits that group and puts it on that side; the guides at the edges of the window put it along the whole edge. So two files can sit side by side, a file can share a group with the terminal, a panel can be split off any other. Dropped anywhere else it floats: a floating window is an ordinary window (title bar, minimise, maximise, its own taskbar button) and can itself be split and hold tabs. Dividers between groups drag; middle-click or the x on a tab closes it; double-click the empty part of a tab row to float the group. **The working layout** is everything about the windows: which panels are open, where each one is, how the space is shared, what floats and where, which tab is in front, every file in its group. It is saved by itself as soon as anything of that changes, and it is what the program starts with: the panels that were open are open again (the source-control ones as soon as Git or Perforce has answered for the file in front). **View > Layout > Manage Layouts** opens the Layouts window: Save As New keeps the working layout under a name, Save keeps it in the selected one, Load puts the selected one in use (panels are opened and closed to match, and the open files go back to the groups they were in), Rename, Delete, Reset to Default. The saved layouts are also listed in View > Layout: a click loads one. One file at a time is the one being edited (caret, find bar, diff, side view follow it); the others on screen show their text, scroll with the wheel, and become the one being edited when clicked.
- File > Open Recent, File > Print (Ctrl+P, also to PDF), View > Show Whitespace, Edit > Line > Sort Lines / Remove Duplicate Lines / Trim Trailing Whitespace.

## Version control

Nothing to set up. JustNotepad finds `git.exe` and `p4.exe` on its own (PATH, registry, usual install folders) and uses your existing login. Source Control > Connect lets you pick a Perforce server, user and workspace if you need to, and add more than one: each workspace is used for the files in its folder.

- **Perforce files check themselves out** the moment you start typing.
- The status bar shows the branch or the have/head revision and how many changes you have.
- **Source Control** menu: Diff, File History, Get Revision (the file's revisions as a menu: click one to get it, Filter narrows the list), Revert Changes, Changelists, Workspace Files, Refresh Status, Connect.
- **One icon for a file, everywhere.** In the folder view, on its tab, in Changelists, Workspace Files, File History and the palette a file has the icon Windows has for its type, with a mark at the bottom right for its state in source control: checked out, added, deleted, branched, changed without being checked out, writable, missing, untracked. The marks are read in the background (`git status`, `p4 opened`) and follow what you do.
- **Drag files between the panels.** Pick a file up in the folder view, Changelists, Workspace Files or the scripts and drop it where a file is expected: on a changelist (it is checked out into it, added to it, or moved from the changelist it was in; Git stages it), on a file or its tabs (it opens in that group), on the terminal (its path is typed at the prompt), or on a folder of the folder view (it moves there after a question; Perforce's files are moved with `p4 move`). The cursor says no everywhere else; Esc calls it off.
- **Checking out always asks which changelist.** A box to type in over the list of the workspace's pending changelists: type to narrow it down (fuzzy), Up / Down choose, Enter takes; the last line makes a new changelist. This goes for the check-out when you start editing a file, and for Check Out and Reconcile in Workspace Files. Dropping a file on a changelist does not ask.
- **Source-control panels.** Changelists, Workspace Files and File History are panels like the folder view and the terminal: they dock on any side, share a group as tabs, or float. There are no buttons: what can be done with a file is in its right-click menu, with the usual keys (Enter opens, Ctrl+R refreshes, Del reverts, Ctrl+C copies the path, Ctrl+F goes to the search box, Esc goes back to the editor).
- **Changelists** (Ctrl+Shift+O): a tree as in P4V, each pending changelist with its files under it. Drag files (or a whole changelist) onto another changelist to move them, or files from the folder view or Workspace Files onto a changelist to check them out into it; click a changelist's mark or double-click it to fold it. The filter box narrows the tree to the files that match. Right-click: open, move to a changelist, revert, copy path, show in File Explorer, submit (tick which files go in), new and delete changelist. The panel follows what you do in the editor (check out, save, revert) by itself. With Git the same window lists the changed and the untracked files; dragging untracked files onto Changes adds them.
- **Workspace Files** (Ctrl+Shift+W): every file the workspace has below a folder, read in the background. The search box is fuzzy: type parts of the name, or just some of its letters in order, and the best matches come first; Enter opens the top one. Views for the files changed outside any changelist, the writable ones that are not checked out, the ones missing on disk and the checked-out ones. Right-click: open, show in File Explorer, copy path, check out, reconcile, put the read-only flag back, change the folder listed. With Git: tracked, changed and untracked files.
- **File History** (Ctrl+Shift+H): the revisions of the file, the description of the selected one below. Enter or a double click diffs the file against it; right-click to get that revision, diff against the latest again, or copy the change number or the description.

## Live diff

**F8** opens a P4Merge-style diff: the depot (or committed) version on the left, your file on the right, and a strip in between joining each change. You keep editing on the right and the diff follows as you type.

- Both sides scroll in lockstep; the shorter side of a change is padded so rows always line up.
- Changes are coloured across the whole row, line numbers included, and the characters that changed inside a line are marked.
- Every change has three buttons: **use the depot version**, **use both**, **use yours**. You can switch between them as often as you like until you submit.
- **F7** / **Shift+F7** or the arrows in the header jump between changes; **Ctrl+R** takes the depot version of the change under the caret.

## Building

Requires Visual Studio 2022 (or the standalone Build Tools) with the C++ workload. No CMake, nothing else.

```powershell
.\build.ps1          # release build -> build\JustNotepad.exe and build\JustNotepad-Setup.exe
.\build.ps1 -Run     # build and start
.\build.ps1 -Test    # build and run the core tests + benchmark
```

## Releasing

```powershell
.\publish.ps1           # sync the website, version, build, test, zip, tag, push, GitHub release
.\publish.ps1 -DryRun   # everything up to the zip; nothing committed or pushed
```

Versions are `<major>.<yyMMdd>.<n>`, where n counts releases on the same day. `publish.ps1` also copies `docs/site.md` (the short page for users) into `docs/index.html`, so the website always matches the release. The zip attached to the GitHub release is what the in-app updater (Help > Check for Updates) downloads, so publishing needs the GitHub CLI (`gh`).

## Source layout

| Path | What |
|---|---|
| `src/core/` | Portable core, no OS headers: piece tree, line index, layout, diff, syntax highlighting, UTF helpers |
| `src/win/` | Win32 front end: window, input, tabs, session, theme, version control, updater; the DirectX 11 renderer (`gfx`, `dxui`, `vgdi`: everything on screen, no GDI) and the app's own controls and dialogs (`ui_*`) |
| `src/setup/` | The installer / uninstaller (carries `JustNotepad.exe` inside it) |
| `tests/` | Differential tests and benchmark for the core |
| `docs/` | The website (`site.md` is its text; `index.html` is generated from it) and the icon |

## Known limits

- The grid is fixed-pitch. Scripts that need shaping (Arabic, Indic) and colour emoji do not render properly yet.
- Saving a memory-mapped file (over 32 MB) clears its undo history.
- Case-insensitive search folds ASCII letters only.
- The diff and change markers are off for files over 16 MB.
- Brand-new files cannot be added to Perforce from the editor yet.

# License

Copyright 2025-2026 ©Martin Petkovski

Permission is hereby granted, free of charge, to any person obtaining a copy of this software and associated documentation files (the "Software"), to deal in the Software without restriction, including without limitation the rights to use, copy, modify, merge, publish, distribute, sublicense, and/or sell copies of the Software, and to permit persons to whom the Software is furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY, FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM, OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE SOFTWARE.

# About

Created by [Martin Petkovski](https://www.najjak.com/). Website: [najjak.com/JustNotepad](https://www.najjak.com/JustNotepad/)
