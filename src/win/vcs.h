#pragma once
// Version control support. JustNotepad does not link any VCS library: it runs
// the git.exe / p4.exe already installed on the machine, so there is nothing to
// configure and the user's existing credentials are used.
#include <string>
#include <vector>

#include "../core/types.h"

struct RunResult {
    bool started = false;   // false: the program could not be launched (not installed / not on PATH)
    bool timedOut = false;
    bool truncated = false; // output exceeded maxOut and the process was stopped
    unsigned long exitCode = 0;
    std::string out;
};

// Runs a command line hidden, capturing stdout (and stderr when asked).
// `input`, if given, is written to the program's stdin (keep it under 64 KB).
RunResult runProcess(const std::wstring& cmdline, const std::wstring& cwd, unsigned long timeoutMs,
                     bool mergeStderr, size_t maxOut, const std::string& input = std::string());

enum class VcsKind { None, Git, Perforce };

// One Perforce server / user / workspace, for the files below `root`. Empty
// fields fall back to what p4 already uses (P4CONFIG, P4PORT, `p4 set`, ...).
// Once there is a connection in the settings, only the settings' connections
// are used: p4's own settings (which may be stale) are never tried in their
// place; with none at all, p4's own settings are all there is.
struct P4Connection {
    std::wstring port, user, client;
    std::wstring root;  // the workspace's folder; empty: for every file no other connection is for
};

// How to reach version control, set in Source Control > Connect.
struct VcsConnection {
    VcsKind only = VcsKind::None;  // None: detect; Git / Perforce: use only that system
    std::wstring gitExe;           // empty: detected (see findGit / findP4)
    std::wstring p4Exe;            // empty: detected
    std::vector<P4Connection> p4;  // as many as there are servers and workspaces (none: p4's own settings)
    bool autoCheckout = true;      // perforce: run `p4 edit` as soon as a file is edited
};

// Thread-safe; every later query and command uses the new settings.
void setVcsConnection(const VcsConnection& c);
VcsConnection vcsConnection();

// Locates the installed tools: PATH first, then the installers' registry
// entries, then the usual install folders. Empty when not found. The result
// is cached after the first call.
std::wstring findGit();
std::wstring findP4();

// Command-line prefixes for the configured tools, e.g. `p4 -p host:1666 -u me -c ws`.
// p4Cmd: with the connection for the files in `dir` (the one whose root
// holds it, the deepest if several do; else the one without a root).
std::wstring gitCmd();
std::wstring p4Cmd(const std::wstring& dir = std::wstring());
// p4Cmd, but when there are several connections and it is not known yet
// which one the folder's files are of, each is asked in turn (slow: runs
// p4, call it off the UI thread); the one found is remembered.
std::wstring p4CmdFind(const std::wstring& dir);
// p4.exe alone (how every p4Cmd starts).
std::wstring p4Program();
// The connection p4Cmd(dir) uses; false: none (p4's own settings).
bool p4ConnectionFor(const VcsConnection& c, const std::wstring& dir, P4Connection& out);

struct VcsInfo {
    VcsKind kind = VcsKind::None;
    std::wstring label;       // git: branch; perforce: "#have/head"
    std::wstring action;      // perforce: edit / add / ..., empty when not opened
    bool toolMissing = false; // repository found but the command-line tool is not available
    bool tracked = false;     // the file exists in the base revision
    bool opened = false;      // perforce: checked out
    bool haveBase = false;
    std::vector<jnp::u8> base;  // raw bytes of the base revision (git HEAD / perforce #have)
    std::wstring change;      // perforce: changelist the file is open in ("default" or a number)
    std::wstring baseFrom;    // perforce: the depot revision the base came from, e.g. //depot/a.txt#3
    std::wstring baseError;   // why there is no base although the file has history
    std::wstring why;         // not Perforce's: what Perforce said when it was asked about the file (empty: not asked)
    std::wstring connError;   // connections of the settings that could not be reached (login, trust, the server away ...), one a line
};

// Works out which system manages `path` and fetches the base revision of the
// file. Slow (starts processes, may talk to a server): call it off the UI thread.
VcsInfo queryVcs(const std::wstring& path, size_t maxBase);

// One revision of a file, for File History.
struct Revision {
    std::wstring rev;      // Perforce: "5"; Git: short hash
    std::wstring change;   // Perforce changelist; Git: full hash
    std::wstring user;
    long long time = 0;    // seconds since 1970 (UTC)
    std::wstring action;   // edit, add, delete, integrate ... / M, A, D, R
    std::wstring desc;     // full description / commit message
    std::wstring spec;     // what to fetch: "//depot/a.txt#5" or "<hash>:<path in repo>"
};

// Newest first. Runs git / p4: call off the UI thread for very long histories.
bool fileHistory(const std::wstring& path, VcsKind kind, std::vector<Revision>& out, std::wstring& err, int max = 500);
// The bytes of one revision (spec from fileHistory).
bool fetchRevision(const std::wstring& path, VcsKind kind, const std::wstring& spec, size_t maxBytes,
                   std::vector<jnp::u8>& out, std::wstring& err);

// Who last changed each line of the latest revision (git blame HEAD / p4
// annotate #have), with that revision's text so it can be matched against
// what is being edited.
struct BlameInfo {
    std::wstring who, change;  // user; changelist number / short commit hash
    long long time = 0;        // seconds since 1970 (UTC); 0 if unknown
    std::wstring summary;      // first line of the description, when known
};
struct Blame {
    std::vector<BlameInfo> infos;  // one per change / commit
    std::vector<int> line;         // per line of the revision: index into infos
    std::string text;              // the revision's text ('\n' line ends)
    std::wstring creator;          // who added the file (its first revision / commit)
    long long created = 0;         // when, seconds since 1970 (UTC); 0 if unknown
};
bool blameFile(const std::wstring& path, VcsKind kind, Blame& out, std::wstring& err);

// Every value of `key` in `p4 -ztag` output, in order.
std::vector<std::string> ztagAll(const std::string& out, const char* key);

std::wstring dirOf(const std::wstring& path);
std::wstring nameOf(const std::wstring& path);
