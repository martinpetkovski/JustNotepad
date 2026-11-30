#include "fileindex.h"

#include <algorithm>
#include <thread>

namespace jnp {

namespace {

inline unsigned lowerAscii(unsigned c) { return c >= 'A' && c <= 'Z' ? c + 32 : c; }

// Compares ignoring ASCII case; ties broken by the bytes themselves, so the order is total.
int compareNoCase(std::string_view a, std::string_view b) {
    const size_t n = std::min(a.size(), b.size());
    for (size_t i = 0; i < n; i++) {
        const unsigned x = lowerAscii((u8)a[i]), y = lowerAscii((u8)b[i]);
        if (x != y) return x < y ? -1 : 1;
    }
    if (a.size() != b.size()) return a.size() < b.size() ? -1 : 1;
    return a.compare(b) < 0 ? -1 : a.compare(b) > 0 ? 1 : 0;
}

bool lessNoCase(std::string_view a, std::string_view b) { return compareNoCase(a, b) < 0; }

// The same order, case ignored altogether (no tie-break).
bool lessCaseless(std::string_view a, std::string_view b) {
    const size_t n = std::min(a.size(), b.size());
    for (size_t i = 0; i < n; i++) {
        const unsigned x = lowerAscii((u8)a[i]), y = lowerAscii((u8)b[i]);
        if (x != y) return x < y;
    }
    return a.size() < b.size();
}

bool equalNoCase(std::string_view a, std::string_view b) {
    if (a.size() != b.size()) return false;
    for (size_t i = 0; i < a.size(); i++)
        if (lowerAscii((u8)a[i]) != lowerAscii((u8)b[i])) return false;
    return true;
}

std::string lowerCopy(std::string_view s) {
    std::string r(s);
    for (char& c : r) c = (char)lowerAscii((u8)c);
    return r;
}

// One bit per kind of character: letters, digits, a few separators, the rest.
// A path can only match a query whose bits it has all of.
inline u64 charBit(unsigned c) {
    c = lowerAscii(c);
    if (c >= 'a' && c <= 'z') return 1ull << (c - 'a');
    if (c >= '0' && c <= '9') return 1ull << (26 + c - '0');
    switch (c) {
    case '.': return 1ull << 36;
    case '_': return 1ull << 37;
    case '-': return 1ull << 38;
    case '\\': return 1ull << 39;
    case ' ': return 1ull << 40;
    }
    return c >= 0x80 ? 1ull << 41 : 1ull << 42;
}

u64 maskOf(std::string_view s) {
    u64 m = 0;
    for (char c : s) m |= charBit((u8)c);
    return m;
}

// Where `q` (lower case) occurs in `s` from `from` on, ignoring ASCII case.
size_t findNoCase(std::string_view s, size_t from, std::string_view q) {
    const size_t n = s.size(), m = q.size();
    if (m == 0) return from <= n ? from : std::string_view::npos;
    const unsigned q0 = (u8)q[0];
    for (size_t i = from; i + m <= n; i++) {
        if (lowerAscii((u8)s[i]) != q0) continue;
        size_t k = 1;
        while (k < m && lowerAscii((u8)s[i + k]) == (u8)q[k]) k++;
        if (k == m) return i;
    }
    return std::string_view::npos;
}

// The letters of `q` in `s` (from `from` on) in order, as in an editor's "go
// to file": runs and starts of words count for more; a late start and a long
// text count against. -1 when they are not all there.
int fuzzyScore(std::string_view s, size_t from, std::string_view q) {
    const size_t n = s.size(), m = q.size();
    if (m == 0) return 0;
    if (from > n || n - from < m) return -1;
    int score = 0, run = 0;
    size_t qi = 0, first = n;
    for (size_t i = from; i < n && qi < m; i++) {
        const unsigned c = (u8)s[i];
        if (lowerAscii(c) != (u8)q[qi]) {
            run = 0;
            continue;
        }
        const unsigned prev = i > from ? (u8)s[i - 1] : (unsigned)'\\';
        const bool wordStart = prev == '\\' || prev == '/' || prev == '_' || prev == '-' || prev == '.' || prev == ' ' ||
                               (c >= 'A' && c <= 'Z' && prev >= 'a' && prev <= 'z');
        score += 1 + (wordStart ? 8 : 0) + (run > 0 ? 4 + 2 * std::min(run, 4) : 0);
        run++;
        if (first == n) first = i;
        qi++;
    }
    if (qi < m) return -1;
    return 100 + score - (int)std::min<size_t>(first - from, 20) - (int)std::min<size_t>((n - from) / 4, 30);
}

}  // namespace

int pathMatchScore(std::string_view path, std::string_view word) {
    const size_t slash = path.find_last_of('\\');
    const size_t name = slash == std::string_view::npos ? 0 : slash + 1;
    if (word.find('\\') == std::string_view::npos) {
        const size_t at = findNoCase(path, name, word);
        if (at != std::string_view::npos) {
            const size_t nameLen = path.size() - name;
            // The whole name, or all of it but its extension, is best of all.
            const size_t dot = path.find_last_of('.');
            const bool whole = at == name && (word.size() == nameLen || (dot != std::string_view::npos && dot > name && word.size() == dot - name));
            return 3000 + (whole ? 600 : 0) + (at == name ? 300 : 0) - (int)std::min<size_t>(nameLen, 200);
        }
        const int s = fuzzyScore(path, name, word);
        if (s >= 0) return 2000 + s;
    }
    const size_t at = findNoCase(path, 0, word);
    if (at != std::string_view::npos) return 1000 - (int)std::min<size_t>(path.size(), 300);
    return fuzzyScore(path, 0, word);
}

void ProjectIndex::build(std::vector<std::string> paths) {
    for (std::string& p : paths) {
        for (char& c : p)
            if (c == '/') c = '\\';
        size_t a = 0, b = p.size();
        while (a < b && p[a] == '\\') a++;
        while (b > a && p[b - 1] == '\\') b--;
        if (a || b != p.size()) p = p.substr(a, b - a);
    }
    std::sort(paths.begin(), paths.end(), [](const std::string& x, const std::string& y) { return lessNoCase(x, y); });
    text_.clear();
    off_.clear();
    mask_.clear();
    size_t bytes = 0;
    for (const std::string& p : paths) bytes += p.size();
    text_.reserve(bytes);
    off_.reserve(paths.size() + 1);
    mask_.reserve(paths.size());
    std::string_view last;
    bool haveLast = false;
    for (const std::string& p : paths) {
        if (p.empty() || (haveLast && equalNoCase(p, last))) continue;
        off_.push_back((u32)text_.size());
        text_ += p;
        mask_.push_back(maskOf(p));
        last = p;
        haveLast = true;
    }
    off_.push_back((u32)text_.size());
    std::vector<std::string>().swap(paths);

    // The folders. Files are in path order, so the files of a folder (and its
    // folders) come together; a folder's path is found again by a short walk
    // up the chain of folders seen last.
    folders_.assign(1, Folder());
    folderKey_.assign(1, std::string());
    std::vector<u32> chain{0};  // the folders of the last file, from the root down
    const u32 n = (u32)size();
    for (u32 i = 0; i < n; i++) {
        const std::string_view p = path(i);
        size_t start = 0;
        size_t depth = 1;
        for (;;) {
            const size_t k = p.find('\\', start);
            if (k == std::string_view::npos) break;
            const std::string_view part = p.substr(start, k - start);
            if (depth < chain.size() && equalNoCase(folders_[chain[depth]].name, part)) {
                // Same folder as the last file at this depth.
            } else {
                // A new folder: everything below a folder sorts together, so
                // once left it never comes back.
                chain.resize(depth);
                const u32 parent = chain.back();
                const u32 f = (u32)folders_.size();
                Folder nf;
                nf.name = std::string(part);
                nf.parent = parent;
                folders_.push_back(std::move(nf));
                folderKey_.push_back(lowerCopy(p.substr(0, k)));
                folders_[parent].folders.push_back(f);
                chain.push_back(f);
            }
            depth++;
            start = k + 1;
        }
        chain.resize(depth);
        folders_[chain.back()].files.push_back(i);
    }
    for (Folder& f : folders_) {
        std::sort(f.folders.begin(), f.folders.end(), [&](u32 a, u32 b) { return lessNoCase(folders_[a].name, folders_[b].name); });
        std::sort(f.files.begin(), f.files.end(), [&](u32 a, u32 b) { return lessNoCase(name(a), name(b)); });
    }
    folderByKey_.resize(folders_.size());
    for (u32 i = 0; i < (u32)folders_.size(); i++) folderByKey_[i] = i;
    std::sort(folderByKey_.begin(), folderByKey_.end(), [&](u32 a, u32 b) { return folderKey_[a] < folderKey_[b]; });
}

std::string_view ProjectIndex::name(u32 i) const {
    const std::string_view p = path(i);
    const size_t k = p.find_last_of('\\');
    return k == std::string_view::npos ? p : p.substr(k + 1);
}

std::string_view ProjectIndex::dir(u32 i) const {
    const std::string_view p = path(i);
    const size_t k = p.find_last_of('\\');
    return k == std::string_view::npos ? std::string_view() : p.substr(0, k);
}

std::vector<std::string> ProjectIndex::paths() const {
    std::vector<std::string> v;
    v.reserve(size());
    for (u32 i = 0; i < (u32)size(); i++) v.emplace_back(path(i));
    return v;
}

u32 ProjectIndex::findFolder(std::string_view rel) const {
    std::string key = lowerCopy(rel);
    for (char& c : key)
        if (c == '/') c = '\\';
    while (!key.empty() && key.back() == '\\') key.pop_back();
    auto it = std::lower_bound(folderByKey_.begin(), folderByKey_.end(), key,
                               [&](u32 f, const std::string& k) { return folderKey_[f] < k; });
    return it != folderByKey_.end() && folderKey_[*it] == key ? *it : NONE;
}

u32 ProjectIndex::findFile(std::string_view rel) const {
    std::string key(rel);
    for (char& c : key)
        if (c == '/') c = '\\';
    u32 lo = 0, hi = (u32)size();
    while (lo < hi) {
        const u32 mid = lo + (hi - lo) / 2;
        if (lessCaseless(path(mid), key)) lo = mid + 1;
        else hi = mid;
    }
    return lo < size() && equalNoCase(path(lo), key) ? lo : NONE;
}

std::vector<ProjectIndex::Hit> ProjectIndex::search(std::string_view query, size_t max, size_t* total, const std::vector<u32>* within,
                                                    std::vector<u32>* all, unsigned threads) const {
    std::vector<std::string> words;
    {
        std::string w;
        for (char ch : query) {
            const unsigned c = (u8)ch;
            if (c == ' ' || c == '\t') {
                if (!w.empty()) words.push_back(std::move(w));
                w.clear();
            } else {
                w += (char)(c == '/' ? '\\' : lowerAscii(c));
            }
        }
        if (!w.empty()) words.push_back(std::move(w));
    }
    if (total) *total = 0;
    if (all) all->clear();
    if (words.empty() || size() == 0) return {};
    u64 need = 0;
    for (const std::string& w : words) need |= maskOf(w);

    const size_t count = within ? within->size() : size();
    unsigned nt = threads ? threads : std::max(1u, std::thread::hardware_concurrency());
    nt = (unsigned)std::min<size_t>(nt, std::max<size_t>(1, count / 20000));  // small lists: not worth the threads
    nt = std::max(1u, std::min(nt, 16u));
    std::vector<std::vector<Hit>> parts(nt);
    auto work = [&](unsigned t) {
        std::vector<Hit>& out = parts[t];
        const size_t a = count * t / nt, b = count * (t + 1) / nt;
        for (size_t k = a; k < b; k++) {
            const u32 i = within ? (*within)[k] : (u32)k;
            if ((mask_[i] & need) != need) continue;
            const std::string_view p = path(i);
            int sum = 0;
            bool ok = true;
            for (const std::string& w : words) {
                const int s = pathMatchScore(p, w);
                if (s < 0) {
                    ok = false;
                    break;
                }
                sum += s;
            }
            if (ok) out.push_back({i, sum});
        }
    };
    if (nt == 1) {
        work(0);
    } else {
        std::vector<std::thread> pool;
        for (unsigned t = 1; t < nt; t++) pool.emplace_back(work, t);
        work(0);
        for (auto& th : pool) th.join();
    }
    std::vector<Hit> hits;
    size_t n = 0;
    for (const auto& p : parts) n += p.size();
    hits.reserve(n);
    for (auto& p : parts) hits.insert(hits.end(), p.begin(), p.end());
    if (total) *total = hits.size();
    if (all) {
        all->reserve(hits.size());
        for (const Hit& h : hits) all->push_back(h.file);  // in index order, as `within` wants
    }
    auto better = [&](const Hit& x, const Hit& y) {
        if (x.score != y.score) return x.score > y.score;
        const size_t lx = off_[x.file + 1] - off_[x.file], ly = off_[y.file + 1] - off_[y.file];
        if (lx != ly) return lx < ly;
        return x.file < y.file;
    };
    const size_t shown = std::min(max, hits.size());
    std::partial_sort(hits.begin(), hits.begin() + (std::ptrdiff_t)shown, hits.end(), better);
    hits.resize(shown);
    return hits;
}

}  // namespace jnp
