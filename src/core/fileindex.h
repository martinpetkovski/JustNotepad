#pragma once
// The files of a project (a Git repository, a Perforce workspace): their
// paths below the project's root, the folders they make, and a fuzzy search
// fast enough to run on every keystroke over hundreds of thousands of files.
//
// An index never changes once built; the editor builds a new one in the
// background when the project changes and swaps it in. No OS headers.
#include <string>
#include <string_view>
#include <vector>

#include "types.h"

namespace jnp {

class ProjectIndex {
public:
    static constexpr u32 NONE = 0xFFFFFFFFu;

    // `paths`: below the root, UTF-8, '\' or '/' between folders. Duplicates
    // (in any case) and empty ones are dropped.
    void build(std::vector<std::string> paths);

    size_t size() const { return off_.empty() ? 0 : off_.size() - 1; }
    // Path of file `i` below the root, with '\' between folders. Files are in
    // path order, ignoring ASCII case.
    std::string_view path(u32 i) const { return std::string_view(text_).substr(off_[i], off_[i + 1] - off_[i]); }
    std::string_view name(u32 i) const;  // the part after the last '\'
    std::string_view dir(u32 i) const;   // the part before it ("" at the root)
    std::vector<std::string> paths() const;
    // The same files (in the same case) as `o`.
    bool sameFiles(const ProjectIndex& o) const { return off_ == o.off_ && text_ == o.text_; }

    struct Folder {
        std::string name;          // "" for the root
        u32 parent = NONE;
        std::vector<u32> folders;  // by name, ignoring ASCII case
        std::vector<u32> files;    // file indices, by name
    };
    const Folder& folder(u32 f) const { return folders_[f]; }
    size_t folderCount() const { return folders_.size(); }
    static constexpr u32 root() { return 0; }
    // "" is the root; NONE when no file lies below that folder.
    u32 findFolder(std::string_view rel) const;
    u32 findFile(std::string_view rel) const;

    struct Hit {
        u32 file;
        int score;
    };
    // Space-separated words, every one of which must match ('/' counts as
    // '\'). Each word is best as it stands in the file name, then with its
    // letters in order in the file name, then anywhere in the path. Returns
    // the best `max` hits, best first; `total` gets the number of files that
    // match. `within`, if given, limits the search to those files (the
    // matches of a query this one extends); `all`, if given, receives every
    // match, for the next keystroke. `threads` 0: as many as the machine has.
    std::vector<Hit> search(std::string_view query, size_t max, size_t* total = nullptr, const std::vector<u32>* within = nullptr,
                            std::vector<u32>* all = nullptr, unsigned threads = 0) const;

private:
    std::string text_;           // every path, one after the other
    std::vector<u32> off_;       // where each starts (size() + 1 entries)
    std::vector<u64> mask_;      // which kinds of characters each path holds
    std::vector<Folder> folders_;
    std::vector<std::string> folderKey_;  // lower-case path of each folder, for findFolder
    std::vector<u32> folderByKey_;        // folders sorted by that key
};

// Score of one search word against a path (see ProjectIndex::search), or -1.
// `word` must be lower case.
int pathMatchScore(std::string_view path, std::string_view word);

}  // namespace jnp
