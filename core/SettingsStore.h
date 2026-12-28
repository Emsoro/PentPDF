// User settings for PentPdf, persisted as JSON under %USERPROFILE%\.pentpdf.
// Holds the browse mode, the theme and the reading position of the most
// recently opened documents, so reopening a PDF resumes where the reader left.
#pragma once

#include <string>
#include <vector>

namespace pent {

struct RecentEntry {
    std::wstring path;
    int page = 1;
    double zoom = 1.0;
    int viewMode = 2; // browsing mode this file was last read in
};

class SettingsStore {
public:
    SettingsStore();

    // Test hook: the selftest redirects the store into a temp directory so it
    // never touches the user's real reading history.
    static void SetDirectory(const std::wstring& dir) { directory_ = dir; }
    static const std::wstring& Directory() { return directory_; }

    bool Load();
    bool Save();

    int viewMode = 2; // continuous scrolling is the default for new documents
    bool isDark = false;
    bool tocVisible = false;  // left panel starts collapsed for new documents
    int sideTabIndex = 0;     // last selected side pane: 0 = outline, 1 = annotations
    std::vector<RecentEntry> recents; // newest first, capped at kMaxRecents
    // Documents still open when the app last exited. Unlike recents, closing a
    // tab removes the path here, so startup never resurrects a closed document.
    std::vector<std::wstring> openDocs;
    int sessionTabIndex = 0;

    static constexpr size_t kMaxRecents = 20;
    // Moves the path to the front of the recents list, updating or creating its
    // entry; drops the oldest entries beyond the cap.
    void TouchRecent(const std::wstring& path, int page, double zoom, int viewMode);
    bool FindRecent(const std::wstring& path, int& page, double& zoom, int& viewMode) const;

private:
    static std::wstring directory_;
};

} // namespace pent
