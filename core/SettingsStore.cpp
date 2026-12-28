#include "SettingsStore.h"

#include "Core.h"

#include <nlohmann/json.hpp>

#include <windows.h>

#include <algorithm>
#include <cstdio>
#include <cwchar>

namespace pent {

std::wstring SettingsStore::directory_;

namespace {

std::string ReadAll(const std::wstring& path) {
    FILE* f = nullptr;
    if (_wfopen_s(&f, path.c_str(), L"rb") != 0 || !f) return {};
    std::string out;
    char buf[4096];
    size_t n = 0;
    while ((n = std::fread(buf, 1, sizeof(buf), f)) > 0) out.append(buf, n);
    std::fclose(f);
    return out;
}

bool WriteAll(const std::wstring& path, const std::string& bytes) {
    FILE* f = nullptr;
    if (_wfopen_s(&f, path.c_str(), L"wb") != 0 || !f) return false;
    const bool ok = std::fwrite(bytes.data(), 1, bytes.size(), f) == bytes.size();
    return std::fclose(f) == 0 && ok;
}

// Windows paths are case-insensitive; matching recents by lowercased copy is
// what keeps "D:\X.pdf" and "d:\x.pdf" as one entry.
std::wstring NormalizePath(const std::wstring& path) {
    std::wstring lower = path;
    for (wchar_t& c : lower) c = static_cast<wchar_t>(towlower(c));
    return lower;
}

std::wstring DefaultDirectory() {
    wchar_t profile[MAX_PATH]{};
    const DWORD n = GetEnvironmentVariableW(L"USERPROFILE", profile, MAX_PATH);
    return (n > 0 && n < MAX_PATH ? std::wstring(profile) : std::wstring(L".")) + L"\\.pentpdf";
}

} // namespace

SettingsStore::SettingsStore() {
    if (directory_.empty()) directory_ = DefaultDirectory();
}

bool SettingsStore::Load() {
    const std::string bytes = ReadAll(directory_ + L"\\settings.json");
    if (bytes.empty()) return true; // no settings yet: keep the defaults
    try {
        auto root = nlohmann::json::parse(bytes);
        viewMode = std::clamp(root.value("viewMode", 2), 0, 2);
        isDark = root.value("isDark", false);
        tocVisible = root.value("tocVisible", false);
        sideTabIndex = std::clamp(root.value("sideTabIndex", 0), 0, 1);
        sessionTabIndex = std::max(0, root.value("sessionTabIndex", 0));
        recents.clear();
        if (root.contains("recents") && root["recents"].is_array()) {
            for (const auto& j : root["recents"]) {
                RecentEntry e;
                e.path = wui::Utf8ToWide(j.value("path", ""));
                e.page = std::max(1, j.value("page", 1));
                e.zoom = j.value("zoom", 1.0);
                e.viewMode = std::clamp(j.value("viewMode", viewMode), 0, 2);
                if (!e.path.empty()) recents.push_back(std::move(e));
                if (recents.size() >= kMaxRecents) break;
            }
        }
        openDocs.clear();
        if (root.contains("openDocs") && root["openDocs"].is_array()) {
            for (const auto& j : root["openDocs"]) {
                if (!j.is_string()) continue;
                const std::wstring path = wui::Utf8ToWide(j.get<std::string>());
                if (!path.empty()) openDocs.push_back(path);
            }
        }
        return true;
    } catch (const std::exception&) {
        return false; // corrupt file: fall back to defaults, overwrite on next save
    }
}

bool SettingsStore::Save() {
    CreateDirectoryW(directory_.c_str(), nullptr); // ERROR_ALREADY_EXISTS is fine
    auto root = nlohmann::json::object();
    root["viewMode"] = viewMode;
    root["isDark"] = isDark;
    root["tocVisible"] = tocVisible;
    root["sideTabIndex"] = sideTabIndex;
    auto list = nlohmann::json::array();
    for (const auto& e : recents) {
        list.push_back({
            {"path", wui::WideToUtf8(e.path)},
            {"page", e.page},
            {"zoom", e.zoom},
            {"viewMode", e.viewMode},
        });
    }
    root["recents"] = std::move(list);
    auto open = nlohmann::json::array();
    for (const auto& path : openDocs) open.push_back(wui::WideToUtf8(path));
    root["openDocs"] = std::move(open);
    root["sessionTabIndex"] = sessionTabIndex;
    return WriteAll(directory_ + L"\\settings.json", root.dump(2));
}

void SettingsStore::TouchRecent(const std::wstring& path, int page, double zoom, int viewMode) {
    if (path.empty()) return;
    const std::wstring key = NormalizePath(path);
    for (auto& e : recents) {
        if (NormalizePath(e.path) == key) {
            e.page = std::max(1, page);
            e.zoom = zoom;
            e.viewMode = std::clamp(viewMode, 0, 2);
            std::rotate(recents.begin(), recents.begin() + (&e - recents.data()),
                        recents.begin() + (&e - recents.data()) + 1);
            return;
        }
    }
    RecentEntry e;
    e.path = path;
    e.page = std::max(1, page);
    e.zoom = zoom;
    e.viewMode = std::clamp(viewMode, 0, 2);
    recents.insert(recents.begin(), std::move(e));
    while (recents.size() > kMaxRecents) recents.pop_back();
}

bool SettingsStore::FindRecent(const std::wstring& path, int& page, double& zoom, int& viewMode) const {
    const std::wstring key = NormalizePath(path);
    for (const auto& e : recents) {
        if (NormalizePath(e.path) == key) {
            page = e.page;
            zoom = e.zoom;
            viewMode = e.viewMode;
            return true;
        }
    }
    return false;
}

} // namespace pent
