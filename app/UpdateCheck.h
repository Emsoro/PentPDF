// SPDX-License-Identifier: MIT
// Update check against the Emsoro Studio apps.json catalog (same protocol as
// NotepadX / Jmark: fetch the catalog over HTTPS, find this app's entry,
// compare dotted numeric versions and open the entry's download URL).
#pragma once

#include <string>
#include <string_view>
#include <vector>

namespace pent::update {

// One entry of the remote apps.json catalog.
struct AppInfo {
    std::string id;
    std::string name;
    std::string version;
    std::string page;
    std::string download;
};

// Result of one background check, ready to be handed back to the UI thread.
struct UpdateResult {
    bool ok = false;       // catalog fetched and parsed, app entry found
    bool newer = false;    // remote version > current version
    std::wstring version;  // remote version string (wide)
    std::wstring downloadUrl;
};

// Compare dotted numeric versions ("1.2.16" > "1.2.15").
// Returns < 0 when a < b, > 0 when a > b, 0 when equal. A leading "v" is
// ignored; only the leading run of digits of each component is significant.
int CompareVersions(std::string_view a, std::string_view b);

// Parse the apps.json catalog. Returns false when the JSON is malformed or
// has no "apps" array. Individual entries missing id/version are skipped.
bool ParseAppCatalog(std::string_view json, std::vector<AppInfo>& out);

// Fetch the catalog over HTTPS and return the entry matching appId.
// timeoutMs applies to resolve/connect/send/receive. Returns false on any
// network, HTTP-status or parse failure (callers fail silently).
bool FetchAppInfo(std::string_view appId,
                  std::wstring_view url,
                  AppInfo& out,
                  int timeoutMs = 6000);

// Blocking end-to-end check: fetch the catalog, find appId and compare its
// version with currentVersion. Safe to call from a worker thread.
UpdateResult CheckAppUpdate(std::string_view appId,
                            std::string_view currentVersion,
                            int timeoutMs = 6000);

// Well-known values used by the About card.
const char* CatalogUrl() noexcept;  // https://www.emsoro.cn/assets/download/apps.json
const char* WebsiteUrl() noexcept;  // https://www.emsoro.cn
const char* SelfAppId() noexcept;   // pentpdf

} // namespace pent::update
