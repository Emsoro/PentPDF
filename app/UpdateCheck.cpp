// SPDX-License-Identifier: MIT
// apps.json update check. The JSON reader is deliberately tiny: the catalog is
// a flat array of string-valued objects, so a full parser would be dead weight.
#include "UpdateCheck.h"

#include <windows.h>
#include <winhttp.h>

#include <algorithm>
#include <cctype>
#include <string>
#include <utility>
#include <vector>

namespace pent::update {
namespace {

class JsonReader {
public:
    explicit JsonReader(std::string_view text) : text_(text) {}

    bool ParseObject(std::vector<AppInfo>& out) {
        SkipWs();
        if (!Consume('{')) return false;
        bool foundApps = false;
        while (true) {
            std::string key;
            if (!ParseString(key)) return false;
            if (!Consume(':')) return false;
            if (key == "apps") {
                if (!ParseApps(out)) return false;
                foundApps = true;
            } else if (!SkipValue()) {
                return false;
            }
            SkipWs();
            if (Consume(',')) continue;
            return Consume('}') && foundApps;
        }
    }

private:
    std::string_view text_;
    std::size_t pos_ = 0;

    void SkipWs() {
        while (pos_ < text_.size()) {
            const unsigned char c = static_cast<unsigned char>(text_[pos_]);
            if (c == ' ' || c == '\t' || c == '\r' || c == '\n') {
                ++pos_;
            } else {
                break;
            }
        }
    }

    bool Consume(char c) {
        SkipWs();
        if (pos_ < text_.size() && text_[pos_] == c) {
            ++pos_;
            return true;
        }
        return false;
    }

    static int HexValue(char c) {
        if (c >= '0' && c <= '9') return c - '0';
        if (c >= 'a' && c <= 'f') return c - 'a' + 10;
        if (c >= 'A' && c <= 'F') return c - 'A' + 10;
        return -1;
    }

    static void AppendUtf8(std::string& out, unsigned codepoint) {
        if (codepoint <= 0x7F) {
            out.push_back(static_cast<char>(codepoint));
        } else if (codepoint <= 0x7FF) {
            out.push_back(static_cast<char>(0xC0 | (codepoint >> 6)));
            out.push_back(static_cast<char>(0x80 | (codepoint & 0x3F)));
        } else if (codepoint <= 0xFFFF) {
            out.push_back(static_cast<char>(0xE0 | (codepoint >> 12)));
            out.push_back(static_cast<char>(0x80 | ((codepoint >> 6) & 0x3F)));
            out.push_back(static_cast<char>(0x80 | (codepoint & 0x3F)));
        } else {
            out.push_back(static_cast<char>(0xF0 | (codepoint >> 18)));
            out.push_back(static_cast<char>(0x80 | ((codepoint >> 12) & 0x3F)));
            out.push_back(static_cast<char>(0x80 | ((codepoint >> 6) & 0x3F)));
            out.push_back(static_cast<char>(0x80 | (codepoint & 0x3F)));
        }
    }

    bool ParseHex4(unsigned& value) {
        if (pos_ + 4 > text_.size()) return false;
        value = 0;
        for (int i = 0; i < 4; ++i) {
            const int digit = HexValue(text_[pos_++]);
            if (digit < 0) return false;
            value = value * 16 + static_cast<unsigned>(digit);
        }
        return true;
    }

    bool ParseString(std::string& out) {
        if (!Consume('"')) return false;
        out.clear();
        while (pos_ < text_.size()) {
            const char c = text_[pos_++];
            if (c == '"') return true;
            if (static_cast<unsigned char>(c) < 0x20) return false;
            if (c != '\\') {
                out.push_back(c);
                continue;
            }
            if (pos_ >= text_.size()) return false;
            const char escape = text_[pos_++];
            switch (escape) {
            case '"':  out.push_back('"');  break;
            case '\\': out.push_back('\\'); break;
            case '/':  out.push_back('/');  break;
            case 'b':  out.push_back('\b'); break;
            case 'f':  out.push_back('\f'); break;
            case 'n':  out.push_back('\n'); break;
            case 'r':  out.push_back('\r'); break;
            case 't':  out.push_back('\t'); break;
            case 'u': {
                unsigned codepoint = 0;
                if (!ParseHex4(codepoint)) return false;
                if (codepoint >= 0xD800 && codepoint <= 0xDBFF &&
                    pos_ + 6 <= text_.size() && text_[pos_] == '\\' &&
                    text_[pos_ + 1] == 'u') {
                    const std::size_t saved = pos_;
                    pos_ += 2;
                    unsigned low = 0;
                    if (ParseHex4(low) && low >= 0xDC00 && low <= 0xDFFF) {
                        codepoint = 0x10000 + ((codepoint - 0xD800) << 10) + (low - 0xDC00);
                    } else {
                        pos_ = saved;
                    }
                }
                AppendUtf8(out, codepoint);
                break;
            }
            default:
                return false;
            }
        }
        return false;
    }

    bool SkipValue() {
        SkipWs();
        if (pos_ >= text_.size()) return false;
        const char c = text_[pos_];
        if (c == '"') {
            std::string ignored;
            return ParseString(ignored);
        }
        if (c == '{' || c == '[') {
            const char open = c;
            const char close = (c == '{') ? '}' : ']';
            int depth = 0;
            bool inString = false;
            bool escaped = false;
            while (pos_ < text_.size()) {
                const char current = text_[pos_++];
                if (inString) {
                    if (escaped) {
                        escaped = false;
                    } else if (current == '\\') {
                        escaped = true;
                    } else if (current == '"') {
                        inString = false;
                    }
                    continue;
                }
                if (current == '"') {
                    inString = true;
                } else if (current == open) {
                    ++depth;
                } else if (current == close) {
                    if (--depth == 0) return true;
                }
            }
            return false;
        }
        const std::size_t start = pos_;
        while (pos_ < text_.size()) {
            const unsigned char v = static_cast<unsigned char>(text_[pos_]);
            if (std::isalnum(v) || v == '-' || v == '+' || v == '.' || v == '_') {
                ++pos_;
            } else {
                break;
            }
        }
        return pos_ > start;
    }

    bool ParseApps(std::vector<AppInfo>& out) {
        if (!Consume('[')) return false;
        if (Consume(']')) return true;
        while (true) {
            AppInfo app;
            if (!ParseAppObject(app)) return false;
            if (!app.id.empty() && !app.version.empty()) out.push_back(std::move(app));
            if (Consume(',')) continue;
            return Consume(']');
        }
    }

    bool ParseAppObject(AppInfo& out) {
        if (!Consume('{')) return false;
        while (true) {
            std::string key;
            if (!ParseString(key)) return false;
            if (!Consume(':')) return false;
            std::string value;
            if (!ParseString(value)) {
                if (!SkipValue()) return false;
                value.clear();
            }
            if (key == "id") {
                out.id = value;
            } else if (key == "name") {
                out.name = value;
            } else if (key == "version") {
                out.version = value;
            } else if (key == "page") {
                out.page = value;
            } else if (key == "download") {
                out.download = value;
            }
            if (Consume(',')) continue;
            return Consume('}');
        }
    }
};

std::vector<std::string_view> SplitVersion(std::string_view version) {
    std::vector<std::string_view> parts;
    std::size_t start = 0;
    while (start <= version.size()) {
        const std::size_t end = version.find('.', start);
        const std::size_t stop = (end == std::string_view::npos) ? version.size() : end;
        std::string_view part = version.substr(start, stop - start);
        if (parts.empty() && !part.empty() && (part.front() == 'v' || part.front() == 'V')) {
            part.remove_prefix(1);
        }
        parts.push_back(part);
        if (end == std::string_view::npos) break;
        start = end + 1;
    }
    return parts;
}

std::wstring Utf8ToWide(std::string_view text) {
    if (text.empty()) return {};
    const int length = ::MultiByteToWideChar(
        CP_UTF8, 0, text.data(), static_cast<int>(text.size()), nullptr, 0);
    if (length <= 0) return {};
    std::wstring result(static_cast<std::size_t>(length), L'\0');
    ::MultiByteToWideChar(
        CP_UTF8, 0, text.data(), static_cast<int>(text.size()), result.data(), length);
    return result;
}

} // namespace

int CompareVersions(std::string_view a, std::string_view b) {
    const std::vector<std::string_view> left = SplitVersion(a);
    const std::vector<std::string_view> right = SplitVersion(b);
    const std::size_t count = std::max(left.size(), right.size());
    for (std::size_t i = 0; i < count; ++i) {
        const std::string_view l = (i < left.size()) ? left[i] : std::string_view();
        const std::string_view r = (i < right.size()) ? right[i] : std::string_view();
        unsigned long long lv = 0;
        unsigned long long rv = 0;
        for (const char c : l) {
            if (!std::isdigit(static_cast<unsigned char>(c))) break;
            lv = lv * 10 + static_cast<unsigned>(c - '0');
        }
        for (const char c : r) {
            if (!std::isdigit(static_cast<unsigned char>(c))) break;
            rv = rv * 10 + static_cast<unsigned>(c - '0');
        }
        if (lv < rv) return -1;
        if (lv > rv) return 1;
    }
    return 0;
}

bool ParseAppCatalog(std::string_view json, std::vector<AppInfo>& out) {
    out.clear();
    JsonReader reader(json);
    return reader.ParseObject(out);
}

bool FetchAppInfo(std::string_view appId,
                  std::wstring_view url,
                  AppInfo& out,
                  int timeoutMs) {
    if (appId.empty() || url.empty()) return false;

    HINTERNET session = ::WinHttpOpen(
        L"PentPDF-UpdateCheck/1.0",
        WINHTTP_ACCESS_TYPE_AUTOMATIC_PROXY,
        WINHTTP_NO_PROXY_NAME,
        WINHTTP_NO_PROXY_BYPASS,
        0);
    if (!session) return false;
    ::WinHttpSetTimeouts(session, timeoutMs, timeoutMs, timeoutMs, timeoutMs);

    URL_COMPONENTSW components{};
    components.dwStructSize = sizeof(components);
    wchar_t host[256] = {};
    wchar_t path[2048] = {};
    components.lpszHostName = host;
    components.dwHostNameLength = static_cast<DWORD>(std::size(host));
    components.lpszUrlPath = path;
    components.dwUrlPathLength = static_cast<DWORD>(std::size(path));
    const std::wstring wideUrl(url);
    if (!::WinHttpCrackUrl(wideUrl.c_str(), 0, 0, &components) || host[0] == L'\0') {
        ::WinHttpCloseHandle(session);
        return false;
    }

    HINTERNET connection = ::WinHttpConnect(session, host, components.nPort, 0);
    if (!connection) {
        ::WinHttpCloseHandle(session);
        return false;
    }

    const DWORD flags = (components.nScheme == INTERNET_SCHEME_HTTPS)
        ? WINHTTP_FLAG_SECURE : 0;
    HINTERNET request = ::WinHttpOpenRequest(
        connection, L"GET", path, nullptr,
        WINHTTP_NO_REFERER, WINHTTP_DEFAULT_ACCEPT_TYPES, flags);
    if (!request) {
        ::WinHttpCloseHandle(connection);
        ::WinHttpCloseHandle(session);
        return false;
    }

    bool ok = ::WinHttpSendRequest(
        request, WINHTTP_NO_ADDITIONAL_HEADERS, 0,
        WINHTTP_NO_REQUEST_DATA, 0, 0, 0) &&
        ::WinHttpReceiveResponse(request, nullptr);
    if (ok) {
        DWORD status = 0;
        DWORD statusSize = sizeof(status);
        ok = ::WinHttpQueryHeaders(
            request,
            WINHTTP_QUERY_STATUS_CODE | WINHTTP_QUERY_FLAG_NUMBER,
            WINHTTP_HEADER_NAME_BY_INDEX,
            &status, &statusSize, WINHTTP_NO_HEADER_INDEX) &&
            status >= 200 && status < 300;
    }

    std::string response;
    if (ok) {
        constexpr std::size_t kMaxResponse = 1024 * 1024;
        char buffer[8192];
        while (true) {
            DWORD read = 0;
            if (!::WinHttpReadData(request, buffer, sizeof(buffer), &read) || read == 0) {
                break;
            }
            response.append(buffer, static_cast<std::size_t>(read));
            if (response.size() > kMaxResponse) {
                ok = false;
                break;
            }
        }
    }

    ::WinHttpCloseHandle(request);
    ::WinHttpCloseHandle(connection);
    ::WinHttpCloseHandle(session);
    if (!ok) return false;

    std::vector<AppInfo> apps;
    if (!ParseAppCatalog(response, apps)) return false;
    const auto it = std::find_if(apps.begin(), apps.end(),
        [&](const AppInfo& app) { return app.id == appId; });
    if (it == apps.end()) return false;
    out = *it;
    return true;
}

UpdateResult CheckAppUpdate(std::string_view appId,
                            std::string_view currentVersion,
                            int timeoutMs) {
    UpdateResult result;
    AppInfo info;
    if (!FetchAppInfo(appId, Utf8ToWide(CatalogUrl()), info, timeoutMs)) {
        return result;
    }
    result.ok = true;
    result.version = Utf8ToWide(info.version);
    result.downloadUrl = Utf8ToWide(info.download);
    result.newer = CompareVersions(info.version, currentVersion) > 0;
    return result;
}

const char* CatalogUrl() noexcept {
    return "https://www.emsoro.cn/assets/download/apps.json";
}

const char* WebsiteUrl() noexcept {
    return "https://www.emsoro.cn";
}

const char* SelfAppId() noexcept {
    return "pentpdf";
}

} // namespace pent::update
