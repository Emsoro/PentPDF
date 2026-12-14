#include "EpubDocument.h"

#include "Widget.h" // TextSystem

#include <zlib.h>

#include <windows.h>
#include <wincodec.h>
#include <wrl/client.h>

#include <algorithm>
#include <cctype>
#include <cmath>
#include <cstdio>
#include <cstdlib>
#include <cwctype>
#include <functional>

namespace pent {
namespace {

constexpr uint32_t kLocalSig = 0x04034b50;
constexpr uint32_t kCentralSig = 0x02014b50;
constexpr uint32_t kEndSig = 0x06054b50;

// Fallback viewport, in DIP, used until the view reports its real size. A
// reflowable page is exactly one screen; nothing below assumes a paper size.
constexpr float kDefaultViewportW = 680.0f;
constexpr float kDefaultViewportH = 960.0f;
// ExtractBlocks tags body text with a 14 "CSS unit" size; on screen 100% maps
// that to kBodyFontDip, and headings keep their relative size.
constexpr float kCssBodySize = 14.0f;
constexpr float kBodyFontDip = 16.5f;
constexpr float kLineSpacing = 1.6f;
constexpr float kParagraphGap = 0.45f; // multiples of one line height
constexpr size_t kMaxUncompressed = 64u * 1024u * 1024u;

uint16_t Rd16(const uint8_t* p) {
    return static_cast<uint16_t>(p[0] | (p[1] << 8));
}
uint32_t Rd32(const uint8_t* p) {
    return static_cast<uint32_t>(p[0]) | (static_cast<uint32_t>(p[1]) << 8) |
           (static_cast<uint32_t>(p[2]) << 16) | (static_cast<uint32_t>(p[3]) << 24);
}

bool ReadAllBytes(const std::wstring& path, std::vector<uint8_t>& out) {
    FILE* f = nullptr;
    if (_wfopen_s(&f, path.c_str(), L"rb") != 0 || !f) return false;
    char buf[8192];
    size_t n = 0;
    while ((n = fread(buf, 1, sizeof(buf), f)) > 0)
        out.insert(out.end(), buf, buf + n);
    fclose(f);
    return true;
}

// Minimal ZIP reader. Only stored and deflated entries are needed for EPUB;
// raw inflate is provided by the statically linked zlib.
bool ReadZip(const std::wstring& path, std::map<std::string, std::string>& files,
             std::wstring& error) {
    std::vector<uint8_t> bytes;
    if (!ReadAllBytes(path, bytes)) {
        error = L"Cannot read EPUB file";
        return false;
    }
    size_t eocd = std::string::npos;
    const size_t lower = bytes.size() > 66000 ? bytes.size() - 66000 : 0;
    for (size_t pos = bytes.size() >= 22 ? bytes.size() - 22 : 0;; --pos) {
        if (pos + 22 <= bytes.size() && Rd32(&bytes[pos]) == kEndSig) {
            eocd = pos;
            break;
        }
        if (pos <= lower) break;
    }
    if (eocd == std::string::npos) {
        error = L"Not a ZIP/EPUB archive (no end-of-central-directory)";
        return false;
    }
    const uint16_t count = Rd16(&bytes[eocd + 10]);
    size_t p = Rd32(&bytes[eocd + 16]);
    size_t total = 0;
    for (uint16_t i = 0; i < count; ++i) {
        if (p + 46 > bytes.size() || Rd32(&bytes[p]) != kCentralSig) break;
        const uint16_t method = Rd16(&bytes[p + 10]);
        const uint32_t comp = Rd32(&bytes[p + 20]);
        const uint32_t uncomp = Rd32(&bytes[p + 24]);
        const uint16_t nameLen = Rd16(&bytes[p + 28]);
        const uint16_t extraLen = Rd16(&bytes[p + 30]);
        const uint16_t commentLen = Rd16(&bytes[p + 32]);
        const uint32_t local = Rd32(&bytes[p + 42]);
        if (p + 46 + nameLen + extraLen + commentLen > bytes.size()) break;
        const std::string name(reinterpret_cast<const char*>(&bytes[p + 46]), nameLen);
        p += 46 + nameLen + extraLen + commentLen;

        // Every offset comes from the file, so check it with size_t math: a
        // wrapped 32-bit `local + 30` would pass a plain upper-bound test and
        // then read far outside the buffer.
        if (local > bytes.size() || bytes.size() - local < 30 ||
            Rd32(&bytes[local]) != kLocalSig) continue;
        const uint16_t lName = Rd16(&bytes[local + 26]);
        const uint16_t lExtra = Rd16(&bytes[local + 28]);
        if (lName > bytes.size() - local - 30) continue;
        const size_t data = local + 30 + lName + lExtra;
        if (data > bytes.size() || comp > bytes.size() - data) continue;

        // Bound each allocation by the remaining total budget instead of an
        // arbitrary per-entry cap: real books often embed a font larger than
        // 16 MB while still staying far below the overall limit.
        const size_t remaining = total < kMaxUncompressed ? kMaxUncompressed - total : 0;
        std::string content;
        if (method == 0) {
            if (comp > remaining) {
                error = L"EPUB expands beyond the size limit";
                return false;
            }
            content.assign(reinterpret_cast<const char*>(&bytes[data]), comp);
        } else if (method == 8) {
            if (uncomp > remaining) {
                error = L"EPUB expands beyond the size limit";
                return false;
            }
            content.resize(uncomp);
            z_stream zs{};
            if (inflateInit2(&zs, -MAX_WBITS) != Z_OK) {
                error = L"zlib initialisation failed";
                return false;
            }
            zs.next_in = reinterpret_cast<Bytef*>(&bytes[data]);
            zs.avail_in = comp;
            zs.next_out = reinterpret_cast<Bytef*>(content.data());
            zs.avail_out = uncomp;
            const int result = inflate(&zs, Z_FINISH);
            inflateEnd(&zs);
            if (result != Z_STREAM_END) continue;
            content.resize(uncomp - zs.avail_out);
        } else {
            continue;
        }
        total += content.size();
        if (total > kMaxUncompressed) {
            error = L"EPUB expands beyond the size limit";
            return false;
        }
        files[name] = std::move(content);
    }
    return !files.empty();
}

std::string Trim(const std::string& s) {
    size_t a = 0, b = s.size();
    while (a < b && std::isspace(static_cast<unsigned char>(s[a]))) ++a;
    while (b > a && std::isspace(static_cast<unsigned char>(s[b - 1]))) --b;
    return s.substr(a, b - a);
}

std::string Lower(std::string s) {
    std::transform(s.begin(), s.end(), s.begin(),
                   [](unsigned char c) { return static_cast<char>(std::tolower(c)); });
    return s;
}

std::string LocalName(std::string s) {
    const size_t colon = s.rfind(':');
    if (colon != std::string::npos) s = s.substr(colon + 1);
    return Lower(s);
}

void AppendUtf8(std::string& out, unsigned cp) {
    if (cp < 0x80) out.push_back(static_cast<char>(cp));
    else if (cp < 0x800) {
        out.push_back(static_cast<char>(0xC0 | (cp >> 6)));
        out.push_back(static_cast<char>(0x80 | (cp & 0x3F)));
    } else if (cp < 0x10000) {
        out.push_back(static_cast<char>(0xE0 | (cp >> 12)));
        out.push_back(static_cast<char>(0x80 | ((cp >> 6) & 0x3F)));
        out.push_back(static_cast<char>(0x80 | (cp & 0x3F)));
    } else {
        out.push_back(static_cast<char>(0xF0 | (cp >> 18)));
        out.push_back(static_cast<char>(0x80 | ((cp >> 12) & 0x3F)));
        out.push_back(static_cast<char>(0x80 | ((cp >> 6) & 0x3F)));
        out.push_back(static_cast<char>(0x80 | (cp & 0x3F)));
    }
}

// HTML named entities that show up in prose and captions; numeric ones are
// handled below. Keeping the list small keeps lookups fast.
unsigned NamedEntity(const std::string& e) {
    static const struct {
        const char* name;
        unsigned cp;
    } kEntities[] = {
        {"nbsp", 0xA0}, {"ensp", 0x2002}, {"emsp", 0x2003}, {"thinsp", 0x2009},
        {"mdash", 0x2014}, {"ndash", 0x2013}, {"lsquo", 0x2018}, {"rsquo", 0x2019},
        {"sbquo", 0x201A}, {"ldquo", 0x201C}, {"rdquo", 0x201D}, {"bdquo", 0x201E},
        {"hellip", 0x2026}, {"middot", 0xB7}, {"bull", 0x2022}, {"dagger", 0x2020},
        {"Dagger", 0x2021}, {"permil", 0x2030}, {"prime", 0x2032}, {"Prime", 0x2033},
        {"euro", 0x20AC}, {"copy", 0xA9}, {"reg", 0xAE}, {"trade", 0x2122},
        {"deg", 0xB0}, {"plusmn", 0xB1}, {"times", 0xD7}, {"divide", 0xF7},
        {"frac12", 0xBD}, {"frac14", 0xBC}, {"frac34", 0xBE}, {"sup1", 0xB9},
        {"sup2", 0xB2}, {"sup3", 0xB3}, {"micro", 0xB5}, {"para", 0xB6},
        {"sect", 0xA7}, {"laquo", 0xAB}, {"raquo", 0xBB}, {"iexcl", 0xA1},
        {"iquest", 0xBF}, {"szlig", 0xDF}, {"cent", 0xA2}, {"pound", 0xA3},
        {"yen", 0xA5}, {"shy", 0xAD}, {"alefsym", 0x2135},
    };
    for (const auto& item : kEntities)
        if (e == item.name) return item.cp;
    return 0;
}

std::string DecodeEntities(const std::string& s) {
    std::string out;
    for (size_t i = 0; i < s.size();) {
        if (s[i] == '&') {
            const size_t semi = s.find(';', i);
            if (semi != std::string::npos && semi - i <= 12) {
                const std::string e = s.substr(i + 1, semi - i - 1);
                if (e == "amp") out.push_back('&');
                else if (e == "lt") out.push_back('<');
                else if (e == "gt") out.push_back('>');
                else if (e == "quot") out.push_back('"');
                else if (e == "apos") out.push_back('\'');
                else if (!e.empty() && e[0] != '#' && NamedEntity(e)) {
                    AppendUtf8(out, NamedEntity(e));
                    i = semi + 1;
                    continue;
                } else if (e.size() > 1 && e[0] == '#') {
                    const unsigned cp = (e[1] == 'x' || e[1] == 'X')
                        ? static_cast<unsigned>(strtoul(e.c_str() + 2, nullptr, 16))
                        : static_cast<unsigned>(strtoul(e.c_str() + 1, nullptr, 10));
                    if (cp <= 0x10FFFF && cp != 0) AppendUtf8(out, cp);
                } else {
                    out.push_back('&');
                    ++i;
                    continue;
                }
                i = semi + 1;
                continue;
            }
        }
        out.push_back(s[i++]);
    }
    return out;
}

struct Tag {
    std::string name;
    std::map<std::string, std::string> attrs;
    bool closing = false;
    bool selfClosing = false;
    size_t begin = 0;
    size_t end = 0;
};

std::vector<Tag> ScanTags(const std::string& xml) {
    std::vector<Tag> tags;
    size_t p = 0;
    while ((p = xml.find('<', p)) != std::string::npos) {
        const size_t q = xml.find('>', p);
        if (q == std::string::npos) break;
        if (xml.compare(p, 4, "<!--") == 0) {
            const size_t e = xml.find("-->", p);
            p = e == std::string::npos ? q + 1 : e + 3;
            continue;
        }
        if (xml.compare(p, 9, "<![CDATA[") == 0) {
            const size_t e = xml.find("]]>", p);
            p = e == std::string::npos ? q + 1 : e + 3;
            continue;
        }
        if (xml.compare(p, 2, "<?") == 0 || xml.compare(p, 2, "<!") == 0) {
            p = q + 1;
            continue;
        }
        std::string inner = Trim(xml.substr(p + 1, q - p - 1));
        Tag tag;
        tag.begin = p;
        tag.end = q + 1;
        if (!inner.empty() && inner.front() == '/') {
            tag.closing = true;
            inner.erase(inner.begin());
            inner = Trim(inner);
        }
        if (!inner.empty() && inner.back() == '/') {
            tag.selfClosing = true;
            inner.pop_back();
        }
        size_t k = 0;
        while (k < inner.size() && !std::isspace(static_cast<unsigned char>(inner[k])) &&
               inner[k] != '/') ++k;
        tag.name = LocalName(inner.substr(0, k));
        while (k < inner.size()) {
            while (k < inner.size() && std::isspace(static_cast<unsigned char>(inner[k]))) ++k;
            const size_t nameStart = k;
            while (k < inner.size() &&
                   (std::isalnum(static_cast<unsigned char>(inner[k])) || inner[k] == '_' ||
                    inner[k] == '-' || inner[k] == ':')) ++k;
            if (k == nameStart) { ++k; continue; }
            const std::string attrName = LocalName(inner.substr(nameStart, k - nameStart));
            while (k < inner.size() && std::isspace(static_cast<unsigned char>(inner[k]))) ++k;
            if (k < inner.size() && inner[k] == '=') {
                ++k;
                while (k < inner.size() && std::isspace(static_cast<unsigned char>(inner[k]))) ++k;
                std::string value;
                if (k < inner.size() && (inner[k] == '"' || inner[k] == '\'')) {
                    const char quote = inner[k++];
                    const size_t valueStart = k;
                    while (k < inner.size() && inner[k] != quote) ++k;
                    value = inner.substr(valueStart, k - valueStart);
                    if (k < inner.size()) ++k;
                } else {
                    const size_t valueStart = k;
                    while (k < inner.size() && !std::isspace(static_cast<unsigned char>(inner[k]))) ++k;
                    value = inner.substr(valueStart, k - valueStart);
                }
                tag.attrs[attrName] = DecodeEntities(value);
            } else {
                tag.attrs[attrName] = std::string();
            }
        }
        tags.push_back(std::move(tag));
        p = q + 1;
    }
    return tags;
}

std::vector<std::string> Split(const std::string& s, char sep) {
    std::vector<std::string> parts;
    size_t start = 0;
    while (start <= s.size()) {
        const size_t end = s.find(sep, start);
        if (end == std::string::npos) {
            parts.push_back(s.substr(start));
            break;
        }
        parts.push_back(s.substr(start, end - start));
        start = end + 1;
    }
    return parts;
}

std::string ResolvePath(const std::string& baseDir, const std::string& href) {
    std::string h = href.substr(0, href.find_first_of("#?"));
    h = DecodeEntities(h);
    // An href spells a space as %20; the zip entry itself has a literal space.
    std::string decoded;
    for (size_t i = 0; i < h.size(); ++i) {
        if (h[i] == '%' && i + 2 < h.size() &&
            std::isxdigit(static_cast<unsigned char>(h[i + 1])) &&
            std::isxdigit(static_cast<unsigned char>(h[i + 2]))) {
            decoded.push_back(static_cast<char>(std::strtol(h.substr(i + 1, 2).c_str(), nullptr, 16)));
            i += 2;
        } else {
            decoded.push_back(h[i]);
        }
    }
    h = std::move(decoded);
    if (!h.empty() && h.front() == '/') return h.substr(1);
    std::vector<std::string> parts;
    auto addParts = [&](const std::string& source) {
        for (const auto& part : Split(source, '/')) {
            if (part.empty() || part == ".") continue;
            if (part == "..") { if (!parts.empty()) parts.pop_back(); }
            else parts.push_back(part);
        }
    };
    addParts(baseDir);
    addParts(h);
    std::string out;
    for (const auto& part : parts) {
        if (!out.empty()) out.push_back('/');
        out += part;
    }
    return out;
}

std::string FileNameFromPath(const std::string& path) {
    const size_t slash = path.find_last_of('/');
    return slash == std::string::npos ? path : path.substr(slash + 1);
}

float MeasureText(const std::wstring& text, float fontSize, int weight) {
    if (auto* svc = wui::TextSystem::Get()) return svc->Measure(text, fontSize, weight).w;
    return static_cast<float>(text.size()) * fontSize * 0.55f;
}

float LineHeight(float fontSize) {
    if (auto* svc = wui::TextSystem::Get()) return svc->LineHeight(fontSize);
    return fontSize * 1.45f;
}

// CSS colours in EPUBs are nearly always one of these; anything fancier falls
// back to the surrounding colour.
uint32_t ParseCssColor(const std::string& value, uint32_t fallback) {
    std::string s = Lower(Trim(value));
    if (s.empty()) return fallback;
    if (!s.empty() && s[0] == '#') {
        s.erase(s.begin());
        if (s.size() == 3) {
            const unsigned r = static_cast<unsigned>(strtoul(s.substr(0, 1).c_str(), nullptr, 16));
            const unsigned g = static_cast<unsigned>(strtoul(s.substr(1, 1).c_str(), nullptr, 16));
            const unsigned b = static_cast<unsigned>(strtoul(s.substr(2, 1).c_str(), nullptr, 16));
            return 0xFF000000u | ((r * 17) << 16) | ((g * 17) << 8) | (b * 17);
        }
        if (s.size() >= 6 &&
            std::all_of(s.begin(), s.begin() + 6, [](unsigned char c) { return std::isxdigit(c) != 0; })) {
            const unsigned v = static_cast<unsigned>(strtoul(s.substr(0, 6).c_str(), nullptr, 16));
            return 0xFF000000u | v;
        }
        return fallback;
    }
    if (s.compare(0, 4, "rgb(") == 0 || s.compare(0, 5, "rgba(") == 0) {
        const size_t open = s.find('(');
        const size_t close = s.find(')');
        std::string body = s.substr(open + 1, close == std::string::npos ? std::string::npos : close - open - 1);
        for (char& c : body)
            if (c == ',' || c == '/') c = ' ';
        unsigned r = 0, g = 0, b = 0;
        if (std::sscanf(body.c_str(), "%u %u %u", &r, &g, &b) == 3)
            return 0xFF000000u | ((std::min(r, 255u)) << 16) | ((std::min(g, 255u)) << 8) |
                   std::min(b, 255u);
        return fallback;
    }
    struct Named { const char* name; uint32_t argb; };
    static const Named kNamed[] = {
        {"black", 0xFF000000u}, {"white", 0xFFFFFFFFu}, {"red", 0xFFFF0000u},
        {"green", 0xFF008000u}, {"lime", 0xFF00FF00u}, {"blue", 0xFF0000FFu},
        {"navy", 0xFF000080u}, {"teal", 0xFF008080u}, {"aqua", 0xFF00FFFFu},
        {"silver", 0xFFC0C0C0u}, {"gray", 0xFF808080u}, {"grey", 0xFF808080u},
        {"maroon", 0xFF800000u}, {"olive", 0xFF808000u}, {"purple", 0xFF800080u},
        {"fuchsia", 0xFFFF00FFu}, {"yellow", 0xFFFFFF00u}, {"orange", 0xFFFFA500u},
        {"brown", 0xFFA52A2Au}, {"pink", 0xFFFFC0CBu},
    };
    for (const auto& entry : kNamed)
        if (s == entry.name) return entry.argb;
    return fallback;
}

// font-size in a style attribute, relative to the inherited size.
float ParseCssFontSize(const std::string& value, float base) {
    const std::string s = Lower(Trim(value));
    if (s.empty()) return base;
    if (s == "xx-small") return base * 0.6f;
    if (s == "x-small") return base * 0.75f;
    if (s == "small") return base * 0.89f;
    if (s == "medium") return base;
    if (s == "large") return base * 1.2f;
    if (s == "x-large") return base * 1.5f;
    if (s == "xx-large") return base * 2.0f;
    char* end = nullptr;
    const float n = std::strtof(s.c_str(), &end);
    if (end == s.c_str() || n <= 0) return base;
    const std::string unit = Trim(std::string(end));
    if (unit == "%") return base * n / 100.0f;
    if (unit == "em" || unit == "rem") return base * n;
    if (unit == "px") return n * 0.875f;   // 16px CSS == the 14-unit body
    if (unit == "pt") return n * 1.1667f;  // 1pt = 4/3 px
    return base;
}

void ApplyCssDeclarations(const std::string& css, float& size, uint32_t& color, int& weight) {
    size_t p = 0;
    while (p <= css.size()) {
        const size_t semi = css.find(';', p);
        const std::string decl = css.substr(p, semi == std::string::npos ? std::string::npos : semi - p);
        const size_t colon = decl.find(':');
        if (colon != std::string::npos) {
            const std::string key = Lower(Trim(decl.substr(0, colon)));
            const std::string val = Lower(Trim(decl.substr(colon + 1)));
            if (key == "color") color = ParseCssColor(val, color);
            else if (key == "font-size") size = ParseCssFontSize(val, size);
            else if (key == "font-weight") {
                if (val == "bold" || val == "bolder" || val == "600" || val == "700" ||
                    val == "800" || val == "900")
                    weight = wui::WeightBold;
                else if (val == "normal" || val == "lighter" || val == "400")
                    weight = wui::WeightNormal;
            }
        }
        if (semi == std::string::npos) break;
        p = semi + 1;
    }
}

std::string StripCssComments(const std::string& s) {
    std::string out;
    size_t p = 0;
    while (p < s.size()) {
        const size_t open = s.find("/*", p);
        if (open == std::string::npos) {
            out.append(s, p, std::string::npos);
            break;
        }
        out.append(s, p, open - p);
        const size_t close = s.find("*/", open + 2);
        if (close == std::string::npos) break;
        p = close + 2;
    }
    return out;
}

bool IsCssIdent(char c) {
    return std::isalnum(static_cast<unsigned char>(c)) || c == '_' || c == '-' ||
           static_cast<unsigned char>(c) >= 0x80;
}

// Defined further down; the stylesheet parser needs them before that point.
float ParseCssPx(const std::string& token, bool& ok);
void SplitCssTokens(const std::string& value, std::vector<std::string>& out);
void ParseCssBorder(const std::string& value, float& width, uint32_t& color);
void ParseCssPadding(const std::string& value, float& padX, float& padY);

// "section[data-type=\"sect1\"] > div h1" -> compounds with combinators. Pseudo
// classes/elements are dropped: their styling does not affect static text.
bool ParseSelectorText(const std::string& text, CssSelector& out) {
    size_t i = 0;
    char combinator = ' ';
    bool first = true;
    while (i < text.size()) {
        while (i < text.size() && std::isspace(static_cast<unsigned char>(text[i]))) ++i;
        if (i >= text.size()) break;
        const char c0 = text[i];
        if (c0 == '>') { combinator = '>'; ++i; continue; }
        if (c0 == '+' || c0 == '~') return false; // sibling combinators unsupported
        CssCompound comp;
        comp.combinator = first ? ' ' : combinator;
        bool any = false;
        while (i < text.size()) {
            const char c = text[i];
            if (std::isspace(static_cast<unsigned char>(c)) || c == '>' || c == '+' || c == '~') break;
            if (c == '*') { ++i; any = true; continue; }
            if (c == '.' || c == '#') {
                ++i;
                const size_t s = i;
                while (i < text.size() && IsCssIdent(text[i])) ++i;
                if (i > s) {
                    if (c == '.') comp.classes.push_back(text.substr(s, i - s));
                    else comp.id = text.substr(s, i - s);
                    any = true;
                }
                continue;
            }
            if (c == '[') {
                const size_t close = text.find(']', i);
                if (close == std::string::npos) return false;
                std::string inner = Trim(text.substr(i + 1, close - i - 1));
                i = close + 1;
                std::string name = inner, value;
                const size_t eq = inner.find('=');
                if (eq != std::string::npos) {
                    name = Trim(inner.substr(0, eq));
                    value = Trim(inner.substr(eq + 1));
                    while (!name.empty() && (name.back() == '~' || name.back() == '|' ||
                                             name.back() == '^' || name.back() == '$' ||
                                             name.back() == '*'))
                        name.pop_back();
                    if (value.size() >= 2 && (value.front() == '"' || value.front() == '\'') &&
                        value.back() == value.front())
                        value = value.substr(1, value.size() - 2);
                }
                if (!name.empty()) comp.attrs.emplace_back(Lower(name), value);
                any = true;
                continue;
            }
            if (c == ':') { // pseudo class/element
                ++i;
                bool elementPseudo = false;
                if (i < text.size() && text[i] == ':') {
                    elementPseudo = true;
                    ++i;
                }
                const size_t ps = i;
                while (i < text.size() && IsCssIdent(text[i])) ++i;
                const std::string pseudo = Lower(text.substr(ps, i - ps));
                // Reading is a static snapshot: a visited/hovered/focused link
                // is just a link, so those rules must lose to the plain ones.
                if (!elementPseudo && (pseudo == "visited" || pseudo == "hover" ||
                                       pseudo == "active" || pseudo == "focus" ||
                                       pseudo == "target" || pseudo == "checked"))
                    comp.never = true;
                if (i < text.size() && text[i] == '(') {
                    int depth = 1;
                    ++i;
                    while (i < text.size() && depth > 0) {
                        if (text[i] == '(') ++depth;
                        else if (text[i] == ')') --depth;
                        ++i;
                    }
                }
                continue;
            }
            if (IsCssIdent(c)) {
                const size_t s = i;
                while (i < text.size() && IsCssIdent(text[i])) ++i;
                comp.tag = LocalName(text.substr(s, i - s));
                any = true;
                continue;
            }
            ++i; // stray character
        }
        if (!any) return false;
        out.parts.push_back(std::move(comp));
        first = false;
        combinator = ' ';
    }
    if (out.parts.empty()) return false;
    int spec = 0;
    for (const auto& p : out.parts) {
        spec += (p.id.empty() ? 0 : 100) +
                static_cast<int>(p.classes.size() + p.attrs.size()) * 10 +
                (p.tag.empty() ? 0 : 1);
    }
    out.specificity = spec;
    return true;
}

// Walks a stylesheet and keeps the colour of every rule; other declarations are
// handled by the inline-style path.
void ParseCssSheet(const std::string& css, std::vector<CssRule>& out, int& order) {
    const std::string text = StripCssComments(css);
    size_t i = 0;
    while (i < text.size()) {
        while (i < text.size() && std::isspace(static_cast<unsigned char>(text[i]))) ++i;
        if (i >= text.size()) break;
        const size_t open = text.find('{', i);
        if (open == std::string::npos) break;
        const std::string selText = Trim(text.substr(i, open - i));
        size_t close = open + 1;
        int depth = 1;
        while (close < text.size() && depth > 0) {
            if (text[close] == '{') ++depth;
            else if (text[close] == '}') --depth;
            ++close;
        }
        const size_t bodyEnd = close > 0 ? close - 1 : text.size();
        const std::string body =
            text.substr(open + 1, bodyEnd > open + 1 ? bodyEnd - open - 1 : 0);
        if (!selText.empty() && selText[0] == '@') {
            // Media blocks only carry rules; @font-face/@charset have none.
            if (Lower(selText).rfind("@media", 0) == 0) ParseCssSheet(body, out, order);
        } else if (!selText.empty()) {
            uint32_t color = 0, fill = 0, border = 0;
            float borderWidth = 0, padX = 0, padY = 0;
            char display = 0;
            char floatSide = 0;
            size_t p = 0;
            while (p < body.size()) {
                const size_t semi = body.find(';', p);
                const std::string decl =
                    body.substr(p, semi == std::string::npos ? std::string::npos : semi - p);
                const size_t colon = decl.find(':');
                if (colon != std::string::npos) {
                    const std::string key = Lower(Trim(decl.substr(0, colon)));
                    std::string val = Trim(decl.substr(colon + 1));
                    const size_t bang = val.find('!');
                    if (bang != std::string::npos) val = Trim(val.substr(0, bang));
                    if (key == "color") {
                        const uint32_t c = ParseCssColor(val, 0);
                        if (c) color = c;
                    } else if (key == "background-color") {
                        fill = ParseCssColor(val, 0);
                    } else if (key == "background") {
                        std::vector<std::string> tokens;
                        SplitCssTokens(val, tokens);
                        for (const auto& token : tokens) {
                            const uint32_t c = ParseCssColor(token, 0);
                            if (c) {
                                fill = c;
                                break;
                            }
                        }
                    } else if (key == "border") {
                        ParseCssBorder(val, borderWidth, border);
                    } else if (key == "border-width") {
                        bool ok = false;
                        const float w = ParseCssPx(val, ok);
                        if (ok) borderWidth = std::max(0.0f, w);
                    } else if (key == "border-color") {
                        const uint32_t c = ParseCssColor(val, 0);
                        if (c) border = c;
                    } else if (key == "border-style") {
                        if (Lower(val) == "none" || Lower(val) == "hidden") borderWidth = 0;
                    } else if (key == "padding") {
                        ParseCssPadding(val, padX, padY);
                    } else if (key == "padding-left" || key == "padding-right") {
                        bool ok = false;
                        const float w = ParseCssPx(val, ok);
                        if (ok) padX = std::max(0.0f, w);
                    } else if (key == "padding-top" || key == "padding-bottom") {
                        bool ok = false;
                        const float w = ParseCssPx(val, ok);
                        if (ok) padY = std::max(0.0f, w);
                    } else if (key == "display") {
                        const std::string v = Lower(val);
                        if (v == "none") display = 'n';
                    } else if (key == "visibility") {
                        if (Lower(val) == "hidden") display = 'h';
                    } else if (key == "float") {
                        const std::string v = Lower(val);
                        if (v == "right") floatSide = 'r';
                        else if (v == "left") floatSide = 'l';
                    }
                }
                if (semi == std::string::npos) break;
                p = semi + 1;
            }
            if (borderWidth > 0 && !border) border = 0xFF8A8F98; // CSS default: currentColor
            if (color || fill || borderWidth > 0 || padX > 0 || display || floatSide) {
                CssRule rule;
                rule.color = color;
                rule.fill = fill;
                rule.border = border;
                rule.borderWidth = borderWidth;
                rule.padX = padX;
                rule.padY = padY;
                rule.display = display;
                rule.floatSide = floatSide;
                rule.order = order++;
                size_t start = 0;
                while (start <= selText.size()) {
                    const size_t comma = selText.find(',', start);
                    const std::string one = Trim(selText.substr(
                        start, comma == std::string::npos ? std::string::npos : comma - start));
                    CssSelector sel;
                    if (!one.empty() && ParseSelectorText(one, sel))
                        rule.selectors.push_back(std::move(sel));
                    if (comma == std::string::npos) break;
                    start = comma + 1;
                }
                if (!rule.selectors.empty()) out.push_back(std::move(rule));
            }
        }
        i = close;
    }
}

bool CssCompoundMatches(const CssCompound& c, const Tag& el) {
    if (c.never) return false;
    if (!c.tag.empty() && c.tag != el.name) return false;
    if (!c.id.empty()) {
        const auto it = el.attrs.find("id");
        if (it == el.attrs.end() || it->second != c.id) return false;
    }
    if (!c.classes.empty()) {
        const auto it = el.attrs.find("class");
        if (it == el.attrs.end()) return false;
        std::vector<std::string> have;
        size_t p = 0;
        while (p < it->second.size()) {
            while (p < it->second.size() && std::isspace(static_cast<unsigned char>(it->second[p])))
                ++p;
            const size_t s = p;
            while (p < it->second.size() && !std::isspace(static_cast<unsigned char>(it->second[p])))
                ++p;
            if (p > s) have.push_back(it->second.substr(s, p - s));
        }
        for (const auto& want : c.classes)
            if (std::find(have.begin(), have.end(), want) == have.end()) return false;
    }
    for (const auto& attr : c.attrs) {
        const auto it = el.attrs.find(attr.first);
        if (it == el.attrs.end()) return false;
        if (!attr.second.empty() && it->second != attr.second) return false;
    }
    return true;
}

bool CssSelectorMatches(const CssSelector& sel, const std::vector<const Tag*>& ancestors,
                        const Tag& el) {
    const auto& parts = sel.parts;
    if (parts.empty() || !CssCompoundMatches(parts.back(), el)) return false;
    int pi = static_cast<int>(parts.size()) - 2;
    int ai = static_cast<int>(ancestors.size()) - 1;
    while (pi >= 0) {
        const char comb = parts[static_cast<size_t>(pi) + 1].combinator;
        if (comb == '>') {
            if (ai < 0 ||
                !CssCompoundMatches(parts[static_cast<size_t>(pi)],
                                    *ancestors[static_cast<size_t>(ai)]))
                return false;
            --ai;
            --pi;
            continue;
        }
        bool matched = false;
        while (ai >= 0) {
            if (CssCompoundMatches(parts[static_cast<size_t>(pi)],
                                   *ancestors[static_cast<size_t>(ai)])) {
                matched = true;
                --ai;
                break;
            }
            --ai;
        }
        if (!matched) return false;
        --pi;
    }
    return true;
}

// px/pt/em length used by box declarations (padding, border width).
float ParseCssPx(const std::string& token, bool& ok) {
    char* end = nullptr;
    const float v = std::strtof(token.c_str(), &end);
    if (end == token.c_str()) {
        ok = false;
        return 0;
    }
    const std::string unit = Lower(Trim(std::string(end)));
    ok = true;
    if (unit.empty() || unit == "px") return v;
    if (unit == "pt") return v * 4.0f / 3.0f;
    if (unit == "em" || unit == "rem") return v * kCssBodySize;
    ok = false;
    return 0;
}

void SplitCssTokens(const std::string& value, std::vector<std::string>& out) {
    size_t i = 0;
    while (i < value.size()) {
        while (i < value.size() && std::isspace(static_cast<unsigned char>(value[i]))) ++i;
        const size_t s = i;
        while (i < value.size() && !std::isspace(static_cast<unsigned char>(value[i]))) ++i;
        if (i > s) out.push_back(Lower(value.substr(s, i - s)));
    }
}

// border: 1px solid #BEBEBE
void ParseCssBorder(const std::string& value, float& width, uint32_t& color) {
    std::vector<std::string> tokens;
    SplitCssTokens(value, tokens);
    float w = 0;
    uint32_t c = 0;
    bool none = false;
    for (const auto& token : tokens) {
        if (token == "none" || token == "hidden") {
            none = true;
        } else if (token == "thin") {
            w = 1;
        } else if (token == "medium") {
            w = 3;
        } else if (token == "thick") {
            w = 5;
        } else if (token == "solid" || token == "dashed" || token == "dotted" ||
                   token == "double" || token == "groove" || token == "ridge" ||
                   token == "inset" || token == "outset") {
            // style only
        } else {
            bool ok = false;
            const float v = ParseCssPx(token, ok);
            if (ok) {
                w = v;
            } else {
                const uint32_t parsed = ParseCssColor(token, 0);
                if (parsed) c = parsed;
            }
        }
    }
    width = none ? 0 : w;
    if (c) color = c;
}

// padding: 15px  |  15px 10px  |  ...
void ParseCssPadding(const std::string& value, float& padX, float& padY) {
    std::vector<std::string> tokens;
    SplitCssTokens(value, tokens);
    float v[4] = {0, 0, 0, 0};
    int n = 0;
    for (const auto& token : tokens) {
        if (n >= 4) break;
        bool ok = false;
        const float f = ParseCssPx(token, ok);
        if (ok) v[n++] = std::max(0.0f, f);
    }
    float top = 0, right = 0, bottom = 0, left = 0;
    if (n == 1) {
        top = right = bottom = left = v[0];
    } else if (n == 2) {
        top = bottom = v[0];
        right = left = v[1];
    } else if (n == 3) {
        top = v[0];
        right = left = v[1];
        bottom = v[2];
    } else if (n >= 4) {
        top = v[0];
        right = v[1];
        bottom = v[2];
        left = v[3];
    }
    padX = (left + right) * 0.5f;
    padY = (top + bottom) * 0.5f;
}

// "120" / "120px" -> 120; percentages and keywords have no fixed size here.
float ParseLength(const std::string& value) {
    const std::string s = Trim(value);
    char* end = nullptr;
    const float v = std::strtof(s.c_str(), &end);
    if (end == s.c_str() || v <= 0) return 0;
    std::string unit = Lower(Trim(std::string(end)));
    return (unit.empty() || unit == "px") ? v : 0;
}

// Decodes PNG/JPEG/GIF/BMP bytes kept inside the EPUB. WIC is already linked for
// the UI; CreateStream + InitializeFromMemory avoids spilling images to disk.
std::shared_ptr<const wui::Bitmap> DecodeImage(const std::string& bytes) {
    if (bytes.size() < 12) return nullptr;
    // An EPUB is opened before the renderer exists, so the host's COM setup has
    // not run yet. COM is process-wide and refcounted: initialise it here too
    // (same apartment) and never uninitialise, matching the renderer.
    static const HRESULT comResult = CoInitializeEx(nullptr, COINIT_APARTMENTTHREADED);
    (void)comResult;
    static Microsoft::WRL::ComPtr<IWICImagingFactory> factory;
    if (!factory) {
        Microsoft::WRL::ComPtr<IWICImagingFactory> created;
        if (FAILED(CoCreateInstance(CLSID_WICImagingFactory, nullptr, CLSCTX_INPROC_SERVER,
                                    IID_PPV_ARGS(created.GetAddressOf()))))
            return nullptr;
        factory = created;
    }
    Microsoft::WRL::ComPtr<IWICStream> stream;
    if (FAILED(factory->CreateStream(stream.GetAddressOf()))) return nullptr;
    if (FAILED(stream->InitializeFromMemory(
            reinterpret_cast<BYTE*>(const_cast<char*>(bytes.data())),
            static_cast<DWORD>(bytes.size()))))
        return nullptr;
    Microsoft::WRL::ComPtr<IWICBitmapDecoder> decoder;
    if (FAILED(factory->CreateDecoderFromStream(stream.Get(), nullptr,
                                                WICDecodeMetadataCacheOnDemand,
                                                decoder.GetAddressOf())))
        return nullptr;
    Microsoft::WRL::ComPtr<IWICBitmapFrameDecode> frame;
    if (FAILED(decoder->GetFrame(0, frame.GetAddressOf()))) return nullptr;
    Microsoft::WRL::ComPtr<IWICFormatConverter> converter;
    if (FAILED(factory->CreateFormatConverter(converter.GetAddressOf()))) return nullptr;
    // 32bppBGRA is the one format everything converts to, and its byte order is
    // exactly the painter's 0xAARRGGBB word.
    if (FAILED(converter->Initialize(frame.Get(), GUID_WICPixelFormat32bppBGRA,
                                     WICBitmapDitherTypeNone, nullptr, 0.0,
                                     WICBitmapPaletteTypeCustom)))
        return nullptr;
    UINT w = 0;
    UINT h = 0;
    if (FAILED(converter->GetSize(&w, &h)) || w == 0 || h == 0) return nullptr;
    if (w > 8192 || h > 8192) return nullptr; // corrupt header / decompression bomb
    auto bitmap = std::make_shared<wui::Bitmap>();
    bitmap->width = static_cast<int>(w);
    bitmap->height = static_cast<int>(h);
    bitmap->pixels.resize(static_cast<size_t>(w) * h);
    const UINT stride = w * 4;
    if (FAILED(converter->CopyPixels(nullptr, stride, stride * h,
                                     reinterpret_cast<BYTE*>(bitmap->pixels.data()))))
        return nullptr;
    return bitmap;
}

bool IsBlockTag(const std::string& name) {
    return name == "p" || name == "h1" || name == "h2" || name == "h3" ||
           name == "h4" || name == "h5" || name == "h6" || name == "li" ||
           name == "div" || name == "blockquote" || name == "pre";
}

// Attaches a nav node under the node one level up that was seen last. A nav
// tree may open already nested (the first <a>/<navPoint> at depth 3), which
// leaves the upper slots of `last` empty; attaching through one of those was a
// null dereference. An orphan node becomes a root instead.
void AttachOutlineNode(const std::shared_ptr<OutlineNode>& node, int level,
                       std::vector<std::shared_ptr<OutlineNode>>& last,
                       std::vector<std::shared_ptr<OutlineNode>>& roots) {
    if (level > 1 && last.size() >= static_cast<size_t>(level - 1) && last[level - 2])
        last[level - 2]->Add(node);
    else
        roots.push_back(node);
    if (last.size() < static_cast<size_t>(level)) last.resize(static_cast<size_t>(level));
    last[static_cast<size_t>(level) - 1] = node;
}

float FontSizeFor(const std::string& name) {
    if (name == "h1") return 22.0f;
    if (name == "h2") return 18.0f;
    if (name == "h3") return 16.0f;
    if (name == "h4" || name == "h5" || name == "h6") return 15.0f;
    if (name == "pre") return 12.0f;
    return 14.0f;
}

} // namespace

void EpubDocument::Close() {
    path_.clear();
    chapterPaths_.clear();
    chapterBlocks_.clear();
    chapterBoxes_.clear();
    chapters_.clear();
    pages_.clear();
    outline_.clear();
    cache_.clear();
    advanceCache_.clear();
    images_.clear();
    imageIndex_.clear();
    cssRules_.clear();
    cssSeen_.clear();
    cssOrder_ = 0;
    layoutW_ = kDefaultViewportW;
    layoutH_ = kDefaultViewportH;
}

bool EpubDocument::Open(const std::wstring& path, std::wstring& error) {
    Close();
    std::map<std::string, std::string> files;
    if (!ReadZip(path, files, error)) return false;

    std::string opfPath;
    auto container = files.find("META-INF/container.xml");
    if (container != files.end()) {
        for (const auto& tag : ScanTags(container->second)) {
            if (tag.name == "rootfile" && tag.attrs.count("full-path"))
                opfPath = tag.attrs.at("full-path");
        }
    }
    if (opfPath.empty()) {
        for (const auto& kv : files) {
            if (kv.first.size() > 4 && Lower(kv.first.substr(kv.first.size() - 4)) == ".opf") {
                opfPath = kv.first;
                break;
            }
        }
    }
    if (opfPath.empty() || !files.count(opfPath)) {
        error = L"EPUB container has no OPF package";
        return false;
    }
    if (!BuildChapters(files, opfPath, error)) return false;
    path_ = path;
    return true;
}

bool EpubDocument::BuildChapters(const std::map<std::string, std::string>& files,
                                 const std::string& opfPath, std::wstring& error) {
    std::string baseDir;
    const size_t slash = opfPath.rfind('/');
    if (slash != std::string::npos) baseDir = opfPath.substr(0, slash + 1);

    std::map<std::string, std::string> hrefById;
    std::vector<std::string> spineIds;
    std::string navHref, ncxHref;
    for (const auto& tag : ScanTags(files.at(opfPath))) {
        if (tag.name == "item") {
            const std::string id = tag.attrs.count("id") ? tag.attrs.at("id") : std::string();
            const std::string href = tag.attrs.count("href") ? tag.attrs.at("href") : std::string();
            const std::string type = tag.attrs.count("media-type") ? tag.attrs.at("media-type") : std::string();
            const std::string props = tag.attrs.count("properties") ? tag.attrs.at("properties") : std::string();
            if (!id.empty() && !href.empty()) hrefById[id] = href;
            if (navHref.empty() && props.find("nav") != std::string::npos) navHref = href;
            if (ncxHref.empty() && type.find("dtbncx") != std::string::npos) ncxHref = href;
        } else if (tag.name == "itemref") {
            const std::string idref = tag.attrs.count("idref") ? tag.attrs.at("idref") : std::string();
            if (!idref.empty()) spineIds.push_back(idref);
        }
    }

    chapterPaths_.clear();
    for (const auto& id : spineIds) {
        const auto it = hrefById.find(id);
        if (it == hrefById.end()) continue;
        const std::string full = ResolvePath(baseDir, it->second);
        if (files.count(full)) chapterPaths_.push_back(full);
    }
    if (chapterPaths_.empty()) {
        for (const auto& kv : files) {
            const std::string name = Lower(kv.first);
            if (name.size() > 6 && (name.substr(name.size() - 6) == ".xhtml" ||
                                    (name.size() > 5 && name.substr(name.size() - 5) == ".html")))
                chapterPaths_.push_back(kv.first);
        }
        std::sort(chapterPaths_.begin(), chapterPaths_.end());
    }
    if (chapterPaths_.empty()) {
        error = L"EPUB has no readable chapters";
        return false;
    }

    // Keep chapterPaths_, chapterBlocks_ and chapters_ index-aligned: href
    // resolution and the outline both assume chapter i owns path i.
    std::vector<std::string> readable;
    for (const auto& chapterPath : chapterPaths_) {
        const auto it = files.find(chapterPath);
        if (it == files.end()) continue;
        const size_t slash = chapterPath.rfind('/');
        const std::string chapterDir =
            slash == std::string::npos ? std::string() : chapterPath.substr(0, slash);
        std::vector<BoxSpec> boxes;
        chapterBlocks_.push_back(ExtractBlocks(it->second, files, chapterDir, boxes));
        chapterBoxes_.push_back(std::move(boxes));
        Chapter chapter;
        for (const auto& block : chapterBlocks_.back()) {
            if (!block.heading) continue;
            for (const auto& run : block.runs) chapter.title += run.text;
            break;
        }
        if (chapter.title.empty())
            chapter.title = wui::Utf8ToWide(FileNameFromPath(chapterPath));
        chapters_.push_back(std::move(chapter));
        readable.push_back(chapterPath);
    }
    chapterPaths_ = std::move(readable);
    if (chapters_.empty()) {
        error = L"EPUB has no readable chapters";
        return false;
    }

    // Lay the whole book out once at the fallback viewport; the view re-runs
    // this with the real reading area as soon as it knows its size.
    Repaginate();

    // The nav outline needs chapters_[i].firstPage, so it is built afterwards.
    BuildOutline(files, baseDir, navHref, ncxHref);
    if (outline_.empty()) {
        for (size_t i = 0; i < chapters_.size(); ++i) {
            const auto& chapter = chapters_[i];
            auto node = std::make_shared<OutlineNode>(
                chapter.title.empty() ? L"章节" : chapter.title, chapter.firstPage);
            node->chapter = static_cast<int>(i);
            outline_.push_back(std::move(node));
        }
    }
    if (pages_.empty()) {
        error = L"EPUB has no readable text";
        return false;
    }
    return true;
}

int EpubDocument::ChapterForHref(const std::string& href, const std::string& baseDir) const {
    if (href.empty()) return -1;
    const std::string full = ResolvePath(baseDir, href);
    for (size_t i = 0; i < chapterPaths_.size() && i < chapters_.size(); ++i) {
        if (chapterPaths_[i] == full) return static_cast<int>(i);
    }
    return -1;
}

void EpubDocument::BuildOutline(const std::map<std::string, std::string>& files,
                                const std::string& baseDir, const std::string& navHref,
                                const std::string& ncxHref) {
    std::string source;
    bool isNcx = false;
    if (!navHref.empty() && files.count(ResolvePath(baseDir, navHref)))
        source = files.at(ResolvePath(baseDir, navHref));
    if (source.empty() && !ncxHref.empty() && files.count(ResolvePath(baseDir, ncxHref))) {
        source = files.at(ResolvePath(baseDir, ncxHref));
        isNcx = true;
    }
    if (source.empty()) return;
    const auto tags = ScanTags(source);

    if (isNcx) {
        // A navPoint closes only after its children, so a node cannot be created
        // at close time: its parent's slot would still be empty and the outline
        // either lost the hierarchy or dereferenced a null parent. Create the
        // node when the element opens, fill its title/target while its label is
        // being parsed, and attach children to the open node above them.
        std::vector<std::shared_ptr<OutlineNode>> open; // node per open depth
        std::vector<std::wstring> titles;
        std::vector<std::string> srcs;
        std::vector<std::shared_ptr<OutlineNode>> roots;
        int depth = 0;
        for (const auto& tag : tags) {
            if (tag.name == "navpoint") {
                if (tag.closing) {
                    if (depth > 0) {
                        const size_t level = static_cast<size_t>(depth - 1);
                        auto node = open[level];
                        node->chapter = ChapterForHref(srcs[level], baseDir);
                        node->target = node->chapter >= 0
                            ? chapters_[static_cast<size_t>(node->chapter)].firstPage : -1;
                        const std::wstring& title = titles[level];
                        node->Title.Set(title.empty() ? L"章节" : title);
                        open.pop_back();
                        titles.pop_back();
                        srcs.pop_back();
                        --depth;
                    }
                } else {
                    auto node = std::make_shared<OutlineNode>(L"", 0);
                    if (depth > 0 && open.size() >= static_cast<size_t>(depth))
                        open[static_cast<size_t>(depth) - 1]->Add(node);
                    else
                        roots.push_back(node);
                    open.push_back(node);
                    titles.emplace_back();
                    srcs.emplace_back();
                    ++depth;
                }
            } else if (!tag.closing && tag.name == "text") {
                const size_t close = source.find("</text", tag.end);
                if (depth > 0 && close != std::string::npos && close > tag.end)
                    titles[static_cast<size_t>(depth) - 1] = wui::Utf8ToWide(
                        DecodeEntities(Trim(source.substr(tag.end, close - tag.end))));
            } else if (!tag.closing && tag.name == "content" && tag.attrs.count("src")) {
                if (depth > 0) srcs[static_cast<size_t>(depth) - 1] = tag.attrs.at("src");
            }
        }
        outline_ = std::move(roots);
        return;
    }

    // EPUB 3 nav: nested <ol>/<li> with <a href="chapter.xhtml">Title</a>.
    std::vector<std::shared_ptr<OutlineNode>> last;
    std::vector<std::shared_ptr<OutlineNode>> roots;
    int depth = 0;
    for (const auto& tag : tags) {
        if (tag.name == "ol") {
            if (tag.closing) { if (depth > 0) --depth; }
            else ++depth;
        } else if (!tag.closing && tag.name == "a" && tag.attrs.count("href")) {
            const int chapter = ChapterForHref(tag.attrs.at("href"), baseDir);
            if (chapter < 0) continue;
            const int target = chapters_[static_cast<size_t>(chapter)].firstPage;
            const size_t close = source.find("</a", tag.end);
            std::wstring title = close == std::string::npos || close <= tag.end
                ? std::wstring()
                : wui::Utf8ToWide(DecodeEntities(Trim(source.substr(tag.end, close - tag.end))));
            if (title.empty()) title = L"第 " + std::to_wstring(target) + L" 页";
            auto node = std::make_shared<OutlineNode>(title, target);
            node->chapter = chapter;
            AttachOutlineNode(node, std::max(1, depth), last, roots);
        }
    }
    outline_ = std::move(roots);
}

// Literal text slices between tags still contain XML comments; they are markup,
// not prose, and used to show up in the middle of a chapter.
static std::string StripComments(const std::string& raw) {
    std::string out;
    size_t p = 0;
    while (p < raw.size()) {
        const size_t open = raw.find("<!--", p);
        if (open == std::string::npos) {
            out.append(raw, p, std::string::npos);
            break;
        }
        out.append(raw, p, open - p);
        const size_t close = raw.find("-->", open + 4);
        if (close == std::string::npos) break;
        p = close + 3;
    }
    return out;
}

std::vector<EpubDocument::Block> EpubDocument::ExtractBlocks(
    const std::string& xhtml, const std::map<std::string, std::string>& files,
    const std::string& baseDir, std::vector<BoxSpec>& boxes) {
    std::vector<Block> blocks;
    const auto tags = ScanTags(xhtml);

    struct Style {
        float size = 14.0f;
        int weight = wui::WeightNormal;
        uint32_t color = 0xFF23273D;
    };
    Style cur;
    // Open elements, for both style inheritance and CSS ancestor matching.
    struct OpenTag {
        std::string name;
        Style style;
        int openedBox = -1;
        char openedFloat = 0;
        bool hidden = false;
    };
    std::vector<OpenTag> stack;
    std::vector<const Tag*> openTags; // parallel to stack (ancestors only)

    std::vector<Run> pending; // text of the block being built
    bool heading = false;
    int currentBox = -1;  // innermost framed container, -1 outside any
    char currentFloat = 0; // 'l'/'r' inside a floated figure
    int hiddenDepth = 0;   // >0 inside display:none / visibility:hidden

    // A table is collected here and emitted as one block when </table> closes.
    int tableDepth = 0;
    std::vector<std::vector<std::vector<Run>>> rows;
    std::vector<std::vector<Run>> row;
    std::vector<Run> cell;

    auto pushRun = [](std::vector<Run>& out, Run run) {
        if (run.text.empty()) return;
        if (!out.empty() && out.back().size == run.size && out.back().weight == run.weight &&
            out.back().color == run.color) {
            out.back().text += run.text;
        } else {
            out.push_back(std::move(run));
        }
    };
    auto appendText = [&](std::vector<Run>& out, const std::wstring& text) {
        Run run;
        run.text = text;
        run.size = cur.size;
        run.weight = cur.weight;
        run.color = cur.color;
        pushRun(out, std::move(run));
    };
    auto trimRuns = [](std::vector<Run>& runs) {
        for (auto& run : runs) {
            while (!run.text.empty() && iswspace(run.text.front())) run.text.erase(run.text.begin());
            if (!run.text.empty()) break;
        }
        for (auto it = runs.rbegin(); it != runs.rend(); ++it) {
            while (!it->text.empty() && iswspace(it->text.back())) it->text.pop_back();
            if (!it->text.empty()) break;
        }
        runs.erase(std::remove_if(runs.begin(), runs.end(),
                                  [](const Run& run) { return run.text.empty(); }),
                   runs.end());
    };
    auto flush = [&]() {
        if (tableDepth > 0) { // inside a cell: text belongs to that cell
            trimRuns(pending);
            for (auto& run : pending) pushRun(cell, std::move(run));
            pending.clear();
            return;
        }
        trimRuns(pending);
        if (!pending.empty()) {
            Block block;
            block.runs = std::move(pending);
            block.fontSize = cur.size;
            block.weight = cur.weight;
            block.heading = heading;
            block.box = currentBox;
            block.floatSide = currentFloat;
            blocks.push_back(std::move(block));
        }
        pending.clear();
        heading = false;
    };
    // --- stylesheets ---------------------------------------------------------
    // Linked .css files and inline <style> blocks. Only colour rules are kept:
    // sizes and weights already come from tags and inline styles.
    std::vector<CssRule> localRules;
    for (size_t ti = 0; ti < tags.size(); ++ti) {
        const Tag& t = tags[ti];
        if (t.closing) continue;
        if (t.name == "style") {
            size_t close = xhtml.size();
            for (size_t k = ti + 1; k < tags.size(); ++k) {
                if (tags[k].closing && tags[k].name == "style") {
                    close = tags[k].begin;
                    break;
                }
            }
            if (close > t.end)
                ParseCssSheet(xhtml.substr(t.end, close - t.end), localRules, cssOrder_);
        } else if (t.name == "link") {
            const auto rel = t.attrs.find("rel");
            const auto href = t.attrs.find("href");
            if (href == t.attrs.end() || href->second.empty()) continue;
            if (rel != t.attrs.end() &&
                Lower(rel->second).find("stylesheet") == std::string::npos)
                continue;
            const std::string path = ResolvePath(baseDir, href->second);
            if (cssSeen_.count(path)) continue;
            cssSeen_[path] = true;
            const auto it = files.find(path);
            if (it != files.end()) ParseCssSheet(it->second, cssRules_, cssOrder_);
        }
    }

    // Rules bucketed by their rightmost tag: a tag only ever needs rules that
    // name it, plus the class/id-only ones.
    struct CssCand {
        const std::vector<CssRule>* rules;
        size_t index;
    };
    std::map<std::string, std::vector<CssCand>> cssByTag;
    std::vector<CssCand> cssUniversal;
    auto indexRules = [&](const std::vector<CssRule>& rules) {
        for (size_t r = 0; r < rules.size(); ++r) {
            bool universal = false;
            for (const auto& sel : rules[r].selectors) {
                if (sel.parts.empty()) continue;
                const std::string& tag = sel.parts.back().tag;
                if (tag.empty()) {
                    if (!universal) {
                        cssUniversal.push_back({&rules, r});
                        universal = true;
                    }
                } else {
                    cssByTag[tag].push_back({&rules, r});
                }
            }
        }
    };
    indexRules(cssRules_);
    indexRules(localRules);

    // Winning colour for an element: highest specificity, sheet order breaks ties.
    auto cssColorFor = [&](const Tag& t, const std::vector<const Tag*>& ancestors,
                           uint32_t fallback) {
        int bestSpec = -1;
        int bestOrder = -1;
        uint32_t best = fallback;
        auto consider = [&](const CssCand& cand) {
            const CssRule& rule = (*cand.rules)[cand.index];
            // A rule that only sets a background/border has no colour of its
            // own; it must not override the inherited ink with transparent.
            if (!rule.color) return;
            for (const auto& sel : rule.selectors) {
                if (sel.parts.empty()) continue;
                const CssCompound& last = sel.parts.back();
                if (!last.tag.empty() && last.tag != t.name) continue;
                if (!CssSelectorMatches(sel, ancestors, t)) continue;
                if (sel.specificity > bestSpec ||
                    (sel.specificity == bestSpec && rule.order >= bestOrder)) {
                    bestSpec = sel.specificity;
                    bestOrder = rule.order;
                    best = rule.color;
                }
            }
        };
        const auto it = cssByTag.find(t.name);
        if (it != cssByTag.end())
            for (const auto& cand : it->second) consider(cand);
        for (const auto& cand : cssUniversal) consider(cand);
        return best;
    };

    // Frame style of a container (note/sidebar): background, border, padding.
    // Each property takes the value from the most specific matching rule.
    struct BoxStyle {
        uint32_t fill = 0;
        uint32_t border = 0;
        float borderWidth = 0;
        float padX = 0;
        float padY = 0;
        char display = 0;
        char floatSide = 0;
    };
    auto cssBoxFor = [&](const Tag& t, const std::vector<const Tag*>& ancestors) {
        struct Best {
            int spec = -1;
            int order = -1;
        };
        Best fillBest, borderBest, widthBest, padBest, displayBest, floatBest;
        BoxStyle out;
        auto consider = [&](const CssCand& cand) {
            const CssRule& rule = (*cand.rules)[cand.index];
            if (!rule.fill && !rule.border && rule.borderWidth <= 0 && rule.padX <= 0 &&
                !rule.display && !rule.floatSide)
                return;
            for (const auto& sel : rule.selectors) {
                if (sel.parts.empty()) continue;
                const CssCompound& last = sel.parts.back();
                if (!last.tag.empty() && last.tag != t.name) continue;
                if (!CssSelectorMatches(sel, ancestors, t)) continue;
                auto better = [&](const Best& b) {
                    return sel.specificity > b.spec ||
                           (sel.specificity == b.spec && rule.order > b.order);
                };
                if (rule.fill && better(fillBest)) {
                    fillBest = {sel.specificity, rule.order};
                    out.fill = rule.fill;
                }
                if (rule.border && better(borderBest)) {
                    borderBest = {sel.specificity, rule.order};
                    out.border = rule.border;
                }
                if (rule.borderWidth > 0 && better(widthBest)) {
                    widthBest = {sel.specificity, rule.order};
                    out.borderWidth = rule.borderWidth;
                }
                if ((rule.padX > 0 || rule.padY > 0) && better(padBest)) {
                    padBest = {sel.specificity, rule.order};
                    out.padX = rule.padX;
                    out.padY = rule.padY;
                }
                if (rule.display && better(displayBest)) {
                    displayBest = {sel.specificity, rule.order};
                    out.display = rule.display;
                }
                if (rule.floatSide && better(floatBest)) {
                    floatBest = {sel.specificity, rule.order};
                    out.floatSide = rule.floatSide;
                }
            }
        };
        const auto it = cssByTag.find(t.name);
        if (it != cssByTag.end())
            for (const auto& cand : it->second) consider(cand);
        for (const auto& cand : cssUniversal) consider(cand);
        return out;
    };

    // Only block containers may own a frame; a stray background on <span> is
    // a highlight, not a note box.
    auto isFrameTag = [](const std::string& name) {
        return name == "div" || name == "aside" || name == "section" ||
               name == "article" || name == "blockquote" || name == "figure" ||
               name == "header" || name == "footer" || name == "main" ||
               name == "nav" || name == "details";
    };

    auto popStyle = [&](const std::string& name) {
        while (!stack.empty()) {
            const std::string top = stack.back().name;
            const int opened = stack.back().openedBox;
            const bool hidden = stack.back().hidden;
            stack.pop_back();
            if (!openTags.empty()) openTags.pop_back();
            if (opened >= 0 && opened < static_cast<int>(boxes.size()))
                boxes[static_cast<size_t>(opened)].lastBlock =
                    static_cast<int>(blocks.size()) - 1;
            if (hidden && hiddenDepth > 0) --hiddenDepth;
            if (top == name) break;
        }
        cur = stack.empty() ? Style{} : stack.back().style;
        currentBox = -1;
        currentFloat = 0;
        for (auto it = stack.rbegin(); it != stack.rend(); ++it) {
            if (it->openedBox >= 0) {
                currentBox = it->openedBox;
                break;
            }
        }
        for (auto it = stack.rbegin(); it != stack.rend(); ++it) {
            if (it->openedFloat) {
                currentFloat = it->openedFloat;
                break;
            }
        }
    };
    auto applyTag = [&](const std::string& name, const Tag& tag, Style& style,
                        const std::vector<const Tag*>& ancestors) {
        if (name == "b" || name == "strong" || name == "th") style.weight = wui::WeightBold;
        else if (name == "small") style.size *= 0.85f;
        else if (name == "big") style.size *= 1.2f;
        else if (name == "sub" || name == "sup") style.size *= 0.75f;
        else if (name == "code" || name == "tt" || name == "kbd" || name == "samp")
            style.size *= 0.95f;
        else if (name == "pre") style.size = FontSizeFor("pre");
        else if (name.size() >= 2 && name[0] == 'h' &&
                 std::isdigit(static_cast<unsigned char>(name[1]))) {
            style.size = FontSizeFor(name);
            // Browsers render h1-h6 bold even without a stylesheet; most EPUBs
            // rely on that, and a normal-weight heading reads as body text.
            style.weight = wui::WeightBold;
        }
        // Stylesheet colour first, then inline style/font colour wins.
        style.color = cssColorFor(tag, ancestors, style.color);
        auto css = tag.attrs.find("style");
        if (css != tag.attrs.end())
            ApplyCssDeclarations(css->second, style.size, style.color, style.weight);
        auto color = tag.attrs.find("color");
        if (color != tag.attrs.end()) style.color = ParseCssColor(color->second, style.color);
    };

    // XML declarations and <head> content must not leak into the text flow.
    bool skipText = true;
    bool bodySeen = false;
    size_t cursor = 0;

    for (const auto& tag : tags) {
        if (tag.name == "body") {
            bodySeen = !tag.closing;
            skipText = !bodySeen;
        } else if (tag.name == "head" || tag.name == "script" || tag.name == "style") {
            skipText = !tag.closing || !bodySeen;
        }
        if (!skipText && hiddenDepth == 0 && tag.begin > cursor) {
            const std::string raw = xhtml.substr(cursor, tag.begin - cursor);
            std::wstring text = wui::Utf8ToWide(DecodeEntities(StripComments(raw)));
            for (wchar_t& ch : text)
                if (ch == L'\r' || ch == L'\n') ch = L' ';
            appendText(pending, text);
        }
        cursor = tag.end;

        // --- tables -----------------------------------------------------------
        if (tag.name == "table") {
            if (!tag.closing) {
                flush();
                ++tableDepth;
                rows.clear();
                heading = false;
            } else if (tableDepth > 0) {
                flush();
                if (--tableDepth == 0 && !rows.empty()) {
                    Block block;
                    block.table = true;
                    block.rows = std::move(rows);
                    block.fontSize = cur.size;
                    block.box = currentBox;
                    for (const auto& r : block.rows)
                        block.columns = std::max(block.columns, static_cast<int>(r.size()));
                    blocks.push_back(std::move(block));
                }
                rows.clear();
            }
            continue;
        }
        if (tableDepth > 0 && (tag.name == "tr" || tag.name == "td" || tag.name == "th")) {
            if (tag.name == "tr") {
                if (!tag.closing) {
                    flush();
                    row.clear();
                } else {
                    flush();
                    if (!cell.empty()) {
                        row.push_back(std::move(cell));
                        cell.clear();
                    }
                    rows.push_back(std::move(row));
                    row.clear();
                }
            } else if (!tag.closing) {
                flush();
                cell.clear();
                Style style = cur;
                applyTag(tag.name, tag, style, openTags); // <th> is bold
                if (!tag.selfClosing) {
                    stack.push_back({tag.name, style});
                    openTags.push_back(&tag);
                }
                cur = style;
            } else {
                flush();
                if (!cell.empty()) {
                    row.push_back(std::move(cell));
                    cell.clear();
                }
                popStyle(tag.name);
            }
            continue;
        }

        // --- pictures ---------------------------------------------------------
        // <img src> and the <image href> inside an <svg> wrapper are the two
        // ways EPUBs embed a picture; both join the flow as their own block.
        if (!tag.closing && (tag.name == "img" || tag.name == "image")) {
            auto src = tag.attrs.find("src");
            if (src == tag.attrs.end()) src = tag.attrs.find("href");
            if (src != tag.attrs.end() && !src->second.empty() && hiddenDepth == 0 &&
                tableDepth == 0) {
                const int index = ImageIndexFor(ResolvePath(baseDir, src->second), files);
                if (index >= 0) {
                    const auto& bitmap = images_[static_cast<size_t>(index)];
                    // CSS width/height (em, px) beat the pixel attributes; most
                    // Springer figures are sized only in the style attribute.
                    float cssW = 0, cssH = 0;
                    const auto style = tag.attrs.find("style");
                    if (style != tag.attrs.end()) {
                        size_t q = 0;
                        while (q < style->second.size()) {
                            const size_t semi = style->second.find(';', q);
                            const std::string decl = style->second.substr(
                                q, semi == std::string::npos ? std::string::npos : semi - q);
                            const size_t colon = decl.find(':');
                            if (colon != std::string::npos) {
                                const std::string key = Lower(Trim(decl.substr(0, colon)));
                                bool ok = false;
                                const float v = ParseCssPx(Trim(decl.substr(colon + 1)), ok);
                                if (ok && key == "width") cssW = v;
                                if (ok && key == "height") cssH = v;
                            }
                            if (semi == std::string::npos) break;
                            q = semi + 1;
                        }
                    }
                    const auto w = tag.attrs.find("width");
                    const auto h = tag.attrs.find("height");
                    const float attrW = w != tag.attrs.end() ? ParseLength(w->second) : 0;
                    const float attrH = h != tag.attrs.end() ? ParseLength(h->second) : 0;
                    const float natW = bitmap && bitmap->Valid()
                                           ? static_cast<float>(bitmap->width)
                                           : attrW;
                    // Small inline art (emoji, badges) would break the code flow;
                    // only block figures and floats are worth a placeholder.
                    const float resolvedW = cssW > 0 ? cssW : (attrW > 0 ? attrW : natW);
                    if (currentFloat || resolvedW >= 40.0f) {
                        flush();
                        Block block;
                        block.image = index;
                        block.fontSize = cur.size;
                        block.weight = cur.weight;
                        block.box = currentBox;
                        block.floatSide = currentFloat;
                        block.imageW = cssW > 0 ? cssW : attrW;
                        // A CSS width alone must drive the height too, otherwise
                        // the pixel attributes squeeze the picture out of shape.
                        block.imageH = cssH > 0 ? cssH : (cssW > 0 ? 0 : attrH);
                        blocks.push_back(std::move(block));
                    }
                }
            }
            continue;
        }

        // --- line break -------------------------------------------------------
        if (tag.name == "br") {
            if (!tag.closing && hiddenDepth == 0)
                appendText(tableDepth > 0 ? cell : pending, L"\n");
            continue;
        }

        // --- every other tag only contributes style ---------------------------
        const bool isBlock = IsBlockTag(tag.name);
        if (!tag.closing) {
            Style style = cur;
            applyTag(tag.name, tag, style, openTags);
            if (isBlock && tableDepth == 0) {
                flush();
                heading = tag.name.size() >= 2 && tag.name[0] == 'h' &&
                          std::isdigit(static_cast<unsigned char>(tag.name[1]));
            }
            if (!tag.selfClosing) {
                const BoxStyle layout = cssBoxFor(tag, openTags);
                const bool hidden = layout.display != 0;
                int opened = -1;
                // A container that carries a border or a background opens a
                // frame; every block inside is tagged with its index.
                if (!hidden && tableDepth == 0 && isFrameTag(tag.name) &&
                    ((layout.borderWidth > 0 && layout.border) || layout.fill)) {
                    BoxSpec spec;
                    spec.fill = layout.fill;
                    spec.border = layout.border;
                    spec.borderWidth = layout.borderWidth;
                    spec.padX = layout.padX;
                    spec.padY = layout.padY;
                    spec.firstBlock = static_cast<int>(blocks.size());
                    boxes.push_back(spec);
                    opened = static_cast<int>(boxes.size()) - 1;
                }
                const char openedFloat = hidden ? 0 : layout.floatSide;
                OpenTag entry;
                entry.name = tag.name;
                entry.style = style;
                entry.openedBox = opened;
                entry.openedFloat = openedFloat;
                entry.hidden = hidden;
                stack.push_back(std::move(entry));
                openTags.push_back(&tag);
                if (opened >= 0) currentBox = opened;
                if (openedFloat) currentFloat = openedFloat;
                if (hidden) ++hiddenDepth;
                // Only an element with content may change the running style; a
                // self-closing marker like <a id="..."/> must leave it alone.
                cur = style;
            }
        } else {
            if (isBlock && tableDepth == 0) flush();
            popStyle(tag.name);
        }
    }
    flush();
    return blocks;
}

float EpubDocument::CharAdvance(wchar_t ch, float fontSize, int weight) const {
    // Quantise the size to 1/4 DIP so a float never splits one cache entry into
    // thousands -- pagination only needs sub-pixel accuracy at these sizes.
    const uint64_t sizeKey = static_cast<uint64_t>(std::lround(fontSize * 4.0f)) & 0xFFFF;
    const uint64_t key = (static_cast<uint64_t>(static_cast<uint16_t>(ch)) << 24) |
                         (static_cast<uint64_t>(weight & 0xFF) << 16) | sizeKey;
    const auto it = advanceCache_.find(key);
    if (it != advanceCache_.end()) return it->second;
    float advance = 0;
    if (ch <= L' ') {
        // DirectWrite trims trailing whitespace from a layout's width, so a lone
        // space measures as zero. That made `pre` blocks (C# listings, tables)
        // pack far more text onto a line than fits. Measure the edge of a probe
        // string instead: "| |" minus "||" is one space.
        advance = MeasureText(std::wstring(L"| |"), fontSize, weight) -
                  MeasureText(std::wstring(L"||"), fontSize, weight);
        if (advance <= 0.0f) advance = fontSize * 0.28f;
    } else {
        advance = MeasureText(std::wstring(1, ch), fontSize, weight);
    }
    advanceCache_.emplace(key, advance);
    return advance;
}

// Re-lays every chapter for the current viewport and type scale. Paragraphs are
// broken into lines with the real measured advance of each glyph, and a new
// page starts whenever the next line would not fit the content height -- the
// same greedy scheme calibre uses for its reflowable output.
void EpubDocument::PaginateChapter(int index) {
    const auto& blocks = chapterBlocks_[static_cast<size_t>(index)];
    Chapter& chapter = chapters_[static_cast<size_t>(index)];
    chapter.firstPage = static_cast<int>(pages_.size()) + 1;
    chapter.text.clear();

    // Generous but bounded margins: they give the text a readable column on a
    // wide window without wasting a narrow one.
    const float marginX = std::clamp(layoutW_ * 0.06f, 16.0f, 80.0f);
    const float marginY = std::clamp(layoutH_ * 0.035f, 14.0f, 48.0f);
    const float availW = std::max(80.0f, layoutW_ - 2 * marginX);
    const float pageBottom = std::max(marginY + 80.0f, layoutH_ - marginY);

    FlowPage current;
    current.chapter = index;
    float y = marginY;
    // Pictures floating at the side of this page; paragraphs narrow around them.
    struct FloatRect {
        float x, w, y0, y1;
    };
    std::vector<FloatRect> floats;

    // Frames (notes, sidebars) that wrap a run of blocks.
    static const std::vector<BoxSpec> kNoFrames;
    const std::vector<BoxSpec>& frames =
        index < static_cast<int>(chapterBoxes_.size())
            ? chapterBoxes_[static_cast<size_t>(index)]
            : kNoFrames;
    int prevBox = -2;

    auto newPage = [&]() {
        if (!current.spans.empty() || !current.images.empty() || !current.rules.empty()) {
            pages_.push_back(current);
            current.spans.clear();
            current.images.clear();
            current.rules.clear();
        }
        floats.clear();
        y = marginY;
    };

    // A styled glyph: text plus the size/weight/colour it is drawn with and its
    // offset into the chapter text (selection and search work on that).
    struct Ch {
        wchar_t ch;
        float size;
        int weight;
        uint32_t color;
        size_t index;
    };

    // Type size is fixed in page space; the view's zoom magnifies the finished
    // page like a PDF page, so page breaks (and page numbers) survive zooming.
    const float typeScale = kBodyFontDip / kCssBodySize;
    auto px = [&](float css) { return std::max(6.0f, css * typeScale); };

    auto emitRuns = [&](const std::vector<Ch>& chars, size_t begin, size_t end,
                        float x, float lineY, float lineH, int box) {
        while (begin < end && chars[begin].ch == L' ') ++begin;
        while (end > begin && chars[end - 1].ch == L' ') --end;
        size_t i = begin;
        while (i < end) {
            size_t j = i + 1;
            while (j < end && chars[j].size == chars[i].size &&
                   chars[j].weight == chars[i].weight && chars[j].color == chars[i].color)
                ++j;
            std::wstring text;
            float width = 0;
            for (size_t k = i; k < j; ++k) {
                text.push_back(chars[k].ch);
                width += CharAdvance(chars[k].ch, px(chars[k].size), chars[k].weight);
            }
            TextSpan span;
            span.index = static_cast<int>(chars[i].index);
            span.text = std::move(text);
            span.rect = wui::Rect{x, lineY, width, lineH};
            span.fontSize = px(chars[i].size);
            span.weight = chars[i].weight;
            span.color = chars[i].color;
            span.paint = true;
            span.box = box;
            current.spans.push_back(std::move(span));
            x += width;
            i = j;
        }
    };
    for (const auto& block : blocks) {
        const BoxSpec* frame =
            block.box >= 0 && block.box < static_cast<int>(frames.size())
                ? &frames[static_cast<size_t>(block.box)]
                : nullptr;
        if (block.box != prevBox) {
            if (prevBox >= 0) y += 8.0f + frames[static_cast<size_t>(prevBox)].padY;
            if (block.box >= 0) {
                // Books mark notes/sidebars `page-break-inside: avoid`; starting
                // one in the last few lines strands its heading on its own.
                if (y > marginY + 20.0f && pageBottom - y < 120.0f &&
                    (!current.spans.empty() || !current.images.empty() ||
                     !current.rules.empty()))
                    newPage();
                y += 8.0f + frame->padY;
            }
            prevBox = block.box;
        }
        const float boxPadX = frame ? frame->padX : 0.0f;
        const float left = marginX + boxPadX;
        const float width = std::max(40.0f, availW - 2 * boxPadX);

        if (block.image >= 0) {
            const auto& bitmap = images_[static_cast<size_t>(block.image)];
            if (!bitmap || !bitmap->Valid()) continue;
            // Scale to the text column, then down again if the picture is taller
            // than a whole page, so it always fits on one.
            const float natW = static_cast<float>(bitmap->width);
            const float natH = static_cast<float>(bitmap->height);
            float iw = block.imageW > 0 ? block.imageW : natW;
            float ih = block.imageH > 0 ? block.imageH
                                        : (natW > 0 ? natH * (iw / natW) : natH);
            if (iw <= 0 || ih <= 0) continue;

            if (block.floatSide) {
                // Floated art takes at most half the column; the text beside it
                // is narrowed line by line in the paragraph loop.
                const float maxH = pageBottom - marginY;
                float fit = std::min(1.0f, (width * 0.45f) / iw);
                if (ih * fit > maxH) fit = maxH / ih;
                const float w = iw * fit;
                const float h = ih * fit;
                // Drop below any float this one would overlap, so two side
                // images never stack on top of each other.
                for (const auto& fl : floats)
                    if (y < fl.y1 && y + h > fl.y0) y = fl.y1 + 6.0f;
                if ((!current.spans.empty() || !current.images.empty()) &&
                    y + h > pageBottom)
                    newPage();
                PageImage image;
                const float fx = block.floatSide == 'r' ? left + width - w : left;
                image.rect = wui::Rect{fx, y, w, h};
                image.bitmap = bitmap;
                current.images.push_back(std::move(image));
                floats.push_back(FloatRect{fx, w, y, y + h});
                continue; // the text beside it starts at the same y
            }

            const float maxH = pageBottom - marginY;
            float fit = std::min(1.0f, width / iw); // never blow small art up
            if (ih * fit > maxH) fit = maxH / ih;
            const float w = iw * fit;
            const float h = ih * fit;
            if ((!current.spans.empty() || !current.images.empty()) && y + h > pageBottom)
                newPage();
            PageImage image;
            image.rect = wui::Rect{left + (width - w) * 0.5f, y, w, h};
            image.bitmap = bitmap;
            current.images.push_back(std::move(image));
            y += h + 14.0f;
            continue;
        }
        if (block.table) {
            // Flatten every cell, giving each glyph the offset it has in
            // chapter.text so selection and search keep working.
            std::vector<std::vector<std::vector<Ch>>> cells;
            std::wstring flat;
            float tableSize = block.fontSize;
            for (const auto& rowRuns : block.rows) {
                std::vector<std::vector<Ch>> rowCells;
                for (const auto& cellRuns : rowRuns) {
                    std::vector<Ch> chars;
                    for (const auto& run : cellRuns) {
                        tableSize = std::max(tableSize, run.size);
                        for (wchar_t ch : run.text) {
                            chars.push_back(Ch{ch, run.size, run.weight, run.color,
                                               chapter.text.size() + flat.size()});
                            flat.push_back(ch);
                        }
                    }
                    rowCells.push_back(std::move(chars));
                }
                cells.push_back(std::move(rowCells));
            }
            chapter.text += flat;
            if (flat.empty()) {
                y += 6.0f;
                continue;
            }

            const int cols = std::max(1, block.columns);
            const float pad = 5.0f;
            const float colW = width / static_cast<float>(cols);
            const float cellW = std::max(20.0f, colW - 2 * pad);
            const float lineH = std::max(px(tableSize) * kLineSpacing, LineHeight(px(tableSize)));
            for (const auto& rowCells : cells) {
                std::vector<std::vector<std::vector<Ch>>> linesPerCell;
                size_t maxLines = 1;
                for (const auto& chars : rowCells) {
                    std::vector<std::vector<Ch>> lines;
                    size_t i = 0;
                    while (i < chars.size()) {
                        if (chars[i].ch == L'\n') {
                            lines.push_back({});
                            ++i;
                            continue;
                        }
                        const size_t start = i;
                        std::vector<Ch> line;
                        float width = 0;
                        size_t lastSpace = std::wstring::npos;
                        while (i < chars.size() && chars[i].ch != L'\n') {
                            const float advance =
                                CharAdvance(chars[i].ch, px(chars[i].size), chars[i].weight);
                            if (width + advance > cellW && i > start) break;
                            if (chars[i].ch == L' ') lastSpace = i;
                            width += advance;
                            line.push_back(chars[i]);
                            ++i;
                        }
                        if (i < chars.size() && chars[i].ch != L'\n' &&
                            lastSpace != std::wstring::npos && lastSpace > start) {
                            line.resize(lastSpace - start);
                            i = lastSpace + 1;
                        }
                        lines.push_back(std::move(line));
                    }
                    maxLines = std::max(maxLines, lines.size());
                    linesPerCell.push_back(std::move(lines));
                }
                const float rowH = static_cast<float>(maxLines) * lineH + 2 * pad;
                if (y + rowH > pageBottom &&
                    (!current.spans.empty() || !current.images.empty() || !current.rules.empty()))
                    newPage();
                current.rules.push_back(wui::Rect{left, y, width, 1.0f});
                for (size_t c = 0; c < linesPerCell.size(); ++c) {
                    const float cx = left + static_cast<float>(c) * colW + pad;
                    for (size_t l = 0; l < linesPerCell[c].size(); ++l) {
                        const auto& line = linesPerCell[c][l];
                        emitRuns(line, 0, line.size(), cx,
                                 y + pad + static_cast<float>(l) * lineH, lineH, block.box);
                    }
                }
                for (int c = 1; c < cols; ++c)
                    current.rules.push_back(wui::Rect{
                        left + static_cast<float>(c) * colW, y, 1.0f, rowH});
                y += rowH;
                current.rules.push_back(wui::Rect{left, y - 1.0f, width, 1.0f});
            }
            y += 10.0f;
            continue;
        }

        // Paragraphs: flatten the styled runs, then greedily wrap them. Sizes
        // change inside a paragraph (footnote marks, inline code), so the width
        // and the span grouping are both per glyph.
        std::vector<Ch> chars;
        float maxSize = block.fontSize;
        size_t idx = chapter.text.size();
        for (const auto& run : block.runs) {
            maxSize = std::max(maxSize, run.size);
            for (wchar_t ch : run.text) {
                chars.push_back(Ch{ch, run.size, run.weight, run.color, idx++});
            }
            chapter.text += run.text;
        }
        if (chars.empty()) continue;
        const float lineH = std::max(px(maxSize) * kLineSpacing, LineHeight(px(maxSize)));

        size_t i = 0;
        while (i < chars.size()) {
            if (y + lineH > pageBottom &&
                (!current.spans.empty() || !current.images.empty() || !current.rules.empty()))
                newPage();
            // Narrow the line where a floated picture overlaps it vertically.
            float lineLeft = left;
            float lineRight = left + width;
            for (const auto& fl : floats) {
                if (y + lineH <= fl.y0 + 0.5f || y >= fl.y1 - 0.5f) continue;
                if (fl.x >= left + width * 0.5f)
                    lineRight = std::min(lineRight, fl.x - 8.0f);
                else
                    lineLeft = std::max(lineLeft, fl.x + fl.w + 8.0f);
            }
            const float lineAvail = std::max(40.0f, lineRight - lineLeft);
            const size_t start = i;
            float lineWidth = 0;
            size_t lastSpace = std::wstring::npos;
            while (i < chars.size()) {
                if (chars[i].ch == L'\n') break;
                const float advance = CharAdvance(chars[i].ch, px(chars[i].size), chars[i].weight);
                if (lineWidth + advance > lineAvail && i > start) break;
                if (chars[i].ch == L' ') lastSpace = i;
                lineWidth += advance;
                ++i;
            }
            const bool hardBreak = i < chars.size() && chars[i].ch == L'\n';
            size_t end = i;
            if (!hardBreak && i < chars.size() && lastSpace != std::wstring::npos &&
                lastSpace > start) {
                end = lastSpace;
                i = lastSpace + 1;
            }
            emitRuns(chars, start, end, lineLeft, y, lineH, block.box);
            y += lineH;
            if (hardBreak) ++i;
        }
        y += lineH * kParagraphGap;
    }
    if (!current.spans.empty() || !current.images.empty() || !current.rules.empty())
        pages_.push_back(current);

    // Frames are derived from the glyphs they enclose: every span records the
    // box it belongs to, so a note split across pages gets two frame segments.
    const int firstPage = chapter.firstPage - 1;
    for (int p = firstPage; p < static_cast<int>(pages_.size()); ++p) {
        FlowPage& page = pages_[static_cast<size_t>(p)];
        std::map<int, std::pair<float, float>> extents;
        for (const auto& span : page.spans) {
            if (span.box < 0 || span.box >= static_cast<int>(frames.size())) continue;
            const float top = span.rect.y;
            const float bottom = span.rect.y + span.rect.h;
            auto it = extents.find(span.box);
            if (it == extents.end()) {
                extents[span.box] = {top, bottom};
            } else {
                it->second.first = std::min(it->second.first, top);
                it->second.second = std::max(it->second.second, bottom);
            }
        }
        for (const auto& kv : extents) {
            const BoxSpec& spec = frames[static_cast<size_t>(kv.first)];
            const float top = std::max(2.0f, kv.second.first - spec.padY - 4.0f);
            const float bottom = kv.second.second + spec.padY + 4.0f;
            PageBox box;
            box.rect = wui::Rect{marginX, top, availW, bottom - top};
            box.fill = spec.fill;
            box.border = spec.border;
            box.borderWidth = spec.borderWidth;
            page.boxes.push_back(box);
        }
    }
}

void EpubDocument::Repaginate() {
    pages_.clear();
    cache_.clear();
    advanceCache_.clear();
    for (int i = 0; i < static_cast<int>(chapterBlocks_.size()); ++i) PaginateChapter(i);
    cache_.resize(pages_.size());
    RefreshOutlineTargets();
}

void EpubDocument::SetViewport(float w, float h, float) {
    if (w < 80.0f) w = kDefaultViewportW;
    if (h < 80.0f) h = kDefaultViewportH;
    if (std::fabs(w - layoutW_) < 0.5f && std::fabs(h - layoutH_) < 0.5f) return;
    layoutW_ = w;
    layoutH_ = h;
    if (!chapterBlocks_.empty()) Repaginate();
}

// The section labels and TOC entries hold 1-based page numbers; reflow changes
// them, so remap through the chapter each node recorded at build time.
void EpubDocument::RefreshOutlineTargets() {
    if (outline_.empty()) return;
    std::function<void(const std::shared_ptr<OutlineNode>&)> visit =
        [&](const std::shared_ptr<OutlineNode>& node) {
            if (!node) return;
            if (node->chapter >= 0 && node->chapter < static_cast<int>(chapters_.size()))
                node->target = chapters_[static_cast<size_t>(node->chapter)].firstPage;
            for (const auto& child : node->Children()) visit(child);
        };
    for (const auto& node : outline_) visit(node);
}

TextAnchor EpubDocument::AnchorAtPage(int page) const {
    TextAnchor anchor;
    if (page < 1 || page > static_cast<int>(pages_.size())) return anchor;
    const FlowPage& flow = pages_[static_cast<size_t>(page - 1)];
    anchor.chapter = flow.chapter;
    if (!flow.spans.empty()) {
        anchor.offset = flow.spans.front().index;
        return anchor;
    }
    // A page that holds only a picture has no character to anchor on. At the
    // start of a chapter the offset 0 anchor maps back to that same first page;
    // mid-chapter, keep the reading position on the following text instead.
    const bool chapterStart = flow.chapter >= 0 &&
        flow.chapter < static_cast<int>(chapters_.size()) &&
        chapters_[static_cast<size_t>(flow.chapter)].firstPage == page;
    if (!chapterStart) {
        for (size_t i = page; i < pages_.size() && pages_[i].chapter == flow.chapter; ++i) {
            if (!pages_[i].spans.empty()) {
                anchor.offset = pages_[i].spans.front().index;
                return anchor;
            }
        }
    }
    anchor.offset = 0;
    return anchor;
}

int EpubDocument::PageAtAnchor(const TextAnchor& anchor) const {
    if (anchor.chapter < 0 || anchor.chapter >= static_cast<int>(chapters_.size()) ||
        pages_.empty())
        return -1;
    // Offset 0 means "the top of this chapter", which may be a picture-only page
    // that carries no spans at all.
    if (anchor.offset <= 0) return chapters_[static_cast<size_t>(anchor.chapter)].firstPage;
    int firstPage = -1;
    for (size_t i = 0; i < pages_.size(); ++i) {
        const FlowPage& flow = pages_[i];
        if (flow.chapter != anchor.chapter) continue;
        if (firstPage < 0) firstPage = static_cast<int>(i) + 1;
        if (flow.spans.empty()) continue;
        const TextSpan& last = flow.spans.back();
        if (last.index + static_cast<int>(last.text.size()) > anchor.offset)
            return static_cast<int>(i) + 1;
    }
    return firstPage;
}

wui::Size EpubDocument::PageSize(int page, float scale) const {
    if (page < 1 || page > static_cast<int>(pages_.size())) return {};
    return {layoutW_ * scale, layoutH_ * scale};
}

std::shared_ptr<Page> EpubDocument::RenderPage(int page, float, float) {
    if (page < 1 || page > static_cast<int>(pages_.size())) return nullptr;
    if (cache_.size() != pages_.size()) cache_.resize(pages_.size());
    if (cache_[page - 1]) return cache_[page - 1];
    auto result = std::make_shared<Page>();
    result->flow = true;
    result->w = layoutW_;
    result->h = layoutH_;
    result->spans = pages_[page - 1].spans;
    result->images = pages_[page - 1].images;
    result->rules = pages_[page - 1].rules;
    result->boxes = pages_[page - 1].boxes;
    cache_[page - 1] = result;
    return result;
}

int EpubDocument::ImageIndexFor(const std::string& path,
                                const std::map<std::string, std::string>& files) {
    const auto known = imageIndex_.find(path);
    if (known != imageIndex_.end()) return known->second;
    const auto it = files.find(path);
    if (it == files.end()) return -1;
    auto bitmap = DecodeImage(it->second);
    if (!bitmap) return -1;
    const int index = static_cast<int>(images_.size());
    images_.push_back(std::move(bitmap));
    imageIndex_[path] = index;
    return index;
}

int EpubDocument::HitTestChar(int page, const wui::Point& pagePoint) {
    if (page < 1 || page > static_cast<int>(pages_.size())) return -1;
    for (const auto& span : pages_[page - 1].spans) {
        const wui::Rect r = span.rect;
        if (pagePoint.x < r.x - 3 || pagePoint.x > r.Right() + 3 ||
            pagePoint.y < r.y - 3 || pagePoint.y > r.Bottom() + 3) continue;
        float acc = 0;
        const float target = pagePoint.x - r.x;
        for (size_t i = 0; i < span.text.size(); ++i) {
            const float advance = CharAdvance(span.text[i], span.fontSize, span.weight);
            if (acc + advance * 0.5f > target) return span.index + static_cast<int>(i);
            acc += advance;
        }
        return span.index + static_cast<int>(span.text.size());
    }
    return -1;
}

std::vector<wui::Rect> EpubDocument::QuadsForRange(int page, int start, int end) {
    std::vector<wui::Rect> out;
    if (page < 1 || page > static_cast<int>(pages_.size()) || end <= start) return out;
    for (const auto& span : pages_[page - 1].spans) {
        const int a = std::max(span.index, start);
        const int b = std::min(span.index + static_cast<int>(span.text.size()), end);
        if (a >= b) continue;
        auto prefixWidth = [&](int count) {
            float width = 0;
            for (int i = 0; i < count; ++i)
                width += CharAdvance(span.text[static_cast<size_t>(i)], span.fontSize, span.weight);
            return width;
        };
        const float x0 = prefixWidth(a - span.index);
        const float x1 = prefixWidth(b - span.index);
        out.push_back(wui::Rect{span.rect.x + x0, span.rect.y, x1 - x0, span.rect.h});
    }
    return out;
}

std::wstring EpubDocument::TextForRange(int page, int start, int end) {
    if (page < 1 || page > static_cast<int>(pages_.size())) return {};
    const int chapter = pages_[page - 1].chapter;
    if (chapter < 0 || chapter >= static_cast<int>(chapters_.size())) return {};
    const auto& text = chapters_[chapter].text;
    const size_t a = static_cast<size_t>(std::clamp(start, 0, static_cast<int>(text.size())));
    const size_t b = static_cast<size_t>(std::clamp(end, 0, static_cast<int>(text.size())));
    return b > a ? text.substr(a, b - a) : std::wstring();
}

std::vector<SearchHit> EpubDocument::SearchAll(const std::wstring& needle) {
    std::vector<SearchHit> hits;
    if (needle.empty()) return hits;
    const std::wstring folded = [&] {
        std::wstring s;
        for (wchar_t c : needle) s.push_back(static_cast<wchar_t>(std::towlower(c)));
        return s;
    }();
    for (size_t page = 1; page <= pages_.size(); ++page) {
        for (const auto& span : pages_[page - 1].spans) {
            std::wstring text;
            for (wchar_t c : span.text) text.push_back(static_cast<wchar_t>(std::towlower(c)));
            for (size_t pos = 0; pos + folded.size() <= text.size();) {
                if (text.compare(pos, folded.size(), folded) == 0) {
                    SearchHit hit;
                    hit.page = static_cast<int>(page);
                    hit.start = span.index + static_cast<int>(pos);
                    hit.end = hit.start + static_cast<int>(folded.size());
                    hits.push_back(hit);
                    pos += folded.size();
                } else {
                    ++pos;
                }
            }
        }
        if (hits.size() >= 2000) break;
    }
    return hits;
}

} // namespace pent
