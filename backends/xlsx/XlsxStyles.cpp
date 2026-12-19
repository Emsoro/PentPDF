#include "XlsxStyles.h"

#include <windows.h>

#include <algorithm>
#include <cmath>
#include <cstdio>
#include <ctime>
#include <iomanip>
#include <sstream>

namespace pent {
namespace xlsx {
namespace {

uint32_t Rgb(const std::string& s) {
    if (s.size() == 8) {
        return (static_cast<uint32_t>(std::stoul(s.substr(0, 2), nullptr, 16)) << 24) |
               (static_cast<uint32_t>(std::stoul(s.substr(2, 2), nullptr, 16)) << 16) |
               (static_cast<uint32_t>(std::stoul(s.substr(4, 2), nullptr, 16)) << 8) |
               static_cast<uint32_t>(std::stoul(s.substr(6, 2), nullptr, 16));
    }
    if (s.size() == 6) {
        return 0xFF000000u |
               (static_cast<uint32_t>(std::stoul(s.substr(0, 2), nullptr, 16)) << 16) |
               (static_cast<uint32_t>(std::stoul(s.substr(2, 2), nullptr, 16)) << 8) |
               static_cast<uint32_t>(std::stoul(s.substr(4, 2), nullptr, 16));
    }
    return 0;
}

uint32_t IndexedColor(int idx) {
    static const uint32_t palette[] = {
        0xFF000000, 0xFFFFFFFF, 0xFFFF0000, 0xFF00FF00, 0xFF0000FF, 0xFFFFFF00, 0xFFFF00FF,
        0xFF00FFFF, 0xFF800000, 0xFF008000, 0xFF000080, 0xFF808000, 0xFF800080, 0xFF008080,
        0xFFC0C0C0, 0xFF808080, 0xFFFF9999, 0xFF99FF99, 0xFF9999FF, 0xFFFFFF99, 0xFFFF99FF,
        0xFF99FFFF, 0xFFFFCCCC, 0xFFCCFFCC, 0xFFCCCCFF, 0xFFFFFFCC, 0xFFFFCCFF, 0xFFCCFFFF,
        0xFF660066, 0xFFFF8080, 0xFF0080FF, 0xFFFF00FF, 0xFFFFFF00, 0xFF00FFFF, 0xFF8000FF,
        0xFF0080FF, 0xFFFF8000, 0xFFFFFF80, 0xFF80FF80, 0xFF80FFFF, 0xFF8080FF, 0xFFFF80FF
    };
    if (idx >= 0 && idx < static_cast<int>(sizeof(palette) / sizeof(palette[0]))) return palette[idx];
    return 0xFF000000;
}

bool IsDateCode(const std::string& code) {
    if (code.find('y') != std::string::npos || code.find('Y') != std::string::npos) return true;
    if (code.find('d') != std::string::npos || code.find('D') != std::string::npos) return true;
    if (code.find('m') != std::string::npos || code.find('M') != std::string::npos) {
        // 'm' after an 'h' or before 's' is minutes, not month.
        const size_t h = code.find_first_of("hH");
        if (h != std::string::npos && code.find('m') > h) return false;
    }
    return false;
}

bool IsTimeCode(const std::string& code) {
    return code.find_first_of("hHsS") != std::string::npos;
}

void SerialToDate(double serial, bool date1904, int& y, int& mo, int& d,
                  int& h, int& mi, int& se) {
    double days = std::floor(serial);
    double frac = serial - days;
    int daysInt = static_cast<int>(days);
    // Excel's 1900 system counts a nonexistent 1900-02-29. Using 1899-12-30 as
    // the epoch makes serials >= 61 line up with real dates (serials < 61 are
    // off by one, matching Excel itself).
    // 1900 system: serial 1 = 1900-01-01, so the day-zero epoch is 1899-12-30.
    // 1904 system: serial 0 = 1904-01-01.
    const time_t epoch = date1904 ? 1072915200LL : -2209161600LL;
    const time_t t = epoch + static_cast<time_t>(daysInt) * 86400;
    tm tmUtc{};
    gmtime_s(&tmUtc, &t);
    y = tmUtc.tm_year + 1900;
    mo = tmUtc.tm_mon + 1;
    d = tmUtc.tm_mday;
    double totalSec = frac * 86400.0 + 0.5;
    se = static_cast<int>(totalSec) % 60;
    mi = (static_cast<int>(totalSec) / 60) % 60;
    h = (static_cast<int>(totalSec) / 3600) % 24;
}

std::string TrimNumber(double value, int decimals, bool thousands) {
    std::ostringstream os;
    os.setf(std::ios::fixed);
    os << std::setprecision(decimals) << value;
    std::string s = os.str();
    if (!thousands) return s;
    const size_t dot = s.find('.');
    const size_t intEnd = dot == std::string::npos ? s.size() : dot;
    const size_t begin = s[0] == '-' ? 1 : 0;
    std::string out;
    for (size_t i = 0; i < s.size(); ++i) {
        if (i >= begin && i < intEnd && (i - begin) > 0 && (i - begin) % 3 == 0)
            out.push_back(',');
        out.push_back(s[i]);
    }
    return out;
}

} // namespace

std::string XlsxStyles::BuiltInFormat(int id) {
    switch (id) {
        case 0: return "General";
        case 1: return "0";
        case 2: return "0.00";
        case 3: return "#,##0";
        case 4: return "#,##0.00";
        case 5: return "$#,##0_);($#,##0)";
        case 6: return "$#,##0_);[Red]($#,##0)";
        case 7: return "$#,##0.00_);($#,##0.00)";
        case 8: return "$#,##0.00_);[Red]($#,##0.00)";
        case 9: return "0%";
        case 10: return "0.00%";
        case 11: return "0.00E+00";
        case 12: return "# ?/?";
        case 13: return "# ??/??";
        case 14: return "yyyy-mm-dd";
        case 15: return "d-mmm-yy";
        case 16: return "d-mmm";
        case 17: return "mmm-yy";
        case 18: return "h:mm AM/PM";
        case 19: return "h:mm:ss AM/PM";
        case 20: return "h:mm";
        case 21: return "h:mm:ss";
        case 22: return "m/d/yy h:mm";
        case 37: return "#,##0_);(#,##0)";
        case 38: return "#,##0_);[Red](#,##0)";
        case 39: return "#,##0.00_);(#,##0.00)";
        case 40: return "#,##0.00_);[Red](#,##0.00)";
        case 45: return "mm:ss";
        case 46: return "[h]:mm:ss";
        case 47: return "mmss.0";
        case 48: return "##0.0E+0";
        case 49: return "@";
        default:
            if (id >= 27 && id <= 36) return "yyyy-mm-dd";
            if (id >= 50 && id <= 58) return "yyyy-mm-dd";
            return "General";
    }
}

uint32_t XlsxStyles::ResolveColor(const pugi::xml_node& node) const {
    if (!node) return 0;
    const std::string rgb = Attr(node, "rgb");
    if (!rgb.empty()) return Rgb(rgb);
    const std::string indexed = Attr(node, "indexed");
    if (!indexed.empty()) {
        try { return IndexedColor(std::stoi(indexed)); } catch (...) { return 0; }
    }
    const std::string theme = Attr(node, "theme");
    if (!theme.empty()) {
        try {
            const size_t raw = static_cast<size_t>(std::stoul(theme));
            // SpreadsheetML swaps the first two pairs relative to DrawingML:
            // 0 = lt1, 1 = dk1, 2 = lt2, 3 = dk2. clrScheme itself is stored in
            // DrawingML order (dk1, lt1, dk2, lt2, accents...), so translate
            // before indexing; otherwise Excel's default theme="1" text becomes
            // white on a white cell.
            static const size_t kThemeMap[12] = {1, 0, 3, 2, 4, 5, 6, 7, 8, 9, 10, 11};
            const size_t idx = raw < 12 ? kThemeMap[raw] : raw;
            if (idx < themeColors_.size()) {
                uint32_t c = themeColors_[idx];
                const std::string tint = Attr(node, "tint");
                if (!tint.empty()) {
                    double t = 0;
                    try { t = std::stod(tint); } catch (...) {}
                    if (t != 0) {
                        int r = (c >> 16) & 0xFF, g = (c >> 8) & 0xFF, b = c & 0xFF;
                        auto adj = [&](int v) {
                            if (t > 0) return static_cast<int>(v + (255 - v) * t);
                            return static_cast<int>(v * (1 + t));
                        };
                        c = (c & 0xFF000000) | (static_cast<uint32_t>(adj(r)) << 16) |
                            (static_cast<uint32_t>(adj(g)) << 8) | static_cast<uint32_t>(adj(b));
                    }
                }
                return c;
            }
        } catch (...) {}
    }
    return 0; // auto / none
}

bool XlsxStyles::Load(pugi::xml_node styles, pugi::xml_node theme, std::wstring& error) {
    fonts_.clear(); fills_.clear(); borders_.clear(); xfs_.clear();
    customFormats_.clear(); themeColors_.clear(); resolvedCache_.clear();
    default_ = XlsxCellStyle{};
    default_.family = L"Calibri";
    default_.color = 0xFF000000;

    // Theme colour scheme, in the canonical OOXML order.
    if (theme) {
        pugi::xml_node scheme = Child(theme, "clrScheme");
        if (!scheme) {
            for (pugi::xml_node n = theme.first_child(); n; n = n.next_sibling())
                if (XmlLocal(n.name()) == std::string("clrScheme")) { scheme = n; break; }
        }
        for (pugi::xml_node n = scheme.first_child(); n; n = n.next_sibling()) {
            pugi::xml_node c = n.first_child();
            if (!c) continue;
            std::string v = Attr(c, "val");
            if (v.empty()) v = Attr(c, "lastClr");
            if (!v.empty()) themeColors_.push_back(Rgb(v));
        }
    }
    // Fallback theme (Office default) so theme-tinted styles still look right.
    if (themeColors_.empty()) {
        const char* defaults[] = {"000000","FFFFFF","44546A","E7E6E6","5B9BD5","ED7D31",
                                  "A5A5A5","FFC000","4472C4","70AD47","0563C1","954F72"};
        for (const char* v : defaults) themeColors_.push_back(Rgb(v));
    }

    pugi::xml_node numFmts = Child(styles, "numFmts");
    for (pugi::xml_node n = numFmts.first_child(); n; n = n.next_sibling()) {
        if (!NodeIs(n, "numFmt")) continue;
        try {
            customFormats_[AttrInt(n, "numFmtId")] = Attr(n, "formatCode");
        } catch (...) {}
    }

    pugi::xml_node fonts = Child(styles, "fonts");
    for (pugi::xml_node f = fonts.first_child(); f; f = f.next_sibling()) {
        if (!NodeIs(f, "font")) continue;
        Font font;
        if (pugi::xml_node n = Child(f, "sz")) {
            try {
                font.s.size = static_cast<float>(std::stod(Attr(n, "val"))) * kXlsxPointToDip;
            } catch (...) {}
        }
        font.s.bold = Child(f, "b") && OnOff(Child(f, "b"));
        font.s.italic = Child(f, "i") && OnOff(Child(f, "i"));
        font.s.strike = Child(f, "strike") && OnOff(Child(f, "strike"));
        if (pugi::xml_node u = Child(f, "u")) font.s.underline = OnOff(u);
        if (pugi::xml_node n = Child(f, "name")) font.s.family = [n] {
            const std::string s = Attr(n, "val");
            if (s.empty()) return std::wstring();
            const int m = MultiByteToWideChar(65001, 0, s.c_str(), static_cast<int>(s.size()), nullptr, 0);
            std::wstring w(static_cast<size_t>(m), L'\0');
            if (m > 0) MultiByteToWideChar(65001, 0, s.c_str(), static_cast<int>(s.size()), w.data(), m);
            return w;
        }();
        if (pugi::xml_node c = Child(f, "color")) font.s.color = ResolveColor(c);
        fonts_.push_back(std::move(font));
    }
    if (fonts_.empty()) fonts_.push_back(Font{});

    pugi::xml_node fills = Child(styles, "fills");
    for (pugi::xml_node f = fills.first_child(); f; f = f.next_sibling()) {
        if (!NodeIs(f, "fill")) continue;
        Fill fill;
        pugi::xml_node pf = Child(f, "patternFill");
        if (pf && Attr(pf, "patternType") != "none") {
            if (pugi::xml_node fg = Child(pf, "fgColor")) fill.fg = ResolveColor(fg);
        }
        fills_.push_back(fill);
    }
    if (fills_.empty()) fills_.push_back(Fill{});

    pugi::xml_node borders = Child(styles, "borders");
    for (pugi::xml_node b = borders.first_child(); b; b = b.next_sibling()) {
        if (!NodeIs(b, "border")) continue;
        Border border;
        const char* edges[] = {"left", "top", "right", "bottom"};
        for (int i = 0; i < 4; ++i) {
            if (pugi::xml_node e = Child(b, edges[i])) {
                border.present[i] = !Attr(e, "style").empty() && Attr(e, "style") != "none";
                if (pugi::xml_node c = Child(e, "color")) border.color[i] = ResolveColor(c);
            }
        }
        borders_.push_back(border);
    }
    if (borders_.empty()) borders_.push_back(Border{});

    pugi::xml_node cellXfs = Child(styles, "cellXfs");
    for (pugi::xml_node x = cellXfs.first_child(); x; x = x.next_sibling()) {
        if (!NodeIs(x, "xf")) continue;
        Xf xf;
        xf.fontId = AttrInt(x, "fontId");
        xf.fillId = AttrInt(x, "fillId");
        xf.borderId = AttrInt(x, "borderId");
        xf.numFmtId = AttrInt(x, "numFmtId");
        if (pugi::xml_node al = Child(x, "alignment")) {
            const std::string h = Attr(al, "horizontal");
            xf.hAlign = h == "center" || h == "centerContinuous" ? 1 : (h == "right" ? 2 : 0);
            const std::string v = Attr(al, "vertical");
            // OOXML omits the attribute for the default alignment, which is
            // bottom (Excel). Treating absent as top made every default cell sit
            // at the wrong edge of its row.
            xf.vAlign = v == "center" ? 1 : (v == "top" ? 0 : 2);
            xf.wrap = Attr(al, "wrapText") == "1" || Attr(al, "wrapText") == "true";
        }
        xfs_.push_back(xf);
    }
    if (xfs_.empty()) xfs_.push_back(Xf{});
    return true;
}

XlsxCellStyle XlsxStyles::Resolve(uint32_t index) const {
    auto it = resolvedCache_.find(index);
    if (it != resolvedCache_.end()) return it->second;
    XlsxCellStyle s = default_;
    if (index < xfs_.size()) {
        const Xf& xf = xfs_[index];
        if (xf.fontId < static_cast<int>(fonts_.size())) {
            const XlsxCellStyle& f = fonts_[xf.fontId].s;
            if (!f.family.empty()) s.family = f.family;
            s.size = f.size; s.bold = f.bold; s.italic = f.italic;
            s.underline = f.underline; s.strike = f.strike; s.color = f.color;
        }
        if (xf.fillId < static_cast<int>(fills_.size())) s.fill = fills_[xf.fillId].fg;
        if (xf.borderId < static_cast<int>(borders_.size())) {
            const Border& b = borders_[xf.borderId];
            for (int i = 0; i < 4; ++i) { s.border[i] = b.present[i]; s.borderColor[i] = b.color[i]; }
        }
        s.numFmtId = xf.numFmtId;
        s.hAlign = xf.hAlign; s.vAlign = xf.vAlign; s.wrap = xf.wrap;
    }
    auto code = customFormats_.find(s.numFmtId);
    if (code != customFormats_.end()) s.formatCode = code->second;
    resolvedCache_[index] = s;
    return s;
}

const XlsxCellStyle& XlsxStyles::Get(uint32_t index) const {
    // Resolve returns by value; keep a stable copy in the cache and return it.
    Resolve(index);
    return resolvedCache_[index];
}

std::wstring XlsxStyles::Format(const XlsxCell& cell, bool date1904) const {
    if (cell.type != CellType::Number) {
        const std::string& s = cell.text;
        if (s.empty()) return std::wstring();
        const int n = MultiByteToWideChar(65001, 0, s.c_str(), static_cast<int>(s.size()), nullptr, 0);
        std::wstring w(static_cast<size_t>(n), L'\0');
        if (n > 0) MultiByteToWideChar(65001, 0, s.c_str(), static_cast<int>(s.size()), w.data(), n);
        return w;
    }

    const XlsxCellStyle& style = Get(cell.style);
    std::string code = style.formatCode.empty() ? BuiltInFormat(style.numFmtId) : style.formatCode;
    if (code.empty() || code == "General") code = BuiltInFormat(0);

    // Strip quoted literals and colour/section conditions for a best-effort code.
    std::string clean;
    bool quoted = false;
    for (char c : code) {
        if (c == '"') { quoted = !quoted; continue; }
        if (!quoted && c == ';') break;
        if (quoted) continue;
        if ((c == '[') ) continue;
        clean.push_back(c);
    }
    if (clean.empty()) clean = "General";

    if (clean == "General") {
        if (std::isfinite(cell.number) && cell.number == std::floor(cell.number) &&
            std::fabs(cell.number) < 1.0e15)
            return std::to_wstring(static_cast<long long>(cell.number));
        std::ostringstream os;
        os << std::setprecision(10) << cell.number;
        const std::string s = os.str();
        return std::wstring(s.begin(), s.end());
    }

    const bool isDate = IsDateCode(clean) || IsTimeCode(clean) ||
                        (style.numFmtId >= 14 && style.numFmtId <= 22);
    if (isDate) {
        int y, mo, d, h, mi, se;
        SerialToDate(cell.number, date1904, y, mo, d, h, mi, se);
        std::ostringstream os;
        os << std::setw(4) << std::setfill('0') << y << '-'
           << std::setw(2) << std::setfill('0') << mo << '-'
           << std::setw(2) << std::setfill('0') << d;
        if (IsTimeCode(clean) || (style.numFmtId >= 18 && style.numFmtId <= 21)) {
            os << ' ' << std::setw(2) << std::setfill('0') << h << ':'
               << std::setw(2) << std::setfill('0') << mi;
            if (clean.find('s') != std::string::npos || clean.find('S') != std::string::npos ||
                style.numFmtId == 19 || style.numFmtId == 21)
                os << ':' << std::setw(2) << std::setfill('0') << se;
        }
        const std::string s = os.str();
        return std::wstring(s.begin(), s.end());
    }

    if (clean.find('%') != std::string::npos) {
        int decimals = 0;
        const size_t dot = clean.find('.');
        if (dot != std::string::npos)
            for (size_t i = dot + 1; i < clean.size() && clean[i] != '%'; ++i)
                if (clean[i] == '0' || clean[i] == '#') ++decimals;
        const std::string num = TrimNumber(cell.number * 100.0, decimals, false);
        return std::wstring(num.begin(), num.end()) + L"%";
    }

    if (clean.find('E') != std::string::npos) {
        std::ostringstream os;
        os << std::scientific << std::setprecision(2) << cell.number;
        const std::string s = os.str();
        return std::wstring(s.begin(), s.end());
    }

    int decimals = 0;
    const size_t dot = clean.find('.');
    if (dot != std::string::npos)
        for (size_t i = dot + 1; i < clean.size(); ++i)
            if (clean[i] == '0' || clean[i] == '#') ++decimals;
    const bool thousands = clean.find(',') != std::string::npos;
    std::string num;
    if (decimals == 0 && !thousands) {
        num = std::to_string(static_cast<long long>(std::llround(cell.number)));
    } else {
        num = TrimNumber(cell.number, decimals, thousands);
    }
    return std::wstring(num.begin(), num.end());
}

} // namespace xlsx
} // namespace pent
