#include "DocxStyle.h"

#include "Widget.h" // wui::Utf8ToWide

#include <algorithm>
#include <cctype>
#include <vector>

namespace pent {
namespace docx {
namespace {

std::string Lower(std::string s) {
    std::transform(s.begin(), s.end(), s.begin(),
                   [](unsigned char c) { return static_cast<char>(std::tolower(c)); });
    return s;
}

int HexVal(char c) {
    if (c >= '0' && c <= '9') return c - '0';
    if (c >= 'a' && c <= 'f') return c - 'a' + 10;
    if (c >= 'A' && c <= 'F') return c - 'A' + 10;
    return -1;
}

uint32_t ParseHexColor(const std::string& s, uint32_t fallback) {
    if (s.size() != 6) return fallback;
    uint32_t v = 0;
    for (size_t i = 0; i < 6; ++i) {
        const int h = HexVal(s[i]);
        if (h < 0) return fallback;
        v = (v << 4) | static_cast<uint32_t>(h);
    }
    return 0xFF000000u | v;
}

uint32_t HighlightColor(const std::string& name) {
    if (name == "yellow") return 0xFFFFFF00;
    if (name == "green") return 0xFF00FF00;
    if (name == "cyan") return 0xFF00FFFF;
    if (name == "magenta") return 0xFFFF00FF;
    if (name == "blue") return 0xFF0000FF;
    if (name == "red") return 0xFFFF0000;
    if (name == "white") return 0xFFFFFFFF;
    if (name == "black") return 0xFF000000;
    if (name == "darkBlue") return 0xFF00008B;
    if (name == "darkCyan") return 0xFF008B8B;
    if (name == "darkGreen") return 0xFF006400;
    if (name == "darkMagenta") return 0xFF8B008B;
    if (name == "darkRed") return 0xFF8B0000;
    if (name == "darkYellow") return 0xFF808000;
    return 0;
}

uint32_t ApplyTintShade(uint32_t color, const std::string& tint, const std::string& shade) {
    auto channel = [](uint32_t c, int delta) {
        return static_cast<uint32_t>(std::clamp(static_cast<int>(c) + delta, 0, 255));
    };
    int r = static_cast<int>((color >> 16) & 0xFF);
    int g = static_cast<int>((color >> 8) & 0xFF);
    int b = static_cast<int>(color & 0xFF);
    if (tint.size() == 2) {
        const int t = (HexVal(tint[0]) << 4) | HexVal(tint[1]);
        r += static_cast<int>((255 - r) * t / 255.0f);
        g += static_cast<int>((255 - g) * t / 255.0f);
        b += static_cast<int>((255 - b) * t / 255.0f);
    }
    if (shade.size() == 2) {
        const int s = (HexVal(shade[0]) << 4) | HexVal(shade[1]);
        r = r * s / 255;
        g = g * s / 255;
        b = b * s / 255;
    }
    return 0xFF000000u | (channel(static_cast<uint32_t>(r), 0) << 16) |
           (channel(static_cast<uint32_t>(g), 0) << 8) | channel(static_cast<uint32_t>(b), 0);
}

} // namespace

void DocxStyle::Load(DocxPackage& package) {
    styles_.clear();
    themeColors_.clear();
    themeFonts_.clear();

    std::string part = package.ThemePart();
    if (!part.empty()) {
        const pugi::xml_node theme = package.Xml(part);
        const pugi::xml_node scheme = Child(theme, "clrScheme");
        if (scheme) {
            for (pugi::xml_node c = scheme.first_child(); c; c = c.next_sibling()) {
                const std::string colorName = XmlLocal(c.name());
                pugi::xml_node value = Child(c, "srgbClr");
                std::string hex;
                if (value) hex = Attr(value, "val");
                else {
                    value = Child(c, "sysClr");
                    if (value) hex = Attr(value, "lastClr", Attr(value, "val"));
                }
                if (hex.size() == 6) themeColors_[colorName] = ParseHexColor(hex, 0);
            }
        }
        const pugi::xml_node fontScheme = Child(theme, "fontScheme");
        if (fontScheme) {
            auto readFont = [&](const char* parentName, const char* keyLatin,
                                const char* keyEast) {
                const pugi::xml_node parent = Child(fontScheme, parentName);
                if (!parent) return;
                const pugi::xml_node latin = Child(parent, "latin");
                const pugi::xml_node ea = Child(parent, "ea");
                const std::string l = latin ? Attr(latin, "typeface") : std::string();
                const std::string e = ea ? Attr(ea, "typeface") : std::string();
                if (!l.empty()) themeFonts_[keyLatin] = wui::Utf8ToWide(l);
                if (!e.empty()) themeFonts_[keyEast] = wui::Utf8ToWide(e);
            };
            readFont("majorFont", "majorHAnsi", "majorEastAsia");
            readFont("minorFont", "minorHAnsi", "minorEastAsia");
            themeFonts_["majorASCII"] = themeFonts_["majorHAnsi"];
            themeFonts_["minorASCII"] = themeFonts_["minorHAnsi"];
        }
    }

    part = package.StylesPart();
    if (part.empty()) return;
    const pugi::xml_node root = package.Xml(part);
    if (!root) return;

    const pugi::xml_node defaults = Child(root, "docDefaults");
    if (defaults) {
        const pugi::xml_node rPrDefault = Child(defaults, "rPrDefault");
        if (rPrDefault) ApplyRPr(Child(rPrDefault, "rPr"), defaultChar_);
        const pugi::xml_node pPrDefault = Child(defaults, "pPrDefault");
        if (pPrDefault) ApplyPPr(Child(pPrDefault, "pPr"), defaultPara_, defaultChar_);
    }

    for (pugi::xml_node node = root.first_child(); node; node = node.next_sibling()) {
        if (!NodeIs(node, "style")) continue;
        Entry entry;
        entry.type = Attr(node, "type");
        const std::string id = Attr(node, "styleId");
        if (id.empty()) continue;
        const pugi::xml_node basedOn = Child(node, "basedOn");
        if (basedOn) entry.basedOn = Attr(basedOn, "val");
        const pugi::xml_node outline = Child(node, "outlineLvl");
        if (outline) entry.outlineLevel = AttrInt(outline, "val", -1);
        entry.rPr = Child(node, "rPr");
        entry.pPr = Child(node, "pPr");
        entry.tblPr = Child(node, "tblPr");
        styles_[id] = std::move(entry);

        const std::string compact = id;
        std::string digits;
        for (char c : compact) if (c >= '0' && c <= '9') digits.push_back(c);
        const pugi::xml_node name = Child(node, "name");
        std::string friendly = name ? Lower(Attr(name, "val")) : std::string();
        friendly.erase(std::remove(friendly.begin(), friendly.end(), ' '), friendly.end());
        const int level = !digits.empty() ? std::clamp(std::stoi(digits), 1, 9) : -1;
        if (entry.type == "paragraph" &&
            (Lower(compact).find("heading") == 0 || friendly.find("heading") == 0) &&
            level >= 1 && level <= 6)
            headings_[std::to_string(level)] = id;
    }
}

void DocxStyle::ApplyRPr(pugi::xml_node rPr, CharProps& c) const {
    if (!rPr) return;
    for (pugi::xml_node node = rPr.first_child(); node; node = node.next_sibling()) {
        const std::string name = XmlLocal(node.name());
        if (name == "rFonts") {
            std::string latin = Attr(node, "ascii");
            if (latin.empty()) latin = Attr(node, "hAnsi");
            if (latin.empty()) {
                const std::string theme = Attr(node, "asciiTheme", Attr(node, "hAnsiTheme"));
                auto it = themeFonts_.find(theme);
                if (it != themeFonts_.end()) c.family = it->second;
            } else {
                c.family = wui::Utf8ToWide(latin);
            }
            std::string east = Attr(node, "eastAsia");
            if (east.empty()) {
                const std::string theme = Attr(node, "eastAsiaTheme");
                auto it = themeFonts_.find(theme);
                if (it != themeFonts_.end()) c.eastAsia = it->second;
            } else {
                c.eastAsia = wui::Utf8ToWide(east);
            }
        } else if (name == "b" || name == "bCs") {
            c.weight = OnOff(node) ? 700 : 400;
        } else if (name == "i" || name == "iCs") {
            c.italic = OnOff(node);
        } else if (name == "u") {
            c.underline = Attr(node, "val", "single") != "none";
        } else if (name == "strike") {
            c.strike = OnOff(node);
        } else if (name == "dstrike") {
            c.dstrike = OnOff(node);
        } else if (name == "caps") {
            c.caps = OnOff(node) ? 1 : 0;
        } else if (name == "smallCaps") {
            c.caps = OnOff(node) ? -1 : 0;
        } else if (name == "vanish") {
            c.hidden = OnOff(node);
        } else if (name == "color") {
            const std::string val = Attr(node, "val");
            const std::string theme = Attr(node, "themeColor");
            uint32_t color = ParseHexColor(val, 0);
            auto it = themeColors_.find(theme);
            if (it != themeColors_.end())
                color = ApplyTintShade(it->second, Attr(node, "themeTint"),
                                       Attr(node, "themeShade"));
            if (color) c.color = color;
        } else if (name == "sz") {
            const int half = AttrInt(node, "val", 0);
            if (half > 0) c.size = HalfPointsToDip(half);
        } else if (name == "highlight") {
            const uint32_t color = HighlightColor(Attr(node, "val"));
            if (color) c.background = color;
        } else if (name == "shd") {
            const uint32_t color = ParseHexColor(Attr(node, "fill"), 0);
            if (color) c.background = color;
        } else if (name == "vertAlign") {
            const std::string val = Attr(node, "val");
            c.vertAlign = val == "superscript" ? 1 : (val == "subscript" ? -1 : 0);
        }
    }
}

void DocxStyle::ApplyPPr(pugi::xml_node pPr, ParaProps& p, CharProps& c) const {
    if (!pPr) return;
    for (pugi::xml_node node = pPr.first_child(); node; node = node.next_sibling()) {
        const std::string name = XmlLocal(node.name());
        if (name == "jc") {
            const std::string v = Attr(node, "val");
            if (v == "center") p.align = 1;
            else if (v == "right" || v == "end") p.align = 2;
            else if (v == "both" || v == "distribute" || v == "mediumKashida") p.align = 3;
            else p.align = 0;
        } else if (name == "ind") {
            if (HasAttr(node, "left")) p.indLeft = TwipsToDip(AttrInt(node, "left"));
            if (HasAttr(node, "right")) p.indRight = TwipsToDip(AttrInt(node, "right"));
            if (HasAttr(node, "firstLine")) p.indFirst = TwipsToDip(AttrInt(node, "firstLine"));
            if (HasAttr(node, "hanging")) p.indFirst = -TwipsToDip(AttrInt(node, "hanging"));
            if (HasAttr(node, "start")) p.indLeft = TwipsToDip(AttrInt(node, "start"));
            if (HasAttr(node, "end")) p.indRight = TwipsToDip(AttrInt(node, "end"));
        } else if (name == "spacing") {
            if (HasAttr(node, "before")) p.spaceBefore = TwipsToDip(AttrInt(node, "before"));
            if (HasAttr(node, "after")) p.spaceAfter = TwipsToDip(AttrInt(node, "after"));
            const std::string rule = Attr(node, "lineRule");
            const int line = AttrInt(node, "line", 0);
            if (line > 0 && (rule == "exact" || rule == "atLeast"))
                p.lineExact = TwipsToDip(line);
            else if (line > 0)
                p.lineMultiple = static_cast<float>(line) / 240.0f;
        } else if (name == "pageBreakBefore") {
            p.pageBreakBefore = OnOff(node);
        } else if (name == "keepNext") {
            p.keepNext = OnOff(node);
        } else if (name == "keepLines") {
            p.keepLines = OnOff(node);
        } else if (name == "widowControl") {
            p.widowControl = OnOff(node);
        } else if (name == "tabs") {
            for (pugi::xml_node tab = node.first_child(); tab; tab = tab.next_sibling()) {
                if (!NodeIs(tab, "tab")) continue;
                TabStop stop;
                stop.pos = static_cast<float>(AttrInt(tab, "pos", 0)) / 20.0f * kDipPerPt;
                const std::string val = Attr(tab, "val", "left");
                if (val == "center") stop.align = 1;
                else if (val == "right" || val == "end") stop.align = 2;
                else if (val == "decimal") stop.align = 3;
                const std::string leader = Attr(tab, "leader", "none");
                if (leader == "dot") stop.leader = 1;
                else if (leader == "hyphen") stop.leader = 2;
                else if (leader == "underscore" || leader == "heavy") stop.leader = 3;
                p.tabs.push_back(stop);
            }
        } else if (name == "numPr") {
            const pugi::xml_node numId = Child(node, "numId");
            const pugi::xml_node ilvl = Child(node, "ilvl");
            if (numId && AttrInt(numId, "val", 0) > 0) {
                p.numbering = true;
                p.numId = AttrInt(numId, "val", 0);
                p.level = std::clamp(AttrInt(ilvl, "val", 0), 0, 8);
            }
        } else if (name == "shd") {
            const uint32_t color = ParseHexColor(Attr(node, "fill"), 0);
            if (color) p.shading = color;
        } else if (name == "pBdr") {
            const pugi::xml_node bottom = Child(node, "bottom");
            if (bottom && OnOff(bottom, true) && Attr(bottom, "val") != "nil") {
                p.borderWidth = std::max(1.0f, AttrInt(bottom, "sz", 4) * 0.1875f);
                p.border = ParseHexColor(Attr(bottom, "color"), 0xFF9CA3AF);
            }
            const pugi::xml_node top = Child(node, "top");
            if (top && OnOff(top, true) && Attr(top, "val") != "nil") {
                p.borderTop = ParseHexColor(Attr(top, "color"), 0xFF9CA3AF);
                if (p.borderWidth <= 0)
                    p.borderWidth = std::max(1.0f, AttrInt(top, "sz", 4) * 0.1875f);
            }
        } else if (name == "rPr") {
            ApplyRPr(node, c); // paragraph-mark formatting
        }
    }
}

void DocxStyle::ResolveParagraph(const std::string& id, ParaProps& p, CharProps& c) const {
    std::vector<std::string> seen;
    ResolveParagraph(id, p, c, 0, seen);
}

void DocxStyle::ResolveParagraph(const std::string& id, ParaProps& p, CharProps& c,
                                  int depth, std::vector<std::string>& seen) const {
    if (depth > 16 || id.empty()) return;
    if (std::find(seen.begin(), seen.end(), id) != seen.end()) return; // cycle guard
    seen.push_back(id);
    const auto it = styles_.find(id);
    if (it == styles_.end()) return;
    const Entry& entry = it->second;
    if (!entry.basedOn.empty()) ResolveParagraph(entry.basedOn, p, c, depth + 1, seen);
    ApplyRPr(entry.rPr, c);
    ApplyPPr(entry.pPr, p, c);
}

void DocxStyle::ResolveCharacter(const std::string& id, CharProps& c) const {
    std::vector<std::string> seen;
    ResolveCharacter(id, c, 0, seen);
}

void DocxStyle::ResolveCharacter(const std::string& id, CharProps& c, int depth,
                                  std::vector<std::string>& seen) const {
    if (depth > 16 || id.empty()) return;
    if (std::find(seen.begin(), seen.end(), id) != seen.end()) return;
    seen.push_back(id);
    const auto it = styles_.find(id);
    if (it == styles_.end() || it->second.type != "character") return;
    const Entry& entry = it->second;
    if (!entry.basedOn.empty()) ResolveCharacter(entry.basedOn, c, depth + 1, seen);
    ApplyRPr(entry.rPr, c);
}

bool DocxStyle::TableStyle(const std::string& id, uint32_t borders[4], uint32_t& insideH,
                           uint32_t& insideV, float& width, uint32_t& fill) const {
    const auto it = styles_.find(id);
    if (it == styles_.end() || it->second.type != "table" || !it->second.tblPr) return false;
    const pugi::xml_node tblPr = it->second.tblPr;
    bool found = false;
    const pugi::xml_node edges = Child(tblPr, "tblBorders");
    if (edges) {
        auto read = [&](const char* name, uint32_t& slot) {
            const pugi::xml_node e = Child(edges, name);
            if (!e || Attr(e, "val") == "nil") return;
            slot = ParseHexColor(Attr(e, "color"), 0xFF6B7280);
            width = std::max(width, AttrInt(e, "sz", 4) * 0.1875f);
            found = true;
        };
        read("top", borders[0]); read("left", borders[1]);
        read("bottom", borders[2]); read("right", borders[3]);
        read("insideH", insideH); read("insideV", insideV);
    }
    const pugi::xml_node shd = Child(tblPr, "shd");
    if (shd) fill = ParseHexColor(Attr(shd, "fill"), 0);
    return found;
}

std::string DocxStyle::HeadingStyle(int level) const {
    const auto it = headings_.find(std::to_string(level));
    return it == headings_.end() ? std::string() : it->second;
}

int DocxStyle::OutlineLevel(const std::string& id) const {
    const auto it = styles_.find(id);
    return it == styles_.end() ? -1 : it->second.outlineLevel;
}

} // namespace docx
} // namespace pent
