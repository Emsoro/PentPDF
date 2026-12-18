#include "DocxNumbering.h"

#include "DocxStyle.h" // TwipsToDip
#include "Widget.h"    // wui::Utf8ToWide

#include <algorithm>
#include <cwctype>
#include <vector>

namespace pent {
namespace docx {
namespace {

wchar_t BulletChar(wchar_t c) {
    // Word stores bullets as private-use code points in Symbol / Wingdings.
    // Map the common ones to a glyph that exists in every fallback font.
    if (c >= 0xF000 && c <= 0xF0FF) {
        if (c == 0xF0A7 || c == 0xF0A8) return L'◦';
        if (c == 0xF0FC || c == 0xF0FD) return L'▪';
        return L'•';
    }
    return c;
}

std::wstring Letters(int n, bool upper) {
    std::wstring out;
    int value = std::max(1, n);
    while (value > 0) {
        --value;
        out.push_back(static_cast<wchar_t>(value % 26 + (upper ? L'A' : L'a')));
        value /= 26;
    }
    std::reverse(out.begin(), out.end());
    return out;
}

std::wstring Roman(int n, bool upper) {
    if (n <= 0) return L"0";
    static const int values[] = {1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1};
    static const wchar_t* symbols[] = {L"M", L"CM", L"D", L"CD", L"C", L"XC",
                                        L"L", L"XL", L"X", L"IX", L"V", L"IV", L"I"};
    std::wstring out;
    int value = n;
    for (size_t i = 0; i < 13 && value > 0; ++i) {
        while (value >= values[i]) {
            out += symbols[i];
            value -= values[i];
        }
    }
    if (!upper) std::transform(out.begin(), out.end(), out.begin(),
                               [](wchar_t c) { return static_cast<wchar_t>(std::towlower(c)); });
    return out;
}

const wchar_t* kChineseDigits[] = {L"〇", L"一", L"二", L"三", L"四",
                                    L"五", L"六", L"七", L"八", L"九"};

std::wstring ChineseThousand(int n) {
    if (n <= 0) return L"零";
    if (n < 10) return kChineseDigits[n];
    if (n < 100) {
        std::wstring out;
        if (n / 10 > 1) out += kChineseDigits[n / 10];
        out += L"十";
        if (n % 10) out += kChineseDigits[n % 10];
        return out;
    }
    if (n < 1000) {
        std::wstring out = std::wstring(kChineseDigits[n / 100]) + L"百";
        const int rest = n % 100;
        if (rest == 0) return out;
        if (rest < 10) out += L"零";
        out += ChineseThousand(rest);
        return out;
    }
    if (n < 10000) {
        std::wstring out = std::wstring(kChineseDigits[n / 1000]) + L"千";
        const int rest = n % 1000;
        if (rest) {
            if (rest < 100) out += L"零";
            out += ChineseThousand(rest);
        }
        return out;
    }
    // Group by four digits (万) for larger counters. The recursive chunk is
    // always < 10000, so this terminates.
    static const wchar_t* kUnits[] = {L"", L"万", L"亿"};
    int group = 0;
    std::wstring out;
    while (n > 0 && group < 3) {
        const int part = n % 10000;
        if (part) out = ChineseThousand(part) + kUnits[group] + out;
        n /= 10000;
        ++group;
    }
    return out;
}

std::wstring Chinese(int n, bool legal) {
    if (n <= 0) return legal ? L"〇" : L"零";
    return ChineseThousand(n);
}

std::wstring FormatNumber(int value, const std::string& fmt, const std::wstring& lvlText) {
    if (fmt == "decimal" || fmt == "ordinal" || fmt == "cardinalText") return std::to_wstring(value);
    if (fmt == "lowerLetter") return Letters(value, false);
    if (fmt == "upperLetter") return Letters(value, true);
    if (fmt == "lowerRoman") return Roman(value, false);
    if (fmt == "upperRoman") return Roman(value, true);
    if (fmt == "chineseCounting") return Chinese(value, false);
    if (fmt == "chineseLegalSimplified" || fmt == "chineseCountingThousand")
        return ChineseThousand(value);
    if (fmt == "bullet" || fmt == "none") return lvlText;
    return std::to_wstring(value);
}

} // namespace

void DocxNumbering::Load(DocxPackage& package) {
    abstracts_.clear();
    numToAbstract_.clear();
    overrides_.clear();
    counters_.clear();
    const std::string part = package.NumberingPart();
    if (part.empty()) return;
    const pugi::xml_node root = package.Xml(part);
    if (!root) return;

    for (pugi::xml_node node = root.first_child(); node; node = node.next_sibling()) {
        const std::string name = XmlLocal(node.name());
        if (name == "abstractNum") {
            const int id = AttrInt(node, "abstractNumId", -1);
            if (id < 0) continue;
            Abstract abstract;
            for (pugi::xml_node lvl = node.first_child(); lvl; lvl = lvl.next_sibling()) {
                if (!NodeIs(lvl, "lvl")) continue;
                const int ilvl = AttrInt(lvl, "ilvl", 0);
                Level level;
                const pugi::xml_node start = Child(lvl, "start");
                if (start) level.start = AttrInt(start, "val", 1);
                const pugi::xml_node fmt = Child(lvl, "numFmt");
                if (fmt) level.numFmt = Attr(fmt, "val", "decimal");
                const pugi::xml_node text = Child(lvl, "lvlText");
                if (text) level.lvlText = wui::Utf8ToWide(Attr(text, "val"));
                const pugi::xml_node pPr = Child(lvl, "pPr");
                const pugi::xml_node ind = pPr ? Child(pPr, "ind") : pugi::xml_node();
                if (ind) {
                    if (HasAttr(ind, "left")) level.left =
                        TwipsToDip(AttrInt(ind, "left")) - level.hanging;
                    if (HasAttr(ind, "hanging")) level.hanging = TwipsToDip(AttrInt(ind, "hanging"));
                    if (HasAttr(ind, "left")) level.left = TwipsToDip(AttrInt(ind, "left"));
                }
                abstract.levels[std::clamp(ilvl, 0, 8)] = std::move(level);
            }
            abstracts_[id] = std::move(abstract);
        } else if (name == "num") {
            const int numId = AttrInt(node, "numId", -1);
            const pugi::xml_node abstractId = Child(node, "abstractNumId");
            if (numId < 0 || !abstractId) continue;
            numToAbstract_[numId] = AttrInt(abstractId, "val", -1);
            for (pugi::xml_node over = node.first_child(); over; over = over.next_sibling()) {
                if (!NodeIs(over, "lvlOverride")) continue;
                const pugi::xml_node start = Child(over, "startOverride");
                if (start)
                    overrides_[numId][std::clamp(AttrInt(over, "ilvl", 0), 0, 8)] =
                        AttrInt(start, "val", 1);
            }
        }
    }
}

std::wstring DocxNumbering::Marker(int numId, int level, float& left, float& hanging) const {
    left = hanging = 0;
    level = std::clamp(level, 0, 8);
    const auto numIt = numToAbstract_.find(numId);
    if (numIt == numToAbstract_.end()) return {};
    const auto absIt = abstracts_.find(numIt->second);
    if (absIt == abstracts_.end()) return {};
    const auto lvlIt = absIt->second.levels.find(level);
    if (lvlIt == absIt->second.levels.end()) return {};
    const Level& levelSpec = lvlIt->second;
    left = levelSpec.left;
    hanging = levelSpec.hanging;

    for (int i = 0; i <= level; ++i)
        if (abstracts_.at(numIt->second).levels.count(i) == 0) return {};

    auto& counters = counters_[numId];
    if (counters.size() <= static_cast<size_t>(level)) counters.resize(level + 1, 0);
    auto startFor = [&](int i) {
        const auto o = overrides_.find(numId);
        if (o != overrides_.end()) {
            const auto s = o->second.find(i);
            if (s != o->second.end()) return s->second;
        }
        return abstracts_.at(numIt->second).levels.at(i).start;
    };
    for (int i = 0; i <= level; ++i)
        if (counters[i] == 0) counters[i] = startFor(i) - 1;
    ++counters[level];
    for (size_t i = static_cast<size_t>(level) + 1; i < counters.size(); ++i)
        counters[i] = 0;

    if (levelSpec.numFmt == "bullet") {
        std::wstring marker;
        for (wchar_t c : levelSpec.lvlText) marker.push_back(BulletChar(c));
        return marker;
    }
    if (levelSpec.numFmt == "none") return {};

    std::wstring marker = levelSpec.lvlText;
    for (int n = 1; n <= 9; ++n) {
        const wchar_t token[3] = {L'%', static_cast<wchar_t>(L'0' + n), 0};
        const size_t pos = marker.find(token);
        if (pos == std::string::npos) continue;
        const int value = n - 1 <= level ? counters[n - 1] : startFor(n - 1);
        const std::string fmt = n - 1 <= level
            ? abstracts_.at(numIt->second).levels.at(n - 1).numFmt
            : levelSpec.numFmt;
        marker.replace(pos, 2, FormatNumber(value, fmt, levelSpec.lvlText));
    }
    return marker;
}

} // namespace docx
} // namespace pent
