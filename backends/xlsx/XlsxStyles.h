// styles.xml -> a flat, render-ready style table, plus number/date formatting.
// Theme colour references and the common built-in numFmt ids are resolved here.
#pragma once

#include "XlsxCell.h"
#include "XlsxXml.h"

#include <cstdint>
#include <string>
#include <unordered_map>
#include <vector>

namespace pent {
namespace xlsx {

// Excel stores font sizes, row heights and column widths in points (1/72").
// The reader lays pages out in DIP (1/96"), so convert at the parser boundary.
inline constexpr float kXlsxPointToDip = 96.0f / 72.0f;

struct XlsxCellStyle {
    std::wstring family;
    float size = 11.0f * kXlsxPointToDip;
    bool bold = false;
    bool italic = false;
    bool underline = false;
    bool strike = false;
    uint32_t color = 0xFF000000;   // AARRGGBB
    uint32_t fill = 0;             // 0 = none
    int numFmtId = 0;
    std::string formatCode;
    int hAlign = 0;                // 0 left/general, 1 center, 2 right
    int vAlign = 2;                // 0 top, 1 center, 2 bottom (Excel default)
    bool wrap = false;
    bool border[4] = {false, false, false, false}; // L T R B
    uint32_t borderColor[4] = {0, 0, 0, 0};
    // Differential-format (dxf) styles only overlay the properties explicitly
    // present in the rule; the base cell style keeps everything else.
    bool colorSet = false;
    bool fillSet = false;
    bool boldSet = false;
    bool italicSet = false;
};

class XlsxStyles {
public:
    bool Load(pugi::xml_node styles, pugi::xml_node theme, std::wstring& error);
    const XlsxCellStyle& Get(uint32_t xfIndex) const;
    const XlsxCellStyle& Default() const { return default_; }

    // Formats a numeric value for display. `date1904` selects the workbook's
    // date system; `type` decides whether `text` is used verbatim.
    std::wstring Format(const XlsxCell& cell, bool date1904) const;

    static std::string BuiltInFormat(int id);

private:
    uint32_t ResolveColor(const pugi::xml_node& colorNode) const;
    XlsxCellStyle Resolve(uint32_t xfIndex) const;

    struct Font { XlsxCellStyle s; };
    struct Fill { uint32_t fg = 0; };
    struct Xf {
        int fontId = 0, fillId = 0, borderId = 0, numFmtId = 0;
        int hAlign = 0, vAlign = 2;
        bool wrap = false;
    };
    struct Border {
        bool present[4] = {false, false, false, false};
        uint32_t color[4] = {0, 0, 0, 0};
    };

    std::vector<Font> fonts_;
    std::vector<Fill> fills_;
    std::vector<Border> borders_;
    std::vector<Xf> xfs_;
    std::unordered_map<int, std::string> customFormats_;
    std::vector<uint32_t> themeColors_;
    XlsxCellStyle default_;
    mutable std::unordered_map<uint32_t, XlsxCellStyle> resolvedCache_;
};

} // namespace xlsx
} // namespace pent
