// Compact, value-oriented cell model. Cells are kept in a tight vector ordered
// by (row, col); no per-cell map or heap-heavy std::wstring is allocated for the
// common numeric/shared-string case.
#pragma once

#include <cstdint>
#include <string>

namespace pent {
namespace xlsx {

enum class CellType : uint8_t {
    Number = 0,   // n (default)
    Shared,       // s  -> index into sharedStrings
    Boolean,      // b
    Error,        // e
    FormulaStr,   // str (formula cached string)
    InlineStr,    // inlineStr
};

struct XlsxCell {
    int row = 0;                 // 0-based
    int col = 0;                 // 0-based
    uint32_t style = 0;          // cellXfs index
    CellType type = CellType::Number;
    int stringIndex = -1;        // shared string index (type == Shared)
    double number = 0;           // numeric / date serial value
    bool booleanValue = false;   // boolean cell / formula result
    std::string text;            // inline / error / cached string / formula text
    std::string formula;         // formula body without the leading '=', when present
    bool hasCachedValue = false;

    bool operator<(const XlsxCell& o) const {
        return row < o.row || (row == o.row && col < o.col);
    }
};

} // namespace xlsx
} // namespace pent
