// Shared intermediate model for the DOCX backend. Kept header-only (plain data)
// so the package, style, numbering and body parsers can all use it without
// circular dependencies.
#pragma once

#include "Document.h"

#include <cstdint>
#include <map>
#include <string>
#include <vector>

namespace pent {
namespace docx {

// Resolved character formatting, in page-space DIPs. 11pt Word text maps to
// 16.5 DIP (the same reading size as the EPUB backend's body text).
struct CharProps {
    std::wstring family;     // latin font
    std::wstring eastAsia;   // font used for CJK glyphs
    float size = 16.5f;
    int weight = 400;        // 400 normal, 700 bold
    bool italic = false;
    bool underline = false;
    bool strike = false;
    bool hidden = false;
    int vertAlign = 0;       // 1 = superscript, -1 = subscript
    uint32_t color = 0xFF23273D;
    uint32_t background = 0; // highlight / character shading, 0 = none
};

// Resolved paragraph formatting. Distances are DIPs relative to the text column.
struct ParaProps {
    int align = 0;           // 0 left, 1 center, 2 right, 3 justify
    float indLeft = 0;
    float indRight = 0;
    float indFirst = 0;      // negative means hanging indent
    float spaceBefore = 0;
    float spaceAfter = 0;
    float lineMultiple = 1.0f; // w:spacing line=240 w:lineRule=auto
    float lineExact = 0;     // > 0 means exact/atLeast height in DIP
    bool pageBreakBefore = false;
    bool keepNext = false;
    bool keepLines = false;
    bool numbering = false;
    int numId = -1;
    int level = 0;
    uint32_t shading = 0;
    uint32_t border = 0;     // paragraph bottom border
    float borderWidth = 0;
};

// One styled glyph. `index` is the offset into the document's flat text, which
// is the contract selection / search / annotations use (same as EPUB).
struct Ch {
    wchar_t ch = 0;
    CharProps props;
    size_t index = 0;
};

struct Run {
    std::vector<Ch> chars;
};

inline bool SameStyle(const CharProps& a, const CharProps& b) {
    return a.size == b.size && a.weight == b.weight &&
           a.italic == b.italic && a.underline == b.underline &&
           a.strike == b.strike && a.vertAlign == b.vertAlign &&
           a.hidden == b.hidden &&
           a.color == b.color && a.background == b.background &&
           a.family == b.family && a.eastAsia == b.eastAsia;
}

// Cell/table geometry, in DIPs relative to the table's left edge.
struct Cell {
    int col = 0;
    int colSpan = 1;
    int rowSpan = 1;
    float width = 0;
    uint32_t fill = 0;
    uint32_t borders[4] = {0, 0, 0, 0}; // top, left, bottom, right
    float borderWidth = 0;
    float padL = 5, padR = 5, padT = 3, padB = 3;
    std::vector<Ch> chars;   // paragraphs flattened, with '\n' between them
};

struct Row {
    std::vector<Cell> cells;
    bool cantSplit = false;
    bool header = false;
};

struct Table {
    std::vector<float> colWidths;
    std::vector<Row> rows;
    uint32_t borders[4] = {0, 0, 0, 0}; // top, left, bottom, right
    uint32_t insideH = 0;
    uint32_t insideV = 0;
    float borderWidth = 0;
    uint32_t fill = 0;
};

// A block is either a paragraph of styled glyphs, an image, a table, or a
// forced page break. Indices into `chapters_[0].text` are recorded in each Ch.
struct Block {
    enum Kind { Paragraph, Image, TableBlock, PageBreak } kind = Paragraph;
    std::vector<Ch> chars;
    ParaProps para;
    float baseSize = 16.5f;
    int image = -1;
    float imageW = 0, imageH = 0;
    Table table;
    bool heading = false;
    int headingLevel = 0;
    int headingIndex = -1;
};

} // namespace docx
} // namespace pent
