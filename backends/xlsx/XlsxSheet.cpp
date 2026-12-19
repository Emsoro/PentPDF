#include "XlsxSheet.h"

#include <windows.h>

#include <algorithm>
#include <cstdlib>
#include <sstream>

namespace pent {
namespace xlsx {
namespace {

constexpr int kRowBlockSize = 256;
constexpr size_t kMaxCachedRowBlocks = 32;

int LetterValue(char c) {
    if (c >= 'a') c = static_cast<char>(c - 'a' + 'A');
    return c >= 'A' && c <= 'Z' ? c - 'A' + 1 : 0;
}

// Parses a cell reference like "$AA$12" into a 0-based column and 1-based row.
bool ParseRef(std::string_view ref, int& col, int& row) {
    col = 0;
    row = 0;
    size_t i = 0;
    if (i < ref.size() && ref[i] == '$') ++i;
    while (i < ref.size() && LetterValue(ref[i]) > 0) {
        col = col * 26 + LetterValue(ref[i]);
        ++i;
    }
    if (col == 0) return false;
    --col;
    if (i < ref.size() && ref[i] == '$') ++i;
    const size_t digitStart = i;
    while (i < ref.size() && ref[i] >= '0' && ref[i] <= '9') {
        row = row * 10 + (ref[i] - '0');
        ++i;
    }
    if (i == digitStart) return false;
    return true;
}

bool ParseRef(const std::string& ref, int& col, int& row) {
    return ParseRef(std::string_view(ref), col, row);
}

std::vector<std::string> SplitSpace(const std::string& s) {
    std::vector<std::string> out;
    std::istringstream is(s);
    std::string part;
    while (is >> part) out.push_back(part);
    return out;
}

void ExpandRange(const std::string& ref, std::vector<std::pair<int, int>>& out) {
    const size_t colon = ref.find(':');
    int c1 = 0, r1 = 0, c2 = 0, r2 = 0;
    if (!ParseRef(ref.substr(0, colon == std::string::npos ? ref.size() : colon), c1, r1)) return;
    if (colon == std::string::npos) { c2 = c1; r2 = r1; }
    else if (!ParseRef(ref.substr(colon + 1), c2, r2)) return;
    const int a = (r1 - 1) * 16384 + c1;
    const int b = (r2 - 1) * 16384 + c2;
    out.push_back({std::min(a, b), std::max(a, b)});
}

bool BoolAttr(const std::string& value) {
    return value == "1" || value == "true";
}

} // namespace

XlsxSheet::XlsxSheet() = default;
XlsxSheet::~XlsxSheet() { Close(); }

int XlsxSheet::ColFromRef(const std::string& ref, int& row) const {
    int col = 0;
    ParseRef(ref, col, row);
    return col;
}

void XlsxSheet::Close() {
    xml_.clear();
    shared_ = nullptr;
    rows_.clear();
    rowBlocks_.clear();
    cacheStamp_ = 0;
    cols_.clear();
    rowHeights_.clear();
    hiddenRows_.clear();
    merges_.clear();
    condRules_.clear();
    dxfs_.clear();
    name_.clear();
    freeze_ = FreezePane{};
    hasFilter_ = false;
    filterRef_.clear();
    maxRow_ = maxCol_ = 0;
    defaultRowH_ = 15.0f;
    defaultColW_ = 48.0f;
    revision_ = 0;
}

bool XlsxSheet::Load(XlsxPackage& pkg, const SheetInfo& info, std::wstring& error) {
    Close();
    name_ = info.name;
    if (!pkg.Has(info.part)) { error = L"Worksheet part is missing"; return false; }

    shared_ = &pkg.SharedStrings();
    LoadDxfs(pkg, pkg.StylesPart());

    if (!pkg.Read(info.part, xml_, error)) return false;
    ParseIndex(xml_);
    revision_ = 1;
    return true;
}

void XlsxSheet::LoadDxfs(XlsxPackage& pkg, const std::string& part) {
    pugi::xml_node styles = pkg.Xml(part);
    pugi::xml_node dxfs = Child(styles, "dxfs");
    for (pugi::xml_node d = dxfs.first_child(); d; d = d.next_sibling()) {
        if (!NodeIs(d, "dxf")) continue;
        XlsxCellStyle s;
        s.family = L"Calibri";
        s.color = 0xFF000000;
        if (pugi::xml_node font = Child(d, "font")) {
            if (Child(font, "b")) s.bold = true;
            if (Child(font, "i")) s.italic = true;
            if (pugi::xml_node c = Child(font, "color")) {
                const std::string rgb = Attr(c, "rgb");
                if (!rgb.empty()) {
                    try {
                        const uint32_t v = static_cast<uint32_t>(std::stoul(rgb, nullptr, 16));
                        s.color = rgb.size() == 8 ? v : (0xFF000000u | v);
                    } catch (...) {}
                }
            }
        }
        if (pugi::xml_node pf = Child(Child(d, "fill"), "patternFill")) {
            if (pugi::xml_node fg = Child(pf, "fgColor")) {
                const std::string rgb = Attr(fg, "rgb");
                if (!rgb.empty()) {
                    try {
                        const uint32_t v = static_cast<uint32_t>(std::stoul(rgb, nullptr, 16));
                        s.fill = rgb.size() == 8 ? v : (0xFF000000u | v);
                    } catch (...) {}
                }
            }
        }
        dxfs_.push_back(std::move(s));
    }
}

// Index pass: record every row's XML byte range and all sheet metadata, but do
// not materialise cell values. Cell parsing happens later for just the row
// blocks that are actually visible.
void XlsxSheet::ParseIndex(std::string_view xml) {
    rows_.clear();
    rowBlocks_.clear();
    cacheStamp_ = 0;
    cols_.clear();
    rowHeights_.clear();
    hiddenRows_.clear();
    merges_.clear();
    condRules_.clear();
    freeze_ = FreezePane{};
    hasFilter_ = false;
    filterRef_.clear();
    maxRow_ = maxCol_ = 0;
    defaultRowH_ = 15.0f;
    defaultColW_ = 48.0f;

    FastXml x(xml);
    bool inCols = false;
    bool inColorScale = false;
    bool inRuleFormula = false;
    bool inRow = false;
    int nextRow = 0;
    RowSpan rowSpan;
    std::string cfSqref;
    size_t activeRule = static_cast<size_t>(-1);
    CondRule* rulePtr = nullptr;

    while (x.Next()) {
        const auto type = x.type();
        const std::string& name = x.name();

        if (type == FastXml::Type::Text) {
            if (inRuleFormula && rulePtr) rulePtr->formula += x.value();
            continue;
        }
        if (type == FastXml::Type::End) {
            if (name == "row" && inRow) {
                rowSpan.end = x.tokenEnd();
                if (rowSpan.end > rowSpan.begin) rows_.push_back(rowSpan);
                inRow = false;
            } else if (name == "cols") {
                inCols = false;
            } else if (name == "formula") {
                inRuleFormula = false;
            } else if (name == "colorScale") {
                inColorScale = false;
            } else if (name == "cfRule") {
                activeRule = static_cast<size_t>(-1);
                rulePtr = nullptr;
            }
            continue;
        }

        // Start / Empty
        if (name == "dimension") {
            const std::string ref = x.attr("ref");
            const size_t colon = ref.find(':');
            if (colon != std::string::npos) {
                int c = 0, r = 0;
                if (ParseRef(std::string_view(ref).substr(colon + 1), c, r)) {
                    maxRow_ = std::max(maxRow_, r);
                    maxCol_ = std::max(maxCol_, c + 1);
                }
            }
        } else if (name == "sheetFormatPr") {
            const std::string h = x.attr("defaultRowHeight");
            if (!h.empty()) { try { defaultRowH_ = static_cast<float>(std::stod(h)); } catch (...) {} }
            const std::string w = x.attr("defaultColWidth");
            if (!w.empty()) {
                try { defaultColW_ = (static_cast<float>(std::stod(w)) * 7.0f + 5.0f) * 0.75f; }
                catch (...) {}
            }
        } else if (name == "cols") {
            inCols = true;
        } else if (name == "col" && inCols) {
            ColDef cw;
            cw.min = std::max(0, x.attrInt("min", 1) - 1);
            cw.max = std::max(cw.min, x.attrInt("max", cw.min + 2) - 1);
            const std::string w = x.attr("width");
            if (!w.empty()) {
                try { cw.points = (static_cast<float>(std::stod(w)) * 7.0f + 5.0f) * 0.75f; }
                catch (...) { cw.points = defaultColW_; }
            } else {
                cw.points = defaultColW_;
            }
            cw.hidden = BoolAttr(x.attr("hidden"));
            cols_.push_back(cw);
            maxCol_ = std::max(maxCol_, cw.max + 1);
        } else if (name == "row") {
            const std::string r = x.attr("r");
            int row = nextRow;
            if (!r.empty()) {
                try { row = std::stoi(r) - 1; } catch (...) { row = nextRow; }
            }
            row = std::max(0, row);
            nextRow = row + 1;
            maxRow_ = std::max(maxRow_, row + 1);
            const std::string ht = x.attr("ht");
            if (!ht.empty()) {
                try { rowHeights_[row] = static_cast<float>(std::stod(ht)); } catch (...) {}
            }
            if (BoolAttr(x.attr("hidden"))) hiddenRows_.insert(row);
            if (type == FastXml::Type::Empty) {
                RowSpan span;
                span.row = row;
                span.begin = x.tokenBegin();
                span.end = x.tokenEnd();
                if (span.end > span.begin) rows_.push_back(span);
                inRow = false;
            } else {
                inRow = true;
                rowSpan.row = row;
                rowSpan.begin = x.tokenBegin();
                rowSpan.end = 0;
            }
        } else if (name == "c") {
            const std::string ref = x.attr("r");
            int col = 0, row = 0;
            if (ParseRef(std::string_view(ref), col, row)) {
                maxRow_ = std::max(maxRow_, row);
                maxCol_ = std::max(maxCol_, col + 1);
            }
        } else if (name == "mergeCell") {
            const std::string ref = x.attr("ref");
            const size_t colon = ref.find(':');
            int c1 = 0, r1 = 0, c2 = 0, r2 = 0;
            if (ParseRef(std::string_view(ref).substr(0, colon == std::string::npos ? ref.size() : colon), c1, r1)) {
                if (colon == std::string::npos) { c2 = c1; r2 = r1; }
                else ParseRef(std::string_view(ref).substr(colon + 1), c2, r2);
                merges_.push_back({r1 - 1, c1, r2 - 1, c2});
            }
        } else if (name == "pane") {
            freeze_.xSplit = x.attrInt("xSplit", 0);
            freeze_.ySplit = x.attrInt("ySplit", 0);
            freeze_.topLeftCell = x.attr("topLeftCell");
        } else if (name == "autoFilter") {
            hasFilter_ = true;
            filterRef_ = x.attr("ref");
        } else if (name == "conditionalFormatting") {
            cfSqref = x.attr("sqref");
        } else if (name == "cfRule") {
            CondRule rule;
            rule.type = x.attr("type");
            rule.op = x.attr("operator");
            rule.text = x.attr("text");
            rule.dxfId = x.attrInt("dxfId", -1);
            rule.priority = x.attrInt("priority", 0);
            rule.stopIfTrue = BoolAttr(x.attr("stopIfTrue"));
            if (!cfSqref.empty())
                for (const auto& r : SplitSpace(cfSqref)) ExpandRange(r, rule.ranges);
            condRules_.push_back(std::move(rule));
            activeRule = condRules_.size() - 1;
            rulePtr = &condRules_.back();
            if (type == FastXml::Type::Empty) {
                activeRule = static_cast<size_t>(-1);
                rulePtr = nullptr;
            }
        } else if (name == "formula" && activeRule != static_cast<size_t>(-1)) {
            inRuleFormula = true;
        } else if (name == "colorScale" && activeRule != static_cast<size_t>(-1)) {
            inColorScale = true;
        } else if (name == "cfvo" && rulePtr) {
            rulePtr->cfvoTypes.push_back(x.attr("type"));
            double v = 0;
            const std::string val = x.attr("val");
            if (!val.empty()) { try { v = std::stod(val); } catch (...) {} }
            rulePtr->cfvoValues.push_back(v);
        } else if (name == "color" && rulePtr && inColorScale) {
            const std::string rgb = x.attr("rgb");
            uint32_t c = 0;
            if (!rgb.empty()) {
                try { c = static_cast<uint32_t>(std::stoul(rgb, nullptr, 16)); } catch (...) {}
                if (rgb.size() != 8) c |= 0xFF000000u;
            }
            rulePtr->colors.push_back(c);
        }
    }
    if (inRow && rowSpan.end > rowSpan.begin) rows_.push_back(rowSpan);
    std::sort(rows_.begin(), rows_.end(), [](const RowSpan& a, const RowSpan& b) {
        if (a.row != b.row) return a.row < b.row;
        return a.begin < b.begin;
    });
}

// Parse just the <row> elements in one XML range into compact cells.
void XlsxSheet::ParseRows(std::string_view xml, int fallbackRow, std::vector<XlsxCell>& out) const {
    FastXml x(xml);
    bool inCell = false, inV = false, inF = false, inT = false;
    int curRow = fallbackRow, nextCol = 0;
    XlsxCell cell;
    std::string cellType, valueText, formulaText, isText;
    bool sawInline = false;

    auto finalizeCell = [&]() {
        if (!inCell) return;
        cell.row = curRow;
        cell.text.clear();
        cell.number = 0;
        cell.hasCachedValue = !valueText.empty();
        if (cellType == "s") {
            cell.type = CellType::Shared;
            try {
                cell.stringIndex = std::stoi(valueText);
                if (shared_ && cell.stringIndex >= 0 &&
                    cell.stringIndex < static_cast<int>(shared_->size())) {
                    cell.text = (*shared_)[static_cast<size_t>(cell.stringIndex)];
                }
            } catch (...) { cell.stringIndex = -1; }
        } else if (cellType == "b") {
            cell.type = CellType::FormulaStr;
            cell.text = valueText == "1" ? "TRUE" : "FALSE";
        } else if (cellType == "e") {
            cell.type = CellType::Error;
            cell.text = valueText;
        } else if (cellType == "inlineStr" || sawInline) {
            cell.type = CellType::InlineStr;
            cell.text = isText;
        } else if (cellType == "str" || cellType == "d") {
            cell.type = CellType::FormulaStr;
            cell.text = valueText;
        } else {
            cell.type = CellType::Number;
            try { cell.number = std::stod(valueText); } catch (...) { cell.number = 0; }
        }
        if (!formulaText.empty()) cell.formula = formulaText;
        out.push_back(std::move(cell));
        cell = XlsxCell{};
        cellType.clear();
        valueText.clear();
        formulaText.clear();
        isText.clear();
        sawInline = false;
        inCell = false;
    };

    while (x.Next()) {
        const auto type = x.type();
        const std::string& name = x.name();
        if (type == FastXml::Type::Text) {
            if (inV) valueText += x.value();
            else if (inF) formulaText += x.value();
            else if (inT) isText += x.value();
            continue;
        }
        if (type == FastXml::Type::End) {
            if (name == "v") inV = false;
            else if (name == "f") inF = false;
            else if (name == "t") inT = false;
            else if (name == "c") finalizeCell();
            continue;
        }
        if (type == FastXml::Type::Empty) {
            if (name == "c") { if (inCell) finalizeCell(); continue; }
            if (name == "v" || name == "f" || name == "t") continue;
            if (name == "is") { sawInline = true; continue; }
        }
        // Start / Empty
        if (name == "row") {
            const std::string r = x.attr("r");
            if (!r.empty()) {
                try { curRow = std::max(0, std::stoi(r) - 1); } catch (...) {}
            }
            nextCol = 0;
        } else if (name == "c") {
            if (inCell) finalizeCell();
            inCell = true;
            cell = XlsxCell{};
            cell.style = static_cast<uint32_t>(x.attrInt("s", 0));
            cellType = x.attr("t", "n");
            const std::string ref = x.attr("r");
            if (!ref.empty()) {
                int row = 0, col = 0;
                if (ParseRef(ref, col, row)) {
                    curRow = row - 1;
                    nextCol = col + 1;
                } else {
                    col = nextCol++;
                }
                cell.col = col;
            } else {
                cell.col = nextCol++;
            }
            cell.row = curRow;
            if (type == FastXml::Type::Empty) {
                finalizeCell();
            }
        } else if (name == "v") {
            inV = true;
            valueText.clear();
        } else if (name == "f") {
            inF = true;
            formulaText.clear();
        } else if (name == "is") {
            sawInline = true;
            isText.clear();
        } else if (name == "t") {
            inT = true;
        }
    }
    if (inCell) finalizeCell();
}

std::shared_ptr<const XlsxSheet::RowBlock> XlsxSheet::EnsureRowBlock(int block) const {
    auto it = rowBlocks_.find(block);
    if (it != rowBlocks_.end()) {
        it->second.stamp = ++cacheStamp_;
        return it->second.block;
    }

    auto parsed = std::make_shared<RowBlock>();
    const int firstRow = block * kRowBlockSize;
    const int lastRow = firstRow + kRowBlockSize;
    auto begin = std::lower_bound(rows_.begin(), rows_.end(), firstRow,
                                  [](const RowSpan& s, int row) { return s.row < row; });
    for (auto r = begin; r != rows_.end() && r->row < lastRow; ++r) {
        if (r->end <= r->begin || r->end > xml_.size()) continue;
        ParseRows(std::string_view(xml_).substr(static_cast<size_t>(r->begin),
                                                static_cast<size_t>(r->end - r->begin)),
                  r->row, parsed->cells);
    }
    std::sort(parsed->cells.begin(), parsed->cells.end());

    while (rowBlocks_.size() >= kMaxCachedRowBlocks) {
        auto victim = rowBlocks_.end();
        for (auto c = rowBlocks_.begin(); c != rowBlocks_.end(); ++c) {
            if (victim == rowBlocks_.end() || c->second.stamp < victim->second.stamp)
                victim = c;
        }
        if (victim == rowBlocks_.end()) break;
        rowBlocks_.erase(victim);
    }
    CachedBlock entry;
    entry.stamp = ++cacheStamp_;
    entry.block = parsed;
    rowBlocks_[block] = entry;
    return parsed;
}

const XlsxCell* XlsxSheet::FindCell(int row, int col) const {
    if (row < 0 || col < 0) return nullptr;
    const auto block = EnsureRowBlock(row / kRowBlockSize);
    XlsxCell key;
    key.row = row;
    key.col = col;
    auto it = std::lower_bound(block->cells.begin(), block->cells.end(), key,
                               [](const XlsxCell& a, const XlsxCell& b) { return a < b; });
    if (it != block->cells.end() && it->row == row && it->col == col) return &*it;
    return nullptr;
}

// ---- geometry helpers ----------------------------------------------------

float XlsxSheet::ColWidth(int col) const {
    if (col < 0) return defaultColW_;
    for (const auto& c : cols_)
        if (col >= c.min && col <= c.max) return c.hidden ? 0.0f : c.points;
    return defaultColW_;
}

float XlsxSheet::RowHeight(int row) const {
    auto it = rowHeights_.find(row);
    return it == rowHeights_.end() ? defaultRowH_ : it->second;
}

bool XlsxSheet::RowHidden(int row) const { return hiddenRows_.count(row) != 0; }
bool XlsxSheet::ColHidden(int col) const { return ColWidth(col) == 0.0f; }

int XlsxSheet::FilterHeaderRow() const {
    if (filterRef_.empty()) return -1;
    const size_t colon = filterRef_.find(':');
    const std::string first = filterRef_.substr(0, colon == std::string::npos ? filterRef_.size() : colon);
    int col = 0, row = 0;
    if (!ParseRef(first, col, row)) return -1;
    return row - 1;
}

bool XlsxSheet::InFilterRange(int row, int col) const {
    if (filterRef_.empty()) return false;
    const size_t colon = filterRef_.find(':');
    const std::string a = filterRef_.substr(0, colon == std::string::npos ? filterRef_.size() : colon);
    const std::string b = colon == std::string::npos ? a : filterRef_.substr(colon + 1);
    int c1 = 0, r1 = 0, c2 = 0, r2 = 0;
    if (!ParseRef(a, c1, r1) || !ParseRef(b, c2, r2)) return false;
    if (c1 > c2) std::swap(c1, c2);
    if (r1 > r2) std::swap(r1, r2);
    return row >= r1 - 1 && row <= r2 - 1 && col >= c1 && col <= c2;
}

const MergeRange* XlsxSheet::MergeFor(int row, int col) const {
    for (const auto& m : merges_)
        if (row >= m.r1 && row <= m.r2 && col >= m.c1 && col <= m.c2) return &m;
    return nullptr;
}

} // namespace xlsx
} // namespace pent
