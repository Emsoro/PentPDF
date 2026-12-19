#include "XlsxSheet.h"

#include <windows.h>

#include <algorithm>
#include <cstdlib>
#include <sstream>

namespace pent {
namespace xlsx {
namespace {

int LetterValue(char c) {
    if (c >= 'a') c = static_cast<char>(c - 'a' + 'A');
    return c >= 'A' && c <= 'Z' ? c - 'A' + 1 : 0;
}

// Parses a cell reference like "$AA$12" into a 0-based column and 1-based row.
bool ParseRef(const std::string& ref, int& col, int& row) {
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

std::wstring Utf8ToWide(const std::string& s) {
    if (s.empty()) return {};
    const int n = MultiByteToWideChar(65001, 0, s.c_str(), static_cast<int>(s.size()), nullptr, 0);
    std::wstring w(static_cast<size_t>(n), L'\0');
    if (n > 0) MultiByteToWideChar(65001, 0, s.c_str(), static_cast<int>(s.size()), w.data(), n);
    return w;
}

void CollectText(const pugi::xml_node& node, std::string& out) {
    if (!node) return;
    if (NodeIs(node, "t")) { out += node.text().get(); return; }
    for (pugi::xml_node c = node.first_child(); c; c = c.next_sibling()) CollectText(c, out);
}

} // namespace

int XlsxSheet::ColFromRef(const std::string& ref, int& row) const {
    int col = 0;
    ParseRef(ref, col, row);
    return col;
}

void XlsxSheet::Close() {
    cells_.clear(); shared_.clear(); cols_.clear(); merges_.clear();
    condRules_.clear(); dxfs_.clear(); name_.clear();
    freeze_ = FreezePane{};
    hasFilter_ = false; filterRef_.clear();
    maxRow_ = maxCol_ = 0;
    defaultRowH_ = 15.0f; defaultColW_ = 48.0f;
}

bool XlsxSheet::Load(XlsxPackage& pkg, const SheetInfo& info, std::wstring& error) {
    Close();
    name_ = info.name;
    if (!pkg.Has(info.part)) { error = L"Worksheet part is missing"; return false; }

    const std::string ssPart = pkg.SharedStringsPart();
    if (pkg.Has(ssPart)) LoadSharedStrings(pkg, ssPart);
    LoadDxfs(pkg, pkg.StylesPart());

    std::string xml;
    if (!pkg.Read(info.part, xml, error)) return false;
    ParseWorksheet(xml);
    return true;
}

void XlsxSheet::LoadSharedStrings(XlsxPackage& pkg, const std::string& part) {
    pugi::xml_node root = pkg.Xml(part);
    for (pugi::xml_node si = root.first_child(); si; si = si.next_sibling()) {
        if (!NodeIs(si, "si")) continue;
        std::string text;
        CollectText(si, text);
        shared_.push_back(std::move(text));
    }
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
                    const uint32_t v = static_cast<uint32_t>(std::stoul(rgb, nullptr, 16));
                    s.color = rgb.size() == 8 ? v : (0xFF000000u | v);
                }
            }
        }
        if (pugi::xml_node pf = Child(Child(d, "fill"), "patternFill")) {
            if (pugi::xml_node fg = Child(pf, "fgColor")) {
                const std::string rgb = Attr(fg, "rgb");
                if (!rgb.empty()) {
                    const uint32_t v = static_cast<uint32_t>(std::stoul(rgb, nullptr, 16));
                    s.fill = rgb.size() == 8 ? v : (0xFF000000u | v);
                }
            }
        }
        dxfs_.push_back(std::move(s));
    }
}

void XlsxSheet::ParseWorksheet(std::string& xml) {
    FastXml x(std::move(xml));
    bool inRow = false, inCell = false, inV = false, inF = false, inIs = false, inT = false;
    bool inCols = false;
    int curRow = 0, nextCol = 0;
    XlsxCell cell;
    std::string valueText, formulaText, isText;
    std::string cfSqref;
    CondRule* activeRule = nullptr; // points into condRules_; one rule is open at a time
    bool inColorScale = false;
    bool inRuleFormula = false;

    auto finalizeCell = [&]() {
        if (!inCell) return;
        cell.row = curRow;
        const std::string t = [&] {
            // type was stashed in `formula` temporarily when the <c> was opened.
            std::string v = cell.formula;
            cell.formula.clear();
            return v;
        }();
        cell.text.clear();
        cell.number = 0;
        cell.hasCachedValue = !valueText.empty();
        if (t == "s") {
            cell.type = CellType::Shared;
            try {
                cell.stringIndex = std::stoi(valueText);
                if (cell.stringIndex >= 0 && cell.stringIndex < static_cast<int>(shared_.size()))
                    cell.text = shared_[static_cast<size_t>(cell.stringIndex)];
            } catch (...) { cell.stringIndex = -1; }
        } else if (t == "b") {
            cell.type = CellType::FormulaStr;
            cell.text = valueText == "1" ? "TRUE" : "FALSE";
        } else if (t == "e") {
            cell.type = CellType::Error;
            cell.text = valueText;
        } else if (t == "inlineStr" || inIs) {
            cell.type = CellType::InlineStr;
            cell.text = isText;
        } else if (t == "str" || t == "d") {
            cell.type = CellType::FormulaStr;
            cell.text = valueText;
        } else {
            cell.type = CellType::Number;
            try { cell.number = std::stod(valueText); } catch (...) { cell.number = 0; }
        }
        if (!formulaText.empty()) cell.formula = formulaText;
        cells_.push_back(std::move(cell));
        cell = XlsxCell{};
        valueText.clear(); formulaText.clear(); isText.clear();
        inCell = false;
    };

    while (x.Next()) {
        const auto type = x.type();
        const std::string& name = x.name();
        if (type == FastXml::Type::Text) {
            if (inV) valueText += x.value();
            else if (inF) formulaText += x.value();
            else if (inT) isText += x.value();
            else if (inRuleFormula && activeRule) activeRule->formula += x.value();
            continue;
        }
        if (type == FastXml::Type::End) {
            if (name == "v") inV = false;
            else if (name == "f") inF = false;
            else if (name == "t") inT = false;
            else if (name == "is") { inIs = false; }
            else if (name == "c") finalizeCell();
            else if (name == "row") inRow = false;
            else if (name == "cols") inCols = false;
            else if (name == "formula") inRuleFormula = false;
            else if (name == "colorScale") inColorScale = false;
            else if (name == "cfRule") activeRule = nullptr;
            continue;
        }
        // Self-closing text/element tags must not leave a parser flag open.
        if (type == FastXml::Type::Empty) {
            if (name == "c") { if (inCell) finalizeCell(); continue; }
            if (name == "v" || name == "f") continue;
            if (name == "is") { inIs = false; continue; }
            if (name == "t") continue;
        }
        // Start / Empty
        if (name == "dimension") {
            const std::string ref = x.attr("ref");
            const size_t colon = ref.find(':');
            if (colon != std::string::npos) {
                int c = 0, r = 0;
                if (ParseRef(ref.substr(colon + 1), c, r)) {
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
            cw.min = x.attrInt("min", 1) - 1;
            cw.max = x.attrInt("max", cw.min + 1) - 1;
            const std::string w = x.attr("width");
            if (!w.empty()) { try { cw.points = (static_cast<float>(std::stod(w)) * 7.0f + 5.0f) * 0.75f; } catch (...) {} }
            else cw.points = defaultColW_;
            cw.hidden = x.attr("hidden") == "1" || x.attr("hidden") == "true";
            cols_.push_back(cw);
            maxCol_ = std::max(maxCol_, cw.max + 1);
        } else if (name == "row") {
            curRow = x.attrInt("r", curRow + 1) - 1;
            nextCol = 0;
            inRow = true;
            const std::string ht = x.attr("ht");
            if (!ht.empty()) {
                try { rowHeights_[curRow] = static_cast<float>(std::stod(ht)); } catch (...) {}
            }
            if (x.attr("hidden") == "1" || x.attr("hidden") == "true") hiddenRows_.insert(curRow);
            maxRow_ = std::max(maxRow_, curRow + 1);
        } else if (name == "c") {
            if (inCell) finalizeCell();
            inCell = true;
            cell = XlsxCell{};
            cell.style = static_cast<uint32_t>(x.attrInt("s", 0));
            const std::string type = x.attr("t", "n");
            cell.formula = type; // stash until finalize
            const std::string ref = x.attr("r");
            if (!ref.empty()) {
                int row = 0, col = 0;
                if (ParseRef(ref, col, row)) { curRow = row - 1; nextCol = col + 1; }
                else { col = nextCol++; }
                cell.col = col;
            } else {
                cell.col = nextCol++;
            }
            cell.row = curRow;
            maxCol_ = std::max(maxCol_, cell.col + 1);
            maxRow_ = std::max(maxRow_, curRow + 1);
        } else if (name == "v") {
            inV = true; valueText.clear();
        } else if (name == "f") {
            inF = true; formulaText.clear();
        } else if (name == "is") {
            inIs = true; isText.clear();
        } else if (name == "t" && inIs) {
            inT = true;
        } else if (name == "mergeCell") {
            const std::string ref = x.attr("ref");
            const size_t colon = ref.find(':');
            int c1 = 0, r1 = 0, c2 = 0, r2 = 0;
            if (ParseRef(ref.substr(0, colon == std::string::npos ? ref.size() : colon), c1, r1)) {
                if (colon == std::string::npos) { c2 = c1; r2 = r1; }
                else ParseRef(ref.substr(colon + 1), c2, r2);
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
            rule.stopIfTrue = x.attr("stopIfTrue") == "1" || x.attr("stopIfTrue") == "true";
            if (!cfSqref.empty())
                for (const auto& r : SplitSpace(cfSqref)) ExpandRange(r, rule.ranges);
            condRules_.push_back(std::move(rule));
            activeRule = &condRules_.back();
            if (type == FastXml::Type::Empty) activeRule = nullptr;
        } else if (name == "formula" && activeRule) {
            inRuleFormula = true;
        } else if (name == "colorScale" && activeRule) {
            inColorScale = true;
        } else if (name == "cfvo" && activeRule) {
            activeRule->cfvoTypes.push_back(x.attr("type"));
            double v = 0;
            try { v = std::stod(x.attr("val")); } catch (...) {}
            activeRule->cfvoValues.push_back(v);
        } else if (name == "color" && activeRule && inColorScale) {
            const std::string rgb = x.attr("rgb");
            uint32_t c = 0;
            if (!rgb.empty()) {
                try { c = static_cast<uint32_t>(std::stoul(rgb, nullptr, 16)); } catch (...) {}
                if (rgb.size() != 8) c |= 0xFF000000u;
            }
            activeRule->colors.push_back(c);
        }
    }
    if (inCell) finalizeCell();
    std::sort(cells_.begin(), cells_.end());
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

std::pair<size_t, size_t> XlsxSheet::RowRange(int row) const {
    XlsxCell key;
    key.row = row;
    const auto begin = std::lower_bound(cells_.begin(), cells_.end(), key);
    key.row = row + 1;
    const auto end = std::lower_bound(begin, cells_.end(), key);
    return {static_cast<size_t>(begin - cells_.begin()), static_cast<size_t>(end - cells_.begin())};
}

const XlsxCell* XlsxSheet::FindCell(int row, int col) const {
    const auto range = RowRange(row);
    for (size_t i = range.first; i < range.second; ++i)
        if (cells_[i].col == col) return &cells_[i];
    return nullptr;
}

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
