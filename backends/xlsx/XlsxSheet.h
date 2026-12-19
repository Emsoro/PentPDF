// One worksheet: compact row index plus the sparse metadata needed to lay out a
// virtual grid (column widths, row heights, merges, freeze, filter, conditional
// formatting). The sheet XML is never kept as a DOM: an index pass records the
// byte range of each <row>, and cell values are parsed on demand in row blocks
// that live in a small LRU cache.
#pragma once

#include "XlsxCell.h"
#include "XlsxPackage.h"
#include "XlsxStyles.h"
#include "XlsxXml.h"

#include <cstdint>
#include <cstddef>
#include <map>
#include <memory>
#include <set>
#include <string>
#include <string_view>
#include <unordered_map>
#include <utility>
#include <vector>

namespace pent {
namespace xlsx {

struct ColDef {
    int min = 0;
    int max = 0;
    float points = 0;
    bool hidden = false;
};

struct MergeRange {
    int r1 = 0, c1 = 0, r2 = 0, c2 = 0;
};

struct FreezePane {
    int xSplit = 0;
    int ySplit = 0;
    std::string topLeftCell;
};

struct CondRule {
    std::string type;
    std::string op;
    std::string formula;
    std::string text;
    int dxfId = -1;
    int priority = 0;
    bool stopIfTrue = false;
    std::vector<std::pair<int, int>> ranges; // (first cell, last cell) as row*16384+col
    // colorScale: cfvo types/values and the matching gradient colours.
    std::vector<std::string> cfvoTypes;
    std::vector<double> cfvoValues;
    std::vector<uint32_t> colors;
};

class XlsxSheet {
public:
    XlsxSheet();
    ~XlsxSheet();
    XlsxSheet(const XlsxSheet&) = delete;
    XlsxSheet& operator=(const XlsxSheet&) = delete;

    bool Load(XlsxPackage& pkg, const SheetInfo& info, std::wstring& error);
    void Close();

    int MaxRow() const { return maxRow_; } // 0-based, inclusive count of rows
    int MaxCol() const { return maxCol_; }
    float DefaultRowHeight() const { return defaultRowH_; }
    float DefaultColWidth() const { return defaultColW_; }

    float ColWidth(int col) const;         // points
    float RowHeight(int row) const;        // points
    bool RowHidden(int row) const;
    bool ColHidden(int col) const;

    const XlsxCell* FindCell(int row, int col) const;
    const std::vector<MergeRange>& Merges() const { return merges_; }
    const MergeRange* MergeFor(int row, int col) const;

    const FreezePane& Freeze() const { return freeze_; }
    bool HasAutoFilter() const { return hasFilter_; }
    const std::string& FilterRef() const { return filterRef_; }
    int FilterHeaderRow() const; // 0-based
    bool InFilterRange(int row, int col) const;
    const std::vector<CondRule>& CondRules() const { return condRules_; }
    const std::vector<XlsxCellStyle>& Dxfs() const { return dxfs_; }
    const std::wstring& Name() const { return name_; }

    // Incremented whenever metadata or the row index changes. The document
    // compares this to decide whether virtual pages must be rebuilt.
    uint64_t Revision() const { return revision_; }
    // Number of row blocks currently cached (selftest/diagnostic helper).
    size_t CachedRowBlockCount() const { return rowBlocks_.size(); }

private:
    struct RowSpan {
        int row = 0;
        uint64_t begin = 0; // offset of '<row'
        uint64_t end = 0;   // just past '</row>' or the self-closing tag
    };
    struct RowBlock {
        std::vector<XlsxCell> cells; // sorted by row, column
    };
    struct CachedBlock {
        uint64_t stamp = 0;
        std::shared_ptr<const RowBlock> block;
    };

    void LoadDxfs(XlsxPackage& pkg, const std::string& part);
    void ParseIndex(std::string_view xml);
    void ParseRows(std::string_view xml, int fallbackRow,
                   std::vector<XlsxCell>& out) const;
    std::shared_ptr<const RowBlock> EnsureRowBlock(int block) const;
    int ColFromRef(const std::string& ref, int& row) const;

    std::wstring name_;
    std::string xml_;
    const std::vector<std::string>* shared_ = nullptr;
    std::vector<RowSpan> rows_;
    mutable std::unordered_map<int, CachedBlock> rowBlocks_;
    mutable uint64_t cacheStamp_ = 0;

    std::vector<ColDef> cols_;
    std::map<int, float> rowHeights_;
    std::set<int> hiddenRows_;
    std::vector<MergeRange> merges_;
    std::vector<CondRule> condRules_;
    std::vector<XlsxCellStyle> dxfs_;
    FreezePane freeze_;
    bool hasFilter_ = false;
    std::string filterRef_;
    int maxRow_ = 0;
    int maxCol_ = 0;
    float defaultRowH_ = 15.0f;
    float defaultColW_ = 48.0f;
    uint64_t revision_ = 0;
};

} // namespace xlsx
} // namespace pent
