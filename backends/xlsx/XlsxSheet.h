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

#include <atomic>
#include <condition_variable>
#include <cstdint>
#include <cstddef>
#include <functional>
#include <map>
#include <memory>
#include <mutex>
#include <set>
#include <string>
#include <string_view>
#include <thread>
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
    std::vector<std::pair<int64_t, int64_t>> ranges; // (first, last) as row*16384+col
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

    // Large worksheets are streamed to a temporary file and indexed by a
    // worker thread. The document calls ConsumePendingIndex() when the worker
    // finishes; the swap therefore happens only on the UI thread.
    bool ConsumePendingIndex();
    bool IsIndexing() const { return !indexDone_.load(); }
    bool IndexFailed() const { return indexFailed_.load(); }
    bool UsedBackgroundIndex() const { return background_; }
    // Visits every materialized cell (hidden rows included); used by the
    // cross-sheet search index without forcing a full render of each page.
    void ForEachCell(const std::function<void(const XlsxCell&)>& visit) const;

    int MaxRow() const { return maxRow_; } // 0-based, inclusive count of rows
    int MaxCol() const { return maxCol_; }
    float DefaultRowHeight() const { return defaultRowH_; }
    float DefaultColWidth() const { return defaultColW_; }

    float ColWidth(int col) const;         // points
    void SetColumnWidth(int col, float width);
    float RowHeight(int row) const;        // points
    void SetRowHeight(int row, float height);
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
    // In-memory view state (never written back to the workbook).
    void SetFilter(int col, const std::wstring& value);
    void ClearFilter();
    int FilterColumn() const { return filterColumn_; }
    const std::wstring& FilterValue() const { return filterValue_; }
    void SetFrozenRows(int rows);
    void SetFrozenColumns(int cols);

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
    struct IndexState {
        std::vector<RowSpan> rows;
        std::vector<ColDef> cols;
        std::map<int, float> rowHeights;
        std::set<int> hiddenRows;
        std::vector<MergeRange> merges;
        std::vector<CondRule> condRules;
        FreezePane freeze;
        bool hasFilter = false;
        std::string filterRef;
        int maxRow = 0;
        int maxCol = 0;
        float defaultRowH = 15.0f * kXlsxPointToDip;
        float defaultColW = 48.0f * kXlsxPointToDip;
    };

    void LoadDxfs(XlsxPackage& pkg, const std::string& part);
    void ParseIndex(std::string_view xml, IndexState& out, bool complete) const;
    void AppendRowSpans(std::string_view xml, uint64_t baseOffset, IndexState& out) const;
    void ParseTailMetadata(std::string_view xml, IndexState& out) const;
    void ApplyIndex(IndexState&& state);
    void IndexWorker(XlsxPackage* pkg, std::string part);
    bool ReadXmlRange(uint64_t begin, uint64_t end, std::string& out) const;
    void ParseRows(std::string_view xml, int fallbackRow,
                   std::vector<XlsxCell>& out) const;
    std::shared_ptr<const RowBlock> EnsureRowBlock(int block) const;
    int ColFromRef(const std::string& ref, int& row) const;

    std::wstring name_;
    std::string xml_;
    std::wstring tempPath_;
    void* fileWrite_ = nullptr;
    void* fileRead_ = nullptr;
    void* mappedHandle_ = nullptr;
    const char* mappedData_ = nullptr;
    uint64_t mappedSize_ = 0;
    uint64_t xmlSize_ = 0;
    const std::vector<std::string>* shared_ = nullptr;
    std::vector<RowSpan> rows_;
    mutable std::unordered_map<int, CachedBlock> rowBlocks_;
    mutable uint64_t cacheStamp_ = 0;

    std::vector<ColDef> cols_;
    std::map<int, float> colWidthOverrides_;
    std::map<int, float> rowHeights_;
    std::map<int, float> rowHeightOverrides_;
    std::set<int> hiddenRows_;
    std::vector<MergeRange> merges_;
    std::vector<CondRule> condRules_;
    std::vector<XlsxCellStyle> dxfs_;
    FreezePane freeze_;
    bool hasFilter_ = false;
    std::string filterRef_;
    int filterColumn_ = -1;
    std::wstring filterValue_;
    bool freezeRowsUser_ = false;
    bool freezeColsUser_ = false;
    int maxRow_ = 0;
    int maxCol_ = 0;
    float defaultRowH_ = 15.0f * kXlsxPointToDip;
    float defaultColW_ = 48.0f * kXlsxPointToDip;
    uint64_t revision_ = 0;

    bool background_ = false;
    std::thread worker_;
    std::atomic<bool> cancel_{false};
    std::atomic<bool> indexDone_{true};
    std::atomic<bool> indexFailed_{false};
    mutable std::mutex stateMutex_;
    std::condition_variable stateCv_;
    bool initialReady_ = false;
    std::unique_ptr<IndexState> pending_;
};

} // namespace xlsx
} // namespace pent
