// XLSX backend: reads an OOXML workbook and maps the active sheet to a set of
// virtual pages (a grid sliced into viewport-sized row bands). Only the cells
// inside the requested band and the horizontal window are materialised, so a
// sheet with a million declared rows opens on the first visible band.
#pragma once

#include "Document.h"
#include "XlsxPackage.h"
#include "XlsxSheet.h"
#include "XlsxStyles.h"

#include <cstdint>
#include <memory>
#include <string>
#include <vector>

namespace pent {

// Convenience aliases so the implementation can use short type names.
using xlsx::XlsxCell;
using xlsx::XlsxCellStyle;
using xlsx::XlsxSheet;

class XlsxDocument final : public IDocument {
public:
    ~XlsxDocument() override { Close(); }

    bool Open(const std::wstring& path, std::wstring& error) override;
    void Close() override;
    const std::wstring& Path() const override { return path_; }
    std::wstring Format() const override { return L"xlsx"; }
    bool Reflowable() const override { return true; }
    bool IsGrid() const override { return true; }

    void SetViewport(float w, float h, float) override;
    void SetGridOffset(float x, float scale) override;
    float GridWidth(float scale) const override;
    TextAnchor AnchorAtPage(int page) const override;
    int PageAtAnchor(const TextAnchor& anchor) const override;
    int PageCount() const override;
    wui::Size PageSize(int page, float scale) const override;
    std::vector<std::shared_ptr<OutlineNode>> Outline() const override;
    std::shared_ptr<Page> RenderPage(int page, float scale, float deviceScale) override;
    int HitTestChar(int page, const wui::Point& pagePoint) override;
    std::vector<wui::Rect> QuadsForRange(int page, int start, int end) override;
    std::wstring TextForRange(int page, int start, int end) override;
    std::vector<SearchHit> SearchAll(const std::wstring& needle) override;

    // Sheet switching used by the outline click handler.
    bool SetActiveSheet(int index);
    bool SetActiveSheetByName(const std::wstring& name);
    int ActiveSheet() const { return active_; }
    int SheetCount() const { return static_cast<int>(sheets_.size()); }
    bool HasFreeze() const;
    bool HasFilter() const;
    bool HasConditional() const;
    bool HasMerge() const;
    // 0-based sheet row -> virtual page, honouring frozen rows.
    int PageForRow(int row) const;
    int FrozenRows() const { return frozenRows_; }
    int FrozenCols() const { return frozenCols_; }

private:
    xlsx::XlsxSheet* Sheet();
    const xlsx::XlsxSheet* Sheet() const;
    bool EnsureSheet(int index);
    void RebuildVisibleRows();
    void ApplyConditional(const xlsx::XlsxSheet& sheet, xlsx::XlsxCellStyle& style,
                          const xlsx::XlsxCell* cell, int row, int col) const;
    float Measure(const std::wstring& text, float size, int weight,
                  const std::wstring& family, bool italic) const;

    std::wstring path_;
    xlsx::XlsxPackage pkg_;
    xlsx::XlsxStyles styles_;
    std::vector<xlsx::SheetInfo> sheets_;
    std::vector<std::unique_ptr<xlsx::XlsxSheet>> sheetCache_;
    std::vector<std::shared_ptr<OutlineNode>> outline_;
    int active_ = 0;

    std::vector<int> visibleRows_; // sheet row index for each virtual row
    std::vector<std::shared_ptr<Page>> pageCache_;
    std::vector<std::wstring> pageText_;
    float viewportW_ = 680.0f;
    float viewportH_ = 960.0f;
    float rowHeight_ = 15.0f;
    int rowsPerPage_ = 64;
    int rowsPerBand_ = 64;      // scrollable rows per page, excluding frozen rows
    int frozenRows_ = 0;
    int frozenCols_ = 0;
    float gridX_ = 0.0f; // horizontal scroll position, in page points
};

} // namespace pent
