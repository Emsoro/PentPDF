// PentPdf document abstraction. A backend supplies a rendered page, a text layer
// and an outline; the UI only ever talks to this interface.
#pragma once

#include "Core.h"
#include "Controls.h"
#include "Mvvm.h"

#include <cstdint>
#include <memory>
#include <string>
#include <vector>

namespace pent {

class AnnotationStore;

struct TextSpan {
    int index = -1;
    wui::Rect rect{};      // page coordinates, top-left origin, in PDF points
    std::wstring text;
    // PDF spans are only a text layer (the bitmap already shows the glyphs).
    // EPUB spans carry the paint instructions used by DocumentView::OnPaint.
    float fontSize = 0;
    int weight = 0;
    uint32_t color = 0xFF23273D; // AARRGGBB
    bool paint = false;
    int box = -1; // EPUB: index of the note/sidebar frame this span sits in
    // DOCX character formatting. All fields have neutral defaults, so PDF
    // (text-layer only) and EPUB spans need no changes and keep rendering as
    // before. Empty family means "use the reader's default font".
    std::wstring family;
    bool italic = false;
    bool underline = false;
    bool strike = false;
    uint32_t background = 0; // AARRGGBB highlight / shading, 0 = none
    // > 0: glyphs wrap/overflow only inside this width (page units). Spreadsheet
    // cells use it so text cannot spill over neighbouring cells.
    float clipWidth = 0;
    bool wrapText = false;
    // Spreadsheet: this span belongs to the fixed left panel (row numbers or
    // frozen columns) and is painted in the foreground pass.
    bool gridFrozen = false;
    // Spreadsheet wrapped cells: 0 = left, 1 = center, 2 = right per line.
    int align = 0;
};

// A picture that sits in a reflowable text flow. The bitmap is decoded once and
// shared; `rect` is in page coordinates, like TextSpan::rect.
struct PageImage {
    wui::Rect rect{};
    std::shared_ptr<const wui::Bitmap> bitmap;
};

// A filled/bordered container behind flow text: notes, sidebars, warnings.
struct PageBox {
    wui::Rect rect{};
    uint32_t fill = 0;        // 0 = transparent
    uint32_t border = 0;      // 0 = no border
    float borderWidth = 0;
};

struct Page {
    wui::Bitmap bitmap;
    std::vector<TextSpan> spans;
    std::vector<PageImage> images;
    std::vector<wui::Rect> rules; // 1px table borders / separators
    // Spreadsheet rules owned by the fixed left panel; painted after the
    // scrolling cells so they sit on top of them.
    std::vector<wui::Rect> frontRules;
    std::vector<PageBox> boxes;   // note/sidebar frames, painted under the text
    float w = 0;           // page width in points
    float h = 0;           // page height in points
    bool flow = false;     // true when spans must be painted (EPUB), not bitmap
};

struct Selection {
    int page = 0;          // 1-based
    int start = -1;        // inclusive char index
    int end = -1;          // exclusive char index
    std::vector<wui::Rect> quads;
    std::wstring text;
    // Spreadsheet cell selection. The range is inclusive and uses 0-based
    // sheet row/column indices; `gridPinned` means the cells are in the
    // frozen header overlay rather than the scrolling page body.
    bool grid = false;
    bool gridPinned = false;
    int gridRow1 = -1;
    int gridCol1 = -1;
    int gridRow2 = -1;
    int gridCol2 = -1;
    bool Empty() const { return page <= 0 || start < 0 || end <= start; }
    void Clear() {
        page = 0;
        start = end = -1;
        quads.clear();
        text.clear();
        grid = gridPinned = false;
        gridRow1 = gridCol1 = gridRow2 = gridCol2 = -1;
    }
};

struct SearchHit {
    int page = 0;
    int start = -1;        // inclusive char index
    int end = -1;          // exclusive
    int sheet = 0;         // XLSX: 0-based active sheet index
};

struct SearchMark {
    int index = -1;        // index into Book::searchHits
    int page = 0;
    std::vector<wui::Rect> quads;
};

// A reading position inside a reflowable document: the character offset within
// a chapter. Reflowable layouts are rebuilt whenever the viewport or the type
// size changes, so page numbers alone cannot survive a resize; this anchor can.
struct TextAnchor {
    int chapter = -1; // reflow chapter index; < 0 means "no anchor"
    int offset = 0;   // character offset inside that chapter's text
};

// Observable tree node for the left TOC. `Target` is the 1-based page/chapter.
class OutlineNode final : public wui::ObservableObject, public wui::ITreeItem {
public:
    explicit OutlineNode(std::wstring title, int target = -1) : target(target) {
        Title.Set(std::move(title));
        Make("Title", Title);
        Make("IsExpanded", IsExpanded);
    }

    void Add(std::shared_ptr<OutlineNode> child) { children_.push_back(std::move(child)); }
    std::vector<std::shared_ptr<OutlineNode>>& Children() { return children_; }

    std::wstring TreeTitle() const override {
        return TargetLabel().empty() ? Title.Get() : Title.Get() + L"  " + TargetLabel();
    }

    std::wstring TargetLabel() const {
        return target > 0 ? std::to_wstring(target) : std::wstring();
    }
    std::vector<std::shared_ptr<wui::ITreeItem>> TreeChildren() const override {
        std::vector<std::shared_ptr<wui::ITreeItem>> out;
        out.reserve(children_.size());
        for (const auto& c : children_) out.push_back(c);
        return out;
    }
    bool TreeExpanded() const override { return IsExpanded.Get(); }
    void SetTreeExpanded(bool expanded) override { IsExpanded.Set(expanded); }

    wui::ObservableProperty<std::wstring> Title{"Title"};
    wui::ObservableProperty<bool> IsExpanded{"IsExpanded", false};
    int target = -1;
    // Reflowable documents keep the chapter this entry points at, so `target`
    // can be recomputed after every re-pagination instead of going stale.
    int chapter = -1;

private:
    std::vector<std::shared_ptr<OutlineNode>> children_;
};

class IDocument {
public:
    virtual ~IDocument() = default;
    virtual bool Open(const std::wstring& path, std::wstring& error) = 0;
    virtual void Close() = 0;
    virtual const std::wstring& Path() const = 0;
    virtual std::wstring Format() const = 0; // "pdf" | "epub" | "docx" | "xlsx"
    // True when "pages" are slices of a text flow laid out against the viewport
    // (EPUB/MOBI) rather than fixed-size pages from the file (PDF). For a
    // reflowable document the view's zoom is a type size, not a page scale.
    virtual bool Reflowable() const { return false; }
    // A spreadsheet backend renders a virtual grid: pages stack vertically but
    // the view also exposes a horizontal scrollbar and passes the offset back
    // through SetGridOffset. Other backends keep the defaults.
    virtual bool IsGrid() const { return false; }
    virtual void SetGridOffset(float, float) {}
    virtual float GridWidth(float) const { return 0; }
    // Used by the view before laying out a reflowable document: rebuild the flow
    // for this content area (DIP) and type scale (1.0 = the reader's 100%).
    virtual void SetViewport(float, float, float) {}
    // Background work (for example a large XLSX index) can change the visible
    // document while the UI is idle. The frame loop polls this on the UI thread
    // and returns true when page count/content changed and a refresh is needed.
    virtual bool PollBackground() { return false; }
    virtual TextAnchor AnchorAtPage(int) const { return {}; }
    virtual int PageAtAnchor(const TextAnchor&) const { return -1; }
    virtual int PageCount() const = 0;
    virtual wui::Size PageSize(int page, float scale) const = 0;
    virtual std::vector<std::shared_ptr<OutlineNode>> Outline() const = 0;
    // page is 1-based; `scale` = DIP per PDF point, `deviceScale` = dpi/96 for crisp bitmaps.
    // Returns a cached shared pointer: painting a page must not copy its bitmap.
    virtual std::shared_ptr<Page> RenderPage(int page, float scale, float deviceScale) = 0;
    virtual int HitTestChar(int page, const wui::Point& pagePoint) = 0;
    virtual std::vector<wui::Rect> QuadsForRange(int page, int start, int end) = 0;
    virtual std::wstring TextForRange(int page, int start, int end) = 0;
    virtual std::vector<SearchHit> SearchAll(const std::wstring& needle) = 0;

    // Optional spreadsheet grid interaction hooks. Backends that are not grids
    // keep these defaults; XlsxDocument implements the interactive parts.
    virtual int GridColumnHeaderAt(int, const wui::Point&) const { return -1; }
    virtual int GridRowHeaderAt(int, const wui::Point&) const { return -1; }
    virtual int GridFilterArrowAt(int, const wui::Point&) const { return -1; }
    virtual float GridChromeHeight() const { return 0.0f; }
    virtual float GridFrozenWidth() const { return 0.0f; }
    virtual float GridColumnWidth(int) const { return 0.0f; }
    virtual int GridColumnBoundaryAt(int, const wui::Point&) const { return -1; }
    virtual bool SetGridColumnWidth(int, float) { return false; }
    virtual float GridRowHeight(int) const { return 0.0f; }
    virtual int GridRowBoundaryAt(int, const wui::Point&) const { return -1; }
    virtual bool SetGridRowHeight(int, float) { return false; }
    virtual bool AutoFitGridColumn(int) { return false; }
    virtual bool GridCellAt(int, const wui::Point&, int&, int&) const { return false; }
    virtual std::vector<wui::Rect> GridSelectionRects(int, int, int, int, int) const { return {}; }
    virtual std::wstring GridSelectionText(int, int, int, int, int) const { return {}; }
    virtual bool SetGridFrozenRows(int) { return false; }
    virtual bool SetGridFrozenColumns(int) { return false; }
    virtual bool SetGridFilter(int, const std::wstring&) { return false; }
    virtual bool ClearGridFilter() { return false; }
    virtual int GridFilterColumn() const { return -1; }
    virtual std::wstring GridFilterValue() const { return {}; }
    virtual std::vector<std::wstring> GridColumnFilterValues(int, size_t) const { return {}; }
};

// The RefObject handed to bindings. One book = document + its annotations + the
// current selection, so all three stay in step when a tab/view switches.
class Book final : public wui::RefObject {
public:
    std::shared_ptr<IDocument> doc;
    std::shared_ptr<AnnotationStore> annotations;
    Selection selection;
    std::vector<SearchHit> searchHits;
    std::vector<SearchMark> searchMarks;
    int activeSearchHit = -1;

    // Active annotation styles, shared by the toolbar (ViewModel) and the view
    // (live ink preview). Colours are 0xAARRGGBB.
    uint32_t highlightColor = 0xFFFFD54F;
    int highlightShape = 0; // 0 = marker block, 1 = underline, 2 = strike-through
    uint32_t noteColor = 0xFF7EC8FF;
    int noteShape = 0;      // 0 = sticky square, 1 = circle
    uint32_t inkColor = 0xFF2563EB;
    int inkWidth = 1;       // 0 = fine, 1 = medium, 2 = bold
    int inkTip = 0;         // 0 = round, 1 = square
};

inline std::shared_ptr<Book> AsBook(const wui::RefPtr& ref) {
    return std::dynamic_pointer_cast<Book>(ref);
}

} // namespace pent
