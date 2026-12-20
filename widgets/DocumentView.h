// The single document view used by PDF / EPUB / DOCX / MOBI. Owns zoom, scroll,
// selection and annotation painting; backends only supply Page data.
#pragma once

#include "Document.h"
#include "Overlay.h"
#include "Widget.h"

#include <memory>
#include <vector>

namespace pent {

class DocumentView final : public wui::Widget {
public:
    DocumentView();

    wui::Size Measure(const wui::Size& available) override;
    void Arrange(const wui::Rect& finalRect) override;
    void OnPaint(wui::PaintCtx& ctx, const wui::ThemePalette& palette) override;

    void OnPointerDown(const wui::Point& local) override;
    void OnPointerMove(const wui::Point& local) override;
    void OnPointerUp(const wui::Point& local) override;
    wui::PointerCursor Cursor() const override;
    wui::PointerCursor CursorAt(const wui::Point& local) const override;
    bool OnPointerWheel(float deltaLines) override;
    bool OnContextMenuRequest(const wui::Point& local) override;
    bool OnKeyDown(int vk, int modifiers) override;
    bool Focusable() const override { return true; }

    void OnSlotChanged(int slot, const wui::Value& value) override;

private:
    struct PageBox {
        int page = 0;
        wui::Rect rect{}; // unscrolled content coordinates (DIP)
        bool chrome = false; // pinned spreadsheet header/frozen overlay
    };

    void Layout();
    float MaxScroll() const;
    void ClampScroll();
    void ClampScrollX();
    void PublishScroll();
    void PublishSelection();
    void PublishPage(int page);
    void SetPage(int page);
    void SetZoom(float zoom);
    float FitWidthZoom() const;
    float FitPageZoom() const;
    bool IsFlowDoc() const;
    bool IsGridDoc() const;
    float MaxScrollX() const;
    void ApplyGridOffset();
    wui::Rect HScrollbarTrack() const;
    float HScrollbarThumbWidth() const;
    float HScrollbarThumbLeft() const;
    // Page-space to screen-space factor. A reflowable document already lays out
    // in DIP at the requested type size, so its pages are never scaled.
    float ViewScale() const;
    // Content area a reflowable document should lay out against (DIP).
    void FlowViewport(float& w, float& h) const;
    // Re-runs the flow layout when the viewport or type scale changed and keeps
    // the current reading position through the new pagination.
    void SyncViewport();
    void ApplyZoom(float zoom);
    void ScrollToPage(int page);
    void ScrollBy(float delta);
    void UpdatePageFromScroll();
    int PageStep() const;
    wui::Rect ScrollbarTrack() const;
    // Single / two-page modes keep the whole sheet fitted, so there is no
    // content overflow to scroll. They still show the right scrollbar as a
    // document-wide page progress control that can be dragged to any page.
    bool ShowPageProgress() const;
    void SetPageFromProgress(float t);
    float ScrollbarThumbHeight() const;
    float ScrollbarThumbTop() const;
    void UpdateSelection(const PageBox& box, int anchor, int caret);
    void CommitInk();
    const PageBox* BoxFor(int page) const;
    const PageBox* ChromeBox() const;
    std::shared_ptr<Book> CurrentBook() const;
    float Zoom() const;
    int Mode() const;
    int Tool() const;
    wui::Point ToPagePoint(const wui::Point& local, const PageBox& box) const;
    void ShowMenuAt(const wui::Point& local, std::vector<wui::PopupMenuItem> items);
    void ShowFilterMenu(const wui::Point& local, int col);
    void ShowHeaderMenu(const wui::Point& local, bool column, int index);
    void RefreshGrid(bool resetPage);
    void RefreshGridColumns();
    void UpdateGridSelection(const PageBox& box, int anchorRow, int anchorCol,
                             int row, int col, bool pinned);

    int slotBackground_ = -1;
    int slotBook_ = -1;
    int slotPage_ = -1;
    int slotZoom_ = -1;
    int slotScroll_ = -1;
    int slotMode_ = -1;
    int slotTool_ = -1;
    int slotSelText_ = -1;
    int slotSelSeq_ = -1;
    int slotSearchSeq_ = -1;
    int slotAnnotChanged_ = -1;

    int page_ = 1;
    float zoom_ = 1.0f;
    float scroll_ = 0.0f;
    float scrollX_ = 0.0f;
    bool hscrollDragging_ = false;
    float hscrollGrab_ = 0.0f;
    bool pendingFitWidth_ = false;
    bool pendingFitPage_ = false;
    float fittedWidth_ = 0.0f;  // view size the last automatic fit used
    float fittedHeight_ = 0.0f;
    int publishedSeq_ = 0;

    bool dragging_ = false;
    bool gridDragging_ = false;
    bool gridDragPinned_ = false;
    int gridAnchorRow_ = -1;
    int gridAnchorCol_ = -1;
    bool panning_ = false;
    bool scrollbarDragging_ = false;
    float scrollbarGrab_ = 0.0f;
    int dragPage_ = 0;
    int dragAnchor_ = -1;
    int dragCaret_ = -1;
    int colResize_ = -1;
    float colResizeStartX_ = 0.0f;
    float colResizeStartWidth_ = 0.0f;
    int rowResize_ = -1;
    float rowResizeStartY_ = 0.0f;
    float rowResizeStartHeight_ = 0.0f;
    wui::Point lastPointer_{0, 0};
    bool writing_ = false;
    bool inkActive_ = false;                 // a freehand stroke is being drawn
    int inkPage_ = 0;                        // page the live stroke belongs to
    std::vector<wui::Point> inkPoints_;      // live stroke, page points
    std::vector<PageBox> boxes_;
    float contentH_ = 0;
    // Cached inputs of the last full Layout(). Scrolling only translates the
    // page boxes; rebuilding 30k+ boxes (and re-measuring every page) on every
    // scroll frame made large spreadsheets crawl.
    bool layoutValid_ = false;
    const IDocument* layoutDoc_ = nullptr;
    int layoutMode_ = -1;
    int layoutCount_ = 0;
    int layoutPage_ = 0;
    float layoutZoom_ = 0.0f;
    float layoutBoundsW_ = 0.0f;
    float layoutBoundsH_ = 0.0f;
    float layoutScroll_ = 0.0f;
    bool layoutGrid_ = false;
    bool layoutFlow_ = false;
    std::unique_ptr<wui::OverlayLayer> ownedLayer_;
    std::unique_ptr<wui::OverlayLayer> retiredLayer_;
};

// Call once before RunSample() so WAML validation knows the custom element.
void RegisterReaderTypes();

} // namespace pent
