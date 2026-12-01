#include "DocumentView.h"

#include "AnnotationStore.h"
#include "Types.h"

#include <windows.h>
#undef DrawText  // winuser.h maps DrawText to DrawTextW; PaintCtx owns that name.

#include <algorithm>
#include <chrono>
#include <cmath>

namespace pent {
namespace {

constexpr float kGap = 16.0f;
constexpr float kPad = 12.0f;
constexpr float kWheelPageThreshold = 6.0f; // lines (~2 notches) before a paged turn
constexpr float kScrollbarWidth = 8.0f;
constexpr float kScrollbarInset = 2.0f;

wui::Color ArgbToColor(uint32_t v, float alphaScale = 1.0f) {
    const float a = static_cast<float>((v >> 24) & 0xFF) / 255.0f * alphaScale;
    return wui::Color{static_cast<float>((v >> 16) & 0xFF) / 255.0f,
                      static_cast<float>((v >> 8) & 0xFF) / 255.0f,
                      static_cast<float>(v & 0xFF) / 255.0f, a};
}

float DeviceScale() {
    // Per-monitor DPI: the host rescales on WM_DPICHANGED, so the system DPI is
    // wrong once the window moves. The view is focusable, so its window has focus.
    // When focus is elsewhere (GetFocus() == null), fall back to the LAST seen
    // window DPI instead of the system DPI: the two differ on mixed-DPI setups,
    // and flip-flopping between them treated every page bitmap as stale and
    // forced a synchronous re-render of all visible pages on every other frame.
    static UINT stickyDpi = 0;
    UINT dpi = 0;
    const HWND hwnd = GetFocus();
    if (hwnd) dpi = GetDpiForWindow(hwnd);
    if (dpi) stickyDpi = dpi;
    if (dpi == 0) dpi = stickyDpi;
    if (dpi == 0) dpi = GetDpiForSystem();
    return dpi == 0 ? 1.0f : static_cast<float>(dpi) / 96.0f;
}

} // namespace

DocumentView::DocumentView() {
    BindType(wui::TypeRegistry::Instance().Find("wui/DocumentView"));
    slotBackground_ = SlotOf("Background");
    slotBook_ = SlotOf("Book");
    slotPage_ = SlotOf("PageIndex");
    slotZoom_ = SlotOf("Zoom");
    slotScroll_ = SlotOf("ScrollOffset");
    slotMode_ = SlotOf("ViewMode");
    slotTool_ = SlotOf("Tool");
    slotSelText_ = SlotOf("SelectionText");
    slotSelSeq_ = SlotOf("SelectionSeq");
    slotSearchSeq_ = SlotOf("SearchSeq");
    slotAnnotChanged_ = SlotOf("AnnotationChanged");
}

std::shared_ptr<Book> DocumentView::CurrentBook() const {
    return AsBook(Get<wui::RefPtr>(slotBook_));
}

float DocumentView::Zoom() const {
    const float z = static_cast<float>(Get<double>(slotZoom_));
    return z > 0.05f ? z : 1.0f;
}

int DocumentView::Mode() const { return Get<int>(slotMode_); }
int DocumentView::Tool() const { return Get<int>(slotTool_); }

void DocumentView::PublishPage(int page) {
    auto book = CurrentBook();
    const int count = book && book->doc ? book->doc->PageCount() : 0;
    if (count < 1) return;
    page = std::clamp(page, 1, count);
    if (page == page_) return;
    page_ = page;
    writing_ = true;
    SetSlotValue(slotPage_, wui::Value::Number(page), true);
    writing_ = false;
    Invalidate(wui::AffectsRender);
}

void DocumentView::SetPage(int page) {
    PublishPage(page);
    scroll_ = 0;
    wheelAccum_ = 0;
    PublishScroll();
    Invalidate(wui::AffectsRender);
}

void DocumentView::SetZoom(float zoom) {
    zoom = std::clamp(zoom, 0.25f, 4.0f);
    if (std::fabs(zoom - zoom_) < 0.001f) return;
    pendingFitWidth_ = false; // manual zoom wins until the next book/mode/resize event
    const float ratio = zoom / zoom_;
    zoom_ = zoom;
    writing_ = true;
    SetSlotValue(slotZoom_, wui::Value::Number(zoom), true);
    writing_ = false;
    wheelAccum_ = 0;
    if (Mode() == 2) { // continuous: keep the reading position anchored while zooming
        scroll_ *= ratio;
        Layout();
    } else {
        scroll_ = 0;
    }
    PublishScroll();
    Invalidate(wui::AffectsRender);
}

void DocumentView::ClampScroll() {
    scroll_ = std::clamp(scroll_, 0.0f, MaxScroll());
}

float DocumentView::MaxScroll() const {
    return std::max(0.0f, contentH_ + 2 * kPad - bounds_.h);
}

void DocumentView::PublishScroll() {
    ClampScroll();
    const double current = Get<double>(slotScroll_);
    if (std::fabs(current - scroll_) < 0.01) return;
    writing_ = true;
    SetSlotValue(slotScroll_, wui::Value::Number(scroll_), true);
    writing_ = false;
}

void DocumentView::ScrollBy(float delta) {
    scroll_ += delta;
    wheelAccum_ = 0;
    PublishScroll();
    Layout();
    UpdatePageFromScroll();
    Invalidate(wui::AffectsRender);
}

int DocumentView::PageStep() const { return Mode() == 1 ? 2 : 1; }

void DocumentView::UpdatePageFromScroll() {
    if (Mode() != 2 || boxes_.empty()) return;
    const float visibleTop = bounds_.y + 4.0f;
    int page = boxes_.front().page;
    for (const auto& b : boxes_) {
        if (b.rect.Bottom() > visibleTop) { page = b.page; break; }
    }
    PublishPage(page);
}

wui::Rect DocumentView::ScrollbarTrack() const {
    return wui::Rect{bounds_.Right() - kScrollbarWidth - kScrollbarInset,
                     bounds_.y + kScrollbarInset, kScrollbarWidth,
                     std::max(0.0f, bounds_.h - kScrollbarInset * 2.0f)};
}

float DocumentView::ScrollbarThumbHeight() const {
    const wui::Rect track = ScrollbarTrack();
    const float maxScroll = MaxScroll();
    if (track.h <= 0 || maxScroll <= 0) return 0;
    return std::max(24.0f, track.h * (bounds_.h / (bounds_.h + maxScroll)));
}

float DocumentView::ScrollbarThumbTop() const {
    const wui::Rect track = ScrollbarTrack();
    const float thumbH = ScrollbarThumbHeight();
    const float travel = std::max(0.0f, track.h - thumbH);
    const float t = MaxScroll() > 0 ? std::clamp(scroll_ / MaxScroll(), 0.0f, 1.0f) : 0.0f;
    return track.y + travel * t;
}

void DocumentView::Layout() {
    boxes_.clear();
    contentH_ = 0;
    auto book = CurrentBook();
    if (!book || !book->doc || book->doc->PageCount() < 1) return;
    const int count = book->doc->PageCount();
    const float zoom = Zoom();
    auto add = [&](int page, float x, float y) {
        const wui::Size s = book->doc->PageSize(page, zoom);
        boxes_.push_back(PageBox{page, wui::Rect{x, y, s.w, s.h}});
        return s.h;
    };

    if (Mode() == 2) { // Continuous: every page in one vertical strip
        float y = 0;
        for (int p = 1; p <= count; ++p) {
            const wui::Size s = book->doc->PageSize(p, zoom);
            const float x = bounds_.x + (bounds_.w - s.w) / 2.0f;
            add(p, x, y);
            y += s.h + kGap;
        }
        contentH_ = y > 0 ? y - kGap : 0;
    } else if (Mode() == 1) { // Two pages: PageIndex is the left page
        const int left = std::clamp(page_, 1, count);
        const int right = left + 1;
        const wui::Size a = book->doc->PageSize(left, zoom);
        wui::Size b;
        if (right <= count) b = book->doc->PageSize(right, zoom);
        const float total = a.w + (b.w > 0 ? kGap + b.w : 0.0f);
        const float x0 = bounds_.x + (bounds_.w - total) / 2.0f;
        add(left, x0, 0);
        if (b.w > 0) add(right, x0 + a.w + kGap, 0);
        contentH_ = std::max(a.h, b.h);
    } else { // Single page
        const wui::Size s = book->doc->PageSize(page_, zoom);
        add(page_, bounds_.x + (bounds_.w - s.w) / 2.0f, 0);
        contentH_ = s.h;
    }
    for (auto& box : boxes_) box.rect.y += bounds_.y + kPad - scroll_;
}

const DocumentView::PageBox* DocumentView::BoxFor(int page) const {
    for (const auto& b : boxes_) if (b.page == page) return &b;
    return nullptr;
}

// Zoom that aligns the current page's width with the view, leaving the standard
// padding on both sides. Returns 0 when there is nothing to fit yet.
float DocumentView::FitWidthZoom() const {
    auto book = CurrentBook();
    if (!book || !book->doc || book->doc->PageCount() < 1) return 0.0f;
    const int count = book->doc->PageCount();
    const int page = std::clamp(page_, 1, count);
    const float baseW = book->doc->PageSize(page, 1.0f).w;
    if (baseW <= 1.0f || bounds_.w <= 2 * kPad) return 0.0f;
    return std::clamp((bounds_.w - 2 * kPad) / baseW, 0.25f, 4.0f);
}

// Publishes a new zoom to the slot and keeps the reading position anchored: the
// scroll offset scales with the zoom so continuous mode stays on the same text.
void DocumentView::ApplyZoom(float zoom) {
    if (zoom <= 0.0f || std::fabs(zoom - Zoom()) < 0.001f) return;
    scroll_ *= zoom / Zoom();
    zoom_ = zoom;
    wheelAccum_ = 0;
    writing_ = true;
    SetSlotValue(slotZoom_, wui::Value::Number(zoom_), true);
    writing_ = false;
    Invalidate(wui::AffectsMeasure | wui::AffectsRender);
}

wui::Size DocumentView::Measure(const wui::Size& available) {
    desired_ = available;
    ApplySizeConstraints();
    return desired_;
}

void DocumentView::Arrange(const wui::Rect& finalRect) {
    const bool firstLayout = bounds_.w <= 1.0f || bounds_.h <= 1.0f;
    const float oldWidth = bounds_.w;
    Widget::Arrange(finalRect);
    if (Mode() == 2) {
        // Continuous mode aligns the page width with the view -- at startup, on
        // maximize and on restore. Re-fit ONLY when the view width actually
        // changed: every zoom publish refreshes the toolbar page label, which
        // re-measures the tree and lands back in this Arrange. Re-fitting there
        // would stomp manual zoom right back to the fit value, making the zoom
        // controls look dead. The first Arrange can run before the ViewMode
        // binding has synced, so also arm the pending flag and let the first
        // paint settle it.
        if (firstLayout || std::fabs(finalRect.w - fittedWidth_) > 0.5f) {
            fittedWidth_ = finalRect.w;
            pendingFitWidth_ = true;
            ApplyZoom(FitWidthZoom());
        }
    } else if (!firstLayout && std::fabs(finalRect.w - oldWidth) > 0.5f) {
        // Single/two-page modes: keep the page's fill fraction constant while
        // the window changes size, so maximizing scales the page up to use the
        // screen and restoring shrinks it back.
        ApplyZoom(Zoom() * finalRect.w / oldWidth);
    }
    Layout();
    ClampScroll();
    Layout(); // recompute box y with the clamped offset
}

void DocumentView::OnPaint(wui::PaintCtx& ctx, const wui::ThemePalette& palette) {
    // Continuous-mode width fit can be armed before the ViewMode binding syncs
    // (first Arrange runs with the default mode) -- settle it on the first
    // frame, when the book, mode and view size are all known.
    if (pendingFitWidth_ && Mode() == 2) {
        pendingFitWidth_ = false;
        ApplyZoom(FitWidthZoom());
    }
    const wui::Color bg = Get<wui::Color>(slotBackground_);
    ctx.FillRect(bounds_, bg.a > 0 ? wui::ResolveColor(bg, palette)
                                      : wui::ResolveColor(wui::Color{0, 0, 0, 1, wui::Token::AppBackground}, palette));
    auto book = CurrentBook();
    Layout();
    ctx.PushClip(bounds_);

    for (const auto& box : boxes_) {
        const wui::Rect r = box.rect;
        if (r.Right() < bounds_.x || r.x > bounds_.Right() ||
            r.Bottom() < bounds_.y || r.y > bounds_.Bottom()) continue;
        if (!book || !book->doc) continue;
        const wui::Size s = book->doc->PageSize(box.page, Zoom());
        const wui::Rect dest{r.x, r.y, s.w, s.h};
        const auto page = book->doc->RenderPage(box.page, Zoom(), DeviceScale());
        if (page && page->bitmap.Valid()) ctx.DrawBitmap(&page->bitmap, dest);
        ctx.StrokeRect(dest, wui::Color{0.35f, 0.35f, 0.38f, 1.0f}, 1.0f, 0.0f);

        if (!book->annotations) continue;
        const auto& list = *book->annotations->List();
        for (size_t i = 0; i < list.Count(); ++i) {
            auto a = list.At(i);
            if (a->page != box.page) continue;
            if (a->kind == AnnotationKind::Ink) {
                // Freehand stroke: polyline in page points, drawn per segment so
                // it scales with zoom and stays above the page bitmap.
                const wui::Color c = ArgbToColor(a->color, 0.95f);
                const float width = std::max(1.0f, a->strokeWidth * Zoom());
                for (size_t p = 1; p < a->points.size(); ++p) {
                    const wui::Point p0{dest.x + a->points[p - 1].x * Zoom(),
                                        dest.y + a->points[p - 1].y * Zoom()};
                    const wui::Point p1{dest.x + a->points[p].x * Zoom(),
                                        dest.y + a->points[p].y * Zoom()};
                    ctx.DrawLine(p0, p1, c, width);
                }
                continue;
            }
            const wui::Color c = ArgbToColor(a->color, a->kind == pent::AnnotationKind::Highlight ? 0.35f : 0.75f);
            for (const auto& q : a->quads) {
                wui::Rect qr{dest.x + q.x * Zoom(), dest.y + q.y * Zoom(),
                             q.w * Zoom(), q.h * Zoom()};
                if (a->kind == AnnotationKind::Underline) qr = wui::Rect{qr.x, qr.Bottom() - 2, qr.w, 2};
                ctx.FillRect(qr, c);
            }
            if (a->kind == AnnotationKind::Note && a->quads.empty()) {
                ctx.FillRect(wui::Rect{dest.Right() - 14, dest.y + 8, 8, 8}, ArgbToColor(a->color));
            }
        }
    }

    if (book && !book->searchMarks.empty()) {
        for (const auto& mark : book->searchMarks) {
            const PageBox* box = BoxFor(mark.page);
            if (!box) continue;
            const bool active = mark.index == book->activeSearchHit;
            const wui::Color c = active ? wui::Color{1.0f, 0.62f, 0.12f, 0.55f}
                                        : wui::Color{1.0f, 0.86f, 0.25f, 0.35f};
            for (const auto& q : mark.quads) {
                ctx.FillRect(wui::Rect{box->rect.x + q.x * Zoom(), box->rect.y + q.y * Zoom(),
                                       q.w * Zoom(), q.h * Zoom()}, c);
            }
        }
    }

    if (inkActive_ && !inkPoints_.empty()) {
        if (const PageBox* box = BoxFor(inkPage_)) {
            const wui::Color ink{0.145f, 0.388f, 0.922f, 0.95f};
            const float width = std::max(1.0f, 2.0f * Zoom());
            for (size_t p = 1; p < inkPoints_.size(); ++p) {
                const wui::Point p0{box->rect.x + inkPoints_[p - 1].x * Zoom(),
                                    box->rect.y + inkPoints_[p - 1].y * Zoom()};
                const wui::Point p1{box->rect.x + inkPoints_[p].x * Zoom(),
                                    box->rect.y + inkPoints_[p].y * Zoom()};
                ctx.DrawLine(p0, p1, ink, width);
            }
        }
    }

    if (book && !book->selection.Empty()) {
        const PageBox* box = BoxFor(book->selection.page);
        if (box) {
            const wui::Color sel = wui::ResolveColor(wui::Color{0, 0, 0, 0.32f, wui::Token::Selection}, palette);
            for (const auto& q : book->selection.quads) {
                ctx.FillRect(wui::Rect{box->rect.x + q.x * Zoom(), box->rect.y + q.y * Zoom(),
                                       q.w * Zoom(), q.h * Zoom()}, sel);
            }
        }
    }
    ctx.PopClip();

    // Right-edge scrollbar, drawn by the view because PaintCtx has no native one.
    if (MaxScroll() > 0) {
        const wui::Rect track = ScrollbarTrack();
        const wui::Color trackColor =
            wui::ResolveColor(wui::Color{0, 0, 0, 1, wui::Token::CardBorder}, palette);
        ctx.FillRoundRect(track, kScrollbarWidth * 0.5f,
                          wui::Color{trackColor.r, trackColor.g, trackColor.b, 0.35f});
        const wui::Rect thumb{track.x, ScrollbarThumbTop(), kScrollbarWidth,
                              ScrollbarThumbHeight()};
        const wui::Color thumbColor =
            wui::ResolveColor(wui::Color{0, 0, 0, 1, wui::Token::TextSecondary}, palette);
        ctx.FillRoundRect(thumb, kScrollbarWidth * 0.5f,
                          wui::Color{thumbColor.r, thumbColor.g, thumbColor.b, 0.6f});
    }
}

wui::Point DocumentView::ToPagePoint(const wui::Point& local, const PageBox& box) const {
    const float z = Zoom();
    return wui::Point{(local.x - box.rect.x) / z, (local.y - box.rect.y) / z};
}

void DocumentView::UpdateSelection(const PageBox& box, int anchor, int caret) {
    auto book = CurrentBook();
    if (!book || !book->doc) return;
    const int start = std::min(anchor, caret);
    const int end = std::max(anchor, caret) + 1;
    book->selection.page = box.page;
    book->selection.start = start;
    book->selection.end = end;
    book->selection.quads = book->doc->QuadsForRange(box.page, start, end);
    book->selection.text = book->doc->TextForRange(box.page, start, end);
}

void DocumentView::PublishSelection() {
    auto book = CurrentBook();
    if (!book || book->selection.Empty()) return;
    writing_ = true;
    SetSlotValue(slotSelText_, wui::Value::Text(book->selection.text), true);
    SetSlotValue(slotSelSeq_, wui::Value::Number(static_cast<double>(++publishedSeq_)), true);
    writing_ = false;
}

void DocumentView::OnPointerDown(const wui::Point& local) {
    SetFocused(true);
    Layout();
    if (MaxScroll() > 0 && ScrollbarTrack().Contains(local)) {
        const wui::Rect track = ScrollbarTrack();
        const float thumbH = ScrollbarThumbHeight();
        const float thumbTop = ScrollbarThumbTop();
        if (local.y >= thumbTop && local.y <= thumbTop + thumbH) {
            scrollbarGrab_ = local.y - thumbTop;
        } else {
            scrollbarGrab_ = thumbH * 0.5f;
            const float travel = std::max(1.0f, track.h - thumbH);
            const float t = std::clamp((local.y - track.y - scrollbarGrab_) / travel, 0.0f, 1.0f);
            scroll_ = t * MaxScroll();
            PublishScroll();
            Layout();
            UpdatePageFromScroll();
        }
        scrollbarDragging_ = true;
        Invalidate(wui::AffectsRender);
        return;
    }
    const int tool = Tool();
    for (const auto& box : boxes_) {
        if (!box.rect.Contains(local)) continue;
        if (tool == 1) { // Pan
            panning_ = true;
            lastPointer_ = local;
            return;
        }
        if (tool == 4) { // Ink: start a freehand stroke on this page
            auto book = CurrentBook();
            if (!book || !book->doc) return;
            inkActive_ = true;
            inkPage_ = box.page;
            inkPoints_.clear();
            inkPoints_.push_back(ToPagePoint(local, box));
            Invalidate(wui::AffectsRender);
            return;
        }
        auto book = CurrentBook();
        if (!book || !book->doc) return;
        const wui::Point pt = ToPagePoint(local, box);
        const int index = book->doc->HitTestChar(box.page, pt);
        if (index >= 0) {
            dragging_ = true;
            dragPage_ = box.page;
            dragAnchor_ = index;
            dragCaret_ = index;
            UpdateSelection(box, index, index);
            Invalidate(wui::AffectsRender);
        }
        return;
    }
}

void DocumentView::OnPointerMove(const wui::Point& local) {
    if (scrollbarDragging_) {
        const wui::Rect track = ScrollbarTrack();
        const float travel = std::max(1.0f, track.h - ScrollbarThumbHeight());
        const float t = std::clamp((local.y - track.y - scrollbarGrab_) / travel, 0.0f, 1.0f);
        scroll_ = t * MaxScroll();
        PublishScroll();
        Layout();
        UpdatePageFromScroll();
        Invalidate(wui::AffectsRender);
        return;
    }
    if (panning_) {
        const float dy = local.y - lastPointer_.y;
        lastPointer_ = local;
        scroll_ -= dy;
        PublishScroll();
        Invalidate(wui::AffectsRender);
        return;
    }
    if (inkActive_) {
        auto book = CurrentBook();
        const PageBox* box = BoxFor(inkPage_);
        if (!book || !book->doc || !box) return;
        wui::Point pt = ToPagePoint(local, *box);
        const wui::Size ps = book->doc->PageSize(inkPage_, 1.0f); // page points
        pt.x = std::clamp(pt.x, 0.0f, ps.w);
        pt.y = std::clamp(pt.y, 0.0f, ps.h);
        const wui::Point& last = inkPoints_.back();
        if (std::fabs(pt.x - last.x) + std::fabs(pt.y - last.y) > 0.75f) {
            inkPoints_.push_back(pt);
            Invalidate(wui::AffectsRender);
        }
        return;
    }
    if (!dragging_) return;
    auto book = CurrentBook();
    if (!book || !book->doc) return;
    const PageBox* box = BoxFor(dragPage_);
    if (!box) return;
    const wui::Point pt = ToPagePoint(local, *box);
    const int index = book->doc->HitTestChar(dragPage_, pt);
    if (index >= 0 && index != dragCaret_) {
        dragCaret_ = index;
        UpdateSelection(*box, dragAnchor_, dragCaret_);
        Invalidate(wui::AffectsRender);
    }
}

void DocumentView::OnPointerUp(const wui::Point& local) {
    if (scrollbarDragging_) { scrollbarDragging_ = false; return; }
    if (panning_) { panning_ = false; return; }
    if (inkActive_) {
        inkActive_ = false;
        CommitInk();
        Invalidate(wui::AffectsRender);
        return;
    }
    if (!dragging_) return;
    dragging_ = false;
    const PageBox* box = BoxFor(dragPage_);
    if (box) UpdateSelection(*box, dragAnchor_, dragCaret_);
    PublishSelection();
    Invalidate(wui::AffectsRender);
}

void DocumentView::CommitInk() {
    auto book = CurrentBook();
    if (!book || !book->annotations || inkPage_ <= 0 || inkPoints_.size() < 2) {
        inkPoints_.clear();
        inkPage_ = 0;
        return;
    }
    auto a = std::make_shared<Annotation>(AnnotationStore::NewId());
    a->kind = AnnotationKind::Ink;
    a->format = L"pdf";
    a->fileKey = book->doc ? book->doc->Path() : std::wstring();
    a->page = inkPage_;
    a->points = std::move(inkPoints_);
    a->strokeWidth = 2.0f;
    a->color = 0xFF2563EB;
    const auto ticks = std::chrono::system_clock::now().time_since_epoch().count();
    a->createdAt = std::to_wstring(static_cast<unsigned long long>(ticks));
    book->annotations->Add(a);
    inkPoints_.clear();
    inkPage_ = 0;
    // Tell the ViewModel a new annotation landed (dirty flag + counters).
    writing_ = true;
    SetSlotValue(slotAnnotChanged_, wui::Value::Number(static_cast<double>(++publishedSeq_)), true);
    writing_ = false;
}

bool DocumentView::OnPointerWheel(float deltaLines) {
    auto book = CurrentBook();
    if (!book || !book->doc) return false;
    if (GetAsyncKeyState(VK_CONTROL) & 0x8000) {
        SetZoom(Zoom() * (deltaLines > 0 ? 1.1f : 1.0f / 1.1f));
        return true;
    }
    Layout();
    if (Mode() == 2) { // continuous: wheel scrolls the strip freely
        wheelAccum_ = 0;
        ScrollBy(-deltaLines * 48.0f);
        return true;
    }
    // Single / two-page: nudge the current page, then turn once the wheel
    // accumulator passes the threshold (2 notches).
    wheelAccum_ += deltaLines;
    if (std::fabs(wheelAccum_) >= kWheelPageThreshold) {
        SetPage(page_ + (wheelAccum_ < 0 ? PageStep() : -PageStep()));
    } else {
        scroll_ -= deltaLines * 16.0f;
        PublishScroll();
        Layout();
        Invalidate(wui::AffectsRender);
    }
    return true;
}

bool DocumentView::OnKeyDown(int vk, int modifiers) {
    auto book = CurrentBook();
    if (!book || !book->doc) return false;
    const int count = book->doc->PageCount();
    if (count < 1) return false;
    (void)modifiers;
    const bool continuous = Mode() == 2;
    switch (vk) {
    case wui::KeyHome:
        if (continuous) ScrollBy(-scroll_); else SetPage(1);
        return true;
    case wui::KeyEnd:
        if (continuous) ScrollBy(MaxScroll() - scroll_); else SetPage(count);
        return true;
    case wui::KeyPageDown:
    case wui::KeyPageUp: {
        const int dir = vk == wui::KeyPageDown ? 1 : -1;
        if (continuous) ScrollBy(dir * std::max(100.0f, bounds_.h - 40));
        else SetPage(page_ + dir * PageStep());
        return true;
    }
    case wui::KeyDown:
    case wui::KeyUp: {
        const int dir = vk == wui::KeyDown ? 1 : -1;
        if (continuous) ScrollBy(dir * std::max(80.0f, bounds_.h * 0.5f));
        else SetPage(page_ + dir * PageStep()); // up/down turn pages in single/two-page mode
        return true;
    }
    case wui::KeyLeft:
    case wui::KeyRight: {
        const int dir = vk == wui::KeyRight ? 1 : -1;
        if (continuous) {
            Layout();
            const PageBox* box = BoxFor(page_ + dir);
            if (box) ScrollBy(box->rect.y - bounds_.y - kPad);
        } else {
            SetPage(page_ + dir * PageStep()); // left/right turn pages too
        }
        return true;
    }
    default:
        return false;
    }
}

void DocumentView::OnSlotChanged(int slot, const wui::Value& value) {
    if (writing_) return;
    if (slot == slotPage_) {
        page_ = std::max(1, static_cast<int>(value.num));
        wheelAccum_ = 0;
        // TOC / page-number / search jumps must scroll to the page in continuous
        // mode, otherwise the view stays where it was and the click looks dead.
        if (Mode() == 2) {
            Layout();
            const PageBox* box = BoxFor(page_);
            if (box) {
                scroll_ += box->rect.y - bounds_.y - kPad;
                PublishScroll();
                Layout();
            }
        }
        Invalidate(wui::AffectsRender);
    } else if (slot == slotZoom_) {
        const float nz = static_cast<float>(value.num) > 0.05f ? static_cast<float>(value.num) : 1.0f;
        if (std::fabs(nz - zoom_) >= 0.001f) {
            if (Mode() == 2) { // keep the reading position anchored while zooming
                scroll_ *= nz / zoom_;
                zoom_ = nz;
                Layout();
            } else {
                zoom_ = nz;
                scroll_ = 0;
            }
            wheelAccum_ = 0;
        }
        Invalidate(wui::AffectsRender);
    } else if (slot == slotScroll_) {
        scroll_ = static_cast<float>(value.num);
        Invalidate(wui::AffectsRender);
    } else if (slot == slotSearchSeq_) {
        Invalidate(wui::AffectsRender);
    } else if (slot == slotMode_ || slot == slotTool_ || slot == slotBook_) {
        scroll_ = 0;
        wheelAccum_ = 0;
        // Switching to continuous mode (or opening a document while already in
        // it) re-fits the page width to the view, so a zoom picked for paged
        // reading -- or a zoom remembered from a maximized session -- does not
        // carry over oversized. Settled on the first paint after this.
        if (slot == slotMode_ || slot == slotBook_) pendingFitWidth_ = true;
        if (slot == slotMode_ && static_cast<int>(value.num) == 2) ApplyZoom(FitWidthZoom());
        if (slot == slotBook_ && AsBook(value.ref)) SetFocused(true);
        Invalidate(wui::AffectsMeasure | wui::AffectsRender);
    }
}

} // namespace pent
