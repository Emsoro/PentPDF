#include "DocumentView.h"

#include "AnnotationStore.h"
#include "Types.h"

#include <windows.h>
#undef DrawText  // winuser.h maps DrawText to DrawTextW; PaintCtx owns that name.

#include <algorithm>
#include <cmath>

namespace pent {
namespace {

constexpr float kGap = 16.0f;
constexpr float kPad = 12.0f;

wui::Color ArgbToColor(uint32_t v, float alphaScale = 1.0f) {
    const float a = static_cast<float>((v >> 24) & 0xFF) / 255.0f * alphaScale;
    return wui::Color{static_cast<float>((v >> 16) & 0xFF) / 255.0f,
                      static_cast<float>((v >> 8) & 0xFF) / 255.0f,
                      static_cast<float>(v & 0xFF) / 255.0f, a};
}

float DeviceScale() {
    const UINT dpi = GetDpiForSystem();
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

void DocumentView::SetPage(int page) {
    auto book = CurrentBook();
    int count = book && book->doc ? book->doc->PageCount() : 0;
    if (count < 1) return;
    page = std::clamp(page, 1, count);
    if (page == page_) return;
    page_ = page;
    writing_ = true;
    SetSlotValue(slotPage_, wui::Value::Number(page), true);
    writing_ = false;
    scroll_ = 0;
    PublishScroll();
    Invalidate(wui::AffectsRender);
}

void DocumentView::SetZoom(float zoom) {
    zoom = std::clamp(zoom, 0.25f, 4.0f);
    if (std::fabs(zoom - zoom_) < 0.001f) return;
    zoom_ = zoom;
    writing_ = true;
    SetSlotValue(slotZoom_, wui::Value::Number(zoom), true);
    writing_ = false;
    scroll_ = 0;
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

wui::Size DocumentView::Measure(const wui::Size& available) {
    desired_ = available;
    ApplySizeConstraints();
    return desired_;
}

void DocumentView::Arrange(const wui::Rect& finalRect) {
    Widget::Arrange(finalRect);
    Layout();
    ClampScroll();
    Layout(); // recompute box y with the clamped offset
}

void DocumentView::OnPaint(wui::PaintCtx& ctx, const wui::ThemePalette& palette) {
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
        if (page.bitmap.Valid()) ctx.DrawBitmap(&page.bitmap, dest);
        ctx.StrokeRect(dest, wui::Color{0.35f, 0.35f, 0.38f, 1.0f}, 1.0f, 0.0f);

        if (!book->annotations) continue;
        const auto& list = *book->annotations->List();
        for (size_t i = 0; i < list.Count(); ++i) {
            auto a = list.At(i);
            if (a->page != box.page) continue;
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
    const int tool = Tool();
    for (const auto& box : boxes_) {
        if (!box.rect.Contains(local)) continue;
        if (tool == 1) { // Pan
            panning_ = true;
            lastPointer_ = local;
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
    if (panning_) {
        const float dy = local.y - lastPointer_.y;
        lastPointer_ = local;
        scroll_ -= dy;
        PublishScroll();
        Invalidate(wui::AffectsRender);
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
    if (panning_) { panning_ = false; return; }
    if (!dragging_) return;
    dragging_ = false;
    const PageBox* box = BoxFor(dragPage_);
    if (box) UpdateSelection(*box, dragAnchor_, dragCaret_);
    PublishSelection();
    Invalidate(wui::AffectsRender);
}

bool DocumentView::OnPointerWheel(float deltaLines) {
    auto book = CurrentBook();
    if (!book || !book->doc) return false;
    Layout();
    if (MaxScroll() <= 0) return false;
    scroll_ -= deltaLines * 48.0f;
    PublishScroll();
    Layout();
    Invalidate(wui::AffectsRender);
    return true;
}

bool DocumentView::OnKeyDown(int vk, int modifiers) {
    auto book = CurrentBook();
    if (!book || !book->doc) return false;
    const int count = book->doc->PageCount();
    if (count < 1) return false;
    const bool ctrl = (modifiers & wui::ModCtrl) != 0;
    switch (vk) {
    case wui::KeyHome:
        SetPage(1); return true;
    case wui::KeyEnd:
        SetPage(count); return true;
    case wui::KeyPageDown:
    case wui::KeyPageUp: {
        const int dir = vk == wui::KeyPageDown ? 1 : -1;
        if (Mode() == 2 && !ctrl) {
            scroll_ += dir * std::max(100.0f, bounds_.h - 40);
            PublishScroll();
            Layout();
        } else {
            SetPage(page_ + dir);
        }
        Invalidate(wui::AffectsRender);
        return true;
    }
    case wui::KeyDown:
    case wui::KeyUp: {
        const int dir = vk == wui::KeyDown ? 1 : -1;
        scroll_ += dir * 48.0f;
        PublishScroll();
        Layout();
        Invalidate(wui::AffectsRender);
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
        Invalidate(wui::AffectsRender);
    } else if (slot == slotZoom_) {
        zoom_ = static_cast<float>(value.num) > 0.05f ? static_cast<float>(value.num) : 1.0f;
        Invalidate(wui::AffectsRender);
    } else if (slot == slotScroll_) {
        scroll_ = static_cast<float>(value.num);
        Invalidate(wui::AffectsRender);
    } else if (slot == slotMode_ || slot == slotTool_ || slot == slotBook_) {
        scroll_ = 0;
        Invalidate(wui::AffectsMeasure | wui::AffectsRender);
    }
}

} // namespace pent
