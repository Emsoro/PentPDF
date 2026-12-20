#include "DocumentView.h"

#include "AnnotationStore.h"
#include "Controls.h"
#include "Types.h"

#include <windows.h>
#undef DrawText  // winuser.h maps DrawText to DrawTextW; PaintCtx owns that name.

#include <algorithm>
#include <chrono>
#include <cmath>
#include <cwctype>
#include <functional>

namespace pent {
namespace {

constexpr float kGap = 16.0f;
constexpr float kPad = 12.0f;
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

std::wstring FoldText(const std::wstring& text) {
    std::wstring out;
    out.reserve(text.size());
    for (wchar_t c : text) out.push_back(static_cast<wchar_t>(std::towlower(c)));
    return out;
}

float MeasureTextWidth(const std::wstring& text, float size) {
    if (auto* svc = wui::TextSystem::Get())
        return svc->Measure(text, size, 400, L"", false).w;
    return static_cast<float>(text.size()) * size * 0.55f;
}

// Searchable, height-limited filter value picker. The framework menu layer has
// no scrolling, and a column like Postcode can contain hundreds of distinct
// values. This layer keeps the list bounded, draws a scrollbar, and lets the
// user narrow the values by typing.
class FilterPickerLayer final : public wui::OverlayLayer {
public:
    using Choose = std::function<void(bool all, const std::wstring& value)>;

    FilterPickerLayer(wui::Point anchor, wui::Size available,
                      std::vector<std::wstring> values, bool filterActive,
                      std::wstring activeValue, Choose choose,
                      std::function<void()> onClosed)
        : anchor_(anchor), available_(available), values_(std::move(values)),
          filterActive_(filterActive), activeValue_(std::move(activeValue)),
          choose_(std::move(choose)), onClosed_(std::move(onClosed)) {
        auto box = wui::CreateWidget("wui/TextBox");
        if (auto textBox = std::dynamic_pointer_cast<wui::TextBox>(box)) {
            // The real control owns the caret, selection, clipboard and IME
            // composition. Its own background and border are transparent so the
            // rounded field drawn by this layer remains the visual frame.
            textBox->SetSlotValue(textBox->SlotOf("Background"),
                                  wui::Value::MakeColor(wui::Color{0, 0, 0, 0}));
            textBox->SetSlotValue(textBox->SlotOf("BorderThickness"),
                                  wui::Value::MakeThickness(wui::Thickness{0, 0, 0, 0}));
            textBox->SetSlotValue(textBox->SlotOf("PlaceholderText"),
                                  wui::Value::Text(L"搜索筛选值…"));
            textBox->SetFocused(true);
            searchBox_ = std::move(textBox);
        }
        RebuildRows();
        ComputeLayout();
    }

    wui::Rect Bounds() const override { return bounds_; }
    bool Active() const override { return active_; }
    bool LightDismiss() const override { return true; }
    std::wstring AutomationName() const override { return L"Filter"; }
    wui::WidgetPtr FocusWidget() override { return searchBox_; }

    bool OnWheel(float deltaLines) {
        if (!NeedScroll()) return true;
        const int step = std::max(1, static_cast<int>(std::fabs(deltaLines) / 3.0f));
        scrollRow_ += deltaLines > 0 ? -step : step;
        ClampScroll();
        return true;
    }

    void Paint(wui::PaintCtx& ctx, const wui::ThemePalette& palette) override {
        using wui::Color;
        using wui::Rect;
        using wui::TextAlign;
        using wui::Token;
        const Color card = palette.colors[static_cast<int>(Token::CardBackground)];
        const Color border = palette.colors[static_cast<int>(Token::CardBorder)];
        const Color textPrimary = palette.colors[static_cast<int>(Token::TextPrimary)];
        const Color textSecondary = palette.colors[static_cast<int>(Token::TextSecondary)];
        const Color accent = palette.colors[static_cast<int>(Token::Accent)];
        const Color hover = palette.colors[static_cast<int>(Token::ControlFillHover)];
        const Color field = palette.colors[static_cast<int>(Token::ControlFill)];

        SyncQuery();
        ctx.FillRoundRect(bounds_.Inflate(2.0f), 7.0f, Color{0, 0, 0, 0.10f});
        ctx.FillRoundRect(bounds_, 6.0f, card);
        ctx.StrokeRect(bounds_, border, 1.0f, 6.0f);

        const Rect search{bounds_.x + kPad, bounds_.y + kPad,
                          bounds_.w - kPad * 2.0f, kSearchH};
        ctx.FillRoundRect(search, 4.0f, field);
        ctx.StrokeRect(search, border, 1.0f, 4.0f);
        if (query_.empty()) {
            ctx.DrawTextSingleLine(L"搜索筛选值…",
                Rect{search.x + 10.0f, search.y, search.w - 58.0f, search.h},
                textSecondary, 12.0f, 400, TextAlign::Left, L"Segoe UI");
        }
        if (searchBox_) {
            const Rect input{search.x + 1.0f, search.y + 1.0f,
                             std::max(0.0f, search.w - 58.0f), search.h - 2.0f};
            searchBox_->Arrange(input);
            searchBox_->OnPaint(ctx, palette);
        }
        if (!query_.empty()) {
            const std::wstring count = std::to_wstring(rows_.size() - 1);
            ctx.DrawTextSingleLine(count,
                Rect{search.Right() - 48.0f, search.y, 40.0f, search.h},
                textSecondary, 11.0f, 400, TextAlign::Right, L"Segoe UI");
        }

        ctx.PushClip(listRect_);
        for (int i = 0; i < visibleRows_; ++i) {
            const int rowIndex = scrollRow_ + i;
            if (rowIndex >= static_cast<int>(rows_.size())) break;
            const Rect row{listRect_.x, listRect_.y + i * kRowH, listRect_.w, kRowH};
            if (rowIndex == hovered_) ctx.FillRoundRect(row, 4.0f, hover);
            const bool active = RowActive(rows_[static_cast<size_t>(rowIndex)]);
            if (active) {
                ctx.DrawTextSingleLine(L"\u2713", Rect{row.x + 8.0f, row.y, 16.0f, row.h},
                                       accent, 12.0f, 400, TextAlign::Center, L"Segoe UI");
            }
            const float textX = row.x + 28.0f;
            ctx.DrawTextSingleLine(rows_[static_cast<size_t>(rowIndex)].text,
                Rect{textX, row.y, std::max(0.0f, row.Right() - textX - 6.0f), row.h},
                textPrimary, 12.5f, 400, TextAlign::Left, L"Segoe UI");
        }
        ctx.PopClip();

        if (NeedScroll()) {
            const Rect track = ScrollTrack();
            const Rect thumb = ThumbRect();
            ctx.FillRoundRect(track, 3.0f, Color{border.r, border.g, border.b, 0.35f});
            ctx.FillRoundRect(thumb, 3.0f, Color{textSecondary.r, textSecondary.g,
                                                 textSecondary.b, 0.62f});
        }
    }

    bool OnPointerDown(const wui::Point& p) override {
        if (!bounds_.Contains(p)) {
            Close();
            return true;
        }
        const wui::Rect search{bounds_.x + kPad, bounds_.y + kPad,
                               bounds_.w - kPad * 2.0f, kSearchH};
        if (search.Contains(p)) {
            if (searchBox_) {
                searchBox_->SetFocused(true);
                searchBox_->OnPointerDown(p);
            }
            searchDrag_ = true;
            return true;
        }
        if (NeedScroll() && ScrollTrack().Contains(p)) {
            const wui::Rect track = ScrollTrack();
            const wui::Rect thumb = ThumbRect();
            if (thumb.Contains(p)) {
                barGrab_ = p.y - thumb.y;
            } else {
                const float travel = std::max(1.0f, track.h - thumb.h);
                const float t = std::clamp((p.y - track.y - thumb.h * 0.5f) / travel, 0.0f, 1.0f);
                scrollRow_ = static_cast<int>(std::lround(t * MaxScroll()));
                barGrab_ = thumb.h * 0.5f;
            }
            barDrag_ = true;
            return true;
        }
        if (listRect_.Contains(p)) {
            const int rowIndex = scrollRow_ +
                static_cast<int>((p.y - listRect_.y) / kRowH);
            if (rowIndex >= 0 && rowIndex < static_cast<int>(rows_.size())) {
                hovered_ = rowIndex;
                ActivateRow(rowIndex);
            }
        }
        return true;
    }

    void OnPointerUp(const wui::Point& p) override {
        barDrag_ = false;
        if (searchDrag_) {
            searchDrag_ = false;
            if (searchBox_) searchBox_->OnPointerUp(p);
        }
    }

    void OnPointerMove(const wui::Point& p) override {
        if (searchDrag_) {
            if (searchBox_) searchBox_->OnPointerMove(p);
            return;
        }
        if (barDrag_) {
            const wui::Rect track = ScrollTrack();
            const wui::Rect thumb = ThumbRect();
            const float travel = std::max(1.0f, track.h - thumb.h);
            const float t = std::clamp((p.y - barGrab_ - track.y) / travel, 0.0f, 1.0f);
            scrollRow_ = static_cast<int>(std::lround(t * MaxScroll()));
            return;
        }
        if (listRect_.Contains(p)) {
            const int rowIndex = scrollRow_ + static_cast<int>((p.y - listRect_.y) / kRowH);
            hovered_ = rowIndex >= 0 && rowIndex < static_cast<int>(rows_.size())
                ? rowIndex : -1;
        } else {
            hovered_ = -1;
        }
    }

    bool OnKeyDown(int vk, int modifiers) override {
        // While an IME is active, Windows delivers the physical key as
        // VK_PROCESSKEY and expects the window procedure to pass it through so
        // the IME can start/continue composing. Consuming it here would make
        // Chinese input impossible even though the TextBox below supports IME.
        if (vk == 0xE5) return false;
        SyncQuery();
        if (vk == wui::KeyEscape) {
            if (!query_.empty()) ClearQuery();
            else Close();
            return true;
        }
        if (vk == wui::KeyReturn) {
            ActivateRow(hovered_ >= 0 ? hovered_ : 0);
            return true;
        }
        if (searchBox_ && searchBox_->OnKeyDown(vk, modifiers)) {
            SyncQuery();
            return true;
        }
        switch (vk) {
        case wui::KeyUp:
            MoveHover(-1);
            return true;
        case wui::KeyDown:
            MoveHover(1);
            return true;
        case wui::KeyPageUp:
            scrollRow_ -= visibleRows_;
            ClampScroll();
            return true;
        case wui::KeyPageDown:
            scrollRow_ += visibleRows_;
            ClampScroll();
            return true;
        case wui::KeyHome:
            scrollRow_ = 0;
            hovered_ = 0;
            return true;
        case wui::KeyEnd:
            scrollRow_ = MaxScroll();
            hovered_ = std::max(0, static_cast<int>(rows_.size()) - 1);
            return true;
        default:
            break;
        }
        return (modifiers & (wui::ModCtrl | wui::ModAlt)) == 0;
    }

    void SyncQuery() {
        if (!searchBox_) return;
        const std::wstring text = searchBox_->Get<std::wstring>(searchBox_->SlotOf("Text"));
        if (text != query_) {
            query_ = text;
            RebuildRows();
            ComputeLayout();
        }
    }

    void ClearQuery() {
        query_.clear();
        if (searchBox_) {
            searchBox_->SetSlotValue(searchBox_->SlotOf("Text"), wui::Value::Text(L""));
            searchBox_->SetCaretToEnd();
        }
        RebuildRows();
        ComputeLayout();
    }

private:
    struct Row {
        std::wstring text;
        bool all = false;
    };

    static constexpr float kPad = 10.0f;
    static constexpr float kSearchH = 32.0f;
    static constexpr float kGap = 6.0f;
    static constexpr float kRowH = 28.0f;
    static constexpr float kScrollW = 6.0f;
    static constexpr int kMaxVisibleRows = 12;
    static constexpr float kMaxPanelH = 380.0f;

    void RebuildRows() {
        rows_.clear();
        rows_.push_back({L"全部", true});
        const std::wstring needle = FoldText(query_);
        for (const auto& value : values_) {
            if (!needle.empty() && FoldText(value).find(needle) == std::wstring::npos)
                continue;
            rows_.push_back({value, false});
        }
        scrollRow_ = 0;
        hovered_ = -1;
        ClampScroll();
    }

    bool RowActive(const Row& row) const {
        return row.all ? !filterActive_ : filterActive_ && row.text == activeValue_;
    }

    int MaxScroll() const {
        return std::max(0, static_cast<int>(rows_.size()) - visibleRows_);
    }

    bool NeedScroll() const {
        return static_cast<int>(rows_.size()) > visibleRows_;
    }

    void ClampScroll() {
        scrollRow_ = std::clamp(scrollRow_, 0, MaxScroll());
    }

    void ComputeLayout() {
        const float maxH = std::max(80.0f, std::min(available_.h - 16.0f, kMaxPanelH));
        const float listSpace = maxH - kPad * 2.0f - kSearchH - kGap;
        const int maxRows = std::max(1, static_cast<int>(listSpace / kRowH));
        visibleRows_ = std::min(static_cast<int>(rows_.size()), std::min(maxRows, kMaxVisibleRows));
        visibleRows_ = std::max(1, visibleRows_);
        const int shown = std::min(static_cast<int>(rows_.size()), visibleRows_);
        const float wantH = kPad * 2.0f + kSearchH + kGap + shown * kRowH;

        float maxText = MeasureTextWidth(L"搜索筛选值…", 12.0f);
        for (const auto& row : rows_)
            maxText = std::max(maxText, MeasureTextWidth(row.text, 12.5f));
        float wantW = std::clamp(maxText + 28.0f + 22.0f + kScrollW + kPad * 2.0f,
                                 220.0f, 460.0f);
        wantW = std::min(wantW, std::max(120.0f, available_.w - 16.0f));

        float x = anchor_.x;
        if (x + wantW > available_.w) x = anchor_.x - wantW;
        x = std::clamp(x, 0.0f, std::max(0.0f, available_.w - wantW));
        float y = anchor_.y;
        if (y + wantH > available_.h) y = anchor_.y - wantH;
        y = std::clamp(y, 0.0f, std::max(0.0f, available_.h - wantH));
        bounds_ = wui::Rect{x, y, wantW, wantH};
        const float barRoom = static_cast<int>(rows_.size()) > visibleRows_
            ? kScrollW + 4.0f : 0.0f;
        listRect_ = wui::Rect{bounds_.x + 4.0f, bounds_.y + kPad + kSearchH + kGap,
                              bounds_.w - 8.0f - barRoom, shown * kRowH};
        ClampScroll();
    }

    wui::Rect ScrollTrack() const {
        if (!NeedScroll()) return {};
        return wui::Rect{bounds_.Right() - kPad - kScrollW, listRect_.y,
                         kScrollW, listRect_.h};
    }

    wui::Rect ThumbRect() const {
        const wui::Rect track = ScrollTrack();
        if (track.h <= 0.0f) return {};
        const float frac = static_cast<float>(visibleRows_) /
                           static_cast<float>(std::max<size_t>(1, rows_.size()));
        const float thumbH = std::max(18.0f, track.h * frac);
        const float travel = std::max(0.0f, track.h - thumbH);
        const float t = MaxScroll() > 0
            ? static_cast<float>(scrollRow_) / static_cast<float>(MaxScroll()) : 0.0f;
        return wui::Rect{track.x, track.y + t * travel, track.w, thumbH};
    }

    void MoveHover(int delta) {
        const int count = static_cast<int>(rows_.size());
        if (count <= 0) return;
        if (hovered_ < 0) hovered_ = 0;
        else hovered_ = (hovered_ + delta + count) % count;
        if (hovered_ < scrollRow_) scrollRow_ = hovered_;
        if (hovered_ >= scrollRow_ + visibleRows_)
            scrollRow_ = hovered_ - visibleRows_ + 1;
        ClampScroll();
    }

    void ActivateRow(int rowIndex) {
        if (rowIndex < 0 || rowIndex >= static_cast<int>(rows_.size())) return;
        const Row row = rows_[static_cast<size_t>(rowIndex)];
        const Choose choose = choose_;
        Close();
        if (choose) choose(row.all, row.all ? std::wstring() : row.text);
    }

    void Close() {
        if (!active_) return;
        active_ = false;
        if (onClosed_) {
            auto cb = std::move(onClosed_);
            onClosed_ = nullptr;
            cb();
        }
    }

    wui::Point anchor_{};
    wui::Size available_{1920.0f, 1080.0f};
    std::vector<std::wstring> values_;
    std::vector<Row> rows_;
    std::wstring activeValue_;
    std::wstring query_;
    Choose choose_;
    std::function<void()> onClosed_;
    wui::Rect bounds_{};
    wui::Rect listRect_{};
    std::shared_ptr<wui::TextBox> searchBox_;
    bool filterActive_ = false;
    bool active_ = true;
    bool barDrag_ = false;
    bool searchDrag_ = false;
    float barGrab_ = 0.0f;
    int scrollRow_ = 0;
    int visibleRows_ = 1;
    int hovered_ = -1;
};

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
    PublishScroll();
    Invalidate(wui::AffectsRender);
}

void DocumentView::SetZoom(float zoom) {
    zoom = std::clamp(zoom, 0.25f, 4.0f);
    if (std::fabs(zoom - zoom_) < 0.001f) return;
    // Manual zoom wins until the next book/mode/resize event. A reflowable book
    // has no width fit to cancel: it always fills the pane.
    if (!IsFlowDoc()) {
        pendingFitWidth_ = false;
        pendingFitPage_ = false;
    }
    const float ratio = zoom / zoom_;
    zoom_ = zoom;
    writing_ = true;
    SetSlotValue(slotZoom_, wui::Value::Number(zoom), true);
    writing_ = false;
    if (Mode() == 2) { // continuous: keep the reading position anchored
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
    ClampScrollX();
}

float DocumentView::MaxScroll() const {
    // A reflow page is laid out to the pane and drawn without the shadow margin,
    // so at 100% it fits exactly; zooming in makes the page taller and scrollable.
    const float inset = IsFlowDoc() ? 0.0f : 2 * kPad;
    return std::max(0.0f, contentH_ + inset - bounds_.h);
}

void DocumentView::PublishScroll() {
    ClampScroll();
    const double current = Get<double>(slotScroll_);
    if (std::fabs(current - scroll_) < 0.01) return;
    writing_ = true;
    SetSlotValue(slotScroll_, wui::Value::Number(scroll_), true);
    writing_ = false;
}

// Bring a page into view in continuous mode. Book/mode binding changes reset the
// scroll offset; on startup ViewMode is bound AFTER PageIndex, so without this a
// restored book showed its remembered page number while the viewport sat at page 1.
void DocumentView::ScrollToPage(int page) {
    if (Mode() != 2) return;
    Layout();
    const PageBox* box = BoxFor(page);
    if (!box) return;
    scroll_ += box->rect.y - bounds_.y - (IsFlowDoc() ? 0.0f : kPad);
    PublishScroll();
    Layout();
}

void DocumentView::ScrollBy(float delta) {
    scroll_ += delta;
    PublishScroll();
    Layout();
    UpdatePageFromScroll();
    Invalidate(wui::AffectsRender);
}

int DocumentView::PageStep() const { return Mode() == 1 ? 2 : 1; }

void DocumentView::UpdatePageFromScroll() {
    if (Mode() != 2 || boxes_.empty()) return;
    const float visibleTop = bounds_.y + 4.0f;
    // Boxes are sorted top-to-bottom; the pinned grid chrome is appended last.
    // Binary search instead of scanning every page on each drag/wheel event.
    size_t lo = 0;
    size_t hi = boxes_.size();
    if (hi > 0 && boxes_.back().chrome) --hi;
    while (lo < hi) {
        const size_t mid = lo + (hi - lo) / 2;
        if (boxes_[mid].rect.Bottom() <= visibleTop) lo = mid + 1;
        else hi = mid;
    }
    int page = lo > 0 ? boxes_[lo - 1].page : boxes_.front().page;
    if (lo < boxes_.size() && !boxes_[lo].chrome) page = boxes_[lo].page;
    PublishPage(page);
}

wui::Rect DocumentView::ScrollbarTrack() const {
    return wui::Rect{bounds_.Right() - kScrollbarWidth - kScrollbarInset,
                     bounds_.y + kScrollbarInset, kScrollbarWidth,
                     std::max(0.0f, bounds_.h - kScrollbarInset * 2.0f)};
}

bool DocumentView::ShowPageProgress() const {
    if (Mode() == 2) return false;
    auto book = CurrentBook();
    if (!book || !book->doc) return false;
    return book->doc->PageCount() > PageStep();
}

void DocumentView::SetPageFromProgress(float t) {
    if (Mode() == 2) return;
    auto book = CurrentBook();
    if (!book || !book->doc) return;
    const int count = book->doc->PageCount();
    if (count < 1) return;
    const int visible = std::min(PageStep(), count);
    const int maxStart = std::max(1, count - visible + 1);
    const int page = 1 + static_cast<int>(std::lround(
        std::clamp(t, 0.0f, 1.0f) * static_cast<float>(maxStart - 1)));
    if (page != page_) SetPage(page);
}

float DocumentView::ScrollbarThumbHeight() const {
    const wui::Rect track = ScrollbarTrack();
    if (track.h <= 0) return 0;
    if (ShowPageProgress()) {
        auto book = CurrentBook();
        const int count = book && book->doc ? book->doc->PageCount() : 0;
        if (count < 1) return 0;
        const int visible = std::min(PageStep(), count);
        return std::max(24.0f, track.h * (static_cast<float>(visible) /
                                           static_cast<float>(count)));
    }
    const float maxScroll = MaxScroll();
    if (maxScroll <= 0) return 0;
    return std::max(24.0f, track.h * (bounds_.h / (bounds_.h + maxScroll)));
}

float DocumentView::ScrollbarThumbTop() const {
    const wui::Rect track = ScrollbarTrack();
    const float thumbH = ScrollbarThumbHeight();
    const float travel = std::max(0.0f, track.h - thumbH);
    float t = 0.0f;
    if (ShowPageProgress()) {
        auto book = CurrentBook();
        const int count = book && book->doc ? book->doc->PageCount() : 0;
        const int visible = std::min(PageStep(), std::max(1, count));
        const int maxStart = std::max(1, count - visible + 1);
        t = maxStart > 1
            ? static_cast<float>(std::clamp(page_, 1, count) - 1) /
                  static_cast<float>(maxStart - 1)
            : 0.0f;
    } else if (MaxScroll() > 0) {
        t = std::clamp(scroll_ / MaxScroll(), 0.0f, 1.0f);
    }
    t = std::clamp(t, 0.0f, 1.0f);
    return track.y + travel * t;
}

void DocumentView::Layout() {
    auto book = CurrentBook();
    if (!book || !book->doc) {
        boxes_.clear();
        contentH_ = 0;
        layoutValid_ = false;
        return;
    }
    SyncViewport(); // a reflowable book may change its page count here
    if (IsGridDoc()) { ClampScrollX(); ApplyGridOffset(); }
    const int count = book->doc->PageCount();
    if (count < 1) {
        boxes_.clear();
        contentH_ = 0;
        layoutValid_ = false;
        return;
    }
    const float zoom = ViewScale();
    const bool flow = IsFlowDoc();
    const bool grid = IsGridDoc();
    if (layoutValid_ && layoutDoc_ == book->doc.get() &&
        layoutMode_ == Mode() && layoutCount_ == count &&
        std::fabs(layoutZoom_ - zoom) < 0.0001f &&
        std::fabs(layoutBoundsW_ - bounds_.w) < 0.01f &&
        std::fabs(layoutBoundsH_ - bounds_.h) < 0.01f &&
        layoutGrid_ == grid && layoutFlow_ == flow &&
        (Mode() == 2 || layoutPage_ == page_)) {
        // Only the scroll offset changed: slide the existing boxes. This is
        // what wheel and scrollbar drags hit on huge sheets.
        const float delta = layoutScroll_ - scroll_;
        if (std::fabs(delta) >= 0.001f)
            for (auto& box : boxes_)
                if (!box.chrome) box.rect.y += delta;
        layoutScroll_ = scroll_;
        return;
    }
    boxes_.clear();
    contentH_ = 0;
    const float chromeH = grid ? book->doc->GridChromeHeight() * zoom : 0.0f;
    // Flow pages butt against each other in continuous mode so scrolling reads
    // as one column; PDF pages keep the paper gap.
    const float gap = flow ? 0.0f : kGap;
    auto add = [&](int page, float x, float y) {
        const wui::Size s = book->doc->PageSize(page, zoom);
        boxes_.push_back(PageBox{page, wui::Rect{x, y, s.w, s.h}});
        return s.h;
    };

    if (Mode() == 2) { // Continuous: every page in one vertical strip
        float y = 0;
        if (grid) {
            // The page chrome (column letters + frozen rows) is pinned once by
            // the overlay below. Stack pages by their data height only; their
            // page-local chrome region is clipped away when painted.
            for (int p = 1; p <= count; ++p) {
                const wui::Size s = book->doc->PageSize(p, zoom);
                add(p, bounds_.x, y);
                y += std::max(0.0f, s.h - chromeH);
            }
            contentH_ = chromeH + y;
        } else {
            for (int p = 1; p <= count; ++p) {
                const wui::Size s = book->doc->PageSize(p, zoom);
                const float x = bounds_.x + (bounds_.w - s.w) / 2.0f;
                add(p, x, y);
                y += s.h + gap;
            }
            contentH_ = y > 0 ? y - gap : 0;
        }
    } else if (Mode() == 1) { // Two pages: PageIndex is the left page
        const int left = std::clamp(page_, 1, count);
        const int right = left + 1;
        const wui::Size a = book->doc->PageSize(left, zoom);
        wui::Size b;
        if (right <= count) b = book->doc->PageSize(right, zoom);
        const float total = a.w + (b.w > 0 ? kGap + b.w : 0.0f);
        const float x0 = grid ? bounds_.x
                                     : bounds_.x + (bounds_.w - total) / 2.0f;
        add(left, x0, 0);
        if (b.w > 0) add(right, x0 + a.w + kGap, 0);
        contentH_ = std::max(a.h, b.h);
    } else { // Single page
        const wui::Size s = book->doc->PageSize(page_, zoom);
        add(page_, grid ? bounds_.x
                               : bounds_.x + (bounds_.w - s.w) / 2.0f, 0);
        contentH_ = s.h;
    }
    // Flow pages already carry their own margins, so they start at the pane's
    // edge; PDF pages keep the small drop shadow margin.
    const float topInset = flow ? 0.0f : kPad;
    for (auto& box : boxes_) box.rect.y += bounds_.y + topInset - scroll_;
    if (grid && chromeH > 0.0f) {
        const wui::Size s = book->doc->PageSize(1, zoom);
        PageBox chrome;
        chrome.page = 1;
        chrome.chrome = true;
        chrome.rect = wui::Rect{bounds_.x, bounds_.y + topInset, s.w, chromeH};
        boxes_.push_back(chrome);
    }
    layoutValid_ = true;
    layoutDoc_ = book->doc.get();
    layoutMode_ = Mode();
    layoutCount_ = count;
    layoutPage_ = page_;
    layoutZoom_ = zoom;
    layoutBoundsW_ = bounds_.w;
    layoutBoundsH_ = bounds_.h;
    layoutScroll_ = scroll_;
    layoutGrid_ = grid;
    layoutFlow_ = flow;
}

const DocumentView::PageBox* DocumentView::BoxFor(int page) const {
    for (const auto& b : boxes_) if (!b.chrome && b.page == page) return &b;
    return nullptr;
}

const DocumentView::PageBox* DocumentView::ChromeBox() const {
    for (const auto& b : boxes_) if (b.chrome) return &b;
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

// Zoom that fits one page (or a two-page spread) inside the paged viewport.
// Continuous mode fits width; single/two-page modes need the whole sheet visible
// so no scrollbar appears at the default zoom.
float DocumentView::FitPageZoom() const {
    auto book = CurrentBook();
    if (!book || !book->doc || book->doc->PageCount() < 1) return 0.0f;
    if (IsFlowDoc()) return 1.0f;
    const int count = book->doc->PageCount();
    const int page = std::clamp(page_, 1, count);
    float baseW = 0.0f;
    float baseH = 0.0f;
    if (Mode() == 1) {
        const int left = page;
        const int right = left + 1;
        const wui::Size a = book->doc->PageSize(left, 1.0f);
        wui::Size b;
        if (right <= count) b = book->doc->PageSize(right, 1.0f);
        baseW = a.w + (b.w > 0 ? kGap + b.w : 0.0f);
        baseH = std::max(a.h, b.h);
    } else {
        const wui::Size s = book->doc->PageSize(page, 1.0f);
        baseW = s.w;
        baseH = s.h;
    }
    if (baseW <= 1.0f || baseH <= 1.0f ||
        bounds_.w <= 2 * kPad || bounds_.h <= 2 * kPad) return 0.0f;
    return std::clamp(std::min((bounds_.w - 2 * kPad) / baseW,
                               (bounds_.h - 2 * kPad) / baseH),
                      0.25f, 4.0f);
}

// A reflowable document (EPUB) lays its text out against the reading pane, but
// its finished pages behave like PDF pages: zoom magnifies the page instead of
// changing the type size, so page breaks and page numbers stay put.
bool DocumentView::IsFlowDoc() const {
    auto book = CurrentBook();
    return book && book->doc && book->doc->Reflowable();
}

bool DocumentView::IsGridDoc() const {
    auto book = CurrentBook();
    return book && book->doc && book->doc->IsGrid();
}

float DocumentView::MaxScrollX() const {
    auto book = CurrentBook();
    if (!IsGridDoc() || bounds_.w <= 1.0f) return 0.0f;
    const float contentW = book->doc->GridWidth(ViewScale());
    return std::max(0.0f, contentW - bounds_.w);
}

void DocumentView::ClampScrollX() {
    scrollX_ = std::clamp(scrollX_, 0.0f, MaxScrollX());
}

void DocumentView::ApplyGridOffset() {
    auto book = CurrentBook();
    if (!IsGridDoc()) return;
    const float z = ViewScale();
    book->doc->SetGridOffset(scrollX_ / std::max(0.1f, z), z);
}

wui::Rect DocumentView::HScrollbarTrack() const {
    return wui::Rect{bounds_.x + kScrollbarInset,
                     bounds_.Bottom() - kScrollbarWidth - kScrollbarInset,
                     std::max(0.0f, bounds_.w - kScrollbarInset * 2.0f),
                     kScrollbarWidth};
}

float DocumentView::HScrollbarThumbWidth() const {
    const wui::Rect track = HScrollbarTrack();
    if (track.w <= 0 || MaxScrollX() <= 0) return 0;
    return std::max(24.0f, track.w * (bounds_.w / (bounds_.w + MaxScrollX())));
}

float DocumentView::HScrollbarThumbLeft() const {
    const wui::Rect track = HScrollbarTrack();
    const float thumbW = HScrollbarThumbWidth();
    const float travel = std::max(0.0f, track.w - thumbW);
    const float t = MaxScrollX() > 0 ? std::clamp(scrollX_ / MaxScrollX(), 0.0f, 1.0f) : 0.0f;
    return track.x + travel * t;
}

float DocumentView::ViewScale() const { return Zoom(); }

void DocumentView::FlowViewport(float& w, float& h) const {
    w = std::max(80.0f, bounds_.w);
    h = std::max(80.0f, bounds_.h);
    if (Mode() == 1) // a spread shows two columns, each with half the pane
        w = std::max(80.0f, (bounds_.w - kGap) * 0.5f);
}

void DocumentView::SyncViewport() {
    auto book = CurrentBook();
    if (!book || !book->doc || !book->doc->Reflowable()) return;
    if (bounds_.w < 2.0f || bounds_.h < 2.0f) return;
    float w = 0, h = 0;
    FlowViewport(w, h);
    const int count = book->doc->PageCount();
    const int page = std::clamp(page_, 1, std::max(1, count));
    // Remember where we are in the text, reflow, then translate that anchor back
    // into a page: page numbers alone would point at different text after a
    // resize. Zoom is not part of the layout -- it magnifies the finished page.
    const TextAnchor anchor = book->doc->AnchorAtPage(page);
    book->doc->SetViewport(w, h, 1.0f);
    const int mapped = book->doc->PageAtAnchor(anchor);
    if (mapped > 0 && mapped != page_) PublishPage(mapped);
}

// Publishes a new zoom to the slot and keeps the reading position anchored: the
// scroll offset scales with the zoom so continuous mode stays on the same text.
void DocumentView::ApplyZoom(float zoom) {
    if (zoom <= 0.0f || std::fabs(zoom - Zoom()) < 0.001f) return;
    scroll_ *= zoom / Zoom();
    zoom_ = zoom;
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
    const float oldHeight = bounds_.h;
    Widget::Arrange(finalRect);
    if (IsFlowDoc()) {
        // Calibre-style: the book re-lays itself out for the new pane while the
        // type size the reader picked stays put. No width fit, no page scaling.
        SyncViewport();
    } else if (Mode() == 2) {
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
    } else {
        // Single/two-page modes: fit the whole sheet on the first layout, then
        // keep its fill fraction when the window changes size. Use the smaller
        // width/height ratio so a maximized-narrow window cannot leave the page
        // taller than the viewport and grow a scrollbar.
        if (firstLayout || fittedHeight_ <= 1.0f) {
            pendingFitPage_ = true;
            ApplyZoom(FitPageZoom());
        } else if (std::fabs(finalRect.w - oldWidth) > 0.5f ||
                   std::fabs(finalRect.h - oldHeight) > 0.5f) {
            const float ratio = std::min(finalRect.w / std::max(1.0f, oldWidth),
                                         finalRect.h / std::max(1.0f, oldHeight));
            ApplyZoom(Zoom() * ratio);
        }
        fittedWidth_ = finalRect.w;
        fittedHeight_ = finalRect.h;
    }
    Layout();
    ClampScroll();
    Layout(); // recompute box y with the clamped offset
}

void DocumentView::OnPaint(wui::PaintCtx& ctx, const wui::ThemePalette& palette) {
    // Continuous-mode width fit can be armed before the ViewMode binding syncs
    // (first Arrange runs with the default mode) -- settle it on the first
    // frame, when the book, mode and view size are all known.
    if (pendingFitWidth_ && Mode() == 2 && !IsFlowDoc()) {
        pendingFitWidth_ = false;
        ApplyZoom(FitWidthZoom());
        // The first layout may have run before the ViewMode binding synced, so the
        // mode-change re-anchor above had no boxes yet. Finish it here.
        ScrollToPage(page_);
    } else if (pendingFitPage_ && Mode() != 2 && !IsFlowDoc()) {
        // Same binding-order fallback for paged modes: the first Arrange can
        // run before the document/mode slots settle.
        pendingFitPage_ = false;
        ApplyZoom(FitPageZoom());
        scroll_ = 0;
        PublishScroll();
    }
    const wui::Color bg = Get<wui::Color>(slotBackground_);
    ctx.FillRect(bounds_, bg.a > 0 ? wui::ResolveColor(bg, palette)
                                      : wui::ResolveColor(wui::Color{0, 0, 0, 1, wui::Token::AppBackground}, palette));
    auto book = CurrentBook();
    Layout();
    if (IsGridDoc()) ApplyGridOffset();
    // Reflowable pages are already in DIP at the requested type size; PDF pages
    // still need the zoom factor to map points to screen pixels.
    const float scale = ViewScale();
    const bool gridDoc = IsGridDoc();
    const float chromeH = gridDoc && book && book->doc
        ? book->doc->GridChromeHeight() * scale : 0.0f;
    const float gridFrozenW = gridDoc && book && book->doc
        ? book->doc->GridFrozenWidth() * scale : 0.0f;
    ctx.PushClip(bounds_);

    auto paintInk = [&](const std::vector<wui::Point>& pts, const wui::Color& c,
                        float width, int tip, const wui::Rect& origin) {
        if (pts.empty()) return;
        // Chaikin subdivision turns the sampled polyline into a smooth stroke.
        // Keep the original points in the sidecar; smoothing is a paint concern.
        std::vector<wui::Point> smooth = pts;
        for (int pass = 0; pass < 2 && smooth.size() > 2; ++pass) {
            std::vector<wui::Point> next;
            next.reserve(smooth.size() * 2);
            next.push_back(smooth.front());
            for (size_t i = 0; i + 1 < smooth.size(); ++i) {
                const wui::Point& a = smooth[i];
                const wui::Point& b = smooth[i + 1];
                next.push_back({a.x * 0.75f + b.x * 0.25f, a.y * 0.75f + b.y * 0.25f});
                next.push_back({a.x * 0.25f + b.x * 0.75f, a.y * 0.25f + b.y * 0.75f});
            }
            next.push_back(smooth.back());
            smooth.swap(next);
        }

        for (size_t p = 1; p < smooth.size(); ++p) {
            const wui::Point p0{origin.x + smooth[p - 1].x * scale,
                                origin.y + smooth[p - 1].y * scale};
            const wui::Point p1{origin.x + smooth[p].x * scale,
                                origin.y + smooth[p].y * scale};
            if (tip == 1) { // square nib: axis-aligned quad per segment
                const float hw = width * 0.5f;
                ctx.FillRect(wui::Rect{std::min(p0.x, p1.x) - hw,
                                       std::min(p0.y, p1.y) - hw,
                                       std::fabs(p1.x - p0.x) + width,
                                       std::fabs(p1.y - p0.y) + width}, c);
            } else {
                ctx.DrawLine(p0, p1, c, width);
                ctx.FillEllipse(wui::Rect{p1.x - width * 0.5f, p1.y - width * 0.5f,
                                          width, width}, c); // round joint
            }
        }
    };

    auto paintHighlight = [&](const std::vector<wui::Rect>& quads, const wui::Color& c,
                              const wui::Rect& origin) {
        if (quads.empty()) return;
        // PDF text quads hug the glyph boxes. A marker stroke should have one
        // uniform height per line, centred on the text, with rounded ends.
        float pageBand = 0.0f;
        for (const auto& q : quads) pageBand = std::max(pageBand, q.h);
        pageBand = std::clamp(pageBand * 1.6f, 8.0f, 22.0f);
        const float band = pageBand * scale;

        std::vector<wui::Rect> bands;
        for (const auto& q : quads) {
            const float centre = origin.y + (q.y + q.h * 0.5f) * scale;
            const wui::Rect r{origin.x + q.x * scale, centre - band * 0.5f, q.w * scale, band};
            if (!bands.empty() && std::fabs(bands.back().y - r.y) < 2.0f &&
                r.x <= bands.back().Right() + 3.0f) {
                bands.back().w = r.Right() - bands.back().x;
            } else {
                bands.push_back(r);
            }
        }
        for (const auto& r : bands) {
            ctx.FillRoundRect(r, std::min(band * 0.5f, 5.0f), c);
        }
    };

    for (const auto& box : boxes_) {
        const wui::Rect r = box.rect;
        if (r.Right() < bounds_.x || r.x > bounds_.Right() ||
            r.Bottom() < bounds_.y || r.y > bounds_.Bottom()) continue;
        if (!book || !book->doc) continue;
        const wui::Size s = book->doc->PageSize(box.page, scale);
        const wui::Rect dest{r.x, r.y, s.w, s.h};
        const auto page = book->doc->RenderPage(box.page, scale, DeviceScale());
        if (page && page->flow) {
            auto paintFlow = [&](int gridPass) {
                // EPUB: no PDFium bitmap — the flow layout paints its own text.
                ctx.FillRect(dest, wui::Color{1.0f, 1.0f, 1.0f, 1.0f});
                // Note/sidebar frames sit behind the text.
                for (const auto& frame : page->boxes) {
                    const wui::Rect r{dest.x + frame.rect.x * scale,
                                      dest.y + frame.rect.y * scale,
                                      frame.rect.w * scale, frame.rect.h * scale};
                    if ((frame.fill >> 24) != 0) ctx.FillRect(r, ArgbToColor(frame.fill));
                    if (frame.borderWidth > 0 && (frame.border >> 24) != 0)
                        ctx.StrokeRect(r, ArgbToColor(frame.border),
                                       std::max(1.0f, frame.borderWidth * scale), 0.0f);
                }
                for (const auto& image : page->images) {
                    if (!image.bitmap || !image.bitmap->Valid()) continue;
                    ctx.DrawBitmap(image.bitmap.get(),
                                   wui::Rect{dest.x + image.rect.x * scale,
                                             dest.y + image.rect.y * scale,
                                             image.rect.w * scale, image.rect.h * scale});
                }
                auto paintRules = [&](const std::vector<wui::Rect>& rules) {
                    for (const auto& rule : rules) {
                        // Each grid page carries the 2-DIP frozen-row divider.
                        // In continuous mode that divider lands on every page
                        // seam, where it doubled the normal 1-DIP gridline and
                        // looked like one thick row every rowsPerBand rows.
                        // The pinned chrome overlay already draws the divider;
                        // page-local copies are redundant for non-chrome boxes.
                        if (gridDoc && !box.chrome && Mode() == 2 &&
                            rule.h >= 1.5f && rule.w >= 1.5f) continue;
                        ctx.FillRect(wui::Rect{dest.x + rule.x * scale, dest.y + rule.y * scale,
                                               std::max(1.0f, rule.w * scale),
                                               std::max(1.0f, rule.h * scale)},
                                     wui::Color{0.72f, 0.74f, 0.78f, 1.0f});
                    }
                };
                if (gridPass == 2) {
                    paintRules(page->frontRules);
                } else if (gridPass == 1) {
                    paintRules(page->rules);
                } else {
                    paintRules(page->rules);
                    paintRules(page->frontRules);
                }
                for (const auto& span : page->spans) {
                    if (!span.paint) continue;
                    if (gridPass == 1 && span.gridFrozen) continue;
                    if (gridPass == 2 && !span.gridFrozen) continue;
                    // Draw into the rest of the line, not into the tightly measured
                    // span box: DWrite word-wraps at the rect edge, and a rounded
                    // measurement would push the last word onto a second line inside
                    // the box -- visibly overlapping the next line.
                    const float x = dest.x + span.rect.x * scale;
                    const float y = dest.y + span.rect.y * scale;
                    float width = std::max(span.rect.w * scale + 1.0f, dest.Right() - x);
                    const float height = span.rect.h * scale;
                    const float clipW = span.clipWidth > 0
                        ? std::max(1.0f, span.clipWidth * scale) : 0.0f;
                    if (span.wrapText && clipW > 0) width = clipW;
                    // DOCX highlight / character shading sits behind the glyphs.
                    // EPUB spans leave background == 0, so nothing changes for them.
                    if ((span.background >> 24) != 0)
                        ctx.FillRect(wui::Rect{x, y, span.rect.w * scale, height},
                                     ArgbToColor(span.background));
                    if (clipW > 0)
                        ctx.PushClip(wui::Rect{x, y, clipW, height});
                    const wui::TextAlign textAlign = span.align == 1
                        ? wui::TextAlign::Center
                        : (span.align == 2 ? wui::TextAlign::Right : wui::TextAlign::Left);
                    ctx.DrawText(span.text, wui::Rect{x, y, width, height},
                                 ArgbToColor(span.color), span.fontSize * scale, span.weight,
                                 textAlign, span.family, span.italic);
                    // Underline / strike-through are drawn as rules in the span's
                    // own colour (annotations add their coloured marks on top).
                    const wui::Color lineColor = ArgbToColor(span.color);
                    if (span.underline)
                        ctx.DrawLine(wui::Point{x, y + height - std::max(1.0f, 1.0f * scale)},
                                     wui::Point{x + span.rect.w * scale,
                                                y + height - std::max(1.0f, 1.0f * scale)},
                                     lineColor, std::max(1.0f, 1.0f * scale));
                    if (span.strike) {
                        const float mid = y + height * 0.55f;
                        ctx.DrawLine(wui::Point{x, mid},
                                     wui::Point{x + span.rect.w * scale, mid},
                                     lineColor, std::max(1.0f, 1.0f * scale));
                    }
                    if (clipW > 0) ctx.PopClip();
                }
            };

            if (gridDoc) {
                const wui::Rect viewClip = box.chrome
                    ? wui::Rect{dest.x, dest.y, dest.w, chromeH}
                    : wui::Rect{dest.x, dest.y + chromeH, dest.w,
                                std::max(0.0f, dest.h - chromeH)};
                const float frozen = std::clamp(gridFrozenW, 0.0f, dest.w);
                if (viewClip.h > 0.0f) {
                    if (frozen > 0.0f && frozen < dest.w) {
                        const wui::Rect leftClip{dest.x, viewClip.y, frozen, viewClip.h};
                        const wui::Rect rightClip{dest.x + frozen, viewClip.y,
                                                  dest.w - frozen, viewClip.h};
                        ctx.PushClip(viewClip);
                        // Non-frozen columns scroll underneath the frozen panel;
                        // clip them at its edge so their glyphs never show through
                        // transparent frozen cells.
                        ctx.PushClip(rightClip);
                        paintFlow(1);
                        ctx.PopClip();
                        // Opaque panel first, then the frozen columns on top.
                        ctx.FillRect(leftClip, wui::Color{1.0f, 1.0f, 1.0f, 1.0f});
                        ctx.PushClip(leftClip);
                        paintFlow(2);
                        ctx.PopClip();
                        ctx.PopClip();
                    } else {
                        ctx.PushClip(viewClip);
                        paintFlow(0);
                        ctx.PopClip();
                    }
                }
            } else {
                paintFlow(0);
            }
        } else if (page && page->bitmap.Valid()) {
            ctx.DrawBitmap(&page->bitmap, dest);
        }
        if (!gridDoc)
            ctx.StrokeRect(dest, wui::Color{0.35f, 0.35f, 0.38f, 1.0f}, 1.0f, 0.0f);

        if (!book->annotations) continue;
        const auto& list = *book->annotations->List();
        for (size_t i = 0; i < list.Count(); ++i) {
            auto a = list.At(i);
            if (a->page != box.page) continue;
            if (a->kind == AnnotationKind::Ink) {
                // Freehand stroke: polyline in page points, drawn per segment so
                // it scales with zoom and stays above the page bitmap.
                paintInk(a->points, ArgbToColor(a->color, 0.95f),
                         std::max(1.0f, a->strokeWidth * scale), a->inkTip, dest);
                continue;
            }
            const wui::Color c = ArgbToColor(a->color, a->kind == pent::AnnotationKind::Highlight ? 0.35f : 0.75f);
            if (a->kind == AnnotationKind::Highlight) {
                paintHighlight(a->quads, c, dest);
            } else {
                for (const auto& q : a->quads) {
                    wui::Rect qr{dest.x + q.x * scale, dest.y + q.y * scale,
                                 q.w * scale, q.h * scale};
                    if (a->kind == AnnotationKind::Underline)
                        qr = wui::Rect{qr.x, qr.Bottom() - 2, qr.w, 2};
                    else if (a->kind == AnnotationKind::StrikeThrough)
                        qr = wui::Rect{qr.x, qr.y + qr.h * 0.5f - 1, qr.w, 2};
                    ctx.FillRect(qr, c);
                }
            }
            if (a->kind == AnnotationKind::Note) {
                const wui::Rect mark{dest.Right() - 16, dest.y + 8, 10, 10};
                if (a->quads.empty() && a->markerShape == 1)
                    ctx.FillEllipse(mark, ArgbToColor(a->color));
                else if (a->quads.empty())
                    ctx.FillRect(mark, ArgbToColor(a->color));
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
                ctx.FillRect(wui::Rect{box->rect.x + q.x * scale, box->rect.y + q.y * scale,
                                       q.w * scale, q.h * scale}, c);
            }
        }
    }

    if (inkActive_ && !inkPoints_.empty()) {
        if (const PageBox* box = BoxFor(inkPage_)) {
            auto liveBook = CurrentBook();
            const uint32_t argb = liveBook ? liveBook->inkColor : 0xFF2563EB;
            const float width = std::max(1.0f,
                (liveBook ? (liveBook->inkWidth == 0 ? 1.2f : liveBook->inkWidth == 2 ? 4.0f : 2.2f) : 2.2f) * scale);
            paintInk(inkPoints_, ArgbToColor(argb, 0.95f), width,
                     liveBook ? liveBook->inkTip : 0, box->rect);
        }
    }

    if (book && !book->selection.Empty()) {
        const PageBox* box = (book->selection.grid && book->selection.gridPinned)
            ? ChromeBox() : BoxFor(book->selection.page);
        if (box) {
            const wui::Color sel = wui::ResolveColor(wui::Color{0, 0, 0, 0.32f, wui::Token::Selection}, palette);
            for (const auto& q : book->selection.quads) {
                ctx.FillRect(wui::Rect{box->rect.x + q.x * scale, box->rect.y + q.y * scale,
                                       q.w * scale, q.h * scale}, sel);
            }
        }
    }
    ctx.PopClip();

    // Right-edge scrollbar, drawn by the view because PaintCtx has no native one.
    if (ShowPageProgress() || MaxScroll() > 0) {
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
    // Bottom scrollbar for the spreadsheet grid (horizontal navigation).
    if (IsGridDoc() && MaxScrollX() > 0) {
        const wui::Rect track = HScrollbarTrack();
        const wui::Color trackColor =
            wui::ResolveColor(wui::Color{0, 0, 0, 1, wui::Token::CardBorder}, palette);
        ctx.FillRoundRect(track, kScrollbarWidth * 0.5f,
                          wui::Color{trackColor.r, trackColor.g, trackColor.b, 0.35f});
        const wui::Rect thumb{HScrollbarThumbLeft(), track.y, HScrollbarThumbWidth(),
                              kScrollbarWidth};
        const wui::Color thumbColor =
            wui::ResolveColor(wui::Color{0, 0, 0, 1, wui::Token::TextSecondary}, palette);
        ctx.FillRoundRect(thumb, kScrollbarWidth * 0.5f,
                          wui::Color{thumbColor.r, thumbColor.g, thumbColor.b, 0.6f});
    }
}

wui::Point DocumentView::ToPagePoint(const wui::Point& local, const PageBox& box) const {
    const float z = ViewScale();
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

void DocumentView::UpdateGridSelection(const PageBox& box, int anchorRow, int anchorCol,
                                       int row, int col, bool pinned) {
    auto book = CurrentBook();
    if (!book || !book->doc) return;
    auto& sel = book->selection;
    sel.page = box.page;
    sel.start = 0;
    sel.end = 1;
    sel.grid = true;
    sel.gridPinned = pinned;
    sel.gridRow1 = std::min(anchorRow, row);
    sel.gridRow2 = std::max(anchorRow, row);
    sel.gridCol1 = std::min(anchorCol, col);
    sel.gridCol2 = std::max(anchorCol, col);
    sel.quads = book->doc->GridSelectionRects(box.page, sel.gridRow1, sel.gridCol1,
                                              sel.gridRow2, sel.gridCol2);
    sel.text = book->doc->GridSelectionText(box.page, sel.gridRow1, sel.gridCol1,
                                            sel.gridRow2, sel.gridCol2);
}

void DocumentView::PublishSelection() {
    auto book = CurrentBook();
    if (!book || book->selection.Empty()) return;
    writing_ = true;
    SetSlotValue(slotSelText_, wui::Value::Text(book->selection.text), true);
    SetSlotValue(slotSelSeq_, wui::Value::Number(static_cast<double>(++publishedSeq_)), true);
    writing_ = false;
}

void DocumentView::ShowMenuAt(const wui::Point& local,
                              std::vector<wui::PopupMenuItem> items) {
    retiredLayer_.reset();
    ownedLayer_ = wui::MakeMenuLayer(std::move(items), ToWindow(local), [this] {
        if (!ownedLayer_) return;
        if (wui::Widget* r = Root(); r != nullptr && r->Overlay() == ownedLayer_.get())
            r->SetOverlay(nullptr);
        retiredLayer_ = std::move(ownedLayer_);
    });
    if (!ownedLayer_) return;
    SetOverlay(ownedLayer_.get());
    Invalidate(wui::AffectsRender);
}

void DocumentView::RefreshGrid(bool resetPage) {
    auto book = CurrentBook();
    const int count = book && book->doc ? book->doc->PageCount() : 0;
    if (resetPage || (count > 0 && page_ > count)) {
        PublishPage(1);
        scroll_ = 0.0f;
        PublishScroll();
    }
    layoutValid_ = false;
    Layout();
    Invalidate(wui::AffectsRender);
}

void DocumentView::RefreshGridColumns() {
    auto book = CurrentBook();
    if (!book || !book->doc || !book->doc->IsGrid()) return;
    if (Mode() != 2) {
        layoutValid_ = false;
        Layout();
        Invalidate(wui::AffectsRender);
        return;
    }
    // Page heights depend only on rows, so a column-width change only needs the
    // page widths and horizontal scroll range updated. Avoid rebuilding all
    // 30k+ virtual page boxes while the user drags a column boundary.
    const float width = book->doc->GridWidth(ViewScale());
    for (auto& box : boxes_) box.rect.w = width;
    ClampScrollX();
    ApplyGridOffset();
    Invalidate(wui::AffectsRender);
}

wui::PointerCursor DocumentView::Cursor() const {
    if (colResize_ >= 0) return wui::PointerCursor::HorizontalResize;
    if (rowResize_ >= 0) return wui::PointerCursor::VerticalResize;
    return wui::PointerCursor::Default;
}

wui::PointerCursor DocumentView::CursorAt(const wui::Point& local) const {
    if (colResize_ >= 0) return wui::PointerCursor::HorizontalResize;
    if (rowResize_ >= 0) return wui::PointerCursor::VerticalResize;
    auto book = CurrentBook();
    if (!book || !book->doc || !book->doc->IsGrid()) return wui::PointerCursor::Default;
    auto classify = [&](const PageBox& box) -> wui::PointerCursor {
        auto* doc = const_cast<IDocument*>(book->doc.get());
        doc->RenderPage(box.page, ViewScale(), DeviceScale());
        const wui::Point pt = ToPagePoint(local, box);
        if (doc->GridColumnBoundaryAt(box.page, pt) >= 0)
            return wui::PointerCursor::HorizontalResize;
        if (doc->GridRowBoundaryAt(box.page, pt) >= 0)
            return wui::PointerCursor::VerticalResize;
        return wui::PointerCursor::Default;
    };
    if (const PageBox* chrome = ChromeBox(); chrome && chrome->rect.Contains(local))
        return classify(*chrome);
    const float gridChrome = book->doc->GridChromeHeight() * ViewScale();
    for (const auto& box : boxes_) {
        if (box.chrome || !box.rect.Contains(local)) continue;
        if (local.y < box.rect.y + gridChrome) continue;
        return classify(box);
    }
    return wui::PointerCursor::Default;
}

void DocumentView::ShowFilterMenu(const wui::Point& local, int col) {
    auto book = CurrentBook();
    if (!book || !book->doc) return;
    constexpr size_t kMaxFilterValues = 1000;
    std::vector<std::wstring> values =
        book->doc->GridColumnFilterValues(col, kMaxFilterValues + 1);
    if (values.size() > kMaxFilterValues) values.resize(kMaxFilterValues);
    const int activeCol = book->doc->GridFilterColumn();
    const std::wstring activeValue = book->doc->GridFilterValue();
    const bool filterActive = activeCol == col && !activeValue.empty();
    const wui::Rect root = Root() ? Root()->Bounds()
                                  : wui::Rect{0.0f, 0.0f, 1200.0f, 800.0f};
    retiredLayer_.reset();
    ownedLayer_ = std::make_unique<FilterPickerLayer>(
        ToWindow(local), wui::Size{root.w, root.h}, std::move(values),
        filterActive, activeValue,
        [this, col](bool all, const std::wstring& value) {
            auto current = CurrentBook();
            if (current && current->doc) {
                if (all) current->doc->ClearGridFilter();
                else current->doc->SetGridFilter(col, value);
            }
            RefreshGrid(true);
        },
        [this] {
            if (!ownedLayer_) return;
            if (wui::Widget* r = Root();
                r != nullptr && r->Overlay() == ownedLayer_.get())
                r->SetOverlay(nullptr);
            retiredLayer_ = std::move(ownedLayer_);
        });
    SetOverlay(ownedLayer_.get());
    Invalidate(wui::AffectsRender);
}

void DocumentView::ShowHeaderMenu(const wui::Point& local, bool column, int index) {
    std::vector<wui::PopupMenuItem> items;
    if (column) {
        wui::PopupMenuItem fit;
        fit.text = L"自适应列宽";
        fit.enabled = index >= 0;
        fit.invoke = [this, index]() {
            auto book = CurrentBook();
            if (book && book->doc && book->doc->AutoFitGridColumn(index))
                RefreshGridColumns();
        };
        items.push_back(std::move(fit));
    }
    wui::PopupMenuItem freeze;
    freeze.text = column ? L"冻结左侧列" : L"冻结以上行";
    freeze.enabled = index > 0;
    freeze.invoke = [this, column, index]() {
        auto book = CurrentBook();
        if (book && book->doc) {
            if (column) book->doc->SetGridFrozenColumns(index);
            else book->doc->SetGridFrozenRows(index);
        }
        RefreshGrid(false);
    };
    items.push_back(std::move(freeze));
    wui::PopupMenuItem unfreeze;
    unfreeze.text = column ? L"取消冻结列" : L"取消冻结行";
    unfreeze.invoke = [this, column]() {
        auto book = CurrentBook();
        if (book && book->doc) {
            if (column) book->doc->SetGridFrozenColumns(0);
            else book->doc->SetGridFrozenRows(0);
        }
        RefreshGrid(false);
    };
    items.push_back(std::move(unfreeze));
    ShowMenuAt(local, std::move(items));
}

bool DocumentView::OnContextMenuRequest(const wui::Point& local) {
    Layout();
    auto book = CurrentBook();
    if (!book || !book->doc) return false;
    auto tryBox = [&](const PageBox& box) {
        if (!box.rect.Contains(local)) return false;
        book->doc->RenderPage(box.page, ViewScale(), DeviceScale());
        const wui::Point pt = ToPagePoint(local, box);
        if (const int col = book->doc->GridFilterArrowAt(box.page, pt); col >= 0) {
            ShowFilterMenu(local, col);
            return true;
        }
        if (const int col = book->doc->GridColumnHeaderAt(box.page, pt); col >= 0) {
            ShowHeaderMenu(local, true, col);
            return true;
        }
        if (const int row = book->doc->GridRowHeaderAt(box.page, pt); row >= 0) {
            ShowHeaderMenu(local, false, row);
            return true;
        }
        return false;
    };
    if (const PageBox* chrome = ChromeBox(); chrome && tryBox(*chrome)) return true;
    for (const auto& box : boxes_) {
        if (!box.chrome && tryBox(box)) return true;
    }
    return false;
}

void DocumentView::OnPointerDown(const wui::Point& local) {
    SetFocused(true);
    Layout();
    if (IsGridDoc() && MaxScrollX() > 0 && HScrollbarTrack().Contains(local)) {
        const wui::Rect track = HScrollbarTrack();
        const float thumbW = HScrollbarThumbWidth();
        const float thumbLeft = HScrollbarThumbLeft();
        if (local.x >= thumbLeft && local.x <= thumbLeft + thumbW) {
            hscrollGrab_ = local.x - thumbLeft;
        } else {
            hscrollGrab_ = thumbW * 0.5f;
            const float travel = std::max(1.0f, track.w - thumbW);
            const float t = std::clamp((local.x - track.x - hscrollGrab_) / travel, 0.0f, 1.0f);
            scrollX_ = t * MaxScrollX();
            Layout();
        }
        hscrollDragging_ = true;
        Invalidate(wui::AffectsRender);
        return;
    }
    if ((ShowPageProgress() || MaxScroll() > 0) && ScrollbarTrack().Contains(local)) {
        const wui::Rect track = ScrollbarTrack();
        const float thumbH = ScrollbarThumbHeight();
        const float thumbTop = ScrollbarThumbTop();
        if (local.y >= thumbTop && local.y <= thumbTop + thumbH) {
            scrollbarGrab_ = local.y - thumbTop;
        } else {
            scrollbarGrab_ = thumbH * 0.5f;
            const float travel = std::max(1.0f, track.h - thumbH);
            const float t = std::clamp((local.y - track.y - scrollbarGrab_) / travel, 0.0f, 1.0f);
            if (ShowPageProgress()) {
                SetPageFromProgress(t);
            } else {
                scroll_ = t * MaxScroll();
                PublishScroll();
                Layout();
                UpdatePageFromScroll();
            }
        }
        scrollbarDragging_ = true;
        Invalidate(wui::AffectsRender);
        return;
    }
    if (auto book = CurrentBook(); book && book->doc) {
        if (const PageBox* chrome = ChromeBox()) {
            if (chrome->rect.Contains(local)) {
                book->doc->RenderPage(chrome->page, ViewScale(), DeviceScale());
                const wui::Point pt = ToPagePoint(local, *chrome);
                const int boundary = book->doc->GridColumnBoundaryAt(chrome->page, pt);
                if (boundary >= 0) {
                    colResize_ = boundary;
                    colResizeStartX_ = local.x;
                    colResizeStartWidth_ = book->doc->GridColumnWidth(boundary);
                    return;
                }
                const int rowBoundary =
                    book->doc->GridRowBoundaryAt(chrome->page, pt);
                if (rowBoundary >= 0) {
                    rowResize_ = rowBoundary;
                    rowResizeStartY_ = local.y;
                    rowResizeStartHeight_ = book->doc->GridRowHeight(rowBoundary);
                    return;
                }
                const int col = book->doc->GridFilterArrowAt(chrome->page, pt);
                if (col >= 0) {
                    ShowFilterMenu(local, col);
                    return;
                }
                int cellRow = 0, cellCol = 0;
                if (book->doc->GridCellAt(chrome->page, pt, cellRow, cellCol)) {
                    dragging_ = true;
                    gridDragging_ = true;
                    gridDragPinned_ = true;
                    gridAnchorRow_ = cellRow;
                    gridAnchorCol_ = cellCol;
                    dragPage_ = chrome->page;
                    UpdateGridSelection(*chrome, cellRow, cellCol, cellRow, cellCol, true);
                    Invalidate(wui::AffectsRender);
                    return;
                }
            }
        }
        for (const auto& box : boxes_) {
            if (box.chrome) continue;
            if (!box.rect.Contains(local)) continue;
            book->doc->RenderPage(box.page, ViewScale(), DeviceScale());
            const wui::Point pt = ToPagePoint(local, box);
            const int col = book->doc->GridFilterArrowAt(box.page, pt);
            if (col >= 0) {
                ShowFilterMenu(local, col);
                return;
            }
        }
    }
    const int tool = Tool();
    float gridChrome = 0.0f;
    if (IsGridDoc()) {
        auto book = CurrentBook();
        if (book && book->doc)
            gridChrome = book->doc->GridChromeHeight() * ViewScale();
    }
    for (const auto& box : boxes_) {
        if (box.chrome) continue;
        if (!box.rect.Contains(local)) continue;
        if (IsGridDoc() && local.y < box.rect.y + gridChrome) continue;
        if (IsGridDoc()) {
            auto book = CurrentBook();
            if (book && book->doc) {
                book->doc->RenderPage(box.page, ViewScale(), DeviceScale());
                const wui::Point pt = ToPagePoint(local, box);
                const int rowBoundary = book->doc->GridRowBoundaryAt(box.page, pt);
                if (rowBoundary >= 0) {
                    rowResize_ = rowBoundary;
                    rowResizeStartY_ = local.y;
                    rowResizeStartHeight_ = book->doc->GridRowHeight(rowBoundary);
                    return;
                }
            }
        }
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
        if (book->doc->IsGrid()) {
            int cellRow = 0, cellCol = 0;
            if (book->doc->GridCellAt(box.page, pt, cellRow, cellCol)) {
                dragging_ = true;
                gridDragging_ = true;
                gridDragPinned_ = false;
                gridAnchorRow_ = cellRow;
                gridAnchorCol_ = cellCol;
                dragPage_ = box.page;
                UpdateGridSelection(box, cellRow, cellCol, cellRow, cellCol, false);
                Invalidate(wui::AffectsRender);
            }
            return;
        }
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
    if (rowResize_ >= 0) {
        auto book = CurrentBook();
        if (book && book->doc) {
            const float height = std::clamp(
                rowResizeStartHeight_ + (local.y - rowResizeStartY_) /
                                             std::max(0.1f, ViewScale()),
                8.0f, 600.0f);
            if (std::fabs(height - book->doc->GridRowHeight(rowResize_)) > 0.25f &&
                book->doc->SetGridRowHeight(rowResize_, height)) {
                RefreshGrid(false);
            }
        }
        return;
    }
    if (colResize_ >= 0) {
        auto book = CurrentBook();
        if (book && book->doc) {
            const float width = std::clamp(
                colResizeStartWidth_ + (local.x - colResizeStartX_) / std::max(0.1f, ViewScale()),
                16.0f, 900.0f);
            if (std::fabs(width - book->doc->GridColumnWidth(colResize_)) > 0.25f &&
                book->doc->SetGridColumnWidth(colResize_, width)) {
                RefreshGridColumns();
            }
        }
        return;
    }
    if (hscrollDragging_) {
        const wui::Rect track = HScrollbarTrack();
        const float travel = std::max(1.0f, track.w - HScrollbarThumbWidth());
        const float t = std::clamp((local.x - track.x - hscrollGrab_) / travel, 0.0f, 1.0f);
        scrollX_ = t * MaxScrollX();
        ClampScrollX();
        Layout();
        Invalidate(wui::AffectsRender);
        return;
    }
    if (scrollbarDragging_) {
        const wui::Rect track = ScrollbarTrack();
        const float travel = std::max(1.0f, track.h - ScrollbarThumbHeight());
        const float t = std::clamp((local.y - track.y - scrollbarGrab_) / travel, 0.0f, 1.0f);
        if (ShowPageProgress()) {
            SetPageFromProgress(t);
        } else {
            scroll_ = t * MaxScroll();
            PublishScroll();
            Layout();
            UpdatePageFromScroll();
        }
        Invalidate(wui::AffectsRender);
        return;
    }
    if (panning_) {
        const float dy = local.y - lastPointer_.y;
        const float dx = local.x - lastPointer_.x;
        lastPointer_ = local;
        scroll_ -= dy;
        if (IsGridDoc()) { scrollX_ -= dx; ClampScrollX(); Layout(); }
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
    if (gridDragging_) {
        const bool pinned = gridDragPinned_;
        const PageBox* chrome = pinned ? ChromeBox() : nullptr;
        if (pinned) {
            if (!chrome || !chrome->rect.Contains(local)) return;
            const wui::Point pt = ToPagePoint(local, *chrome);
            int row = 0, col = 0;
            if (book->doc->GridCellAt(chrome->page, pt, row, col)) {
                UpdateGridSelection(*chrome, gridAnchorRow_, gridAnchorCol_,
                                    row, col, true);
                Invalidate(wui::AffectsRender);
            }
            return;
        }
        const PageBox* box = BoxFor(dragPage_);
        if (!box) return;
        const wui::Point pt = ToPagePoint(local, *box);
        int row = 0, col = 0;
        if (book->doc->GridCellAt(dragPage_, pt, row, col)) {
            UpdateGridSelection(*box, gridAnchorRow_, gridAnchorCol_,
                                row, col, false);
            Invalidate(wui::AffectsRender);
        }
        return;
    }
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
    if (rowResize_ >= 0) { rowResize_ = -1; return; }
    if (colResize_ >= 0) { colResize_ = -1; return; }
    if (hscrollDragging_) { hscrollDragging_ = false; return; }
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
    if (gridDragging_) {
        gridDragging_ = false;
        PublishSelection();
        Invalidate(wui::AffectsRender);
        return;
    }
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
    a->format = book->doc ? book->doc->Format() : L"pdf";
    a->fileKey = book->doc ? book->doc->Path() : std::wstring();
    a->page = inkPage_;
    a->points = std::move(inkPoints_);
    a->strokeWidth = book->inkWidth == 0 ? 1.2f : book->inkWidth == 2 ? 4.0f : 2.2f;
    a->inkTip = book->inkTip;
    a->color = book->inkColor;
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
    if (auto* picker = dynamic_cast<FilterPickerLayer*>(Overlay());
        picker != nullptr && picker->Active()) {
        picker->OnWheel(deltaLines);
        Invalidate(wui::AffectsRender);
        return true;
    }
    auto book = CurrentBook();
    if (!book || !book->doc) return false;
    if (IsGridDoc() && (GetAsyncKeyState(VK_SHIFT) & 0x8000)) {
        scrollX_ += deltaLines * 64.0f;
        ClampScrollX();
        Layout();
        Invalidate(wui::AffectsRender);
        return true;
    }
    if (GetAsyncKeyState(VK_CONTROL) & 0x8000) {
        SetZoom(Zoom() * (deltaLines > 0 ? 1.1f : 1.0f / 1.1f));
        return true;
    }
    Layout();
    if (Mode() == 2) { // continuous: wheel scrolls the strip freely
        ScrollBy(-deltaLines * 48.0f);
        return true;
    }
    // Single / two-page: one notch turns one page (a spread in two-page mode).
    // Nudging the in-page offset first made the wheel look dead and left the
    // scrollbar twitching on a page that should have fit whole anyway.
    SetPage(page_ + (deltaLines < 0 ? PageStep() : -PageStep()));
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
        // TOC / page-number / search jumps must scroll to the page in continuous
        // mode, otherwise the view stays where it was and the click looks dead.
        ScrollToPage(page_);
        Invalidate(wui::AffectsRender);
    } else if (slot == slotZoom_) {
        const float nz = static_cast<float>(value.num) > 0.05f ? static_cast<float>(value.num) : 1.0f;
        if (std::fabs(nz - zoom_) >= 0.001f) {
            // A zoom chosen by the user wins until the next mode/document/resize.
            if (!IsFlowDoc()) {
                pendingFitWidth_ = false;
                pendingFitPage_ = false;
            }
            if (Mode() == 2) { // keep the reading position anchored
                scroll_ *= nz / zoom_;
                zoom_ = nz;
                Layout();
            } else {
                zoom_ = nz;
                scroll_ = 0;
            }
        }
        Invalidate(wui::AffectsRender);
    } else if (slot == slotScroll_) {
        scroll_ = static_cast<float>(value.num);
        Invalidate(wui::AffectsRender);
    } else if (slot == slotSearchSeq_) {
        Invalidate(wui::AffectsRender);
    } else if (slot == slotMode_ || slot == slotTool_ || slot == slotBook_) {
        // Changing the active tool must not move the viewport. Only a mode or
        // document change resets the scroll position; otherwise clicking a tool
        // button in continuous mode jumps back to page 1.
        if (slot != slotTool_) {
            scroll_ = 0;
            scrollX_ = 0;
        }
        // Switching to continuous mode (or opening a document while already in
        // it) re-fits the page width to the view, so a zoom picked for paged
        // reading -- or a zoom remembered from a maximized session -- does not
        // carry over oversized. Settled on the first paint after this. A
        // reflowable book needs none of it: it always fits the pane.
        if (!IsFlowDoc() && (slot == slotMode_ || slot == slotBook_)) {
            // Continuous fits width; paged modes fit the whole sheet so a page
            // never arrives taller than the viewport with a stray scrollbar.
            const bool paged = Mode() != 2;
            pendingFitWidth_ = !paged;
            pendingFitPage_ = paged;
            if (paged) {
                fittedWidth_ = bounds_.w;
                fittedHeight_ = bounds_.h;
                ApplyZoom(FitPageZoom());
            } else {
                ApplyZoom(FitWidthZoom());
            }
        }
        // The reset above would otherwise undo the page jump that arrived earlier
        // in the binding order (PageIndex before ViewMode on a restored session).
        if (slot != slotTool_ && Mode() == 2) {
            const int boundPage = Get<int>(slotPage_);
            ScrollToPage(boundPage > 0 ? boundPage : page_);
        }
        if (slot == slotBook_ && AsBook(value.ref)) SetFocused(true);
        Invalidate(wui::AffectsMeasure | wui::AffectsRender);
    }
}

} // namespace pent
