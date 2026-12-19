#include "XlsxDocument.h"

#include "Widget.h" // TextSystem

#include <windows.h>

#include <algorithm>
#include <chrono>
#include <cmath>
#include <cwctype>

namespace pent {
namespace {

constexpr size_t kMaxCachedPages = 16;

std::wstring Fold(const std::wstring& s) {
    std::wstring out;
    out.reserve(s.size());
    for (wchar_t c : s) out.push_back(static_cast<wchar_t>(std::towlower(c)));
    return out;
}

double RuleNumber(const std::string& s) {
    try { return std::stod(s); } catch (...) { return 0; }
}

} // namespace

bool XlsxDocument::Open(const std::wstring& path, std::wstring& error) {
    Close();
    const auto t0 = std::chrono::steady_clock::now();
    path_ = path;
    if (!pkg_.Load(path, error)) return false;

    std::wstring styleError;
    const std::string stylesPart = pkg_.StylesPart();
    const std::string themePart = pkg_.ThemePart();
    styles_.Load(pkg_.Xml(stylesPart), pkg_.Xml(themePart), styleError);

    sheets_ = pkg_.Sheets();
    sheetCache_.clear();
    sheetCache_.resize(sheets_.size());
    active_ = 0;
    if (!EnsureSheet(0)) { error = L"Cannot read the first worksheet"; return false; }

    // Sheet directory in the existing outline/tree. `chapter` carries the sheet
    // index so the viewmodel can switch sheets on a click.
    for (size_t i = 0; i < sheets_.size(); ++i) {
        auto node = std::make_shared<OutlineNode>(sheets_[i].name, 1);
        node->chapter = static_cast<int>(i);
        node->IsExpanded.Set(false);
        outline_.push_back(std::move(node));
    }

    cachedSheet_ = -1;
    sheetRevision_ = 0;
    SyncSheetState();
    SetViewport(viewportW_, viewportH_, 1.0f);
    (void)t0;
    return true;
}

void XlsxDocument::Close() {
    pageCache_.clear();
    pageStamp_ = 0;
    sheetRevision_ = 0;
    cachedSheet_ = -1;
    outline_.clear();
    sheetCache_.clear();
    sheets_.clear();
    visibleRows_.clear();
    gridX_ = 0;
    active_ = 0;
    path_.clear();
    pkg_.Close();
}

bool XlsxDocument::EnsureSheet(int index) {
    if (index < 0 || index >= static_cast<int>(sheets_.size())) return false;
    auto& slot = sheetCache_[static_cast<size_t>(index)];
    if (!slot) {
        auto sheet = std::make_unique<xlsx::XlsxSheet>();
        std::wstring error;
        if (!sheet->Load(pkg_, sheets_[static_cast<size_t>(index)], error)) return false;
        slot = std::move(sheet);
    }
    return true;
}

XlsxSheet* XlsxDocument::Sheet() {
    return active_ >= 0 && active_ < static_cast<int>(sheetCache_.size())
        ? sheetCache_[static_cast<size_t>(active_)].get() : nullptr;
}

const XlsxSheet* XlsxDocument::Sheet() const {
    return active_ >= 0 && active_ < static_cast<int>(sheetCache_.size())
        ? sheetCache_[static_cast<size_t>(active_)].get() : nullptr;
}

bool XlsxDocument::SetActiveSheet(int index) {
    if (index < 0 || index >= static_cast<int>(sheets_.size()) || index == active_) return false;
    if (!EnsureSheet(index)) return false;
    active_ = index;
    gridX_ = 0;
    cachedSheet_ = -1;
    SyncSheetState();
    SetViewport(viewportW_, viewportH_, 1.0f);
    return true;
}

bool XlsxDocument::HasFreeze() const {
    const XlsxSheet* s = Sheet();
    return s && (s->Freeze().xSplit > 0 || s->Freeze().ySplit > 0);
}

bool XlsxDocument::HasFilter() const {
    const XlsxSheet* s = Sheet();
    return s && s->HasAutoFilter();
}

bool XlsxDocument::HasConditional() const {
    const XlsxSheet* s = Sheet();
    return s && !s->CondRules().empty();
}

bool XlsxDocument::HasMerge() const {
    const XlsxSheet* s = Sheet();
    return s && !s->Merges().empty();
}

bool XlsxDocument::UsedBackgroundIndex() const {
    const XlsxSheet* s = Sheet();
    return s && s->UsedBackgroundIndex();
}

bool XlsxDocument::IsIndexing() const {
    const XlsxSheet* s = Sheet();
    return s && s->IsIndexing();
}

bool XlsxDocument::IndexFailed() const {
    const XlsxSheet* s = Sheet();
    return s && s->IndexFailed();
}

size_t XlsxDocument::CachedRowBlockCount() const {
    const XlsxSheet* s = Sheet();
    return s ? s->CachedRowBlockCount() : 0;
}

bool XlsxDocument::ActiveRowHidden(int row) const {
    SyncSheetState();
    const XlsxSheet* s = Sheet();
    return s && s->RowHidden(row);
}

bool XlsxDocument::SetActiveSheetByName(const std::wstring& name) {
    for (size_t i = 0; i < sheets_.size(); ++i)
        if (sheets_[i].name == name) return SetActiveSheet(static_cast<int>(i));
    return false;
}

void XlsxDocument::RebuildVisibleRows() const {
    visibleRows_.clear();
    const XlsxSheet* sheet = Sheet();
    if (!sheet) return;
    visibleRows_.reserve(static_cast<size_t>(sheet->MaxRow()));
    for (int r = 0; r < sheet->MaxRow(); ++r) {
        if (sheet->RowHidden(r)) continue;
        visibleRows_.push_back(r);
    }
}

// The worker thread only builds an index; it never mutates the live sheet.
// Swapping in the finished index happens here, on the UI thread, so every
// accessor can keep returning plain references without cross-thread races.
void XlsxDocument::SyncSheetState() const {
    XlsxSheet* sheet = const_cast<XlsxSheet*>(Sheet());
    if (!sheet) return;
    sheet->ConsumePendingIndex();
    const uint64_t revision = sheet->Revision();
    if (cachedSheet_ == active_ && revision == sheetRevision_) return;
    RebuildVisibleRows();
    pageCache_.clear();
    pageStamp_ = 0;
    sheetRevision_ = revision;
    cachedSheet_ = active_;
}

void XlsxDocument::SetViewport(float w, float h, float) {
    SyncSheetState();
    const float nw = w >= 2.0f ? w : viewportW_;
    const float nh = h >= 2.0f ? h : viewportH_;
    const XlsxSheet* sheet = Sheet();
    float nhRow = sheet ? sheet->DefaultRowHeight() : 15.0f;
    if (nhRow <= 0.5f) nhRow = 15.0f;
    const int nPer = std::max(1, static_cast<int>(std::floor(nh / nhRow)));
    const int nFrozenRows = sheet ? std::clamp(sheet->Freeze().ySplit, 0, nPer - 1) : 0;
    const int nFrozenCols = sheet ? std::max(0, sheet->Freeze().xSplit) : 0;
    const int nBand = std::max(1, nPer - nFrozenRows);
    // The view re-publishes the viewport on every Arrange. Re-laying out only
    // when a value actually changed keeps the rendered page cache intact.
    if (std::fabs(nw - viewportW_) < 0.5f && std::fabs(nh - viewportH_) < 0.5f &&
        std::fabs(nhRow - rowHeight_) < 0.01f && nPer == rowsPerPage_ &&
        nFrozenRows == frozenRows_ && nFrozenCols == frozenCols_ && nBand == rowsPerBand_)
        return;
    viewportW_ = nw;
    viewportH_ = nh;
    rowHeight_ = nhRow;
    rowsPerPage_ = nPer;
    frozenRows_ = nFrozenRows;
    frozenCols_ = nFrozenCols;
    rowsPerBand_ = nBand;
    pageCache_.clear();
    pageStamp_ = 0;
}

void XlsxDocument::SetGridOffset(float x, float) {
    const float limit = std::max(0.0f, GridWidth(1.0f) - viewportW_);
    const float clamped = std::clamp(x, 0.0f, limit);
    if (std::fabs(clamped - gridX_) < 0.5f) return;
    gridX_ = clamped;
    // The rendered window depends on the horizontal offset: drop the page cache
    // so the next RenderPage emits the newly visible columns.
    pageCache_.clear();
    pageStamp_ = 0;
}

float XlsxDocument::GridWidth(float scale) const {
    SyncSheetState();
    const XlsxSheet* sheet = Sheet();
    if (!sheet) return 0;
    double total = 0;
    for (int c = 0; c < sheet->MaxCol(); ++c) total += sheet->ColWidth(c);
    return static_cast<float>(total) * scale;
}

TextAnchor XlsxDocument::AnchorAtPage(int page) const {
    TextAnchor a;
    a.chapter = active_;
    a.offset = (std::max(1, page) - 1) * rowsPerBand_;
    return a;
}

int XlsxDocument::PageAtAnchor(const TextAnchor& anchor) const {
    if (anchor.chapter != active_) return -1;
    return anchor.offset / rowsPerBand_ + 1;
}

int XlsxDocument::PageCount() const {
    SyncSheetState();
    if (visibleRows_.empty()) return 1;
    return static_cast<int>((visibleRows_.size() + static_cast<size_t>(rowsPerBand_) - 1) /
                            static_cast<size_t>(rowsPerBand_));
}

int XlsxDocument::PageForRow(int row) const {
    SyncSheetState();
    if (row < 0 || visibleRows_.empty()) return 1;
    // Frozen rows are always on screen; a hidden row maps to the next visible one.
    const auto it = std::lower_bound(visibleRows_.begin(), visibleRows_.end(), row);
    const size_t index = static_cast<size_t>(it - visibleRows_.begin());
    return std::clamp(static_cast<int>(index / static_cast<size_t>(rowsPerBand_)) + 1,
                      1, PageCount());
}

wui::Size XlsxDocument::PageSize(int page, float scale) const {
    SyncSheetState();
    if (page < 1 || page > PageCount()) return {};
    return {GridWidth(scale), rowHeight_ * static_cast<float>(rowsPerPage_) * scale};
}

std::vector<std::shared_ptr<OutlineNode>> XlsxDocument::Outline() const { return outline_; }

float XlsxDocument::Measure(const std::wstring& text, float size, int weight,
                            const std::wstring& family, bool italic) const {
    if (auto* svc = wui::TextSystem::Get())
        return svc->Measure(text, size, weight, family, italic).w;
    return static_cast<float>(text.size()) * size * 0.55f;
}

void XlsxDocument::ApplyConditional(const XlsxSheet& sheet, XlsxCellStyle& style,
                                    const XlsxCell* cell, int row, int col) const {
    const int key = row * 16384 + col;
    for (const auto& rule : sheet.CondRules()) {
        bool inRange = false;
        for (const auto& r : rule.ranges)
            if (key >= r.first && key <= r.second) { inRange = true; break; }
        if (!inRange) continue;

        bool match = false;
        const std::wstring text = cell ? styles_.Format(*cell, pkg_.Date1904()) : std::wstring();
        if (rule.type == "containsText") {
            const std::wstring needle(rule.text.begin(), rule.text.end());
            match = !needle.empty() && Fold(text).find(Fold(needle)) != std::wstring::npos;
        } else if (rule.type == "cellIs" && cell && cell->type == xlsx::CellType::Number) {
            const double a = cell->number;
            const double b = RuleNumber(rule.formula);
            if (rule.op == "greaterThan") match = a > b;
            else if (rule.op == "lessThan") match = a < b;
            else if (rule.op == "equal") match = std::fabs(a - b) < 1e-9;
            else if (rule.op == "notEqual") match = std::fabs(a - b) >= 1e-9;
            else if (rule.op == "greaterThanOrEqual") match = a >= b;
            else if (rule.op == "lessThanOrEqual") match = a <= b;
            else if (rule.op == "between") {
                const size_t space = rule.formula.find(' ');
                if (space != std::string::npos)
                    match = a >= RuleNumber(rule.formula.substr(0, space)) &&
                            a <= RuleNumber(rule.formula.substr(space + 1));
            }
        } else if (rule.type == "expression" && cell && cell->type == xlsx::CellType::Number) {
            // A tiny safe subset: "A1>5" style comparisons on the current cell.
            const std::string& f = rule.formula;
            const size_t op = f.find_first_of("<>=");
            if (op != std::string::npos) {
                const double b = RuleNumber(f.substr(op + 1));
                if (f[op] == '>') match = cell->number > b;
                else if (f[op] == '<') match = cell->number < b;
                else match = std::fabs(cell->number - b) < 1e-9;
            }
        } else if (rule.type == "dataBar" && cell && cell->type == xlsx::CellType::Number) {
            const double hi = rule.cfvoValues.size() > 1 ? rule.cfvoValues.back()
                                                          : RuleNumber(rule.formula);
            if (hi > 0 && cell->number > 0) {
                const float ratio = std::clamp(static_cast<float>(cell->number / hi), 0.0f, 1.0f);
                const uint32_t c = rule.colors.empty() ? 0xFF638EC6u : rule.colors.back();
                // Blend towards the bar colour: a translucent approximation of
                // an Excel data bar, drawn as the cell's background.
                const uint32_t bg = 0xFFF2F2F2u;
                auto chan = [&](int shift) {
                    const int a = static_cast<int>((c >> shift) & 0xFF);
                    const int b = static_cast<int>((bg >> shift) & 0xFF);
                    return static_cast<uint32_t>(b + static_cast<int>((a - b) * ratio));
                };
                style.fill = (c & 0xFF000000u) | (chan(16) << 16) | (chan(8) << 8) | chan(0);
                match = true;
            }
        } else if (rule.type == "colorScale" && cell && cell->type == xlsx::CellType::Number &&
                   rule.colors.size() >= 2 && rule.cfvoValues.size() >= 2) {
            double lo = rule.cfvoValues.front();
            double hi = rule.cfvoValues.back();
            if (hi <= lo) {
                // cfvo type="min"/"max" carries no val: derive the endpoints
                // from the numeric cells in the rule's own ranges.
                bool have = false;
                size_t visited = 0;
                for (const auto& r : rule.ranges) {
                    for (int k = r.first; k <= r.second && visited < 20000; ++k, ++visited) {
                        const int rr = k / 16384, cc = k % 16384;
                        const XlsxCell* c = sheet.FindCell(rr, cc);
                        if (!c || c->type != xlsx::CellType::Number) continue;
                        if (!have) { lo = hi = c->number; have = true; }
                        else { lo = std::min(lo, c->number); hi = std::max(hi, c->number); }
                    }
                }
            }
            if (hi > lo) {
                const double t = std::clamp((cell->number - lo) / (hi - lo), 0.0, 1.0);
                const size_t segments = rule.colors.size() - 1;
                const size_t seg = std::min(segments - 1,
                    static_cast<size_t>(std::floor(t * static_cast<double>(segments))));
                const double local = t * static_cast<double>(segments) - static_cast<double>(seg);
                const uint32_t a = rule.colors[seg];
                const uint32_t b = rule.colors[seg + 1];
                auto mix = [&](int shift) {
                    const int ca = static_cast<int>((a >> shift) & 0xFF);
                    const int cb = static_cast<int>((b >> shift) & 0xFF);
                    return static_cast<uint32_t>(ca + static_cast<int>((cb - ca) * local));
                };
                style.fill = 0xFF000000u | (mix(16) << 16) | (mix(8) << 8) | mix(0);
                match = true;
            }
        }
        if (match && rule.dxfId >= 0 && rule.dxfId < static_cast<int>(sheet.Dxfs().size())) {
            const auto& dxf = sheet.Dxfs()[static_cast<size_t>(rule.dxfId)];
            if (dxf.fill) style.fill = dxf.fill;
            style.color = dxf.color;
            style.bold = dxf.bold;
            style.italic = dxf.italic;
        }
        if (match && rule.stopIfTrue) break;
    }
}

std::shared_ptr<Page> XlsxDocument::RenderPage(int page, float scale, float) {
    SyncSheetState();
    if (page < 1 || page > PageCount()) return nullptr;
    auto cached = pageCache_.find(page);
    if (cached != pageCache_.end() && cached->second.page) {
        cached->second.stamp = ++pageStamp_;
        return cached->second.page;
    }
    const XlsxSheet* sheet = Sheet();
    if (!sheet) return nullptr;

    auto result = std::make_shared<Page>();
    result->flow = true;
    result->w = GridWidth(1.0f);
    result->h = rowHeight_ * static_cast<float>(rowsPerPage_);

    const int rowBegin = (page - 1) * rowsPerBand_;
    const int rowEnd = std::min<int>(rowBegin + rowsPerBand_, static_cast<int>(visibleRows_.size()));
    const float viewW = viewportW_ / std::max(0.1f, scale);
    float frozenW = 0;
    for (int c = 0; c < frozenCols_ && c < sheet->MaxCol(); ++c)
        frozenW += sheet->ColWidth(c);
    const bool showFilterArrow = sheet->HasAutoFilter() && sheet->FilterHeaderRow() >= 0;

    int cursor = 0;
    auto emitCell = [&](int row, float y, int col, float drawX, float width) {
        const xlsx::XlsxCell* cell = sheet->FindCell(row, col);
        const xlsx::MergeRange* merge = sheet->MergeFor(row, col);
        bool covered = false;
        if (merge && (merge->r1 != row || merge->c1 != col)) covered = true;

        wui::Rect rect{drawX, y, width, rowHeight_};
        if (merge && !covered) {
            float mw = 0;
            for (int c = merge->c1; c <= merge->c2; ++c) mw += sheet->ColWidth(c);
            rect.w = mw;
        }

        if (cell && !covered) {
            xlsx::XlsxCellStyle style = styles_.Get(cell->style);
            ApplyConditional(*sheet, style, cell, row, col);
            std::wstring text = styles_.Format(*cell, pkg_.Date1904());

            const float tw = Measure(text, style.size, style.bold ? 700 : 400,
                                     style.family, style.italic);
            const float pad = 2.0f;
            float tx = rect.x + pad;
            if (style.hAlign == 1) tx = rect.x + std::max(pad, (rect.w - tw) * 0.5f);
            else if (style.hAlign == 2) tx = rect.x + std::max(pad, rect.w - tw - pad);
            const float lineH = style.size * 1.3f;
            float ty = rect.y + std::max(1.0f, (rowHeight_ - lineH) * 0.5f);
            if (style.vAlign == 0) ty = rect.y + 1.0f;
            else if (style.vAlign == 2) ty = rect.y + std::max(1.0f, rowHeight_ - lineH - 1.0f);

            TextSpan span;
            span.index = cursor;
            span.rect = wui::Rect{tx, ty, std::max(tw, 1.0f), lineH};
            span.text = text;
            span.fontSize = style.size;
            span.weight = style.bold ? 700 : 400;
            span.color = style.color;
            span.paint = true;
            span.family = style.family;
            span.italic = style.italic;
            span.underline = style.underline;
            span.strike = style.strike;
            if (style.fill) span.background = style.fill;
            result->spans.push_back(std::move(span));

            cursor += static_cast<int>(text.size()) + 1;

            if (style.border[0]) result->rules.push_back(wui::Rect{rect.x, rect.y, 1.0f, rect.h});
            if (style.border[1]) result->rules.push_back(wui::Rect{rect.x, rect.y, rect.w, 1.0f});
            if (style.border[2]) result->rules.push_back(wui::Rect{rect.Right() - 1.0f, rect.y, 1.0f, rect.h});
            if (style.border[3]) result->rules.push_back(wui::Rect{rect.x, rect.Bottom() - 1.0f, rect.w, 1.0f});
        } else {
            result->rules.push_back(wui::Rect{rect.x, rect.y, rect.w, 1.0f});
        }

        // AutoFilter dropdown marker on header cells (paint-only, not selectable).
        if (showFilterArrow && row == sheet->FilterHeaderRow() &&
            sheet->InFilterRange(row, col)) {
            TextSpan arrow;
            arrow.index = -1;
            arrow.rect = wui::Rect{drawX + width - 12.0f, y + 1.0f, 10.0f,
                                   std::max(8.0f, rowHeight_ - 2.0f)};
            arrow.text = L"\u25BE";
            arrow.fontSize = 8.0f;
            arrow.color = 0xFF44546Au;
            arrow.paint = true;
            result->spans.push_back(std::move(arrow));
        }
    };

    auto renderRow = [&](int row, float y) {
        float x = 0;
        for (int col = 0; col < sheet->MaxCol(); ++col) {
            const float width = sheet->ColWidth(col);
            if (width <= 0) continue;
            float drawX = x;
            if (col >= frozenCols_) {
                // Only the non-frozen region scrolls horizontally.
                drawX = frozenW + (x - frozenW) - gridX_;
                if (drawX + width <= frozenW || drawX > viewW) { x += width; continue; }
            } else if (drawX + width <= 0 || drawX > viewW) {
                x += width;
                continue;
            }
            emitCell(row, y, col, drawX, width);
            x += width;
        }
    };

    // Frozen rows repeat at the top of every virtual page (a per-page overlay),
    // so they stay visible while other rows scroll.
    for (int fr = 0; fr < frozenRows_; ++fr)
        renderRow(fr, static_cast<float>(fr) * rowHeight_);
    for (int vr = rowBegin; vr < rowEnd; ++vr)
        renderRow(visibleRows_[static_cast<size_t>(vr)],
                  static_cast<float>(frozenRows_ + vr - rowBegin) * rowHeight_);

    // Freeze dividers drawn above the grid.
    if (frozenRows_ > 0)
        result->rules.push_back(wui::Rect{0, frozenRows_ * rowHeight_, viewW, 2.0f});
    if (frozenCols_ > 0)
        result->rules.push_back(wui::Rect{frozenW, 0, 2.0f, result->h});

    while (pageCache_.size() >= kMaxCachedPages) {
        auto victim = pageCache_.end();
        for (auto it = pageCache_.begin(); it != pageCache_.end(); ++it)
            if (victim == pageCache_.end() || it->second.stamp < victim->second.stamp)
                victim = it;
        if (victim == pageCache_.end()) break;
        pageCache_.erase(victim);
    }
    PageCacheEntry entry;
    entry.stamp = ++pageStamp_;
    entry.page = result;
    pageCache_[page] = std::move(entry);
    return result;
}

int XlsxDocument::HitTestChar(int page, const wui::Point& pagePoint) {
    const auto p = RenderPage(page, 1.0f, 1.0f);
    if (!p) return -1;
    for (const auto& span : p->spans) {
        if (span.index < 0) continue; // filter arrows / paint-only furniture
        const wui::Rect r = span.rect;
        if (pagePoint.x < r.x - 4 || pagePoint.x > r.x + r.w + 6 ||
            pagePoint.y < r.y - 4 || pagePoint.y > r.Bottom() + 4) continue;
        float acc = 0;
        const float target = pagePoint.x - r.x;
        for (size_t i = 0; i < span.text.size(); ++i) {
            const float advance = Measure(std::wstring(1, span.text[i]), span.fontSize,
                                          span.weight, span.family, span.italic);
            if (acc + advance * 0.5f > target) return span.index + static_cast<int>(i);
            acc += advance;
        }
        return span.index + static_cast<int>(span.text.size());
    }
    return -1;
}

std::vector<wui::Rect> XlsxDocument::QuadsForRange(int page, int start, int end) {
    std::vector<wui::Rect> out;
    const auto p = RenderPage(page, 1.0f, 1.0f);
    if (!p || end <= start) return out;
    for (const auto& span : p->spans) {
        const int a = std::max(span.index, start);
        const int b = std::min(span.index + static_cast<int>(span.text.size()), end);
        if (a >= b) continue;
        out.push_back(wui::Rect{span.rect.x, span.rect.y, span.rect.w, span.rect.h});
    }
    return out;
}

std::wstring XlsxDocument::TextForRange(int page, int start, int end) {
    if (page < 1 || page > PageCount()) return {};
    const auto p = RenderPage(page, 1.0f, 1.0f);
    if (!p) return {};
    std::wstring out;
    for (const auto& span : p->spans) {
        const int a = std::max(span.index, start);
        const int b = std::min(span.index + static_cast<int>(span.text.size()), end);
        if (a >= b) continue;
        out.append(span.text, static_cast<size_t>(a - span.index),
                   static_cast<size_t>(b - a));
    }
    return out;
}

std::vector<SearchHit> XlsxDocument::SearchAll(const std::wstring& needle) {
    std::vector<SearchHit> hits;
    if (needle.empty()) return hits;
    const std::wstring foldedNeedle = Fold(needle);
    // Only scan loaded/nearby pages; a million-row sheet is not fully rendered
    // for a search. P2 adds a background full-sheet index.
    const int pages = std::min(PageCount(), 64);
    for (int page = 1; page <= pages; ++page) {
        const auto p = RenderPage(page, 1.0f, 1.0f);
        if (!p) continue;
        for (const auto& span : p->spans) {
            const std::wstring text = Fold(span.text);
            for (size_t pos = 0; pos + foldedNeedle.size() <= text.size();) {
                if (text.compare(pos, foldedNeedle.size(), foldedNeedle) == 0) {
                    SearchHit hit;
                    hit.page = page;
                    hit.start = span.index + static_cast<int>(pos);
                    hit.end = hit.start + static_cast<int>(foldedNeedle.size());
                    hits.push_back(hit);
                    pos += foldedNeedle.size();
                } else ++pos;
            }
        }
        if (hits.size() >= 2000) break;
    }
    return hits;
}

} // namespace pent
