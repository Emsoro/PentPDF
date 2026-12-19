#include "XlsxDocument.h"

#include "XlsxFormula.h"
#include "Widget.h" // TextSystem

#include <windows.h>
#include <dwrite.h>
#include <wrl/client.h>

#include <algorithm>
#include <chrono>
#include <cmath>
#include <cwctype>
#include <map>
#include <set>

namespace pent {
namespace {

using Microsoft::WRL::ComPtr;

// DirectWrite is the only source that knows how a font actually wraps at a
// given width. Guessing from total paragraph width undercounts ragged lines,
// which makes the paint layer centre a too-short layout and clip both ends.
float WrappedTextHeight(const std::wstring& text, float size, int weight,
                        const std::wstring& family, bool italic, float width) {
    static ComPtr<IDWriteFactory> factory = [] {
        ComPtr<IDWriteFactory> created;
        if (FAILED(DWriteCreateFactory(DWRITE_FACTORY_TYPE_SHARED,
                                       __uuidof(IDWriteFactory),
                                       reinterpret_cast<IUnknown**>(created.GetAddressOf()))))
            return ComPtr<IDWriteFactory>{};
        return created;
    }();
    if (!factory) return 0.0f;
    ComPtr<IDWriteTextFormat> format;
    if (FAILED(factory->CreateTextFormat(
            family.empty() ? L"Segoe UI" : family.c_str(), nullptr,
            static_cast<DWRITE_FONT_WEIGHT>(wui::FontWeightToDWrite(weight)),
            italic ? DWRITE_FONT_STYLE_ITALIC : DWRITE_FONT_STYLE_NORMAL,
            DWRITE_FONT_STRETCH_NORMAL, size, L"", format.GetAddressOf())))
        return 0.0f;
    ComPtr<IDWriteTextLayout> layout;
    if (FAILED(factory->CreateTextLayout(text.c_str(),
                                         static_cast<UINT32>(text.size()),
                                         format.Get(), width, 10000.0f,
                                         layout.GetAddressOf())))
        return 0.0f;
    DWRITE_TEXT_METRICS metrics{};
    if (FAILED(layout->GetMetrics(&metrics))) return 0.0f;
    return metrics.height;
}

constexpr size_t kMaxCachedPages = 16;
constexpr float kXlsxRowHeaderWidth = 52.0f;
constexpr float kXlsxColHeaderHeight = 24.0f;

std::wstring ColumnName(int col) {
    std::wstring out;
    int n = col + 1;
    while (n > 0) {
        const int rem = (n - 1) % 26;
        out.insert(out.begin(), static_cast<wchar_t>(L'A' + rem));
        n = (n - 1) / 26;
    }
    return out;
}

std::wstring Fold(const std::wstring& s) {
    std::wstring out;
    out.reserve(s.size());
    for (wchar_t c : s) out.push_back(static_cast<wchar_t>(std::towlower(c)));
    return out;
}

int CALLBACK CollectInstalledFonts(const LOGFONTW* lf, const TEXTMETRICW*, DWORD,
                                   LPARAM param) {
    if (!lf || !param || lf->lfFaceName[0] == L'@') return 1;
    auto* fonts = reinterpret_cast<std::map<std::wstring, std::wstring>*>(param);
    fonts->emplace(Fold(lf->lfFaceName), lf->lfFaceName);
    return 1;
}

const std::map<std::wstring, std::wstring>& InstalledFonts() {
    static const std::map<std::wstring, std::wstring> fonts = [] {
        std::map<std::wstring, std::wstring> found;
        HDC dc = GetDC(nullptr);
        if (dc) {
            LOGFONTW filter{};
            filter.lfCharSet = DEFAULT_CHARSET;
            EnumFontFamiliesExW(dc, &filter,
                                reinterpret_cast<FONTENUMPROCW>(CollectInstalledFonts),
                                reinterpret_cast<LPARAM>(&found), 0);
            ReleaseDC(nullptr, dc);
        }
        return found;
    }();
    return fonts;
}

// Excel substitutes an installed face when a workbook names a font that is not
// on the machine. DirectWrite's anonymous fallback is usually the UI font; here
// we first try the same-name prefix, which also matches the workbook's
// "DejaVu Sans" -> "DejaVu Sans Mono" substitution on this machine.
std::wstring BestInstalledFamily(const std::wstring& family) {
    if (family.empty()) return family;
    const auto& fonts = InstalledFonts();
    const std::wstring key = Fold(family);
    if (auto exact = fonts.find(key); exact != fonts.end()) return exact->second;
    std::wstring best;
    for (const auto& [normalized, name] : fonts) {
        if (normalized.size() <= key.size() || normalized.rfind(key, 0) != 0) continue;
        if (best.empty() || name.size() < best.size()) best = name;
    }
    return best.empty() ? family : best;
}

double RuleNumber(const std::string& s) {
    try { return std::stod(s); } catch (...) { return 0; }
}

std::wstring Utf8ToWide(const std::string& s) {
    if (s.empty()) return {};
    const int n = MultiByteToWideChar(CP_UTF8, 0, s.c_str(), static_cast<int>(s.size()), nullptr, 0);
    std::wstring w(static_cast<size_t>(n), L'\0');
    if (n > 0) MultiByteToWideChar(CP_UTF8, 0, s.c_str(), static_cast<int>(s.size()), w.data(), n);
    return w;
}

// Resolves one colorScale/dataBar threshold. The common min / max / num types
// map directly; percent and percentile are derived from the rule's numeric
// cells so the common Excel presets render sensibly.
double CfvoValue(const xlsx::CondRule& rule, size_t index,
                 const std::vector<double>& sortedValues) {
    const std::string type = index < rule.cfvoTypes.size() ? rule.cfvoTypes[index] : std::string();
    const double raw = index < rule.cfvoValues.size() ? rule.cfvoValues[index] : 0.0;
    if (sortedValues.empty()) return raw;
    const double lo = sortedValues.front();
    const double hi = sortedValues.back();
    if (type == "min") return lo;
    if (type == "max") return hi;
    if (type == "percent")
        return lo + (hi - lo) * std::clamp(raw / 100.0, 0.0, 1.0);
    if (type == "percentile") {
        const double t = std::clamp(raw / 100.0, 0.0, 1.0);
        const size_t at = std::min(sortedValues.size() - 1,
            static_cast<size_t>(t * static_cast<double>(sortedValues.size() - 1)));
        return sortedValues[at];
    }
    return raw;
}

bool ContainsCjk(const std::wstring& text) {
    for (wchar_t c : text) {
        if ((c >= 0x2E80 && c <= 0x9FFF) ||   // radicals, kana, CJK ideographs
            (c >= 0xF900 && c <= 0xFAFF) ||   // compatibility ideographs
            (c >= 0xFF00 && c <= 0xFFEF))     // full-width forms
            return true;
    }
    return false;
}

bool HasNonAscii(const std::wstring& text) {
    for (wchar_t c : text)
        if (c > 0x7F) return true;
    return false;
}

// Office files commonly use Calibri/Arial for the Latin text even when the same
// run contains CJK characters. Route those runs through a CJK family so
// DirectWrite does not have to guess (and so measurement matches painting).
std::wstring ResolveFamily(const std::wstring& family, const std::wstring& text) {
    if (!ContainsCjk(text)) return BestInstalledFamily(family);
    if (family.empty()) return L"Microsoft YaHei";
    static const wchar_t* kCjkFamilies[] = {
        L"microsoft yahei", L"微软雅黑", L"simsun", L"宋体", L"simhei", L"黑体",
        L"nsimsun", L"新宋体", L"dengxian", L"等线", L"fangsong", L"仿宋",
        L"kaiti", L"楷体", L"noto sans cjk sc", L"source han sans", L"sarasa gothic",
        L"microsoft jhenghei", L"malgun gothic", L"meiryo", L"yu gothic", L"ms gothic",
    };
    const std::wstring folded = Fold(family);
    for (const wchar_t* known : kCjkFamilies)
        if (folded == known) return family;
    if (!HasNonAscii(family)) return L"Microsoft YaHei";
    return family; // a user-specified localized font name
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
        auto node = std::make_shared<OutlineNode>(sheets_[i].name, -1);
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
    ClearPageCache();
    condNumbers_.clear();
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
    const int filterCol = sheet->FilterColumn();
    const std::wstring filterValue = sheet->FilterValue();
    const int filterHeader = sheet->HasAutoFilter() ? sheet->FilterHeaderRow() : -1;
    const bool filterActive =
        filterCol >= 0 && filterCol < sheet->MaxCol() && !filterValue.empty();
    xlsx::FormulaEvaluator eval(*sheet);
    visibleRows_.reserve(static_cast<size_t>(sheet->MaxRow()));
    for (int r = 0; r < sheet->MaxRow(); ++r) {
        if (sheet->RowHidden(r)) continue;
        if (filterActive && r > filterHeader) {
            std::wstring text;
            if (const xlsx::XlsxCell* found = sheet->FindCell(r, filterCol)) {
                xlsx::XlsxCell cell = *found;
                if (!cell.hasCachedValue && !cell.formula.empty()) eval.Resolve(cell);
                text = styles_.Format(cell, pkg_.Date1904());
            }
            if (text != filterValue) continue;
        }
        visibleRows_.push_back(r);
    }
}

void XlsxDocument::ClearPageCache() const {
    pageCache_.clear();
    pageStamp_ = 0;
    columnHeaderHits_.clear();
    rowHeaderHits_.clear();
    filterArrowHits_.clear();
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
    ClearPageCache();
    condNumbers_.clear();
    sheetRevision_ = revision;
    cachedSheet_ = active_;
}

bool XlsxDocument::PollBackground() {
    XlsxSheet* sheet = const_cast<XlsxSheet*>(Sheet());
    if (!sheet) return false;
    const uint64_t revision = sheet->Revision();
    SyncSheetState();
    return sheet->Revision() != revision;
}

void XlsxDocument::SetViewport(float w, float h, float) {
    SyncSheetState();
    const float nw = w >= 2.0f ? w : viewportW_;
    const float nh = h >= 2.0f ? h : viewportH_;
    const XlsxSheet* sheet = Sheet();
    float nhRow = sheet ? sheet->DefaultRowHeight() : 15.0f * xlsx::kXlsxPointToDip;
    if (nhRow <= 0.5f) nhRow = 15.0f * xlsx::kXlsxPointToDip;
    const float usableH = std::max(nhRow, nh - kXlsxColHeaderHeight);
    const int nPer = std::max(1, static_cast<int>(std::floor(usableH / nhRow)));
    // Keep the workbook's frozen rows even when their total height exceeds the
    // viewport (e.g. CV32E40P_interrupts.xlsx freezes rows 1-55). Excel keeps
    // them pinned rather than silently unfreezing the tail of the range.
    const int nFrozenRows = sheet
        ? std::clamp(sheet->Freeze().ySplit, 0, std::max(0, sheet->MaxRow())) : 0;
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
    ClearPageCache();
}

void XlsxDocument::SetGridOffset(float x, float scale) {
    const float limit = std::max(0.0f,
        GridWidth(1.0f) - viewportW_ / std::max(0.1f, scale));
    const float clamped = std::clamp(x, 0.0f, limit);
    if (std::fabs(clamped - gridX_) < 0.5f) return;
    gridX_ = clamped;
    // The rendered window depends on the horizontal offset: drop the page cache
    // so the next RenderPage emits the newly visible columns.
    ClearPageCache();
}

float XlsxDocument::GridWidth(float scale) const {
    SyncSheetState();
    const XlsxSheet* sheet = Sheet();
    if (!sheet) return 0;
    double total = 0;
    for (int c = 0; c < sheet->MaxCol(); ++c) total += sheet->ColWidth(c);
    return static_cast<float>(total + kXlsxRowHeaderWidth) * scale;
}

int XlsxDocument::GridColumnHeaderAt(int page, const wui::Point& pagePoint) const {
    const auto it = columnHeaderHits_.find(page);
    if (it == columnHeaderHits_.end()) return -1;
    for (const auto& [rect, col] : it->second)
        if (rect.Contains(pagePoint)) return col;
    return -1;
}

int XlsxDocument::GridRowHeaderAt(int page, const wui::Point& pagePoint) const {
    const auto it = rowHeaderHits_.find(page);
    if (it == rowHeaderHits_.end()) return -1;
    for (const auto& [rect, row] : it->second)
        if (rect.Contains(pagePoint)) return row;
    return -1;
}

int XlsxDocument::GridRowBoundaryAt(int page, const wui::Point& pagePoint) const {
    SyncSheetState();
    const auto it = rowHeaderHits_.find(page);
    if (it != rowHeaderHits_.end()) {
        for (const auto& [rect, row] : it->second) {
            if (pagePoint.x < rect.x || pagePoint.x > rect.Right()) continue;
            if (std::fabs(pagePoint.y - rect.Bottom()) <= 4.0f) return row;
        }
    }
    // The row-number gutter is not the only place users drag a row edge: the
    // bottom border of a data cell is the natural target too. Walk the same
    // row geometry used by GridCellAt so a drag inside the sheet also resizes.
    if (pagePoint.x < kXlsxRowHeaderWidth || pagePoint.y < kXlsxColHeaderHeight)
        return -1;
    const XlsxSheet* sheet = Sheet();
    if (!sheet || page < 1 || page > PageCount() ||
        pagePoint.x > GridWidth(1.0f)) return -1;
    const auto rowHeightOf = [&](int row) {
        const float h = sheet->RowHeight(row);
        return h > 0.5f ? h : rowHeight_;
    };
    const int rowBegin = (page - 1) * rowsPerBand_;
    const int scrollStart = ScrollStart();
    const int rowEnd = std::min<int>(rowBegin + rowsPerBand_,
                                     static_cast<int>(visibleRows_.size()) - scrollStart);
    float y = kXlsxColHeaderHeight;
    auto atBottom = [&](int row, float rh) {
        if (std::fabs(pagePoint.y - (y + rh)) <= 4.0f) return true;
        y += rh;
        return false;
    };
    for (int fr = 0; fr < frozenRows_; ++fr)
        if (atBottom(fr, rowHeightOf(fr))) return fr;
    for (int vr = rowBegin; vr < rowEnd; ++vr) {
        const int row = visibleRows_[static_cast<size_t>(scrollStart + vr)];
        if (atBottom(row, rowHeightOf(row))) return row;
    }
    return -1;
}

int XlsxDocument::GridFilterArrowAt(int page, const wui::Point& pagePoint) const {
    const auto it = filterArrowHits_.find(page);
    if (it == filterArrowHits_.end()) return -1;
    for (const auto& [rect, col] : it->second)
        if (rect.Contains(pagePoint)) return col;
    return -1;
}

float XlsxDocument::GridChromeHeight() const {
    SyncSheetState();
    const XlsxSheet* sheet = Sheet();
    if (!sheet) return 0.0f;
    float height = kXlsxColHeaderHeight;
    for (int row = 0; row < frozenRows_; ++row) {
        const float rh = sheet->RowHeight(row);
        height += rh > 0.5f ? rh : rowHeight_;
    }
    return height;
}

float XlsxDocument::GridFrozenWidth() const {
    SyncSheetState();
    const XlsxSheet* sheet = Sheet();
    if (!sheet) return 0.0f;
    float width = kXlsxRowHeaderWidth;
    for (int col = 0; col < frozenCols_ && col < sheet->MaxCol(); ++col)
        width += sheet->ColWidth(col);
    return width;
}

float XlsxDocument::GridColumnWidth(int col) const {
    const XlsxSheet* sheet = Sheet();
    return sheet && col >= 0 ? sheet->ColWidth(col) : 0.0f;
}

float XlsxDocument::GridRowHeight(int row) const {
    const XlsxSheet* sheet = Sheet();
    return sheet && row >= 0 ? sheet->RowHeight(row) : 0.0f;
}

int XlsxDocument::GridColumnBoundaryAt(int page, const wui::Point& pagePoint) const {
    const auto it = columnHeaderHits_.find(page);
    if (it == columnHeaderHits_.end()) return -1;
    for (const auto& [rect, col] : it->second) {
        if (pagePoint.y < rect.y || pagePoint.y > rect.Bottom()) continue;
        if (std::fabs(pagePoint.x - rect.Right()) <= 4.0f) return col;
    }
    return -1;
}

bool XlsxDocument::SetGridColumnWidth(int col, float width) {
    XlsxSheet* sheet = Sheet();
    if (!sheet || col < 0 || col >= sheet->MaxCol()) return false;
    sheet->SetColumnWidth(col, std::clamp(width, 16.0f, 900.0f));
    ClearPageCache();
    return true;
}

bool XlsxDocument::SetGridRowHeight(int row, float height) {
    XlsxSheet* sheet = Sheet();
    if (!sheet || row < 0 || row >= sheet->MaxRow()) return false;
    sheet->SetRowHeight(row, std::clamp(height, 8.0f, 600.0f));
    ClearPageCache();
    return true;
}

bool XlsxDocument::AutoFitGridColumn(int col) {
    SyncSheetState();
    XlsxSheet* sheet = Sheet();
    if (!sheet || col < 0 || col >= sheet->MaxCol()) return false;

    // Scanning a bounded prefix keeps auto-fit instant even on a million-row
    // sheet. Small sheets are scanned completely.
    const int rowCount = sheet->MaxRow();
    const int sampleEnd = std::min(rowCount, rowCount <= 5000 ? rowCount : 2000);
    xlsx::FormulaEvaluator evaluator(*sheet);
    float best = 0.0f;
    auto measureText = [&](const std::wstring& text, const xlsx::XlsxCellStyle& style) {
        size_t at = 0;
        while (at <= text.size()) {
            const size_t next = text.find(L'\n', at);
            const std::wstring line = text.substr(
                at, next == std::wstring::npos ? std::wstring::npos : next - at);
            if (!line.empty()) {
                const std::wstring family = ResolveFamily(style.family, line);
                best = std::max(best, Measure(line, style.size,
                                              style.bold ? 700 : 400, family, style.italic));
            }
            if (next == std::wstring::npos) break;
            at = next + 1;
        }
    };
    for (int r = 0; r < sampleEnd; ++r) {
        const xlsx::XlsxCell* found = sheet->FindCell(r, col);
        if (!found) continue;
        xlsx::XlsxCell cell = *found;
        if (!cell.hasCachedValue && !cell.formula.empty()) evaluator.Resolve(cell);
        xlsx::XlsxCellStyle style = styles_.Get(cell.style);
        ApplyConditional(*sheet, style, &cell, r, col);
        measureText(styles_.Format(cell, pkg_.Date1904()), style);
    }
    float width = best + 10.0f;
    if (sheet->HasAutoFilter() && sheet->InFilterRange(sheet->FilterHeaderRow(), col))
        width += 24.0f; // leave room for the filter dropdown
    sheet->SetColumnWidth(col, std::clamp(width, 24.0f, 800.0f));
    ClearPageCache();
    return true;
}

bool XlsxDocument::GridCellAt(int page, const wui::Point& pagePoint,
                              int& row, int& col) const {
    SyncSheetState();
    const XlsxSheet* sheet = Sheet();
    if (!sheet || page < 1 || page > PageCount()) return false;
    if (pagePoint.y < kXlsxColHeaderHeight || pagePoint.x < kXlsxRowHeaderWidth)
        return false;
    const int rowBegin = (page - 1) * rowsPerBand_;
    const int scrollStart = ScrollStart();
    const int rowEnd = std::min(rowBegin + rowsPerBand_,
                                static_cast<int>(visibleRows_.size()) - scrollStart);
    const auto rowHeightOf = [&](int r) {
        const float h = sheet->RowHeight(r);
        return h > 0.5f ? h : rowHeight_;
    };
    float y = kXlsxColHeaderHeight;
    int hitRow = -1;
    for (int fr = 0; fr < frozenRows_; ++fr) {
        const float rh = rowHeightOf(fr);
        if (pagePoint.y >= y && pagePoint.y < y + rh) {
            hitRow = fr;
            break;
        }
        y += rh;
    }
    if (hitRow < 0) {
        for (int vr = rowBegin; vr < rowEnd; ++vr) {
            const int r = visibleRows_[static_cast<size_t>(scrollStart + vr)];
            const float rh = rowHeightOf(r);
            if (pagePoint.y >= y && pagePoint.y < y + rh) {
                hitRow = r;
                break;
            }
            y += rh;
        }
    }
    if (hitRow < 0) return false;

    float frozenW = 0.0f;
    for (int c = 0; c < frozenCols_ && c < sheet->MaxCol(); ++c)
        frozenW += sheet->ColWidth(c);
    const float leftEdge = kXlsxRowHeaderWidth;
    float layoutX = 0.0f;
    for (int c = 0; c < sheet->MaxCol(); ++c) {
        const float width = sheet->ColWidth(c);
        if (width <= 0.0f) continue;
        const float drawX = c < frozenCols_
            ? leftEdge + layoutX
            : leftEdge + frozenW + (layoutX - frozenW) - gridX_;
        if (pagePoint.x >= drawX && pagePoint.x < drawX + width) {
            row = hitRow;
            col = c;
            return true;
        }
        layoutX += width;
    }
    return false;
}

std::vector<wui::Rect> XlsxDocument::GridSelectionRects(
        int page, int row1, int col1, int row2, int col2) const {
    std::vector<wui::Rect> out;
    SyncSheetState();
    const XlsxSheet* sheet = Sheet();
    if (!sheet || page < 1 || page > PageCount()) return out;
    if (row1 > row2) std::swap(row1, row2);
    if (col1 > col2) std::swap(col1, col2);
    if (row1 < 0) row1 = 0;
    if (col1 < 0) col1 = 0;

    struct ColPos { int col; float x; float width; };
    std::vector<ColPos> cols;
    const float leftEdge = kXlsxRowHeaderWidth;
    float frozenW = 0.0f;
    for (int c = 0; c < frozenCols_ && c < sheet->MaxCol(); ++c)
        frozenW += sheet->ColWidth(c);
    float layoutX = 0.0f;
    for (int c = 0; c < sheet->MaxCol(); ++c) {
        const float width = sheet->ColWidth(c);
        if (width <= 0.0f) continue;
        const float drawX = c < frozenCols_
            ? leftEdge + layoutX
            : leftEdge + frozenW + (layoutX - frozenW) - gridX_;
        if (c >= col1 && c <= col2) cols.push_back({c, drawX, width});
        layoutX += width;
    }
    if (cols.empty()) return out;

    const int rowBegin = (page - 1) * rowsPerBand_;
    const int scrollStart = ScrollStart();
    const int rowEnd = std::min(rowBegin + rowsPerBand_,
                                static_cast<int>(visibleRows_.size()) - scrollStart);
    float y = kXlsxColHeaderHeight;
    auto addRow = [&](int row) {
        const float rh = [&] {
            const float h = sheet->RowHeight(row);
            return h > 0.5f ? h : rowHeight_;
        }();
        if (row >= row1 && row <= row2) {
            for (const auto& cp : cols)
                out.push_back(wui::Rect{cp.x, y, cp.width, rh});
        }
        y += rh;
    };
    for (int fr = 0; fr < frozenRows_; ++fr) addRow(fr);
    for (int vr = rowBegin; vr < rowEnd; ++vr)
        addRow(visibleRows_[static_cast<size_t>(scrollStart + vr)]);
    return out;
}

std::wstring XlsxDocument::GridSelectionText(
        int, int row1, int col1, int row2, int col2) const {
    SyncSheetState();
    const XlsxSheet* sheet = Sheet();
    if (!sheet) return {};
    if (row1 > row2) std::swap(row1, row2);
    if (col1 > col2) std::swap(col1, col2);
    if (row1 < 0) row1 = 0;
    if (col1 < 0) col1 = 0;
    row2 = std::min(row2, sheet->MaxRow());
    col2 = std::min(col2, sheet->MaxCol() - 1);
    if (row1 > row2 || col1 > col2) return {};
    const long long cells = static_cast<long long>(row2 - row1 + 1) *
                            static_cast<long long>(col2 - col1 + 1);
    if (cells > 200000) return {};

    xlsx::FormulaEvaluator evaluator(*sheet);
    std::wstring out;
    for (int r = row1; r <= row2; ++r) {
        for (int c = col1; c <= col2; ++c) {
            if (c > col1) out += L'\t';
            const xlsx::XlsxCell* found = sheet->FindCell(r, c);
            if (!found) continue;
            xlsx::XlsxCell cell = *found;
            if (!cell.hasCachedValue && !cell.formula.empty()) evaluator.Resolve(cell);
            out += styles_.Format(cell, pkg_.Date1904());
        }
        if (r < row2) out += L'\n';
    }
    return out;
}

bool XlsxDocument::SetGridFrozenRows(int rows) {
    XlsxSheet* sheet = Sheet();
    if (!sheet) return false;
    sheet->SetFrozenRows(rows);
    SyncSheetState();
    SetViewport(viewportW_, viewportH_, 1.0f);
    ClearPageCache();
    return true;
}

bool XlsxDocument::SetGridFrozenColumns(int cols) {
    XlsxSheet* sheet = Sheet();
    if (!sheet) return false;
    sheet->SetFrozenColumns(cols);
    SyncSheetState();
    SetViewport(viewportW_, viewportH_, 1.0f);
    ClearPageCache();
    return true;
}

bool XlsxDocument::SetGridFilter(int col, const std::wstring& value) {
    XlsxSheet* sheet = Sheet();
    if (!sheet || col < 0 || col >= sheet->MaxCol()) return false;
    sheet->SetFilter(col, value);
    SyncSheetState();
    return true;
}

bool XlsxDocument::ClearGridFilter() {
    XlsxSheet* sheet = Sheet();
    if (!sheet) return false;
    sheet->ClearFilter();
    SyncSheetState();
    return true;
}

int XlsxDocument::GridFilterColumn() const {
    SyncSheetState();
    const XlsxSheet* sheet = Sheet();
    return sheet ? sheet->FilterColumn() : -1;
}

std::wstring XlsxDocument::GridFilterValue() const {
    SyncSheetState();
    const XlsxSheet* sheet = Sheet();
    return sheet ? sheet->FilterValue() : std::wstring();
}

std::vector<std::wstring> XlsxDocument::GridColumnFilterValues(int col,
                                                               size_t limit) const {
    std::vector<std::wstring> values;
    if (limit == 0) return values;
    SyncSheetState();
    const XlsxSheet* sheet = Sheet();
    if (!sheet || col < 0 || col >= sheet->MaxCol()) return values;
    const int header = sheet->HasAutoFilter() ? sheet->FilterHeaderRow() : -1;
    const int start = std::max(0, header + 1);
    xlsx::FormulaEvaluator eval(*sheet);
    std::set<std::wstring> seen;
    for (int row = start; row < sheet->MaxRow() && values.size() < limit; ++row) {
        const xlsx::XlsxCell* found = sheet->FindCell(row, col);
        if (!found) continue;
        xlsx::XlsxCell cell = *found;
        if (!cell.hasCachedValue && !cell.formula.empty()) eval.Resolve(cell);
        std::wstring text = styles_.Format(cell, pkg_.Date1904());
        if (text.empty()) continue;
        if (seen.insert(text).second) values.push_back(std::move(text));
    }
    std::sort(values.begin(), values.end(),
              [](const std::wstring& a, const std::wstring& b) {
                  return Fold(a) < Fold(b);
              });
    return values;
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
    const size_t scrollStart = static_cast<size_t>(ScrollStart());
    const size_t count = visibleRows_.size() - scrollStart;
    if (count == 0) return 1;
    return static_cast<int>((count + static_cast<size_t>(rowsPerBand_) - 1) /
                            static_cast<size_t>(rowsPerBand_));
}

int XlsxDocument::PageForRow(int row) const {
    SyncSheetState();
    if (row < 0 || visibleRows_.empty()) return 1;
    if (row < frozenRows_) return 1;
    // Frozen rows are always on screen; a hidden row maps to the next visible one.
    const auto it = std::lower_bound(visibleRows_.begin(), visibleRows_.end(), row);
    const size_t index = static_cast<size_t>(it - visibleRows_.begin());
    const size_t scrollStart = static_cast<size_t>(ScrollStart());
    if (index < scrollStart) return 1;
    return std::clamp(static_cast<int>((index - scrollStart) /
                                      static_cast<size_t>(rowsPerBand_)) + 1,
                      1, PageCount());
}

// Frozen rows live above every page; the paged band contains only rows after
// them. visibleRows_ still holds them so row -> page mapping and RowHidden
// checks stay simple.
int XlsxDocument::ScrollStart() const {
    return static_cast<int>(std::lower_bound(visibleRows_.begin(), visibleRows_.end(),
                                             frozenRows_) - visibleRows_.begin());
}

float XlsxDocument::PageHeight(const XlsxSheet& sheet, int page) const {
    float height = 0.0f;
    const auto addRow = [&](int row) {
        const float rh = sheet.RowHeight(row);
        height += rh > 0.5f ? rh : rowHeight_;
    };
    for (int fr = 0; fr < frozenRows_; ++fr) addRow(fr);
    const int rowBegin = (page - 1) * rowsPerBand_;
    const int scrollStart = ScrollStart();
    const int rowEnd = std::min<int>(rowBegin + rowsPerBand_,
                                     static_cast<int>(visibleRows_.size()) - scrollStart);
    for (int vr = rowBegin; vr < rowEnd; ++vr)
        addRow(visibleRows_[static_cast<size_t>(scrollStart + vr)]);
    return std::max(height, rowHeight_);
}

wui::Size XlsxDocument::PageSize(int page, float scale) const {
    SyncSheetState();
    const XlsxSheet* sheet = Sheet();
    if (!sheet || page < 1 || page > PageCount()) return {};
    return {GridWidth(scale),
            (PageHeight(*sheet, page) + kXlsxColHeaderHeight) * scale};
}

std::vector<std::shared_ptr<OutlineNode>> XlsxDocument::Outline() const { return outline_; }

float XlsxDocument::Measure(const std::wstring& text, float size, int weight,
                            const std::wstring& family, bool italic) const {
    if (auto* svc = wui::TextSystem::Get())
        return svc->Measure(text, size, weight, family, italic).w;
    return static_cast<float>(text.size()) * size * 0.55f;
}

const std::vector<double>& XlsxDocument::RuleNumbers(const XlsxSheet& sheet,
                                                     const xlsx::CondRule& rule) const {
    auto found = condNumbers_.find(&rule);
    if (found != condNumbers_.end()) return found->second;
    std::vector<double> values;
    constexpr size_t kMaxValues = 50000;
    constexpr size_t kMaxVisited = 200000;
    size_t visited = 0;
    for (const auto& range : rule.ranges) {
        for (int64_t key = range.first;
             key <= range.second && visited < kMaxVisited && values.size() < kMaxValues;
             ++key, ++visited) {
            const int rr = static_cast<int>(key / 16384);
            const int cc = static_cast<int>(key % 16384);
            const XlsxCell* c = sheet.FindCell(rr, cc);
            if (c && c->type == xlsx::CellType::Number) values.push_back(c->number);
        }
        if (visited >= kMaxVisited || values.size() >= kMaxValues) break;
    }
    std::sort(values.begin(), values.end());
    auto inserted = condNumbers_.emplace(&rule, std::move(values));
    return inserted.first->second;
}

void XlsxDocument::ApplyConditional(const XlsxSheet& sheet, XlsxCellStyle& style,
                                    const XlsxCell* cell, int row, int col) const {
    const int64_t key = static_cast<int64_t>(row) * 16384 + col;
    for (const auto& rule : sheet.CondRules()) {
        bool inRange = false;
        for (const auto& r : rule.ranges)
            if (key >= r.first && key <= r.second) { inRange = true; break; }
        if (!inRange) continue;

        bool match = false;
        const auto cellText = [&]() {
            return cell ? styles_.Format(*cell, pkg_.Date1904()) : std::wstring();
        };
        if (rule.type == "containsText") {
            const std::wstring needle = Utf8ToWide(rule.text);
            match = !needle.empty() &&
                    Fold(cellText()).find(Fold(needle)) != std::wstring::npos;
        } else if (rule.type == "cellIs" && cell) {
            if (cell->type == xlsx::CellType::Number) {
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
            } else if (rule.op == "equal" || rule.op == "notEqual") {
                std::string expected = rule.formula;
                if (expected.size() >= 2 && expected.front() == '"' && expected.back() == '"')
                    expected = expected.substr(1, expected.size() - 2);
                const bool same = cellText() == Utf8ToWide(expected);
                match = rule.op == "equal" ? same : !same;
            }
        } else if (rule.type == "expression" && cell && cell->type == xlsx::CellType::Number) {
            // A tiny safe subset: comparisons against a constant on the current
            // cell. Full formula evaluation is intentionally out of scope.
            const std::string& f = rule.formula;
            const size_t op = f.find_first_of("<>=");
            if (op != std::string::npos) {
                const double b = RuleNumber(f.substr(op + 1));
                if (f[op] == '>') match = cell->number > b;
                else if (f[op] == '<') match = cell->number < b;
                else match = std::fabs(cell->number - b) < 1e-9;
            }
        } else if (rule.type == "dataBar" && cell && cell->type == xlsx::CellType::Number) {
            const auto& values = RuleNumbers(sheet, rule);
            double lo = CfvoValue(rule, 0, values);
            double hi = CfvoValue(rule, 1, values);
            if (rule.cfvoValues.size() < 2) {
                lo = values.empty() ? 0.0 : values.front();
                hi = values.empty() ? RuleNumber(rule.formula) : values.back();
            }
            if (hi > lo) {
                const float ratio = std::clamp(
                    static_cast<float>((cell->number - lo) / (hi - lo)), 0.0f, 1.0f);
                const uint32_t c = rule.colors.empty() ? 0xFF638EC6u : rule.colors.front();
                // Blend towards the bar colour: a readable approximation of an
                // Excel data bar, drawn as the cell's background.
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
                   rule.colors.size() >= 2) {
            const auto& values = RuleNumbers(sheet, rule);
            std::vector<double> thresholds;
            thresholds.reserve(rule.colors.size());
            for (size_t i = 0; i < rule.colors.size(); ++i) {
                if (i < rule.cfvoTypes.size()) {
                    thresholds.push_back(CfvoValue(rule, i, values));
                } else if (values.empty()) {
                    thresholds.push_back(0.0);
                } else {
                    const double t = rule.colors.size() > 1
                        ? static_cast<double>(i) / static_cast<double>(rule.colors.size() - 1)
                        : 0.0;
                    thresholds.push_back(values.front() +
                        (values.back() - values.front()) * t);
                }
            }
            for (size_t i = 1; i < thresholds.size(); ++i)
                thresholds[i] = std::max(thresholds[i], thresholds[i - 1]);
            const double v = cell->number;
            if (v <= thresholds.front()) {
                style.fill = rule.colors.front();
                match = true;
            } else if (v >= thresholds.back()) {
                style.fill = rule.colors.back();
                match = true;
            } else {
                for (size_t seg = 0; seg + 1 < thresholds.size(); ++seg) {
                    if (v > thresholds[seg + 1]) continue;
                    const double lo = thresholds[seg];
                    const double hi = thresholds[seg + 1];
                    const double t = hi > lo ? std::clamp((v - lo) / (hi - lo), 0.0, 1.0) : 0.0;
                    const uint32_t a = rule.colors[seg];
                    const uint32_t b = rule.colors[seg + 1];
                    auto mix = [&](int shift) {
                        const int ca = static_cast<int>((a >> shift) & 0xFF);
                        const int cb = static_cast<int>((b >> shift) & 0xFF);
                        return static_cast<uint32_t>(ca + static_cast<int>((cb - ca) * t));
                    };
                    style.fill = 0xFF000000u | (mix(16) << 16) | (mix(8) << 8) | mix(0);
                    match = true;
                    break;
                }
            }
        }
        if (match && rule.dxfId >= 0 && rule.dxfId < static_cast<int>(sheet.Dxfs().size())) {
            const auto& dxf = sheet.Dxfs()[static_cast<size_t>(rule.dxfId)];
            if (dxf.fillSet) style.fill = dxf.fill;
            if (dxf.colorSet) style.color = dxf.color;
            if (dxf.boldSet) style.bold = dxf.bold;
            if (dxf.italicSet) style.italic = dxf.italic;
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
    result->h = PageHeight(*sheet, page) + kXlsxColHeaderHeight;

    // Excel-like sheet furniture: a fixed row-number gutter and a column-letter
    // band. They are page boxes so the grid content is always clipped around
    // them and they stay put while the data area scrolls.
    {
        PageBox columnBand;
        columnBand.rect = wui::Rect{0.0f, 0.0f, result->w, kXlsxColHeaderHeight};
        columnBand.fill = 0xFFF1F3F5u;
        columnBand.border = 0xFFC4CAD3u;
        columnBand.borderWidth = 1.0f;
        result->boxes.push_back(columnBand);
        PageBox rowBand;
        rowBand.rect = wui::Rect{0.0f, 0.0f, kXlsxRowHeaderWidth, result->h};
        rowBand.fill = 0xFFF1F3F5u;
        rowBand.border = 0xFFC4CAD3u;
        rowBand.borderWidth = 1.0f;
        result->boxes.push_back(rowBand);
    }

    const int rowBegin = (page - 1) * rowsPerBand_;
    const int scrollStart = ScrollStart();
    const int rowEnd = std::min<int>(rowBegin + rowsPerBand_,
                                     static_cast<int>(visibleRows_.size()) - scrollStart);
    const float viewW = viewportW_ / std::max(0.1f, scale);
    float frozenW = 0;
    for (int c = 0; c < frozenCols_ && c < sheet->MaxCol(); ++c)
        frozenW += sheet->ColWidth(c);
    const bool showFilterArrow = sheet->HasAutoFilter() && sheet->FilterHeaderRow() >= 0;
    xlsx::FormulaEvaluator formulaEval(*sheet);
    const auto rowHeightOf = [&](int row) {
        const float h = sheet->RowHeight(row);
        return h > 0.5f ? h : rowHeight_;
    };

    struct VisibleColumn {
        int col = 0;
        float x = 0.0f;
        float width = 0.0f;
    };
    std::vector<VisibleColumn> visibleCols;
    std::vector<std::pair<wui::Rect, int>> columnHits;
    std::vector<std::pair<wui::Rect, int>> rowHits;
    std::vector<std::pair<wui::Rect, int>> filterHits;
    {
        float layoutX = 0.0f;
        const float leftEdge = kXlsxRowHeaderWidth;
        for (int col = 0; col < sheet->MaxCol(); ++col) {
            const float width = sheet->ColWidth(col);
            if (width <= 0.0f) continue;
            const float drawX = col < frozenCols_
                ? leftEdge + layoutX
                : leftEdge + frozenW + (layoutX - frozenW) - gridX_;
            if (drawX + width > leftEdge && drawX < viewW)
                visibleCols.push_back({col, drawX, width});
            layoutX += width;
        }
    }

    // Column letters, positioned exactly like their data columns so frozen
    // columns stay anchored and the rest follow the horizontal scroll.
    const float headerFont = 10.5f;
    const float headerLine = headerFont * 1.3f;
    for (const auto& vc : visibleCols) {
        columnHits.push_back({wui::Rect{vc.x, 0.0f, vc.width, kXlsxColHeaderHeight},
                              vc.col});
        auto& headerRules = vc.col < frozenCols_ ? result->frontRules : result->rules;
        headerRules.push_back(wui::Rect{vc.x + vc.width, 0.0f, 1.0f,
                                        kXlsxColHeaderHeight});
        const std::wstring label = ColumnName(vc.col);
        const float tw = Measure(label, headerFont, 400, L"Segoe UI", false);
        float tx = vc.x + std::max(2.0f, (vc.width - tw) * 0.5f);
        tx = std::max(tx, kXlsxRowHeaderWidth + 2.0f);
        const float clipW = vc.x + vc.width - tx - 1.0f;
        if (clipW <= 1.0f) continue;
        TextSpan span;
        span.index = -1;
        span.rect = wui::Rect{tx, std::max(1.0f, (kXlsxColHeaderHeight - headerLine) * 0.5f),
                              std::max(tw, 1.0f), headerLine};
        span.text = label;
        span.fontSize = headerFont;
        span.weight = 400;
        span.color = 0xFF333D4Au;
        span.paint = true;
        span.family = L"Segoe UI";
        span.clipWidth = std::min(std::max(tw, 1.0f), clipW);
        span.wrapText = false;
        span.gridFrozen = vc.col < frozenCols_;
        result->spans.push_back(std::move(span));
    }

    int cursor = 0;
    auto emitCell = [&](int row, float y, int col, float drawX, float width, float rh) {
        xlsx::XlsxCell cellCopy;
        const xlsx::XlsxCell* found = sheet->FindCell(row, col);
        const xlsx::XlsxCell* cell = nullptr;
        if (found) {
            cellCopy = *found;
            // Keeping a stack copy is important: evaluating a formula may load
            // distant row blocks and evict the block this cell came from.
            if (!cellCopy.hasCachedValue && !cellCopy.formula.empty())
                formulaEval.Resolve(cellCopy);
            cell = &cellCopy;
        }
        const xlsx::MergeRange* merge = sheet->MergeFor(row, col);
        bool covered = false;
        if (merge && (merge->r1 != row || merge->c1 != col)) covered = true;

        wui::Rect rect{drawX, y, width, rh};
        if (merge && !covered) {
            float mw = 0;
            for (int c = merge->c1; c <= merge->c2; ++c) mw += sheet->ColWidth(c);
            rect.w = mw;
            if (merge->r2 > row) {
                float mh = 0;
                for (int rr = row; rr <= merge->r2; ++rr)
                    if (!sheet->RowHidden(rr)) mh += rowHeightOf(rr);
                rect.h = std::max(rect.h, mh);
            }
            rect.h = std::min(rect.h, std::max(rh, result->h - y));
        }

        if (cell && !covered) {
            xlsx::XlsxCellStyle style = styles_.Get(cell->style);
            ApplyConditional(*sheet, style, cell, row, col);
            if ((style.fill >> 24) != 0) {
                // Cell shading belongs to the whole cell (including the blank
                // space below wrapped text), not just to the text span box.
                PageBox fillBox;
                fillBox.rect = rect;
                fillBox.fill = style.fill;
                result->boxes.push_back(std::move(fillBox));
            }
            std::wstring text = styles_.Format(*cell, pkg_.Date1904());

            const std::wstring family = ResolveFamily(style.family, text);
            const float tw = Measure(text, style.size, style.bold ? 700 : 400,
                                     family, style.italic);
            const float pad = 2.0f;
            const float bottomPad = 2.0f; // room for DWrite descenders at the cell border
            float tx = rect.x + pad;
            if (style.hAlign == 1) tx = rect.x + std::max(pad, (rect.w - tw) * 0.5f);
            else if (style.hAlign == 2) tx = rect.x + std::max(pad, rect.w - tw - pad);
            const float lineH = wui::TextSystem::Get()
                ? wui::TextSystem::Get()->LineHeight(style.size, family)
                : style.size * 1.3f;
            float ty = rect.y + std::max(1.0f, (rect.h - lineH) * 0.5f);
            if (style.vAlign == 0) ty = rect.y + 1.0f;
            else if (style.vAlign == 2) ty = rect.y + std::max(1.0f, rect.h - lineH - 1.0f);

            float spanX = tx;
            float spanY = ty;
            float spanW = std::max(tw, 1.0f);
            float spanH = lineH;
            float clipWidth = 0.0f;
            if (style.wrap) {
                const float innerW = std::max(1.0f, rect.w - pad * 2.0f);
                const int weight = style.bold ? 700 : 400;
                // Fallback when DirectWrite cannot measure: simulate word
                // wrapping. Dividing total paragraph width by column width
                // undercounts ragged lines, so count words greedily here.
                const float spaceW = Measure(L" ", style.size, weight, family, style.italic);
                auto wrappedLines = [&](const std::wstring& paragraph) -> float {
                    if (paragraph.empty()) return 1.0f;
                    float lines = 1.0f;
                    float used = 0.0f;
                    size_t at = 0;
                    while (at < paragraph.size()) {
                        while (at < paragraph.size() && paragraph[at] == L' ') ++at;
                        if (at >= paragraph.size()) break;
                        size_t end = at;
                        while (end < paragraph.size() && paragraph[end] != L' ') ++end;
                        const std::wstring word = paragraph.substr(at, end - at);
                        const float wordW = Measure(word, style.size, weight, family, style.italic);
                        if (wordW > innerW) {
                            if (used > 0.0f) { lines += 1.0f; used = 0.0f; }
                            float acc = 0.0f;
                            for (wchar_t ch : word) {
                                const float chW = Measure(std::wstring(1, ch), style.size,
                                                          weight, family, style.italic);
                                if (acc > 0.0f && acc + chW > innerW) {
                                    lines += 1.0f;
                                    acc = 0.0f;
                                }
                                acc += chW;
                            }
                            used = acc;
                        } else {
                            const float need = (used > 0.0f ? spaceW : 0.0f) + wordW;
                            if (used > 0.0f && used + need > innerW) {
                                lines += 1.0f;
                                used = wordW;
                            } else {
                                used += need;
                            }
                        }
                        at = end;
                    }
                    return lines;
                };
                float lineCount = 0.0f;
                size_t at = 0;
                while (at <= text.size()) {
                    const size_t next = text.find(L'\n', at);
                    const size_t end = next == std::wstring::npos ? text.size() : next;
                    lineCount += wrappedLines(text.substr(at, end - at));
                    if (next == std::wstring::npos) break;
                    at = next + 1;
                }
                float textH = WrappedTextHeight(text, style.size, weight, family,
                                                style.italic, innerW);
                if (textH <= 0.0f) textH = std::max(lineH, lineCount * lineH);
                // D2D centres a text layout vertically in its rect. Give the
                // span the full wrapped height plus a small gap on each side,
                // then place that span at the requested edge of the cell.
                const float wrapH = textH + bottomPad * 2.0f;
                spanX = rect.x + pad;
                spanW = innerW;
                clipWidth = innerW;
                if (rect.h >= wrapH) {
                    spanH = wrapH;
                    if (style.vAlign == 1)
                        spanY = rect.y + (rect.h - spanH) * 0.5f;
                    else if (style.vAlign == 2)
                        spanY = rect.Bottom() - spanH;
                    else
                        spanY = rect.y + bottomPad;
                } else {
                    // Row is still too short: clip at the row border instead of
                    // letting a taller centred layout spill into the next row.
                    spanH = rect.h;
                    spanY = rect.y;
                }
            } else {
                // Let the alignment place the glyphs, but never past the cell's
                // right edge (the sample workbooks otherwise overlap the next
                // column when a long description fills a narrow cell).
                clipWidth = std::max(1.0f, rect.Right() - tx);
            }

            TextSpan span;
            span.index = cursor;
            span.rect = wui::Rect{spanX, spanY, spanW, spanH};
            span.text = text;
            span.fontSize = style.size;
            span.weight = style.bold ? 700 : 400;
            span.color = style.color;
            span.paint = true;
            span.family = family;
            span.italic = style.italic;
            span.underline = style.underline;
            span.strike = style.strike;
            span.clipWidth = clipWidth;
            span.wrapText = style.wrap;
            span.gridFrozen = col < frozenCols_;
            if (style.wrap) span.align = style.hAlign;
            result->spans.push_back(std::move(span));

            cursor += static_cast<int>(text.size()) + 1;

            auto& edgeRules = col < frozenCols_ ? result->frontRules : result->rules;
            if (style.border[0]) edgeRules.push_back(wui::Rect{rect.x, rect.y, 1.0f, rect.h});
            if (style.border[1]) edgeRules.push_back(wui::Rect{rect.x, rect.y, rect.w, 1.0f});
            if (style.border[2]) edgeRules.push_back(wui::Rect{rect.Right(), rect.y, 1.0f, rect.h});
            if (style.border[3]) edgeRules.push_back(wui::Rect{rect.x, rect.Bottom(), rect.w, 1.0f});
        }

        // AutoFilter dropdown marker on header cells (paint-only, not selectable).
        if (!covered && showFilterArrow && row == sheet->FilterHeaderRow() &&
            sheet->InFilterRange(row, col)) {
            TextSpan arrow;
            arrow.index = -1;
            arrow.rect = wui::Rect{drawX + width - 12.0f, y + 1.0f, 10.0f,
                                   std::max(8.0f, rh - 2.0f)};
            arrow.text = L"\u25BE";
            arrow.fontSize = 8.0f;
            arrow.color = 0xFF44546Au;
            arrow.paint = true;
            arrow.gridFrozen = col < frozenCols_;
            result->spans.push_back(std::move(arrow));
            filterHits.push_back({wui::Rect{drawX + width - 28.0f, y, 28.0f, rh}, col});
        }

        // Excel's default worksheet grid. Draw it per cell after merging so a
        // merged range gets one outer rectangle and no internal lines, and skip
        // covered cells entirely. Explicit cell borders may add a second rule at
        // the same edge; that keeps bordered tables crisp without hiding the
        // default grid in the rest of the sheet.
        if (!covered) {
            auto& cellRules = col < frozenCols_ ? result->frontRules : result->rules;
            cellRules.push_back(wui::Rect{rect.x, rect.y, rect.w, 1.0f});
            cellRules.push_back(wui::Rect{rect.x, rect.Bottom(), rect.w, 1.0f});
            cellRules.push_back(wui::Rect{rect.x, rect.y, 1.0f, rect.h});
            cellRules.push_back(wui::Rect{rect.Right(), rect.y, 1.0f, rect.h});
        }
    };

    auto renderRow = [&](int row, float y, float rh) {
        for (const auto& vc : visibleCols)
            emitCell(row, y, vc.col, vc.x, vc.width, rh);
    };

    auto addRowHeader = [&](int row, float y, float rh) {
        const std::wstring label = std::to_wstring(row + 1);
        const float tw = Measure(label, headerFont, 400, L"Segoe UI", false);
        TextSpan span;
        span.index = -1;
        span.rect = wui::Rect{
            std::max(2.0f, kXlsxRowHeaderWidth - tw - 5.0f),
            y + std::max(1.0f, (rh - headerLine) * 0.5f),
            std::max(tw, 1.0f), headerLine};
        span.text = label;
        span.fontSize = headerFont;
        span.weight = 400;
        span.color = 0xFF333D4Au;
        span.paint = true;
        span.family = L"Segoe UI";
        span.clipWidth = std::max(1.0f, kXlsxRowHeaderWidth - 2.0f);
        span.wrapText = false;
        span.gridFrozen = true;
        result->spans.push_back(std::move(span));
        result->frontRules.push_back(wui::Rect{0.0f, y, kXlsxRowHeaderWidth, 1.0f});
        rowHits.push_back({wui::Rect{0.0f, y, kXlsxRowHeaderWidth, rh}, row});
    };

    // Frozen rows repeat at the top of every virtual page (a per-page overlay),
    // so they stay visible while other rows scroll.
    float y = kXlsxColHeaderHeight;
    for (int fr = 0; fr < frozenRows_; ++fr) {
        const float rh = rowHeightOf(fr);
        renderRow(fr, y, rh);
        addRowHeader(fr, y, rh);
        y += rh;
    }
    const float frozenH = y;
    for (int vr = rowBegin; vr < rowEnd; ++vr) {
        const int row = visibleRows_[static_cast<size_t>(scrollStart + vr)];
        const float rh = rowHeightOf(row);
        renderRow(row, y, rh);
        addRowHeader(row, y, rh);
        y += rh;
    }

    const wui::Rect headerBottom{0.0f, kXlsxColHeaderHeight, result->w, 1.0f};
    const wui::Rect gutterRight{kXlsxRowHeaderWidth, 0.0f, 1.0f, result->h};
    result->rules.push_back(headerBottom);
    result->frontRules.push_back(headerBottom);
    result->rules.push_back(gutterRight);
    result->frontRules.push_back(gutterRight);

    // Freeze dividers drawn above the grid.
    if (frozenRows_ > 0) {
        const wui::Rect divider{0, frozenH, viewW, 2.0f};
        result->rules.push_back(divider);
        result->frontRules.push_back(divider);
    }
    if (frozenCols_ > 0) {
        const wui::Rect divider{kXlsxRowHeaderWidth + frozenW, 0, 2.0f, result->h};
        result->rules.push_back(divider);
        result->frontRules.push_back(divider);
    }

    columnHeaderHits_[page] = std::move(columnHits);
    rowHeaderHits_[page] = std::move(rowHits);
    filterArrowHits_[page] = std::move(filterHits);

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
        if (span.index < 0) continue;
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
        if (span.index < 0) continue;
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
    constexpr size_t kMaxHits = 2000;
    constexpr size_t kMaxCandidatePages = 512;
    const int savedActive = active_;
    const float savedGridX = gridX_;

    // Search every sheet at cell level first, then render only the pages that
    // actually contain a candidate cell. This covers all sheets and rows
    // without rendering every virtual page of a million-row workbook.
    for (int si = 0; si < SheetCount() && hits.size() < kMaxHits; ++si) {
        if (si != active_) {
            if (!SetActiveSheet(si)) continue;
        } else {
            SyncSheetState();
        }
        XlsxSheet* sheet = Sheet();
        if (!sheet) continue;

        xlsx::FormulaEvaluator evaluator(*sheet);
        std::set<int> candidatePages;
        sheet->ForEachCell([&](const xlsx::XlsxCell& source) {
            if (candidatePages.size() >= kMaxCandidatePages) return;
            xlsx::XlsxCell cell = source;
            if (!cell.hasCachedValue && !cell.formula.empty()) evaluator.Resolve(cell);
            const std::wstring text = Fold(styles_.Format(cell, pkg_.Date1904()));
            if (text.find(foldedNeedle) == std::wstring::npos) return;
            candidatePages.insert(PageForRow(cell.row));
        });

        for (int page : candidatePages) {
            if (hits.size() >= kMaxHits) break;
            const auto p = RenderPage(page, 1.0f, 1.0f);
            if (!p) continue;
            for (const auto& span : p->spans) {
                if (span.index < 0) continue;
                const std::wstring text = Fold(span.text);
                size_t pos = 0;
                while ((pos = text.find(foldedNeedle, pos)) != std::wstring::npos) {
                    SearchHit hit;
                    hit.page = page;
                    hit.start = span.index + static_cast<int>(pos);
                    hit.end = hit.start + static_cast<int>(foldedNeedle.size());
                    hit.sheet = si;
                    hits.push_back(hit);
                    pos += foldedNeedle.size();
                    if (hits.size() >= kMaxHits) break;
                }
                if (hits.size() >= kMaxHits) break;
            }
        }
    }

    if (savedActive != active_) {
        if (SetActiveSheet(savedActive)) {
            gridX_ = savedGridX;
            ClearPageCache();
        }
    } else {
        gridX_ = savedGridX;
    }
    return hits;
}

} // namespace pent
