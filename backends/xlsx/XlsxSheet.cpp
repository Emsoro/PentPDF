#include "XlsxSheet.h"

#include <windows.h>

#include <algorithm>
#include <atomic>
#include <cstdlib>
#include <sstream>

namespace pent {
namespace xlsx {
namespace {

constexpr int kRowBlockSize = 256;
constexpr size_t kMaxCachedRowBlocks = 32;
// Worksheets above this uncompressed size are streamed to a temp file and
// indexed by a worker thread; small ones are cheaper to index synchronously.
constexpr uint64_t kBackgroundIndexThreshold = 2ull * 1024 * 1024;
constexpr size_t kInitialPrefixRows = 256;
constexpr size_t kInitialPrefixLimit = 8ull * 1024 * 1024;

std::wstring MakeSheetTempPath() {
    static std::atomic<uint64_t> counter{0};
    wchar_t dir[MAX_PATH]{};
    const DWORD n = GetTempPathW(MAX_PATH, dir);
    std::wstring path(n > 0 ? std::wstring(dir, n) : std::wstring(L"."));
    if (!path.empty() && path.back() != L'\\' && path.back() != L'/') path.push_back(L'\\');
    path += L"pentpdf_xlsx_" + std::to_wstring(GetCurrentProcessId()) + L"_" +
            std::to_wstring(++counter) + L".xml";
    return path;
}

int LetterValue(char c) {
    if (c >= 'a') c = static_cast<char>(c - 'a' + 'A');
    return c >= 'A' && c <= 'Z' ? c - 'A' + 1 : 0;
}

// Parses a cell reference like "$AA$12" into a 0-based column and 1-based row.
bool ParseRef(std::string_view ref, int& col, int& row) {
    col = 0;
    row = 0;
    size_t i = 0;
    if (i < ref.size() && ref[i] == '$') ++i;
    while (i < ref.size() && LetterValue(ref[i]) > 0) {
        col = col * 26 + LetterValue(ref[i]);
        ++i;
    }
    if (col == 0) return false;
    --col;
    if (i < ref.size() && ref[i] == '$') ++i;
    const size_t digitStart = i;
    while (i < ref.size() && ref[i] >= '0' && ref[i] <= '9') {
        row = row * 10 + (ref[i] - '0');
        ++i;
    }
    if (i == digitStart) return false;
    return true;
}

bool ParseRef(const std::string& ref, int& col, int& row) {
    return ParseRef(std::string_view(ref), col, row);
}

std::vector<std::string> SplitSpace(const std::string& s) {
    std::vector<std::string> out;
    std::istringstream is(s);
    std::string part;
    while (is >> part) out.push_back(part);
    return out;
}

void ExpandRange(const std::string& ref, std::vector<std::pair<int64_t, int64_t>>& out) {
    const size_t colon = ref.find(':');
    int c1 = 0, r1 = 0, c2 = 0, r2 = 0;
    if (!ParseRef(ref.substr(0, colon == std::string::npos ? ref.size() : colon), c1, r1)) return;
    if (colon == std::string::npos) { c2 = c1; r2 = r1; }
    else if (!ParseRef(ref.substr(colon + 1), c2, r2)) return;
    const int64_t a = static_cast<int64_t>(r1 - 1) * 16384 + c1;
    const int64_t b = static_cast<int64_t>(r2 - 1) * 16384 + c2;
    out.push_back({std::min(a, b), std::max(a, b)});
}

bool BoolAttr(const std::string& value) {
    return value == "1" || value == "true";
}

// The background indexer finishes away from the UI thread. Mark the process's
// main window paint-dirty so the view consumes the completed index even when
// the user has stopped interacting with the scrollbar.
void WakeMainWindow() {
    EnumWindows([](HWND hwnd, LPARAM) -> BOOL {
        DWORD pid = 0;
        GetWindowThreadProcessId(hwnd, &pid);
        if (pid == GetCurrentProcessId() && IsWindowVisible(hwnd) &&
            GetWindow(hwnd, GW_OWNER) == nullptr) {
            // Schedule a frame tick rather than a raw paint: onFrame polls the
            // completed index and republishes page-count bindings first.
            PostMessageW(hwnd, WM_APP + 0x51, 0, 0);
            return FALSE;
        }
        return TRUE;
    }, 0);
}

} // namespace

XlsxSheet::XlsxSheet() = default;
XlsxSheet::~XlsxSheet() { Close(); }

int XlsxSheet::ColFromRef(const std::string& ref, int& row) const {
    int col = 0;
    ParseRef(ref, col, row);
    return col;
}

void XlsxSheet::Close() {
    cancel_.store(true);
    stateCv_.notify_all();
    if (worker_.joinable()) worker_.join();

    if (mappedData_) UnmapViewOfFile(mappedData_);
    if (mappedHandle_) CloseHandle(static_cast<HANDLE>(mappedHandle_));
    if (fileRead_) CloseHandle(static_cast<HANDLE>(fileRead_));
    if (fileWrite_) CloseHandle(static_cast<HANDLE>(fileWrite_));
    if (!tempPath_.empty()) DeleteFileW(tempPath_.c_str());
    mappedData_ = nullptr;
    mappedHandle_ = nullptr;
    fileRead_ = nullptr;
    fileWrite_ = nullptr;
    mappedSize_ = 0;
    xmlSize_ = 0;
    tempPath_.clear();
    background_ = false;
    cancel_.store(false);
    indexDone_.store(true);
    indexFailed_.store(false);
    {
        std::lock_guard<std::mutex> lock(stateMutex_);
        initialReady_ = false;
        pending_.reset();
    }

    xml_.clear();
    shared_ = nullptr;
    rows_.clear();
    rowBlocks_.clear();
    cacheStamp_ = 0;
    cols_.clear();
    colWidthOverrides_.clear();
    rowHeights_.clear();
    rowHeightOverrides_.clear();
    hiddenRows_.clear();
    merges_.clear();
    condRules_.clear();
    dxfs_.clear();
    name_.clear();
    freeze_ = FreezePane{};
    hasFilter_ = false;
    filterRef_.clear();
    filterColumn_ = -1;
    filterValue_.clear();
    freezeRowsUser_ = false;
    freezeColsUser_ = false;
    maxRow_ = maxCol_ = 0;
    defaultRowH_ = 15.0f * kXlsxPointToDip;
    defaultColW_ = 48.0f * kXlsxPointToDip;
    revision_ = 0;
}

bool XlsxSheet::Load(XlsxPackage& pkg, const SheetInfo& info, std::wstring& error) {
    Close();
    name_ = info.name;
    if (!pkg.Has(info.part)) { error = L"Worksheet part is missing"; return false; }

    shared_ = &pkg.SharedStrings();
    LoadDxfs(pkg, pkg.StylesPart());

    const auto loadSynchronously = [&]() -> bool {
        if (!pkg.Read(info.part, xml_, error)) return false;
        IndexState state;
        ParseIndex(xml_, state, true);
        ApplyIndex(std::move(state));
        indexDone_.store(true);
        return true;
    };

    if (pkg.PartSize(info.part) <= kBackgroundIndexThreshold) return loadSynchronously();

    tempPath_ = MakeSheetTempPath();
    HANDLE writer = CreateFileW(tempPath_.c_str(), GENERIC_READ | GENERIC_WRITE,
                                FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                                nullptr, CREATE_ALWAYS,
                                FILE_ATTRIBUTE_TEMPORARY | FILE_FLAG_SEQUENTIAL_SCAN, nullptr);
    if (writer == INVALID_HANDLE_VALUE) {
        tempPath_.clear();
        return loadSynchronously();
    }
    HANDLE reader = CreateFileW(tempPath_.c_str(), GENERIC_READ,
                                FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                                nullptr, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, nullptr);
    if (reader == INVALID_HANDLE_VALUE) {
        CloseHandle(writer);
        DeleteFileW(tempPath_.c_str());
        tempPath_.clear();
        return loadSynchronously();
    }
    fileWrite_ = writer;
    fileRead_ = reader;
    background_ = true;
    cancel_.store(false);
    indexDone_.store(false);
    indexFailed_.store(false);
    initialReady_ = false;
    worker_ = std::thread(&XlsxSheet::IndexWorker, this, &pkg, info.part);

    std::unique_lock<std::mutex> lock(stateMutex_);
    stateCv_.wait(lock, [&] { return initialReady_ || indexDone_.load(); });
    lock.unlock();
    if (indexFailed_.load() && rows_.empty()) {
        error = L"Cannot read worksheet data";
        return false;
    }
    return true;
}

void XlsxSheet::ApplyIndex(IndexState&& state) {
    if (freezeRowsUser_) state.freeze.ySplit = freeze_.ySplit;
    if (freezeColsUser_) state.freeze.xSplit = freeze_.xSplit;
    rows_ = std::move(state.rows);
    cols_ = std::move(state.cols);
    rowHeights_ = std::move(state.rowHeights);
    hiddenRows_ = std::move(state.hiddenRows);
    merges_ = std::move(state.merges);
    condRules_ = std::move(state.condRules);
    freeze_ = std::move(state.freeze);
    hasFilter_ = state.hasFilter;
    filterRef_ = std::move(state.filterRef);
    maxRow_ = state.maxRow;
    maxCol_ = state.maxCol;
    defaultRowH_ = state.defaultRowH;
    defaultColW_ = state.defaultColW;
    rowBlocks_.clear();
    cacheStamp_ = 0;
    ++revision_;
}

void XlsxSheet::SetFilter(int col, const std::wstring& value) {
    if (filterColumn_ == col && filterValue_ == value) return;
    filterColumn_ = col;
    filterValue_ = value;
    ++revision_;
}

void XlsxSheet::ClearFilter() {
    if (filterColumn_ < 0 && filterValue_.empty()) return;
    filterColumn_ = -1;
    filterValue_.clear();
    ++revision_;
}

void XlsxSheet::SetFrozenRows(int rows) {
    rows = std::max(0, rows);
    if (freeze_.ySplit == rows && freezeRowsUser_) return;
    freeze_.ySplit = rows;
    freezeRowsUser_ = true;
    ++revision_;
}

void XlsxSheet::SetFrozenColumns(int cols) {
    cols = std::max(0, cols);
    if (freeze_.xSplit == cols && freezeColsUser_) return;
    freeze_.xSplit = cols;
    freezeColsUser_ = true;
    ++revision_;
}

bool XlsxSheet::ConsumePendingIndex() {
    std::unique_ptr<IndexState> state;
    {
        std::lock_guard<std::mutex> lock(stateMutex_);
        if (!pending_) return false;
        state = std::move(pending_);
    }
    ApplyIndex(std::move(*state));
    return true;
}

void XlsxSheet::ForEachCell(const std::function<void(const XlsxCell&)>& visit) const {
    int lastBlock = -1;
    for (const auto& span : rows_) {
        const int block = span.row / kRowBlockSize;
        if (block == lastBlock) continue;
        lastBlock = block;
        auto rowBlock = EnsureRowBlock(block);
        for (const auto& cell : rowBlock->cells) visit(cell);
    }
}

void XlsxSheet::LoadDxfs(XlsxPackage& pkg, const std::string& part) {
    pugi::xml_node styles = pkg.Xml(part);
    pugi::xml_node dxfs = Child(styles, "dxfs");
    for (pugi::xml_node d = dxfs.first_child(); d; d = d.next_sibling()) {
        if (!NodeIs(d, "dxf")) continue;
        XlsxCellStyle s;
        s.family = L"Calibri";
        s.color = 0xFF000000;
        if (pugi::xml_node font = Child(d, "font")) {
            if (pugi::xml_node bold = Child(font, "b")) {
                s.boldSet = true;
                s.bold = OnOff(bold, true);
            }
            if (pugi::xml_node italic = Child(font, "i")) {
                s.italicSet = true;
                s.italic = OnOff(italic, true);
            }
            if (pugi::xml_node c = Child(font, "color")) {
                const std::string rgb = Attr(c, "rgb");
                if (!rgb.empty()) {
                    try {
                        const uint32_t v = static_cast<uint32_t>(std::stoul(rgb, nullptr, 16));
                        s.color = rgb.size() == 8 ? v : (0xFF000000u | v);
                        s.colorSet = true;
                    } catch (...) {}
                }
            }
        }
        if (pugi::xml_node pf = Child(Child(d, "fill"), "patternFill")) {
            pugi::xml_node color = Child(pf, "fgColor");
            if (!color) color = Child(pf, "bgColor");
            if (color) {
                const std::string rgb = Attr(color, "rgb");
                if (!rgb.empty()) {
                    try {
                        const uint32_t v = static_cast<uint32_t>(std::stoul(rgb, nullptr, 16));
                        s.fill = rgb.size() == 8 ? v : (0xFF000000u | v);
                        s.fillSet = true;
                    } catch (...) {}
                }
            }
        }
        dxfs_.push_back(std::move(s));
    }
}

// Index pass: record every row's XML byte range and all sheet metadata, but do
// not materialise cell values. Cell parsing happens later for just the row
// blocks that are actually visible.
void XlsxSheet::ParseIndex(std::string_view xml, IndexState& out, bool complete) const {
    auto& rows_ = out.rows;
    auto& cols_ = out.cols;
    auto& rowHeights_ = out.rowHeights;
    auto& hiddenRows_ = out.hiddenRows;
    auto& merges_ = out.merges;
    auto& condRules_ = out.condRules;
    auto& freeze_ = out.freeze;
    auto& hasFilter_ = out.hasFilter;
    auto& filterRef_ = out.filterRef;
    auto& maxRow_ = out.maxRow;
    auto& maxCol_ = out.maxCol;
    auto& defaultRowH_ = out.defaultRowH;
    auto& defaultColW_ = out.defaultColW;

    rows_.clear();
    cols_.clear();
    rowHeights_.clear();
    hiddenRows_.clear();
    merges_.clear();
    condRules_.clear();
    freeze_ = FreezePane{};
    hasFilter_ = false;
    filterRef_.clear();
    maxRow_ = maxCol_ = 0;
    defaultRowH_ = 15.0f * kXlsxPointToDip;
    defaultColW_ = 48.0f * kXlsxPointToDip;

    FastXml x(xml);
    bool inCols = false;
    bool inRuleFormula = false;
    bool inRow = false;
    int nextRow = 0;
    RowSpan rowSpan;
    std::string cfSqref;
    size_t activeRule = static_cast<size_t>(-1);
    CondRule* rulePtr = nullptr;
    int usedMaxRow = 0;
    int usedMaxCol = 0;

    while (x.Next()) {
        const auto type = x.type();
        const std::string& name = x.name();

        if (type == FastXml::Type::Text) {
            if (inRuleFormula && rulePtr) rulePtr->formula += x.value();
            continue;
        }
        if (type == FastXml::Type::End) {
            if (name == "row" && inRow) {
                rowSpan.end = x.tokenEnd();
                if (rowSpan.end > rowSpan.begin) rows_.push_back(rowSpan);
                inRow = false;
            } else if (name == "cols") {
                inCols = false;
            } else if (name == "formula") {
                inRuleFormula = false;
            } else if (name == "cfRule") {
                activeRule = static_cast<size_t>(-1);
                rulePtr = nullptr;
            }
            continue;
        }

        // Start / Empty
        if (name == "dimension") {
            const std::string ref = x.attr("ref");
            const size_t colon = ref.find(':');
            if (colon != std::string::npos) {
                int c = 0, r = 0;
                if (ParseRef(std::string_view(ref).substr(colon + 1), c, r)) {
                    maxRow_ = std::max(maxRow_, r);
                    maxCol_ = std::max(maxCol_, c + 1);
                }
            }
        } else if (name == "sheetFormatPr") {
            const std::string h = x.attr("defaultRowHeight");
            if (!h.empty()) {
                try { defaultRowH_ = static_cast<float>(std::stod(h)) * kXlsxPointToDip; }
                catch (...) {}
            }
            const std::string w = x.attr("defaultColWidth");
            if (!w.empty()) {
                try {
                    defaultColW_ = (static_cast<float>(std::stod(w)) * 7.0f + 5.0f) *
                                   0.75f * kXlsxPointToDip;
                }
                catch (...) {}
            }
        } else if (name == "cols") {
            inCols = true;
        } else if (name == "col" && inCols) {
            ColDef cw;
            cw.min = std::max(0, x.attrInt("min", 1) - 1);
            cw.max = std::max(cw.min, x.attrInt("max", cw.min + 2) - 1);
            const std::string w = x.attr("width");
            if (!w.empty()) {
                try {
                    cw.points = (static_cast<float>(std::stod(w)) * 7.0f + 5.0f) *
                                0.75f * kXlsxPointToDip;
                }
                catch (...) { cw.points = defaultColW_; }
            } else {
                cw.points = defaultColW_;
            }
            cw.hidden = BoolAttr(x.attr("hidden"));
            cols_.push_back(cw);
            maxCol_ = std::max(maxCol_, cw.max + 1);
        } else if (name == "row") {
            const std::string r = x.attr("r");
            int row = nextRow;
            if (!r.empty()) {
                try { row = std::stoi(r) - 1; } catch (...) { row = nextRow; }
            }
            row = std::max(0, row);
            nextRow = row + 1;
            maxRow_ = std::max(maxRow_, row + 1);
            const std::string ht = x.attr("ht");
            if (!ht.empty()) {
                try {
                    rowHeights_[row] = static_cast<float>(std::stod(ht)) * kXlsxPointToDip;
                } catch (...) {}
            }
            if (BoolAttr(x.attr("hidden"))) hiddenRows_.insert(row);
            if (type == FastXml::Type::Empty) {
                RowSpan span;
                span.row = row;
                span.begin = x.tokenBegin();
                span.end = x.tokenEnd();
                if (span.end > span.begin) rows_.push_back(span);
                inRow = false;
            } else {
                inRow = true;
                rowSpan.row = row;
                rowSpan.begin = x.tokenBegin();
                rowSpan.end = 0;
            }
        } else if (name == "c") {
            const std::string ref = x.attr("r");
            int col = 0, row = 0;
            if (ParseRef(std::string_view(ref), col, row)) {
                maxRow_ = std::max(maxRow_, row);
                maxCol_ = std::max(maxCol_, col + 1);
                usedMaxRow = std::max(usedMaxRow, row);
                usedMaxCol = std::max(usedMaxCol, col + 1);
            }
        } else if (name == "mergeCell") {
            const std::string ref = x.attr("ref");
            const size_t colon = ref.find(':');
            int c1 = 0, r1 = 0, c2 = 0, r2 = 0;
            if (ParseRef(std::string_view(ref).substr(0, colon == std::string::npos ? ref.size() : colon), c1, r1)) {
                if (colon == std::string::npos) { c2 = c1; r2 = r1; }
                else ParseRef(std::string_view(ref).substr(colon + 1), c2, r2);
                merges_.push_back({r1 - 1, c1, r2 - 1, c2});
                usedMaxRow = std::max(usedMaxRow, r2);
                usedMaxCol = std::max(usedMaxCol, c2 + 1);
            }
        } else if (name == "pane") {
            freeze_.xSplit = x.attrInt("xSplit", 0);
            freeze_.ySplit = x.attrInt("ySplit", 0);
            freeze_.topLeftCell = x.attr("topLeftCell");
        } else if (name == "autoFilter") {
            hasFilter_ = true;
            filterRef_ = x.attr("ref");
        } else if (name == "conditionalFormatting") {
            cfSqref = x.attr("sqref");
        } else if (name == "cfRule") {
            CondRule rule;
            rule.type = x.attr("type");
            rule.op = x.attr("operator");
            rule.text = x.attr("text");
            rule.dxfId = x.attrInt("dxfId", -1);
            rule.priority = x.attrInt("priority", 0);
            rule.stopIfTrue = BoolAttr(x.attr("stopIfTrue"));
            if (!cfSqref.empty())
                for (const auto& r : SplitSpace(cfSqref)) ExpandRange(r, rule.ranges);
            condRules_.push_back(std::move(rule));
            activeRule = condRules_.size() - 1;
            rulePtr = &condRules_.back();
            if (type == FastXml::Type::Empty) {
                activeRule = static_cast<size_t>(-1);
                rulePtr = nullptr;
            }
        } else if (name == "formula" && activeRule != static_cast<size_t>(-1)) {
            if (!rulePtr->formula.empty()) rulePtr->formula.push_back(' ');
            inRuleFormula = true;
        } else if (name == "cfvo" && rulePtr) {
            rulePtr->cfvoTypes.push_back(x.attr("type"));
            double v = 0;
            const std::string val = x.attr("val");
            if (!val.empty()) { try { v = std::stod(val); } catch (...) {} }
            rulePtr->cfvoValues.push_back(v);
        } else if (name == "color" && rulePtr) {
            const std::string rgb = x.attr("rgb");
            uint32_t c = 0;
            if (!rgb.empty()) {
                try { c = static_cast<uint32_t>(std::stoul(rgb, nullptr, 16)); } catch (...) {}
                if (rgb.size() != 8) c |= 0xFF000000u;
            }
            rulePtr->colors.push_back(c);
        }
    }
    if (inRow && rowSpan.end > rowSpan.begin) rows_.push_back(rowSpan);
    std::sort(rows_.begin(), rows_.end(), [](const RowSpan& a, const RowSpan& b) {
        if (a.row != b.row) return a.row < b.row;
        return a.begin < b.begin;
    });
    // OOXML evaluates rules in ascending priority order. Stable sorting keeps
    // document order for rules that omit or share a priority.
    std::stable_sort(condRules_.begin(), condRules_.end(),
                     [](const CondRule& a, const CondRule& b) {
                         return a.priority < b.priority;
                     });
    // Real-world verification plans often carry formatting-only rows all the
    // way to row 1,048,576 (or formatting-only columns). Once the complete
    // index is known, trim the virtual page range to cells and merges that
    // actually exist instead of showing thousands of blank pages.
    // Always size the visible page range from cells actually present in this
    // pass. For the initial prefix that is only the first ~256 rows; otherwise
    // the view advertises thousands of pages that have not been indexed yet and
    // they look blank until the background pass finishes.
    (void)complete;
    maxRow_ = usedMaxRow;
    maxCol_ = usedMaxCol;
}

// Append the row spans from one complete-row XML slice. Offsets are relative
// to the full worksheet, so progressive batches share the same index layout as
// the final pass and ParseRows can read them from the mapped temp file.
void XlsxSheet::AppendRowSpans(std::string_view xml, uint64_t baseOffset,
                               IndexState& out) const {
    FastXml x(xml);
    bool inRow = false;
    RowSpan rowSpan;
    while (x.Next()) {
        const auto type = x.type();
        const std::string& name = x.name();
        if (type == FastXml::Type::Text) continue;
        if (type == FastXml::Type::End) {
            if (name == "row" && inRow) {
                rowSpan.end = baseOffset + x.tokenEnd();
                if (rowSpan.end > rowSpan.begin) out.rows.push_back(rowSpan);
                inRow = false;
            }
            continue;
        }
        if (name == "row") {
            int row = out.maxRow;
            const std::string r = x.attr("r");
            if (!r.empty()) {
                try { row = std::stoi(r) - 1; } catch (...) { row = out.maxRow; }
            }
            row = std::max(0, row);
            out.maxRow = std::max(out.maxRow, row + 1);
            const std::string ht = x.attr("ht");
            if (!ht.empty()) {
                try { out.rowHeights[row] = static_cast<float>(std::stod(ht)) * kXlsxPointToDip; }
                catch (...) {}
            }
            if (BoolAttr(x.attr("hidden"))) out.hiddenRows.insert(row);
            RowSpan span;
            span.row = row;
            span.begin = baseOffset + x.tokenBegin();
            if (type == FastXml::Type::Empty) {
                span.end = baseOffset + x.tokenEnd();
                if (span.end > span.begin) out.rows.push_back(span);
            } else {
                inRow = true;
                rowSpan = span;
            }
        } else if (name == "c") {
            const std::string ref = x.attr("r");
            int col = 0, row = 0;
            if (ParseRef(std::string_view(ref), col, row)) {
                out.maxRow = std::max(out.maxRow, row);
                out.maxCol = std::max(out.maxCol, col + 1);
            }
        }
    }
    if (inRow && rowSpan.end > rowSpan.begin) out.rows.push_back(rowSpan);
}

// Metadata that follows </sheetData> (merges, filters, conditional formatting)
// is tiny compared with the rows. Parse only that tail for the final progressive
// index instead of re-tokenizing the whole multi-GB worksheet.
void XlsxSheet::ParseTailMetadata(std::string_view xml, IndexState& out) const {
    FastXml x(xml);
    bool inRuleFormula = false;
    std::string cfSqref;
    size_t activeRule = static_cast<size_t>(-1);
    CondRule* rulePtr = nullptr;
    int usedMaxRow = out.maxRow;
    int usedMaxCol = out.maxCol;
    while (x.Next()) {
        const auto type = x.type();
        const std::string& name = x.name();
        if (type == FastXml::Type::Text) {
            if (inRuleFormula && rulePtr) rulePtr->formula += x.value();
            continue;
        }
        if (type == FastXml::Type::End) {
            if (name == "formula") inRuleFormula = false;
            else if (name == "cfRule") { activeRule = static_cast<size_t>(-1); rulePtr = nullptr; }
            continue;
        }
        if (name == "mergeCell") {
            const std::string ref = x.attr("ref");
            const size_t colon = ref.find(':');
            int c1 = 0, r1 = 0, c2 = 0, r2 = 0;
            if (ParseRef(std::string_view(ref).substr(0, colon == std::string::npos ? ref.size() : colon), c1, r1)) {
                if (colon == std::string::npos) { c2 = c1; r2 = r1; }
                else ParseRef(std::string_view(ref).substr(colon + 1), c2, r2);
                out.merges.push_back({r1 - 1, c1, r2 - 1, c2});
                usedMaxRow = std::max(usedMaxRow, r2);
                usedMaxCol = std::max(usedMaxCol, c2 + 1);
            }
        } else if (name == "autoFilter") {
            out.hasFilter = true;
            out.filterRef = x.attr("ref");
        } else if (name == "conditionalFormatting") {
            cfSqref = x.attr("sqref");
        } else if (name == "cfRule") {
            CondRule rule;
            rule.type = x.attr("type");
            rule.op = x.attr("operator");
            rule.text = x.attr("text");
            rule.dxfId = x.attrInt("dxfId", -1);
            rule.priority = x.attrInt("priority", 0);
            rule.stopIfTrue = BoolAttr(x.attr("stopIfTrue"));
            if (!cfSqref.empty())
                for (const auto& r : SplitSpace(cfSqref)) ExpandRange(r, rule.ranges);
            out.condRules.push_back(std::move(rule));
            activeRule = out.condRules.size() - 1;
            rulePtr = &out.condRules.back();
            if (type == FastXml::Type::Empty) {
                activeRule = static_cast<size_t>(-1);
                rulePtr = nullptr;
            }
        } else if (name == "formula" && activeRule != static_cast<size_t>(-1)) {
            if (!rulePtr->formula.empty()) rulePtr->formula.push_back(' ');
            inRuleFormula = true;
        } else if (name == "cfvo" && rulePtr) {
            rulePtr->cfvoTypes.push_back(x.attr("type"));
            double v = 0;
            const std::string val = x.attr("val");
            if (!val.empty()) { try { v = std::stod(val); } catch (...) {} }
            rulePtr->cfvoValues.push_back(v);
        } else if (name == "color" && rulePtr) {
            const std::string rgb = x.attr("rgb");
            uint32_t c = 0;
            if (!rgb.empty()) {
                try { c = static_cast<uint32_t>(std::stoul(rgb, nullptr, 16)); } catch (...) {}
                if (rgb.size() != 8) c |= 0xFF000000u;
            }
            rulePtr->colors.push_back(c);
        }
    }
    out.maxRow = std::max(out.maxRow, usedMaxRow);
    out.maxCol = std::max(out.maxCol, usedMaxCol);
    std::stable_sort(out.condRules.begin(), out.condRules.end(),
                     [](const CondRule& a, const CondRule& b) { return a.priority < b.priority; });
}

// Background indexer for large worksheets: inflate the part to a temporary
// file, publish a first-screen prefix as soon as enough rows are available,
// then finish parsing metadata and the complete row index off the UI thread.
void XlsxSheet::IndexWorker(XlsxPackage* pkg, std::string part) {
    bool published = false;
    bool writeFailed = false;
    size_t rowEnds = 0;
    size_t scanPos = 0;
    std::string prefix;
    IndexState partial;
    size_t publishedRows = 0;
    std::string rowBuffer;
    uint64_t rowBufferBase = 0;

    auto publishInitial = [&](size_t end) {
        if (published || end == 0) return;
        IndexState initial;
        ParseIndex(std::string_view(prefix).substr(0, end), initial, false);
        partial = std::move(initial);
        publishedRows = partial.rows.size();
        FlushFileBuffers(static_cast<HANDLE>(fileWrite_));
        std::lock_guard<std::mutex> lock(stateMutex_);
        ApplyIndex(IndexState(partial));
        initialReady_ = true;
        published = true;
        stateCv_.notify_all();
    };

    const auto sink = [&](const char* data, size_t size) -> bool {
        if (cancel_.load()) return false;
        DWORD written = 0;
        if (size > 0 &&
            (!WriteFile(static_cast<HANDLE>(fileWrite_), data, static_cast<DWORD>(size),
                        &written, nullptr) || written != size)) {
            writeFailed = true;
            return false;
        }
        xmlSize_ += size;
        if (!published) {
            prefix.append(data, size);
            size_t p = scanPos;
            while ((p = prefix.find("</row>", p)) != std::string::npos) {
                p += 6;
                scanPos = p;
                ++rowEnds;
            }
            if (rowEnds >= kInitialPrefixRows ||
                (prefix.size() >= kInitialPrefixLimit && rowEnds > 0)) {
                publishInitial(scanPos);
                rowBuffer.assign(prefix.begin() + static_cast<std::ptrdiff_t>(scanPos),
                                 prefix.end());
                rowBufferBase = scanPos;
                prefix.clear();
                prefix.shrink_to_fit();
            } else if (prefix.size() >= kInitialPrefixLimit) {
                // Pathological single rows: stop buffering and wait for the
                // complete index at the end of the stream.
                prefix.clear();
                scanPos = 0;
                rowEnds = 0;
            }
        } else {
            // The initial prefix is already visible. Keep a rolling buffer of
            // complete <row> elements, extend the partial index and publish it
            // in batches so rows arrive progressively instead of all at once
            // when the full worksheet has been indexed.
            rowBuffer.append(data, size);
            const size_t lastEnd = rowBuffer.rfind("</row>");
            if (lastEnd != std::string::npos) {
                const size_t end = lastEnd + 6;
                AppendRowSpans(std::string_view(rowBuffer).substr(0, end),
                               rowBufferBase, partial);
                rowBuffer.erase(0, end);
                rowBufferBase += end;
                constexpr size_t kProgressiveRows = 100000;
                if (partial.rows.size() >= publishedRows + kProgressiveRows) {
                    auto snapshot = std::make_unique<IndexState>(partial);
                    {
                        std::lock_guard<std::mutex> lock(stateMutex_);
                        pending_ = std::move(snapshot);
                    }
                    publishedRows = partial.rows.size();
                    WakeMainWindow();
                }
            }
        }
        return true;
    };

    std::wstring streamError;
    const bool ok = pkg->Stream(part, sink, streamError);
    if (cancel_.load()) {
        stateCv_.notify_all();
        return;
    }

    if (ok && !writeFailed) {
        FlushFileBuffers(static_cast<HANDLE>(fileWrite_));
        HANDLE mapping = CreateFileMappingW(static_cast<HANDLE>(fileWrite_), nullptr,
                                            PAGE_READONLY, 0, 0, nullptr);
        const char* view = mapping
            ? static_cast<const char*>(MapViewOfFile(mapping, FILE_MAP_READ, 0, 0, 0)) : nullptr;
        if (view) {
            // Complete rows were already appended incrementally; only the tail
            // after the last row still needs parsing. This avoids a second full
            // tokenization pass over the worksheet.
            AppendRowSpans(rowBuffer, rowBufferBase, partial);
            ParseTailMetadata(rowBuffer, partial);
            IndexState complete = std::move(partial);
            {
                std::lock_guard<std::mutex> lock(stateMutex_);
                mappedHandle_ = mapping;
                mappedData_ = view;
                mappedSize_ = xmlSize_;
                if (!published) {
                    ApplyIndex(std::move(complete));
                    published = true;
                } else {
                    pending_ = std::make_unique<IndexState>(std::move(complete));
                }
                initialReady_ = true;
                indexDone_.store(true);
                stateCv_.notify_all();
            }
            WakeMainWindow();
            return;
        }
        if (mapping) CloseHandle(mapping);
    }

    {
        std::lock_guard<std::mutex> lock(stateMutex_);
        if (!published && !prefix.empty()) {
            IndexState initial;
            ParseIndex(prefix, initial, false);
            ApplyIndex(std::move(initial));
        }
        indexFailed_.store(!ok || writeFailed);
        initialReady_ = true;
        indexDone_.store(true);
    }
    stateCv_.notify_all();
    WakeMainWindow();
}

bool XlsxSheet::ReadXmlRange(uint64_t begin, uint64_t end, std::string& out) const {
    out.clear();
    if (begin >= end) return false;
    const uint64_t length = end - begin;
    if (length > 0x7FFFFFFFull) return false;
    {
        std::lock_guard<std::mutex> lock(stateMutex_);
        if (mappedData_) {
            if (end > mappedSize_) return false;
            out.assign(mappedData_ + begin, static_cast<size_t>(length));
            return true;
        }
    }
    if (!xml_.empty()) {
        if (end > xml_.size()) return false;
        out.assign(xml_.data() + begin, static_cast<size_t>(length));
        return true;
    }
    if (!fileRead_) return false;
    out.resize(static_cast<size_t>(length));
    OVERLAPPED ov{};
    ov.Offset = static_cast<DWORD>(begin & 0xFFFFFFFFull);
    ov.OffsetHigh = static_cast<DWORD>(begin >> 32);
    DWORD got = 0;
    if (!ReadFile(static_cast<HANDLE>(fileRead_), out.data(),
                  static_cast<DWORD>(length), &got, &ov) || got != length) {
        out.clear();
        return false;
    }
    return true;
}

// Parse just the <row> elements in one XML range into compact cells.
void XlsxSheet::ParseRows(std::string_view xml, int fallbackRow, std::vector<XlsxCell>& out) const {
    FastXml x(xml);
    bool inCell = false, inV = false, inF = false, inT = false;
    int curRow = fallbackRow, nextCol = 0;
    XlsxCell cell;
    std::string cellType, valueText, formulaText, isText;
    bool sawInline = false;

    auto finalizeCell = [&]() {
        if (!inCell) return;
        cell.row = curRow;
        cell.text.clear();
        cell.number = 0;
        cell.hasCachedValue = !valueText.empty();
        if (cellType == "s") {
            cell.type = CellType::Shared;
            try {
                cell.stringIndex = std::stoi(valueText);
                if (shared_ && cell.stringIndex >= 0 &&
                    cell.stringIndex < static_cast<int>(shared_->size())) {
                    cell.text = (*shared_)[static_cast<size_t>(cell.stringIndex)];
                }
            } catch (...) { cell.stringIndex = -1; }
        } else if (cellType == "b") {
            cell.type = CellType::Boolean;
            cell.booleanValue = valueText == "1" || valueText == "true";
            cell.text = cell.booleanValue ? "TRUE" : "FALSE";
        } else if (cellType == "e") {
            cell.type = CellType::Error;
            cell.text = valueText;
        } else if (cellType == "inlineStr" || sawInline) {
            cell.type = CellType::InlineStr;
            cell.text = isText;
        } else if (cellType == "str" || cellType == "d") {
            cell.type = CellType::FormulaStr;
            cell.text = valueText;
        } else {
            cell.type = CellType::Number;
            try { cell.number = std::stod(valueText); } catch (...) { cell.number = 0; }
        }
        if (!formulaText.empty()) cell.formula = formulaText;
        out.push_back(std::move(cell));
        cell = XlsxCell{};
        cellType.clear();
        valueText.clear();
        formulaText.clear();
        isText.clear();
        sawInline = false;
        inCell = false;
    };

    while (x.Next()) {
        const auto type = x.type();
        const std::string& name = x.name();
        if (type == FastXml::Type::Text) {
            if (inV) valueText += x.value();
            else if (inF) formulaText += x.value();
            else if (inT) isText += x.value();
            continue;
        }
        if (type == FastXml::Type::End) {
            if (name == "v") inV = false;
            else if (name == "f") inF = false;
            else if (name == "t") inT = false;
            else if (name == "c") finalizeCell();
            continue;
        }
        if (type == FastXml::Type::Empty) {
            if (name == "c") { if (inCell) finalizeCell(); continue; }
            if (name == "v" || name == "f" || name == "t") continue;
            if (name == "is") { sawInline = true; continue; }
        }
        // Start / Empty
        if (name == "row") {
            const std::string r = x.attr("r");
            if (!r.empty()) {
                try { curRow = std::max(0, std::stoi(r) - 1); } catch (...) {}
            }
            nextCol = 0;
        } else if (name == "c") {
            if (inCell) finalizeCell();
            inCell = true;
            cell = XlsxCell{};
            cell.style = static_cast<uint32_t>(x.attrInt("s", 0));
            cellType = x.attr("t", "n");
            const std::string ref = x.attr("r");
            if (!ref.empty()) {
                int row = 0, col = 0;
                if (ParseRef(ref, col, row)) {
                    curRow = row - 1;
                    nextCol = col + 1;
                } else {
                    col = nextCol++;
                }
                cell.col = col;
            } else {
                cell.col = nextCol++;
            }
            cell.row = curRow;
            if (type == FastXml::Type::Empty) {
                finalizeCell();
            }
        } else if (name == "v") {
            inV = true;
            valueText.clear();
        } else if (name == "f") {
            inF = true;
            formulaText.clear();
        } else if (name == "is") {
            sawInline = true;
            isText.clear();
        } else if (name == "t") {
            inT = true;
        }
    }
    if (inCell) finalizeCell();
}

std::shared_ptr<const XlsxSheet::RowBlock> XlsxSheet::EnsureRowBlock(int block) const {
    auto it = rowBlocks_.find(block);
    if (it != rowBlocks_.end()) {
        it->second.stamp = ++cacheStamp_;
        return it->second.block;
    }

    auto parsed = std::make_shared<RowBlock>();
    const int firstRow = block * kRowBlockSize;
    const int lastRow = firstRow + kRowBlockSize;
    auto begin = std::lower_bound(rows_.begin(), rows_.end(), firstRow,
                                  [](const RowSpan& s, int row) { return s.row < row; });
    for (auto r = begin; r != rows_.end() && r->row < lastRow; ++r) {
        if (r->end <= r->begin) continue;
        std::string fragment;
        if (!ReadXmlRange(r->begin, r->end, fragment)) continue;
        ParseRows(fragment, r->row, parsed->cells);
    }
    std::sort(parsed->cells.begin(), parsed->cells.end());

    while (rowBlocks_.size() >= kMaxCachedRowBlocks) {
        auto victim = rowBlocks_.end();
        for (auto c = rowBlocks_.begin(); c != rowBlocks_.end(); ++c) {
            if (victim == rowBlocks_.end() || c->second.stamp < victim->second.stamp)
                victim = c;
        }
        if (victim == rowBlocks_.end()) break;
        rowBlocks_.erase(victim);
    }
    CachedBlock entry;
    entry.stamp = ++cacheStamp_;
    entry.block = parsed;
    rowBlocks_[block] = entry;
    return parsed;
}

const XlsxCell* XlsxSheet::FindCell(int row, int col) const {
    if (row < 0 || col < 0) return nullptr;
    const auto block = EnsureRowBlock(row / kRowBlockSize);
    XlsxCell key;
    key.row = row;
    key.col = col;
    auto it = std::lower_bound(block->cells.begin(), block->cells.end(), key,
                               [](const XlsxCell& a, const XlsxCell& b) { return a < b; });
    if (it != block->cells.end() && it->row == row && it->col == col) return &*it;
    return nullptr;
}

// ---- geometry helpers ----------------------------------------------------

float XlsxSheet::ColWidth(int col) const {
    if (col < 0) return defaultColW_;
    const auto overrideIt = colWidthOverrides_.find(col);
    if (overrideIt != colWidthOverrides_.end()) return overrideIt->second;
    for (const auto& c : cols_)
        if (col >= c.min && col <= c.max) return c.hidden ? 0.0f : c.points;
    return defaultColW_;
}

void XlsxSheet::SetColumnWidth(int col, float width) {
    if (col < 0) return;
    colWidthOverrides_[col] = std::max(0.0f, width);
}

float XlsxSheet::RowHeight(int row) const {
    const auto overrideIt = rowHeightOverrides_.find(row);
    if (overrideIt != rowHeightOverrides_.end()) return overrideIt->second;
    auto it = rowHeights_.find(row);
    return it == rowHeights_.end() ? defaultRowH_ : it->second;
}

void XlsxSheet::SetRowHeight(int row, float height) {
    if (row < 0) return;
    rowHeightOverrides_[row] = std::max(0.0f, height);
}

bool XlsxSheet::RowHidden(int row) const { return hiddenRows_.count(row) != 0; }
bool XlsxSheet::ColHidden(int col) const { return ColWidth(col) == 0.0f; }

int XlsxSheet::FilterHeaderRow() const {
    if (filterRef_.empty()) return -1;
    const size_t colon = filterRef_.find(':');
    const std::string first = filterRef_.substr(0, colon == std::string::npos ? filterRef_.size() : colon);
    int col = 0, row = 0;
    if (!ParseRef(first, col, row)) return -1;
    return row - 1;
}

bool XlsxSheet::InFilterRange(int row, int col) const {
    if (filterRef_.empty()) return false;
    const size_t colon = filterRef_.find(':');
    const std::string a = filterRef_.substr(0, colon == std::string::npos ? filterRef_.size() : colon);
    const std::string b = colon == std::string::npos ? a : filterRef_.substr(colon + 1);
    int c1 = 0, r1 = 0, c2 = 0, r2 = 0;
    if (!ParseRef(a, c1, r1) || !ParseRef(b, c2, r2)) return false;
    if (c1 > c2) std::swap(c1, c2);
    if (r1 > r2) std::swap(r1, r2);
    return row >= r1 - 1 && row <= r2 - 1 && col >= c1 && col <= c2;
}

const MergeRange* XlsxSheet::MergeFor(int row, int col) const {
    for (const auto& m : merges_)
        if (row >= m.r1 && row <= m.r2 && col >= m.c1 && col <= m.c2) return &m;
    return nullptr;
}

} // namespace xlsx
} // namespace pent
