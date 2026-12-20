#include "PdfDocument.h"

#include "fpdf_doc.h"
#include "fpdf_text.h"

#include <algorithm>
#include <cmath>
#include <cstdio>

namespace pent {
namespace {

std::vector<uint8_t> ReadFileBytes(const std::wstring& path) {
    FILE* f = nullptr;
    if (_wfopen_s(&f, path.c_str(), L"rb") != 0 || !f) return {};
    std::vector<uint8_t> bytes;
    uint8_t buf[8192];
    size_t n = 0;
    while ((n = std::fread(buf, 1, sizeof(buf), f)) > 0) bytes.insert(bytes.end(), buf, buf + n);
    std::fclose(f);
    return bytes;
}

std::wstring FromUtf16(const unsigned short* p, size_t count) {
    if (!p || count == 0) return {};
    return std::wstring(reinterpret_cast<const wchar_t*>(p), count);
}

// Render 1:1 at the display device resolution: scale * deviceScale exactly
// matches the pixels the D2D target paints, so text and thin lines are drawn by
// PDFium at final size instead of being resampled (a supersampled bitmap that
// is linearly downsampled again reads visibly softer).
constexpr float kRenderSupersample = 1.0f;

std::wstring ErrorText() {
    switch (FPDF_GetLastError()) {
    case FPDF_ERR_FILE: return L"Cannot open the file.";
    case FPDF_ERR_FORMAT: return L"Not a valid PDF file.";
    case FPDF_ERR_PASSWORD: return L"The PDF is password protected.";
    case FPDF_ERR_SECURITY: return L"The PDF has a security error.";
    case FPDF_ERR_PAGE: return L"A page could not be loaded.";
    default: return L"PDFium could not open the document.";
    }
}

void CollectBookmarks(FPDF_DOCUMENT doc, FPDF_BOOKMARK parent,
                      std::vector<std::shared_ptr<OutlineNode>>& out, int depth) {
    if (depth > 16) return;
    FPDF_BOOKMARK bm = FPDFBookmark_GetFirstChild(doc, parent);
    while (bm) {
        const unsigned long bytes = FPDFBookmark_GetTitle(bm, nullptr, 0);
        std::wstring title;
        if (bytes >= 2) {
            std::vector<unsigned short> buf(bytes / 2 + 1, 0);
            FPDFBookmark_GetTitle(bm, buf.data(), bytes);
            title = FromUtf16(buf.data(), (bytes / 2) - 1);
        }
        auto node = std::make_shared<OutlineNode>(title.empty() ? L"(untitled)" : title, 0);
        FPDF_DEST dest = FPDFBookmark_GetDest(doc, bm);
        node->target = dest ? FPDFDest_GetDestPageIndex(doc, dest) + 1 : 0;
        CollectBookmarks(doc, bm, node->Children(), depth + 1);
        out.push_back(std::move(node));
        bm = FPDFBookmark_GetNextSibling(doc, bm);
    }
}

} // namespace

void InitPdfium() { FPDF_InitLibrary(); }
// No ShutdownPdfium on purpose: FPDF_DestroyLibrary frees globals that
// pdfium's own static destructors still touch, so exiting after it access
// violates. The process teardown reclaims the library instead.

bool PdfDocument::Open(const std::wstring& path, std::wstring& error) {
    Close();
    bytes_ = ReadFileBytes(path);
    if (bytes_.empty()) { error = L"Cannot read the file."; return false; }
    doc_ = FPDF_LoadMemDocument64(bytes_.data(), static_cast<size_t>(bytes_.size()), nullptr);
    if (!doc_) { error = ErrorText(); bytes_.clear(); return false; }
    path_ = path;

    // PageSize() is called for every page on each layout / paint. Measure all
    // pages once here — but via the cheap by-index query instead of FPDF_LoadPage:
    // loading every page object made an 800-page document spend seconds at open.
    pageSizes_.clear();
    const int count = FPDF_GetPageCount(doc_);
    pageSizes_.reserve(count);
    for (int i = 0; i < count; ++i) {
        FS_SIZEF sz{};
        if (FPDF_GetPageSizeByIndexF(doc_, i, &sz) && sz.width > 0 && sz.height > 0)
            pageSizes_.push_back({sz.width, sz.height});
        else
            pageSizes_.push_back({});
    }

    // Start the lazy prefetch worker (see PrefetchWorker).
    quitting_ = false;
    worker_ = std::thread(&PdfDocument::PrefetchWorker, this);
    return true;
}

void PdfDocument::Close() {
    {
        std::lock_guard<std::mutex> lock(renderMutex_);
        quitting_ = true;
        prefetch_.clear();
    }
    prefetchCv_.notify_all();
    if (worker_.joinable()) worker_.join();
    cache_.clear();
    lru_.clear();
    quadSpanCache_.clear();
    pageSizes_.clear();
    cachedScale_ = -1.0f;
    cachedDeviceScale_ = -1.0f;
    if (doc_) { FPDF_CloseDocument(doc_); doc_ = nullptr; }
    bytes_.clear();
    path_.clear();
}

int PdfDocument::PageCount() const { return doc_ ? FPDF_GetPageCount(doc_) : 0; }

wui::Size PdfDocument::PageSize(int page, float scale) const {
    if (page < 1 || page > static_cast<int>(pageSizes_.size())) return {};
    const wui::Size& s = pageSizes_[page - 1];
    return {s.w * scale, s.h * scale};
}

std::vector<std::shared_ptr<OutlineNode>> PdfDocument::Outline() const {
    std::vector<std::shared_ptr<OutlineNode>> out;
    if (!doc_) return out;
    std::lock_guard<std::mutex> lock(renderMutex_);
    CollectBookmarks(doc_, nullptr, out, 0);
    return out;
}

// Lock must be held (renderMutex_): pdfium forbids concurrent document use.
std::vector<TextSpan> PdfDocument::SpansForPage(int page, float scale) {
    std::vector<TextSpan> spans;
    if (!doc_ || page < 1 || page > PageCount()) return spans;
    FPDF_PAGE p = FPDF_LoadPage(doc_, page - 1);
    if (!p) return spans;
    // Char boxes come back in raw PDF user space (relative to the media box origin),
    // while the renderer shows the crop box region. Documents whose crop box origin is
    // not (0,0) would paint highlights shifted up-right by exactly that origin, so
    // subtract it: x' = left - bbox.left, y' = bbox.top - top.
    FS_RECTF bbox{0, 0, 0, 0};
    float pageH = FPDF_GetPageHeightF(p);
    float originX = 0;
    float topY = pageH;
    if (FPDF_GetPageBoundingBox(p, &bbox) && bbox.right > bbox.left && bbox.top > bbox.bottom) {
        originX = bbox.left;
        topY = bbox.top;
        pageH = bbox.top - bbox.bottom;
    }
    FPDF_TEXTPAGE text = FPDFText_LoadPage(p);
    if (text) {
        const int count = FPDFText_CountChars(text);
        // One batched text query instead of reloading the page for every single
        // character (the old per-char TextAt made first renders very slow).
        std::wstring all;
        if (count > 0) {
            std::vector<unsigned short> buf(static_cast<size_t>(count) + 1, 0);
            const int n = FPDFText_GetText(text, 0, count, buf.data());
            if (n > 1) all = FromUtf16(buf.data(), static_cast<size_t>(n - 1));
        }
        spans.reserve(count);
        for (int i = 0; i < count; ++i) {
            double left = 0, right = 0, bottom = 0, top = 0;
            if (!FPDFText_GetCharBox(text, i, &left, &right, &bottom, &top)) continue;
            TextSpan span;
            span.index = i;
            span.rect = wui::Rect{(static_cast<float>(left) - originX) * scale,
                                  (topY - static_cast<float>(top)) * scale,
                                  static_cast<float>(right - left) * scale,
                                  static_cast<float>(top - bottom) * scale};
            if (static_cast<size_t>(i) < all.size()) span.text.assign(1, all[static_cast<size_t>(i)]);
            spans.push_back(std::move(span));
        }
        FPDFText_ClosePage(text);
    }
    FPDF_ClosePage(p);
    return spans;
}

std::shared_ptr<Page> PdfDocument::RenderPage(int page, float scale, float deviceScale) {
    if (!doc_ || page < 1 || page > PageCount()) return nullptr;
    std::shared_ptr<Page> result;
    {
        std::lock_guard<std::mutex> lock(renderMutex_);
        result = RenderPageLocked(page, scale, deviceScale);
        if (result) EnqueuePrefetchLocked(page, scale, deviceScale);
    }
    prefetchCv_.notify_one();
    return result;
}

// Lock held. Renders and caches one page.
std::shared_ptr<Page> PdfDocument::RenderPageLocked(int page, float scale, float deviceScale) {
    if (!doc_ || page < 1 || page > PageCount()) return nullptr;
    if (scale <= 0.01f) scale = 1.0f;
    if (cachedScale_ != scale || cachedDeviceScale_ != deviceScale) {
        cache_.clear();
        lru_.clear();
        cachedScale_ = scale;
        cachedDeviceScale_ = deviceScale;
    }
    auto it = cache_.find(page);
    if (it != cache_.end()) {
        lru_.remove(page);
        lru_.push_back(page);
        return it->second; // no bitmap copy on every paint
    }

    FPDF_PAGE p = FPDF_LoadPage(doc_, page - 1);
    if (!p) return nullptr;
    auto result = std::make_shared<Page>();
    result->w = FPDF_GetPageWidthF(p);
    result->h = FPDF_GetPageHeightF(p);
    // Zoomed-out pages still raster at full device resolution and let the GPU
    // minify with a high-quality filter: pdfium's own anti-aliasing at 0.5x
    // looks mushy next to a proper downscale of a 1:1 raster.
    const float renderScale = std::max(scale, 1.0f) * deviceScale * kRenderSupersample;
    const int px = std::clamp(static_cast<int>(std::ceil(result->w * renderScale)), 1, 4096);
    const int py = std::clamp(static_cast<int>(std::ceil(result->h * renderScale)), 1, 4096);

    FPDF_BITMAP bmp = FPDFBitmap_CreateEx(px, py, 4, nullptr, 0);
    if (bmp) {
        FPDFBitmap_FillRect(bmp, 0, 0, px, py, 0xFFFFFFFF);
        FPDF_RenderPageBitmap(bmp, p, 0, 0, px, py, 0,
                              FPDF_ANNOT | FPDF_RENDER_LIMITEDIMAGECACHE);
        uint8_t* bits = reinterpret_cast<uint8_t*>(FPDFBitmap_GetBuffer(bmp));
        const int stride = FPDFBitmap_GetStride(bmp);
        result->bitmap.width = px;
        result->bitmap.height = py;
        result->bitmap.pixels.resize(static_cast<size_t>(px) * py);
        for (int y = 0; y < py; ++y) {
            uint8_t* row = bits + static_cast<size_t>(y) * stride;
            for (int x = 0; x < px; ++x) {
                const uint8_t b = row[x * 4 + 0];
                const uint8_t g = row[x * 4 + 1];
                const uint8_t r = row[x * 4 + 2];
                result->bitmap.pixels[static_cast<size_t>(y) * px + x] =
                    0xFF000000u | (uint32_t(r) << 16) | (uint32_t(g) << 8) | uint32_t(b);
            }
        }
        FPDFBitmap_Destroy(bmp);
    }

    result->spans = SpansForPage(page, scale);
    FPDF_ClosePage(p);
    constexpr size_t kMaxCachedPages = 8;
    cache_[page] = result;
    lru_.push_back(page);
    while (cache_.size() > kMaxCachedPages) {
        cache_.erase(lru_.front());
        lru_.pop_front();
    }
    return result;
}

bool PdfDocument::PrintPageToDC(int page, HDC dc, int x, int y, int width, int height,
                                int rotate) {
    if (!doc_ || !dc || page < 1) return false;
    std::lock_guard<std::mutex> lock(renderMutex_);
    if (!doc_ || page > PageCount()) return false;
    FPDF_PAGE p = FPDF_LoadPage(doc_, page - 1);
    if (!p) return false;
    const FPDF_BOOL ok = FPDF_RenderPage(dc, p, x, y, width, height, rotate,
                                         FPDF_ANNOT | FPDF_PRINTING);
    FPDF_ClosePage(p);
    return ok != 0;
}

// Lock held. Queue the neighbouring pages so the worker fills them while the
// user keeps scrolling; stale-scale jobs are dropped when they pop.
void PdfDocument::EnqueuePrefetchLocked(int page, float scale, float deviceScale) {
    if (quitting_ || !doc_) return;
    constexpr size_t kMaxPrefetchJobs = 4;
    const int count = PageCount();
    for (const int p : {page - 1, page + 1}) {
        if (p < 1 || p > count) continue;
        if (cache_.count(p)) continue;
        if (prefetch_.size() >= kMaxPrefetchJobs) prefetch_.pop_front();
        prefetch_.push_back({p, scale, deviceScale});
    }
}

void PdfDocument::PrefetchWorker() {
    std::unique_lock<std::mutex> lock(renderMutex_);
    for (;;) {
        prefetchCv_.wait(lock, [this] { return quitting_ || !prefetch_.empty(); });
        if (quitting_) return;
        const PrefetchJob job = prefetch_.front();
        prefetch_.pop_front();
        if (job.scale != cachedScale_ || job.deviceScale != cachedDeviceScale_) continue;
        if (cache_.count(job.page)) continue;
        if (RenderPageLocked(job.page, job.scale, job.deviceScale)) {
            // Speculative fill: mark as least recently used so real views evict
            // prefetched pages first.
            lru_.remove(job.page);
            lru_.push_front(job.page);
        }
    }
}

int PdfDocument::HitTestChar(int page, const wui::Point& pagePoint) {
    if (!doc_ || page < 1 || page > PageCount()) return -1;
    std::lock_guard<std::mutex> lock(renderMutex_);
    FPDF_PAGE p = FPDF_LoadPage(doc_, page - 1);
    if (!p) return -1;
    const float pageH = FPDF_GetPageHeightF(p);
    FPDF_TEXTPAGE text = FPDFText_LoadPage(p);
    int index = -1;
    if (text) {
        const double x = pagePoint.x;
        const double y = pageH - pagePoint.y; // DIP top-left -> PDF bottom-left
        index = FPDFText_GetCharIndexAtPos(text, x, y, 3.0, 3.0);
        FPDFText_ClosePage(text);
    }
    FPDF_ClosePage(p);
    return index;
}

std::vector<wui::Rect> PdfDocument::QuadsForRange(int page, int start, int end) {
    std::vector<wui::Rect> out;
    if (end <= start) return out;
    std::lock_guard<std::mutex> lock(renderMutex_); // may fill the text layer on doc_
    auto it = quadSpanCache_.find(page);
    if (it == quadSpanCache_.end())
        it = quadSpanCache_.emplace(page, SpansForPage(page, 1.0f)).first;
    const auto& spans = it->second;
    for (const auto& s : spans) {
        if (s.index < start || s.index >= end) continue;
        if (!out.empty()) {
            wui::Rect& last = out.back();
            if (std::fabs(last.y - s.rect.y) < 2.0f &&
                std::fabs(last.Bottom() - s.rect.Bottom()) < 2.0f &&
                s.rect.x >= last.Right() - 1.5f && s.rect.x - last.Right() < 8.0f) {
                last.w = s.rect.Right() - last.x;
                continue;
            }
        }
        out.push_back(s.rect);
    }
    return out;
}

std::vector<SearchHit> PdfDocument::SearchAll(const std::wstring& needle) {
    std::vector<SearchHit> out;
    if (!doc_ || needle.empty()) return out;
    std::lock_guard<std::mutex> lock(renderMutex_);
    constexpr size_t kMaxHits = 2000;
    for (int p = 1; p <= PageCount() && out.size() < kMaxHits; ++p) {
        FPDF_PAGE page = FPDF_LoadPage(doc_, p - 1);
        if (!page) continue;
        FPDF_TEXTPAGE text = FPDFText_LoadPage(page);
        if (text) {
            FPDF_SCHHANDLE h = FPDFText_FindStart(
                text, reinterpret_cast<FPDF_WIDESTRING>(needle.c_str()), 0, 0);
            if (h) {
                while (out.size() < kMaxHits && FPDFText_FindNext(h)) {
                    const int index = FPDFText_GetSchResultIndex(h);
                    const int count = FPDFText_GetSchCount(h);
                    if (index >= 0 && count > 0) out.push_back({p, index, index + count});
                }
                FPDFText_FindClose(h);
            }
            FPDFText_ClosePage(text);
        }
        FPDF_ClosePage(page);
    }
    return out;
}

std::wstring PdfDocument::TextForRange(int page, int start, int end) {
    if (!doc_ || page < 1 || page > PageCount() || end <= start) return {};
    std::lock_guard<std::mutex> lock(renderMutex_);
    FPDF_PAGE p = FPDF_LoadPage(doc_, page - 1);
    if (!p) return {};
    FPDF_TEXTPAGE text = FPDFText_LoadPage(p);
    std::wstring out;
    if (text) {
        const int count = end - start;
        std::vector<unsigned short> buf(static_cast<size_t>(count) + 1, 0);
        const int n = FPDFText_GetText(text, start, count, buf.data());
        if (n > 1) out = FromUtf16(buf.data(), static_cast<size_t>(n - 1));
        FPDFText_ClosePage(text);
    }
    FPDF_ClosePage(p);
    return out;
}

} // namespace pent
