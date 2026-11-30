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
void ShutdownPdfium() { FPDF_DestroyLibrary(); }

bool PdfDocument::Open(const std::wstring& path, std::wstring& error) {
    Close();
    bytes_ = ReadFileBytes(path);
    if (bytes_.empty()) { error = L"Cannot read the file."; return false; }
    doc_ = FPDF_LoadMemDocument64(bytes_.data(), static_cast<size_t>(bytes_.size()), nullptr);
    if (!doc_) { error = ErrorText(); bytes_.clear(); return false; }
    path_ = path;
    return true;
}

void PdfDocument::Close() {
    cache_.clear();
    cachedScale_ = -1.0f;
    cachedDeviceScale_ = -1.0f;
    if (doc_) { FPDF_CloseDocument(doc_); doc_ = nullptr; }
    bytes_.clear();
    path_.clear();
}

int PdfDocument::PageCount() const { return doc_ ? FPDF_GetPageCount(doc_) : 0; }

wui::Size PdfDocument::PageSize(int page, float scale) const {
    if (!doc_ || page < 1 || page > PageCount()) return {};
    FPDF_PAGE p = FPDF_LoadPage(doc_, page - 1);
    if (!p) return {};
    const wui::Size s{FPDF_GetPageWidthF(p) * scale, FPDF_GetPageHeightF(p) * scale};
    FPDF_ClosePage(p);
    return s;
}

std::vector<std::shared_ptr<OutlineNode>> PdfDocument::Outline() const {
    std::vector<std::shared_ptr<OutlineNode>> out;
    if (!doc_) return out;
    CollectBookmarks(doc_, nullptr, out, 0);
    return out;
}

std::vector<TextSpan> PdfDocument::SpansForPage(int page, float scale) {
    std::vector<TextSpan> spans;
    if (!doc_ || page < 1 || page > PageCount()) return spans;
    FPDF_PAGE p = FPDF_LoadPage(doc_, page - 1);
    if (!p) return spans;
    const float pageH = FPDF_GetPageHeightF(p);
    FPDF_TEXTPAGE text = FPDFText_LoadPage(p);
    if (text) {
        const int count = FPDFText_CountChars(text);
        spans.reserve(count);
        for (int i = 0; i < count; ++i) {
            double left = 0, right = 0, bottom = 0, top = 0;
            if (!FPDFText_GetCharBox(text, i, &left, &right, &bottom, &top)) continue;
            TextSpan span;
            span.index = i;
            span.rect = wui::Rect{static_cast<float>(left) * scale,
                                  static_cast<float>(pageH - top) * scale,
                                  static_cast<float>(right - left) * scale,
                                  static_cast<float>(top - bottom) * scale};
            span.text = TextAt(page, i);
            spans.push_back(std::move(span));
        }
        FPDFText_ClosePage(text);
    }
    FPDF_ClosePage(p);
    return spans;
}

std::wstring PdfDocument::TextAt(int page, int index) {
    FPDF_PAGE p = FPDF_LoadPage(doc_, page - 1);
    if (!p) return {};
    FPDF_TEXTPAGE text = FPDFText_LoadPage(p);
    std::wstring out;
    if (text) {
        std::vector<unsigned short> buf(3, 0);
        const int n = FPDFText_GetText(text, index, 1, buf.data());
        if (n > 1) out = FromUtf16(buf.data(), static_cast<size_t>(n - 1));
        FPDFText_ClosePage(text);
    }
    FPDF_ClosePage(p);
    return out;
}

Page PdfDocument::RenderPage(int page, float scale, float deviceScale) {
    Page result;
    if (!doc_ || page < 1 || page > PageCount()) return result;
    if (scale <= 0.01f) scale = 1.0f;
    if (cachedScale_ != scale || cachedDeviceScale_ != deviceScale) {
        cache_.clear();
        cachedScale_ = scale;
        cachedDeviceScale_ = deviceScale;
    }
    auto it = cache_.find(page);
    if (it != cache_.end()) return it->second;

    FPDF_PAGE p = FPDF_LoadPage(doc_, page - 1);
    if (!p) return result;
    result.w = FPDF_GetPageWidthF(p);
    result.h = FPDF_GetPageHeightF(p);
    const float renderScale = scale * deviceScale;
    const int px = std::clamp(static_cast<int>(std::ceil(result.w * renderScale)), 1, 4096);
    const int py = std::clamp(static_cast<int>(std::ceil(result.h * renderScale)), 1, 4096);

    FPDF_BITMAP bmp = FPDFBitmap_CreateEx(px, py, 4, nullptr, 0);
    if (bmp) {
        FPDFBitmap_FillRect(bmp, 0, 0, px, py, 0xFFFFFFFF);
        FPDF_RenderPageBitmap(bmp, p, 0, 0, px, py, 0,
                              FPDF_ANNOT | FPDF_RENDER_LIMITEDIMAGECACHE);
        uint8_t* bits = reinterpret_cast<uint8_t*>(FPDFBitmap_GetBuffer(bmp));
        const int stride = FPDFBitmap_GetStride(bmp);
        result.bitmap.width = px;
        result.bitmap.height = py;
        result.bitmap.pixels.resize(static_cast<size_t>(px) * py);
        for (int y = 0; y < py; ++y) {
            uint8_t* row = bits + static_cast<size_t>(y) * stride;
            for (int x = 0; x < px; ++x) {
                const uint8_t b = row[x * 4 + 0];
                const uint8_t g = row[x * 4 + 1];
                const uint8_t r = row[x * 4 + 2];
                result.bitmap.pixels[static_cast<size_t>(y) * px + x] =
                    0xFF000000u | (uint32_t(r) << 16) | (uint32_t(g) << 8) | uint32_t(b);
            }
        }
        FPDFBitmap_Destroy(bmp);
    }

    result.spans = SpansForPage(page, scale);
    FPDF_ClosePage(p);
    if (cache_.size() >= 4) cache_.erase(cache_.begin());
    cache_[page] = result;
    return result;
}

int PdfDocument::HitTestChar(int page, const wui::Point& pagePoint) {
    if (!doc_ || page < 1 || page > PageCount()) return -1;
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
    const auto spans = SpansForPage(page, 1.0f);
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

std::wstring PdfDocument::TextForRange(int page, int start, int end) {
    if (!doc_ || page < 1 || page > PageCount() || end <= start) return {};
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
