#pragma once

#include "Document.h"
#include "fpdfview.h"

#include <condition_variable>
#include <cstdint>
#include <deque>
#include <list>
#include <map>
#include <mutex>
#include <thread>
#include <vector>

namespace pent {

void InitPdfium();

class PdfDocument final : public IDocument {
public:
    ~PdfDocument() override { Close(); }

    bool Open(const std::wstring& path, std::wstring& error) override;
    void Close() override;
    const std::wstring& Path() const override { return path_; }
    std::wstring Format() const override { return L"pdf"; }
    int PageCount() const override;
    wui::Size PageSize(int page, float scale) const override;
    std::vector<std::shared_ptr<OutlineNode>> Outline() const override;
    std::shared_ptr<Page> RenderPage(int page, float scale, float deviceScale) override;
    int HitTestChar(int page, const wui::Point& pagePoint) override;
    std::vector<wui::Rect> QuadsForRange(int page, int start, int end) override;
    std::wstring TextForRange(int page, int start, int end) override;
    std::vector<SearchHit> SearchAll(const std::wstring& needle) override;

    // Prints one 1-based page into a printer device context, fitted into the
    // given device-pixel rectangle. `rotate` is 0 or 1 (90 degrees clockwise).
    // Serialized with the screen renderer because PDFium forbids concurrent use
    // of one document.
    bool PrintPageToDC(int page, HDC dc, int x, int y, int width, int height, int rotate);

private:
    // Everything below touches `doc_` and the page cache; pdfium does not allow
    // concurrent use of one document, so every entry point takes renderMutex_,
    // which also serializes the prefetch worker against the UI thread.
    std::vector<TextSpan> SpansForPage(int page, float scale);
    std::shared_ptr<Page> RenderPageLocked(int page, float scale, float deviceScale);
    void EnqueuePrefetchLocked(int page, float scale, float deviceScale);
    void PrefetchWorker();

    FPDF_DOCUMENT doc_ = nullptr;
    std::vector<uint8_t> bytes_;
    std::wstring path_;
    std::vector<wui::Size> pageSizes_; // measured once at open; Layout hits this
    std::map<int, std::shared_ptr<Page>> cache_;
    std::list<int> lru_;               // front = least recently painted page
    std::map<int, std::vector<TextSpan>> quadSpanCache_; // scale=1 text layer for selection
    float cachedScale_ = -1.0f;
    float cachedDeviceScale_ = -1.0f;

    // Lazy prefetch: after the UI renders page P, the neighbours are rendered on
    // a worker thread so scrolling never blocks on a first paint.
    mutable std::mutex renderMutex_;
    std::condition_variable prefetchCv_;
    std::thread worker_;
    bool quitting_ = false;
    struct PrefetchJob {
        int page;
        float scale;
        float deviceScale;
    };
    std::deque<PrefetchJob> prefetch_;
};

} // namespace pent
