#include "PrintJob.h"

#include "DocxDocument.h"
#include "PagePrintRenderer.h"
#include "PdfDocument.h"

#include <windows.h>

#include <algorithm>
#include <cmath>
#include <thread>

namespace pent {
namespace {

std::wstring PageError(const wchar_t* what, int page) {
    return L"第 " + std::to_wstring(page) + L" 页" + what;
}

bool PrintPdfPage(IDocument& doc, PdfDocument& pdf, int page, printing::PrinterJob& job,
                  std::wstring& error) {
    const wui::Size points = doc.PageSize(page, 1.0f);
    if (points.w <= 0 || points.h <= 0) {
        error = PageError(L"尺寸无效，无法打印", page);
        return false;
    }
    const int printableW = job.PrintableWidth();
    const int printableH = job.PrintableHeight();
    const int dpiX = job.DpiX();
    const int dpiY = job.DpiY();
    float w = points.w;
    float h = points.h;
    int rotation = 0;
    if ((w > h) != (printableW > printableH)) {
        rotation = 1;
        std::swap(w, h);
    }
    const float pxW = w / 72.0f * dpiX;
    const float pxH = h / 72.0f * dpiY;
    const float fit = std::min(printableW / pxW, printableH / pxH);
    const int targetW = std::max(1, static_cast<int>(std::lround(pxW * fit)));
    const int targetH = std::max(1, static_cast<int>(std::lround(pxH * fit)));
    const int x = (printableW - targetW) / 2;
    const int y = (printableH - targetH) / 2;
    if (!pdf.PrintPageToDC(page, job.Dc(), x, y, targetW, targetH, rotation)) {
        error = PageError(L"渲染失败，无法打印", page);
        return false;
    }
    return true;
}

bool PrintDocxPage(IDocument& doc, FlowPageRenderer& renderer, int page,
                   printing::PrinterJob& job, std::vector<uint32_t>& pixels,
                   std::wstring& error) {
    const wui::Size size = doc.PageSize(page, 1.0f);
    const float pageW = size.w;
    const float pageH = size.h;
    if (pageW <= 0 || pageH <= 0) {
        error = PageError(L"尺寸无效，无法打印", page);
        return false;
    }
    const int printableW = job.PrintableWidth();
    const int printableH = job.PrintableHeight();
    const int dpiX = job.DpiX();
    const int dpiY = job.DpiY();
    const bool areaLandscape = printableW > printableH;
    const int rotation = ((pageW > pageH) != areaLandscape) ? 1 : 0;
    const float effW = rotation ? pageH : pageW;
    const float effH = rotation ? pageW : pageH;
    const float paperWpx = effW / 96.0f * dpiX;
    const float paperHpx = effH / 96.0f * dpiY;
    const float fit = std::min(printableW / paperWpx, printableH / paperHpx);
    const int targetW = std::max(1, static_cast<int>(std::lround(paperWpx * fit)));
    const int targetH = std::max(1, static_cast<int>(std::lround(paperHpx * fit)));
    const int x = (printableW - targetW) / 2;
    const int y = (printableH - targetH) / 2;

    const auto flowPage = doc.RenderPage(page, 1.0f, 1.0f);
    if (!flowPage) {
        error = PageError(L"渲染失败，无法打印", page);
        return false;
    }
    // 300 DPI is plenty for print text and keeps A4 bitmaps around 25 MB; the
    // driver scales the bitmap into the printer's own resolution.
    float renderScale = std::min(dpiX, dpiY) * fit / 96.0f;
    renderScale = std::min(renderScale, 300.0f / 96.0f);
    int bitmapW = 0;
    int bitmapH = 0;
    if (!renderer.Render(*flowPage, renderScale, rotation, pixels, bitmapW, bitmapH)) {
        error = PageError(L"离屏渲染失败，无法打印", page);
        return false;
    }

    HDC dc = job.Dc();
    SetStretchBltMode(dc, HALFTONE);
    SetBrushOrgEx(dc, 0, 0, nullptr);
    BITMAPINFO info{};
    info.bmiHeader.biSize = sizeof(BITMAPINFOHEADER);
    info.bmiHeader.biWidth = bitmapW;
    info.bmiHeader.biHeight = -bitmapH; // top-down rows
    info.bmiHeader.biPlanes = 1;
    info.bmiHeader.biBitCount = 32;
    info.bmiHeader.biCompression = BI_RGB;
    const int lines = StretchDIBits(dc, x, y, targetW, targetH, 0, 0, bitmapW, bitmapH,
                                    pixels.data(), &info, DIB_RGB_COLORS, SRCCOPY);
    if (lines <= 0 || lines == GDI_ERROR) {
        error = PageError(L"输出到打印机失败", page);
        return false;
    }
    return true;
}

} // namespace

bool ExecutePrintJob(const std::shared_ptr<IDocument>& doc,
                     const printing::JobOptions& options,
                     const std::vector<int>& pages,
                     PrintJobState& progress, std::wstring& error) {
    error.clear();
    if (!doc) {
        error = L"没有可打印的文档";
        return false;
    }
    if (pages.empty()) {
        error = L"没有选择要打印的页面";
        return false;
    }
    const std::wstring format = doc->Format();
    const bool isPdf = format == L"pdf";
    const bool isDocx = format == L"docx";
    if (!isPdf && !isDocx) {
        error = L"仅支持打印 PDF 和 DOCX 文档";
        return false;
    }
    PdfDocument* pdf = isPdf ? dynamic_cast<PdfDocument*>(doc.get()) : nullptr;
    if (isPdf && !pdf) {
        error = L"无法访问 PDF 文档";
        return false;
    }

    printing::PrinterJob job;
    if (!job.Begin(options, error)) return false;

    FlowPageRenderer renderer;
    if (isDocx && !renderer.Valid()) {
        error = L"无法初始化打印渲染器";
        job.Abort();
        return false;
    }
    std::vector<uint32_t> pixels;
    int printed = 0;
    for (int page : pages) {
        if (progress.cancel.load(std::memory_order_relaxed)) {
            job.Abort();
            error = L"已取消打印";
            return false;
        }
        progress.current.store(printed + 1, std::memory_order_relaxed);
        if (!job.StartPage(error)) {
            job.Abort();
            return false;
        }
        const bool ok = isPdf ? PrintPdfPage(*doc, *pdf, page, job, error)
                              : PrintDocxPage(*doc, renderer, page, job, pixels, error);
        if (!ok) {
            job.Abort();
            return false;
        }
        if (!job.EndPage(error)) {
            job.Abort();
            return false;
        }
        ++printed;
        progress.current.store(printed, std::memory_order_relaxed);
    }
    progress.current.store(static_cast<int>(pages.size()), std::memory_order_relaxed);
    if (!job.End(error)) return false;
    return true;
}

std::shared_ptr<PrintJobState> StartPrintJob(std::shared_ptr<IDocument> doc,
                                             printing::JobOptions options,
                                             std::vector<int> pages) {
    auto state = std::make_shared<PrintJobState>();
    state->total.store(static_cast<int>(pages.size()), std::memory_order_relaxed);
    std::thread([state, doc = std::move(doc), options = std::move(options),
                 pages = std::move(pages)]() mutable {
        std::wstring error;
        const bool ok = ExecutePrintJob(doc, options, pages, *state, error);
        state->message = error;
        state->ok.store(ok, std::memory_order_relaxed);
        state->done.store(true, std::memory_order_release);
    }).detach();
    return state;
}

} // namespace pent
