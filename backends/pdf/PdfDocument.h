#pragma once

#include "Document.h"
#include "fpdfview.h"

#include <cstdint>
#include <map>
#include <vector>

namespace pent {

void InitPdfium();
void ShutdownPdfium();

class PdfDocument final : public IDocument {
public:
    ~PdfDocument() override { Close(); }

    bool Open(const std::wstring& path, std::wstring& error) override;
    void Close() override;
    const std::wstring& Path() const override { return path_; }
    int PageCount() const override;
    wui::Size PageSize(int page, float scale) const override;
    std::vector<std::shared_ptr<OutlineNode>> Outline() const override;
    Page RenderPage(int page, float scale, float deviceScale) override;
    int HitTestChar(int page, const wui::Point& pagePoint) override;
    std::vector<wui::Rect> QuadsForRange(int page, int start, int end) override;
    std::wstring TextForRange(int page, int start, int end) override;

private:
    std::vector<TextSpan> SpansForPage(int page, float scale);
    std::wstring TextAt(int page, int index);

    FPDF_DOCUMENT doc_ = nullptr;
    std::vector<uint8_t> bytes_;
    std::wstring path_;
    std::map<int, Page> cache_;
    float cachedScale_ = -1.0f;
    float cachedDeviceScale_ = -1.0f;
};

} // namespace pent
