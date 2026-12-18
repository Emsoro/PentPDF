// DOCX backend: parses an OOXML package into styled blocks and lays them out as
// viewport-sized flow pages. Page slicing, selection, search, annotations and
// reading-position recovery are the same machinery the EPUB backend uses.
#pragma once

#include "DocxBody.h"
#include "DocxModel.h"
#include "DocxNumbering.h"
#include "DocxPackage.h"
#include "DocxStyle.h"
#include "Document.h"

#include <cstdint>
#include <map>
#include <memory>
#include <string>
#include <unordered_map>
#include <vector>

namespace pent {

class DocxDocument final : public IDocument {
public:
    struct FlowPage {
        std::vector<TextSpan> spans;
        std::vector<PageImage> images;
        std::vector<wui::Rect> rules;
        std::vector<PageBox> boxes;
    };

    ~DocxDocument() override { Close(); }

    bool Open(const std::wstring& path, std::wstring& error) override;
    void Close() override;
    const std::wstring& Path() const override { return path_; }
    std::wstring Format() const override { return L"docx"; }
    bool Reflowable() const override { return true; }
    void SetViewport(float w, float h, float) override;
    TextAnchor AnchorAtPage(int page) const override;
    int PageAtAnchor(const TextAnchor& anchor) const override;
    int PageCount() const override { return static_cast<int>(pages_.size()); }
    wui::Size PageSize(int page, float scale) const override;
    std::vector<std::shared_ptr<OutlineNode>> Outline() const override { return outline_; }
    std::shared_ptr<Page> RenderPage(int page, float scale, float deviceScale) override;
    int HitTestChar(int page, const wui::Point& pagePoint) override;
    std::vector<wui::Rect> QuadsForRange(int page, int start, int end) override;
    std::wstring TextForRange(int page, int start, int end) override;
    std::vector<SearchHit> SearchAll(const std::wstring& needle) override;

private:
    struct Line {
        size_t begin = 0;
        size_t end = 0;
        float width = 0;
        float extra = 0;  // justification added after each space
        float indent = 0; // first-line indent (may be negative)
        int align = 0;
        bool last = false;
    };

    void Repaginate();
    void RefreshOutlineTargets();
    std::vector<Line> BreakLines(const std::vector<docx::Ch>& chars,
                                 float availW, int align) const;
    float LineHeightFor(float baseSize) const;
    float CharAdvance(const docx::Ch& ch) const;
    const std::wstring& FamilyFor(const docx::Ch& ch) const;
    int ImageFor(const std::string& relId, std::wstring& error);

    std::wstring path_;
    docx::DocxPackage package_;
    docx::DocxStyle style_;
    docx::DocxNumbering numbering_;
    std::vector<docx::Block> blocks_;
    std::vector<docx::HeadingInfo> headings_;
    std::wstring text_;
    std::vector<int> headingPage_;
    std::vector<FlowPage> pages_;
    std::vector<std::shared_ptr<OutlineNode>> outline_;
    std::vector<std::shared_ptr<Page>> cache_;
    std::vector<std::shared_ptr<const wui::Bitmap>> images_;
    std::map<std::string, int> imageIndex_;

    float layoutW_ = 680.0f;
    float layoutH_ = 960.0f;
    mutable std::unordered_map<uint64_t, float> advanceCache_;
};

} // namespace pent
