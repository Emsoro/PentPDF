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
        std::vector<TextSpan> furniture;  // header / footer / footnote (M2)
        std::vector<wui::Rect> footnoteRules;
        int footnotesOnPage = 0;          // count of footnotes placed here
        int section = 0;                  // section index for header/footer choice
    };

    ~DocxDocument() override { Close(); }

    bool Open(const std::wstring& path, std::wstring& error) override;
    void Close() override;
    const std::wstring& Path() const override { return path_; }
    std::wstring Format() const override { return L"docx"; }
    bool Reflowable() const override { return true; }
    void SetViewport(float w, float h, float) override;
    // Re-lays out this instance at its own Word paper size (96 DPI), independent
    // of the reading pane. Used by a private print instance so printing neither
    // depends on window size nor disturbs the reader's pagination.
    void LayoutForPrint();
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

    struct TabLayout {
        float gap = 0;   // horizontal distance consumed by the tab
        int leader = 0;  // 1 dot, 2 hyphen, 3 underscore
    };

    void Repaginate();
    void ReadPageSetup();
    void FitToViewport(float w, float h);
    void ScaleParsedContent();
    void RefreshOutlineTargets();
    std::vector<Line> BreakLines(const std::vector<docx::Ch>& chars,
                                 float availW, int align,
                                 const std::vector<docx::TabStop>& tabs = {},
                                 float firstIndent = 0) const;
    TabLayout ResolveTab(const std::vector<docx::Ch>& chars, size_t tabIndex,
                         size_t lineEnd, float lineX,
                         const std::vector<docx::TabStop>& tabs) const;
    // M2 helpers: expand a Ch stream into laid-out spans at (x, y) using the
    // same char-advance measurement as the body flow. Field chars (PAGE /
    // NUMPAGES) are substituted with the current/total page number.
    float EmitFurniture(std::vector<TextSpan>& out, const std::vector<docx::Ch>& chars,
                        float x, float y, float availW, float lineH,
                        int page, int totalPages) const;
    // Lays out one table row fragment; returns the consumed line count. Used
    // for both normal rows and cross-page row splitting.
    float LineHeightFor(float baseSize) const;
    float LineHeightFor(float baseSize, const docx::ParaProps& para) const;
    float CharAdvance(const docx::Ch& ch) const;
    const std::wstring& FamilyFor(const docx::Ch& ch) const;
    int WeightFor(const docx::Ch& ch) const;
    int ImageFor(const std::string& relId, std::wstring& error);

    std::wstring path_;
    docx::DocxPackage package_;
    docx::DocxStyle style_;
    docx::DocxNumbering numbering_;
    std::vector<docx::Block> blocks_;
    std::vector<docx::HeadingInfo> headings_;
    std::vector<docx::NoteDef> notes_;
    std::vector<docx::NoteDef> endnotes_;
    docx::PageFurniture furniture_;
    std::vector<docx::PageFurniture> sectionFurniture_;
    std::wstring text_;
    std::vector<int> headingPage_;
    std::vector<FlowPage> pages_;
    std::vector<std::shared_ptr<OutlineNode>> outline_;
    std::vector<std::shared_ptr<Page>> cache_;
    std::vector<std::shared_ptr<const wui::Bitmap>> images_;
    std::map<std::string, int> imageIndex_;

    // Word section page size / margins, in twips. The flow page is fitted to
    // the viewport with this aspect ratio, so a normal document stays portrait
    // like a PDF page and only an explicitly landscape section looks landscape.
    float pageW_ = 11906.0f; // A4
    float pageH_ = 16838.0f;
    float pageMarginL_ = 1440.0f;
    float pageMarginR_ = 1440.0f;
    float pageMarginT_ = 1440.0f;
    float pageMarginB_ = 1440.0f;
    float marginL_ = 40.0f;  // scaled, DIP
    float marginR_ = 40.0f;
    float marginT_ = 40.0f;
    float marginB_ = 40.0f;
    float layoutW_ = 680.0f; // fitted paper size in DIP
    float layoutH_ = 960.0f;
    float viewportW_ = 680.0f; // reading pane; layout is fitted inside it
    float viewportH_ = 960.0f;
    float pageScale_ = 1.0f;   // fitted paper DIP / source paper DIP
    float contentScale_ = 1.0f;// scale already applied to parsed content
    mutable std::unordered_map<uint64_t, float> advanceCache_;
};

} // namespace pent
