// EPUB backend: unzips the container, parses the OPF spine and nav, and turns
// each XHTML chapter into a paginated text flow. A "page" here is a slice of a
// chapter, so the existing IDocument / selection / annotation code is unchanged.
// Unlike a PDF, the flow is laid out against the reader's viewport every time
// the window or the type size changes -- the same approach calibre uses.
#pragma once

#include "Document.h"

#include <cstdint>
#include <map>
#include <memory>
#include <string>
#include <unordered_map>
#include <vector>

namespace pent {

// Minimal CSS support: books paint section headings and links from a linked
// stylesheet rather than inline styles. Only `color` is honoured, but selectors
// keep tag/class/id/attribute tests plus descendant and child combinators, which
// covers rules like `section[data-type="sect1"] h1`.
struct CssCompound {
    std::string tag;
    std::string id;
    std::vector<std::string> classes;
    std::vector<std::pair<std::string, std::string>> attrs; // name, value ("" = any)
    char combinator = ' '; // relation to the previous compound: ' ' or '>'
    // A stateful pseudo-class (:visited, :hover, :active, ...) never applies to
    // a snapshot of static text, so the whole selector must not match.
    bool never = false;
};
struct CssSelector {
    std::vector<CssCompound> parts; // ancestor ... element
    int specificity = 0;
};
struct CssRule {
    std::vector<CssSelector> selectors;
    uint32_t color = 0; // 0xAARRGGBB, 0 when the value could not be parsed
    uint32_t fill = 0;          // background-color
    uint32_t border = 0;        // border color
    float borderWidth = 0;      // 0 = no border
    float padX = 0;             // horizontal padding
    float padY = 0;             // vertical padding
    char display = 0;           // 0 = normal, 'n' = none, 'h' = hidden
    char floatSide = 0;         // 0 = none, 'l' = left, 'r' = right
    int order = 0;              // sheet order, for equal-specificity ties
};

// A framed container (note / sidebar / warning) that wraps a run of blocks.
struct BoxSpec {
    uint32_t fill = 0;
    uint32_t border = 0;
    float borderWidth = 0;
    float padX = 0;
    float padY = 0;
    int firstBlock = -1;
    int lastBlock = -1;
};

class EpubDocument final : public IDocument {
public:
    ~EpubDocument() override { Close(); }

    bool Open(const std::wstring& path, std::wstring& error) override;
    void Close() override;
    const std::wstring& Path() const override { return path_; }
    std::wstring Format() const override { return L"epub"; }
    bool Reflowable() const override { return true; }
    void SetViewport(float w, float h, float fontScale) override;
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
    // One styled stretch of text. Size is in the same "CSS unit" scale as the
    // tag defaults (body = 14); the reader maps 14 to kBodyFontDip on screen.
    struct Run {
        std::wstring text;
        float size = 14.0f;
        int weight = 0;
        uint32_t color = 0xFF23273D;
        bool italic = false;
    };
    struct Block {
        std::vector<Run> runs;
        float fontSize = 14.0f; // base size, used for paragraph/line spacing
        int weight = 0;
        bool heading = false;
        int image = -1;      // index into images_; >= 0 means "picture, not text"
        float imageW = 0;    // display size from the markup, 0 = natural pixels
        float imageH = 0;
        bool table = false;
        int columns = 0;
        std::vector<std::vector<std::vector<Run>>> rows; // table: rows -> cells -> runs
        int box = -1;       // index into the chapter's BoxSpec list, -1 = no frame
        char floatSide = 0; // picture floats beside the text: 'l' or 'r'
    };
    struct Chapter {
        std::wstring text;
        std::wstring title;
        int firstPage = 0; // 1-based global page index
    };
    struct FlowPage {
        std::vector<TextSpan> spans;
        std::vector<PageImage> images;
        std::vector<wui::Rect> rules; // table borders
        std::vector<PageBox> boxes;   // note/sidebar frames
        int chapter = 0;
    };

    bool BuildChapters(const std::map<std::string, std::string>& files,
                       const std::string& opfPath, std::wstring& error);
    void BuildOutline(const std::map<std::string, std::string>& files,
                      const std::string& baseDir, const std::string& navHref,
                      const std::string& ncxHref);
    int ChapterForHref(const std::string& href, const std::string& baseDir) const;
    std::vector<Block> ExtractBlocks(const std::string& xhtml,
                                     const std::map<std::string, std::string>& files,
                                     const std::string& baseDir,
                                     std::vector<BoxSpec>& boxes);
    int ImageIndexFor(const std::string& path,
                      const std::map<std::string, std::string>& files);
    // Rebuilds every chapter's page slices for the current viewport/type size.
    void Repaginate();
    void PaginateChapter(int index);
    void RefreshOutlineTargets();
    float CharAdvance(wchar_t ch, float fontSize, int weight, bool italic = false) const;

    std::wstring path_;
    std::vector<std::string> chapterPaths_;
    std::vector<std::vector<Block>> chapterBlocks_;
    std::vector<std::vector<BoxSpec>> chapterBoxes_; // parallel to chapterBlocks_
    std::vector<Chapter> chapters_;
    std::vector<FlowPage> pages_;
    std::vector<std::shared_ptr<OutlineNode>> outline_;
    std::vector<std::shared_ptr<Page>> cache_;
    // Decoded pictures, shared by every page they appear on.
    std::vector<std::shared_ptr<const wui::Bitmap>> images_;
    std::map<std::string, int> imageIndex_;
    // Colour rules from linked stylesheets (parsed once per file).
    std::vector<CssRule> cssRules_;
    std::map<std::string, bool> cssSeen_;
    int cssOrder_ = 0;

    float layoutW_ = 680.0f;
    float layoutH_ = 960.0f;
    // Per-character advances are the inner loop of pagination; caching them by
    // (glyph, size, weight) keeps a resize from re-measuring the whole book.
    mutable std::unordered_map<uint64_t, float> advanceCache_;
};

} // namespace pent
