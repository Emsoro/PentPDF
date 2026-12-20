#include "DocxDocument.h"

#include <windows.h>

#include "DocxXml.h"
#include "ImageDecode.h"
#include "Widget.h" // TextSystem

#include <algorithm>
#include <cmath>
#include <cwctype>
#include <functional>
#include <map>
#include <set>

namespace pent {
namespace {

constexpr float kDefaultViewportW = 680.0f;
constexpr float kDefaultViewportH = 960.0f;

float MeasureText(const std::wstring& text, float size, int weight,
                  const std::wstring& family, bool italic) {
    if (auto* svc = wui::TextSystem::Get())
        return svc->Measure(text, size, weight, family, italic).w;
    return static_cast<float>(text.size()) * size * 0.55f;
}

float TextLineHeight(float size, const std::wstring& family) {
    if (auto* svc = wui::TextSystem::Get()) return svc->LineHeight(size, family);
    return size * 1.45f;
}

uint64_t HashFont(const std::wstring& s) {
    uint64_t h = 1469598103934665603ull;
    for (wchar_t c : s) {
        h ^= static_cast<uint16_t>(c);
        h *= 1099511628211ull;
    }
    return h & 0xFFFFFull;
}

bool IsCjk(wchar_t c) {
    return (c >= 0x2E80 && c <= 0x9FFF) || (c >= 0xF900 && c <= 0xFAFF) ||
           (c >= 0xFF01 && c <= 0xFFEF) || (c >= 0x20000 && c <= 0x2FFFF);
}

// Word documents frequently use literal full-width spaces (U+3000) or NBSP
// at the start of a Chinese paragraph instead of w:ind/@firstLine.
bool IsDocxSpace(wchar_t c) {
    return c == L' ' || c == L'\t' || c == L'\n' || c == L'\r' ||
           c == 0x00A0 || (c >= 0x2000 && c <= 0x200A) ||
           c == 0x202F || c == 0x205F || c == 0x3000;
}

bool IsFullWidthSpace(wchar_t c) {
    return c == 0x3000 || c == 0x00A0 || c == 0x2000 || c == 0x2001 ||
           c == 0x2002 || c == 0x2003 || c == 0x205F;
}

// Minimal Chinese kinsoku: closing punctuation must not start a line, and
// opening punctuation must not be stranded at the end of one.
bool IsNoLineStart(wchar_t c) {
    return c == L'!' || c == L'%' || c == L')' || c == L',' || c == L'.' ||
           c == L':' || c == L';' || c == L'?' || c == L']' || c == L'}' ||
           c == L'）' || c == L'】' || c == L'》' || c == L'」' || c == L'』' ||
           c == L'！' || c == L'，' || c == L'。' || c == L'、' || c == L'；' ||
           c == L'：' || c == L'？' || c == L'”' || c == L'’' || c == L'…' ||
           c == L'‥' || c == L'・';
}

bool IsNoLineEnd(wchar_t c) {
    return c == L'(' || c == L'[' || c == L'{' || c == L'（' || c == L'【' ||
           c == L'《' || c == L'「' || c == L'『' || c == L'“' || c == L'‘';
}

int CALLBACK EnumFontFamily(const LOGFONTW* font, const TEXTMETRICW*, DWORD, LPARAM param) {
    if (font && param) reinterpret_cast<std::set<std::wstring>*>(param)->insert(font->lfFaceName);
    return 1;
}

const std::set<std::wstring>& InstalledFamilies() {
    static const std::set<std::wstring> families = [] {
        std::set<std::wstring> out;
        HDC dc = GetDC(nullptr);
        if (!dc) return out;
        LOGFONTW query{};
        query.lfCharSet = DEFAULT_CHARSET;
        EnumFontFamiliesExW(dc, &query, EnumFontFamily,
                            reinterpret_cast<LPARAM>(&out), 0);
        ReleaseDC(nullptr, dc);
        return out;
    }();
    return families;
}

std::wstring FoldFontName(const std::wstring& s) {
    std::wstring out = s;
    for (wchar_t& c : out) c = static_cast<wchar_t>(std::towlower(c));
    return out;
}

const std::set<std::wstring>& InstalledFoldedFamilies() {
    static const std::set<std::wstring> folded = [] {
        std::set<std::wstring> out;
        for (const auto& item : InstalledFamilies()) out.insert(FoldFontName(item));
        return out;
    }();
    return folded;
}

bool HasFamily(const std::wstring& family) {
    if (family.empty()) return false;
    return InstalledFoldedFamilies().count(FoldFontName(family)) != 0;
}

struct FaceResolution {
    std::wstring family;
    int weight = 0;
    bool mapped = false;
};

std::wstring TrimSpaces(std::wstring s) {
    while (!s.empty() && s.front() == L' ') s.erase(s.begin());
    while (!s.empty() && s.back() == L' ') s.pop_back();
    return s;
}

// Word stores rFonts as the face name the user picked ("MiSans Light",
// "苹方 细体", "vivo Sans SC VF 200"). DirectWrite's CreateTextFormat expects
// the family name plus a weight, so split the style suffix and map the
// localized family base to the name DirectWrite knows.
const FaceResolution& ResolveFace(const std::wstring& requested) {
    static std::map<std::wstring, FaceResolution> cache;
    if (auto it = cache.find(requested); it != cache.end()) return it->second;

    FaceResolution result;
    result.family = TrimSpaces(requested);
    std::wstring base = result.family;
    const std::wstring lower = FoldFontName(base);
    int weight = 0;
    bool changed = false;

    static const std::vector<std::pair<std::wstring, int>> styleSuffixes = {
        {L" extralight", 200}, {L" ultralight", 200},
        {L" demibold", 600},   {L" semibold", 600},
        {L" extrabold", 800},  {L" ultrabold", 800},
        {L" thin", 100},       {L" light", 300},
        {L" regular", 400},    {L" normal", 400},
        {L" medium", 500},     {L" bold", 700},
        {L" black", 900},      {L" heavy", 900},
        {L" 特细", 200},       {L" 细体", 300},
        {L" 常规", 400},       {L" 中等", 500},
        {L" 粗体", 700},       {L" 特粗", 800},
        {L" 黑体", 900},
    };
    for (const auto& item : styleSuffixes) {
        if (lower.size() > item.first.size() &&
            lower.compare(lower.size() - item.first.size(), item.first.size(), item.first) == 0) {
            base = TrimSpaces(base.substr(0, base.size() - item.first.size()));
            weight = item.second;
            changed = true;
            break;
        }
    }

    // Named instances such as "vivo Sans SC VF 200": the trailing number is
    // the weight. The Alibaba face name also carries a style number ("45 Light").
    size_t digits = base.size();
    while (digits > 0 && base[digits - 1] >= L'0' && base[digits - 1] <= L'9') --digits;
    if (digits < base.size()) {
        const int number = _wtoi(base.substr(digits).c_str());
        const std::wstring without = TrimSpaces(base.substr(0, digits));
        if (number >= 100 && number <= 900) {
            if (weight == 0) weight = number;
            base = without;
            changed = true;
        } else if (weight != 0 && !without.empty()) {
            // e.g. "阿里巴巴普惠体 3.0 45" after removing "Light".
            base = without;
            changed = true;
        }
    }

    static const std::map<std::wstring, std::wstring> aliases = {
        {L"苹方", L"PingFang SC"},
        {L"苹方-简", L"PingFang SC"},
        {L"阿里巴巴普惠体 3.0", L"Alibaba PuHuiTi 3.0"},
        {L"阿里巴巴普惠体 3", L"Alibaba PuHuiTi 3.0"},
    };
    const auto alias = aliases.find(FoldFontName(base));
    if (alias != aliases.end()) {
        base = alias->second;
        changed = true;
    }

    result.family = base.empty() ? result.family : base;
    result.weight = weight;
    result.mapped = changed;
    return cache.emplace(requested, std::move(result)).first->second;
}

const std::wstring& FallbackFamily(const std::wstring& family, bool cjk) {
    static const std::wstring empty;
    if (family.empty()) return empty;
    const auto& installed = InstalledFamilies();
    if (installed.empty()) return family; // Cannot enumerate; trust DirectWrite.
    // Font resolution is queried once per character during layout. Cache the
    // decision so repeated runs do not scan every installed face again.
    static std::map<std::pair<std::wstring, bool>, std::wstring> cache;
    const auto key = std::make_pair(family, cjk);
    if (auto it = cache.find(key); it != cache.end()) return it->second;
    if (HasFamily(family)) return cache.emplace(key, family).first->second;
    static const std::vector<std::wstring> cjkChain = {
        L"Microsoft YaHei", L"微软雅黑", L"DengXian", L"等线",
        L"SimSun", L"宋体", L"Noto Sans CJK SC", L"Segoe UI"};
    static const std::vector<std::wstring> latinChain = {
        L"Calibri", L"Segoe UI", L"Arial", L"Microsoft YaHei"};
    const std::vector<std::wstring>& chain = cjk ? cjkChain : latinChain;
    for (const auto& candidate : chain)
        if (HasFamily(candidate)) return cache.emplace(key, candidate).first->second;
    return cache.emplace(key, family).first->second;
}

bool PageEmpty(const DocxDocument::FlowPage& page) {
    return page.spans.empty() && page.images.empty() && page.rules.empty() &&
           page.boxes.empty() && page.furniture.empty();
}

} // namespace

void DocxDocument::Close() {
    path_.clear();
    blocks_.clear();
    headings_.clear();
    notes_.clear();
    endnotes_.clear();
    furniture_ = docx::PageFurniture{};
    sectionFurniture_.clear();
    text_.clear();
    headingPage_.clear();
    pages_.clear();
    outline_.clear();
    cache_.clear();
    advanceCache_.clear();
    imageIndex_.clear();
    images_.clear();
    numbering_ = docx::DocxNumbering();
    style_ = docx::DocxStyle();
    package_ = docx::DocxPackage();
    pageW_ = 11906.0f;
    pageH_ = 16838.0f;
    pageMarginL_ = pageMarginR_ = pageMarginT_ = pageMarginB_ = 1440.0f;
    marginL_ = marginR_ = 40.0f;
    marginT_ = marginB_ = 40.0f;
    pageScale_ = contentScale_ = 1.0f;
    layoutW_ = viewportW_ = kDefaultViewportW;
    layoutH_ = viewportH_ = kDefaultViewportH;
}

void DocxDocument::ReadPageSetup() {
    pageW_ = 11906.0f;
    pageH_ = 16838.0f;
    pageMarginL_ = pageMarginR_ = pageMarginT_ = pageMarginB_ = 1440.0f;

    const pugi::xml_node root = package_.Xml(package_.MainPart());
    if (!root) return;
    const pugi::xml_node body = docx::Child(root, "body");
    if (!body) return;

    pugi::xml_node sectPr;
    for (pugi::xml_node n = body.first_child(); n; n = n.next_sibling())
        if (docx::NodeIs(n, "sectPr")) sectPr = n; // last section wins
    if (!sectPr) return;

    if (const pugi::xml_node pgSz = docx::Child(sectPr, "pgSz")) {
        const int w = docx::AttrInt(pgSz, "w", 0);
        const int h = docx::AttrInt(pgSz, "h", 0);
        if (w > 0 && h > 0) {
            pageW_ = static_cast<float>(w);
            pageH_ = static_cast<float>(h);
            if (docx::Attr(pgSz, "orient") == "landscape" && pageW_ < pageH_)
                std::swap(pageW_, pageH_);
        }
    }
    if (const pugi::xml_node pgMar = docx::Child(sectPr, "pgMar")) {
        pageMarginL_ = static_cast<float>(std::max(0, docx::AttrInt(pgMar, "left", 1440)));
        pageMarginR_ = static_cast<float>(std::max(0, docx::AttrInt(pgMar, "right", 1440)));
        pageMarginT_ = static_cast<float>(std::max(0, docx::AttrInt(pgMar, "top", 1440)));
        pageMarginB_ = static_cast<float>(std::max(0, docx::AttrInt(pgMar, "bottom", 1440)));
    }
}

void DocxDocument::FitToViewport(float w, float h) {
    viewportW_ = std::max(80.0f, w);
    viewportH_ = std::max(80.0f, h);
    // Twips -> DIP: 1 twip = 1/20 pt, 1 pt = 96/72 DIP.
    const float paperW = std::max(1000.0f, pageW_) / 15.0f;
    const float paperH = std::max(1000.0f, pageH_) / 15.0f;
    const float fit = std::min(viewportW_ / paperW, viewportH_ / paperH);
    layoutW_ = std::max(40.0f, paperW * fit);
    layoutH_ = std::max(40.0f, paperH * fit);
    const float scale = layoutW_ / paperW;
    pageScale_ = scale;
    marginL_ = pageMarginL_ / 15.0f * scale;
    marginR_ = pageMarginR_ / 15.0f * scale;
    marginT_ = pageMarginT_ / 15.0f * scale;
    marginB_ = pageMarginB_ / 15.0f * scale;
}

void DocxDocument::ScaleParsedContent() {
    const float s = pageScale_ / contentScale_;
    if (std::fabs(s - 1.0f) < 0.001f) {
        contentScale_ = pageScale_;
        return;
    }

    auto scaleChars = [&](std::vector<docx::Ch>& chars) {
        for (auto& ch : chars) ch.props.size *= s;
    };
    auto scalePara = [&](docx::ParaProps& p) {
        p.spaceBefore *= s;
        p.spaceAfter *= s;
        p.lineExact *= s;
        p.borderWidth *= s;
    };

    for (auto& block : blocks_) {
        scaleChars(block.chars);
        scalePara(block.para);
        block.baseSize *= s;
        block.imageW *= s;
        block.imageH *= s;
        for (float& width : block.table.colWidths) width *= s;
        block.table.borderWidth *= s;
        for (auto& row : block.table.rows) {
            for (auto& cell : row.cells) {
                scaleChars(cell.chars);
                cell.width *= s;
                cell.borderWidth *= s;
                cell.padL *= s;
                cell.padR *= s;
                cell.padT *= s;
                cell.padB *= s;
            }
        }
    }
    for (auto& note : notes_) scaleChars(note.chars);
    for (auto& note : endnotes_) scaleChars(note.chars);
    scaleChars(furniture_.header);
    scaleChars(furniture_.footer);
    scaleChars(furniture_.headerFirst);
    scaleChars(furniture_.footerFirst);
    scaleChars(furniture_.headerEven);
    scaleChars(furniture_.footerEven);
    furniture_.pageMarginL *= s;
    furniture_.pageMarginR *= s;
    furniture_.pageMarginT *= s;
    furniture_.pageMarginB *= s;
    for (auto& section : sectionFurniture_) {
        scaleChars(section.header);
        scaleChars(section.footer);
        scaleChars(section.headerFirst);
        scaleChars(section.footerFirst);
        scaleChars(section.headerEven);
        scaleChars(section.footerEven);
        section.pageMarginL *= s;
        section.pageMarginR *= s;
        section.pageMarginT *= s;
        section.pageMarginB *= s;
    }
    contentScale_ = pageScale_;
}

int DocxDocument::ImageFor(const std::string& relId, std::wstring&) {
    if (relId.empty()) return -1;
    const std::string target = package_.TargetOf(package_.MainPart(), relId);
    if (target.empty()) return -1;
    const auto known = imageIndex_.find(target);
    if (known != imageIndex_.end()) return known->second;
    const std::string* bytes = package_.Bytes(target);
    if (!bytes) return -1;
    auto bitmap = DecodeImage(*bytes);
    if (!bitmap) return -1;
    const int index = static_cast<int>(images_.size());
    images_.push_back(std::move(bitmap));
    imageIndex_[target] = index;
    return index;
}

bool DocxDocument::Open(const std::wstring& path, std::wstring& error) {
    Close();
    if (!package_.Load(path, error)) return false;
    if (package_.XmlTooComplex()) {
        error = L"DOCX XML is too large or deeply nested";
        return false;
    }
    ReadPageSetup();
    FitToViewport(viewportW_, viewportH_);
    style_.Load(package_);
    numbering_.Load(package_);
    const auto resolver = [&](const std::string& id) { return ImageFor(id, error); };
    if (!docx::DocxBody::Parse(package_, style_, numbering_, resolver,
                               blocks_, headings_, text_, notes_, endnotes_,
                               furniture_, sectionFurniture_, error))
        return false;
    if (package_.XmlTooComplex()) {
        error = L"DOCX XML is too large or deeply nested";
        return false;
    }
    ScaleParsedContent();

    headingPage_.assign(headings_.size(), 1);
    outline_.clear();
    std::vector<std::shared_ptr<OutlineNode>> last(6);
    for (size_t i = 0; i < headings_.size(); ++i) {
        auto node = std::make_shared<OutlineNode>(headings_[i].title, -1);
        node->chapter = static_cast<int>(i); // heading index, not a chapter index
        const int level = std::clamp(headings_[i].level - 1, 0, 5);
        if (level > 0 && last[level - 1]) last[level - 1]->Add(node);
        else outline_.push_back(node);
        last[level] = node;
        for (int deeper = level + 1; deeper < 6; ++deeper) last[deeper].reset();
    }
    Repaginate();
    if (pages_.empty()) {
        error = L"DOCX has no renderable content";
        return false;
    }
    path_ = path;
    return true;
}

const std::wstring& DocxDocument::FamilyFor(const docx::Ch& ch) const {
    const std::wstring& requested =
        (IsCjk(ch.ch) && !ch.props.eastAsia.empty()) ? ch.props.eastAsia : ch.props.family;
    const FaceResolution& face = ResolveFace(requested);
    if (face.mapped) return face.family;
    return FallbackFamily(requested, IsCjk(ch.ch));
}

int DocxDocument::WeightFor(const docx::Ch& ch) const {
    const std::wstring& requested =
        (IsCjk(ch.ch) && !ch.props.eastAsia.empty()) ? ch.props.eastAsia : ch.props.family;
    const FaceResolution& face = ResolveFace(requested);
    if (ch.props.weight > 400) return ch.props.weight;
    return face.weight > 0 ? face.weight : ch.props.weight;
}

float DocxDocument::CharAdvance(const docx::Ch& ch) const {
    const std::wstring& family = FamilyFor(ch);
    const int weight = WeightFor(ch);
    const uint64_t fam = HashFont(family);
    const uint64_t italic = ch.props.italic ? 1ull : 0ull;
    const uint64_t sizeKey = static_cast<uint64_t>(std::lround(ch.props.size * 8.0f)) & 0x1FFFF;
    const uint64_t key = (fam << 44) | (italic << 43) |
                         (static_cast<uint64_t>(weight & 0x3FF) << 33) |
                         (static_cast<uint64_t>(static_cast<uint16_t>(ch.ch)) << 17) | sizeKey;
    const auto cached = advanceCache_.find(key);
    if (cached != advanceCache_.end()) return cached->second;
    // DirectWrite trims trailing whitespace from a layout's width; measure the
    // edges of a probe string instead so spaces still consume room on a line.
    // The probe uses the actual character: U+3000 is a full em wide in Word,
    // while an ASCII space is only a fraction of it.
    float advance = 0;
    if (IsDocxSpace(ch.ch)) {
        const std::wstring probe = std::wstring(L"|") + ch.ch + L"|";
        advance = MeasureText(probe, ch.props.size, weight,
                              family, ch.props.italic) -
                  MeasureText(L"||", ch.props.size, weight, family, ch.props.italic);
        if (advance <= 0)
            advance = ch.props.size * (IsFullWidthSpace(ch.ch) ? 1.0f : 0.28f);
    } else {
        advance = MeasureText(std::wstring(1, ch.ch), ch.props.size, weight,
                              family, ch.props.italic);
    }
    advanceCache_.emplace(key, advance);
    return advance;
}

float DocxDocument::LineHeightFor(float baseSize) const {
    // Word's single line spacing for the common Latin document faces is about
    // 1.25× the type size. The renderer's generic 1.33-1.45 line box made every
    // DOCX paginate 15-20% too tall compared with Word.
    return baseSize * 1.25f;
}

float DocxDocument::LineHeightFor(float baseSize, const docx::ParaProps& para) const {
    if (para.lineExact > 0) return para.lineExact;
    const float multiple = std::clamp(para.lineMultiple, 0.5f, 5.0f);
    return LineHeightFor(baseSize) * multiple;
}

DocxDocument::TabLayout DocxDocument::ResolveTab(
    const std::vector<docx::Ch>& chars, size_t tabIndex, size_t lineEnd,
    float lineX, const std::vector<docx::TabStop>& tabs) const {
    constexpr float kDefaultTab = 48.0f;
    auto chosen = tabs.end();
    for (auto it = tabs.begin(); it != tabs.end(); ++it) {
        if (it->pos > lineX + 0.5f) { chosen = it; break; }
    }
    const float stop = chosen == tabs.end()
        ? lineX + kDefaultTab * pageScale_
        : chosen->pos * pageScale_;
    const int align = chosen == tabs.end() ? 0 : chosen->align;
    const int leader = chosen == tabs.end() ? 0 : chosen->leader;

    float runW = 0;
    float decimalPrefixW = 0;
    bool decimalSeen = false;
    for (size_t k = tabIndex + 1; k < lineEnd; ++k) {
        const wchar_t c = chars[k].ch;
        if (c == L'\t' || c == L'\n') break;
        const float advance = CharAdvance(chars[k]);
        runW += advance;
        if (!decimalSeen) {
            if (c == L'.' || c == L'．') decimalSeen = true;
            else decimalPrefixW += advance;
        }
    }

    float start = stop;
    if (align == 1) start = stop - runW * 0.5f;
    else if (align == 2) start = stop - runW;
    else if (align == 3 && decimalSeen) start = stop - decimalPrefixW;
    return {std::max(4.0f, start - lineX), leader};
}

std::vector<DocxDocument::Line> DocxDocument::BreakLines(
    const std::vector<docx::Ch>& chars, float availW, int align,
    const std::vector<docx::TabStop>& tabs, float firstIndent) const {
    std::vector<Line> lines;
    if (availW < 40.0f) availW = 40.0f;
    size_t i = 0;
    while (i < chars.size()) {
        // Word's first-line indent applies only to the first visual line.
        const float limit = availW - (lines.empty() ? firstIndent : 0.0f);
        const size_t start = i;
        float width = 0;
        size_t lastSpace = std::string::npos;
        // Leading spaces are paragraph indentation, not wrap opportunities.
        bool sawContent = false;
        while (i < chars.size()) {
            if (chars[i].ch == L'\n') break;
            const float lineIndent = lines.empty() ? firstIndent : 0.0f;
            float advance = 0.0f;
            if (chars[i].ch == L'\t') {
                advance = ResolveTab(chars, i, chars.size(), lineIndent + width, tabs).gap;
                // A right tab sitting on the text margin must keep its trailing
                // page number on the same line. Rounding a stop a fraction past
                // the column edge used to split "title | dots | number" into
                // three lines; pull the leader in by that overshoot instead.
                float afterW = 0;
                for (size_t k = i + 1; k < chars.size() && chars[k].ch != L'\t' &&
                                       chars[k].ch != L'\n'; ++k)
                    afterW += CharAdvance(chars[k]);
                const float room = limit - width;
                if (advance + afterW > room + 0.01f)
                    advance = std::max(4.0f, room - afterW);
            } else {
                advance = CharAdvance(chars[i]);
            }
            if (width + advance > limit && i > start) break;
            if (IsDocxSpace(chars[i].ch) && chars[i].ch != L'\t') {
                if (sawContent) lastSpace = i;
            } else {
                sawContent = true;
            }
            width += advance;
            ++i;
        }
        const bool hardBreak = i < chars.size() && chars[i].ch == L'\n';
        size_t end = i;
        if (!hardBreak && i < chars.size() && lastSpace != std::string::npos &&
            lastSpace > start) {
            end = lastSpace;
            i = lastSpace + 1;
        }
        // Chinese kinsoku: hang a forbidden line-start punctuation on this
        // line, and push a forbidden line-end opening mark to the next one.
        if (!hardBreak && end < chars.size() && end > start &&
            IsNoLineStart(chars[end].ch)) {
            const float advance = CharAdvance(chars[end]);
            if (width + advance <= limit + std::max(4.0f, advance)) {
                ++end;
                ++i;
                width += advance;
            }
        }
        if (!hardBreak && end > start && IsNoLineEnd(chars[end - 1].ch)) {
            width -= CharAdvance(chars[end - 1]);
            --end;
            i = end;
        }
        // Justification stretches inter-word spaces only, never the leading
        // indentation spaces of a paragraph.
        size_t spaces = 0;
        bool contentSeen = false;
        for (size_t k = start; k < end; ++k) {
            if (IsDocxSpace(chars[k].ch) && chars[k].ch != L'\t') {
                if (contentSeen) ++spaces;
            } else {
                contentSeen = true;
            }
        }
        Line line;
        line.begin = start;
        line.end = end;
        line.width = width;
        line.extra = (align == 3 && !hardBreak && i >= chars.size() && spaces > 0)
            ? std::max(0.0f, limit - width) / static_cast<float>(spaces) : 0.0f;
        line.last = hardBreak || i >= chars.size();
        lines.push_back(std::move(line));
        if (hardBreak) ++i;
    }
    return lines;
}

float DocxDocument::EmitFurniture(std::vector<TextSpan>& out,
                                  const std::vector<docx::Ch>& chars,
                                  float x, float y, float availW, float lineH,
                                  int page, int totalPages) const {
    if (chars.empty() || availW <= 0) return y;
    const float startX = x;
    size_t i = 0;
    float lineY = y;
    auto fieldText = [&](const docx::Ch& c) -> std::wstring {
        if (c.props.field == 1) return std::to_wstring(page);
        if (c.props.field == 2) return std::to_wstring(totalPages);
        return std::wstring(1, c.ch);
    };
    while (i < chars.size()) {
        const docx::Ch& lead = chars[i];
        if (lead.ch == L'\n') { ++i; lineY += lineH; x = startX; continue; }
        if (lead.ch == L'\t') {
            // Header/footer parts typically right-align the second run with a
            // literal tab to the text margin. Reserve the room the remaining
            // text on this line needs and place it at the right edge.
            float remainder = 0;
            for (size_t k = i + 1; k < chars.size() && chars[k].ch != L'\n'; ++k) {
                if (chars[k].ch == L'\t') continue;
                const std::wstring piece = fieldText(chars[k]);
                for (wchar_t ch : piece) {
                    docx::Ch tmp = chars[k];
                    tmp.ch = ch;
                    remainder += CharAdvance(tmp);
                }
            }
            x = std::max(x, startX + availW - remainder);
            ++i;
            continue;
        }
        size_t j = i + 1;
        while (j < chars.size() && chars[j].ch != L'\n' &&
               chars[j].ch != L'\t' &&
               docx::SameStyle(chars[j].props, lead.props)) ++j;
        std::wstring text;
        float width = 0;
        for (size_t k = i; k < j; ++k) {
            const std::wstring piece = fieldText(chars[k]);
            text += piece;
            for (wchar_t ch : piece) {
                docx::Ch tmp = chars[k];
                tmp.ch = ch;
                width += CharAdvance(tmp);
            }
        }
        const float advance = j > i ? width : 0;
        if (x > startX && x + advance > startX + availW) {
            x = startX;
            lineY += lineH;
        }
        TextSpan span;
        span.index = -1;  // furniture is outside the document's text layer
        span.text = std::move(text);
        span.fontSize = lead.props.size;
        span.rect = wui::Rect{x, lineY, advance, lineH};
        span.weight = WeightFor(lead);
        span.color = lead.props.color;
        span.family = FamilyFor(lead);
        span.italic = lead.props.italic;
        span.underline = lead.props.underline;
        span.strike = lead.props.strike;
        span.background = lead.props.background;
        span.paint = true;
        out.push_back(std::move(span));
        x += advance;
        i = j;
    }
    return lineY + lineH;
}

void DocxDocument::Repaginate() {
    pages_.clear();
    cache_.clear();
    advanceCache_.clear();

    const float bodySize = docx::kBodySizeDip * pageScale_;
    float marginX = 0, marginRight = 0, marginY = 0, marginBottom = 0;
    float availW = 0, pageBottom = 0;
    auto applySectionMargins = [&](int section) {
        float l = marginL_, r = marginR_, t = marginT_, b = marginB_;
        if (section >= 0 && static_cast<size_t>(section) < sectionFurniture_.size()) {
            const auto& f = sectionFurniture_[static_cast<size_t>(section)];
            if (f.pageMarginL > 0) l = f.pageMarginL;
            if (f.pageMarginR > 0) r = f.pageMarginR;
            if (f.pageMarginT > 0) t = f.pageMarginT;
            if (f.pageMarginB > 0) b = f.pageMarginB;
        }
        marginX = std::clamp(l, 6.0f, layoutW_ * 0.35f);
        marginRight = std::clamp(r, 6.0f, layoutW_ * 0.35f);
        marginY = std::clamp(t, 6.0f, layoutH_ * 0.25f);
        marginBottom = std::clamp(b, 6.0f, layoutH_ * 0.25f);
        availW = std::max(60.0f, layoutW_ - marginX - marginRight);
        pageBottom = std::max(marginY + 60.0f, layoutH_ - marginBottom);
    };
    applySectionMargins(0);

    std::map<int, std::vector<int>> headingByBlock;
    for (size_t i = 0; i < headings_.size(); ++i)
        headingByBlock[headings_[i].block].push_back(static_cast<int>(i));

    // Notes referenced on each page; filled while emitting body runs, then
    // rendered into the page's bottom band after the body flow is complete.
    std::vector<std::set<int>> notesByPage;
    notesByPage.resize(1);
    auto pageNotes = [&]() -> std::set<int>& {
        const size_t index = pages_.size();
        if (notesByPage.size() <= index) notesByPage.resize(index + 1);
        return notesByPage[index];
    };

    FlowPage current;
    float y = marginY;
    bool fresh = true;
    int currentSection = 0;
    auto newPage = [&]() {
        if (!PageEmpty(current)) {
            pages_.push_back(current);
        }
        current = FlowPage{};
        current.section = currentSection;
        y = marginY;
        fresh = true;
    };
    auto emitRuns = [&](const std::vector<docx::Ch>& chars, const Line& line,
                        float x, float lineY, float lineH,
                        const std::vector<docx::TabStop>& tabs, float baseX) {
        const float startX = x;
        size_t i = line.begin;
        bool seenContent = false;
        while (i < line.end) {
            if (chars[i].ch == L'\t') {
                const TabLayout tab = ResolveTab(
                    chars, i, line.end, baseX + (x - startX), tabs);
                if (tab.leader && tab.gap > 8.0f) {
                    const float ruleY = lineY + lineH *
                        (tab.leader == 3 ? 0.84f : 0.62f);
                    if (tab.leader == 3) {
                        current.rules.push_back(wui::Rect{x, ruleY, tab.gap, 1.0f});
                    } else {
                        const wchar_t mark = tab.leader == 1 ? L'.' : L'-';
                        const float markW = MeasureText(
                            std::wstring(1, mark), chars[i].props.size,
                            WeightFor(chars[i]), FamilyFor(chars[i]),
                            chars[i].props.italic);
                        const float step = std::max(3.0f, markW * 2.0f);
                        const float markLen = tab.leader == 1
                            ? 1.0f : std::max(2.0f, step * 0.45f);
                        for (float px = x + 2.0f; px + markLen < x + tab.gap - 2.0f;
                             px += step)
                            current.rules.push_back(wui::Rect{px, ruleY, markLen, 1.0f});
                    }
                }
                x += tab.gap;
                ++i;
                continue;
            }

            size_t j = i + 1;
            while (j < line.end && chars[j].ch != L'\t' &&
                   docx::SameStyle(chars[j].props, chars[i].props)) ++j;
            std::wstring text;
            float width = 0;
            for (size_t k = i; k < j; ++k) {
                const bool space = IsDocxSpace(chars[k].ch) && chars[k].ch != L'\t';
                text.push_back(chars[k].ch);
                width += CharAdvance(chars[k]);
                if (space && seenContent) width += line.extra;
                if (!space) seenContent = true;
                if (chars[k].noteRef != 0) pageNotes().insert(chars[k].noteRef);
            }
            TextSpan span;
            span.index = static_cast<int>(chars[i].index);
            span.text = std::move(text);
            const int align = chars[i].props.vertAlign;
            span.fontSize = chars[i].props.size * (align ? 0.72f : 1.0f);
            span.rect = wui::Rect{x, lineY + (align == 1 ? -span.fontSize * 0.25f :
                                            (align == -1 ? span.fontSize * 0.2f : 0.0f)),
                                  width, lineH};
            span.weight = WeightFor(chars[i]);
            span.color = chars[i].props.color;
            span.family = FamilyFor(chars[i]);
            span.italic = chars[i].props.italic;
            span.underline = chars[i].props.underline;
            span.strike = chars[i].props.strike;
            span.background = chars[i].props.background;
            span.paint = true;
            current.spans.push_back(std::move(span));
            x += width;
            i = j;
        }
    };

    for (size_t bi = 0; bi < blocks_.size(); ++bi) {
        const docx::Block& block = blocks_[bi];
        const auto headingIt = headingByBlock.find(static_cast<int>(bi));
        if (headingIt != headingByBlock.end())
            for (int h : headingIt->second)
                headingPage_[static_cast<size_t>(h)] = static_cast<int>(pages_.size()) + 1;

        if (block.kind == docx::Block::PageBreak) {
            newPage();
            continue;
        }
        if (block.kind == docx::Block::SectionBreak) {
            if (!block.continuous) newPage();
            ++currentSection;
            current.section = currentSection;
            applySectionMargins(currentSection);
            if (!block.continuous) y = marginY;
            continue;
        }
        if (block.kind == docx::Block::Image) {
            const bool hasBitmap = block.image >= 0 &&
                static_cast<size_t>(block.image) < images_.size() &&
                images_[static_cast<size_t>(block.image)] &&
                images_[static_cast<size_t>(block.image)]->Valid();
            const float natW = hasBitmap
                ? static_cast<float>(images_[static_cast<size_t>(block.image)]->width)
                : 96.0f;
            const float natH = hasBitmap
                ? static_cast<float>(images_[static_cast<size_t>(block.image)]->height)
                : 72.0f;
            float iw = block.imageW > 0 ? block.imageW : natW;
            float ih = block.imageH > 0 ? block.imageH
                                        : (natW > 0 ? natH * (iw / natW) : natH);
            if (iw <= 0 || ih <= 0) continue;
            const float indL = block.para.indLeft * pageScale_;
            const float indR = block.para.indRight * pageScale_;
            const float left = marginX + indL;
            const float colW = std::max(40.0f, availW - indL - indR);
            float fit = std::min(1.0f, colW / iw);
            const float maxH = pageBottom - marginY;
            if (ih * fit > maxH) fit = maxH / ih;
            const float w = iw * fit;
            const float h = ih * fit;
            if (!PageEmpty(current) && y + h > pageBottom) newPage();
            const wui::Rect imageRect{left + (colW - w) * 0.5f, y, w, h};
            if (hasBitmap) {
                PageImage image;
                image.rect = imageRect;
                image.bitmap = images_[static_cast<size_t>(block.image)];
                current.images.push_back(std::move(image));
            } else {
                // External or undecodable images still reserve a visible box so
                // the document remains openable and reflows like Word.
                PageBox box;
                box.rect = imageRect;
                box.fill = 0xFFF2F2F2;
                current.boxes.push_back(std::move(box));
                current.rules.push_back(wui::Rect{imageRect.x, imageRect.y,
                                                  imageRect.w, 1.0f});
                current.rules.push_back(wui::Rect{imageRect.x, imageRect.Bottom() - 1.0f,
                                                  imageRect.w, 1.0f});
                current.rules.push_back(wui::Rect{imageRect.x, imageRect.y,
                                                  1.0f, imageRect.h});
                current.rules.push_back(wui::Rect{imageRect.Right() - 1.0f, imageRect.y,
                                                  1.0f, imageRect.h});
            }
            y += h + 12.0f;
            fresh = false;
            continue;
        }
        if (block.kind == docx::Block::TableBlock) {
            const docx::Table& table = block.table;
            int cols = static_cast<int>(table.colWidths.size());
            if (cols == 0) {
                cols = 1;
                for (const auto& row : table.rows)
                    for (const auto& cell : row.cells)
                        cols = std::max(cols, cell.col + cell.colSpan);
            }
            std::vector<float> widths = table.colWidths;
            if (widths.empty()) widths.assign(cols, availW / cols);
            float totalW = 0;
            for (float w : widths) totalW += w;
            if (totalW <= 0) {
                widths.assign(cols, availW / cols);
                totalW = availW;
            }
            const float scale = availW / totalW;
            for (float& w : widths) w *= scale;
            const float left = marginX + block.para.indLeft * pageScale_;

            std::vector<std::vector<std::vector<Line>>> cellLines;
            std::vector<float> rowLineH;
            std::vector<float> rowH;
            for (const auto& row : table.rows) {
                cellLines.push_back({});
                float size = bodySize;
                for (const auto& cell : row.cells)
                    for (const auto& ch : cell.chars) size = std::max(size, ch.props.size);
                const float lh = LineHeightFor(size);
                rowLineH.push_back(lh);
                float maxLines = 0;
                for (const auto& cell : row.cells) {
                    float cellW = 0;
                    for (int c = cell.col; c < cell.col + cell.colSpan && c < cols; ++c)
                        cellW += widths[c];
                    cellW = std::max(20.0f, cellW - cell.padL - cell.padR);
                    cellLines.back().push_back(BreakLines(cell.chars, cellW, 0));
                    maxLines = std::max(maxLines,
                                        static_cast<float>(cellLines.back().back().size()));
                }
                float padT = 0, padB = 0;
                for (const auto& cell : row.cells) {
                    padT = std::max(padT, cell.padT);
                    padB = std::max(padB, cell.padB);
                }
                rowH.push_back(std::max(12.0f, maxLines * lh + padT + padB));
            }

            // Emits one horizontal slice of a row ([firstLine, lastLine) of each
            // cell). `rowH` may be smaller than the full row for split rows.
            auto emitRowSlice = [&](size_t r, size_t firstLine, size_t lastLine,
                                    float rowY, float sliceH, bool fullHeight) {
                const docx::Row& row = table.rows[r];
                for (size_t c = 0; c < row.cells.size(); ++c) {
                    const auto& cell = row.cells[c];
                    float x = left;
                    for (int k = 0; k < cell.col && k < cols; ++k) x += widths[k];
                    float cellW = 0;
                    for (int k = cell.col; k < cell.col + cell.colSpan && k < cols; ++k)
                        cellW += widths[k];
                    if (cell.fill) {
                        PageBox box;
                        box.rect = wui::Rect{x, rowY, cellW, sliceH};
                        box.fill = cell.fill;
                        current.boxes.push_back(std::move(box));
                    }
                    for (int edge = 0; edge < 4; ++edge) {
                        if (!cell.borders[edge]) continue;
                        wui::Rect rule{};
                        const float bw = std::max(1.0f, cell.borderWidth);
                        if (edge == 0) rule = wui::Rect{x, rowY, cellW, bw};
                        if (edge == 1) rule = wui::Rect{x, rowY, bw, sliceH};
                        if (edge == 2) rule = wui::Rect{x, rowY + sliceH - bw, cellW, bw};
                        if (edge == 3) rule = wui::Rect{x + cellW - bw, rowY, bw, sliceH};
                        current.rules.push_back(rule);
                    }
                    const float lh = rowLineH[r];
                    const size_t available = cellLines[r][c].size();
                    const size_t from = std::min(firstLine, available);
                    const size_t to = std::min(lastLine, available);
                    // Vertical alignment: only apply to full-height rows.
                    float topPad = cell.padT;
                    if (fullHeight && cell.vAlign > 0) {
                        const float used = static_cast<float>(to - from) * lh;
                        const float slack = std::max(0.0f, sliceH - cell.padT - cell.padB - used);
                        if (cell.vAlign == 1) topPad += slack * 0.5f;
                        else if (cell.vAlign == 2) topPad += slack;
                    }
                    for (size_t l = from; l < to; ++l)
                        emitRuns(cell.chars, cellLines[r][c][l], x + cell.padL,
                                 rowY + topPad + static_cast<float>(l - from) * lh, lh,
                                 {}, 0.0f);
                }
                if (table.borderWidth > 0) {
                    const float bw = std::max(1.0f, table.borderWidth);
                    if (table.borders[0]) current.rules.push_back(
                        wui::Rect{left, rowY, availW, bw});
                    if (table.borders[2] && fullHeight) current.rules.push_back(
                        wui::Rect{left, rowY + sliceH - bw, availW, bw});
                    if (table.borders[1]) current.rules.push_back(
                        wui::Rect{left, rowY, bw, sliceH});
                    if (table.borders[3]) current.rules.push_back(
                        wui::Rect{left + availW - bw, rowY, bw, sliceH});
                    if (table.insideV) {
                        for (const auto& cell : row.cells) {
                            const int boundary = cell.col + cell.colSpan;
                            if (boundary >= cols) continue;
                            float vx = left;
                            for (int k = 0; k < boundary && k < cols; ++k) vx += widths[k];
                            current.rules.push_back(wui::Rect{vx, rowY, bw, sliceH});
                        }
                    }
                    if (table.insideH && fullHeight && r + 1 < table.rows.size())
                        current.rules.push_back(wui::Rect{left, rowY + sliceH - bw, availW, bw});
                }
            };

            auto emitHeaderRows = [&]() {
                for (size_t r = 0; r < table.rows.size(); ++r) {
                    if (!table.rows[r].header) continue;
                    emitRowSlice(r, 0, cellLines[r].empty() ? 0
                                  : cellLines[r][0].size(), y, rowH[r], true);
                    y += rowH[r];
                }
            };

            for (size_t r = 0; r < table.rows.size(); ++r) {
                const docx::Row& row = table.rows[r];
                const float lh = rowLineH[r];
                float maxLines = 0;
                for (const auto& lines : cellLines[r])
                    maxLines = std::max(maxLines, static_cast<float>(lines.size()));
                const float needed = rowH[r];
                const float room = pageBottom - y;

                if (!PageEmpty(current) && y + needed > pageBottom) {
                    newPage();
                    emitHeaderRows();
                }
                // Split a tall row across pages when allowed and there are
                // at least two lines worth of content to divide.
                if (!row.cantSplit && needed > (pageBottom - y) &&
                    maxLines >= 2 && !PageEmpty(current)) {
                    float avail = pageBottom - y;
                    for (const auto& cell : row.cells) {
                        avail = std::max(avail, cell.padT + lh);
                    }
                    size_t firstPart = static_cast<size_t>(std::max<size_t>(
                        1, static_cast<size_t>((avail - 6.0f) / lh)));
                    if (firstPart < static_cast<size_t>(maxLines)) {
                        const float sliceH = firstPart * lh + 6.0f;
                        emitRowSlice(r, 0, firstPart, y, sliceH, false);
                        y += sliceH;
                        newPage();
                        emitHeaderRows();
                        const size_t rest = static_cast<size_t>(maxLines) - firstPart;
                        emitRowSlice(r, firstPart, static_cast<size_t>(maxLines),
                                     y, rest * lh + 6.0f, false);
                        y += rest * lh + 6.0f;
                        fresh = false;
                        continue;
                    }
                }
                emitRowSlice(r, 0, cellLines[r].empty() ? 0 : cellLines[r][0].size(),
                             y, needed, true);
                y += needed;
                fresh = false;
            }
            y += 8.0f;
            continue;
        }

        // Paragraph.
        const docx::ParaProps& para = block.para;
        const float indL = para.indLeft * pageScale_;
        const float indR = para.indRight * pageScale_;
        const float left = marginX + indL;
        const float colW = std::max(40.0f, availW - indL - indR);
        const float lineH = LineHeightFor(block.baseSize, para);
        const float firstIndent = para.indFirst * pageScale_;
        if (para.pageBreakBefore && !PageEmpty(current)) newPage();
        if (!fresh && para.spaceBefore > 0) y += para.spaceBefore;
        const auto lines = BreakLines(block.chars, colW, para.align,
                                      para.tabs, firstIndent);
        const bool emptyPara = block.chars.empty();
        const float occupiedLines = static_cast<float>(
            std::max<size_t>(1, lines.size()));
        float totalH = occupiedLines * lineH + para.spaceAfter;
        if (para.keepLines && !PageEmpty(current) && y + totalH > pageBottom) {
            newPage();
            y += para.spaceBefore;
        }
        if (para.keepNext && bi + 1 < blocks_.size() &&
            blocks_[bi + 1].kind == docx::Block::Paragraph && !PageEmpty(current)) {
            const float nextLines = static_cast<float>(std::max<size_t>(1,
                BreakLines(blocks_[bi + 1].chars, colW, blocks_[bi + 1].para.align,
                           blocks_[bi + 1].para.tabs,
                           blocks_[bi + 1].para.indFirst * pageScale_).size()));
            if (y + totalH + nextLines * LineHeightFor(blocks_[bi + 1].baseSize,
                                                      blocks_[bi + 1].para) > pageBottom)
                newPage();
        }
        if (emptyPara && !PageEmpty(current) && y + lineH > pageBottom)
            newPage();
        const float startY = y;
        for (size_t li = 0; li < lines.size(); ++li) {
            const Line& line = lines[li];
            if (y + lineH > pageBottom && !PageEmpty(current)) {
                newPage();
                y += para.spaceBefore * 0.5f;
            }
            const float lineIndent = li == 0 ? firstIndent : 0.0f;
            float x = left + lineIndent;
            const float lineAvail = colW - lineIndent;
            if (para.align == 1) x += std::max(0.0f, (lineAvail - line.width) * 0.5f);
            else if (para.align == 2) x += std::max(0.0f, lineAvail - line.width);
            Line adjusted = line;
            adjusted.extra = (para.align == 3 && !line.last) ? 0.0f : line.extra;
            if (para.align == 3 && !line.last && line.width < lineAvail) {
                size_t spaces = 0;
                bool contentSeen = false;
                for (size_t k = line.begin; k < line.end; ++k) {
                    if (IsDocxSpace(block.chars[k].ch) && block.chars[k].ch != L'\t') {
                        if (contentSeen) ++spaces;
                    } else {
                        contentSeen = true;
                    }
                }
                if (spaces) adjusted.extra = (lineAvail - line.width) / static_cast<float>(spaces);
            }
            emitRuns(block.chars, adjusted, x, y, lineH, para.tabs, lineIndent);
            y += lineH;
        }
        if (!lines.empty() || emptyPara) {
            const float blockH = emptyPara ? lineH : std::max(1.0f, y - startY);
            if (para.shading) {
                PageBox box;
                box.rect = wui::Rect{left, startY, colW, blockH};
                box.fill = para.shading;
                current.boxes.push_back(std::move(box));
            }
            if (para.borderWidth > 0 && para.border)
                current.rules.push_back(wui::Rect{left, startY + blockH, colW,
                                                  std::max(1.0f, para.borderWidth)});
        }
        // An empty paragraph occupies a real line. It replaces the usual
        // inter-paragraph gap rather than adding a tiny fraction of it.
        if (emptyPara) y += lineH + para.spaceAfter;
        else if (!fresh) y += para.spaceAfter;
        fresh = false;
    }
    // A document whose only content is empty paragraphs still has one page in
    // Word. A zero-size, fully transparent box marks that page as kept without
    // painting anything.
    if (PageEmpty(current) && pages_.empty() && !blocks_.empty()) {
        PageBox marker;
        marker.rect = wui::Rect{0, 0, 0, 0};
        marker.fill = 0;
        current.boxes.push_back(std::move(marker));
    }
    if (!PageEmpty(current)) pages_.push_back(std::move(current));
    if (notesByPage.size() < pages_.size()) notesByPage.resize(pages_.size());

    // M2: reserve a bottom band for footnotes. Pass over pages bottom-up and
    // place each page's referenced notes at the page bottom. The body flow
    // above used the full page height; to keep notes from covering body text
    // we shrink the page's content by shifting its last lines when needed.
    // A simple, deterministic policy: notes are drawn in a band starting at
    // pageBottom minus the total band height, with a separator rule.
    const float noteLineH = LineHeightFor(bodySize * 0.8f);
    auto noteHeight = [&](int ordinal, bool footnote) -> float {
        const auto& list = footnote ? notes_ : endnotes_;
        for (const auto& note : list)
            if (note.id == ordinal)
                return std::max(1.0f, static_cast<float>(BreakLines(
                    note.chars, availW, 0).size())) * noteLineH + 4.0f;
        return 0.0f;
    };

    const int pageCount = static_cast<int>(pages_.size());
    for (int p = 0; p < pageCount; ++p) {
        FlowPage& page = pages_[static_cast<size_t>(p)];
        std::vector<int> footIds;
        for (int ref : notesByPage[static_cast<size_t>(p)])
            if (ref > 0) footIds.push_back(ref);
        if (!footIds.empty()) {
            float band = 0;
            for (int id : footIds) band += noteHeight(id, true);
            const float maxBand = std::max(40.0f, (pageBottom - marginY) * 0.42f);
            if (band > maxBand) band = maxBand;
            float ny = pageBottom - band;
            if (ny < marginY) ny = marginY;
            page.footnoteRules.push_back(wui::Rect{marginX, ny - 4.0f,
                                                    availW, 1.0f});
            for (int id : footIds) {
                for (const auto& note : notes_) {
                    if (note.id != id) continue;
                    // Render the note's own text with a leading "[id] " label.
                    std::vector<docx::Ch> stream;
                    docx::CharProps labelProps = style_.DefaultChar();
                    labelProps.size = bodySize * 0.8f;
                    labelProps.vertAlign = 1;
                    for (wchar_t c : L"[" + std::to_wstring(id) + L"] ") {
                        docx::Ch cch;
                        cch.ch = c;
                        cch.props = labelProps;
                        stream.push_back(std::move(cch));
                    }
                    for (const auto& src : note.chars) {
                        docx::Ch cch = src;
                        if (cch.props.size > bodySize * 0.8f)
                            cch.props.size = bodySize * 0.8f;
                        stream.push_back(std::move(cch));
                    }
                    ny = EmitFurniture(page.furniture, stream, marginX, ny,
                                       availW, noteLineH, p + 1, pageCount);
                    ++page.footnotesOnPage;
                    break;
                }
            }
        }

        // Footer / header: choose per-page variant, substitute PAGE/NUMPAGES.
        const bool first = p == 0;
        const bool even = (p % 2) == 1;
        const docx::PageFurniture& furn =
            page.section >= 0 && static_cast<size_t>(page.section) < sectionFurniture_.size()
                ? sectionFurniture_[static_cast<size_t>(page.section)] : furniture_;
        const bool firstInSection = p == 0 || pages_[static_cast<size_t>(p - 1)].section != page.section;
        const std::vector<docx::Ch>* header = &furn.header;
        const std::vector<docx::Ch>* footer = &furn.footer;
        if (firstInSection && furn.titlePg && !furn.headerFirst.empty())
            header = &furn.headerFirst;
        else if (even && furn.evenAndOdd && !furn.headerEven.empty())
            header = &furn.headerEven;
        if (firstInSection && furn.titlePg && !furn.footerFirst.empty())
            footer = &furn.footerFirst;
        else if (even && furn.evenAndOdd && !furn.footerEven.empty())
            footer = &furn.footerEven;
        const float furnLineH = LineHeightFor(bodySize * 0.72f);
        if (!header->empty())
            EmitFurniture(page.furniture, *header, marginX,
                          marginY * 0.35f, availW, furnLineH, p + 1, pageCount);
        if (!footer->empty()) {
            const float footerY = std::min(layoutH_ - furnLineH * 0.9f,
                                           pageBottom + marginBottom * 0.2f);
            EmitFurniture(page.furniture, *footer, marginX, footerY, availW,
                          furnLineH, p + 1, pageCount);
        }
    }

    // Endnotes: render at the very end (in the last page's furniture area).
    if (!endnotes_.empty() && !pages_.empty()) {
        FlowPage& last = pages_.back();
        float ny = marginY;
        for (const auto& note : endnotes_) {
            std::vector<docx::Ch> stream;
            docx::CharProps labelProps = style_.DefaultChar();
            labelProps.size = bodySize * 0.78f;
            labelProps.vertAlign = 1;
            for (wchar_t c : L"[" + std::to_wstring(note.id) + L"] ") {
                docx::Ch cch;
                cch.ch = c;
                cch.props = labelProps;
                stream.push_back(std::move(cch));
            }
            for (const auto& src : note.chars) stream.push_back(src);
            ny = EmitFurniture(last.furniture, stream, marginX, ny, availW,
                               LineHeightFor(bodySize * 0.78f),
                               pageCount, pageCount);
        }
    }

    cache_.resize(pages_.size());
    RefreshOutlineTargets();
}

void DocxDocument::RefreshOutlineTargets() {
    std::function<void(const std::shared_ptr<OutlineNode>&)> visit =
        [&](const std::shared_ptr<OutlineNode>& node) {
            if (!node) return;
            const int index = node->chapter;
            if (index >= 0 && index < static_cast<int>(headingPage_.size()))
                node->target = headingPage_[static_cast<size_t>(index)];
            for (const auto& child : node->Children()) visit(child);
        };
    for (const auto& node : outline_) visit(node);
}

void DocxDocument::SetViewport(float w, float h, float) {
    if (w < 80.0f) w = kDefaultViewportW;
    if (h < 80.0f) h = kDefaultViewportH;
    if (std::fabs(w - viewportW_) < 0.5f && std::fabs(h - viewportH_) < 0.5f) return;
    FitToViewport(w, h);
    if (!blocks_.empty()) {
        ScaleParsedContent();
        Repaginate();
    }
}

void DocxDocument::LayoutForPrint() {
    // Twips -> DIP: 1 twip = 1/20 pt, 1 pt = 96/72 DIP. Fitting the paper into
    // its own size makes pageScale_ 1.0, so one page unit is one 96-DPI DIP.
    const float paperW = std::max(1000.0f, pageW_) / 15.0f;
    const float paperH = std::max(1000.0f, pageH_) / 15.0f;
    FitToViewport(paperW, paperH);
    if (!blocks_.empty()) {
        ScaleParsedContent();
        Repaginate();
    }
}

TextAnchor DocxDocument::AnchorAtPage(int page) const {
    TextAnchor anchor;
    if (page < 1 || page > static_cast<int>(pages_.size())) return anchor;
    const FlowPage& flow = pages_[static_cast<size_t>(page - 1)];
    anchor.chapter = 0;
    if (!flow.spans.empty()) {
        anchor.offset = flow.spans.front().index;
        return anchor;
    }
    if (page == 1) {
        anchor.offset = 0;
        return anchor;
    }
    for (size_t i = static_cast<size_t>(page) - 1; i < pages_.size(); ++i) {
        if (!pages_[i].spans.empty()) {
            anchor.offset = pages_[i].spans.front().index;
            return anchor;
        }
    }
    anchor.offset = 0;
    return anchor;
}

int DocxDocument::PageAtAnchor(const TextAnchor& anchor) const {
    if (anchor.chapter < 0 || pages_.empty()) return -1;
    if (anchor.offset <= 0) return 1;
    for (size_t i = 0; i < pages_.size(); ++i) {
        if (pages_[i].spans.empty()) continue;
        const TextSpan& last = pages_[i].spans.back();
        if (last.index + static_cast<int>(last.text.size()) > anchor.offset)
            return static_cast<int>(i) + 1;
    }
    return 1;
}

wui::Size DocxDocument::PageSize(int page, float scale) const {
    if (page < 1 || page > static_cast<int>(pages_.size())) return {};
    return {layoutW_ * scale, layoutH_ * scale};
}

std::shared_ptr<Page> DocxDocument::RenderPage(int page, float, float) {
    if (page < 1 || page > static_cast<int>(pages_.size())) return nullptr;
    if (cache_.size() != pages_.size()) cache_.resize(pages_.size());
    if (cache_[static_cast<size_t>(page - 1)]) return cache_[static_cast<size_t>(page - 1)];
    auto result = std::make_shared<Page>();
    result->flow = true;
    result->w = layoutW_;
    result->h = layoutH_;
    result->spans = pages_[static_cast<size_t>(page - 1)].spans;
    result->images = pages_[static_cast<size_t>(page - 1)].images;
    result->rules = pages_[static_cast<size_t>(page - 1)].rules;
    result->boxes = pages_[static_cast<size_t>(page - 1)].boxes;
    // M2: header/footer/footnotes are painted as spans; separator rules join
    // the page's table rules so DocumentView needs no change.
    const auto& flow = pages_[static_cast<size_t>(page - 1)];
    result->spans.insert(result->spans.end(), flow.furniture.begin(), flow.furniture.end());
    result->rules.insert(result->rules.end(), flow.footnoteRules.begin(), flow.footnoteRules.end());
    cache_[static_cast<size_t>(page - 1)] = result;
    return result;
}

// Reconstructs a measuring glyph from the span's paint data so hit testing and
// quad calculation use exactly the advances used during pagination.
docx::Ch Probe(const TextSpan& span, wchar_t ch) {
    docx::Ch probe;
    probe.ch = ch;
    probe.props.size = span.fontSize;
    probe.props.weight = span.weight;
    probe.props.family = span.family;
    probe.props.italic = span.italic;
    return probe;
}

int DocxDocument::HitTestChar(int page, const wui::Point& pagePoint) {
    if (page < 1 || page > static_cast<int>(pages_.size())) return -1;
    for (const auto& span : pages_[static_cast<size_t>(page - 1)].spans) {
        const wui::Rect r = span.rect;
        if (pagePoint.x < r.x - 3 || pagePoint.x > r.Right() + 3 ||
            pagePoint.y < r.y - 3 || pagePoint.y > r.Bottom() + 3)
            continue;
        float acc = 0;
        const float target = pagePoint.x - r.x;
        for (size_t i = 0; i < span.text.size(); ++i) {
            const float advance = CharAdvance(Probe(span, span.text[i]));
            if (acc + advance * 0.5f > target) return span.index + static_cast<int>(i);
            acc += advance;
        }
        return span.index + static_cast<int>(span.text.size());
    }
    return -1;
}

std::vector<wui::Rect> DocxDocument::QuadsForRange(int page, int start, int end) {
    std::vector<wui::Rect> out;
    if (page < 1 || page > static_cast<int>(pages_.size()) || end <= start) return out;
    for (const auto& span : pages_[static_cast<size_t>(page - 1)].spans) {
        const int a = std::max(span.index, start);
        const int b = std::min(span.index + static_cast<int>(span.text.size()), end);
        if (a >= b) continue;
        auto prefixWidth = [&](int count) {
            float width = 0;
            for (int i = 0; i < count; ++i)
                width += CharAdvance(Probe(span, span.text[static_cast<size_t>(i)]));
            return width;
        };
        out.push_back(wui::Rect{span.rect.x + prefixWidth(a - span.index), span.rect.y,
                                prefixWidth(b - span.index) - prefixWidth(a - span.index),
                                span.rect.h});
    }
    return out;
}

std::wstring DocxDocument::TextForRange(int page, int start, int end) {
    if (page < 1 || page > static_cast<int>(pages_.size())) return {};
    const size_t a = static_cast<size_t>(std::clamp(start, 0, static_cast<int>(text_.size())));
    const size_t b = static_cast<size_t>(std::clamp(end, 0, static_cast<int>(text_.size())));
    return b > a ? text_.substr(a, b - a) : std::wstring();
}

std::vector<SearchHit> DocxDocument::SearchAll(const std::wstring& needle) {
    std::vector<SearchHit> hits;
    if (needle.empty()) return hits;
    std::wstring folded;
    for (wchar_t c : needle) folded.push_back(static_cast<wchar_t>(std::towlower(c)));
    for (size_t page = 1; page <= pages_.size(); ++page) {
        for (const auto& span : pages_[page - 1].spans) {
            std::wstring text;
            for (wchar_t c : span.text) text.push_back(static_cast<wchar_t>(std::towlower(c)));
            for (size_t pos = 0; pos + folded.size() <= text.size();) {
                if (text.compare(pos, folded.size(), folded) == 0) {
                    SearchHit hit;
                    hit.page = static_cast<int>(page);
                    hit.start = span.index + static_cast<int>(pos);
                    hit.end = hit.start + static_cast<int>(folded.size());
                    hits.push_back(hit);
                    pos += folded.size();
                } else {
                    ++pos;
                }
            }
        }
        if (hits.size() >= 2000) break;
    }
    return hits;
}

} // namespace pent
