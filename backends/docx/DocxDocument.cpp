#include "DocxDocument.h"

#include "ImageDecode.h"
#include "Widget.h" // TextSystem

#include <algorithm>
#include <cmath>
#include <cwctype>
#include <functional>
#include <map>

namespace pent {
namespace {

constexpr float kDefaultViewportW = 680.0f;
constexpr float kDefaultViewportH = 960.0f;
constexpr float kLineSpacing = 1.5f;
constexpr float kParagraphGap = 0.35f;

float MeasureText(const std::wstring& text, float size, int weight,
                  const std::wstring& family) {
    if (auto* svc = wui::TextSystem::Get()) return svc->Measure(text, size, weight, family).w;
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

bool PageEmpty(const DocxDocument::FlowPage& page) {
    return page.spans.empty() && page.images.empty() && page.rules.empty();
}

} // namespace

void DocxDocument::Close() {
    path_.clear();
    blocks_.clear();
    headings_.clear();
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
    layoutW_ = kDefaultViewportW;
    layoutH_ = kDefaultViewportH;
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
    style_.Load(package_);
    numbering_.Load(package_);
    const auto resolver = [&](const std::string& id) { return ImageFor(id, error); };
    if (!docx::DocxBody::Parse(package_, style_, numbering_, resolver,
                               blocks_, headings_, text_, error))
        return false;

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
    if (IsCjk(ch.ch) && !ch.props.eastAsia.empty()) return ch.props.eastAsia;
    return ch.props.family;
}

float DocxDocument::CharAdvance(const docx::Ch& ch) const {
    const std::wstring& family = FamilyFor(ch);
    const uint64_t fam = HashFont(family);
    const uint64_t italic = ch.props.italic ? 1ull : 0ull;
    const uint64_t sizeKey = static_cast<uint64_t>(std::lround(ch.props.size * 8.0f)) & 0x1FFFF;
    const uint64_t key = (fam << 44) | (italic << 43) |
                         (static_cast<uint64_t>(ch.props.weight & 0x3FF) << 33) |
                         (static_cast<uint64_t>(static_cast<uint16_t>(ch.ch)) << 17) | sizeKey;
    const auto cached = advanceCache_.find(key);
    if (cached != advanceCache_.end()) return cached->second;
    // DirectWrite trims trailing whitespace from a layout's width; measure the
    // edges of a probe string instead so spaces still consume room on a line.
    float advance = 0;
    if (ch.ch <= L' ') {
        advance = MeasureText(L"| |", ch.props.size, ch.props.weight, family) -
                  MeasureText(L"||", ch.props.size, ch.props.weight, family);
        if (advance <= 0) advance = ch.props.size * 0.28f;
    } else {
        advance = MeasureText(std::wstring(1, ch.ch), ch.props.size, ch.props.weight, family);
    }
    advanceCache_.emplace(key, advance);
    return advance;
}

float DocxDocument::LineHeightFor(float baseSize) const {
    const std::wstring empty;
    return std::max(baseSize * kLineSpacing, TextLineHeight(baseSize, empty));
}

std::vector<DocxDocument::Line> DocxDocument::BreakLines(
    const std::vector<docx::Ch>& chars, float availW, int align) const {
    std::vector<Line> lines;
    if (availW < 40.0f) availW = 40.0f;
    size_t i = 0;
    bool first = true;
    while (i < chars.size()) {
        const float indent = first ? 0.0f : 0.0f; // caller applies first-line indent
        const float limit = availW - indent;
        const size_t start = i;
        float width = 0;
        size_t lastSpace = std::string::npos;
        while (i < chars.size()) {
            if (chars[i].ch == L'\n') break;
            const float advance = CharAdvance(chars[i]);
            if (width + advance > limit && i > start) break;
            if (chars[i].ch == L' ') lastSpace = i;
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
        size_t spaces = 0;
        for (size_t k = start; k < end; ++k)
            if (chars[k].ch == L' ') ++spaces;
        Line line;
        line.begin = start;
        line.end = end;
        line.width = width;
        line.extra = (align == 3 && !hardBreak && i >= chars.size() && spaces > 0)
            ? std::max(0.0f, limit - width) / static_cast<float>(spaces) : 0.0f;
        line.last = hardBreak || i >= chars.size();
        lines.push_back(std::move(line));
        if (hardBreak) ++i;
        first = false;
    }
    return lines;
}

void DocxDocument::Repaginate() {
    pages_.clear();
    cache_.clear();
    advanceCache_.clear();

    const float marginX = std::clamp(layoutW_ * 0.06f, 16.0f, 80.0f);
    const float marginY = std::clamp(layoutH_ * 0.035f, 14.0f, 48.0f);
    const float availW = std::max(80.0f, layoutW_ - 2 * marginX);
    const float pageBottom = std::max(marginY + 80.0f, layoutH_ - marginY);

    std::map<int, std::vector<int>> headingByBlock;
    for (size_t i = 0; i < headings_.size(); ++i)
        headingByBlock[headings_[i].block].push_back(static_cast<int>(i));

    FlowPage current;
    float y = marginY;
    bool fresh = true;
    auto newPage = [&]() {
        if (!PageEmpty(current)) pages_.push_back(current);
        current = FlowPage{};
        y = marginY;
        fresh = true;
    };
    auto emitRuns = [&](const std::vector<docx::Ch>& chars, const Line& line,
                        float x, float lineY, float lineH) {
        size_t i = line.begin;
        while (i < line.end) {
            size_t j = i + 1;
            while (j < line.end && docx::SameStyle(chars[j].props, chars[i].props)) ++j;
            std::wstring text;
            float width = 0;
            for (size_t k = i; k < j; ++k) {
                text.push_back(chars[k].ch);
                width += CharAdvance(chars[k]);
                if (chars[k].ch == L' ') width += line.extra;
            }
            TextSpan span;
            span.index = static_cast<int>(chars[i].index);
            span.text = std::move(text);
            const int align = chars[i].props.vertAlign;
            span.fontSize = chars[i].props.size * (align ? 0.72f : 1.0f);
            span.rect = wui::Rect{x, lineY + (align == 1 ? -span.fontSize * 0.25f :
                                            (align == -1 ? span.fontSize * 0.2f : 0.0f)),
                                  width, lineH};
            span.weight = chars[i].props.weight;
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
        if (block.kind == docx::Block::Image) {
            const auto& bitmap = images_[static_cast<size_t>(block.image)];
            if (!bitmap || !bitmap->Valid()) continue;
            const float natW = static_cast<float>(bitmap->width);
            const float natH = static_cast<float>(bitmap->height);
            float iw = block.imageW > 0 ? block.imageW : natW;
            float ih = block.imageH > 0 ? block.imageH
                                        : (natW > 0 ? natH * (iw / natW) : natH);
            if (iw <= 0 || ih <= 0) continue;
            const float left = marginX + block.para.indLeft;
            const float colW = std::max(40.0f, availW - block.para.indLeft - block.para.indRight);
            float fit = std::min(1.0f, colW / iw);
            const float maxH = pageBottom - marginY;
            if (ih * fit > maxH) fit = maxH / ih;
            const float w = iw * fit;
            const float h = ih * fit;
            if (!PageEmpty(current) && y + h > pageBottom) newPage();
            PageImage image;
            image.rect = wui::Rect{left + (colW - w) * 0.5f, y, w, h};
            image.bitmap = bitmap;
            current.images.push_back(std::move(image));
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
            const float left = marginX + block.para.indLeft;

            std::vector<std::vector<std::vector<Line>>> cellLines;
            for (const auto& row : table.rows) {
                cellLines.push_back({});
                for (const auto& cell : row.cells) {
                    float cellW = 0;
                    for (int c = cell.col; c < cell.col + cell.colSpan && c < cols; ++c)
                        cellW += widths[c];
                    cellW = std::max(20.0f, cellW - cell.padL - cell.padR);
                    float size = docx::kBodySizeDip;
                    for (const auto& ch : cell.chars) size = std::max(size, ch.props.size);
                    cellLines.back().push_back(BreakLines(cell.chars, cellW, 0));
                }
            }
            for (size_t r = 0; r < table.rows.size(); ++r) {
                const docx::Row& row = table.rows[r];
                float rowH = row.cantSplit ? 0.0f : 0.0f;
                for (size_t c = 0; c < row.cells.size(); ++c) {
                    const auto& cell = row.cells[c];
                    float size = docx::kBodySizeDip;
                    for (const auto& ch : cell.chars) size = std::max(size, ch.props.size);
                    rowH = std::max(rowH, static_cast<float>(cellLines[r][c].size()) *
                                          LineHeightFor(size) + cell.padT + cell.padB);
                }
                if (rowH < 12.0f) rowH = 12.0f;
                if (!PageEmpty(current) && y + rowH > pageBottom) newPage();
                const float rowY = y;
                for (size_t c = 0; c < row.cells.size(); ++c) {
                    const auto& cell = row.cells[c];
                    float x = left;
                    for (int k = 0; k < cell.col && k < cols; ++k) x += widths[k];
                    float cellW = 0;
                    for (int k = cell.col; k < cell.col + cell.colSpan && k < cols; ++k)
                        cellW += widths[k];
                    if (cell.fill) {
                        PageBox box;
                        box.rect = wui::Rect{x, rowY, cellW, rowH};
                        box.fill = cell.fill;
                        current.boxes.push_back(std::move(box));
                    }
                    for (int edge = 0; edge < 4; ++edge) {
                        if (!cell.borders[edge]) continue;
                        wui::Rect rule{};
                        const float bw = std::max(1.0f, cell.borderWidth);
                        if (edge == 0) rule = wui::Rect{x, rowY, cellW, bw};
                        if (edge == 1) rule = wui::Rect{x, rowY, bw, rowH};
                        if (edge == 2) rule = wui::Rect{x, rowY + rowH - bw, cellW, bw};
                        if (edge == 3) rule = wui::Rect{x + cellW - bw, rowY, bw, rowH};
                        current.rules.push_back(rule);
                    }
                    float size = docx::kBodySizeDip;
                    for (const auto& ch : cell.chars) size = std::max(size, ch.props.size);
                    const float lineH = LineHeightFor(size);
                    for (size_t l = 0; l < cellLines[r][c].size(); ++l)
                        emitRuns(cell.chars, cellLines[r][c][l], x + cell.padL,
                                 rowY + cell.padT + static_cast<float>(l) * lineH, lineH);
                }
                if (table.borderWidth > 0) {
                    const float bw = std::max(1.0f, table.borderWidth);
                    if (table.borders[0]) current.rules.push_back(
                        wui::Rect{left, rowY, availW, bw});
                    if (table.borders[2]) current.rules.push_back(
                        wui::Rect{left, rowY + rowH - bw, availW, bw});
                    if (table.borders[1]) current.rules.push_back(
                        wui::Rect{left, rowY, bw, rowH});
                    if (table.borders[3]) current.rules.push_back(
                        wui::Rect{left + availW - bw, rowY, bw, rowH});
                    if (table.insideV) {
                        for (const auto& cell : row.cells) {
                            const int boundary = cell.col + cell.colSpan;
                            if (boundary >= cols) continue;
                            float x = left;
                            for (int k = 0; k < boundary && k < cols; ++k) x += widths[k];
                            current.rules.push_back(wui::Rect{x, rowY, bw, rowH});
                        }
                    }
                    if (table.insideH && r + 1 < table.rows.size())
                        current.rules.push_back(wui::Rect{left, rowY + rowH - bw, availW, bw});
                }
                y += rowH;
                fresh = false;
            }
            y += 8.0f;
            continue;
        }

        // Paragraph.
        const docx::ParaProps& para = block.para;
        const float left = marginX + para.indLeft;
        const float colW = std::max(40.0f, availW - para.indLeft - para.indRight);
        const float lineH = LineHeightFor(block.baseSize);
        const float firstIndent = para.indFirst;
        if (!fresh && para.spaceBefore > 0) y += para.spaceBefore;
        const auto lines = BreakLines(block.chars, colW - firstIndent, para.align);
        float totalH = static_cast<float>(lines.size()) * lineH + para.spaceAfter;
        if (para.keepLines && !PageEmpty(current) && y + totalH > pageBottom) {
            newPage();
            y += para.spaceBefore;
        }
        if (para.keepNext && bi + 1 < blocks_.size() &&
            blocks_[bi + 1].kind == docx::Block::Paragraph && !PageEmpty(current)) {
            float nextLines = static_cast<float>(BreakLines(
                blocks_[bi + 1].chars, colW, blocks_[bi + 1].para.align).size());
            if (y + totalH + nextLines * LineHeightFor(blocks_[bi + 1].baseSize) > pageBottom)
                newPage();
        }
        const float startY = y;
        for (size_t li = 0; li < lines.size(); ++li) {
            const Line& line = lines[li];
            if (y + lineH > pageBottom && !PageEmpty(current)) {
                newPage();
                y += para.spaceBefore * 0.5f;
            }
            float x = left + firstIndent;
            const float lineAvail = colW - firstIndent;
            if (para.align == 1) x += std::max(0.0f, (lineAvail - line.width) * 0.5f);
            else if (para.align == 2) x += std::max(0.0f, lineAvail - line.width);
            Line adjusted = line;
            adjusted.extra = (para.align == 3 && !line.last) ? 0.0f : line.extra;
            if (para.align == 3 && !line.last && line.width < lineAvail) {
                size_t spaces = 0;
                for (size_t k = line.begin; k < line.end; ++k)
                    if (block.chars[k].ch == L' ') ++spaces;
                if (spaces) adjusted.extra = (lineAvail - line.width) / static_cast<float>(spaces);
            }
            emitRuns(block.chars, adjusted, x, y, lineH);
            y += lineH;
        }
        if (!lines.empty()) {
            if (para.shading) {
                PageBox box;
                box.rect = wui::Rect{left, startY, colW, std::max(1.0f, y - startY)};
                box.fill = para.shading;
                current.boxes.push_back(std::move(box));
            }
            if (para.borderWidth > 0 && para.border)
                current.rules.push_back(wui::Rect{left, y, colW,
                                                  std::max(1.0f, para.borderWidth)});
        }
        if (!fresh) y += para.spaceAfter + lineH * kParagraphGap;
        fresh = false;
    }
    if (!PageEmpty(current)) pages_.push_back(std::move(current));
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
    if (std::fabs(w - layoutW_) < 0.5f && std::fabs(h - layoutH_) < 0.5f) return;
    layoutW_ = w;
    layoutH_ = h;
    if (!blocks_.empty()) Repaginate();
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
