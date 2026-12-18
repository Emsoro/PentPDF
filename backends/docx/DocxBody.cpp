#include "DocxBody.h"

#include "ImageDecode.h"
#include "Widget.h" // wui::Utf8ToWide

#include <algorithm>
#include <cmath>
#include <cwctype>
#include <map>
#include <vector>

namespace pent {
namespace docx {
namespace {

// EMU per DIP = 914400/96 = 9525. The 1.125 factor keeps picture proportions
// in step with the 11pt -> 16.5 DIP reading scale used for text.
constexpr float kEmuToDip = 1.125f / 9525.0f;

uint32_t ParseColor(const std::string& hex, uint32_t fallback) {
    if (hex.size() != 6) return fallback;
    uint32_t value = 0;
    for (char c : hex) {
        int digit = 0;
        if (c >= '0' && c <= '9') digit = c - '0';
        else if (c >= 'a' && c <= 'f') digit = c - 'a' + 10;
        else if (c >= 'A' && c <= 'F') digit = c - 'A' + 10;
        else return fallback;
        value = (value << 4) | static_cast<uint32_t>(digit);
    }
    return 0xFF000000u | value;
}

struct ParseContext {
    DocxPackage& package;
    const DocxStyle& style;
    const DocxNumbering& numbering;
    const std::function<int(const std::string&)>& images;
    std::wstring& text;
};

struct Segment {
    enum Kind { Text, Image, PageBreak } kind = Text;
    std::vector<Ch> chars;
    int image = -1;
    float w = 0, h = 0;
};

void AppendText(ParseContext& ctx, std::vector<Ch>& out, const std::wstring& s,
                const CharProps& props) {
    if (props.hidden) return;
    for (wchar_t ch : s) {
        Ch c;
        c.ch = ch;
        c.props = props;
        c.index = ctx.text.size();
        ctx.text.push_back(ch);
        out.push_back(std::move(c));
    }
}

pugi::xml_node FindDescendant(pugi::xml_node node, const char* local, int depth = 0) {
    if (!node || depth > 32) return pugi::xml_node();
    for (pugi::xml_node c = node.first_child(); c; c = c.next_sibling()) {
        if (NodeIs(c, local)) return c;
        if (pugi::xml_node found = FindDescendant(c, local, depth + 1)) return found;
    }
    return pugi::xml_node();
}

std::wstring NodeText(pugi::xml_node node) {
    if (!node) return {};
    std::wstring out;
    // w:t may use xml:space="preserve"; pugixml keeps all text as-is, including
    // leading/trailing spaces, so no special case is needed here.
    out = wui::Utf8ToWide(node.text().get());
    for (pugi::xml_node c = node.first_child(); c; c = c.next_sibling()) {
        if (NodeIs(c, "t")) out += wui::Utf8ToWide(c.text().get());
    }
    return out;
}

// Walks inline content in document order. Paragraphs, hyperlinks, content
// controls and tracked insertions are transparent; deletions and field
// instructions are skipped. Pictures and page breaks become their own segments
// so their position relative to the text is preserved.
void CollectInline(ParseContext& ctx, pugi::xml_node node, const CharProps& inherited,
                   std::vector<Segment>& segs, int depth = 0) {
    if (!node || depth > 32) return;
    auto textSegment = [&]() -> std::vector<Ch>& {
        if (segs.empty() || segs.back().kind != Segment::Text)
            segs.push_back(Segment{});
        return segs.back().chars;
    };
    for (pugi::xml_node child = node.first_child(); child; child = child.next_sibling()) {
        const std::string name = XmlLocal(child.name());
        if (name == "r" || name == "smartTag") {
            CharProps props = inherited;
            const pugi::xml_node rPr = Child(child, "rPr");
            const pugi::xml_node rStyle = rPr ? Child(rPr, "rStyle") : pugi::xml_node();
            if (rStyle) ctx.style.ResolveCharacter(Attr(rStyle, "val"), props);
            ctx.style.ApplyRPr(rPr, props);
            for (pugi::xml_node part = child.first_child(); part; part = part.next_sibling()) {
                const std::string pn = XmlLocal(part.name());
                if (pn == "t") {
                    AppendText(ctx, textSegment(), NodeText(part), props);
                } else if (pn == "tab" || pn == "cr") {
                    AppendText(ctx, textSegment(), L"\t", props);
                } else if (pn == "br") {
                    const std::string type = Attr(part, "type");
                    if (type == "page") {
                        segs.push_back(Segment{});
                        segs.back().kind = Segment::PageBreak;
                    } else {
                        AppendText(ctx, textSegment(), L"\n", props);
                    }
                } else if (pn == "noBreakHyphen") {
                    AppendText(ctx, textSegment(), L"-", props);
                } else if (pn == "softHyphen" || pn == "instrText" || pn == "fldChar") {
                    // Field codes and soft hyphens are not displayed.
                } else if (pn == "sym") {
                    const std::string hex = Attr(part, "char");
                    if (hex.size() >= 4) {
                        try {
                            const unsigned cp = std::stoul(hex, nullptr, 16);
                            if (cp <= 0xFFFF)
                                AppendText(ctx, textSegment(),
                                           std::wstring(1, static_cast<wchar_t>(cp)), props);
                        } catch (...) {}
                    }
                } else if (pn == "footnoteReference" || pn == "endnoteReference") {
                    CharProps sup = props;
                    sup.size *= 0.72f;
                    sup.vertAlign = 1;
                    AppendText(ctx, textSegment(),
                               L"[" + std::to_wstring(AttrInt(part, "id", 0)) + L"]", sup);
                } else if (pn == "drawing") {
                    const pugi::xml_node blip = FindDescendant(part, "blip");
                    if (!blip) continue;
                    const std::string embed = Attr(blip, "embed", Attr(blip, "link"));
                    const int index = ctx.images(embed);
                    if (index < 0) continue;
                    const pugi::xml_node extent = FindDescendant(part, "extent");
                    Segment image;
                    image.kind = Segment::Image;
                    image.image = index;
                    if (extent) {
                        image.w = static_cast<float>(AttrInt(extent, "cx", 0)) * kEmuToDip;
                        image.h = static_cast<float>(AttrInt(extent, "cy", 0)) * kEmuToDip;
                    }
                    segs.push_back(std::move(image));
                }
                // w:pict / VML is deliberately ignored in M1.
            }
        } else if (name == "hyperlink") {
            CharProps props = inherited;
            props.color = 0xFF0563C1;
            props.underline = true;
            CollectInline(ctx, child, props, segs, depth + 1);
        } else if (name == "sdt") {
            const pugi::xml_node content = Child(child, "sdtContent");
            CollectInline(ctx, content ? content : child, inherited, segs, depth + 1);
        } else if (name == "ins" || name == "fldSimple" || name == "customXml") {
            CollectInline(ctx, child, inherited, segs, depth + 1);
        }
        // w:del, w:bookmark*, w:commentRange*, w:proofErr are skipped.
    }
}

float SegmentBaseSize(const std::vector<Segment>& segs) {
    float size = kBodySizeDip;
    for (const auto& seg : segs)
        for (const auto& ch : seg.chars) size = std::max(size, ch.props.size);
    return size;
}

std::wstring SegmentsTitle(const std::vector<Segment>& segs) {
    std::wstring title;
    for (const auto& seg : segs)
        for (const auto& ch : seg.chars)
            if (!std::iswspace(ch.ch)) title.push_back(ch.ch);
    return title;
}

// Resolves pPr (including pStyle and numbering) and collects the paragraph's
// inline content. `level` is the 0-based outline level, or -1.
bool CollectParagraph(ParseContext& ctx, pugi::xml_node p, std::vector<Segment>& segs,
                      ParaProps& para, float& baseSize, int& level, bool& sectionBreak) {
    if (!p) return false;
    const pugi::xml_node pPr = Child(p, "pPr");
    const pugi::xml_node pStyle = pPr ? Child(pPr, "pStyle") : pugi::xml_node();
    const std::string styleId = pStyle ? Attr(pStyle, "val") : std::string();
    ParaProps resolved = ctx.style.DefaultPara();
    CharProps charProps = ctx.style.DefaultChar();
    ctx.style.ResolveParagraph(styleId, resolved, charProps);
    ctx.style.ApplyPPr(pPr, resolved, charProps);
    para = resolved;
    level = -1;

    for (int i = 1; i <= 6; ++i) {
        if (!styleId.empty() && styleId == ctx.style.HeadingStyle(i)) level = i - 1;
    }
    const int styleOutline = ctx.style.OutlineLevel(styleId);
    if (styleOutline >= 0 && styleOutline <= 5) level = styleOutline;
    if (pPr) {
        const pugi::xml_node outline = Child(pPr, "outlineLvl");
        if (outline) level = std::clamp(AttrInt(outline, "val", 0), 0, 5);
    }

    sectionBreak = false;
    if (pPr) {
        const pugi::xml_node sectPr = Child(pPr, "sectPr");
        const pugi::xml_node type = sectPr ? Child(sectPr, "type") : pugi::xml_node();
        const std::string v = type ? Attr(type, "val") : std::string();
        sectionBreak = !v.empty() && v != "continuous";
    }

    if (para.numbering) {
        float numLeft = 0, numHanging = 0;
        std::wstring marker = ctx.numbering.Marker(para.numId, para.level,
                                                    numLeft, numHanging);
        para.indLeft += numLeft;
        para.indFirst -= numHanging;
        if (!marker.empty()) {
            marker += L'\t';
            if (segs.empty() || segs.back().kind != Segment::Text) segs.push_back(Segment{});
            AppendText(ctx, segs.back().chars, marker, charProps);
        }
    }
    CollectInline(ctx, p, charProps, segs);
    baseSize = SegmentBaseSize(segs);
    return !segs.empty();
}

Block ParagraphBlock(const std::vector<Ch>& chars, const ParaProps& para, float baseSize) {
    Block block;
    block.kind = Block::Paragraph;
    block.chars = chars;
    block.para = para;
    block.baseSize = baseSize;
    return block;
}

void FlushText(std::vector<Ch>& pending, const ParaProps& para, float baseSize,
               std::vector<Block>& blocks) {
    if (pending.empty()) return;
    blocks.push_back(ParagraphBlock(pending, para, baseSize));
    pending.clear();
}

void ParseTable(ParseContext& ctx, pugi::xml_node tbl, std::vector<Block>& blocks) {
    Block block;
    block.kind = Block::TableBlock;
    Table& table = block.table;

    const pugi::xml_node tblPr = Child(tbl, "tblPr");
    if (tblPr) {
        const pugi::xml_node tblStyle = Child(tblPr, "tblStyle");
        if (tblStyle)
            ctx.style.TableStyle(Attr(tblStyle, "val"), table.borders, table.insideH,
                                 table.insideV, table.borderWidth, table.fill);
        const pugi::xml_node borders = Child(tblPr, "tblBorders");
        if (borders) {
            auto read = [&](const char* edge, int slot) {
                const pugi::xml_node e = Child(borders, edge);
                if (!e) return;
                const std::string val = Attr(e, "val");
                if (val == "nil" || val == "none") return;
                table.borders[slot] = ParseColor(Attr(e, "color"), 0xFF6B7280);
                table.borderWidth = std::max(table.borderWidth,
                                             AttrInt(e, "sz", 4) * 0.1875f);
            };
            read("top", 0); read("left", 1); read("bottom", 2); read("right", 3);
            const pugi::xml_node inside = Child(borders, "insideH");
            if (inside && Attr(inside, "val") != "nil")
                table.insideH = ParseColor(Attr(inside, "color"), 0xFF6B7280);
            const pugi::xml_node vertical = Child(borders, "insideV");
            if (vertical && Attr(vertical, "val") != "nil")
                table.insideV = ParseColor(Attr(vertical, "color"), 0xFF6B7280);
        }
        const pugi::xml_node shd = Child(tblPr, "shd");
        if (shd) table.fill = ParseColor(Attr(shd, "fill"), 0);
    }
    const pugi::xml_node grid = Child(tbl, "tblGrid");
    if (grid) {
        for (pugi::xml_node col = grid.first_child(); col; col = col.next_sibling()) {
            if (!NodeIs(col, "gridCol")) continue;
            table.colWidths.push_back(TwipsToDip(AttrInt(col, "w", 1440)));
        }
    }

    std::map<int, std::pair<int, size_t>> vMerge; // column -> (row, cell index)
    for (pugi::xml_node tr = tbl.first_child(); tr; tr = tr.next_sibling()) {
        if (!NodeIs(tr, "tr")) continue;
        Row row;
        const pugi::xml_node trPr = Child(tr, "trPr");
        if (trPr) {
            row.cantSplit = static_cast<bool>(Child(trPr, "cantSplit"));
            row.header = static_cast<bool>(Child(trPr, "tblHeader"));
        }
        int column = 0;
        const int rowIndex = static_cast<int>(table.rows.size());
        for (pugi::xml_node tc = tr.first_child(); tc; tc = tc.next_sibling()) {
            if (!NodeIs(tc, "tc")) continue;
            const pugi::xml_node tcPr = Child(tc, "tcPr");
            Cell cell;
            cell.col = column;
            if (tcPr) {
                const pugi::xml_node tcW = Child(tcPr, "tcW");
                if (tcW) {
                    const int width = AttrInt(tcW, "w", 0);
                    const std::string type = Attr(tcW, "type", "dxa");
                    if (type == "pct" && width > 0 && column < static_cast<int>(table.colWidths.size()))
                        cell.width = table.colWidths[column] * width / 100.0f;
                    else
                        cell.width = TwipsToDip(width);
                }
                const pugi::xml_node span = Child(tcPr, "gridSpan");
                if (span) cell.colSpan = std::clamp(AttrInt(span, "val", 1), 1, 64);
                const pugi::xml_node merge = Child(tcPr, "vMerge");
                if (merge) {
                    const std::string val = Attr(merge, "val", "continue");
                    if (val == "restart") {
                        vMerge[column] = {rowIndex, row.cells.size()};
                    } else if (val == "continue") {
                        auto it = vMerge.find(column);
                        if (it != vMerge.end() && it->second.first == rowIndex - 1 &&
                            it->second.second < table.rows[it->second.first].cells.size())
                            ++table.rows[it->second.first].cells[it->second.second].rowSpan;
                        column += cell.colSpan;
                        continue; // vertically merged continuation is drawn by its start cell
                    }
                }
                const pugi::xml_node shd = Child(tcPr, "shd");
                if (shd) cell.fill = ParseColor(Attr(shd, "fill"), 0);
                const pugi::xml_node borders = Child(tcPr, "tcBorders");
                if (borders) {
                    auto read = [&](const char* edge, int slot) {
                        const pugi::xml_node e = Child(borders, edge);
                        if (!e || Attr(e, "val") == "nil") return;
                        cell.borders[slot] = ParseColor(Attr(e, "color"), 0xFF6B7280);
                        cell.borderWidth = std::max(cell.borderWidth,
                                                    AttrInt(e, "sz", 4) * 0.1875f);
                    };
                    read("top", 0); read("left", 1); read("bottom", 2); read("right", 3);
                }
                const pugi::xml_node mar = Child(tcPr, "tcMar");
                if (mar) {
                    auto read = [&](const char* edge, float& out) {
                        const pugi::xml_node e = Child(mar, edge);
                        if (e) out = TwipsToDip(AttrInt(e, "w", 0));
                    };
                    read("left", cell.padL); read("right", cell.padR);
                    read("top", cell.padT); read("bottom", cell.padB);
                }
            }
            if (cell.width <= 0) {
                float width = 0;
                for (int c = column; c < column + cell.colSpan &&
                                     c < static_cast<int>(table.colWidths.size()); ++c)
                    width += table.colWidths[c];
                cell.width = width;
            }
            bool first = true;
            for (pugi::xml_node child = tc.first_child(); child; child = child.next_sibling()) {
                if (!NodeIs(child, "p")) continue;
                std::vector<Segment> segs;
                ParaProps para;
                float baseSize = kBodySizeDip;
                int level = -1;
                bool sectionBreak = false;
                if (!CollectParagraph(ctx, child, segs, para, baseSize, level, sectionBreak))
                    continue;
                if (!first) {
                    Ch nl;
                    nl.ch = L'\n';
                    nl.index = ctx.text.size();
                    ctx.text.push_back(L'\n');
                    cell.chars.push_back(std::move(nl));
                }
                first = false;
                for (const auto& seg : segs)
                    cell.chars.insert(cell.chars.end(), seg.chars.begin(), seg.chars.end());
            }
            row.cells.push_back(std::move(cell));
            column += row.cells.back().colSpan;
        }
        table.rows.push_back(std::move(row));
    }

    float total = 0;
    for (float w : table.colWidths) total += w;
    if (total <= 0 && !table.colWidths.empty())
        std::fill(table.colWidths.begin(), table.colWidths.end(), 120.0f);
    if (!table.rows.empty()) blocks.push_back(std::move(block));
}

void ParseContainer(ParseContext& ctx, pugi::xml_node container,
                    std::vector<Block>& blocks, std::vector<HeadingInfo>& headings) {
    for (pugi::xml_node node = container.first_child(); node; node = node.next_sibling()) {
        const std::string name = XmlLocal(node.name());
        if (name == "p") {
            std::vector<Segment> segs;
            ParaProps para;
            float baseSize = kBodySizeDip;
            int level = -1;
            bool sectionBreak = false;
            if (!CollectParagraph(ctx, node, segs, para, baseSize, level, sectionBreak))
                continue;
            const int blockIndex = static_cast<int>(blocks.size());
            std::vector<Ch> pending;
            for (const auto& seg : segs) {
                if (seg.kind == Segment::Text) {
                    pending.insert(pending.end(), seg.chars.begin(), seg.chars.end());
                } else if (seg.kind == Segment::Image) {
                    FlushText(pending, para, baseSize, blocks);
                    Block imageBlock;
                    imageBlock.kind = Block::Image;
                    imageBlock.image = seg.image;
                    imageBlock.imageW = seg.w;
                    imageBlock.imageH = seg.h;
                    imageBlock.para = para;
                    blocks.push_back(std::move(imageBlock));
                } else if (seg.kind == Segment::PageBreak) {
                    FlushText(pending, para, baseSize, blocks);
                    Block pb;
                    pb.kind = Block::PageBreak;
                    blocks.push_back(std::move(pb));
                }
            }
            FlushText(pending, para, baseSize, blocks);
            if (sectionBreak) {
                Block pb;
                pb.kind = Block::PageBreak;
                blocks.push_back(std::move(pb));
            }
            if (level >= 0) {
                HeadingInfo info;
                info.block = blockIndex;
                info.level = level + 1;
                info.title = SegmentsTitle(segs);
                if (!info.title.empty()) headings.push_back(std::move(info));
            }
        } else if (name == "tbl") {
            ParseTable(ctx, node, blocks);
        } else if (name == "sdt") {
            const pugi::xml_node content = Child(node, "sdtContent");
            if (content) ParseContainer(ctx, content, blocks, headings);
        }
    }
}

} // namespace

bool DocxBody::Parse(DocxPackage& package, const DocxStyle& style,
                     const DocxNumbering& numbering,
                     const std::function<int(const std::string&)>& imageResolver,
                     std::vector<Block>& blocks, std::vector<HeadingInfo>& headings,
                     std::wstring& fullText, std::wstring& error) {
    blocks.clear();
    headings.clear();
    fullText.clear();
    const pugi::xml_node root = package.MainDocument();
    const pugi::xml_node body = Child(root, "body");
    if (!body) {
        error = L"DOCX document has no body";
        return false;
    }
    ParseContext ctx{package, style, numbering, imageResolver, fullText};
    ParseContainer(ctx, body, blocks, headings);
    return true;
}

} // namespace docx
} // namespace pent
