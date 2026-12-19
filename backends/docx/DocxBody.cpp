#include "DocxBody.h"

#include "ImageDecode.h"
#include "Widget.h" // wui::Utf8ToWide

#include <algorithm>
#include <cctype>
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
    std::vector<NoteDef>& notes;
    std::vector<NoteDef>& endnotes;
    int noteCounter = 0;
    int endnoteCounter = 0;
};

// Applies character-case transforms at parse time: TextSpan carries the final
// glyphs only, so allCaps/smallCaps must be baked into the Ch stream here.
void AppendText(ParseContext& ctx, std::vector<Ch>& out, const std::wstring& s,
                const CharProps& props, int noteRef = 0) {
    if (props.hidden) return;
    CharProps baked = props;
    std::wstring glyphs = s;
    if (baked.caps == 1) {
        for (wchar_t& c : glyphs) c = static_cast<wchar_t>(std::towupper(c));
    } else if (baked.caps == -1) {
        for (wchar_t& c : glyphs) c = static_cast<wchar_t>(std::towupper(c));
        baked.size *= 0.78f;  // small caps: uppercase字形，缩小字号
    }
    for (wchar_t ch : glyphs) {
        Ch c;
        c.ch = ch;
        c.props = baked;
        c.index = ctx.text.size();
        c.noteRef = noteRef;
        ctx.text.push_back(ch);
        out.push_back(std::move(c));
    }
}

struct Segment {
    enum Kind { Text, Image, PageBreak } kind = Text;
    std::vector<Ch> chars;
    int image = -1;
    float w = 0, h = 0;
};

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
                } else if (pn == "tab" || pn == "ptab" || pn == "cr") {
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
                } else if (pn == "AlternateContent") {
                    // Word puts text boxes in mc:AlternateContent inside a run.
                    // Walk the modern mc:Choice branch so the text becomes part
                    // of the accessible layer instead of being dropped with
                    // the drawing XML.
                    const pugi::xml_node choice = Child(part, "Choice");
                    CollectInline(ctx, choice ? choice : part, props, segs, depth + 1);
                } else if (pn == "footnoteReference" || pn == "endnoteReference") {
                    CharProps sup = props;
                    sup.size *= 0.72f;
                    sup.vertAlign = 1;
                    const int id = AttrInt(part, "id", 0);
                    const bool footnote = pn == "footnoteReference";
                    if (footnote) ++ctx.noteCounter; else ++ctx.endnoteCounter;
                    // noteRef carries the note id; sign distinguishes footnotes
                    // from endnotes. The inline marker stays "[id]" as in M1.
                    AppendText(ctx, textSegment(), L"[" + std::to_wstring(id) + L"]",
                               sup, footnote ? id : -id);
                } else if (pn == "drawing") {
                    const pugi::xml_node blip = FindDescendant(part, "blip");
                    if (!blip) continue;
                    const std::string embed = Attr(blip, "embed", Attr(blip, "link"));
                    const int index = embed.empty() ? -1 : ctx.images(embed);
                    const pugi::xml_node extent = FindDescendant(part, "extent");
                    Segment image;
                    image.kind = Segment::Image;
                    // -1 means an external or missing image. The layout pass
                    // reserves a placeholder box instead of dropping the run.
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
            // WordprocessingML does not colour a hyperlink by itself: its runs
            // carry the Hyperlink style (or direct formatting) when Word wants
            // blue/underline. Forcing it here turned TOC entries blue while
            // Word shows them in the TOC style.
            CollectInline(ctx, child, inherited, segs, depth + 1);
        } else if (name == "AlternateContent") {
            // Word text boxes live inside mc:Choice/wps:wsp/wps:txbx. Prefer
            // the modern branch so the same text is not counted twice from
            // mc:Fallback.
            const pugi::xml_node choice = Child(child, "Choice");
            CollectInline(ctx, choice ? choice : child, inherited, segs, depth + 1);
        } else if (name == "drawing" || name == "anchor" || name == "inline" ||
                   name == "graphic" || name == "graphicData" ||
                   name == "wsp" || name == "txbx") {
            // DrawingML wraps the shape several levels deep. Recurse through
            // the structural containers; visible text is emitted only when a
            // w:txbxContent/w:p is reached.
            CollectInline(ctx, child, inherited, segs, depth + 1);
        } else if (name == "txbxContent") {
            bool first = true;
            for (pugi::xml_node boxP = child.first_child(); boxP;
                 boxP = boxP.next_sibling()) {
                if (XmlLocal(boxP.name()) != "p") continue;
                if (!first) AppendText(ctx, textSegment(), L"\n", inherited);
                CollectInline(ctx, boxP, inherited, segs, depth + 1);
                first = false;
            }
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
                      ParaProps& para, float& baseSize, int& level, bool& sectionBreak,
                      bool& sectionContinuous) {
    if (!p) return false;
    const pugi::xml_node pPr = Child(p, "pPr");
    const pugi::xml_node pStyle = pPr ? Child(pPr, "pStyle") : pugi::xml_node();
    const std::string styleId = pStyle ? Attr(pStyle, "val") : std::string();
    ParaProps resolved = ctx.style.DefaultPara();
    CharProps charProps = ctx.style.DefaultChar();
    ctx.style.ResolveParagraph(styleId, resolved, charProps);
    ctx.style.ApplyPPr(pPr, resolved, charProps);
    para = resolved;
    // Tab stops are stored relative to the text column's left edge in the XML,
    // while line layout measures from the paragraph's indented text start.
    // Shift them by the left indent so a right tab at the margin stays at the
    // margin for indented paragraphs (TOC levels 2..5).
    for (auto& tab : para.tabs) tab.pos = std::max(0.0f, tab.pos - para.indLeft);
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
    sectionContinuous = false;
    if (pPr) {
        const pugi::xml_node sectPr = Child(pPr, "sectPr");
        const pugi::xml_node type = sectPr ? Child(sectPr, "type") : pugi::xml_node();
        const std::string v = type ? Attr(type, "val") : std::string();
        // Omitted type means nextPage in WordprocessingML. Treating it as
        // continuous dropped the cover/TOC section break in documents where
        // the section type is the default.
        sectionBreak = sectPr != nullptr;
        sectionContinuous = sectPr && v == "continuous";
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

// ---------------------------------------------------------------------------
// M2: page furniture (headers / footers) and notes (footnotes / endnotes).
// Both are parsed from their own package parts into Ch streams; fields are
// baked as Ch with props.field = 1 (PAGE) / 2 (NUMPAGES) and substituted by the
// layout pass once the page count is known.
// ---------------------------------------------------------------------------

int FieldKind(const std::string& instr) {
    std::string upper;
    for (char c : instr) upper.push_back(static_cast<char>(std::toupper(static_cast<unsigned char>(c))));
    if (upper.find("NUMPAGES") != std::string::npos) return 2;
    if (upper.find("PAGE") != std::string::npos) return 1;
    return 0;
}

int FieldKind(const std::wstring& instr) {
    std::wstring upper;
    for (wchar_t c : instr) upper.push_back(static_cast<wchar_t>(std::towupper(c)));
    if (upper.find(L"NUMPAGES") != std::wstring::npos) return 2;
    if (upper.find(L"PAGE") != std::wstring::npos) return 1;
    return 0;
}

// Collects runs from a header/footer/note part. `ctx.text` is intentionally
// left untouched: furniture text lives outside the document's offset space.
void CollectFurnitureRuns(ParseContext& ctx, pugi::xml_node node,
                          const CharProps& inherited, std::vector<Ch>& out,
                          std::wstring* sink, int depth = 0) {
    if (!node || depth > 32) return;
    bool inField = false;
    bool fieldEmitted = false;
    bool skipResult = false;
    std::string fieldInstr;
    auto emitFieldMarker = [&](int field, const CharProps& props) {
        if (!field) return;
        CharProps fp = props;
        fp.field = field;
        Ch c;
        c.ch = L'1';
        c.props = fp;
        out.push_back(std::move(c));
        if (sink) sink->push_back(L'1');
    };
    for (pugi::xml_node child = node.first_child(); child; child = child.next_sibling()) {
        const std::string name = XmlLocal(child.name());
        if (name == "r" || name == "smartTag" || name == "ins") {
            CharProps props = inherited;
            const pugi::xml_node rPr = Child(child, "rPr");
            const pugi::xml_node rStyle = rPr ? Child(rPr, "rStyle") : pugi::xml_node();
            if (rStyle) ctx.style.ResolveCharacter(Attr(rStyle, "val"), props);
            ctx.style.ApplyRPr(rPr, props);
            for (pugi::xml_node part = child.first_child(); part; part = part.next_sibling()) {
                const std::string pn = XmlLocal(part.name());
                if (pn == "t") {
                    // A complex field caches its last computed value in a w:t
                    // between fldChar separate/end. The layout substitutes the
                    // real page number, so keep only the field marker.
                    if (skipResult) continue;
                    const std::wstring s = NodeText(part);
                    for (wchar_t ch : s) {
                        Ch c;
                        c.ch = ch;
                        c.props = props;
                        c.index = sink ? sink->size() : 0;
                        if (sink) sink->push_back(ch);
                        out.push_back(std::move(c));
                    }
                } else if (pn == "fldSimple") {
                    emitFieldMarker(FieldKind(Attr(part, "instr")), props);
                } else if (pn == "fldChar") {
                    const std::string type = Attr(part, "fldCharType");
                    if (type == "begin") {
                        inField = true;
                        fieldEmitted = false;
                        skipResult = false;
                        fieldInstr.clear();
                    } else if (type == "separate") {
                        if (inField && !fieldEmitted) {
                            emitFieldMarker(FieldKind(fieldInstr), props);
                            fieldEmitted = true;
                            skipResult = true;
                        }
                    } else if (type == "end") {
                        inField = false;
                        skipResult = false;
                        fieldInstr.clear();
                    }
                } else if (pn == "instrText") {
                    if (inField) fieldInstr += part.text().get();
                } else if (pn == "tab") {
                    Ch c;
                    c.ch = L'\t';
                    c.props = props;
                    out.push_back(std::move(c));
                    if (sink) sink->push_back(L'\t');
                }
            }
        } else if (name == "hyperlink" || name == "sdt") {
            const pugi::xml_node content = name == "sdt" ? Child(child, "sdtContent") : child;
            CollectFurnitureRuns(ctx, content ? content : child, inherited, out, sink, depth + 1);
        }
    }
}

std::vector<Ch> ParseFurniturePart(ParseContext& ctx, const std::string& part,
                                   std::wstring& sink) {
    std::vector<Ch> out;
    if (part.empty()) return out;
    const pugi::xml_node root = ctx.package.Xml(part);
    if (!root) return out;
    for (pugi::xml_node p = root.first_child(); p; p = p.next_sibling()) {
        if (!NodeIs(p, "p")) continue;
        if (!out.empty()) {
            Ch nl;
            nl.ch = L'\n';
            out.push_back(std::move(nl));
            sink.push_back(L'\n');
        }
        // Paragraph style contributes to header/footer text appearance.
        CharProps props = ctx.style.DefaultChar();
        ParaProps para = ctx.style.DefaultPara();
        const pugi::xml_node pPr = Child(p, "pPr");
        const pugi::xml_node pStyle = pPr ? Child(pPr, "pStyle") : pugi::xml_node();
        if (pStyle) ctx.style.ResolveParagraph(Attr(pStyle, "val"), para, props);
        ctx.style.ApplyPPr(pPr, para, props);
        CollectFurnitureRuns(ctx, p, props, out, &sink);
    }
    return out;
}

void ParseNotes(ParseContext& ctx, const std::string& part, bool endnotes) {
    if (part.empty()) return;
    const pugi::xml_node root = ctx.package.Xml(part);
    if (!root) return;
    std::vector<NoteDef>& target = endnotes ? ctx.endnotes : ctx.notes;
    for (pugi::xml_node node = root.first_child(); node; node = node.next_sibling()) {
        const std::string name = XmlLocal(node.name());
        const char* wanted = endnotes ? "endnote" : "footnote";
        if (name != wanted) continue;
        const int id = AttrInt(node, "id", -1);
        if (id <= 0) continue;  // separators / continuation notices
        NoteDef note;
        note.id = id;
        std::wstring sink;
        for (pugi::xml_node p = node.first_child(); p; p = p.next_sibling()) {
            if (!NodeIs(p, "p")) continue;
            if (!note.chars.empty()) {
                Ch nl;
                nl.ch = L'\n';
                note.chars.push_back(std::move(nl));
                sink.push_back(L'\n');
            }
            CharProps props = ctx.style.DefaultChar();
            ParaProps para = ctx.style.DefaultPara();
                const pugi::xml_node pPr = Child(p, "pPr");
            const pugi::xml_node pStyle = pPr ? Child(pPr, "pStyle") : pugi::xml_node();
            if (pStyle) ctx.style.ResolveParagraph(Attr(pStyle, "val"), para, props);
            ctx.style.ApplyPPr(pPr, para, props);
            CollectFurnitureRuns(ctx, p, props, note.chars, &sink);
        }
        target.push_back(std::move(note));
    }
}

void CollectSectionNodes(pugi::xml_node node, std::vector<pugi::xml_node>& out) {
    for (pugi::xml_node child = node.first_child(); child; child = child.next_sibling()) {
        if (NodeIs(child, "sectPr")) {
            out.push_back(child);
            continue;
        }
        CollectSectionNodes(child, out);
    }
}

void ParseFurnitureFrom(ParseContext& ctx, pugi::xml_node sectPr, bool evenAndOdd,
                        PageFurniture& out) {
    out = PageFurniture{};
    out.evenAndOdd = evenAndOdd;
    if (!sectPr) return;
    out.titlePg = static_cast<bool>(Child(sectPr, "titlePg"));
    if (const pugi::xml_node pgMar = Child(sectPr, "pgMar")) {
        out.pageMarginL = TwipsToDip(std::max(0, AttrInt(pgMar, "left", 1440)));
        out.pageMarginR = TwipsToDip(std::max(0, AttrInt(pgMar, "right", 1440)));
        out.pageMarginT = TwipsToDip(std::max(0, AttrInt(pgMar, "top", 1440)));
        out.pageMarginB = TwipsToDip(std::max(0, AttrInt(pgMar, "bottom", 1440)));
    }
    std::wstring sink;
    for (pugi::xml_node ref = sectPr.first_child(); ref; ref = ref.next_sibling()) {
        const std::string kind = XmlLocal(ref.name());
        if (kind != "headerReference" && kind != "footerReference") continue;
        const std::string type = Attr(ref, "type", "default");
        const std::string part = ctx.package.TargetOf(ctx.package.MainPart(), Attr(ref, "id"));
        if (part.empty()) continue;
        std::vector<Ch>* slot = nullptr;
        if (kind == "headerReference") {
            if (type == "first") slot = &out.headerFirst;
            else if (type == "even") slot = &out.headerEven;
            else slot = &out.header;
        } else {
            if (type == "first") slot = &out.footerFirst;
            else if (type == "even") slot = &out.footerEven;
            else slot = &out.footer;
        }
        *slot = ParseFurniturePart(ctx, part, sink);
    }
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
                const pugi::xml_node vAlign = Child(tcPr, "vAlign");
                if (vAlign) {
                    const std::string v = Attr(vAlign, "val");
                    if (v == "center") cell.vAlign = 1;
                    else if (v == "bottom") cell.vAlign = 2;
                }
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
                bool sectionContinuous = false;
                if (!CollectParagraph(ctx, child, segs, para, baseSize, level, sectionBreak,
                                      sectionContinuous))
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
            bool sectionContinuous = false;
            CollectParagraph(ctx, node, segs, para, baseSize, level, sectionBreak,
                             sectionContinuous);
            if (segs.empty()) {
                // Word still gives an empty paragraph one full line of height.
                // A section-break paragraph is represented by the page break
                // below, so it must not contribute an extra blank line.
                if (sectionBreak) {
                    Block sb;
                    sb.kind = Block::SectionBreak;
                    sb.continuous = sectionContinuous;
                    blocks.push_back(std::move(sb));
                } else {
                    blocks.push_back(ParagraphBlock({}, para, baseSize));
                }
                continue;
            }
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
                Block sb;
                sb.kind = Block::SectionBreak;
                sb.continuous = sectionContinuous;
                blocks.push_back(std::move(sb));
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
                     std::wstring& fullText, std::vector<NoteDef>& notes,
                     std::vector<NoteDef>& endnotes, PageFurniture& furniture,
                     std::vector<PageFurniture>& sectionFurniture,
                     std::wstring& error) {
    blocks.clear();
    headings.clear();
    fullText.clear();
    notes.clear();
    endnotes.clear();
    furniture = PageFurniture{};
    sectionFurniture.clear();
    const pugi::xml_node root = package.MainDocument();
    const pugi::xml_node body = Child(root, "body");
    if (!body) {
        error = L"DOCX document has no body";
        return false;
    }
    ParseContext ctx{package, style, numbering, imageResolver, fullText, notes, endnotes};
    ParseContainer(ctx, body, blocks, headings);
    ParseNotes(ctx, package.FootnotesPart(), false);
    ParseNotes(ctx, package.EndnotesPart(), true);
    bool evenAndOdd = false;
    const std::string settingsPart = package.SettingsPart();
    if (!settingsPart.empty()) {
        const pugi::xml_node settings = package.Xml(settingsPart);
        if (settings && Child(settings, "evenAndOddHeaders")) evenAndOdd = true;
    }
    std::vector<pugi::xml_node> sectionNodes;
    CollectSectionNodes(body, sectionNodes);
    for (pugi::xml_node sectPr : sectionNodes) {
        PageFurniture section;
        ParseFurnitureFrom(ctx, sectPr, evenAndOdd, section);
        sectionFurniture.push_back(std::move(section));
    }
    if (!sectionFurniture.empty()) furniture = sectionFurniture.back();
    return true;
}

} // namespace docx
} // namespace pent
