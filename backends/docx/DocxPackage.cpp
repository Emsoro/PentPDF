#include "DocxPackage.h"

#include "ZipArchive.h"

#include <algorithm>
#include <cctype>

namespace pent {
namespace docx {
namespace {

std::string Lower(std::string s) {
    std::transform(s.begin(), s.end(), s.begin(),
                   [](unsigned char c) { return static_cast<char>(std::tolower(c)); });
    return s;
}

bool EndsWith(const std::string& s, const char* tail) {
    const std::string t(tail);
    return s.size() >= t.size() && s.compare(s.size() - t.size(), t.size(), t) == 0;
}

int HexDigit(char c) {
    if (c >= '0' && c <= '9') return c - '0';
    if (c >= 'a' && c <= 'f') return c - 'a' + 10;
    if (c >= 'A' && c <= 'F') return c - 'A' + 10;
    return -1;
}

// A single OOXML part should be far smaller than these budgets. They stop a
// hostile package from spending unbounded time in pugixml or in our DOM walks.
constexpr size_t kMaxXmlBytes = 32ull * 1024 * 1024;
constexpr size_t kMaxXmlNodes = 500000;
constexpr size_t kMaxXmlDepth = 256;

bool XmlWithinLimits(pugi::xml_node root) {
    struct Entry {
        pugi::xml_node node;
        size_t depth;
    };
    std::vector<Entry> stack;
    stack.push_back({root, 1});
    size_t nodes = 0;
    while (!stack.empty()) {
        const Entry cur = stack.back();
        stack.pop_back();
        if (++nodes > kMaxXmlNodes || cur.depth > kMaxXmlDepth) return false;
        for (pugi::xml_node child = cur.node.first_child(); child;
             child = child.next_sibling())
            stack.push_back({child, cur.depth + 1});
    }
    return true;
}

} // namespace

std::string DocxPackage::Resolve(const std::string& baseDir, const std::string& target) {
    std::string s = target;
    const size_t cut = s.find_first_of("#?");
    if (cut != std::string::npos) s.resize(cut);
    std::replace(s.begin(), s.end(), '\\', '/');
    // Percent decoding: relationship targets sometimes escape spaces / Unicode.
    std::string decoded;
    for (size_t i = 0; i < s.size(); ++i) {
        if (s[i] == '%' && i + 2 < s.size()) {
            const int hi = HexDigit(s[i + 1]);
            const int lo = HexDigit(s[i + 2]);
            if (hi >= 0 && lo >= 0) {
                decoded.push_back(static_cast<char>((hi << 4) | lo));
                i += 2;
                continue;
            }
        }
        decoded.push_back(s[i]);
    }
    s = std::move(decoded);

    std::string combined;
    if (!s.empty() && s[0] == '/') {
        combined = s.substr(1);
    } else {
        combined = baseDir + s;
    }
    std::vector<std::string> parts;
    size_t start = 0;
    while (start <= combined.size()) {
        const size_t slash = combined.find('/', start);
        const std::string part = combined.substr(
            start, slash == std::string::npos ? std::string::npos : slash - start);
        if (part.empty() || part == ".") {
            // skip
        } else if (part == "..") {
            if (!parts.empty()) parts.pop_back();
        } else {
            parts.push_back(part);
        }
        if (slash == std::string::npos) break;
        start = slash + 1;
    }
    std::string out;
    for (size_t i = 0; i < parts.size(); ++i) {
        if (i) out += '/';
        out += parts[i];
    }
    return out;
}

std::string DocxPackage::RelPath(const std::string& part) const {
    const size_t slash = part.rfind('/');
    if (slash == std::string::npos) return "_rels/" + part + ".rels";
    return part.substr(0, slash + 1) + "_rels/" + part.substr(slash + 1) + ".rels";
}

bool DocxPackage::Load(const std::wstring& path, std::wstring& error) {
    files_.clear();
    xmlCache_.clear();
    rels_.clear();
    mainPart_ = "word/document.xml";
    xmlTooComplex_ = false;

    // Give a precise message for the two common wrong inputs: a legacy OLE2
    // .doc (or an encrypted OOXML container) and a random non-ZIP file.
    std::vector<uint8_t> head;
    if (!ReadAllBytes(path, head) || head.size() < 8) {
        error = L"Cannot read DOCX file";
        return false;
    }
    const uint8_t ole[8] = {0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1};
    if (std::equal(ole, ole + 8, head.begin())) {
        error = L"This is a legacy .doc or encrypted document; only .docx is supported";
        return false;
    }
    if (head[0] != 'P' || head[1] != 'K') {
        error = L"Not a DOCX archive (invalid ZIP signature)";
        return false;
    }
    if (!ReadZip(path, files_, error)) return false;
    if (!files_.count(mainPart_)) {
        // Honour the package root relationship when the main part is not at the
        // conventional location.
        const auto& rootRels = Relationships("");
        for (const auto& rel : rootRels) {
            if (EndsWith(rel.type, "/officeDocument") && !rel.external) {
                mainPart_ = rel.target;
                break;
            }
        }
    }
    if (!files_.count(mainPart_) || !Xml(mainPart_)) {
        error = L"DOCX has no readable main document part";
        return false;
    }
    return true;
}

const std::string* DocxPackage::Bytes(const std::string& part) const {
    const auto it = files_.find(part);
    return it == files_.end() ? nullptr : &it->second;
}

pugi::xml_node DocxPackage::Xml(const std::string& part) {
    if (part.empty()) return pugi::xml_node();
    auto it = xmlCache_.find(part);
    if (it != xmlCache_.end()) return it->second->first_child();
    const auto bytes = Bytes(part);
    if (!bytes) return pugi::xml_node();
    if (bytes->size() > kMaxXmlBytes) {
        xmlTooComplex_ = true;
        return pugi::xml_node();
    }
    auto doc = std::make_unique<pugi::xml_document>();
    // parse_default deliberately excludes parse_ecl (external entities), so a
    // malicious DOCTYPE cannot pull in outside files.
    // parse_default drops whitespace-only text nodes, which silently removes
    // runs such as <w:t xml:space="preserve">\t</w:t> in headers and
    // <w:t> </w:t> between words. Keep them: the body/style code decides what
    // whitespace is meaningful.
    const pugi::xml_parse_result result = doc->load_buffer(
        bytes->data(), bytes->size(),
        pugi::parse_default | pugi::parse_ws_pcdata, pugi::encoding_auto);
    if (!result) return pugi::xml_node();
    pugi::xml_node root = doc->first_child();
    if (!root || !XmlWithinLimits(root)) {
        xmlTooComplex_ = true;
        return pugi::xml_node();
    }
    xmlCache_[part] = std::move(doc);
    return root;
}

const std::vector<Relationship>& DocxPackage::Relationships(const std::string& sourcePart) {
    auto cached = rels_.find(sourcePart);
    if (cached != rels_.end()) return cached->second;
    std::vector<Relationship>& out = rels_[sourcePart];
    const std::string relPart = RelPath(sourcePart);
    const pugi::xml_node root = Xml(relPart);
    if (!root) return out;
    const std::string baseDir = sourcePart.empty() ? std::string()
        : sourcePart.substr(0, sourcePart.rfind('/') + 1);
    for (pugi::xml_node node = root.first_child(); node; node = node.next_sibling()) {
        if (!NodeIs(node, "Relationship")) continue;
        Relationship rel;
        rel.id = Attr(node, "Id");
        rel.type = Attr(node, "Type");
        rel.external = Lower(Attr(node, "TargetMode")) == "external";
        const std::string target = Attr(node, "Target");
        rel.target = rel.external ? target : Resolve(baseDir, target);
        if (!rel.id.empty()) out.push_back(std::move(rel));
    }
    return out;
}

const Relationship* DocxPackage::FindByType(const std::string& sourcePart,
                                            const char* typeTail) {
    for (const auto& rel : Relationships(sourcePart))
        if (EndsWith(rel.type, typeTail)) return &rel;
    return nullptr;
}

std::string DocxPackage::TargetOf(const std::string& sourcePart, const std::string& id) {
    if (id.empty()) return {};
    for (const auto& rel : Relationships(sourcePart))
        if (rel.id == id) return rel.target;
    return {};
}

std::string DocxPackage::StylesPart() {
    if (const auto* rel = FindByType(mainPart_, "/styles")) return rel->target;
    if (Has("word/styles.xml")) return "word/styles.xml";
    return {};
}

std::string DocxPackage::NumberingPart() {
    if (const auto* rel = FindByType(mainPart_, "/numbering")) return rel->target;
    if (Has("word/numbering.xml")) return "word/numbering.xml";
    return {};
}

std::string DocxPackage::ThemePart() {
    if (const auto* rel = FindByType(mainPart_, "/theme")) return rel->target;
    if (Has("word/theme/theme1.xml")) return "word/theme/theme1.xml";
    return {};
}

std::string DocxPackage::SettingsPart() {
    if (const auto* rel = FindByType(mainPart_, "/settings")) return rel->target;
    if (Has("word/settings.xml")) return "word/settings.xml";
    return {};
}

std::string DocxPackage::FontTablePart() {
    if (const auto* rel = FindByType(mainPart_, "/fontTable")) return rel->target;
    if (Has("word/fontTable.xml")) return "word/fontTable.xml";
    return {};
}

std::vector<std::string> DocxPackage::HeaderParts() {
    std::vector<std::string> out;
    for (const auto& rel : Relationships(mainPart_))
        if (EndsWith(rel.type, "/header") && !rel.external) out.push_back(rel.target);
    return out;
}

std::vector<std::string> DocxPackage::FooterParts() {
    std::vector<std::string> out;
    for (const auto& rel : Relationships(mainPart_))
        if (EndsWith(rel.type, "/footer") && !rel.external) out.push_back(rel.target);
    return out;
}

std::string DocxPackage::FootnotesPart() {
    if (const auto* rel = FindByType(mainPart_, "/footnotes")) return rel->target;
    if (Has("word/footnotes.xml")) return "word/footnotes.xml";
    return {};
}

std::string DocxPackage::EndnotesPart() {
    if (const auto* rel = FindByType(mainPart_, "/endnotes")) return rel->target;
    if (Has("word/endnotes.xml")) return "word/endnotes.xml";
    return {};
}

} // namespace docx
} // namespace pent
