#include "XlsxPackage.h"

#include <windows.h>

#include <algorithm>
#include <cctype>

namespace pent {
namespace xlsx {
namespace {

constexpr size_t kMaxXmlBytes = 64ull * 1024 * 1024;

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

} // namespace

std::string XlsxPackage::Resolve(const std::string& part, const std::string& target) const {
    std::string s = target.substr(0, target.find_first_of("#?"));
    std::replace(s.begin(), s.end(), '\\', '/');
    std::string decoded;
    for (size_t i = 0; i < s.size(); ++i) {
        if (s[i] == '%' && i + 2 < s.size()) {
            const int hi = HexDigit(s[i + 1]), lo = HexDigit(s[i + 2]);
            if (hi >= 0 && lo >= 0) {
                decoded.push_back(static_cast<char>((hi << 4) | lo));
                i += 2;
                continue;
            }
        }
        decoded.push_back(s[i]);
    }
    s = std::move(decoded);

    if (!s.empty() && s[0] == '/') return s.substr(1);
    const size_t slash = part.rfind('/');
    std::string base = slash == std::string::npos ? std::string() : part.substr(0, slash + 1);
    std::string combined = base + s;
    std::vector<std::string> pieces;
    size_t start = 0;
    while (start <= combined.size()) {
        const size_t cut = combined.find('/', start);
        const std::string piece = combined.substr(start, cut == std::string::npos ? std::string::npos : cut - start);
        if (piece.empty() || piece == ".") { /* skip */ }
        else if (piece == "..") { if (!pieces.empty()) pieces.pop_back(); }
        else pieces.push_back(piece);
        if (cut == std::string::npos) break;
        start = cut + 1;
    }
    std::string out;
    for (size_t i = 0; i < pieces.size(); ++i) {
        if (i) out += '/';
        out += pieces[i];
    }
    return out;
}

std::string XlsxPackage::TargetOf(const std::string& sourcePart, const std::string& id) const {
    auto it = rels_.find(sourcePart);
    if (it == rels_.end()) return {};
    auto jt = it->second.find(id);
    return jt == it->second.end() ? std::string() : jt->second;
}

pugi::xml_node XlsxPackage::Xml(const std::string& part) {
    if (part.empty()) return pugi::xml_node();
    auto it = xmlCache_.find(part);
    if (it != xmlCache_.end()) return it->second->first_child();
    std::string bytes;
    std::wstring error;
    if (!zip_.Read(part, bytes, error) || bytes.size() > kMaxXmlBytes) {
        xmlTooBig_ = true;
        return pugi::xml_node();
    }
    auto doc = std::make_unique<pugi::xml_document>();
    const auto result = doc->load_buffer(bytes.data(), bytes.size(),
                                         pugi::parse_default, pugi::encoding_auto);
    if (!result) return pugi::xml_node();
    pugi::xml_node root = doc->first_child();
    xmlCache_[part] = std::move(doc);
    return root;
}

bool XlsxPackage::Load(const std::wstring& path, std::wstring& error) {
    Close();

    std::vector<uint8_t> head;
    if (!ReadAllBytes(path, head) || head.size() < 8) {
        error = L"Cannot read XLSX file";
        return false;
    }
    const uint8_t ole[8] = {0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1};
    if (std::equal(ole, ole + 8, head.begin())) {
        error = L"This is a legacy .xls or encrypted workbook; only .xlsx is supported";
        return false;
    }
    if (head[0] != 'P' || head[1] != 'K') {
        error = L"Not an XLSX archive (invalid ZIP signature)";
        return false;
    }
    if (!zip_.Open(path, error)) return false;

    // Root relationships -> resolve the workbook part when it is not conventional.
    pugi::xml_node rootRels = Xml("_rels/.rels");
    for (pugi::xml_node rel = rootRels.first_child(); rel; rel = rel.next_sibling()) {
        if (!NodeIs(rel, "Relationship")) continue;
        const std::string type = Attr(rel, "Type");
        if (EndsWith(type, "/officeDocument")) {
            const std::string target = Attr(rel, "Target");
            if (!target.empty()) workbookPart_ = Resolve("", target);
            break;
        }
    }
    if (!zip_.Has(workbookPart_) || !Xml(workbookPart_)) {
        if (zip_.Has("xl/workbook.xml") && Xml("xl/workbook.xml")) workbookPart_ = "xl/workbook.xml";
        else { error = L"XLSX has no readable workbook part"; return false; }
    }

    // Relationship map for the workbook part.
    const std::string relPart = [&] {
        const size_t slash = workbookPart_.rfind('/');
        return slash == std::string::npos ? "_rels/" + workbookPart_ + ".rels"
            : workbookPart_.substr(0, slash + 1) + "_rels/" + workbookPart_.substr(slash + 1) + ".rels";
    }();
    pugi::xml_node wbRels = Xml(relPart);
    auto& map = rels_[workbookPart_];
    for (pugi::xml_node rel = wbRels.first_child(); rel; rel = rel.next_sibling()) {
        if (!NodeIs(rel, "Relationship")) continue;
        const std::string id = Attr(rel, "Id");
        const std::string target = Attr(rel, "Target");
        if (id.empty()) continue;
        const bool external = Lower(Attr(rel, "TargetMode")) == "external";
        map[id] = external ? target : Resolve(workbookPart_, target);
    }

    pugi::xml_node wb = Xml(workbookPart_);
    pugi::xml_node pr = Child(wb, "workbookPr");
    date1904_ = pr && (Attr(pr, "date1904") == "1" || Attr(pr, "date1904") == "true");

    pugi::xml_node sheetsNode = Child(wb, "sheets");
    for (pugi::xml_node node = sheetsNode.first_child(); node; node = node.next_sibling()) {
        if (!NodeIs(node, "sheet")) continue;
        SheetInfo s;
        // Sheet names are UTF-8 in the XML; convert to wide for the outline.
        const std::string name = Attr(node, "name");
        // UTF-8 -> UTF-16 (Windows, CP_UTF8).
        if (!name.empty()) {
            const int n = MultiByteToWideChar(65001, 0, name.c_str(), static_cast<int>(name.size()), nullptr, 0);
            if (n > 0) {
                s.name.resize(static_cast<size_t>(n));
                MultiByteToWideChar(65001, 0, name.c_str(), static_cast<int>(name.size()), s.name.data(), n);
            }
        }
        s.relId = Attr(node, "id"); // r:id -> local name "id"
        s.sheetId = AttrInt(node, "sheetId");
        const std::string state = Attr(node, "state");
        s.state = state == "hidden" ? 1 : (state == "veryHidden" ? 2 : 0);
        const std::string target = TargetOf(workbookPart_, s.relId);
        s.part = zip_.Has(target) ? target : Resolve(workbookPart_, "worksheets/sheet" + std::to_string(sheets_.size() + 1) + ".xml");
        sheets_.push_back(std::move(s));
    }
    if (sheets_.empty()) { error = L"XLSX workbook declares no sheets"; return false; }
    return true;
}

void XlsxPackage::Close() {
    xmlCache_.clear();
    rels_.clear();
    sheets_.clear();
    sharedStrings_.clear();
    sharedStringsLoaded_ = false;
    workbookPart_ = "xl/workbook.xml";
    date1904_ = false;
}

const std::vector<std::string>& XlsxPackage::SharedStrings() {
    if (sharedStringsLoaded_) return sharedStrings_;
    sharedStringsLoaded_ = true;
    const std::string part = SharedStringsPart();
    if (part.empty() || !zip_.Has(part)) return sharedStrings_;

    // Walk sharedStrings.xml with the streaming tokenizer instead of caching a
    // pugixml DOM. Large workbooks can have a very large string table; keeping
    // one compact UTF-8 copy is much cheaper than a node per run element.
    std::string xml;
    std::wstring error;
    if (!zip_.Read(part, xml, error)) return sharedStrings_;
    FastXml x(xml);
    bool inItem = false;
    std::string current;
    while (x.Next()) {
        const auto type = x.type();
        const std::string& name = x.name();
        if (type == FastXml::Type::Text) {
            if (inItem) current += x.value();
            continue;
        }
        if (type == FastXml::Type::End) {
            if (name == "si" && inItem) {
                sharedStrings_.push_back(std::move(current));
                current.clear();
                inItem = false;
            }
            continue;
        }
        if (name == "si") {
            if (type == FastXml::Type::Empty) {
                sharedStrings_.emplace_back();
            } else {
                inItem = true;
                current.clear();
            }
        }
    }
    return sharedStrings_;
}

std::string XlsxPackage::StylesPart() const {
    if (const auto it = rels_.find(workbookPart_); it != rels_.end()) {
        for (const auto& kv : it->second)
            if (EndsWith(kv.second, "styles.xml")) return kv.second;
    }
    return "xl/styles.xml";
}

std::string XlsxPackage::SharedStringsPart() const {
    if (const auto it = rels_.find(workbookPart_); it != rels_.end()) {
        for (const auto& kv : it->second)
            if (EndsWith(kv.second, "sharedStrings.xml")) return kv.second;
    }
    return "xl/sharedStrings.xml";
}

std::string XlsxPackage::ThemePart() const {
    const std::string relsPart = "xl/_rels/" + workbookPart_.substr(workbookPart_.rfind('/') + 1) + ".rels";
    auto it = rels_.find(workbookPart_);
    if (it != rels_.end()) {
        for (const auto& kv : it->second)
            if (EndsWith(kv.second, "theme1.xml")) return kv.second;
    }
    (void)relsPart;
    return "xl/theme/theme1.xml";
}

} // namespace xlsx
} // namespace pent
