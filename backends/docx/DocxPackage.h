// OPC package reader for .docx: reads ZIP parts, parses the relationship graph
// and exposes the few parts the renderer needs. Missing optional parts are
// tolerated (a minimal docx with only document.xml still opens).
#pragma once

#include "DocxXml.h"

#include <map>
#include <memory>
#include <string>
#include <vector>

namespace pent {
namespace docx {

struct Relationship {
    std::string id;
    std::string type;   // full Type URI, or its trailing segment
    std::string target; // resolved part path (or an external URL)
    bool external = false;
};

class DocxPackage {
public:
    bool Load(const std::wstring& path, std::wstring& error);

    const std::map<std::string, std::string>& Files() const { return files_; }
    bool Has(const std::string& part) const { return files_.count(part) != 0; }
    const std::string* Bytes(const std::string& part) const;

    // Root element of a part; an empty node when the part is missing/corrupt.
    pugi::xml_node Xml(const std::string& part);
    pugi::xml_node MainDocument() { return Xml(mainPart_); }
    const std::string& MainPart() const { return mainPart_; }
    // Set when any part exceeded the XML size / node / depth budget.
    bool XmlTooComplex() const { return xmlTooComplex_; }

    // Relationships declared by a source part ("" means the package root).
    const std::vector<Relationship>& Relationships(const std::string& sourcePart);
    // First relationship of a source part whose Type ends with `typeTail`.
    const Relationship* FindByType(const std::string& sourcePart, const char* typeTail);
    // Resolves r:id / r:embed in a source part to a package part path.
    std::string TargetOf(const std::string& sourcePart, const std::string& id);

    // Part paths for the standard document parts, resolved through rels.
    std::string StylesPart();
    std::string NumberingPart();
    std::string ThemePart();
    std::string SettingsPart();
    std::string FontTablePart();
    std::vector<std::string> HeaderParts();
    std::vector<std::string> FooterParts();
    std::string FootnotesPart();
    std::string EndnotesPart();

private:
    std::string RelPath(const std::string& part) const;
    static std::string Resolve(const std::string& baseDir, const std::string& target);

    std::map<std::string, std::string> files_;
    std::map<std::string, std::unique_ptr<pugi::xml_document>> xmlCache_;
    std::map<std::string, std::vector<Relationship>> rels_;
    std::string mainPart_ = "word/document.xml";
    bool xmlTooComplex_ = false;
};

} // namespace docx
} // namespace pent
