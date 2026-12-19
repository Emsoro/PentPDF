// DOCX body compiler: document.xml -> a flat list of blocks (paragraphs,
// pictures, tables, page breaks) plus the canonical document text that all
// character offsets refer to.
#pragma once

#include "DocxModel.h"
#include "DocxNumbering.h"
#include "DocxPackage.h"
#include "DocxStyle.h"

#include <functional>
#include <string>
#include <vector>

namespace pent {
namespace docx {

struct HeadingInfo {
    int block = -1;        // index into the produced block list
    int level = 1;         // 1..6
    std::wstring title;
};

class DocxBody {
public:
    // `imageResolver` maps a relationship id in the main document part to an
    // index in DocxDocument's decoded image list (-1 when unavailable).
    static bool Parse(DocxPackage& package, const DocxStyle& style,
                      const DocxNumbering& numbering,
                      const std::function<int(const std::string&)>& imageResolver,
                      std::vector<Block>& blocks, std::vector<HeadingInfo>& headings,
                      std::wstring& fullText, std::vector<NoteDef>& notes,
                      std::vector<NoteDef>& endnotes, PageFurniture& furniture,
                      std::vector<PageFurniture>& sectionFurniture,
                      std::wstring& error);
};

} // namespace docx
} // namespace pent
