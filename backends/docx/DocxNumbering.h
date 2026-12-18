// DOCX list numbering: numId -> abstractNum -> lvl, with per-numId counters.
// The produced marker is injected into the text flow as an ordinary run, so
// selection / search / annotation offsets stay contiguous with the paragraph.
#pragma once

#include "DocxModel.h"
#include "DocxPackage.h"

#include <map>
#include <string>
#include <vector>

namespace pent {
namespace docx {

class DocxNumbering {
public:
    void Load(DocxPackage& package);

    // Advances the counter at `level` (resetting deeper levels) and returns the
    // formatted marker. `left`/`hanging` receive the level's indent in DIPs, to
    // be added to the paragraph's own indentation.
    std::wstring Marker(int numId, int level, float& left, float& hanging) const;

private:
    struct Level {
        int start = 1;
        std::string numFmt = "decimal";
        std::wstring lvlText;
        float left = 0;
        float hanging = 0;
    };
    struct Abstract {
        std::map<int, Level> levels;
    };

    std::map<int, Abstract> abstracts_;
    std::map<int, int> numToAbstract_;
    std::map<int, std::map<int, int>> overrides_;
    mutable std::map<int, std::vector<int>> counters_;
};

} // namespace docx
} // namespace pent
