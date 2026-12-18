// Namespace-agnostic pugixml helpers. OOXML uses prefixes ("w:p", "w:val",
// "r:id") that may be bound to different prefixes in different producers, so
// every lookup compares the local name only.
#pragma once

#include "pugixml.hpp"

#include <cstring>
#include <string>

namespace pent {
namespace docx {

inline std::string XmlLocal(const char* name) {
    if (!name) return {};
    const char* colon = std::strrchr(name, ':');
    return colon ? colon + 1 : name;
}

inline bool NodeIs(const pugi::xml_node& node, const char* local) {
    return node && XmlLocal(node.name()) == local;
}

// First child (direct) with the given local name.
inline pugi::xml_node Child(const pugi::xml_node& node, const char* local) {
    for (pugi::xml_node c = node.first_child(); c; c = c.next_sibling())
        if (NodeIs(c, local)) return c;
    return pugi::xml_node();
}

// Attribute by local name, e.g. Attr(node, "val") matches "w:val".
inline std::string Attr(const pugi::xml_node& node, const char* local,
                        const std::string& fallback = {}) {
    if (!node) return fallback;
    for (pugi::xml_attribute a = node.first_attribute(); a; a = a.next_attribute())
        if (XmlLocal(a.name()) == local) return a.value();
    return fallback;
}

inline bool HasAttr(const pugi::xml_node& node, const char* local) {
    if (!node) return false;
    for (pugi::xml_attribute a = node.first_attribute(); a; a = a.next_attribute())
        if (XmlLocal(a.name()) == local) return true;
    return false;
}

inline int AttrInt(const pugi::xml_node& node, const char* local, int fallback = 0) {
    const std::string s = Attr(node, local);
    if (s.empty()) return fallback;
    try {
        return std::stoi(s);
    } catch (...) {
        return fallback;
    }
}

// OOXML on/off values: absent means true for toggle properties; explicit
// "0"/"false"/"off" means false.
inline bool OnOff(const pugi::xml_node& node, bool absentValue = true) {
    if (!node) return false;
    if (!HasAttr(node, "val")) return absentValue;
    const std::string v = Attr(node, "val");
    return !(v == "0" || v == "false" || v == "off");
}

} // namespace docx
} // namespace pent
