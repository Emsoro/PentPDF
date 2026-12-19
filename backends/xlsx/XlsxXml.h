// Namespace-agnostic OOXML helpers plus a small pull tokenizer. Workbook /
// styles / sharedStrings are small and use pugixml DOM; a worksheet can be
// hundreds of megabytes, so it is walked with the tokenizer below without ever
// building a DOM.
#pragma once

#include "pugixml.hpp"

#include <cstring>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

namespace pent {
namespace xlsx {

inline std::string XmlLocal(const char* name) {
    if (!name) return {};
    const char* colon = std::strrchr(name, ':');
    return colon ? colon + 1 : name;
}

inline bool NodeIs(const pugi::xml_node& node, const char* local) {
    return node && XmlLocal(node.name()) == local;
}

inline pugi::xml_node Child(const pugi::xml_node& node, const char* local) {
    for (pugi::xml_node c = node.first_child(); c; c = c.next_sibling())
        if (NodeIs(c, local)) return c;
    return pugi::xml_node();
}

inline std::string Attr(const pugi::xml_node& node, const char* local,
                        const std::string& fallback = {}) {
    if (!node) return fallback;
    for (pugi::xml_attribute a = node.first_attribute(); a; a = a.next_attribute())
        if (XmlLocal(a.name()) == local) return a.value();
    return fallback;
}

inline int AttrInt(const pugi::xml_node& node, const char* local, int fallback = 0) {
    const std::string s = Attr(node, local);
    if (s.empty()) return fallback;
    try { return std::stoi(s); } catch (...) { return fallback; }
}

bool OnOff(const pugi::xml_node& node, bool absentValue = true);

// Decodes the five XML entities plus numeric character references into UTF-8.
std::string XmlDecode(std::string_view raw);

// A minimal forward-only XML tokenizer. It yields Start / End / Empty / Text
// events and exposes attributes by local name. Comments, processing
// instructions and CDATA are skipped; CDATA content is emitted as Text.
class FastXml {
public:
    enum class Type { None, Start, End, Empty, Text };

    explicit FastXml(std::string_view data) : data_(data) {}

    bool Next();
    Type type() const { return type_; }
    const std::string& name() const { return name_; }
    const std::string& value() const { return value_; }
    int depth() const { return depth_; }
    // Byte offsets of the current token inside the input. For an End token,
    // tokenEnd() is just past the closing '>'; elementStart() therefore gives
    // the full [start, end) range of an element when the Start and End events
    // are paired by the caller.
    size_t tokenBegin() const { return tokenBegin_; }
    size_t tokenEnd() const { return tokenEnd_; }

    size_t attrCount() const { return attrs_.size(); }
    bool attr(size_t i, std::string& name, std::string& value) const;
    std::string attr(const std::string& local, const std::string& fallback = {}) const;
    int attrInt(const std::string& local, int fallback = 0) const;

private:
    void SkipMisc();
    void ParseTag();

    std::string_view data_;
    size_t pos_ = 0;
    size_t tokenBegin_ = 0;
    size_t tokenEnd_ = 0;
    Type type_ = Type::None;
    std::string name_;
    std::string value_;
    std::vector<std::pair<std::string, std::string>> attrs_;
    std::vector<std::string> stack_;
    int depth_ = 0;
};

} // namespace xlsx
} // namespace pent
