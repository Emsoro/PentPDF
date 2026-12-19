#include "XlsxXml.h"

#include <algorithm>
#include <cctype>
#include <cstdlib>

namespace pent {
namespace xlsx {

bool OnOff(const pugi::xml_node& node, bool absentValue) {
    if (!node) return false;
    const std::string v = Attr(node, "val");
    if (v.empty()) return absentValue;
    return !(v == "0" || v == "false" || v == "off");
}

namespace {

void AppendUtf8(std::string& out, unsigned int cp) {
    if (cp <= 0x7F) {
        out.push_back(static_cast<char>(cp));
    } else if (cp <= 0x7FF) {
        out.push_back(static_cast<char>(0xC0 | (cp >> 6)));
        out.push_back(static_cast<char>(0x80 | (cp & 0x3F)));
    } else if (cp <= 0xFFFF) {
        out.push_back(static_cast<char>(0xE0 | (cp >> 12)));
        out.push_back(static_cast<char>(0x80 | ((cp >> 6) & 0x3F)));
        out.push_back(static_cast<char>(0x80 | (cp & 0x3F)));
    } else {
        out.push_back(static_cast<char>(0xF0 | (cp >> 18)));
        out.push_back(static_cast<char>(0x80 | ((cp >> 12) & 0x3F)));
        out.push_back(static_cast<char>(0x80 | ((cp >> 6) & 0x3F)));
        out.push_back(static_cast<char>(0x80 | (cp & 0x3F)));
    }
}

} // namespace

std::string XmlDecode(std::string_view raw) {
    std::string out;
    out.reserve(raw.size());
    for (size_t i = 0; i < raw.size(); ++i) {
        if (raw[i] != '&') { out.push_back(raw[i]); continue; }
        const size_t semi = raw.find(';', i + 1);
        if (semi == std::string::npos || semi - i > 12) { out.push_back(raw[i]); continue; }
        const std::string ent(raw.substr(i + 1, semi - i - 1));
        if (ent == "amp") out.push_back('&');
        else if (ent == "lt") out.push_back('<');
        else if (ent == "gt") out.push_back('>');
        else if (ent == "quot") out.push_back('"');
        else if (ent == "apos") out.push_back('\'');
        else if (ent.size() > 1 && ent[0] == '#') {
            unsigned int cp = 0;
            try {
                if (ent[1] == 'x' || ent[1] == 'X')
                    cp = static_cast<unsigned int>(std::strtoul(ent.c_str() + 2, nullptr, 16));
                else
                    cp = static_cast<unsigned int>(std::strtoul(ent.c_str() + 1, nullptr, 10));
            } catch (...) { cp = 0; }
            if (cp) AppendUtf8(out, cp);
        } else {
            out.append(raw, i, semi - i + 1);
        }
        i = semi;
    }
    return out;
}

void FastXml::SkipMisc() {
    // Called with data_[pos_] == '<'. Skips comments, PI, DOCTYPE and CDATA;
    // CDATA's body is appended to value_ and emitted as Text by the caller.
    const std::string_view d = data_;
    if (d.compare(pos_, 4, "<!--") == 0) {
        const size_t end = d.find("-->", pos_ + 4);
        pos_ = end == std::string::npos ? d.size() : end + 3;
    } else if (d.compare(pos_, 9, "<![CDATA[") == 0) {
        const size_t end = d.find("]]>", pos_ + 9);
        const size_t len = end == std::string::npos ? d.size() - pos_ - 9 : end - pos_ - 9;
        value_.assign(d.data() + pos_ + 9, len);
        pos_ = end == std::string::npos ? d.size() : end + 3;
    } else if (d.compare(pos_, 2, "<?") == 0) {
        const size_t end = d.find("?>", pos_ + 2);
        pos_ = end == std::string::npos ? d.size() : end + 2;
    } else if (d.compare(pos_, 2, "<!") == 0) {
        // DOCTYPE (possibly with an internal subset): walk brackets/quotes.
        size_t i = pos_ + 2;
        int brackets = 0;
        char quote = 0;
        for (; i < d.size(); ++i) {
            const char c = d[i];
            if (quote) { if (c == quote) quote = 0; continue; }
            if (c == '\'' || c == '"') { quote = c; continue; }
            if (c == '[') ++brackets;
            else if (c == ']') --brackets;
            else if (c == '>' && brackets <= 0) { ++i; break; }
        }
        pos_ = i;
    } else {
        ++pos_;
    }
}

void FastXml::ParseTag() {
    const std::string_view d = data_;
    // pos_ at '<'.
    bool closing = false;
    size_t i = pos_ + 1;
    if (i < d.size() && d[i] == '/') { closing = true; ++i; }
    while (i < d.size() && std::isspace(static_cast<unsigned char>(d[i]))) ++i;

    const size_t nameStart = i;
    while (i < d.size()) {
        const char c = d[i];
        if (std::isspace(static_cast<unsigned char>(c)) || c == '>' || c == '/') break;
        ++i;
    }
    name_ = XmlLocal(std::string(d.substr(nameStart, i - nameStart)).c_str());
    attrs_.clear();
    value_.clear();

    bool selfClosing = false;
    while (i < d.size()) {
        while (i < d.size() && std::isspace(static_cast<unsigned char>(d[i]))) ++i;
        if (i >= d.size()) break;
        if (d[i] == '>') { ++i; break; }
        if (d[i] == '/') { selfClosing = true; ++i; if (i < d.size() && d[i] == '>') ++i; break; }
        const size_t aStart = i;
        while (i < d.size() && d[i] != '=' &&
               !std::isspace(static_cast<unsigned char>(d[i])) && d[i] != '>' && d[i] != '/') ++i;
        const std::string aName = XmlLocal(std::string(d.substr(aStart, i - aStart)).c_str());
        while (i < d.size() && std::isspace(static_cast<unsigned char>(d[i]))) ++i;
        std::string aValue;
        if (i < d.size() && d[i] == '=') {
            ++i;
            while (i < d.size() && std::isspace(static_cast<unsigned char>(d[i]))) ++i;
            if (i < d.size() && (d[i] == '\'' || d[i] == '"')) {
                const char quote = d[i++];
                const size_t vStart = i;
                while (i < d.size() && d[i] != quote) ++i;
                aValue = XmlDecode(d.substr(vStart, i - vStart));
                if (i < d.size()) ++i;
            } else {
                const size_t vStart = i;
                while (i < d.size() && !std::isspace(static_cast<unsigned char>(d[i])) && d[i] != '>') ++i;
                aValue = XmlDecode(d.substr(vStart, i - vStart));
            }
        }
        if (!aName.empty()) attrs_.emplace_back(aName, std::move(aValue));
    }
    pos_ = i;

    if (closing) {
        type_ = Type::End;
        if (!stack_.empty()) stack_.pop_back();
        depth_ = static_cast<int>(stack_.size());
    } else if (selfClosing) {
        type_ = Type::Empty;
        depth_ = static_cast<int>(stack_.size()) + 1;
    } else {
        type_ = Type::Start;
        stack_.push_back(name_);
        depth_ = static_cast<int>(stack_.size());
    }
}

bool FastXml::Next() {
    type_ = Type::None;
    name_.clear();
    value_.clear();
    attrs_.clear();
    tokenBegin_ = pos_;
    if (pos_ >= data_.size()) { tokenEnd_ = pos_; return false; }

    if (data_[pos_] == '<') {
        const std::string_view d = data_;
        if (d.compare(pos_, 9, "<![CDATA[") == 0 ||
            d.compare(pos_, 4, "<!--") == 0 ||
            d.compare(pos_, 2, "<?") == 0 ||
            d.compare(pos_, 2, "<!") == 0) {
            value_.clear();
            SkipMisc();
            type_ = Type::Text;
            tokenEnd_ = pos_;
            return true;
        }
        ParseTag();
        tokenEnd_ = pos_;
        return true;
    }

    const size_t start = pos_;
    const size_t lt = data_.find('<', start);
    const size_t end = lt == std::string::npos ? data_.size() : lt;
    value_ = XmlDecode(data_.substr(start, end - start));
    pos_ = end;
    type_ = Type::Text;
    tokenEnd_ = pos_;
    return true;
}

bool FastXml::attr(size_t i, std::string& name, std::string& value) const {
    if (i >= attrs_.size()) return false;
    name = attrs_[i].first;
    value = attrs_[i].second;
    return true;
}

std::string FastXml::attr(const std::string& local, const std::string& fallback) const {
    for (const auto& a : attrs_)
        if (a.first == local) return a.second;
    return fallback;
}

int FastXml::attrInt(const std::string& local, int fallback) const {
    const std::string s = attr(local);
    if (s.empty()) return fallback;
    try { return std::stoi(s); } catch (...) { return fallback; }
}

} // namespace xlsx
} // namespace pent
