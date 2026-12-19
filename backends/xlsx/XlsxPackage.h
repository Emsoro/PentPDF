// OPC package reader for .xlsx: locates workbook parts through relationships and
// exposes the small metadata parts as pugixml DOM. Worksheets are deliberately
// NOT parsed here — they are streamed by XlsxSheet via ZipReader.
#pragma once

#include "XlsxXml.h"
#include "ZipArchive.h"

#include <map>
#include <memory>
#include <string>
#include <vector>

namespace pent {
namespace xlsx {

struct SheetInfo {
    std::wstring name;
    std::string relId;
    std::string part;   // resolved worksheet part path
    int sheetId = 0;
    int state = 0;      // 0 visible, 1 hidden, 2 veryHidden
};

class XlsxPackage {
public:
    bool Load(const std::wstring& path, std::wstring& error);
    void Close();

    bool Has(const std::string& part) const { return zip_.Has(part); }
    bool Read(const std::string& part, std::string& out, std::wstring& error) const {
        return zip_.Read(part, out, error);
    }
    uint64_t PartSize(const std::string& part) const {
        const ZipReader::Entry* e = zip_.Find(part);
        return e ? e->uncompressed : 0;
    }
    bool Stream(const std::string& part, const ZipReader::ChunkFn& sink,
                std::wstring& error) const {
        // Worksheets are streamed to a temp file and indexed off-thread, so
        // the limit here is only a decompression-bomb guard, not a memory cap.
        // 256 MB truncated large sheets after their first few hundred rows
        // while <dimension> still advertised the full page count.
        constexpr uint64_t kMaxStreamBytes = 8ull * 1024 * 1024 * 1024;
        return zip_.Stream(part, sink, error, kMaxStreamBytes);
    }
    // DOM for a bounded small part; an empty node when missing/corrupt/too big.
    pugi::xml_node Xml(const std::string& part);

    const std::vector<SheetInfo>& Sheets() const { return sheets_; }
    const std::string& WorkbookPart() const { return workbookPart_; }
    std::string StylesPart() const;
    std::string SharedStringsPart() const;
    std::string ThemePart() const;
    // Shared strings are loaded once per workbook and referenced by every
    // sheet, so a 100 MB string table is never copied per worksheet.
    const std::vector<std::string>& SharedStrings();
    bool Date1904() const { return date1904_; }

private:
    std::string Resolve(const std::string& part, const std::string& target) const;
    std::string TargetOf(const std::string& sourcePart, const std::string& id) const;

    ZipReader zip_;
    std::map<std::string, std::unique_ptr<pugi::xml_document>> xmlCache_;
    std::map<std::string, std::map<std::string, std::string>> rels_; // source -> id -> target
    std::vector<SheetInfo> sheets_;
    std::vector<std::string> sharedStrings_;
    bool sharedStringsLoaded_ = false;
    std::string workbookPart_ = "xl/workbook.xml";
    bool date1904_ = false;
    bool xmlTooBig_ = false;
};

} // namespace xlsx
} // namespace pent
