// Minimal, hardened ZIP reader shared by the EPUB and DOCX backends.
// Only stored (0) and deflated (8) entries are supported, which covers every
// EPUB / DOCX in the wild. Raw inflate comes from the statically linked zlib;
// no extra DLL is introduced.
#pragma once

#include <cstdint>
#include <functional>
#include <map>
#include <string>
#include <vector>

namespace pent {

// Reads the whole file into memory. Avoids CRT FILE* API differences between
// backends and gives one place to check for absurdly large inputs.
bool ReadAllBytes(const std::wstring& path, std::vector<uint8_t>& out);

// Extracts every file entry into `files` (path -> bytes). Directory entries are
// skipped and paths are normalised to forward slashes. Returns false and fills
// `error` when the archive is malformed, encrypted, or expands beyond the
// built-in limits (zip bomb protection).
bool ReadZip(const std::wstring& path, std::map<std::string, std::string>& files,
             std::wstring& error);

// Normalises a ZIP entry name: '\\' -> '/', drop leading "./" and drive letters.
std::string NormalizeZipName(const std::string& name);

// A single-entry, non-materialising ZIP reader used by the XLSX backend. The
// whole archive is read once, but the central directory is parsed into a small
// location table and each entry is inflated on demand. The existing ReadZip()
// path (EPUB/DOCX) is untouched: this reader exists so a huge worksheet can be
// streamed instead of expanding every part into a std::map of strings.
class ZipReader {
public:
    struct Entry {
        std::string name;
        uint16_t method = 0;
        uint64_t compressed = 0;
        uint64_t uncompressed = 0;
        uint64_t dataOffset = 0; // absolute offset of the entry's compressed data
    };

    bool Open(const std::wstring& path, std::wstring& error);
    bool Has(const std::string& name) const;
    const Entry* Find(const std::string& name) const;
    const std::vector<Entry>& Entries() const { return entries_; }

    // Inflates one entry into `out` (bytes). `maxBytes` caps the uncompressed
    // size so a malformed length cannot trigger a decompression bomb.
    bool Read(const std::string& name, std::string& out, std::wstring& error,
              uint64_t maxBytes = 256ull * 1024 * 1024) const;
    bool Read(const Entry& entry, std::string& out, std::wstring& error,
              uint64_t maxBytes = 256ull * 1024 * 1024) const;
    // Streams one entry's uncompressed bytes in bounded chunks. The callback
    // returns false to stop early (for cancellation); in that case Stream
    // returns false without setting `error`.
    using ChunkFn = std::function<bool(const char* data, size_t size)>;
    bool Stream(const std::string& name, const ChunkFn& sink, std::wstring& error,
                uint64_t maxBytes = 256ull * 1024 * 1024) const;

private:
    std::vector<uint8_t> bytes_;
    std::vector<Entry> entries_;
};

} // namespace pent
