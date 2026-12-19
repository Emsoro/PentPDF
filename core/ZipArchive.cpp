#include "ZipArchive.h"

#include <zlib.h>

#include <algorithm>
#include <cstdio>

#ifndef NOMINMAX
#define NOMINMAX
#endif
#include <windows.h>

namespace pent {
namespace {

constexpr uint32_t kLocalSig = 0x04034b50;
constexpr uint32_t kCentralSig = 0x02014b50;
constexpr uint32_t kEndSig = 0x06054b50;
constexpr uint32_t kZip64EndSig = 0x06064b50;
constexpr uint32_t kZip64LocSig = 0x07064b50;

// A DOCX is at most a few tens of MB; 64 MB of uncompressed text and images is
// more than enough for a real book and stops decompression bombs early.
constexpr uint64_t kMaxUncompressed = 64ull * 1024 * 1024;
constexpr uint64_t kMaxEntries = 8192;

uint16_t Rd16(const uint8_t* p) {
    return static_cast<uint16_t>(p[0] | (p[1] << 8));
}
uint32_t Rd32(const uint8_t* p) {
    return static_cast<uint32_t>(p[0]) | (static_cast<uint32_t>(p[1]) << 8) |
           (static_cast<uint32_t>(p[2]) << 16) | (static_cast<uint32_t>(p[3]) << 24);
}
uint64_t Rd64(const uint8_t* p) {
    return static_cast<uint64_t>(Rd32(p)) | (static_cast<uint64_t>(Rd32(p + 4)) << 32);
}

bool InRange(uint64_t offset, uint64_t size, size_t length) {
    return offset <= length && size <= length - offset;
}

// Reads the zip64 extra field (header id 0x0001) to widen a 0xFFFFFFFF size or
// offset. Fields appear in the fixed order: uncompressed, compressed, local
// header offset, disk start -- only the ones that were saturated are present.
void ApplyZip64Extra(const uint8_t* extra, size_t extraLen, uint64_t& uncomp,
                     uint64_t& comp, uint64_t& local) {
    size_t p = 0;
    while (p + 4 <= extraLen) {
        const uint16_t id = Rd16(extra + p);
        const uint16_t size = Rd16(extra + p + 2);
        p += 4;
        if (p + size > extraLen) break;
        if (id != 0x0001) {
            p += size;
            continue;
        }
        size_t q = p;
        if (uncomp == 0xFFFFFFFF && q + 8 <= p + size) {
            uncomp = Rd64(extra + q);
            q += 8;
        }
        if (comp == 0xFFFFFFFF && q + 8 <= p + size) {
            comp = Rd64(extra + q);
            q += 8;
        }
        if (local == 0xFFFFFFFF && q + 8 <= p + size) local = Rd64(extra + q);
        break;
    }
}

} // namespace

bool ReadAllBytes(const std::wstring& path, std::vector<uint8_t>& out) {
    // Word/Excel keep documents open with a write handle. fopen uses a share
    // mode that can reject those files; allow readers/writers/deleters so the
    // original can be read while Office still has it open.
    HANDLE h = CreateFileW(path.c_str(), GENERIC_READ,
                           FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                           nullptr, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, nullptr);
    if (h == INVALID_HANDLE_VALUE) return false;
    LARGE_INTEGER size{};
    if (GetFileSizeEx(h, &size) && size.QuadPart > 0)
        out.reserve(static_cast<size_t>(size.QuadPart));
    char buf[8192];
    bool ok = true;
    for (;;) {
        DWORD n = 0;
        if (!ReadFile(h, buf, sizeof(buf), &n, nullptr)) {
            ok = GetLastError() == ERROR_HANDLE_EOF;
            break;
        }
        if (n == 0) break;
        out.insert(out.end(), buf, buf + n);
    }
    CloseHandle(h);
    return ok;
}

std::string NormalizeZipName(const std::string& name) {
    std::string out = name;
    std::replace(out.begin(), out.end(), '\\', '/');
    while (out.compare(0, 2, "./") == 0) out.erase(0, 2);
    return out;
}

bool ReadZip(const std::wstring& path, std::map<std::string, std::string>& files,
             std::wstring& error) {
    std::vector<uint8_t> bytes;
    if (!ReadAllBytes(path, bytes)) {
        error = L"Cannot read file";
        return false;
    }
    const size_t length = bytes.size();
    if (length < 22) {
        error = L"Not a ZIP archive (file too small)";
        return false;
    }

    // Locate the end-of-central-directory record in the last 64 KiB + 22 bytes.
    size_t eocd = std::string::npos;
    const size_t lower = length > 65558 ? length - 65558 : 0;
    for (size_t pos = length - 22;; --pos) {
        if (pos + 22 <= length && Rd32(&bytes[pos]) == kEndSig) {
            // The comment may contain a false signature; accept only a record
            // whose comment length lands exactly at EOF.
            const size_t comment = Rd16(&bytes[pos + 20]);
            if (pos + 22 + comment == length) {
                eocd = pos;
                break;
            }
        }
        if (pos <= lower) break;
    }
    if (eocd == std::string::npos) {
        error = L"Not a ZIP archive (no end-of-central-directory)";
        return false;
    }

    uint64_t count = Rd16(&bytes[eocd + 10]);
    uint64_t central = Rd32(&bytes[eocd + 16]);

    // Zip64 fallback: a locator sits immediately before the classic EOCD.
    if ((count == 0xFFFF || central == 0xFFFFFFFF) && eocd >= 20 &&
        Rd32(&bytes[eocd - 20]) == kZip64LocSig) {
        const uint64_t z64 = Rd64(&bytes[eocd - 12]);
        if (InRange(z64, 56, length) && Rd32(&bytes[z64]) == kZip64EndSig) {
            count = Rd64(&bytes[z64 + 32]);
            central = Rd64(&bytes[z64 + 48]);
        }
    }
    if (count == 0 || count > kMaxEntries) {
        error = count == 0 ? L"Empty ZIP archive" : L"ZIP archive has too many entries";
        return false;
    }
    if (!InRange(central, 0, length)) {
        error = L"Corrupt ZIP central directory";
        return false;
    }

    uint64_t total = 0;
    size_t p = static_cast<size_t>(central);
    for (uint64_t i = 0; i < count; ++i) {
        if (!InRange(p, 46, length) || Rd32(&bytes[p]) != kCentralSig) break;
        const uint16_t flags = Rd16(&bytes[p + 8]);
        uint64_t method = Rd16(&bytes[p + 10]);
        if ((flags & 0x0001) || method == 99) {
            error = L"Encrypted DOCX/ZIP is not supported";
            return false;
        }
        uint64_t comp = Rd32(&bytes[p + 20]);
        uint64_t uncomp = Rd32(&bytes[p + 24]);
        const uint16_t nameLen = Rd16(&bytes[p + 28]);
        const uint16_t extraLen = Rd16(&bytes[p + 30]);
        const uint16_t commentLen = Rd16(&bytes[p + 32]);
        uint64_t local = Rd32(&bytes[p + 42]);
        if (!InRange(p, 46ull + nameLen + extraLen + commentLen, length)) break;
        const std::string rawName(reinterpret_cast<const char*>(&bytes[p + 46]), nameLen);
        const uint8_t* extra = &bytes[p + 46 + nameLen];
        ApplyZip64Extra(extra, extraLen, uncomp, comp, local);
        p += 46 + nameLen + extraLen + commentLen;

        std::string name = NormalizeZipName(rawName);
        if (name.empty() || name.back() == '/') continue; // directory entry

        // All offsets originate in the file; validate with 64-bit math so a
        // wrapped 32-bit value cannot read outside the buffer.
        if (!InRange(local, 30, length) || Rd32(&bytes[local]) != kLocalSig) continue;
        const uint16_t lName = Rd16(&bytes[local + 26]);
        const uint16_t lExtra = Rd16(&bytes[local + 28]);
        if (!InRange(local, 30ull + lName + lExtra, length)) continue;
        const uint64_t data = local + 30 + lName + lExtra;
        if (!InRange(data, comp, length)) continue;

        const uint64_t remaining = total < kMaxUncompressed ? kMaxUncompressed - total : 0;
        std::string content;
        if (method == 0) {
            if (comp > remaining) {
                error = L"Archive expands beyond the size limit";
                return false;
            }
            content.assign(reinterpret_cast<const char*>(&bytes[data]),
                           static_cast<size_t>(comp));
        } else if (method == 8) {
            if (uncomp > remaining || uncomp > 0xFFFFFFFFull) {
                error = L"Archive expands beyond the size limit";
                return false;
            }
            content.resize(static_cast<size_t>(uncomp));
            z_stream zs{};
            if (inflateInit2(&zs, -MAX_WBITS) != Z_OK) {
                error = L"zlib initialisation failed";
                return false;
            }
            zs.next_in = reinterpret_cast<Bytef*>(const_cast<uint8_t*>(&bytes[data]));
            zs.avail_in = static_cast<uInt>(comp);
            zs.next_out = reinterpret_cast<Bytef*>(content.data());
            zs.avail_out = static_cast<uInt>(uncomp);
            const int result = inflate(&zs, Z_FINISH);
            inflateEnd(&zs);
            if (result != Z_STREAM_END) continue;
            content.resize(static_cast<size_t>(uncomp) - zs.avail_out);
        } else {
            error = L"Unsupported ZIP compression method";
            return false;
        }
        total += content.size();
        if (total > kMaxUncompressed) {
            error = L"Archive expands beyond the size limit";
            return false;
        }
        files[name] = std::move(content);
    }
    return !files.empty();
}

// ---------------------------------------------------------------------------
// ZipReader: location table + on-demand inflate, for the XLSX backend.
// ---------------------------------------------------------------------------

bool ZipReader::Open(const std::wstring& path, std::wstring& error) {
    entries_.clear();
    bytes_.clear();
    if (!ReadAllBytes(path, bytes_) || bytes_.size() < 22) {
        error = L"Cannot read XLSX file";
        return false;
    }
    const size_t length = bytes_.size();

    size_t eocd = std::string::npos;
    const size_t lower = length > 65558 ? length - 65558 : 0;
    for (size_t pos = length - 22;; --pos) {
        if (pos + 22 <= length && Rd32(&bytes_[pos]) == kEndSig) {
            const size_t comment = Rd16(&bytes_[pos + 20]);
            if (pos + 22 + comment == length) { eocd = pos; break; }
        }
        if (pos <= lower) break;
    }
    if (eocd == std::string::npos) {
        error = L"Not a ZIP archive (no end-of-central-directory)";
        return false;
    }

    uint64_t count = Rd16(&bytes_[eocd + 10]);
    uint64_t central = Rd32(&bytes_[eocd + 16]);
    if ((count == 0xFFFF || central == 0xFFFFFFFF) && eocd >= 20 &&
        Rd32(&bytes_[eocd - 20]) == kZip64LocSig) {
        const uint64_t z64 = Rd64(&bytes_[eocd - 12]);
        if (InRange(z64, 56, length) && Rd32(&bytes_[z64]) == kZip64EndSig) {
            count = Rd64(&bytes_[z64 + 32]);
            central = Rd64(&bytes_[z64 + 48]);
        }
    }
    if (count == 0 || count > kMaxEntries) {
        error = count == 0 ? L"Empty ZIP archive" : L"ZIP archive has too many entries";
        return false;
    }
    if (!InRange(central, 0, length)) { error = L"Corrupt ZIP central directory"; return false; }

    size_t p = static_cast<size_t>(central);
    for (uint64_t i = 0; i < count; ++i) {
        if (!InRange(p, 46, length) || Rd32(&bytes_[p]) != kCentralSig) break;
        const uint16_t flags = Rd16(&bytes_[p + 8]);
        const uint64_t method = Rd16(&bytes_[p + 10]);
        if ((flags & 0x0001) || method == 99) {
            error = L"Encrypted XLSX/ZIP is not supported";
            return false;
        }
        uint64_t comp = Rd32(&bytes_[p + 20]);
        uint64_t uncomp = Rd32(&bytes_[p + 24]);
        const uint16_t nameLen = Rd16(&bytes_[p + 28]);
        const uint16_t extraLen = Rd16(&bytes_[p + 30]);
        const uint16_t commentLen = Rd16(&bytes_[p + 32]);
        uint64_t local = Rd32(&bytes_[p + 42]);
        if (!InRange(p, 46ull + nameLen + extraLen + commentLen, length)) break;
        const std::string rawName(reinterpret_cast<const char*>(&bytes_[p + 46]), nameLen);
        ApplyZip64Extra(&bytes_[p + 46 + nameLen], extraLen, uncomp, comp, local);
        p += 46 + nameLen + extraLen + commentLen;

        std::string name = NormalizeZipName(rawName);
        if (name.empty() || name.back() == '/') continue;
        if (!InRange(local, 30, length) || Rd32(&bytes_[local]) != kLocalSig) continue;
        const uint16_t lName = Rd16(&bytes_[local + 26]);
        const uint16_t lExtra = Rd16(&bytes_[local + 28]);
        if (!InRange(local, 30ull + lName + lExtra, length)) continue;

        Entry e;
        e.name = std::move(name);
        e.method = static_cast<uint16_t>(method);
        e.compressed = comp;
        e.uncompressed = uncomp;
        e.dataOffset = local + 30ull + lName + lExtra;
        if (!InRange(e.dataOffset, comp, length)) continue;
        entries_.push_back(std::move(e));
    }
    return !entries_.empty();
}

bool ZipReader::Has(const std::string& name) const { return Find(name) != nullptr; }

const ZipReader::Entry* ZipReader::Find(const std::string& name) const {
    for (const auto& e : entries_)
        if (e.name == name) return &e;
    return nullptr;
}

bool ZipReader::Read(const std::string& name, std::string& out, std::wstring& error,
                     uint64_t maxBytes) const {
    const Entry* e = Find(name);
    if (!e) { error = L"ZIP entry not found: " + std::wstring(name.begin(), name.end()); return false; }
    return Read(*e, out, error, maxBytes);
}

bool ZipReader::Read(const Entry& e, std::string& out, std::wstring& error,
                     uint64_t maxBytes) const {
    out.clear();
    if (!InRange(e.dataOffset, e.compressed, bytes_.size())) {
        error = L"Corrupt ZIP entry data"; return false;
    }
    const uint8_t* src = &bytes_[static_cast<size_t>(e.dataOffset)];
    if (e.method == 0) {
        if (e.compressed > maxBytes) { error = L"XLSX part exceeds the size limit"; return false; }
        out.assign(reinterpret_cast<const char*>(src), static_cast<size_t>(e.compressed));
        return true;
    }
    if (e.method != 8) { error = L"Unsupported ZIP compression method"; return false; }

    z_stream zs{};
    if (inflateInit2(&zs, -MAX_WBITS) != Z_OK) { error = L"zlib initialisation failed"; return false; }
    zs.next_in = const_cast<Bytef*>(src);
    zs.avail_in = static_cast<uInt>(e.compressed);

    std::vector<char> chunk(64 * 1024);
    int result = Z_OK;
    size_t produced = 0;
    do {
        zs.next_out = reinterpret_cast<Bytef*>(chunk.data());
        zs.avail_out = static_cast<uInt>(chunk.size());
        result = inflate(&zs, Z_NO_FLUSH);
        produced = chunk.size() - zs.avail_out;
        if (out.size() + produced > maxBytes) {
            inflateEnd(&zs);
            error = L"XLSX part expands beyond the size limit";
            return false;
        }
        out.append(chunk.data(), produced);
        if (result == Z_STREAM_END) break;
        if (result != Z_OK && result != Z_BUF_ERROR) break;
    } while (zs.avail_in > 0 || produced > 0);
    inflateEnd(&zs);
    if (result != Z_STREAM_END) { error = L"Corrupt XLSX ZIP part"; return false; }
    return true;
}

bool ZipReader::Stream(const std::string& name, const ChunkFn& sink,
                       std::wstring& error, uint64_t maxBytes) const {
    const Entry* e = Find(name);
    if (!e) { error = L"ZIP entry not found: " + std::wstring(name.begin(), name.end()); return false; }
    if (!InRange(e->dataOffset, e->compressed, bytes_.size())) {
        error = L"Corrupt ZIP entry data";
        return false;
    }
    const uint8_t* src = &bytes_[static_cast<size_t>(e->dataOffset)];
    if (e->method == 0) {
        if (e->compressed > maxBytes) { error = L"XLSX part exceeds the size limit"; return false; }
        return e->compressed == 0 || sink(reinterpret_cast<const char*>(src),
                                          static_cast<size_t>(e->compressed));
    }
    if (e->method != 8) { error = L"Unsupported ZIP compression method"; return false; }

    z_stream zs{};
    if (inflateInit2(&zs, -MAX_WBITS) != Z_OK) { error = L"zlib initialisation failed"; return false; }
    zs.next_in = const_cast<Bytef*>(src);
    zs.avail_in = static_cast<uInt>(e->compressed);

    std::vector<char> chunk(64 * 1024);
    uint64_t total = 0;
    int result = Z_OK;
    while (true) {
        zs.next_out = reinterpret_cast<Bytef*>(chunk.data());
        zs.avail_out = static_cast<uInt>(chunk.size());
        result = inflate(&zs, Z_NO_FLUSH);
        const size_t produced = chunk.size() - zs.avail_out;
        total += produced;
        if (total > maxBytes) {
            inflateEnd(&zs);
            error = L"XLSX part expands beyond the size limit";
            return false;
        }
        if (produced > 0 && !sink(chunk.data(), produced)) {
            inflateEnd(&zs); // cancellation, not corruption
            return false;
        }
        if (result == Z_STREAM_END) break;
        if (result != Z_OK && result != Z_BUF_ERROR) {
            inflateEnd(&zs);
            error = L"Corrupt XLSX ZIP part";
            return false;
        }
        if (zs.avail_in == 0 && produced == 0) {
            inflateEnd(&zs);
            error = L"Corrupt XLSX ZIP part";
            return false;
        }
    }
    inflateEnd(&zs);
    return true;
}

} // namespace pent
