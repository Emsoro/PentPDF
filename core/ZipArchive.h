// Minimal, hardened ZIP reader shared by the EPUB and DOCX backends.
// Only stored (0) and deflated (8) entries are supported, which covers every
// EPUB / DOCX in the wild. Raw inflate comes from the statically linked zlib;
// no extra DLL is introduced.
#pragma once

#include <cstdint>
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

} // namespace pent
