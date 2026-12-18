// WIC-based image decoder shared by the EPUB and DOCX backends. Converts any
// format Windows can read (PNG/JPEG/GIF/BMP/WebP/TIFF) to a 32bpp BGRA bitmap,
// which is exactly the byte order of wui::Bitmap's 0xAARRGGBB pixels.
#pragma once

#include "Core.h"

#include <memory>
#include <string>

namespace pent {

// Returns nullptr for empty, corrupt or absurdly large images. Com is
// initialised on first use (process-wide, apartment-threaded) and never
// uninitialised, matching the renderer's setup.
std::shared_ptr<const wui::Bitmap> DecodeImage(const std::string& bytes);

} // namespace pent
