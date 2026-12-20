// Offscreen Direct2D renderer for flow pages (DOCX). Printing needs the same
// text/image/rule painting DocumentView does, but at printer resolution and
// without the window's annotations, selection or chrome.
#pragma once

#include "Document.h"

#include <cstdint>
#include <memory>
#include <vector>

namespace pent {

class FlowPageRenderer {
public:
    struct Impl;
    FlowPageRenderer();
    ~FlowPageRenderer();
    FlowPageRenderer(const FlowPageRenderer&) = delete;
    FlowPageRenderer& operator=(const FlowPageRenderer&) = delete;

    bool Valid() const;

    // Renders `page` into an opaque white, top-down 0xAARRGGBB bitmap.
    // `scale` maps page units (DIP at 96 dpi) to output pixels. `rotation` is
    // 0 (upright) or 1 (90 degrees clockwise, width/height swapped).
    bool Render(const Page& page, float scale, int rotation,
                std::vector<uint32_t>& pixels, int& width, int& height);

private:
    std::unique_ptr<Impl> impl_;
};

} // namespace pent
