#include "PagePrintRenderer.h"

#include <windows.h>
#include <wincodec.h>

#include <d2d1.h>
#include <dwrite.h>
#include <wrl/client.h>

// winuser.h maps DrawText to DrawTextW; PaintCtx owns the name.
#undef DrawText

#include <algorithm>
#include <cmath>
#include <cstring>
#include <map>
#include <string>

using Microsoft::WRL::ComPtr;

namespace pent {
namespace {

wui::Color ArgbToColor(uint32_t v, float alphaScale = 1.0f) {
    const float a = static_cast<float>((v >> 24) & 0xFF) / 255.0f * alphaScale;
    return wui::Color{static_cast<float>((v >> 16) & 0xFF) / 255.0f,
                      static_cast<float>((v >> 8) & 0xFF) / 255.0f,
                      static_cast<float>(v & 0xFF) / 255.0f, a};
}

D2D1_RECT_F ToRectF(const wui::Rect& r) {
    return D2D1::RectF(r.x, r.y, r.x + r.w, r.y + r.h);
}

} // namespace

struct FlowPageRenderer::Impl {
    struct ComScope {
        HRESULT hr = E_FAIL;
        ComScope() { hr = CoInitializeEx(nullptr, COINIT_APARTMENTTHREADED); }
        ~ComScope() {
            if (SUCCEEDED(hr)) CoUninitialize();
        }
    };

    ComScope com;
    ComPtr<ID2D1Factory> d2d;
    ComPtr<IWICImagingFactory> wic;
    ComPtr<IDWriteFactory> dwrite;
    ComPtr<IWICBitmap> bitmap;
    ComPtr<ID2D1RenderTarget> target;
    std::map<uint32_t, ComPtr<ID2D1SolidColorBrush>> brushes;
    std::map<std::wstring, ComPtr<IDWriteTextFormat>> formats;
    int width = 0;
    int height = 0;
    bool ready = false;

    bool Init() {
        if (FAILED(D2D1CreateFactory(D2D1_FACTORY_TYPE_SINGLE_THREADED, d2d.GetAddressOf())))
            return false;
        if (FAILED(CoCreateInstance(CLSID_WICImagingFactory, nullptr, CLSCTX_INPROC_SERVER,
                                    IID_PPV_ARGS(wic.GetAddressOf()))))
            return false;
        if (FAILED(DWriteCreateFactory(DWRITE_FACTORY_TYPE_SHARED, __uuidof(IDWriteFactory),
                                       reinterpret_cast<IUnknown**>(dwrite.GetAddressOf()))))
            return false;
        ready = true;
        return true;
    }

    bool EnsureTarget(int w, int h) {
        if (target && width == w && height == h) return true;
        target.Reset();
        bitmap.Reset();
        brushes.clear();
        width = 0;
        height = 0;
        if (FAILED(wic->CreateBitmap(static_cast<UINT>(w), static_cast<UINT>(h),
                                     GUID_WICPixelFormat32bppPBGRA, WICBitmapCacheOnLoad,
                                     bitmap.GetAddressOf())))
            return false;
        if (FAILED(d2d->CreateWicBitmapRenderTarget(
                bitmap.Get(),
                D2D1::RenderTargetProperties(
                    D2D1_RENDER_TARGET_TYPE_SOFTWARE,
                    D2D1::PixelFormat(DXGI_FORMAT_B8G8R8A8_UNORM,
                                      D2D1_ALPHA_MODE_PREMULTIPLIED)),
                target.GetAddressOf())))
            return false;
        target->SetTextAntialiasMode(D2D1_TEXT_ANTIALIAS_MODE_GRAYSCALE);
        target->SetAntialiasMode(D2D1_ANTIALIAS_MODE_ALIASED);
        width = w;
        height = h;
        return true;
    }

    ID2D1SolidColorBrush* Brush(const wui::Color& c) {
        const uint32_t key = (static_cast<uint32_t>(std::clamp(c.a, 0.0f, 1.0f) * 255.0f + 0.5f) << 24) |
                             (static_cast<uint32_t>(std::clamp(c.r, 0.0f, 1.0f) * 255.0f + 0.5f) << 16) |
                             (static_cast<uint32_t>(std::clamp(c.g, 0.0f, 1.0f) * 255.0f + 0.5f) << 8) |
                             static_cast<uint32_t>(std::clamp(c.b, 0.0f, 1.0f) * 255.0f + 0.5f);
        auto it = brushes.find(key);
        if (it != brushes.end()) return it->second.Get();
        ComPtr<ID2D1SolidColorBrush> brush;
        if (FAILED(target->CreateSolidColorBrush(D2D1::ColorF(c.r, c.g, c.b, c.a),
                                                 brush.GetAddressOf())))
            return nullptr;
        return brushes.emplace(key, brush).first->second.Get();
    }

    IDWriteTextFormat* Format(float fontSize, int weight, const std::wstring& family,
                              bool italic) {
        const std::wstring key = std::to_wstring(static_cast<int>(fontSize * 4.0f)) + L"/" +
                                 std::to_wstring(weight) + L"/" + family +
                                 (italic ? L"/i" : L"");
        auto it = formats.find(key);
        if (it != formats.end()) return it->second.Get();
        ComPtr<IDWriteTextFormat> format;
        if (FAILED(dwrite->CreateTextFormat(
                family.empty() ? L"Segoe UI" : family.c_str(), nullptr,
                static_cast<DWRITE_FONT_WEIGHT>(wui::FontWeightToDWrite(weight)),
                italic ? DWRITE_FONT_STYLE_ITALIC : DWRITE_FONT_STYLE_NORMAL,
                DWRITE_FONT_STRETCH_NORMAL, fontSize, L"", format.GetAddressOf())))
            return nullptr;
        format->SetParagraphAlignment(DWRITE_PARAGRAPH_ALIGNMENT_CENTER);
        return formats.emplace(key, format).first->second.Get();
    }
};

namespace {

class OffscreenPaintCtx final : public wui::PaintCtx {
public:
    OffscreenPaintCtx(FlowPageRenderer::Impl& impl, const wui::ThemePalette& palette)
        : impl_(impl), palette_(palette) {}

    void FillRect(const wui::Rect& r, const wui::Color& c) override {
        if (auto* brush = Brush(c)) impl_.target->FillRectangle(ToRectF(r), brush);
    }

    void FillRoundRect(const wui::Rect& r, float radius, const wui::Color& c) override {
        if (auto* brush = Brush(c))
            impl_.target->FillRoundedRectangle(D2D1::RoundedRect(ToRectF(r), radius, radius), brush);
    }

    void StrokeRect(const wui::Rect& r, const wui::Color& c, float width, float radius) override {
        if (auto* brush = Brush(c))
            impl_.target->DrawRoundedRectangle(D2D1::RoundedRect(ToRectF(r), radius, radius),
                                               brush, width);
    }

    void FillEllipse(const wui::Rect& r, const wui::Color& c) override {
        if (auto* brush = Brush(c))
            impl_.target->FillEllipse(
                D2D1::Ellipse(D2D1::Point2F(r.x + r.w * 0.5f, r.y + r.h * 0.5f),
                              r.w * 0.5f, r.h * 0.5f),
                brush);
    }

    void DrawLine(const wui::Point& a, const wui::Point& b, const wui::Color& c,
                  float width) override {
        if (auto* brush = Brush(c))
            impl_.target->DrawLine(D2D1::Point2F(a.x, a.y), D2D1::Point2F(b.x, b.y),
                                   brush, width);
    }

    void DrawBitmap(const wui::Bitmap* bitmap, const wui::Rect& dest,
                    const wui::Rect* clip) override {
        if (!bitmap || !bitmap->Valid() || !impl_.target) return;
        std::vector<uint32_t> premul(bitmap->pixels.size());
        for (size_t i = 0; i < bitmap->pixels.size(); ++i) {
            const uint32_t p = bitmap->pixels[i];
            const uint32_t a = (p >> 24) & 0xFF;
            const uint32_t r = ((p >> 16) & 0xFF) * a / 255;
            const uint32_t g = ((p >> 8) & 0xFF) * a / 255;
            const uint32_t b = (p & 0xFF) * a / 255;
            premul[i] = (a << 24) | (r << 16) | (g << 8) | b;
        }
        ComPtr<ID2D1Bitmap> d2dBitmap;
        const D2D1_BITMAP_PROPERTIES props = D2D1::BitmapProperties(
            D2D1::PixelFormat(DXGI_FORMAT_B8G8R8A8_UNORM, D2D1_ALPHA_MODE_PREMULTIPLIED));
        if (FAILED(impl_.target->CreateBitmap(
                D2D1::SizeU(static_cast<UINT32>(bitmap->width),
                            static_cast<UINT32>(bitmap->height)),
                premul.data(), static_cast<UINT32>(bitmap->width) * 4, props,
                d2dBitmap.GetAddressOf())))
            return;
        (void)clip;
        impl_.target->DrawBitmap(d2dBitmap.Get(), ToRectF(dest), 1.0f,
                                 D2D1_BITMAP_INTERPOLATION_MODE_LINEAR);
    }

    void DrawText(const std::wstring& text, const wui::Rect& r, const wui::Color& c,
                  float fontSize, int weight, wui::TextAlign align,
                  const std::wstring& family, bool italic) override {
        if (text.empty() || !impl_.target) return;
        auto* brush = Brush(c);
        auto* format = impl_.Format(fontSize, weight, family, italic);
        if (!brush || !format) return;
        format->SetTextAlignment(align == wui::TextAlign::Center
                                     ? DWRITE_TEXT_ALIGNMENT_CENTER
                                     : align == wui::TextAlign::Right
                                           ? DWRITE_TEXT_ALIGNMENT_TRAILING
                                           : DWRITE_TEXT_ALIGNMENT_LEADING);
        impl_.target->DrawTextW(text.c_str(), static_cast<UINT32>(text.size()), format,
                                ToRectF(r), brush, D2D1_DRAW_TEXT_OPTIONS_CLIP);
    }

    void DrawTextSingleLine(const std::wstring& text, const wui::Rect& r, const wui::Color& c,
                            float fontSize, int weight, wui::TextAlign align,
                            const std::wstring& family, bool italic) override {
        DrawText(text, r, c, fontSize, weight, align, family, italic);
    }

    void PushClip(const wui::Rect& r) override {
        if (impl_.target)
            impl_.target->PushAxisAlignedClip(ToRectF(r), D2D1_ANTIALIAS_MODE_ALIASED);
    }
    void PopClip() override {
        if (impl_.target) impl_.target->PopAxisAlignedClip();
    }
    void PushOpacity(float) override {}
    void PopOpacity() override {}
    void PushTransform(const wui::PaintTransform&) override {}
    void PopTransform() override {}

private:
    wui::Color Resolve(const wui::Color& c) const {
        return c.token == wui::Token::None ? c : wui::ResolveColor(c, palette_);
    }

    ID2D1SolidColorBrush* Brush(const wui::Color& c) {
        return impl_.Brush(Resolve(c));
    }

    FlowPageRenderer::Impl& impl_;
    const wui::ThemePalette& palette_;
};

// Mirrors DocumentView's flow-page painting (boxes, images, rules, styled
// spans) without selection, annotations or grid chrome.
void PaintFlowPage(wui::PaintCtx& ctx, const Page& page, const wui::Rect& dest, float scale) {
    ctx.FillRect(dest, wui::Color{1.0f, 1.0f, 1.0f, 1.0f});
    for (const auto& frame : page.boxes) {
        const wui::Rect r{dest.x + frame.rect.x * scale, dest.y + frame.rect.y * scale,
                          frame.rect.w * scale, frame.rect.h * scale};
        if ((frame.fill >> 24) != 0) ctx.FillRect(r, ArgbToColor(frame.fill));
        if (frame.borderWidth > 0 && (frame.border >> 24) != 0)
            ctx.StrokeRect(r, ArgbToColor(frame.border),
                           std::max(1.0f, frame.borderWidth * scale), 0.0f);
    }
    for (const auto& image : page.images) {
        if (!image.bitmap || !image.bitmap->Valid()) continue;
        ctx.DrawBitmap(image.bitmap.get(),
                       wui::Rect{dest.x + image.rect.x * scale,
                                 dest.y + image.rect.y * scale,
                                 image.rect.w * scale, image.rect.h * scale});
    }
    auto paintRules = [&](const std::vector<wui::Rect>& rules) {
        for (const auto& rule : rules) {
            ctx.FillRect(wui::Rect{dest.x + rule.x * scale, dest.y + rule.y * scale,
                                   std::max(1.0f, rule.w * scale),
                                   std::max(1.0f, rule.h * scale)},
                         wui::Color{0.72f, 0.74f, 0.78f, 1.0f});
        }
    };
    paintRules(page.rules);
    paintRules(page.frontRules);
    for (const auto& span : page.spans) {
        if (!span.paint) continue;
        const float x = dest.x + span.rect.x * scale;
        const float y = dest.y + span.rect.y * scale;
        float width = std::max(span.rect.w * scale + 1.0f, dest.Right() - x);
        const float height = span.rect.h * scale;
        const float clipW = span.clipWidth > 0 ? std::max(1.0f, span.clipWidth * scale) : 0.0f;
        if (span.wrapText && clipW > 0) width = clipW;
        if ((span.background >> 24) != 0)
            ctx.FillRect(wui::Rect{x, y, span.rect.w * scale, height},
                         ArgbToColor(span.background));
        if (clipW > 0) ctx.PushClip(wui::Rect{x, y, clipW, height});
        const wui::TextAlign textAlign = span.align == 1
            ? wui::TextAlign::Center
            : (span.align == 2 ? wui::TextAlign::Right : wui::TextAlign::Left);
        ctx.DrawText(span.text, wui::Rect{x, y, width, height}, ArgbToColor(span.color),
                     span.fontSize * scale, span.weight, textAlign, span.family, span.italic);
        const wui::Color lineColor = ArgbToColor(span.color);
        if (span.underline) {
            const float lineY = y + height - std::max(1.0f, 1.0f * scale);
            ctx.DrawLine(wui::Point{x, lineY},
                         wui::Point{x + span.rect.w * scale, lineY}, lineColor,
                         std::max(1.0f, 1.0f * scale));
        }
        if (span.strike) {
            const float mid = y + height * 0.55f;
            ctx.DrawLine(wui::Point{x, mid}, wui::Point{x + span.rect.w * scale, mid},
                         lineColor, std::max(1.0f, 1.0f * scale));
        }
        if (clipW > 0) ctx.PopClip();
    }
}

} // namespace

FlowPageRenderer::FlowPageRenderer() : impl_(std::make_unique<Impl>()) {
    impl_->Init();
}

FlowPageRenderer::~FlowPageRenderer() = default;

bool FlowPageRenderer::Valid() const { return impl_ && impl_->ready; }

bool FlowPageRenderer::Render(const Page& page, float scale, int rotation,
                              std::vector<uint32_t>& pixels, int& width, int& height) {
    if (!Valid() || page.w <= 0 || page.h <= 0 || scale <= 0) return false;
    const bool rotated = (rotation & 1) != 0;
    const int outW = std::max(1, static_cast<int>(std::ceil((rotated ? page.h : page.w) * scale)));
    const int outH = std::max(1, static_cast<int>(std::ceil((rotated ? page.w : page.h) * scale)));
    if (!impl_->EnsureTarget(outW, outH)) return false;

    ID2D1RenderTarget* target = impl_->target.Get();
    target->BeginDraw();
    target->SetTransform(D2D1::Matrix3x2F::Identity());
    target->Clear(D2D1::ColorF(1.0f, 1.0f, 1.0f, 1.0f));
    if (rotated) {
        target->SetTransform(D2D1::Matrix3x2F::Rotation(90.0f) *
                             D2D1::Matrix3x2F::Translation(page.h * scale, 0.0f));
    }
    const wui::ThemePalette palette = wui::LightPalette();
    OffscreenPaintCtx ctx(*impl_, palette);
    PaintFlowPage(ctx, page, wui::Rect{0.0f, 0.0f, page.w * scale, page.h * scale}, scale);
    target->SetTransform(D2D1::Matrix3x2F::Identity());
    if (FAILED(target->EndDraw())) return false;

    WICRect rect{0, 0, outW, outH};
    ComPtr<IWICBitmapLock> lock;
    if (FAILED(impl_->bitmap->Lock(&rect, WICBitmapLockRead, lock.GetAddressOf()))) return false;
    UINT stride = 0;
    BYTE* data = nullptr;
    if (FAILED(lock->GetStride(&stride)) || !stride) return false;
    UINT bufferSize = stride * static_cast<UINT>(outH);
    if (FAILED(lock->GetDataPointer(&bufferSize, &data)) || !data) return false;
    pixels.resize(static_cast<size_t>(outW) * static_cast<size_t>(outH));
    for (int y = 0; y < outH; ++y) {
        std::memcpy(&pixels[static_cast<size_t>(y) * outW],
                    data + static_cast<size_t>(y) * stride,
                    static_cast<size_t>(outW) * sizeof(uint32_t));
    }
    width = outW;
    height = outH;
    return true;
}

} // namespace pent
