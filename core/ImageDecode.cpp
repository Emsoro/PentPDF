#include "ImageDecode.h"

#include <windows.h>
#include <wincodec.h>
#include <wrl/client.h>

namespace pent {

std::shared_ptr<const wui::Bitmap> DecodeImage(const std::string& bytes) {
    if (bytes.size() < 12) return nullptr;
    // A document is opened before the renderer exists, so the host's COM setup
    // has not run yet. COM is process-wide and refcounted: initialise it here too
    // (same apartment) and never uninitialise, matching the renderer.
    static const HRESULT comResult = CoInitializeEx(nullptr, COINIT_APARTMENTTHREADED);
    (void)comResult;
    static Microsoft::WRL::ComPtr<IWICImagingFactory> factory;
    if (!factory) {
        Microsoft::WRL::ComPtr<IWICImagingFactory> created;
        if (FAILED(CoCreateInstance(CLSID_WICImagingFactory, nullptr, CLSCTX_INPROC_SERVER,
                                    IID_PPV_ARGS(created.GetAddressOf()))))
            return nullptr;
        factory = created;
    }
    Microsoft::WRL::ComPtr<IWICStream> stream;
    if (FAILED(factory->CreateStream(stream.GetAddressOf()))) return nullptr;
    if (FAILED(stream->InitializeFromMemory(
            reinterpret_cast<BYTE*>(const_cast<char*>(bytes.data())),
            static_cast<DWORD>(bytes.size()))))
        return nullptr;
    Microsoft::WRL::ComPtr<IWICBitmapDecoder> decoder;
    if (FAILED(factory->CreateDecoderFromStream(stream.Get(), nullptr,
                                                WICDecodeMetadataCacheOnDemand,
                                                decoder.GetAddressOf())))
        return nullptr;
    Microsoft::WRL::ComPtr<IWICBitmapFrameDecode> frame;
    if (FAILED(decoder->GetFrame(0, frame.GetAddressOf()))) return nullptr;
    Microsoft::WRL::ComPtr<IWICFormatConverter> converter;
    if (FAILED(factory->CreateFormatConverter(converter.GetAddressOf()))) return nullptr;
    // 32bppBGRA is the one format everything converts to, and its byte order is
    // exactly the painter's 0xAARRGGBB word.
    if (FAILED(converter->Initialize(frame.Get(), GUID_WICPixelFormat32bppBGRA,
                                     WICBitmapDitherTypeNone, nullptr, 0.0,
                                     WICBitmapPaletteTypeCustom)))
        return nullptr;
    UINT w = 0;
    UINT h = 0;
    if (FAILED(converter->GetSize(&w, &h)) || w == 0 || h == 0) return nullptr;
    if (w > 8192 || h > 8192) return nullptr; // corrupt header / decompression bomb
    auto bitmap = std::make_shared<wui::Bitmap>();
    bitmap->width = static_cast<int>(w);
    bitmap->height = static_cast<int>(h);
    bitmap->pixels.resize(static_cast<size_t>(w) * h);
    const UINT stride = w * 4;
    if (FAILED(converter->CopyPixels(nullptr, stride, stride * h,
                                     reinterpret_cast<BYTE*>(bitmap->pixels.data()))))
        return nullptr;
    return bitmap;
}

} // namespace pent
