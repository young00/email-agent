// In-memory PNG/JPEG reader for the isolated attachment worker on Windows x64.
#define NOMINMAX
#include <windows.h>
#include <wincodec.h>
#include <wrl/client.h>
#include <winrt/Windows.Foundation.Collections.h>
#include <winrt/Windows.Globalization.h>
#include <winrt/Windows.Graphics.Imaging.h>
#include <winrt/Windows.Media.Ocr.h>
#include <winrt/Windows.Storage.Streams.h>

#include <cstdint>
#include <cstring>
#include <string>
#include <thread>
#include <vector>

namespace {
using Microsoft::WRL::ComPtr;
using winrt::check_hresult;
using winrt::Windows::Media::Ocr::OcrEngine;

// Only the dedicated reader opts in. Avoid COM object destruction from
// DLL thread-detach callbacks, where running COM code can deadlock.
struct Reader { OcrEngine engine{nullptr}; };
thread_local Reader* reader_context = nullptr;

constexpr uint32_t max_bytes = 15 * 1024 * 1024;
constexpr uint64_t max_pixels = 16'000'000;
enum Result { recognized = 0, decoded = 1, invalid = 2, insufficient_space = 3 };

// Restrict decoding to the two Windows codecs. No filename, codec discovery,
// shell preview handler or external resource is involved.
std::vector<uint8_t> decode(const uint8_t* bytes, uint32_t len, const CLSID& codec,
                            uint32_t& width, uint32_t& height) {
    ComPtr<IWICImagingFactory> factory;
    check_hresult(CoCreateInstance(CLSID_WICImagingFactory, nullptr, CLSCTX_INPROC_SERVER,
                                    IID_PPV_ARGS(&factory)));
    ComPtr<IWICStream> stream;
    check_hresult(factory->CreateStream(&stream));
    // IWICStream takes a mutable pointer even for read-only decoding.
    check_hresult(stream->InitializeFromMemory(const_cast<BYTE*>(bytes), len));
    ComPtr<IWICBitmapDecoder> decoder;
    check_hresult(CoCreateInstance(codec, nullptr, CLSCTX_INPROC_SERVER, IID_PPV_ARGS(&decoder)));
    check_hresult(decoder->Initialize(stream.Get(), WICDecodeMetadataCacheOnDemand));
    ComPtr<IWICBitmapFrameDecode> frame;
    check_hresult(decoder->GetFrame(0, &frame));
    check_hresult(frame->GetSize(&width, &height));
    if (!width || !height || uint64_t(width) * height > max_pixels)
        throw winrt::hresult_invalid_argument();

    ComPtr<IWICFormatConverter> converter;
    check_hresult(factory->CreateFormatConverter(&converter));
    check_hresult(converter->Initialize(frame.Get(), GUID_WICPixelFormat32bppRGBA,
                                        WICBitmapDitherTypeNone, nullptr, 0, WICBitmapPaletteTypeCustom));
    std::vector<uint8_t> pixels(width * height * 4);
    check_hresult(converter->CopyPixels(nullptr, width * 4, static_cast<UINT>(pixels.size()),
                                         pixels.data()));
    return pixels;
}

Result recognize(const std::vector<uint8_t>& rgba, uint32_t w, uint32_t h,
                 wchar_t* output, uint32_t capacity) {
    using namespace winrt::Windows::Graphics::Imaging;
    const auto limit = OcrEngine::MaxImageDimension();
    if (w > limit || h > limit) return decoded;
    OcrEngine local{nullptr};
    auto& engine = reader_context ? reader_context->engine : local;
    if (!engine) engine = OcrEngine::TryCreateFromUserProfileLanguages();
    if (!engine) return decoded;

    // OCR sees the image on a white background, including transparent text.
    std::vector<uint8_t> gray(w * h);
    for (size_t i = 0; i < gray.size(); ++i) {
        const auto* p = &rgba[4 * i];
        const int y = (77 * p[0] + 150 * p[1] + 29 * p[2] + 128) >> 8;
        gray[i] = static_cast<uint8_t>(255 - ((255 - y) * p[3] + 127) / 255);
    }
    winrt::Windows::Storage::Streams::DataWriter writer;
    writer.WriteBytes(gray);
    auto bitmap = SoftwareBitmap::CreateCopyFromBuffer(writer.DetachBuffer(),
                                                       BitmapPixelFormat::Gray8, w, h);
    auto result = engine.RecognizeAsync(bitmap).get();
    std::wstring text;
    for (const auto& line : result.Lines()) {
        if (!text.empty()) text += L'\n';
        const auto value = line.Text();
        if (text.size() + value.size() >= capacity) return insufficient_space;
        text.append(value.c_str(), value.size());
    }
    std::memcpy(output, text.c_str(), (text.size() + 1) * sizeof(wchar_t));
    return recognized;
}
} // namespace

// Optional lifecycle for repeated calls on one MTA thread. Pair each
// successful start with stop on the same thread before unloading the DLL.
extern "C" __declspec(dllexport) int __cdecl start_image_reader() noexcept {
    if (reader_context || FAILED(RoInitialize(RO_INIT_MULTITHREADED))) return 1;
    try {
        reader_context = new Reader;
        return 0;
    } catch (...) {
        RoUninitialize();
        return 1;
    }
}

extern "C" __declspec(dllexport) void __cdecl stop_image_reader() noexcept {
    if (!reader_context) return;
    delete reader_context;
    reader_context = nullptr;
    RoUninitialize();
}

// C ABI. capacity includes the terminating UTF-16 NUL. The caller owns all
// buffers. 0 = OCR completed, 1 = pixels only, 2 = invalid, 3 = output too small.
extern "C" __declspec(dllexport) int __cdecl read_image(
    const uint8_t* bytes, uint32_t len, int ocr, uint32_t* width, uint32_t* height,
    uint64_t* hash, wchar_t* text, uint32_t capacity) noexcept {
    if (text && capacity) text[0] = L'\0';
    if (!width || !height || !hash) return invalid;
    *width = *height = 0;
    *hash = 0;
    if (!bytes || len < 3 || len > max_bytes || (ocr && (!text || !capacity))) return invalid;
    const bool png = len >= 8 && !std::memcmp(bytes, "\x89PNG\r\n\x1a\n", 8);
    if (!png && std::memcmp(bytes, "\xff\xd8\xff", 3)) return invalid;
    // WIC may return a partial bitmap for truncated input. Require an IEND
    // chunk or JPEG EOI after the image, allowing only padding after it.
    while (len && (bytes[len - 1] == 0 || bytes[len - 1] == '\r' || bytes[len - 1] == '\n' ||
                   bytes[len - 1] == ' ' || bytes[len - 1] == '\t')) --len;
    if (png) {
        constexpr uint8_t iend[] = {0, 0, 0, 0, 'I', 'E', 'N', 'D', 0xae, 0x42, 0x60, 0x82};
        if (len < sizeof iend || std::memcmp(bytes + len - sizeof iend, iend, sizeof iend))
            return invalid;
    } else if (len < 5 || bytes[len - 2] != 0xff || bytes[len - 1] != 0xd9) {
        return invalid;
    }

    // The calling thread may already belong to Outlook's STA. WIC accepts
    // either apartment. Balance only the COM initialization we own.
    const HRESULT hr = CoInitializeEx(nullptr, COINIT_MULTITHREADED);
    if (FAILED(hr) && hr != RPC_E_CHANGED_MODE) return invalid;
    std::vector<uint8_t> pixels;
    uint32_t w = 0, h = 0;
    try {
        pixels = decode(bytes, len, png ? CLSID_WICPngDecoder : CLSID_WICJpegDecoder, w, h);
    } catch (...) {
        if (SUCCEEDED(hr)) CoUninitialize();
        return invalid;
    }
    if (SUCCEEDED(hr)) CoUninitialize();

    // FNV-1a over RGB only, in top-to-bottom row order, with no row padding.
    uint64_t digest = 0xcbf29ce484222325ULL;
    for (size_t i = 0; i < pixels.size(); i += 4)
        for (size_t j = 0; j != 3; ++j) digest = (digest ^ pixels[i + j]) * 0x100000001b3ULL;
    *width = w;
    *height = h;
    *hash = digest;
    if (!ocr) return decoded;

    if (reader_context) {
        try {
            return recognize(pixels, w, h, text, capacity);
        } catch (...) {
            reader_context->engine = nullptr;
            return decoded;
        }
    }

    // Waiting on a WinRT async operation requires an MTA. A missing local
    // recognizer, language pack or runtime leaves pixel results available.
    Result status = decoded;
    try {
        std::thread worker([&] {
            if (FAILED(RoInitialize(RO_INIT_MULTITHREADED))) return;
            try {
                status = recognize(pixels, w, h, text, capacity);
            } catch (...) {
                status = decoded;
            }
            RoUninitialize();
        });
        worker.join();
    } catch (...) {
        return decoded;
    }
    return status;
}
