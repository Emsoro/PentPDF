// PentPdf entry point. Registers the custom WAML element, PDFium and the OS
// services, then hands the window to Werfs' shared SampleHost.
#include "AnnotationStore.h"
#include "DocumentView.h"
#include "D2DRender.h"
#include "DocxDocument.h"
#include "FileDialog.h"
#include "PagePrintRenderer.h"
#include "Navigation.h"
#include "PdfDocument.h"
#include "PentResource.h"
#include "Printer.h"
#include "ReaderVm.h"
#include "SampleHost.h"
#include "Widget.h"
#include "XlsxDocument.h"

#include <windows.h>
#include <shellapi.h>

#include <algorithm>
#include <chrono>
#include <cmath>
#include <deque>
#include <cstdio>
#include <functional>
#include <memory>
#include <string>
#include <thread>
#include <vector>

namespace {

std::shared_ptr<pent::ReaderVm> g_vm;
std::unique_ptr<wui::IFileDialogService> g_dialogs;
std::wstring g_fixtureNote;
std::wstring g_docxSpanDump;
std::deque<std::wstring> g_pendingFiles;
wui::Widget* g_root = nullptr;
wui::OutlineView* g_sideOutline = nullptr;
pent::DocumentView* g_readerView = nullptr;
std::unique_ptr<wui::IPropertyObserver> g_outlineObserver;

// Minimal JSON string escaping for the development-only DOCX span dump.
std::string JsonEscapeUtf8(const std::string& s) {
    std::string out;
    for (unsigned char c : s) {
        switch (c) {
        case '"': out += "\\\""; break;
        case '\\': out += "\\\\"; break;
        case '\b': out += "\\b"; break;
        case '\f': out += "\\f"; break;
        case '\n': out += "\\n"; break;
        case '\r': out += "\\r"; break;
        case '\t': out += "\\t"; break;
        default:
            if (c < 0x20) {
                static const char kHex[] = "0123456789abcdef";
                out += "\\u00";
                out += kHex[c >> 4];
                out += kHex[c & 0xF];
            } else {
                out += static_cast<char>(c);
            }
        }
    }
    return out;
}

class PropertyRelay final : public wui::IPropertyObserver {
public:
    explicit PropertyRelay(std::function<void(const wui::Value&)> cb) : cb_(std::move(cb)) {}
    void OnSourceChanged(const wui::Value& value) override { if (cb_) cb_(value); }
private:
    std::function<void(const wui::Value&)> cb_;
};

// OutlineView's handle is a single size_t. XLSX uses the top bit to mark a
// sheet switch; page targets keep using the plain value.
constexpr size_t kSheetEntryFlag = size_t(1) << 31;

void AppendOutlineBranch(const std::shared_ptr<pent::OutlineNode>& node, int level,
                         std::vector<wui::OutlineEntry>& out, bool sheetNav) {
    if (!node) return;
    const int target = node->target > 0 ? node->target : 0;
    size_t handle = static_cast<size_t>(target);
    if (sheetNav && node->chapter >= 0)
        handle = kSheetEntryFlag | static_cast<size_t>(node->chapter);
    out.push_back({node->TreeTitle(), level, handle});
    if (!node->IsExpanded.Get()) return;
    for (const auto& child : node->Children())
        AppendOutlineBranch(child, level + 1, out, sheetNav);
}

// The side pane is WAML-declared but model-backed (like Werfs' Navigation panes),
// so it is filled here whenever the active outline or its expansion changes.
void RefreshSideOutline() {
    if (!g_vm || !g_sideOutline) return;
    std::vector<wui::OutlineEntry> entries;
    auto list = std::dynamic_pointer_cast<wui::ObservableList<pent::OutlineNode>>(
        g_vm->Outline.Get());
    auto book = pent::AsBook(g_vm->Book.Get());
    const bool sheetNav = book && book->doc && book->doc->Format() == L"xlsx";
    if (list) {
        for (size_t i = 0; i < list->Count(); ++i)
            AppendOutlineBranch(list->At(i), 0, entries, sheetNav);
    }
    g_sideOutline->SetEntries(std::move(entries));
}

bool TitleBarDragArea(const wui::Point& point) {
    if (!g_root) return true;
    wui::Widget* hit = g_root->HitTest(point);
    return hit == nullptr || !hit->Focusable();
}

// The host sizes the first window in DIPs. 1440x900 becomes 2880x1800 px on a
// 200% display, which can swallow the taskbar before any placement is known.
// Cap the initial DIPs to the primary monitor's work area (Werfs sets the same
// DPI awareness a moment later; doing it here keeps the measurement honest).
void LimitInitialWindowSize(sample::HostOptions& options) {
    SetProcessDpiAwarenessContext(DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2);
    MONITORINFO info{};
    info.cbSize = sizeof(info);
    if (!GetMonitorInfoW(MonitorFromPoint(POINT{0, 0}, MONITOR_DEFAULTTOPRIMARY), &info))
        return;
    const UINT dpi = GetDpiForSystem();
    const float scale = dpi > 0 ? static_cast<float>(dpi) / 96.0f : 1.0f;
    const float workW = static_cast<float>(info.rcWork.right - info.rcWork.left) / scale;
    const float workH = static_cast<float>(info.rcWork.bottom - info.rcWork.top) / scale;
    constexpr float kMarginDip = 48.0f;
    options.widthDip = std::min(options.widthDip, std::max(320.0f, workW - kMarginDip));
    options.heightDip = std::min(options.heightDip, std::max(240.0f, workH - kMarginDip));
}

bool HasSwitch(const wchar_t* text) {
    return wcsstr(GetCommandLineW(), text) != nullptr;
}

// Compare the full suffix including the dot: ".pdf" is four characters, so
// slicing a fixed five characters would silently reject every PDF.
bool IsDocumentPath(const std::wstring& path) {
    const auto endsWith = [&](const wchar_t* suffix) {
        const size_t n = wcslen(suffix);
        return path.size() >= n && _wcsicmp(path.c_str() + path.size() - n, suffix) == 0;
    };
    return endsWith(L".pdf") || endsWith(L".epub") || endsWith(L".docx") || endsWith(L".xlsx");
}

// One document per frame keeps a large drop from monopolising the UI thread.
// Every LoadPath parses a whole PDF/EPUB and builds its caches, so a for-loop
// over the drop list is exactly the freeze the user sees.
bool PumpPendingFiles() {
    if (!g_vm || g_pendingFiles.empty()) return false;
    const std::wstring path = std::move(g_pendingFiles.front());
    g_pendingFiles.pop_front();
    std::wstring error;
    if (!g_vm->LoadPath(path, error)) g_vm->StatusText.Set(L"Cannot open: " + error);
    return true;
}

wui::Color Rgb(uint32_t argb) {
    return wui::Color{static_cast<float>((argb >> 16) & 0xFF) / 255.0f,
                      static_cast<float>((argb >> 8) & 0xFF) / 255.0f,
                      static_cast<float>(argb & 0xFF) / 255.0f,
                      static_cast<float>((argb >> 24) & 0xFF) / 255.0f};
}

// Vokonote-inspired palette: navy + lime + white cards. Two full palettes so
// the theme toggle still works with the host's paletteProvider hook.
wui::ThemePalette DesignPalette(bool dark) {
    wui::ThemePalette p{};
    auto set = [&](wui::Token token, uint32_t argb) {
        p.colors[static_cast<int>(token)] = Rgb(argb);
    };
    if (!dark) {
        set(wui::Token::AppBackground, 0xFFE8EAF4);
        set(wui::Token::CardBackground, 0xFFFFFFFF);
        set(wui::Token::CardBorder, 0xFFE9EBF3);
        set(wui::Token::TextPrimary, 0xFF23273D);
        set(wui::Token::TextSecondary, 0xFF7E849B);
        set(wui::Token::TextDisabled, 0xFFA6ABBE);
        set(wui::Token::Accent, 0xFF9FD900);
        set(wui::Token::TextOnAccent, 0xFF1B203C);
        set(wui::Token::ControlFill, 0xFFF1F3F9);
        set(wui::Token::ControlFillHover, 0xFFE8EAF4);
        set(wui::Token::ControlFillPressed, 0xFFD9DDE9);
        set(wui::Token::Selection, 0x66C9FF1A);
    } else {
        set(wui::Token::AppBackground, 0xFF1B203C);
        set(wui::Token::CardBackground, 0xFF232949);
        set(wui::Token::CardBorder, 0xFF303761);
        set(wui::Token::TextPrimary, 0xFFF5F6FF);
        set(wui::Token::TextSecondary, 0xFFB9BFD8);
        set(wui::Token::TextDisabled, 0xFF7E849B);
        set(wui::Token::Accent, 0xFFC9FF1A);
        set(wui::Token::TextOnAccent, 0xFF1B203C);
        set(wui::Token::ControlFill, 0xFF303761);
        set(wui::Token::ControlFillHover, 0xFF3A426F);
        set(wui::Token::ControlFillPressed, 0xFF454E80);
        set(wui::Token::Selection, 0x66C9FF1A);
    }
    return p;
}

const wui::ThemePalette g_lightPalette = DesignPalette(false);
const wui::ThemePalette g_darkPalette = DesignPalette(true);

// In --selftest mode, exercising PDFium matters as much as compiling the markup.
// Look for a fixture next to the exe, one level up, or in the source tree.
std::wstring FindFixture(const wchar_t* name) {
    wchar_t exe[MAX_PATH]{};
    GetModuleFileNameW(nullptr, exe, MAX_PATH);
    std::wstring dir(exe);
    const size_t slash = dir.find_last_of(L"\\/");
    if (slash != std::wstring::npos) dir.resize(slash);
    const std::wstring rels[] = {
        std::wstring(L"tests\\fixtures\\") + name,
        std::wstring(L"..\\tests\\fixtures\\") + name,
        std::wstring(L"..\\..\\tests\\fixtures\\") + name,
    };
    for (const auto& rel : rels) {
        const std::wstring path = dir + L"\\" + rel;
        if (GetFileAttributesW(path.c_str()) != INVALID_FILE_ATTRIBUTES) return path;
    }
    return {};
}

void WriteBmpFile(const std::wstring& path, const wui::Bitmap& bitmap) {
    if (!bitmap.Valid()) return;
    BITMAPFILEHEADER fileHeader{};
    BITMAPINFOHEADER infoHeader{};
    infoHeader.biSize = sizeof(infoHeader);
    infoHeader.biWidth = bitmap.width;
    infoHeader.biHeight = -bitmap.height;
    infoHeader.biPlanes = 1;
    infoHeader.biBitCount = 32;
    infoHeader.biCompression = BI_RGB;
    infoHeader.biSizeImage = static_cast<DWORD>(bitmap.width * bitmap.height * 4);
    fileHeader.bfType = 0x4D42;
    fileHeader.bfOffBits = sizeof(fileHeader) + sizeof(infoHeader);
    fileHeader.bfSize = fileHeader.bfOffBits + infoHeader.biSizeImage;
    FILE* file = nullptr;
    if (_wfopen_s(&file, path.c_str(), L"wb") != 0 || !file) return;
    std::fwrite(&fileHeader, 1, sizeof(fileHeader), file);
    std::fwrite(&infoHeader, 1, sizeof(infoHeader), file);
    // 0xAARRGGBB in memory is B,G,R,A on little-endian, which is BMP 32-bit BI_RGB.
    std::fwrite(bitmap.pixels.data(), sizeof(uint32_t), bitmap.pixels.size(), file);
    std::fclose(file);
}

std::string MakeLandscapePdf() {
    const std::string content =
        "BT /F1 48 Tf 72 300 Td (LANDSCAPE PRINT TEST) Tj ET\n"
        "0 0 1 RG 8 w 20 20 752 572 re S\n"
        "1 0 0 RG 4 w 60 60 m 732 552 l S\n";
    const std::vector<std::string> objects = {
        "<< /Type /Catalog /Pages 2 0 R >>",
        "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
        "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 792 612] "
        "/Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >>",
        "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
        "<< /Length " + std::to_string(content.size()) + " >>\nstream\n" + content + "endstream",
    };
    std::string pdf = "%PDF-1.4\n";
    std::vector<size_t> offsets;
    for (size_t i = 0; i < objects.size(); ++i) {
        offsets.push_back(pdf.size());
        pdf += std::to_string(i + 1) + " 0 obj\n" + objects[i] + "\nendobj\n";
    }
    const size_t xref = pdf.size();
    pdf += "xref\n0 " + std::to_string(objects.size() + 1) + "\n0000000000 65535 f \n";
    for (size_t offset : offsets) {
        char line[32]{};
        sprintf_s(line, "%010zu 00000 n \n", offset);
        pdf += line;
    }
    pdf += "trailer\n<< /Size " + std::to_string(objects.size() + 1) +
           " /Root 1 0 R >>\nstartxref\n" + std::to_string(xref) + "\n%%EOF\n";
    return pdf;
}

// --printtest: sends real jobs to "Microsoft Print to PDF" with an explicit
// output path, then re-opens the produced PDFs and renders previews. Kept out
// of --selftest because it depends on a specific printer being installed.
int RunPrintTest() {
    // SampleHost normally installs DirectWrite text metrics before any document
    // is laid out; the standalone print test must do the same or DOCX layout
    // falls back to the crude no-DWrite estimates and disagrees with rendering.
    wui::DWriteTextService textService;
    wui::TextSystem::Set(&textService);
    wchar_t tmp[MAX_PATH]{};
    GetTempPathW(MAX_PATH, tmp);
    const std::wstring dir = std::wstring(tmp) + L"pentpdf_printtest";
    CreateDirectoryW(dir.c_str(), nullptr);
    std::wstring log;
    auto note = [&](const std::wstring& line) { log += line + L"\r\n"; };

    std::wstring pdfPrinter;
    for (const auto& printer : pent::printing::ListPrinters()) {
        note(L"printer: " + printer.name + (printer.isDefault ? L" (default)" : L"") +
             L" duplex=" + std::to_wstring(pent::printing::PrinterSupportsDuplex(printer.name)));
        if (_wcsicmp(printer.name.c_str(), L"Microsoft Print to PDF") == 0)
            pdfPrinter = printer.name;
    }
    if (pdfPrinter.empty()) {
        note(L"FAIL: Microsoft Print to PDF not installed");
        FILE* file = nullptr;
        if (_wfopen_s(&file, (dir + L"\\printtest.log").c_str(), L"w, ccs=UTF-8") == 0 && file) {
            std::fwprintf(file, L"%ls", log.c_str());
            std::fclose(file);
        }
        return 2;
    }

    auto fileSize = [](const std::wstring& path) -> long long {
        WIN32_FILE_ATTRIBUTE_DATA data{};
        if (!GetFileAttributesExW(path.c_str(), GetFileExInfoStandard, &data)) return -1;
        return (static_cast<long long>(data.nFileSizeHigh) << 32) | data.nFileSizeLow;
    };

    // 1) PDF fixture, single page.
    {
        std::wstring error;
        auto pdf = std::make_shared<pent::PdfDocument>();
        const std::wstring src = FindFixture(L"sample.pdf");
        const std::wstring out = dir + L"\\pdf_sample.pdf";
        DeleteFileW(out.c_str());
        pent::printing::JobOptions options;
        options.printer = pdfPrinter;
        options.documentName = L"sample.pdf";
        options.outputPath = out;
        pent::PrintJobState state;
        bool ok = pdf->Open(src, error);
        if (ok) ok = pent::ExecutePrintJob(pdf, options, {1}, state, error);
        const long long bytes = fileSize(out);
        int pages = 0;
        if (ok) {
            auto check = std::make_shared<pent::PdfDocument>();
            std::wstring checkError;
            if (check->Open(out, checkError)) {
                pages = check->PageCount();
                const auto page = check->RenderPage(1, 1.0f, 1.5f);
                if (page) WriteBmpFile(dir + L"\\pdf_sample_page1.bmp", page->bitmap);
            }
        }
        note(L"pdf sample: ok=" + std::to_wstring(ok) + L" bytes=" +
             std::to_wstring(bytes) + L" pages=" + std::to_wstring(pages) +
             L" error=" + error);
    }

    // 2) Multi-page PDF with a subset range.
    {
        std::wstring error;
        auto pdf = std::make_shared<pent::PdfDocument>();
        const std::wstring src = FindFixture(L"multi.pdf");
        const std::wstring out = dir + L"\\pdf_multi_subset.pdf";
        DeleteFileW(out.c_str());
        bool ok = pdf->Open(src, error);
        const int sourcePages = ok ? pdf->PageCount() : 0;
        pent::printing::JobOptions options;
        options.printer = pdfPrinter;
        options.documentName = L"multi.pdf";
        options.outputPath = out;
        pent::PrintJobState state;
        std::vector<int> pages;
        if (ok) {
            std::vector<int> parsed;
            if (pent::printing::ParsePageRange(L"2-3", sourcePages, parsed, error))
                pages = parsed;
            else
                ok = false;
        }
        if (ok) ok = pent::ExecutePrintJob(pdf, options, pages, state, error);
        int outPages = 0;
        if (ok) {
            auto check = std::make_shared<pent::PdfDocument>();
            std::wstring checkError;
            if (check->Open(out, checkError)) outPages = check->PageCount();
        }
        note(L"pdf multi: sourcePages=" + std::to_wstring(sourcePages) + L" selected=" +
             std::to_wstring(pages.size()) + L" ok=" + std::to_wstring(ok) +
             L" outPages=" + std::to_wstring(outPages) + L" error=" + error);
    }

    // 3) DOCX laid out at paper size, rendered offscreen through Direct2D.
    {
        std::wstring error;
        auto docx = std::make_shared<pent::DocxDocument>();
        const std::wstring src = FindFixture(L"sample.docx");
        const std::wstring out = dir + L"\\docx_sample.pdf";
        DeleteFileW(out.c_str());
        bool ok = docx->Open(src, error);
        int sourcePages = 0;
        if (ok) {
            docx->LayoutForPrint();
            sourcePages = docx->PageCount();
        }
        pent::printing::JobOptions options;
        options.printer = pdfPrinter;
        options.documentName = L"sample.docx";
        options.outputPath = out;
        pent::PrintJobState state;
        std::vector<int> pages;
        const int wanted = std::min(2, sourcePages);
        for (int i = 1; i <= wanted; ++i) pages.push_back(i);
        if (ok && !pages.empty()) ok = pent::ExecutePrintJob(docx, options, pages, state, error);
        int outPages = 0;
        const long long bytes = fileSize(out);
        if (ok) {
            auto check = std::make_shared<pent::PdfDocument>();
            std::wstring checkError;
            if (check->Open(out, checkError)) {
                outPages = check->PageCount();
                const auto page = check->RenderPage(1, 1.0f, 1.5f);
                if (page) WriteBmpFile(dir + L"\\docx_sample_page1.bmp", page->bitmap);
            }
        }
        note(L"docx sample: sourcePages=" + std::to_wstring(sourcePages) + L" selected=" +
             std::to_wstring(pages.size()) + L" ok=" + std::to_wstring(ok) +
             L" outPages=" + std::to_wstring(outPages) + L" bytes=" + std::to_wstring(bytes) +
             L" error=" + error);
    }

    // 4) Landscape PDF on portrait paper: checks automatic 90-degree rotation.
    {
        const std::wstring src = dir + L"\\landscape.pdf";
        const std::string pdfBytes = MakeLandscapePdf();
        FILE* file = nullptr;
        if (_wfopen_s(&file, src.c_str(), L"wb") == 0 && file) {
            std::fwrite(pdfBytes.data(), 1, pdfBytes.size(), file);
            std::fclose(file);
        }
        std::wstring error;
        auto pdf = std::make_shared<pent::PdfDocument>();
        const std::wstring out = dir + L"\\pdf_landscape.pdf";
        DeleteFileW(out.c_str());
        bool ok = pdf->Open(src, error);
        const wui::Size sourceSize = ok ? pdf->PageSize(1, 1.0f) : wui::Size{};
        pent::printing::JobOptions options;
        options.printer = pdfPrinter;
        options.documentName = L"landscape.pdf";
        options.outputPath = out;
        pent::PrintJobState state;
        if (ok) ok = pent::ExecutePrintJob(pdf, options, {1}, state, error);
        std::wstring outSize;
        if (ok) {
            auto check = std::make_shared<pent::PdfDocument>();
            std::wstring checkError;
            if (check->Open(out, checkError)) {
                const wui::Size sz = check->PageSize(1, 1.0f);
                outSize = std::to_wstring(static_cast<int>(sz.w)) + L"x" +
                          std::to_wstring(static_cast<int>(sz.h));
                const auto page = check->RenderPage(1, 1.0f, 1.5f);
                if (page) WriteBmpFile(dir + L"\\pdf_landscape_page1.bmp", page->bitmap);
            }
        }
        note(L"pdf landscape: ok=" + std::to_wstring(ok) + L" sourceSize=" +
             std::to_wstring(static_cast<int>(sourceSize.w)) + L"x" +
             std::to_wstring(static_cast<int>(sourceSize.h)) + L" outSize=" + outSize +
             L" error=" + error);
    }

    note(L"log=" + dir + L"\\printtest.log");
    FILE* file = nullptr;
    if (_wfopen_s(&file, (dir + L"\\printtest.log").c_str(), L"w, ccs=UTF-8") == 0 && file) {
        std::fwprintf(file, L"%ls", log.c_str());
        std::fclose(file);
    }
    return 0;
}

} // namespace

int WINAPI wWinMain(HINSTANCE instance, HINSTANCE, PWSTR, int) {
    pent::RegisterReaderTypes(); // must precede RunSample: it compiles the markup
    pent::InitPdfium();
    if (HasSwitch(L"--printtest")) return RunPrintTest();

    // Redirect the settings store before the VM reads it: the selftest must not
    // pollute the user's real reading history in %USERPROFILE%\.pentpdf.
    if (HasSwitch(L"--selftest")) {
        wchar_t tmpDir[MAX_PATH]{};
        GetTempPathW(MAX_PATH, tmpDir);
        pent::SettingsStore::SetDirectory(std::wstring(tmpDir) + L"pentpdf_selftest_settings");
    }

    g_vm = std::make_shared<pent::ReaderVm>();
    g_outlineObserver = std::make_unique<PropertyRelay>(
        [](const wui::Value&) { RefreshSideOutline(); });
    g_vm->OutlineRevision.Subscribe(g_outlineObserver.get());
    g_dialogs.reset(wui::CreateWin32FileDialogService());
    wui::SetFileDialogService(g_dialogs.get());
    g_vm->SetDialogService(g_dialogs.get());

    // Optional direct open: PentPdf.exe --doc=<file.pdf>. A switch form is
    // required because SampleHost treats any bare argument as a WAML path.
    bool explicitDoc = false;
    {
        int argc = 0;
        LPWSTR* argv = CommandLineToArgvW(GetCommandLineW(), &argc);
        if (argv) {
            for (int i = 1; i < argc; ++i) {
                const std::wstring arg(argv[i]);
                constexpr const wchar_t* kPrefix = L"--doc=";
                if (arg.rfind(kPrefix, 0) == 0) {
                    std::wstring error;
                    const std::wstring path = arg.substr(6);
                    if (g_vm->LoadPath(path, error)) {
                        g_fixtureNote = L"opened: " + path;
                        explicitDoc = true;
                    }
                    break;
                }
                // Bare arguments are files dropped onto the exe icon. SampleHost
                // only forwards the first one, so queue all of them here and let
                // onFrame open them one at a time instead of blocking startup.
                if (!arg.empty() && arg[0] != L'-' && IsDocumentPath(arg)) {
                    g_pendingFiles.push_back(arg);
                    explicitDoc = true;
                }
            }
            LocalFree(argv);
        }
    }

    // Default launch resumes the last session. An explicit --doc and the
    // selftest both open their own fixture, so they must not get a second tab.
    if (!explicitDoc && !HasSwitch(L"--selftest")) g_vm->RestoreLastSession();

    if (HasSwitch(L"--selftest")) {
        std::wstring fixture = FindFixture(L"sample.pdf");
        if (!fixture.empty()) {
            std::wstring error;
            if (!g_vm->LoadPath(fixture, error)) {
                g_fixtureNote = L"pdf fixture failed: " + error;
            } else {
                auto book = pent::AsBook(g_vm->Book.Get());
                if (book && book->doc) {
                    const auto page = book->doc->RenderPage(1, 1.0f, 1.0f);
                    const auto text = book->doc->TextForRange(1, 0, 7);
                    g_fixtureNote = L"pdf fixture: " + fixture +
                                    L", pages=" + std::to_wstring(book->doc->PageCount()) +
                                    L", spans=" + std::to_wstring(page ? page->spans.size() : 0) +
                                    L", pixels=" + std::to_wstring(page ? page->bitmap.pixels.size() : 0) +
                                    L", text='" + text + L"'";

                    // Printing: page-range parsing and the print dialog state.
                    std::vector<int> rangePages;
                    std::wstring rangeError;
                    const bool rangeParsed =
                        pent::printing::ParsePageRange(L"1-3,3,5", 5, rangePages, rangeError) &&
                        rangePages == std::vector<int>({1, 2, 3, 5}) &&
                        pent::printing::FormatPageRanges(rangePages) == L"1-3,5" &&
                        !pent::printing::ParsePageRange(L"0", 5, rangePages, rangeError) &&
                        !pent::printing::ParsePageRange(L"4-2", 5, rangePages, rangeError) &&
                        !pent::printing::ParsePageRange(L"1-9", 5, rangePages, rangeError);
                    g_vm->OpenPrint();
                    bool printDialog = g_vm->PrintOpen.Get() && g_vm->PrintRangeAll.Get() &&
                                       g_vm->PrintRangeValid.Get();
                    if (printDialog) {
                        g_vm->PrintRangeCustom.Set(true);
                        g_vm->PrintRangeText.Set(L"1");
                        printDialog = g_vm->PrintRangeCustom.Get() && !g_vm->PrintRangeAll.Get() &&
                                      g_vm->PrintRangeValid.Get() &&
                                      g_vm->PrintRangeHint.Get().find(L"将打印 1 页") !=
                                          std::wstring::npos;
                        g_vm->PrintRangeText.Set(L"2-9");
                        printDialog = printDialog && !g_vm->PrintRangeValid.Get() &&
                                      !g_vm->PrintRangeError.Get().empty();
                        g_vm->PrintRangeCurrent.Set(true);
                        printDialog = printDialog && g_vm->PrintRangeCurrent.Get() &&
                                      !g_vm->PrintRangeCustom.Get() &&
                                      g_vm->PrintRangeValid.Get() &&
                                      g_vm->PrintRangeHint.Get().find(L"将打印 1 页") !=
                                          std::wstring::npos;
                        g_vm->ClosePrint();
                        printDialog = printDialog && !g_vm->PrintOpen.Get();
                    }
                    g_fixtureNote += L", printRange=" + std::to_wstring(rangeParsed) +
                                     L", printDialog=" + std::to_wstring(printDialog);

                    // Full-text search: find a known word in the fixture and step
                    // to the first hit (also exercises search -> page jump).
                    g_vm->SearchText.Set(L"PentPdf");
                    const bool searchDebounced = g_vm->SearchCountText.Get().empty();
                    const bool searchButtonsShown = g_vm->SearchActive.Get();
                    g_vm->CommitSearch();
                    const std::wstring searchCount = g_vm->SearchCountText.Get();
                    g_vm->NextSearchHit();
                    const int searchPage = g_vm->PageIndex.Get();
                    g_vm->SearchText.Set(L"");
                    const bool searchButtonsHidden = !g_vm->SearchActive.Get();
                    g_fixtureNote += L", search='" + searchCount + L"' page=" +
                                     std::to_wstring(searchPage) + L", searchButtons=" +
                                     std::to_wstring(searchButtonsShown && searchButtonsHidden) +
                                     L", searchDebounce=" + std::to_wstring(searchDebounced);

                    // Exercise annotation auto-save, clear-all and close-confirm headlessly.
                    wchar_t tmpDir[MAX_PATH]{};
                    GetTempPathW(MAX_PATH, tmpDir);
                    const std::wstring sidecar = std::wstring(tmpDir) + L"pentpdf_selftest.json";
                    DeleteFileW(sidecar.c_str());
                    book->annotations->SetSidecar(sidecar);
                    auto persistedCount = [&] {
                        auto probe = std::make_shared<pent::AnnotationStore>();
                        probe->SetSidecar(sidecar);
                        probe->Load();
                        return probe->Count();
                    };
                    auto select = [&] {
                        book->selection.page = 1;
                        book->selection.start = 0;
                        book->selection.end = 7;
                        book->selection.quads = book->doc->QuadsForRange(1, 0, 7);
                        book->selection.text = book->doc->TextForRange(1, 0, 7);
                    };
                    select(); g_vm->HighlightSelection();
                    const int savedCount = persistedCount();
                    const bool highlightAutoSaved = !g_vm->IsDirty.Get() &&
                                                    !book->annotations->IsDirty() &&
                                                    savedCount == 1;
                    book->annotations->Load();

                    // An ink stroke is committed by DocumentView, which bumps
                    // AnnotationChangedSeq after adding it to the store.
                    auto ink = std::make_shared<pent::Annotation>(pent::AnnotationStore::NewId());
                    ink->kind = pent::AnnotationKind::Ink;
                    ink->format = book->doc->Format();
                    ink->fileKey = g_vm->ActivePath.Get();
                    ink->page = 1;
                    ink->points.push_back({1.0f, 1.0f});
                    ink->points.push_back({9.0f, 9.0f});
                    ink->strokeWidth = 2.2f;
                    ink->color = 0xFF2563EB;
                    ink->createdAt = L"selftest";
                    book->annotations->Add(ink);
                    g_vm->AnnotationChangedSeq.Set(g_vm->AnnotationChangedSeq.Get() + 1);
                    const bool inkAutoSaved = !g_vm->IsDirty.Get() && persistedCount() == 2;
                    book->annotations->Load();

                    // Force a stale store without a command so the close-confirm
                    // path still has unsaved data to report.
                    auto pending = std::make_shared<pent::Annotation>(pent::AnnotationStore::NewId());
                    pending->kind = pent::AnnotationKind::Note;
                    pending->page = 1;
                    pending->note = L"unsaved";
                    book->annotations->Add(pending);
                    g_vm->RequestClose();
                    const bool promptShown = g_vm->ClosePromptOpen.Get();
                    g_vm->ClosePromptResult.Set(0); // Cancel: document must survive
                    const bool survived = g_vm->Book.Get() != nullptr;
                    book->annotations->Load(); // discard the forced change

                    select(); g_vm->AddNote();
                    g_vm->NoteDialogText.Set(L"selftest note");
                    g_vm->NoteDialogResult.Set(1); // Save
                    const int afterNote = book->annotations->Count();
                    const bool noteAutoSaved = !g_vm->IsDirty.Get() &&
                                               persistedCount() == afterNote;

                    g_vm->ClearAllAnnotations();
                    const bool clearAll = book->annotations->Count() == 0 &&
                                          persistedCount() == 0 && !g_vm->IsDirty.Get();
                    DeleteFileW(sidecar.c_str());
                    g_fixtureNote += L", annotate=" + std::to_wstring(highlightAutoSaved) +
                                     L"/" + std::to_wstring(savedCount) +
                                     L", inkAutoSave=" + std::to_wstring(inkAutoSaved) +
                                     L", closePrompt=" + std::to_wstring(promptShown) +
                                     L"/" + std::to_wstring(survived) +
                                     L", notes=" + std::to_wstring(afterNote) +
                                     L", noteAutoSave=" + std::to_wstring(noteAutoSaved) +
                                     L", clearAll=" + std::to_wstring(clearAll);

                    // Multi-document tabs: open a second document, then switch back.
                    std::wstring tabError;
                    const bool secondLoaded = g_vm->LoadPath(fixture, tabError);
                    const int tabCount = g_vm->TabCount();
                    auto secondBook = pent::AsBook(g_vm->Book.Get());
                    g_vm->TabSelectedIndex.Set(0);
                    auto restored = pent::AsBook(g_vm->Book.Get());
                    const bool tabSwitchOk = secondLoaded && tabCount == 2 &&
                                             secondBook && secondBook != book && restored == book;
                    g_fixtureNote += L", tabs=" + std::to_wstring(tabCount) +
                                     L", tabSwitch=" + std::to_wstring(tabSwitchOk);

                    // Settings persistence: page flips and the browse mode must land
                    // in the redirected settings store, and a fresh load must see them.
                    g_vm->SetViewMode(2);
                    g_vm->TocVisible.Set(false);
                    g_vm->SideTabIndex.Set(1);
                    const int resumePage = std::min(2, book->doc->PageCount());
                    g_vm->PageIndex.Set(resumePage);
                    {
                        pent::SettingsStore check;
                        check.Load();
                        const bool recentOk = !check.recents.empty() &&
                                              check.recents.front().path == fixture &&
                                              check.recents.front().page == resumePage &&
                                              check.recents.front().viewMode == 2;
                        const bool modeOk = check.viewMode == 2;
                        const bool sideOk = !check.tocVisible && check.sideTabIndex == 1;
                        g_fixtureNote += L", settings=" + std::to_wstring(recentOk && modeOk) +
                                         L", sideState=" + std::to_wstring(sideOk);
                    }

                    // Session restore: a fresh VM must reopen the last document
                    // with its page, browse mode and side panel state intact.
                    {
                        pent::ReaderVm resumed;
                        const bool resumeOk = resumed.RestoreLastSession() &&
                            resumed.ActivePath.Get() == fixture &&
                            resumed.PageIndex.Get() == resumePage &&
                            resumed.ViewMode.Get() == 2 &&
                            resumed.SideTabIndex.Get() == 1 &&
                            !resumed.TocVisible.Get();
                        g_fixtureNote += L", resume=" + std::to_wstring(resumeOk);
                    }

                    // EPUB backend: open the fixture, render its first flow page,
                    // extract text and check the chapter outline.
                    const std::wstring epub = FindFixture(L"sample.epub");
                    if (!epub.empty()) {
                        std::wstring epubError;
                        if (g_vm->LoadPath(epub, epubError)) {
                            auto epubBook = pent::AsBook(g_vm->Book.Get());
                            if (epubBook && epubBook->doc) {
                                const auto epubPage = epubBook->doc->RenderPage(1, 1.0f, 1.0f);
                                const std::wstring epubText = epubBook->doc->TextForRange(1, 0, 8);
                                g_fixtureNote += L", epub='" + epubBook->doc->Format() +
                                                 L"' pages=" + std::to_wstring(epubBook->doc->PageCount()) +
                                                 L", spans=" + std::to_wstring(epubPage ? epubPage->spans.size() : 0) +
                                                 L", flow=" + std::to_wstring(epubPage && epubPage->flow) +
                                                 L", text='" + epubText + L"'";
                                auto outline = std::dynamic_pointer_cast<wui::ObservableList<pent::OutlineNode>>(
                                    g_vm->Outline.Get());
                                g_fixtureNote += L", toc=" + std::to_wstring(outline ? outline->Count() : 0);
                                if (outline) {
                                    for (size_t i = 0; i < outline->Count(); ++i) {
                                        auto node = outline->At(i);
                                        if (node) g_fixtureNote += L" [target=" +
                                            std::to_wstring(node->target) + L"]";
                                    }
                                }
                            }
                        } else {
                            g_fixtureNote += L", epub failed: " + epubError;
                        }
                    }

                    // DOCX backend: use an isolated VM so the tab indices used by
                    // the view checks below stay exactly as before.
                    const std::wstring docx = FindFixture(L"sample.docx");
                    if (!docx.empty()) {
                        std::wstring docxError;
                        pent::ReaderVm docxVm;
                        if (docxVm.LoadPath(docx, docxError)) {
                            auto docxBook = pent::AsBook(docxVm.Book.Get());
                            if (docxBook && docxBook->doc) {
                                const auto docxPage = docxBook->doc->RenderPage(1, 1.0f, 1.0f);
                                const std::wstring docxText = docxBook->doc->TextForRange(1, 0, 8);
                                const auto docxHits = docxBook->doc->SearchAll(L"DOCX");
                                size_t allImages = 0, allRules = 0, styledSpans = 0;
                                float bodyMinX = 1.0e9f, indentedX = -1.0f;
                                float spacedW = -1.0f, plainW = -1.0f;
                                float tightTitleY = -1.0f, tightBodyY = -1.0f;
                                float blankTitleY = -1.0f, blankBodyY = -1.0f;
                                bool badLineStart = false, fallbackOk = false;
                                for (int p = 1; p <= docxBook->doc->PageCount(); ++p) {
                                    auto page = docxBook->doc->RenderPage(p, 1.0f, 1.0f);
                                    if (!page) continue;
                                    allImages += page->images.size();
                                    allRules += page->rules.size();
                                    for (const auto& span : page->spans) {
                                        if (span.index >= 0)
                                            bodyMinX = std::min(bodyMinX, span.rect.x);
                                        if (span.text.find(L"首行缩进段落") != std::wstring::npos)
                                            indentedX = span.rect.x;
                                        if (span.text.rfind(L"\u3000\u3000全角空格对照", 0) == 0)
                                            spacedW = span.rect.w;
                                        else if (span.text.rfind(L"全角空格对照", 0) == 0)
                                            plainW = span.rect.w;
                                        if (span.text.rfind(L"空行对照标题", 0) == 0)
                                            tightTitleY = span.rect.y;
                                        else if (span.text.rfind(L"空行对照正文A", 0) == 0)
                                            tightBodyY = span.rect.y;
                                        else if (span.text.rfind(L"我的植物朋友", 0) == 0)
                                            blankTitleY = span.rect.y;
                                        else if (span.text.rfind(L"空行对照正文B", 0) == 0)
                                            blankBodyY = span.rect.y;
                                        if (span.index >= 0) {
                                            if (span.text.rfind(L"，", 0) == 0 ||
                                                span.text.rfind(L"。", 0) == 0 ||
                                                span.text.rfind(L"、", 0) == 0 ||
                                                span.text.rfind(L"；", 0) == 0 ||
                                                span.text.rfind(L"：", 0) == 0 ||
                                                span.text.rfind(L"？", 0) == 0 ||
                                                span.text.rfind(L"！", 0) == 0)
                                                badLineStart = true;
                                            if (span.text.find(L"缺失字体回退测试") !=
                                                    std::wstring::npos &&
                                                !span.family.empty() &&
                                                span.family != L"NoSuchFont-ZZ")
                                                fallbackOk = true;
                                        }
                                        if (span.italic || span.underline || span.strike ||
                                            span.background || !span.family.empty())
                                            ++styledSpans;
                                    }
                                }
                                g_fixtureNote += L", docx='" + docxBook->doc->Format() +
                                                 L"' pages=" + std::to_wstring(docxBook->doc->PageCount()) +
                                                 L", spans=" + std::to_wstring(docxPage ? docxPage->spans.size() : 0) +
                                                 L", flow=" + std::to_wstring(docxPage && docxPage->flow) +
                                                 L", text='" + docxText + L"'" +
                                                 L", docxToc=" + std::to_wstring(docxVm.Outline.Get() != nullptr) +
                                                 L", docxSearch=" + std::to_wstring(!docxHits.empty()) +
                                                 L", docxImages=" + std::to_wstring(allImages) +
                                                 L", docxRules=" + std::to_wstring(allRules) +
                                                 L", docxStyled=" + std::to_wstring(styledSpans) +
                                                 L", docxFirstLine=" +
                                                 std::to_wstring(indentedX > bodyMinX + 4.0f) +
                                                 L", docxLeadingSpaces=" +
                                                 std::to_wstring(spacedW > plainW + 8.0f) +
                                                 L", docxEmptyLine=" +
                                                 std::to_wstring((blankBodyY - blankTitleY) >
                                                                 (tightBodyY - tightTitleY) + 8.0f) +
                                                 L", docxKinsoku=" +
                                                 std::to_wstring(!badLineStart) +
                                                 L", docxFallback=" +
                                                 std::to_wstring(fallbackOk);
                                auto docxOutline = std::dynamic_pointer_cast<
                                    wui::ObservableList<pent::OutlineNode>>(docxVm.Outline.Get());
                                g_fixtureNote += L", docxOutline=" +
                                                 std::to_wstring(docxOutline ? docxOutline->Count() : 0);
                                if (docxOutline) {
                                    for (size_t i = 0; i < docxOutline->Count(); ++i) {
                                        auto node = docxOutline->At(i);
                                        if (node) g_fixtureNote += L" [target=" +
                                            std::to_wstring(node->target) + L"]";
                                    }
                                }
                                // Print dialog for DOCX prepares a private paper-sized
                                // instance and reports its page count in the hint.
                                docxVm.OpenPrint();
                                bool docxPrintDialog = docxVm.PrintOpen.Get() &&
                                                       docxVm.PrintRangeAll.Get() &&
                                                       docxVm.PrintRangeValid.Get() &&
                                                       docxVm.PrintRangeHint.Get().find(L"共 ") !=
                                                           std::wstring::npos;
                                if (docxPrintDialog) {
                                    docxVm.PrintRangeCustom.Set(true);
                                    docxVm.PrintRangeText.Set(L"1");
                                    docxPrintDialog =
                                        docxVm.PrintRangeValid.Get() &&
                                        docxVm.PrintRangeHint.Get().find(L"将打印 1 页") !=
                                            std::wstring::npos;
                                }
                                if (docxVm.PrintOpen.Get()) docxVm.ClosePrint();
                                g_fixtureNote += L", docxPrint=" +
                                                 std::to_wstring(docxPrintDialog);

                                // A second, richer fixture (headers, fields, long table)
                                // must also open without a parser error.
                                const std::wstring docx2 = FindFixture(L"sample2.docx");
                                if (!docx2.empty()) {
                                    pent::ReaderVm docxVm2;
                                    std::wstring error2;
                                    const bool opened2 = docxVm2.LoadPath(docx2, error2);
                                    auto book2 = pent::AsBook(docxVm2.Book.Get());
                                    g_fixtureNote += L", docx2=" + std::to_wstring(opened2) +
                                                     L"/" + std::to_wstring(book2 && book2->doc
                                                         ? book2->doc->PageCount() : 0);
                                    float paperW = 0, paperH = 0;
                                    if (book2 && book2->doc) {
                                        const auto paper = book2->doc->PageSize(1, 1.0f);
                                        paperW = paper.w;
                                        paperH = paper.h;
                                    }
                                    const bool paperOk = paperH > 0 &&
                                                         paperW / paperH < 0.62f;
                                    // M2: header/footer fields, footnote text,
                                    // table borders/shading and Chinese numbering.
                                    bool hasHeader = false, hasFooter = false;
                                    bool hasFootnote = false, hasTable = false;
                                    bool hasNumbering = false, hasTabs = false;
                                    int pageOneFields = 0, pageTwoFields = 0;
                                    if (book2 && book2->doc) {
                                        for (int p = 1; p <= book2->doc->PageCount(); ++p) {
                                            auto pg = book2->doc->RenderPage(p, 1.0f, 1.0f);
                                            if (!pg) continue;
                                            for (const auto& sp : pg->spans) {
                                                // Chinese list markers live in body text;
                                                // check them before the furniture-only filter.
                                                if (sp.text.find(L"第") != std::wstring::npos ||
                                                    sp.text.find(L"一") != std::wstring::npos)
                                                    hasNumbering = true;
                                                // A custom 2.5in tab stop pushes the
                                                // following run well past the label.
                                                if (sp.text.find(L"Value") != std::wstring::npos &&
                                                    sp.rect.x > 150.0f)
                                                    hasTabs = true;
                                                if (sp.index >= 0) continue; // furniture only
                                                if (p == 1) {
                                                    if (sp.text == L"1") ++pageOneFields;
                                                    if (sp.text == L"2") ++pageTwoFields;
                                                }
                                                if (sp.text.find(L"header") != std::wstring::npos)
                                                    hasHeader = true;
                                                if (sp.text == L"Page " || sp.text == L" / ")
                                                    hasFooter = true;
                                                if (sp.text.find(L"footnote") != std::wstring::npos)
                                                    hasFootnote = true;
                                            }
                                            if (!pg->rules.empty() || !pg->boxes.empty())
                                                hasTable = true;
                                        }
                                    }
                                    g_fixtureNote += L", docxHeader=" + std::to_wstring(hasHeader) +
                                                     L", docxFooter=" + std::to_wstring(hasFooter) +
                                                     L", docxFootnote=" + std::to_wstring(hasFootnote) +
                                                     L", docxTable=" + std::to_wstring(hasTable) +
                                                     L", docxNumbering=" + std::to_wstring(hasNumbering) +
                                                     L", docxTabs=" + std::to_wstring(hasTabs) +
                                                     L", docxFields=" +
                                                     std::to_wstring(pageOneFields == 2 &&
                                                                     pageTwoFields == 1) +
                                                     L", docxPageRatio=" +
                                                     std::to_wstring(paperOk);
                                }
                                // python-mammoth regression corpus: 17 real DOCX
                                // files covering comments, notes, strict OOXML,
                                // pictures, lists, tables and character styles.
                                static const wchar_t* kMammothFixtures[] = {
                                    L"comments.docx", L"embedded-style-map.docx",
                                    L"empty.docx", L"endnotes.docx",
                                    L"external-picture.docx", L"footnote-hyperlink.docx",
                                    L"footnotes.docx", L"simple-list.docx",
                                    L"single-paragraph.docx", L"strict-format.docx",
                                    L"strikethrough.docx", L"tables.docx",
                                    L"text-box.docx", L"tiny-picture-target-base-relative.docx",
                                    L"tiny-picture.docx", L"underline.docx",
                                    L"utf8-bom.docx",
                                };
                                int mammothOpened = 0, mammothPages = 0;
                                int mammothSemantic = 0, mammothTextBoxHits = 0;
                                size_t mammothSpans = 0;
                                std::wstring mammothDetail;
                                g_docxSpanDump = L"[";
                                for (const wchar_t* name : kMammothFixtures) {
                                    const std::wstring fixtureName(name);
                                    // A fixture passes semantic validation when its
                                    // characteristic text survives into the span
                                    // layer, or (for image-only files) when the
                                    // layout emits a bitmap or placeholder box.
                                    const wchar_t* expected = nullptr;
                                    bool expectVisual = false;
                                    if (fixtureName == L"comments.docx")
                                        expected = L"Ouch";
                                    else if (fixtureName == L"endnotes.docx" ||
                                             fixtureName == L"footnotes.docx")
                                        expected = L"tachyon";
                                    else if (fixtureName == L"embedded-style-map.docx" ||
                                             fixtureName == L"single-paragraph.docx")
                                        expected = L"Walking on imported air";
                                    else if (fixtureName == L"footnote-hyperlink.docx")
                                        expected = L"Example";
                                    else if (fixtureName == L"simple-list.docx")
                                        expected = L"Banana";
                                    else if (fixtureName == L"strict-format.docx")
                                        expected = L"Test";
                                    else if (fixtureName == L"strikethrough.docx")
                                        expected = L"Salmon";
                                    else if (fixtureName == L"tables.docx")
                                        expected = L"Top left";
                                    else if (fixtureName == L"text-box.docx")
                                        expected = L"Datum plane";
                                    else if (fixtureName == L"underline.docx")
                                        expected = L"Sunset";
                                    else if (fixtureName == L"utf8-bom.docx")
                                        expected = L"byte order mark";
                                    else if (fixtureName == L"external-picture.docx" ||
                                             fixtureName == L"tiny-picture.docx" ||
                                             fixtureName == L"tiny-picture-target-base-relative.docx")
                                        expectVisual = true;

                                    const std::wstring path = FindFixture(
                                        (std::wstring(L"mammoth\\") + fixtureName).c_str());
                                    pent::ReaderVm vm;
                                    std::wstring err;
                                    const bool ok = !path.empty() && vm.LoadPath(path, err);
                                    int pages = 0;
                                    size_t spans = 0, visuals = 0;
                                    int textBoxHits = 0;
                                    bool searched = false;
                                    std::wstring allText;
                                    if (ok) {
                                        auto book = pent::AsBook(vm.Book.Get());
                                        if (book && book->doc) {
                                            pages = book->doc->PageCount();
                                            for (int p = 1; p <= pages; ++p) {
                                                auto pg = book->doc->RenderPage(p, 1.0f, 1.0f);
                                                if (!pg) continue;
                                                spans += pg->spans.size();
                                                visuals += pg->images.size() + pg->boxes.size();
                                                for (const auto& sp : pg->spans) {
                                                    allText += sp.text;
                                                    if (fixtureName == L"text-box.docx" &&
                                                        sp.text.find(L"Datum plane") !=
                                                            std::wstring::npos)
                                                        ++textBoxHits;
                                                    const std::string record =
                                                        "{\"fixture\":\"" +
                                                        JsonEscapeUtf8(wui::WideToUtf8(fixtureName)) +
                                                        "\",\"page\":" + std::to_string(p) +
                                                        ",\"pageW\":" + std::to_string(pg->w) +
                                                        ",\"pageH\":" + std::to_string(pg->h) +
                                                        ",\"text\":\"" +
                                                        JsonEscapeUtf8(wui::WideToUtf8(sp.text)) +
                                                        "\",\"x\":" + std::to_string(sp.rect.x) +
                                                        ",\"y\":" + std::to_string(sp.rect.y) +
                                                        ",\"w\":" + std::to_string(sp.rect.w) +
                                                        ",\"h\":" + std::to_string(sp.rect.h) +
                                                        ",\"fontSize\":" +
                                                        std::to_string(sp.fontSize) + "},";
                                                    g_docxSpanDump += wui::Utf8ToWide(record);
                                                }
                                            }
                                            searched = !book->doc->SearchAll(L"a").empty() ||
                                                       !book->doc->SearchAll(L" ").empty();
                                            if (pages > 0)
                                                book->doc->QuadsForRange(1, 0, 1);
                                        }
                                    }
                                    bool semantic = false;
                                    if (ok) {
                                        ++mammothOpened;
                                        mammothPages += pages;
                                        mammothSpans += spans;
                                        mammothTextBoxHits += textBoxHits;
                                        if (fixtureName == L"empty.docx")
                                            semantic = pages == 1 && spans == 0;
                                        else if (expected)
                                            semantic = allText.find(expected) != std::wstring::npos;
                                        else if (expectVisual)
                                            semantic = visuals > 0;
                                        if (semantic) ++mammothSemantic;
                                    }
                                    mammothDetail += L"," + fixtureName + L"=" +
                                        std::to_wstring(ok ? 1 : 0) + L"/" +
                                        std::to_wstring(pages) + L"/" +
                                        std::to_wstring(spans) +
                                        (ok && searched ? L"/s" : L"") +
                                        (ok ? (semantic ? L"/y" : L"/x") : L"") +
                                        (fixtureName == L"text-box.docx"
                                             ? L"/t" + std::to_wstring(textBoxHits) : L"");
                                }
                                g_fixtureNote += L", mammoth=" +
                                    std::to_wstring(mammothOpened) + L"/17" +
                                    L", mammothSemantic=" + std::to_wstring(mammothSemantic) +
                                    L"/17" +
                                    L", mammothPages=" + std::to_wstring(mammothPages) +
                                    L", mammothSpans=" + std::to_wstring(mammothSpans) +
                                    L", mammothTextBox=" +
                                    std::to_wstring(mammothTextBoxHits) +
                                    mammothDetail;
                                if (!g_docxSpanDump.empty() && g_docxSpanDump.back() == L',')
                                    g_docxSpanDump.pop_back();
                                g_docxSpanDump += L"]";
                                // M3: a 200-page document must open and reach
                                // its last page without a second parse.
                                const std::wstring big = FindFixture(L"big.docx");
                                if (!big.empty()) {
                                    using clock = std::chrono::steady_clock;
                                    const auto t0 = clock::now();
                                    pent::ReaderVm bigVm;
                                    std::wstring bigError;
                                    const bool opened = bigVm.LoadPath(big, bigError);
                                    const auto t1 = clock::now();
                                    auto bigBook = pent::AsBook(bigVm.Book.Get());
                                    const int bigPages = bigBook && bigBook->doc
                                        ? bigBook->doc->PageCount() : 0;
                                    if (bigPages > 0 && bigBook->doc)
                                        bigBook->doc->RenderPage(bigPages, 1.0f, 1.0f);
                                    const auto t2 = clock::now();
                                    const auto openMs = std::chrono::duration_cast<
                                        std::chrono::milliseconds>(t1 - t0).count();
                                    const auto lastMs = std::chrono::duration_cast<
                                        std::chrono::milliseconds>(t2 - t1).count();
                                    g_fixtureNote += L", docxBig=" +
                                        std::to_wstring(opened && bigPages >= 190) +
                                        L"/" + std::to_wstring(bigPages) +
                                        L"/" + std::to_wstring(openMs) +
                                        L"/" + std::to_wstring(lastMs);
                                }
                                const auto rejectedAs = [](const wchar_t* fixture,
                                                           const wchar_t* needle) {
                                    const std::wstring path = FindFixture(fixture);
                                    if (path.empty()) return false;
                                    pent::ReaderVm vm;
                                    std::wstring err;
                                    return !vm.LoadPath(path, err) &&
                                           err.find(needle) != std::wstring::npos;
                                };
                                g_fixtureNote += L", docxEmpty=" +
                                    std::to_wstring(rejectedAs(L"empty.docx", L"no renderable")) +
                                    L", docxLegacy=" +
                                    std::to_wstring(rejectedAs(L"legacy.docx", L"legacy")) +
                                    L", docxEncrypted=" +
                                    std::to_wstring(rejectedAs(L"encrypted.docx", L"Encrypt")) +
                                    L", docExtReject=" +
                                    std::to_wstring(!IsDocumentPath(L"notes.doc") &&
                                                    IsDocumentPath(L"notes.docx"));
                                // Corrupt input must be rejected with a clear message.
                                const std::wstring broken = FindFixture(L"broken.docx");
                                if (!broken.empty()) {
                                    pent::ReaderVm brokenVm;
                                    std::wstring brokenError;
                                    const bool rejected = !brokenVm.LoadPath(broken, brokenError) &&
                                                          !brokenError.empty();
                                    g_fixtureNote += L", docxBroken=" + std::to_wstring(rejected);
                                }

                                // Selection -> highlight -> save -> reload sidecar.
                                wchar_t docxTmp[MAX_PATH]{};
                                GetTempPathW(MAX_PATH, docxTmp);
                                const std::wstring docxSidecar =
                                    std::wstring(docxTmp) + L"pentpdf_docx_selftest.json";
                                DeleteFileW(docxSidecar.c_str());
                                docxBook->annotations->SetSidecar(docxSidecar);
                                docxBook->selection.page = 1;
                                docxBook->selection.start = 0;
                                docxBook->selection.end = 8;
                                docxBook->selection.quads = docxBook->doc->QuadsForRange(1, 0, 8);
                                docxBook->selection.text = docxBook->doc->TextForRange(1, 0, 8);
                                docxVm.HighlightSelection();
                                auto probe = std::make_shared<pent::AnnotationStore>();
                                probe->SetSidecar(docxSidecar);
                                probe->Load();
                                const bool docxAnnot = probe->Count() == 1 &&
                                    !docxVm.IsDirty.Get() && !docxBook->annotations->IsDirty();
                                g_fixtureNote += L", docxAnnot=" + std::to_wstring(docxAnnot);
                                DeleteFileW(docxSidecar.c_str());
                            }
                        } else {
                            g_fixtureNote += L", docx failed: " + docxError;
                        }
                    }

                    // XLSX backend: sheet directory, virtual grid, styles,
                    // cached formula values, features and the million-row sheet.
                    const std::wstring xlsx = FindFixture(L"small.xlsx");
                    if (!xlsx.empty()) {
                        std::wstring xlsxError;
                        pent::ReaderVm xvm;
                        if (xvm.LoadPath(xlsx, xlsxError)) {
                            auto xbook = pent::AsBook(xvm.Book.Get());
                            auto* xd = xbook && xbook->doc
                                ? dynamic_cast<pent::XlsxDocument*>(xbook->doc.get()) : nullptr;
                            if (xd) {
                                const auto xpage = xbook->doc->RenderPage(1, 1.0f, 1.0f);
                                size_t painted = 0, filled = 0;
                                bool styled = false, cjkFamily = false, clipped = false;
                                bool headerLetters = false, headerNumbers = false;
                                if (xpage) {
                                    for (const auto& s : xpage->spans) {
                                        if (s.paint) ++painted;
                                        if (s.background) ++filled;
                                        if (s.weight >= 700 || s.italic || s.underline) styled = true;
                                        if (s.index >= 0 && s.family == L"Microsoft YaHei")
                                            cjkFamily = true;
                                        if (s.index >= 0 && s.clipWidth > 0) clipped = true;
                                        if (s.index < 0 && s.text == L"A") headerLetters = true;
                                        if (s.index < 0 && s.text == L"1") headerNumbers = true;
                                    }
                                    for (const auto& frame : xpage->boxes)
                                        if (frame.fill && frame.fill != 0xFFF1F3F5u) ++filled;
                                }
                                size_t gridLines = 0;
                                if (xpage)
                                    for (const auto& rule : xpage->rules)
                                        if (rule.w <= 1.5f || rule.h <= 1.5f) ++gridLines;
                                const std::wstring xtext = xbook->doc->TextForRange(1, 0, 128);
                                auto xoutline = std::dynamic_pointer_cast<
                                    wui::ObservableList<pent::OutlineNode>>(xvm.Outline.Get());
                                const bool xswitch = xd->SetActiveSheet(1) &&
                                                     xd->ActiveSheet() == 1 &&
                                                     xd->SetActiveSheet(0);
                                const bool sheetSelect =
                                    xvm.SelectSheet(1) && xd->ActiveSheet() == 1 &&
                                    xvm.PageIndex.Get() == 1 &&
                                    xvm.SelectSheet(0) && xd->ActiveSheet() == 0;
                                const float colW0 = xd->GridColumnWidth(1);
                                const bool colResize =
                                    xd->SetGridColumnWidth(1, colW0 + 48.0f) &&
                                    std::fabs(xd->GridColumnWidth(1) - (colW0 + 48.0f)) < 0.5f;
                                const float colW1 = xd->GridColumnWidth(1);
                                const bool colAutoFit =
                                    xd->AutoFitGridColumn(1) &&
                                    xd->GridColumnWidth(1) > 0.0f &&
                                    std::fabs(xd->GridColumnWidth(1) - colW1) > 0.5f;
                                int cellRow = -1, cellCol = -1;
                                bool cellHit = false;
                                if (xpage) {
                                    for (const auto& sp : xpage->spans) {
                                        if (sp.index < 0 || sp.text.empty()) continue;
                                        const wui::Point center{sp.rect.x + sp.rect.w * 0.5f,
                                                                sp.rect.y + sp.rect.h * 0.5f};
                                        if (xd->GridCellAt(1, center, cellRow, cellCol)) {
                                            cellHit = true;
                                            break;
                                        }
                                    }
                                }
                                const bool cellSelection =
                                    cellHit &&
                                    !xd->GridSelectionRects(1, cellRow, cellCol,
                                                            cellRow, cellCol).empty() &&
                                    !xd->GridSelectionText(1, cellRow, cellCol,
                                                           cellRow, cellCol).empty();
                                bool dataRowBoundary = false;
                                if (cellHit) {
                                    const auto cells = xd->GridSelectionRects(
                                        1, cellRow, cellCol, cellRow, cellCol);
                                    if (!cells.empty()) {
                                        const auto& r = cells.front();
                                        dataRowBoundary =
                                            xd->GridRowBoundaryAt(
                                                1, wui::Point{r.x + r.w * 0.5f, r.Bottom()}) ==
                                            cellRow;
                                    }
                                }
                                const float rowH0 = xd->GridRowHeight(1);
                                const bool rowResize =
                                    xd->SetGridRowHeight(1, rowH0 + 20.0f) &&
                                    std::fabs(xd->GridRowHeight(1) - (rowH0 + 20.0f)) < 0.5f;
                                const auto crossHits = xd->SearchAll(L"第二张表");
                                const bool crossSearch =
                                    !crossHits.empty() && crossHits.front().sheet == 1 &&
                                    xd->ActiveSheet() == 0;
                                bool searchNavigate = false;
                                {
                                    pent::ReaderVm searchVm;
                                    std::wstring searchError;
                                    if (searchVm.LoadPath(xlsx, searchError)) {
                                        searchVm.SearchText.Set(L"第二张表");
                                        searchVm.CommitSearch();
                                        searchVm.NextSearchHit();
                                        auto searchBook = pent::AsBook(searchVm.Book.Get());
                                        auto* searchDoc = searchBook && searchBook->doc
                                            ? dynamic_cast<pent::XlsxDocument*>(
                                                  searchBook->doc.get()) : nullptr;
                                        searchNavigate = searchDoc &&
                                            searchDoc->ActiveSheet() == 1 &&
                                            searchVm.PageIndex.Get() == 1;
                                    }
                                }
                                g_fixtureNote += L", xlsx='" + xbook->doc->Format() +
                                    L"' sheets=" + std::to_wstring(xd->SheetCount()) +
                                    L" pages=" + std::to_wstring(xbook->doc->PageCount()) +
                                    L" spans=" + std::to_wstring(painted) +
                                    L" flow=" + std::to_wstring(xpage && xpage->flow) +
                                    L", xlsxStyles=" + std::to_wstring(styled && filled > 0) +
                                    L", xlsxRowHeight=" + std::to_wstring(
                                        xpage && std::fabs(xpage->h - 156.0f) < 0.5f) +
                                    L", xlsxCjk=" + std::to_wstring(cjkFamily) +
                                    L", xlsxClip=" + std::to_wstring(clipped) +
                                    L", xlsxHeaders=" +
                                        std::to_wstring(headerLetters && headerNumbers) +
                                    L", xlsxGridlines=" +
                                        std::to_wstring(gridLines > 50) +
                                    L", xlsxFormula=" + std::to_wstring(
                                        xtext.find(L"42") != std::wstring::npos) +
                                    L", xlsxMerge=" + std::to_wstring(xd->HasMerge()) +
                                    L", xlsxSwitch=" + std::to_wstring(xswitch) +
                                    L", xlsxSheetSelect=" + std::to_wstring(sheetSelect) +
                                    L", xlsxColResize=" + std::to_wstring(colResize) +
                                    L", xlsxColAutoFit=" + std::to_wstring(colAutoFit) +
                                    L", xlsxCellSelect=" + std::to_wstring(cellSelection) +
                                    L", xlsxRowBoundary=" + std::to_wstring(dataRowBoundary) +
                                    L", xlsxRowResize=" + std::to_wstring(rowResize) +
                                    L", xlsxToc=" + std::to_wstring(xoutline ? xoutline->Count() : 0) +
                                    L", xlsxSearchCross=" + std::to_wstring(crossSearch) +
                                    L"/" + std::to_wstring(crossHits.size()) +
                                    L", xlsxSearchNav=" + std::to_wstring(searchNavigate);
                            }
                        } else {
                            g_fixtureNote += L", xlsx failed: " + xlsxError;
                        }
                    }

                    const std::wstring xfeat = FindFixture(L"features.xlsx");
                    if (!xfeat.empty()) {
                        std::wstring featError;
                        pent::ReaderVm fvm;
                        if (fvm.LoadPath(xfeat, featError)) {
                            auto fbook = pent::AsBook(fvm.Book.Get());
                            auto* fd = dynamic_cast<pent::XlsxDocument*>(fbook->doc.get());
                            const auto fp = fbook->doc->RenderPage(1, 1.0f, 1.0f);
                            const std::wstring ftext = fbook->doc->TextForRange(1, 0, 512);
                            bool anyFill = false, scaleRed = false, scaleGreen = false;
                            bool containsFill = false, filterArrow = false;
                            if (fp) {
                                for (const auto& s : fp->spans) {
                                    if (s.index < 0 && s.text == L"\u25BE") filterArrow = true;
                                }
                                for (const auto& frame : fp->boxes) {
                                    if (!frame.fill || frame.fill == 0xFFF1F3F5u) continue;
                                    anyFill = true;
                                    // A blended 3-colour scale: red/green endpoints or
                                    // an intermediate value between them.
                                    if (frame.fill == 0xFFF8696Bu) scaleRed = true;
                                    if (frame.fill == 0xFF63BE7Bu) scaleGreen = true;
                                    if (frame.fill == 0xFFDDEBF7u) containsFill = true;
                                }
                            }
                            g_fixtureNote += L", xlsxFreeze=" + std::to_wstring(fd && fd->HasFreeze()) +
                                L", xlsxFilter=" + std::to_wstring(fd && fd->HasFilter()) +
                                L", xlsxFilterArrow=" + std::to_wstring(filterArrow) +
                                L", xlsxConditional=" + std::to_wstring(
                                    (fd && fd->HasConditional()) && anyFill) +
                                L", xlsxColorScale=" + std::to_wstring(scaleRed && scaleGreen) +
                                L", xlsxContains=" + std::to_wstring(containsFill) +
                                L", xlsxError=" + std::to_wstring(
                                    ftext.find(L"#DIV/0!") != std::wstring::npos);
                        }
                    }

                    // Shared strings + rich-text runs + supplementary-plane
                    // Unicode, which the openpyxl fixtures (inline strings) do
                    // not exercise.
                    const std::wstring xshared = FindFixture(L"shared.xlsx");
                    if (!xshared.empty()) {
                        std::wstring sharedError;
                        pent::ReaderVm sharedVm;
                        if (sharedVm.LoadPath(xshared, sharedError)) {
                            auto sharedBook = pent::AsBook(sharedVm.Book.Get());
                            const auto sharedPage = sharedBook->doc->RenderPage(1, 1.0f, 1.0f);
                            const std::wstring sharedText =
                                sharedBook->doc->TextForRange(1, 0, 256);
                            bool richText = false;
                            if (sharedPage)
                                for (const auto& span : sharedPage->spans)
                                    if (span.index >= 0 && span.text == L"富文本") richText = true;
                            const bool sharedTextOk =
                                sharedText.find(L"中文内容") != std::wstring::npos &&
                                sharedText.find(L"富文本") != std::wstring::npos &&
                                sharedText.find(L" 前后空格 ") != std::wstring::npos &&
                                sharedText.find(L"公式缓存") != std::wstring::npos;
                            const bool unicodeOk =
                                sharedText.find(L"日本語") != std::wstring::npos &&
                                sharedText.find(L"\U0001F600") != std::wstring::npos;
                            g_fixtureNote += L", xlsxShared=" + std::to_wstring(sharedTextOk) +
                                L", xlsxRichText=" + std::to_wstring(richText) +
                                L", xlsxUnicode=" + std::to_wstring(unicodeOk);
                        } else {
                            g_fixtureNote += L", xlsxShared failed: " + sharedError;
                        }
                    }

                    // True freeze panes: frozen row/col must survive both a page
                    // jump and a horizontal scroll.
                    const auto probeWorkbook = [&](const wchar_t* name, const wchar_t* label,
                                                   const wchar_t* expected) {
                        const std::wstring probePath = FindFixture(name);
                        if (probePath.empty()) return;
                        pent::ReaderVm probeVm;
                        std::wstring probeError;
                        if (!probeVm.LoadPath(probePath, probeError)) {
                            g_fixtureNote += std::wstring(L", ") + label + L"=error:" + probeError;
                            return;
                        }
                        auto probeBook = pent::AsBook(probeVm.Book.Get());
                        auto* probeXlsx = dynamic_cast<pent::XlsxDocument*>(
                            probeBook && probeBook->doc ? probeBook->doc.get() : nullptr);
                        const int probePages = probeBook->doc->PageCount();
                        const auto probePage = probeBook->doc->RenderPage(1, 1.0f, 1.0f);
                        const std::wstring probeText =
                            probeBook->doc->TextForRange(1, 0, 2048);
                        bool probeVisible = false;
                        if (probePage) {
                            for (const auto& span : probePage->spans) {
                                if (span.index >= 0 && (span.color >> 24) != 0 &&
                                    (span.color & 0xFFFFFFu) != 0xFFFFFFu) {
                                    probeVisible = true;
                                    break;
                                }
                            }
                        }
                        g_fixtureNote += std::wstring(L", ") + label + L"=" +
                            std::to_wstring(probePages) + L"/" +
                            std::to_wstring(probePage ? probePage->spans.size() : 0) + L"/" +
                            std::to_wstring(probeText.size()) + L"/" +
                            std::to_wstring(probePage && probePage->h > 1.0f) + L"/" +
                            std::to_wstring(probeVisible) + L"/" +
                            std::to_wstring(expected &&
                                probeText.find(expected) != std::wstring::npos) + L"/" +
                            std::to_wstring(probeXlsx && probeXlsx->HasMerge());
                        if (std::wstring(label) == L"xlsxSample1" && probeXlsx) {
                            const std::vector<std::wstring> filterValues =
                                probeXlsx->GridColumnFilterValues(0, 16);
                            bool hasValue = false;
                            for (const auto& value : filterValues)
                                if (value == L"2121") hasValue = true;
                            const int before = probeBook->doc->PageCount();
                            const bool set = probeXlsx->SetGridFilter(0, L"2121");
                            const int after = probeBook->doc->PageCount();
                            const bool filtered = set &&
                                probeXlsx->GridFilterColumn() == 0 &&
                                probeXlsx->GridFilterValue() == L"2121" && after < before;
                            const bool cleared = probeXlsx->ClearGridFilter() &&
                                probeBook->doc->PageCount() == before;
                            const bool freezeRows =
                                probeXlsx->SetGridFrozenRows(1) && probeXlsx->FrozenRows() == 1;
                            const bool freezeCols =
                                probeXlsx->SetGridFrozenColumns(1) && probeXlsx->FrozenCols() == 1;
                            const bool unfreeze =
                                probeXlsx->SetGridFrozenRows(0) &&
                                probeXlsx->SetGridFrozenColumns(0) &&
                                probeXlsx->FrozenRows() == 0 && probeXlsx->FrozenCols() == 0;
                            g_fixtureNote += L", xlsxFilterUI=" +
                                std::to_wstring(hasValue && filtered && cleared) +
                                L", xlsxFreezeUI=" +
                                std::to_wstring(freezeRows && freezeCols && unfreeze);
                        }
                        if (std::wstring(label) == L"xlsxChipInterrupts" && probeXlsx) {
                            auto d6 = [](const std::shared_ptr<pent::Page>& p) -> const pent::TextSpan* {
                                if (!p) return nullptr;
                                for (const auto& sp : p->spans)
                                    if (sp.text.find(L"Interrupt valid ID during") !=
                                        std::wstring::npos) return &sp;
                                return nullptr;
                            };
                            auto cell = [&]() {
                                const auto cells = probeXlsx->GridSelectionRects(1, 5, 3, 5, 3);
                                return cells.empty() ? wui::Rect{} : cells.front();
                            };
                            const auto page0 = probeBook->doc->RenderPage(1, 1.0f, 1.0f);
                            const auto before = d6(page0);
                            const wui::Rect cell0 = cell();
                            const float y0 = before ? before->rect.y : -1.0f;
                            const float rowH = probeXlsx->GridRowHeight(5);
                            const bool resized = probeXlsx->SetGridRowHeight(5, rowH + 30.0f);
                            const auto page1 = probeBook->doc->RenderPage(1, 1.0f, 1.0f);
                            const auto after = d6(page1);
                            const wui::Rect cell1 = cell();
                            // Short row clips at the row border; growing it restores
                            // the full DWrite-measured block at the cell's lower edge.
                            const bool shortTop = before && y0 < cell0.y + 2.0f;
                            const float fullH = after ? 3.0f * after->fontSize * 1.33f : 0.0f;
                            const bool tallBottom = after &&
                                after->rect.y > y0 + 5.0f &&
                                after->rect.h >= fullH - 1.0f &&
                                after->rect.Bottom() >= cell1.Bottom() - 3.0f &&
                                after->rect.Bottom() <= cell1.Bottom() + 0.5f;
                            g_fixtureNote += L", chipD6=" +
                                std::to_wstring(resized && shortTop && tallBottom);
                        }
                    };
                    probeWorkbook(L"sample1.xlsx", L"xlsxSample1", nullptr);
                    probeWorkbook(L"sample2.xlsx", L"xlsxSample2", nullptr);
                    probeWorkbook(L"chip\\CV32E40P_interrupts.xlsx",
                                  L"xlsxChipInterrupts", L"Interrupt Interface");
                    probeWorkbook(L"chip\\CV32E40P_debug.xlsx",
                                  L"xlsxChipDebug", L"Debug mode can be entered");
                    probeWorkbook(L"chip\\CV32E40P_OBI_VerifPlan.xlsx",
                                  L"xlsxChipObi", L"OBIv1.0");
                    probeWorkbook(L"chip\\Zenodo_NB_LDPC_TestResult.xlsx",
                                  L"xlsxChipResult", L"Voltage/V");

                    // Formulas without cached values: visible cells get a small
                    // safe fallback evaluation (aggregates, IF, ROUND, CONCAT,
                    // arithmetic and error propagation).
                    const std::wstring xformula = FindFixture(L"formula.xlsx");
                    if (!xformula.empty()) {
                        std::wstring formulaError;
                        pent::ReaderVm formulaVm;
                        if (formulaVm.LoadPath(xformula, formulaError)) {
                            auto formulaBook = pent::AsBook(formulaVm.Book.Get());
                            const auto formulaPage =
                                formulaBook->doc->RenderPage(1, 1.0f, 1.0f);
                            std::vector<std::wstring> cellTexts;
                            if (formulaPage)
                                for (const auto& span : formulaPage->spans)
                                    if (span.index >= 0) cellTexts.push_back(span.text);
                            const auto hasText = [&](const wchar_t* wanted) {
                                for (const auto& text : cellTexts)
                                    if (text == wanted) return true;
                                return false;
                            };
                            const bool formulaOk =
                                hasText(L"60") && hasText(L"20") && hasText(L"10") &&
                                hasText(L"30") && hasText(L"big") && hasText(L"3.33") &&
                                hasText(L"中10文") && hasText(L"50") && hasText(L"safe") &&
                                hasText(L"ABC") && hasText(L"102030") &&
                                hasText(L"120") && hasText(L"ok") && hasText(L"#DIV/0!");
                            g_fixtureNote += L", xlsxFormulaEval=" +
                                std::to_wstring(formulaOk) + L"/" +
                                std::to_wstring(cellTexts.size());
                        } else {
                            g_fixtureNote += L", xlsxFormulaEval failed: " + formulaError;
                        }
                    }

                    const std::wstring xfreeze = FindFixture(L"freeze.xlsx");
                    if (!xfreeze.empty()) {
                        std::wstring freezeError;
                        pent::ReaderVm zvm;
                        if (zvm.LoadPath(xfreeze, freezeError)) {
                            auto zbook = pent::AsBook(zvm.Book.Get());
                            auto* zd = dynamic_cast<pent::XlsxDocument*>(zbook->doc.get());
                            const int lastPage = zd ? zd->PageCount() : 0;
                            int headerCount = 0;
                            if (const auto zfirst = zbook->doc->RenderPage(1, 1.0f, 1.0f))
                                for (const auto& s : zfirst->spans)
                                    if (s.index >= 0 && s.text == L"HDR_A") ++headerCount;
                            const auto zpage = zbook->doc->RenderPage(lastPage, 1.0f, 1.0f);
                            std::wstring ztext;
                            if (zpage) {
                                for (const auto& s : zpage->spans)
                                    if (s.index >= 0) ztext += s.text + L'\t';
                            }
                            const bool rowStays = ztext.find(L"HDR_A") != std::wstring::npos &&
                                                  ztext.find(L"ROW-") != std::wstring::npos;
                            // Scroll far right: column A (frozen) must still be present.
                            if (zd) {
                                zd->SetGridOffset(2000.0f, 1.0f);
                                const auto zscrolled = zbook->doc->RenderPage(lastPage, 1.0f, 1.0f);
                                std::wstring zs;
                                if (zscrolled)
                                    for (const auto& s : zscrolled->spans)
                                        if (s.index >= 0) zs += s.text + L'\t';
                                const bool colStays = zs.find(L"ROW-") != std::wstring::npos;
                                g_fixtureNote += L", xlsxFreezeReal=" + std::to_wstring(rowStays && colStays) +
                                    L"/" + std::to_wstring(lastPage) + L"/" +
                                    std::to_wstring(zd->FrozenRows()) + L"/" +
                                    std::to_wstring(zd->FrozenCols()) +
                                    L", xlsxFreezeOnce=" + std::to_wstring(headerCount == 1);
                            }
                        }
                    }

                    const std::wstring xbig = FindFixture(L"big.xlsx");
                    if (!xbig.empty()) {
                        using clock = std::chrono::steady_clock;
                        const auto t0 = clock::now();
                        pent::ReaderVm bvm;
                        std::wstring bigError;
                        const bool opened = bvm.LoadPath(xbig, bigError);
                        const auto t1 = clock::now();
                        auto bbook = pent::AsBook(bvm.Book.Get());
                        auto* bd = bbook && bbook->doc
                            ? dynamic_cast<pent::XlsxDocument*>(bbook->doc.get()) : nullptr;
                        const int bigPages = bd ? bd->PageCount() : 0;
                        if (bigPages > 0 && bbook->doc)
                            bbook->doc->RenderPage(bigPages, 1.0f, 1.0f);
                        const auto t2 = clock::now();
                        const auto openMs = std::chrono::duration_cast<
                            std::chrono::milliseconds>(t1 - t0).count();
                        const auto jumpMs = std::chrono::duration_cast<
                            std::chrono::milliseconds>(t2 - t1).count();
                        const int jumpPage = bd ? bd->PageForRow(1048575) : -1;
                        g_fixtureNote += L", xlsxBig=" + std::to_wstring(opened && bigPages > 10000) +
                            L"/" + std::to_wstring(bigPages) + L"/" +
                            std::to_wstring(openMs) + L"/" + std::to_wstring(jumpMs) +
                            L", xlsxJumpPage=" + std::to_wstring(jumpPage) + L"/" +
                            std::to_wstring(bigPages);
                    }

                    // Background indexing: a 12,000-row worksheet above the
                    // streaming threshold must finish off the UI thread, apply
                    // late metadata (filter/merge/conditional formats), and keep
                    // the row-block cache bounded while scrolling through it.
                    const std::wstring xstream = FindFixture(L"stream.xlsx");
                    if (!xstream.empty()) {
                        pent::ReaderVm svm;
                        std::wstring streamError;
                        const bool opened = svm.LoadPath(xstream, streamError);
                        auto sbook = pent::AsBook(svm.Book.Get());
                        auto* sd = sbook && sbook->doc
                            ? dynamic_cast<pent::XlsxDocument*>(sbook->doc.get()) : nullptr;
                        if (opened && sd) {
                            const bool background = sd->UsedBackgroundIndex();
                            // The first page must be usable while the worker is
                            // still indexing the rest of the sheet.
                            std::wstring earlyText;
                            if (const auto early = sbook->doc->RenderPage(1, 1.0f, 1.0f)) {
                                for (const auto& span : early->spans)
                                    if (span.index >= 0) earlyText += span.text + L'\t';
                            }
                            const bool fastFirst =
                                earlyText.find(L"编号") != std::wstring::npos &&
                                earlyText.find(L"行-2") != std::wstring::npos;
                            const auto deadline = std::chrono::steady_clock::now() +
                                                  std::chrono::seconds(10);
                            while (sd->IsIndexing() &&
                                   std::chrono::steady_clock::now() < deadline) {
                                std::this_thread::sleep_for(std::chrono::milliseconds(1));
                            }
                            const bool finished = !sd->IsIndexing() && !sd->IndexFailed();
                            const int pages = sbook->doc->PageCount();
                            const int lastPage = pages;
                            const auto lpage = sbook->doc->RenderPage(lastPage, 1.0f, 1.0f);
                            std::wstring ltext;
                            bool highlight = false;
                            if (lpage) {
                                for (const auto& span : lpage->spans) {
                                    if (span.index >= 0) ltext += span.text + L'\t';
                                }
                                for (const auto& frame : lpage->boxes)
                                    if (frame.fill == 0xFFFFC7CEu) highlight = true;
                            }
                            for (int p = 1; p <= pages; p += 4)
                                sbook->doc->RenderPage(p, 1.0f, 1.0f);
                            const size_t blocks = sd->CachedRowBlockCount();
                            const int visible = sd->VisibleRowCount();
                            const bool hidden = sd->ActiveRowHidden(5999) && !sd->ActiveRowHidden(0);
                            const bool metadata = sd->HasFreeze() && sd->HasFilter() &&
                                                  sd->HasMerge() && sd->HasConditional();
                            g_fixtureNote += L", xlsxStream=" +
                                std::to_wstring(background) + L"/" +
                                std::to_wstring(finished) + L"/" +
                                std::to_wstring(hidden) + L"/" +
                                std::to_wstring(visible) + L"/" +
                                std::to_wstring(blocks) + L"/" +
                                std::to_wstring(pages) + L"/" +
                                std::to_wstring(blocks <= 32) +
                                L", xlsxStreamMeta=" + std::to_wstring(metadata) +
                                L", xlsxStreamFirst=" + std::to_wstring(fastFirst) +
                                L", xlsxStreamEnd=" + std::to_wstring(
                                    ltext.find(L"END-12000") != std::wstring::npos) +
                                L", xlsxStreamCf=" + std::to_wstring(highlight) +
                                L", xlsxStreamPage=" + std::to_wstring(sd->PageForRow(11999));
                        }
                    }

                    const auto xReject = [](const wchar_t* fixture, const wchar_t* needle) {
                        const std::wstring path = FindFixture(fixture);
                        if (path.empty()) return false;
                        pent::ReaderVm vm;
                        std::wstring err;
                        return !vm.LoadPath(path, err) &&
                               err.find(needle) != std::wstring::npos;
                    };
                    g_fixtureNote += L", xlsxBroken=" +
                        std::to_wstring(xReject(L"broken.xlsx", L"ZIP")) +
                        L", xlsxLegacy=" +
                        std::to_wstring(xReject(L"encrypted.xlsx", L"legacy")) +
                        L", xlsxExt=" + std::to_wstring(
                            IsDocumentPath(L"notes.xlsx") && !IsDocumentPath(L"notes.xls"));

                    // A closed tab must not come back on the next launch.
                    if (!epub.empty()) {
                        pent::ReaderVm session;
                        std::wstring firstError;
                        std::wstring secondError;
                        session.LoadPath(fixture, firstError);
                        session.LoadPath(epub, secondError);
                        session.RequestClose(); // closes the active EPUB tab
                        pent::ReaderVm restored;
                        const bool closedTabOmitted =
                            restored.RestoreLastSession() &&
                            restored.TabCount() == 1 &&
                            restored.ActivePath.Get() == fixture;
                        g_fixtureNote += L", closedTab=" +
                                         std::to_wstring(closedTabOmitted);
                    }

                    // Right-click bulk closes act on the selected tab and must not
                    // leave the session pointing at removed documents.
                    if (!epub.empty()) {
                        pent::ReaderVm batch;
                        std::wstring firstError;
                        std::wstring secondError;
                        std::wstring thirdError;
                        batch.LoadPath(fixture, firstError);
                        batch.LoadPath(epub, secondError);
                        batch.LoadPath(fixture, thirdError);
                        batch.TabSelectedIndex.Set(1); // right-click selects the EPUB tab
                        batch.RequestCloseOthers();
                        const bool othersOk = batch.TabCount() == 1 &&
                                              batch.ActivePath.Get() == epub;
                        batch.RequestCloseAll();
                        const bool allOk = batch.TabCount() == 0;
                        const bool commandsBound = batch.CloseOthersCommand.Get() != nullptr &&
                                                   batch.CloseAllCommand.Get() != nullptr;
                        g_fixtureNote += L", bulkClose=" +
                                         std::to_wstring(othersOk && allOk && commandsBound);
                    }

                    // Second-toolbar-row styles must reach newly created annotations.
                    g_vm->TabSelectedIndex.Set(0);
                    auto styleBook = pent::AsBook(g_vm->Book.Get());
                    if (styleBook && styleBook->annotations) {
                        g_vm->HLColor1On.Set(true);
                        g_vm->HLUnderlineOn.Set(true);
                        select();
                        g_vm->HighlightSelection();
                        auto styled = styleBook->annotations->At(styleBook->annotations->Count() - 1);
                        const bool highlightStyleOk = styled &&
                            styled->color == 0xFF9FD900 &&
                            styled->kind == pent::AnnotationKind::Underline;

                        g_vm->NoteCircleOn.Set(true);
                        g_vm->NoteColor0On.Set(true);
                        select();
                        g_vm->AddNote();
                        g_vm->NoteDialogText.Set(L"styled note");
                        g_vm->NoteDialogResult.Set(1);
                        auto styledNote = styleBook->annotations->At(styleBook->annotations->Count() - 1);
                        const bool noteStyleOk = styledNote &&
                            styledNote->color == 0xFFFFD54F && styledNote->markerShape == 1;
                        g_fixtureNote += L", styles=" +
                            std::to_wstring(highlightStyleOk && noteStyleOk);

                        // Annotation-side fixture: enough rows to overflow the
                        // panel, so the ScrollViewer must grow a scrollbar.
                        for (int i = 0; i < 24; ++i) {
                            select();
                            g_vm->HighlightSelection();
                        }
                    }
                } else {
                    g_fixtureNote = L"pdf fixture loaded but no book";
                }
            }
        } else {
            g_fixtureNote = L"pdf fixture: NOT FOUND";
        }

        // Lazy drop regression: two queued documents must not both be opened
        // by one frame pump.
        if (!fixture.empty()) {
            const int before = g_vm->TabCount();
            const int activeBefore = g_vm->TabSelectedIndex.Get();
            g_pendingFiles.push_back(fixture);
            g_pendingFiles.push_back(fixture);
            const bool queued = g_pendingFiles.size() == 2;
            PumpPendingFiles();
            const bool onePerFrame = g_vm->TabCount() == before + 1 &&
                                     g_pendingFiles.size() == 1;
            PumpPendingFiles();
            const bool drained = g_vm->TabCount() == before + 2 &&
                                 g_pendingFiles.empty();
            g_vm->TabSelectedIndex.Set(activeBefore);
            g_fixtureNote += L", lazyDrop=" +
                             std::to_wstring(queued && onePerFrame && drained);
        }
    }

    if (HasSwitch(L"--selftest")) {
        // A document never opened before must start in continuous mode.
        pent::ReaderVm fresh;
        std::wstring freshError;
        wchar_t tmpDir[MAX_PATH]{};
        GetTempPathW(MAX_PATH, tmpDir);
        const std::wstring copyPath = std::wstring(tmpDir) + L"pentpdf_selftest_newfile.pdf";
        bool continuousDefault = false;
        const std::wstring freshFixture = FindFixture(L"sample.pdf");
        if (!freshFixture.empty() &&
            CopyFileW(freshFixture.c_str(), copyPath.c_str(), FALSE)) {
            const bool loaded = fresh.LoadPath(copyPath, freshError);
            continuousDefault = loaded && fresh.ViewMode.Get() == 2 &&
                                fresh.ContinuousModeActive.Get() &&
                                fresh.SingleModeActive.Get() == false;
            DeleteFileW(copyPath.c_str());
        }
        g_fixtureNote += L", defaultContinuous=" + std::to_wstring(continuousDefault);

        // About card: opens in the checking state, applies update results and
        // closes. CloseAbout drops the live network probe immediately so the
        // selftest never waits on the catalog.
        g_vm->OpenAbout();
        const bool aboutOpened = g_vm->AboutOpen.Get() &&
                                 g_vm->AboutStatusText.Get() == L"正在检查更新…" &&
                                 !g_vm->AboutUpdateVisible.Get();
        g_vm->CloseAbout();
        const bool aboutClosed = !g_vm->AboutOpen.Get();
        g_vm->ApplyAboutResult(true, true, L"9.9.9", L"https://www.emsoro.cn/assets/download/PentPDF.exe");
        const bool aboutUpdate = g_vm->AboutStatusText.Get() == L"发现新版本 9.9.9" &&
                                 g_vm->AboutUpdateVisible.Get();
        g_vm->ApplyAboutResult(true, false, L"1.3.4", L"");
        const bool aboutLatest = g_vm->AboutStatusText.Get() == L"已是最新版本" &&
                                 !g_vm->AboutUpdateVisible.Get();
        g_vm->ApplyAboutResult(false, false, L"", L"");
        const bool aboutFailed = g_vm->AboutStatusText.Get() == L"检查更新失败";
        const bool versionsOk = pent::update::CompareVersions("1.3.5", "1.3.4") > 0 &&
                                pent::update::CompareVersions("1.3.4", "1.3.4") == 0 &&
                                pent::update::CompareVersions("v1.3.10", "1.3.9") > 0;
        std::vector<pent::update::AppInfo> apps;
        const std::string catalog =
            "{\"apps\":[{\"id\":\"pentpdf\",\"version\":\"1.3.4\","
            "\"download\":\"https://www.emsoro.cn/assets/download/PentPDF.exe\"}]}";
        const bool catalogOk = pent::update::ParseAppCatalog(catalog, apps) &&
                               apps.size() == 1 && apps[0].version == "1.3.4" &&
                               pent::update::ParseAppCatalog("{\"apps\":[", apps) == false;
        g_fixtureNote += L", about=" +
                         std::to_wstring(aboutOpened && aboutClosed && aboutUpdate &&
                                         aboutLatest && aboutFailed) +
                         L", update=" + std::to_wstring(versionsOk && catalogOk);
    }

    sample::HostOptions options;
    options.resourceType = WAML_RESOURCE_TYPE;
    options.resourceId = IDR_WAML_PENT;
    options.relativePath = "app\\Reader.waml";
    options.title = L"PentPDF";
    options.iconResourceId = IDI_APP;
    options.widthDip = 1440.0f;
    options.heightDip = 900.0f;
    LimitInitialWindowSize(options);
    // Same directory as settings.json: deleting either file is a supported reset.
    // SampleHost ignores placementPath in --selftest, so the fixture never
    // inherits an interactive window's size or maximized flag.
    if (!pent::SettingsStore::Directory().empty())
        options.placementPath = pent::SettingsStore::Directory() + L"\\window.placement";
    options.themeProperty = L"IsDark";
    // Page-drawn chrome: the first WAML row is the 38 DIP caption strip.
    options.borderless = true;
    options.titleBarHeightDip = 38.0f;
    options.titleBarDragTest = &TitleBarDragArea;
    options.paletteProvider = []() -> const wui::ThemePalette* {
        return g_vm && g_vm->IsDark.Get() ? &g_darkPalette : &g_lightPalette;
    };
    // Full-text search is deferred until the user pauses; the VM tracks the
    // actual elapsed time so this only fires once per edited query.
    options.onFrame = [](float) -> bool {
        bool changed = PumpPendingFiles();
        if (g_vm && g_vm->PumpSearch()) changed = true;
        if (g_vm && g_vm->PumpBackground()) changed = true;
        if (g_vm && g_vm->PollAboutUpdate()) changed = true;
        if (g_vm && g_vm->PollPrint()) changed = true;
        return changed;
    };
    options.onRootCreated = [](wui::Widget* root) {
        g_root = root;
        g_readerView = dynamic_cast<pent::DocumentView*>(root->FindByName("ReaderView"));
        g_sideOutline = dynamic_cast<wui::OutlineView*>(root->FindByName("SideOutline"));
        if (g_sideOutline) {
            g_sideOutline->OnJump = [](size_t line) {
                if (!g_vm || line == 0) return;
                if (line & kSheetEntryFlag) {
                    g_vm->SelectSheet(static_cast<int>(line & ~kSheetEntryFlag));
                    return;
                }
                g_vm->PageIndex.Set(static_cast<int>(line));
            };
        }
        RefreshSideOutline();
        if (HasSwitch(L"--selftest") && g_sideOutline) {
            // Regression fixture: a directory taller than the panel must expose
            // a scrollable row range and a scrollbar track.
            std::vector<wui::OutlineEntry> many;
            for (int i = 0; i < 40; ++i)
                many.push_back({L"目录项", 0, static_cast<size_t>(1000 + i)});
            g_sideOutline->SetEntries(std::move(many));
            g_sideOutline->ForceLayout(wui::Size{240, 120});
            const bool outlineScrollable = g_sideOutline->ScrollOffset() == 0.0f &&
                                           g_sideOutline->RowCount() > 5 &&
                                           g_sideOutline->ScrollbarTrack().h > 0;
            g_fixtureNote += L", outlineScroll=" + std::to_wstring(outlineScrollable);
        }
        if (HasSwitch(L"--selftest")) {
            auto* annScroll = dynamic_cast<wui::ScrollViewer*>(root->FindByName("SideAnnotationScroll"));
            if (annScroll) {
                annScroll->ForceLayout(wui::Size{240, 120});
                const bool annotationScrollable = annScroll->MaxScroll() > 0.0f;
                g_fixtureNote += L", annotationScroll=" +
                                 std::to_wstring(annotationScrollable);
            }
            // Restore order: PageIndex is bound before ViewMode. A remembered page
            // must still scroll the viewport once continuous mode arrives.
            if (g_readerView && g_vm && g_vm->TabCount() > 1) {
                const int previousTab = g_vm->TabSelectedIndex.Get();
                root->ForceLayout(wui::Size{800, 480}); // page boxes must exist
                g_vm->TabSelectedIndex.Set(2); // the EPUB fixture has two pages
                root->ForceLayout(wui::Size{800, 480});
                g_vm->ViewMode.Set(0);
                g_vm->Zoom.Set(4.0); // make page 2 worth scrolling to
                g_vm->PageIndex.Set(2);
                g_vm->ViewMode.Set(2); // same order as a restored session
                root->ForceLayout(wui::Size{800, 480});
                g_fixtureNote += L", pageResumeScroll=" +
                                 std::to_wstring(g_vm->ScrollOffset.Get() > 0.0);

                // Switching a PDF from continuous to single must fit the whole
                // sheet, not keep the wider continuous zoom and grow a bar.
                g_vm->TabSelectedIndex.Set(0);
                root->ForceLayout(wui::Size{800, 480});
                const double zoomBeforePaged = g_vm->Zoom.Get();
                g_vm->ViewMode.Set(0);
                root->ForceLayout(wui::Size{800, 480});
                const bool pagedFitApplied =
                    g_vm->Zoom.Get() < zoomBeforePaged - 0.01 &&
                    g_vm->ScrollOffset.Get() < 0.5;

                // Paged modes must turn on a single wheel notch; the old nudge
                // accumulator made the wheel look dead and twitched the bar.
                g_vm->TabSelectedIndex.Set(2);
                g_vm->PageIndex.Set(1);
                root->ForceLayout(wui::Size{800, 480});
                g_vm->ViewMode.Set(0);
                const int wheelBefore = g_vm->PageIndex.Get();
                g_readerView->OnPointerWheel(-3.0f);
                g_fixtureNote += L", pagedFit=" +
                                 std::to_wstring(pagedFitApplied) +
                                 L", wheelPage=" +
                                 std::to_wstring(g_vm->PageIndex.Get() != wheelBefore);

                // Mode buttons must follow the active tab, which may keep a
                // different browsing mode from the tab opened before it.
                g_vm->TabSelectedIndex.Set(0);
                g_vm->SetViewMode(0);
                g_vm->TabSelectedIndex.Set(1);
                g_vm->SetViewMode(2);
                g_vm->TabSelectedIndex.Set(0);
                const bool menuSingle = g_vm->SingleModeActive.Get() &&
                                        !g_vm->ContinuousModeActive.Get();
                g_vm->TabSelectedIndex.Set(1);
                const bool menuContinuous = g_vm->ContinuousModeActive.Get() &&
                                            !g_vm->SingleModeActive.Get();
                g_fixtureNote += L", tabModeMenu=" +
                                 std::to_wstring(menuSingle && menuContinuous);
                g_vm->TabSelectedIndex.Set(previousTab);
            }
        }
    };
    options.accelerators = {
        {L"Ctrl+O", g_vm->OpenCommand.Get()},
        {L"Ctrl+P", g_vm->PrintCommand.Get()},
        {L"Ctrl+S", g_vm->SaveAnnotationsCommand.Get()},
        {L"Ctrl+W", g_vm->CloseCommand.Get()},
        {L"Ctrl+C", g_vm->CopyCommand.Get()},
        {L"Ctrl+H", g_vm->HighlightCommand.Get()},
        {L"Ctrl+M", g_vm->AddNoteCommand.Get()},
        {L"Ctrl++", g_vm->ZoomInCommand.Get()},
        {L"Ctrl+-", g_vm->ZoomOutCommand.Get()},
        {L"Ctrl+1", g_vm->SinglePageCommand.Get()},
        {L"Ctrl+2", g_vm->TwoPageCommand.Get()},
        {L"Ctrl+3", g_vm->ContinuousCommand.Get()},
        {L"F9", g_vm->ToggleTocCommand.Get()},
    };

    // Queue Explorer drops and let onFrame open one document per frame. Loading
    // every dropped PDF/EPUB in this callback is what froze the window.
    options.onFilesDropped = [](const std::vector<std::wstring>& paths) {
        for (const auto& path : paths) {
            if (IsDocumentPath(path)) g_pendingFiles.push_back(path);
        }
    };

    // Bare arguments were already queued in wWinMain. Consume the first path so
    // SampleHost uses the embedded WAML instead of treating a PDF as markup.
    options.onLaunchFile = [](const std::wstring& path) {
        return IsDocumentPath(path);
    };

    const int code = sample::RunSample(instance, options,
                                       std::static_pointer_cast<wui::RefObject>(g_vm));
    if (HasSwitch(L"--selftest") && !g_fixtureNote.empty()) {
        std::printf("%ls\n", g_fixtureNote.c_str());
        // The GUI subsystem has no console, so also drop the report next to the exe.
        wchar_t exePath[MAX_PATH]{};
        GetModuleFileNameW(nullptr, exePath, MAX_PATH);
        std::wstring dir(exePath);
        const size_t slash = dir.find_last_of(L"\\/");
        if (slash != std::wstring::npos) dir.resize(slash);
        const std::wstring log = dir + L"\\selftest.log";
        FILE* f = nullptr;
        if (_wfopen_s(&f, log.c_str(), L"w") == 0 && f) {
            std::fwprintf(f, L"%ls\n", g_fixtureNote.c_str());
            std::fclose(f);
        }
        if (g_docxSpanDump.size() > 2) {
            const std::wstring dumpPath = dir + L"\\docx-spans.json";
            FILE* d = nullptr;
            if (_wfopen_s(&d, dumpPath.c_str(), L"w") == 0 && d) {
                const std::string utf8 = wui::WideToUtf8(g_docxSpanDump);
                std::fwrite(utf8.data(), 1, utf8.size(), d);
                std::fclose(d);
            }
        }
    }
    if (g_outlineObserver) {
        g_vm->OutlineRevision.Unsubscribe(g_outlineObserver.get());
        g_outlineObserver.reset();
    }
    g_root = nullptr;
    g_sideOutline = nullptr;
    g_readerView = nullptr;
    sample::Shutdown();
    // FPDF_DestroyLibrary is intentionally NOT called: pdfium's own static
    // destructors run after it and touch globals it already freed (read at
    // addr 0x100, RIP inside pdfium) — an access violation on every exit.
    // Process teardown reclaims everything, so skipping it is safe here.
    return code;
}
