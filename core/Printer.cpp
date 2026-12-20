#include "Printer.h"

#include <winspool.h>

#include <algorithm>
#include <cstring>
#include <cwctype>
#include <numeric>
#include <set>

namespace pent::printing {
namespace {

std::wstring WinError(const wchar_t* action, DWORD code) {
    wchar_t* buffer = nullptr;
    const DWORD length = FormatMessageW(
        FORMAT_MESSAGE_ALLOCATE_BUFFER | FORMAT_MESSAGE_FROM_SYSTEM |
            FORMAT_MESSAGE_IGNORE_INSERTS,
        nullptr, code, 0, reinterpret_cast<LPWSTR>(&buffer), 0, nullptr);
    std::wstring message = std::wstring(action) + L"失败";
    if (length > 0 && buffer) {
        std::wstring detail(buffer, length);
        while (!detail.empty() &&
               (detail.back() == L'\r' || detail.back() == L'\n' || detail.back() == L' ')) {
            detail.pop_back();
        }
        if (!detail.empty()) message += L"：" + detail;
    }
    if (buffer) LocalFree(buffer);
    return message;
}

std::wstring TrimCopy(const std::wstring& text) {
    size_t begin = 0;
    size_t end = text.size();
    while (begin < end && std::iswspace(text[begin])) ++begin;
    while (end > begin && std::iswspace(text[end - 1])) --end;
    return text.substr(begin, end - begin);
}

wchar_t NormalizeRangeChar(wchar_t c) {
    if (c >= 0xFF10 && c <= 0xFF19) return static_cast<wchar_t>(L'0' + (c - 0xFF10));
    if (c == 0xFF0D || c == 0x2010 || c == 0x2011 || c == 0x2012 || c == 0x2013 ||
        c == 0x2014 || c == 0x2212) {
        return L'-';
    }
    if (c == 0xFF0C) return L',';
    if (c == 0xFF1B) return L';';
    if (c == 0x3000 || c == 0x00A0) return L' ';
    return c;
}

bool ParseNumber(const std::wstring& text, int& value) {
    if (text.empty()) return false;
    long long result = 0;
    for (wchar_t c : text) {
        if (c < L'0' || c > L'9') return false;
        result = result * 10 + (c - L'0');
        if (result > 10000000) return false;
    }
    value = static_cast<int>(result);
    return true;
}

} // namespace

std::wstring DefaultPrinterName() {
    DWORD needed = 0;
    GetDefaultPrinterW(nullptr, &needed);
    if (needed == 0) return {};
    std::wstring name(needed, L'\0');
    if (!GetDefaultPrinterW(name.data(), &needed)) return {};
    name.resize(wcslen(name.c_str()));
    return name;
}

std::vector<PrinterInfo> ListPrinters() {
    std::vector<PrinterInfo> result;
    const DWORD flags = PRINTER_ENUM_LOCAL | PRINTER_ENUM_CONNECTIONS;
    DWORD needed = 0;
    DWORD count = 0;
    EnumPrintersW(flags, nullptr, 4, nullptr, 0, &needed, &count);
    if (needed > 0) {
        std::vector<BYTE> buffer(needed);
        if (EnumPrintersW(flags, nullptr, 4, buffer.data(), needed, &needed, &count)) {
            const std::wstring defaultName = DefaultPrinterName();
            auto* info = reinterpret_cast<PRINTER_INFO_4W*>(buffer.data());
            std::set<std::wstring> seen;
            for (DWORD i = 0; i < count; ++i) {
                if (!info[i].pPrinterName) continue;
                std::wstring name = info[i].pPrinterName;
                std::wstring key = name;
                std::transform(key.begin(), key.end(), key.begin(),
                               [](wchar_t c) { return static_cast<wchar_t>(std::towlower(c)); });
                if (!seen.insert(key).second) continue;
                PrinterInfo entry;
                entry.name = std::move(name);
                entry.isDefault = _wcsicmp(entry.name.c_str(), defaultName.c_str()) == 0;
                result.push_back(std::move(entry));
            }
        }
    }
    if (result.empty()) {
        const std::wstring defaultName = DefaultPrinterName();
        if (!defaultName.empty()) {
            PrinterInfo entry;
            entry.name = defaultName;
            entry.isDefault = true;
            result.push_back(std::move(entry));
        }
    }
    return result;
}

bool PrinterSupportsDuplex(const std::wstring& printer) {
    if (printer.empty()) return false;
    HANDLE handle = nullptr;
    if (!OpenPrinterW(const_cast<LPWSTR>(printer.c_str()), &handle, nullptr)) return false;
    std::wstring port;
    DWORD needed = 0;
    GetPrinterW(handle, 2, nullptr, 0, &needed);
    if (needed > 0) {
        std::vector<BYTE> buffer(needed);
        if (GetPrinterW(handle, 2, buffer.data(), needed, &needed)) {
            auto* info = reinterpret_cast<PRINTER_INFO_2W*>(buffer.data());
            if (info->pPortName) port = info->pPortName;
        }
    }
    ClosePrinter(handle);
    if (port.empty()) return false;
    return DeviceCapabilitiesW(printer.c_str(), port.c_str(), DC_DUPLEX, nullptr, nullptr) > 0;
}

int PrinterDefaultDuplex(const std::wstring& printer) {
    if (printer.empty()) return 0;
    HANDLE handle = nullptr;
    if (!OpenPrinterW(const_cast<LPWSTR>(printer.c_str()), &handle, nullptr)) return 0;
    int result = 0;
    const LONG size = DocumentPropertiesW(nullptr, handle, const_cast<LPWSTR>(printer.c_str()),
                                          nullptr, nullptr, 0);
    if (size > 0) {
        std::vector<BYTE> buffer(static_cast<size_t>(size), 0);
        if (DocumentPropertiesW(nullptr, handle, const_cast<LPWSTR>(printer.c_str()),
                                reinterpret_cast<PDEVMODEW>(buffer.data()), nullptr,
                                DM_OUT_BUFFER) >= 0) {
            auto* mode = reinterpret_cast<PDEVMODEW>(buffer.data());
            if (mode->dmDuplex == DMDUP_VERTICAL) result = 1;
            else if (mode->dmDuplex == DMDUP_HORIZONTAL) result = 2;
        }
    }
    ClosePrinter(handle);
    return result;
}

bool ParsePageRange(const std::wstring& spec, int pageCount,
                    std::vector<int>& pages, std::wstring& error) {
    pages.clear();
    error.clear();
    if (pageCount <= 0) {
        error = L"文档没有可打印的页面";
        return false;
    }
    std::wstring normalized;
    normalized.reserve(spec.size());
    for (wchar_t c : spec) normalized.push_back(NormalizeRangeChar(c));
    normalized = TrimCopy(normalized);
    if (normalized.empty()) {
        error = L"请输入页码范围，例如 1-3,5";
        return false;
    }
    std::wstring lower = normalized;
    for (wchar_t& c : lower) c = static_cast<wchar_t>(std::towlower(c));
    if (lower == L"all" || lower == L"*" || normalized == L"全部" ||
        normalized == L"所有" || normalized == L"全部页面") {
        pages.resize(static_cast<size_t>(pageCount));
        std::iota(pages.begin(), pages.end(), 1);
        return true;
    }

    // Drop spaces hugging a dash so "1 - 3" reads as "1-3", while "1 3" stays
    // two separate tokens.
    std::wstring compact;
    compact.reserve(normalized.size());
    for (size_t i = 0; i < normalized.size(); ++i) {
        const wchar_t c = normalized[i];
        if (c == L' ' || c == L'\t') {
            size_t next = i;
            while (next < normalized.size() &&
                   (normalized[next] == L' ' || normalized[next] == L'\t')) {
                ++next;
            }
            if (!compact.empty() && compact.back() == L'-') {
                i = next - 1;
                continue;
            }
            if (next < normalized.size() && normalized[next] == L'-') {
                i = next - 1;
                continue;
            }
            compact.push_back(L' ');
            continue;
        }
        compact.push_back(c);
    }

    std::vector<std::wstring> tokens;
    std::wstring token;
    for (wchar_t c : compact) {
        if (c == L',' || c == L';' || c == L' ') {
            if (!token.empty()) {
                tokens.push_back(token);
                token.clear();
            }
        } else {
            token.push_back(c);
        }
    }
    if (!token.empty()) tokens.push_back(token);
    if (tokens.empty()) {
        error = L"请输入页码范围，例如 1-3,5";
        return false;
    }

    std::set<int> uniquePages;
    for (const std::wstring& item : tokens) {
        const size_t dash = item.find(L'-');
        int first = 0;
        int last = 0;
        if (dash == std::wstring::npos) {
            if (!ParseNumber(item, first)) {
                error = L"页码范围格式不正确：" + item;
                return false;
            }
            last = first;
        } else {
            if (item.find(L'-', dash + 1) != std::wstring::npos ||
                !ParseNumber(item.substr(0, dash), first) ||
                !ParseNumber(item.substr(dash + 1), last)) {
                error = L"页码范围格式不正确：" + item;
                return false;
            }
            if (first > last) {
                error = L"起始页不能大于结束页：" + item;
                return false;
            }
        }
        if (first < 1 || last < 1) {
            error = L"页码必须从 1 开始";
            return false;
        }
        if (first > pageCount || last > pageCount) {
            error = L"页码超出范围（共 " + std::to_wstring(pageCount) + L" 页）";
            return false;
        }
        for (int page = first; page <= last; ++page) uniquePages.insert(page);
    }
    if (uniquePages.empty()) {
        error = L"请输入页码范围，例如 1-3,5";
        return false;
    }
    pages.assign(uniquePages.begin(), uniquePages.end());
    return true;
}

std::wstring FormatPageRanges(const std::vector<int>& pages) {
    std::wstring out;
    size_t i = 0;
    while (i < pages.size()) {
        size_t j = i;
        while (j + 1 < pages.size() && pages[j + 1] == pages[j] + 1) ++j;
        if (!out.empty()) out += L",";
        if (j == i) {
            out += std::to_wstring(pages[i]);
        } else {
            out += std::to_wstring(pages[i]) + L"-" + std::to_wstring(pages[j]);
        }
        i = j + 1;
    }
    return out;
}

PrinterJob::PrinterJob() = default;
PrinterJob::~PrinterJob() { Abort(); }

void PrinterJob::Cleanup() {
    if (dc_) {
        DeleteDC(dc_);
        dc_ = nullptr;
    }
    if (printer_) {
        ClosePrinter(printer_);
        printer_ = nullptr;
    }
    devMode_.clear();
    documentName_.clear();
    outputPath_.clear();
    docStarted_ = false;
    pageOpen_ = false;
}

bool PrinterJob::Begin(const JobOptions& options, std::wstring& error) {
    error.clear();
    Abort();
    if (options.printer.empty()) {
        error = L"未选择打印机";
        return false;
    }
    const std::wstring& name = options.printer;
    HANDLE handle = nullptr;
    if (!OpenPrinterW(const_cast<LPWSTR>(name.c_str()), &handle, nullptr)) {
        error = WinError(L"打开打印机", GetLastError());
        return false;
    }
    printer_ = handle;

    const LONG size = DocumentPropertiesW(nullptr, handle, const_cast<LPWSTR>(name.c_str()),
                                          nullptr, nullptr, 0);
    if (size <= 0) {
        error = L"无法读取打印机配置";
        Cleanup();
        return false;
    }
    const size_t bytes = static_cast<size_t>(size);
    std::vector<BYTE> base(bytes, 0);
    if (DocumentPropertiesW(nullptr, handle, const_cast<LPWSTR>(name.c_str()),
                            reinterpret_cast<PDEVMODEW>(base.data()), nullptr,
                            DM_OUT_BUFFER) < 0) {
        error = L"无法读取打印机默认设置";
        Cleanup();
        return false;
    }

    std::vector<BYTE> input(bytes, 0);
    std::vector<BYTE> output(bytes, 0);
    std::memcpy(input.data(), base.data(), bytes);
    auto* inMode = reinterpret_cast<PDEVMODEW>(input.data());
    inMode->dmFields |= DM_DUPLEX | DM_ORIENTATION | DM_COPIES;
    inMode->dmDuplex = options.duplex == 2 ? DMDUP_HORIZONTAL
                       : options.duplex == 1 ? DMDUP_VERTICAL
                                             : DMDUP_SIMPLEX;
    inMode->dmOrientation = DMORIENT_PORTRAIT;
    inMode->dmCopies = 1;

    LONG merged = DocumentPropertiesW(nullptr, handle, const_cast<LPWSTR>(name.c_str()),
                                      reinterpret_cast<PDEVMODEW>(output.data()),
                                      reinterpret_cast<PDEVMODEW>(input.data()),
                                      DM_IN_BUFFER | DM_OUT_BUFFER);
    if (merged < 0) {
        // The driver rejected the requested duplex mode; fall back to simplex.
        std::memcpy(input.data(), base.data(), bytes);
        inMode = reinterpret_cast<PDEVMODEW>(input.data());
        inMode->dmFields |= DM_DUPLEX | DM_ORIENTATION | DM_COPIES;
        inMode->dmDuplex = DMDUP_SIMPLEX;
        inMode->dmOrientation = DMORIENT_PORTRAIT;
        inMode->dmCopies = 1;
        merged = DocumentPropertiesW(nullptr, handle, const_cast<LPWSTR>(name.c_str()),
                                     reinterpret_cast<PDEVMODEW>(output.data()),
                                     reinterpret_cast<PDEVMODEW>(input.data()),
                                     DM_IN_BUFFER | DM_OUT_BUFFER);
        if (merged < 0) std::memcpy(output.data(), base.data(), bytes);
    }
    devMode_ = std::move(output);
    documentName_ = options.documentName.empty() ? L"PentPDF 文档" : options.documentName;
    outputPath_ = options.outputPath;

    dc_ = CreateDCW(L"WINSPOOL", name.c_str(), nullptr,
                    reinterpret_cast<PDEVMODEW>(devMode_.data()));
    if (!dc_) {
        error = WinError(L"创建打印机设备上下文", GetLastError());
        Cleanup();
        return false;
    }
    dpiX_ = GetDeviceCaps(dc_, LOGPIXELSX);
    dpiY_ = GetDeviceCaps(dc_, LOGPIXELSY);
    if (dpiX_ <= 0) dpiX_ = 96;
    if (dpiY_ <= 0) dpiY_ = 96;
    printableW_ = GetDeviceCaps(dc_, HORZRES);
    printableH_ = GetDeviceCaps(dc_, VERTRES);
    if (printableW_ <= 0) {
        const int offset = std::max(0, GetDeviceCaps(dc_, PHYSICALOFFSETX));
        printableW_ = GetDeviceCaps(dc_, PHYSICALWIDTH) - offset * 2;
    }
    if (printableH_ <= 0) {
        const int offset = std::max(0, GetDeviceCaps(dc_, PHYSICALOFFSETY));
        printableH_ = GetDeviceCaps(dc_, PHYSICALHEIGHT) - offset * 2;
    }
    if (printableW_ <= 0) printableW_ = dpiX_ * 8;
    if (printableH_ <= 0) printableH_ = dpiY_ * 11;

    DOCINFOW info{};
    info.cbSize = sizeof(info);
    info.lpszDocName = documentName_.c_str();
    info.lpszOutput = outputPath_.empty() ? nullptr : outputPath_.c_str();
    if (StartDocW(dc_, &info) <= 0) {
        error = WinError(L"启动打印任务", GetLastError());
        Cleanup();
        return false;
    }
    docStarted_ = true;
    return true;
}

bool PrinterJob::StartPage(std::wstring& error) {
    error.clear();
    if (!dc_ || !docStarted_) {
        error = L"打印任务尚未开始";
        return false;
    }
    if (::StartPage(dc_) <= 0) {
        error = WinError(L"开始打印页", GetLastError());
        return false;
    }
    pageOpen_ = true;
    return true;
}

bool PrinterJob::EndPage(std::wstring& error) {
    error.clear();
    if (!dc_ || !pageOpen_) return true;
    pageOpen_ = false;
    if (::EndPage(dc_) <= 0) {
        error = WinError(L"结束打印页", GetLastError());
        return false;
    }
    return true;
}

bool PrinterJob::End(std::wstring& error) {
    error.clear();
    if (!dc_ || !docStarted_) {
        Cleanup();
        return true;
    }
    if (pageOpen_) {
        pageOpen_ = false;
        if (::EndPage(dc_) <= 0) {
            error = WinError(L"结束打印页", GetLastError());
            docStarted_ = false;
            AbortDoc(dc_);
            Cleanup();
            return false;
        }
    }
    const int result = EndDoc(dc_);
    docStarted_ = false;
    if (result <= 0) {
        error = WinError(L"结束打印任务", GetLastError());
        Cleanup();
        return false;
    }
    Cleanup();
    return true;
}

void PrinterJob::Abort() {
    if (dc_ && docStarted_) {
        if (pageOpen_) {
            ::EndPage(dc_);
            pageOpen_ = false;
        }
        AbortDoc(dc_);
    }
    docStarted_ = false;
    pageOpen_ = false;
    Cleanup();
}

} // namespace pent::printing
