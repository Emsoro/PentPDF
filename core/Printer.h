// Windows printing helpers shared by the print dialog and the print job worker:
// printer enumeration, duplex capability, page-range parsing and a thin
// StartDoc/StartPage/EndDoc wrapper around a printer device context.
#pragma once

#include <string>
#include <vector>

#ifndef _WIN32
#error "PentPdf printing targets Windows only"
#endif

#include <windows.h>

namespace pent::printing {

struct PrinterInfo {
    std::wstring name;
    bool isDefault = false;
};

// Local and connected printers, de-duplicated. Falls back to the default
// printer when enumeration returns nothing.
std::vector<PrinterInfo> ListPrinters();
std::wstring DefaultPrinterName();

// True when the driver reports automatic duplex support (DC_DUPLEX).
bool PrinterSupportsDuplex(const std::wstring& printer);
// Printer's default duplex setting: 0 = simplex, 1 = long edge, 2 = short edge.
int PrinterDefaultDuplex(const std::wstring& printer);

// Parses a user page range such as "1-3,5" (also accepts full-width commas,
// semicolons, en dashes, spaces around '-', and "all"/"全部"). Returns sorted,
// de-duplicated 1-based page numbers.
bool ParsePageRange(const std::wstring& spec, int pageCount,
                    std::vector<int>& pages, std::wstring& error);
// Compresses sorted page numbers back into "1-3,5" for dialog hints.
std::wstring FormatPageRanges(const std::vector<int>& pages);

struct JobOptions {
    std::wstring printer;
    // 0 = simplex, 1 = duplex long edge, 2 = duplex short edge.
    int duplex = 0;
    std::wstring documentName;
    // Optional output redirection. Used by the automated print test to send a
    // job to "Microsoft Print to PDF" without prompting for a file name.
    std::wstring outputPath;
};

// One print job: owns the DEVMODE, printer handle and device context.
class PrinterJob {
public:
    PrinterJob();
    ~PrinterJob();
    PrinterJob(const PrinterJob&) = delete;
    PrinterJob& operator=(const PrinterJob&) = delete;

    bool Begin(const JobOptions& options, std::wstring& error);
    bool StartPage(std::wstring& error);
    bool EndPage(std::wstring& error);
    bool End(std::wstring& error);
    void Abort();

    HDC Dc() const { return dc_; }
    int PrintableWidth() const { return printableW_; }
    int PrintableHeight() const { return printableH_; }
    int DpiX() const { return dpiX_; }
    int DpiY() const { return dpiY_; }
    bool Active() const { return dc_ != nullptr; }

private:
    void Cleanup();

    HDC dc_ = nullptr;
    HANDLE printer_ = nullptr;
    std::vector<BYTE> devMode_;
    std::wstring documentName_;
    std::wstring outputPath_;
    int printableW_ = 0;
    int printableH_ = 0;
    int dpiX_ = 96;
    int dpiY_ = 96;
    bool docStarted_ = false;
    bool pageOpen_ = false;
};

} // namespace pent::printing
