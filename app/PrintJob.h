// Printing orchestration: renders PDF / DOCX pages into a printer device context
// on a background thread and reports progress back to the UI thread.
#pragma once

#include "Document.h"
#include "Printer.h"

#include <atomic>
#include <memory>
#include <string>
#include <vector>

namespace pent {

struct PrintJobState {
    std::atomic<bool> done{false};
    std::atomic<bool> cancel{false};
    std::atomic<int> current{0}; // 1-based page currently being printed
    std::atomic<int> total{0};
    std::atomic<bool> ok{false};
    // Written by the worker before `done` is released; read after acquire.
    std::wstring message;
};

// Synchronous worker body. `doc` must be a PDF document or a DOCX document that
// is not touched by any other thread (the dialog prepares a private instance).
bool ExecutePrintJob(const std::shared_ptr<IDocument>& doc,
                     const printing::JobOptions& options,
                     const std::vector<int>& pages,
                     PrintJobState& progress, std::wstring& error);

// Starts ExecutePrintJob on a detached worker thread. The returned state is
// polled from the UI thread.
std::shared_ptr<PrintJobState> StartPrintJob(std::shared_ptr<IDocument> doc,
                                             printing::JobOptions options,
                                             std::vector<int> pages);

} // namespace pent
