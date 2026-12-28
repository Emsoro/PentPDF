#include "ReaderVm.h"

#include "DocxDocument.h"
#include "EpubDocument.h"
#include "PdfDocument.h"
#include "XlsxDocument.h"
#include "TextInput.h"

#include <windows.h>
#include <shellapi.h>

#include <algorithm>
#include <chrono>
#include <cmath>
#include <cwctype>
#include <iterator>
#include <thread>

#define REG(name) Make(#name, name)

namespace pent {
namespace {

constexpr int kToolSelect = 0;
constexpr int kToolPan = 1;
constexpr int kToolHighlight = 2;
constexpr int kToolNote = 3;
constexpr int kToolInk = 4;
constexpr wchar_t kAppVersion[] = L"1.6.1";

// Palettes shared by the second toolbar row. Highlights are drawn translucent,
// notes/ink at full opacity; the exact ARGB is stored in the sidecar.
constexpr uint32_t kHighlightColors[6] = {
    0xFFFFD54F, 0xFF9FD900, 0xFFFF7EB6, 0xFF7EC8FF, 0xFFFFA64F, 0xFFB79CFF};
constexpr uint32_t kNoteColors[6] = {
    0xFFFFD54F, 0xFF9FD900, 0xFFFF7EB6, 0xFF7EC8FF, 0xFFFFA64F, 0xFFB79CFF};
constexpr uint32_t kInkColors[6] = {
    0xFF23273D, 0xFFFF4D4D, 0xFF2563EB, 0xFF2E9E5B, 0xFFFF9F0A, 0xFF8E5BD6};
constexpr float kInkWidths[3] = {1.2f, 2.2f, 4.0f};

std::wstring Stamp() {
    const auto t = std::chrono::system_clock::now().time_since_epoch().count();
    return std::to_wstring(static_cast<unsigned long long>(t));
}

std::wstring FileName(const std::wstring& path) {
    const size_t slash = path.find_last_of(L"\\/");
    return slash == std::wstring::npos ? path : path.substr(slash + 1);
}

} // namespace

ReaderVm::ReaderVm()
    : outline_(std::make_shared<wui::ObservableList<OutlineNode>>()) {
    REG(Book); REG(Outline); REG(Annotations); REG(TocSelected);
    REG(TocVisible); REG(ColumnSpecs); REG(Documents); REG(TabSelectedIndex);
    REG(SideTabs); REG(SideTabIndex); REG(OutlineRevision);
    REG(TocTabActive); REG(AnnotTabActive);
    REG(ViewMode); REG(PageIndex); REG(Zoom); REG(ScrollOffset); REG(Tool);
    REG(PanActive); REG(HighlightActive); REG(NoteActive);
    REG(SelectionText); REG(SelectionSeq);
    REG(SearchText); REG(SearchActive); REG(SearchCountText); REG(SearchSeq);
    REG(AnnotationIndex); REG(AnnotationChangedSeq); REG(NotePrompt); REG(NoteDialogText);
    REG(NoteDialogOpen); REG(NoteDialogResult);
    REG(CloseRequested); REG(ClosePromptMessage); REG(ClosePromptOpen);
    REG(ClosePromptResult);
    REG(AboutOpen); REG(AboutVersionText); REG(AboutStatusText); REG(AboutUpdateVisible);
    REG(CanPrint); REG(PrintOpen); REG(PrintPrinterItems); REG(PrintPrinterIndex);
    REG(PrintRangeCurrentLabel);
    REG(PrintRangeAll); REG(PrintRangeCurrent); REG(PrintRangeCustom);
    REG(PrintRangeText); REG(PrintRangeHint); REG(PrintRangeValid); REG(PrintRangeError);
    REG(PrintDuplexSupported); REG(PrintDuplexSingle); REG(PrintDuplexLong); REG(PrintDuplexShort);
    REG(PrintDuplexHint); REG(PrintBusy); REG(PrintProgress); REG(PrintStatusText);
    REG(PrintCanStart);
    REG(ActivePath); REG(DocumentTitle); REG(StatusText); REG(StatusLabel);
    REG(PageText); REG(PageNumberText); REG(PageTotalText); REG(ZoomText); REG(AnnotationCountText); REG(ModeHint);
    REG(AnnotationTabText); REG(ToolStatusText);
    REG(SelectToolActive); REG(PanToolActive); REG(HighlightToolActive); REG(NoteToolActive); REG(InkToolActive);
    REG(HLBlockOn); REG(HLUnderlineOn); REG(HLStrikeOn);
    REG(HLColor0On); REG(HLColor1On); REG(HLColor2On);
    REG(HLColor3On); REG(HLColor4On); REG(HLColor5On);
    REG(NoteStickyOn); REG(NoteCircleOn);
    REG(NoteColor0On); REG(NoteColor1On); REG(NoteColor2On);
    REG(NoteColor3On); REG(NoteColor4On); REG(NoteColor5On);
    REG(InkRoundOn); REG(InkSquareOn);
    REG(InkFineOn); REG(InkMediumOn); REG(InkBoldOn);
    REG(InkColor0On); REG(InkColor1On); REG(InkColor2On);
    REG(InkColor3On); REG(InkColor4On); REG(InkColor5On);
    REG(SingleModeActive); REG(TwoModeActive); REG(ContinuousModeActive);
    REG(SingleBg); REG(SingleFg); REG(TwoBg); REG(TwoFg);
    REG(ContinuousBg); REG(ContinuousFg);
    REG(ReadProgress); REG(IsDirty); REG(IsDark);
    REG(OpenCommand); REG(CloseCommand);
    REG(CloseOthersCommand); REG(CloseAllCommand);
    REG(SaveAnnotationsCommand);
    REG(ZoomInCommand); REG(ZoomOutCommand); REG(FitCommand);
    REG(PrevPageCommand); REG(NextPageCommand); REG(ToggleTocCommand);
    REG(ExpandAllCommand); REG(CollapseAllCommand);
    REG(SinglePageCommand); REG(TwoPageCommand); REG(ContinuousCommand);
    REG(CopyCommand); REG(HighlightCommand); REG(AddNoteCommand);
    REG(EditNoteCommand);
    REG(NoteSaveCommand); REG(NoteCancelCommand);
    REG(DeleteAnnotationCommand); REG(ClearAllAnnotationsCommand); REG(ThemeCommand);
    REG(AboutCommand); REG(AboutCloseCommand); REG(AboutDownloadCommand);
    REG(AboutWebsiteCommand);
    REG(PrintCommand); REG(PrintStartCommand); REG(PrintCancelCommand);
    REG(MinimizeCommand); REG(MaximizeCommand); REG(CloseWindowCommand);
    REG(SelectToolCommand); REG(PanToolCommand); REG(HighlightToolCommand); REG(NoteToolCommand); REG(InkToolCommand);
    REG(SelectTocCommand); REG(SelectAnnotationsCommand);
    REG(SearchNextCommand); REG(SearchPrevCommand);

    BindCommand("Open", OpenCommand, [this] { OpenDocument(); });
    BindCommand("Close", CloseCommand, [this] { RequestClose(); });
    BindCommand("CloseOthers", CloseOthersCommand, [this] { RequestCloseOthers(); });
    BindCommand("CloseAll", CloseAllCommand, [this] { RequestCloseAll(); });
    BindCommand("Save", SaveAnnotationsCommand, [this] { SaveAnnotations(); });
    BindCommand("ZoomIn", ZoomInCommand, [this] { ZoomIn(); });
    BindCommand("ZoomOut", ZoomOutCommand, [this] { ZoomOut(); });
    BindCommand("Fit", FitCommand, [this] { FitWidth(); });
    BindCommand("Prev", PrevPageCommand, [this] { PrevPage(); });
    BindCommand("Next", NextPageCommand, [this] { NextPage(); });
    BindCommand("ToggleToc", ToggleTocCommand, [this] { ToggleToc(); });
    BindCommand("ExpandAll", ExpandAllCommand, [this] { ExpandAll(); });
    BindCommand("CollapseAll", CollapseAllCommand, [this] { CollapseAll(); });
    BindCommand("Single", SinglePageCommand, [this] { SetViewMode(0); });
    BindCommand("TwoPage", TwoPageCommand, [this] { SetViewMode(1); });
    BindCommand("Continuous", ContinuousCommand, [this] { SetViewMode(2); });
    BindCommand("Copy", CopyCommand, [this] { CopySelection(); });
    BindCommand("Highlight", HighlightCommand, [this] { HighlightSelection(); });
    BindCommand("AddNote", AddNoteCommand, [this] { AddNote(); });
    BindCommand("EditNote", EditNoteCommand, [this] { EditNote(); });
    BindCommand("NoteSave", NoteSaveCommand, [this] { NoteDialogResult.Set(1); });
    BindCommand("NoteCancel", NoteCancelCommand, [this] { NoteDialogResult.Set(0); });
    BindCommand("DeleteAnnotation", DeleteAnnotationCommand, [this] { DeleteAnnotation(); });
    BindCommand("ClearAllAnnotations", ClearAllAnnotationsCommand, [this] { ClearAllAnnotations(); });
    BindCommand("Theme", ThemeCommand, [this] { ToggleTheme(); });
    BindCommand("About", AboutCommand, [this] { OpenAbout(); });
    BindCommand("AboutClose", AboutCloseCommand, [this] { CloseAbout(); });
    BindCommand("AboutDownload", AboutDownloadCommand, [this] { DownloadUpdate(); });
    BindCommand("AboutWebsite", AboutWebsiteCommand, [this] { OpenWebsite(); });
    BindCommand("Print", PrintCommand, [this] { OpenPrint(); });
    BindCommand("PrintStart", PrintStartCommand, [this] { StartPrint(); });
    BindCommand("PrintCancel", PrintCancelCommand, [this] { CancelPrint(); });
    BindCommand("MinimizeWindow", MinimizeCommand, [] {
        if (HWND hwnd = GetActiveWindow()) ShowWindow(hwnd, SW_MINIMIZE);
    });
    BindCommand("MaximizeWindow", MaximizeCommand, [] {
        if (HWND hwnd = GetActiveWindow())
            ShowWindow(hwnd, IsZoomed(hwnd) ? SW_RESTORE : SW_MAXIMIZE);
    });
    BindCommand("CloseWindow", CloseWindowCommand, [] {
        // WM_CLOSE, not DestroyWindow: the host still owns placement and onClosing.
        if (HWND hwnd = GetActiveWindow()) PostMessageW(hwnd, WM_CLOSE, 0, 0);
    });
    BindCommand("SelectTool", SelectToolCommand, [this] { SetTool(kToolSelect); });
    BindCommand("PanTool", PanToolCommand, [this] { SetTool(kToolPan); });
    BindCommand("HighlightTool", HighlightToolCommand, [this] { SetTool(kToolHighlight); });
    BindCommand("NoteTool", NoteToolCommand, [this] { SetTool(kToolNote); });
    BindCommand("InkTool", InkToolCommand, [this] { SetTool(kToolInk); });
    BindCommand("SelectToc", SelectTocCommand, [this] { SelectToc(); });
    BindCommand("SelectAnnotations", SelectAnnotationsCommand, [this] { SelectAnnotations(); });
    BindCommand("SearchNext", SearchNextCommand, [this] { NextSearchHit(); });
    BindCommand("SearchPrev", SearchPrevCommand, [this] { PrevSearchHit(); });

    Watch(TocSelected, [this](const wui::Value& v) { OnTocSelected(v); });
    Watch(SelectionSeq, [this](const wui::Value& v) { OnSelectionChanged(v); });
    Watch(SearchText, [this](const wui::Value&) { OnSearchTextChanged(); });
    Watch(CloseRequested, [this](const wui::Value& v) { OnCloseRequested(v); });
    Watch(ClosePromptResult, [this](const wui::Value& v) { OnCloseResult(v); });
    Watch(NoteDialogResult, [this](const wui::Value& v) { OnNoteResult(v); });
    Watch(PrintRangeAll, [this](const wui::Value& v) {
        if (printSync_ || !v.flag) return;
        printSync_ = true;
        PrintRangeCurrent.Set(false);
        PrintRangeCustom.Set(false);
        printSync_ = false;
        UpdatePrintRange();
    });
    Watch(PrintRangeCurrent, [this](const wui::Value& v) {
        if (printSync_ || !v.flag) return;
        printSync_ = true;
        PrintRangeAll.Set(false);
        PrintRangeCustom.Set(false);
        printSync_ = false;
        UpdatePrintRange();
    });
    Watch(PrintRangeCustom, [this](const wui::Value& v) {
        if (printSync_ || !v.flag) return;
        printSync_ = true;
        PrintRangeAll.Set(false);
        PrintRangeCurrent.Set(false);
        if (PrintRangeText.Get().empty() && printPageCount_ > 0) {
            const int current = std::clamp(PageIndex.Get(), 1, printPageCount_);
            PrintRangeText.Set(std::to_wstring(current));
        }
        printSync_ = false;
        UpdatePrintRange();
    });
    Watch(PrintRangeText, [this](const wui::Value&) {
        if (printSync_ || !PrintOpen.Get()) return;
        if (!PrintRangeCustom.Get()) {
            printSync_ = true;
            PrintRangeCustom.Set(true);
            PrintRangeAll.Set(false);
            PrintRangeCurrent.Set(false);
            printSync_ = false;
        }
        UpdatePrintRange();
    });
    Watch(PrintPrinterIndex, [this](const wui::Value&) {
        if (printSync_ || !PrintOpen.Get()) return;
        UpdatePrinterState();
    });
    Watch(PrintDuplexSingle, [this](const wui::Value& v) {
        if (printSync_ || !v.flag) return;
        printSync_ = true;
        PrintDuplexLong.Set(false);
        PrintDuplexShort.Set(false);
        printSync_ = false;
    });
    Watch(PrintDuplexLong, [this](const wui::Value& v) {
        if (printSync_ || !v.flag) return;
        printSync_ = true;
        PrintDuplexSingle.Set(false);
        PrintDuplexShort.Set(false);
        printSync_ = false;
    });
    Watch(PrintDuplexShort, [this](const wui::Value& v) {
        if (printSync_ || !v.flag) return;
        printSync_ = true;
        PrintDuplexSingle.Set(false);
        PrintDuplexLong.Set(false);
        printSync_ = false;
    });
    Watch(AnnotationIndex, [this](const wui::Value& v) { OnAnnotationSelected(v); });
    Watch(PanActive, [this](const wui::Value& v) {
        if (busy_) return;
        if (v.flag) SyncTool(kToolPan);
        else if (Tool.Get() == kToolPan) SyncTool(kToolSelect);
    });
    Watch(HighlightActive, [this](const wui::Value& v) {
        if (busy_) return;
        if (v.flag) SyncTool(kToolHighlight);
        else if (Tool.Get() == kToolHighlight) SyncTool(kToolSelect);
    });
    Watch(NoteActive, [this](const wui::Value& v) {
        if (busy_) return;
        if (v.flag) SyncTool(kToolNote);
        else if (Tool.Get() == kToolNote) SyncTool(kToolSelect);
    });
    // ---- second toolbar row: radio groups update the current Book's styles ---
    BindStyleGroup({&HLBlockOn, &HLUnderlineOn, &HLStrikeOn},
                   [this](int i) { highlightShape_ = i; ApplyBookStyles(); });
    BindStyleGroup({&HLColor0On, &HLColor1On, &HLColor2On,
                    &HLColor3On, &HLColor4On, &HLColor5On},
                   [this](int i) { highlightColor_ = kHighlightColors[i]; ApplyBookStyles(); });

    BindStyleGroup({&NoteStickyOn, &NoteCircleOn},
                   [this](int i) { noteShape_ = i; ApplyBookStyles(); });
    BindStyleGroup({&NoteColor0On, &NoteColor1On, &NoteColor2On,
                    &NoteColor3On, &NoteColor4On, &NoteColor5On},
                   [this](int i) { noteColor_ = kNoteColors[i]; ApplyBookStyles(); });

    BindStyleGroup({&InkRoundOn, &InkSquareOn},
                   [this](int i) { inkTip_ = i; ApplyBookStyles(); });
    BindStyleGroup({&InkFineOn, &InkMediumOn, &InkBoldOn},
                   [this](int i) { inkWidth_ = i; ApplyBookStyles(); });
    BindStyleGroup({&InkColor0On, &InkColor1On, &InkColor2On,
                    &InkColor3On, &InkColor4On, &InkColor5On},
                   [this](int i) { inkColor_ = kInkColors[i]; ApplyBookStyles(); });

    Watch(AnnotationChangedSeq, [this](const wui::Value& v) {
        // The DocumentView commits ink strokes itself; bump = new annotation.
        // Annotations are saved automatically, including freehand ink.
        if (switching_ || static_cast<int>(v.num) <= 0) return;
        SaveAnnotations();
    });
    Watch(PageIndex, [this](const wui::Value&) {
        if (!switching_) {
            PageNumberText.Set(CurrentBook() ? std::to_wstring(PageIndex.Get()) : L"0");
            SaveReadingPosition();
        }
        RefreshStatus();
    });
    Watch(Zoom, [this](const wui::Value&) {
        if (!switching_) SaveReadingPosition();
        RefreshStatus();
    });
    Watch(ViewMode, [this](const wui::Value&) {
        // Mode is part of the active file's reading position, not just a global
        // toolbar choice: save it so each tab can restore its own view.
        if (!switching_) SaveReadingPosition();
        RefreshStatus();
    });
    Watch(TabSelectedIndex, [this](const wui::Value& v) { OnTabSelectedIndex(v); });
    Watch(TocVisible, [this](const wui::Value& v) {
        settings_.tocVisible = v.flag;
        ColumnSpecs.Set(v.flag ? L"268,1*" : L"0,1*");
        settings_.Save();
    });
    Watch(SideTabIndex, [this](const wui::Value& v) {
        OnSideTabIndex(v);
        settings_.sideTabIndex = static_cast<int>(v.num);
        settings_.Save();
    });
    Watch(AnnotationTabText, [this](const wui::Value&) {
        if (!sideTabs_ || sideTabs_->Count() < 2) return;
        auto tab = sideTabs_->At(1);
        tab->SetTitle(L"注释");
        const std::wstring count = AnnotationTabText.Get();
        tab->SetBadge(count == L"0" ? L"" : count);
    });
    Watch(PageNumberText, [this](const wui::Value& v) { OnPageNumberText(v); });

    // Restore persisted user settings: browse mode and theme survive restarts.
    // LoadPath resumes each document's own page from the recents list.
    settings_.Load();
    IsDark.Set(settings_.isDark);
    SetViewMode(std::clamp(settings_.viewMode, 0, 2));
    TocVisible.Set(settings_.tocVisible);
    ColumnSpecs.Set(settings_.tocVisible ? L"268,1*" : L"0,1*");
    SideTabIndex.Set(settings_.sideTabIndex);

    documents_ = std::make_shared<wui::ObservableList<wui::TabEntryModel>>();
    Documents.Set(std::static_pointer_cast<wui::RefObject>(documents_));

    sideTabs_ = std::make_shared<wui::ObservableList<wui::TabEntryModel>>();
    auto tocTab = std::make_shared<wui::TabEntryModel>();
    tocTab->SetTitle(L"目录");
    tocTab->SetClosable(false);
    auto annotTab = std::make_shared<wui::TabEntryModel>();
    annotTab->SetTitle(L"注释");
    annotTab->SetClosable(false);
    sideTabs_->Add(tocTab);
    sideTabs_->Add(annotTab);
    SideTabs.Set(std::static_pointer_cast<wui::RefObject>(sideTabs_));

    const wui::Color navy{0.137f, 0.161f, 0.286f, 1.0f};
    const wui::Color white{1.0f, 1.0f, 1.0f, 1.0f};
    const wui::Color fill{0.945f, 0.953f, 0.976f, 1.0f};
    const wui::Color text{0.137f, 0.153f, 0.239f, 1.0f};
    SingleBg.Set(navy); SingleFg.Set(white);
    TwoBg.Set(fill); TwoFg.Set(text);
    ContinuousBg.Set(fill); ContinuousFg.Set(text);

    StatusText.Set(L"PentPDF — open a PDF to begin");
    StatusLabel.Set(L"文档就绪");
    DocumentTitle.Set(L"未打开文档");
    PageText.Set(L"0 / 0");
    ZoomText.Set(L"100%");
    AnnotationCountText.Set(L"0 条");
    Annotations.Set(std::static_pointer_cast<wui::RefObject>(
        std::make_shared<wui::ObservableList<Annotation>>()));
}

#undef REG

void ReaderVm::BindCommand(const char* name, wui::ObservableProperty<wui::RefPtr>& prop,
                           std::function<void()> fn) {
    (void)name;
    auto command = std::make_shared<wui::RelayCommand>(std::move(fn));
    commands_.push_back(command);
    prop.Set(std::static_pointer_cast<wui::RefObject>(command));
}

std::shared_ptr<pent::Book> ReaderVm::CurrentBook() const {
    return AsBook(Book.Get());
}

int ReaderVm::AnnotationCount() const {
    auto book = CurrentBook();
    return book && book->annotations ? book->annotations->Count() : 0;
}

int ReaderVm::TabCount() const {
    return static_cast<int>(states_.size());
}

void ReaderVm::UpdateActiveTabModel() {
    if (activeTab_ < 0 || activeTab_ >= static_cast<int>(states_.size())) return;
    if (activeTab_ >= static_cast<int>(documents_->Count())) return;
    auto tab = documents_->At(activeTab_);
    if (!tab) return;
    tab->SetTitle(states_[activeTab_]->title);
    tab->SetDirty(states_[activeTab_]->dirty);
}

// Persists the active document's reading position into the recents list. Cheap
// enough to call on every page change: the file is a few hundred bytes.
void ReaderVm::SaveReadingPosition() {
    if (activeTab_ < 0 || activeTab_ >= static_cast<int>(states_.size())) return;
    auto book = CurrentBook();
    if (!book || !book->doc) return;
    settings_.TouchRecent(states_[activeTab_]->path, PageIndex.Get(), Zoom.Get(),
                          ViewMode.Get());
    settings_.Save();
}

// The session is the set of tabs that are still open, not the whole recent
// history. Closing a tab rewrites this list, so startup cannot reopen it.
void ReaderVm::SaveOpenDocuments() {
    settings_.openDocs.clear();
    for (const auto& state : states_)
        if (state && !state->path.empty()) settings_.openDocs.push_back(state->path);
    settings_.sessionTabIndex = activeTab_ >= 0 ? activeTab_ : 0;
    settings_.Save();
}

void ReaderVm::SaveActiveToState() {
    if (activeTab_ < 0 || activeTab_ >= static_cast<int>(states_.size())) return;
    auto& state = states_[activeTab_];
    state->page = PageIndex.Get();
    state->zoom = Zoom.Get();
    state->viewMode = ViewMode.Get();
    state->dirty = IsDirty.Get();
    UpdateActiveTabModel();
}

void ReaderVm::ActivateTab(int index) {
    if (index < 0 || index >= static_cast<int>(states_.size())) return;
    SaveActiveToState();
    switching_ = true;
    activeTab_ = index;
    auto state = states_[index];

    Book.Set(std::static_pointer_cast<wui::RefObject>(state->book));
    ApplyBookStyles();
    Outline.Set(std::static_pointer_cast<wui::RefObject>(state->outline));
    OutlineRevision.Set(OutlineRevision.Get() + 1);
    Annotations.Set(std::static_pointer_cast<wui::RefObject>(state->book->annotations->List()));
    ActivePath.Set(state->path);
    DocumentTitle.Set(state->title);
    PageIndex.Set(state->page);
    PageNumberText.Set(std::to_wstring(state->page));
    Zoom.Set(state->zoom);
    ViewMode.Set(state->viewMode);
    settings_.viewMode = state->viewMode;
    ScrollOffset.Set(0.0);
    SelectionText.Set(L"");
    SelectionSeq.Set(0);
    SearchText.Set(L"");
    SearchCountText.Set(L"");
    AnnotationIndex.Set(-1);
    IsDirty.Set(state->dirty);
    TocSelected.Set(nullptr);
    TabSelectedIndex.Set(index);
    UpdateActiveTabModel();
    RefreshStatus();
    switching_ = false;
}

void ReaderVm::RemoveTab(int index) {
    if (index < 0 || index >= static_cast<int>(states_.size())) return;
    switching_ = true;
    states_.erase(states_.begin() + index);
    documents_->RemoveAt(static_cast<size_t>(index));
    if (states_.empty()) {
        activeTab_ = -1;
        TabSelectedIndex.Set(-1);
        switching_ = false;
        SaveOpenDocuments();
        CloseActive();
        return;
    }
    switching_ = false;
    ActivateTab(std::min(index, static_cast<int>(states_.size()) - 1));
    SaveOpenDocuments();
}

void ReaderVm::OnTabSelectedIndex(const wui::Value& v) {
    if (switching_) return;
    ActivateTab(static_cast<int>(v.num));
    SaveOpenDocuments();
}

void ReaderVm::OnSideTabIndex(const wui::Value& v) {
    const bool toc = static_cast<int>(v.num) == 0;
    TocTabActive.Set(toc);
    AnnotTabActive.Set(!toc);
}

void ReaderVm::OnPageNumberText(const wui::Value& v) {
    if (switching_ || busy_) return;
    (void)v;
    try {
        int target = std::stoi(PageNumberText.Get());
        auto book = CurrentBook();
        int count = book && book->doc ? book->doc->PageCount() : 1;
        if (target < 1) target = 1;
        if (target > count) target = count;
        PageIndex.Set(target);
    } catch (...) {
        PageNumberText.Set(std::to_wstring(PageIndex.Get()));
    }
}

void ReaderVm::SelectToc() {
    SideTabIndex.Set(0);
    TocTabActive.Set(true);
    AnnotTabActive.Set(false);
}

void ReaderVm::SelectAnnotations() {
    SideTabIndex.Set(1);
    TocTabActive.Set(false);
    AnnotTabActive.Set(true);
}

// Editing the query only drops stale highlights and arms a debounced search.
// SearchAll() + QuadsForRange() over a whole document is too costly to run on
// every keystroke, so the real work is deferred to PumpSearch/CommitSearch.
void ReaderVm::OnSearchTextChanged() {
    if (auto book = CurrentBook()) {
        book->searchHits.clear();
        book->searchMarks.clear();
        book->activeSearchHit = -1;
    }
    const std::wstring text = SearchText.Get();
    SearchActive.Set(!text.empty());
    SearchCountText.Set(L"");
    SearchSeq.Set(SearchSeq.Get() + 1);
    searchPending_ = true;
    searchChangedAt_ = std::chrono::steady_clock::now();
}

void ReaderVm::CommitSearch() {
    if (searchPending_) RunSearch();
}

bool ReaderVm::PumpSearch() {
    if (!searchPending_) return false;
    if (std::chrono::steady_clock::now() - searchChangedAt_ < std::chrono::milliseconds(400))
        return false;
    RunSearch();
    return true;
}

bool ReaderVm::PumpBackground() {
    bool changed = false;
    for (const auto& state : states_) {
        if (state && state->book && state->book->doc &&
            state->book->doc->PollBackground()) {
            changed = true;
        }
    }
    if (changed) RefreshStatus();
    return changed;
}

void ReaderVm::RunSearch() {
    auto book = CurrentBook();
    const std::wstring needle = SearchText.Get();
    searchPending_ = false;
    SearchActive.Set(!needle.empty());
    if (!book || !book->doc) {
        if (book) {
            book->searchHits.clear();
            book->searchMarks.clear();
            book->activeSearchHit = -1;
        }
        SearchCountText.Set(L"");
        SearchSeq.Set(SearchSeq.Get() + 1);
        return;
    }
    book->searchHits.clear();
    book->searchMarks.clear();
    book->activeSearchHit = -1;
    if (!needle.empty()) {
        book->searchHits = book->doc->SearchAll(needle);
        RefreshSearchMarks();
    }
    if (needle.empty()) SearchCountText.Set(L"");
    else if (book->searchHits.empty()) SearchCountText.Set(L"无结果");
    else SearchCountText.Set(L"1 / " + std::to_wstring(book->searchHits.size()));
    SearchSeq.Set(SearchSeq.Get() + 1);
}

void ReaderVm::RefreshSearchMarks() {
    auto book = CurrentBook();
    if (!book || !book->doc) return;
    book->searchMarks.clear();
    const bool isXlsx = book->doc->Format() == L"xlsx";
    int activeSheet = -1;
    if (isXlsx) {
        if (auto* xd = dynamic_cast<XlsxDocument*>(book->doc.get()))
            activeSheet = xd->ActiveSheet();
    }
    book->searchMarks.reserve(book->searchHits.size());
    for (size_t i = 0; i < book->searchHits.size(); ++i) {
        const auto& hit = book->searchHits[i];
        if (isXlsx && hit.sheet != activeSheet) continue;
        SearchMark mark;
        mark.index = static_cast<int>(i);
        mark.page = hit.page;
        mark.quads = book->doc->QuadsForRange(hit.page, hit.start, hit.end);
        book->searchMarks.push_back(std::move(mark));
    }
}

void ReaderVm::NextSearchHit() {
    CommitSearch();
    auto book = CurrentBook();
    if (!book || book->searchHits.empty()) return;
    const int n = static_cast<int>(book->searchHits.size());
    book->activeSearchHit = (book->activeSearchHit + 1) % n;
    SearchCountText.Set(std::to_wstring(book->activeSearchHit + 1) + L" / " + std::to_wstring(n));
    SearchSeq.Set(SearchSeq.Get() + 1);
    const auto hit = book->searchHits[book->activeSearchHit];
    bool sheetChanged = false;
    if (book->doc->Format() == L"xlsx") {
        if (auto* xd = dynamic_cast<XlsxDocument*>(book->doc.get())) {
            if (xd->ActiveSheet() != hit.sheet && xd->SetActiveSheet(hit.sheet)) {
                sheetChanged = true;
                RefreshSearchMarks();
            }
        }
    }
    if (sheetChanged) {
        Book.Set(nullptr);
        Book.Set(std::static_pointer_cast<wui::RefObject>(book));
    }
    PageIndex.Set(hit.page);
}

void ReaderVm::PrevSearchHit() {
    CommitSearch();
    auto book = CurrentBook();
    if (!book || book->searchHits.empty()) return;
    const int n = static_cast<int>(book->searchHits.size());
    book->activeSearchHit = book->activeSearchHit <= 0 ? n - 1 : book->activeSearchHit - 1;
    SearchCountText.Set(std::to_wstring(book->activeSearchHit + 1) + L" / " + std::to_wstring(n));
    SearchSeq.Set(SearchSeq.Get() + 1);
    const auto hit = book->searchHits[book->activeSearchHit];
    bool sheetChanged = false;
    if (book->doc->Format() == L"xlsx") {
        if (auto* xd = dynamic_cast<XlsxDocument*>(book->doc.get())) {
            if (xd->ActiveSheet() != hit.sheet && xd->SetActiveSheet(hit.sheet)) {
                sheetChanged = true;
                RefreshSearchMarks();
            }
        }
    }
    if (sheetChanged) {
        Book.Set(nullptr);
        Book.Set(std::static_pointer_cast<wui::RefObject>(book));
    }
    PageIndex.Set(hit.page);
}

void ReaderVm::AddOutlineBranch(const std::shared_ptr<OutlineNode>& node) {
    if (!node) return;
    outline_->Add(node);
    for (const auto& child : node->Children()) AddOutlineBranch(child);
}

OutlineNode* ReaderVm::FindNode(const std::shared_ptr<OutlineNode>& node, wui::RefPtr target) {
    if (!node) return nullptr;
    if (std::static_pointer_cast<wui::RefObject>(node) == target) return node.get();
    for (const auto& child : node->Children()) {
        if (auto* found = FindNode(child, target)) return found;
    }
    return nullptr;
}

void ReaderVm::ExpandBranch(const std::shared_ptr<OutlineNode>& node, bool expanded) {
    if (!node) return;
    node->IsExpanded.Set(expanded);
    for (const auto& child : node->Children()) ExpandBranch(child, expanded);
}

bool ReaderVm::LoadPath(const std::wstring& path, std::wstring& error) {
    // Backends produce the same IDocument shape; only the file extension picks
    // the parser. An unknown extension is tried as PDF for backward compatibility.
    std::shared_ptr<IDocument> doc;
    const std::wstring lower = [&] {
        std::wstring s = path;
        std::transform(s.begin(), s.end(), s.begin(),
                       [](wchar_t c) { return static_cast<wchar_t>(std::towlower(c)); });
        return s;
    }();
    if (lower.size() > 5 && lower.substr(lower.size() - 5) == L".epub") {
        auto epub = std::make_shared<EpubDocument>();
        if (!epub->Open(path, error)) return false;
        doc = epub;
    } else if (lower.size() > 5 && lower.substr(lower.size() - 5) == L".docx") {
        auto docx = std::make_shared<DocxDocument>();
        if (!docx->Open(path, error)) return false;
        doc = docx;
    } else if (lower.size() > 5 && lower.substr(lower.size() - 5) == L".xlsx") {
        auto xlsx = std::make_shared<XlsxDocument>();
        if (!xlsx->Open(path, error)) return false;
        doc = xlsx;
    } else {
        auto pdf = std::make_shared<PdfDocument>();
        if (!pdf->Open(path, error)) return false;
        doc = pdf;
    }

    auto store = std::make_shared<AnnotationStore>();
    store->SetSidecar(path + L".pentpdf.json");
    store->Load(); // a missing/corrupt sidecar means "no annotations", not "no book"
    auto book = std::make_shared<pent::Book>();
    book->doc = doc;
    book->annotations = store;

    auto state = std::make_shared<DocState>();
    state->book = book;
    state->outline = std::make_shared<wui::ObservableList<OutlineNode>>();
    state->path = path;
    state->title = FileName(path);
    // Resume this document's last reading position, zoom and browse mode; a
    // document never opened before starts at page 1 in continuous mode.
    int resumePage = 1;
    double resumeZoom = 1.0;
    int resumeMode = 2;
    settings_.FindRecent(path, resumePage, resumeZoom, resumeMode);
    resumeMode = std::clamp(resumeMode, 0, 2);
    resumePage = std::clamp(resumePage, 1, std::max(1, doc->PageCount()));
    // Older builds stored the EPUB width fit (often ~50%) as the zoom; that value
    // means "shrink the page" now, so a reflowable book starts at 100% instead.
    if (doc->Reflowable()) resumeZoom = 1.0;
    resumeZoom = resumeZoom > 0 ? resumeZoom : 1.0;
    state->page = resumePage;
    state->zoom = resumeZoom;
    state->viewMode = resumeMode;
    state->dirty = false;

    std::function<void(const std::shared_ptr<OutlineNode>&)> addBranch =
        [&](const std::shared_ptr<OutlineNode>& node) {
            if (!node) return;
            state->outline->Add(node);
            for (const auto& child : node->Children()) addBranch(child);
        };
    auto roots = doc->Outline();
    if (roots.empty()) {
        for (int p = 1; p <= doc->PageCount(); ++p) {
            state->outline->Add(std::make_shared<OutlineNode>(L"Page " + std::to_wstring(p), p));
        }
    } else {
        for (const auto& node : roots) addBranch(node);
    }

    auto tab = std::make_shared<wui::TabEntryModel>();
    tab->SetTitle(state->title);
    tab->SetClosable(true);
    tab->SetDirty(false);
    tab->SetContent(std::static_pointer_cast<wui::RefObject>(book));
    states_.push_back(state);
    documents_->Add(tab);

    ActivateTab(static_cast<int>(states_.size()) - 1);
    // Newly opened documents start with the outline sidebar collapsed; only a
    // session restore keeps the sidebar state the user left behind.
    if (!restoringSession_) TocVisible.Set(false);
    // Record the document in recents right away, and in the session only when
    // this is a real open rather than a restore in progress.
    settings_.TouchRecent(path, resumePage, resumeZoom, state->viewMode);
    if (!restoringSession_) SaveOpenDocuments();
    return true;
}

bool ReaderVm::RestoreLastSession() {
    if (!states_.empty() || settings_.openDocs.empty()) return false;
    // Snapshot before loading: LoadPath updates recents and, outside a restore,
    // would rewrite the session as it grows. A moved/deleted file is simply
    // skipped instead of leaving a stale tab behind.
    const std::vector<std::wstring> paths = settings_.openDocs;
    const int wantedTab = settings_.sessionTabIndex;
    restoringSession_ = true;
    for (const auto& path : paths) {
        std::wstring error;
        LoadPath(path, error);
    }
    if (!states_.empty())
        ActivateTab(std::clamp(wantedTab, 0, static_cast<int>(states_.size()) - 1));
    restoringSession_ = false;
    SaveOpenDocuments();
    return !states_.empty();
}

void ReaderVm::RefreshStatus() {
    UpdateActiveTabModel();
    SingleModeActive.Set(ViewMode.Get() == 0);
    TwoModeActive.Set(ViewMode.Get() == 1);
    ContinuousModeActive.Set(ViewMode.Get() == 2);
    const wui::Color navy{0.137f, 0.161f, 0.286f, 1.0f};
    const wui::Color white{1.0f, 1.0f, 1.0f, 1.0f};
    const wui::Color fill{0.945f, 0.953f, 0.976f, 1.0f};
    const wui::Color text{0.137f, 0.153f, 0.239f, 1.0f};
    const bool single = ViewMode.Get() == 0;
    const bool two = ViewMode.Get() == 1;
    const bool continuous = ViewMode.Get() == 2;
    SingleBg.Set(single ? navy : fill); SingleFg.Set(single ? white : text);
    TwoBg.Set(two ? navy : fill); TwoFg.Set(two ? white : text);
    ContinuousBg.Set(continuous ? navy : fill); ContinuousFg.Set(continuous ? white : text);
    auto book = CurrentBook();
    const bool canPrint = book && book->doc &&
                          (book->doc->Format() == L"pdf" || book->doc->Format() == L"docx");
    CanPrint.Set(canPrint);
    if (!book || !book->doc) {
        StatusText.Set(L"PentPDF — open a PDF to begin");
        StatusLabel.Set(L"文档就绪");
        PageText.Set(L"0 / 0");
        PageNumberText.Set(L"0");
        PageTotalText.Set(L"0");
        ZoomText.Set(L"100%");
        AnnotationCountText.Set(L"0 条");
        AnnotationTabText.Set(L"0");
        ToolStatusText.Set(L"选择");
        ReadProgress.Set(0.0);
        return;
    }
    const int count = book->doc->PageCount();
    const int page = std::clamp(PageIndex.Get(), 1, std::max(1, count));
    const int zoomPercent = static_cast<int>(Zoom.Get() * 100);
    const int annotations = AnnotationCount();

    PageText.Set(std::to_wstring(page) + L" / " + std::to_wstring(count));
    PageNumberText.Set(std::to_wstring(page));
    PageTotalText.Set(std::to_wstring(count));
    ZoomText.Set(std::to_wstring(zoomPercent) + L"%");
    AnnotationCountText.Set(std::to_wstring(annotations) + L" 条");
    AnnotationTabText.Set(std::to_wstring(annotations));
    const std::wstring toolName = Tool.Get() == kToolPan ? L"平移"
        : Tool.Get() == kToolHighlight ? L"高亮"
        : Tool.Get() == kToolNote ? L"笔记"
        : Tool.Get() == kToolInk ? L"笔绘" : L"选择";
    const size_t selected = book->selection.text.size();
    ToolStatusText.Set(toolName + (selected ? L" · " + std::to_wstring(selected) + L" 字符" : L""));
    ReadProgress.Set(static_cast<double>(page) / std::max(1, count));
    StatusLabel.Set(IsDirty.Get() ? L"有未保存注释" : L"文档就绪");

    std::wstring status = ActivePath.Get();
    status += L"   ·   page " + std::to_wstring(page) + L"/" + std::to_wstring(count);
    status += L"   ·   " + std::to_wstring(zoomPercent) + L"%";
    status += L"   ·   " + std::to_wstring(annotations) + L" annotations";
    if (IsDirty.Get()) status += L"   ·   modified";
    StatusText.Set(status);
}

void ReaderVm::SyncTool(int tool) {
    if (busy_) return;
    busy_ = true;
    Tool.Set(tool);
    PanActive.Set(tool == kToolPan);
    HighlightActive.Set(tool == kToolHighlight);
    NoteActive.Set(tool == kToolNote);
    SelectToolActive.Set(tool == kToolSelect);
    PanToolActive.Set(tool == kToolPan);
    HighlightToolActive.Set(tool == kToolHighlight);
    NoteToolActive.Set(tool == kToolNote);
    InkToolActive.Set(tool == kToolInk);
    RefreshStatus();
    busy_ = false;
}

void ReaderVm::SetTool(int tool) { SyncTool(tool); }

void ReaderVm::BindStyleGroup(std::initializer_list<StyleFlag*> flags,
                              std::function<void(int)> apply) {
    const std::vector<StyleFlag*> group(flags);
    for (size_t i = 0; i < group.size(); ++i) {
        Watch(*group[i], [this, group, i, apply](const wui::Value& v) {
            // Only the option that became true changes the style. ToggleButton
            // groups need the ViewModel to uncheck their siblings; RadioButton
            // groups already do it, and setting false again is harmless.
            if (styleBusy_ || !v.flag) return;
            styleBusy_ = true;
            for (size_t j = 0; j < group.size(); ++j)
                if (j != i) group[j]->Set(false);
            apply(static_cast<int>(i));
            styleBusy_ = false;
        });
    }
}

void ReaderVm::ApplyBookStyles() {
    auto book = CurrentBook();
    if (!book) return;
    book->highlightColor = highlightColor_;
    book->highlightShape = highlightShape_;
    book->noteColor = noteColor_;
    book->noteShape = noteShape_;
    book->inkColor = inkColor_;
    book->inkWidth = inkWidth_;
    book->inkTip = inkTip_;
}

void ReaderVm::SetViewMode(int mode) {
    const int m = std::clamp(mode, 0, 2);
    if (activeTab_ >= 0 && activeTab_ < static_cast<int>(states_.size()))
        states_[activeTab_]->viewMode = m;
    ViewMode.Set(m);
    ModeHint.Set(m == 0 ? L"单页" : m == 1 ? L"双页" : L"连续滚动");
    RefreshStatus();
    settings_.viewMode = m;
    settings_.Save();
}

void ReaderVm::OpenDocument() {
    if (!dialogs_) return;
    wui::FileDialogRequest request;
    request.title = L"Open a document";
    request.defaultExtension = L"pdf";
    request.filters = {{L"PDF / EPUB / Word / Excel files", L"*.pdf;*.epub;*.docx;*.xlsx"},
                       {L"PDF files", L"*.pdf"},
                       {L"EPUB files", L"*.epub"},
                       {L"Word documents", L"*.docx"},
                       {L"Excel workbooks", L"*.xlsx"},
                       {L"All files", L"*.*"}};
    const auto result = dialogs_->ShowOpen(request);
    if (!result.accepted || result.paths.empty()) return;
    std::wstring error;
    if (!LoadPath(result.paths.front(), error)) StatusText.Set(L"Cannot open: " + error);
}

void ReaderVm::SaveAnnotations() {
    auto book = CurrentBook();
    if (!book || !book->annotations) return;
    if (book->annotations->Save()) {
        IsDirty.Set(false);
        if (activeTab_ >= 0 && activeTab_ < static_cast<int>(states_.size()))
            states_[activeTab_]->dirty = false;
        RefreshStatus();
    } else {
        IsDirty.Set(true);
        if (activeTab_ >= 0 && activeTab_ < static_cast<int>(states_.size()))
            states_[activeTab_]->dirty = true;
        StatusText.Set(L"Could not save annotations next to the document.");
    }
}

void ReaderVm::CloseActive() {
    auto emptyStore = std::make_shared<AnnotationStore>();
    outline_->Clear();
    Book.Set(nullptr);
    Outline.Set(std::static_pointer_cast<wui::RefObject>(outline_));
    OutlineRevision.Set(OutlineRevision.Get() + 1);
    Annotations.Set(std::static_pointer_cast<wui::RefObject>(emptyStore->List()));
    TocSelected.Set(nullptr);
    ActivePath.Set(L"");
    DocumentTitle.Set(L"未打开文档");
    StatusLabel.Set(L"文档就绪");
    PageIndex.Set(1);
    Zoom.Set(1.0);
    ScrollOffset.Set(0.0);
    SelectionText.Set(L"");
    SelectionSeq.Set(0);
    SearchText.Set(L"");
    SearchCountText.Set(L"");
    IsDirty.Set(false);
    NoteDialogOpen.Set(false);
    ClosePromptOpen.Set(false);
    RefreshStatus();
}

void ReaderVm::RequestClose() {
    if (batchClosing_) return;
    pendingCloseTab_ = activeTab_;
    auto book = CurrentBook();
    if (!book || !book->annotations || !book->annotations->IsDirty()) {
        RemoveTab(pendingCloseTab_);
        return;
    }
    NoteDialogOpen.Set(false);
    ClosePromptResult.Set(-1);
    ClosePromptMessage.Set(L"Annotations in " + ActivePath.Get() +
                           L" have not been saved. Save them before closing?");
    ClosePromptOpen.Set(true);
}

void ReaderVm::RequestCloseOthers() {
    if (busy_ || batchClosing_) return;
    SaveActiveToState();
    std::wstring keepPath;
    if (activeTab_ >= 0 && activeTab_ < static_cast<int>(states_.size()))
        keepPath = states_[activeTab_]->path;
    std::vector<int> indices;
    // Descending: removing a later tab never shifts an index still in the queue.
    for (int i = static_cast<int>(states_.size()) - 1; i >= 0; --i)
        if (i != activeTab_) indices.push_back(i);
    StartBatchClose(std::move(indices), keepPath);
}

void ReaderVm::RequestCloseAll() {
    if (busy_ || batchClosing_) return;
    SaveActiveToState();
    std::vector<int> indices;
    for (int i = static_cast<int>(states_.size()) - 1; i >= 0; --i) indices.push_back(i);
    StartBatchClose(std::move(indices), L"");
}

void ReaderVm::StartBatchClose(std::vector<int> indices, const std::wstring& keepPath) {
    if (indices.empty()) return;
    pendingCloseQueue_ = std::move(indices);
    batchKeepPath_ = keepPath;
    batchClosing_ = true;
    ContinueBatchClose();
}

void ReaderVm::ContinueBatchClose() {
    while (!pendingCloseQueue_.empty()) {
        const int index = pendingCloseQueue_.front();
        if (index < 0 || index >= static_cast<int>(states_.size())) {
            pendingCloseQueue_.erase(pendingCloseQueue_.begin());
            continue;
        }
        const auto state = states_[index];
        if (state && state->book && state->book->annotations &&
            state->book->annotations->IsDirty()) {
            NoteDialogOpen.Set(false);
            ClosePromptResult.Set(-1);
            ClosePromptMessage.Set(L"Annotations in " + state->path +
                                   L" have not been saved. Save them before closing?");
            ClosePromptOpen.Set(true);
            return;
        }
        pendingCloseQueue_.erase(pendingCloseQueue_.begin());
        RemoveTab(index);
    }
    FinishBatchClose();
}

void ReaderVm::ApplyBatchCloseChoice(int choice) {
    if (pendingCloseQueue_.empty()) return;
    if (choice == 0) { // Cancel stops the remaining batch, not just this tab.
        FinishBatchClose();
        return;
    }
    const int index = pendingCloseQueue_.front();
    const auto state = states_[index];
    pendingCloseQueue_.erase(pendingCloseQueue_.begin());
    busy_ = true;
    ClosePromptOpen.Set(false);
    bool canClose = false;
    if (choice == 1) { // Save
        if (state && state->book && state->book->annotations &&
            state->book->annotations->Save()) {
            state->dirty = false;
            if (index == activeTab_) IsDirty.Set(false);
            canClose = true;
        } else {
            StatusText.Set(L"Could not save annotations — document kept open.");
        }
    } else if (choice == 2) { // Don't save: reload the sidecar, discarding changes
        if (state && state->book && state->book->annotations) {
            state->book->annotations->Load();
            state->dirty = false;
            if (index == activeTab_) IsDirty.Set(false);
            canClose = true;
        }
    }
    if (canClose) RemoveTab(index);
    ClosePromptResult.Set(-1);
    busy_ = false;
    if (!canClose) FinishBatchClose();
    else ContinueBatchClose();
}

void ReaderVm::FinishBatchClose() {
    pendingCloseQueue_.clear();
    batchClosing_ = false;
    ClosePromptOpen.Set(false);
    ClosePromptResult.Set(-1);
    // Close others keeps the right-clicked tab selected even though the remaining
    // document shifted to index 0 while lower-indexed tabs were removed.
    if (!batchKeepPath_.empty()) {
        for (int i = 0; i < static_cast<int>(states_.size()); ++i) {
            if (states_[i]->path == batchKeepPath_) {
                ActivateTab(i);
                break;
            }
        }
    }
    batchKeepPath_.clear();
    RefreshStatus();
}

void ReaderVm::OnCloseRequested(const wui::Value& v) {
    if (busy_ || batchClosing_) return;
    const int index = static_cast<int>(v.num);
    CloseRequested.Set(-1); // edge signal: a second close must fire again
    if (index < 0 || index >= static_cast<int>(states_.size())) return;
    pendingCloseTab_ = index;
    if (index != activeTab_ || !IsDirty.Get()) {
        RemoveTab(index);
        return;
    }
    NoteDialogOpen.Set(false);
    ClosePromptResult.Set(-1);
    ClosePromptMessage.Set(L"Annotations in " + states_[index]->path +
                           L" have not been saved. Save them before closing?");
    ClosePromptOpen.Set(true);
}

void ReaderVm::OnCloseResult(const wui::Value& v) {
    if (busy_) return;
    const int choice = static_cast<int>(v.num);
    if (choice < 0) return;
    if (batchClosing_) {
        ApplyBatchCloseChoice(choice);
        return;
    }
    busy_ = true;
    ClosePromptOpen.Set(false);
    auto book = CurrentBook();
    if (choice == 1) { // Save
        if (book && book->annotations && book->annotations->Save()) {
            IsDirty.Set(false);
            RemoveTab(pendingCloseTab_);
        } else {
            StatusText.Set(L"Could not save annotations — document kept open.");
        }
    } else if (choice == 2) { // Don't save: reload the sidecar, discarding changes
        if (book && book->annotations) book->annotations->Load();
        RemoveTab(pendingCloseTab_);
    } // 0 = Cancel: leave everything untouched
    pendingCloseTab_ = -1;
    ClosePromptResult.Set(-1);
    busy_ = false;
    RefreshStatus();
}

void ReaderVm::ZoomIn() { Zoom.Set(std::min(4.0, Zoom.Get() * 1.25)); }
void ReaderVm::ZoomOut() { Zoom.Set(std::max(0.25, Zoom.Get() / 1.25)); }
void ReaderVm::FitWidth() { Zoom.Set(1.0); }
void ReaderVm::PrevPage() {
    const int step = ViewMode.Get() == 1 ? 2 : 1; // dual page advances by a spread
    PageIndex.Set(std::max(1, PageIndex.Get() - step));
}
void ReaderVm::NextPage() {
    auto book = CurrentBook();
    const int count = book && book->doc ? book->doc->PageCount() : 1;
    const int step = ViewMode.Get() == 1 ? 2 : 1;
    PageIndex.Set(std::min(count, PageIndex.Get() + step));
}

void ReaderVm::ToggleToc() {
    TocVisible.Set(!TocVisible.Get());
}

void ReaderVm::ExpandAll() {
    auto list = std::dynamic_pointer_cast<wui::ObservableList<OutlineNode>>(Outline.Get());
    if (!list) return;
    for (size_t i = 0; i < list->Count(); ++i) ExpandBranch(list->At(i), true);
    OutlineRevision.Set(OutlineRevision.Get() + 1);
}
void ReaderVm::CollapseAll() {
    auto list = std::dynamic_pointer_cast<wui::ObservableList<OutlineNode>>(Outline.Get());
    if (!list) return;
    for (size_t i = 0; i < list->Count(); ++i) ExpandBranch(list->At(i), false);
    OutlineRevision.Set(OutlineRevision.Get() + 1);
}

void ReaderVm::ToggleTheme() {
    IsDark.Set(!IsDark.Get());
    settings_.isDark = IsDark.Get();
    settings_.Save();
}

void ReaderVm::MinimizeWindow() {
    if (HWND hwnd = GetActiveWindow()) ShowWindow(hwnd, SW_MINIMIZE);
}

void ReaderVm::ToggleMaximizeWindow() {
    if (HWND hwnd = GetActiveWindow())
        ShowWindow(hwnd, IsZoomed(hwnd) ? SW_RESTORE : SW_MAXIMIZE);
}

void ReaderVm::CloseWindow() {
    // WM_CLOSE, not DestroyWindow: the host still owns placement and onClosing.
    if (HWND hwnd = GetActiveWindow()) PostMessageW(hwnd, WM_CLOSE, 0, 0);
}

void ReaderVm::OpenAbout() {
    AboutOpen.Set(true);
    AboutStatusText.Set(L"正在检查更新…");
    AboutUpdateVisible.Set(false);
    aboutDownloadUrl_.clear();
    auto probe = std::make_shared<AboutProbe>();
    aboutProbe_ = probe;
    std::thread([probe]() {
        const int length = ::WideCharToMultiByte(CP_UTF8, 0, kAppVersion,
                                                 static_cast<int>(std::size(kAppVersion) - 1),
                                                 nullptr, 0, nullptr, nullptr);
        std::string narrow(static_cast<std::size_t>(length > 0 ? length : 0), '\0');
        if (length > 0) {
            ::WideCharToMultiByte(CP_UTF8, 0, kAppVersion,
                                  static_cast<int>(std::size(kAppVersion) - 1), narrow.data(),
                                  length, nullptr, nullptr);
        }
        probe->result = update::CheckAppUpdate(update::SelfAppId(), narrow);
        probe->done.store(true, std::memory_order_release);
    }).detach();
}

void ReaderVm::CloseAbout() {
    AboutOpen.Set(false);
    aboutProbe_.reset();
    AboutUpdateVisible.Set(false);
    aboutDownloadUrl_.clear();
}

void ReaderVm::ApplyAboutResult(bool ok, bool newer, const std::wstring& version,
                                const std::wstring& downloadUrl) {
    if (!ok) {
        AboutStatusText.Set(L"检查更新失败");
        AboutUpdateVisible.Set(false);
        aboutDownloadUrl_.clear();
    } else if (newer) {
        AboutStatusText.Set(L"发现新版本 " + version);
        AboutUpdateVisible.Set(true);
        aboutDownloadUrl_ = downloadUrl;
    } else {
        AboutStatusText.Set(L"已是最新版本");
        AboutUpdateVisible.Set(false);
        aboutDownloadUrl_.clear();
    }
}

bool ReaderVm::PollAboutUpdate() {
    if (!aboutProbe_ || !aboutProbe_->done.load(std::memory_order_acquire)) return false;
    const update::UpdateResult result = aboutProbe_->result;
    aboutProbe_.reset();
    if (!AboutOpen.Get()) return false;
    ApplyAboutResult(result.ok, result.newer, result.version, result.downloadUrl);
    return true;
}

void ReaderVm::DownloadUpdate() {
    if (!aboutDownloadUrl_.empty()) {
        ::ShellExecuteW(nullptr, L"open", aboutDownloadUrl_.c_str(), nullptr, nullptr,
                        SW_SHOWNORMAL);
    }
}

void ReaderVm::OpenWebsite() {
    ::ShellExecuteW(nullptr, L"open", L"https://www.emsoro.cn", nullptr, nullptr,
                    SW_SHOWNORMAL);
}

// ---------------------------------------------------------------------------
// Printing
// ---------------------------------------------------------------------------
void ReaderVm::OpenPrint() {
    if (printState_) PollPrint(); // flush a job that finished since the last frame
    if (printState_) return;      // still running
    auto book = CurrentBook();
    if (!book || !book->doc) return;
    const std::wstring format = book->doc->Format();
    if (format != L"pdf" && format != L"docx") {
        StatusText.Set(L"仅支持打印 PDF 和 DOCX 文档");
        return;
    }

    printSync_ = true;
    printDoc_.reset();
    printPages_.clear();
    printPageCount_ = 0;
    PrintProgress.Set(0.0);
    PrintBusy.Set(false);
    PrintStatusText.Set(L"");
    PrintRangeText.Set(L"");
    PrintRangeAll.Set(true);
    PrintRangeCurrent.Set(false);
    PrintRangeCustom.Set(false);
    PrintDuplexSingle.Set(true);
    PrintDuplexLong.Set(false);
    PrintDuplexShort.Set(false);
    PrintDuplexSupported.Set(false);
    PrintDuplexHint.Set(L"");
    PrintRangeError.Set(L"");
    PrintRangeValid.Set(true);
    PrintRangeHint.Set(L"");
    PrintRangeCurrentLabel.Set(L"当前页（第 " + std::to_wstring(PageIndex.Get()) + L" 页）");

    printers_ = printing::ListPrinters();
    std::wstring items;
    int defaultIndex = -1;
    for (size_t i = 0; i < printers_.size(); ++i) {
        if (!items.empty()) items += L";";
        items += printers_[i].name;
        if (printers_[i].isDefault) defaultIndex = static_cast<int>(i);
    }
    if (defaultIndex < 0 && !printers_.empty()) defaultIndex = 0;
    PrintPrinterItems.Set(items);
    PrintPrinterIndex.Set(defaultIndex);

    if (defaultIndex >= 0) {
        const std::wstring& printerName = printers_[static_cast<size_t>(defaultIndex)].name;
        const bool supported = printing::PrinterSupportsDuplex(printerName);
        PrintDuplexSupported.Set(supported);
        int defaultDuplex = supported ? printing::PrinterDefaultDuplex(printerName) : 0;
        PrintDuplexSingle.Set(defaultDuplex == 0);
        PrintDuplexLong.Set(defaultDuplex == 1);
        PrintDuplexShort.Set(defaultDuplex == 2);
        PrintDuplexHint.Set(supported ? L"" : L"该打印机不支持自动双面打印，将按单面输出");
    } else {
        PrintDuplexHint.Set(L"");
    }

    // PDF prints the open document directly. DOCX gets a private instance laid
    // out at its own paper size so printing neither depends on the window size
    // nor disturbs the reading view's pagination; the worker then owns it alone.
    std::wstring error;
    if (format == L"pdf") {
        printDoc_ = book->doc;
    } else {
        auto docx = std::make_shared<DocxDocument>();
        if (!docx->Open(book->doc->Path(), error)) {
            PrintStatusText.Set(L"无法准备打印：" + error);
        } else {
            docx->LayoutForPrint();
            printDoc_ = docx;
        }
    }
    printPageCount_ = printDoc_ ? printDoc_->PageCount() : 0;
    if (printers_.empty() && PrintStatusText.Get().empty())
        PrintStatusText.Set(L"未找到打印机，请先在系统中安装打印机");

    printSync_ = false;
    UpdatePrintRange();
    PrintOpen.Set(true);
}

void ReaderVm::ClosePrint() {
    if (printState_ && !printState_->done.load(std::memory_order_acquire))
        printState_->cancel.store(true, std::memory_order_relaxed);
    PrintOpen.Set(false);
    PrintBusy.Set(false);
    PrintProgress.Set(0.0);
    PrintStatusText.Set(L"");
    printState_.reset();
    printDoc_.reset();
    printers_.clear();
    printPages_.clear();
    printPageCount_ = 0;
    PrintCanStart.Set(false);
}

void ReaderVm::UpdatePrinterState() {
    const int index = PrintPrinterIndex.Get();
    if (index < 0 || index >= static_cast<int>(printers_.size())) {
        printSync_ = true;
        PrintDuplexSupported.Set(false);
        PrintDuplexSingle.Set(true);
        PrintDuplexLong.Set(false);
        PrintDuplexShort.Set(false);
        PrintDuplexHint.Set(L"");
        printSync_ = false;
        UpdatePrintButtons();
        return;
    }
    const std::wstring& name = printers_[static_cast<size_t>(index)].name;
    const bool supported = printing::PrinterSupportsDuplex(name);
    printSync_ = true;
    PrintDuplexSupported.Set(supported);
    if (!supported) {
        PrintDuplexSingle.Set(true);
        PrintDuplexLong.Set(false);
        PrintDuplexShort.Set(false);
        PrintDuplexHint.Set(L"该打印机不支持自动双面打印，将按单面输出");
    } else {
        if (!PrintDuplexSingle.Get() && !PrintDuplexLong.Get() && !PrintDuplexShort.Get())
            PrintDuplexSingle.Set(true);
        PrintDuplexHint.Set(L"");
    }
    printSync_ = false;
    PrintStatusText.Set(L"");
    UpdatePrintButtons();
}

void ReaderVm::UpdatePrintRange() {
    printPages_.clear();
    PrintRangeError.Set(L"");
    PrintRangeValid.Set(true);
    if (printPageCount_ <= 0) {
        PrintRangeHint.Set(L"");
        if (printDoc_) {
            PrintRangeValid.Set(false);
            PrintRangeError.Set(L"没有可打印的页面");
        }
        UpdatePrintButtons();
        return;
    }
    const int current = std::clamp(PageIndex.Get(), 1, printPageCount_);
    if (PrintRangeAll.Get()) {
        printPages_.resize(static_cast<size_t>(printPageCount_));
        for (int i = 0; i < printPageCount_; ++i) printPages_[static_cast<size_t>(i)] = i + 1;
    } else if (PrintRangeCurrent.Get()) {
        printPages_.push_back(current);
    } else {
        std::wstring error;
        if (!printing::ParsePageRange(PrintRangeText.Get(), printPageCount_, printPages_,
                                      error)) {
            PrintRangeValid.Set(false);
            PrintRangeError.Set(error);
            PrintRangeHint.Set(L"共 " + std::to_wstring(printPageCount_) + L" 页");
            UpdatePrintButtons();
            return;
        }
    }
    std::wstring hint = L"共 " + std::to_wstring(printPageCount_) + L" 页 · 将打印 " +
                        std::to_wstring(printPages_.size()) + L" 页";
    if (printPages_.size() <= 12)
        hint += L"（" + printing::FormatPageRanges(printPages_) + L"）";
    PrintRangeHint.Set(hint);
    UpdatePrintButtons();
}

void ReaderVm::UpdatePrintButtons() {
    const int index = PrintPrinterIndex.Get();
    const bool hasPrinter = index >= 0 && index < static_cast<int>(printers_.size());
    PrintCanStart.Set(!PrintBusy.Get() && hasPrinter && PrintRangeValid.Get() &&
                      printDoc_ != nullptr && !printPages_.empty());
}

void ReaderVm::StartPrint() {
    if (printState_ && !printState_->done.load(std::memory_order_acquire)) return;
    if (!printDoc_) return;
    UpdatePrintRange();
    if (!PrintRangeValid.Get() || printPages_.empty()) return;
    const int index = PrintPrinterIndex.Get();
    if (index < 0 || index >= static_cast<int>(printers_.size())) {
        PrintStatusText.Set(L"请选择打印机");
        return;
    }
    printing::JobOptions options;
    options.printer = printers_[static_cast<size_t>(index)].name;
    if (PrintDuplexLong.Get()) options.duplex = 1;
    else if (PrintDuplexShort.Get()) options.duplex = 2;
    else options.duplex = 0;
    options.documentName = DocumentTitle.Get().empty() ? L"PentPDF 文档" : DocumentTitle.Get();
    printPrinterName_ = options.printer;
    PrintBusy.Set(true);
    PrintProgress.Set(0.0);
    PrintStatusText.Set(L"正在打印 第 1 / " + std::to_wstring(printPages_.size()) + L" 页…");
    printState_ = StartPrintJob(printDoc_, options, printPages_);
    UpdatePrintButtons();
}

void ReaderVm::CancelPrint() {
    if (printState_ && !printState_->done.load(std::memory_order_acquire)) {
        printState_->cancel.store(true, std::memory_order_relaxed);
        PrintStatusText.Set(L"正在取消打印…");
        return;
    }
    ClosePrint();
}

bool ReaderVm::PollPrint() {
    if (!printState_) return false;
    if (!printState_->done.load(std::memory_order_acquire)) {
        if (printState_->cancel.load(std::memory_order_relaxed)) {
            if (PrintStatusText.Get() != L"正在取消打印…") {
                PrintStatusText.Set(L"正在取消打印…");
                return true;
            }
            return false;
        }
        const int total = std::max(1, printState_->total.load(std::memory_order_relaxed));
        const int current = printState_->current.load(std::memory_order_relaxed);
        const double progress = std::clamp(static_cast<double>(current) / total, 0.0, 1.0);
        if (std::fabs(PrintProgress.Get() - progress) > 0.0001) {
            PrintProgress.Set(progress);
            PrintStatusText.Set(L"正在打印 第 " + std::to_wstring(std::min(current, total)) +
                                L" / " + std::to_wstring(total) + L" 页…");
            return true;
        }
        return false;
    }
    const bool ok = printState_->ok.load(std::memory_order_relaxed);
    const std::wstring message = printState_->message;
    const int printed = printState_->total.load(std::memory_order_relaxed);
    printState_.reset();
    PrintBusy.Set(false);
    if (ok) {
        const std::wstring printer = printPrinterName_;
        PrintOpen.Set(false);
        PrintProgress.Set(1.0);
        PrintStatusText.Set(L"");
        StatusText.Set(L"已发送到打印机：" + printer + L"（" + std::to_wstring(printed) + L" 页）");
        printDoc_.reset();
        printers_.clear();
        printPages_.clear();
        printPageCount_ = 0;
        PrintCanStart.Set(false);
    } else if (message == L"已取消打印") {
        PrintOpen.Set(false);
        PrintProgress.Set(0.0);
        PrintStatusText.Set(L"");
        StatusText.Set(L"已取消打印");
        printDoc_.reset();
        printers_.clear();
        printPages_.clear();
        printPageCount_ = 0;
        PrintCanStart.Set(false);
    } else {
        PrintStatusText.Set(message.empty() ? L"打印失败" : message);
        UpdatePrintButtons();
    }
    return true;
}

void ReaderVm::CopySelection() {
    auto book = CurrentBook();
    auto* clipboard = wui::ClipboardSystem::Get();
    if (!book || !clipboard || book->selection.text.empty()) return;
    clipboard->SetText(book->selection.text);
}

void ReaderVm::HighlightSelection() {
    auto book = CurrentBook();
    if (!book || !book->annotations || book->selection.Empty()) return;
    auto a = std::make_shared<Annotation>(AnnotationStore::NewId());
    a->kind = highlightShape_ == 1 ? AnnotationKind::Underline
            : highlightShape_ == 2 ? AnnotationKind::StrikeThrough
                                   : AnnotationKind::Highlight;
    a->format = book->doc ? book->doc->Format() : L"pdf";
    a->fileKey = ActivePath.Get();
    a->page = book->selection.page;
    a->quads = book->selection.quads;
    a->quote = book->selection.text;
    a->color = highlightColor_;
    a->createdAt = Stamp();
    book->annotations->Add(a);
    book->selection.Clear();
    SaveAnnotations();
}

void ReaderVm::AddNote() {
    auto book = CurrentBook();
    if (!book || book->selection.Empty()) {
        StatusText.Set(L"Select some text first, then add a note.");
        return;
    }
    pendingNote_ = book->selection;
    NoteDialogText.Set(L"");
    std::wstring quote = pendingNote_.text;
    if (quote.size() > 60) quote = quote.substr(0, 60) + L"…";
    NotePrompt.Set(L"Note on: " + quote);
    NoteDialogResult.Set(-1);
    NoteDialogOpen.Set(true);
}

void ReaderVm::EditNote() {
    auto book = CurrentBook();
    const int index = AnnotationIndex.Get();
    if (!book || !book->annotations || index < 0) {
        StatusText.Set(L"Select an annotation in the list first.");
        return;
    }
    auto a = book->annotations->At(index);
    if (!a || a->kind != AnnotationKind::Note) {
        StatusText.Set(L"Only note annotations can be edited.");
        return;
    }
    editingNoteIndex_ = index;
    NoteDialogText.Set(a->note);
    std::wstring quote = a->quote;
    if (quote.size() > 60) quote = quote.substr(0, 60) + L"…";
    NotePrompt.Set(L"Edit note on: " + quote);
    NoteDialogResult.Set(-1);
    NoteDialogOpen.Set(true);
}

void ReaderVm::OnNoteResult(const wui::Value& v) {
    if (busy_) return;
    const int result = static_cast<int>(v.num);
    if (result < 0) return;
    busy_ = true;
    NoteDialogOpen.Set(false);
    if (result == 1) {
        auto book = CurrentBook();
        if (editingNoteIndex_ >= 0) { // dialog edited an existing note
            if (book && book->annotations) {
                book->annotations->SetNote(editingNoteIndex_, NoteDialogText.Get());
                SaveAnnotations();
            }
        } else if (book && book->annotations && !pendingNote_.Empty()) {
            auto a = std::make_shared<Annotation>(AnnotationStore::NewId());
            a->kind = AnnotationKind::Note;
            a->format = book->doc ? book->doc->Format() : L"pdf";
            a->fileKey = ActivePath.Get();
            a->page = pendingNote_.page;
            a->quads = pendingNote_.quads;
            a->quote = pendingNote_.text;
            a->note = NoteDialogText.Get();
            a->color = noteColor_;
            a->markerShape = noteShape_;
            a->createdAt = Stamp();
            book->annotations->Add(a);
            book->selection.Clear();
            SaveAnnotations();
        }
    }
    pendingNote_.Clear();
    editingNoteIndex_ = -1;
    NoteDialogResult.Set(-1);
    busy_ = false;
}

void ReaderVm::OnSelectionChanged(const wui::Value& v) {
    if (busy_ || static_cast<int>(v.num) <= 0) return;
    const int tool = Tool.Get();
    if (tool == kToolHighlight) HighlightSelection();
    else if (tool == kToolNote) AddNote();
    RefreshStatus();
}

void ReaderVm::OnTocSelected(const wui::Value& v) {
    if (!v.ref) return;
    // Search the outline that is actually bound to the TreeView (per-tab), not
    // the shared outline_ list: LoadPath builds state->outline and never fills
    // outline_, so the old lookup silently found nothing and clicks were dead.
    auto list = std::dynamic_pointer_cast<wui::ObservableList<OutlineNode>>(Outline.Get());
    if (!list) return;
    for (size_t i = 0; i < list->Count(); ++i) {
        if (auto* found = FindNode(list->At(i), v.ref)) {
            // XLSX outline nodes carry the sheet index in `chapter`. Switching
            // changes the page count, so republish the book to force a relayout.
            auto book = CurrentBook();
            if (book && book->doc && book->doc->Format() == L"xlsx" &&
                found->chapter >= 0) {
                SelectSheet(found->chapter);
                return;
            }
            if (found->target > 0) PageIndex.Set(found->target);
            return;
        }
    }
}

bool ReaderVm::SelectSheet(int index) {
    auto book = CurrentBook();
    if (!book || !book->doc || book->doc->Format() != L"xlsx") return false;
    auto* xd = dynamic_cast<XlsxDocument*>(book->doc.get());
    if (!xd) return false;
    if (xd->ActiveSheet() != index) {
        if (!xd->SetActiveSheet(index)) return false;
        Book.Set(nullptr);
        Book.Set(std::static_pointer_cast<wui::RefObject>(book));
    }
    PageIndex.Set(1);
    return true;
}

void ReaderVm::DeleteAnnotation() {
    auto book = CurrentBook();
    const int index = AnnotationIndex.Get();
    if (!book || !book->annotations || index < 0) return;
    book->annotations->RemoveAt(index);
    AnnotationIndex.Set(-1);
    SaveAnnotations();
}

void ReaderVm::ClearAllAnnotations() {
    auto book = CurrentBook();
    if (!book || !book->annotations || book->annotations->Count() == 0) return;
    book->annotations->Clear();
    AnnotationIndex.Set(-1);
    SaveAnnotations();
}

void ReaderVm::OnAnnotationSelected(const wui::Value& v) {
    const int index = static_cast<int>(v.num);
    if (index < 0) return;
    auto book = CurrentBook();
    if (!book || !book->annotations) return;
    auto a = book->annotations->At(index);
    if (!a) return;
    if (a->page > 0) PageIndex.Set(a->page);

    // Paged modes: ScrollOffset is the in-page offset, so scale page units by zoom.
    // Continuous mode: PageIndex already scrolls to that page's absolute top;
    // writing a page-local y here would yank the view back toward page 1.
    if (ViewMode.Get() != 2) {
        float targetY = -1.0f;
        if (!a->quads.empty()) targetY = a->quads.front().y;
        else if (!a->points.empty()) targetY = a->points.front().y;
        if (targetY >= 0.0f) {
            const double z = std::max(0.05, Zoom.Get());
            ScrollOffset.Set(std::max(0.0, targetY * z - 120.0));
        }
    }
}

} // namespace pent
