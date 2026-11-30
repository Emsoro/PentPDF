#include "ReaderVm.h"

#include "PdfDocument.h"
#include "TextInput.h"

#include <algorithm>
#include <chrono>

#define REG(name) Make(#name, name)

namespace pent {
namespace {

constexpr int kToolSelect = 0;
constexpr int kToolPan = 1;
constexpr int kToolHighlight = 2;
constexpr int kToolNote = 3;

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
    REG(TocTabActive); REG(AnnotTabActive);
    REG(ViewMode); REG(PageIndex); REG(Zoom); REG(ScrollOffset); REG(Tool);
    REG(PanActive); REG(HighlightActive); REG(NoteActive);
    REG(SelectionText); REG(SelectionSeq);
    REG(AnnotationIndex); REG(NotePrompt); REG(NoteDialogText);
    REG(NoteDialogOpen); REG(NoteDialogResult);
    REG(CloseRequested); REG(ClosePromptMessage); REG(ClosePromptOpen);
    REG(ClosePromptResult);
    REG(ActivePath); REG(DocumentTitle); REG(StatusText); REG(StatusLabel);
    REG(PageText); REG(PageNumberText); REG(PageTotalText); REG(ZoomText); REG(AnnotationCountText); REG(ModeHint);
    REG(AnnotationTabText); REG(ToolStatusText);
    REG(SelectToolActive); REG(PanToolActive); REG(HighlightToolActive); REG(NoteToolActive);
    REG(SingleModeActive); REG(TwoModeActive); REG(ContinuousModeActive);
    REG(SingleBg); REG(SingleFg); REG(TwoBg); REG(TwoFg);
    REG(ContinuousBg); REG(ContinuousFg);
    REG(ReadProgress); REG(IsDirty); REG(IsDark);
    REG(OpenCommand); REG(CloseCommand); REG(SaveAnnotationsCommand);
    REG(ZoomInCommand); REG(ZoomOutCommand); REG(FitCommand);
    REG(PrevPageCommand); REG(NextPageCommand); REG(ToggleTocCommand);
    REG(ExpandAllCommand); REG(CollapseAllCommand);
    REG(SinglePageCommand); REG(TwoPageCommand); REG(ContinuousCommand);
    REG(CopyCommand); REG(HighlightCommand); REG(AddNoteCommand);
    REG(DeleteAnnotationCommand); REG(ThemeCommand);
    REG(SelectToolCommand); REG(PanToolCommand); REG(HighlightToolCommand); REG(NoteToolCommand);
    REG(SelectTocCommand); REG(SelectAnnotationsCommand);

    BindCommand("Open", OpenCommand, [this] { OpenDocument(); });
    BindCommand("Close", CloseCommand, [this] { RequestClose(); });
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
    BindCommand("DeleteAnnotation", DeleteAnnotationCommand, [this] { DeleteAnnotation(); });
    BindCommand("Theme", ThemeCommand, [this] { ToggleTheme(); });
    BindCommand("SelectTool", SelectToolCommand, [this] { SetTool(kToolSelect); });
    BindCommand("PanTool", PanToolCommand, [this] { SetTool(kToolPan); });
    BindCommand("HighlightTool", HighlightToolCommand, [this] { SetTool(kToolHighlight); });
    BindCommand("NoteTool", NoteToolCommand, [this] { SetTool(kToolNote); });
    BindCommand("SelectToc", SelectTocCommand, [this] { SelectToc(); });
    BindCommand("SelectAnnotations", SelectAnnotationsCommand, [this] { SelectAnnotations(); });

    Watch(TocSelected, [this](const wui::Value& v) { OnTocSelected(v); });
    Watch(SelectionSeq, [this](const wui::Value& v) { OnSelectionChanged(v); });
    Watch(CloseRequested, [this](const wui::Value& v) { OnCloseRequested(v); });
    Watch(ClosePromptResult, [this](const wui::Value& v) { OnCloseResult(v); });
    Watch(NoteDialogResult, [this](const wui::Value& v) { OnNoteResult(v); });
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
    Watch(PageIndex, [this](const wui::Value&) {
        if (!switching_) {
            PageNumberText.Set(CurrentBook() ? std::to_wstring(PageIndex.Get()) : L"0");
        }
        RefreshStatus();
    });
    Watch(Zoom, [this](const wui::Value&) { RefreshStatus(); });
    Watch(TabSelectedIndex, [this](const wui::Value& v) { OnTabSelectedIndex(v); });
    Watch(PageNumberText, [this](const wui::Value& v) { OnPageNumberText(v); });

    documents_ = std::make_shared<wui::ObservableList<wui::TabEntryModel>>();
    Documents.Set(std::static_pointer_cast<wui::RefObject>(documents_));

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
    Outline.Set(std::static_pointer_cast<wui::RefObject>(state->outline));
    Annotations.Set(std::static_pointer_cast<wui::RefObject>(state->book->annotations->List()));
    ActivePath.Set(state->path);
    DocumentTitle.Set(state->title);
    PageIndex.Set(state->page);
    PageNumberText.Set(std::to_wstring(state->page));
    Zoom.Set(state->zoom);
    ViewMode.Set(state->viewMode);
    ScrollOffset.Set(0.0);
    SelectionText.Set(L"");
    SelectionSeq.Set(0);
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
        CloseActive();
        return;
    }
    switching_ = false;
    ActivateTab(std::min(index, static_cast<int>(states_.size()) - 1));
}

void ReaderVm::OnTabSelectedIndex(const wui::Value& v) {
    if (switching_) return;
    ActivateTab(static_cast<int>(v.num));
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
    TocTabActive.Set(true);
    AnnotTabActive.Set(false);
}

void ReaderVm::SelectAnnotations() {
    TocTabActive.Set(false);
    AnnotTabActive.Set(true);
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
    auto pdf = std::make_shared<PdfDocument>();
    if (!pdf->Open(path, error)) return false;

    auto store = std::make_shared<AnnotationStore>();
    store->SetSidecar(path + L".pentpdf.json");
    store->Load(); // a missing/corrupt sidecar means "no annotations", not "no book"
    auto book = std::make_shared<pent::Book>();
    book->doc = pdf;
    book->annotations = store;

    auto state = std::make_shared<DocState>();
    state->book = book;
    state->outline = std::make_shared<wui::ObservableList<OutlineNode>>();
    state->path = path;
    state->title = FileName(path);
    state->page = 1;
    state->zoom = 1.0;
    state->viewMode = 0;
    state->dirty = false;

    std::function<void(const std::shared_ptr<OutlineNode>&)> addBranch =
        [&](const std::shared_ptr<OutlineNode>& node) {
            if (!node) return;
            state->outline->Add(node);
            for (const auto& child : node->Children()) addBranch(child);
        };
    auto roots = pdf->Outline();
    if (roots.empty()) {
        for (int p = 1; p <= pdf->PageCount(); ++p) {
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
    return true;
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
    if (!book || !book->doc) {
        StatusText.Set(L"PentPDF — open a PDF to begin");
        StatusLabel.Set(L"文档就绪");
        PageText.Set(L"0 / 0");
        PageNumberText.Set(L"0");
        PageTotalText.Set(L"0");
        ZoomText.Set(L"100%");
        AnnotationCountText.Set(L"0 条");
        AnnotationTabText.Set(L"注释");
        ToolStatusText.Set(L"选择");
        ReadProgress.Set(1.0);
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
    AnnotationTabText.Set(L"注释 " + std::to_wstring(annotations));
    const std::wstring toolName = Tool.Get() == kToolPan ? L"平移"
        : Tool.Get() == kToolHighlight ? L"高亮"
        : Tool.Get() == kToolNote ? L"笔记" : L"选择";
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
    RefreshStatus();
    busy_ = false;
}

void ReaderVm::SetTool(int tool) { SyncTool(tool); }

void ReaderVm::SetViewMode(int mode) {
    const int m = std::clamp(mode, 0, 2);
    ViewMode.Set(m);
    ModeHint.Set(m == 0 ? L"单页" : m == 1 ? L"双页" : L"连续滚动");
    RefreshStatus();
}

void ReaderVm::OpenDocument() {
    if (!dialogs_) return;
    wui::FileDialogRequest request;
    request.title = L"Open a document";
    request.defaultExtension = L"pdf";
    request.filters = {{L"PDF files", L"*.pdf"}, {L"All files", L"*.*"}};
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
        RefreshStatus();
    } else {
        StatusText.Set(L"Could not save annotations next to the document.");
    }
}

void ReaderVm::CloseActive() {
    auto emptyStore = std::make_shared<AnnotationStore>();
    outline_->Clear();
    Book.Set(nullptr);
    Outline.Set(std::static_pointer_cast<wui::RefObject>(outline_));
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
    IsDirty.Set(false);
    NoteDialogOpen.Set(false);
    ClosePromptOpen.Set(false);
    RefreshStatus();
}

void ReaderVm::RequestClose() {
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

void ReaderVm::OnCloseRequested(const wui::Value& v) {
    if (busy_) return;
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
void ReaderVm::PrevPage() { PageIndex.Set(std::max(1, PageIndex.Get() - 1)); }
void ReaderVm::NextPage() {
    auto book = CurrentBook();
    const int count = book && book->doc ? book->doc->PageCount() : 1;
    PageIndex.Set(std::min(count, PageIndex.Get() + 1));
}

void ReaderVm::ToggleToc() {
    const bool visible = !TocVisible.Get();
    TocVisible.Set(visible);
    ColumnSpecs.Set(visible ? L"268,1*" : L"34,1*");
}

void ReaderVm::ExpandAll() {
    for (size_t i = 0; i < outline_->Count(); ++i) ExpandBranch(outline_->At(i), true);
}
void ReaderVm::CollapseAll() {
    for (size_t i = 0; i < outline_->Count(); ++i) ExpandBranch(outline_->At(i), false);
}

void ReaderVm::ToggleTheme() { IsDark.Set(!IsDark.Get()); }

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
    a->kind = AnnotationKind::Highlight;
    a->format = L"pdf";
    a->fileKey = ActivePath.Get();
    a->page = book->selection.page;
    a->quads = book->selection.quads;
    a->quote = book->selection.text;
    a->color = 0xFFFFD54F;
    a->createdAt = Stamp();
    book->annotations->Add(a);
    book->selection.Clear();
    IsDirty.Set(true);
    RefreshStatus();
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

void ReaderVm::OnNoteResult(const wui::Value& v) {
    if (busy_) return;
    const int result = static_cast<int>(v.num);
    if (result < 0) return;
    busy_ = true;
    NoteDialogOpen.Set(false);
    if (result == 1) {
        auto book = CurrentBook();
        if (book && book->annotations && !pendingNote_.Empty()) {
            auto a = std::make_shared<Annotation>(AnnotationStore::NewId());
            a->kind = AnnotationKind::Note;
            a->format = L"pdf";
            a->fileKey = ActivePath.Get();
            a->page = pendingNote_.page;
            a->quads = pendingNote_.quads;
            a->quote = pendingNote_.text;
            a->note = NoteDialogText.Get();
            a->color = 0xFF7EC8FF;
            a->createdAt = Stamp();
            book->annotations->Add(a);
            book->selection.Clear();
            IsDirty.Set(true);
            RefreshStatus();
        }
    }
    pendingNote_.Clear();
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
    for (size_t i = 0; i < outline_->Count(); ++i) {
        if (auto* found = FindNode(outline_->At(i), v.ref)) {
            if (found->target > 0) PageIndex.Set(found->target);
            return;
        }
    }
}

void ReaderVm::DeleteAnnotation() {
    auto book = CurrentBook();
    const int index = AnnotationIndex.Get();
    if (!book || !book->annotations || index < 0) return;
    book->annotations->RemoveAt(index);
    IsDirty.Set(true);
    AnnotationIndex.Set(-1);
    RefreshStatus();
}

void ReaderVm::OnAnnotationSelected(const wui::Value& v) {
    const int index = static_cast<int>(v.num);
    if (index < 0) return;
    auto book = CurrentBook();
    if (!book || !book->annotations) return;
    auto a = book->annotations->At(index);
    if (!a) return;
    if (a->page > 0) PageIndex.Set(a->page);
    if (!a->quads.empty()) ScrollOffset.Set(std::max(0.0f, a->quads.front().y - 120.0f));
}

} // namespace pent
