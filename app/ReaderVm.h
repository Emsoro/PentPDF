// PentPdf page ViewModel. Every name here is bound by Reader.waml.
#pragma once

#include "AnnotationStore.h"
#include "Controls.h"
#include "Document.h"
#include "FileDialog.h"
#include "Mvvm.h"
#include "PrintJob.h"
#include "SettingsStore.h"
#include "UpdateCheck.h"

#include <atomic>
#include <chrono>
#include <cstdint>
#include <functional>
#include <initializer_list>
#include <memory>
#include <string>
#include <vector>

namespace pent {

// Declares a radio-button state bound from the second toolbar row.
#define PENT_STYLE_FLAG(name, initial) wui::ObservableProperty<bool> name{#name, initial}

class RelayObserver final : public wui::IPropertyObserver {
public:
    explicit RelayObserver(std::function<void(const wui::Value&)> cb) : cb_(std::move(cb)) {}
    void OnSourceChanged(const wui::Value& value) override { if (cb_) cb_(value); }
private:
    std::function<void(const wui::Value&)> cb_;
};

class ReaderVm final : public wui::ObservableObject {
public:
    ReaderVm();

    void SetDialogService(wui::IFileDialogService* service) { dialogs_ = service; }

    // Commands (bound from WAML and from the accelerator table).
    void OpenDocument();
    void CloseActive();
    void SaveAnnotations();
    void ZoomIn();
    void ZoomOut();
    void FitWidth();
    void PrevPage();
    void NextPage();
    void ToggleToc();
    void ExpandAll();
    void CollapseAll();
    void SetViewMode(int mode);
    void SetTool(int tool);
    void SelectToc();
    void SelectAnnotations();
    void RunSearch();
    void CommitSearch();
    bool PumpSearch();
    bool PumpBackground();
    void NextSearchHit();
    void PrevSearchHit();
    void RefreshSearchMarks();
    // XLSX sheet switching from the outline pane; republishes the book so the
    // view rebuilds its page layout for the new sheet.
    bool SelectSheet(int index);
    void CopySelection();
    void HighlightSelection();
    void AddNote();
    void EditNote();
    void DeleteAnnotation();
    void ClearAllAnnotations();
    void RequestClose();
    void RequestCloseOthers();
    void RequestCloseAll();
    void ToggleTheme();
    void MinimizeWindow();
    void ToggleMaximizeWindow();
    void CloseWindow();
    // About card: opens, checks apps.json in the background and reports back
    // through PollAboutUpdate() on the UI thread.
    void OpenAbout();
    void CloseAbout();
    void DownloadUpdate();
    void OpenWebsite();
    bool PollAboutUpdate();
    // Print dialog: OpenPrint enumerates printers and prepares a private DOCX
    // layout when needed; StartPrint runs the job on a worker thread and
    // PollPrint publishes its progress/result on the UI thread.
    void OpenPrint();
    void ClosePrint();
    void StartPrint();
    void CancelPrint();
    bool PollPrint();
    // Applies an update-check result to the About card (PollAboutUpdate and
    // the headless selftest share this path).
    void ApplyAboutResult(bool ok, bool newer, const std::wstring& version,
                          const std::wstring& downloadUrl);

    // Test-friendly entry point: no dialog, no OS dependencies beyond PDFium.
    bool LoadPath(const std::wstring& path, std::wstring& error);
    // Startup session restore: reopen the most recent document that still exists.
    // Returns false when there is no usable recent entry.
    bool RestoreLastSession();
    int AnnotationCount() const;
    int TabCount() const;

    // --- bound properties ---------------------------------------------------
    wui::ObservableProperty<wui::RefPtr> Book{"Book"};
    wui::ObservableProperty<wui::RefPtr> Outline{"Outline"};
    wui::ObservableProperty<wui::RefPtr> Annotations{"Annotations"};
    wui::ObservableProperty<wui::RefPtr> TocSelected{"TocSelected"};
    wui::ObservableProperty<bool> TocVisible{"TocVisible", true};
    wui::ObservableProperty<wui::RefPtr> SideTabs{"SideTabs"};
    wui::ObservableProperty<int> SideTabIndex{"SideTabIndex", 0};
    wui::ObservableProperty<int> OutlineRevision{"OutlineRevision", 0};
    wui::ObservableProperty<std::wstring> ColumnSpecs{"ColumnSpecs", L"268,1*"};
    wui::ObservableProperty<wui::RefPtr> Documents{"Documents"};
    wui::ObservableProperty<int> TabSelectedIndex{"TabSelectedIndex", -1};
    wui::ObservableProperty<bool> TocTabActive{"TocTabActive", true};
    wui::ObservableProperty<bool> AnnotTabActive{"AnnotTabActive", false};

    wui::ObservableProperty<int> ViewMode{"ViewMode", 2};
    wui::ObservableProperty<int> PageIndex{"PageIndex", 1};
    wui::ObservableProperty<double> Zoom{"Zoom", 1.0};
    wui::ObservableProperty<double> ScrollOffset{"ScrollOffset", 0.0};
    wui::ObservableProperty<int> Tool{"Tool", 0};
    wui::ObservableProperty<bool> PanActive{"PanActive", false};
    wui::ObservableProperty<bool> HighlightActive{"HighlightActive", false};
    wui::ObservableProperty<bool> NoteActive{"NoteActive", false};

    wui::ObservableProperty<std::wstring> SelectionText{"SelectionText"};
    wui::ObservableProperty<int> SelectionSeq{"SelectionSeq", 0};
    wui::ObservableProperty<std::wstring> SearchText{"SearchText"};
    wui::ObservableProperty<bool> SearchActive{"SearchActive", false};
    wui::ObservableProperty<std::wstring> SearchCountText{"SearchCountText"};
    wui::ObservableProperty<int> SearchSeq{"SearchSeq", 0};

    wui::ObservableProperty<int> AnnotationIndex{"AnnotationIndex", -1};
    wui::ObservableProperty<int> AnnotationChangedSeq{"AnnotationChangedSeq", 0};
    wui::ObservableProperty<std::wstring> NotePrompt{"NotePrompt"};
    wui::ObservableProperty<std::wstring> NoteDialogText{"NoteDialogText"};
    wui::ObservableProperty<bool> NoteDialogOpen{"NoteDialogOpen", false};
    wui::ObservableProperty<int> NoteDialogResult{"NoteDialogResult", -1};

    wui::ObservableProperty<int> CloseRequested{"CloseRequested", -1};
    wui::ObservableProperty<std::wstring> ClosePromptMessage{"ClosePromptMessage"};
    wui::ObservableProperty<bool> ClosePromptOpen{"ClosePromptOpen", false};
    wui::ObservableProperty<int> ClosePromptResult{"ClosePromptResult", -1};

    wui::ObservableProperty<bool> AboutOpen{"AboutOpen", false};
    wui::ObservableProperty<std::wstring> AboutVersionText{"AboutVersionText", L"版本 1.6.0"};
    wui::ObservableProperty<std::wstring> AboutStatusText{"AboutStatusText", L"正在检查更新…"};
    wui::ObservableProperty<bool> AboutUpdateVisible{"AboutUpdateVisible", false};

    // ---- print dialog ------------------------------------------------------
    wui::ObservableProperty<bool> CanPrint{"CanPrint", false};
    wui::ObservableProperty<bool> PrintOpen{"PrintOpen", false};
    wui::ObservableProperty<std::wstring> PrintPrinterItems{"PrintPrinterItems"};
    wui::ObservableProperty<int> PrintPrinterIndex{"PrintPrinterIndex", -1};
    wui::ObservableProperty<std::wstring> PrintRangeCurrentLabel{"PrintRangeCurrentLabel", L"当前页"};
    wui::ObservableProperty<bool> PrintRangeAll{"PrintRangeAll", true};
    wui::ObservableProperty<bool> PrintRangeCurrent{"PrintRangeCurrent", false};
    wui::ObservableProperty<bool> PrintRangeCustom{"PrintRangeCustom", false};
    wui::ObservableProperty<std::wstring> PrintRangeText{"PrintRangeText"};
    wui::ObservableProperty<std::wstring> PrintRangeHint{"PrintRangeHint"};
    wui::ObservableProperty<bool> PrintRangeValid{"PrintRangeValid", true};
    wui::ObservableProperty<std::wstring> PrintRangeError{"PrintRangeError"};
    wui::ObservableProperty<bool> PrintDuplexSupported{"PrintDuplexSupported", true};
    wui::ObservableProperty<bool> PrintDuplexSingle{"PrintDuplexSingle", true};
    wui::ObservableProperty<bool> PrintDuplexLong{"PrintDuplexLong", false};
    wui::ObservableProperty<bool> PrintDuplexShort{"PrintDuplexShort", false};
    wui::ObservableProperty<std::wstring> PrintDuplexHint{"PrintDuplexHint"};
    wui::ObservableProperty<bool> PrintBusy{"PrintBusy", false};
    wui::ObservableProperty<double> PrintProgress{"PrintProgress", 0.0};
    wui::ObservableProperty<std::wstring> PrintStatusText{"PrintStatusText"};
    wui::ObservableProperty<bool> PrintCanStart{"PrintCanStart", false};

    wui::ObservableProperty<std::wstring> ActivePath{"ActivePath"};
    wui::ObservableProperty<std::wstring> DocumentTitle{"DocumentTitle"};
    wui::ObservableProperty<std::wstring> StatusText{"StatusText"};
    wui::ObservableProperty<std::wstring> StatusLabel{"StatusLabel"};
    wui::ObservableProperty<std::wstring> PageText{"PageText"};
    wui::ObservableProperty<std::wstring> PageNumberText{"PageNumberText", L"0"};
    wui::ObservableProperty<std::wstring> PageTotalText{"PageTotalText", L"0"};
    wui::ObservableProperty<std::wstring> ZoomText{"ZoomText"};
    wui::ObservableProperty<std::wstring> AnnotationCountText{"AnnotationCountText"};
    wui::ObservableProperty<std::wstring> AnnotationTabText{"AnnotationTabText", L"注释"};
    wui::ObservableProperty<std::wstring> ToolStatusText{"ToolStatusText", L"选择"};
    wui::ObservableProperty<std::wstring> ModeHint{"ModeHint", L"单页"};
    wui::ObservableProperty<bool> SelectToolActive{"SelectToolActive", true};
    wui::ObservableProperty<bool> PanToolActive{"PanToolActive", false};
    wui::ObservableProperty<bool> HighlightToolActive{"HighlightToolActive", false};
    wui::ObservableProperty<bool> NoteToolActive{"NoteToolActive", false};
    wui::ObservableProperty<bool> InkToolActive{"InkToolActive", false};

    // ---- second toolbar row: pen shapes and colours -----------------------
    // Highlight: marker / underline / strike-through, six marker colours.
    PENT_STYLE_FLAG(HLBlockOn, true);
    PENT_STYLE_FLAG(HLUnderlineOn, false);
    PENT_STYLE_FLAG(HLStrikeOn, false);
    PENT_STYLE_FLAG(HLColor0On, true);
    PENT_STYLE_FLAG(HLColor1On, false);
    PENT_STYLE_FLAG(HLColor2On, false);
    PENT_STYLE_FLAG(HLColor3On, false);
    PENT_STYLE_FLAG(HLColor4On, false);
    PENT_STYLE_FLAG(HLColor5On, false);

    // Note: sticky square / circle marker, six colours.
    PENT_STYLE_FLAG(NoteStickyOn, true);
    PENT_STYLE_FLAG(NoteCircleOn, false);
    PENT_STYLE_FLAG(NoteColor0On, false);
    PENT_STYLE_FLAG(NoteColor1On, false);
    PENT_STYLE_FLAG(NoteColor2On, false);
    PENT_STYLE_FLAG(NoteColor3On, true);
    PENT_STYLE_FLAG(NoteColor4On, false);
    PENT_STYLE_FLAG(NoteColor5On, false);

    // Ink: round / square nib, three widths, six colours.
    PENT_STYLE_FLAG(InkRoundOn, true);
    PENT_STYLE_FLAG(InkSquareOn, false);
    PENT_STYLE_FLAG(InkFineOn, false);
    PENT_STYLE_FLAG(InkMediumOn, true);
    PENT_STYLE_FLAG(InkBoldOn, false);
    PENT_STYLE_FLAG(InkColor0On, false);
    PENT_STYLE_FLAG(InkColor1On, false);
    PENT_STYLE_FLAG(InkColor2On, true);
    PENT_STYLE_FLAG(InkColor3On, false);
    PENT_STYLE_FLAG(InkColor4On, false);
    PENT_STYLE_FLAG(InkColor5On, false);

    wui::ObservableProperty<bool> SingleModeActive{"SingleModeActive", true};
    wui::ObservableProperty<bool> TwoModeActive{"TwoModeActive", false};
    wui::ObservableProperty<bool> ContinuousModeActive{"ContinuousModeActive", false};
    wui::ObservableProperty<wui::Color> SingleBg{"SingleBg"};
    wui::ObservableProperty<wui::Color> SingleFg{"SingleFg"};
    wui::ObservableProperty<wui::Color> TwoBg{"TwoBg"};
    wui::ObservableProperty<wui::Color> TwoFg{"TwoFg"};
    wui::ObservableProperty<wui::Color> ContinuousBg{"ContinuousBg"};
    wui::ObservableProperty<wui::Color> ContinuousFg{"ContinuousFg"};
    wui::ObservableProperty<double> ReadProgress{"ReadProgress", 0.0};
    wui::ObservableProperty<bool> IsDirty{"IsDirty", false};
    wui::ObservableProperty<bool> IsDark{"IsDark", false};

    wui::ObservableProperty<wui::RefPtr> OpenCommand{"OpenCommand"};
    wui::ObservableProperty<wui::RefPtr> CloseCommand{"CloseCommand"};
    wui::ObservableProperty<wui::RefPtr> CloseOthersCommand{"CloseOthersCommand"};
    wui::ObservableProperty<wui::RefPtr> CloseAllCommand{"CloseAllCommand"};
    wui::ObservableProperty<wui::RefPtr> SaveAnnotationsCommand{"SaveAnnotationsCommand"};
    wui::ObservableProperty<wui::RefPtr> ZoomInCommand{"ZoomInCommand"};
    wui::ObservableProperty<wui::RefPtr> ZoomOutCommand{"ZoomOutCommand"};
    wui::ObservableProperty<wui::RefPtr> FitCommand{"FitCommand"};
    wui::ObservableProperty<wui::RefPtr> PrevPageCommand{"PrevPageCommand"};
    wui::ObservableProperty<wui::RefPtr> NextPageCommand{"NextPageCommand"};
    wui::ObservableProperty<wui::RefPtr> ToggleTocCommand{"ToggleTocCommand"};
    wui::ObservableProperty<wui::RefPtr> ExpandAllCommand{"ExpandAllCommand"};
    wui::ObservableProperty<wui::RefPtr> CollapseAllCommand{"CollapseAllCommand"};
    wui::ObservableProperty<wui::RefPtr> SinglePageCommand{"SinglePageCommand"};
    wui::ObservableProperty<wui::RefPtr> TwoPageCommand{"TwoPageCommand"};
    wui::ObservableProperty<wui::RefPtr> ContinuousCommand{"ContinuousCommand"};
    wui::ObservableProperty<wui::RefPtr> CopyCommand{"CopyCommand"};
    wui::ObservableProperty<wui::RefPtr> HighlightCommand{"HighlightCommand"};
    wui::ObservableProperty<wui::RefPtr> AddNoteCommand{"AddNoteCommand"};
    wui::ObservableProperty<wui::RefPtr> EditNoteCommand{"EditNoteCommand"};
    wui::ObservableProperty<wui::RefPtr> NoteSaveCommand{"NoteSaveCommand"};
    wui::ObservableProperty<wui::RefPtr> NoteCancelCommand{"NoteCancelCommand"};
    wui::ObservableProperty<wui::RefPtr> DeleteAnnotationCommand{"DeleteAnnotationCommand"};
    wui::ObservableProperty<wui::RefPtr> ClearAllAnnotationsCommand{"ClearAllAnnotationsCommand"};
    wui::ObservableProperty<wui::RefPtr> ThemeCommand{"ThemeCommand"};
    wui::ObservableProperty<wui::RefPtr> AboutCommand{"AboutCommand"};
    wui::ObservableProperty<wui::RefPtr> AboutCloseCommand{"AboutCloseCommand"};
    wui::ObservableProperty<wui::RefPtr> AboutDownloadCommand{"AboutDownloadCommand"};
    wui::ObservableProperty<wui::RefPtr> AboutWebsiteCommand{"AboutWebsiteCommand"};
    wui::ObservableProperty<wui::RefPtr> PrintCommand{"PrintCommand"};
    wui::ObservableProperty<wui::RefPtr> PrintStartCommand{"PrintStartCommand"};
    wui::ObservableProperty<wui::RefPtr> PrintCancelCommand{"PrintCancelCommand"};
    wui::ObservableProperty<wui::RefPtr> MinimizeCommand{"MinimizeCommand"};
    wui::ObservableProperty<wui::RefPtr> MaximizeCommand{"MaximizeCommand"};
    wui::ObservableProperty<wui::RefPtr> CloseWindowCommand{"CloseWindowCommand"};
    wui::ObservableProperty<wui::RefPtr> SelectToolCommand{"SelectToolCommand"};
    wui::ObservableProperty<wui::RefPtr> PanToolCommand{"PanToolCommand"};
    wui::ObservableProperty<wui::RefPtr> HighlightToolCommand{"HighlightToolCommand"};
    wui::ObservableProperty<wui::RefPtr> NoteToolCommand{"NoteToolCommand"};
    wui::ObservableProperty<wui::RefPtr> InkToolCommand{"InkToolCommand"};
    wui::ObservableProperty<wui::RefPtr> SelectTocCommand{"SelectTocCommand"};
    wui::ObservableProperty<wui::RefPtr> SelectAnnotationsCommand{"SelectAnnotationsCommand"};
    wui::ObservableProperty<wui::RefPtr> SearchNextCommand{"SearchNextCommand"};
    wui::ObservableProperty<wui::RefPtr> SearchPrevCommand{"SearchPrevCommand"};

private:
    struct DocState {
        std::shared_ptr<::pent::Book> book;
        std::shared_ptr<wui::ObservableList<OutlineNode>> outline;
        std::wstring path;
        std::wstring title;
        int page = 1;
        int viewMode = 2;
        double zoom = 1.0;
        bool dirty = false;
    };

    template <class T>
    void Watch(wui::ObservableProperty<T>& prop,
               std::function<void(const wui::Value&)> cb) {
        auto observer = std::make_unique<RelayObserver>(std::move(cb));
        prop.Subscribe(observer.get());
        observers_.push_back(std::move(observer));
    }

    void BindCommand(const char* name, wui::ObservableProperty<wui::RefPtr>& prop,
                     std::function<void()> fn);
    void AddOutlineBranch(const std::shared_ptr<OutlineNode>& node);
    static OutlineNode* FindNode(const std::shared_ptr<OutlineNode>& node,
                                 wui::RefPtr target);
    void ExpandBranch(const std::shared_ptr<OutlineNode>& node, bool expanded);
    std::shared_ptr<pent::Book> CurrentBook() const;
    void RefreshStatus();
    void SyncTool(int tool);
    void ApplyBookStyles();
    using StyleFlag = wui::ObservableProperty<bool>;
    void BindStyleGroup(std::initializer_list<StyleFlag*> flags,
                        std::function<void(int)> apply);

    void OnTocSelected(const wui::Value& v);
    void OnSelectionChanged(const wui::Value& v);
    void OnCloseRequested(const wui::Value& v);
    void OnCloseResult(const wui::Value& v);
    void StartBatchClose(std::vector<int> indices, const std::wstring& keepPath);
    void ContinueBatchClose();
    void ApplyBatchCloseChoice(int choice);
    void FinishBatchClose();
    void OnNoteResult(const wui::Value& v);
    void OnAnnotationSelected(const wui::Value& v);
    void OnSearchTextChanged();
    void OnTabSelectedIndex(const wui::Value& v);
    void OnSideTabIndex(const wui::Value& v);
    void OnPageNumberText(const wui::Value& v);
    void SaveActiveToState();
    void ActivateTab(int index);
    void RemoveTab(int index);
    void UpdateActiveTabModel();
    void SaveReadingPosition();
    void SaveOpenDocuments();
    void UpdatePrinterState();
    void UpdatePrintRange();
    void UpdatePrintButtons();

    wui::IFileDialogService* dialogs_ = nullptr;
    SettingsStore settings_;
    std::shared_ptr<wui::ObservableList<OutlineNode>> outline_;
    std::shared_ptr<wui::ObservableList<wui::TabEntryModel>> sideTabs_;
    std::shared_ptr<wui::ObservableList<wui::TabEntryModel>> documents_;
    std::vector<std::shared_ptr<DocState>> states_;
    int activeTab_ = -1;
    int pendingCloseTab_ = -1;
    // Right-click bulk closes walk descending indices so earlier ones stay valid.
    std::vector<int> pendingCloseQueue_;
    std::wstring batchKeepPath_;
    bool batchClosing_ = false;
    bool switching_ = false;
    bool restoringSession_ = false;
    std::vector<std::shared_ptr<wui::RelayCommand>> commands_;
    std::vector<std::unique_ptr<wui::IPropertyObserver>> observers_;

    pent::Selection pendingNote_;
    int editingNoteIndex_ = -1; // >= 0 while the note dialog edits an existing annotation
    bool busy_ = false;
    bool styleBusy_ = false;
    bool searchPending_ = false;
    std::chrono::steady_clock::time_point searchChangedAt_{};

    // About card background check. The worker thread owns a shared probe;
    // PollAboutUpdate() picks the result up on the UI thread.
    struct AboutProbe {
        std::atomic<bool> done{false};
        update::UpdateResult result;
    };
    std::shared_ptr<AboutProbe> aboutProbe_;
    std::wstring aboutDownloadUrl_;

    // Print dialog state. `printDoc_` is the open PDF or a private DOCX
    // instance laid out at paper size; the worker owns a shared reference while
    // a job runs. All properties are touched on the UI thread only.
    std::shared_ptr<IDocument> printDoc_;
    std::vector<printing::PrinterInfo> printers_;
    std::vector<int> printPages_;
    int printPageCount_ = 0;
    bool printSync_ = false; // programmatic radio/property updates in progress
    std::wstring printPrinterName_;
    std::shared_ptr<PrintJobState> printState_;

    // Active pen styles. Kept as plain values so no extra ValueCodec is needed;
    // ApplyBookStyles() pushes them into every newly activated Book.
    uint32_t highlightColor_ = 0xFFFFD54F;
    int highlightShape_ = 0; // 0 block, 1 underline, 2 strike-through
    uint32_t noteColor_ = 0xFF7EC8FF;
    int noteShape_ = 0;      // 0 sticky square, 1 circle
    uint32_t inkColor_ = 0xFF2563EB;
    int inkWidth_ = 1;       // 0 fine, 1 medium, 2 bold
    int inkTip_ = 0;         // 0 round, 1 square
};

#undef PENT_STYLE_FLAG

} // namespace pent
