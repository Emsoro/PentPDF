// PentPdf document abstraction. A backend supplies a rendered page, a text layer
// and an outline; the UI only ever talks to this interface.
#pragma once

#include "Core.h"
#include "Controls.h"
#include "Mvvm.h"

#include <memory>
#include <string>
#include <vector>

namespace pent {

class AnnotationStore;

struct TextSpan {
    int index = -1;
    wui::Rect rect{};      // page coordinates, top-left origin, in PDF points
    std::wstring text;
};

struct Page {
    wui::Bitmap bitmap;
    std::vector<TextSpan> spans;
    float w = 0;           // page width in points
    float h = 0;           // page height in points
};

struct Selection {
    int page = 0;          // 1-based
    int start = -1;        // inclusive char index
    int end = -1;          // exclusive char index
    std::vector<wui::Rect> quads;
    std::wstring text;
    bool Empty() const { return page <= 0 || start < 0 || end <= start; }
    void Clear() { page = 0; start = end = -1; quads.clear(); text.clear(); }
};

struct SearchHit {
    int page = 0;
    int start = -1;        // inclusive char index
    int end = -1;          // exclusive
};

struct SearchMark {
    int index = -1;        // index into Book::searchHits
    int page = 0;
    std::vector<wui::Rect> quads;
};

// Observable tree node for the left TOC. `Target` is the 1-based page/chapter.
class OutlineNode final : public wui::ObservableObject, public wui::ITreeItem {
public:
    explicit OutlineNode(std::wstring title, int target = -1) : target(target) {
        Title.Set(std::move(title));
        Make("Title", Title);
        Make("IsExpanded", IsExpanded);
    }

    void Add(std::shared_ptr<OutlineNode> child) { children_.push_back(std::move(child)); }
    std::vector<std::shared_ptr<OutlineNode>>& Children() { return children_; }

    std::wstring TreeTitle() const override {
        return TargetLabel().empty() ? Title.Get() : Title.Get() + L"  " + TargetLabel();
    }

    std::wstring TargetLabel() const {
        return target > 0 ? std::to_wstring(target) : std::wstring();
    }
    std::vector<std::shared_ptr<wui::ITreeItem>> TreeChildren() const override {
        std::vector<std::shared_ptr<wui::ITreeItem>> out;
        out.reserve(children_.size());
        for (const auto& c : children_) out.push_back(c);
        return out;
    }
    bool TreeExpanded() const override { return IsExpanded.Get(); }
    void SetTreeExpanded(bool expanded) override { IsExpanded.Set(expanded); }

    wui::ObservableProperty<std::wstring> Title{"Title"};
    wui::ObservableProperty<bool> IsExpanded{"IsExpanded", false};
    int target = -1;

private:
    std::vector<std::shared_ptr<OutlineNode>> children_;
};

class IDocument {
public:
    virtual ~IDocument() = default;
    virtual bool Open(const std::wstring& path, std::wstring& error) = 0;
    virtual void Close() = 0;
    virtual const std::wstring& Path() const = 0;
    virtual int PageCount() const = 0;
    virtual wui::Size PageSize(int page, float scale) const = 0;
    virtual std::vector<std::shared_ptr<OutlineNode>> Outline() const = 0;
    // page is 1-based; `scale` = DIP per PDF point, `deviceScale` = dpi/96 for crisp bitmaps.
    // Returns a cached shared pointer: painting a page must not copy its bitmap.
    virtual std::shared_ptr<Page> RenderPage(int page, float scale, float deviceScale) = 0;
    virtual int HitTestChar(int page, const wui::Point& pagePoint) = 0;
    virtual std::vector<wui::Rect> QuadsForRange(int page, int start, int end) = 0;
    virtual std::wstring TextForRange(int page, int start, int end) = 0;
    virtual std::vector<SearchHit> SearchAll(const std::wstring& needle) = 0;
};

// The RefObject handed to bindings. One book = document + its annotations + the
// current selection, so all three stay in step when a tab/view switches.
class Book final : public wui::RefObject {
public:
    std::shared_ptr<IDocument> doc;
    std::shared_ptr<AnnotationStore> annotations;
    Selection selection;
    std::vector<SearchHit> searchHits;
    std::vector<SearchMark> searchMarks;
    int activeSearchHit = -1;
};

inline std::shared_ptr<Book> AsBook(const wui::RefPtr& ref) {
    return std::dynamic_pointer_cast<Book>(ref);
}

} // namespace pent
