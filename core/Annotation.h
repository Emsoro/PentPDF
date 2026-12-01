// One highlight / note / annotation. Stored in a sidecar JSON next to the book.
#pragma once

#include "Core.h"
#include "Mvvm.h"

#include <cstdint>
#include <string>
#include <vector>

namespace pent {

enum class AnnotationKind : int {
    Highlight = 0,
    Underline = 1,
    Note = 2,
    Ink = 3,
    StrikeThrough = 4,
};

class Annotation final : public wui::ObservableObject {
public:
    explicit Annotation(std::wstring id) : id(std::move(id)) {
        Title.Set(L"");
        NoteText.Set(L"");
        ListTitle.Set(L"");
        Preview.Set(L"");
        ColorBrush.Set(wui::Color{0.624f, 0.851f, 0.0f, 1.0f});
        Make("Title", Title);
        Make("NoteText", NoteText);
        Make("ListTitle", ListTitle);
        Make("Preview", Preview);
        Make("ColorBrush", ColorBrush);
    }

    void RefreshPresentation() {
        const bool isNote = kind == AnnotationKind::Note;
        const bool isInk = kind == AnnotationKind::Ink;
        const wchar_t* kindName = isInk ? L"笔迹" : isNote ? L"笔记"
            : kind == AnnotationKind::Underline ? L"下划线"
            : kind == AnnotationKind::StrikeThrough ? L"删除线" : L"高亮";
        ListTitle.Set(L"第 " + std::to_wstring(page) + L" 页 · " + kindName);
        Preview.Set(isNote && !note.empty() ? note
                    : isInk ? (L"笔迹 · " + std::to_wstring(points.size()) + L" 点")
                            : quote);
        // Show the colour the user actually picked, so the toolbar palette is
        // reflected in the annotation list as well.
        ColorBrush.Set(wui::Color{static_cast<float>((color >> 16) & 0xFF) / 255.0f,
                                  static_cast<float>((color >> 8) & 0xFF) / 255.0f,
                                  static_cast<float>(color & 0xFF) / 255.0f, 1.0f});
    }

    std::wstring id;
    AnnotationKind kind = AnnotationKind::Highlight;
    std::wstring format;
    std::wstring fileKey;
    int page = 0;
    std::vector<wui::Rect> quads;
    std::vector<wui::Point> points; // Ink only: freehand polyline, page points, top-left origin
    float strokeWidth = 2.0f;       // Ink only, in page points
    int markerShape = 0;            // Note only: 0 = sticky square, 1 = circle
    int inkTip = 0;                 // Ink only: 0 = round cap, 1 = square cap
    std::wstring quote;
    std::wstring note;
    uint32_t color = 0xFFFFD54F; // AARRGGBB
    std::wstring createdAt;

    wui::ObservableProperty<std::wstring> Title{"Title"};
    wui::ObservableProperty<std::wstring> NoteText{"NoteText"};
    wui::ObservableProperty<std::wstring> ListTitle{"ListTitle"};
    wui::ObservableProperty<std::wstring> Preview{"Preview"};
    wui::ObservableProperty<wui::Color> ColorBrush{"ColorBrush"};
};

} // namespace pent
