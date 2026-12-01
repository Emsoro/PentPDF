// Registers the app's custom WAML element. Called before RunSample(), because
// the markup is compiled inside the host.
#include "DocumentView.h"
#include "Types.h"

namespace pent {

void RegisterReaderTypes() {
    auto t = std::make_shared<wui::TypeInfo>(
        "wui/DocumentView", wui::ContentModel::None,
        []() -> wui::WidgetPtr { return std::make_shared<DocumentView>(); });

    wui::AddCommonWidgetProps(*t); // Margin/Width/Height/Grid.Row/DataContext/...
    t->Prop("Background", wui::VType::Color,
            wui::Value::MakeColor(wui::Color{0, 0, 0, 0, wui::Token::None}),
            wui::AffectsRender, wui::BindingMode::OneWay, true, true);
    t->Prop("Book", wui::VType::Ref, wui::Value::Null(),
            wui::AffectsMeasure | wui::AffectsRender, wui::BindingMode::OneWay);
    t->Prop("PageIndex", wui::VType::Number, wui::Value::Number(1),
            wui::AffectsRender, wui::BindingMode::TwoWay);
    t->Prop("Zoom", wui::VType::Number, wui::Value::Number(1),
            wui::AffectsRender, wui::BindingMode::TwoWay);
    t->Prop("ScrollOffset", wui::VType::Number, wui::Value::Number(0),
            wui::AffectsRender, wui::BindingMode::TwoWay);
    t->EnumProp("ViewMode", {"Single", "TwoPage", "Continuous"}, 0,
                wui::AffectsMeasure | wui::AffectsRender);
    t->EnumProp("Tool", {"Select", "Pan", "Highlight", "Note", "Ink"}, 0, wui::AffectsRender);
    // Event-like properties: TwoWay + a monotonically increasing seq so the same
    // text selected twice still fires (Werfs CODE_PLAN.md §7.16).
    t->Prop("SelectionText", wui::VType::Text, wui::Value::Text(L""),
            0, wui::BindingMode::TwoWay);
    t->Prop("SelectionSeq", wui::VType::Number, wui::Value::Number(0),
            0, wui::BindingMode::TwoWay);
    t->Prop("SearchSeq", wui::VType::Number, wui::Value::Number(0),
            wui::AffectsRender, wui::BindingMode::TwoWay);
    // The view commits annotations itself (ink strokes); a seq bump tells the
    // ViewModel to raise the dirty flag without a direct VM dependency.
    t->Prop("AnnotationChanged", wui::VType::Number, wui::Value::Number(0),
            0, wui::BindingMode::TwoWay);

    wui::TypeRegistry::Instance().Register(t);
}

} // namespace pent
