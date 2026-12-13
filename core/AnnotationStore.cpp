#include "AnnotationStore.h"
#include "Core.h"

#include <nlohmann/json.hpp>

#include <chrono>
#include <cstdio>
#include <fstream>
#include <sstream>

namespace pent {
namespace {

std::string ReadAll(const std::wstring& path) {
    FILE* f = nullptr;
    if (_wfopen_s(&f, path.c_str(), L"rb") != 0 || !f) return {};
    std::string out;
    char buf[4096];
    size_t n = 0;
    while ((n = std::fread(buf, 1, sizeof(buf), f)) > 0) out.append(buf, n);
    std::fclose(f);
    return out;
}

bool WriteAll(const std::wstring& path, const std::string& bytes) {
    FILE* f = nullptr;
    if (_wfopen_s(&f, path.c_str(), L"wb") != 0 || !f) return false;
    const bool ok = std::fwrite(bytes.data(), 1, bytes.size(), f) == bytes.size();
    return std::fclose(f) == 0 && ok;
}

nlohmann::json RectToJson(const wui::Rect& r) {
    return nlohmann::json::array({r.x, r.y, r.w, r.h});
}

wui::Rect RectFromJson(const nlohmann::json& j) {
    wui::Rect r;
    if (j.is_array() && j.size() >= 4) {
        r.x = j[0].get<float>();
        r.y = j[1].get<float>();
        r.w = j[2].get<float>();
        r.h = j[3].get<float>();
    }
    return r;
}

nlohmann::json PointToJson(const wui::Point& p) {
    return nlohmann::json::array({p.x, p.y});
}

wui::Point PointFromJson(const nlohmann::json& j) {
    wui::Point p{0, 0};
    if (j.is_array() && j.size() >= 2) {
        p.x = j[0].get<float>();
        p.y = j[1].get<float>();
    }
    return p;
}

} // namespace

AnnotationStore::AnnotationStore()
    : list_(std::make_shared<wui::ObservableList<Annotation>>()) {}

std::wstring AnnotationStore::NewId() {
    static unsigned long long counter = 0;
    const auto now = std::chrono::high_resolution_clock::now().time_since_epoch().count();
    return std::to_wstring(++counter) + L"-" + std::to_wstring(static_cast<unsigned long long>(now));
}

bool AnnotationStore::Load() {
    list_->Clear();
    dirty_ = false;
    if (sidecar_.empty()) return true;
    const std::string bytes = ReadAll(sidecar_);
    if (bytes.empty()) return true; // no sidecar yet = no annotations, not an error
    try {
        auto root = nlohmann::json::parse(bytes);
        if (!root.is_array()) return false;
        for (const auto& j : root) {
            auto a = std::make_shared<Annotation>(wui::Utf8ToWide(j.value("id", "")));
            a->kind = static_cast<AnnotationKind>(j.value("kind", 0));
            a->format = wui::Utf8ToWide(j.value("format", "pdf"));
            a->fileKey = wui::Utf8ToWide(j.value("fileKey", ""));
            a->page = j.value("page", 0);
            a->quote = wui::Utf8ToWide(j.value("quote", ""));
            a->note = wui::Utf8ToWide(j.value("note", ""));
            a->color = j.value("color", static_cast<uint32_t>(0xFFFFD54F));
            a->createdAt = wui::Utf8ToWide(j.value("createdAt", ""));
            if (j.contains("quads") && j["quads"].is_array()) {
                for (const auto& q : j["quads"]) a->quads.push_back(RectFromJson(q));
            }
            if (j.contains("points") && j["points"].is_array()) {
                for (const auto& p : j["points"]) a->points.push_back(PointFromJson(p));
            }
            a->strokeWidth = j.value("strokeWidth", 2.0f);
            a->markerShape = j.value("markerShape", 0);
            a->inkTip = j.value("inkTip", 0);
            a->Title.Set(a->quote);
            a->NoteText.Set(a->note);
            a->RefreshPresentation();
            list_->Add(a);
        }
        return true;
    } catch (const std::exception&) {
        list_->Clear();
        return false;
    }
}

bool AnnotationStore::Save() {
    if (sidecar_.empty()) return false;
    auto root = nlohmann::json::array();
    for (size_t i = 0; i < list_->Count(); ++i) {
        auto a = list_->At(i);
        nlohmann::json quads = nlohmann::json::array();
        for (const auto& q : a->quads) quads.push_back(RectToJson(q));
        nlohmann::json points = nlohmann::json::array();
        for (const auto& p : a->points) points.push_back(PointToJson(p));
        root.push_back({
            {"id", wui::WideToUtf8(a->id)},
            {"kind", static_cast<int>(a->kind)},
            {"format", wui::WideToUtf8(a->format)},
            {"fileKey", wui::WideToUtf8(a->fileKey)},
            {"page", a->page},
            {"quads", quads},
            {"points", points},
            {"strokeWidth", a->strokeWidth},
            {"markerShape", a->markerShape},
            {"inkTip", a->inkTip},
            {"quote", wui::WideToUtf8(a->quote)},
            {"note", wui::WideToUtf8(a->note)},
            {"color", a->color},
            {"createdAt", wui::WideToUtf8(a->createdAt)},
        });
    }
    if (!WriteAll(sidecar_, root.dump(2))) return false;
    dirty_ = false;
    return true;
}

std::shared_ptr<Annotation> AnnotationStore::Add(std::shared_ptr<Annotation> a) {
    if (!a) return a;
    a->Title.Set(a->quote);
    a->NoteText.Set(a->note);
    a->RefreshPresentation();
    list_->Add(a);
    dirty_ = true;
    return a;
}

void AnnotationStore::RemoveAt(int index) {
    if (index < 0 || index >= static_cast<int>(list_->Count())) return;
    list_->RemoveAt(static_cast<size_t>(index));
    dirty_ = true;
}

void AnnotationStore::Clear() {
    if (list_->Count() == 0) return;
    list_->Clear();
    dirty_ = true;
}

void AnnotationStore::SetNote(int index, const std::wstring& note) {
    auto a = At(index);
    if (!a) return;
    a->note = note;
    a->NoteText.Set(note);
    a->RefreshPresentation();
    dirty_ = true;
}

std::shared_ptr<Annotation> AnnotationStore::At(int index) const {
    if (index < 0 || index >= static_cast<int>(list_->Count())) return nullptr;
    return list_->At(static_cast<size_t>(index));
}

int AnnotationStore::Count() const { return static_cast<int>(list_->Count()); }

} // namespace pent
