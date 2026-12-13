#pragma once

#include "Annotation.h"
#include "Mvvm.h"

#include <memory>
#include <string>

namespace pent {

class AnnotationStore final {
public:
    AnnotationStore();

    void SetSidecar(std::wstring path) { sidecar_ = std::move(path); }
    const std::wstring& Sidecar() const { return sidecar_; }

    bool Load();
    bool Save();
    bool IsDirty() const { return dirty_; }
    void MarkClean() { dirty_ = false; }

    std::shared_ptr<Annotation> Add(std::shared_ptr<Annotation> a);
    void RemoveAt(int index);
    void Clear();
    void SetNote(int index, const std::wstring& note);
    std::shared_ptr<Annotation> At(int index) const;
    int Count() const;
    const std::shared_ptr<wui::ObservableList<Annotation>>& List() const { return list_; }

    // Creates an id; monotonic so two annotations never collide in one session.
    static std::wstring NewId();

private:
    std::wstring sidecar_;
    bool dirty_ = false;
    std::shared_ptr<wui::ObservableList<Annotation>> list_;
};

} // namespace pent
