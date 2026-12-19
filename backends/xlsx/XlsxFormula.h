// On-demand evaluator for cells whose formula has no cached <v> result.
// It is deliberately small: arithmetic, comparisons, cell/range references and
// a handful of common functions. It never walks the whole workbook; only the
// cells actually referenced by a visible formula are evaluated.
#pragma once

#include "XlsxCell.h"
#include "XlsxSheet.h"

#include <memory>

namespace pent {
namespace xlsx {

class FormulaEvaluator {
public:
    explicit FormulaEvaluator(const XlsxSheet& sheet);
    ~FormulaEvaluator();
    FormulaEvaluator(const FormulaEvaluator&) = delete;
    FormulaEvaluator& operator=(const FormulaEvaluator&) = delete;

    // Evaluates `cell.formula` and fills in its type/value. Returns true when
    // a value was produced. Cells with a cached result are left untouched.
    bool Resolve(XlsxCell& cell);

private:
    struct Impl;
    std::unique_ptr<Impl> impl_;
};

} // namespace xlsx
} // namespace pent
