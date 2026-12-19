#include "XlsxFormula.h"

#include <windows.h>

#include <algorithm>
#include <cctype>
#include <cmath>
#include <cstdint>
#include <cstdlib>
#include <functional>
#include <iomanip>
#include <limits>
#include <memory>
#include <optional>
#include <sstream>
#include <string>
#include <unordered_map>
#include <unordered_set>
#include <utility>
#include <vector>

namespace pent {
namespace xlsx {
namespace {

std::string FoldAscii(std::string s) {
    for (char& c : s) c = static_cast<char>(std::tolower(static_cast<unsigned char>(c)));
    return s;
}

std::string WideToUtf8(const std::wstring& s) {
    if (s.empty()) return {};
    const int n = WideCharToMultiByte(CP_UTF8, 0, s.c_str(), static_cast<int>(s.size()),
                                      nullptr, 0, nullptr, nullptr);
    std::string out(static_cast<size_t>(n), '\0');
    if (n > 0) WideCharToMultiByte(CP_UTF8, 0, s.c_str(), static_cast<int>(s.size()),
                                   out.data(), n, nullptr, nullptr);
    return out;
}

std::string NumberText(double v) {
    if (!std::isfinite(v)) return "#NUM!";
    if (v == std::floor(v) && std::fabs(v) < 1.0e15)
        return std::to_string(static_cast<long long>(v));
    std::ostringstream os;
    os << std::setprecision(15) << v;
    return os.str();
}

bool ParseRefText(const std::string& text, int& col, int& row) {
    col = 0;
    row = 0;
    size_t i = 0;
    if (i < text.size() && text[i] == '$') ++i;
    while (i < text.size() && std::isalpha(static_cast<unsigned char>(text[i]))) {
        const char c = static_cast<char>(std::toupper(static_cast<unsigned char>(text[i])));
        if (c < 'A' || c > 'Z') return false;
        col = col * 26 + (c - 'A' + 1);
        if (col > 16384) return false;
        ++i;
    }
    if (col == 0) return false;
    if (i < text.size() && text[i] == '$') ++i;
    const size_t digitStart = i;
    while (i < text.size() && std::isdigit(static_cast<unsigned char>(text[i]))) {
        row = row * 10 + (text[i] - '0');
        if (row > 1048576) return false;
        ++i;
    }
    if (i == digitStart || i != text.size()) return false;
    --col;
    return row >= 1;
}

struct CellRange {
    int r1 = 0;
    int c1 = 0;
    int r2 = 0;
    int c2 = 0;
};

struct Value {
    enum class Kind { Empty, Number, Text, Bool, Error, Range };
    Kind kind = Kind::Empty;
    double number = 0;
    bool boolean = false;
    std::string text;
    CellRange range;

    static Value Empty() { return Value{}; }
    static Value Num(double v) {
        Value x;
        x.kind = Kind::Number;
        x.number = v;
        return x;
    }
    static Value Str(std::string s) {
        Value x;
        x.kind = Kind::Text;
        x.text = std::move(s);
        return x;
    }
    static Value Bool(bool b) {
        Value x;
        x.kind = Kind::Bool;
        x.boolean = b;
        return x;
    }
    static Value Err(std::string code) {
        Value x;
        x.kind = Kind::Error;
        x.text = std::move(code);
        return x;
    }
    static Value Rng(CellRange r) {
        Value x;
        x.kind = Kind::Range;
        x.range = r;
        return x;
    }
};

struct Engine;

struct Node {
    virtual ~Node() = default;
    virtual Value Eval(Engine& engine) const = 0;
};
using NodePtr = std::unique_ptr<Node>;

struct LiteralNode final : Node {
    explicit LiteralNode(Value v) : value(std::move(v)) {}
    Value Eval(Engine&) const override { return value; }
    Value value;
};

struct RefNode final : Node {
    RefNode(std::string sheetName, int row, int col)
        : sheet(std::move(sheetName)), row(row), col(col) {}
    Value Eval(Engine& engine) const override;
    std::string sheet;
    int row = 0;
    int col = 0;
};

struct RangeNode final : Node {
    RangeNode(std::string sheetName, CellRange range)
        : sheet(std::move(sheetName)), range(range) {}
    Value Eval(Engine& engine) const override;
    std::string sheet;
    CellRange range;
};

struct UnaryNode final : Node {
    UnaryNode(char op, NodePtr child) : op(op), child(std::move(child)) {}
    Value Eval(Engine& engine) const override;
    char op = '+';
    NodePtr child;
};

enum class BinOp { Add, Sub, Mul, Div, Pow, Concat, Eq, Ne, Lt, Gt, Le, Ge };

struct BinaryNode final : Node {
    BinaryNode(BinOp op, NodePtr left, NodePtr right)
        : op(op), left(std::move(left)), right(std::move(right)) {}
    Value Eval(Engine& engine) const override;
    BinOp op;
    NodePtr left;
    NodePtr right;
};

struct FunctionNode final : Node {
    FunctionNode(std::string name, std::vector<NodePtr> args)
        : name(std::move(name)), args(std::move(args)) {}
    Value Eval(Engine& engine) const override;
    std::string name;
    std::vector<NodePtr> args;
};

struct Token {
    enum class Type { End, Number, Text, Ident, Quoted, ErrorLit, LParen, RParen,
                      Comma, Colon, Bang, Op, Percent };
    Type type = Type::End;
    std::string text;
    double number = 0;
};

class Parser {
public:
    explicit Parser(std::string input) : input_(std::move(input)) {
        if (!input_.empty() && input_[0] == '=') pos_ = 1;
        Advance();
    }

    NodePtr Parse() {
        if (tok_.type == Token::Type::End)
            return std::make_unique<LiteralNode>(Value::Empty());
        NodePtr node = ParseComparison();
        if (!node || tok_.type != Token::Type::End)
            return std::make_unique<LiteralNode>(Value::Err("#NAME?"));
        return node;
    }

private:
    void Advance() {
        while (pos_ < input_.size() &&
               std::isspace(static_cast<unsigned char>(input_[pos_]))) ++pos_;
        tok_ = Token{};
        if (pos_ >= input_.size()) return;
        const char c = input_[pos_];

        if (std::isdigit(static_cast<unsigned char>(c)) ||
            (c == '.' && pos_ + 1 < input_.size() &&
             std::isdigit(static_cast<unsigned char>(input_[pos_ + 1])))) {
            const char* begin = input_.c_str() + pos_;
            char* end = nullptr;
            const double v = std::strtod(begin, &end);
            if (end && end != begin) {
                tok_.type = Token::Type::Number;
                tok_.number = v;
                pos_ = static_cast<size_t>(end - input_.c_str());
                return;
            }
        }
        if (c == '"') {
            ++pos_;
            std::string text;
            while (pos_ < input_.size()) {
                if (input_[pos_] == '"') {
                    if (pos_ + 1 < input_.size() && input_[pos_ + 1] == '"') {
                        text.push_back('"');
                        pos_ += 2;
                        continue;
                    }
                    ++pos_;
                    break;
                }
                text.push_back(input_[pos_++]);
            }
            tok_.type = Token::Type::Text;
            tok_.text = std::move(text);
            return;
        }
        if (c == '\'') {
            ++pos_;
            std::string text;
            while (pos_ < input_.size()) {
                if (input_[pos_] == '\'') {
                    if (pos_ + 1 < input_.size() && input_[pos_ + 1] == '\'') {
                        text.push_back('\'');
                        pos_ += 2;
                        continue;
                    }
                    ++pos_;
                    break;
                }
                text.push_back(input_[pos_++]);
            }
            tok_.type = Token::Type::Quoted;
            tok_.text = std::move(text);
            return;
        }
        if (c == '#') {
            static const char* kErrors[] = {
                "#DIV/0!", "#N/A", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#NULL!",
            };
            for (const char* error : kErrors) {
                const std::string code(error);
                if (input_.compare(pos_, code.size(), code) == 0) {
                    tok_.type = Token::Type::ErrorLit;
                    tok_.text = code;
                    pos_ += code.size();
                    return;
                }
            }
            const size_t start = pos_++;
            while (pos_ < input_.size() && !std::isspace(static_cast<unsigned char>(input_[pos_])) &&
                   std::string(",;()+-*^&=<>%").find(input_[pos_]) == std::string::npos)
                ++pos_;
            tok_.type = Token::Type::ErrorLit;
            tok_.text = input_.substr(start, pos_ - start);
            return;
        }
        if (std::isalpha(static_cast<unsigned char>(c)) || c == '$' || c == '_') {
            const size_t start = pos_;
            while (pos_ < input_.size()) {
                const char d = input_[pos_];
                if (!std::isalnum(static_cast<unsigned char>(d)) && d != '$' && d != '_' && d != '.')
                    break;
                ++pos_;
            }
            tok_.type = Token::Type::Ident;
            tok_.text = input_.substr(start, pos_ - start);
            return;
        }
        if (c == '(') { ++pos_; tok_.type = Token::Type::LParen; return; }
        if (c == ')') { ++pos_; tok_.type = Token::Type::RParen; return; }
        if (c == ',') { ++pos_; tok_.type = Token::Type::Comma; return; }
        if (c == ';') { ++pos_; tok_.type = Token::Type::Comma; return; }
        if (c == ':') { ++pos_; tok_.type = Token::Type::Colon; return; }
        if (c == '!') { ++pos_; tok_.type = Token::Type::Bang; return; }
        if (c == '%') { ++pos_; tok_.type = Token::Type::Percent; return; }
        if (c == '<' && pos_ + 1 < input_.size() &&
            (input_[pos_ + 1] == '=' || input_[pos_ + 1] == '>')) {
            tok_.type = Token::Type::Op;
            tok_.text = input_.substr(pos_, 2);
            pos_ += 2;
            return;
        }
        if (c == '>' && pos_ + 1 < input_.size() && input_[pos_ + 1] == '=') {
            tok_.type = Token::Type::Op;
            tok_.text = ">=";
            pos_ += 2;
            return;
        }
        if (std::string("+-*/^&=<>").find(c) != std::string::npos) {
            tok_.type = Token::Type::Op;
            tok_.text.assign(1, c);
            ++pos_;
            return;
        }
        // Unknown character: consume it so parsing can make progress.
        ++pos_;
        tok_.type = Token::Type::ErrorLit;
        tok_.text = "#NAME?";
    }

    NodePtr Error(const char* code = "#VALUE!") {
        return std::make_unique<LiteralNode>(Value::Err(code));
    }

    NodePtr ParseComparison() {
        NodePtr left = ParseConcat();
        if (!left) return Error();
        while (tok_.type == Token::Type::Op &&
               (tok_.text == "=" || tok_.text == "<>" || tok_.text == "<" ||
                tok_.text == ">" || tok_.text == "<=" || tok_.text == ">=")) {
            const std::string op = tok_.text;
            Advance();
            NodePtr right = ParseConcat();
            if (!right) return Error();
            BinOp bin = BinOp::Eq;
            if (op == "<>") bin = BinOp::Ne;
            else if (op == "<") bin = BinOp::Lt;
            else if (op == ">") bin = BinOp::Gt;
            else if (op == "<=") bin = BinOp::Le;
            else if (op == ">=") bin = BinOp::Ge;
            left = std::make_unique<BinaryNode>(bin, std::move(left), std::move(right));
        }
        return left;
    }

    NodePtr ParseConcat() {
        NodePtr left = ParseAdd();
        if (!left) return Error();
        while (tok_.type == Token::Type::Op && tok_.text == "&") {
            Advance();
            NodePtr right = ParseAdd();
            if (!right) return Error();
            left = std::make_unique<BinaryNode>(BinOp::Concat, std::move(left), std::move(right));
        }
        return left;
    }

    NodePtr ParseAdd() {
        NodePtr left = ParseMul();
        if (!left) return Error();
        while (tok_.type == Token::Type::Op &&
               (tok_.text == "+" || tok_.text == "-")) {
            const std::string op = tok_.text;
            Advance();
            NodePtr right = ParseMul();
            if (!right) return Error();
            left = std::make_unique<BinaryNode>(
                op == "+" ? BinOp::Add : BinOp::Sub, std::move(left), std::move(right));
        }
        return left;
    }

    NodePtr ParseMul() {
        NodePtr left = ParsePower();
        if (!left) return Error();
        while (tok_.type == Token::Type::Op &&
               (tok_.text == "*" || tok_.text == "/")) {
            const std::string op = tok_.text;
            Advance();
            NodePtr right = ParsePower();
            if (!right) return Error();
            left = std::make_unique<BinaryNode>(
                op == "*" ? BinOp::Mul : BinOp::Div, std::move(left), std::move(right));
        }
        return left;
    }

    NodePtr ParsePower() {
        NodePtr left = ParseUnary();
        if (!left) return Error();
        while (tok_.type == Token::Type::Op && tok_.text == "^") {
            Advance();
            NodePtr right = ParseUnary();
            if (!right) return Error();
            left = std::make_unique<BinaryNode>(BinOp::Pow, std::move(left), std::move(right));
        }
        return left;
    }

    NodePtr ParseUnary() {
        if (tok_.type == Token::Type::Op &&
            (tok_.text == "+" || tok_.text == "-")) {
            const char op = tok_.text[0];
            Advance();
            NodePtr child = ParseUnary();
            if (!child) return Error();
            return std::make_unique<UnaryNode>(op, std::move(child));
        }
        return ParsePostfix();
    }

    NodePtr ParsePostfix() {
        NodePtr node = ParsePrimary();
        if (!node) return Error();
        while (tok_.type == Token::Type::Percent) {
            Advance();
            node = std::make_unique<UnaryNode>('%', std::move(node));
        }
        return node;
    }

    NodePtr ParseRefOrRange(const std::string& sheet, const std::string& first) {
        int col1 = 0, row1 = 0;
        if (!ParseRefText(first, col1, row1)) return Error("#NAME?");
        if (tok_.type == Token::Type::Colon) {
            Advance();
            if (tok_.type != Token::Type::Ident) return Error("#REF!");
            const std::string second = tok_.text;
            Advance();
            int col2 = 0, row2 = 0;
            if (!ParseRefText(second, col2, row2)) return Error("#REF!");
            CellRange r;
            r.r1 = std::min(row1, row2) - 1;
            r.r2 = std::max(row1, row2) - 1;
            r.c1 = std::min(col1, col2);
            r.c2 = std::max(col1, col2);
            return std::make_unique<RangeNode>(sheet, r);
        }
        return std::make_unique<RefNode>(sheet, row1 - 1, col1);
    }

    NodePtr ParsePrimary() {
        if (tok_.type == Token::Type::Number) {
            const double v = tok_.number;
            Advance();
            return std::make_unique<LiteralNode>(Value::Num(v));
        }
        if (tok_.type == Token::Type::Text) {
            std::string s = tok_.text;
            Advance();
            return std::make_unique<LiteralNode>(Value::Str(std::move(s)));
        }
        if (tok_.type == Token::Type::ErrorLit) {
            const std::string code = tok_.text;
            Advance();
            return std::make_unique<LiteralNode>(Value::Err(code));
        }
        if (tok_.type == Token::Type::LParen) {
            Advance();
            NodePtr inner = ParseComparison();
            if (tok_.type != Token::Type::RParen) return Error();
            Advance();
            return inner;
        }
        if (tok_.type == Token::Type::Ident || tok_.type == Token::Type::Quoted) {
            const bool quoted = tok_.type == Token::Type::Quoted;
            const std::string name = tok_.text;
            Advance();
            // Sheet-qualified reference: Sheet1!A1 or 'My Sheet'!A1:B2.
            if (tok_.type == Token::Type::Bang) {
                Advance();
                if (tok_.type != Token::Type::Ident) return Error("#REF!");
                const std::string ref = tok_.text;
                Advance();
                return ParseRefOrRange(name, ref);
            }
            if (!quoted && tok_.type == Token::Type::LParen) {
                Advance();
                std::vector<NodePtr> args;
                if (tok_.type != Token::Type::RParen) {
                    for (;;) {
                        NodePtr arg = ParseComparison();
                        if (!arg) return Error();
                        args.push_back(std::move(arg));
                        if (tok_.type == Token::Type::Comma) { Advance(); continue; }
                        break;
                    }
                }
                if (tok_.type != Token::Type::RParen) return Error();
                Advance();
                return std::make_unique<FunctionNode>(name, std::move(args));
            }
            if (quoted) return Error("#REF!");
            const std::string folded = FoldAscii(name);
            if (folded == "true") return std::make_unique<LiteralNode>(Value::Bool(true));
            if (folded == "false") return std::make_unique<LiteralNode>(Value::Bool(false));
            return ParseRefOrRange({}, name);
        }
        return Error("#NAME?");
    }

    std::string input_;
    size_t pos_ = 0;
    Token tok_;
};

std::optional<double> ToNumber(const Value& v) {
    switch (v.kind) {
        case Value::Kind::Number: return v.number;
        case Value::Kind::Bool: return v.boolean ? 1.0 : 0.0;
        case Value::Kind::Empty: return 0.0;
        case Value::Kind::Text: {
            const char* begin = v.text.c_str();
            char* end = nullptr;
            const double d = std::strtod(begin, &end);
            if (!end || end == begin) return std::nullopt;
            while (*end && std::isspace(static_cast<unsigned char>(*end))) ++end;
            if (*end) return std::nullopt;
            return d;
        }
        default: return std::nullopt;
    }
}

std::optional<bool> ToBool(const Value& v) {
    switch (v.kind) {
        case Value::Kind::Bool: return v.boolean;
        case Value::Kind::Number: return v.number != 0.0;
        case Value::Kind::Empty: return false;
        case Value::Kind::Text: {
            const std::string folded = FoldAscii(v.text);
            if (folded == "true") return true;
            if (folded == "false") return false;
            return std::nullopt;
        }
        default: return std::nullopt;
    }
}

std::optional<std::string> ToText(const Value& v) {
    switch (v.kind) {
        case Value::Kind::Text: return v.text;
        case Value::Kind::Number: return NumberText(v.number);
        case Value::Kind::Bool: return v.boolean ? "TRUE" : "FALSE";
        case Value::Kind::Empty: return std::string();
        default: return std::nullopt;
    }
}

int CompareValues(const Value& a, const Value& b, bool& ok) {
    ok = true;
    if (a.kind == Value::Kind::Text && b.kind == Value::Kind::Text) {
        const std::string fa = FoldAscii(a.text);
        const std::string fb = FoldAscii(b.text);
        return fa < fb ? -1 : (fb < fa ? 1 : 0);
    }
    const auto na = ToNumber(a);
    const auto nb = ToNumber(b);
    if (na && nb) return *na < *nb ? -1 : (*nb < *na ? 1 : 0);
    const auto ta = ToText(a);
    const auto tb = ToText(b);
    if (ta && tb) {
        const std::string fa = FoldAscii(*ta);
        const std::string fb = FoldAscii(*tb);
        return fa < fb ? -1 : (fb < fa ? 1 : 0);
    }
    ok = false;
    return 0;
}

Value FromCell(const XlsxCell& cell) {
    switch (cell.type) {
        case CellType::Number: return Value::Num(cell.number);
        case CellType::Boolean: return Value::Bool(cell.booleanValue);
        case CellType::Error: return Value::Err(cell.text.empty() ? "#VALUE!" : cell.text);
        default: return Value::Str(cell.text);
    }
}

void StoreValue(XlsxCell& cell, const Value& value) {
    cell.hasCachedValue = true;
    switch (value.kind) {
        case Value::Kind::Number:
            cell.type = CellType::Number;
            cell.number = value.number;
            cell.text.clear();
            break;
        case Value::Kind::Bool:
            cell.type = CellType::Boolean;
            cell.booleanValue = value.boolean;
            cell.text = value.boolean ? "TRUE" : "FALSE";
            break;
        case Value::Kind::Error:
            cell.type = CellType::Error;
            cell.text = value.text.empty() ? "#VALUE!" : value.text;
            break;
        case Value::Kind::Empty:
            cell.type = CellType::FormulaStr;
            cell.text.clear();
            break;
        default:
            cell.type = CellType::FormulaStr;
            cell.text = value.text;
            break;
    }
}

struct Engine {
    explicit Engine(const XlsxSheet& s) : sheet(s), sheetName(WideToUtf8(s.Name())) {}

    bool SheetMatches(const std::string& name) const {
        return name.empty() || FoldAscii(name) == FoldAscii(sheetName);
    }

    Value CellValue(int row, int col) {
        const int64_t key = static_cast<int64_t>(row) * 16384 + col;
        auto cached = cache.find(key);
        if (cached != cache.end()) return cached->second;
        const XlsxCell* found = sheet.FindCell(row, col);
        if (!found) return Value::Empty();
        XlsxCell cell = *found;
        if (visiting.find(key) != visiting.end()) return Value::Err("#REF!");
        Value value;
        if (!cell.hasCachedValue && !cell.formula.empty()) {
            visiting.insert(key);
            Parser parser(cell.formula);
            NodePtr node = parser.Parse();
            value = node ? node->Eval(*this) : Value::Err("#NAME?");
            visiting.erase(key);
        } else {
            value = FromCell(cell);
        }
        cache[key] = value;
        return value;
    }

    bool ForEachScalar(const Value& value,
                       const std::function<bool(const Value&)>& fn) {
        if (value.kind != Value::Kind::Range) return fn(value);
        int r1 = std::max(0, value.range.r1);
        int c1 = std::max(0, value.range.c1);
        int r2 = std::min(value.range.r2, sheet.MaxRow() - 1);
        int c2 = std::min(value.range.c2, sheet.MaxCol() - 1);
        if (r1 > r2 || c1 > c2) return true;
        const uint64_t width = static_cast<uint64_t>(c2 - c1 + 1);
        const uint64_t height = static_cast<uint64_t>(r2 - r1 + 1);
        if (width * height > 200000) return false;
        for (int r = r1; r <= r2; ++r)
            for (int c = c1; c <= c2; ++c)
                if (!fn(CellValue(r, c))) return false;
        return true;
    }

    Value CallFunction(const std::string& rawName, const std::vector<NodePtr>& args) {
        std::string name = FoldAscii(rawName);
        if (name.rfind("_xlfn.", 0) == 0) name.erase(0, 6);
        if (name.rfind("@", 0) == 0) name.erase(0, 1);

        if (name == "if") {
            if (args.empty() || args.size() < 2) return Value::Err("#VALUE!");
            const Value cond = args[0]->Eval(*this);
            if (cond.kind == Value::Kind::Error) return cond;
            const auto truth = ToBool(cond);
            if (!truth) return Value::Err("#VALUE!");
            if (*truth) return args[1]->Eval(*this);
            return args.size() > 2 ? args[2]->Eval(*this) : Value::Bool(false);
        }
        if (name == "iferror" || name == "ifna") {
            if (args.size() < 2) return Value::Err("#VALUE!");
            Value first = args[0]->Eval(*this);
            const bool missing = name == "iferror"
                ? first.kind == Value::Kind::Error
                : first.kind == Value::Kind::Error && first.text == "#N/A";
            return missing ? args[1]->Eval(*this) : first;
        }

        std::vector<Value> values;
        values.reserve(args.size());
        for (const auto& arg : args) values.push_back(arg->Eval(*this));

        if (name == "sum" || name == "average" || name == "min" || name == "max") {
            double total = 0;
            double minimum = std::numeric_limits<double>::infinity();
            double maximum = -std::numeric_limits<double>::infinity();
            size_t count = 0;
            for (const auto& value : values) {
                bool ok = ForEachScalar(value, [&](const Value& item) {
                    if (item.kind == Value::Kind::Error) {
                        total = 0;
                        return false;
                    }
                    if (item.kind == Value::Kind::Number) {
                        total += item.number;
                        minimum = std::min(minimum, item.number);
                        maximum = std::max(maximum, item.number);
                        ++count;
                    } else if (value.kind != Value::Kind::Range &&
                               item.kind != Value::Kind::Empty) {
                        const auto n = ToNumber(item);
                        if (n) {
                            total += *n;
                            minimum = std::min(minimum, *n);
                            maximum = std::max(maximum, *n);
                            ++count;
                        }
                    }
                    return true;
                });
                if (!ok) {
                    Value error = FindError(value);
                    return error.kind == Value::Kind::Error ? error : Value::Err("#NUM!");
                }
            }
            // Error cells inside a range propagate as that error.
            for (const auto& value : values) {
                Value error = FindError(value);
                if (error.kind == Value::Kind::Error) return error;
            }
            if (name == "sum") return Value::Num(total);
            if (name == "average")
                return count == 0 ? Value::Err("#DIV/0!") : Value::Num(total / static_cast<double>(count));
            if (name == "min") return Value::Num(count == 0 ? 0.0 : minimum);
            return Value::Num(count == 0 ? 0.0 : maximum);
        }
        if (name == "count" || name == "counta") {
            size_t count = 0;
            for (const auto& value : values) {
                const bool ok = ForEachScalar(value, [&](const Value& item) {
                    if (item.kind == Value::Kind::Error) return false;
                    if (name == "counta") {
                        if (item.kind != Value::Kind::Empty) ++count;
                    } else if (item.kind == Value::Kind::Number) {
                        ++count;
                    } else if (value.kind != Value::Kind::Range &&
                               item.kind != Value::Kind::Empty) {
                        if (ToNumber(item)) ++count;
                    }
                    return true;
                });
                if (!ok) {
                    for (const auto& v : values) {
                        Value error = FindError(v);
                        if (error.kind == Value::Kind::Error) return error;
                    }
                    return Value::Err("#NUM!");
                }
            }
            return Value::Num(static_cast<double>(count));
        }
        if (name == "concat" || name == "concatenate") {
            std::string out;
            for (const auto& value : values) {
                if (value.kind == Value::Kind::Error) return value;
                const bool ok = ForEachScalar(value, [&](const Value& item) {
                    if (item.kind == Value::Kind::Error) return false;
                    if (item.kind == Value::Kind::Empty) return true;
                    const auto text = ToText(item);
                    if (!text) return false;
                    out += *text;
                    return true;
                });
                if (!ok) {
                    Value error = FindError(value);
                    return error.kind == Value::Kind::Error ? error : Value::Err("#VALUE!");
                }
            }
            return Value::Str(std::move(out));
        }
        if (name == "round" || name == "roundup" || name == "rounddown") {
            if (values.size() < 2 || values[0].kind == Value::Kind::Range ||
                values[1].kind == Value::Kind::Range)
                return Value::Err("#VALUE!");
            if (values[0].kind == Value::Kind::Error) return values[0];
            if (values[1].kind == Value::Kind::Error) return values[1];
            const auto n = ToNumber(values[0]);
            const auto d = ToNumber(values[1]);
            if (!n || !d) return Value::Err("#VALUE!");
            const int digits = std::clamp(static_cast<int>(std::trunc(*d)), -15, 15);
            const double factor = std::pow(10.0, digits);
            double result = *n * factor;
            if (name == "round") result = std::round(result);
            else if (name == "roundup") result = std::ceil(std::fabs(result)) * (result < 0 ? -1.0 : 1.0);
            else result = std::floor(std::fabs(result)) * (result < 0 ? -1.0 : 1.0);
            return Value::Num(result / factor);
        }
        if (values.size() == 1 && values[0].kind == Value::Kind::Error) return values[0];
        if (values.size() == 2) {
            if (values[0].kind == Value::Kind::Error) return values[0];
            if (values[1].kind == Value::Kind::Error) return values[1];
        }
        if (name == "abs" || name == "int" || name == "mod" || name == "not") {
            if (name == "mod") {
                if (values.size() < 2 || values[0].kind == Value::Kind::Range ||
                    values[1].kind == Value::Kind::Range)
                    return Value::Err("#VALUE!");
                const auto a = ToNumber(values[0]);
                const auto b = ToNumber(values[1]);
                if (!a || !b) return Value::Err("#VALUE!");
                if (*b == 0) return Value::Err("#DIV/0!");
                return Value::Num(std::fmod(*a, *b));
            }
            if (values.empty() || values[0].kind == Value::Kind::Range)
                return Value::Err("#VALUE!");
            if (name == "not") {
                const auto b = ToBool(values[0]);
                return b ? Value::Bool(!*b) : Value::Err("#VALUE!");
            }
            const auto n = ToNumber(values[0]);
            if (!n) return Value::Err("#VALUE!");
            if (name == "abs") return Value::Num(std::fabs(*n));
            return Value::Num(std::floor(*n));
        }
        if (name == "and" || name == "or") {
            bool have = false;
            bool result = name == "and";
            for (const auto& value : values) {
                bool ok = ForEachScalar(value, [&](const Value& item) {
                    if (item.kind == Value::Kind::Error) return false;
                    if (item.kind == Value::Kind::Empty) return true;
                    const auto b = ToBool(item);
                    if (!b) return false;
                    have = true;
                    result = name == "and" ? (result && *b) : (result || *b);
                    return true;
                });
                if (!ok) {
                    Value error = FindError(value);
                    return error.kind == Value::Kind::Error ? error : Value::Err("#VALUE!");
                }
            }
            return have ? Value::Bool(result) : Value::Err("#VALUE!");
        }
        return Value::Err("#NAME?");
    }

    Value FindError(const Value& value) {
        if (value.kind == Value::Kind::Error) return value;
        if (value.kind != Value::Kind::Range) return Value::Empty();
        int r1 = std::max(0, value.range.r1);
        int c1 = std::max(0, value.range.c1);
        int r2 = std::min(value.range.r2, sheet.MaxRow() - 1);
        int c2 = std::min(value.range.c2, sheet.MaxCol() - 1);
        if (r1 > r2 || c1 > c2) return Value::Empty();
        const uint64_t width = static_cast<uint64_t>(c2 - c1 + 1);
        const uint64_t height = static_cast<uint64_t>(r2 - r1 + 1);
        if (width * height > 200000) return Value::Err("#NUM!");
        for (int r = r1; r <= r2; ++r)
            for (int c = c1; c <= c2; ++c) {
                Value v = CellValue(r, c);
                if (v.kind == Value::Kind::Error) return v;
            }
        return Value::Empty();
    }

    const XlsxSheet& sheet;
    std::string sheetName;
    std::unordered_map<int64_t, Value> cache;
    std::unordered_set<int64_t> visiting;
};

Value RefNode::Eval(Engine& engine) const {
    if (!engine.SheetMatches(sheet)) return Value::Err("#REF!");
    return engine.CellValue(row, col);
}

Value RangeNode::Eval(Engine& engine) const {
    if (!engine.SheetMatches(sheet)) return Value::Err("#REF!");
    return Value::Rng(range);
}

Value UnaryNode::Eval(Engine& engine) const {
    Value v = child ? child->Eval(engine) : Value::Empty();
    if (v.kind == Value::Kind::Error) return v;
    if (v.kind == Value::Kind::Range) return Value::Err("#VALUE!");
    const auto n = ToNumber(v);
    if (!n) return Value::Err("#VALUE!");
    if (op == '-') return Value::Num(-*n);
    if (op == '%') return Value::Num(*n * 0.01);
    return Value::Num(*n);
}

Value BinaryNode::Eval(Engine& engine) const {
    Value a = left ? left->Eval(engine) : Value::Empty();
    if (a.kind == Value::Kind::Error) return a;
    Value b = right ? right->Eval(engine) : Value::Empty();
    if (b.kind == Value::Kind::Error) return b;
    if (op == BinOp::Concat) {
        if (a.kind == Value::Kind::Range || b.kind == Value::Kind::Range)
            return Value::Err("#VALUE!");
        const auto ta = ToText(a);
        const auto tb = ToText(b);
        if (!ta || !tb) return Value::Err("#VALUE!");
        return Value::Str(*ta + *tb);
    }
    if (op == BinOp::Eq || op == BinOp::Ne || op == BinOp::Lt ||
        op == BinOp::Gt || op == BinOp::Le || op == BinOp::Ge) {
        if (a.kind == Value::Kind::Range || b.kind == Value::Kind::Range)
            return Value::Err("#VALUE!");
        bool ok = false;
        const int cmp = CompareValues(a, b, ok);
        if (!ok) return Value::Err("#VALUE!");
        switch (op) {
            case BinOp::Eq: return Value::Bool(cmp == 0);
            case BinOp::Ne: return Value::Bool(cmp != 0);
            case BinOp::Lt: return Value::Bool(cmp < 0);
            case BinOp::Gt: return Value::Bool(cmp > 0);
            case BinOp::Le: return Value::Bool(cmp <= 0);
            default: return Value::Bool(cmp >= 0);
        }
    }
    if (a.kind == Value::Kind::Range || b.kind == Value::Kind::Range)
        return Value::Err("#VALUE!");
    const auto na = ToNumber(a);
    const auto nb = ToNumber(b);
    if (!na || !nb) return Value::Err("#VALUE!");
    double result = 0;
    switch (op) {
        case BinOp::Add: result = *na + *nb; break;
        case BinOp::Sub: result = *na - *nb; break;
        case BinOp::Mul: result = *na * *nb; break;
        case BinOp::Div:
            if (*nb == 0) return Value::Err("#DIV/0!");
            result = *na / *nb;
            break;
        case BinOp::Pow: result = std::pow(*na, *nb); break;
        default: break;
    }
    if (!std::isfinite(result)) return Value::Err("#NUM!");
    return Value::Num(result);
}

Value FunctionNode::Eval(Engine& engine) const {
    return engine.CallFunction(name, args);
}

} // namespace

struct FormulaEvaluator::Impl {
    explicit Impl(const XlsxSheet& sheet) : engine(sheet) {}
    Engine engine;
};

FormulaEvaluator::FormulaEvaluator(const XlsxSheet& sheet)
    : impl_(std::make_unique<Impl>(sheet)) {}
FormulaEvaluator::~FormulaEvaluator() = default;

bool FormulaEvaluator::Resolve(XlsxCell& cell) {
    if (cell.hasCachedValue || cell.formula.empty()) return false;
    Value value = impl_->engine.CellValue(cell.row, cell.col);
    StoreValue(cell, value);
    return true;
}

} // namespace xlsx
} // namespace pent
