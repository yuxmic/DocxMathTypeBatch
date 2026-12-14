// 两个入口对正文范围、精确选择和极速模式使用相同的支持条件。
#pragma once
#include <optional>
#include <string_view>

enum class EquationScope { All, Inline, Display };
inline bool selectedEquation(bool display, EquationScope scope = EquationScope::All) {
    return scope == EquationScope::All ||
           (display ? scope == EquationScope::Display : scope == EquationScope::Inline);
}

inline std::optional<EquationScope> equationScope(std::wstring_view value) {
    if (value == L"all")
        return EquationScope::All;
    if (value == L"inline")
        return EquationScope::Inline;
    if (value == L"display")
        return EquationScope::Display;
    return std::nullopt;
}

struct ConversionSelection {
    EquationScope scope;
    bool extraRegions, skipOmml, spacing;

    bool allBodyFormulas() const { return scope == EquationScope::All && !extraRegions && !skipOmml && !spacing; }
    bool supportsTargets(bool standard, bool reverse, bool numbering) const {
        return standard && !reverse && !numbering && allBodyFormulas();
    }
};
