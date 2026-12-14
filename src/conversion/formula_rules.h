// 无 Word、XML 和进程依赖的识别规则。坐标由各自的文档适配器提供。
#pragma once
#include <algorithm>
#include <cwctype>
#include <string>
#include <string_view>
#include <vector>

#include "conversion/selection.h"

// Shell 的路径赋值可能出现多个 $变量，不能把两个变量之间的目录当作公式。
// 仅排除完整的单行变量赋值，保留一般正文和带闭合定界符的数学式。
inline bool shellPathAssignment(std::wstring_view s) {
    auto start = s.find_first_not_of(L" \t");
    if (start == s.npos)
        return false;
    s.remove_prefix(start);
    if (s.substr(0, 7) == L"export " || s.substr(0, 7) == L"export\t") {
        s.remove_prefix(7);
        start = s.find_first_not_of(L" \t");
        if (start == s.npos)
            return false;
        s.remove_prefix(start);
    }
    auto name = [](wchar_t c) { return c == L'_' || (c >= L'a' && c <= L'z') || (c >= L'A' && c <= L'Z'); };
    size_t i = 0;
    if (!name(s.front()))
        return false;
    while (i < s.size() && (name(s[i]) || iswdigit(s[i])))
        ++i;
    if (i == s.size() || s[i++] != L'=')
        return false;
    bool variable = false, path = false;
    for (; i < s.size(); ++i) {
        if (s[i] == L'$') {
            if (i + 1 == s.size() || (!name(s[i + 1]) && s[i + 1] != L'{'))
                return false;
            variable = true;
        } else if (s[i] == L':' || s[i] == L'/')
            path = true;
        else if (iswspace(s[i]) && s.find_first_not_of(L" \t\r\n", i) != s.npos)
            return false;
    }
    return variable && path;
}

inline bool whitespaceOnly(std::wstring_view value) {
    return std::all_of(value.begin(), value.end(),
                       [](wchar_t c) { return iswspace(c) || c == L'\a' || c == 0xa0 || c == 0x3000; });
}
// Word 换行只是源码排版空白；TeX 的双反斜杠必须原样交给 MathType。
inline std::wstring normalizedTex(std::wstring value) {
    for (auto& c : value)
        if (c == L'\r' || c == L'\n' || c == L'\v')
            c = L' ';
    return value;
}
inline bool structuredMultiline(const std::wstring& value) {
    if (value.find(L"\\\\") != std::wstring::npos)
        return true;
    for (const auto* name :
         {L"align", L"aligned", L"alignat", L"alignedat", L"split", L"gather", L"gathered", L"subarray", L"array",
          L"cases", L"matrix", L"pmatrix", L"bmatrix", L"vmatrix", L"Vmatrix", L"smallmatrix"})
        if (value.find(std::wstring(L"\\begin{") + name + L"}") != std::wstring::npos ||
            value.find(std::wstring(L"\\begin{") + name + L"*}") != std::wstring::npos)
            return true;
    return false;
}
// 三档共用的低成本检查。在任何替换之前拒绝不完整的公式和 TeX 注释。
inline std::wstring lexicalReason(const std::wstring& inner) {
    if (whitespaceOnly(inner))
        return L"EMPTY";
    if (inner.find_first_of(L"\f\a") != std::wstring::npos ||
        (inner.find_first_of(L"\r\n\v") != std::wstring::npos && !structuredMultiline(inner)))
        return L"UNSUPPORTED_LINE_BREAK";
    long depth{};
    std::vector<std::wstring> environments;
    for (size_t index = 0; index < inner.size(); ++index) {
        const auto character = inner[index];
        if (character == L'\\' && index + 1 < inner.size()) {
            const bool begin = inner.compare(index, 7, L"\\begin{") == 0,
                       end = inner.compare(index, 5, L"\\end{") == 0;
            if (begin || end) {
                const auto first = index + (begin ? 7 : 5), last = inner.find(L'}', first);
                if (last == std::wstring::npos)
                    return L"UNBALANCED_ENVIRONMENTS";
                const auto name = inner.substr(first, last - first);
                if (begin)
                    environments.push_back(name);
                else {
                    if (environments.empty() || environments.back() != name)
                        return L"UNBALANCED_ENVIRONMENTS";
                    environments.pop_back();
                }
            }
            ++index;
            continue;
        }
        // MathType 会把注释直接排成公式内容，未转义的百分号必须保留原式。
        if (character == L'%')
            return L"UNSUPPORTED_TEX_COMMENT";
        if (character == L'{')
            ++depth;
        if (character == L'}' && --depth < 0)
            return L"UNBALANCED_BRACES";
    }
    if (depth != 0)
        return L"UNBALANCED_BRACES";
    return environments.empty() ? L"" : L"UNBALANCED_ENVIRONMENTS";
}

// 价格范围占用两个美元符。单个价格后接公式时，第二个美元符仍是公式起点。
enum class CurrencyMatch { None, Pair, BeforeFormula };
inline std::wstring_view skipPriceSpace(std::wstring_view value) {
    const auto pos = value.find_first_not_of(L" \t\u00a0\u202f\u3000");
    return pos == value.npos ? std::wstring_view{} : value.substr(pos);
}
inline bool startsAmount(std::wstring_view text) {
    text = skipPriceSpace(text);
    return !text.empty() && text.front() >= L'0' && text.front() <= L'9';
}
inline CurrencyMatch
currencyMatch(std::wstring_view inner, std::wstring_view following, bool hasClosingDollar = true) {
    if (!startsAmount(inner))
        return CurrencyMatch::None;
    inner = skipPriceSpace(inner);
    size_t i = 1;
    while (i < inner.size()) {
        if ((inner[i] == L',' || inner[i] == L'.') && i + 1 < inner.size() && iswdigit(inner[i + 1]))
            ++i;
        if (!iswdigit(inner[i]))
            break;
        ++i;
    }
    auto rest = skipPriceSpace(inner.substr(i));
    if (!rest.empty())
        rest = rest.substr(0, rest.find_last_not_of(L" \t\u00a0\u202f\u3000") + 1);
    const bool tight = !following.empty() && skipPriceSpace(following).size() == following.size();
    following = skipPriceSpace(following);
    const bool nextPrice = startsAmount(following);
    // 后一式转成嵌入对象后，扫描会截止在对象边界。同一笔金额须保留相同的拒绝原因。
    // 中文逗号既可隔开两个金额，也可引出数学式。只有后一项确为价格才按金额对处理。
    if (nextPrice && rest.size() == 1 && std::wstring_view(L"-–—~～至到、，").find(rest.front()) != rest.npos)
        return CurrencyMatch::Pair;
    // 保留普通句中的价格，避免截走 “Cost $10, then $x$” 里的 $x$。
    const bool prose = rest.empty() || std::wstring_view(L",.;:，。；：、").find(rest.front()) != rest.npos ||
                       rest == L"and" || rest == L"to" || rest == L"or" || rest == L"then" || rest == L"至" ||
                       rest == L"到";
    if (prose && rest.find_first_of(L"\\^_{}=+*/<>") == rest.npos) {
        if (!hasClosingDollar)
            return CurrencyMatch::BeforeFormula;
        const auto end = following.find(L'$');
        if (tight && end != following.npos && end > 0 && !iswspace(following[end - 1]) &&
            (!rest.empty() || iswspace(inner.back())))
            return CurrencyMatch::BeforeFormula;
        if (nextPrice)
            return CurrencyMatch::Pair;
    }
    return CurrencyMatch::None;
}

// 相邻公式共用一串美元符。已知前式宽度，并且后式也有结束标记时才拆分。
inline bool adjacentDollars(size_t opening, size_t count, bool hasClosingMarker) {
    return opening >= 1 && opening <= 2 && count > opening && count <= opening + 2 && hasClosingMarker;
}

// 尾号与公式之间必须有空格或制表符。紧邻公式的 (2) 可能是函数参数。
inline bool manualEquationNumber(std::wstring_view value) {
    const auto first = value.find_first_not_of(L" \t\u00a0\u3000"),
               last = value.find_last_not_of(L" \t\r\n\u00a0\u3000");
    if (first == std::wstring::npos || last == std::wstring::npos || !first || last <= first + 1)
        return false;
    if (!((value[first] == L'(' && value[last] == L')') || (value[first] == L'（' && value[last] == L'）')))
        return false;
    bool digit = false;
    for (auto i = first + 1; i < last; ++i) {
        const auto c = value[i];
        if (c >= L'0' && c <= L'9') {
            digit = true;
            continue;
        }
        if ((c == L'-' || c == L'.' || c == L'－') && digit) {
            digit = false;
            continue;
        }
        return false;
    }
    return digit;
}

struct FormulaPlacement {
    bool standalone{}, manualNumber{};
};

// 只看段内位置，不把紧邻公式的函数参数当成手打尾号。
inline FormulaPlacement classifyFormula(std::wstring_view before, std::wstring_view after) {
    if (!whitespaceOnly(before))
        return {};
    const bool manual = manualEquationNumber(after);
    return {manual || whitespaceOnly(after), manual};
}
