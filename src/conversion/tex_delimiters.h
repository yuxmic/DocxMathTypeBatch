// Word 用 Find 取真实范围，DOCX 用文本片段取偏移。两者在这里按同一顺序配对、检查并报告拒绝原因。
#pragma once
#include "conversion/formula_rules.h"
#include <climits>
#include <optional>
#include <utility>

struct Span {
    long start{}, end{};
};
enum class TokenKind {
    Dollar,
    DoubleDollar,
    BracketOpen,
    BracketClose,
    ParenOpen,
    ParenClose,
    RepairedBracketOpen,
    AmbiguousDollars,
    EmptyDisplay
};
struct Token {
    Span span;
    TokenKind kind;
};

inline bool dollarMarker(TokenKind kind) {
    return kind == TokenKind::Dollar || kind == TokenKind::DoubleDollar || kind == TokenKind::AmbiguousDollars ||
           kind == TokenKind::EmptyDisplay;
}
inline bool hasTexMarkers(const std::wstring& source) {
    if (shellPathAssignment(source))
        return false;
    return source.find(L'$') != std::wstring::npos || source.find(L"\\[") != std::wstring::npos ||
           source.find(L"\\]") != std::wstring::npos || source.find(L"\\(") != std::wstring::npos ||
           source.find(L"\\)") != std::wstring::npos;
}
inline bool tokensMatch(TokenKind opening, TokenKind closing) {
    return (opening == TokenKind::Dollar && closing == TokenKind::Dollar) ||
           (opening == TokenKind::DoubleDollar && closing == TokenKind::DoubleDollar) ||
           ((opening == TokenKind::BracketOpen || opening == TokenKind::RepairedBracketOpen) &&
            closing == TokenKind::BracketClose) ||
           (opening == TokenKind::ParenOpen && closing == TokenKind::ParenClose);
}

inline TokenKind dollarKind(long count) {
    if (count == 1)
        return TokenKind::Dollar;
    if (count == 2)
        return TokenKind::DoubleDollar;
    if (count == 4)
        return TokenKind::EmptyDisplay;
    return TokenKind::AmbiguousDollars;
}

struct EscapedDelimiter {
    const wchar_t* literal;
    TokenKind kind;
};
inline constexpr EscapedDelimiter texDelimiters[] = {{L"\\[", TokenKind::BracketOpen},
                                                     {L"\\]", TokenKind::BracketClose},
                                                     {L"\\(", TokenKind::ParenOpen},
                                                     {L"\\)", TokenKind::ParenClose}};

inline bool delimiterDisplay(TokenKind kind) {
    return kind != TokenKind::Dollar && kind != TokenKind::ParenOpen && kind != TokenKind::ParenClose &&
           kind != TokenKind::AmbiguousDollars;
}

inline const wchar_t* delimiterName(TokenKind kind) {
    switch (kind) {
    case TokenKind::Dollar:
        return L"$";
    case TokenKind::DoubleDollar:
    case TokenKind::EmptyDisplay:
        return L"$$";
    case TokenKind::BracketOpen:
    case TokenKind::BracketClose:
        return L"\\[\\]";
    case TokenKind::RepairedBracketOpen:
        return L"[\\]";
    case TokenKind::ParenOpen:
    case TokenKind::ParenClose:
        return L"\\(\\)";
    default:
        return L"AMBIGUOUS";
    }
}

inline bool missingBracketSlash(const std::vector<Token>& tokens, std::wstring_view source) {
    if (tokens.size() != 1 || tokens.front().kind != TokenKind::BracketClose)
        return false;
    const auto start = source.find_first_not_of(L" \t\r\n\v");
    return start != source.npos && source[start] == L'[';
}

// 顺序扫描 XML 的相邻文本。反斜杠和转义目标一同跳过，避免把转义美元符当成定界符。
inline std::vector<Token> textTokens(std::wstring_view source, bool allowRepair) {
    std::vector<Token> markers;
    for (size_t i = 0; i < source.size();) {
        const auto start = static_cast<long>(i);
        if (source[i] == L'$') {
            do {
                ++i;
            } while (i < source.size() && source[i] == L'$');
            const auto end = static_cast<long>(i);
            markers.push_back({{start, end}, dollarKind(end - start)});
        } else if (source[i] == L'\\' && i + 1 < source.size()) {
            for (const auto& marker : texDelimiters) {
                if (marker.literal[1] == source[i + 1]) {
                    markers.push_back({{start, start + 2}, marker.kind});
                    break;
                }
            }
            i += 2;
        } else
            ++i;
    }
    if (allowRepair && missingBracketSlash(markers, source)) {
        const auto start = static_cast<long>(source.find(L'['));
        markers.insert(markers.begin(), Token{{start, start + 1}, TokenKind::RepairedBracketOpen});
    }
    return markers;
}

struct TexMatch {
    Span span, inner;
    TokenKind kind;
    std::wstring source, reason;
};

inline TexMatch completeFormula(Token opening, Token closing, std::wstring inner) {
    auto reason = lexicalReason(inner);
    return {{opening.span.start, closing.span.end},
            {opening.span.end, closing.span.start},
            opening.kind,
            std::move(inner),
            std::move(reason)};
}
inline TexMatch rejectedFormula(Token opening, long end, const wchar_t* reason) {
    return {{opening.span.start, end}, {-1, -1}, opening.kind, {}, reason};
}
inline const wchar_t* unmatchedReason(TokenKind kind, std::wstring_view source) {
    if (kind == TokenKind::Dollar && currencyMatch(source, {}, false) == CurrencyMatch::BeforeFormula)
        return L"AMBIGUOUS_CURRENCY";
    return L"UNMATCHED_OPEN";
}

// 交回未配对的开头。只有 Word 适配器还可以在允许的后续段落内寻找结构化公式结尾。
template <class Read, class Emit>
std::optional<Token> matchDelimiters(const std::vector<Token>& markers, long end, Read read, Emit emit) {
    std::optional<Token> pending;
    for (size_t i = 0; i < markers.size(); ++i) {
        const auto token = markers[i];
        if (pending && dollarMarker(pending->kind) && dollarMarker(token.kind)) {
            const long width = pending->span.end - pending->span.start;
            const bool hasNext = i + 1 < markers.size() && dollarMarker(markers[i + 1].kind);
            if (adjacentDollars(width, token.span.end - token.span.start, hasNext)) {
                const long split = token.span.start + width;
                emit(completeFormula(*pending, {{token.span.start, split}, pending->kind},
                                     read(pending->span.end, token.span.start)));
                pending = Token{{split, token.span.end}, dollarKind(token.span.end - split)};
                continue;
            }
        }
        if (token.kind == TokenKind::AmbiguousDollars || token.kind == TokenKind::EmptyDisplay) {
            auto reject = token;
            if (pending)
                reject.span.start = pending->span.start;
            emit(rejectedFormula(reject, token.span.end,
                                 token.kind == TokenKind::EmptyDisplay && !pending ? L"EMPTY"
                                                                                   : L"AMBIGUOUS_DOLLARS"));
            pending.reset();
            continue;
        }
        if (!pending) {
            if (token.kind == TokenKind::BracketClose || token.kind == TokenKind::ParenClose)
                emit(rejectedFormula(token, token.span.end, L"UNMATCHED_CLOSE"));
            else
                pending = token;
            continue;
        }
        const auto opening = *pending;
        pending.reset();
        if (!tokensMatch(opening.kind, token.kind)) {
            if (opening.kind == TokenKind::Dollar &&
                (token.kind == TokenKind::ParenOpen || token.kind == TokenKind::BracketOpen) &&
                currencyMatch(read(opening.span.end, token.span.start), {}, false) ==
                    CurrencyMatch::BeforeFormula) {
                emit(rejectedFormula(opening, token.span.start, L"AMBIGUOUS_CURRENCY"));
                pending = token;
            } else
                emit(rejectedFormula(opening, token.span.end, L"MIXED_DELIMITERS"));
            continue;
        }
        auto body = read(opening.span.end, token.span.start);
        if (opening.kind == TokenKind::Dollar && token.span.end < end && startsAmount(body)) {
            const auto limit = i + 1 < markers.size() ? markers[i + 1].span.end : end;
            const auto price = currencyMatch(body, read(token.span.end, limit));
            if (price != CurrencyMatch::None) {
                const bool reopen = price == CurrencyMatch::BeforeFormula;
                emit(rejectedFormula(opening, reopen ? token.span.start : token.span.end, L"AMBIGUOUS_CURRENCY"));
                if (reopen)
                    pending = token;
                continue;
            }
        }
        emit(completeFormula(opening, token, std::move(body)));
    }
    return pending;
}
