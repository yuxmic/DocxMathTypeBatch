// 即时处理沿用转换界面的编号格式，任务结果独立统计。
#pragma once
#include "layout_options.h"
#include <vector>

enum class InstantAction { None, RemoveNumbers, AddRightNumbers, InsertChapterBreaks, FormatNumbers, RebuildNumbers };
inline constexpr wchar_t defaultRebuildNumberFormat[]=L"(#C1-#E1)";

struct InstantOptions {
    InstantAction action{};
    EquationNumbering numbering;
    bool recognizeHeadings{};
};

// 只有请求逐式检查的调用者收集原编号与建议编号，正文段落从 1 开始。
struct NumberReview {
    struct Row {size_t paragraph;std::wstring before,after,status,reason;};
    std::vector<Row> rows;
    size_t missing{},manual{},renumbered{},unknown{},headings{};
    size_t linked{},unlinked{};
    bool audit{},linkTextReferences{};
};
struct InstantResult {
    size_t changed{}, skipped{}, references{}, chapterBreaks{}, formatted{}, removedBreaks{};
    bool hiddenChanged{};
    size_t unresolvedHeadings{},unmappedBookmarks{},defaultStarts{};
    NumberReview* review{};
};

inline const wchar_t* instantName(InstantAction action) {
    switch (action) {
    case InstantAction::RebuildNumbers: return L"rebuild-numbers";
    case InstantAction::RemoveNumbers: return L"remove-numbers";
    case InstantAction::AddRightNumbers: return L"add-numbers";
    case InstantAction::InsertChapterBreaks: return L"insert-breaks";
    case InstantAction::FormatNumbers: return L"format-numbers";
    default: return L"";
    }
}

inline const wchar_t* instantLabel(InstantAction action) {
    switch (action) {
    case InstantAction::RebuildNumbers: return L"编号处理";
    case InstantAction::RemoveNumbers: return L"删除编号";
    case InstantAction::AddRightNumbers: return L"补右编号";
    case InstantAction::InsertChapterBreaks: return L"插章节符";
    case InstantAction::FormatNumbers: return L"统一编号";
    default: return L"转换";
    }
}

inline InstantAction parseInstantAction(const std::wstring& name) {
    for (const auto action : {InstantAction::RemoveNumbers, InstantAction::AddRightNumbers,
                              InstantAction::InsertChapterBreaks, InstantAction::FormatNumbers, InstantAction::RebuildNumbers})
        if (name == instantName(action)) return action;
    throw std::runtime_error("Invalid instant action");
}
