// 界面与验收共用的控件标识、队列记录和 Windows 辅助操作。
#pragma once
#include "core/document_session.h"
#include "app_error.h"
#include <algorithm>
// 保留桌面自动化使用的控件编号，已移除的说明行不再占用窗口。
enum Control { Forward=101, Reverse, FileHeading, FilePath, Choose, Existing,
    StageHeading, Detail, StyleHeading, ModeLabel, ModeBox, SizeLabel, SizeBox,
    SizeSpin, OutputHeading=116, DirectoryLabel, DirectoryBox, ChooseDirectory, NameLabel, NameBox,
    Status=123, Progress, Start, Stop, OpenOutput, OpenFolder, OpenReport, Environment,
    InlineDelimiterLabel, InlineDelimiterNote, DisplayDelimiterLabel, Bracket, Dollar, FollowSize, AddNumbers,
    QueueList, ClearQueue, AddFolder, OriginalDirectory, CustomDirectory, Advanced, Elapsed, NumberLabel, FastConversion, FastLabel, FastHelp,
    RebuildNumbers=150, RebuildHeading, RebuildAdvanced, RebuildOnly, RebuildPreview, NumberModeLabel, NumberModeHelp,
    KeepRightNumbersLabel, KeepRightNumbers, SmartNumbering, LinkTextReferences, PreserveNumbersNote, RebuildPreviewLabel };

inline const wchar_t* documentStateName(DocumentState state) {
    constexpr ui::Text names[] = {{L"待处理", L"Pending"}, {L"转换中", L"Running"}, {L"完成", L"Done"},
                                  {L"部分完成", L"Partial"}, {L"失败", L"Failed"}, {L"已取消", L"Cancelled"}};
    return names[static_cast<int>(state)].get();
}
std::wstring conversionSummary(const ConversionCounts& counts, size_t warningCount);
inline std::wstring conversionSummary(const WorkerState& run) {
    return conversionSummary(run, run.warnings.size());
}

inline std::wstring windowText(HWND window) {
    const int length = GetWindowTextLengthW(window);
    std::wstring result(static_cast<size_t>(length) + 1, L'\0');
    GetWindowTextW(window, result.data(), length + 1); result.resize(static_cast<size_t>(length)); return result;
}
std::wstring documentErrorHint(const QueuedDocument& item);
std::wstring documentDetails(const QueuedDocument& item, const std::wstring& environment);
std::wstring documentSummary(const QueuedDocument& item, const std::wstring& environment);
