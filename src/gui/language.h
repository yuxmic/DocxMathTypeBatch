// 桌面界面和日志共用。语言只影响显示，不参与文档处理或工作进程协议。
#pragma once
#include "conversion_mode.h"

namespace ui {
enum class Language { Chinese, English };
inline Language language = Language::Chinese;

inline bool english() {
    return language == Language::English;
}
inline const wchar_t* tr(const wchar_t* zh, const wchar_t* en) {
    return english() ? en : zh;
}

// 表格和历史阶段保留两份静态文案的指针，显示时再选语言。
struct Text {
    const wchar_t* zh;
    const wchar_t* en;
    const wchar_t* get() const { return tr(zh, en); }
};
inline const wchar_t* modeName(ConversionMode mode) {
    if (!english())
        return conversionModeLabel(mode);
    return mode == ConversionMode::Ultra ? L"Ultra" : mode == ConversionMode::Fast ? L"Fast" : L"Standard";
}

constexpr unsigned ChineseCommand = 401, EnglishCommand = 402, AboutCommand = 403;
} // namespace ui
