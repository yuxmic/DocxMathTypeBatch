// 桌面文件选择和引擎共用同一组可处理的 Word 文件扩展名。
#pragma once
#include <string>
#include <cwchar>
inline bool legacyWordFile(const std::wstring& path) {
    return path.size() > 4 && !_wcsicmp(path.c_str() + path.size() - 4, L".doc");
}
inline bool supportedWordFile(const std::wstring& path) {
    return legacyWordFile(path) || (path.size() > 5 && !_wcsicmp(path.c_str() + path.size() - 5, L".docx"));
}
