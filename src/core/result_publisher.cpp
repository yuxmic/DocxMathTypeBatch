// 生成不冲突的结果文件名，核对文件身份后提交。部分完成时保留上次成功副本。
#include "core/document_session.h"
#include <algorithm>
#include <cwctype>
std::wstring parentPath(const std::wstring& path) {
    return path.substr(0, path.find_last_of(L"\\/"));
}
std::wstring fileName(const std::wstring& path) {
    return path.substr(path.find_last_of(L"\\/") + 1);
}

std::wstring copyFileName(const std::wstring& input, const std::wstring& suffix) {
    auto name = fileName(input);
    name.insert(name.find_last_of(L'.'), suffix);
    return name;
}

bool legalName(const std::wstring& name) {
    if (!supportedWordFile(name) || name.size() > 180 ||
        name.find_first_of(L"<>:\"/\\|?*\r\n\t") != std::wstring::npos)
        return false;
    auto stem = name.substr(0, name.find('.'));
    std::transform(stem.begin(), stem.end(), stem.begin(), towupper);
    if (stem == L"CON" || stem == L"PRN" || stem == L"AUX" || stem == L"NUL")
        return false;
    if (stem.size() == 4 && (stem.substr(0, 3) == L"COM" || stem.substr(0, 3) == L"LPT") && stem[3] >= L'1' &&
        stem[3] <= L'9')
        return false;
    return std::none_of(name.begin(), name.end(), [](wchar_t c) { return c < 32; });
}
std::wstring freshOutput(const std::wstring& directory, const std::wstring& name, const std::wstring& input) {
    require(legalName(name), "请输入有效的 Word 输出文件名。");
    const DWORD attributes = GetFileAttributesW(directory.c_str());
    require(attributes != INVALID_FILE_ATTRIBUTES && (attributes & FILE_ATTRIBUTE_DIRECTORY),
            "Existing output directory required");
    const auto dot = name.find_last_of(L'.');
    const auto stem = name.substr(0, dot), extension = name.substr(dot);
    for (unsigned int index = 1; index < 10000; ++index) {
        const auto path =
            directory + L"\\" + stem + (index == 1 ? L"" : L" (" + std::to_wstring(index) + L")") + extension;
        if (_wcsicmp(path.c_str(), input.c_str()) == 0)
            continue;
        if (GetFileAttributesW(path.c_str()) == INVALID_FILE_ATTRIBUTES)
            return path;
    }
    throw std::runtime_error("No free output file name");
}
void DocumentSession::publish(QueuedDocument& document, bool partialResult) {
    require(sameFile(fileStamp(output), publishedStamp), "待交付文件已被移动或替换，无法登记本次结果。");
    if (!stagedOutput.empty()) {
        require(sameFile(fileStamp(document.output), document.outputStamp),
                "处理期间工作副本已被移动或替换，本次结果未写入。");
        releaseContinuation();
        // 续处理只完成部分目标时单独交付，避免覆盖之前可用的完整结果。
        if (partialResult) {
            const auto name = fileName(document.output);
            const auto dot = name.find_last_of(L'.');
            const auto partial = freshOutput(
                parentPath(document.output),
                name.substr(0, std::min<size_t>(dot, 160)) + L"_部分完成" + name.substr(dot), document.output);
            require(MoveFileExW(stagedOutput.c_str(), partial.c_str(), MOVEFILE_WRITE_THROUGH) != 0,
                    "无法另存部分完成的副本，上次结果已保留。");
            document.context.previousCopy = document.output;
            document.output = partial;
        } else
            require(MoveFileExW(stagedOutput.c_str(), document.output.c_str(),
                                MOVEFILE_REPLACE_EXISTING | MOVEFILE_WRITE_THROUGH) != 0,
                    "无法更新工作副本。请关闭结果文档，并检查保存目录的写入权限。");
        output = document.output;
    } else
        document.output = output;
    document.outputStamp = publishedStamp;
}
