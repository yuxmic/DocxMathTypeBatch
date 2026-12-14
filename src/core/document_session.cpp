// 管理单项任务的临时目录、只读锁与提交握手。只清理本任务登记的文件。
#include "core/document_session.h"
#include <algorithm>
#include <objbase.h>

void saveNew(const std::wstring& path, const std::string& bytes) {
    HANDLE file = CreateFileW(path.c_str(), GENERIC_WRITE, 0, nullptr, CREATE_NEW, FILE_ATTRIBUTE_NORMAL, nullptr);
    require(file != INVALID_HANDLE_VALUE, "Create new GUI task file");
    DWORD written{};
    const bool saved = bytes.size() <= MAXDWORD &&
                       WriteFile(file, bytes.data(), static_cast<DWORD>(bytes.size()), &written, nullptr) &&
                       written == bytes.size();
    const bool flushed = FlushFileBuffers(file) != 0, closed = CloseHandle(file) != 0;
    if (!saved || !flushed || !closed) {
        DeleteFileW(path.c_str());
        throw std::runtime_error("Save complete GUI task file");
    }
}
// 文件选择只读元数据；文档内容在点击开始后由转换进程锁定并识别。
FileStamp fileStamp(const std::wstring& path) {
    FileStamp result;
    HANDLE file =
        CreateFileW(path.c_str(), FILE_READ_ATTRIBUTES, FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                    nullptr, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, nullptr);
    if (file != INVALID_HANDLE_VALUE) {
        result.valid = GetFileInformationByHandle(file, &result.value) != 0;
        CloseHandle(file);
    }
    return result;
}
bool sameFile(const FileStamp& a, const FileStamp& b) {
    return a.valid && b.valid && a.value.dwVolumeSerialNumber == b.value.dwVolumeSerialNumber &&
           a.value.nFileIndexHigh == b.value.nFileIndexHigh && a.value.nFileIndexLow == b.value.nFileIndexLow;
}
DocumentSession::~DocumentSession() {
    releaseContinuation();
}
void DocumentSession::releaseContinuation() {
    if (continuationLock && continuationLock != INVALID_HANDLE_VALUE)
        CloseHandle(continuationLock);
    continuationLock = nullptr;
}

bool DocumentSession::cleanup(const std::function<void(size_t)>& progress) {
    releaseContinuation();
    // 临时目录由本实例唯一创建，仅清理登记的任务文件，不递归删除或枚举用户目录。
    if (task.empty())
        return true;
    bool clean = true;
    size_t completed{};
    for (const auto& path : {stopFile, resultReport, stopFile + L".commit"}) {
        if (!path.empty() && !DeleteFileW(path.c_str()) && GetLastError() != ERROR_FILE_NOT_FOUND)
            clean = false;
        if (progress)
            progress(++completed);
    }
    if (!stagedOutput.empty() && sameFile(fileStamp(stagedOutput), publishedStamp) &&
        !DeleteFileW(stagedOutput.c_str()))
        clean = false;
    else {
        stagedOutput.clear();
        publishedStamp = {};
    }
    if (!RemoveDirectoryW(task.c_str()) && GetLastError() != ERROR_PATH_NOT_FOUND)
        clean = false;
    if (progress)
        progress(4);
    if (clean) {
        task.clear();
        stopFile.clear();
        resultReport.clear();
    }
    return clean;
}
void DocumentSession::prepare(QueuedDocument& document,
                              const std::vector<QueuedDocument>& documents,
                              const std::wstring& directory,
                              const std::wstring& suffix) {
    require(task.empty(), "Previous GUI task files are removed");
    wchar_t temporary[32768]{};
    const auto length = GetTempPathW(32768, temporary);
    require(length > 0 && length < 32768, "Windows task temporary directory");
    GUID id{};
    require(SUCCEEDED(CoCreateGuid(&id)), "Create GUI task identity");
    wchar_t guid[40]{};
    StringFromGUID2(id, guid, 40);
    const auto path = std::wstring(temporary) + L"DocxMathTypeBatch-" + guid;
    require(CreateDirectoryW(path.c_str(), nullptr) != 0, "Create unique GUI task directory");
    task = path;
    resultReport = task + L"\\result.json";
    stopFile = task + L"\\stop.flag";
    const auto& input = document.output.empty() ? document.path : document.output;
    if (document.output.empty()) {
        const auto name = fileName(input);
        const auto dot = name.find_last_of(L'.');
        output = freshOutput(directory, name.substr(0, dot) + suffix + name.substr(dot), input);
        document.context += L"输出候选：" + output + L"\r\n";
    } else {
        // 续处理全程只读锁住已交付的副本，直到下一份结果可提交。
        continuationLock = CreateFileW(input.c_str(), GENERIC_READ, FILE_SHARE_READ, nullptr, OPEN_EXISTING,
                                       FILE_FLAG_OPEN_REPARSE_POINT, nullptr);
        if (continuationLock == INVALID_HANDLE_VALUE)
            throw std::runtime_error("无法读取上次的结果文件。请确认文件仍在原处，且已在 Word 中关闭。(Win32=" +
                                     std::to_string(GetLastError()) + ")");
        FileStamp current;
        current.valid = GetFileInformationByHandle(continuationLock, &current.value) != 0;
        require(current.valid && !(current.value.dwFileAttributes & FILE_ATTRIBUTE_REPARSE_POINT),
                "无法确认结果文件的身份，请将它另存为普通 Word 文件后重新加入列表。");
        require(std::none_of(documents.begin(), documents.end(),
                             [&](const QueuedDocument& item) { return sameFile(fileStamp(item.path), current); }),
                "工作副本与列表中的原件指向同一文件，已停止处理以保留原件。");
        // Word 保存时可能替换文件，使用持锁后读到的身份核对本次提交。
        document.outputStamp = current;
        stagedOutput =
            freshOutput(parentPath(input), fileName(task) + input.substr(input.find_last_of(L'.')), input);
        output = stagedOutput;
        document.context += L"继续处理：" + input + L"\r\n";
    }
}
void DocumentSession::acknowledge() {
    publishedStamp = fileStamp(output);
    require(publishedStamp.valid, "无法确认新副本的文件身份。");
    saveNew(stopFile + L".commit", "");
}
void DocumentSession::requestStop() const {
    if (GetFileAttributesW(stopFile.c_str()) == INVALID_FILE_ATTRIBUTES)
        saveNew(stopFile, "");
}
