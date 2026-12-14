// 工作进程持有原件只读锁。旧版 DOC 先转为私有 DOCX，正文核验仍比较原始文件的字节。
#include "core/task_workspace.h"

void TaskWorkspace::prepare() {
    const auto& input = task.input;
    const auto& output = task.output;
    source.value = CreateFileW(input.c_str(), GENERIC_READ, FILE_SHARE_READ, nullptr, OPEN_EXISTING,
                               FILE_ATTRIBUTE_NORMAL, nullptr);
    if (source.value == INVALID_HANDLE_VALUE)
        throw std::runtime_error("Lock source against concurrent writes during copy and conversion (Win32=" +
                                 std::to_string(GetLastError()) + ")");
    if (task.options.scan.exactTargets)
        require(lockedSourceSha256(source.value) == task.targetSourceSha, "TARGET_SOURCE_CHANGED");
    suffix = L".work-" + std::to_wstring(GetCurrentProcessId()) + L"-" + std::to_wstring(GetTickCount64());
    candidate = output + suffix + L".docx";
    stagedReport = task.report + suffix + L".tmp";
    sizePreferencePath = candidate + L".eqp";
    packageInput = task.options.legacyOutput ? output + suffix + L".source.docx" : input;
    if (task.options.legacyOutput)
        prepareLegacyDocx(input, packageInput);
}

void TaskWorkspace::copyInput() {
    taskCopy(packageInput, candidate);
    candidateOwned = true;
}

std::vector<char> TaskWorkspace::readOriginal(const std::vector<char>* expected) const {
    // 复用始终持有的原件句柄；末尾仍逐字节核对，只省去重新打开、重复扩容和第二份整文件缓冲。
    const auto stage = expected ? "SOURCE_COMPARE" : "SOURCE_SNAPSHOT";
    std::printf("UI_PHASE %s\n", stage);
    LARGE_INTEGER size{}, zero{};
    require(GetFileSizeEx(source.value, &size) && SetFilePointerEx(source.value, zero, nullptr, FILE_BEGIN),
            "Read locked original size and rewind");
    if (expected)
        require(static_cast<size_t>(size.QuadPart) == expected->size(), "Original DOCX size unchanged");
    std::vector<char> bytes(expected ? 0 : static_cast<size_t>(size.QuadPart));
    char buffer[64 * 1024];
    StageProgress progress(stage, (static_cast<size_t>(size.QuadPart) + sizeof(buffer) - 1) / sizeof(buffer),
                           task.options.scan.progress);
    for (size_t offset = 0; offset < static_cast<size_t>(size.QuadPart);) {
        const auto count =
            static_cast<DWORD>(std::min(static_cast<size_t>(size.QuadPart) - offset, sizeof(buffer)));
        DWORD read{};
        require(ReadFile(source.value, expected ? buffer : bytes.data() + offset, count, &read, nullptr) &&
                    read == count,
                "Complete original DOCX read");
        if (expected)
            require(std::equal(buffer, buffer + read, expected->begin() + offset), "Original DOCX bytes unchanged");
        offset += read;
        progress.advance();
    }
    return bytes;
}

void TaskWorkspace::releaseSource() {
    require(CloseHandle(source.value) != 0, "Release original DOCX lock");
    source.value = nullptr;
}

TaskWorkspace::~TaskWorkspace() {
    // 文件在 COM 对象释放后清理。已改名的结果由监管进程按文件身份及提交状态处理。
    if (sizePreferenceOwned && !DeleteFileW(sizePreferencePath.c_str()))
        std::puts("OWNED_SIZE_PREFERENCE_CLEANUP_FAILED");
    if (candidateOwned || reportOwned || previewOwned)
        std::puts("UI_PHASE WORKER_CLEANUP");
    if (candidateOwned && !DeleteFileW(candidate.c_str()))
        std::printf("OWNED_BATCH_COPY_CLEANUP_FAILED WIN32=%lu\n", GetLastError());
    if (reportOwned && !DeleteFileW(stagedReport.c_str()))
        std::puts("OWNED_BATCH_REPORT_CLEANUP_FAILED");
    if (previewOwned && !DeleteFileW((candidate + L".pdf").c_str()))
        std::puts("OWNED_BATCH_PREVIEW_CLEANUP_FAILED");
}
