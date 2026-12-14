// 只负责交付文件。编号、审计与报告内容在交付前完成，不能在移动文件时再改文档。
#include "core/task_workspace.h"

static void writeNewText(const std::wstring& path, const std::string& contents) {
    HANDLE file = CreateFileW(path.c_str(), GENERIC_WRITE, 0, nullptr, CREATE_NEW, FILE_ATTRIBUTE_NORMAL, nullptr);
    TaskHandle ownedFile(file);
    require(file != INVALID_HANDLE_VALUE, "Create new batch report");
    DWORD written{};
    taskTrackFile(path, file, false);
    StageProgress progress("REPORT_WRITE", 3, taskShared != nullptr);
    const bool saved = contents.size() <= MAXDWORD &&
                       WriteFile(file, contents.data(), static_cast<DWORD>(contents.size()), &written, nullptr) &&
                       written == contents.size();
    progress.advance();
    if (taskShared)
        std::puts("UI_STAGE_PROGRESS REPORT_FLUSH 1 3");
    const bool flushed = FlushFileBuffers(file) != 0;
    progress.advance();
    if (taskShared)
        std::puts("UI_STAGE_PROGRESS REPORT_CLOSE 2 3");
    const bool closed = CloseHandle(file) != 0;
    if (closed)
        ownedFile.value = nullptr;
    progress.advance();
    if (!saved || !flushed || !closed) {
        DeleteFileW(path.c_str());
        throw std::runtime_error("Write complete batch report");
    }
}

void TaskWorkspace::stageReport(const std::string& contents) {
    taskReservePrivatePath(stagedReport);
    writeNewText(stagedReport, contents);
    reportOwned = true;
}

void TaskWorkspace::publishReportOnly(const std::string& report) {
    stageReport(report);
    taskMove(stagedReport, task.report);
    reportOwned = false;
    taskCommit();
}

void TaskWorkspace::publish(const std::string& report, bool preview) {
    const auto& options = task.options;
    const auto& output = task.output;
    auto deliverable = candidate;
    if (options.legacyOutput) {
        deliverable = output + suffix + L".doc";
        saveWordFormat(candidate, deliverable, true);
        require(DeleteFileW(candidate.c_str()) != 0 && DeleteFileW(packageInput.c_str()) != 0,
                "Remove private DOCX working copies");
        candidateOwned = false;
    }
    releaseSource();
    std::puts("UI_PHASE PUBLISHING");
    taskTestBoundary(L"BEFORE_PUBLISH");
    std::puts("UI_PHASE REPORT_WRITE");
    stageReport(report);
    StageProgress publication("PUBLISH_FILES", preview ? 3 : 2, options.scan.progress);
    if (options.scan.progress)
        std::printf("UI_STAGE_PROGRESS PUBLISH_DOCUMENT %zu %zu\n", publication.completed, publication.total);
    taskMove(deliverable, output);
    // 移动前 taskMove 已登记目标文件身份。异常回滚由监管进程统一执行，避免按名称误删同名文件。
    candidateOwned = false;
    publication.advance();
    taskTestBoundary(L"AFTER_OUTPUT_MOVE");
    if (preview) {
        if (options.scan.progress)
            std::printf("UI_STAGE_PROGRESS PUBLISH_PREVIEW %zu %zu\n", publication.completed, publication.total);
        taskMove(candidate + L".pdf", output + L".pdf");
        previewOwned = false;
        publication.advance();
    }
    if (options.scan.progress)
        std::printf("UI_STAGE_PROGRESS PUBLISH_REPORT %zu %zu\n", publication.completed, publication.total);
    taskMove(stagedReport, task.report);
    reportOwned = false;
    publication.advance();
    taskCommit();
    taskTestBoundary(L"AFTER_COMMIT");
}
