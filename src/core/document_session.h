// 每次只持有一份待提交副本。原件永不作为提交目标。
#pragma once
#include "core/batch_controller.h"
#include "core/word_files.h"
#include "app_error.h"
#include <functional>

FileStamp fileStamp(const std::wstring& path);
bool sameFile(const FileStamp& a, const FileStamp& b);
std::wstring parentPath(const std::wstring& path);
std::wstring fileName(const std::wstring& path);
std::wstring copyFileName(const std::wstring& input, const std::wstring& suffix);
bool legalName(const std::wstring& name);
std::wstring freshOutput(const std::wstring& directory, const std::wstring& name, const std::wstring& input);
void saveNew(const std::wstring& path, const std::string& bytes);

class DocumentSession {
public:
    DocumentSession() = default;
    DocumentSession(const DocumentSession&) = delete;
    DocumentSession& operator=(const DocumentSession&) = delete;
    ~DocumentSession();
    void prepare(QueuedDocument& document,
                 const std::vector<QueuedDocument>& documents,
                 const std::wstring& directory,
                 const std::wstring& suffix);
    void acknowledge();
    void requestStop() const;
    void publish(QueuedDocument& document, bool partialResult);
    bool cleanup(const std::function<void(size_t)>& progress = {});
    std::wstring task, stopFile, output, resultReport;

private:
    void releaseContinuation();
    HANDLE continuationLock{};
    FileStamp publishedStamp;
    std::wstring stagedOutput;
};
