// 队列业务只依赖文档状态和选中的下标，不读取窗口控件。
#pragma once
#include "worker_client.h"
enum class DocumentState { Pending, Running, Complete, Partial, Failed, Cancelled };
struct FileStamp {
    BY_HANDLE_FILE_INFORMATION value{};
    bool valid{};
};
struct QueuedDocument {
    std::wstring path, output, error;
    ULONGLONG bytes{};
    DocumentState state{DocumentState::Pending};
    std::wstring context, stage;
    std::string trace;
    DWORD exitCode{STILL_ACTIVE};
    ConversionMode mode{ConversionMode::Standard};
    std::vector<WorkerProblem> problems;
    WorkerProblem interrupted;
    std::vector<WorkerWarning> warnings;
    bool layoutChecked{};
    FileStamp outputStamp;
    std::wstring instantSummary, conversionSummary;
};

class BatchController {
public:
    static std::vector<size_t> targets(const std::vector<QueuedDocument>& documents, std::vector<size_t> selected);
    bool begin(std::vector<size_t> order);
    bool running() const { return active; }
    bool stopping() const { return stopRequested; }
    bool finished() const { return stopRequested || position_ >= order_.size(); }
    size_t position() const { return position_; }
    const std::vector<size_t>& order() const { return order_; }
    size_t current() const { return order_.at(position_); }
    void advance() { ++position_; }
    void stop() { stopRequested = true; }
    void finish() { active = false; }

private:
    std::vector<size_t> order_;
    size_t position_{};
    bool active{}, stopRequested{};
};
