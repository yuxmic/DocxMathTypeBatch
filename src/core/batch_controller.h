// 队列业务只依赖文档状态和选中的下标，不读取窗口控件。
#pragma once
#include "worker_client.h"
#include "layout_options.h"
#include "conversion/selection.h"
enum class DocumentState { Pending, Running, Complete, Partial, Failed, Cancelled };
struct FileStamp {
    BY_HANDLE_FILE_INFORMATION value{};
    bool valid{};
};
// 保存实际执行时的设置和路径，避免查看历史日志时读取已经变化的界面。
struct TaskContext {
    std::wstring program, started, outputCandidate, continuedInput, previousCopy, cleanupPath;
    std::wstring pointSize;
    EquationNumbering numbering;
    EquationSpacing inlineSpacing, displaySpacing;
    EquationScope scope{EquationScope::All};
    bool renumber{}, smart{}, linkReferences{}, reverse{}, dollar{}, keepNumbers{}, addNumbers{}, convertOmml{};
    bool tables{}, textboxes{}, headers{}, notes{};
};

struct QueuedDocument {
    std::wstring path, output, error;
    ULONGLONG bytes{};
    DocumentState state{DocumentState::Pending};
    TaskContext context;
    WorkerStage stage;
    std::string trace;
    DWORD exitCode{STILL_ACTIVE};
    ConversionMode mode{ConversionMode::Standard};
    std::vector<WorkerProblem> problems;
    WorkerProblem interrupted;
    std::vector<WorkerWarning> warnings;
    bool layoutChecked{};
    FileStamp outputStamp;
    NumberingLog instantSummary;
    ConversionCounts counts;
    bool hasCounts{};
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
