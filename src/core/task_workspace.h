// 一次转换独占一份工作副本。私有文件与已经移交给监管进程的结果分开管理。
#pragma once
#include "core/task_options.h"

class TaskWorkspace {
    const ConversionTask& task;
    TaskHandle source;
    std::wstring stagedReport, suffix;
    bool candidateOwned{}, reportOwned{};
    void releaseSource();
    void stageReport(const std::string& contents);

public:
    std::wstring packageInput, candidate, sizePreferencePath;
    bool previewOwned{}, sizePreferenceOwned{};

    explicit TaskWorkspace(const ConversionTask& request) : task(request) {}
    ~TaskWorkspace();
    void prepare();
    void copyInput();
    std::vector<char> readOriginal(const std::vector<char>* expected = nullptr) const;
    void publishReportOnly(const std::string& report);
    void publish(const std::string& report, bool preview);
};

void runConversionTask(ConversionTask& task, TaskWorkspace& files, ConversionTimings& timings);
