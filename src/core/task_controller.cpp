// 调度独立编号、极速包转换和 Word 转换。先完成业务操作，再提交文件并发送最终统计。
#include "core/task_workspace.h"
#include "conversion/report.h"
#include "conversion_timing.h"

#ifndef DOCX_MATH_AGENT
void runInstantTask(const ConversionTask& task, TaskWorkspace& files);
#endif

namespace {
#ifdef DOCX_MATH_AGENT
std::string applyNumberPlan(const ConversionTask& task, const TaskWorkspace& files, const std::string& conversion) {
    auto plan = task.plan;
    if (!plan.after) {
        plan.smart = task.instant.recognizeHeadings;
        plan.format = task.instant.numbering.format;
    }
    return addAgentNumberReport(conversion, plan.apply(files.candidate), task.input, task.output, plan.audit,
                                task.options.legacyOutput);
}

void runInstantTask(const ConversionTask& task, TaskWorkspace& files) {
    require(task.instant.action == InstantAction::RebuildNumbers, "INVALID_OPTIONS");
    const auto report = applyNumberPlan(task, files, {});
    if (task.plan.audit)
        files.publishReportOnly(report);
    else
        files.publish(report, false);
}
#endif

void finishConversion(const ConversionTask& task, TaskWorkspace& files, std::string report) {
#ifdef DOCX_MATH_AGENT
    // 智能重建直接使用转换后的副本，旧版 DOC 只做一次格式往返。
    if (task.plan.after)
        report = applyNumberPlan(task, files, report);
#endif
    files.publish(report, task.options.selfTest && !task.options.scan.fast);
}

void runUltra(const ConversionTask& task, TaskWorkspace& files, ConversionTimings& timings) {
    const auto& options = task.options;
    std::puts("UI_VALIDATION_SKIPPED ULTRA");
    files.copyInput();
    MathTypeApi api(task.install);
    UltraOptions settings;
    settings.points = options.requestedPoints;
    settings.numbers = options.addRightNumbers;
    settings.progress = options.scan.progress;
    settings.stopFile = options.stopFile;
    settings.reverse = options.reverse;
    settings.dollar = task.eqp == L"dollar";
    settings.keepRightNumbers = options.keepRightNumbers;
    settings.preserveManualNumbers = options.scan.preserveManualNumbers;
    const auto result = convertUltra(api, files.candidate, settings, timings);
    const auto summary = summarize(settings, result);
    std::puts("UI_PHASE REPORT_BUILD");
    finishConversion(task, files, ultraReport(task.input, task.output, settings, result, summary));
    std::puts("UI_PHASE RESULT_SUMMARY");
    std::puts("UI_LAYOUT_CHECKED 0");
    for (const auto& problem : result.problems)
        if (problem.rejected)
            emitProcessingIssue({L"body",
                                 L"正文",
                                 L"SCANNING",
                                 problem.reason,
                                 {-1, 0, L"正文块 " + std::to_wstring(problem.bodyBlock)},
                                 problem.source});
    std::printf("UI_NUMBER_COUNTS %zu 0 %zu 0 %zu\n", result.numbersAdded, result.numbersRemoved,
                result.referencesFrozen);
    summary.notify();
    std::puts("BATCH_CONVERSION_PASSED");
}

void notifyWordResult(const BodyOptions& options, const BodyResult& body, const ConversionSummary& summary) {
    const auto& issues = body.issues;
    const auto& experimental = body.experimental;
    std::puts("UI_PHASE RESULT_SUMMARY");
    for (const auto& issue : issues)
        emitProcessingIssue(issue);
    for (const auto& issue : experimental.issues)
        emitProcessingIssue(issue);
    // 仅在最终文件发布后发送提醒，重建或撤回的中间结果不会留在界面中。
    std::printf("UI_LAYOUT_CHECKED %d\n", !options.scan.fast && !options.reverse ? 1 : 0);
    const auto emitWarning = [](const LayoutWarning& warning) {
        std::printf("UI_LAYOUT_WARNING %zu %s %s %s %s %s\n", warning.id, utf8(warning.code).c_str(),
                    wireHex(utf8(warning.region)).c_str(), wireHex(utf8(warning.position.location)).c_str(),
                    diagnosticExcerpt(warning.source).c_str(), wireHex(utf8(warningMessage(warning))).c_str());
    };
    for (const auto& warning : body.warnings)
        emitWarning(warning);
    for (const auto& warning : experimental.warnings)
        emitWarning(warning);
    std::printf("UI_NUMBER_COUNTS %ld %ld %zu %ld %zu\n", body.numbering.inserted, body.numbering.updated,
                body.numbering.removed, body.numbering.referencesUpdated, body.numbering.referencesFrozen);
    summary.notify();
    std::puts("BATCH_CONVERSION_PASSED");
}

void runWord(ConversionTask& task, TaskWorkspace& files, ConversionTimings& timings) {
    auto& options = task.options;
    const auto& candidate = files.candidate;
    const auto& packageInput = files.packageInput;
    const auto& experimentalOptions = task.regions;
    const auto& eqp = task.eqp;
    // 快速模式只读取排版所需的样式，不建立原生资产与关系核验基线。
    const auto originalPackage = inspectPackage(packageInput, options.scan.fast ? nullptr : "INPUT_PARTS",
                                                options.scan.fast, options.scan.progress);
    if (!options.scan.fast)
        std::puts("TIMING_STAGE SOURCE_SNAPSHOT");
    const auto originalBytes = options.scan.fast ? std::vector<char>() : files.readOriginal();
    std::puts("TIMING_STAGE COPY_AND_LINKS");
    files.copyInput();
    const auto linkUpdates = setDocxLinkUpdates(candidate, nullptr, &options.formulaTabs);
    std::puts("UI_PHASE OPENING");
    WordSession word;
    auto documents = get(word.application.Get(), L"Documents");
    word.document = asObject(invoke(documents.Get(), L"Add", DISPATCH_METHOD, {Value(), false, Value(), false}));
    word.verifyOwnership();
    invoke(word.application.Get(), L"Visible", DISPATCH_PROPERTYPUT, {false});
    invoke(word.application.Get(), L"DisplayAlerts", DISPATCH_PROPERTYPUT, {0L});
    invoke(word.application.Get(), L"AutomationSecurity", DISPATCH_PROPERTYPUT, {3L});
    invoke(word.document.Get(), L"Close", DISPATCH_METHOD, {0L});
    word.document.Reset();
    taskTrackWordOwner(candidate);
    word.document = asObject(invoke(documents.Get(), L"Open", DISPATCH_METHOD,
                                    {candidate.c_str(), false, false, false, Value(), Value(), false, Value(),
                                     Value(), Value(), Value(), false}));
    require(!boolProperty(word.document.Get(), L"ReadOnly"), "Task copy must be writable");
    MathTypeApi api(task.install);
    auto body = convertBody(word, api, packageInput, candidate, eqp, originalPackage, options, experimentalOptions,
                            files.sizePreferencePath, files.sizePreferenceOwned, files.previewOwned, timings);

    // 链接更新方式在正文与实验阶段共用同一次设置，实验保存后再统一恢复，避免重复读写整包。
    setDocxLinkUpdates(candidate, &linkUpdates);
    if (!options.scan.fast) {
        std::puts("TIMING_STAGE SOURCE_COMPARE");
        files.readOriginal(&originalBytes);
    }
    const auto summary = summarize(options, body);
    std::puts("UI_PHASE REPORT_BUILD");
    finishConversion(task, files, outcomeReport(task.input, task.output, eqp, options, body, summary));
    notifyWordResult(options, body, summary);
}
} // namespace

void runConversionTask(ConversionTask& task, TaskWorkspace& files, ConversionTimings& timings) {
    if (task.immediate()) {
        files.copyInput();
        runInstantTask(task, files);
    } else if (task.ultra)
        runUltra(task, files, timings);
    else
        runWord(task, files, timings);
}
