// 解析工作进程记录，只更新本份文档的进度、问题和结果。
#include "worker_client.h"
#include "word_automation.h"
#include "worker_protocol.h"
#include <climits>
#include <sstream>
static std::wstring unhex(const std::string& encoded) {
    if (encoded == "-")
        return {};
    require(encoded.size() % 2 == 0 && encoded.size() <= 4 * 1024 * 1024, "Worker string bounds");
    auto digit = [](char c) {
        require((c >= '0' && c <= '9') || (c >= 'A' && c <= 'F'), "Worker hexadecimal digit");
        return c <= '9' ? c - '0' : c - 'A' + 10;
    };
    std::string bytes;
    for (size_t index = 0; index < encoded.size(); index += 2)
        bytes += static_cast<char>((digit(encoded[index]) << 4) | digit(encoded[index + 1]));
    return fromUtf8(bytes);
}
void WorkerState::addProblem(WorkerProblem problem, const std::wstring& detail) {
    const auto same = [&](const WorkerProblem& prior) {
        return prior.id == problem.id && prior.region == problem.region && prior.location == problem.location &&
               prior.source == problem.source && prior.reason == problem.reason && prior.state == problem.state &&
               prior.stage == problem.stage;
    };
    if (std::any_of(problems.begin(), problems.end(), same))
        return;
    problems.push_back(std::move(problem));
    if (!detail.empty())
        failures.push_back(detail);
}

void WorkerState::reset(ConversionMode conversionMode) {
    *this = {};
    mode = conversionMode;
    busy = true;
    lastStage = {{L"启动后台任务", L"Starting worker"}};
}

WorkerUpdate WorkerState::read(const std::string& value) {
    std::istringstream stream(value);
    std::string kind;
    stream >> kind;
    if (kind == "UI_CANCELLED") {
        outcome = L"CANCELLED";
        summary = false;
        error.clear();
        workerFailed = false;
        return {};
    }
    if (kind == "UI_COMMIT_READY")
        return {cancelling ? WorkerEvent::None : WorkerEvent::CommitReady};
    // 停止后继续展示后台释放与清理，结果统计和交付确认仍不得恢复。
    if (cancelling && kind != "UI_ERROR" && kind != "UI_PHASE" && kind != "UI_STAGE_PROGRESS")
        return {};
    if (kind == "UI_INSTANT_SUMMARY") {
        auto& result = instantSummary;
        result = {};
        require(static_cast<bool>(stream >> result.changed >> result.skipped >> result.references >>
                                  result.usedPackage),
                "Instant processing counters");
        result.available = true;
        // 旧记录只包含前四项，缺省的后续计数均为零。
        stream >> result.breaks >> result.formatted >> result.removed >> result.unresolved >> result.bookmarks >>
            result.defaults >> result.linked >> result.unlinked;
        return {};
    }
    if (kind == "UI_LAYOUT_CHECKED") {
        int checked{};
        require(static_cast<bool>(stream >> checked) && (checked == 0 || checked == 1), "Layout check result");
        layoutChecked = checked != 0;
        return {};
    }
    if (kind == "UI_LAYOUT_WARNING") {
        size_t index{};
        std::string code, region, location, source, message;
        require(static_cast<bool>(stream >> index >> code >> region >> location >> source >> message) && index > 0,
                "Layout warning record");
        warnings.push_back({index, fromUtf8(code), unhex(region), unhex(location), unhex(source), unhex(message)});
        return {};
    }
    if (kind == "UI_BODY_RESET") {
        failures.clear();
        problems.clear();
        warnings.clear();
        layoutChecked = false;
        currentProblem = {};
        interrupted = {};
        currentFormula.clear();
        targets = inlines = completed = succeeded = failed = unattempted = rejected = 0;
        scanned = false;
        processingFormulas = experimentalStarted = experimentalConverting = false;
        experimentalDone = 0;
        progressStage = "BODY_RECOVERING";
        lastStage = {{L"已从原件重建副本，正在跳过失败公式并继续转换",
                      L"Copy rebuilt. Skipping failed equation and continuing"}};
        return {WorkerEvent::Status, lastStage.description()};
    }
    if (kind == "UI_EXPERIMENTAL_PHASE") {
        std::string phase;
        require(static_cast<bool>(stream >> phase), "Experimental phase record");
        progressStage = "EXPERIMENTAL_" + phase;
        processingFormulas = false;
        if (!experimentalStarted) {
            experimentalStarted = true;
            experimentalSucceeded = succeeded;
            experimentalFailed = failed;
            experimentalFailures = failures.size();
            experimentalProblems = problems.size();
            experimentalWarnings = warnings.size();
            experimentalLayoutChecked = layoutChecked;
        }
        if (phase == "PREPARING") {
            experimentalConverting = false;
            lastStage = {{L"正在准备实验区域", L"Preparing additional locations"}};
        } else if (phase == "CONVERTING") {
            experimentalConverting = true;
            experimentalDone = 0;
            lastStage = {{L"正在转换实验区域公式", L"Converting equations in additional locations"}};
        } else if (phase == "VERIFYING") {
            experimentalConverting = false;
            lastStage = {{L"正在核验实验区域结果", L"Verifying additional locations"}};
        } else {
            experimentalConverting = false;
            lastStage = {{L"正在处理实验区域", L"Processing additional locations"}};
        }
        return {WorkerEvent::BatchStatus, lastStage.description(), 0, 0, true};
    }
    if (kind == "UI_EXPERIMENTAL_SKIPPED") {
        std::string reason;
        require(static_cast<bool>(stream >> reason), "Experimental skip reason");
        progressStage = "EXPERIMENTAL_SKIPPED";
        experimentalConverting = false;
        experimentalDone = 0;
        currentFormula.clear();
        currentProblem = {};
        lastStage = {reason == "NO_TARGETS"
                         ? ui::Text{L"实验区域没有待转换公式", L"No equations in additional locations"}
                         : ui::Text{L"实验区域没有实际改动", L"No changes in additional locations"}};
        return {WorkerEvent::BatchStatus, lastStage.description()};
    }
    if (kind == "UI_EXPERIMENTAL_RESET") {
        require(experimentalStarted, "Experimental retry follows phase start");
        succeeded = experimentalSucceeded;
        failed = experimentalFailed;
        failures.resize(experimentalFailures);
        problems.resize(experimentalProblems);
        warnings.resize(experimentalWarnings);
        layoutChecked = experimentalLayoutChecked;
        currentProblem = {};
        currentFormula.clear();
        experimentalConverting = false;
        experimentalDone = 0;
        progressStage = "EXPERIMENTAL_RECOVERING";
        lastStage = {{L"已保留正文结果，正在跳过失败区域并继续转换",
                      L"Body results saved. Skipping failed location and continuing"}};
        return {WorkerEvent::Status, lastStage.description()};
    }
    if (kind == "UI_PROCESSING_ISSUE") {
        std::string region, stage, reason, location;
        require(static_cast<bool>(stream >> region >> stage >> reason >> location), "Processing issue record");
        const auto step = unhex(stage);
        std::string source;
        stream >> source;
        const auto detail = step == L"FORMULA_EXPORTING" ? L"已保留原 MathType 对象和公式预览。"
                            : step == L"SCANNING"        ? L"该式未转换，原文保留。"
                            : unverifiedMode(mode)       ? L"转换过程中发生错误，当前输出未经核验。"
                            : step == L"NUMBERING"       ? L"本次编号及引用修改已撤回，公式转换结果保留。"
                            : step == L"FORMATTING"      ? L"本段排版未更新，原公式及段落格式保留。"
                                                         : L"该区域未转换，原内容保留。";
        addProblem({0, unhex(region), unhex(location), unhex(source), unhex(reason),
                    step == L"FORMULA_EXPORTING" ? L"FAILED_PRESERVED"
                    : step == L"SCANNING"        ? L"REJECTED_PRESERVED"
                    : unverifiedMode(mode)       ? L"FAILED_UNVERIFIED"
                                                 : L"PROCESSING_ISSUE",
                    step},
                   unhex(location) + L"\r\n" + unhex(region) + L"\r\n" + failureText(unhex(reason)) + L"\r\n" +
                       detail);
        return {};
    }
    if (kind == "UI_EXPERIMENTAL_ITEM" || kind == "UI_EXPERIMENTAL_REJECTED") {
        size_t index{};
        std::string region, source, reason, location;
        require(static_cast<bool>(stream >> index >> region >> source), "Experimental diagnostic context");
        if (kind == "UI_EXPERIMENTAL_REJECTED")
            require(static_cast<bool>(stream >> reason), "Rejected experimental formula reason");
        require(static_cast<bool>(stream >> location), "Experimental source location");
        const auto context =
            L"实验性公式 " + std::to_wstring(index) + L"（" + unhex(region) + L"）\r\n原式片段：" + unhex(source);
        WorkerProblem problem{index, unhex(region), unhex(location), unhex(source), unhex(reason), L"", L""};
        if (kind == "UI_EXPERIMENTAL_ITEM") {
            currentFormula = context;
            currentProblem = std::move(problem);
        } else {
            problem.state = L"REJECTED_PRESERVED";
            addProblem(std::move(problem), unhex(location) + L"\r\n" + context + L"\r\n" +
                                               failureText(unhex(reason)) + L"\r\n该项未转换，原文保留。");
        }
        return {};
    }
    if (kind == "UI_ERROR") {
        std::string encoded;
        require(static_cast<bool>(stream >> encoded), "Worker error record");
        const auto message = unhex(encoded);
        if (cancelling && message != L"TASK_COPY_CLEANUP_FAILED")
            return {};
        if (!error.empty())
            error += L"\r\n";
        if (!currentFormula.empty()) {
            error += L"中断时正在处理：" + currentFormula + L"\r\n";
            interrupted = currentProblem;
        }
        addProblem({0, L"", L"", L"", message, L"TASK_FAILED", L""});
        error += failureText(message);
        workerFailed = true;
        return {};
    }
    if (kind == "UI_ITEM_BEGIN" || kind == "UI_ITEM_REJECTED") {
        size_t index{};
        long paragraph{}, start{}, end{};
        std::string source, reason, location;
        require(static_cast<bool>(stream >> index >> paragraph >> start >> end >> source) && index > 0,
                "Formula diagnostic context");
        auto excerpt = unhex(source);
        for (auto& c : excerpt)
            if (c == L'\r' || c == L'\n' || c == L'\v' || c == L'\t')
                c = L' ';
        if (kind == "UI_ITEM_REJECTED")
            require(static_cast<bool>(stream >> reason), "Rejected formula reason");
        require(static_cast<bool>(stream >> location), "Formula source location");
        const auto context = L"公式 " + std::to_wstring(index) + L"（原文第 " + std::to_wstring(paragraph) +
                             L" 段，Word 位置 " + std::to_wstring(start) + L"–" + std::to_wstring(end) +
                             L"）\r\n原式片段：" + excerpt;
        WorkerProblem problem{index, L"正文", unhex(location), excerpt, unhex(reason),
                              L"",   L"",     paragraph,       start,   end};
        if (kind == "UI_ITEM_BEGIN") {
            currentFormula = context;
            currentProblem = std::move(problem);
        } else {
            problem.state = L"REJECTED_PRESERVED";
            addProblem(std::move(problem), unhex(location) + L"\r\n" + context + L"\r\n" +
                                               failureText(unhex(reason)) + L"\r\n该项未转换，原文保留。");
        }
        return {};
    }
    if (kind == "UI_ITEM_END") {
        currentFormula.clear();
        currentProblem = {};
        return {};
    }
    if (kind == "UI_SCAN_COUNTS") {
        require(static_cast<bool>(stream >> existing >> targets >> inlines >> rejected) && inlines <= targets,
                "Scan counters");
        scanned = true;
        return {WorkerEvent::ScanCounts};
    }
    if (kind == "UI_PHASE")
        return readPhase(stream);
    if (kind == "UI_STAGE_PROGRESS")
        return readProgress(stream);
    if (kind == "CONVERT_PROGRESS") {
        size_t total{};
        require(sscanf_s(value.c_str(), "CONVERT_PROGRESS %zu/%zu", &completed, &total) == 2 &&
                    completed <= total && total <= INT_MAX,
                "Conversion progress record");
        // 混合文档按新旧公式统一显示进度，仍保留新公式转换计数。
        if (processingFormulas)
            return {WorkerEvent::ConversionCount, {}, completed, total};
        formulaProgress = completed;
        formulaTotal = total;
        progressStage = "CONVERTING";
        lastStage = {{L"正在转换", L"Converting"},
                     L"CONVERTING",
                     L" " + std::to_wstring(completed) + L" / " + std::to_wstring(total)};
        return {WorkerEvent::ConversionProgress, formulaLabel(formulaProgress, formulaTotal), completed, total};
    }
    if (kind == "UI_ITEM_RESULT") {
        size_t index{};
        std::string state, reason;
        require(static_cast<bool>(stream >> index >> state >> reason) && index > 0, "Conversion item record");
        succeeded += state == "SUCCEEDED";
        failed += state == "FAILED_PRESERVED" || state == "FAILED_UNVERIFIED";
        if (state == "FAILED_PRESERVED" || state == "FAILED_UNVERIFIED") {
            auto problem = currentProblem;
            problem.id = index;
            problem.reason = unhex(reason);
            problem.state = fromUtf8(state);
            addProblem(std::move(problem),
                       (currentFormula.empty() ? L"公式 " + std::to_wstring(index) : currentFormula) + L"\r\n" +
                           failureText(unhex(reason)) +
                           (state == "FAILED_UNVERIFIED" ? L"\r\n转换失败，当前内容未经核验。"
                                                         : L"\r\n该式转换失败，原文保留。"));
        }
        currentFormula.clear();
        currentProblem = {};
        if (experimentalConverting) {
            ++experimentalDone;
            if (!processingFormulas)
                return {WorkerEvent::Status, formulaLabel(experimentalDone, 0)};
        }
        return {};
    }
    if (kind == "UI_NUMBER_COUNTS") {
        require(static_cast<bool>(stream >> numbersAdded >> numbersUpdated >> numbersRemoved >> referencesUpdated >>
                                  referencesFrozen),
                "Numbering counters");
        return {};
    }
    if (kind == "UI_CONVERT_SUMMARY") {
        std::string state;
        size_t total{};
        require(static_cast<bool>(stream >> state >> total >> succeeded >> failed >> unattempted >> rejected) &&
                    total == succeeded + failed + unattempted,
                "Final conversion counters");
        require(state == "COMPLETE" || state == "PARTIAL", "Known conversion outcome");
        targets = total;
        outcome = fromUtf8(state);
        summary = true;
        progressStage = "WAITING_WORKER";
        lastStage = {{L"转换结果已生成，正在结束后台任务…", L"Output ready. Finishing up…"}};
        return {WorkerEvent::Phase, lastStage.description(), 0, 0, true};
    }
    return {};
}

bool WorkerState::finish(DWORD code, const std::wstring& output, const std::wstring& report) {
    busy = false;
    const bool cancelled = code == TaskCancelExit && outcome == L"CANCELLED";
    workerFailed = !cancelled && (workerFailed || code != 0 || !summary ||
                                  GetFileAttributesW(output.c_str()) == INVALID_FILE_ATTRIBUTES ||
                                  GetFileAttributesW(report.c_str()) == INVALID_FILE_ATTRIBUTES);
    if (workerFailed && error.empty()) {
        const auto reason = code != 0  ? L"后台进程未正常完成，原文件保留。"
                            : !summary ? L"未收到转换结果摘要，原文件保留。"
                            : GetFileAttributesW(output.c_str()) == INVALID_FILE_ATTRIBUTES
                                ? L"未找到输出文档，原文件保留。"
                                : L"未找到转换报告，原文件保留。";
        error =
            (currentFormula.empty() ? L"" : L"中断时正在处理：" + currentFormula + L"\r\n") + std::wstring(reason);
        interrupted = currentProblem;
        addProblem({0, L"", L"", L"", reason, L"TASK_FAILED", L""});
    }
    if (workerFailed && std::none_of(problems.begin(), problems.end(),
                                     [](const WorkerProblem& problem) { return problem.state == L"TASK_FAILED"; }))
        addProblem({0, L"", L"", L"", L"文件处理未能完成，请查看原始日志。", L"TASK_FAILED", L""});
    // 保留逐式问题，任务收尾错误不能覆盖最早的失败原因。
    for (const auto& reason : failures) {
        if (!error.empty())
            error += L"\r\n\r\n";
        error += reason;
    }
    if (rejected) {
        if (!error.empty())
            error += L"\r\n";
        error += std::to_wstring(rejected) + L" 项不满足识别条件，原文保留。";
    }
    if (cancelled && error.empty())
        error = L"用户已停止当前批次，当前文档未交付转换结果。";
    return cancelled;
}
