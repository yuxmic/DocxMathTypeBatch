// 按阶段执行正文任务，只有无法恢复的单式错误才从原件重建工作副本。
#include "conversion/formula_cache.h"

namespace {
// 控制台信号属于进程边界；正文策略和结果均为任务内状态。
volatile LONG stopRequested{};
BOOL WINAPI requestStop(DWORD event) {
    if (event != CTRL_C_EVENT && event != CTRL_BREAK_EVENT)
        return FALSE;
    InterlockedExchange(&stopRequested, 1);
    return TRUE;
}

// 直接运行的开发入口才安装信号处理器。单式异常退出时一起撤销，避免重试重复注册。
struct ConsoleStopHandler {
    bool installed;
    explicit ConsoleStopHandler(bool enabled) : installed(enabled) {
        if (installed)
            require(SetConsoleCtrlHandler(requestStop, TRUE) != 0, "Install safe stop handler");
    }
    ~ConsoleStopHandler() {
        if (installed && !SetConsoleCtrlHandler(requestStop, FALSE))
            std::puts("REMOVE_STOP_HANDLER_FAILED");
    }
};
} // namespace

bool BodyConversion::isStopping() const {
    if (!options.stopFile.empty() && GetFileAttributesW(options.stopFile.c_str()) != INVALID_FILE_ATTRIBUTES)
        InterlockedExchange(&stopRequested, 1);
    return taskCancelled() || InterlockedCompareExchange(&stopRequested, 0, 0) != 0;
}

void BodyConversion::requestTestStop() {
    InterlockedExchange(&stopRequested, 1);
    if (taskShared)
        InterlockedExchange(&taskShared->cancelRequested, 1);
}

void BodyConversion::runAttempt(BodyResult& result) {
    result.issues = recoveryIssues;
    result.warnings.clear();
    numbers.reset();
    batchSavedNative = false;
    scanOptions.saved = false;

    FormulaCache cache(job, options, result.outcomes);
    cache.total = scanBody(job.word.document.Get(), job.input, job.regions, result, cache.reverseAssets);
    auto snapshot = captureStructure(result.scan);
    cache.prepare(result.scan, timings);
    if (!options.scan.fast)
        snapshot.captureText(job.word.document.Get(), result.scan, scanOptions.progress);

    {
        ConsoleStopHandler handler(!scanOptions.progress && !taskShared);
        executeFormulas(result, snapshot, cache);
    }
    require(!isStopping(), "TASK_CANCELLED");
    if (scanOptions.progress)
        std::puts("UI_PHASE FINALIZING_FORMULAS");
    if (!options.scan.fast)
        snapshot.retainUnconvertedMath(result);
    const bool ordinalsBound = applyNumbering(result, snapshot);
    std::wstring expected;
    if (!options.scan.fast) {
        if (scanOptions.progress)
            std::puts("UI_PHASE VERIFY_BODY");
        expected = snapshot.expectedText(result);
        verifyBeforeSave(result, snapshot, expected, ordinalsBound);
        if (cache.total && scanOptions.progress)
            std::puts("UI_PHASE VERIFY_PREFERENCES");
        cache.verifyDefaults();
    }
    finishBody(result, snapshot, expected);
}

BodyResult BodyConversion::run() {
    BodyResult result;
    result.experimental.options = job.regions;
    result.experimental.enabled = job.regions.enabled();
    if (options.scan.fast)
        std::puts("UI_VALIDATION_SKIPPED EXPERIMENTAL_FAST");
    for (;;) {
        try {
            runAttempt(result);
            break;
        } catch (const BodyRangeError& error) {
            recoverBody(error);
        }
    }
    result.numbering = numbers.summary;
    result.savedNative = batchSavedNative;
    return result;
}

BodyResult convertBody(WordSession& word,
                       MathTypeApi& api,
                       const std::wstring& input,
                       const std::wstring& candidate,
                       const std::wstring& style,
                       const PackageState& originalPackage,
                       const BodyOptions& options,
                       const ExperimentalOptions& experimentalOptions,
                       const std::wstring& sizePreferencePath,
                       bool& sizePreferenceOwned,
                       bool& previewOwned,
                       ConversionTimings& timings) {
    InterlockedExchange(&stopRequested, 0);
    const BodyJob job{word,
                      api,
                      input,
                      candidate,
                      style,
                      originalPackage,
                      experimentalOptions,
                      sizePreferencePath,
                      sizePreferenceOwned,
                      previewOwned};
    return BodyConversion(job, options, timings).run();
}
