// 编号和正文引用共同使用一份检查点。编号失败时恢复已完成转换的文档及对应的对象坐标。
#include "conversion/body_session.h"

bool BodyConversion::applyNumbering(BodyResult& result, const BodySnapshot& snapshot) {
    std::puts("TIMING_STAGE NUMBERING");
    if (!options.addRightNumbers)
        return false;
    const auto& scan = result.scan;
    auto& outcomes = result.outcomes;
    bool hasNumberingTargets = false;
    for (size_t i = 0; i < outcomes.size(); ++i)
        if (scan.items[i].display && displayOutcome(outcomes[i])) {
            hasNumberingTargets = true;
            break;
        }
    if (!hasNumberingTargets)
        return false;
    auto& word = job.word;
    const auto& candidate = job.candidate;
    const bool guiWorker = scanOptions.progress;
    if (guiWorker)
        std::puts("UI_PHASE NUMBER_PREPARING");
    // 编号和引用作为一个整体回退，快速模式也保留已成功转换的公式。
    const auto bodyBefore = options.scan.fast ? std::wstring() : snapshot.expectedText(result);
    if (!options.scan.fast) {
        std::puts("UI_PHASE VERIFYING");
        validateBeforeSave(word.document.Get(), scan, outcomes, bodyBefore, snapshot.tables, snapshot.fields,
                           snapshot.maths);
        bindShapeOrdinals(word.document.Get(), outcomes);
    }
    std::puts("UI_PHASE NUMBER_CHECKPOINT");
    invoke(word.document.Get(), L"Save", DISPATCH_METHOD);
    ConversionCheckpoint checkpoint(candidate, L".numbering-checkpoint");
    const auto beforeNumbering = outcomes;
    auto numbersBefore = numbers;
    numbersBefore.freeze();
    try {
        numbers.apply(word.document.Get(), scan, outcomes, !options.scan.fast);
    } catch (const std::exception& error) {
        require(!isStopping(), "TASK_CANCELLED");
        if (guiWorker)
            std::puts("UI_PHASE NUMBER_RECOVERING");
        numbers.tracked.clear();
        invoke(word.document.Get(), L"Close", DISPATCH_METHOD, {0L});
        word.document.Reset();
        checkpoint.restore(candidate);
        if (options.formulaTabs)
            restoreSavedOmmlTabs(candidate);
        outcomes = beforeNumbering;
        numbers = numbersBefore;
        numbers.summary = {};
        auto documents = get(word.application.Get(), L"Documents");
        word.document = asObject(invoke(documents.Get(), L"Open", DISPATCH_METHOD,
                                        {candidate.c_str(), false, false, false, Value(), Value(), false, Value(),
                                         Value(), Value(), Value(), false}));
        if (!options.scan.fast) {
            scanOptions.saved = true;
            validateDocument(job.api, word.document.Get(), scan, outcomes, bodyBefore, snapshot.tables,
                             snapshot.fields, snapshot.maths, true, false);
            scanOptions.saved = false;
        }
        const std::string reason = error.what();
        result.issues.push_back({L"numbering",
                                 L"正文编号及交叉引用",
                                 L"NUMBERING",
                                 std::wstring(reason.begin(), reason.end()),
                                 {-1, 0, L"正文编号及交叉引用（涉及多个位置）"}});
        emitProcessingIssue(result.issues.back());
        std::puts("NUMBERING_CHECKPOINT_RESTORED");
    }
    // 只有标准模式在编号前已绑定对象序号。
    return !options.scan.fast;
}
