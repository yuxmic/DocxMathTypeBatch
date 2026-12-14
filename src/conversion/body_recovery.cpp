// 只有标准模式无法确认单式恢复时才重建副本。跳过项以原始范围和原文标识。
#include "conversion/body_session.h"

bool BodyConversion::preserveSkippedItem(const ScanItem& item,
                                         ItemOutcome& outcome,
                                         const BodySnapshot& snapshot) const {
    if (std::none_of(skippedBody.begin(), skippedBody.end(), [&](const ScanItem& skipped) {
            return skipped.span.start == item.span.start && skipped.span.end == item.span.end &&
                   skipped.source == item.source;
        }))
        return false;
    outcome.reason = L"BODY_RANGE_SKIPPED";
    if (item.existingDisplay) {
        auto shape = collectionItem(
            get(docRange(job.word.document.Get(), item.span.start, item.span.end).Get(), L"InlineShapes").Get(), 1);
        auto range = get(shape.Get(), L"Range");
        outcome.finalSpan = bounds(range.Get());
        outcome.native = snapshot.existingAssets.empty()
                             ? nativePayload(rangeNativeAsset(range.Get()).equation)
                             : snapshot.existingAssets.at(static_cast<size_t>(item.existingNativeOrdinal - 1));
        outcome.status = L"EXISTING_PRESERVED";
    }
    return true;
}

void BodyConversion::recoverBody(const BodyRangeError& error) {
    require(!isStopping(), "TASK_CANCELLED");
    const auto& item = error.item;
    require(std::none_of(skippedBody.begin(), skippedBody.end(),
                         [&](const ScanItem& prior) {
                             return prior.span.start == item.span.start && prior.source == item.source;
                         }),
            "Failed body range is not retried");
    skippedBody.push_back(item);
    const std::string message = error.what();
    recoveryIssues.push_back({L"body:" + std::to_wstring(item.span.start), L"正文公式", L"RECOVERY",
                              std::wstring(message.begin(), message.end()), item.position, item.source});
    emitProcessingIssue(recoveryIssues.back());
    if (scanOptions.progress)
        std::puts("UI_PHASE BODY_RECOVERING");
    numbers.reset();
    auto& word = job.word;
    const auto& candidate = job.candidate;
    auto documents = get(word.application.Get(), L"Documents");
    if (word.document) {
        invoke(word.document.Get(), L"Close", DISPATCH_METHOD, {0L});
        word.document.Reset();
    }
    require(CopyFileW(job.input.c_str(), candidate.c_str(), FALSE) != 0, "Restore owned body working copy");
    setDocxLinkUpdates(candidate);
    taskTestBoundary(L"BODY_COPY_REBUILT");
    word.document = asObject(invoke(documents.Get(), L"Open", DISPATCH_METHOD,
                                    {candidate.c_str(), false, false, false, Value(), Value(), false, Value(),
                                     Value(), Value(), Value(), false}));
    std::puts("BODY_CHECKPOINT_RESTORED");
    std::puts("UI_BODY_RESET");
    for (const auto& issue : recoveryIssues)
        emitProcessingIssue(issue);
}
