// 正文从后往前处理。样式准备失败时保留原式，实际替换后统一调整后方坐标。
#include "conversion/formula_cache.h"

void BodyConversion::executeItem(BodyResult& result,
                                 size_t index,
                                 const BodySnapshot& snapshot,
                                 FormulaCache& cache,
                                 DisplayLayout& displayLayout) {
    const auto& item = result.scan.items[index];
    auto& outcomes = result.outcomes;
    auto& word = job.word;
    auto& api = job.api;
    long beforeEnd{}, resultingEnd{-1};
    try {
        beforeEnd = integer(get(word.document.Get(), L"Content").Get(), L"End");
        if (item.existingDisplay) {
            outcomes[index] =
                formatExistingDisplay(word, item, displayLayout, snapshot.existingAssets, beforeEnd, resultingEnd);
            if (outcomes[index].status == L"EXISTING_PRESERVED") {
                result.issues.push_back({L"body:" + std::to_wstring(index + 1), L"正文排版", L"FORMATTING",
                                         outcomes[index].reason, item.position, item.source});
                emitProcessingIssue(result.issues.back());
            }
        } else if (options.reverse) {
            const auto expectedText = [&] { return snapshot.expectedText(result); };
            outcomes[index] =
                reverseOne(api, word, item, job.style == L"dollar", options.selfTest, options.abortTest,
                           expectedText, cache.reverseAssets, beforeEnd, resultingEnd);
        } else {
            const FormulaCache::Style* style{};
            try {
                style = &cache.styleFor(item);
            } catch (const std::exception& error) {
                outcomes[index] = failedPreserved(item, error);
            }
            if (style) {
                const auto input = cache.inputFor(result.scan, item);
                outcomes[index] =
                    convertOne(api, word, item, style->native, displayLayout, cache.stylesheet, options.selfTest,
                               options.abortTest, beforeEnd, resultingEnd, style->blank.range.Get(), style->points,
                               index, cache.finished, input.source, input.package);
            }
        }
    } catch (const std::exception& error) {
        if (options.abortTest)
            throw;
        require(!isStopping(), "TASK_CANCELLED");
        if (options.scan.fast) {
            const std::string message = error.what();
            outcomes[index] = {item.span, L"FAILED_UNVERIFIED", std::wstring(message.begin(), message.end())};
        } else {
            cache.verifyDefaults();
            throw BodyRangeError(item, error);
        }
    }
    if (!displayOutcome(outcomes[index])) {
        // 失败恢复可能重建 Word 对象，后续只引用重新转换成功的来源。
        cache.finished.sources.clear();
        outcomes[index].replacementSpan = outcomes[index].finalSpan;
    }
    // 只复用单式成功后的真实末端；失败和恢复路径仍读取当前文档，避免沿用失败前坐标。
    const long delta =
        (resultingEnd >= 0 ? resultingEnd : integer(get(word.document.Get(), L"Content").Get(), L"End")) -
        beforeEnd;
    // 前面的替换只移动已经处理过的后方坐标；当前及更前方目标仍使用刚重扫的原位置。
    shiftFollowingOutcomes(outcomes, index, delta);
}

void BodyConversion::executeFormulas(BodyResult& result, const BodySnapshot& snapshot, FormulaCache& cache) {
    const auto& scan = result.scan;
    auto& outcomes = result.outcomes;
    const bool guiWorker = scanOptions.progress;
    const auto selected = [&](const ScanItem& item) { return selectedBodyItem(options, item); };
    outcomes.clear();
    for (const auto& item : scan.items) {
        const auto status = !selected(item)          ? L"SKIPPED_BY_SELECTION"
                            : item.ready             ? L"NOT_ATTEMPTED"
                            : item.existingDisplay   ? L"EXISTING_PENDING"
                            : item.existingReference ? L"REFERENCE_PRESERVED"
                                                     : L"REJECTED_PRESERVED";
        outcomes.push_back({item.span, status, item.reason, {}, 0});
        outcomes.back().replacementSpan = item.span;
    }
    const bool existingDisplays = std::any_of(scan.items.begin(), scan.items.end(),
                                              [](const ScanItem& item) { return item.existingDisplay; });
    DisplayLayout displayLayout{job.word.document.Get(), job.originalPackage.displayStyle, options.addRightNumbers,
                                options.numbering};
    size_t completed{};
    std::puts("UI_PHASE CONVERTING");
    // 新旧公式共用处理进度；原转换计数继续用于结果和日志。
    const auto processTotal =
        static_cast<size_t>(std::count_if(scan.items.begin(), scan.items.end(), [&](const ScanItem& item) {
            return selected(item) && (item.ready || item.existingDisplay);
        }));
    StageProgress processProgress("PROCESS_FORMULAS", processTotal, guiWorker && existingDisplays);
    for (size_t index = scan.items.size(); index-- > 0;) {
        const auto& item = scan.items[index];
        if (!selected(item) || item.existingReference)
            continue;
        if (preserveSkippedItem(item, outcomes[index], snapshot)) {
            if (item.ready || item.existingDisplay)
                processProgress.advance();
            continue;
        }
        if (!item.ready && !item.existingDisplay) {
            std::printf("ITEM_REJECTED ID=%zu PARAGRAPH=%ld START=%ld END=%ld REASON=%s\n", index + 1,
                        item.paragraph, item.span.start, item.span.end, utf8(item.reason).c_str());
            continue;
        }
        require(!isStopping(), "TASK_CANCELLED");
        std::printf("ITEM_BEGIN ID=%zu PARAGRAPH=%ld START=%ld END=%ld TYPE=%s\n", index + 1, item.paragraph,
                    item.span.start, item.span.end, item.display ? "DISPLAY" : "INLINE");
        if (guiWorker)
            std::printf("UI_ITEM_BEGIN %zu %ld %ld %ld %s %s\n", index + 1, item.paragraph, item.span.start,
                        item.span.end, diagnosticExcerpt(item.source).c_str(),
                        wireHex(utf8(item.position.location)).c_str());
        executeItem(result, index, snapshot, cache, displayLayout);
        if (item.existingDisplay) {
            if (guiWorker)
                std::puts("UI_ITEM_END");
            processProgress.advance();
            continue;
        }
        const auto itemState = outcomes[index].status == L"SUCCEEDED"           ? "SUCCEEDED"
                               : outcomes[index].status == L"FAILED_UNVERIFIED" ? "FAILED_UNVERIFIED"
                                                                                : "FAILED_PRESERVED";
        std::printf("CONVERT_PROGRESS %zu/%zu ID=%zu START=%ld STATUS=%s\n", ++completed, cache.total, index + 1,
                    item.span.start, itemState);
        std::printf("UI_ITEM_RESULT %zu %s %s\n", index + 1, itemState,
                    wireHex(utf8(outcomes[index].reason)).c_str());
        processProgress.advance();
        if (options.stopTest && completed == 3)
            requestTestStop();
    }
    if (!options.reverse)
        std::printf("BODY_FINISHED_CACHE_HITS=%zu\n", cache.finished.hits);
    cache.closeTemplates();
}
