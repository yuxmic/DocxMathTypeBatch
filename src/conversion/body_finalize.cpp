// 保存、反向编号清理和额外区域调度。快速模式复用可写副本，标准模式在核验后单独打开。
#include "conversion/body_session.h"

// 标准模式在保存前核对正文，文件落盘后再做一次完整核验。
void BodyConversion::verifyBeforeSave(BodyResult& result,
                                      const BodySnapshot& snapshot,
                                      const std::wstring& expectedBody,
                                      bool ordinalsBound) {
    const auto& scan = result.scan;
    auto& outcomes = result.outcomes;
    auto& word = job.word;
    const auto& tables = snapshot.tables;
    const auto& fields = snapshot.fields;
    const auto& maths = snapshot.maths;
    std::puts("UI_PHASE VERIFYING");
    if (options.selfTest) {
        if (options.reverse)
            validateReverse(word.document.Get(), scan, outcomes, expectedBody, tables, fields, maths);
        else
            validateDocument(job.api, word.document.Get(), scan, outcomes, expectedBody, tables, fields, maths,
                             false);
    } else {
        // 单条转换已核对内容与恢复；完整重扫只在保存重开后执行一次。
        validateBeforeSave(word.document.Get(), scan, outcomes, expectedBody, tables, fields, maths);
        if (!options.reverse && !ordinalsBound) {
            std::puts("TIMING_STAGE BIND_OBJECTS");
            bindShapeOrdinals(word.document.Get(), outcomes);
        }
    }
}

bool BodyConversion::cleanExport(const ExportedFormulas& exported, BodyResult& result) {
    const auto cleaned = removeExportedNumbers(job.candidate, exported);
    numbers.summary.removed = cleaned.changed;
    numbers.summary.referencesFrozen = cleaned.references;
    if (cleaned.references)
        for (auto& region : result.experimentalSourceLocations)
            region.numberingRemoved = true;
    return cleaned.changed != 0;
}

void BodyConversion::reopenReadOnly(const BodySnapshot& snapshot) {
    auto& word = job.word;
    auto documents = get(word.application.Get(), L"Documents");
    const auto& tables = snapshot.tables;
    std::puts("UI_PHASE REOPENING");
    word.document = asObject(invoke(documents.Get(), L"Open", DISPATCH_METHOD,
                                    {job.candidate.c_str(), false, true, false, Value(), Value(), false, Value(),
                                     Value(), Value(), Value(), false}));
    require(boolProperty(word.document.Get(), L"ReadOnly"), "Verification opens candidate read-only");
    // 相邻、不同样式的两张表在 Word 分页前可能共用一个表格句柄。
    // 按原稿的分页状态重读，后续仍逐格验证数量、行号和列号。
    if (!tables.empty() && integer(get(word.document.Get(), L"Tables").Get(), L"Count") != tables.front())
        invoke(word.document.Get(), L"Repaginate", DISPATCH_METHOD);
}

void BodyConversion::validateReopened(BodyResult& result,
                                      const BodySnapshot& snapshot,
                                      const std::wstring& expectedBody,
                                      const ExportedFormulas& exported) {
    const auto& scan = result.scan;
    auto& outcomes = result.outcomes;
    auto& word = job.word;
    const auto& tables = snapshot.tables;
    const auto& fields = snapshot.fields;
    const auto& maths = snapshot.maths;
    reopenReadOnly(snapshot);
    scanOptions.saved = true;
    std::puts("UI_PHASE RESCANNING");
    if (options.reverse)
        validateReverse(word.document.Get(), scan, outcomes, expectedBody, tables, fields, maths);
    else
        validateDocument(job.api, word.document.Get(), scan, outcomes, expectedBody, tables, fields, maths, true,
                         options.selfTest, &result.warnings);
    if (!exported.empty()) {
        // 先按原文核对导出，再只清理成功项，最后按新位置复核公式及其余对象。
        invoke(word.document.Get(), L"Close", DISPATCH_METHOD, {0L});
        word.document.Reset();
        const bool cleaned = cleanExport(exported, result);
        if (cleaned || options.selfTest || job.regions.enabled())
            reopenReadOnly(snapshot);
        if (cleaned) {
            require(tableStructure(word.document.Get(), scanOptions.progress) == tables &&
                        nativeMathSnapshot(word.document.Get(), timings, false, scanOptions.progress) == maths,
                    "Export cleanup preserves tables and OMML");
            bindReverseOutputs(word.document.Get(), scan, outcomes, true);
        }
    }
    if (options.selfTest) {
        const auto pdf = job.candidate + L".pdf";
        if (taskShared) {
            TaskHandle preview(CreateFileW(pdf.c_str(), GENERIC_WRITE,
                                           FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE, nullptr,
                                           CREATE_NEW, FILE_ATTRIBUTE_NORMAL, nullptr));
            require(preview.value != INVALID_HANDLE_VALUE, "Reserve test preview");
            job.previewOwned = true;
            taskTrackFile(pdf, preview.value, false);
        }
        if (scanOptions.progress)
            std::puts("UI_PHASE EXPORTING_PREVIEW");
        invoke(word.document.Get(), L"ExportAsFixedFormat", DISPATCH_METHOD, {pdf.c_str(), 17L});
    }
}

void BodyConversion::shutdownWord() {
    auto& word = job.word;
    auto& api = job.api;
    std::puts("UI_PHASE EXITING_WORD");
    word.shutdown();
    if (taskShared)
        InterlockedExchange(&taskShared->mathReady, 0);
    if (api.initialized) {
        std::puts("UI_PHASE TERMINATING_MATHTYPE");
        require(api.term() == 0, "Terminate MathType API");
        api.initialized = false;
    }
}

void BodyConversion::convertRegions(BodyResult& result) {
    const bool fast = options.scan.fast;
    // 标准模式沿用已核验的正文包。快速模式用输入包读取页眉，避免与当前 Word 实例的文件锁冲突。
    result.experimental = convertExperimental(
        job.word, job.api, fast ? job.input : job.candidate, job.regions, options.reverse, job.style == L"dollar",
        result.scan.items.size() + 1, fast ? job.originalPackage : result.package, options.selfTest, options.scan,
        timings, result.experimentalSourceLocations, options.formulaTabs);
    if (fast)
        return;
    const auto& experimental = result.experimental;
    // 表格前后的正文片段已核验不变；使用各表格的累计位移，不把多个累计值相加。
    for (auto& outcome : result.outcomes) {
        const auto after = std::upper_bound(
            experimental.bodyPositionShifts.begin(), experimental.bodyPositionShifts.end(), outcome.finalSpan.start,
            [](long position, const BodyPositionShift& shift) { return position < shift.boundary; });
        if (after != experimental.bodyPositionShifts.begin()) {
            const long offset = (after - 1)->offset;
            outcome.finalSpan.start += offset;
            outcome.finalSpan.end += offset;
        }
    }
}

void BodyConversion::finishRegions(BodyResult& result) {
    auto& word = job.word;
    std::puts("UI_PHASE CLOSING");
    // 实验项启用时先在已核验的只读正文副本上判断是否真的存在实验目标；没有就不再打开第二个 Word 文档。
    if (job.regions.enabled()) {
        std::puts("UI_EXPERIMENTAL_PHASE PREPARING");
        bool present = true;
        try {
            present = experimentalTargetsPresent(word.document.Get(), job.candidate, job.regions, options.reverse,
                                                 scanOptions);
        } catch (const std::exception& error) {
            std::printf("EXPERIMENTAL_PRESENCE_FALLBACK %s\n", error.what());
        }
        if (!present) {
            result.experimentalSkip = L"NO_TARGETS";
            std::puts("EXPERIMENTAL_NO_TARGETS");
            std::puts("UI_EXPERIMENTAL_SKIPPED NO_TARGETS");
        }
    }
    if (job.regions.enabled() && result.experimentalSkip.empty()) {
        invoke(word.document.Get(), L"Close", DISPATCH_METHOD, {0L});
        word.document.Reset();
    } else {
        if (job.regions.enabled())
            result.experimental.skipped = result.experimentalSkip;
        shutdownWord();
    }
    validateSavedPackage(job.candidate, job.originalPackage, result);
    if (job.regions.enabled() && result.experimentalSkip.empty()) {
        convertRegions(result);
        shutdownWord();
    }
}

void BodyConversion::finishBody(BodyResult& result, const BodySnapshot& snapshot, const std::wstring& expected) {
    auto& word = job.word;
    if (options.scan.fast && job.regions.enabled()) {
        std::puts("UI_EXPERIMENTAL_PHASE PREPARING");
        convertRegions(result);
    }
    std::puts("UI_PHASE SAVING");
    taskTestBoundary(L"BEFORE_SAVE");
    invoke(word.document.Get(), L"Save", DISPATCH_METHOD);
    if (!options.scan.fast)
        numbers.freeze();
    else
        numbers.tracked.clear();
    std::puts("UI_PHASE CLOSING_WORK_COPY");
    invoke(word.document.Get(), L"Close", DISPATCH_METHOD, {0L});
    word.document.Reset();
    if (options.formulaTabs)
        restoreSavedOmmlTabs(job.candidate);
    taskTestBoundary(L"SAVED_DOCUMENT");
    ExportedFormulas exported;
    if (options.reverse && !options.keepRightNumbers && options.scan.scope != EquationScope::Inline) {
        for (const auto& outcome : result.outcomes)
            if (outcome.status == L"SUCCEEDED")
                ++exported[outcome.outputText];
    }
    if (!options.scan.fast) {
        validateReopened(result, snapshot, expected, exported);
        finishRegions(result);
        return;
    }
    // 编号清理会改变域坐标，快速模式不重扫，不提供过期的最终位置。
    if (!exported.empty() && cleanExport(exported, result))
        for (auto& outcome : result.outcomes)
            outcome.finalSpan = {-1, -1};
    shutdownWord();
    if (taskShared && !options.legacyOutput)
        InterlockedExchange(&taskShared->wordQuitComplete, 1);
}
