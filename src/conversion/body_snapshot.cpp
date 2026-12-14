// 捕获正文段落之间的不变文本、表格和域。快照只在本轮扫描的坐标下有效。
#include "conversion/body_session.h"

BodySnapshot BodyConversion::captureStructure(ScanResult& scan) {
    BodySnapshot saved;
    const bool guiWorker = scanOptions.progress;
    auto* document = job.word.document.Get();
    if (!options.scan.fast)
        std::puts("UI_PHASE SNAPSHOT_STRUCTURE");
    if (options.addRightNumbers && !options.scan.fast)
        for (const auto& item : scan.items)
            if (item.existingDisplay || item.existingReference)
                numbers.remember(document, item.span);
    if (!options.scan.fast)
        saved.tables = tableStructure(document, guiWorker);
    // 只读初扫已取得 Type/Code/Result 句柄；结果仍在分页及定位之后冻结，随即释放句柄。
    for (auto& field : scan.fieldSnapshots)
        if (field.pendingResult) {
            field.result = text(field.pendingResult.Get(), L"Text");
            field.pendingResult.Reset();
        }
    if (!options.scan.fast)
        saved.fields = numbers.fields(document, scan.fieldSnapshots.size() == static_cast<size_t>(scan.fields)
                                                    ? &scan.fieldSnapshots
                                                    : nullptr);
    if (!options.scan.fast && (options.reverse || scan.bodyOmml))
        saved.maths = nativeMathSnapshot(document, timings, !options.reverse, guiWorker);
    return saved;
}

void BodySnapshot::captureText(IDispatch* document, const ScanResult& scan, bool progress) {
    // 正文按目标之间的不变片段只读取一次，独立构造预期结果，避免逐式读取全文。
    long previousEnd{};
    std::wstring originalBody;
    std::puts("UI_PHASE SNAPSHOT_BODY");
    StageProgress bodyProgress("BODY_SNAPSHOT", scan.items.size() + 1, progress);
    for (const auto& item : scan.items) {
        gaps.push_back(text(docRange(document, previousEnd, item.span.start).Get(), L"Text"));
        previousEnd = item.span.end;
        bodyProgress.advance();
    }
    const long contentEnd = integer(get(document, L"Content").Get(), L"End");
    // 末段公式覆盖到正文末尾时，没有尾片段；Word 不接受在排他末端创建折叠 Range。
    gaps.push_back(previousEnd == contentEnd ? std::wstring()
                                             : text(docRange(document, previousEnd, contentEnd).Get(), L"Text"));
    bodyProgress.advance();
    if (progress)
        std::puts("UI_PHASE VERIFY_BODY");
    for (size_t i = 0; i < scan.items.size(); ++i)
        originalBody += gaps[i] + scan.items[i].source;
    originalBody += gaps.back();
    require(originalBody == text(get(document, L"Content").Get(), L"Text"),
            "Independent body snapshot uses exact Word text ranges");
    if (std::any_of(scan.items.begin(), scan.items.end(),
                    [](const ScanItem& item) { return item.existingDisplay; })) {
        std::puts("UI_PHASE SNAPSHOT_OBJECTS");
        existingAssets = bodyNativeAssets(document);
    }
}

std::wstring BodySnapshot::expectedText(const BodyResult& result) const {
    const auto& scan = result.scan;
    const auto& outcomes = result.outcomes;
    std::wstring body;
    for (size_t i = 0; i < scan.items.size(); ++i)
        body += gaps[i] + (changedOutcome(outcomes[i]) ? outcomes[i].outputText : scan.items[i].source);
    return body + gaps.back();
}

void BodySnapshot::retainUnconvertedMath(const BodyResult& result) {
    const auto& scan = result.scan;
    const auto& outcomes = result.outcomes;
    // 成功的正文 OMML 从保留清单移除，其余公式仍逐式核对内容和顺序。
    if (scan.bodyOmml)
        for (size_t i = scan.items.size(); i-- > 0;)
            if (scan.items[i].ommlOrdinal && outcomes[i].status == L"SUCCEEDED")
                maths.erase(maths.begin() + scan.items[i].ommlOrdinal - 1);
}
