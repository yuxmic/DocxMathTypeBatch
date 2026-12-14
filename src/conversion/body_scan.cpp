// 用本次 Word 扫描确认精确选择的范围，恢复重试时沿用原稿位置。
#include "conversion/body_session.h"

namespace {
void validateTargets(const ScanResult& scan, const BodyOptions& options) {
    // 用当前扫描的真实范围、类型及原文确认选择，再允许转换。
    size_t matched{};
    for (const auto& item : scan.items) {
        const auto found = options.targets.find(item.span.start);
        if (found == options.targets.end())
            continue;
        const auto& target = found->second;
        require(item.ready && item.span.end == target.end && wireHex(utf8(item.delimiter)) == target.delimiterHex &&
                    wireHex(utf8(item.source)) == target.sourceHex,
                "TARGET_SELECTION_MISMATCH");
        ++matched;
    }
    require(matched && matched == options.targets.size(), "TARGET_SELECTION_MISMATCH");
}
} // namespace

size_t BodyConversion::scanBody(IDispatch* document,
                                const std::wstring& input,
                                const ExperimentalOptions& experimentalOptions,
                                BodyResult& result,
                                std::map<long, NativeAsset>& reverseAssets) {
    auto& scan = result.scan;
    const bool guiWorker = scanOptions.progress, reverse = options.reverse;
    const bool exact = options.scan.exactTargets;
    const auto selected = [&](const ScanItem& item) { return selectedBodyItem(options, item); };
    std::puts("UI_PHASE SCANNING");
    const bool includeExisting = !exact && (!options.scan.fast || options.addRightNumbers);
    scan = reverse
               ? scanReverseDocumentWithAssets(document, scanOptions, options.scan.fast ? &reverseAssets : nullptr)
               : scanDocumentText(document, true, !options.scan.fast, includeExisting, true, scanOptions, nullptr,
                                  !options.scan.fast);
    // 两种模式均复用扫描状态拒绝不可编辑输入，不再单独读取修订属性。
    require(!scan.tracksChanges, "Disable revision tracking in source before batch conversion");
    require(!scan.protectedDocument, "Protected document cannot be converted");
    if (exact)
        validateTargets(scan, options);
    if (options.addRightNumbers)
        numbers.includeReferences(document, scan);
    const size_t total = static_cast<size_t>(std::count_if(
        scan.items.begin(), scan.items.end(), [&](const ScanItem& item) { return selected(item) && item.ready; }));
    for (auto& item : scan.items)
        if (item.position.sourceStart < 0)
            item.position.sourceStart = item.span.start;
    if (!positionsCaptured) {
        ScopedConversionTiming timing(timings, ConversionMetric::SourceLocations);
        std::puts("UI_PHASE SOURCE_LOCATIONS");
        bool paginated = false;
        if (!options.scan.fast && (!scan.items.empty() || experimentalOptions.enabled())) {
            require(!isStopping(), "TASK_CANCELLED");
            try {
                if (guiWorker)
                    std::puts("UI_PHASE PAGINATING_SOURCE");
                invoke(document, L"Repaginate", DISPATCH_METHOD);
                paginated = true;
            } catch (const std::exception& error) {
                require(!isStopping() && std::string(error.what()) != "TASK_CANCELLED", "TASK_CANCELLED");
                std::printf("SOURCE_PAGINATION_UNAVAILABLE %s\n", error.what());
            }
        }
        StageProgress positionProgress("SOURCE_POSITIONS", scan.items.size(), guiWorker);
        // 快速模式保留原文段号与坐标，不逐式查询仅供诊断使用的页码。
        for (auto& item : scan.items) {
            require(!isStopping(), "TASK_CANCELLED");
            if (selected(item)) {
                if (options.scan.fast)
                    item.position = {item.position.sourceStart, 0,
                                     (item.paragraph > 0
                                          ? L"原文第 " + std::to_wstring(item.paragraph) + L" 段"
                                          : L"原文字符位置 " + std::to_wstring(item.position.sourceStart)) +
                                         L" · 正文"};
                else
                    item.position = originalSourcePosition(document, item.position.sourceStart, L"正文", paginated);
            }
            originalPositions.push_back(item.position);
            positionProgress.advance();
        }
        result.experimentalSourceLocations = captureExperimentalSourceLocations(
            document, input, experimentalOptions, reverse, scanOptions, paginated);
        positionsCaptured = true;
    } else {
        // 重建复用首次页码。但有表格时仍需分页，否则相邻表的数量可能随编辑改变。
        if (!options.scan.fast && integer(get(document, L"Tables").Get(), L"Count") > 0)
            invoke(document, L"Repaginate", DISPATCH_METHOD);
        for (size_t i = 0; i < scan.items.size(); ++i) {
            auto& item = scan.items[i];
            if (scan.items.size() == originalPositions.size() &&
                item.position.sourceStart == originalPositions[i].sourceStart)
                item.position = originalPositions[i];
            else
                item.position.location = L"原文页码未知 · 正文";
        }
    }
    if (guiWorker) {
        if (exact) {
            const auto inlines = std::count_if(scan.items.begin(), scan.items.end(), [&](const ScanItem& item) {
                return selected(item) && !item.display;
            });
            std::printf("UI_SCAN_COUNTS %ld %zu %td 0\n", scan.existingMathType, total, inlines);
        } else
            emitGuiScan(scan);
    }
    // 识别拒绝项在初始化接口前发送，后续整份任务失败时也能显示逐式中文原因。
    if (guiWorker)
        for (size_t index = 0; index < scan.items.size(); ++index) {
            const auto& item = scan.items[index];
            if (selected(item) && !item.ready && !item.existingDisplay && !item.existingReference)
                std::printf("UI_ITEM_REJECTED %zu %ld %ld %ld %s %s %s\n", index + 1, item.paragraph,
                            item.span.start, item.span.end, diagnosticExcerpt(item.source).c_str(),
                            wireHex(utf8(item.reason)).c_str(), wireHex(utf8(item.position.location)).c_str());
        }
    return total;
}
