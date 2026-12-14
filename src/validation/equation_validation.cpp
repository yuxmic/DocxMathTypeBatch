// 重新绑定对象和导出位置，核对成功公式、保留原式与排版。
#include "conversion/body_session.h"
void requireDisplayLayout(IDispatch* document, IDispatch* range) {
    auto paragraph = collectionItem(get(range, L"Paragraphs").Get(), 1);
    const auto para = bounds(get(paragraph.Get(), L"Range").Get()), shape = bounds(range);
    require(whitespaceOnly(text(docRange(document, para.start, shape.start).Get(), L"Text")) &&
                whitespaceOnly(text(docRange(document, shape.end, para.end).Get(), L"Text")),
            "Display equation is in its own paragraph");
}
void BodyConversion::bindReverseOutputs(IDispatch* document,
                                        const ScanResult& before,
                                        std::vector<ItemOutcome>& outcomes,
                                        bool numbersRemoved) {
    if (scanOptions.progress)
        std::puts("UI_PHASE RESCANNING");
    const auto after = scanReverseDocument(document, scanOptions);
    long removed{};
    for (size_t index = 0; index < outcomes.size(); ++index)
        removed += before.items[index].delimiter == L"MATH_TYPE" && outcomes[index].status == L"SUCCEEDED";
    require(
        after.items.size() == before.items.size() && after.inlineShapes == before.inlineShapes - removed &&
            after.existingMathType == before.existingMathType - removed && after.nativeMath == before.nativeMath &&
            (numbersRemoved || after.fields == before.fields - removed) && after.revisions == before.revisions &&
            after.controls == before.controls && after.noteReferences == before.noteReferences,
        "Reverse target/OLE/EMBED and excluded counts");
    // 保存重开可能改变域坐标，用同一反向重扫的有序清单重新绑定真实位置。
    StageProgress itemProgress("VERIFY_ITEMS", outcomes.size(), scanOptions.progress);
    for (size_t index = 0; index < outcomes.size(); ++index) {
        auto& outcome = outcomes[index];
        const auto& original = before.items[index];
        const auto& actual = after.items[index];
        require(actual.row == original.row && actual.column == original.column &&
                    actual.source == (outcome.status == L"SUCCEEDED" ? outcome.outputText : original.source),
                "Every reverse output/residual remains exact");
        if (outcome.status == L"SUCCEEDED")
            require(actual.delimiter != L"MATH_TYPE" && actual.display == original.display,
                    "Reverse output inline/display type");
        else
            require(actual.delimiter == original.delimiter && actual.reason == original.reason,
                    "Reverse rejected/failed boundary preserved");
        outcome.finalSpan = actual.span;
        itemProgress.advance();
    }
}
void BodyConversion::bindShapeOrdinals(IDispatch* document, std::vector<ItemOutcome>& outcomes) {
    auto shapes = get(get(document, L"Content").Get(), L"InlineShapes");
    std::map<std::pair<long, long>, long> ordinals;
    std::map<std::pair<long, long>, long> nativeOrdinals;
    long nativeOrdinal{};
    const long count = integer(shapes.Get(), L"Count");
    StageProgress objectProgress("BIND_OBJECTS", static_cast<size_t>(count), scanOptions.progress);
    const auto objects = enumerateCollection(shapes.Get(), count);
    // 一次记录对象位置，替代每条新公式遍历整份对象列表。
    for (long index = 1; index <= count; ++index) {
        const auto& shape = objects[static_cast<size_t>(index - 1)];
        const auto span = bounds(get(shape.Get(), L"Range").Get());
        ordinals.emplace(std::make_pair(span.start, span.end), index);
        const long type = integer(shape.Get(), L"Type");
        if ((type == 1 || type == 2) &&
            text(get(shape.Get(), L"OLEFormat").Get(), L"ClassType").find(L"Equation.DSMT") == 0)
            nativeOrdinals.emplace(std::make_pair(span.start, span.end), ++nativeOrdinal);
        objectProgress.advance();
    }
    for (auto& outcome : outcomes)
        if (nativeOutcome(outcome)) {
            const auto found = ordinals.find({outcome.finalSpan.start, outcome.finalSpan.end});
            require(found != ordinals.end(), "New OLE ordinal recorded before save");
            outcome.shapeOrdinal = found->second;
            outcome.nativeOrdinal = nativeOrdinals.at({outcome.finalSpan.start, outcome.finalSpan.end});
        }
}
void BodyConversion::validateDocument(MathTypeApi& api,
                                      IDispatch* document,
                                      const ScanResult& before,
                                      std::vector<ItemOutcome>& outcomes,
                                      const std::wstring& expectedBody,
                                      const std::vector<long>& tables,
                                      const std::vector<std::wstring>& fields,
                                      const std::vector<std::wstring>& maths,
                                      bool reopen,
                                      bool readback,
                                      std::vector<LayoutWarning>* layoutWarnings) {
    std::puts("TIMING_STAGE SAVED_STRUCTURE");
    if (scanOptions.progress)
        std::puts("UI_PHASE SAVED_STRUCTURE");
    require(text(get(document, L"Content").Get(), L"Text") == expectedBody,
            "Saved and reopened body equals verified conversion body");
    require(tableStructure(document, scanOptions.progress) == tables,
            "Table cells and row/column identities unchanged");
    std::puts("TIMING_STAGE SAVED_SCAN");
    if (scanOptions.progress)
        std::puts("UI_PHASE RESCANNING");
    const auto after = scanDocumentText(document, true, true, false, before.bodyOmml, scanOptions,
                                        scanOptions.saved ? &numbers.saved : nullptr);
    require(!options.scan.exactTargets || after.paragraphs == before.paragraphs,
            "Exact conversion preserves paragraph count");
    require(numbers.fields(document, &after.fieldSnapshots) == fields,
            "Existing non-embedded field code and results unchanged");
    const auto succeeded = std::count_if(outcomes.begin(), outcomes.end(),
                                         [](const ItemOutcome& item) { return item.status == L"SUCCEEDED"; });
    long removedMath{};
    for (size_t i = 0; i < outcomes.size(); ++i)
        removedMath += before.items[i].ommlOrdinal && outcomes[i].status == L"SUCCEEDED";
    require(after.inlineShapes == before.inlineShapes + succeeded &&
                after.existingMathType == before.existingMathType + succeeded &&
                after.nativeMath == before.nativeMath - removedMath &&
                after.fields == before.fields + succeeded + numbers.summary.addedFields &&
                after.revisions == before.revisions && after.controls == before.controls &&
                after.noteReferences == before.noteReferences,
            "Object and excluded boundary counts unchanged");
    if (before.bodyOmml)
        require(nativeMathSnapshot(document, timings, true, scanOptions.progress) == maths,
                "Saved unconverted OMML contents and order preserved");
    if (scanOptions.progress)
        std::puts("UI_PHASE VERIFY_COUNTS");
    auto shapes = get(get(document, L"Content").Get(), L"InlineShapes");
    std::puts("TIMING_STAGE SAVED_NATIVE");
    if (scanOptions.progress)
        std::puts("UI_PHASE SAVED_NATIVE");
    const auto checked = std::count_if(outcomes.begin(), outcomes.end(), nativeOutcome);
    const auto nativeAssets =
        reopen && !readback && checked > 0 ? bodyNativeAssets(document) : std::vector<std::vector<unsigned char>>();
    const bool batchNative =
        reopen && !readback && nativeAssets.size() == static_cast<size_t>(after.existingMathType);
    if (reopen && !readback)
        batchSavedNative = batchNative && checked > 0;
    if (!reopen)
        bindShapeOrdinals(document, outcomes);
    size_t remaining{};
    // 保存重开会规范化 EMBED 域代码，Word 坐标可变；先用重扫/对象顺序取得新快照。
    // 回读新对象也可能更新域代码长度，必须在全部范围核对之后再激活。
    std::puts("TIMING_STAGE SAVED_POSITIONS");
    std::puts("TIMING_STAGE SAVED_ITEMS");
    StageProgress itemProgress("VERIFY_ITEMS", outcomes.size(), scanOptions.progress);
    const auto savedShapes = enumerateCollection(shapes.Get(), after.inlineShapes);
    std::map<long, double> layoutWidths;
    for (size_t index = 0; index < outcomes.size(); ++index) {
        auto& outcome = outcomes[index];
        const auto& item = before.items[index];
        if (item.existingReference) {
            require(outcome.status == L"REFERENCE_UPDATED" || outcome.status == L"REFERENCE_PRESERVED",
                    "Planned number reference was updated or preserved");
            itemProgress.advance();
            continue;
        }
        if (!nativeOutcome(outcome)) {
            require(remaining < after.items.size() && after.items[remaining].source == item.source &&
                        after.items[remaining].reason == item.reason && after.items[remaining].row == item.row &&
                        after.items[remaining].column == item.column,
                    "Ordered residuals match original failed/rejected list");
            if (reopen)
                outcome.finalSpan = after.items[remaining].span;
            ++remaining;
            auto range = docRange(document, outcome.finalSpan.start, outcome.finalSpan.end);
            require(text(range.Get(), L"Text") == item.source,
                    "Every failed/rejected/unattempted source remains exact");
            itemProgress.advance();
            continue;
        }
        const auto& saved = after.shapes.at(static_cast<size_t>(outcome.shapeOrdinal - 1));
        if (reopen)
            outcome.finalSpan = saved.span;
        // 扫描已记录顺序、范围与类名；逐式检查复用快照，仅取一次实际对象。
        const auto& shape = savedShapes.at(static_cast<size_t>(outcome.shapeOrdinal - 1));
        auto shapeRange = get(shape.Get(), L"Range");
        require(integer(get(shapeRange.Get(), L"InlineShapes").Get(), L"Count") == 1,
                "Converted target has exactly one OLE");
        require(saved.classType == L"Equation.DSMT4", "Saved new object is editable MathType");
        // 旧行外段落允许保留原生编号；扫描已核对边界，编号仍由普通域快照逐项核验。
        if (item.display && !options.addRightNumbers && !item.existingDisplay && !options.scan.exactTargets &&
            !item.preserveManual)
            requireDisplayLayout(document, shapeRange.Get());
        if (item.row)
            require(information(shapeRange.Get(), 12) && information(shapeRange.Get(), 13) == item.row &&
                        information(shapeRange.Get(), 16) == item.column,
                    "Saved new OLE remains in original cell");
        const double width = number(shape.Get(), L"Width"), height = number(shape.Get(), L"Height");
        require(width > 0 && height > 0, "Saved OLE dimensions");
        if (layoutWarnings && displayOutcome(outcome)) {
            const LayoutWarning context{index + 1, item.row ? L"正文表格" : L"正文", L"", item.source,
                                        item.position};
            try {
                appendFixedLineSpacingWarning(shapeRange.Get(), height, context, *layoutWarnings);
                // 成功行外式已经由本流程拆为独占段落；编号仍在同一段，不估算其占宽。
                if (item.display && !item.row && !options.scan.exactTargets) {
                    const long section = information(shapeRange.Get(), 2);
                    if (layoutWidths.find(section) == layoutWidths.end()) {
                        auto page =
                            get(collectionItem(get(document, L"Sections").Get(), section).Get(), L"PageSetup");
                        auto columns = get(page.Get(), L"TextColumns");
                        // 无法可靠确定不等宽栏的实际栏号时，跳过宽度，避免用首栏误判。
                        layoutWidths[section] =
                            integer(columns.Get(), L"Count") == 1 || integer(columns.Get(), L"EvenlySpaced") == -1
                                ? number(collectionItem(columns.Get(), 1).Get(), L"Width")
                                : 0;
                    }
                    if (layoutWidths.at(section) > 0) {
                        auto format = get(shapeRange.Get(), L"ParagraphFormat");
                        const double limit =
                            displayWidthLimit(layoutWidths.at(section), number(format.Get(), L"LeftIndent"),
                                              number(format.Get(), L"RightIndent"));
                        appendDimensionWarning(L"FORMULA_TOO_WIDE", width, limit, context, *layoutWarnings);
                    }
                }
            } catch (const std::exception& error) {
                require(!taskCancelled() && std::string(error.what()) != "TASK_CANCELLED", "TASK_CANCELLED");
                std::printf("LAYOUT_CHECK_FAILED %s\n", error.what());
                auto warning = context;
                warning.code = L"LAYOUT_CHECK_UNAVAILABLE";
                layoutWarnings->push_back(std::move(warning));
            }
        }
        // 只读导出当前范围的原生资产，核对公式与位置的对应关系；不激活 MathType。
        if (reopen && !readback)
            require((batchNative ? nativeAssets.at(static_cast<size_t>(outcome.nativeOrdinal - 1))
                                 : nativePayload(rangeNativeAsset(shapeRange.Get()).equation)) == outcome.native,
                    "Reopened target native content and style identical at its original position");
        itemProgress.advance();
    }
    require(remaining == after.items.size(), "No unexpected residual items");
    if (reopen && readback) {
        const auto readbackCount = static_cast<size_t>(std::count_if(
            outcomes.begin(), outcomes.end(), [](const ItemOutcome& item) { return item.status == L"SUCCEEDED"; }));
        StageProgress readbackProgress("NATIVE_READBACK", readbackCount, scanOptions.progress);
        for (const auto& outcome : outcomes) {
            if (outcome.status != L"SUCCEEDED")
                continue;
            auto ole = get(collectionItem(shapes.Get(), outcome.shapeOrdinal).Get(), L"OLEFormat");
            // 只激活本任务的新对象；既有公式始终仅从包里读流。
            invoke(ole.Get(), L"DoVerb", DISPATCH_METHOD, {2L});
            auto object = get(ole.Get(), L"Object");
            try {
                const auto native = readNative(api, object.Get());
                require(native == outcome.native, "Reopened new native content and style identical");
                require(api.close(OLECLOSE_NOSAVE, object.Get()) == 0, "Close reopened new equation");
                readbackProgress.advance();
            } catch (...) {
                require(api.close(OLECLOSE_NOSAVE, object.Get()) == 0, "Close failed reopened equation");
                throw;
            }
        }
        if (scanOptions.progress)
            std::puts("UI_PHASE VERIFY_BODY");
        require(text(get(document, L"Content").Get(), L"Text") == expectedBody &&
                    numbers.fields(document) == fields,
                "Native verification leaves ordinary text and fields unchanged");
    }
}
