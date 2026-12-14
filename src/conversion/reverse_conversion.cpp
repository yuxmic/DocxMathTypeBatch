// 反向扫描保留原生对象的对应关系。失败时只恢复当前公式。
#include "conversion/body_session.h"
// 反向清单仍只覆盖主故事正文/表格；边界对象保留，不激活任何既有 OLE。
ScanResult scanReverseDocumentWithAssets(IDispatch* document,
                                         const ScanOptions& options,
                                         std::map<long, NativeAsset>* assets) {
    // 反向按原生类型及导出的定界符核对，保留旧文档中独占段落的行内对象。
    auto result = scanDocumentText(document, false, false, false, false, options);
    result.reverse = true;
    if (result.protectedDocument)
        return result;
    if (options.progress)
        std::puts(options.saved ? "UI_PHASE RESCANNING_OBJECTS" : "UI_PHASE SCANNING_OBJECTS");
    auto content = get(document, L"Content");
    std::vector<Span> excluded;
    for (const auto name : {L"Revisions", L"ContentControls", L"OMaths"}) {
        auto collection = get(content.Get(), name);
        const long count = integer(collection.Get(), L"Count");
        for (long index = 1; index <= count; ++index)
            excluded.push_back(bounds(get(collectionItem(collection.Get(), index).Get(), L"Range").Get()));
    }
    auto fields = get(content.Get(), L"Fields");
    for (long index = 1; index <= result.fields; ++index) {
        auto field = collectionItem(fields.Get(), index);
        if (integer(field.Get(), L"Type") == 58)
            continue;
        excluded.push_back(fieldBounds(field.Get()));
    }
    const long shapeCount = static_cast<long>(result.shapes.size());
    StageProgress objectProgress(options.saved ? "RESCAN_OBJECTS" : "SCAN_OBJECTS", static_cast<size_t>(shapeCount),
                                 options.progress);
    for (long index = 1; index <= shapeCount; ++index) {
        const auto& shape = result.shapes[static_cast<size_t>(index - 1)];
        const auto type = shape.type;
        if (type != 1 && type != 2) {
            objectProgress.advance();
            continue;
        }
        const auto& cls = shape.classType;
        if (cls.find(L"Equation.DSMT") != 0) {
            objectProgress.advance();
            continue;
        }
        auto range = docRange(document, shape.span.start, shape.span.end);
        ScanItem item;
        NativeAsset asset;
        item.span = shape.span;
        item.position.sourceStart = item.span.start;
        item.source = text(range.Get(), L"Text");
        item.delimiter = L"MATH_TYPE";
        // 复用文本扫描已取得的段落起点，反向诊断也有真实段号，不再逐对象重新计数全文。
        item.paragraph = static_cast<long>(
            std::upper_bound(result.paragraphStarts.begin(), result.paragraphStarts.end(), item.span.start) -
            result.paragraphStarts.begin());
        if (information(range.Get(), 12)) {
            objectProgress.advance();
            continue;
        }
        if (type != 1)
            item.reason = L"LINKED_MATHTYPE_PRESERVED";
        else if (cls != L"Equation.DSMT4")
            item.reason = L"UNSUPPORTED_MATHTYPE_CLASS";
        else if (std::any_of(excluded.begin(), excluded.end(),
                             [&](Span span) { return span.start < item.span.end && span.end > item.span.start; }))
            item.reason = L"MATH_TYPE_IN_EXCLUDED_BOUNDARY";
        else {
            try {
                asset = rangeNativeAsset(range.Get());
                item.display = !inspectStyle(nativePayload(asset.equation)).inlineEquation;
            } catch (const std::exception&) {
                item.reason = L"UNREADABLE_MATHTYPE_NATIVE";
            }
        }
        item.ready = item.reason.empty();
        if (item.ready && !selectedEquation(item.display, options.scope)) {
            objectProgress.advance();
            continue;
        }
        if (assets && item.ready)
            assets->emplace(item.span.start, std::move(asset));
        result.items.push_back(std::move(item));
        objectProgress.advance();
    }
    std::sort(result.items.begin(), result.items.end(),
              [](const ScanItem& a, const ScanItem& b) { return a.span.start < b.span.start; });
    long end = -1;
    for (const auto& item : result.items) {
        require(item.span.start >= end, "Non-overlapping reverse targets");
        end = item.span.end;
    }
    return result;
}
ScanResult scanReverseDocument(IDispatch* document, const ScanOptions& options) {
    return scanReverseDocumentWithAssets(document, options, nullptr);
}

// 新导出只接收已经验收的 ASCII 单段 TeX；其他情况保持原对象并报告原因。
ItemOutcome BodyConversion::reverseOne(MathTypeApi& api,
                                       WordSession& word,
                                       const ScanItem& item,
                                       bool dollar,
                                       bool selfTest,
                                       bool abortTest,
                                       const std::function<std::wstring()>& expectedText,
                                       std::map<long, NativeAsset>& scannedAssets,
                                       long beforeEnd,
                                       long& resultingEnd) {
    if (scanOptions.progress)
        std::puts("UI_PHASE FORMULA_SOURCE");
    auto document = word.document.Get();
    ComPtr<IDispatch> range, shapes, undo;
    long count{};
    const long end = beforeEnd;
    std::wstring body, sourceXml, sourcePackage, prefix, suffix;
    const bool object = item.delimiter == L"MATH_TYPE";
    try {
        range = docRange(document, item.span.start, item.span.end);
        if (!options.scan.fast)
            require(text(range.Get(), L"Text") == item.source, "Reverse source rechecked before export");
        shapes = get(get(document, L"Content").Get(), L"InlineShapes");
        count = integer(shapes.Get(), L"Count");
        // 正常路径复用调度层的正文片段快照，失败恢复时才重新核对完整正文。
        body = selfTest && !options.scan.fast ? text(get(document, L"Content").Get(), L"Text") : std::wstring();
        if (!options.scan.fast) {
            // 同一对象的源签名和资产解析共用 XML，恢复后仍重新读取实际内容。
            if (object) {
                sourcePackage = text(range.Get(), L"WordOpenXML");
                sourceXml = sourceSignature(sourcePackage, true);
            } else
                sourceXml = sourceSignature(range.Get());
        }
        prefix = selfTest && !options.scan.fast ? text(docRange(document, 0, item.span.start).Get(), L"Text")
                                                : std::wstring();
        suffix = selfTest && !options.scan.fast ? text(docRange(document, item.span.end, end).Get(), L"Text")
                                                : std::wstring();
        undo = get(word.application.Get(), L"UndoRecord");
    } catch (const std::exception& error) {
        return failedPreserved(item, error);
    }
    NativeAsset asset;
    bool recordOpen = false;
    try {
        // 现有 LaTeX 只改定界符，保留原文中的 Word 换行及空白。
        // 缺失左反斜杠的 [..\] 起止长度不同，截取与替换必须分别计算。
        const size_t leftDelimiter = item.delimiter == L"$" || item.delimiter == L"[\\]" ? 1 : 2,
                     rightDelimiter = item.delimiter == L"$" ? 1 : 2;
        std::wstring inner =
            object ? item.inner
                   : item.source.substr(leftDelimiter, item.source.size() - leftDelimiter - rightDelimiter);
        if (object) {
            if (scanOptions.progress)
                std::puts("UI_PHASE FORMULA_EXPORTING");
            asset =
                options.scan.fast ? std::move(scannedAssets.at(item.span.start)) : rangeNativeAsset(sourcePackage);
            const auto payload = nativePayload(asset.equation);
            if (!options.scan.fast)
                require(inspectStyle(payload).inlineEquation == !item.display,
                        "Reverse native type still matches scan");
            inner = exportedInner(exportNativeTex(api, payload), item.display);
        }
        const std::wstring open = item.display ? (dollar ? L"$$" : L"\\[") : L"$";
        const std::wstring close = item.display ? (dollar ? L"$$" : L"\\]") : L"$";
        const auto output = open + inner + close;
        if (scanOptions.progress)
            std::puts("UI_PHASE FORMULA_REPLACING");
        invoke(document, L"Activate", DISPATCH_METHOD);
        invoke(undo.Get(), L"StartCustomRecord", DISPATCH_METHOD, {L"MathType 导出/定界符归一"});
        recordOpen = true;
        // 已有 LaTeX 只改两端，保留内部原文和字符格式；MathType 成功导出后才替换对象。
        if (object)
            invoke(range.Get(), L"Text", DISPATCH_PROPERTYPUT, {output.c_str()});
        else if (output != item.source) {
            invoke(docRange(document, item.span.end - static_cast<long>(rightDelimiter), item.span.end).Get(),
                   L"Text", DISPATCH_PROPERTYPUT, {close.c_str()});
            invoke(docRange(document, item.span.start, item.span.start + static_cast<long>(leftDelimiter)).Get(),
                   L"Text", DISPATCH_PROPERTYPUT, {open.c_str()});
        }
        require(!(selfTest && object && item.display), "Injected reverse replacement failure");
        require(!conversionFault(L"DOCX_MATH_BODY_FAULT", std::to_wstring(item.paragraph), L"RECOVERY"),
                "Injected reverse body replacement failure");
        const long afterEnd = integer(get(document, L"Content").Get(), L"End"),
                   replacementEnd = item.span.end + afterEnd - end;
        if (!options.scan.fast && scanOptions.progress)
            std::puts("UI_PHASE FORMULA_VERIFYING");
        if (!options.scan.fast)
            require((!selfTest || (text(docRange(document, 0, item.span.start).Get(), L"Text") == prefix &&
                                   text(docRange(document, replacementEnd, afterEnd).Get(), L"Text") == suffix)) &&
                        text(docRange(document, item.span.start, replacementEnd).Get(), L"Text") == output &&
                        integer(shapes.Get(), L"Count") == count - static_cast<long>(object),
                    "Reverse replaces only the target range");
        if (!options.scan.fast && item.row) {
            auto replaced = docRange(document, item.span.start, replacementEnd);
            require(information(replaced.Get(), 12) && information(replaced.Get(), 13) == item.row &&
                        information(replaced.Get(), 16) == item.column,
                    "Reverse target remains in original cell");
        }
        invoke(undo.Get(), L"EndCustomRecord", DISPATCH_METHOD);
        recordOpen = false;
        ItemOutcome outcome{{item.span.start, replacementEnd}, L"SUCCEEDED", L"", std::move(asset.equation)};
        outcome.outputText = output;
        outcome.removedPreviews = std::move(asset.previews);
        resultingEnd = afterEnd;
        return outcome;
    } catch (const std::exception& error) {
        if (recordOpen)
            invoke(undo.Get(), L"EndCustomRecord", DISPATCH_METHOD);
        if (scanOptions.progress)
            std::puts("UI_PHASE FORMULA_RECOVERING");
        // 等长定界符也可能只改了一端。快速模式失败时核对原范围，避免留下未配对的定界符。
        const bool changed =
            integer(get(document, L"Content").Get(), L"End") != end || integer(shapes.Get(), L"Count") != count ||
            (options.scan.fast
                 ? recordOpen && !object &&
                       text(docRange(document, item.span.start, item.span.end).Get(), L"Text") != item.source
                 : sourceSignature(docRange(document, item.span.start, item.span.end).Get(), object) != sourceXml);
        if (changed) {
            const auto undone = invoke(document, L"Undo", DISPATCH_METHOD, {1L});
            require(undone.v.vt == VT_BOOL && undone.v.boolVal != VARIANT_FALSE, "Undo failed reverse replacement");
        }
        if (options.scan.fast) {
            const std::string reason = error.what();
            return {item.span, L"FAILED_UNVERIFIED", std::wstring(reason.begin(), reason.end())};
        }
        const auto recoveredXml = sourceSignature(docRange(document, item.span.start, item.span.end).Get(), object);
        require(text(get(document, L"Content").Get(), L"Text") == (selfTest ? body : expectedText()) &&
                    integer(get(document, L"Content").Get(), L"End") == end &&
                    integer(shapes.Get(), L"Count") == count && recoveredXml == sourceXml,
                "Reverse recovery restores source, formatting and OLE");
        if (object && !asset.equation.empty()) {
            const auto recovered = rangeNativeAsset(docRange(document, item.span.start, item.span.end).Get());
            require(recovered.equation == asset.equation && recovered.previews == asset.previews,
                    "Reverse recovery restores complete native contents and previews");
        }
        require(!abortTest, "Injected reverse recovery verification failure");
        require(!conversionFault(L"DOCX_MATH_BODY_FAULT", std::to_wstring(item.paragraph), L"RECOVERY"),
                "Injected reverse body recovery verification failure");
        const std::string reason = error.what();
        std::printf("REVERSE_ITEM_RECOVERY_PASSED %s\n", reason.c_str());
        return {item.span, L"FAILED_PRESERVED", std::wstring(reason.begin(), reason.end())};
    }
}
