// Word 正向转换。布局、插入对象和逐式恢复共用同一套正文位置。
#include "conversion/body_session.h"
void DisplayLayout::apply(IDispatch* range, const std::wstring* sourceXml) {
    if (!style) {
        auto styles = get(document, L"Styles");
        if (stylePresent)
            style = asObject(invoke(styles.Get(), L"Item", DISPATCH_METHOD, {L"MTDisplayEquation"}));
        // 新建样式前先把选区放到公式所在段落：Styles.Add 会复制当前选区的字符格式，不能沿用它打开文档时的开头选区。
        else {
            auto paragraph = collectionItem(get(range, L"Paragraphs").Get(), 1);
            invoke(get(paragraph.Get(), L"Range").Get(), L"Select", DISPATCH_METHOD);
            style = asObject(invoke(styles.Get(), L"Add", DISPATCH_METHOD, {L"MTDisplayEquation", 1L}));
            auto base = get(range, L"Style");
            invoke(style.Get(), L"BaseStyle", DISPATCH_PROPERTYPUT, {base.Get()});
        }
        if (!addRightNumbers) {
            nativeProperty(document, L"MTEquationSection", L"1");
            if (!stylePresent) {
                nativeProperty(document, L"MTEquationNumber2", numbering.format);
                nativeProperty(document, L"MTCustomEquationNumber", numbering.custom ? L"1" : L"0");
            }
        }
        singleSection = integer(get(document, L"Sections").Get(), L"Count") == 1;
    }
    const long section = singleSection ? 1 : information(range, 2);
    if (widths.find(section) == widths.end()) {
        auto page = get(collectionItem(get(document, L"Sections").Get(), section).Get(), L"PageSetup");
        // 实际栏宽已包含装订线和镜像页边距；不等宽多栏仍沿用原先的首栏排版约定。
        auto columns = get(page.Get(), L"TextColumns");
        const double width = number(collectionItem(columns.Get(), 1).Get(), L"Width");
        widths[section] = width;
        if (widths.size() == 1 && !stylePresent) {
            auto format = get(style.Get(), L"ParagraphFormat");
            invoke(format.Get(), L"Alignment", DISPATCH_PROPERTYPUT, {0L});
            auto tabs = get(format.Get(), L"TabStops");
            invoke(tabs.Get(), L"ClearAll", DISPATCH_METHOD);
            invoke(tabs.Get(), L"Add", DISPATCH_METHOD, {width / 2, 1L, 0L});
            invoke(tabs.Get(), L"Add", DISPATCH_METHOD, {width, 2L, 0L});
        }
    }
    // 直接复用原流程已有的段落 XML；缺少完整段落属性时不缓存，避免错误复用格式。
    std::wstring key;
    if (singleSection && sourceXml) {
        const auto first = sourceXml->find(L"<w:pPr"), paragraphEnd = sourceXml->find(L"</w:p>");
        if (first != std::wstring::npos && first < paragraphEnd) {
            const auto closed = sourceXml->find(L"</w:pPr>", first), empty = sourceXml->find(L"/>", first);
            const auto end = closed != std::wstring::npos && closed < paragraphEnd ? closed + 8 : empty + 2;
            if (end > first && end <= paragraphEnd)
                key = sourceXml->substr(first, end - first);
        }
    }
    if (!key.empty()) {
        const auto found = formats.find(key);
        if (found != formats.end()) {
            invoke(range, L"ParagraphFormat", DISPATCH_PROPERTYPUT, {found->second.Get()});
            return;
        }
    }
    auto format = get(get(range, L"ParagraphFormat").Get(), L"Duplicate");
    const double left = number(format.Get(), L"LeftIndent"),
                 right = widths.at(section) - number(format.Get(), L"RightIndent");
    require(right > left, "Positive display paragraph width");
    // Word 切换样式会重置段落属性，仅保存本工具承诺保留的段距、行距和左右缩进。
    const double before = number(format.Get(), L"SpaceBefore"), after = number(format.Get(), L"SpaceAfter");
    const long rule = integer(format.Get(), L"LineSpacingRule");
    const double line = rule >= 3 ? number(format.Get(), L"LineSpacing") : 0;
    invoke(format.Get(), L"Style", DISPATCH_PROPERTYPUT, {style.Get()});
    invoke(format.Get(), L"SpaceBefore", DISPATCH_PROPERTYPUT, {before});
    invoke(format.Get(), L"SpaceAfter", DISPATCH_PROPERTYPUT, {after});
    invoke(format.Get(), L"LineSpacingRule", DISPATCH_PROPERTYPUT, {rule});
    if (rule >= 3)
        invoke(format.Get(), L"LineSpacing", DISPATCH_PROPERTYPUT, {line});
    invoke(format.Get(), L"LeftIndent", DISPATCH_PROPERTYPUT, {left});
    invoke(format.Get(), L"RightIndent", DISPATCH_PROPERTYPUT, {widths.at(section) - right});
    invoke(format.Get(), L"Alignment", DISPATCH_PROPERTYPUT, {0L});
    invoke(format.Get(), L"CharacterUnitFirstLineIndent", DISPATCH_PROPERTYPUT, {0L});
    invoke(format.Get(), L"FirstLineIndent", DISPATCH_PROPERTYPUT, {0L});
    auto tabs = get(format.Get(), L"TabStops");
    invoke(tabs.Get(), L"ClearAll", DISPATCH_METHOD);
    invoke(tabs.Get(), L"Add", DISPATCH_METHOD, {(left + right) / 2, 1L, 0L});
    invoke(tabs.Get(), L"Add", DISPATCH_METHOD, {right, 2L, 0L});
    invoke(range, L"ParagraphFormat", DISPATCH_PROPERTYPUT, {format.Get()});
    if (!key.empty())
        formats.emplace(key, format);
}

// 返回普通失败前必须完成恢复；无法确认恢复时由正文调度重建副本并跳过该式。
// 兼容改写只作用于导入副本，正文和实验区共用 compatibleTex。
ItemOutcome BodyConversion::convertOne(MathTypeApi& api,
                                       WordSession& word,
                                       const ScanItem& item,
                                       const std::vector<unsigned char>& empty,
                                       DisplayLayout& displayLayout,
                                       ComPtr<IXSLTemplate>& stylesheet,
                                       bool selfTest,
                                       bool abortTest,
                                       long beforeEnd,
                                       long& resultingEnd,
                                       IDispatch* blankTemplate,
                                       double points,
                                       size_t index,
                                       FinishedBodyEquations& finished,
                                       const std::wstring* cachedSource,
                                       const std::wstring* cachedPackage) {
    if (scanOptions.progress)
        std::puts("UI_PHASE FORMULA_SOURCE");
    auto document = word.document.Get();
    ComPtr<IDispatch> range, shapes, undo;
    long count{};
    const long end = beforeEnd;
    std::wstring body, sourceXml, sourcePackage, prefix, suffix;
    try {
        range = docRange(document, item.span.start, item.span.end);
        if (!options.scan.fast)
            require(text(range.Get(), L"Text") == item.source, "Source rechecked immediately before conversion");
        shapes = get(get(document, L"Content").Get(), L"InlineShapes");
        count = integer(shapes.Get(), L"Count");
        body = selfTest && !options.scan.fast ? text(get(document, L"Content").Get(), L"Text") : std::wstring();
        if (item.ommlOrdinal || !options.scan.fast) {
            ScopedConversionTiming timing(timings, ConversionMetric::SourceXml);
            sourcePackage = item.ommlOrdinal ? (cachedSource ? *cachedSource : text(range.Get(), L"WordOpenXML"))
                                             : std::wstring();
            sourceXml = options.scan.fast  ? std::wstring()
                        : item.ommlOrdinal ? sourceSignature(sourcePackage)
                                           : sourceSignature(range.Get());
            // 快速 OMML 复用已读包的正文属性作排版缓存键，不额外向 Word 导出 XML。
            if (options.scan.fast && item.ommlOrdinal && item.display)
                sourceXml = sourceSignature(sourcePackage);
        }
        prefix = selfTest && !options.scan.fast ? text(docRange(document, 0, item.span.start).Get(), L"Text")
                                                : std::wstring();
        suffix = selfTest && !options.scan.fast ? text(docRange(document, item.span.end, end).Get(), L"Text")
                                                : std::wstring();
        // OMML 失败按原始 XML 恢复，不建立不会使用的 Word 自定义撤销记录。
        if (!item.ommlOrdinal)
            undo = get(word.application.Get(), L"UndoRecord");
    } catch (const std::exception& error) {
        return failedPreserved(item, error);
    }
    bool active = false, recordOpen = false;
    ComPtr<IDispatch> object;
    try {
        invoke(document, L"Activate", DISPATCH_METHOD);
        if (undo) {
            invoke(undo.Get(), L"StartCustomRecord", DISPATCH_METHOD, {L"正文公式单条转换"});
            recordOpen = true;
        }
        // 顶饰先改为 ASCII 命令；未适配的非 ASCII 内容仍保留原式。
        const bool omml = item.ommlOrdinal != 0;
        if (scanOptions.progress)
            std::puts("UI_PHASE FORMULA_PREPARING");
        require(!(selfTest && item.source == L"$beta_2$"), "Injected preparation failure");
        const auto tex =
            omml ? CompatibleTexInput{ommlGroupBraceTex(sourcePackage), {}} : compatibleTexInput(item.inner);
        const auto& inner = tex.tex;
        bool mathml = omml && inner.empty();
        if (mathml && !stylesheet)
            stylesheet = compileOmmlStylesheet(text(word.application.Get(), L"Path") + L"\\OMML2MML.XSL", timings);
        auto input = mathml ? ommlMathML(sourcePackage, stylesheet.Get(), item.display, timings)
                            : (item.display ? L"\\[" + inner + L"\\]" : L"$" + inner + L"$");
        const short cacheKind = mathml ? 2 : tex.fixes.empty() ? 1 : 3;
        auto key = std::make_tuple(points, item.display, cacheKind, tex.fixes.empty() ? input : item.inner);
        const auto found = finished.sources.find(key);
        const auto* cached = found == finished.sources.end() ? nullptr : &finished.outcomes[found->second];
        ComPtr<IDispatch> formatted;
        if (cached) {
            // 使用随倒序替换更新的真实范围，避免保留可能被文档编辑失效的 Word 对象句柄。
            const auto span = cached->finalSpan;
            formatted = get(docRange(document, span.start, span.end).Get(), L"FormattedText");
        } else if (!tex.fixes.empty()) {
            input = mathmlFromTex(api, input, item.display, tex.fixes, timings);
            mathml = true;
        }
        // 精确选择只替换公式本体，行外类型仍用于 MathType 导入和样式。
        const bool leadingTab = item.display && !options.scan.exactTargets && !item.preserveManual;
        // 是否拆段按当前段落重算：同段后面的公式可能已经拆段，不能沿用扫描提示。
        bool splitBefore{}, splitAfter{};
        if (leadingTab) {
            auto paragraphs = get(range.Get(), L"Paragraphs");
            const long paragraphCount = integer(paragraphs.Get(), L"Count");
            auto firstRange = get(collectionItem(paragraphs.Get(), 1).Get(), L"Range");
            auto lastRange = paragraphCount == 1
                                 ? firstRange
                                 : get(collectionItem(paragraphs.Get(), paragraphCount).Get(), L"Range");
            const Span para{integer(firstRange.Get(), L"Start"), integer(lastRange.Get(), L"End")};
            splitBefore = !whitespaceOnly(text(docRange(document, para.start, item.span.start).Get(), L"Text"));
            splitAfter = !whitespaceOnly(text(docRange(document, item.span.end, para.end).Get(), L"Text"));
        }
        // 两个 Tab 与源码一次替换；对象插在中间，段尾预留右对齐位置供原生按钮插入编号。
        // OMML 先替换为对象，离开原生公式区域后再补 Tab，避免破坏可撤销的公式结构。
        invoke(range.Get(), L"Text", DISPATCH_PROPERTYPUT, {leadingTab && !omml ? L"\t\t" : L""});
        if (leadingTab && !omml)
            invoke(range.Get(), L"SetRange", DISPATCH_METHOD, {item.span.start + 1, item.span.start + 1});
        else
            invoke(range.Get(), L"Collapse", DISPATCH_METHOD, {1L});
        require(!(selfTest && item.source == L"$split_1+split_2$"), "Injected creation failure");
        if (scanOptions.progress)
            std::puts("UI_PHASE FORMULA_INSERTING");
        // 成品范围来自正在编辑的文档，快速模式也核对仅复制一个对象及其范围。
        auto shape = insertBlankEquation(document, range.Get(), api.install, nullptr, options.scan.fast && !cached,
                                         cached ? formatted.Get() : blankTemplate);
        if (!cached) {
            ScopedConversionTiming timing(automationTimings, ConversionMetric::ObjectActivate);
            auto ole = get(shape.Get(), L"OLEFormat");
            invoke(ole.Get(), L"DoVerb", DISPATCH_METHOD, {2L});
            object = get(ole.Get(), L"Object");
            active = true;
        }
        // 字号和行内／行外样式已写入模板，复制后不再逐式重新写入。
        taskTestBoundary(L"NATIVE_STYLE_WRITTEN");
        if (!cached) {
            if (scanOptions.progress)
                std::puts("UI_PHASE FORMULA_IMPORTING");
            ScopedConversionTiming timing(timings,
                                          mathml ? ConversionMetric::MathmlImport : ConversionMetric::TexImport);
            require(input.size() <= LONG_MAX && api.write(object.Get(), mathml ? 2 : 1, input.c_str(),
                                                          static_cast<long>(input.size())) == 0,
                    omml ? "Import OMML into new object" : "Write TeX into new object");
        }
        std::vector<unsigned char> native;
        if (!options.scan.fast) {
            if (scanOptions.progress)
                std::puts("UI_PHASE FORMULA_VERIFYING");
            if (cached) {
                native = nativePayload(rangeNativeAsset(get(shape.Get(), L"Range").Get()).equation);
                require(native == cached->native, "Copied equation preserves native content");
            } else
                native = readNative(api, object.Get());
            require(native != empty && native.size() > empty.size(), "New equation contains native content");
            requireStyle(inspectStyle(native), inspectStyle(empty));
            if (!cached)
                verifyImportedStructure(api, native, input, mathml);
        }
        if (active) {
            if (scanOptions.progress)
                std::puts("UI_PHASE FORMULA_CLOSING");
            require(api.close(OLECLOSE_NOSAVE, object.Get()) == 0, "Close converted equation");
            active = false;
        }
        if (scanOptions.progress && !options.scan.exactTargets)
            std::puts("UI_PHASE FORMULA_LAYOUT");
        if (omml && leadingTab) {
            auto inserted = get(shape.Get(), L"Range");
            const long finish = integer(inserted.Get(), L"End"), start = integer(inserted.Get(), L"Start");
            invoke(docRange(document, finish, finish).Get(), L"InsertBefore", DISPATCH_METHOD, {L"\t"});
            invoke(docRange(document, start, start).Get(), L"InsertBefore", DISPATCH_METHOD, {L"\t"});
        }
        auto shapeRange = get(shape.Get(), L"Range");
        if (splitAfter) {
            const long position = integer(shapeRange.Get(), L"End") + (leadingTab ? 1 : 0);
            invoke(docRange(document, position, position).Get(), L"InsertBefore", DISPATCH_METHOD, {L"\r"});
        }
        if (splitBefore) {
            const long position = integer(shapeRange.Get(), L"Start") - (leadingTab ? 1 : 0);
            invoke(docRange(document, position, position).Get(), L"InsertBefore", DISPATCH_METHOD, {L"\r"});
        }
        if (splitBefore || splitAfter)
            shapeRange = get(shape.Get(), L"Range");
        if (leadingTab) {
            displayLayout.apply(shapeRange.Get(), &sourceXml);
            // 段前段后继续继承，保留旧设置以便按需恢复。
            // invoke(format.Get(), L"SpaceBefore", DISPATCH_PROPERTYPUT, {0L});
            // invoke(format.Get(), L"SpaceAfter", DISPATCH_PROPERTYPUT, {0L});
            if (!options.scan.fast)
                requireDisplayLayout(document, shapeRange.Get());
        }
        const auto& spacing = item.display ? options.displaySpacing : options.inlineSpacing;
        if (spacing.mode && !options.scan.exactTargets) {
            auto format = get(shapeRange.Get(), L"ParagraphFormat");
            const long rules[] = {0, 0, 1, 2, 4, 3, 5};
            invoke(format.Get(), L"LineSpacingRule", DISPATCH_PROPERTYPUT, {rules[spacing.mode]});
            if (spacing.mode >= 4)
                invoke(format.Get(), L"LineSpacing", DISPATCH_PROPERTYPUT,
                       {spacing.value * (spacing.mode == 6 ? 12 : 1)});
            // 显式行距不受文档网格吸附覆盖；默认跟随原文时不读写这些属性。
            invoke(format.Get(), L"DisableLineHeightGrid", DISPATCH_PROPERTYPUT, {true});
        }
        if (omml) {
            taskTestBoundary(L"BODY_OMML_REPLACED");
            require(!(selfTest && item.source.find(L"987654321") != std::wstring::npos),
                    "Injected body OMML replacement failure");
        }
        require(!conversionFault(L"DOCX_MATH_BODY_FAULT", std::to_wstring(item.paragraph), L"RECOVERY"),
                "Injected body replacement failure");
        require(!(selfTest && item.source == L"$$cell_2$$"), "Injected layout failure");
        std::wstring replaced;
        if (!options.scan.fast)
            replaced = (splitBefore ? std::wstring(L"\r") : L"") + (leadingTab ? L"\t" : L"") +
                       text(shapeRange.Get(), L"Text") + (leadingTab ? L"\t" : L"") + (splitAfter ? L"\r" : L"");
        const long afterEnd = integer(get(document, L"Content").Get(), L"End"),
                   replacementEnd = item.span.end + afterEnd - end;
        // Word.Text 在空单元格处随 Range 边界出现不同末尾标记，不能拼接不同 Range.Text 比较全文。
        // 相同逻辑范围分别核对前后正文，再核对被替换区间，保持真实 Word 坐标而非字符串下标。
        if (!options.scan.fast && scanOptions.progress)
            std::puts("UI_PHASE FORMULA_VERIFYING");
        if (!options.scan.fast)
            require((!selfTest || (text(docRange(document, 0, item.span.start).Get(), L"Text") == prefix &&
                                   text(docRange(document, replacementEnd, afterEnd).Get(), L"Text") == suffix)) &&
                        text(docRange(document, item.span.start, replacementEnd).Get(), L"Text") == replaced &&
                        integer(shapes.Get(), L"Count") == count + 1,
                    "Only source text replaced by one OLE and required paragraph breaks");
        if (!options.scan.fast)
            require(number(shape.Get(), L"Width") > 0 && number(shape.Get(), L"Height") > 0,
                    "New equation dimensions");
        if (!options.scan.fast && item.row)
            require(information(shapeRange.Get(), 12) && information(shapeRange.Get(), 13) == item.row &&
                        information(shapeRange.Get(), 16) == item.column,
                    "New equation remains in original cell");
        if (recordOpen) {
            invoke(undo.Get(), L"EndCustomRecord", DISPATCH_METHOD);
            recordOpen = false;
        }
        ItemOutcome outcome{bounds(shapeRange.Get()), L"SUCCEEDED", L"", std::move(native),
                            static_cast<long>(splitBefore) + static_cast<long>(splitAfter)};
        outcome.outputText = replaced;
        outcome.replacementSpan = {item.span.start, replacementEnd};
        if (cached)
            ++finished.hits;
        else
            finished.sources.emplace(std::move(key), index);
        resultingEnd = afterEnd;
        return outcome;
    } catch (const std::exception& error) {
        const auto message = std::string(error.what());
        if (scanOptions.progress)
            std::puts("UI_PHASE FORMULA_RECOVERING");
        std::printf("ITEM_FAILURE START=%ld: %s\n", item.span.start, message.c_str());
        if (active)
            require(api.close(OLECLOSE_NOSAVE, object.Get()) == 0, "Close failed task equation");
        if (recordOpen)
            invoke(undo.Get(), L"EndCustomRecord", DISPATCH_METHOD);
        const bool changed =
            integer(get(document, L"Content").Get(), L"End") != end || integer(shapes.Get(), L"Count") != count ||
            (!options.scan.fast &&
             sourceSignature(docRange(document, item.span.start, item.span.end).Get()) != sourceXml);
        // 空准备记录不能 Undo，否则会撤销前一条已经成功的公式。
        if (changed) {
            if (item.ommlOrdinal) {
                // Word 的结构化公式编辑会结束自定义 Undo，按原始原生 XML 恢复本次范围。
                auto replacement = docRange(document, item.span.start,
                                            item.span.end + integer(get(document, L"Content").Get(), L"End") - end);
                const auto recovery =
                    cachedPackage ? ommlRecoveryPackage(*cachedPackage, sourcePackage) : sourcePackage;
                invoke(replacement.Get(), L"InsertXML", DISPATCH_METHOD, {recovery.c_str()});
                // 行内片段导入会携带尾段落符，仅清理导入新增且已核实的段落标记。
                const long extra = integer(get(document, L"Content").Get(), L"End") - end;
                if (!item.display && extra > 0) {
                    auto trailing = docRange(document, item.span.end, item.span.end + extra);
                    require(text(trailing.Get(), L"Text") == std::wstring(static_cast<size_t>(extra), L'\r'),
                            "OMML restoration adds only trailing paragraph markers");
                    invoke(trailing.Get(), L"Text", DISPATCH_PROPERTYPUT, {L""});
                }
            } else {
                auto result = invoke(document, L"Undo", DISPATCH_METHOD, {1L});
                require(result.v.vt == VT_BOOL && result.v.boolVal != VARIANT_FALSE, "Undo failed conversion");
            }
        }
        if (options.scan.fast)
            return {item.span, L"FAILED_UNVERIFIED", std::wstring(message.begin(), message.end())};
        const auto recoveredXml = sourceSignature(docRange(document, item.span.start, item.span.end).Get());
        if (item.ommlOrdinal)
            std::printf("BODY_OMML_RECOVERY end=%d shapes=%d xml=%d\n",
                        integer(get(document, L"Content").Get(), L"End") == end,
                        integer(shapes.Get(), L"Count") == count, recoveredXml == sourceXml);
        require((!selfTest || text(get(document, L"Content").Get(), L"Text") == body) &&
                    integer(get(document, L"Content").Get(), L"End") == end &&
                    integer(shapes.Get(), L"Count") == count && recoveredXml == sourceXml,
                "Recovery must restore exact source text, character/paragraph formatting and object count");
        require(!abortTest, "Injected recovery verification failure");
        require(!conversionFault(L"DOCX_MATH_BODY_FAULT", std::to_wstring(item.paragraph), L"RECOVERY"),
                "Injected body recovery verification failure");
        std::printf("ITEM_RECOVERY_PASSED: %s\n", message.c_str());
        return {item.span, L"FAILED_PRESERVED", std::wstring(message.begin(), message.end()), {}, 0};
    }
}

ItemOutcome BodyConversion::formatExistingDisplay(WordSession& word,
                                                  const ScanItem& item,
                                                  DisplayLayout& layout,
                                                  const std::vector<std::vector<unsigned char>>& assets,
                                                  long before,
                                                  long& resultingEnd) {
    if (scanOptions.progress)
        std::puts("UI_PHASE FORMULA_LAYOUT");
    auto document = word.document.Get();
    auto previousLayout = layout;
    auto range = docRange(document, item.span.start, item.span.end);
    if (!options.scan.fast)
        require(text(range.Get(), L"Text") == item.source,
                "Existing display source remains exact before formatting");
    auto shape = collectionItem(get(range.Get(), L"InlineShapes").Get(), 1);
    auto objectRange = get(shape.Get(), L"Range");
    const auto sourceXml = options.scan.fast ? std::wstring() : sourceSignature(range.Get(), true);
    const auto native = options.scan.fast ? std::vector<unsigned char>()
                        : assets.empty()  ? nativePayload(rangeNativeAsset(objectRange.Get()).equation)
                                          : assets.at(static_cast<size_t>(item.existingNativeOrdinal - 1));
    auto undo = get(word.application.Get(), L"UndoRecord");
    bool record = false;
    try {
        invoke(document, L"Activate", DISPATCH_METHOD);
        invoke(undo.Get(), L"StartCustomRecord", DISPATCH_METHOD, {L"已有公式单段排版"});
        record = true;
        auto prefix = docRange(document, item.span.start, integer(objectRange.Get(), L"Start"));
        if (text(prefix.Get(), L"Text") != L"\t")
            invoke(prefix.Get(), L"Text", DISPATCH_PROPERTYPUT, {L"\t"});
        objectRange = get(shape.Get(), L"Range");
        const long end = integer(objectRange.Get(), L"End");
        if (text(docRange(document, end, end + 1).Get(), L"Text") != L"\t")
            invoke(docRange(document, end, end).Get(), L"InsertBefore", DISPATCH_METHOD, {L"\t"});
        objectRange = get(shape.Get(), L"Range");
        layout.apply(objectRange.Get(), &sourceXml);
        require(!conversionFault(L"DOCX_MATH_BODY_FAULT", std::to_wstring(item.paragraph), L"FORMAT"),
                "Injected existing display formatting failure");
        const long afterEnd = integer(get(document, L"Content").Get(), L"End"), delta = afterEnd - before;
        ItemOutcome outcome{bounds(objectRange.Get()), L"EXISTING_FORMATTED", L"", native, 0};
        outcome.replacementSpan = {item.span.start, item.span.end + delta};
        if (!options.scan.fast)
            outcome.outputText =
                text(docRange(document, outcome.replacementSpan.start, outcome.replacementSpan.end).Get(), L"Text");
        invoke(undo.Get(), L"EndCustomRecord", DISPATCH_METHOD);
        record = false;
        resultingEnd = afterEnd;
        return outcome;
    } catch (const std::exception& error) {
        if (record)
            invoke(undo.Get(), L"EndCustomRecord", DISPATCH_METHOD);
        if (integer(get(document, L"Content").Get(), L"End") != before ||
            (!options.scan.fast &&
             sourceSignature(docRange(document, item.span.start, item.span.end).Get(), true) != sourceXml)) {
            auto undone = invoke(document, L"Undo", DISPATCH_METHOD, {1L});
            require(undone.v.vt == VT_BOOL && undone.v.boolVal, "Undo failed existing display formatting");
        }
        if (options.scan.fast) {
            layout = std::move(previousLayout);
            const std::string message = error.what();
            ItemOutcome outcome{item.span, L"EXISTING_PRESERVED", std::wstring(message.begin(), message.end())};
            outcome.replacementSpan = item.span;
            return outcome;
        }
        require(integer(get(document, L"Content").Get(), L"End") == before &&
                    sourceSignature(docRange(document, item.span.start, item.span.end).Get(), true) == sourceXml,
                "Existing display recovery restores original paragraph");
        auto original =
            collectionItem(get(docRange(document, item.span.start, item.span.end).Get(), L"InlineShapes").Get(), 1);
        auto originalRange = get(original.Get(), L"Range");
        require(nativePayload(rangeNativeAsset(originalRange.Get()).equation) == native,
                "Existing display recovery preserves original native contents");
        layout = std::move(previousLayout);
        const std::string message = error.what();
        ItemOutcome outcome{bounds(originalRange.Get()), L"EXISTING_PRESERVED",
                            std::wstring(message.begin(), message.end()), native};
        outcome.replacementSpan = item.span;
        return outcome;
    }
}
