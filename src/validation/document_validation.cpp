// 批量读取 OMML 快照，核对正文、表格和普通域。快速模式可只读取转换输入。
#include "conversion/body_session.h"
static std::vector<std::wstring>
readOmmlBatches(IDispatch* document,
                ConversionTimings& timings,
                bool contentOnly,
                bool reportProgress,
                std::vector<std::shared_ptr<const std::wstring>>* inputPackages = nullptr) {
    const bool inputCache = inputPackages != nullptr;
    ScopedConversionTiming timing(timings,
                                  inputCache ? ConversionMetric::SourceXml : ConversionMetric::OmmlSnapshot);
    std::vector<std::wstring> snapshot;
    auto content = get(document, L"Content");
    auto maths = get(content.Get(), L"OMaths");
    const long count = integer(maths.Get(), L"Count");
    if (count && reportProgress)
        std::puts(inputCache ? "UI_PHASE PREPARING_OMML_INPUTS" : "UI_PHASE SNAPSHOT_OMML");
    snapshot.resize(static_cast<size_t>(count));
    if (inputPackages)
        inputPackages->resize(static_cast<size_t>(count));
    std::vector<ComPtr<IDispatch>> ranges;
    std::vector<Span> spans;
    // Word 的 OMaths._NewEnum 在千式样本中长时间占用 CPU；沿用初扫的索引访问。
    for (long i = 1; i <= count; ++i) {
        auto object = collectionItem(maths.Get(), i);
        ranges.push_back(get(object.Get(), L"Range"));
        spans.push_back(bounds(ranges.back().Get()));
    }
    std::vector<long> boundaries;
    if (contentOnly && count > 3) {
        // 仅在对象之间切分批次，一张图片不再让整篇正文退回逐式 XML 导出。
        for (const auto name : {L"InlineShapes", L"Shapes"}) {
            auto shapes = get(wcscmp(name, L"Shapes") == 0 ? document : content.Get(), name);
            for (const auto& shape : enumerateCollection(shapes.Get(), integer(shapes.Get(), L"Count")))
                boundaries.push_back(
                    integer(get(shape.Get(), wcscmp(name, L"Shapes") == 0 ? L"Anchor" : L"Range").Get(), L"Start"));
        }
        std::sort(boundaries.begin(), boundaries.end());
    }
    StageProgress progress(inputCache ? "OMML_INPUTS" : "OMML_SNAPSHOT", static_cast<size_t>(count),
                           reportProgress);
    for (size_t first = 0; first < ranges.size();) {
        size_t last = first + 1;
        if (contentOnly)
            while (last < ranges.size()) {
                const auto object = std::lower_bound(boundaries.begin(), boundaries.end(), spans[last - 1].start);
                if (object != boundaries.end() && *object < spans[last].end)
                    break;
                ++last;
            }
        bool batched = false;
        if (contentOnly && last - first > 3) {
            long start = spans[first].start, end = spans[last - 1].end;
            if (inputCache) {
                start = integer(
                    get(collectionItem(get(ranges[first].Get(), L"Paragraphs").Get(), 1).Get(), L"Range").Get(),
                    L"Start");
                end =
                    integer(get(collectionItem(get(ranges[last - 1].Get(), L"Paragraphs").Get(), 1).Get(), L"Range")
                                .Get(),
                            L"End") -
                    1;
            }
            auto range = docRange(document, start, end);
            std::vector<std::wstring> batch;
            const auto object = std::lower_bound(boundaries.begin(), boundaries.end(), start);
            const auto package = (object == boundaries.end() || *object >= end)
                                     ? std::make_shared<const std::wstring>(text(range.Get(), L"WordOpenXML"))
                                     : nullptr;
            if (package && ommlSourcesFromBodyXml(*package, last - first, batch, inputCache) &&
                (inputCache || (batch.front() == ommlSource(ranges[first].Get()) &&
                                batch.back() == ommlSource(ranges[last - 1].Get())))) {
                std::move(batch.begin(), batch.end(), snapshot.begin() + first);
                batched = true;
                if (inputPackages)
                    std::fill(inputPackages->begin() + first, inputPackages->begin() + last, package);
                std::printf(inputCache ? "OMML_INPUT_BATCH COUNT=%zu\n" : "OMML_SNAPSHOT_BATCH COUNT=%zu\n",
                            last - first);
            }
        }
        for (size_t i = first; i < last; ++i) {
            if (!batched && !inputCache)
                snapshot[i] = contentOnly ? ommlSource(ranges[i].Get()) : sourceSignature(ranges[i].Get());
            progress.advance();
        }
        first = last;
    }
    return snapshot;
}
std::vector<std::wstring>
nativeMathSnapshot(IDispatch* document, ConversionTimings& timings, bool contentOnly, bool reportProgress) {
    return readOmmlBatches(document, timings, contentOnly, reportProgress);
}
OmmlInputCache prepareOmmlInputs(IDispatch* document, ConversionTimings& timings, bool reportProgress) {
    // 转换输入与恢复原包成对保留；调用处不再用可选输出指针切换核验和输入准备。
    OmmlInputCache cache;
    cache.sources = readOmmlBatches(document, timings, true, reportProgress, &cache.packages);
    return cache;
}
std::vector<long> tableStructure(IDispatch* document, bool reportProgress) {
    std::vector<long> structure;
    auto tables = get(document, L"Tables");
    const auto count = integer(tables.Get(), L"Count");
    structure.push_back(count);
    StageProgress tablesProgress("TABLE_STRUCTURE", static_cast<size_t>(count), reportProgress);
    for (long index = 1; index <= count; ++index) {
        auto table = collectionItem(tables.Get(), index);
        auto cells = get(get(table.Get(), L"Range").Get(), L"Cells");
        const auto cellCount = integer(cells.Get(), L"Count");
        structure.push_back(cellCount);
        StageProgress cellsProgress("TABLE_CELLS", static_cast<size_t>(cellCount), reportProgress);
        for (long cell = 1; cell <= cellCount; ++cell) {
            auto item = collectionItem(cells.Get(), cell);
            structure.push_back(integer(item.Get(), L"RowIndex"));
            structure.push_back(integer(item.Get(), L"ColumnIndex"));
            cellsProgress.advance();
        }
        tablesProgress.advance();
    }
    return structure;
}

void BodyConversion::validateReverse(IDispatch* document,
                                     const ScanResult& before,
                                     std::vector<ItemOutcome>& outcomes,
                                     const std::wstring& body,
                                     const std::vector<long>& tables,
                                     const std::vector<std::wstring>& fields,
                                     const std::vector<std::wstring>& maths) {
    if (scanOptions.progress)
        std::puts("UI_PHASE VERIFY_BODY");
    require(text(get(document, L"Content").Get(), L"Text") == body &&
                tableStructure(document, scanOptions.progress) == tables && numbers.fields(document) == fields &&
                nativeMathSnapshot(document, timings, false, scanOptions.progress) == maths,
            "Reverse preserves body, table identities, fields and full OMML");
    bindReverseOutputs(document, before, outcomes, false);
}
void BodyConversion::validateBeforeSave(IDispatch* document,
                                        const ScanResult& before,
                                        const std::vector<ItemOutcome>& outcomes,
                                        const std::wstring& body,
                                        const std::vector<long>& tables,
                                        const std::vector<std::wstring>& fields,
                                        const std::vector<std::wstring>& maths) {
    if (scanOptions.progress)
        std::puts("UI_PHASE VERIFY_BODY");
    require(text(get(document, L"Content").Get(), L"Text") == body &&
                tableStructure(document, scanOptions.progress) == tables && numbers.fields(document) == fields,
            "Conversion preserves body, table identities and ordinary fields");
    long delta{}, removedMath{};
    for (size_t index = 0; index < outcomes.size(); ++index)
        if (outcomes[index].status == L"SUCCEEDED") {
            delta += before.reverse ? (before.items[index].delimiter == L"MATH_TYPE" ? -1 : 0) : 1;
            removedMath += before.items[index].ommlOrdinal != 0;
        }
    auto content = get(document, L"Content");
    if (scanOptions.progress)
        std::puts("UI_PHASE VERIFY_COUNTS");
    require(integer(get(content.Get(), L"InlineShapes").Get(), L"Count") == before.inlineShapes + delta &&
                integer(get(content.Get(), L"Fields").Get(), L"Count") ==
                    before.fields + delta + numbers.summary.addedFields &&
                integer(get(content.Get(), L"OMaths").Get(), L"Count") == before.nativeMath - removedMath &&
                integer(get(content.Get(), L"Revisions").Get(), L"Count") == before.revisions &&
                integer(get(content.Get(), L"ContentControls").Get(), L"Count") == before.controls &&
                integer(get(document, L"Footnotes").Get(), L"Count") +
                        integer(get(document, L"Endnotes").Get(), L"Count") ==
                    before.noteReferences,
            "Conversion object and excluded boundary counts");
    if (before.reverse)
        require(nativeMathSnapshot(document, timings, false, scanOptions.progress) == maths,
                "Conversion preserves full OMML");
    if (before.bodyOmml)
        require(nativeMathSnapshot(document, timings, true, scanOptions.progress) == maths,
                "Unconverted OMML contents and order preserved");
}

// 只在完整核验路径读取落盘部件，保留该快照供额外区域核验复用。
void BodyConversion::validateSavedPackage(const std::wstring& candidate,
                                          const PackageState& originalPackage,
                                          BodyResult& result) const {
    auto& afterPackage = result.package;
    const auto& outcomes = result.outcomes;
    const bool guiWorker = scanOptions.progress, reverse = options.reverse;
    std::puts("UI_PHASE PACKAGE_VERIFY");
    afterPackage = inspectPackage(candidate, "SAVED_PARTS", false, scanOptions.progress);
    std::puts("UI_PHASE PACKAGE_COMPARE");
    requireContains(afterPackage.otherEmbeddings, originalPackage.otherEmbeddings,
                    "Unconverted embedded packages stay byte-identical");
    if (reverse) {
        auto retained = originalPackage;
        const std::set<std::vector<unsigned char>> knownNative(originalPackage.equations.begin(),
                                                               originalPackage.equations.end()),
            knownMedia(originalPackage.media.begin(), originalPackage.media.end());
        for (const auto& outcome : outcomes)
            if (outcome.status == L"SUCCEEDED" && !outcome.native.empty()) {
                // 多个逻辑对象可共用一个包部件；核对来源，但每个物理资产至多扣到零。
                require(knownNative.count(outcome.native) != 0,
                        "Exported native stream belonged to original package");
                const auto native = std::find(retained.equations.begin(), retained.equations.end(), outcome.native);
                if (native != retained.equations.end())
                    retained.equations.erase(native);
                for (const auto& preview : outcome.removedPreviews) {
                    require(knownMedia.count(preview) != 0,
                            "Removed equation preview belonged to original package");
                    const auto media = std::find(retained.media.begin(), retained.media.end(), preview);
                    if (media != retained.media.end())
                        retained.media.erase(media);
                }
            }
        // Word 可保留共享部件或为剩余对象复制它；逻辑对象数已逐式核验，包资产只允许原字节。
        require(std::all_of(afterPackage.equations.begin(), afterPackage.equations.end(),
                            [&](const auto& value) { return knownNative.count(value) != 0; }),
                "Saved reverse native streams come from original package");
        require(std::all_of(afterPackage.media.begin(), afterPackage.media.end(),
                            [&](const auto& value) { return knownMedia.count(value) != 0; }),
                "Saved reverse media come from original package");
        requireContains(afterPackage.equations, retained.equations,
                        "All retained native streams stay byte-identical");
        requireContains(afterPackage.media, retained.media,
                        "Ordinary media and retained previews stay byte-identical");
    } else {

        requireContains(afterPackage.equations, originalPackage.equations,
                        "Every existing Equation Native stream stays byte-identical");
        requireContains(afterPackage.media, originalPackage.media,
                        "Every existing image and equation preview stays byte-identical");
        // 直接读取磁盘上的所有 MTEF，精确核对新公式内容与样式，正常任务无需再次激活 OLE。
        std::vector<std::vector<unsigned char>> savedNative, expectedNative;
        StageProgress packageProgress(
            "PACKAGE_NATIVE", afterPackage.equations.size() + originalPackage.equations.size() + outcomes.size(),
            guiWorker);
        for (const auto& equation : afterPackage.equations) {
            savedNative.push_back(nativePayload(equation));
            packageProgress.advance();
        }
        for (const auto& equation : originalPackage.equations) {
            expectedNative.push_back(nativePayload(equation));
            packageProgress.advance();
        }
        for (const auto& outcome : outcomes) {
            if (outcome.status == L"SUCCEEDED")
                expectedNative.push_back(outcome.native);
            packageProgress.advance();
        }
        if (guiWorker)
            std::puts("UI_PHASE PACKAGE_COMPARE");
        require(savedNative.size() == expectedNative.size(),
                "Saved native stream increment equals successful targets");
        requireContains(savedNative, expectedNative,
                        "Every saved MTEF payload matches original or converted bytes including duplicates");
    }
}
