// 只复用已经成功准备的模板。批量读取的 OMML 必须独占原段落才能直接使用。
#include "conversion/formula_cache.h"

void FormulaCache::prepare(const ScanResult& scan, ConversionTimings& timings) {
    const bool reverse = options.reverse, guiWorker = options.scan.progress;
    auto& api = job.api;
    const auto& eqp = job.style;
    const bool followSize = eqp == L"paragraph", fixedSize = eqp.rfind(L"size=", 0) == 0;
    // 单式完整段落才用批量输入，行内/跨段及有歧义结构保留原先的读取和恢复路径。
    const bool cacheOmml = options.scan.fast && !reverse &&
                           std::any_of(scan.items.begin(), scan.items.end(), [](const ScanItem& item) {
                               return item.ready && item.ommlOrdinal && item.display;
                           });
    fastInputs = cacheOmml ? prepareOmmlInputs(job.word.document.Get(), timings, guiWorker) : OmmlInputCache();
    sourceEnd = fastInputs.sources.empty() ? 0 : integer(get(job.word.document.Get(), L"Content").Get(), L"End");
    std::puts("UI_PHASE INITIALIZING");
    needsMathType = total > 0;
    if (needsMathType && !api.initialized) {
        if (guiWorker)
            std::puts("UI_PHASE CONNECTING_MATHTYPE");
        require(api.init(0, 10) > 0, "MathType initialization");
        api.initialized = true;
        taskMathTypeConnected();
    }
    if (needsMathType && guiWorker)
        std::puts("UI_PHASE READING_PREFERENCES");
    preferences = reverse || followSize || fixedSize || !needsMathType ? std::string() : loadPrefs(api, eqp);
    globalPrefs = needsMathType && !options.scan.fast ? readDefaultPrefs(api) : std::string();
}

double FormulaCache::pointsFor(const ScanItem& item) const {
    if (job.style == L"paragraph")
        return item.points;
    return job.style.rfind(L"size=", 0) == 0 ? options.requestedPoints : 0;
}

const FormulaCache::Style& FormulaCache::styleFor(const ScanItem& item) {
    const double points = pointsFor(item);
    require(!conversionFault(L"DOCX_MATH_BODY_FAULT", std::to_wstring(item.paragraph), L"PREPARE"),
            "Injected formula style preparation failure");
    auto& style = styles[{points, item.display}];
    if (!style.native.empty())
        return style;
    if (options.scan.progress)
        std::puts("UI_PHASE FORMULA_STYLE");
    if (points != 0 && sizePrefs.find(points) == sizePrefs.end()) {
        sizePrefs[points] = sizedPreferences(job.api, points, job.sizePreferencePath, job.sizePreferenceOwned);
    }
    const auto& settings = points == 0 ? preferences : sizePrefs.at(points);
    style.points = points;
    style.native = emptyEquation(job.api, job.word, &settings, item.display, options.scan.fast, &style.blank);
    return style;
}

FormulaCache::Input FormulaCache::inputFor(const ScanResult& scan, const ScanItem& item) const {
    if (!item.ommlOrdinal || !item.display || fastInputs.sources.empty() || item.paragraph <= 0)
        return {};
    const auto paragraph = static_cast<size_t>(item.paragraph - 1);
    const auto end = paragraph + 1 < scan.paragraphStarts.size() ? scan.paragraphStarts[paragraph + 1] : sourceEnd;
    const auto index = static_cast<size_t>(item.ommlOrdinal - 1);
    const auto& source = fastInputs.sources.at(index);
    if (source.empty() || item.span.start != scan.paragraphStarts[paragraph] || item.span.end != end - 1)
        return {};
    return {&source, fastInputs.packages.at(index).get()};
}

void FormulaCache::closeTemplates() {
    finished.sources.clear();
    for (auto& entry : styles)
        entry.second.blank.close();
}

void FormulaCache::verifyDefaults() const {
    if (needsMathType && !options.scan.fast)
        require(readDefaultPrefs(job.api) == globalPrefs, "Global MathType defaults unchanged");
}
