// 每次打开工作副本都创建独立的样式、输入和已完成公式缓存。重建副本时不复用上次的 Word 对象。
#pragma once
#include "conversion/body_session.h"

class FormulaCache {
    const BodyJob& job;
    const BodyOptions& options;
    std::string preferences, globalPrefs;
    std::map<double, std::string> sizePrefs;
    OmmlInputCache fastInputs;
    long sourceEnd{};
    bool needsMathType{};
    double pointsFor(const ScanItem& item) const;

public:
    struct Style {
        double points{};
        std::vector<unsigned char> native;
        BlankEquationTemplate blank;
    };
    struct Input {
        const std::wstring* source{};
        const std::wstring* package{};
    };
    FinishedBodyEquations finished;
    std::map<long, NativeAsset> reverseAssets;
    ComPtr<IXSLTemplate> stylesheet;
    size_t total{};

    FormulaCache(const BodyJob& request, const BodyOptions& value, const std::vector<ItemOutcome>& outcomes)
        : job(request), options(value), finished{outcomes, {}} {}
    void prepare(const ScanResult& scan, ConversionTimings& timings);
    const Style& styleFor(const ScanItem& item);
    Input inputFor(const ScanResult& scan, const ScanItem& item) const;
    void closeTemplates();
    void verifyDefaults() const;

private:
    std::map<std::pair<double, bool>, Style> styles;
};
