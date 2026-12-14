// 标准和快速模式共用一次正文转换会话。各个阶段只操作所属文档及本次计时。
#pragma once
#include "body_conversion.h"
#include "ultra_conversion.h"
#include "instant_options.h"
#include "body_numbering.h"
#include "equation_styles.h"
#include "equation_import.h"
#include "omml_adapter.h"
#include "scan_file.h"
#include "conversion_timing.h"
#include <map>
#include <set>
#include <tuple>
#include <functional>

struct OmmlInputCache {
    std::vector<std::wstring> sources;
    std::vector<std::shared_ptr<const std::wstring>> packages;
};
OmmlInputCache prepareOmmlInputs(IDispatch* document, ConversionTimings& timings, bool reportProgress);
std::vector<std::wstring> nativeMathSnapshot(IDispatch* document,
                                             ConversionTimings& timings,
                                             bool contentOnly = false,
                                             bool reportProgress = false);
std::vector<long> tableStructure(IDispatch* document, bool reportProgress = false);
void requireDisplayLayout(IDispatch* document, IDispatch* range);
ScanResult
scanReverseDocumentWithAssets(IDispatch* document, const ScanOptions& options, std::map<long, NativeAsset>* assets);

// 原生显示布局按文档初始化一次；宽度只在实际节变化时重新读取，不加载交互宏。
struct DisplayLayout {
    IDispatch* document{};
    bool stylePresent{}, addRightNumbers{};
    EquationNumbering numbering;
    bool singleSection{};
    ComPtr<IDispatch> style;
    std::map<long, double> widths;
    std::map<std::wstring, ComPtr<IDispatch>> formats;
    void apply(IDispatch* range, const std::wstring* sourceXml = nullptr);
};
struct BodyRangeError : std::runtime_error {
    ScanItem item;
    BodyRangeError(const ScanItem& source, const std::exception& error)
        : std::runtime_error(error.what()), item(source) {}
};
inline ItemOutcome failedPreserved(const ScanItem& item, const std::exception& error) {
    const std::string message = error.what();
    std::printf("ITEM_PREPARATION_PRESERVED %s\n", message.c_str());
    return {item.span, L"FAILED_PRESERVED", std::wstring(message.begin(), message.end())};
}
struct FinishedBodyEquations {
    // 按字号、行内／行外、导入格式和完整输入定位本轮已成功的对象。
    const std::vector<ItemOutcome>& outcomes;
    std::map<std::tuple<double, bool, short, std::wstring>, size_t> sources;
    size_t hits{};
};
// 一份作业固定使用同一份输入、副本和服务会话。每次重试单独建立缓存和核验快照。
struct BodyJob {
    WordSession& word;
    MathTypeApi& api;
    const std::wstring& input;
    const std::wstring& candidate;
    const std::wstring& style;
    const PackageState& originalPackage;
    const ExperimentalOptions& regions;
    const std::wstring& sizePreferencePath;
    bool& sizePreferenceOwned;
    bool& previewOwned;
};

struct BodySnapshot {
    std::vector<long> tables;
    std::vector<std::wstring> fields, maths, gaps;
    std::vector<std::vector<unsigned char>> existingAssets;
    void captureText(IDispatch* document, const ScanResult& scan, bool progress);
    std::wstring expectedText(const BodyResult& result) const;
    void retainUnconvertedMath(const BodyResult& result);
};
class FormulaCache;

class BodyConversion {
    const BodyJob& job;
    std::vector<ScanItem> skippedBody;
    std::vector<ProcessingIssue> recoveryIssues;

    void runAttempt(BodyResult& result);
    BodySnapshot captureStructure(ScanResult& scan);
    void executeFormulas(BodyResult& result, const BodySnapshot& snapshot, FormulaCache& cache);
    void executeItem(
        BodyResult& result, size_t index, const BodySnapshot& snapshot, FormulaCache& cache, DisplayLayout& layout);
    bool preserveSkippedItem(const ScanItem& item, ItemOutcome& outcome, const BodySnapshot& snapshot) const;
    void requestTestStop();
    void recoverBody(const BodyRangeError& error);
    bool applyNumbering(BodyResult& result, const BodySnapshot& snapshot);
    void verifyBeforeSave(BodyResult& result,
                          const BodySnapshot& snapshot,
                          const std::wstring& expected,
                          bool ordinalsBound);
    void finishBody(BodyResult& result, const BodySnapshot& snapshot, const std::wstring& expected);
    void reopenReadOnly(const BodySnapshot& snapshot);
    void validateReopened(BodyResult& result,
                          const BodySnapshot& snapshot,
                          const std::wstring& expected,
                          const ExportedFormulas& exported);
    bool cleanExport(const ExportedFormulas& exported, BodyResult& result);
    void convertRegions(BodyResult& result);
    void finishRegions(BodyResult& result);
    void shutdownWord();
    const BodyOptions& options;
    ConversionTimings& timings;
    ScanOptions scanOptions;
    NativeNumberingSession numbers;
    bool batchSavedNative{};
    std::vector<SourcePosition> originalPositions;
    bool positionsCaptured{};
    bool isStopping() const;
    size_t scanBody(IDispatch* document,
                    const std::wstring& input,
                    const ExperimentalOptions& experimentalOptions,
                    BodyResult& result,
                    std::map<long, NativeAsset>& reverseAssets);
    void validateSavedPackage(const std::wstring& candidate,
                              const PackageState& originalPackage,
                              BodyResult& result) const;
    ItemOutcome reverseOne(MathTypeApi& api,
                           WordSession& word,
                           const ScanItem& item,
                           bool dollar,
                           bool selfTest,
                           bool abortTest,
                           const std::function<std::wstring()>& expectedText,
                           std::map<long, NativeAsset>& scannedAssets,
                           long beforeEnd,
                           long& resultingEnd);
    void validateReverse(IDispatch* document,
                         const ScanResult& before,
                         std::vector<ItemOutcome>& outcomes,
                         const std::wstring& body,
                         const std::vector<long>& tables,
                         const std::vector<std::wstring>& fields,
                         const std::vector<std::wstring>& maths);
    void bindReverseOutputs(IDispatch* document,
                            const ScanResult& before,
                            std::vector<ItemOutcome>& outcomes,
                            bool numbersRemoved);
    ItemOutcome convertOne(MathTypeApi& api,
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
                           const std::wstring* cachedSource = nullptr,
                           const std::wstring* cachedPackage = nullptr);
    ItemOutcome formatExistingDisplay(WordSession& word,
                                      const ScanItem& item,
                                      DisplayLayout& layout,
                                      const std::vector<std::vector<unsigned char>>& assets,
                                      long before,
                                      long& resultingEnd);
    void bindShapeOrdinals(IDispatch* document, std::vector<ItemOutcome>& outcomes);
    void validateBeforeSave(IDispatch* document,
                            const ScanResult& before,
                            const std::vector<ItemOutcome>& outcomes,
                            const std::wstring& body,
                            const std::vector<long>& tables,
                            const std::vector<std::wstring>& fields,
                            const std::vector<std::wstring>& maths);
    void validateDocument(MathTypeApi& api,
                          IDispatch* document,
                          const ScanResult& before,
                          std::vector<ItemOutcome>& outcomes,
                          const std::wstring& expectedBody,
                          const std::vector<long>& tables,
                          const std::vector<std::wstring>& fields,
                          const std::vector<std::wstring>& maths,
                          bool reopen,
                          bool readback = true,
                          std::vector<LayoutWarning>* layoutWarnings = nullptr);

public:
    BodyConversion(const BodyJob& request, const BodyOptions& value, ConversionTimings& taskTimings)
        : job(request), options(value), timings(taskTimings), scanOptions(value.scan),
          numbers(value.numbering, value.scan.progress) {}
    BodyResult run();
};
