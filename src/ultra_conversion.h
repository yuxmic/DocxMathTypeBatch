// 极速正文转换：调用方负责私有副本、任务互斥及最终发布。
#pragma once
#include <string>
#include <map>
#include <vector>
struct MathTypeApi;
struct ConversionTimings;
struct InstantOptions;
struct InstantResult;
// 只允许清理本次成功导出的正文公式。相同文本有多个来源时按实际出现次数核对。
using ExportedFormulas=std::map<std::wstring,size_t>;
struct UltraOptions {double points{12};bool numbers{},progress{},reverse{},dollar{},keepRightNumbers{},preserveManualNumbers{};std::wstring stopFile;};
struct UltraProblem {size_t bodyBlock{};std::wstring source,reason;bool rejected{};};
struct UltraResult {
    size_t targets{},succeeded{},failed{},remaining{},numbersAdded{},texTargets{},ommlTargets{},cacheHits{};
    size_t ommlTexImports{},ommlMathmlImports{},exported{},normalized{};
    size_t numbersRemoved{},referencesFrozen{};
    std::vector<UltraProblem> problems;
    bool partial() const {return remaining||failed||!problems.empty();}
};
UltraResult convertUltra(MathTypeApi& api,const std::wstring& candidate,const UltraOptions& options,ConversionTimings& timings);
bool processInstantPackage(const std::wstring& candidate,const InstantOptions& options,InstantResult& result);
InstantResult removeExportedNumbers(const std::wstring& candidate,const ExportedFormulas& exported);
#ifdef DOCX_MATH_XML_TESTS
void ultraXmlSelfTest();
#endif
