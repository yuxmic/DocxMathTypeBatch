// 极速正文转换：调用方负责私有副本、任务互斥及最终发布。
#pragma once
#include <string>
#include <memory>
#include <vector>
struct MathTypeApi;
struct ConversionTimings;
struct InstantOptions;
struct InstantResult;
struct ConversionCheckpoint;
struct UltraOptions {double points{12};bool numbers{},progress{},reverse{},dollar{},keepRightNumbers{};std::wstring stopFile;};
struct UltraProblem {size_t bodyBlock{};std::wstring source,reason;bool rejected{};};
struct UltraResult {size_t targets{},succeeded{},failed{},remaining{},numbersAdded{},texTargets{},ommlTargets{},cacheHits{},ommlTexImports{},ommlMathmlImports{},exported{},normalized{};std::vector<UltraProblem> problems;};
UltraResult convertUltra(MathTypeApi& api,const std::wstring& candidate,const UltraOptions& options,ConversionTimings& timings);
bool processInstantPackage(const std::wstring& candidate,const InstantOptions& options,InstantResult& result);
// 只有实际清除了编号才生成工作副本，原始副本供 Word 定位原文公式。
std::unique_ptr<ConversionCheckpoint> unnumberedExportCopy(const std::wstring& candidate);
// 只解析 XML 的开发断言，不启动 Office 或 MathType。
void ultraXmlSelfTest();
