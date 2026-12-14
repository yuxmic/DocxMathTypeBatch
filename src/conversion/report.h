// GUI 和 JSON 共用最终计数。拒绝项未进入转换目标，失败项按是否已验证原式分开统计。
#pragma once
#include <string>

struct BodyOptions;
struct BodyResult;
struct UltraOptions;
struct UltraResult;

struct ConversionSummary {
    size_t targets{}, succeeded{}, failed{}, unverified{}, unattempted{}, rejected{};
    bool hasIssues{};
    const char* status() const;
    std::string json() const;
    void notify() const;
};

ConversionSummary summarize(const BodyOptions& options, const BodyResult& body);
ConversionSummary summarize(const UltraOptions& options, const UltraResult& result);
std::string outcomeReport(const std::wstring& input,
                          const std::wstring& output,
                          const std::wstring& eqp,
                          const BodyOptions& options,
                          const BodyResult& body,
                          const ConversionSummary& summary);
std::string ultraReport(const std::wstring& input,
                        const std::wstring& output,
                        const UltraOptions& options,
                        const UltraResult& result,
                        const ConversionSummary& summary);
