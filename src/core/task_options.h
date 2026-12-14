// 工作进程只接收校验后的请求。桌面程序与无界面引擎使用同一套基础选项。
#pragma once
#include "body_conversion.h"
#include "instant_options.h"
#include "ultra_conversion.h"
#ifdef DOCX_MATH_AGENT
#include "agent_numbering.h"
#endif

struct ConversionTask {
    BodyOptions options;
    InstantOptions instant;
    ExperimentalOptions regions;
    std::wstring input, output, report, eqp, install;
    std::string targetSourceSha;
    bool ultra{};
#ifdef DOCX_MATH_AGENT
    AgentNumberPlan plan;
#else
    bool linkTextReferences{};
#endif
    bool immediate() const { return instant.action != InstantAction::None; }
};

bool parseTaskMode(int argc, wchar_t** argv, BodyOptions& options);
void parseTaskOptions(int argc, wchar_t** argv, ConversionTask& task);
