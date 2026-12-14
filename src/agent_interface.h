// 轻量查询不启动 COM；Skill 通过包内相对路径调用程序。
#pragma once
#include "app_version.h"
#ifdef DOCX_MATH_AGENT
#define DMTB_STRINGIFY_RAW(x) #x
#define DMTB_STRINGIFY(x) DMTB_STRINGIFY_RAW(x)
#endif

inline int agentDescribe(int argc,wchar_t** argv) {
    if(argc!=3||std::wstring(argv[2])!=L"--json"){
        std::puts("{\"Status\":\"FAILED\",\"ErrorCode\":\"INVALID_ARGUMENT\",\"Message\":\"Use --describe --json\"}");return 2;
    }
    std::puts("{\"Application\":\"DocxMathTypeBatch\",\"Version\":\"" DMTB_VERSION "\",\"CliContractVersion\":" DMTB_CLI_CONTRACT ",\"ReportSchemaVersion\":1,"
#ifdef DOCX_MATH_AGENT
        "\"Engine\":\"DocxMathTypeEngine\",\"SkillVersion\":\"" DMTB_STRINGIFY(DMTB_SKILL_VERSION) "\",\"Headless\":true,"
        "\"Actions\":[\"convert\",\"reverse\",\"number\",\"audit\",\"scan\",\"query\",\"batch\"],\"NumberingModes\":[\"smart\",\"rebuild\",\"manual\"],"
#endif
        "\"Platform\":\"windows-x64\",\"DocumentFormats\":[\"doc\",\"docx\"],\"Directions\":[\"ToMathType\",\"ToLatex\"],\"Scopes\":[\"all\",\"inline\",\"display\"],"
        "\"BodyOmmlDefault\":true,\"OptionalOmmlConversion\":true,\"TargetedBodyConversion\":true,\"ExperimentalFastConversion\":true,\"ConversionModes\":[\"Standard\",\"Fast\",\"Ultra\"],\"UltraScope\":\"BODY_LATEX_OMML_FIXED_SIZE\",\"UltraReverse\":true,\"ExperimentalRegions\":[\"tables\",\"textboxes\",\"headers\",\"notes\"],"
        "\"ReportStatuses\":[\"COMPLETE\",\"PARTIAL\"],\"Cancellation\":\"STOP_FILE\",\"Timeout\":\"NO_PROGRESS\"}");return 0;
}
inline int agentHelp() {
#ifdef DOCX_MATH_AGENT
    std::puts("DocxMathTypeEngine " DMTB_VERSION " (Windows x64)\n"
        "--describe --json  Show engine capabilities\n"
        "--request <path|->  Read a UTF-8 JSON request from a file or stdin. Output is JSON Lines.\n"
        "Actions: convert, reverse, scan, number, audit, query, batch. See references/cli.md.\n"
        "Example: {\"action\":\"number\",\"input\":\"thesis.docx\",\"output\":\"numbered.docx\",\"numbering\":{\"mode\":\"smart\"}}");
#else
    std::puts("DocxMathTypeBatch " DMTB_VERSION " (Windows x64)\n"
        "No arguments: open the graphical interface.\n"
        "--describe --json: query identity and CLI contract without starting Word.\n"
        "--worker-convert <input> <new-output> <new-report.json> <paragraph|size=pt> <stop.flag> [options]\n"
        "--worker-reverse <input> <new-output> <new-report.json> <bracket|dollar> <stop.flag> [options]\n"
        "--worker-scan <input> <new-report.json> <forward|reverse> <stop.flag> [--exact-targets]\n"
        "Input and output use the same format: DOCX or Word 97-2003 DOC. DOC requires desktop Word.\n"
        "  --instant=rebuild-numbers: rebuild standalone body MathType right numbers without formula conversion.\n"
        "    --recognize-headings: match body headings to the chapter (#C) and section (#S) fields used by the number format.\n"
        "    --link-text-references: bind unambiguous typed equation references to Word REF fields during rebuild.\n"
        "  --preserve-manual-numbers: keep typed equation labels for a later rebuild during forward conversion without --numbers.\n"
        "    Rebuild defaults to (#C1-#E1), e.g. (1-1). --number-format overrides it. Start values come from document fields.\n"
        "  --keep-right-numbers: keep existing equation numbers and references in a reverse export (default: remove numbers).\n"
        "Options: --scope=all|inline|display --numbers --number-custom\n"
        "  --number-format=(#E1) --number-start=1 --number-chapter=1 --number-section=1\n"
        "  --inline-spacing=follow --display-spacing=follow\n"
        "  --skip-omml: preserve Word equations in the body and enabled extra regions; convert LaTeX only.\n"
        "  --target-list-file=<path>: standard forward body targets from --exact-targets scan; no numbering or paragraph reformatting.\n"
        "  --experimental-tables --experimental-textboxes --experimental-headers --experimental-notes\n"
        "  --experimental-fast: save without pre/post content, layout or package verification (may contain errors).\n"
        "  --ultra: forward body LaTeX/OMML at fixed size=pt, or reverse body MathType to LaTeX with bracket/dollar and optional --keep-right-numbers. No formula verification.\n"
        "OMML is included by default in forward conversion. Reverse always preserves OMML. Extra regions only replace formulas.\n"
        "Scan covers the basic body only. Output/report paths must be new.\n"
        "Exit 0 requires reading COMPLETE/PARTIAL in the report. ConversionMode Fast/Ultra means unverified output.\n"
        "Exit 124: idle timeout; 125: service lost; 126: recovery required; 127: cancelled.\n"
        "Create the stop file to cancel and wait for supervision cleanup.");
#endif
    return 0;
}
