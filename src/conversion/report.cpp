// 两种后端只负责收集各自的原始结果，交付状态和用户可见的计数从同一份汇总生成。
#include "conversion/report.h"
#include "body_conversion.h"
#include "equation_styles.h"
#include "app_version.h"
#include "ultra_conversion.h"

const char* ConversionSummary::status() const {
    return failed || unattempted || rejected || hasIssues ? "PARTIAL" : "COMPLETE";
}
std::string ConversionSummary::json() const {
    require(targets == succeeded + failed + unattempted && unverified <= failed,
            "Inconsistent conversion counters");
    return std::string("\"Status\":\"") + status() + "\",\"Targets\":" + std::to_string(targets) +
           ",\"Succeeded\":" + std::to_string(succeeded) + ",\"FailedUnverified\":" + std::to_string(unverified) +
           ",\"FailedPreserved\":" + std::to_string(failed - unverified) +
           ",\"NotAttempted\":" + std::to_string(unattempted) +
           ",\"RejectedPreserved\":" + std::to_string(rejected);
}
void ConversionSummary::notify() const {
    std::printf("UI_CONVERT_SUMMARY %s %zu %zu %zu %zu %zu\n", status(), targets, succeeded, failed, unattempted,
                rejected);
}
ConversionSummary summarize(const BodyOptions& options, const BodyResult& body) {
    ConversionSummary counts;
    for (size_t i = 0; i < body.outcomes.size(); ++i) {
        const auto& item = body.scan.items[i];
        if (!selectedBodyItem(options, item) || item.existingDisplay || item.existingReference)
            continue;
        if (!item.ready) {
            ++counts.rejected;
            continue;
        }
        const auto& result = body.outcomes[i];
        ++counts.targets;
        counts.succeeded += result.status == L"SUCCEEDED";
        counts.failed += failedOutcome(result);
        counts.unverified += result.status == L"FAILED_UNVERIFIED";
        counts.unattempted += result.status == L"NOT_ATTEMPTED";
    }
    const auto& extra = body.experimental;
    counts.targets += extra.succeeded + extra.failed + extra.unattempted;
    counts.succeeded += extra.succeeded;
    counts.failed += extra.failed;
    counts.unverified += extra.failedUnverified;
    counts.unattempted += extra.unattempted;
    counts.rejected += extra.rejected;
    counts.hasIssues = !body.issues.empty() || !extra.issues.empty();
    return counts;
}
ConversionSummary summarize(const UltraOptions& options, const UltraResult& result) {
    ConversionSummary counts;
    counts.targets = result.targets;
    counts.succeeded = result.succeeded;
    counts.failed = result.failed;
    counts.unverified = options.reverse ? 0 : result.failed;
    for (const auto& problem : result.problems)
        counts.rejected += problem.rejected;
    counts.hasIssues = result.remaining > 0;
    return counts;
}

std::string outcomeReport(const std::wstring& input,
                          const std::wstring& output,
                          const std::wstring& eqp,
                          const BodyOptions& options,
                          const BodyResult& body,
                          const ConversionSummary& summary) {
    const auto& scan = body.scan;
    const auto& outcomes = body.outcomes;
    const auto& experimental = body.experimental;
    const auto& issues = body.issues;
    const bool fullReadback = options.selfTest;
    std::string json =
        "{\n  \"SchemaVersion\":1, \"Application\":\"DocxMathTypeBatch\", \"ApplicationVersion\":\"" DMTB_VERSION
        "\", \"CliContractVersion\":" DMTB_CLI_CONTRACT ", \"Scope\":" +
        quote(experimental.enabled ? L"BODY_WITH_EXPERIMENTAL_EXTENSIONS" : L"MAIN_STORY_BODY_ONLY") +
        ", \"Positions\":" +
        quote(options.scan.fast ? L"WORD_WORKING_COPY_UNVERIFIED" : L"WORD_SNAPSHOTS_BEFORE_AND_AFTER") + ",\n";
    if (options.scan.exactTargets)
        json += "  \"TargetedBodyConversion\":true, \"UnselectedFormulas\":" +
                std::to_string(scan.items.size() - options.targets.size()) + ",\n";
    json += "  \"ConversionMode\":\"" + std::string(options.scan.fast ? "Fast" : "Standard") +
            "\", \"FastConversion\":" + std::string(options.scan.fast ? "true" : "false") + ",\n";
    json +=
        "  \"ConvertOmml\":" + std::string(!options.reverse && options.scan.convertOmml ? "true" : "false") + ",\n";
    json += "  \"EquationMode\":" +
            quote(options.scan.scope == EquationScope::Inline    ? L"Inline"
                  : options.scan.scope == EquationScope::Display ? L"Display"
                                                                 : L"All") +
            ", \"NumbersAdded\":" + std::to_string(body.numbering.inserted) + ",\n";
    const auto displays = std::count_if(outcomes.begin(), outcomes.end(), [](const ItemOutcome& item) {
        return item.status == L"EXISTING_FORMATTED";
    });
    json += "  \"NumbersUpdated\":" + std::to_string(body.numbering.updated) +
            ", \"NumberReferencesUpdated\":" + std::to_string(body.numbering.referencesUpdated) +
            ", \"ExistingDisplaysFormatted\":" + std::to_string(displays) + ",\n";
    json += "  \"InlineSpacing\":" + quote(spacingArgument(options.inlineSpacing)) +
            ", \"DisplaySpacing\":" + quote(spacingArgument(options.displaySpacing)) +
            ", \"NumberFormat\":" + quote(options.numbering.format) + ",\n";
    json += "  \"SavedNativeBatch\":" + std::string(body.savedNative ? "true" : "false") + ",\n";
    json +=
        "  \"Input\":" + quote(input) + ", \"Output\":" + quote(output) + ", \"Preferences\":" + quote(eqp) + ",\n";
    if (scan.reverse) {
        // 实验位置的反向目标均为 MathType，计数口径与 Succeeded 一致。
        size_t exported = experimental.succeeded, normalized{};
        json += "  \"NumbersRemoved\":" + std::to_string(body.numbering.removed) +
                ", \"NumberReferencesFrozen\":" + std::to_string(body.numbering.referencesFrozen) + ",\n";
        for (size_t index = 0; index < outcomes.size(); ++index)
            if (outcomes[index].status == L"SUCCEEDED") {
                if (scan.items[index].delimiter == L"MATH_TYPE")
                    ++exported;
                else
                    ++normalized;
            }
        json += "  \"Direction\":\"REVERSE\", \"KeepRightNumbers\":" +
                std::string(options.keepRightNumbers ? "true" : "false") + ", \"DisplayDelimiter\":" + quote(eqp) +
                ", \"ExportedMathType\":" + std::to_string(exported) +
                ", \"NormalizedLatex\":" + std::to_string(normalized) + ",\n";
    }
    json += "  " + summary.json() + ", \"ExistingMathType\":" + std::to_string(scan.existingMathType) + ",\n";
    json += "  \"Validation\":\"" +
            std::string(options.scan.fast ? "SKIPPED_EXPERIMENTAL_FAST"
                        : scan.reverse    ? "NATIVE_TRANSLATOR_CONTENT_RESIDUALS_OMML_PACKAGE_AND_WORD_REOPEN"
                                          : "SAVED_NATIVE_BYTES_STYLE_RESIDUALS_PACKAGE_AND_WORD_REOPEN") +
            "\", \"MathematicalEquivalenceVerified\":false,\n";
    json += "  \"FullDevelopmentReadback\":" + std::string(fullReadback && !options.scan.fast ? "true" : "false") +
            ", \"ReopenedEquationActivations\":" +
            std::to_string(fullReadback && !options.scan.fast && !scan.reverse
                               ? summary.succeeded - experimental.succeeded
                               : 0) +
            ",\n";
    json += "  \"PostConversionScans\":" +
            std::to_string(options.scan.fast ? 0
                                             : (fullReadback ? 2 : 1) + (body.numbering.removed ? 1 : 0) +
                                                   (experimental.enabled && experimental.skipped.empty() ? 2 : 0)) +
            ",\n";
    if (options.legacyOutput)
        json += "  \"ValidationFormat\":\"DOCX_WORKING_COPY\", \"OutputFormat\":\"DOC\", "
                "\"LegacyOutputReopened\":true, \"LegacyBodyAndMathTypeVerified\":true, "
                "\"OriginalFileBytesUnchanged\":" +
                std::string(options.scan.fast ? "null" : "true") +
                ", \"ExistingNativeStreamsUnchanged\":null, \"ExistingMediaBytesPreserved\":null, "
                "\"WordReopenVerified\":" +
                std::string(options.scan.fast ? "false" : "true") + ",\n  \"Items\":[\n";
    else if (options.scan.fast)
        json += "  \"OriginalFileBytesUnchanged\":null, \"ExistingNativeStreamsUnchanged\":null, "
                "\"ExistingMediaBytesPreserved\":null, \"RetainedNativeStreamsUnchanged\":null, "
                "\"RetainedMediaBytesPreserved\":null, \"OMMLUnchanged\":null, \"WordReopenVerified\":false,\n  "
                "\"Items\":[\n";
    else
        json += scan.reverse
                    ? "  \"OriginalFileBytesUnchanged\":true, \"RetainedNativeStreamsUnchanged\":true, "
                      "\"RetainedMediaBytesPreserved\":true, \"OMMLUnchanged\":true, "
                      "\"WordReopenVerified\":true,\n  \"Items\":[\n"
                    : "  \"OriginalFileBytesUnchanged\":true, \"ExistingNativeStreamsUnchanged\":true, "
                      "\"ExistingMediaBytesPreserved\":true, \"WordReopenVerified\":true,\n  \"Items\":[\n";
    StageProgress reportItems("REPORT_ITEMS", outcomes.size() + experimental.items.size(), options.scan.progress);
    size_t written{};
    for (size_t index = 0; index < outcomes.size(); ++index) {
        const auto& item = scan.items[index];
        const auto& result = outcomes[index];
        if (item.existingDisplay || item.existingReference || !selectedBodyItem(options, item)) {
            reportItems.advance();
            continue;
        }
        const auto fullSize =
            result.native.empty() || scan.reverse ? std::string() : inspectStyle(result.native).sizes.at(0).second;
        json +=
            (written++ ? ",\n" : "") + std::string("    {\"Id\":") + std::to_string(index + 1) +
            ",\"InitialStart\":" + std::to_string(item.span.start) +
            ",\"InitialEnd\":" + std::to_string(item.span.end) +
            ",\"FinalStart\":" + std::to_string(result.finalSpan.start) +
            ",\"FinalEnd\":" + std::to_string(result.finalSpan.end) + ",\"Region\":\"" +
            (item.row ? "TABLE" : "BODY") + std::string("\",\"Row\":") + std::to_string(item.row) +
            ",\"Column\":" + std::to_string(item.column) + ",\"Display\":" + (item.display ? "true" : "false") +
            ",\"Status\":" + quote(result.status) + ",\"Reason\":" + quote(result.reason) + ",\"NativeFullSize\":" +
            (fullSize.empty() ? std::string("null") : quote(std::wstring(fullSize.begin(), fullSize.end()))) +
            ",\"AddedParagraphs\":" + std::to_string(result.addedParagraphs) + ",\"Source\":" + quote(item.source) +
            sourcePositionJson(item.position) +
            (scan.reverse ? ",\"Kind\":" + quote(item.delimiter == L"MATH_TYPE" ? L"MATH_TYPE" : L"LATEX") +
                                ",\"OutputText\":" + quote(result.outputText)
                          : ",\"Kind\":" + quote(item.ommlOrdinal ? L"OMML" : L"LATEX") +
                                ",\"FormattingApplied\":" + (result.status == L"SUCCEEDED" ? "true" : "false")) +
            "}";
        reportItems.advance();
    }
    for (const auto& item : experimental.items) {
        json += (written++ ? ",\n" : "") + item.json();
        reportItems.advance();
    }
    if (options.scan.progress)
        std::puts("UI_PHASE REPORT_DETAILS");
    StageProgress details("REPORT_DETAILS",
                          issues.size() + experimental.issues.size() + body.warnings.size() +
                              experimental.warnings.size() + 1,
                          options.scan.progress);
    json += "\n  ],\n  \"Issues\":[";
    size_t issueIndex{};
    for (const auto& issue : issues) {
        json += (issueIndex++ ? "," : "") + issue.json(options.scan.fast);
        details.advance();
    }
    for (const auto& issue : experimental.issues) {
        json += (issueIndex++ ? "," : "") + issue.json(options.scan.fast);
        details.advance();
    }
    const auto layoutScope =
        options.scan.exactTargets
            ? "CONVERTED_EQUATION_EXACT_LINE_SPACING"
            : "BODY_STANDALONE_DISPLAY_WIDTH_SINGLE_OR_EQUAL_COLUMNS_AND_CONVERTED_EQUATION_EXACT_LINE_SPACING";
    json += "],\n  \"LayoutWarningsChecked\":" +
            std::string(!options.scan.fast && !options.reverse ? "true" : "false") +
            ",\n  \"LayoutWarningScope\":\"" + layoutScope + "\",\n  \"Warnings\":[";
    size_t warningIndex{};
    for (const auto& warning : body.warnings) {
        json += (warningIndex++ ? "," : "") + warning.json();
        details.advance();
    }
    for (const auto& warning : experimental.warnings) {
        json += (warningIndex++ ? "," : "") + warning.json();
        details.advance();
    }
    json += "],\n  \"Experimental\":" + experimental.json(options.scan.fast) + "\n}\n";
    details.advance();
    return json;
}

std::string ultraReport(const std::wstring& input,
                        const std::wstring& output,
                        const UltraOptions& options,
                        const UltraResult& result,
                        const ConversionSummary& summary) {
    std::string json =
        "{\n\"SchemaVersion\":1,\"Application\":\"DocxMathTypeBatch\",\"ApplicationVersion\":\"" DMTB_VERSION
        "\",\"CliContractVersion\":" DMTB_CLI_CONTRACT;
    json +=
        ",\"Scope\":" + quote(options.reverse ? L"BODY_PARAGRAPHS_MATHTYPE_LATEX" : L"BODY_PARAGRAPHS_LATEX_OMML");
    json += ",\"ConversionMode\":\"Ultra\",\"FastConversion\":false,\"EquationMode\":\"All\",\"Validation\":"
            "\"NONE\",\"WordReopenVerified\":false,\"FullDevelopmentReadback\":false,"
            "\"ReopenedEquationActivations\":0,\"PostConversionScans\":0";
    json += legacyWordFile(input)
                ? ",\"WordStarted\":true,\"LegacyOutputReopened\":true,\"LegacyBodyAndMathTypeVerified\":true"
                : ",\"WordStarted\":false";
    json += ",\"Input\":" + quote(input) + ",\"Output\":" + quote(output);
    if (options.reverse) {
        json += ",\"Direction\":\"REVERSE\",\"ConvertOmml\":false,\"KeepRightNumbers\":" +
                std::string(options.keepRightNumbers ? "true" : "false");
        json += ",\"NumbersRemoved\":" + std::to_string(result.numbersRemoved) +
                ",\"NumberReferencesFrozen\":" + std::to_string(result.referencesFrozen);
        json += ",\"DisplayDelimiter\":" + quote(options.dollar ? L"dollar" : L"bracket") +
                ",\"ExportedMathType\":" + std::to_string(result.exported) +
                ",\"NormalizedLatex\":" + std::to_string(result.normalized);
    } else
        json += ",\"ConvertOmml\":true,\"Preferences\":" + quote(L"size=" + std::to_wstring(options.points));
    json += ",\"LaTeXTargets\":" + std::to_string(result.texTargets) +
            ",\"OMMLTargets\":" + std::to_string(result.ommlTargets) +
            ",\"AssetCacheHits\":" + std::to_string(result.cacheHits);
    json += ",\"OmmlTexImports\":" + std::to_string(result.ommlTexImports) +
            ",\"OmmlMathmlImports\":" + std::to_string(result.ommlMathmlImports);
    json += "," + summary.json();
    if (!options.reverse)
        json += ",\"RemainingOMML\":" + std::to_string(result.remaining);
    json += ",\"NumbersAdded\":" + std::to_string(result.numbersAdded) +
            ",\"NumbersUpdated\":0,\"OriginalFileBytesUnchanged\":null,\"ExistingNativeStreamsUnchanged\":null,"
            "\"ExistingMediaBytesPreserved\":null,\"MathematicalEquivalenceVerified\":false,"
            "\"LayoutWarningsChecked\":false,\"Warnings\":[],\"Items\":[],\"Issues\":[";
    size_t index{};
    for (const auto& problem : result.problems) {
        json += (index++ ? "," : "");
        json += "{\"Region\":\"BODY\",\"BodyBlock\":" + std::to_string(problem.bodyBlock) + ",\"Status\":\"" +
                (problem.rejected  ? "REJECTED_PRESERVED"
                 : options.reverse ? "FAILED_PRESERVED"
                                   : "FAILED_UNVERIFIED") +
                "\",\"Source\":" + quote(problem.source) + ",\"Reason\":" + quote(problem.reason) + "}";
    }
    return json + "]}\n";
}
