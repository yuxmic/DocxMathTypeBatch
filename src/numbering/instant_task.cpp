// 桌面独立操作优先直接修改文档包，依赖 MathType 的操作只在专用 Word 会话执行。
#include "core/task_workspace.h"
#include "instant_native.h"
#include "omml_adapter.h"

static InstantResult
processInstantWord(const std::wstring& candidate, const InstantOptions& options, bool progress) {
    const auto before = inspectPackage(candidate, "INPUT_PARTS", false, progress);
    bool formulaTabs{};
    const auto links = setDocxLinkUpdates(candidate, nullptr, &formulaTabs);
    std::puts("UI_PHASE OPENING");
    WordSession word;
    auto documents = get(word.application.Get(), L"Documents");
    word.document = asObject(invoke(documents.Get(), L"Add", DISPATCH_METHOD));
    word.verifyOwnership();
    invoke(word.application.Get(), L"Visible", DISPATCH_PROPERTYPUT, {false});
    invoke(word.application.Get(), L"DisplayAlerts", DISPATCH_PROPERTYPUT, {0L});
    invoke(word.application.Get(), L"AutomationSecurity", DISPATCH_PROPERTYPUT, {3L});
    word.disableLinkUpdates();
    invoke(word.document.Get(), L"Close", DISPATCH_METHOD, {0L});
    word.document.Reset();
    taskTrackWordOwner(candidate);
    word.document = asObject(invoke(documents.Get(), L"Open", DISPATCH_METHOD,
                                    {candidate.c_str(), false, false, false, Value(), Value(), false, Value(),
                                     Value(), Value(), Value(), false}));
    require(!boolProperty(word.document.Get(), L"ReadOnly"), "Task copy must be writable");
    require(integer(word.document.Get(), L"ProtectionType") == -1 &&
                !boolProperty(word.document.Get(), L"TrackRevisions"),
            "INSTANT_PROTECTED_OR_TRACKED");
    std::puts("UI_PHASE INSTANT_NATIVE");
    const auto result = instantNative(word, options);
    taskPulse();
    if (result.changed || result.references) {
        std::puts("UI_PHASE SAVING");
        invoke(word.document.Get(), L"Save", DISPATCH_METHOD);
    }
    documents.Reset();
    word.shutdown();
    if ((result.changed || result.references) && formulaTabs)
        restoreSavedOmmlTabs(candidate);
    setDocxLinkUpdates(candidate, &links);
    std::puts("UI_PHASE PACKAGE_VERIFY");
    const auto after = inspectPackage(candidate, "OUTPUT_PARTS", false, progress);
    require(after.equations.size() == before.equations.size(),
            "Instant operation preserves the number of MathType objects");
    requireContains(after.equations, before.equations, "Instant operation preserves MathType equation contents");
    requireContains(after.otherEmbeddings, before.otherEmbeddings,
                    "Instant operation preserves other embedded objects");
    return result;
}

void runInstantTask(const ConversionTask& task, TaskWorkspace& files) {
    const auto& instant = task.instant;
    const auto& candidate = files.candidate;
    NumberReview review;
    review.linkTextReferences = task.linkTextReferences;
    InstantResult result;
    if (review.linkTextReferences)
        result.review = &review;
    const bool packageAction = instant.action == InstantAction::RemoveNumbers ||
                               instant.action == InstantAction::AddRightNumbers ||
                               instant.action == InstantAction::RebuildNumbers;
    const bool usedPackage = packageAction && processInstantPackage(candidate, instant, result);
    if (!usedPackage) {
        require(instant.action != InstantAction::RemoveNumbers, "INSTANT_REMOVE_PACKAGE_UNSUPPORTED");
        result = processInstantWord(candidate, instant, task.options.scan.progress);
    }
    const char* outcome = result.skipped || review.unlinked ? "PARTIAL" : "COMPLETE";
    const std::string details =
        "{\"Action\":" + quote(instantName(instant.action)) + ",\"Input\":" + quote(task.input) +
        ",\"Output\":" + quote(task.output) + ",\"Backend\":\"" + (usedPackage ? "Package" : "MathType") +
        "\",\"Status\":\"" + outcome + "\",\"Changed\":" + std::to_string(result.changed) +
        ",\"Skipped\":" + std::to_string(result.skipped) + ",\"References\":" + std::to_string(result.references) +
        ",\"TextReferencesLinked\":" + std::to_string(review.linked) +
        ",\"UnresolvedTextReferences\":" + std::to_string(review.unlinked) +
        ",\"ChapterBreaksInserted\":" + std::to_string(result.chapterBreaks) +
        ",\"NumbersFormatted\":" + std::to_string(result.formatted) +
        ",\"ChapterBreaksRemoved\":" + std::to_string(result.removedBreaks) +
        ",\"UnresolvedHeadings\":" + std::to_string(result.unresolvedHeadings) +
        ",\"UnmappedBookmarks\":" + std::to_string(result.unmappedBookmarks) +
        ",\"DefaultStarts\":" + std::to_string(result.defaultStarts) + "}\n";
    std::puts("UI_PHASE REPORT_BUILD");
    files.publish(details, false);
    std::printf("UI_INSTANT_SUMMARY %zu %zu %zu %d %zu %zu %zu %zu %zu %zu %zu %zu\n", result.changed,
                result.skipped, result.references, usedPackage ? 1 : 0, result.chapterBreaks, result.formatted,
                result.removedBreaks, result.unresolvedHeadings, result.unmappedBookmarks, result.defaultStarts,
                review.linked, review.unlinked);
    std::printf("UI_CONVERT_SUMMARY %s %zu %zu 0 0 %zu\n", outcome, result.changed, result.changed, result.skipped);
    std::puts("BATCH_CONVERSION_PASSED");
}
