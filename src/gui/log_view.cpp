// 日志的可读部分在查看时生成。公式、路径、错误码和原始工作进程记录始终保留原文。
#include "gui_support.h"

std::wstring conversionSummary(const ConversionCounts& run, size_t warningCount) {
    std::wstring summary = ui::tr(L"成功 ", L"Converted: ") + std::to_wstring(run.succeeded) +
                           ui::tr(L" 式", run.succeeded == 1 ? L" equation" : L" equations");
    auto count = [&](const wchar_t* label, size_t value) {
        if (value)
            summary += std::wstring(L" · ") + label + L" " + std::to_wstring(value);
    };
    count(ui::tr(L"识别后保留", L"Kept after detection:"), run.rejected);
    count(ui::tr(L"转换失败", L"Failed:"), run.failed);
    count(ui::tr(L"未处理", L"Not processed:"), run.unattempted);
    count(ui::tr(L"新增编号", L"Numbers added:"), run.numbersAdded);
    count(ui::tr(L"更新编号", L"Numbers updated:"), run.numbersUpdated);
    count(ui::tr(L"清除编号", L"Numbers removed:"), run.numbersRemoved);
    count(ui::tr(L"更新引用", L"References updated:"), run.referencesUpdated);
    count(ui::tr(L"转为文字的引用", L"References frozen as text:"), run.referencesFrozen);
    count(ui::tr(L"版式提醒", L"Layout warnings:"), warningCount);
    return summary;
}

// 编号处理只记录计数。旧任务也可以随时切换语言。
std::wstring NumberingLog::text() const {
    if (!available)
        return {};
    std::wstring result =
        usedPackage ? ui::tr(L"DOCX 包处理", L"DOCX package") : ui::tr(L"MathType 原生处理", L"Native MathType");
    if (ui::english()) {
        result += L" · Processed: " + std::to_wstring(changed) + L", skipped: " + std::to_wstring(skipped);
        auto count = [&](const wchar_t* label, size_t value) {
            if (value)
                result += L", " + std::wstring(label) + L": " + std::to_wstring(value);
        };
        count(L"references processed", references);
        count(L"markers added", breaks);
        count(L"numbers formatted", formatted);
        count(L"old markers removed", removed);
        count(L"kept due to unknown chapter or section", unresolved);
        count(L"kept to protect bookmarks", bookmarks);
        if (defaults)
            result += L". No markers found. Chapters and sections start at 1";
        count(L"typed references linked", linked);
        if (unlinked)
            result += L". Review unmatched typed references left unchanged: " + std::to_wstring(unlinked);
    } else {
        result += L" · 处理 " + std::to_wstring(changed) + L" 项，跳过 " + std::to_wstring(skipped) + L" 项";
        if (references)
            result += L"，处理引用 " + std::to_wstring(references) + L" 处";
        if (breaks)
            result += L"，新增章节符 " + std::to_wstring(breaks) + L" 个";
        if (formatted)
            result += L"，格式化编号 " + std::to_wstring(formatted) + L" 个";
        if (removed)
            result += L"，清理旧章节符 " + std::to_wstring(removed) + L" 个";
        if (unresolved)
            result += L"，章、节未确定，保留 " + std::to_wstring(unresolved) + L" 式";
        if (bookmarks)
            result += L"，为保护局部书签保留 " + std::to_wstring(bookmarks) + L" 式";
        if (defaults)
            result += L"，全文无章节符，章、节从 1 起算";
        if (linked)
            result += L"，其中新关联手打引用 " + std::to_wstring(linked) + L" 处";
        if (unlinked)
            result +=
                L"，另有 " + std::to_wstring(unlinked) + L" 处手打引用找不到唯一对应的旧编号，已保留原文，请核对";
    }
    return result;
}

namespace {
std::wstring spacingText(const EquationSpacing& spacing) {
    constexpr ui::Text names[] = {
        {L"跟随原文", L"As in source"}, {L"单倍", L"Single"},       {L"1.5 倍", L"1.5 lines"}, {L"2 倍", L"Double"},
        {L"固定值 ", L"Exactly "},      {L"最小值 ", L"At least "}, {L"多倍 ", L"Multiple "}};
    std::wstring result = names[spacing.mode].get();
    if (spacing.mode >= 4) {
        wchar_t number[32]{};
        swprintf_s(number, L"%g", spacing.value);
        result += number;
        result += spacing.mode == 6 ? L"×" : L" pt";
    }
    return result;
}

std::wstring taskDescription(const QueuedDocument& item) {
    const auto& ctx = item.context;
    std::wstring result;
    auto line = [&](const wchar_t* zh, const wchar_t* en, const std::wstring& value) {
        if (!value.empty()) {
            result += ui::tr(zh, en);
            result += ui::tr(L"：", L": ") + value + L"\r\n";
        }
    };
    if (!ctx.program.empty()) {
        line(L"程序", L"Program", ctx.program);
        line(L"开始时间", L"Started", ctx.started);
        const bool ultra = item.mode == ConversionMode::Ultra;
        if (ctx.renumber) {
            line(L"操作", L"Operation", ui::tr(L"编号处理", L"Renumber"));
            line(L"编号格式", L"Number format", ctx.numbering.format);
            line(L"处理方式", L"Method",
                 ctx.smart ? ui::tr(L"智能分章并编号", L"By heading") : ui::tr(L"仅重建编号", L"Rebuild"));
            if (ctx.linkReferences)
                line(L"关联手打引用", L"Link typed references", ui::tr(L"开启", L"On"));
        } else {
            line(L"方向", L"Direction", ctx.reverse ? L"MathType → LaTeX" : L"LaTeX → MathType");
            line(L"模式", L"Mode",
                 std::wstring(ui::modeName(item.mode)) +
                     (unverifiedMode(item.mode) ? ui::tr(L"（跳过核验）", L" (verification skipped)") : L""));
            if (ultra)
                line(L"范围", L"Scope",
                     ctx.reverse ? ui::tr(L"正文普通段落的 MathType 和已有 LaTeX 定界符",
                                          L"MathType and existing LaTeX delimiters in body paragraphs")
                                 : ui::tr(L"正文行内/行外 LaTeX 与 OMML；额外位置保持，高级设置不生效。",
                                          L"Inline and display LaTeX and OMML in body paragraphs. Extra locations "
                                          L"and advanced settings skipped."));
            if (ctx.reverse) {
                line(L"行外定界符", L"Display delimiters", ctx.dollar ? L"$$...$$" : L"\\[...\\]");
                line(L"公式右编号", L"Right-aligned numbers",
                     ctx.keepNumbers ? ui::tr(L"保留", L"Keep") : ui::tr(L"清除", L"Remove"));
            } else {
                if (!ultra)
                    line(L"公式模式", L"Scope",
                         ctx.scope == EquationScope::Inline    ? ui::tr(L"仅行内", L"Inline only")
                         : ctx.scope == EquationScope::Display ? ui::tr(L"仅行外", L"Display only")
                                                               : ui::tr(L"所有正文", L"All body text"));
                line(L"字号", L"Font size",
                     ctx.pointSize.empty() ? ui::tr(L"跟随原文", L"As in source") : ctx.pointSize + L" pt");
                line(L"右编号", L"Right-aligned numbers",
                     ctx.scope == EquationScope::Inline
                         ? ui::tr(L"仅行内不添加右编号", L"Not used for inline equations")
                     : ctx.linkReferences
                         ? ui::tr(L"保留旧号，转换后点“编号处理”", L"Keep existing numbers for renumbering")
                     : !ctx.addNumbers ? ui::tr(L"不添加", L"Off")
                     : ultra
                         ? ui::tr(L"添加右编号（默认格式，从 1 开始）", L"Add numbers (default format, start at 1)")
                         : ui::tr(L"添加右编号", L"Add numbers"));
                if (!ultra) {
                    if (selectedEquation(false, ctx.scope))
                        line(L"行内行距", L"Inline spacing", spacingText(ctx.inlineSpacing));
                    if (selectedEquation(true, ctx.scope))
                        line(L"行外行距", L"Display spacing", spacingText(ctx.displaySpacing));
                    line(L"Word 原生公式（OMML）", L"Word equations (OMML)",
                         ctx.convertOmml ? ui::tr(L"转换", L"Convert") : ui::tr(L"保留", L"Keep"));
                    if (ctx.addNumbers) {
                        line(L"编号格式", L"Number format", ctx.numbering.format);
                        line(L"起始值", L"Start", std::to_wstring(ctx.numbering.start));
                        const auto parts = numberParts(ctx.numbering, ctx.numbering.start);
                        if (parts.hasChapter)
                            line(L"章", L"Chapter", std::to_wstring(ctx.numbering.chapter));
                        if (parts.hasSection)
                            line(L"节", L"Section", std::to_wstring(ctx.numbering.section));
                    }
                }
            }
            std::wstring locations;
            if (ctx.tables)
                locations += ui::tr(L"表格 ", L"Tables ");
            if (ctx.textboxes)
                locations += ui::tr(L"文本框 ", L"Text boxes ");
            if (ctx.headers)
                locations += ui::tr(L"页眉页脚 ", L"Headers and footers ");
            if (ctx.notes)
                locations += ui::tr(L"脚注尾注 ", L"Footnotes and endnotes ");
            if (!locations.empty())
                line(L"实验性功能", L"Experimental", locations + ui::tr(L"（仅转换公式）", L"(equations only)"));
        }
    }
    line(L"输出候选", L"Planned output", ctx.outputCandidate);
    line(L"继续处理", L"Continuing from", ctx.continuedInput);
    line(L"上次副本已保留", L"Previous copy kept", ctx.previousCopy);
    line(L"临时文件未清理", L"Temporary files remain", ctx.cleanupPath);
    if (item.instantSummary.available)
        result += item.instantSummary.text() + L"\r\n";
    if (item.hasCounts)
        result += conversionSummary(item.counts, item.warnings.size()) + L"\r\n";
    return result;
}

// 只处理协议中由程序生成的位置和警告字段，绝不扫描公式片段、文件名或原始日志。
std::wstring sourceLocation(std::wstring location, const std::wstring& region) {
    if (location.empty())
        location = region.empty() ? L"原文页码未知" : L"原文页码未知 · " + region;
    if (!ui::english())
        return location;
    if (location.rfind(L"原文第 ", 0) == 0) {
        const auto suffix = location.find(L' ', 4);
        if (suffix != std::wstring::npos) {
            const bool paragraph = location.compare(suffix, 2, L" 段") == 0;
            location = (paragraph ? L"Source paragraph " : L"Source page ") + location.substr(4, suffix - 4) +
                       location.substr(suffix + 2);
        }
    }
    constexpr ui::Text parts[] = {{L"（串联文本框，原文页码未知）", L" (linked text boxes, source page unknown)"},
                                  {L"原文页码未知", L"Source page unknown"},
                                  {L"原文引用页未知", L"Source reference page unknown"},
                                  {L"原文字符位置 ", L"Source character "},
                                  {L"引用的", L" · Reference to "},
                                  {L"正文块 ", L"Body block "},
                                  {L"正文", L"Body"},
                                  {L"表格", L" table"},
                                  {L"组合", L" group"},
                                  {L"文本框", L" text box"},
                                  {L"第 ", L"Section "},
                                  {L" 节", L" "},
                                  {L"页眉", L"header"},
                                  {L"页脚", L"footer"},
                                  {L"脚注", L"Footnote"},
                                  {L"尾注", L"Endnote"},
                                  {L"（主页）", L" (primary)"},
                                  {L"（首页）", L" (first page)"},
                                  {L"（偶数页）", L" (even pages)"},
                                  {L"（共用内容）", L" (shared)"},
                                  {L"（区域起始页）", L" (first page of location)"},
                                  {L"其余实验区域", L"Other experimental locations"},
                                  {L"实验区域", L"Experimental location"},
                                  {L"实验区", L"Experimental location"}};
    for (auto part : parts) {
        size_t pos = 0;
        while ((pos = location.find(part.zh, pos)) != std::wstring::npos) {
            location.replace(pos, wcslen(part.zh), part.en);
            pos += wcslen(part.en);
        }
    }
    return location;
}

std::wstring warningMessageText(const WorkerWarning& warning) {
    if (!ui::english())
        return warning.message;
    if (warning.code == L"LAYOUT_CHECK_UNAVAILABLE")
        return L"Layout unavailable. Check the visible area and line spacing manually.";
    const bool width = warning.code == L"FORMULA_TOO_WIDE";
    if (!width && warning.code != L"EXACT_LINE_SPACING")
        return warning.message;
    // 版式记录中两个磅值按实测值、上限的顺序给出。
    double actual{}, limit{};
    if (swscanf_s(warning.message.c_str(),
                  width ? L"公式宽度为 %lf 磅，超过当前段落可用宽度 %lf" : L"公式高度为 %lf 磅，超过固定行距 %lf",
                  &actual, &limit) != 2)
        return width ? L"Equation wider than the paragraph." : L"Equation taller than the exact line spacing.";
    wchar_t message[192]{};
    swprintf_s(message,
               width ? L"Equation width (%.1f pt) exceeds the paragraph width (%.1f pt). It may overflow."
                     : L"Equation height (%.1f pt) exceeds the line spacing (%.1f pt). It may be clipped.",
               actual, limit);
    return message;
}

std::wstring errorDetails(const QueuedDocument& item) {
    if (item.problems.empty())
        return documentErrorHint(item);
    std::wstring result;
    if (!item.interrupted.source.empty())
        result += ui::tr(L"中断时正在处理：", L"Interrupted at: ") +
                  sourceLocation(item.interrupted.location, item.interrupted.region) + L" · " +
                  item.interrupted.source;
    for (const auto& issue : item.problems) {
        if (!result.empty())
            result += L"\r\n";
        if (issue.id)
            result += ui::tr(L"公式 ", L"Equation ") + std::to_wstring(issue.id) + L" · ";
        if (!issue.location.empty() || !issue.region.empty())
            result += sourceLocation(issue.location, issue.region) + L" · ";
        if (issue.paragraph > 0)
            result += ui::tr(L"原文段落 ", L"Source paragraph ") + std::to_wstring(issue.paragraph) +
                      ui::tr(L"，Word 位置 ", L", Word position ") + std::to_wstring(issue.wordStart) + L"–" +
                      std::to_wstring(issue.wordEnd) + L"\r\n";
        result += failureText(issue.reason);
        if (!issue.source.empty())
            result += ui::tr(L"\r\n原式片段：", L"\r\nSource excerpt: ") + issue.source;
    }
    return result;
}
} // namespace

std::wstring documentErrorHint(const QueuedDocument& item) {
    if (item.state == DocumentState::Cancelled)
        return ui::tr(L"用户已停止当前批次，当前文档未交付转换结果。", L"Cancelled by user. No new output saved.");
    if (!item.problems.empty())
        return problemReason(item.problems.front().reason);
    if (item.counts.rejected)
        return std::to_wstring(item.counts.rejected) +
               ui::tr(L" 项不满足识别条件，原文保留。",
                      L" items kept because they did not meet the detection rules.");
    return problemReason(item.error);
}

std::wstring documentDetails(const QueuedDocument& item, const std::wstring& environment) {
    std::wstring text = ui::tr(L"文档：", L"Document: ") + item.path + ui::tr(L"\r\n结果：", L"\r\nResult: ") +
                        documentStateName(item.state) +
                        (unverifiedMode(item.mode) ? ui::tr(L"（", L" (") + std::wstring(ui::modeName(item.mode)) +
                                                         ui::tr(L"，未核验）", L", unverified)")
                                                   : L"") +
                        ui::tr(L"\r\n退出码：", L"\r\nExit code: ") +
                        (item.exitCode == STILL_ACTIVE ? std::wstring(ui::tr(L"尚未结束", L"Not finished"))
                                                       : std::to_wstring(item.exitCode)) +
                        ui::tr(L"\r\n最后阶段：", L"\r\nLast stage: ") + item.stage.text() + L"\r\n";
    if (!item.error.empty())
        text += ui::tr(L"原因：", L"Reason: ") + errorDetails(item) + L"\r\n";
    else if (item.state == DocumentState::Pending) {
        const auto& problem = environment;
        if (!problem.empty())
            text += ui::tr(L"未开始原因：", L"Unable to start: ") + problem + L"\r\n";
    }
    if (!item.output.empty())
        text += ui::tr(L"结果文件：", L"Output file: ") + item.output + L"\r\n";
    text += L"\r\n" + taskDescription(item) + ui::tr(L"\r\n本次后台日志\r\n", L"\r\nWorker log\r\n");
    // 诊断输出允许替换无效 UTF-8 字节，不能因日志解码影响转换结果。
    const int length =
        MultiByteToWideChar(CP_UTF8, 0, item.trace.data(), static_cast<int>(item.trace.size()), nullptr, 0);
    if (length > 0) {
        std::wstring decoded(static_cast<size_t>(length), L'\0');
        MultiByteToWideChar(CP_UTF8, 0, item.trace.data(), static_cast<int>(item.trace.size()), decoded.data(),
                            length);
        text += decoded;
    } else
        text += ui::tr(L"尚无后台日志；任务完成或失败后可在这里查看。",
                       L"No worker log yet. Check here after the task ends.");
    return text;
}

std::wstring documentSummary(const QueuedDocument& item, const std::wstring& environment) {
    const auto name = item.path.substr(item.path.find_last_of(L"\\/") + 1);
    std::wstring text = std::wstring(documentStateName(item.state)) +
                        (unverifiedMode(item.mode)
                             ? ui::tr(L"（", L" (") + std::wstring(ui::modeName(item.mode)) + ui::tr(L"）", L")")
                             : L"");
    // 编号任务可能只返回汇总的跳过数，没有逐条问题记录。
    if (item.state != DocumentState::Partial || !item.problems.empty())
        text += L" · " + std::to_wstring(item.problems.size()) +
                ui::tr(L" 条问题", item.problems.size() == 1 ? L" issue" : L" issues");
    if (!item.warnings.empty())
        text += L" · " + std::to_wstring(item.warnings.size()) +
                ui::tr(L" 条版式提醒", item.warnings.size() == 1 ? L" layout warning" : L" layout warnings");
    text += L"\r\n" + name + L"\r\n";
    if (item.instantSummary.available)
        text += item.instantSummary.text() + L"\r\n";
    if (item.hasCounts)
        text += conversionSummary(item.counts, item.warnings.size()) + L"\r\n";
    if (!item.output.empty())
        text += ui::tr(L"当前副本：", L"Current copy: ") + item.output + L"\r\n";
    if (item.state == DocumentState::Failed) {
        text += item.output.empty()
                    ? ui::tr(L"本文件未交付处理结果。\r\n", L"No output was produced for this document.\r\n")
                    : ui::tr(L"可打开已保存的结果。\r\n", L"You can open the saved result.\r\n");
        if (!item.stage.description().empty())
            text += ui::tr(L"处理阶段：", L"Stage: ") + item.stage.description() + L"\r\n";
    } else if (item.state == DocumentState::Cancelled)
        text +=
            item.output.empty()
                ? ui::tr(L"用户已取消，本次未交付处理结果。\r\n", L"Cancelled. No output was produced.\r\n")
                : ui::tr(L"用户已取消，保留上次保存的结果。\r\n", L"Cancelled. The last saved copy was kept.\r\n");
    else if (item.state == DocumentState::Pending)
        text += environment.empty() ? ui::tr(L"尚未开始处理。\r\n", L"Processing has not started.\r\n")
                                    : environment + L"\r\n";
    else if (item.state == DocumentState::Running)
        text += ui::tr(L"正在处理，任务结束后可查看完整问题摘要。\r\n",
                       L"Processing. The full summary will be available when the task finishes.\r\n");
    else if (item.state == DocumentState::Complete && item.problems.empty() && item.warnings.empty())
        text += unverifiedMode(item.mode) ? ui::tr(L"未报告转换错误，", L"No conversion errors reported. ") +
                                                std::wstring(ui::modeName(item.mode)) +
                                                ui::tr(L"输出未经核验。\r\n", L" output has not been verified.\r\n")
                                          : ui::tr(L"未发现转换问题。\r\n", L"No conversion issues found.\r\n");
    if (unverifiedMode(item.mode) && !item.layoutChecked)
        text += ui::tr(L"未进行版式检查。\r\n", L"Layout was not checked.\r\n");
    const auto hasPage = [](const auto& record) {
        return record.location.find(L"原文第") != std::wstring::npos &&
               record.location.find(L"页") != std::wstring::npos;
    };
    if (std::any_of(item.problems.begin(), item.problems.end(), hasPage) || hasPage(item.interrupted) ||
        std::any_of(item.warnings.begin(), item.warnings.end(), hasPage)) {
        text += item.warnings.empty()
                    ? ui::tr(L"页码按转换前原文从首页连续计数（含封面）。\r\n",
                             L"Page numbers start at the first page of the source, including the cover.\r\n")
                    : ui::tr(L"页码按转换前原文从首页连续计数（含封面）；版式提醒针对转换结果，原文页码不代表结果页"
                             L"码。\r\n",
                             L"Page numbers refer to the source, including the cover. Layout warnings refer to the "
                             L"output, where pagination may differ.\r\n");
    } else if (!item.warnings.empty())
        text += ui::tr(L"版式提醒针对转换结果；所列位置对应转换前原文。\r\n",
                       L"Layout warnings refer to the output. Locations refer to the source.\r\n");

    for (size_t i = 0; i < item.problems.size(); ++i) {
        const auto& problem = item.problems[i];
        const auto location = problem.state == L"TASK_FAILED" ? ui::tr(L"文件处理问题", L"Document error")
                                                              : sourceLocation(problem.location, problem.region);
        text += L"\r\n" + std::to_wstring(i + 1) + L". " + location +
                (problem.id ? ui::tr(L" · 识别序号 ", L" · Equation ID ") + std::to_wstring(problem.id) : L"") +
                L"\r\n";
        if (!problem.source.empty()) {
            auto source = problem.source;
            for (auto& c : source)
                if (c == L'\r' || c == L'\n' || c == L'\v' || c == L'\t')
                    c = L' ';
            text += ui::tr(L"原式片段：", L"Source excerpt: ") + source + L"\r\n";
        }
        const auto reason = problem.stage == L"RECOVERY"
                                ? ui::tr(L"该式转换失败，原式恢复未通过核验。",
                                         L"Conversion failed. Recovery could not be verified.")
                                : problemReason(problem.reason);
        const auto advice =
            problem.stage == L"RECOVERY"
                ? ui::tr(L"打开原文检查上述公式；该式已保留，可先单独处理后再转换。",
                         L"Check this equation in the source. It was retained and can be handled separately.")
                : problemAdvice(problem.reason);
        text += ui::tr(L"原因：", L"Reason: ") + std::wstring(reason) + ui::tr(L"\r\n建议：", L"\r\nSuggestion: ") +
                advice + L"\r\n";
        const wchar_t* retained =
            problem.state == L"TASK_FAILED"
                ? ui::tr(L"本文件任务未正常完成。", L"The task did not finish successfully.")
            : problem.state == L"FAILED_UNVERIFIED"
                ? ui::tr(L"输出未经核验，请检查该位置。", L"Output unverified. Check this location.")
            : problem.state == L"REJECTED_PRESERVED"
                ? ui::tr(L"未转换，原式保留。", L"Not converted. Original kept.")
            : problem.state == L"FAILED_PRESERVED"
                ? ui::tr(L"转换失败，原式已保留。", L"Conversion failed. Original kept.")
            : problem.stage == L"NUMBERING"
                ? ui::tr(L"编号及引用修改已撤回，公式转换结果保留。",
                         L"Number and reference changes were undone. Converted equations were kept.")
            : problem.stage == L"FORMATTING" ? ui::tr(L"本段排版保留原样。", L"Paragraph formatting unchanged.")
            : problem.stage == L"RECOVERY"
                ? ui::tr(L"已从原件重建副本并保留该式。",
                         L"The copy was rebuilt from the original and this equation was retained.")
                : ui::tr(L"该区域未完成转换，原内容保留。",
                         L"Conversion was incomplete here. Original content kept.");
        text += ui::tr(L"处理结果：", L"Result: ") + std::wstring(retained) + L"\r\n";
    }
    if (item.interrupted.id || !item.interrupted.source.empty()) {
        const auto& current = item.interrupted;
        text += ui::tr(L"\r\n中断时正在处理：", L"\r\nInterrupted at: ") +
                sourceLocation(current.location, current.region) +
                (current.id ? ui::tr(L" · 识别序号 ", L" · Equation ID ") + std::to_wstring(current.id) : L"") +
                L"\r\n";
        if (!current.source.empty())
            text += ui::tr(L"原式片段：", L"Source excerpt: ") + current.source + L"\r\n";
        text += ui::tr(L"这仅表示中断位置，具体失败原因见上方文件处理问题。\r\n",
                       L"This is the position at interruption. See the document error above for the cause.\r\n");
    }
    if (!item.warnings.empty())
        text += ui::tr(L"\r\n版式提醒\r\n", L"\r\nLayout warnings\r\n");
    for (size_t i = 0; i < item.warnings.size(); ++i) {
        const auto& warning = item.warnings[i];
        const auto location = sourceLocation(warning.location, warning.region);
        text += L"\r\n" + std::to_wstring(i + 1) + L". " + location +
                (warning.id ? ui::tr(L" · 识别序号 ", L" · Equation ID ") + std::to_wstring(warning.id) : L"") +
                L"\r\n";
        if (!warning.source.empty()) {
            auto source = warning.source;
            for (auto& c : source)
                if (c == L'\r' || c == L'\n' || c == L'\v' || c == L'\t')
                    c = L' ';
            text += ui::tr(L"原式片段：", L"Source excerpt: ") + source + L"\r\n";
        }
        const auto advice =
            warning.code == L"FORMULA_TOO_WIDE"
                ? ui::tr(L"在输出副本中检查此式；可适当缩小该式字号，或增加页面的可用宽度。",
                         L"Check the equation in the output. Reduce the font size or increase the available width.")
            : warning.code == L"EXACT_LINE_SPACING"
                ? ui::tr(L"在输出副本中将所在段落的固定行距改为最小值或单倍行距，再检查公式是否完整显示。",
                         L"In the output, change exact line spacing to at least or single. Then check the full "
                         L"equation is visible.")
            : warning.code == L"LAYOUT_CHECK_UNAVAILABLE"
                ? ui::tr(L"打开输出副本检查该位置是否完整显示；显示正常无需修改。",
                         L"Check this location in the output. No action is needed if it displays correctly.")
                : ui::tr(L"打开输出副本检查该位置的公式显示，按提醒调整版式。",
                         L"Check the equation in the output and adjust the layout as indicated.");
        text += ui::tr(L"提醒：", L"Warning: ") + warningMessageText(warning) +
                ui::tr(L"\r\n建议：", L"\r\nSuggestion: ") + advice +
                ui::tr(L"\r\n处理结果：公式处理结果已保留，请检查结果中的显示。\r\n",
                       L"\r\nResult: Equation kept. Check how it displays in the output.\r\n");
    }
    return text;
}
