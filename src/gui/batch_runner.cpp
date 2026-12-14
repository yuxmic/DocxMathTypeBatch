// 把控件选择转换为任务参数，处理工作进程事件并刷新界面。
#include "gui/main_window.h"

bool App::cleanupTask() {
    const bool reporting = batch.running() && window && IsWindow(window) && !session.task.empty();
    if (!reporting)
        return session.cleanup();
    stageKey = "GUI_CLEANUP";
    stageStarted = GetTickCount64();
    set(Status, L"正在清理界面任务文件…");
    updateElapsed();
    countProgress(0, 4);
    UpdateWindow(window);
    return session.cleanup([this](size_t done) { countProgress(done, 4); });
}

void App::startRebuild() {
    if (batch.running() || reverseMode)
        return;
    instantAction = InstantAction::RebuildNumbers;
    beginBatch(queueTargets());
}

void App::launchInstant() {
    std::vector<std::wstring> arguments{L"--worker-convert",  input,        session.output,
                                        session.resultReport, L"paragraph", session.stopFile};
    arguments.push_back(L"--instant=" + std::wstring(instantName(instantAction)));
    if (IsDlgButtonChecked(window, SmartNumbering) == BST_CHECKED)
        arguments.push_back(L"--recognize-headings");
    if (linkReferences())
        arguments.push_back(L"--link-text-references");
    const auto& style = rebuildFormat.values;
    if (style.custom)
        arguments.push_back(L"--number-custom");
    arguments.push_back(L"--number-format=" + style.format);
    acceptance.batchStarted(batch.position());
    launch(arguments);
}

void App::launch(const std::vector<std::wstring>& arguments) {
    const bool hadCounts = run.scanned;
    worker.join();
    run.reset(instantAction == InstantAction::None ? conversionMode : ConversionMode::Standard);
    stageKey.clear();
    stageStarted = GetTickCount64();
    require(SetEnvironmentVariableW(L"DOCX_MATH_GUI_COMMIT", (session.stopFile + L".commit").c_str()) != 0,
            "Set current GUI publication acknowledgement");
    if (hadCounts)
        redrawCounts();
    animateProgress(true);
    refresh();
    worker.start(window, executable, arguments, acceptance.active());
}

void App::updateElapsed() {
    const auto milliseconds = batch.running() ? GetTickCount64() - batchStarted : batchElapsed;
    // 用系统单调时钟的差值计时，界面漏掉刷新也不会使计时变慢。
    wchar_t duration[96]{};
    if (batch.running() && !stageKey.empty()) {
        const auto stageMilliseconds = GetTickCount64() - stageStarted;
        swprintf_s(duration, L"本步 %02llu:%02llu · 总计 %02llu:%02llu", stageMilliseconds / 60000,
                   (stageMilliseconds / 1000) % 60, milliseconds / 60000, (milliseconds / 1000) % 60);
    } else
        swprintf_s(duration, L"已用时 %02llu:%02llu", milliseconds / 60000, (milliseconds / 1000) % 60);
    set(Elapsed, duration);
}

void App::finishBatch() {
    batchElapsed = GetTickCount64() - batchStarted;
    batch.finish();
    KillTimer(window, 4);
    updateElapsed();
    animateProgress(false);
    run.summary = true;
    redrawCounts();
    refresh();
    const bool hasFailures = std::any_of(batch.order().begin(), batch.order().end(), [&](size_t index) {
        return documents[index].state == DocumentState::Failed;
    });
    const auto partial = std::count_if(batch.order().begin(), batch.order().end(), [&](size_t index) {
        return documents[index].state == DocumentState::Partial;
    });
    if (batch.stopping())
        set(Status, L"已停止");
    else if (hasFailures)
        set(Status, L"批次完成 · 有处理失败，点击查看详情");
    else if (partial)
        set(Status, L"部分完成 " + std::to_wstring(partial) + L" 份 · 请查看详情");
    else if (instantAction != InstantAction::None) {
        set(Status, batch.order().size() == 1 && !run.instantSummary.empty()
                        ? run.instantSummary
                        : std::wstring(instantLabel(instantAction)) + L" · 批次完成");
    } else
        set(Status, unverifiedMode(conversionMode)
                        ? L"批次完成 · " + std::wstring(conversionModeLabel(conversionMode)) + L"输出未经核验"
                        : L"批次完成");
    acceptance.finishedBatch(window, batchElapsed, batch.stopping(), documents, environmentProblem());
    if (closePending)
        DestroyWindow(window);
}

void App::nextDocument() {
    if (!batch.running())
        return;
    if (batch.finished()) {
        finishBatch();
        return;
    }
    stageKey = "GUI_PREPARING";
    stageStarted = GetTickCount64();
    set(Status, L"正在准备文档任务…");
    updateElapsed();
    animateProgress(true);
    UpdateWindow(window);
    auto& document = documents.at(batch.current());
    input = document.output.empty() ? document.path : document.output;
    const bool immediate = instantAction != InstantAction::None;
    const bool addNumbers = !reverseMode && !linkReferences() &&
                            SendMessageW(control(ModeBox), CB_GETCURSEL, 0, 0) != 1 &&
                            SendMessageW(control(AddNumbers), CB_GETCURSEL, 0, 0) == 1;
    document.mode = immediate ? ConversionMode::Standard : conversionMode;
    const bool ultra = document.mode == ConversionMode::Ultra;
    document.state = DocumentState::Running;
    document.error.clear();
    document.trace.clear();
    document.problems.clear();
    document.interrupted = {};
    document.warnings.clear();
    document.layoutChecked = false;
    document.exitCode = STILL_ACTIVE;
    run.lastStage = L"准备任务";
    document.stage.clear();
    document.instantSummary.clear();
    document.conversionSummary.clear();
    SYSTEMTIME started{};
    GetLocalTime(&started);
    wchar_t time[40]{};
    swprintf_s(time, L"%04d-%02d-%02d %02d:%02d:%02d", started.wYear, started.wMonth, started.wDay, started.wHour,
               started.wMinute, started.wSecond);
    document.context = L"程序：" + executable + L"\r\n开始时间：" + time + L"\r\n";
    if (immediate) {
        document.context += L"操作：" + std::wstring(instantLabel(instantAction)) + L"\r\n编号格式：" +
                            rebuildFormat.values.format + L"\r\n";
        document.context +=
            L"处理方式：" +
            windowText(
                control(IsDlgButtonChecked(window, SmartNumbering) == BST_CHECKED ? SmartNumbering : RebuildOnly)) +
            L"\r\n";
        if (linkReferences())
            document.context += L"关联手打引用：开启\r\n";
    } else {
        document.context +=
            std::wstring(L"方向：") + (reverseMode ? L"MathType → LaTeX" : L"LaTeX → MathType") + L"\r\n";
        document.context += L"模式：" + std::wstring(conversionModeLabel(conversionMode)) +
                            (unverifiedMode(conversionMode) ? L"（跳过核验）\r\n" : L"\r\n");
        const std::wstring numberMode = linkReferences() ? windowText(control(PreserveNumbersNote))
                                        : addNumbers     ? windowText(control(AddNumbers))
                                                         : L"不添加";
        if (ultra && reverseMode)
            document.context += L"范围：正文普通段落的 MathType 和已有 LaTeX 定界符\r\n";
        else if (ultra)
            document.context += L"范围：正文行内/行外 LaTeX 与 OMML；额外位置保持，高级设置不生效。\r\n字号：" +
                                windowText(control(SizeBox)) + L" pt\r\n行外右编号：" + numberMode +
                                (addNumbers ? L"（默认格式，从 1 开始）\r\n" : L"\r\n");
        else if (!reverseMode)
            document.context += L"公式模式：" + windowText(control(ModeBox)) + L"\r\n字号：" +
                                windowText(control(FollowSize)) +
                                (SendMessageW(control(FollowSize), CB_GETCURSEL, 0, 0) == 1
                                     ? L" " + windowText(control(SizeBox)) + L" pt"
                                     : L"") +
                                L"\r\n右编号：" + numberMode + L"\r\n行内行距：" + spacingArgument(inlineSpacing) +
                                L"；行外行距：" + spacingArgument(displaySpacing) + L"\r\n";
        if (!reverseMode && !ultra)
            document.context +=
                L"Word 原生公式（OMML）：" + std::wstring(convertOmml ? L"转换" : L"保留") + L"\r\n";
    }
    updateRow(batch.current());
    ListView_EnsureVisible(control(QueueList), static_cast<int>(batch.current()), FALSE);
    try {
        const auto directory =
            IsDlgButtonChecked(window, OriginalDirectory) == BST_CHECKED ? parentPath(input) : customDirectory;
        if (!session.task.empty())
            require(cleanupTask(), "Previous GUI task files are removed");
        session.prepare(document, documents, directory, newCopySuffix());
        if (immediate) {
            launchInstant();
            return;
        }
        const auto& numbering = conversionFormat.values;
        std::wstring styleArgument;
        if (!reverseMode) {
            std::wstring why;
            double points{};
            require(style(points, why), "Valid point size required");
            styleArgument = points == 0 ? L"paragraph" : L"size=" + std::to_wstring(points);
        } else {
            require(validDelimiter(), "One reverse display delimiter required");
            styleArgument =
                SendMessageW(control(Dollar), BM_GETCHECK, 0, 0) == BST_CHECKED ? L"dollar" : L"bracket";
        }
        if (addNumbers && !ultra)
            document.context += L"编号格式：" + numbering.format + L"；起始值：" +
                                std::to_wstring(numbering.start) + L"；章：" + std::to_wstring(numbering.chapter) +
                                L"；节：" + std::to_wstring(numbering.section) + L"\r\n";
        if (reverseMode)
            document.context +=
                L"行外定界符：" +
                std::wstring(SendMessageW(control(Dollar), BM_GETCHECK, 0, 0) == BST_CHECKED ? L"$$...$$"
                                                                                             : L"\\[...\\]") +
                (switchOn(KeepRightNumbers) ? L"\r\n公式右编号：保留\r\n" : L"\r\n公式右编号：清除\r\n");
        if (!ultra && experimental.enabled())
            document.context += L"实验性功能：" + std::wstring(experimental.tables ? L"表格 " : L"") +
                                (experimental.textboxes ? L"文本框 " : L"") +
                                (experimental.headers ? L"页眉页脚 " : L"") +
                                (experimental.notes ? L"脚注尾注" : L"") + L"（仅转换公式）\r\n";
        std::vector<std::wstring> arguments{reverseMode ? L"--worker-reverse" : L"--worker-convert",
                                            input,
                                            session.output,
                                            session.resultReport,
                                            styleArgument,
                                            session.stopFile,
                                            install};
        if (reverseMode && switchOn(KeepRightNumbers))
            arguments.push_back(L"--keep-right-numbers");
        if (linkReferences())
            arguments.push_back(L"--preserve-manual-numbers");
        if (ultra) {
            arguments.push_back(L"--ultra");
            arguments.push_back(L"--scope=all");
            if (addNumbers)
                arguments.push_back(L"--numbers");
        } else {
            if (!reverseMode) {
                const auto mode = SendMessageW(control(ModeBox), CB_GETCURSEL, 0, 0);
                arguments.push_back(mode == 1   ? L"--scope=inline"
                                    : mode == 2 ? L"--scope=display"
                                                : L"--scope=all");
                if (addNumbers) {
                    arguments.push_back(L"--numbers");
                    if (numbering.custom)
                        arguments.push_back(L"--number-custom");
                    arguments.push_back(L"--number-format=" + numbering.format);
                    arguments.push_back(L"--number-start=" + std::to_wstring(numbering.start));
                    arguments.push_back(L"--number-chapter=" + std::to_wstring(numbering.chapter));
                    arguments.push_back(L"--number-section=" + std::to_wstring(numbering.section));
                }
                if (inlineSpacing.mode)
                    arguments.push_back(L"--inline-spacing=" + spacingArgument(inlineSpacing));
                if (displaySpacing.mode)
                    arguments.push_back(L"--display-spacing=" + spacingArgument(displaySpacing));
            }
            if (!reverseMode && !convertOmml)
                arguments.push_back(L"--skip-omml");
            if (experimental.tables)
                arguments.push_back(L"--experimental-tables");
            if (experimental.textboxes)
                arguments.push_back(L"--experimental-textboxes");
            if (experimental.headers)
                arguments.push_back(L"--experimental-headers");
            if (experimental.notes)
                arguments.push_back(L"--experimental-notes");
            if (conversionMode == ConversionMode::Fast)
                arguments.push_back(L"--experimental-fast");
        }
        acceptance.batchStarted(batch.position());
        launch(arguments);
    } catch (const std::exception& exception) {
        document.state = DocumentState::Failed;
        document.error = failureText(fromUtf8(exception.what()));
        document.stage = run.lastStage;
        document.exitCode = 1;
        run.busy = false;
        updateRow(batch.current());
        document.problems = {{0, L"", L"", L"", fromUtf8(exception.what()), L"TASK_FAILED", L""}};
        if (!cleanupTask()) {
            document.error += L"；临时文件未清理：" + session.task;
            batch.stop();
        }
        redrawCounts();
        batch.advance();
        PostMessageW(window, NextDocument, 0, 0);
    }
}

void App::startConversion() {
    if (!IsWindowEnabled(control(Start)))
        return;
    instantAction = InstantAction::None;
    beginBatch(queueTargets());
}

void App::beginBatch(std::vector<size_t> order) {
    if (!batch.begin(std::move(order)))
        return;
    batchStarted = GetTickCount64();
    batchElapsed = 0;
    SetTimer(window, 4, 1000, nullptr);
    updateElapsed();
    nextDocument();
}

void App::stop() {
    if (!batch.running() || batch.stopping())
        return;
    batch.stop();
    if (!run.busy || run.acceptingResult) {
        refresh();
        return;
    }
    run.cancelling = true;
    session.requestStop();
    stageKey = "STOPPING";
    stageStarted = GetTickCount64();
    updateElapsed();
    animateProgress(true);
    set(Status, L"正在停止并清理当前文档…");
    EnableWindow(control(Stop), FALSE);
}

void App::line(const std::string& value) {
    acceptance.trace(value);
    const auto update = run.read(value);
    // 单式正常步骤及完成计数共用界面阶段，后台日志和错误定位仍保留真实步骤。
    const bool converting = formulaConversionStage(run.progressStage);
    const char* displayStage = converting ? "FORMULA_CONVERTING" : run.progressStage.c_str();
    // 同一阶段的计数变化不重置耗时，单次接口迟迟不返回时计时仍持续更新。
    if (!update.label.empty() && *displayStage && stageKey != displayStage) {
        stageKey = displayStage;
        stageStarted = GetTickCount64();
    }
    switch (update.event) {
    case WorkerEvent::CommitReady:
        session.acknowledge();
        run.acceptingResult = true;
        show(Stop, false);
        break;
    case WorkerEvent::ScanCounts:
        acceptance.scanned(run, batch.position());
        redrawCounts();
        break;
    case WorkerEvent::BatchStatus:
    case WorkerEvent::Phase:
        set(Status, converting ? update.label
                               : std::to_wstring(batch.position() + 1) + L"/" +
                                     std::to_wstring(batch.order().size()) + L" · " + update.label);
        if (update.marquee)
            animateProgress(true);
        else if (update.event == WorkerEvent::Phase)
            countProgress(update.current, update.total);
        break;
    case WorkerEvent::Progress:
    case WorkerEvent::ConversionProgress:
        countProgress(update.current, update.total);
        set(Status, update.label);
        break;
    case WorkerEvent::Status:
        set(Status, update.label);
        break;
    case WorkerEvent::ConversionCount:
    case WorkerEvent::None:
        break;
    }
    updateElapsed();
    if (acceptance.updated(update, window, progressMarquee, batch.position(), run.completed))
        stop();
}

void App::done(DWORD code) {
    stageKey = "GUI_RESULT";
    stageStarted = GetTickCount64();
    set(Status, L"正在登记文档处理结果…");
    updateElapsed();
    animateProgress(true);
    UpdateWindow(window);
    worker.join();
    animateProgress(false);
    const bool cancelled = run.finish(code, session.output, session.resultReport);
    auto& document = documents.at(batch.current());
    if (!run.workerFailed && !cancelled) {
        try {
            session.publish(document, run.outcome == L"PARTIAL");
            acceptance.keepReport(session.resultReport, batch.position());
        } catch (const std::exception& exception) {
            code = 1;
            run.workerFailed = true;
            run.error = fromUtf8(exception.what());
            run.problems.push_back({0, L"", L"", L"", run.error, L"TASK_FAILED", L""});
        }
    }
    if (!run.workerFailed && !cancelled && !run.instantSummary.empty()) {
        document.instantSummary = run.instantSummary;
        document.context += run.instantSummary + L"\r\n";
    }
    if (!run.workerFailed && !cancelled && instantAction == InstantAction::None) {
        document.conversionSummary = conversionSummary(run);
        document.context += document.conversionSummary + L"\r\n";
    }
    document.state = cancelled                   ? DocumentState::Cancelled
                     : run.workerFailed          ? DocumentState::Failed
                     : run.outcome == L"PARTIAL" ? DocumentState::Partial
                                                 : DocumentState::Complete;
    document.error = run.error;
    document.stage = run.lastStage;
    document.exitCode = code;
    document.problems = std::move(run.problems);
    document.interrupted = std::move(run.interrupted);
    document.warnings = std::move(run.warnings);
    document.layoutChecked = run.layoutChecked;
    const auto taskDirectory = session.task;
    const bool clean = cleanupTask();
    if (!clean) {
        if (document.state == DocumentState::Complete)
            document.state = DocumentState::Partial;
        document.error += L"\r\n临时文件未清理：" + session.task;
        document.problems.push_back({0, L"", L"", L"", L"任务临时文件未能清理。", L"TASK_FAILED", L""});
        run.workerFailed = true;
        batch.stop();
    }
    updateRow(batch.current());
    redrawCounts();
    if (cancelled)
        batch.stop();
    acceptance.finishedItem(acceptanceView(), code, taskDirectory, clean, cancelled, closePending,
                            batch.position());
    if (acceptance.active() && !acceptance.batch && run.workerFailed) {
        exitCode = 1;
        DestroyWindow(window);
        return;
    }
    batch.advance();
    if (batch.finished())
        finishBatch();
    else
        PostMessageW(window, NextDocument, 0, 0);
    if (acceptance.interactive() && !cancelled && !run.workerFailed && !closePending)
        acceptance.advance(acceptanceView());
}
