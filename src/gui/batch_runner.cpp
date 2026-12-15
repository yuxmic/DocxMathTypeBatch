// 把控件选择转换为任务参数，处理工作进程事件并刷新界面。
#include "gui/main_window.h"

bool App::cleanupTask() {
    const bool reporting = batch.running() && window && IsWindow(window) && !session.task.empty();
    if (!reporting)
        return session.cleanup();
    stageKey = "GUI_CLEANUP";
    stageStarted = GetTickCount64();
    set(Status, ui::tr(L"正在清理界面任务文件…", L"Cleaning up task files…"));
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

void App::launchInstant(const TaskContext& context) {
    std::vector<std::wstring> arguments{L"--worker-convert",  input,        session.output,
                                        session.resultReport, L"paragraph", session.stopFile};
    arguments.push_back(L"--instant=" + std::wstring(instantName(instantAction)));
    if (context.smart)
        arguments.push_back(L"--recognize-headings");
    if (context.linkReferences)
        arguments.push_back(L"--link-text-references");
    const auto& style = context.numbering;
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
        swprintf_s(duration,
                   ui::tr(L"本步 %02llu:%02llu · 总计 %02llu:%02llu", L"Step %02llu:%02llu · Total %02llu:%02llu"),
                   stageMilliseconds / 60000, (stageMilliseconds / 1000) % 60, milliseconds / 60000,
                   (milliseconds / 1000) % 60);
    } else
        swprintf_s(duration, ui::tr(L"已用时 %02llu:%02llu", L"Elapsed %02llu:%02llu"), milliseconds / 60000,
                   (milliseconds / 1000) % 60);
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
    refresh(true);
    acceptance.finishedBatch(window, batchElapsed, batch.stopping(), documents, environmentProblem());
    if (closePending)
        DestroyWindow(window);
}

void App::showBatchResult() {
    const bool hasFailures = std::any_of(batch.order().begin(), batch.order().end(), [&](size_t index) {
        return documents[index].state == DocumentState::Failed;
    });
    const auto partial = std::count_if(batch.order().begin(), batch.order().end(), [&](size_t index) {
        return documents[index].state == DocumentState::Partial;
    });
    if (batch.stopping())
        set(Status, ui::tr(L"已停止", L"Stopped"));
    else if (hasFailures)
        set(Status, ui::tr(L"批次完成 · 有处理失败，点击查看详情", L"Finished with errors · See log"));
    else if (partial)
        set(Status, ui::tr(L"部分完成 ", L"Partial: ") + std::to_wstring(partial) +
                        ui::tr(L" 份 · 请查看详情", L" · See log"));
    else if (instantAction != InstantAction::None) {
        set(Status,
            batch.order().size() == 1 && run.instantSummary.available
                ? run.instantSummary.text()
                : std::wstring(ui::tr(L"编号处理", L"Renumber")) + ui::tr(L" · 批次完成", L" · Batch complete"));
    } else
        set(Status, unverifiedMode(run.mode)
                        ? ui::tr(L"批次完成 · ", L"Complete · ") + std::wstring(ui::modeName(run.mode)) +
                              ui::tr(L"输出未经核验", L" output unverified")
                        : ui::tr(L"批次完成", L"Batch complete"));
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
    set(Status, ui::tr(L"正在准备文档任务…", L"Preparing document…"));
    updateElapsed();
    animateProgress(true);
    UpdateWindow(window);
    auto& document = documents.at(batch.current());
    input = document.output.empty() ? document.path : document.output;
    const bool immediate = instantAction != InstantAction::None;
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
    run.lastStage = {{L"准备任务", L"Preparing task"}};
    document.stage = {};
    document.instantSummary = {};
    document.hasCounts = false;
    document.counts = {};
    SYSTEMTIME started{};
    GetLocalTime(&started);
    wchar_t time[40]{};
    swprintf_s(time, L"%04d-%02d-%02d %02d:%02d:%02d", started.wYear, started.wMonth, started.wDay, started.wHour,
               started.wMinute, started.wSecond);
    auto& context = document.context;
    context = {};
    context.program = executable;
    context.started = time;
    context.renumber = immediate;
    // 日志和工作进程共用本次操作实际生效的选项。
    if (immediate) {
        context.smart = IsDlgButtonChecked(window, SmartNumbering) == BST_CHECKED;
        context.linkReferences = linkReferences();
        context.numbering = rebuildFormat.values;
    } else if (reverseMode) {
        context.reverse = true;
        context.dollar = IsDlgButtonChecked(window, Dollar) == BST_CHECKED;
        context.keepNumbers = switchOn(KeepRightNumbers);
    } else {
        context.scope = selectedScope();
        context.linkReferences = selectedEquation(true, context.scope) && linkReferences();
        context.addNumbers = canAddNumbers() && SendMessageW(control(AddNumbers), CB_GETCURSEL, 0, 0) == 1;
        if (SendMessageW(control(FollowSize), CB_GETCURSEL, 0, 0) == 1)
            context.pointSize = trim(windowText(control(SizeBox)));
        context.convertOmml = ultra || convertOmml;
        if (!ultra) {
            if (context.addNumbers)
                context.numbering = conversionFormat.values;
            if (selectedEquation(false, context.scope))
                context.inlineSpacing = inlineSpacing;
            if (selectedEquation(true, context.scope))
                context.displaySpacing = displaySpacing;
        }
    }
    if (!immediate && !ultra) {
        context.tables = experimental.tables;
        context.textboxes = experimental.textboxes;
        context.headers = experimental.headers;
        context.notes = experimental.notes;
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
            launchInstant(context);
            return;
        }
        const auto& numbering = context.numbering;
        std::wstring styleArgument;
        if (!reverseMode) {
            std::wstring why;
            double points{};
            require(style(points, why), "Valid point size required");
            styleArgument = points == 0 ? L"paragraph" : L"size=" + std::to_wstring(points);
        } else {
            require(validDelimiter(), "One reverse display delimiter required");
            styleArgument = context.dollar ? L"dollar" : L"bracket";
        }

        std::vector<std::wstring> arguments{reverseMode ? L"--worker-reverse" : L"--worker-convert",
                                            input,
                                            session.output,
                                            session.resultReport,
                                            styleArgument,
                                            session.stopFile,
                                            install};
        if (context.keepNumbers)
            arguments.push_back(L"--keep-right-numbers");
        if (context.linkReferences)
            arguments.push_back(L"--preserve-manual-numbers");
        if (context.addNumbers)
            arguments.push_back(L"--numbers");
        if (ultra) {
            arguments.push_back(L"--ultra");
            arguments.push_back(L"--scope=all");
        } else {
            if (!reverseMode) {
                arguments.push_back(context.scope == EquationScope::Inline    ? L"--scope=inline"
                                    : context.scope == EquationScope::Display ? L"--scope=display"
                                                                              : L"--scope=all");
                if (context.addNumbers) {
                    if (numbering.custom)
                        arguments.push_back(L"--number-custom");
                    arguments.push_back(L"--number-format=" + numbering.format);
                    arguments.push_back(L"--number-start=" + std::to_wstring(numbering.start));
                    arguments.push_back(L"--number-chapter=" + std::to_wstring(numbering.chapter));
                    arguments.push_back(L"--number-section=" + std::to_wstring(numbering.section));
                }
                if (context.inlineSpacing.mode)
                    arguments.push_back(L"--inline-spacing=" + spacingArgument(context.inlineSpacing));
                if (context.displaySpacing.mode)
                    arguments.push_back(L"--display-spacing=" + spacingArgument(context.displaySpacing));
                if (!context.convertOmml)
                    arguments.push_back(L"--skip-omml");
            }
            if (context.tables)
                arguments.push_back(L"--experimental-tables");
            if (context.textboxes)
                arguments.push_back(L"--experimental-textboxes");
            if (context.headers)
                arguments.push_back(L"--experimental-headers");
            if (context.notes)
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
            document.context.cleanupPath = session.task;
            document.error += ui::tr(L"；临时文件未清理：", L". Temporary files remain: ") + session.task;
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
    set(Status, ui::tr(L"正在停止并清理当前文档…", L"Stopping and cleaning up…"));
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
        enable(Stop, false);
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
    set(Status, ui::tr(L"正在登记文档处理结果…", L"Recording results…"));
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
    if (!run.workerFailed && !cancelled) {
        document.instantSummary = run.instantSummary;
        document.hasCounts = instantAction == InstantAction::None;
        document.counts = run;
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
        document.context.cleanupPath = session.task;
        document.error += ui::tr(L"\r\n临时文件未清理：", L"\r\nTemporary files remain: ") + session.task;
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
