// Windows 入口与消息分派。工作进程共用无界面转换入口。
#include "gui/main_window.h"
#include "worker_entry.h"
#include "agent_interface.h"
// 启用系统新版控件外观；绘制仍使用原生 Windows API。
#pragma comment(                                                                                                   \
    linker,                                                                                                        \
    "\"/manifestdependency:type='win32' name='Microsoft.Windows.Common-Controls' version='6.0.0.0' processorArchitecture='*' publicKeyToken='6595b64144ccf1df' language='*'\"")
static LRESULT CALLBACK windowProc(HWND window, UINT message, WPARAM wparam, LPARAM lparam) {
    auto app = reinterpret_cast<App*>(GetWindowLongPtrW(window, GWLP_USERDATA));
    if (message == WM_NCCREATE) {
        app = reinterpret_cast<App*>(reinterpret_cast<CREATESTRUCTW*>(lparam)->lpCreateParams);
        app->window = window;
        SetWindowLongPtrW(window, GWLP_USERDATA, reinterpret_cast<LONG_PTR>(app));
    }
    if (!app)
        return DefWindowProcW(window, message, wparam, lparam);
    try {
        switch (message) {
        case WM_CREATE:
            app->create();
            return 0;
        case WM_SIZE:
            app->layout();
            return 0;
        case WM_DPICHANGED: {
            app->dpi = HIWORD(wparam);
            app->createFonts();
            const auto rect = reinterpret_cast<RECT*>(lparam);
            SetWindowPos(window, nullptr, rect->left, rect->top, rect->right - rect->left, rect->bottom - rect->top,
                         SWP_NOZORDER | SWP_NOACTIVATE);
            app->layout();
            return 0;
        }
        case WM_GETMINMAXINFO: {
            auto info = reinterpret_cast<MINMAXINFO*>(lparam);
            RECT rect{0, 0, app->px(800), app->px(560)};
            AdjustWindowRectExForDpi(&rect, WS_OVERLAPPEDWINDOW, TRUE, WS_EX_CONTROLPARENT, app->dpi);
            info->ptMinTrackSize = {rect.right - rect.left, rect.bottom - rect.top};
            return 0;
        }
        case WM_PAINT:
            app->paint();
            return 0;
        case WM_PRINTCLIENT:
            app->paint(reinterpret_cast<HDC>(wparam));
            return 0;
        case WM_CTLCOLORSTATIC:
        case WM_CTLCOLOREDIT: {
            HDC dc = reinterpret_cast<HDC>(wparam);
            const int id = GetDlgCtrlID(reinterpret_cast<HWND>(lparam));
            const bool outer = id == Status || id == Elapsed || id == Environment;
            const bool muted = id == Existing || id == Environment;
            SetTextColor(dc, IsWindowEnabled(reinterpret_cast<HWND>(lparam))
                                 ? (muted ? MutedTextColor : RGB(31, 43, 55))
                                 : DisabledTextColor);
            SetBkColor(dc, outer ? RGB(246, 248, 250) : RGB(255, 255, 255));
            return reinterpret_cast<LRESULT>(outer ? app->background : app->white);
        }
        case WM_DRAWITEM:
            app->drawItem(*reinterpret_cast<DRAWITEMSTRUCT*>(lparam));
            return TRUE;
        case WM_ERASEBKGND:
            return TRUE;
        case WM_HSCROLL:
            if (reinterpret_cast<HWND>(lparam) == app->control(FastConversion)) {
                app->setConversionMode(
                    static_cast<ConversionMode>(SendMessageW(app->control(FastConversion), TBM_GETPOS, 0, 0)));
                return 0;
            }
            if (reinterpret_cast<HWND>(lparam) == app->control(KeepRightNumbers)) {
                app->syncKeepNumbersSwitch();
                return 0;
            }
            break;
        case WM_COMMAND: {
            const int id = LOWORD(wparam), notification = HIWORD(wparam);
            if (id == ui::ChineseCommand || id == ui::EnglishCommand)
                app->selectLanguage(id == ui::EnglishCommand ? ui::Language::English : ui::Language::Chinese);
            else if (id == ui::AboutCommand)
                app->showAbout();
            else if ((id == Forward || id == Reverse) && notification == BN_CLICKED)
                app->setDirection(id == Reverse);
            else if ((id == Bracket || id == Dollar || id == LinkTextReferences) && notification == BN_CLICKED)
                app->refresh();
            else if (id == Choose && notification == BN_CLICKED)
                app->selectFile();
            else if (id == AddFolder && notification == BN_CLICKED)
                app->selectDirectory(true);
            else if ((id == Advanced || (id == RebuildAdvanced && !app->reverseMode)) &&
                     notification == BN_CLICKED && IsWindowEnabled(app->control(id)))
                app->advancedSettings(id == RebuildAdvanced);
            else if (id == KeepRightNumbersLabel && notification == STN_CLICKED && !app->batch.running()) {
                SendMessageW(app->control(KeepRightNumbers), TBM_SETPOS, TRUE, !app->switchOn(KeepRightNumbers));
            } else if (id == RebuildNumbers && notification == BN_CLICKED && IsWindowEnabled(app->control(id)))
                app->startRebuild();
            else if (id == ClearQueue && notification == BN_CLICKED && !app->batch.running()) {
                app->run.summary = false;
                app->documents.clear();
                ListView_DeleteAllItems(app->control(QueueList));
                app->input.clear();
                app->batchStarted = app->batchElapsed = 0;
                app->updateElapsed();
                app->redrawCounts();
                app->refresh();
            } else if (id == ChooseDirectory && notification == BN_CLICKED)
                app->selectDirectory();
            else if (id == Start && notification == BN_CLICKED)
                app->startConversion();
            else if (id == Stop && notification == BN_CLICKED && IsWindowEnabled(app->control(id)))
                app->stop();
            else if (((id == ModeBox || id == FollowSize || id == AddNumbers) && notification == CBN_SELCHANGE) ||
                     ((id == OriginalDirectory || id == CustomDirectory) && notification == BN_CLICKED)) {
                if (id == FollowSize)
                    app->layout();
                app->refresh();
            } else if (id == NameBox && notification == EN_CHANGE && IsWindowEnabled(app->control(NameBox))) {
                const auto suffix = windowText(app->control(NameBox));
                if (suffix != app->newCopySuffix()) {
                    app->newCopySuffix() = suffix;
                    app->refresh();
                }
            } else if (((id == ModeBox || id == FollowSize || id == AddNumbers) &&
                        notification == CBN_EDITCHANGE) ||
                       (id == SizeBox && notification == EN_CHANGE))
                app->refresh();
            else if (id == OpenReport && notification == BN_CLICKED) {
                int index = ListView_GetNextItem(app->control(QueueList), -1, LVNI_SELECTED);
                if (index < 0 && !app->documents.empty())
                    index = 0;
                app->showDetails(index);
            } else if (notification == BN_CLICKED && (id == OpenOutput || id == OpenFolder)) {
                const auto path = id == OpenOutput ? app->session.output : parentPath(app->session.output);
                require(reinterpret_cast<INT_PTR>(
                            ShellExecuteW(window, L"open", path.c_str(), nullptr, nullptr, SW_SHOWNORMAL)) > 32,
                        "Open verified result");
            }
            return 0;
        }
        case WM_NOTIFY: {
            auto header = reinterpret_cast<NMHDR*>(lparam);
            if (header->hwndFrom == app->helpTooltip && header->code == TTN_GETDISPINFOW) {
                // 按需读取当前批次和副本状态，切换语言或队列后不沿用旧提示。
                auto help = reinterpret_cast<NMTTDISPINFOW*>(lparam);
                const auto id = GetDlgCtrlID(reinterpret_cast<HWND>(header->idFrom));
                help->lpszText = id == FastConversion ? const_cast<wchar_t*>(app->modeHint)
                                 : id == OutputHeading ? app->outputHint.data() : app->queueHint.data();
                return 0;
            }
            if (header->idFrom == QueueList) {
                if (header->code == LVN_ITEMCHANGED && !app->batch.running()) {
                    const auto change = reinterpret_cast<NMLISTVIEW*>(lparam);
                    if ((change->uOldState ^ change->uNewState) & LVIS_SELECTED)
                        app->refresh();
                }
                if (header->code == NM_CLICK) {
                    const auto click = reinterpret_cast<NMITEMACTIVATE*>(lparam);
                    if (click->iSubItem == 3)
                        app->removeDocument(click->iItem);
                    else if (click->iSubItem == 4)
                        app->showDetails(click->iItem);
                }
                if (header->code == NM_DBLCLK) {
                    const auto click = reinterpret_cast<NMITEMACTIVATE*>(lparam);
                    if (click->iSubItem < 3)
                        app->openDocument(click->iItem);
                }
                if (header->code == LVN_KEYDOWN) {
                    const auto key = reinterpret_cast<NMLVKEYDOWN*>(lparam);
                    if (key->wVKey == VK_DELETE) {
                        for (int i = static_cast<int>(app->documents.size()) - 1; i >= 0; --i)
                            if (ListView_GetItemState(app->control(QueueList), i, LVIS_SELECTED))
                                app->removeDocument(i);
                    } else if (key->wVKey == VK_RETURN)
                        app->openDocument(ListView_GetNextItem(app->control(QueueList), -1, LVNI_SELECTED));
                }
                if (header->code == LVN_GETINFOTIPW) {
                    auto tip = reinterpret_cast<NMLVGETINFOTIPW*>(lparam);
                    if (tip->iItem >= 0 && static_cast<size_t>(tip->iItem) < app->documents.size()) {
                        const auto& item = app->documents[static_cast<size_t>(tip->iItem)];
                        const auto text =
                            ui::tr(L"原件：", L"Original: ") + item.path +
                            (item.output.empty() ? L""
                                                 : ui::tr(L"\r\n当前副本：", L"\r\nCurrent copy: ") + item.output) +
                            (item.error.empty() ? L"" : L"\r\n" + documentErrorHint(item));
                        wcsncpy_s(tip->pszText, static_cast<size_t>(tip->cchTextMax), text.c_str(), _TRUNCATE);
                    }
                    return 0;
                }
                if (header->code == NM_CUSTOMDRAW) {
                    auto draw = reinterpret_cast<NMLVCUSTOMDRAW*>(lparam);
                    if (draw->nmcd.dwDrawStage == CDDS_PREPAINT)
                        return CDRF_NOTIFYITEMDRAW;
                    if (draw->nmcd.dwDrawStage == CDDS_ITEMPREPAINT)
                        return CDRF_NOTIFYSUBITEMDRAW;
                    if (draw->nmcd.dwDrawStage == (CDDS_ITEMPREPAINT | CDDS_SUBITEM) && draw->iSubItem == 4) {
                        draw->clrText = RGB(9, 126, 132);
                        return CDRF_NEWFONT;
                    }
                    if (draw->nmcd.dwDrawStage == (CDDS_ITEMPREPAINT | CDDS_SUBITEM) && draw->iSubItem == 2 &&
                        draw->nmcd.dwItemSpec < app->documents.size()) {
                        const auto state = app->documents[draw->nmcd.dwItemSpec].state;
                        draw->clrText = state == DocumentState::Failed     ? RGB(184, 63, 63)
                                        : state == DocumentState::Partial  ? RGB(163, 113, 35)
                                        : state == DocumentState::Complete ? RGB(17, 129, 124)
                                                                           : RGB(104, 120, 133);
                        return CDRF_NEWFONT;
                    }
                }
            }
            if (header->idFrom == SizeSpin && header->code == UDN_DELTAPOS) {
                const auto change = reinterpret_cast<NMUPDOWN*>(lparam);
                double size = wcstod(windowText(app->control(SizeBox)).c_str(), nullptr);
                if (!std::isfinite(size))
                    size = 12;
                size = std::clamp(size + change->iDelta, 1.0, 256.0);
                wchar_t value[40]{};
                swprintf_s(value, L"%.2f", size);
                app->set(SizeBox, value);
                return TRUE;
            }
            return 0;
        }
        case WM_DROPFILES: {
            HDROP drop = reinterpret_cast<HDROP>(wparam);
            std::vector<std::wstring> paths;
            const UINT count = DragQueryFileW(drop, 0xFFFFFFFF, nullptr, 0);
            for (UINT i = 0; i < count; ++i) {
                const auto length = DragQueryFileW(drop, i, nullptr, 0);
                std::wstring path(static_cast<size_t>(length) + 1, L'\0');
                DragQueryFileW(drop, i, path.data(), length + 1);
                path.resize(length);
                paths.push_back(std::move(path));
            }
            DragFinish(drop);
            if (app->batch.running())
                app->set(Status, ui::tr(L"当前批次完成后可添加文档。", L"Add files when this batch finishes."));
            else
                app->addInputs(paths);
            return 0;
        }
        case WM_CONTEXTMENU:
            if (reinterpret_cast<HWND>(wparam) == app->control(QueueList)) {
                app->queueMenu(lparam);
                return 0;
            }
            break;
        case WorkerLine: {
            std::unique_ptr<std::string> line(reinterpret_cast<std::string*>(lparam));
            app->line(*line);
            return 0;
        }
        case WorkerLog: {
            std::unique_ptr<std::string> log(reinterpret_cast<std::string*>(lparam));
            app->documents.at(app->batch.order().at(app->batch.position())).trace = std::move(*log);
            return 0;
        }
        case WorkerDone:
            app->done(static_cast<DWORD>(wparam));
            return 0;
        case BeginInput:
            if (app->acceptance.batch) {
                app->addInputs(app->acceptance.inputs);
                app->acceptance.readyBatch(app->acceptanceView());
            } else
                app->chooseInput(app->input);
            return 0;
        case NextDocument:
            app->nextDocument();
            return 0;
        case WM_TIMER:

            if (wparam == 2) {
                KillTimer(window, 2);
                SendMessageW(window, WM_COMMAND, MAKEWPARAM(Start, BN_CLICKED),
                             reinterpret_cast<LPARAM>(app->control(Start)));
            }
            if (wparam == 3) {
                KillTimer(window, 3);
                DestroyWindow(window);
            }
            if (wparam == 4)
                app->updateElapsed();
            return 0;
        case WM_CLOSE:
            app->saveSettings();
            if (app->batch.running()) {
                app->closePending = true;
                app->stop();
                app->set(Status, ui::tr(L"正在结束当前任务并清理…", L"Stopping and cleaning up…"));
            } else
                DestroyWindow(window);
            return 0;
        case WM_DESTROY:
            PostQuitMessage(app->exitCode);
            return 0;
        }
    } catch (const std::exception& error) {
        app->run.error = fromUtf8(error.what());
        app->set(Status, ui::tr(L"操作未完成：", L"Operation failed: ") + app->run.error);
        if (app->acceptance.active()) {
            // 开发验收保留 GUI 自身的失败原因，不能只记录子工作进程而丢失控件检查错误。
            try {
                app->acceptance.failed(app->run.error);
            } catch (...) {
            }
            app->exitCode = 1;
            if (app->run.busy) {
                app->closePending = true;
                app->stop();
            } else
                DestroyWindow(window);
        } else if (message == WorkerLine)
            app->run.workerFailed = true;
        if (message == WM_CREATE)
            return -1;
    }
    return DefWindowProcW(window, message, wparam, lparam);
}

int WINAPI wWinMain(HINSTANCE instance, HINSTANCE, PWSTR, int show) {
    int argc{};
    wchar_t** argv = CommandLineToArgvW(GetCommandLineW(), &argc);
    if (!argv)
        return 1;
    if (argc > 1 && std::wstring(argv[1]) == L"--describe") {
        const int code = agentDescribe(argc, argv);
        LocalFree(argv);
        return code;
    }
    if (argc == 2 && std::wstring(argv[1]) == L"--help") {
        const int code = agentHelp();
        LocalFree(argv);
        return code;
    }
    if (argc > 3 && std::wstring(argv[1]) == L"--task-run") {
        const int code = runMappedWorker(argc, argv);
        LocalFree(argv);
        return code;
    }
    if (argc > 1 &&
        (std::wstring(argv[1]) == L"--worker-scan" || std::wstring(argv[1]) == L"--worker-convert" ||
         std::wstring(argv[1]) == L"--worker-reverse" || std::wstring(argv[1]) == L"--worker-recover")) {
        const int code = superviseTask(argc, argv);
        LocalFree(argv);
        return code;
    }
    if (argc > 1 && std::wstring(argv[1]) != L"--ui-test" && std::wstring(argv[1]) != L"--ui-batch-test") {
        std::puts("{\"Status\":\"FAILED\",\"ErrorCode\":\"INVALID_ARGUMENT\",\"Message\":\"Unknown command; use "
                  "--help\"}");
        LocalFree(argv);
        return 2;
    }
    SetProcessDpiAwarenessContext(DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2);
    const auto initialized = CoInitializeEx(nullptr, COINIT_APARTMENTTHREADED);
    if (FAILED(initialized)) {
        LocalFree(argv);
        return 1;
    }
    int code = 1;
    try {
        // 图形服务只在主界面启动，工作进程不加载界面绘制资源。
        struct GraphicsSession {
            ULONG_PTR token{};
            GraphicsSession() {
                Gdiplus::GdiplusStartupInput input;
                require(Gdiplus::GdiplusStartup(&token, &input, nullptr) == Gdiplus::Ok, "Start native graphics");
            }
            ~GraphicsSession() { Gdiplus::GdiplusShutdown(token); }
        } graphics;
        App app;
        app.instance = instance;
        wchar_t executable[32768]{};
        require(GetModuleFileNameW(nullptr, executable, 32768) > 0, "GUI executable path");
        app.executable = executable;
        app.acceptance.configure(argc, argv);
        if (app.acceptance.active()) {
            app.input = app.acceptance.inputs.front();
            app.reverseMode = app.acceptance.initialReverse;
        }
        INITCOMMONCONTROLSEX controls{sizeof(controls), ICC_PROGRESS_CLASS | ICC_UPDOWN_CLASS |
                                                            ICC_LISTVIEW_CLASSES | ICC_BAR_CLASSES |
                                                            ICC_LINK_CLASS};
        require(InitCommonControlsEx(&controls) != 0, "Windows common controls");
        WNDCLASSEXW cls{sizeof(cls)};
        cls.style = CS_HREDRAW | CS_VREDRAW;
        cls.lpfnWndProc = windowProc;
        cls.hInstance = instance;
        cls.hCursor = LoadCursorW(nullptr, IDC_ARROW);
        cls.hIcon = LoadIconW(instance, MAKEINTRESOURCEW(1));
        cls.hIconSm =
            static_cast<HICON>(LoadImageW(instance, MAKEINTRESOURCEW(1), IMAGE_ICON, GetSystemMetrics(SM_CXSMICON),
                                          GetSystemMetrics(SM_CYSMICON), LR_SHARED));
        cls.lpszClassName = L"DocxMathTypeBatch.B";
        require(RegisterClassExW(&cls) != 0, "Register native GUI window");
        const UINT dpi = GetDpiForSystem();
        RECT rect{0, 0, MulDiv(864, static_cast<int>(dpi), 96), MulDiv(560, static_cast<int>(dpi), 96)};
        AdjustWindowRectExForDpi(&rect, WS_OVERLAPPEDWINDOW, TRUE, WS_EX_CONTROLPARENT, dpi);
        HWND window =
            CreateWindowExW(WS_EX_CONTROLPARENT, cls.lpszClassName, L"DocxMathTypeBatch",
                            WS_OVERLAPPEDWINDOW | WS_CLIPCHILDREN, CW_USEDEFAULT, CW_USEDEFAULT,
                            rect.right - rect.left, rect.bottom - rect.top, nullptr, nullptr, instance, &app);
        require(window != nullptr, "Create B dual-column workbench");
        ShowWindow(window, show);
        UpdateWindow(window);
        if (!app.input.empty())
            PostMessageW(window, BeginInput, 0, 0);
        MSG message{};
        int retrieved{};
        while ((retrieved = GetMessageW(&message, nullptr, 0, 0)) > 0)
            if (!IsDialogMessageW(window, &message)) {
                TranslateMessage(&message);
                DispatchMessageW(&message);
            }
        require(retrieved == 0, "GUI message loop");
        code = static_cast<int>(message.wParam);
    } catch (const std::exception& error) {
        MessageBoxW(nullptr, fromUtf8(error.what()).c_str(), L"DocxMathTypeBatch", MB_OK | MB_ICONERROR);
    }
    CoUninitialize();
    LocalFree(argv);
    return code;
}
