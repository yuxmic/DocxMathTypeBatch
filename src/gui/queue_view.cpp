// 队列选择、列表展示、文件选择与详情窗口。
#include "gui/main_window.h"

std::vector<size_t> App::queueTargets() const {
    std::vector<size_t> order;
    for (int i = -1; (i = ListView_GetNextItem(control(QueueList), i, LVNI_SELECTED)) >= 0;)
        if (static_cast<size_t>(i) < documents.size())
            order.push_back(static_cast<size_t>(i));
    return BatchController::targets(documents, std::move(order));
}

void App::redrawCounts() {
    size_t pending{}, done{}, partial{}, errors{}, cancelled{};
    for (const auto& item : documents) {
        pending += item.state == DocumentState::Pending;
        done += item.state == DocumentState::Complete;
        partial += item.state == DocumentState::Partial;
        errors += item.state == DocumentState::Failed;
        cancelled += item.state == DocumentState::Cancelled;
    }
    set(Existing, std::to_wstring(documents.size()) +
                      (ui::english() ? (documents.size() == 1 ? L" file" : L" files") : L" 个文件"));
    set(StageHeading, ui::tr(L"待处理 ", L"Pending ") + std::to_wstring(pending) +
                          ui::tr(L"   完成 ", L"   Done ") + std::to_wstring(done) +
                          ui::tr(L"   部分完成 ", L"   Partial ") + std::to_wstring(partial) +
                          ui::tr(L"   失败 ", L"   Failed ") + std::to_wstring(errors) +
                          (cancelled ? ui::tr(L"   已取消 ", L"   Cancelled ") + std::to_wstring(cancelled) : L""));
}

void App::updateRow(size_t index) {
    const auto& document = documents.at(index);
    auto value = document.output.empty() ? fileName(document.path)
                                         : ui::tr(L"【副本】", L"[Copy] ") + fileName(document.output);
    ListView_SetItemText(control(QueueList), static_cast<int>(index), 0, value.data());
    const auto& stamp = document.outputStamp;
    const auto size = stamp.valid
                          ? (static_cast<ULONGLONG>(stamp.value.nFileSizeHigh) << 32) | stamp.value.nFileSizeLow
                          : document.bytes;
    wchar_t bytes[48]{};
    swprintf_s(bytes, size >= 1024 * 1024 ? L"%.1f MB" : L"%.0f KB",
               size >= 1024 * 1024 ? size / 1048576.0 : std::max(1.0, size / 1024.0));
    ListView_SetItemText(control(QueueList), static_cast<int>(index), 1, bytes);
    const std::wstring state =
        unverifiedMode(document.mode) &&
                (document.state == DocumentState::Complete || document.state == DocumentState::Partial)
            ? std::wstring(document.state == DocumentState::Complete ? ui::tr(L"完成·", L"Done·")
                                                                     : ui::tr(L"部分·", L"Part·")) +
                  ui::modeName(document.mode)
        : document.state == DocumentState::Complete && !document.warnings.empty()
            ? ui::tr(L"完成·提醒", L"Review")
            : documentStateName(document.state);
    ListView_SetItemText(control(QueueList), static_cast<int>(index), 2, const_cast<wchar_t*>(state.c_str()));
    ListView_SetItemText(control(QueueList), static_cast<int>(index), 3, const_cast<wchar_t*>(L"×"));
    ListView_SetItemText(control(QueueList), static_cast<int>(index), 4,
                         const_cast<wchar_t*>(ui::tr(L"查看", L"View")));
}

void App::addInputs(const std::vector<std::wstring>& paths) {
    require(!batch.running(), "Wait for current batch before changing inputs");
    size_t skipped{};
    for (const auto& path : paths) {
        const auto resolved = absolutePath(path.c_str());
        const auto name = fileName(resolved);
        if (!supportedWordFile(name) || name.rfind(L"~$", 0) == 0 ||
            std::any_of(documents.begin(), documents.end(), [&](const QueuedDocument& item) {
                return _wcsicmp(item.path.c_str(), resolved.c_str()) == 0 ||
                       _wcsicmp(item.output.c_str(), resolved.c_str()) == 0;
            })) {
            ++skipped;
            continue;
        }
        const auto identity = fileStamp(resolved);
        if (!identity.valid || (identity.value.dwFileAttributes & FILE_ATTRIBUTE_DIRECTORY)) {
            ++skipped;
            continue;
        }
        if (std::any_of(documents.begin(), documents.end(),
                        [&](const QueuedDocument& item) { return sameFile(item.outputStamp, identity); })) {
            ++skipped;
            continue;
        }
        ULARGE_INTEGER size{};
        size.HighPart = identity.value.nFileSizeHigh;
        size.LowPart = identity.value.nFileSizeLow;
        documents.push_back({resolved, L"", L"", size.QuadPart, DocumentState::Pending});
        auto label = fileName(resolved);
        LVITEMW row{};
        row.mask = LVIF_TEXT | LVIF_IMAGE;
        row.iItem = static_cast<int>(documents.size() - 1);
        row.pszText = label.data();
        row.iImage = 0;
        ListView_InsertItem(control(QueueList), &row);
        updateRow(documents.size() - 1);
    }
    if (!documents.empty())
        input = documents.front().path;
    run.summary = false;
    redrawCounts();
    refresh();
    if (skipped)
        set(Status, ui::tr(L"已跳过 ", L"Skipped ") + std::to_wstring(skipped) +
                        ui::tr(L" 个重复或不支持的文件", L" duplicate or unsupported files"));
}

void App::chooseInput(const std::wstring& path) {
    addInputs({path});
    if (acceptance.interactive())
        acceptance.advance(acceptanceView());
}

void App::removeDocument(int index) {
    if (batch.running() || index < 0 || static_cast<size_t>(index) >= documents.size())
        return;
    run.summary = false;
    documents.erase(documents.begin() + index);
    ListView_DeleteItem(control(QueueList), index);
    input = documents.empty() ? L"" : documents.front().path;
    redrawCounts();
    refresh();
}

void App::selectFile() {
    std::vector<wchar_t> paths(65536);
    OPENFILENAMEW dialog{sizeof(dialog)};
    dialog.hwndOwner = window;
    dialog.lpstrFilter =
        ui::tr(L"Word 文档 (*.doc; *.docx)\0*.doc;*.docx\0\0", L"Word documents (*.doc; *.docx)\0*.doc;*.docx\0\0");
    dialog.lpstrFile = paths.data();
    dialog.nMaxFile = static_cast<DWORD>(paths.size());
    dialog.Flags = OFN_FILEMUSTEXIST | OFN_PATHMUSTEXIST | OFN_NOCHANGEDIR | OFN_EXPLORER | OFN_ALLOWMULTISELECT;
    if (GetOpenFileNameW(&dialog)) {
        std::vector<std::wstring> selected;
        const std::wstring first = paths.data();
        auto next = paths.data() + first.size() + 1;
        if (!*next)
            selected.push_back(first);
        else
            for (; *next; next += wcslen(next) + 1)
                selected.push_back(first + L"\\" + next);
        addInputs(selected);
    }
}

void App::selectDirectory(bool addFolder) {
    ComPtr<IFileOpenDialog> dialog;
    check(CoCreateInstance(CLSID_FileOpenDialog, nullptr, CLSCTX_INPROC_SERVER, IID_PPV_ARGS(&dialog)),
          "Open output folder picker");
    DWORD options{};
    check(dialog->GetOptions(&options), "Folder dialog options");
    check(dialog->SetOptions(options | FOS_PICKFOLDERS | FOS_FORCEFILESYSTEM), "Folder selection mode");
    dialog->SetTitle(addFolder ? ui::tr(L"选择文档所在文件夹", L"Choose a folder with documents")
                               : ui::tr(L"选择输出文件夹", L"Choose an output folder"));
    const auto shown = dialog->Show(window);
    if (shown == HRESULT_FROM_WIN32(ERROR_CANCELLED))
        return;
    check(shown, "Show folder picker");
    ComPtr<IShellItem> selected;
    check(dialog->GetResult(&selected), "Selected output folder");
    PWSTR path{};
    check(selected->GetDisplayName(SIGDN_FILESYSPATH, &path), "Output folder path");
    const std::wstring directory = path;
    CoTaskMemFree(path);
    if (addFolder) {
        std::vector<std::wstring> paths;
        WIN32_FIND_DATAW entry{};
        const auto search = FindFirstFileW((directory + L"\\*.doc*").c_str(), &entry);
        if (search != INVALID_HANDLE_VALUE) {
            do {
                if (!(entry.dwFileAttributes & FILE_ATTRIBUTE_DIRECTORY) && supportedWordFile(entry.cFileName))
                    paths.push_back(directory + L"\\" + entry.cFileName);
            } while (FindNextFileW(search, &entry));
            FindClose(search);
        }
        std::sort(paths.begin(), paths.end(),
                  [](const auto& a, const auto& b) { return _wcsicmp(a.c_str(), b.c_str()) < 0; });
        addInputs(paths);
    } else {
        customDirectory = directory;
        CheckRadioButton(window, OriginalDirectory, CustomDirectory, CustomDirectory);
        refresh();
    }
}

void App::openDocument(int index) {
    if (index < 0 || static_cast<size_t>(index) >= documents.size())
        return;
    const auto& item = documents[static_cast<size_t>(index)];
    if (item.state == DocumentState::Running)
        return;
    if (!item.output.empty())
        require(reinterpret_cast<INT_PTR>(
                    ShellExecuteW(window, L"open", item.output.c_str(), nullptr, nullptr, SW_SHOWNORMAL)) > 32,
                "Open verified result");
    else if (item.state == DocumentState::Failed || item.state == DocumentState::Cancelled)
        showDetails(index);
    else if (!item.error.empty() || !item.context.program.empty())
        showDetails(index);
}

std::wstring App::detailsText(int index) const {
    return documentDetails(documents.at(static_cast<size_t>(index)), environmentProblem());
}

INT_PTR CALLBACK App::detailsProc(HWND dialog, UINT message, WPARAM wparam, LPARAM lparam) {
    auto data = reinterpret_cast<DetailsView*>(GetWindowLongPtrW(dialog, DWLP_USER));
    if (message == WM_INITDIALOG) {
        data = reinterpret_cast<DetailsView*>(lparam);
        SetWindowLongPtrW(dialog, DWLP_USER, reinterpret_cast<LONG_PTR>(data));
        auto app = data->app;
        SetWindowTextW(dialog, ui::tr(L"转换详情", L"Processing details"));
        RECT outer{0, 0, app->px(680), app->px(450)}, parent{};
        AdjustWindowRectExForDpi(&outer, WS_POPUP | WS_CAPTION | WS_SYSMENU | DS_MODALFRAME, FALSE,
                                 WS_EX_DLGMODALFRAME, app->dpi);
        GetWindowRect(app->window, &parent);
        SetWindowPos(dialog, nullptr, (parent.left + parent.right - outer.right + outer.left) / 2,
                     (parent.top + parent.bottom - outer.bottom + outer.top) / 2, outer.right - outer.left,
                     outer.bottom - outer.top, SWP_NOZORDER);
        // 人读摘要自动换行；底层日志通过独立视图查看，保留原生文本选择和键盘操作。
        auto edit = CreateWindowExW(0, L"EDIT", L"",
                                    WS_CHILD | WS_VISIBLE | WS_TABSTOP | WS_BORDER | WS_VSCROLL | ES_MULTILINE |
                                        ES_AUTOVSCROLL | ES_READONLY,
                                    app->px(16), app->px(16), app->px(648), app->px(374), dialog,
                                    reinterpret_cast<HMENU>(static_cast<INT_PTR>(301)), app->instance, nullptr);
        require(edit != nullptr, "Create conversion log view");
        SendMessageW(edit, WM_SETFONT, reinterpret_cast<WPARAM>(app->body), TRUE);
        SendMessageW(edit, EM_SETLIMITTEXT, 8 * 1024 * 1024, 0);
        SetWindowTextW(edit, data->summary.c_str());
        for (const auto& button : {std::make_pair(303, ui::tr(L"原始日志", L"Raw log")),
                                   std::make_pair(302, ui::tr(L"复制全部", L"Copy all")),
                                   std::make_pair(IDOK, ui::tr(L"关闭", L"Close"))}) {
            auto child = CreateWindowExW(
                0, L"BUTTON", button.second, WS_CHILD | WS_VISIBLE | WS_TABSTOP | BS_OWNERDRAW,
                app->px(button.first == 303   ? 16
                        : button.first == 302 ? 456
                                              : 564),
                app->px(404), app->px(100), app->px(32), dialog,
                reinterpret_cast<HMENU>(static_cast<INT_PTR>(button.first)), app->instance, nullptr);
            require(child != nullptr, "Create log dialog button");
            SendMessageW(child, WM_SETFONT, reinterpret_cast<WPARAM>(app->body), TRUE);
            SetWindowSubclass(child, paintControl, 1, reinterpret_cast<DWORD_PTR>(app));
        }
        SetFocus(GetDlgItem(dialog, IDOK));
        return FALSE;
    }
    if (!data)
        return FALSE;
    if (message == WM_CTLCOLORSTATIC || message == WM_CTLCOLOREDIT) {
        SetTextColor(reinterpret_cast<HDC>(wparam), RGB(31, 43, 55));
        SetBkColor(reinterpret_cast<HDC>(wparam), RGB(255, 255, 255));
        return reinterpret_cast<INT_PTR>(data->app->white);
    }
    if (message == WM_ERASEBKGND) {
        RECT rect{};
        GetClientRect(dialog, &rect);
        FillRect(reinterpret_cast<HDC>(wparam), &rect, data->app->white);
        return TRUE;
    }
    if (message == WM_DRAWITEM) {
        data->app->drawItem(*reinterpret_cast<DRAWITEMSTRUCT*>(lparam));
        return TRUE;
    }
    if (message == WM_COMMAND) {
        if (LOWORD(wparam) == 303 && HIWORD(wparam) == BN_CLICKED) {
            data->showRaw = !data->showRaw;
            SetDlgItemTextW(dialog, 301, (data->showRaw ? data->raw : data->summary).c_str());
            SetDlgItemTextW(dialog, 303,
                            data->showRaw ? ui::tr(L"返回摘要", L"Summary") : ui::tr(L"原始日志", L"Raw log"));
            SendDlgItemMessageW(dialog, 301, EM_SETSEL, 0, 0);
            SendDlgItemMessageW(dialog, 301, EM_SCROLLCARET, 0, 0);
            return TRUE;
        }
        if (LOWORD(wparam) == 302) {
            SendDlgItemMessageW(dialog, 301, EM_SETSEL, 0, -1);
            SendDlgItemMessageW(dialog, 301, WM_COPY, 0, 0);
            return TRUE;
        }
        if (LOWORD(wparam) == IDOK || LOWORD(wparam) == IDCANCEL) {
            EndDialog(dialog, 0);
            return TRUE;
        }
    }
    if (message == WM_CLOSE) {
        EndDialog(dialog, 0);
        return TRUE;
    }
    return FALSE;
}

void App::showDetails(int index) {
    if (index < 0 || static_cast<size_t>(index) >= documents.size())
        return;
    DetailsView data{this, documentSummary(documents.at(static_cast<size_t>(index)), environmentProblem()),
                     detailsText(index)};
    struct DialogTemplate {
        DLGTEMPLATE dialog;
        WORD menu{}, windowClass{}, title{};
    } layout{};
    layout.dialog.style = WS_POPUP | WS_CAPTION | WS_SYSMENU | DS_MODALFRAME;
    layout.dialog.cx = 340;
    layout.dialog.cy = 225;
    require(DialogBoxIndirectParamW(instance, &layout.dialog, window, detailsProc,
                                    reinterpret_cast<LPARAM>(&data)) != -1,
            "Open conversion details");
}

void App::queueMenu(LPARAM location) {
    POINT point{static_cast<short>(LOWORD(location)), static_cast<short>(HIWORD(location))};
    int index = -1;
    if (point.x == -1 && point.y == -1) {
        index = ListView_GetNextItem(control(QueueList), -1, LVNI_SELECTED);
        if (index >= 0) {
            RECT rect{};
            ListView_GetItemRect(control(QueueList), index, &rect, LVIR_BOUNDS);
            point = {rect.left, rect.bottom};
            ClientToScreen(control(QueueList), &point);
        }
    } else {
        LVHITTESTINFO hit{};
        hit.pt = point;
        ScreenToClient(control(QueueList), &hit.pt);
        index = ListView_SubItemHitTest(control(QueueList), &hit);
    }
    if (index < 0 || static_cast<size_t>(index) >= documents.size())
        return;
    ListView_SetItemState(control(QueueList), index, LVIS_SELECTED | LVIS_FOCUSED, LVIS_SELECTED | LVIS_FOCUSED);
    const auto menu = CreatePopupMenu();
    require(menu != nullptr, "Create document context menu");
    AppendMenuW(menu, MF_STRING, 1, ui::tr(L"转换详情", L"Processing details"));
    auto& item = documents[static_cast<size_t>(index)];
    if (!batch.running() && !item.output.empty())
        AppendMenuW(menu, MF_STRING, 2,
                    ui::tr(L"从原件重新处理（保留已存副本）", L"Process original again (keep saved copy)"));
    const auto command =
        TrackPopupMenu(menu, TPM_RETURNCMD | TPM_RIGHTBUTTON, point.x, point.y, 0, window, nullptr);
    DestroyMenu(menu);
    if (command == 1)
        showDetails(index);
    if (command == 2 && !batch.running()) {
        item = QueuedDocument{item.path, L"", L"", item.bytes, DocumentState::Pending};
        ListView_SetItemState(control(QueueList), -1, 0, LVIS_SELECTED);
        ListView_SetItemState(control(QueueList), index, LVIS_SELECTED | LVIS_FOCUSED,
                              LVIS_SELECTED | LVIS_FOCUSED);
        updateRow(static_cast<size_t>(index));
        run.summary = false;
        redrawCounts();
        refresh();
        set(Status, ui::tr(L"已切回原件，点击操作按钮另存新副本",
                           L"Original selected. The next run will create a new copy."));
    }
}
