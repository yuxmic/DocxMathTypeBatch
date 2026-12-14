// 高级选项对话框及编号格式预览。
#include "gui/main_window.h"

EquationNumbering App::advancedNumbering(HWND dialog) {
    EquationNumbering settings;
    settings.custom = IsDlgButtonChecked(dialog, 221) == BST_CHECKED;
    auto integerValue = [&](int id) {
        const auto value = settingNumber(windowText(GetDlgItem(dialog, id)), 1, 999999);
        require(value == std::floor(value), "Integer number required");
        return static_cast<long>(value);
    };
    if (GetDlgItem(dialog, 232)) {
        settings.start = integerValue(232);
        settings.chapter = integerValue(230);
        settings.section = integerValue(231);
    }
    if (IsDlgButtonChecked(dialog, 221) == BST_CHECKED)
        settings.format = windowText(GetDlgItem(dialog, 229));
    else {
        const wchar_t styles[] = L"1aAiI";
        const auto separator = windowText(GetDlgItem(dialog, 228));
        require(separator.size() <= 8, "Separator is at most eight characters");
        settings.format.clear();
        for (int row = 0; row < 3; ++row)
            if (row == 2 || IsDlgButtonChecked(dialog, 222 + row) == BST_CHECKED) {
                if (!settings.format.empty())
                    settings.format += separator;
                settings.format += L'#';
                settings.format += L"CSE"[row];
                settings.format += styles[SendDlgItemMessageW(dialog, 224 + row, CB_GETCURSEL, 0, 0)];
            }
        const wchar_t* enclosures[] = {L"()", L"[]", L"{}", L"<>", L"（）", L""};
        const auto enclosure = std::wstring(enclosures[SendDlgItemMessageW(dialog, 227, CB_GETCURSEL, 0, 0)]);
        if (!enclosure.empty())
            settings.format = enclosure.substr(0, 1) + settings.format + enclosure.substr(1, 1);
    }
    numberParts(settings, settings.start);
    return settings;
}

void App::refreshAdvanced(HWND dialog, bool rebuild) {
    auto app = reinterpret_cast<App*>(GetWindowLongPtrW(dialog, DWLP_USER));
    if (app->reverseMode)
        return;
    const bool custom = IsDlgButtonChecked(dialog, 221) == BST_CHECKED;
    for (int id : {222, 223, 224, 225, 226, 227, 228})
        EnableWindow(GetDlgItem(dialog, id), !custom);
    EnableWindow(GetDlgItem(dialog, 229), custom);
    if (!rebuild)
        for (int row = 0; row < 2; ++row) {
            const auto mode = SendDlgItemMessageW(dialog, 201 + row, CB_GETCURSEL, 0, 0);
            EnableWindow(GetDlgItem(dialog, 203 + row), mode >= 4);
            SetDlgItemTextW(dialog, 205 + row, mode == 6 ? L"倍" : L"磅");
        }
    try {
        const auto settings = advancedNumbering(dialog);
        const auto parts = numberParts(settings, settings.start);
        SetDlgItemTextW(dialog, 233, (L"预览：" + parts.before + parts.digits + parts.after).c_str());
        if (!custom)
            SetDlgItemTextW(dialog, 229, settings.format.c_str());
    } catch (const std::exception&) {
        SetDlgItemTextW(dialog, 233, L"预览：请检查编号格式或数值");
    }
}
// 高缩放或较小工作区时滚动整个设置窗口，保留系统字号和键盘访问。

void App::scrollAdvanced(HWND dialog, int bar, int position) {
    SCROLLINFO info{sizeof(info), SIF_ALL};
    if (!GetScrollInfo(dialog, bar, &info))
        return;
    position = std::clamp(position, info.nMin, std::max(info.nMin, info.nMax - static_cast<int>(info.nPage) + 1));
    const int delta = info.nPos - position;
    if (!delta)
        return;
    info.fMask = SIF_POS;
    info.nPos = position;
    SetScrollInfo(dialog, bar, &info, TRUE);
    for (auto child = GetWindow(dialog, GW_CHILD); child; child = GetWindow(child, GW_HWNDNEXT)) {
        RECT rect{};
        GetWindowRect(child, &rect);
        MapWindowPoints(nullptr, dialog, reinterpret_cast<POINT*>(&rect), 2);
        SetWindowPos(child, nullptr, rect.left + (bar == SB_HORZ ? delta : 0),
                     rect.top + (bar == SB_VERT ? delta : 0), 0, 0, SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE);
    }
    InvalidateRect(dialog, nullptr, TRUE);
}

void App::revealAdvancedControl(HWND dialog, HWND child) {
    RECT rect{}, client{};
    GetWindowRect(child, &rect);
    MapWindowPoints(nullptr, dialog, reinterpret_cast<POINT*>(&rect), 2);
    GetClientRect(dialog, &client);
    for (const int bar : {SB_HORZ, SB_VERT}) {
        SCROLLINFO info{sizeof(info), SIF_POS};
        if (!GetScrollInfo(dialog, bar, &info))
            continue;
        const int start = bar == SB_HORZ ? rect.left : rect.top, end = bar == SB_HORZ ? rect.right : rect.bottom,
                  limit = bar == SB_HORZ ? client.right : client.bottom;
        scrollAdvanced(dialog, bar, info.nPos + (start < 0 ? start : end > limit ? end - limit : 0));
    }
}

App::NumberFormatEditor App::readNumberEditor(HWND dialog) {
    auto choice = [&](int id) { return static_cast<int>(SendDlgItemMessageW(dialog, id, CB_GETCURSEL, 0, 0)); };
    return {advancedNumbering(dialog),
            IsDlgButtonChecked(dialog, 222) == BST_CHECKED,
            IsDlgButtonChecked(dialog, 223) == BST_CHECKED,
            choice(224),
            choice(225),
            choice(226),
            choice(227),
            windowText(GetDlgItem(dialog, 228))};
}

void App::writeNumberEditor(HWND dialog, const NumberFormatEditor& editor) {
    CheckRadioButton(dialog, 220, 221, editor.values.custom ? 221 : 220);
    CheckDlgButton(dialog, 222, editor.chapterNumber ? BST_CHECKED : BST_UNCHECKED);
    CheckDlgButton(dialog, 223, editor.sectionNumber ? BST_CHECKED : BST_UNCHECKED);
    SendDlgItemMessageW(dialog, 224, CB_SETCURSEL, editor.chapterStyle, 0);
    SendDlgItemMessageW(dialog, 225, CB_SETCURSEL, editor.sectionStyle, 0);
    SendDlgItemMessageW(dialog, 226, CB_SETCURSEL, editor.equationStyle, 0);
    SendDlgItemMessageW(dialog, 227, CB_SETCURSEL, editor.numberEnclosure, 0);
    SetDlgItemTextW(dialog, 228, editor.numberSeparator.c_str());
    SetDlgItemTextW(dialog, 229, editor.values.format.c_str());
}

template <bool rebuild>
INT_PTR CALLBACK App::advancedProc(HWND dialog, UINT message, WPARAM wparam, LPARAM lparam) {
    auto app = reinterpret_cast<App*>(GetWindowLongPtrW(dialog, DWLP_USER));
    if (message == WM_INITDIALOG) {
        app = reinterpret_cast<App*>(lparam);
        SetWindowLongPtrW(dialog, DWLP_USER, reinterpret_cast<LONG_PTR>(app));
        SetWindowTextW(dialog, rebuild ? L"编号处理高级设置" : L"高级设置");
        const bool exporting = app->reverseMode;
        const int dialogWidth = rebuild || exporting ? 440 : 792;
        const int buttons = exporting ? 208 : rebuild ? 318 : 518;
        RECT outer{0, 0, app->px(dialogWidth), app->px(buttons + (rebuild ? 48 : 44))}, parent{};
        AdjustWindowRectExForDpi(&outer, WS_POPUP | WS_CAPTION | WS_SYSMENU | DS_MODALFRAME, FALSE,
                                 WS_EX_DLGMODALFRAME, app->dpi);
        GetWindowRect(app->window, &parent);
        MONITORINFO monitor{sizeof(monitor)};
        require(GetMonitorInfoW(MonitorFromWindow(app->window, MONITOR_DEFAULTTONEAREST), &monitor) != FALSE,
                "Advanced settings monitor work area");
        const int availableWidth = monitor.rcWork.right - monitor.rcWork.left - 16,
                  availableHeight = monitor.rcWork.bottom - monitor.rcWork.top - 16;
        const int width = std::min(static_cast<int>(outer.right - outer.left), availableWidth),
                  height = std::min(static_cast<int>(outer.bottom - outer.top), availableHeight);
        const bool scroll = width < outer.right - outer.left || height < outer.bottom - outer.top;
        if (scroll)
            SetWindowLongPtrW(dialog, GWL_STYLE, GetWindowLongPtrW(dialog, GWL_STYLE) | WS_HSCROLL | WS_VSCROLL);
        const int dialogX = std::clamp(static_cast<int>((parent.left + parent.right - width) / 2),
                                       static_cast<int>(monitor.rcWork.left) + 8,
                                       static_cast<int>(monitor.rcWork.right) - width - 8),
                  dialogY = std::clamp(static_cast<int>((parent.top + parent.bottom - height) / 2),
                                       static_cast<int>(monitor.rcWork.top) + 8,
                                       static_cast<int>(monitor.rcWork.bottom) - height - 8);
        SetWindowPos(dialog, nullptr, dialogX, dialogY, width, height, SWP_NOZORDER | SWP_FRAMECHANGED);
        auto add = [&](int id, const wchar_t* type, const wchar_t* text, DWORD style, int x, int y, int width,
                       int height) {
            if (id == IDOK || id == IDCANCEL || id == 235)
                style = (style & ~BS_TYPEMASK) | BS_OWNERDRAW;
            if (!wcscmp(type, L"BUTTON"))
                style |= BS_NOTIFY;
            if (!wcscmp(type, L"EDIT"))
                style &= ~WS_BORDER;
            if (!wcscmp(type, L"COMBOBOX"))
                style |= CBS_OWNERDRAWFIXED | CBS_HASSTRINGS;
            auto child = CreateWindowExW(0, type, text, WS_CHILD | WS_VISIBLE | style, app->px(x), app->px(y),
                                         app->px(width), app->px(height), dialog,
                                         reinterpret_cast<HMENU>(static_cast<INT_PTR>(id)), app->instance, nullptr);
            SendMessageW(child, WM_SETFONT, reinterpret_cast<WPARAM>(app->body), TRUE);
            if (!wcscmp(type, L"COMBOBOX")) {
                SetWindowSubclass(child, paintControl, 1, reinterpret_cast<DWORD_PTR>(app));
                SendMessageW(child, CB_SETITEMHEIGHT, 0, app->px(28));
                SendMessageW(child, CB_SETITEMHEIGHT, static_cast<WPARAM>(-1), app->px(28));
            } else if (!wcscmp(type, L"EDIT")) {
                SetWindowSubclass(child, paintInput, 1, reinterpret_cast<DWORD_PTR>(app));
                SetWindowPos(child, nullptr, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_FRAMECHANGED);
            } else if (!wcscmp(type, L"STATIC"))
                SetWindowSubclass(child, paintLabel, 1, reinterpret_cast<DWORD_PTR>(app));
            if (!wcscmp(type, L"BUTTON"))
                SetWindowSubclass(child, paintControl, 1, reinterpret_cast<DWORD_PTR>(app));
            return child;
        };
        if constexpr (!rebuild)
            if (!exporting) {
                add(200, L"STATIC", L"公式行距", 0, 24, 16, 392, 24);
                for (int row = 0; row < 2; ++row) {
                    const auto& spacing = row ? app->displaySpacing : app->inlineSpacing;
                    add(210 + row, L"STATIC", row ? L"行外公式" : L"行内公式", 0, 24, 48 + row * 40, 76, 34);
                    auto mode = add(201 + row, L"COMBOBOX", L"", CBS_DROPDOWNLIST | WS_VSCROLL | WS_TABSTOP, 104,
                                    48 + row * 40, 172, 220);
                    for (const auto* label :
                         {L"跟随原文", L"单倍行距", L"1.5 倍行距", L"2 倍行距", L"固定值", L"最小值", L"多倍行距"})
                        SendMessageW(mode, CB_ADDSTRING, 0, reinterpret_cast<LPARAM>(label));
                    SendMessageW(mode, CB_SETCURSEL, spacing.mode, 0);
                    wchar_t amount[40]{};
                    swprintf_s(amount, L"%.6g", spacing.value);
                    add(203 + row, L"EDIT", amount, WS_BORDER | WS_TABSTOP | ES_AUTOHSCROLL, 288, 48 + row * 40, 80,
                        34);
                    add(205 + row, L"STATIC", L"磅", 0, 380, 48 + row * 40, 36, 34);
                }
                add(208, L"STATIC", L"行内行距作用于整段；默认跟随原文。", 0, 24, 128, 392, 24);
                add(237, L"STATIC", L"行外右编号", 0, 24, 164, 392, 24);
                add(212, L"STATIC", L"手动指定章、节和起始序号。", 0, 24, 190, 392, 24);
            }
        if (!exporting) {
            const auto& editor = rebuild ? app->rebuildFormat : app->conversionFormat;
            const int top = rebuild ? 18 : 218;
            add(220, L"BUTTON", L"简单格式", BS_AUTORADIOBUTTON | WS_GROUP | WS_TABSTOP, 24, top, 100, 28);
            add(221, L"BUTTON", L"自定义格式", BS_AUTORADIOBUTTON | WS_TABSTOP, 140, top, 120, 28);
            const wchar_t* styleLabels[] = {L"1, 2, 3…", L"a, b, c…", L"A, B, C…", L"i, ii, iii…", L"I, II, III…"};
            for (int row = 0; row < 3; ++row) {
                const int y = top + 36 + row * 38;
                if (row < 2)
                    add(222 + row, L"BUTTON", row ? L"节号" : L"章号", BS_AUTOCHECKBOX | WS_TABSTOP, 24, y, 76, 34);
                else
                    add(213, L"STATIC", L"公式序号", 0, 24, y, 76, 34);
                auto style = add(224 + row, L"COMBOBOX", L"", CBS_DROPDOWNLIST | WS_TABSTOP, 104, y,
                                 rebuild ? 312 : 132, 180);
                for (const auto* label : styleLabels)
                    SendMessageW(style, CB_ADDSTRING, 0, reinterpret_cast<LPARAM>(label));
                if (!rebuild) {
                    add(214 + row, L"STATIC", L"起始值", 0, 252, y, 54, 34);
                    add(230 + row, L"EDIT",
                        std::to_wstring(row == 0   ? editor.values.chapter
                                        : row == 1 ? editor.values.section
                                                   : editor.values.start)
                            .c_str(),
                        WS_BORDER | WS_TABSTOP | ES_AUTOHSCROLL, 320, y, 96, 34);
                }
            }
            add(217, L"STATIC", L"括号", 0, 24, top + 150, 76, 34);
            auto enclosure = add(227, L"COMBOBOX", L"", CBS_DROPDOWNLIST | WS_TABSTOP, 104, top + 150, 132, 180);
            for (const auto* label : {L"( )", L"[ ]", L"{ }", L"< >", L"（ ）", L"无"})
                SendMessageW(enclosure, CB_ADDSTRING, 0, reinterpret_cast<LPARAM>(label));
            add(218, L"STATIC", L"分隔符", 0, 252, top + 150, 54, 34);
            add(228, L"EDIT", L"", WS_BORDER | WS_TABSTOP | ES_AUTOHSCROLL, 320, top + 150, 96, 34);
            add(219, L"STATIC", L"格式", 0, 24, top + 192, 76, 34);
            add(229, L"EDIT", L"", WS_BORDER | WS_TABSTOP | ES_AUTOHSCROLL, 104, top + 192, 312, 34);
            SendDlgItemMessageW(dialog, 229, EM_SETLIMITTEXT, 128, 0);
            add(236, L"STATIC", L"#C1 章 · #S1 节 · #E1 序号；样式 1 a A i I", 0, 24, top + 228, 392, 22);
            add(233, L"STATIC", L"", SS_ENDELLIPSIS, 24, top + 256, 392, 34);
            writeNumberEditor(dialog, editor);
        }
        if constexpr (!rebuild)
            if (!exporting) {
                // 原生公式开关与位置选择分开；仅在确定后提交到本次会话。
                add(247, L"STATIC", L"转换内容", 0, 464, 16, 304, 24);
                add(246, L"BUTTON", L"转换 Word 原生公式（OMML）", BS_AUTOCHECKBOX | WS_TABSTOP, 464, 48, 304, 32);
                CheckDlgButton(dialog, 246, app->convertOmml ? BST_CHECKED : BST_UNCHECKED);
                add(248, L"STATIC", L"关闭后保留原生公式，仅转换 LaTeX。", 0, 464, 88, 304, 24);
                add(249, L"STATIC", L"适用于正文及已启用的额外位置。", 0, 464, 112, 304, 24);
            }
        if (!rebuild) {
            const int left = exporting ? 24 : 464, top = exporting ? 16 : 164;
            add(238, L"STATIC", L"实验性功能", 0, left, top, 304, 24);
            const wchar_t* locations[] = {L"表格中的公式", L"文本框中的公式", L"页眉与页脚中的公式",
                                          L"脚注与尾注中的公式"};
            const bool selected[] = {app->experimental.tables, app->experimental.textboxes,
                                     app->experimental.headers, app->experimental.notes};
            for (int row = 0; row < 4; ++row) {
                add(241 + row, L"BUTTON", locations[row], BS_AUTOCHECKBOX | WS_TABSTOP, left, top + 32 + row * 40,
                    304, 32);
                CheckDlgButton(dialog, 241 + row, selected[row] ? BST_CHECKED : BST_UNCHECKED);
            }
        }
        add(235, L"BUTTON", L"恢复默认", BS_PUSHBUTTON | WS_TABSTOP, 24, buttons, 96, 32);
        add(IDOK, L"BUTTON", L"确定", BS_DEFPUSHBUTTON | WS_TABSTOP, dialogWidth - 206, buttons, 86, 32);
        add(IDCANCEL, L"BUTTON", L"取消", BS_PUSHBUTTON | WS_TABSTOP, dialogWidth - 110, buttons, 86, 32);
        if (scroll)
            for (int pass = 0; pass < 2; ++pass) {
                RECT client{};
                GetClientRect(dialog, &client);
                for (const int bar : {SB_HORZ, SB_VERT}) {
                    SCROLLINFO info{sizeof(info), SIF_RANGE | SIF_PAGE | SIF_POS};
                    info.nMax = app->px(bar == SB_HORZ ? dialogWidth - 24 : buttons + 32) - 1;
                    info.nPage = bar == SB_HORZ ? client.right : client.bottom;
                    SetScrollInfo(dialog, bar, &info, TRUE);
                }
            }
        refreshAdvanced(dialog, rebuild);
        return TRUE;
    }
    if (message == WM_ERASEBKGND) {
        RECT rect{};
        GetClientRect(dialog, &rect);
        FillRect(reinterpret_cast<HDC>(wparam), &rect, app->white);
        return TRUE;
    }
    if (message == WM_CTLCOLORSTATIC || message == WM_CTLCOLOREDIT) {
        auto dc = reinterpret_cast<HDC>(wparam);
        SetTextColor(dc, IsWindowEnabled(reinterpret_cast<HWND>(lparam)) ? RGB(48, 65, 79) : DisabledTextColor);
        SetBkColor(dc, RGB(255, 255, 255));
        return reinterpret_cast<INT_PTR>(app->white);
    }
    if (message == WM_DRAWITEM) {
        app->drawItem(*reinterpret_cast<DRAWITEMSTRUCT*>(lparam));
        return TRUE;
    }
    if (message == WM_VSCROLL || message == WM_HSCROLL) {
        const int bar = message == WM_VSCROLL ? SB_VERT : SB_HORZ;
        SCROLLINFO info{sizeof(info), SIF_ALL};
        GetScrollInfo(dialog, bar, &info);
        int position = info.nPos;
        switch (LOWORD(wparam)) {
        case SB_LINEUP:
            position -= app->px(32);
            break;
        case SB_LINEDOWN:
            position += app->px(32);
            break;
        case SB_PAGEUP:
            position -= info.nPage;
            break;
        case SB_PAGEDOWN:
            position += info.nPage;
            break;
        case SB_TOP:
            position = info.nMin;
            break;
        case SB_BOTTOM:
            position = info.nMax;
            break;
        case SB_THUMBTRACK:
        case SB_THUMBPOSITION:
            position = info.nTrackPos;
            break;
        default:
            return TRUE;
        }
        scrollAdvanced(dialog, bar, position);
        return TRUE;
    }
    if (message == WM_MOUSEWHEEL) {
        SCROLLINFO info{sizeof(info), SIF_POS};
        GetScrollInfo(dialog, SB_VERT, &info);
        scrollAdvanced(dialog, SB_VERT, info.nPos - GET_WHEEL_DELTA_WPARAM(wparam) * app->px(40) / WHEEL_DELTA);
        return TRUE;
    }
    if (message == WM_COMMAND) {
        const int id = LOWORD(wparam);
        if (!GetDlgItem(dialog, IDOK))
            return TRUE;
        const auto notification = HIWORD(wparam);
        if (lparam && (notification == BN_SETFOCUS || notification == CBN_SETFOCUS || notification == EN_SETFOCUS))
            revealAdvancedControl(dialog, reinterpret_cast<HWND>(lparam));
        if (id == IDCANCEL && notification == BN_CLICKED) {
            EndDialog(dialog, 0);
            return TRUE;
        }
        if (id == 235 && notification == BN_CLICKED) {
            if (!rebuild) {
                for (int option = 241; option <= 244; ++option)
                    CheckDlgButton(dialog, option, BST_UNCHECKED);
                SetPropW(dialog, L"ResetFastConversion", reinterpret_cast<HANDLE>(1));
                if (app->reverseMode) {
                    refreshAdvanced(dialog, rebuild);
                    return TRUE;
                }
                CheckDlgButton(dialog, 246, BST_CHECKED);
                for (int mode : {201, 202})
                    SendDlgItemMessageW(dialog, mode, CB_SETCURSEL, 0, 0);
                for (int value : {203, 204})
                    SetDlgItemTextW(dialog, value, L"20");
                for (int value : {230, 231, 232})
                    SetDlgItemTextW(dialog, value, L"1");
            }
            writeNumberEditor(dialog, defaultNumberEditor(rebuild));
            refreshAdvanced(dialog, rebuild);
            return TRUE;
        }
        if (id == IDOK && notification == BN_CLICKED) {
            try {
                if (rebuild) {
                    app->rebuildFormat = readNumberEditor(dialog);
                    app->set(RebuildPreview, app->rebuildPreviewText());
                    EndDialog(dialog, IDOK);
                    return TRUE;
                }
                ExperimentalOptions options{
                    IsDlgButtonChecked(dialog, 241) == BST_CHECKED, IsDlgButtonChecked(dialog, 242) == BST_CHECKED,
                    IsDlgButtonChecked(dialog, 243) == BST_CHECKED, IsDlgButtonChecked(dialog, 244) == BST_CHECKED};
                const auto mode =
                    GetPropW(dialog, L"ResetFastConversion") ? ConversionMode::Standard : app->conversionMode;
                if (app->reverseMode) {
                    app->experimental = options;
                    app->setConversionMode(mode);
                    EndDialog(dialog, IDOK);
                    return TRUE;
                }
                EquationSpacing spacing[2];
                for (int row = 0; row < 2; ++row) {
                    auto& value = spacing[row];
                    value.mode = static_cast<int>(SendDlgItemMessageW(dialog, 201 + row, CB_GETCURSEL, 0, 0));
                    if (value.mode >= 4)
                        value.value = settingNumber(windowText(GetDlgItem(dialog, 203 + row)),
                                                    value.mode == 6 ? 0.5 : 1, value.mode == 6 ? 10 : 999);
                }
                app->conversionFormat = readNumberEditor(dialog);
                app->inlineSpacing = spacing[0];
                app->displaySpacing = spacing[1];
                app->experimental = options;
                app->convertOmml = IsDlgButtonChecked(dialog, 246) == BST_CHECKED;
                app->setConversionMode(mode);
                EndDialog(dialog, IDOK);
            } catch (const std::exception&) {
                MessageBoxW(dialog,
                            rebuild ? L"编号格式须包含一个公式序号，例如 #E1。"
                                    : L"请检查设置：固定/最小行距为 1–999 磅，多倍为 0.5–10 倍；编号数值为 "
                                      L"1–999999 的整数，格式必须包含且仅包含一个 #E 序号。",
                            L"设置有误", MB_OK | MB_ICONWARNING);
            }
            return TRUE;
        }
        if (HIWORD(wparam) == CBN_SELCHANGE || HIWORD(wparam) == BN_CLICKED ||
            (HIWORD(wparam) == EN_CHANGE && id != 229))
            refreshAdvanced(dialog, rebuild);
        else if (id == 229 && HIWORD(wparam) == EN_CHANGE && IsDlgButtonChecked(dialog, 221) == BST_CHECKED)
            refreshAdvanced(dialog, rebuild);
    }
    if (message == WM_CLOSE) {
        EndDialog(dialog, 0);
        return TRUE;
    }
    return FALSE;
}

void App::advancedSettings(bool rebuild) {
    struct DialogTemplate {
        DLGTEMPLATE dialog;
        WORD menu{}, windowClass{}, title{};
    } layout{};
    layout.dialog.style = WS_POPUP | WS_CAPTION | WS_SYSMENU | DS_MODALFRAME;
    layout.dialog.cx = 260;
    layout.dialog.cy = 140;
    require(DialogBoxIndirectParamW(instance, &layout.dialog, window,
                                    rebuild ? advancedProc<true> : advancedProc<false>,
                                    reinterpret_cast<LPARAM>(this)) != -1,
            "Open advanced settings");
    refresh();
}
