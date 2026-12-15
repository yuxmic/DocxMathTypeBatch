// 高级选项对话框及编号格式预览。
#include "gui/main_window.h"

namespace {
// 切换单位时只交换当前行的输入，取消对话框时一并丢弃草稿。
struct SpacingDraft {
    bool multiple{};
    std::wstring points{L"20"}, factor{L"1.5"};

    void select(HWND edit, bool useMultiple) {
        if (useMultiple == multiple)
            return;
        (multiple ? factor : points) = windowText(edit);
        multiple = useMultiple;
        SetWindowTextW(edit, (multiple ? factor : points).c_str());
    }
};

struct AdvancedDraft {
    App* app;
    SpacingDraft spacing[2];
    std::wstring customFormat;
    bool resetMode{};
};

struct NumberFields {
    bool chapter, section;
};

NumberFields numberFields(HWND dialog) {
    if (IsDlgButtonChecked(dialog, 221) == BST_CHECKED) {
        const auto format = windowText(GetDlgItem(dialog, 229));
        return {format.find(L"#C") != std::wstring::npos, format.find(L"#S") != std::wstring::npos};
    }
    return {IsDlgButtonChecked(dialog, 222) == BST_CHECKED, IsDlgButtonChecked(dialog, 223) == BST_CHECKED};
}
} // namespace

EquationNumbering App::advancedNumbering(HWND dialog) {
    EquationNumbering settings;
    settings.custom = IsDlgButtonChecked(dialog, 221) == BST_CHECKED;
    const auto fields = numberFields(dialog);
    auto integerValue = [&](int id) {
        const auto value = settingNumber(windowText(GetDlgItem(dialog, id)), 1, 999999);
        require(value == std::floor(value), "Integer number required");
        return static_cast<long>(value);
    };
    if (GetDlgItem(dialog, 232)) {
        settings.start = integerValue(232);
        if (fields.chapter)
            settings.chapter = integerValue(230);
        if (fields.section)
            settings.section = integerValue(231);
    }
    if (settings.custom)
        settings.format = windowText(GetDlgItem(dialog, 229));
    else {
        const wchar_t styles[] = L"1aAiI";
        const auto separator = windowText(GetDlgItem(dialog, 228));
        if (fields.chapter || fields.section)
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

void App::refreshAdvanced(HWND dialog, bool rebuild) const {
    if (reverseMode)
        return;
    const bool available = rebuild || canAddNumbers();
    const bool custom = IsDlgButtonChecked(dialog, 221) == BST_CHECKED;
    const auto fields = numberFields(dialog);
    const bool simple = available && !custom;
    for (int id : {220, 221})
        EnableWindow(GetDlgItem(dialog, id), available);
    for (int id : {222, 223, 226, 227})
        EnableWindow(GetDlgItem(dialog, id), simple);
    EnableWindow(GetDlgItem(dialog, 224), simple && fields.chapter);
    EnableWindow(GetDlgItem(dialog, 225), simple && fields.section);
    for (int id : {218, 228})
        EnableWindow(GetDlgItem(dialog, id), simple && (fields.chapter || fields.section));
    EnableWindow(GetDlgItem(dialog, 229), available && custom);
    ShowWindow(GetDlgItem(dialog, 236), available && custom ? SW_SHOWNA : SW_HIDE);
    if (!rebuild) {
        for (int id : {214, 230})
            EnableWindow(GetDlgItem(dialog, id), available && fields.chapter);
        for (int id : {215, 231})
            EnableWindow(GetDlgItem(dialog, id), available && fields.section);
        for (int id : {216, 232})
            EnableWindow(GetDlgItem(dialog, id), available);
        for (int row = 0; row < 2; ++row) {
            const auto mode = SendDlgItemMessageW(dialog, 201 + row, CB_GETCURSEL, 0, 0);
            const bool active = selectedEquation(row == 1, selectedScope());
            EnableWindow(GetDlgItem(dialog, 210 + row), active);
            EnableWindow(GetDlgItem(dialog, 201 + row), active);
            EnableWindow(GetDlgItem(dialog, 203 + row), active && mode >= 4);
            EnableWindow(GetDlgItem(dialog, 205 + row), active && mode >= 4);
            SetDlgItemTextW(dialog, 205 + row, mode == 6 ? ui::tr(L"倍", L"×") : ui::tr(L"磅", L"pt"));
        }
    }
    try {
        const auto settings = advancedNumbering(dialog);
        const auto parts = numberParts(settings, settings.start);
        SetDlgItemTextW(dialog, NumberPreviewValue, (parts.before + parts.digits + parts.after).c_str());
        if (!custom)
            SetDlgItemTextW(dialog, 229, settings.format.c_str());
    } catch (const std::exception&) {
        SetDlgItemTextW(dialog, NumberPreviewValue,
                        ui::tr(L"请检查编号格式或数值", L"Check the format and values"));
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
    if (message == WM_INITDIALOG) {
        SetWindowLongPtrW(dialog, DWLP_USER, lparam);
    }
    auto draft = reinterpret_cast<AdvancedDraft*>(GetWindowLongPtrW(dialog, DWLP_USER));
    if (!draft)
        return FALSE;
    auto app = draft->app;
    if (message == WM_INITDIALOG) {
        SetWindowTextW(dialog, rebuild ? ui::tr(L"编号处理高级设置", L"Advanced numbering settings")
                                       : ui::tr(L"转换高级设置", L"Advanced conversion settings"));
        const bool exporting = app->reverseMode;
        const int dialogWidth = rebuild || exporting ? 440 : 792;
        const int buttons = exporting ? 208 : rebuild ? 318 : 460;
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
            if (id == IDOK || id == IDCANCEL || id == ResetDefaults)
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
                add(200, L"STATIC", ui::tr(L"公式行距", L"Equation line spacing"), 0, 24, 16, 392, 24);
                for (int row = 0; row < 2; ++row) {
                    const auto& spacing = row ? app->displaySpacing : app->inlineSpacing;
                    draft->spacing[row].multiple = spacing.mode == 6;
                    add(210 + row, L"STATIC",
                        row ? ui::tr(L"行外公式", L"Display") : ui::tr(L"行内公式", L"Inline"), SS_NOTIFY, 24,
                        48 + row * 40, 76, 34);
                    auto mode = add(201 + row, L"COMBOBOX", L"", CBS_DROPDOWNLIST | WS_VSCROLL | WS_TABSTOP, 104,
                                    48 + row * 40, 172, 220);
                    for (const auto* label : {ui::tr(L"跟随原文", L"As in source"), ui::tr(L"单倍行距", L"Single"),
                                              ui::tr(L"1.5 倍行距", L"1.5 lines"), ui::tr(L"2 倍行距", L"Double"),
                                              ui::tr(L"固定值", L"Exactly"), ui::tr(L"最小值", L"At least"),
                                              ui::tr(L"多倍行距", L"Multiple")})
                        SendMessageW(mode, CB_ADDSTRING, 0, reinterpret_cast<LPARAM>(label));
                    SendMessageW(mode, CB_SETCURSEL, spacing.mode, 0);
                    wchar_t amount[40]{};
                    swprintf_s(amount, L"%.6g", spacing.value);
                    add(203 + row, L"EDIT", amount, WS_BORDER | WS_TABSTOP | ES_AUTOHSCROLL, 288, 48 + row * 40, 80,
                        34);
                    add(205 + row, L"STATIC", ui::tr(L"磅", L"pt"), 0, 380, 48 + row * 40, 36, 34);
                }
                const auto heading = app->selectedScope() == EquationScope::Inline
                                         ? ui::tr(L"行外右编号（仅行内时停用）", L"Display numbering (inline only)")
                                     : app->linkReferences() ? ui::tr(L"行外右编号（保留旧号供引用匹配）",
                                                                      L"Display numbering (keeping old numbers)")
                                     : SendMessageW(app->control(AddNumbers), CB_GETCURSEL, 0, 0) == 0
                                         ? ui::tr(L"行外右编号（选择“添加右编号”后生效）",
                                                  L"Display numbering (enable Add numbers to apply)")
                                         : ui::tr(L"行外右编号", L"Right-aligned numbers for display equations");
                add(237, L"STATIC", heading, SS_NOTIFY, 24, 142, 392, 24);
            }
        if (!exporting) {
            const auto& editor = rebuild ? app->rebuildFormat : app->conversionFormat;
            if (editor.values.custom)
                draft->customFormat = editor.values.format;
            const int top = rebuild ? 18 : 174;
            add(220, L"BUTTON", ui::tr(L"简单格式", L"Simple"), BS_AUTORADIOBUTTON | WS_GROUP | WS_TABSTOP, 24, top,
                100, 28);
            add(221, L"BUTTON", ui::tr(L"自定义格式", L"Custom"), BS_AUTORADIOBUTTON | WS_TABSTOP, 140, top, 120,
                28);
            const wchar_t* styleLabels[] = {L"1, 2, 3…", L"a, b, c…", L"A, B, C…", L"i, ii, iii…", L"I, II, III…"};
            for (int row = 0; row < 3; ++row) {
                const int y = top + 36 + row * 38;
                if (row < 2)
                    add(222 + row, L"BUTTON", row ? ui::tr(L"节号", L"Section") : ui::tr(L"章号", L"Chapter"),
                        BS_AUTOCHECKBOX | WS_TABSTOP, 24, y, 76, 34);
                else
                    add(213, L"STATIC", ui::tr(L"公式序号", L"Equation"), 0, 24, y, 76, 34);
                auto style = add(224 + row, L"COMBOBOX", L"", CBS_DROPDOWNLIST | WS_TABSTOP, 104, y,
                                 rebuild ? 312 : 132, 180);
                for (const auto* label : styleLabels)
                    SendMessageW(style, CB_ADDSTRING, 0, reinterpret_cast<LPARAM>(label));
                if (!rebuild) {
                    add(214 + row, L"STATIC", ui::tr(L"起始值", L"Start"), 0, 252, y, 54, 34);
                    add(230 + row, L"EDIT",
                        std::to_wstring(row == 0   ? editor.values.chapter
                                        : row == 1 ? editor.values.section
                                                   : editor.values.start)
                            .c_str(),
                        WS_BORDER | WS_TABSTOP | ES_AUTOHSCROLL, 320, y, 96, 34);
                }
            }
            add(217, L"STATIC", ui::tr(L"括号", L"Brackets"), 0, 24, top + 150, 76, 34);
            auto enclosure = add(227, L"COMBOBOX", L"", CBS_DROPDOWNLIST | WS_TABSTOP, 104, top + 150, 132, 180);
            for (const auto* label : {L"( )", L"[ ]", L"{ }", L"< >", L"（ ）", ui::tr(L"无", L"None")})
                SendMessageW(enclosure, CB_ADDSTRING, 0, reinterpret_cast<LPARAM>(label));
            add(218, L"STATIC", ui::tr(L"分隔符", L"Divider"), 0, 252, top + 150, 54, 34);
            add(228, L"EDIT", L"", WS_BORDER | WS_TABSTOP | ES_AUTOHSCROLL, 320, top + 150, 96, 34);
            add(219, L"STATIC", ui::tr(L"格式", L"Format"), 0, 24, top + 192, 76, 34);
            add(229, L"EDIT", L"", WS_BORDER | WS_TABSTOP | ES_AUTOHSCROLL, 104, top + 192, 312, 34);
            SendDlgItemMessageW(dialog, 229, EM_SETLIMITTEXT, 128, 0);
            add(234, L"STATIC", ui::tr(L"编号预览", L"Preview"), 0, 24, top + 240, 76, 24);
            add(NumberPreviewValue, L"STATIC", L"", SS_ENDELLIPSIS, 104, top + 240, 312, 24);
            // 仅在编辑自定义格式时显示占位符速查，两个窗口使用同一排版。
            add(236, L"STATIC",
                ui::tr(L"#C1 章 · #S1 节 · #E1 序号　样式 1 a A i I",
                       L"#C1 chapter · #S1 section · #E1 equation · 1 a A i I"),
                0, 24, top + 264, 392, 20);
            writeNumberEditor(dialog, editor);
        }
        if constexpr (!rebuild)
            if (!exporting) {
                // 原生公式开关与位置选择分开；仅在确定后提交到本次会话。
                add(247, L"STATIC", ui::tr(L"转换内容", L"Equations to convert"), 0, 464, 16, 304, 24);
                add(246, L"BUTTON", ui::tr(L"转换 Word 原生公式（OMML）", L"Convert Word equations (OMML)"),
                    BS_AUTOCHECKBOX | WS_TABSTOP, 464, 48, 304, 32);
                CheckDlgButton(dialog, 246, app->convertOmml ? BST_CHECKED : BST_UNCHECKED);
                add(248, L"STATIC", ui::tr(L"取消勾选后，仅转换 LaTeX。", L"Clear to convert LaTeX only."), 0, 484,
                    84, 284, 24);
                const HWND tip = app->createTooltip(dialog);
                setTooltip(tip, dialog, 210,
                           ui::tr(L"行内公式的行距作用于所在整段，默认跟随原文。",
                                  L"Inline spacing applies to the whole paragraph."));
                setTooltip(tip, dialog, 237,
                           ui::tr(L"手动指定章号、节号和起始序号。",
                                  L"Set the chapter, section and first equation number."));
                setTooltip(
                    tip, dialog, 246,
                    ui::tr(L"适用于正文及已启用的额外位置。", L"Applies to body text and selected locations."));
            }
        if (!rebuild) {
            const int left = exporting ? 24 : 464, top = exporting ? 16 : 142;
            add(238, L"STATIC", ui::tr(L"实验性功能", L"Experimental features"), 0, left, top, 304, 24);
            const wchar_t* locations[] = {ui::tr(L"表格中的公式", L"Tables"),
                                          ui::tr(L"文本框中的公式", L"Text boxes"),
                                          ui::tr(L"页眉与页脚中的公式", L"Headers and footers"),
                                          ui::tr(L"脚注与尾注中的公式", L"Footnotes and endnotes")};
            const bool selected[] = {app->experimental.tables, app->experimental.textboxes,
                                     app->experimental.headers, app->experimental.notes};
            for (int row = 0; row < 4; ++row) {
                add(241 + row, L"BUTTON", locations[row], BS_AUTOCHECKBOX | WS_TABSTOP, left, top + 32 + row * 40,
                    304, 32);
                CheckDlgButton(dialog, 241 + row, selected[row] ? BST_CHECKED : BST_UNCHECKED);
            }
        }
        add(ResetDefaults, L"BUTTON", ui::tr(L"恢复默认", L"Reset"), BS_PUSHBUTTON | WS_TABSTOP, 24, buttons, 102,
            32);
        add(IDOK, L"BUTTON", ui::tr(L"确定", L"OK"), BS_DEFPUSHBUTTON | WS_TABSTOP, dialogWidth - 206, buttons, 86,
            32);
        add(IDCANCEL, L"BUTTON", ui::tr(L"取消", L"Cancel"), BS_PUSHBUTTON | WS_TABSTOP, dialogWidth - 110, buttons,
            86, 32);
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
        app->refreshAdvanced(dialog, rebuild);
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
        if (id == ResetDefaults && notification == BN_CLICKED) {
            draft->customFormat.clear();
            if (!rebuild) {
                for (int option = 241; option <= 244; ++option)
                    CheckDlgButton(dialog, option, BST_UNCHECKED);
                draft->resetMode = true;
                if (app->reverseMode) {
                    app->refreshAdvanced(dialog, rebuild);
                    return TRUE;
                }
                CheckDlgButton(dialog, 246, BST_CHECKED);
                for (int mode : {201, 202}) {
                    draft->spacing[mode - 201] = {};
                    SendDlgItemMessageW(dialog, mode, CB_SETCURSEL, 0, 0);
                }
                for (int value : {203, 204})
                    SetDlgItemTextW(dialog, value, L"20");
                for (int value : {230, 231, 232})
                    SetDlgItemTextW(dialog, value, L"1");
            }
            writeNumberEditor(dialog, defaultNumberEditor(rebuild));
            app->refreshAdvanced(dialog, rebuild);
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
                const auto mode = draft->resetMode ? ConversionMode::Standard : app->conversionMode;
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
                MessageBoxW(
                    dialog,
                    rebuild ? ui::tr(L"编号格式须包含一个公式序号，例如 #E1。",
                                     L"Include exactly one equation number, e.g. #E1.")
                            : ui::tr(L"请检查设置：固定/最小行距为 1–999 磅，多倍为 0.5–10 倍；编号数值为 1–999999 "
                                     L"的整数，格式必须包含且仅包含一个 #E 序号。",
                                     L"Use 1–999 pt for exact or minimum spacing, 0.5–10 for multiple spacing, and "
                                     L"integers from 1 to 999999 for numbers. Include exactly one #E placeholder."),
                    ui::tr(L"设置有误", L"Invalid settings"), MB_OK | MB_ICONWARNING);
            }
            return TRUE;
        }
        if (notification == CBN_SELCHANGE && (id == 201 || id == 202))
            draft->spacing[id - 201].select(GetDlgItem(dialog, id + 2),
                                            SendDlgItemMessageW(dialog, id, CB_GETCURSEL, 0, 0) == 6);
        if (id == 229 && notification == EN_CHANGE) {
            if (IsDlgButtonChecked(dialog, 221) != BST_CHECKED)
                return TRUE;
            draft->customFormat = windowText(GetDlgItem(dialog, 229));
        }
        if (id == 221 && notification == BN_CLICKED && !draft->customFormat.empty())
            SetDlgItemTextW(dialog, 229, draft->customFormat.c_str());
        if (notification == CBN_SELCHANGE || notification == BN_CLICKED || notification == EN_CHANGE)
            app->refreshAdvanced(dialog, rebuild);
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
    AdvancedDraft draft{this};
    require(DialogBoxIndirectParamW(instance, &layout.dialog, window,
                                    rebuild ? advancedProc<true> : advancedProc<false>,
                                    reinterpret_cast<LPARAM>(&draft)) != -1,
            "Open advanced settings");
    refresh();
}
