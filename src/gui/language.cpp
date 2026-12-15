// 使用原生菜单。只替换显示文本，保留输入、队列、任务状态以及组合框的选中项。
#include "gui/main_window.h"

namespace {
struct Caption {
    int id;
    ui::Text text;
};
constexpr Caption captions[] = {
    {FileHeading, {L"待处理文档", L"Documents"}},
    {Choose, {L"添加文件", L"Add files"}},
    {AddFolder, {L"添加文件夹", L"Add folder"}},
    {ClearQueue, {L"清空列表", L"Clear"}},
    {ModeLabel, {L"正文范围", L"Scope"}},
    {SizeLabel, {L"公式字号", L"Font size"}},
    {NumberLabel, {L"行外右编号", L"Numbering"}},
    {Advanced, {L"高级设置", L"Advanced"}},
    {InlineDelimiterLabel, {L"行内定界符", L"Inline"}},
    {InlineDelimiterNote, {L"$...$（固定）", L"$...$ (fixed)"}},
    {DisplayDelimiterLabel, {L"行外定界符", L"Display"}},
    {KeepRightNumbersLabel, {L"保留右编号", L"Keep numbers"}},
    {FastLabel, {L"转换模式", L"Mode"}},
    {OutputHeading, {L"输出设置", L"Output"}},
    {DirectoryLabel, {L"保存位置", L"Save to"}},
    {OriginalDirectory, {L"原文件夹", L"Original"}},
    {CustomDirectory, {L"指定目录", L"Custom"}},
    {ChooseDirectory, {L"浏览", L"Browse"}},
    {RebuildHeading, {L"编号处理", L"Numbering"}},
    {RebuildAdvanced, {L"高级设置", L"Advanced"}},
    {RebuildPreviewLabel, {L"编号预览", L"Preview"}},
    {NumberModeLabel, {L"处理方式", L"Method"}},
    {RebuildOnly, {L"仅重建编号", L"Rebuild"}},
    {SmartNumbering, {L"智能分章并编号", L"By heading"}},
    {LinkTextReferences, {L"关联手打引用", L"Link typed refs"}},
    {Stop, {L"安全停止", L"Stop safely"}}};
constexpr Caption tips[] = {
    {FastHelp,
     {L"标准会核验结果并尝试恢复失败公式。快速跳过核验。极速直接处理正文普通段落，正向按指"
      L"定字号生成 MathType，反向按所选定界符导出 "
      L"LaTeX，并按开关保留或清除右编号。表格等额外位置可用标准或快速。方向键可切换档位。",
      L"Standard verifies the result and tries to recover failed equations. Fast skips verification. "
      L"Ultra processes ordinary body paragraphs only. It uses a fixed font size for conversion, or the selected "
      L"delimiters and numbering option for export. Use Standard or Fast for tables and other locations. "
      L"Use the arrow keys to change modes."}},
    {NumberModeHelp,
     {L"仅重建编号沿用已有公式章节符。智能分章并编号按正文标题和编号格式整理章符、节符，更新已有编号并补齐缺号。"
      L"文档含公式编号交叉引用时，建议选智能分章并编号。",
      L"Rebuild uses existing chapter markers. By heading uses document headings and the number format "
      L"to set chapter and section markers, update numbers and fill gaps. Use this for documents with "
      L"cross-references."}},
    {LinkTextReferences,
     {L"点击“编号处理”时，将正文中能唯一对应到旧编号的“式(2.12)”等手打引用转为 Word "
      L"交叉引用。需要先转换公式时，请在转换前勾选，保留旧号供后续匹配。",
      L"Renumber turns unambiguous typed references such as Eq. (2.12) into Word cross-references. "
      L"Select this before converting to keep existing numbers for matching."}}};

void localizeMenu(HWND window) {
    HMENU bar = GetMenu(window);
    if (!bar) {
        bar = CreateMenu();
        HMENU options = CreatePopupMenu(), languages = CreatePopupMenu();
        require(bar && options && languages && AppendMenuW(languages, MF_STRING, ui::ChineseCommand, L"简体中文") &&
                    AppendMenuW(languages, MF_STRING, ui::EnglishCommand, L"English") &&
                    AppendMenuW(options, MF_POPUP, reinterpret_cast<UINT_PTR>(languages), L"") &&
                    AppendMenuW(options, MF_SEPARATOR, 0, nullptr) &&
                    AppendMenuW(options, MF_STRING, ui::AboutCommand, L"") &&
                    AppendMenuW(bar, MF_POPUP, reinterpret_cast<UINT_PTR>(options), L"") && SetMenu(window, bar),
                "Create language menu");
    }
    auto setTitle = [](HMENU menu, const wchar_t* label) {
        MENUITEMINFOW item{sizeof(item)};
        item.fMask = MIIM_STRING;
        item.dwTypeData = const_cast<wchar_t*>(label);
        SetMenuItemInfoW(menu, 0, TRUE, &item);
    };
    HMENU options = GetSubMenu(bar, 0);
    setTitle(bar, ui::tr(L"选项", L"&Options"));
    setTitle(options, ui::tr(L"语言", L"&Language"));
    ModifyMenuW(options, ui::AboutCommand, MF_BYCOMMAND | MF_STRING, ui::AboutCommand, ui::tr(L"关于", L"&About"));
    CheckMenuRadioItem(GetSubMenu(options, 0), ui::ChineseCommand, ui::EnglishCommand,
                       ui::english() ? ui::EnglishCommand : ui::ChineseCommand, MF_BYCOMMAND);
    DrawMenuBar(window);
}

void setChoices(HWND box, std::initializer_list<ui::Text> items) {
    const LRESULT selected = SendMessageW(box, CB_GETCURSEL, 0, 0);
    SendMessageW(box, CB_RESETCONTENT, 0, 0);
    for (auto item : items)
        SendMessageW(box, CB_ADDSTRING, 0, reinterpret_cast<LPARAM>(item.get()));
    SendMessageW(box, CB_SETCURSEL, selected == CB_ERR ? 0 : static_cast<WPARAM>(selected), 0);
}
} // namespace

void App::selectLanguage(ui::Language next) {
    if (next == ui::language)
        return;
    ui::language = next;
    applyLanguage(false);
    if (!acceptance.active()) {
        const DWORD value = ui::english() ? 1 : 0;
        if (RegSetKeyValueW(HKEY_CURRENT_USER, L"Software\\DocxMathTypeBatch", L"Language", REG_DWORD, &value,
                            sizeof(value)) != ERROR_SUCCESS)
            MessageBoxW(window,
                        ui::tr(L"语言设置仅在本次运行中生效。",
                               L"The language setting could not be saved for the next launch."),
                        L"DocxMathTypeBatch", MB_OK | MB_ICONWARNING);
    }
}

void App::updateModeLabels() {
    set(FastConversion, ui::tr(L"转换模式：", L"Mode: ") + std::wstring(ui::modeName(conversionMode)));
    modeHint = conversionMode == ConversionMode::Ultra
                   ? (reverseMode ? ui::tr(L"极速导出 · 仅正文公式 · 跳过核验", L"Body only · No verification")
                                  : ui::tr(L"极速转换 · 指定字号 · 跳过核验", L"Fixed size · No verification"))
               : conversionMode == ConversionMode::Fast
                   ? ui::tr(L"快速转换 · 跳过核验", L"Fast · No verification")
                   : ui::tr(L"标准转换 · 核验与失败恢复", L"Standard · Verify and recover failures");
}

// 每个窗口持有自己的提示控件。静态说明随语言切换，队列和输出提示在悬停时取值。
HWND App::createTooltip(HWND owner) const {
    HWND tip = CreateWindowExW(WS_EX_TOPMOST, TOOLTIPS_CLASSW, nullptr, WS_POPUP | TTS_ALWAYSTIP | TTS_NOPREFIX,
                               CW_USEDEFAULT, CW_USEDEFAULT, CW_USEDEFAULT, CW_USEDEFAULT, owner, nullptr, instance,
                               nullptr);
    require(tip != nullptr, "Create settings tooltip");
    SendMessageW(tip, WM_SETFONT, reinterpret_cast<WPARAM>(body), FALSE);
    SendMessageW(tip, TTM_SETMAXTIPWIDTH, 0, px(360));
    return tip;
}

void App::setTooltip(HWND tip, HWND owner, int id, const wchar_t* text, bool initial) {
    TOOLINFOW help{sizeof(help)};
    help.hwnd = owner;
    help.uFlags = TTF_IDISHWND | TTF_SUBCLASS;
    help.uId = reinterpret_cast<UINT_PTR>(GetDlgItem(owner, id));
    help.lpszText = const_cast<wchar_t*>(text);
    if (initial)
        require(SendMessageW(tip, TTM_ADDTOOLW, 0, reinterpret_cast<LPARAM>(&help)) != FALSE,
                "Attach settings tooltip");
    else
        SendMessageW(tip, TTM_UPDATETIPTEXTW, 0, reinterpret_cast<LPARAM>(&help));
}

void App::applyLanguage(bool initial) {
    for (auto caption : captions)
        set(caption.id, caption.text.get());
    for (auto tip : tips) {
        if (tip.id != LinkTextReferences)
            set(tip.id, tip.text.get());
        setTooltip(helpTooltip, window, tip.id, tip.text.get(), initial);
    }
    constexpr ui::Text columns[] = {
        {L"文档名称", L"Document"}, {L"大小", L"Size"}, {L"状态", L"Status"}, {L"移除", L"Del"}, {L"日志", L"Log"}};
    int column = 0;
    for (auto titleTextPair : columns) {
        LVCOLUMNW item{};
        item.mask = LVCF_TEXT;
        item.pszText = const_cast<wchar_t*>(titleTextPair.get());
        ListView_SetColumn(control(QueueList), column, &item);
        ++column;
    }
    setChoices(control(ModeBox),
               {{L"所有正文", L"All body text"}, {L"仅行内", L"Inline only"}, {L"仅行外", L"Display only"}});
    setChoices(control(FollowSize), {{L"跟随原文", L"As in source"}, {L"指定字号", L"Fixed size"}});
    setChoices(control(AddNumbers), {{L"不添加", L"Off"}, {L"添加右编号", L"Add numbers"}});
    localizeMenu(window);
    syncKeepNumbersSwitch();
    updateModeLabels();
    updateDirectionControls();
    set(RebuildPreview, rebuildPreviewText());
    for (size_t index = 0; index < documents.size(); ++index)
        updateRow(index);
    redrawCounts();
    updateElapsed();
    layout();
    refresh();
    if (batch.running())
        set(Status, batch.stopping() ? ui::tr(L"正在停止并清理当前文档…", L"Stopping and cleaning up…")
                                     : run.lastStage.description());
    RedrawWindow(window, nullptr, nullptr, RDW_INVALIDATE | RDW_ALLCHILDREN);
}
