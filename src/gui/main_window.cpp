// 主窗口控件构建、布局和状态刷新。
#include "gui/main_window.h"

// 环境检测只读注册表，避免 CLSIDFromProgID 对未知类产生注册信息。
static bool registeredClass(const wchar_t* progId) {
    wchar_t value[64]{};
    DWORD bytes = sizeof(value), type{};
    CLSID cls{};
    const auto key = std::wstring(progId) + L"\\CLSID";
    return RegGetValueW(HKEY_CLASSES_ROOT, key.c_str(), nullptr, RRF_RT_REG_SZ, &type, value, &bytes) ==
               ERROR_SUCCESS &&
           SUCCEEDED(CLSIDFromString(value, &cls));
}

App::~App() {
    worker.join();
    session.cleanup();
    for (auto font : {body, heading, title})
        if (font)
            DeleteObject(font);
    if (white)
        DeleteObject(white);
    if (background)
        DeleteObject(background);
    if (documentIcon)
        DestroyIcon(documentIcon);
    if (queueImages)
        ImageList_Destroy(queueImages);
}

HWND App::control(int id) const {
    return GetDlgItem(window, id);
}

std::wstring& App::newCopySuffix() {
    return reverseMode ? reverseSuffix : forwardSuffix;
}

void App::set(int id, const std::wstring& value) const {
    if (windowText(control(id)) != value)
        SetWindowTextW(control(id), value.c_str());
}

std::wstring App::rebuildPreviewText() const {
    const auto sample = numberParts(rebuildFormat.values, 1);
    return L"编号预览　" + sample.before + sample.digits + sample.after;
}

void App::enable(int id, bool enabled) const {
    if ((IsWindowEnabled(control(id)) != FALSE) != enabled)
        EnableWindow(control(id), enabled);
}

void App::show(int id, bool visible) const {
    if (((GetWindowLongPtrW(control(id), GWL_STYLE) & WS_VISIBLE) != 0) != visible)
        ShowWindow(control(id), visible ? SW_SHOW : SW_HIDE);
}

bool App::switchOn(int id) const {
    return SendMessageW(control(id), TBM_GETPOS, 0, 0) != 0;
}

bool App::linkReferences() const {
    return !reverseMode && IsDlgButtonChecked(window, LinkTextReferences) == BST_CHECKED;
}

void App::syncKeepNumbersSwitch() {
    const bool on = switchOn(KeepRightNumbers);
    set(KeepRightNumbers, windowText(control(KeepRightNumbersLabel)) + (on ? L"：开启" : L"：关闭"));
    keepNumbersMotion.slideTo(control(KeepRightNumbers), on ? 1.f : 0.f);
}

void App::setConversionMode(ConversionMode mode) {
    setConversionMode(mode, reverseMode);
}

void App::setConversionMode(ConversionMode mode, bool reverse) {
    if (batch.running())
        return;
    const bool wasUltra = conversionMode == ConversionMode::Ultra, isUltra = mode == ConversionMode::Ultra;
    const bool fixedBefore = wasUltra && !reverseMode, fixedNow = isUltra && !reverse;
    reverseMode = reverse;
    if (fixedNow && !fixedBefore) {
        normalScope = static_cast<int>(SendMessageW(control(ModeBox), CB_GETCURSEL, 0, 0));
        normalFollowSize = static_cast<int>(SendMessageW(control(FollowSize), CB_GETCURSEL, 0, 0));
        SendMessageW(control(ModeBox), CB_SETCURSEL, 0, 0);
        SendMessageW(control(FollowSize), CB_SETCURSEL, 1, 0);
        if (normalFollowSize == 0)
            set(SizeBox, L"12");
    } else if (fixedBefore && !fixedNow) {
        SendMessageW(control(ModeBox), CB_SETCURSEL, normalScope, 0);
        SendMessageW(control(FollowSize), CB_SETCURSEL, normalFollowSize, 0);
    }
    conversionMode = mode;
    SendMessageW(control(FastConversion), TBM_SETPOS, TRUE, static_cast<LPARAM>(mode));
    set(FastConversion, L"转换模式：" + std::wstring(conversionModeLabel(mode)));
    modeMotion.slideTo(control(FastConversion), static_cast<float>(mode));
    set(StyleNote, isUltra ? (reverse ? L"极速导出 · 仅正文公式 · 跳过核验" : L"极速转换 · 指定字号 · 跳过核验")
                   : mode == ConversionMode::Fast ? L"快速转换 · 跳过核验"
                                                  : L"标准转换 · 核验与失败恢复");
    if (wasUltra != isUltra)
        layout();
    refresh();
}

void App::animateProgress(bool active) {
    if (progressMarquee == active)
        return;
    auto bar = control(Progress);
    if (!active)
        SendMessageW(bar, PBM_SETMARQUEE, FALSE, 0);
    const auto style = GetWindowLongPtrW(bar, GWL_STYLE);
    SetWindowLongPtrW(bar, GWL_STYLE, active ? style | PBS_MARQUEE : style & ~PBS_MARQUEE);
    if (active)
        SendMessageW(bar, PBM_SETMARQUEE, TRUE, 40);
    progressMarquee = active;
}

void App::countProgress(size_t current, size_t total) {
    animateProgress(false);
    SendMessageW(control(Progress), PBM_SETRANGE32, 0, static_cast<LPARAM>(total));
    SendMessageW(control(Progress), PBM_SETPOS, current, 0);
    acceptance.progress(window, current);
}

int App::px(int value) const {
    return MulDiv(value, static_cast<int>(dpi), 96);
}

HWND App::add(int id, const wchar_t* cls, const wchar_t* label, DWORD style, DWORD extended) {
    if (!wcscmp(cls, L"COMBOBOX"))
        style |= CBS_OWNERDRAWFIXED | CBS_HASSTRINGS;
    HWND child = CreateWindowExW(extended, cls, label, WS_CHILD | WS_VISIBLE | style, 0, 0, 1, 1, window,
                                 reinterpret_cast<HMENU>(static_cast<INT_PTR>(id)), instance, nullptr);
    require(child != nullptr, "Create native GUI control");
    SendMessageW(child, WM_SETFONT, reinterpret_cast<WPARAM>(body), FALSE);
    return child;
}

void App::createFonts() {
    // 明确使用界面字体，清除系统消息字体的字族约束，避免映射到宋体。
    LOGFONTW font{};
    font.lfCharSet = DEFAULT_CHARSET;
    font.lfQuality = CLEARTYPE_QUALITY;
    font.lfWeight = FW_NORMAL;
    wcscpy_s(font.lfFaceName, interfaceFont.c_str());
    font.lfHeight = -px(12);
    HFONT nextBody = CreateFontIndirectW(&font);
    font.lfHeight = -px(14);
    font.lfWeight = FW_SEMIBOLD;
    HFONT nextHeading = CreateFontIndirectW(&font);
    font.lfHeight = -px(20);
    HFONT nextTitle = CreateFontIndirectW(&font);
    require(nextBody && nextHeading && nextTitle, "Create DPI interface fonts");
    HDC dc = GetDC(window);
    auto previous = SelectObject(dc, nextBody);
    TEXTMETRICW metrics{};
    const BOOL measured = GetTextMetricsW(dc, &metrics);
    SelectObject(dc, previous);
    ReleaseDC(window, dc);
    require(measured, "Measure interface input font");
    inputLineHeight = metrics.tmHeight;
    for (HWND child = GetWindow(window, GW_CHILD); child; child = GetWindow(child, GW_HWNDNEXT))
        SendMessageW(child, WM_SETFONT, reinterpret_cast<WPARAM>(nextBody), TRUE);
    for (int id : {FileHeading, StyleHeading, OutputHeading, RebuildHeading})
        SendMessageW(control(id), WM_SETFONT, reinterpret_cast<WPARAM>(nextHeading), TRUE);
    SendMessageW(control(Title), WM_SETFONT, reinterpret_cast<WPARAM>(nextTitle), TRUE);
    if (helpTooltip) {
        SendMessageW(helpTooltip, WM_SETFONT, reinterpret_cast<WPARAM>(nextBody), TRUE);
        SendMessageW(helpTooltip, TTM_SETMAXTIPWIDTH, 0, px(360));
    }
    for (auto old : {body, heading, title})
        if (old)
            DeleteObject(old);
    body = nextBody;
    heading = nextHeading;
    title = nextTitle;
}

void App::create() {
    // DirectWrite 避免本机 GDI 将中文界面字形回退为宋体；仍仅使用系统绘图库。
    check(D2D1CreateFactory(D2D1_FACTORY_TYPE_SINGLE_THREADED, drawingFactory.GetAddressOf()),
          "Create native text drawing factory");
    check(DWriteCreateFactory(DWRITE_FACTORY_TYPE_SHARED, __uuidof(IDWriteFactory),
                              reinterpret_cast<IUnknown**>(textFactory.GetAddressOf())),
          "Create DirectWrite font factory");
    auto properties = D2D1::RenderTargetProperties(
        D2D1_RENDER_TARGET_TYPE_SOFTWARE, D2D1::PixelFormat(DXGI_FORMAT_B8G8R8A8_UNORM, D2D1_ALPHA_MODE_IGNORE));
    check(drawingFactory->CreateDCRenderTarget(&properties, &textTarget), "Create native text target");
    ComPtr<IDWriteFontCollection> interfaceFonts;
    check(textFactory->GetSystemFontCollection(&interfaceFonts), "Read interface font collection");
    UINT32 familyIndex{};
    BOOL notoAvailable{};
    check(interfaceFonts->FindFamilyName(L"Noto Sans SC", &familyIndex, &notoAvailable),
          "Find Chinese sans-serif interface family");
    const wchar_t* interfaceFamily = notoAvailable ? L"Noto Sans SC" : L"Microsoft YaHei UI";
    // 原生 GDI 控件使用稳定可识别的字体，避免 Noto 可变字体被回退为宋体。
    interfaceFont = L"Microsoft YaHei UI";
    auto format = [&](float size, DWRITE_FONT_WEIGHT weight, ComPtr<IDWriteTextFormat>& result) {
        check(textFactory->CreateTextFormat(interfaceFamily, nullptr, weight, DWRITE_FONT_STYLE_NORMAL,
                                            DWRITE_FONT_STRETCH_NORMAL, size, L"zh-CN", &result),
              "Create native text format");
    };
    format(12, DWRITE_FONT_WEIGHT_NORMAL, bodyText);
    format(14, DWRITE_FONT_WEIGHT_SEMI_BOLD, headingText);
    format(20, DWRITE_FONT_WEIGHT_SEMI_BOLD, titleText);
    format(10, DWRITE_FONT_WEIGHT_NORMAL, helpText);
    for (auto text : {bodyText.Get(), headingText.Get(), titleText.Get()}) {
        ComPtr<IDWriteInlineObject> ellipsis;
        check(textFactory->CreateEllipsisTrimmingSign(text, &ellipsis), "Create interface text ellipsis");
        DWRITE_TRIMMING trimming{DWRITE_TRIMMING_GRANULARITY_CHARACTER, 0, 0};
        check(text->SetTrimming(&trimming, ellipsis.Get()), "Trim long interface labels");
    }
    dpi = GetDpiForWindow(window);
    white = CreateSolidBrush(RGB(255, 255, 255));
    background = CreateSolidBrush(RGB(246, 248, 250));
    createFonts();
    add(Title, L"STATIC", L"文档公式转换");
    add(Forward, L"BUTTON", L"LaTeX → MathType", BS_OWNERDRAW | WS_TABSTOP | WS_GROUP);
    add(Reverse, L"BUTTON", L"MathType → LaTeX", BS_OWNERDRAW | WS_TABSTOP);
    add(FileHeading, L"STATIC", L"待处理文档");
    add(FilePath, L"STATIC", L"拖入 .doc 或 .docx 文件，可多选", SS_LEFT | SS_ENDELLIPSIS);
    add(Choose, L"BUTTON", L"添加文件", BS_OWNERDRAW | WS_TABSTOP);
    add(AddFolder, L"BUTTON", L"添加文件夹", BS_OWNERDRAW | WS_TABSTOP);
    add(ClearQueue, L"BUTTON", L"清空列表", BS_OWNERDRAW | WS_TABSTOP);
    add(Existing, L"STATIC", L"0 个文件", SS_ENDELLIPSIS);
    add(InstantHeading, L"STATIC", L"选中优先，未选时先处理待处理文档", SS_ENDELLIPSIS);
    add(QueueList, WC_LISTVIEWW, L"", LVS_REPORT | LVS_SHOWSELALWAYS | LVS_SHAREIMAGELISTS | WS_TABSTOP);
    ListView_SetExtendedListViewStyle(control(QueueList), LVS_EX_FULLROWSELECT | LVS_EX_DOUBLEBUFFER |
                                                              LVS_EX_LABELTIP | LVS_EX_INFOTIP);
    ListView_SetBkColor(control(QueueList), RGB(255, 255, 255));
    ListView_SetTextBkColor(control(QueueList), RGB(255, 255, 255));
    ListView_SetTextColor(control(QueueList), RGB(48, 65, 79));
    const wchar_t* columns[] = {L"文档名称", L"大小", L"状态", L"移除", L"日志"};
    for (int column = 0; column < 5; ++column) {
        LVCOLUMNW item{};
        item.mask = LVCF_TEXT | LVCF_WIDTH | LVCF_FMT;
        item.pszText = const_cast<wchar_t*>(columns[column]);
        item.cx = px(80);
        item.fmt = column >= 3 ? LVCFMT_CENTER : LVCFMT_LEFT;
        ListView_InsertColumn(control(QueueList), column, &item);
    }
    add(StageHeading, L"STATIC", L"待处理 0   完成 0   部分完成 0   失败 0");
    add(StyleHeading, L"STATIC", L"转换设置");
    add(ModeLabel, L"STATIC", L"正文范围");
    add(ModeBox, L"COMBOBOX", L"", CBS_DROPDOWNLIST | WS_VSCROLL | WS_TABSTOP);
    for (const auto* mode : {L"所有正文", L"仅行内", L"仅行外"})
        SendMessageW(control(ModeBox), CB_ADDSTRING, 0, reinterpret_cast<LPARAM>(mode));
    SendMessageW(control(ModeBox), CB_SETCURSEL, 0, 0);
    add(SizeLabel, L"STATIC", L"公式字号");
    add(SizeBox, L"EDIT", L"12", ES_AUTOHSCROLL | WS_TABSTOP);
    SendMessageW(control(SizeBox), EM_SETLIMITTEXT, 16, 0);
    add(SizeSpin, UPDOWN_CLASSW, L"", UDS_ARROWKEYS | UDS_NOTHOUSANDS);
    SendMessageW(control(SizeSpin), UDM_SETBUDDY, reinterpret_cast<WPARAM>(control(SizeBox)), 0);
    SendMessageW(control(SizeSpin), UDM_SETRANGE32, 1, 256);
    add(FollowSize, L"COMBOBOX", L"", CBS_DROPDOWNLIST | WS_TABSTOP);
    for (const auto* label : {L"跟随原文", L"指定字号"})
        SendMessageW(control(FollowSize), CB_ADDSTRING, 0, reinterpret_cast<LPARAM>(label));
    SendMessageW(control(FollowSize), CB_SETCURSEL, 0, 0);
    add(NumberLabel, L"STATIC", L"行外右编号");
    add(AddNumbers, L"COMBOBOX", L"", CBS_DROPDOWNLIST | WS_TABSTOP);
    for (const auto* label : {L"不添加", L"添加右编号"})
        SendMessageW(control(AddNumbers), CB_ADDSTRING, 0, reinterpret_cast<LPARAM>(label));
    SendMessageW(control(AddNumbers), CB_SETCURSEL, 0, 0);
    add(PreserveNumbersNote, L"STATIC", L"保留旧号，转换后点“编号处理”");
    add(Advanced, L"BUTTON", L"高级设置", BS_OWNERDRAW | WS_TABSTOP);
    add(InlineDelimiterLabel, L"STATIC", L"行内定界符");
    add(InlineDelimiterNote, L"STATIC", L"$...$（固定）");
    add(DisplayDelimiterLabel, L"STATIC", L"行外定界符");
    add(Bracket, L"BUTTON", L"\\[...\\]", BS_AUTORADIOBUTTON | WS_TABSTOP | WS_GROUP);
    add(Dollar, L"BUTTON", L"$$...$$", BS_AUTORADIOBUTTON);
    SendMessageW(control(Bracket), BM_SETCHECK, BST_CHECKED, 0);
    add(KeepRightNumbersLabel, L"STATIC", L"保留右编号", SS_NOTIFY);
    auto keepNumbers =
        add(KeepRightNumbers, TRACKBAR_CLASSW, L"保留右编号：关闭", TBS_HORZ | TBS_NOTICKS | WS_GROUP | WS_TABSTOP);
    SendMessageW(keepNumbers, TBM_SETRANGE, FALSE, MAKELPARAM(0, 1));
    add(FastLabel, L"STATIC", L"转换模式");
    add(FastConversion, TRACKBAR_CLASSW, L"转换模式：标准", TBS_HORZ | TBS_NOTICKS | WS_TABSTOP);
    SendMessageW(control(FastConversion), TBM_SETRANGE, FALSE, MAKELPARAM(0, 2));
    SendMessageW(control(FastConversion), TBM_SETPAGESIZE, 0, 1);
    add(FastHelp, L"BUTTON", fastHelpText.c_str(), BS_OWNERDRAW | WS_TABSTOP);
    add(StyleNote, L"STATIC", L"标准转换 · 核验与失败恢复");
    add(OutputHeading, L"STATIC", L"输出设置");
    add(DirectoryLabel, L"STATIC", L"保存位置");
    add(OriginalDirectory, L"BUTTON", L"原文件夹", BS_AUTORADIOBUTTON | WS_GROUP | WS_TABSTOP);
    add(CustomDirectory, L"BUTTON", L"指定目录", BS_AUTORADIOBUTTON);
    SendMessageW(control(OriginalDirectory), BM_SETCHECK, BST_CHECKED, 0);
    add(DirectoryBox, L"EDIT", L"原文件所在文件夹", ES_READONLY | ES_AUTOHSCROLL);
    add(ChooseDirectory, L"BUTTON", L"浏览", BS_OWNERDRAW | WS_TABSTOP);
    add(NameLabel, L"STATIC", L"文件名后缀");
    add(NameBox, L"EDIT", newCopySuffix().c_str(), ES_AUTOHSCROLL | WS_TABSTOP);
    SendMessageW(control(NameBox), EM_SETLIMITTEXT, 64, 0);
    add(OutputNote, L"STATIC", L"");
    add(RebuildHeading, L"STATIC", L"编号处理设置");
    add(RebuildAdvanced, L"BUTTON", L"高级设置", BS_OWNERDRAW | WS_TABSTOP);
    add(NumberModeLabel, L"STATIC", L"处理方式");
    add(NumberModeHelp, L"BUTTON", numberModeHelpText.c_str(), BS_OWNERDRAW | WS_TABSTOP);
    add(RebuildOnly, L"BUTTON", L"仅重建编号", BS_AUTORADIOBUTTON | WS_GROUP);
    add(SmartNumbering, L"BUTTON", L"智能分章并编号", BS_AUTORADIOBUTTON | WS_TABSTOP);
    CheckDlgButton(window, SmartNumbering, BST_CHECKED);
    add(RebuildPreview, L"STATIC", rebuildPreviewText().c_str(), SS_ENDELLIPSIS | WS_GROUP);
    add(LinkTextReferences, L"BUTTON", L"关联手打引用", BS_AUTOCHECKBOX | WS_TABSTOP | WS_GROUP);
    add(Status, L"STATIC", L"就绪");
    add(Elapsed, L"STATIC", L"已用时 00:00");
    add(Progress, PROGRESS_CLASSW, L"", PBS_SMOOTH);
    add(Stop, L"BUTTON", L"安全停止", BS_OWNERDRAW | WS_TABSTOP);
    add(RebuildNumbers, L"BUTTON", instantLabel(InstantAction::RebuildNumbers), BS_OWNERDRAW | WS_TABSTOP);
    add(Start, L"BUTTON", L"开始转换", BS_OWNERDRAW | WS_TABSTOP);
    createFonts();
    for (HWND child = GetWindow(window, GW_CHILD); child; child = GetWindow(child, GW_HWNDNEXT)) {
        wchar_t kind[32]{};
        GetClassNameW(child, kind, 32);
        if (!_wcsicmp(kind, L"Static"))
            SetWindowSubclass(child, paintLabel, 1, reinterpret_cast<DWORD_PTR>(this));
    }
    for (int id : {SizeBox, DirectoryBox, NameBox}) {
        SetWindowSubclass(control(id), paintInput, 1, reinterpret_cast<DWORD_PTR>(this));
        SetWindowPos(control(id), nullptr, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_FRAMECHANGED);
    }
    SendMessageW(control(ModeBox), CB_SETITEMHEIGHT, static_cast<WPARAM>(-1), px(30));
    for (int id : {Forward,
                   Reverse,
                   FastConversion,
                   FastHelp,
                   NumberModeHelp,
                   Choose,
                   AddFolder,
                   ClearQueue,
                   Advanced,
                   RebuildAdvanced,
                   RebuildOnly,
                   SmartNumbering,
                   LinkTextReferences,
                   KeepRightNumbers,
                   ChooseDirectory,
                   Start,
                   Stop,
                   ModeBox,
                   FollowSize,
                   AddNumbers,
                   SizeSpin,
                   Progress,
                   Bracket,
                   Dollar,
                   QueueList,
                   RebuildNumbers})
        SetWindowSubclass(control(id), paintControl, 1, reinterpret_cast<DWORD_PTR>(this));
    // 编号和转换控件共用系统悬停提示。
    helpTooltip = CreateWindowExW(WS_EX_TOPMOST, TOOLTIPS_CLASSW, nullptr, WS_POPUP | TTS_ALWAYSTIP | TTS_NOPREFIX,
                                  CW_USEDEFAULT, CW_USEDEFAULT, CW_USEDEFAULT, CW_USEDEFAULT, window, nullptr,
                                  instance, nullptr);
    require(helpTooltip != nullptr, "Create settings tooltip");
    TOOLINFOW help{sizeof(help)};
    help.hwnd = window;
    help.uFlags = TTF_IDISHWND | TTF_SUBCLASS;
    for (auto [id, text] :
         {std::pair{FastHelp, fastHelpText.data()}, std::pair{NumberModeHelp, numberModeHelpText.data()},
          std::pair{LinkTextReferences, linkReferencesHelp.data()}}) {
        help.uId = reinterpret_cast<UINT_PTR>(control(id));
        help.lpszText = text;
        require(SendMessageW(helpTooltip, TTM_ADDTOOLW, 0, reinterpret_cast<LPARAM>(&help)) != FALSE,
                "Attach settings tooltip");
    }
    SendMessageW(helpTooltip, WM_SETFONT, reinterpret_cast<WPARAM>(body), FALSE);
    SendMessageW(helpTooltip, TTM_SETMAXTIPWIDTH, 0, px(360));
    SHFILEINFOW fileInfo{};
    if (SHGetFileInfoW(L".docx", FILE_ATTRIBUTE_NORMAL, &fileInfo, sizeof(fileInfo),
                       SHGFI_ICON | SHGFI_LARGEICON | SHGFI_USEFILEATTRIBUTES))
        documentIcon = fileInfo.hIcon;
    queueImages = ImageList_Create(px(24), px(32), ILC_COLOR32 | ILC_MASK, 1, 1);
    require(queueImages != nullptr, "Create document queue icons");
    if (documentIcon)
        ImageList_AddIcon(queueImages, documentIcon);
    ListView_SetImageList(control(QueueList), queueImages, LVSIL_SMALL);
    SetWindowTheme(control(QueueList), L"Explorer", nullptr);
    SetWindowSubclass(ListView_GetHeader(control(QueueList)), paintQueueHeader, 1,
                      reinterpret_cast<DWORD_PTR>(this));
    for (int id : {OriginalDirectory, CustomDirectory})
        SetWindowSubclass(control(id), paintControl, 1, reinterpret_cast<DWORD_PTR>(this));
    wordDetected = registeredClass(L"Word.Application");
    install = findMathTypeInstall(mathInstallError);
    mathDetected = !install.empty();
    if (!acceptance.active())
        loadSettings();
    if (acceptance.mode == L"reverse-dollar")
        CheckRadioButton(window, Bracket, Dollar, Dollar);
    updateDirectionControls();
    DragAcceptFiles(window, TRUE);
    DragAcceptFiles(control(QueueList), TRUE);
    layout();
    refresh();
}

void App::updateDirectionControls() {
    for (int id : {ModeLabel, ModeBox, SizeLabel, SizeBox, SizeSpin, FollowSize, NumberLabel, RebuildHeading,
                   RebuildAdvanced, NumberModeLabel, NumberModeHelp, RebuildOnly, SmartNumbering, RebuildPreview,
                   LinkTextReferences, RebuildNumbers})
        show(id, !reverseMode);
    for (int id : {InlineDelimiterLabel, InlineDelimiterNote, DisplayDelimiterLabel, Bracket, Dollar,
                   KeepRightNumbersLabel, KeepRightNumbers})
        show(id, reverseMode);
    set(StyleHeading, reverseMode ? L"导出格式" : L"转换设置");
    show(Advanced, true);
}

void App::setDirection(bool reverse) {
    if (batch.running() || reverseMode == reverse)
        return;
    setConversionMode(conversionMode, reverse);
    updateDirectionControls();
    layout();
    refresh();
    if (acceptance.interactive() && !input.empty() && acceptance.step == 0)
        acceptance.advance(acceptanceView());
    InvalidateRect(control(Forward), nullptr, TRUE);
    InvalidateRect(control(Reverse), nullptr, TRUE);
}

void App::layout() {
    RECT client{};
    GetClientRect(window, &client);
    const int width = MulDiv(client.right, 96, static_cast<int>(dpi)),
              height = MulDiv(client.bottom, 96, static_cast<int>(dpi));
    const int middle = width * 56 / 100, left = 32, right = middle + 24, lw = middle - 56, rw = width - right - 32;
    auto move = [&](int id, int x, int y, int w, int h) {
        MoveWindow(control(id), px(x), px(y), px(std::max(w, 1)), px(std::max(h, 1)), TRUE);
    };
    move(Title, 18, 16, 300, 32);
    move(Forward, width - 314, 17, 148, 30);
    move(Reverse, width - 166, 17, 148, 30);
    move(FileHeading, left, 88, 144, 24);
    move(Existing, left + 146, 88, 120, 24);
    move(ClearQueue, middle - 96, 86, 72, 28);
    move(FilePath, left + 14, 136, lw - 204, 30);
    move(Choose, middle - 194, 134, 76, 32);
    move(AddFolder, middle - 112, 134, 88, 32);
    move(InstantHeading, left, 188, lw, 22);
    const int queueTop = 220;
    move(QueueList, left, queueTop, lw, height - 128 - queueTop);
    move(StageHeading, left, height - 116, lw, 24);
    // 总宽度不变，预留纵向滚动条，其余空间交给文档名称。
    ListView_SetColumnWidth(control(QueueList), 0,
                            px(lw) - px(52) - px(76) - px(36) - px(44) - GetSystemMetricsForDpi(SM_CXVSCROLL, dpi));
    ListView_SetColumnWidth(control(QueueList), 1, px(52));
    ListView_SetColumnWidth(control(QueueList), 2, px(76));
    ListView_SetColumnWidth(control(QueueList), 3, px(36));
    ListView_SetColumnWidth(control(QueueList), 4, px(44));
    move(StyleHeading, right, 85, rw - 90, 24);
    move(Advanced, width - 116, 83, 84, 26);
    move(ModeLabel, right, 115, 74, 30);
    move(ModeBox, right + 82, 115, rw - 82, 240);
    const bool fixed = SendMessageW(control(FollowSize), CB_GETCURSEL, 0, 0) == 1;
    move(SizeLabel, right, 149, 74, 30);
    move(FollowSize, right + 82, 149, rw - 82 - (fixed ? 100 : 0), 200);
    move(SizeBox, width - 120, 149, 64, 30);
    move(SizeSpin, width - 56, 149, 24, 30);
    move(NumberLabel, right, 183, 74, 30);
    move(AddNumbers, right + 82, 183, rw - 82, 200);
    move(PreserveNumbersNote, right + 82, 183, rw - 82, 30);
    move(InlineDelimiterLabel, right, 115, 88, 30);
    move(InlineDelimiterNote, right + 90, 115, rw - 90, 30);
    move(DisplayDelimiterLabel, right, 149, 88, 30);
    move(Bracket, right + 90, 149, 88, 30);
    move(Dollar, right + 182, 149, 80, 30);
    move(KeepRightNumbersLabel, right, 183, 88, 30);
    move(KeepRightNumbers, right + 90, 185, 34, 26);
    move(FastLabel, right, 217, 52, 28);
    move(FastHelp, right + 56, 223, 16, 16);
    move(FastConversion, right + 82, 217, rw - 82, 28);
    move(StyleNote, right, 246, rw, 20);
    move(OutputHeading, right, 272, rw, 24);
    move(DirectoryLabel, right, 296, 74, 26);
    move(OriginalDirectory, right + 82, 296, 90, 26);
    move(CustomDirectory, right + 180, 296, 90, 26);
    move(DirectoryBox, right + 82, 324, rw - 142, 28);
    move(ChooseDirectory, width - 84, 324, 52, 28);
    move(NameLabel, right, 355, 78, 28);
    move(NameBox, right + 82, 355, rw - 82, 28);
    move(OutputNote, right, 383, rw, 20);
    move(RebuildHeading, right, 410, rw - 90, 26);
    move(RebuildAdvanced, width - 116, 410, 84, 26);
    move(NumberModeLabel, right, 440, 52, 26);
    move(NumberModeHelp, right + 56, 445, 16, 16);
    move(RebuildOnly, right + 82, 440, 94, 26);
    move(SmartNumbering, right + 180, 440, std::min(126, rw - 180), 26);
    move(RebuildPreview, right, 468, rw - 112, 22);
    move(LinkTextReferences, right + rw - 104, 468, 104, 22);
    const int actionWidth = 136, gap = 6, startX = width - 18 - actionWidth, rebuildX = startX - gap - actionWidth;
    const int stopX = (reverseMode ? startX : rebuildX) - gap - 90, elapsedX = stopX - gap - 196;
    move(Status, 18, height - 60, elapsedX - 18 - gap, 24);
    move(Elapsed, elapsedX, height - 60, 196, 24);
    move(Stop, stopX, height - 62, 90, 34);
    move(RebuildNumbers, rebuildX, height - 62, actionWidth, 34);
    move(Start, startX, height - 62, actionWidth, 34);
    move(Progress, 18, height - 20, width - 36, 5);
    InvalidateRect(window, nullptr, TRUE);
    for (int id : {ModeBox, FollowSize, AddNumbers}) {
        SendMessageW(control(id), CB_SETITEMHEIGHT, 0, px(28));
        SendMessageW(control(id), CB_SETITEMHEIGHT, static_cast<WPARAM>(-1), px(28));
    }
}

void App::refresh() {
    if (!control(Start))
        return;
    acceptance.refresh();
    std::wstring why;
    double points{};
    const bool validStyle = reverseMode ? validDelimiter() : style(points, why);
    const bool original = SendMessageW(control(OriginalDirectory), BM_GETCHECK, 0, 0) == BST_CHECKED;
    const auto order = batch.running() ? batch.order() : queueTargets();
    const bool selected = ListView_GetSelectedCount(control(QueueList)) != 0;
    const auto copies = static_cast<size_t>(
        std::count_if(order.begin(), order.end(), [&](size_t i) { return !documents[i].output.empty(); }));
    const bool needsOutput = copies < order.size(), copiesOnly = !order.empty() && !needsOutput;
    const bool editOutput = !batch.running() && !copiesOnly;
    for (int id : {NameBox, OriginalDirectory, CustomDirectory})
        enable(id, editOutput);
    enable(ChooseDirectory, editOutput && !original);
    enable(DirectoryBox, editOutput && !original);
    set(NameLabel, copiesOnly ? L"文件名" : L"文件名后缀");
    if (copiesOnly) {
        const auto& path = documents[order.front()].output;
        set(DirectoryBox, copies == 1 ? parentPath(path) : L"各副本所在文件夹");
        set(NameBox, copies == 1 ? fileName(path) : L"沿用各副本文件名");
        set(OutputNote, L"成功后更新当前副本，部分完成另存，右键可切回原件");
    } else {
        if (!original)
            set(DirectoryBox, customDirectory.empty() ? L"点击「浏览」选择文件夹" : customDirectory);
        else if (order.size() == 1)
            set(DirectoryBox, parentPath(documents[order.front()].path));
        else
            set(DirectoryBox, order.empty() ? L"原文件所在文件夹" : L"各原文件所在文件夹");
        set(NameBox, newCopySuffix());
        set(OutputNote, copies ? L"原件按设置另存，已有副本成功后更新" : L"原件保持不变，重名时自动添加序号");
    }
    const auto attributes =
        needsOutput && !original ? GetFileAttributesW(customDirectory.c_str()) : INVALID_FILE_ATTRIBUTES;
    const bool validOutput =
        !needsOutput ||
        (legalName(L"document" + newCopySuffix() + L".docx") &&
         (original || (attributes != INVALID_FILE_ATTRIBUTES && (attributes & FILE_ATTRIBUTE_DIRECTORY))));
    const bool needsWord =
        std::any_of(order.begin(), order.end(), [&](size_t i) { return legacyWordFile(documents[i].path); });
    const bool wordReady = wordDetected || (reverseMode && conversionMode == ConversionMode::Ultra && !needsWord);
    enable(Start, !batch.running() && !order.empty() && wordReady && mathDetected && validStyle && validOutput);
    for (int id :
         {Choose, AddFolder, ClearQueue, ModeBox, FollowSize, Forward, Reverse, FastConversion, Bracket, Dollar,
          Advanced, RebuildAdvanced, RebuildOnly, SmartNumbering, KeepRightNumbersLabel, KeepRightNumbers})
        enable(id, !batch.running());
    if (conversionMode == ConversionMode::Ultra)
        for (int id : {ModeBox, FollowSize, Advanced})
            enable(id, false);
    const bool fixed = SendMessageW(control(FollowSize), CB_GETCURSEL, 0, 0) == 1;
    show(SizeBox, !reverseMode && fixed);
    show(SizeSpin, !reverseMode && fixed);
    enable(SizeBox, !batch.running() && fixed);
    enable(SizeSpin, !batch.running() && fixed);
    // 保留旧号时暂不添加新号。取消勾选后恢复原下拉框选择。
    enable(LinkTextReferences, !batch.running());
    show(PreserveNumbersNote, linkReferences());
    show(AddNumbers, !reverseMode && !linkReferences());
    enable(AddNumbers, !batch.running() && SendMessageW(control(ModeBox), CB_GETCURSEL, 0, 0) != 1);
    show(Stop, batch.running());
    enable(Stop, batch.running() && !closePending && !batch.stopping());
    show(Progress, batch.running());
    enable(RebuildNumbers,
           !reverseMode && !batch.running() && !order.empty() && validOutput && (wordDetected || !needsWord));
    const auto count = order.empty() ? std::wstring() : L"（" + std::to_wstring(order.size()) + L"）";
    set(Start, (copiesOnly ? L"继续转换" : L"开始转换") + count);
    set(RebuildNumbers, L"编号处理" + count);
    if (batch.running())
        set(InstantHeading, L"本批次已确定 " + std::to_wstring(order.size()) + L" 份文档");
    else if (order.empty())
        set(InstantHeading, L"选中优先，未选时先处理待处理文档");
    else {
        const auto source = selected                                                   ? L"已选中"
                            : documents[order.front()].state == DocumentState::Pending ? L"待处理"
                                                                                       : L"全部";
        set(InstantHeading, std::wstring(source) + L" " + std::to_wstring(order.size()) + L" 份  ·  原件 " +
                                std::to_wstring(order.size() - copies) + L" 份，续处理副本 " +
                                std::to_wstring(copies) + L" 份");
    }
    if (!batch.running() && !run.summary) {
        if (!mathDetected || !wordReady)
            set(Status, environmentProblem());
        else if (documents.empty())
            set(Status, L"就绪 · 请添加文档");
        else if (!validStyle)
            set(Status, reverseMode ? L"请选择行外定界符" : why);
        else if (!validOutput)
            set(Status, L"请设置有效的输出位置和名称");
        else
            set(Status, L"准备就绪");
    }
}

GuiAcceptanceView App::acceptanceView() const {
    return {window, dpi,       reverseMode, progressMarquee, session.task.empty(),
            run,    documents, install,     input,           session.output};
}
