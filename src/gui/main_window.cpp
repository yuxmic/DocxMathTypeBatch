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
    for (auto font : {body, heading})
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
    return sample.before + sample.digits + sample.after;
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

EquationScope App::selectedScope() const {
    return static_cast<EquationScope>(SendMessageW(control(ModeBox), CB_GETCURSEL, 0, 0));
}

bool App::canAddNumbers() const {
    return !reverseMode && selectedEquation(true, selectedScope()) && !linkReferences();
}

void App::syncKeepNumbersSwitch() {
    const bool on = switchOn(KeepRightNumbers);
    set(KeepRightNumbers, windowText(control(KeepRightNumbersLabel)) +
                              (on ? ui::tr(L"：开启", L": On") : ui::tr(L"：关闭", L": Off")));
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
        if (normalFollowSize == 0) {
            normalPointSize = windowText(control(SizeBox));
            set(SizeBox, ultraPointSize);
        }
    } else if (fixedBefore && !fixedNow) {
        SendMessageW(control(ModeBox), CB_SETCURSEL, normalScope, 0);
        SendMessageW(control(FollowSize), CB_SETCURSEL, normalFollowSize, 0);
        if (normalFollowSize == 0) {
            ultraPointSize = windowText(control(SizeBox));
            set(SizeBox, normalPointSize);
        }
    }
    conversionMode = mode;
    SendMessageW(control(FastConversion), TBM_SETPOS, TRUE, static_cast<LPARAM>(mode));
    modeMotion.slideTo(control(FastConversion), static_cast<float>(mode));
    updateModeLabels();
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
    require(nextBody && nextHeading, "Create DPI interface fonts");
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
    if (helpTooltip) {
        SendMessageW(helpTooltip, WM_SETFONT, reinterpret_cast<WPARAM>(nextBody), TRUE);
        SendMessageW(helpTooltip, TTM_SETMAXTIPWIDTH, 0, px(360));
    }
    for (auto old : {body, heading})
        if (old)
            DeleteObject(old);
    body = nextBody;
    heading = nextHeading;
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
    add(Forward, L"BUTTON", L"LaTeX → MathType", BS_OWNERDRAW | WS_TABSTOP | WS_GROUP);
    add(Reverse, L"BUTTON", L"MathType → LaTeX", BS_OWNERDRAW | WS_TABSTOP);
    add(FileHeading, L"STATIC", L"", SS_NOTIFY);
    add(FilePath, L"STATIC", L"", SS_LEFT | SS_ENDELLIPSIS);
    add(Choose, L"BUTTON", L"", BS_OWNERDRAW | WS_TABSTOP);
    add(AddFolder, L"BUTTON", L"", BS_OWNERDRAW | WS_TABSTOP);
    add(ClearQueue, L"BUTTON", L"", BS_OWNERDRAW | WS_TABSTOP);
    add(Existing, L"STATIC", L"", SS_ENDELLIPSIS | SS_NOTIFY);
    add(QueueList, WC_LISTVIEWW, L"", LVS_REPORT | LVS_SHOWSELALWAYS | LVS_SHAREIMAGELISTS | WS_TABSTOP);
    ListView_SetExtendedListViewStyle(control(QueueList), LVS_EX_FULLROWSELECT | LVS_EX_DOUBLEBUFFER |
                                                              LVS_EX_LABELTIP | LVS_EX_INFOTIP);
    ListView_SetBkColor(control(QueueList), RGB(255, 255, 255));
    ListView_SetTextBkColor(control(QueueList), RGB(255, 255, 255));
    ListView_SetTextColor(control(QueueList), RGB(48, 65, 79));

    for (int column = 0; column < 5; ++column) {
        LVCOLUMNW item{};
        item.mask = LVCF_TEXT | LVCF_WIDTH | LVCF_FMT;
        item.pszText = const_cast<wchar_t*>(L"");
        item.cx = px(80);
        item.fmt = column >= 3 ? LVCFMT_CENTER : LVCFMT_LEFT;
        ListView_InsertColumn(control(QueueList), column, &item);
    }
    add(StageHeading, L"STATIC", L"");
    add(StyleHeading, L"STATIC", L"");
    add(ModeLabel, L"STATIC", L"");
    add(ModeBox, L"COMBOBOX", L"", CBS_DROPDOWNLIST | WS_VSCROLL | WS_TABSTOP);

    add(SizeLabel, L"STATIC", L"");
    add(SizeBox, L"EDIT", L"12", ES_AUTOHSCROLL | WS_TABSTOP);
    SendMessageW(control(SizeBox), EM_SETLIMITTEXT, 16, 0);
    add(SizeSpin, UPDOWN_CLASSW, L"", UDS_ARROWKEYS | UDS_NOTHOUSANDS);
    SendMessageW(control(SizeSpin), UDM_SETBUDDY, reinterpret_cast<WPARAM>(control(SizeBox)), 0);
    SendMessageW(control(SizeSpin), UDM_SETRANGE32, 1, 256);
    add(FollowSize, L"COMBOBOX", L"", CBS_DROPDOWNLIST | WS_TABSTOP);

    add(NumberLabel, L"STATIC", L"");
    add(AddNumbers, L"COMBOBOX", L"", CBS_DROPDOWNLIST | WS_TABSTOP);

    add(PreserveNumbersNote, L"STATIC", L"");
    add(Advanced, L"BUTTON", L"", BS_OWNERDRAW | WS_TABSTOP);
    add(InlineDelimiterLabel, L"STATIC", L"");
    add(InlineDelimiterNote, L"STATIC", L"");
    add(DisplayDelimiterLabel, L"STATIC", L"");
    add(Bracket, L"BUTTON", L"\\[...\\]", BS_AUTORADIOBUTTON | WS_TABSTOP | WS_GROUP);
    add(Dollar, L"BUTTON", L"$$...$$", BS_AUTORADIOBUTTON);
    SendMessageW(control(Bracket), BM_SETCHECK, BST_CHECKED, 0);
    add(KeepRightNumbersLabel, L"STATIC", L"", SS_NOTIFY);
    auto keepNumbers = add(KeepRightNumbers, TRACKBAR_CLASSW, L"", TBS_HORZ | TBS_NOTICKS | WS_GROUP | WS_TABSTOP);
    SendMessageW(keepNumbers, TBM_SETRANGE, FALSE, MAKELPARAM(0, 1));
    add(FastLabel, L"STATIC", L"");
    add(FastConversion, TRACKBAR_CLASSW, L"", TBS_HORZ | TBS_NOTICKS | WS_TABSTOP);
    SendMessageW(control(FastConversion), TBM_SETRANGE, FALSE, MAKELPARAM(0, 2));
    SendMessageW(control(FastConversion), TBM_SETPAGESIZE, 0, 1);
    add(FastHelp, L"BUTTON", L"", BS_OWNERDRAW | WS_TABSTOP);
    add(OutputHeading, L"STATIC", L"", SS_NOTIFY);
    add(DirectoryLabel, L"STATIC", L"");
    add(OriginalDirectory, L"BUTTON", L"", BS_AUTORADIOBUTTON | WS_GROUP | WS_TABSTOP);
    add(CustomDirectory, L"BUTTON", L"", BS_AUTORADIOBUTTON);
    SendMessageW(control(OriginalDirectory), BM_SETCHECK, BST_CHECKED, 0);
    add(DirectoryBox, L"EDIT", L"", ES_READONLY | ES_AUTOHSCROLL);
    add(ChooseDirectory, L"BUTTON", L"", BS_OWNERDRAW | WS_TABSTOP);
    add(NameLabel, L"STATIC", L"");
    add(NameBox, L"EDIT", newCopySuffix().c_str(), ES_AUTOHSCROLL | WS_TABSTOP);
    SendMessageW(control(NameBox), EM_SETLIMITTEXT, 64, 0);
    add(RebuildHeading, L"STATIC", L"");
    add(RebuildAdvanced, L"BUTTON", L"", BS_OWNERDRAW | WS_TABSTOP);
    add(NumberModeLabel, L"STATIC", L"");
    add(NumberModeHelp, L"BUTTON", L"", BS_OWNERDRAW | WS_TABSTOP);
    add(RebuildOnly, L"BUTTON", L"", BS_AUTORADIOBUTTON | WS_GROUP);
    add(SmartNumbering, L"BUTTON", L"", BS_AUTORADIOBUTTON | WS_TABSTOP);
    CheckDlgButton(window, SmartNumbering, BST_CHECKED);
    add(RebuildPreviewLabel, L"STATIC", L"", WS_GROUP);
    add(RebuildPreview, L"STATIC", L"", SS_ENDELLIPSIS);
    add(LinkTextReferences, L"BUTTON", L"", BS_AUTOCHECKBOX | WS_TABSTOP | WS_GROUP);
    add(Status, L"STATIC", L"");
    add(Elapsed, L"STATIC", L"");
    add(Progress, PROGRESS_CLASSW, L"", PBS_SMOOTH);
    add(Stop, L"BUTTON", L"", BS_OWNERDRAW | WS_TABSTOP);
    add(RebuildNumbers, L"BUTTON", L"", BS_OWNERDRAW | WS_TABSTOP);
    add(Start, L"BUTTON", L"", BS_OWNERDRAW | WS_TABSTOP);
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
    helpTooltip = createTooltip(window);
    for (int id : {FileHeading, Existing, OutputHeading, FastConversion})
        setTooltip(helpTooltip, window, id, LPSTR_TEXTCALLBACKW);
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
    applyLanguage(true);
    DragAcceptFiles(window, TRUE);
    DragAcceptFiles(control(QueueList), TRUE);
}

void App::updateDirectionControls() {
    for (int id : {ModeLabel, ModeBox, SizeLabel, SizeBox, SizeSpin, FollowSize, NumberLabel, RebuildHeading,
                   RebuildAdvanced, NumberModeLabel, NumberModeHelp, RebuildOnly, SmartNumbering, RebuildPreview,
                   RebuildPreviewLabel, LinkTextReferences, RebuildNumbers})
        show(id, !reverseMode);
    for (int id : {InlineDelimiterLabel, InlineDelimiterNote, DisplayDelimiterLabel, Bracket, Dollar,
                   KeepRightNumbersLabel, KeepRightNumbers})
        show(id, reverseMode);
    set(StyleHeading,
        reverseMode ? ui::tr(L"导出格式", L"Export settings") : ui::tr(L"转换设置", L"Conversion settings"));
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
    const int directionWidth = (rw - 8) / 2;
    move(Forward, right + 4, 59, directionWidth, 30);
    move(Reverse, right + 4 + directionWidth, 59, rw - 8 - directionWidth, 30);
    move(FileHeading, left, 22, 84, 24);
    move(Existing, left + 88, 23, 120, 24);
    move(ClearQueue, middle - 100, 20, 76, 28);
    const int hintWidth = lw - 234;
    set(FilePath, hintWidth < 188 ? ui::tr(L"拖入 .doc 或 .docx", L"Drop .doc or .docx")
                                  : ui::tr(L"可直接拖入 .doc 或 .docx 文件", L"Drop .doc or .docx files here"));
    move(FilePath, left + 12, 68, hintWidth, 30);
    move(Choose, middle - 242, 68, 94, 32);
    move(AddFolder, middle - 140, 68, 106, 32);
    const int queueTop = 124;
    move(QueueList, left, queueTop, lw, height - 114 - queueTop);
    move(StageHeading, left, height - 103, lw, 24);
    // 总宽度不变，预留纵向滚动条，其余空间交给文档名称。
    ListView_SetColumnWidth(control(QueueList), 0,
                            px(lw) - px(52) - px(76) - px(36) - px(44) - GetSystemMetricsForDpi(SM_CXVSCROLL, dpi));
    ListView_SetColumnWidth(control(QueueList), 1, px(52));
    ListView_SetColumnWidth(control(QueueList), 2, px(76));
    ListView_SetColumnWidth(control(QueueList), 3, px(36));
    ListView_SetColumnWidth(control(QueueList), 4, px(44));
    const int advancedWidth = ui::english() ? 92 : 80;
    move(StyleHeading, right, 22, rw - advancedWidth - 4, 24);
    move(Advanced, right + rw - advancedWidth, 21, advancedWidth, 26);
    move(ModeLabel, right, 102, 74, 30);
    move(ModeBox, right + 82, 102, rw - 82, 240);
    const bool fixed = SendMessageW(control(FollowSize), CB_GETCURSEL, 0, 0) == 1;
    move(SizeLabel, right, 137, 74, 30);
    move(FollowSize, right + 82, 137, rw - 82 - (fixed ? 100 : 0), 200);
    move(SizeBox, width - 120, 137, 64, 30);
    move(SizeSpin, width - 56, 137, 24, 30);
    move(NumberLabel, right, 172, 74, 30);
    move(AddNumbers, right + 82, 172, rw - 82, 200);
    move(PreserveNumbersNote, right + 82, 172, rw - 82, 30);
    move(InlineDelimiterLabel, right, 102, 88, 30);
    move(InlineDelimiterNote, right + 90, 102, rw - 90, 30);
    move(DisplayDelimiterLabel, right, 137, 88, 30);
    move(Bracket, right + 90, 137, 88, 30);
    move(Dollar, right + 182, 137, 80, 30);
    move(KeepRightNumbersLabel, right, 172, 88, 30);
    move(KeepRightNumbers, right + 90, 174, 34, 26);
    move(FastLabel, right, 207, 52, 28);
    move(FastHelp, right + 56, 213, 16, 16);
    move(FastConversion, right + 82, 207, rw - 82, 28);

    move(OutputHeading, right, 256, rw, 24);
    move(DirectoryLabel, right, 282, 74, 26);
    move(OriginalDirectory, right + 82, 282, 90, 26);
    move(CustomDirectory, right + 180, 282, 90, 26);
    move(DirectoryBox, right + 82, 312, rw - 142, 28);
    move(ChooseDirectory, width - 84, 312, 52, 28);
    move(NameLabel, right, 346, 78, 28);
    move(NameBox, right + 82, 346, rw - 82, 28);

    move(RebuildHeading, right, 395, rw - advancedWidth - 4, 26);
    move(RebuildAdvanced, right + rw - advancedWidth, 395, advancedWidth, 26);
    move(NumberModeLabel, right, 427, 52, 26);
    move(NumberModeHelp, right + 56, 432, 16, 16);
    move(RebuildOnly, right + 82, 427, 94, 26);
    move(SmartNumbering, right + 180, 427, std::min(126, rw - 180), 26);
    // 编号预览值和第一组单选项对齐，关联选项和第二组对齐。
    move(RebuildPreviewLabel, right, 457, 74, 26);
    move(RebuildPreview, right + 82, 457, 92, 26);
    move(LinkTextReferences, right + 180, 457, rw - 180, 26);
    const int actionWidth = 140, gap = 8, startX = width - 18 - actionWidth, rebuildX = startX - gap - actionWidth;
    const int stopX = (reverseMode ? startX : rebuildX) - gap - 90, elapsedX = stopX - gap - 196;
    move(Status, 18, height - 41, elapsedX - 18 - gap, 24);
    move(Elapsed, elapsedX, height - 41, 196, 24);
    move(Stop, stopX, height - 45, 90, 34);
    move(RebuildNumbers, rebuildX, height - 45, actionWidth, 34);
    move(Start, startX, height - 45, actionWidth, 34);
    move(Progress, 18, height - 7, width - 36, 4);
    InvalidateRect(window, nullptr, TRUE);
    for (int id : {ModeBox, FollowSize, AddNumbers}) {
        SendMessageW(control(id), CB_SETITEMHEIGHT, 0, px(28));
        SendMessageW(control(id), CB_SETITEMHEIGHT, static_cast<WPARAM>(-1), px(28));
    }
}

void App::refresh(bool justFinished) {
    if (!control(Start))
        return;
    acceptance.refresh();
    std::wstring why;
    double points{};
    const bool validStyle = reverseMode ? validDelimiter() : style(points, why);
    const bool original = SendMessageW(control(OriginalDirectory), BM_GETCHECK, 0, 0) == BST_CHECKED;
    const bool idle = !batch.running();
    const auto order = idle ? queueTargets() : batch.order();
    const bool selected = ListView_GetSelectedCount(control(QueueList)) != 0;
    const auto copies = static_cast<size_t>(
        std::count_if(order.begin(), order.end(), [&](size_t i) { return !documents[i].output.empty(); }));
    const bool needsOutput = copies < order.size(), copiesOnly = !order.empty() && !needsOutput;
    const bool editOutput = idle && !copiesOnly;
    for (int id : {NameBox, OriginalDirectory, CustomDirectory})
        enable(id, editOutput);
    enable(ChooseDirectory, editOutput && !original);
    enable(DirectoryBox, editOutput && !original);
    set(NameLabel, copiesOnly ? ui::tr(L"文件名", L"File name") : ui::tr(L"文件名后缀", L"Suffix"));
    if (copiesOnly) {
        const auto& path = documents[order.front()].output;
        set(DirectoryBox, copies == 1 ? parentPath(path) : ui::tr(L"各副本所在文件夹", L"Copy folders"));
        set(NameBox, copies == 1 ? fileName(path) : ui::tr(L"沿用各副本文件名", L"Keep existing file names"));
        outputHint =
            ui::tr(L"成功后更新当前副本，部分完成另存，右键可切回原件",
                   L"Update copies on success. Save partial results separately. Right-click to use the original.");
    } else {
        if (!original)
            set(DirectoryBox,
                customDirectory.empty() ? ui::tr(L"点击「浏览」选择文件夹", L"Choose a folder") : customDirectory);
        else if (order.size() == 1)
            set(DirectoryBox, parentPath(documents[order.front()].path));
        else
            set(DirectoryBox, order.empty() ? ui::tr(L"原文件所在文件夹", L"Source folder")
                                            : ui::tr(L"各原文件所在文件夹", L"Source folders"));
        set(NameBox, newCopySuffix());
        outputHint =
            copies
                ? ui::tr(L"原件按设置另存，已有副本成功后更新", L"Save new copies and update existing ones.")
                : ui::tr(L"原件保持不变，重名时自动添加序号", L"Keep originals. Add a number if the name exists.");
    }
    const auto attributes =
        needsOutput && !original ? GetFileAttributesW(customDirectory.c_str()) : INVALID_FILE_ATTRIBUTES;
    // 用实际文件名检查后缀。混合批次仍允许其他有效文件继续处理。
    const bool validFolder =
        original || (attributes != INVALID_FILE_ATTRIBUTES && (attributes & FILE_ATTRIBUTE_DIRECTORY));
    const bool validOutput =
        !needsOutput ||
        (validFolder && std::any_of(order.begin(), order.end(), [&](size_t i) {
             return documents[i].output.empty() && legalName(copyFileName(documents[i].path, newCopySuffix()));
         }));
    const bool needsWord =
        std::any_of(order.begin(), order.end(), [&](size_t i) { return legacyWordFile(documents[i].path); });
    const bool wordReady = wordDetected || (reverseMode && conversionMode == ConversionMode::Ultra && !needsWord);
    const bool advanced = idle && conversionMode != ConversionMode::Ultra;
    enable(Start, idle && !order.empty() && wordReady && mathDetected && validStyle && validOutput);
    for (int id : {Choose, AddFolder, ClearQueue, Forward, Reverse, FastConversion})
        enable(id, idle);
    enable(Advanced, advanced);
    for (int id : {ModeBox, FollowSize})
        enable(id, advanced && !reverseMode);
    for (int id : {RebuildAdvanced, RebuildOnly, SmartNumbering, LinkTextReferences})
        enable(id, idle && !reverseMode);
    for (int id : {Bracket, Dollar, KeepRightNumbersLabel, KeepRightNumbers})
        enable(id, idle && reverseMode);
    const bool fixed = !reverseMode && SendMessageW(control(FollowSize), CB_GETCURSEL, 0, 0) == 1;
    for (int id : {SizeBox, SizeSpin}) {
        show(id, fixed);
        enable(id, idle && fixed);
    }
    // 行内没有右编号。保留旧号供匹配时同样暂停新增，原先的下拉选择留待恢复。
    const bool numberingAvailable = canAddNumbers();
    show(PreserveNumbersNote, !reverseMode && !numberingAvailable);
    if (!reverseMode && !numberingAvailable)
        set(PreserveNumbersNote, selectedScope() == EquationScope::Inline
                                     ? ui::tr(L"仅行内不添加右编号", L"Not used for inline equations")
                                     : ui::tr(L"保留旧号，转换后点“编号处理”", L"Keep numbers for matching"));
    show(AddNumbers, numberingAvailable);
    enable(AddNumbers, idle && numberingAvailable);
    const bool canStop = !idle && !run.acceptingResult;
    show(Stop, canStop);
    enable(Stop, canStop && !closePending && !batch.stopping());
    show(Progress, !idle);
    enable(RebuildNumbers, !reverseMode && idle && !order.empty() && validOutput && (wordDetected || !needsWord));
    const auto count =
        order.empty() ? std::wstring() : ui::tr(L"（", L" (") + std::to_wstring(order.size()) + ui::tr(L"）", L")");
    set(Start, (copiesOnly ? ui::tr(L"继续转换", L"Continue") : ui::tr(L"开始转换", L"Convert")) + count);
    set(RebuildNumbers, ui::tr(L"编号处理", L"Renumber") + count);
    if (!idle)
        queueHint = ui::tr(L"本批次已确定 ", L"Batch size: ") + std::to_wstring(order.size()) +
                    ui::tr(L" 份文档", order.size() == 1 ? L" file" : L" files");
    else if (order.empty())
        queueHint = ui::tr(L"选中优先，未选时先处理待处理文档", L"Select files or process pending files first.");
    else {
        const auto source = selected ? ui::tr(L"已选中", L"Selected")
                            : documents[order.front()].state == DocumentState::Pending
                                ? ui::tr(L"待处理", L"Pending")
                                : ui::tr(L"全部", L"All");
        queueHint = std::wstring(source) + L" " + std::to_wstring(order.size()) +
                    ui::tr(L" 份  ·  原件 ", L"  ·  Originals ") + std::to_wstring(order.size() - copies) +
                    ui::tr(L" 份，续处理副本 ", L"  ·  Copies ") + std::to_wstring(copies) + ui::tr(L" 份", L"");
    }
    if (idle) {
        if (justFinished)
            showBatchResult();
        else if (!validOutput)
            set(Status, ui::tr(L"请设置有效的输出位置和名称", L"Check the output folder and file name"));
        else if (!validStyle)
            set(Status, reverseMode ? ui::tr(L"请选择行外定界符", L"Choose display delimiters") : why);
        else if (run.summary && (instantAction != InstantAction::None || run.mode == conversionMode))
            showBatchResult();
        else if (!mathDetected || !wordReady)
            set(Status, environmentProblem());
        else if (documents.empty())
            set(Status, ui::tr(L"就绪 · 请添加文档", L"Ready · Add documents"));
        else if (conversionMode == ConversionMode::Ultra && !reverseMode && !convertOmml)
            set(Status, ui::tr(L"极速会转换 OMML，保留请选标准或快速",
                               L"Ultra converts OMML. Use Standard or Fast to keep it."));
        else if (conversionMode == ConversionMode::Ultra && experimental.enabled())
            set(Status, ui::tr(L"极速仅处理正文，已暂停额外位置", L"Ultra skips additional locations."));
        else if (conversionMode == ConversionMode::Ultra && numberingAvailable &&
                 SendMessageW(control(AddNumbers), CB_GETCURSEL, 0, 0) == 1)
            set(Status, ui::tr(L"极速使用默认右编号，从 (1) 开始", L"Ultra uses default numbers starting at (1)."));
        else if (conversionMode == ConversionMode::Ultra && !reverseMode &&
                 (inlineSpacing.mode || displaySpacing.mode))
            set(Status, ui::tr(L"极速不调整公式行距", L"Ultra skips equation spacing settings."));
        else
            set(Status, ui::tr(L"准备就绪", L"Ready"));
    }
}

GuiAcceptanceView App::acceptanceView() const {
    return {window, dpi,       reverseMode, progressMarquee, session.task.empty(),
            run,    documents, install,     input,           session.output};
}
