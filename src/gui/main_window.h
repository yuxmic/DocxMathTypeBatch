// 主窗口只保存控件状态和任务对象。文件锁、批次顺序和结果提交由 core 管理。
#pragma once
#include "worker_client.h"
#include "gui_acceptance.h"
#include "mathtype_api.h"
#include "experimental_conversion.h"
#include "instant_options.h"
#include <commctrl.h>
#include <commdlg.h>
#include <shellapi.h>
#include <shobjidl.h>
#include <uxtheme.h>
#include <cmath>
#include <set>
#include "layout_options.h"
#include <gdiplus.h>
#include <d2d1.h>
#include <dwrite.h>
constexpr UINT BeginInput = WM_APP + 3, NextDocument = WM_APP + 4;
constexpr int NumberPreviewValue = 233, ResetDefaults = 235;
// 辅助文字和禁用文字分别使用统一色值，避免系统灰字与正文混淆。
constexpr COLORREF MutedTextColor = RGB(145, 158, 169), DisabledTextColor = RGB(178, 188, 197);
inline std::wstring trim(std::wstring value) {
    const auto first = value.find_first_not_of(L" \t\r\n");
    return first == std::wstring::npos ? L"" : value.substr(first, value.find_last_not_of(L" \t\r\n") - first + 1);
}
struct App {
    ComPtr<ID2D1Factory> drawingFactory;
    ComPtr<ID2D1DCRenderTarget> textTarget;
    ComPtr<IDWriteFactory> textFactory;
    ComPtr<IDWriteTextFormat> bodyText, headingText, titleText, helpText;
    HWND window{}, helpTooltip{};
    HINSTANCE instance{};
    UINT dpi{96};
    HFONT body{}, heading{};
    LONG inputLineHeight{};
    HBRUSH white{}, background{};
    HICON documentIcon{};
    void selectLanguage(ui::Language next);
    void applyLanguage(bool initial);
    HWND createTooltip(HWND owner) const;
    static void setTooltip(HWND tip, HWND owner, int id, const wchar_t* text, bool initial = true);
    void updateModeLabels();
    std::wstring queueHint, outputHint;
    const wchar_t* modeHint{};
    void showBatchResult();
    void showAbout();

    std::wstring executable, input;
    DocumentSession session;
    // 续处理时两个输入框展示当前副本，另存设置留给下次处理原件使用。
    std::wstring customDirectory, forwardSuffix{L"_MathType"}, reverseSuffix{L"_LaTeX"};
    std::wstring install, mathInstallError;
    WorkerClient worker;
    WorkerState run;
    GuiAcceptance acceptance;
    bool reverseMode{}, progressMarquee{}, closePending{}, wordDetected{}, mathDetected{};
    int exitCode{};
    std::vector<QueuedDocument> documents;
    BatchController batch;
    ULONGLONG batchStarted{}, batchElapsed{}, stageStarted{};
    std::string stageKey;
    EquationSpacing inlineSpacing, displaySpacing;
    struct NumberFormatEditor {
        EquationNumbering values;
        bool chapterNumber{}, sectionNumber{};
        int chapterStyle{}, sectionStyle{}, equationStyle{}, numberEnclosure{};
        std::wstring numberSeparator{L"."};
    };
    static NumberFormatEditor defaultNumberEditor(bool rebuild) {
        NumberFormatEditor editor;
        if (rebuild) {
            editor.values.format = defaultRebuildNumberFormat;
            editor.chapterNumber = true;
            editor.numberSeparator = L"-";
        }
        return editor;
    }
    NumberFormatEditor conversionFormat, rebuildFormat = defaultNumberEditor(true);
    InstantAction instantAction{};
    ExperimentalOptions experimental;
    bool convertOmml{true};
    ConversionMode conversionMode{ConversionMode::Standard};
    int normalScope{}, normalFollowSize{};
    std::wstring normalPointSize, ultraPointSize{L"12"};
    struct SliderMotion {
        float position{}, from{}, target{};
        ULONGLONG started{};
        void advance(HWND child) {
            if (!started)
                return;
            const float time = std::min(static_cast<float>(GetTickCount64() - started) / 180.0f, 1.0f),
                        remaining = 1 - time;
            position = from + (target - from) * (1 - remaining * remaining * remaining);
            if (time >= 1) {
                position = target;
                started = 0;
                KillTimer(child, 92);
            }
        }
        void follow(HWND child, float value) {
            if (started) {
                KillTimer(child, 92);
                started = 0;
            }
            position = target = value;
            InvalidateRect(child, nullptr, FALSE);
        }
        void slideTo(HWND child, float value) {
            if (target == value)
                return;
            // 连续切换从当前画面过渡，遵从系统界面动画设置。
            advance(child);
            from = position;
            target = value;
            BOOL animate = TRUE;
            SystemParametersInfoW(SPI_GETCLIENTAREAANIMATION, 0, &animate, 0);
            if (!animate) {
                follow(child, value);
                return;
            }
            started = GetTickCount64();
            SetTimer(child, 92, 15, nullptr);
            InvalidateRect(child, nullptr, FALSE);
        }
    } modeMotion, keepNumbersMotion{};
    int switchPressX{};
    bool switchDragging{};
    HIMAGELIST queueImages{};
    HWND hotControl{}, pressedControl{};
    int hotHalf{};
    std::wstring interfaceFont{L"Microsoft YaHei UI"};
    struct DetailsView {
        App* app;
        std::wstring summary, raw;
        bool showRaw{};
    };

    // 主窗口控件构建、布局和状态刷新。
    ~App();
    HWND control(int id) const;
    std::wstring& newCopySuffix();
    void set(int id, const std::wstring& value) const;
    std::wstring rebuildPreviewText() const;
    void enable(int id, bool enabled) const;
    void show(int id, bool visible) const;
    bool switchOn(int id) const;
    bool linkReferences() const;
    EquationScope selectedScope() const;
    bool canAddNumbers() const;
    void syncKeepNumbersSwitch();
    void setConversionMode(ConversionMode mode);
    void setConversionMode(ConversionMode mode, bool reverse);
    void animateProgress(bool active);
    void countProgress(size_t current, size_t total);
    int px(int value) const;
    HWND add(int id, const wchar_t* cls, const wchar_t* label, DWORD style = 0, DWORD extended = 0);
    void createFonts();
    void create();
    void updateDirectionControls();
    void setDirection(bool reverse);
    void layout();
    void refresh(bool justFinished = false);
    GuiAcceptanceView acceptanceView() const;

    // 把控件选择转换为任务参数，处理工作进程事件并刷新界面。
    bool cleanupTask();
    void startRebuild();
    void launchInstant(const TaskContext& context);
    void launch(const std::vector<std::wstring>& arguments);
    void updateElapsed();
    void finishBatch();
    void nextDocument();
    void startConversion();
    void beginBatch(std::vector<size_t> order);
    void stop();
    void line(const std::string& value);
    void done(DWORD code);

    // 输入校验、环境提示与用户偏好。
    bool validDelimiter() const;
    void loadSettings();
    void saveSettings();
    bool style(double& points, std::wstring& why) const;
    std::wstring environmentProblem() const;

    // 队列选择、列表展示、文件选择与详情窗口。
    std::vector<size_t> queueTargets() const;
    void redrawCounts();
    void updateRow(size_t index);
    void addInputs(const std::vector<std::wstring>& paths);
    void chooseInput(const std::wstring& path);
    void removeDocument(int index);
    void selectFile();
    void selectDirectory(bool addFolder = false);
    void openDocument(int index);
    std::wstring detailsText(int index) const;
    static INT_PTR CALLBACK detailsProc(HWND dialog, UINT message, WPARAM wparam, LPARAM lparam);
    void showDetails(int index);
    void queueMenu(LPARAM location);

    // 高级选项对话框及编号格式预览。
    static EquationNumbering advancedNumbering(HWND dialog);
    void refreshAdvanced(HWND dialog, bool rebuild) const;
    static void scrollAdvanced(HWND dialog, int bar, int position);
    static void revealAdvancedControl(HWND dialog, HWND child);
    static NumberFormatEditor readNumberEditor(HWND dialog);
    static void writeNumberEditor(HWND dialog, const NumberFormatEditor& editor);
    template <bool rebuild>
    static INT_PTR CALLBACK advancedProc(HWND dialog, UINT message, WPARAM wparam, LPARAM lparam);
    void advancedSettings(bool rebuild);

    // 主窗口和自绘控件的绘制与鼠标反馈。
    RECT inputTextRect(RECT rect) const;
    static LRESULT CALLBACK
    paintInput(HWND child, UINT message, WPARAM wparam, LPARAM lparam, UINT_PTR, DWORD_PTR data);
    void chevron(HDC dc, int x, int y, bool up, COLORREF color) const;
    static LRESULT CALLBACK
    paintQueueHeader(HWND child, UINT message, WPARAM wparam, LPARAM lparam, UINT_PTR, DWORD_PTR data);
    int switchThumbInset() const;
    void drawSwitch(HDC dc, const RECT& rect, HWND child, bool enabled, SliderMotion& motion);
    void drawChoice(HDC dc, const RECT& rect, bool enabled, bool selected, bool checkbox) const;
    void drawIconCaption(HDC dc,
                         const RECT& rect,
                         int id,
                         const std::wstring& caption,
                         IDWriteTextFormat* font,
                         COLORREF text,
                         COLORREF ink,
                         int size) const;
    static LRESULT CALLBACK
    paintControl(HWND child, UINT message, WPARAM wparam, LPARAM lparam, UINT_PTR, DWORD_PTR data);
    void drawText(HDC dc,
                  const RECT& rect,
                  const std::wstring& value,
                  COLORREF color,
                  IDWriteTextFormat* format,
                  bool centered = false,
                  bool multiline = false) const;
    static LRESULT CALLBACK
    paintLabel(HWND child, UINT message, WPARAM wparam, LPARAM lparam, UINT_PTR, DWORD_PTR data);
    void rounded(HDC dc,
                 const RECT& rect,
                 COLORREF fill,
                 COLORREF border,
                 int radius = 8,
                 COLORREF bottom = CLR_INVALID) const;
    void drawItem(const DRAWITEMSTRUCT& draw) const;
    void paint(HDC destination = nullptr);
};
