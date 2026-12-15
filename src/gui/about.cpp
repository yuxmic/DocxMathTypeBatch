// “关于”使用已嵌入的作者头像和程序版本。只有用户点击链接时才启动浏览器。
#include "gui/main_window.h"
#include "app_version.h"
#include <shlwapi.h>

namespace {
constexpr wchar_t projectUrl[] = L"https://github.com/yuxmic/DocxMathTypeBatch";
enum AboutControl { Portrait = 410, Product, Version, Repository };

struct AboutView {
    App& app;
    Gdiplus::Bitmap& avatar;
};

void drawAvatar(const DRAWITEMSTRUCT& item, Gdiplus::Bitmap& image) {
    // 缩略图以原始比例显示，用抗锯齿圆形边缘适配不同 DPI。
    const auto& r = item.rcItem;
    const auto size = static_cast<float>(r.right - r.left);
    Gdiplus::Graphics graphics(item.hDC);
    graphics.Clear(Gdiplus::Color(255, 255, 255));
    graphics.SetSmoothingMode(Gdiplus::SmoothingModeAntiAlias);
    graphics.SetInterpolationMode(Gdiplus::InterpolationModeHighQualityBicubic);
    Gdiplus::TextureBrush brush(&image, Gdiplus::WrapModeTileFlipXY);
    brush.ScaleTransform(size / image.GetWidth(), size / image.GetHeight());
    graphics.FillEllipse(&brush, 0.f, 0.f, size, size);
}

INT_PTR CALLBACK aboutProc(HWND dialog, UINT message, WPARAM wparam, LPARAM lparam) {
    auto view = reinterpret_cast<AboutView*>(GetWindowLongPtrW(dialog, DWLP_USER));
    if (message == WM_INITDIALOG) {
        view = reinterpret_cast<AboutView*>(lparam);
        SetWindowLongPtrW(dialog, DWLP_USER, lparam);
        auto& app = view->app;
        SetWindowTextW(dialog, ui::tr(L"关于 DocxMathTypeBatch", L"About DocxMathTypeBatch"));
        RECT frame{0, 0, app.px(376), app.px(192)}, owner{};
        AdjustWindowRectExForDpi(&frame, WS_POPUP | WS_CAPTION | WS_SYSMENU | DS_MODALFRAME, FALSE,
                                 WS_EX_DLGMODALFRAME, app.dpi);
        GetWindowRect(app.window, &owner);
        SetWindowPos(dialog, nullptr, (owner.left + owner.right - frame.right + frame.left) / 2,
                     (owner.top + owner.bottom - frame.bottom + frame.top) / 2, frame.right - frame.left,
                     frame.bottom - frame.top, SWP_NOZORDER);
        auto add = [&](int id, const wchar_t* cls, const wchar_t* text, DWORD style, int x, int y, int w, int h) {
            HWND child = CreateWindowExW(0, cls, text, WS_CHILD | WS_VISIBLE | style, app.px(x), app.px(y),
                                         app.px(w), app.px(h), dialog,
                                         reinterpret_cast<HMENU>(static_cast<INT_PTR>(id)), app.instance, nullptr);
            SendMessageW(child, WM_SETFONT, reinterpret_cast<WPARAM>(app.body), TRUE);
            return child;
        };
        add(Portrait, L"STATIC", L"@yuxmic", SS_OWNERDRAW, 24, 22, 64, 64);
        add(Product, L"STATIC", L"DocxMathTypeBatch", SS_OWNERDRAW, 106, 22, 248, 32);
        const auto version = ui::tr(L"版本 ", L"Version ") + fromUtf8(DMTB_VERSION) + L"   ·   @yuxmic";
        add(Version, L"STATIC", version.c_str(), SS_OWNERDRAW, 106, 56, 248, 24);
        const auto link = std::wstring(L"<a href=\"") + projectUrl + L"\">" + projectUrl + L"</a>";
        add(Repository, WC_LINK, link.c_str(), WS_TABSTOP, 24, 103, 332, 24);
        auto close = add(IDOK, L"BUTTON", ui::tr(L"关闭", L"Close"), BS_OWNERDRAW | WS_TABSTOP, 264, 145, 88, 32);
        SetWindowSubclass(close, App::paintControl, 1, reinterpret_cast<DWORD_PTR>(&app));
        SetFocus(close);
        return FALSE;
    }
    if (!view)
        return FALSE;
    auto& app = view->app;
    if (message == WM_ERASEBKGND) {
        RECT area{};
        GetClientRect(dialog, &area);
        FillRect(reinterpret_cast<HDC>(wparam), &area, app.white);
        area.top = app.px(132);
        FillRect(reinterpret_cast<HDC>(wparam), &area, app.background);
        return TRUE;
    }
    if (message == WM_CTLCOLORSTATIC) {
        SetBkColor(reinterpret_cast<HDC>(wparam), RGB(255, 255, 255));
        return reinterpret_cast<INT_PTR>(app.white);
    }
    if (message == WM_DRAWITEM) {
        const auto& item = *reinterpret_cast<DRAWITEMSTRUCT*>(lparam);
        if (item.CtlID == Portrait)
            drawAvatar(item, view->avatar);
        else if (item.CtlID == Product || item.CtlID == Version) {
            FillRect(item.hDC, &item.rcItem, app.white);
            const bool product = item.CtlID == Product;
            app.drawText(item.hDC, item.rcItem, windowText(item.hwndItem),
                         product ? RGB(31, 43, 55) : RGB(79, 99, 115),
                         product ? app.titleText.Get() : app.bodyText.Get());
        } else
            app.drawItem(item);
        return TRUE;
    }
    if (message == WM_NOTIFY) {
        const auto& header = *reinterpret_cast<NMHDR*>(lparam);
        if (header.idFrom == Repository && (header.code == NM_CLICK || header.code == NM_RETURN)) {
            if (reinterpret_cast<INT_PTR>(
                    ShellExecuteW(dialog, L"open", projectUrl, nullptr, nullptr, SW_SHOWNORMAL)) <= 32)
                MessageBoxW(dialog,
                            ui::tr(L"无法打开项目主页，请检查默认浏览器设置。",
                                   L"Cannot open the project page. Check your default browser."),
                            L"DocxMathTypeBatch", MB_ICONWARNING | MB_OK);
            return TRUE;
        }
    }
    if (message == WM_CLOSE || (message == WM_COMMAND && (LOWORD(wparam) == IDOK || LOWORD(wparam) == IDCANCEL))) {
        EndDialog(dialog, 0);
        return TRUE;
    }
    return FALSE;
}
} // namespace

void App::showAbout() {
    // 资源随 EXE 发布，图像流仅在对话框打开期间存在。
    const auto resource = FindResourceW(instance, L"AUTHOR_AVATAR", RT_RCDATA);
    require(resource != nullptr, "Find author avatar");
    const auto bytes = static_cast<const BYTE*>(LockResource(LoadResource(instance, resource)));
    require(bytes != nullptr, "Read author avatar");
    ComPtr<IStream> stream;
    stream.Attach(SHCreateMemStream(bytes, SizeofResource(instance, resource)));
    require(stream.Get() != nullptr, "Open author avatar");
    Gdiplus::Bitmap avatar(stream.Get());
    require(avatar.GetLastStatus() == Gdiplus::Ok, "Decode author avatar");
    AboutView view{*this, avatar};
    struct {
        DLGTEMPLATE dialog;
        WORD menu{}, windowClass{}, title{};
    } layout{};
    layout.dialog.style = WS_POPUP | WS_CAPTION | WS_SYSMENU | DS_MODALFRAME;
    require(DialogBoxIndirectParamW(instance, &layout.dialog, window, aboutProc, reinterpret_cast<LPARAM>(&view)) !=
                -1,
            "Open About dialog");
}
