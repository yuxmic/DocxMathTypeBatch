// 输入校验、环境提示与用户偏好。
#include "gui/main_window.h"

bool App::validDelimiter() const {
    return (SendMessageW(control(Bracket), BM_GETCHECK, 0, 0) == BST_CHECKED) !=
           (SendMessageW(control(Dollar), BM_GETCHECK, 0, 0) == BST_CHECKED);
}

static bool validPointSize(const std::wstring& size, double& points) {
    wchar_t* end{};
    points = wcstod(size.c_str(), &end);
    return !size.empty() && end == size.c_str() + size.size() && std::isfinite(points) && points >= 1 &&
           points <= 256 && std::abs(points * 100 - std::round(points * 100)) <= 0.000001;
}

void App::loadSettings() {
    HKEY key{};
    if (RegOpenKeyExW(HKEY_CURRENT_USER, L"Software\\DocxMathTypeBatch", 0, KEY_QUERY_VALUE, &key) != ERROR_SUCCESS)
        return;
    wchar_t value[128]{};
    DWORD bytes = sizeof(value);
    double points{};
    if (RegGetValueW(key, nullptr, L"PointSize", RRF_RT_REG_SZ, nullptr, value, &bytes) == ERROR_SUCCESS &&
        validPointSize(value, points))
        set(SizeBox, value);
    DWORD language{}, size = sizeof(language);
    if (RegGetValueW(key, nullptr, L"Language", RRF_RT_REG_DWORD, nullptr, &language, &size) == ERROR_SUCCESS &&
        language == 1)
        ui::language = ui::Language::English;
    RegCloseKey(key);
}

void App::saveSettings() {
    if (acceptance.active())
        return;
    const bool temporarySize = conversionMode == ConversionMode::Ultra && !reverseMode && normalFollowSize == 0;
    const auto value = trim(temporarySize ? normalPointSize : windowText(control(SizeBox)));
    double points{};
    if (!validPointSize(value, points))
        return;
    HKEY key{};
    if (RegCreateKeyExW(HKEY_CURRENT_USER, L"Software\\DocxMathTypeBatch", 0, nullptr, 0, KEY_SET_VALUE, nullptr,
                        &key, nullptr) != ERROR_SUCCESS)
        return;
    RegSetValueExW(key, L"PointSize", 0, REG_SZ, reinterpret_cast<const BYTE*>(value.c_str()),
                   static_cast<DWORD>((value.size() + 1) * sizeof(wchar_t)));
    RegCloseKey(key);
}

bool App::style(double& points, std::wstring& why) const {
    if (SendMessageW(control(FollowSize), CB_GETCURSEL, 0, 0) == 0) {
        points = 0;
        return true;
    }
    if (!validPointSize(trim(windowText(control(SizeBox))), points)) {
        why = ui::tr(L"主字号应为 1–256 pt，最多两位小数。", L"Use 1–256 pt with up to two decimal places.");
        return false;
    }
    return true;
}

std::wstring App::environmentProblem() const {
    std::wstring problem = mathDetected ? L"" : problemReason(mathInstallError);
    if (!wordDetected) {
        if (!problem.empty())
            problem += L"\r\n";
        problem +=
            ui::tr(L"未检测到桌面版 Word：未安装或自动化组件未注册，请安装或修复 Word。",
                   L"Desktop Word is unavailable. Install or repair Word to register its automation components.");
    }
    return problem;
}
// 转换与编号共用这一份范围，按钮计数、环境检查和实际执行保持一致。
