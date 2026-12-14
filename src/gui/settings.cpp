// 输入校验、环境提示与用户偏好。
#include "gui/main_window.h"

bool App::validDelimiter() const {
    return (SendMessageW(control(Bracket), BM_GETCHECK, 0, 0) == BST_CHECKED) !=
           (SendMessageW(control(Dollar), BM_GETCHECK, 0, 0) == BST_CHECKED);
}

void App::loadSettings() {
    HKEY key{};
    if (RegOpenKeyExW(HKEY_CURRENT_USER, L"Software\\DocxMathTypeBatch", 0, KEY_QUERY_VALUE, &key) != ERROR_SUCCESS)
        return;
    for (const auto& entry : {std::make_pair(L"PointSize", SizeBox)}) {
        wchar_t value[128]{};
        DWORD type{}, bytes = sizeof(value);
        if (RegQueryValueExW(key, entry.first, nullptr, &type, reinterpret_cast<BYTE*>(value), &bytes) ==
                ERROR_SUCCESS &&
            type == REG_SZ && bytes < sizeof(value))
            set(entry.second, value);
    }
    RegCloseKey(key);
}

void App::saveSettings() {
    if (acceptance.active())
        return;
    std::wstring why;
    double points{};
    if (!style(points, why))
        return;
    HKEY key{};
    if (RegCreateKeyExW(HKEY_CURRENT_USER, L"Software\\DocxMathTypeBatch", 0, nullptr, 0, KEY_SET_VALUE, nullptr,
                        &key, nullptr) != ERROR_SUCCESS)
        return;
    for (const auto& entry : {std::make_pair(L"PointSize", SizeBox)}) {
        const auto value = trim(windowText(control(entry.second)));
        RegSetValueExW(key, entry.first, 0, REG_SZ, reinterpret_cast<const BYTE*>(value.c_str()),
                       static_cast<DWORD>((value.size() + 1) * sizeof(wchar_t)));
    }
    RegCloseKey(key);
}

bool App::style(double& points, std::wstring& why) const {
    if (SendMessageW(control(FollowSize), CB_GETCURSEL, 0, 0) == 0) {
        points = 0;
        return true;
    }
    const auto size = trim(windowText(control(SizeBox)));
    wchar_t* end{};
    points = wcstod(size.c_str(), &end);
    if (size.empty() || !end || *end || !std::isfinite(points) || points < 1 || points > 256 ||
        std::abs(points * 100 - std::round(points * 100)) > 0.000001) {
        why = L"主字号应为 1–256 pt，最多两位小数。";
        return false;
    }
    return true;
}

std::wstring App::environmentProblem() const {
    std::wstring problem = mathDetected ? L"" : mathInstallError;
    if (!wordDetected) {
        if (!problem.empty())
            problem += L"\r\n";
        problem += L"未检测到桌面版 Word：未安装或自动化组件未注册，请安装或修复 Word。";
    }
    return problem;
}
// 转换与编号共用这一份范围，按钮计数、环境检查和实际执行保持一致。
