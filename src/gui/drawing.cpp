// 主窗口和自绘控件的绘制与鼠标反馈。
#include "gui/main_window.h"

RECT App::inputTextRect(RECT rect) const {
    // 按当前 DPI 的实际字体行高居中，给下划线和字母下伸部留出完整的一行。
    const LONG padding = std::max(0L, (rect.bottom - rect.top - inputLineHeight) / 2);
    InflateRect(&rect, -std::min<LONG>(px(10), (rect.right - rect.left) / 2), -padding);
    return rect;
}

LRESULT CALLBACK App::paintInput(HWND child, UINT message, WPARAM wparam, LPARAM lparam, UINT_PTR, DWORD_PTR data) {
    auto app = reinterpret_cast<App*>(data);
    // 禁用 EDIT 的系统灰字不采用父窗口色值，改用与其他禁用控件一致的绘制。
    if (!IsWindowEnabled(child) && (message == WM_PAINT || message == WM_PRINTCLIENT)) {
        PAINTSTRUCT painting{};
        HDC dc = message == WM_PAINT ? BeginPaint(child, &painting) : reinterpret_cast<HDC>(wparam);
        RECT rect{};
        GetClientRect(child, &rect);
        FillRect(dc, &rect, app->white);
        app->drawText(dc, rect, windowText(child), DisabledTextColor, app->bodyText.Get());
        if (message == WM_PAINT)
            EndPaint(child, &painting);
        return 0;
    }
    if (message == WM_ENABLE) {
        const auto result = DefSubclassProc(child, message, wparam, lparam);
        RedrawWindow(child, nullptr, nullptr, RDW_INVALIDATE | RDW_FRAME | RDW_UPDATENOW);
        return result;
    }
    if (message == WM_NCCALCSIZE) {
        auto rect =
            wparam ? &reinterpret_cast<NCCALCSIZE_PARAMS*>(lparam)->rgrc[0] : reinterpret_cast<RECT*>(lparam);
        *rect = app->inputTextRect(*rect);
        return 0;
    }
    if (message == WM_NCPAINT) {
        HDC dc = GetWindowDC(child);
        RECT rect{};
        GetWindowRect(child, &rect);
        OffsetRect(&rect, -rect.left, -rect.top);
        const auto text = app->inputTextRect(rect);
        ExcludeClipRect(dc, text.left, text.top, text.right, text.bottom);
        FillRect(dc, &rect, app->white);
        // 字号输入与箭头共用一个外轮廓，接缝处不画第二条边框。
        if (GetDlgCtrlID(child) == SizeBox)
            rect.right += app->px(6);
        app->rounded(dc, rect, RGB(255, 255, 255), GetFocus() == child ? RGB(13, 128, 131) : RGB(207, 216, 224), 6);
        ReleaseDC(child, dc);
        return 0;
    }
    if (message == WM_SETFOCUS || message == WM_KILLFOCUS) {
        const auto result = DefSubclassProc(child, message, wparam, lparam);
        RedrawWindow(child, nullptr, nullptr, RDW_INVALIDATE | RDW_FRAME);
        if (GetDlgCtrlID(child) == SizeBox)
            InvalidateRect(app->control(SizeSpin), nullptr, FALSE);
        return result;
    }
    return DefSubclassProc(child, message, wparam, lparam);
}

void App::chevron(HDC dc, int x, int y, bool up, COLORREF color) const {
    Gdiplus::Graphics graphics(dc);
    graphics.SetSmoothingMode(Gdiplus::SmoothingModeAntiAlias);
    Gdiplus::Pen pen(Gdiplus::Color(255, GetRValue(color), GetGValue(color), GetBValue(color)),
                     static_cast<float>(px(1)));
    pen.SetStartCap(Gdiplus::LineCapRound);
    pen.SetEndCap(Gdiplus::LineCapRound);
    const float step = static_cast<float>(px(3)), cx = static_cast<float>(x), cy = static_cast<float>(y),
                sign = up ? -1.0f : 1.0f;
    graphics.DrawLine(&pen, cx - step, cy - sign * step / 2, cx, cy + sign * step / 2);
    graphics.DrawLine(&pen, cx, cy + sign * step / 2, cx + step, cy - sign * step / 2);
}

LRESULT CALLBACK
App::paintQueueHeader(HWND child, UINT message, WPARAM wparam, LPARAM lparam, UINT_PTR, DWORD_PTR data) {
    auto app = reinterpret_cast<App*>(data);
    if (message == HDM_LAYOUT) {
        const auto result = DefSubclassProc(child, message, wparam, lparam);
        auto layout = reinterpret_cast<HDLAYOUT*>(lparam);
        layout->prc->top += app->px(34) - layout->pwpos->cy;
        layout->pwpos->cy = app->px(34);
        return result;
    }
    if (message == WM_ERASEBKGND)
        return 1;
    if (message == WM_PAINT || message == WM_PRINTCLIENT) {
        PAINTSTRUCT painting{};
        HDC target = message == WM_PAINT ? BeginPaint(child, &painting) : reinterpret_cast<HDC>(wparam);
        RECT rect{};
        GetClientRect(child, &rect);
        HDC dc = CreateCompatibleDC(target);
        HBITMAP bitmap = CreateCompatibleBitmap(target, std::max(rect.right, 1L), std::max(rect.bottom, 1L));
        auto old = SelectObject(dc, bitmap);
        FillRect(dc, &rect, app->white);
        app->rounded(dc, rect, RGB(244, 247, 249), RGB(244, 247, 249), 6);
        for (int column = 0; column < Header_GetItemCount(child); ++column) {
            RECT label{};
            Header_GetItemRect(child, column, &label);
            wchar_t text[40]{};
            HDITEMW item{};
            item.mask = HDI_TEXT | HDI_FORMAT;
            item.pszText = text;
            item.cchTextMax = 40;
            Header_GetItem(child, column, &item);
            const bool centered = (item.fmt & HDF_JUSTIFYMASK) == HDF_CENTER;
            if (!centered) {
                label.left += app->px(10);
                label.right -= app->px(4);
            }
            app->drawText(dc, label, text, RGB(104, 120, 133), app->bodyText.Get(), centered);
        }
        BitBlt(target, 0, 0, rect.right, rect.bottom, dc, 0, 0, SRCCOPY);
        SelectObject(dc, old);
        DeleteObject(bitmap);
        DeleteDC(dc);
        if (message == WM_PAINT)
            EndPaint(child, &painting);
        return 0;
    }
    return DefSubclassProc(child, message, wparam, lparam);
}

int App::switchThumbInset() const {
    return px(1) + px(9);
}

void App::drawSwitch(HDC dc, const RECT& rect, HWND child, bool enabled, SliderMotion& motion) {
    motion.advance(child);
    const int radius = px(9), inset = switchThumbInset(), width = rect.right - rect.left, cy = rect.bottom / 2;
    if (width <= 2 * inset || rect.bottom < 2 * radius)
        return;
    const int cx = inset + static_cast<int>(std::lround((width - 2 * inset) * motion.position));
    const int margin = inset - radius;
    RECT rail{margin, cy - px(8), width - margin, cy + px(8)};
    rounded(dc, rail, enabled ? RGB(225, 231, 235) : RGB(237, 241, 243),
            enabled ? RGB(156, 171, 180) : RGB(219, 226, 230), 8);
    if (motion.position > 0) {
        RECT fill = rail;
        fill.right = cx + radius;
        const auto teal = !enabled                                         ? RGB(183, 201, 204)
                          : pressedControl == child || hotControl == child ? RGB(13, 128, 131)
                                                                           : RGB(19, 155, 158);
        rounded(dc, fill, teal, teal, 8);
    }
    const int dot = px(2);
    for (int stop : {inset, width - inset}) {
        RECT mark{stop - dot, cy - dot, stop + dot, cy + dot};
        const auto color = !enabled ? DisabledTextColor : stop <= cx ? RGB(166, 223, 221) : RGB(111, 131, 143);
        rounded(dc, mark, color, color, 2);
    }
    {
        Gdiplus::Graphics graphics(dc);
        graphics.SetSmoothingMode(Gdiplus::SmoothingModeAntiAlias);
        Gdiplus::RectF thumb(static_cast<float>(cx - radius), static_cast<float>(cy - radius), 2.f * radius,
                             2.f * radius);
        Gdiplus::SolidBrush shadow(Gdiplus::Color(38, 41, 67, 72)),
            surface(enabled ? Gdiplus::Color(255, 255, 255, 255) : Gdiplus::Color(255, 247, 249, 250));
        Gdiplus::Pen edge(Gdiplus::Color(enabled ? 100 : 55, 111, 132, 140), 1.f);
        graphics.FillEllipse(&shadow, thumb.X, thumb.Y + px(1), thumb.Width, thumb.Height);
        graphics.FillEllipse(&surface, thumb);
        graphics.DrawEllipse(&edge, thumb);
    }
    if (GetFocus() == child && !(SendMessageW(child, WM_QUERYUISTATE, 0, 0) & UISF_HIDEFOCUS))
        rounded(dc, rect, CLR_INVALID, RGB(8, 84, 90), 13);
}

LRESULT CALLBACK
App::paintControl(HWND child, UINT message, WPARAM wparam, LPARAM lparam, UINT_PTR, DWORD_PTR data) {
    auto app = reinterpret_cast<App*>(data);
    const int id = GetDlgCtrlID(child);
    const bool toggle = id == KeepRightNumbers;
    const bool dropdown = id == ModeBox || id == FollowSize || id == AddNumbers ||
                          (GetParent(child) != app->window && (id == 201 || id == 202 || (id >= 224 && id <= 227)));
    const bool framedChoice = id == Bracket || id == Dollar || id == RebuildOnly || id == SmartNumbering;
    const bool choice =
        id == FastConversion || framedChoice || id == OriginalDirectory || id == CustomDirectory ||
        id == LinkTextReferences || toggle ||
        (GetParent(child) != app->window && ((id >= 220 && id <= 223) || (id >= 241 && id <= 244) || id == 246));
    if (toggle) {
        if (message == TBM_SETPOS) {
            const auto result = DefSubclassProc(child, message, wparam, lparam);
            app->syncKeepNumbersSwitch();
            return result;
        }
        if (message == WM_GETDLGCODE && wparam == VK_SPACE)
            return DefSubclassProc(child, message, wparam, lparam) | DLGC_WANTMESSAGE;
        if (message == WM_CAPTURECHANGED) {
            app->switchDragging = false;
            app->syncKeepNumbersSwitch();
        }
        if (IsWindowEnabled(child)) {
            const int x = static_cast<short>(LOWORD(lparam));
            if (message == WM_LBUTTONDOWN || message == WM_LBUTTONDBLCLK) {
                SetFocus(child);
                SetCapture(child);
                app->pressedControl = child;
                app->switchPressX = x;
                app->switchDragging = false;
                InvalidateRect(child, nullptr, FALSE);
                return 0;
            }
            if (GetCapture() == child && (message == WM_MOUSEMOVE || message == WM_LBUTTONUP)) {
                RECT bounds{};
                GetClientRect(child, &bounds);
                app->switchDragging |=
                    std::abs(x - app->switchPressX) >= GetSystemMetricsForDpi(SM_CXDRAG, app->dpi);
                if (message == WM_LBUTTONUP) {
                    const POINT point{x, static_cast<short>(HIWORD(lparam))};
                    if (app->switchDragging || PtInRect(&bounds, point)) {
                        const bool on = app->switchDragging ? x >= bounds.right / 2 : !app->switchOn(id);
                        SendMessageW(child, TBM_SETPOS, TRUE, on);
                    }
                    ReleaseCapture();
                } else if (app->switchDragging) {
                    // 拖动只移动滑块，松手时才提交最终的开关状态。
                    const int inset = app->switchThumbInset();
                    const float position = static_cast<float>(x - inset) / std::max(1L, bounds.right - 2 * inset);
                    app->keepNumbersMotion.follow(child, std::clamp(position, 0.f, 1.f));
                }
                return 0;
            }
            if (message == WM_KEYDOWN && wparam == VK_SPACE) {
                if (!(lparam & (1L << 30)))
                    SendMessageW(child, TBM_SETPOS, TRUE, !app->switchOn(id));
                return 0;
            }
        }
    }
    if (id == FastConversion && IsWindowEnabled(child)) {
        // 三等分点击与拖动直接选择档位；系统 Trackbar 继续处理键盘和可访问操作。
        if (message == WM_LBUTTONDOWN || (message == WM_MOUSEMOVE && GetCapture() == child)) {
            RECT bounds{};
            GetClientRect(child, &bounds);
            const int x = static_cast<short>(LOWORD(lparam));
            if (message == WM_LBUTTONDOWN) {
                SetFocus(child);
                SetCapture(child);
            }
            app->setConversionMode(
                static_cast<ConversionMode>(std::clamp(x * 3 / std::max(1L, bounds.right), 0L, 2L)));
            return 0;
        }
        if (message == WM_LBUTTONUP && GetCapture() == child) {
            ReleaseCapture();
            return 0;
        }
    }
    if (id == QueueList && message == WM_DROPFILES)
        return SendMessageW(app->window, message, wparam, lparam);
    if (dropdown && message == WM_NCCALCSIZE)
        return 0;
    if ((dropdown || id == SizeSpin) && message == WM_NCPAINT)
        return 0;
    if (message == WM_MOUSEMOVE) {
        RECT rect{};
        GetClientRect(child, &rect);
        const int half = HIWORD(lparam) < rect.bottom / 2 ? 0 : 1;
        if (app->hotControl != child || app->hotHalf != half) {
            app->hotControl = child;
            app->hotHalf = half;
            InvalidateRect(child, nullptr, FALSE);
        }
        // 开发预览固定合成鼠标状态，避免隐藏窗口的实际指针位置清除截图状态。
        if (app->acceptance.mode == L"preview" && !dropdown && id != SizeSpin && id != FastHelp &&
            id != NumberModeHelp)
            return 0;
        TRACKMOUSEEVENT track{sizeof(track), TME_LEAVE, child, 0};
        TrackMouseEvent(&track);
    }
    if (message == WM_MOUSELEAVE) {
        if (app->hotControl == child)
            app->hotControl = nullptr;
        InvalidateRect(child, nullptr, FALSE);
    }
    if (message == WM_LBUTTONDOWN) {
        app->pressedControl = child;
        InvalidateRect(child, nullptr, FALSE);
    }
    if (message == WM_LBUTTONUP || message == WM_CAPTURECHANGED) {
        if (app->pressedControl == child)
            app->pressedControl = nullptr;
        InvalidateRect(child, nullptr, FALSE);
    }
    // 箭头的绘制和点击共用右侧 36 px 区域，不沿用原生旧按钮的窄命中范围。
    if (dropdown && IsWindowEnabled(child) && (message == WM_LBUTTONDOWN || message == WM_LBUTTONUP)) {
        RECT rect{};
        GetClientRect(child, &rect);
        if (static_cast<short>(LOWORD(lparam)) >= rect.right - app->px(36)) {
            if (message == WM_LBUTTONDOWN) {
                SetFocus(child);
                SendMessageW(child, CB_SHOWDROPDOWN, !SendMessageW(child, CB_GETDROPPEDSTATE, 0, 0), 0);
            }
            return 0;
        }
    }
    if (id == Progress && message == PBM_SETMARQUEE) {
        const auto result = DefSubclassProc(child, message, wparam, lparam);
        if (wparam)
            SetTimer(child, 91, 40, nullptr);
        else
            KillTimer(child, 91);
        InvalidateRect(child, nullptr, FALSE);
        return result;
    }
    if (id == Progress && message == WM_TIMER && wparam == 91) {
        InvalidateRect(child, nullptr, FALSE);
        return 0;
    }
    if ((id == FastConversion || toggle) && message == WM_TIMER && wparam == 92) {
        (id == FastConversion ? app->modeMotion : app->keepNumbersMotion).advance(child);
        InvalidateRect(child, nullptr, FALSE);
        return 0;
    }
    if ((dropdown || id == SizeSpin || id == Progress || choice) && message == WM_ERASEBKGND)
        return 1;
    if ((dropdown || id == SizeSpin || id == Progress || choice) &&
        (message == WM_PAINT || message == WM_PRINTCLIENT)) {
        PAINTSTRUCT painting{};
        HDC target = message == WM_PAINT ? BeginPaint(child, &painting) : reinterpret_cast<HDC>(wparam);
        RECT rect{};
        GetClientRect(child, &rect);
        HDC dc = CreateCompatibleDC(target);
        HBITMAP bitmap = CreateCompatibleBitmap(target, std::max(rect.right, 1L), std::max(rect.bottom, 1L));
        auto old = SelectObject(dc, bitmap);
        FillRect(dc, &rect, app->white);
        const bool enabled = IsWindowEnabled(child) != FALSE;
        if (id == Progress) {
            app->rounded(dc, rect, RGB(230, 235, 239), RGB(230, 235, 239), 3);
            RECT value = rect;
            if (app->progressMarquee) {
                const int length = std::max(static_cast<int>(rect.right) / 4, app->px(24));
                const auto tick = GetTickCount64() % 1600;
                value.left = static_cast<LONG>((rect.right + length) * tick / 1600) - length;
                value.right = value.left + length;
            } else {
                PBRANGE range{};
                SendMessageW(child, PBM_GETRANGE, FALSE, reinterpret_cast<LPARAM>(&range));
                const auto position = SendMessageW(child, PBM_GETPOS, 0, 0);
                value.right = range.iHigh > range.iLow ? MulDiv(rect.right, static_cast<int>(position) - range.iLow,
                                                                range.iHigh - range.iLow)
                                                       : 0;
            }
            if (value.right > value.left)
                app->rounded(dc, value, RGB(19, 155, 158), RGB(19, 155, 158), 3);
        } else if (dropdown) {
            const bool focus = GetFocus() == child || GetParent(GetFocus()) == child;
            app->rounded(dc, rect, RGB(255, 255, 255),
                         focus                                 ? RGB(13, 128, 131)
                         : app->hotControl == child && enabled ? RGB(153, 184, 188)
                                                               : RGB(207, 216, 224),
                         6);
            RECT label = rect;
            label.left += app->px(10);
            label.right -= app->px(36);
            app->drawText(dc, label, windowText(child), enabled ? RGB(48, 65, 79) : DisabledTextColor,
                          app->bodyText.Get());
            app->chevron(dc, rect.right - app->px(18), rect.bottom / 2, false,
                         enabled ? RGB(67, 85, 98) : DisabledTextColor);
        } else if (id == FastConversion) {
            // 三段标签始终可见；滑块表示当前档位，焦点独立显示。
            app->modeMotion.advance(child);
            app->rounded(dc, rect, RGB(241, 245, 247), RGB(213, 222, 228), 7);
            const int inset = app->px(3);
            const float segment = static_cast<float>(rect.right - 2 * inset) / 3.0f;
            RECT thumb{inset + static_cast<LONG>(segment * app->modeMotion.position), inset, 0,
                       rect.bottom - inset};
            thumb.right = thumb.left + static_cast<LONG>(segment);
            app->rounded(dc, thumb, enabled ? RGB(255, 255, 255) : RGB(232, 238, 242),
                         enabled ? RGB(150, 196, 199) : RGB(213, 222, 228), 5);
            for (int mode = 0; mode < 3; ++mode) {
                RECT label{static_cast<LONG>(rect.right * mode / 3), 0,
                           static_cast<LONG>(rect.right * (mode + 1) / 3), rect.bottom};
                const auto color = !enabled                                        ? DisabledTextColor
                                   : mode == static_cast<int>(app->conversionMode) ? RGB(8, 116, 122)
                                                                                   : MutedTextColor;
                app->drawText(dc, label, conversionModeLabel(static_cast<ConversionMode>(mode)), color,
                              app->bodyText.Get(), true);
            }
            if (GetFocus() == child && !(SendMessageW(child, WM_QUERYUISTATE, 0, 0) & UISF_HIDEFOCUS)) {
                RECT focus = rect;
                InflateRect(&focus, -app->px(1), -app->px(1));
                app->rounded(dc, focus, CLR_INVALID, RGB(8, 84, 90), 6);
            }
        } else if (toggle) {
            app->drawSwitch(dc, rect, child, enabled, app->keepNumbersMotion);
        } else if (choice) {
            const bool selected = SendMessageW(child, BM_GETCHECK, 0, 0) == BST_CHECKED;
            const bool checkbox = (GetWindowLongPtrW(child, GWL_STYLE) & BS_TYPEMASK) == BS_AUTOCHECKBOX;
            if (framedChoice)
                app->rounded(dc, rect, selected && enabled ? RGB(239, 249, 249) : RGB(255, 255, 255),
                             selected && enabled ? RGB(151, 196, 200) : RGB(207, 216, 224), 6);
            const auto color = enabled ? RGB(13, 128, 131) : DisabledTextColor;
            const int offset = framedChoice ? 10 : 2;
            {
                Gdiplus::Graphics graphics(dc);
                graphics.SetSmoothingMode(Gdiplus::SmoothingModeAntiAlias);
                Gdiplus::Pen ring(Gdiplus::Color(255, GetRValue(color), GetGValue(color), GetBValue(color)),
                                  static_cast<float>(app->px(1)));
                const auto x = static_cast<float>(app->px(offset)),
                           y = static_cast<float>(rect.bottom / 2 - app->px(6)),
                           size = static_cast<float>(app->px(12));
                if (checkbox) {
                    graphics.DrawRectangle(&ring, x, y, size, size);
                    if (selected) {
                        graphics.DrawLine(&ring, x + app->px(2), y + app->px(6), x + app->px(5), y + app->px(9));
                        graphics.DrawLine(&ring, x + app->px(5), y + app->px(9), x + app->px(10), y + app->px(3));
                    }
                } else {
                    graphics.DrawEllipse(&ring, x, y, size, size);
                    if (selected) {
                        Gdiplus::SolidBrush dot(
                            Gdiplus::Color(255, GetRValue(color), GetGValue(color), GetBValue(color)));
                        const auto inset = static_cast<float>(app->px(3));
                        graphics.FillEllipse(&dot, x + inset, y + inset, size - 2 * inset, size - 2 * inset);
                    }
                }
            }
            RECT text = rect;
            text.left += app->px(offset + 20);
            app->drawText(dc, text, windowText(child), enabled ? RGB(48, 65, 79) : DisabledTextColor,
                          app->bodyText.Get());
            if (GetFocus() == child) {
                RECT focus = rect;
                InflateRect(&focus, -app->px(3), -app->px(3));
                if (!framedChoice)
                    focus.left = app->px(19);
                app->rounded(dc, focus, CLR_INVALID, RGB(13, 128, 131), 4);
            }
        } else {
            RECT frame = rect;
            frame.left -= app->px(6);
            app->rounded(dc, frame, RGB(250, 252, 253),
                         GetFocus() == app->control(SizeBox) ? RGB(13, 128, 131) : RGB(207, 216, 224), 6);
            if (enabled && (app->hotControl == child || app->pressedControl == child)) {
                RECT hot = rect;
                hot.left += app->px(3);
                hot.right -= app->px(3);
                if (app->hotHalf == 0)
                    hot.bottom = rect.bottom / 2;
                else
                    hot.top = rect.bottom / 2;
                InflateRect(&hot, 0, -app->px(2));
                const auto fill = app->pressedControl == child ? RGB(211, 231, 233) : RGB(231, 243, 244);
                app->rounded(dc, hot, fill, fill, 3);
            }
            app->chevron(dc, rect.right / 2, rect.bottom / 4, true, enabled ? RGB(67, 85, 98) : DisabledTextColor);
            app->chevron(dc, rect.right / 2, rect.bottom * 3 / 4, false,
                         enabled ? RGB(67, 85, 98) : DisabledTextColor);
        }
        BitBlt(target, 0, 0, rect.right, rect.bottom, dc, 0, 0, SRCCOPY);
        SelectObject(dc, old);
        DeleteObject(bitmap);
        DeleteDC(dc);
        if (message == WM_PAINT)
            EndPaint(child, &painting);
        return 0;
    }
    const auto result = DefSubclassProc(child, message, wparam, lparam);
    // 系统控件更新焦点提示后重画滑块外观。
    if ((id == FastConversion || toggle) &&
        (message == WM_UPDATEUISTATE || message == WM_SETFOCUS || message == WM_KILLFOCUS)) {
        RedrawWindow(child, nullptr, nullptr, RDW_INVALIDATE | RDW_UPDATENOW);
        return result;
    }
    if (message == WM_ENABLE || message == WM_SETFOCUS || message == WM_KILLFOCUS || message == CB_SETEDITSEL ||
        (choice && message == BM_SETCHECK) ||
        (id == Progress && (message == PBM_SETPOS || message == PBM_SETRANGE32)))
        InvalidateRect(child, nullptr, FALSE);
    if ((message == WM_SETFOCUS || message == WM_KILLFOCUS) && GetParent(child) == app->control(ModeBox))
        InvalidateRect(app->control(ModeBox), nullptr, FALSE);
    return result;
}

void App::drawText(HDC dc,
                   const RECT& rect,
                   const std::wstring& value,
                   COLORREF color,
                   IDWriteTextFormat* format,
                   bool centered,
                   bool multiline) const {
    check(textTarget->BindDC(dc, &rect), "Bind native text context");
    textTarget->SetDpi(static_cast<float>(dpi), static_cast<float>(dpi));
    format->SetTextAlignment(centered ? DWRITE_TEXT_ALIGNMENT_CENTER : DWRITE_TEXT_ALIGNMENT_LEADING);
    format->SetParagraphAlignment(multiline ? DWRITE_PARAGRAPH_ALIGNMENT_NEAR : DWRITE_PARAGRAPH_ALIGNMENT_CENTER);
    format->SetWordWrapping(multiline ? DWRITE_WORD_WRAPPING_WRAP : DWRITE_WORD_WRAPPING_NO_WRAP);
    ComPtr<ID2D1SolidColorBrush> brush;
    check(
        textTarget->CreateSolidColorBrush(
            D2D1::ColorF(GetRValue(color) / 255.0f, GetGValue(color) / 255.0f, GetBValue(color) / 255.0f), &brush),
        "Create native text brush");
    const float scale = static_cast<float>(dpi) / 96;
    const auto box = D2D1::RectF(0, 0, (rect.right - rect.left) / scale, (rect.bottom - rect.top) / scale);
    textTarget->BeginDraw();
    textTarget->DrawTextW(value.c_str(), static_cast<UINT32>(value.size()), format, box, brush.Get(),
                          D2D1_DRAW_TEXT_OPTIONS_CLIP);
    check(textTarget->EndDraw(), "Draw native interface text");
}

LRESULT CALLBACK App::paintLabel(HWND child, UINT message, WPARAM wparam, LPARAM lparam, UINT_PTR, DWORD_PTR data) {
    auto app = reinterpret_cast<App*>(data);
    // STATIC 在更新文字时会直接用 GDI 绘制；立即覆盖为统一字体和垂直居中的完整帧。
    if (message == WM_SETTEXT || message == WM_ENABLE) {
        const auto result = DefSubclassProc(child, message, wparam, lparam);
        RedrawWindow(child, nullptr, nullptr, RDW_INVALIDATE | RDW_UPDATENOW);
        return result;
    }
    if (message == WM_ERASEBKGND)
        return 1;
    if (message == WM_PAINT || message == WM_PRINTCLIENT) {
        PAINTSTRUCT painting{};
        HDC dc = message == WM_PAINT ? BeginPaint(child, &painting) : reinterpret_cast<HDC>(wparam);
        RECT rect{};
        GetClientRect(child, &rect);
        // 状态计数经常更新，先画完整文字帧再贴回控件，避免露出清空后的背景。
        HDC buffer = CreateCompatibleDC(dc);
        HBITMAP bitmap = CreateCompatibleBitmap(dc, std::max(rect.right, 1L), std::max(rect.bottom, 1L));
        auto oldBitmap = SelectObject(buffer, bitmap);
        const int id = GetDlgCtrlID(child);
        const bool outer = id == Title || id == Status || id == Elapsed || id == Environment;
        FillRect(buffer, &rect, outer ? app->background : app->white);
        const bool muted =
            id == StyleNote || id == OutputNote || id == Existing || id == Elapsed || id == Environment ||
            id == InlineDelimiterNote ||
            (GetParent(child) != app->window && (id == 208 || id == 212 || id == 236 || id == 248 || id == 249));
        auto format = id == Title ? app->titleText.Get()
                      : (id == FileHeading || id == StyleHeading || id == OutputHeading || id == RebuildHeading ||
                         id == 200 || id == 237 || id == 238 || id == 247)
                          ? app->headingText.Get()
                          : app->bodyText.Get();
        const bool preview = GetParent(child) != app->window && id == 233;
        if (preview) {
            app->rounded(buffer, rect, RGB(239, 249, 249), RGB(151, 196, 200), 6);
            rect.left += app->px(12);
            rect.right -= app->px(12);
        }
        app->drawText(buffer, rect, windowText(child),
                      !IsWindowEnabled(child) ? DisabledTextColor
                      : preview               ? RGB(9, 126, 132)
                      : muted                 ? MutedTextColor
                                              : RGB(31, 43, 55),
                      format, false, id == Detail || id == StyleNote);
        if (preview)
            GetClientRect(child, &rect);
        BitBlt(dc, 0, 0, rect.right, rect.bottom, buffer, 0, 0, SRCCOPY);
        SelectObject(buffer, oldBitmap);
        DeleteObject(bitmap);
        DeleteDC(buffer);
        if (message == WM_PAINT)
            EndPaint(child, &painting);
        return 0;
    }
    return DefSubclassProc(child, message, wparam, lparam);
}
// 抗锯齿圆角统一用于卡片和按钮；不引入额外界面框架。

void App::rounded(HDC dc, const RECT& rect, COLORREF fill, COLORREF border, int radius, COLORREF bottom) const {
    Gdiplus::Graphics graphics(dc);
    graphics.SetSmoothingMode(Gdiplus::SmoothingModeAntiAlias);
    const float x = static_cast<float>(rect.left) + 0.5f, y = static_cast<float>(rect.top) + 0.5f;
    const float w = static_cast<float>(rect.right - rect.left) - 1,
                h = static_cast<float>(rect.bottom - rect.top) - 1,
                r = std::min(static_cast<float>(px(radius) * 2), std::min(w, h));
    Gdiplus::GraphicsPath path;
    path.AddArc(x, y, r, r, 180, 90);
    path.AddArc(x + w - r, y, r, r, 270, 90);
    path.AddArc(x + w - r, y + h - r, r, r, 0, 90);
    path.AddArc(x, y + h - r, r, r, 90, 90);
    path.CloseFigure();
    const auto color = [](COLORREF c) { return Gdiplus::Color(255, GetRValue(c), GetGValue(c), GetBValue(c)); };
    Gdiplus::LinearGradientBrush brush(Gdiplus::PointF(x, y), Gdiplus::PointF(x, y + h), color(fill),
                                       color(bottom == CLR_INVALID ? fill : bottom));
    Gdiplus::Pen pen(Gdiplus::Color(255, GetRValue(border), GetGValue(border), GetBValue(border)), 1);
    if (fill != CLR_INVALID)
        graphics.FillPath(&brush, &path);
    graphics.DrawPath(&pen, &path);
}

void App::drawItem(const DRAWITEMSTRUCT& draw) const {
    if (draw.CtlType == ODT_COMBOBOX) {
        // 系统会在焦点/选择变化时直接重画选中项；统一接管，避免蓝底覆盖圆角外观。
        const bool closed = (draw.itemState & ODS_COMBOBOXEDIT) != 0,
                   enabled = IsWindowEnabled(draw.hwndItem) != FALSE;
        const auto fill =
            CreateSolidBrush(!closed && (draw.itemState & ODS_SELECTED) ? RGB(231, 243, 244) : RGB(255, 255, 255));
        FillRect(draw.hDC, &draw.rcItem, fill);
        DeleteObject(fill);
        if (draw.itemID != static_cast<UINT>(-1)) {
            const auto length = SendMessageW(draw.hwndItem, CB_GETLBTEXTLEN, draw.itemID, 0);
            std::wstring value(static_cast<size_t>(length) + 1, L'\0');
            SendMessageW(draw.hwndItem, CB_GETLBTEXT, draw.itemID, reinterpret_cast<LPARAM>(value.data()));
            value.resize(static_cast<size_t>(length));
            RECT label = draw.rcItem;
            if (closed) {
                RECT client{};
                GetClientRect(draw.hwndItem, &client);
                label.left = px(10);
                label.right = client.right - px(36);
            } else {
                label.left += px(10);
                label.right -= px(10);
            }
            drawText(draw.hDC, label, value, enabled ? RGB(48, 65, 79) : DisabledTextColor, bodyText.Get());
        }
        return;
    }
    const int id = static_cast<int>(draw.CtlID);
    const bool enabled = IsWindowEnabled(draw.hwndItem) != 0;
    if (id == FastHelp || id == NumberModeHelp) {
        RECT icon = draw.rcItem;
        FillRect(draw.hDC, &icon, white);
        InflateRect(&icon, -px(2), -px(2));
        const bool focused = (draw.itemState & ODS_FOCUS) && !(draw.itemState & ODS_NOFOCUSRECT),
                   active = hotControl == draw.hwndItem || focused;
        const auto ink = active ? RGB(13, 128, 131) : RGB(104, 120, 133);
        rounded(draw.hDC, icon, active ? RGB(239, 249, 249) : RGB(255, 255, 255), ink, 6);
        drawText(draw.hDC, draw.rcItem, L"?", ink, helpText.Get(), true);
        return;
    }
    const bool mainAction = id == RebuildNumbers || id == Start;
    const bool mode = id == Forward || id == Reverse,
               selected = (id == Forward && !reverseMode) || (id == Reverse && reverseMode),
               primary = mainAction || (id == IDOK && GetParent(draw.hwndItem) != window);
    const bool pressed = (draw.itemState & ODS_SELECTED) != 0, hot = hotControl == draw.hwndItem && enabled;
    RECT r = draw.rcItem;
    HDC dc = CreateCompatibleDC(draw.hDC);
    HBITMAP bitmap = CreateCompatibleBitmap(draw.hDC, r.right, r.bottom);
    auto old = SelectObject(dc, bitmap);
    FillRect(dc, &r, (mode || mainAction || id == Stop) ? background : white);
    COLORREF top, bottom, border, textColor;
    if (!enabled) {
        top = bottom = RGB(234, 239, 242);
        border = RGB(222, 229, 234);
        textColor = DisabledTextColor;
    } else if (primary) {
        top = pressed ? RGB(10, 113, 118) : hot ? RGB(24, 169, 174) : RGB(20, 157, 162);
        bottom = pressed ? RGB(8, 102, 108) : hot ? RGB(10, 139, 145) : RGB(8, 126, 133);
        border = pressed ? RGB(8, 102, 108) : RGB(14, 144, 149);
        textColor = RGB(255, 255, 255);
    } else {
        top = pressed ? RGB(225, 239, 241) : hot ? RGB(244, 251, 251) : RGB(255, 255, 255);
        bottom = pressed ? RGB(225, 239, 241) : hot ? RGB(235, 246, 247) : RGB(246, 248, 250);
        border = hot ? RGB(153, 190, 194) : RGB(207, 216, 224);
        textColor = selected ? RGB(9, 126, 132) : RGB(48, 65, 79);
    }
    if (mode) {
        top = selected ? RGB(255, 255, 255) : hot ? RGB(227, 235, 239) : RGB(237, 242, 245);
        bottom = top;
        border = selected ? RGB(213, 223, 229) : top;
        if (!enabled)
            textColor = DisabledTextColor;
        rounded(dc, r, top, border, 6, bottom);
    } else {
        if (enabled && !pressed) {
            RECT shadow = r;
            shadow.top += px(2);
            rounded(dc, shadow, primary ? RGB(217, 234, 236) : RGB(230, 235, 239),
                    primary ? RGB(217, 234, 236) : RGB(230, 235, 239), 7);
        }
        r.bottom -= px(2);
        rounded(dc, r, top, border, 7, bottom);
    }
    drawText(dc, r, windowText(draw.hwndItem), textColor, primary ? headingText.Get() : bodyText.Get(), true);
    if (draw.itemState & ODS_FOCUS) {
        RECT focus = r;
        InflateRect(&focus, -px(3), -px(3));
        rounded(dc, focus, CLR_INVALID, primary ? RGB(210, 246, 246) : RGB(13, 128, 131), 4);
    }
    BitBlt(draw.hDC, 0, 0, draw.rcItem.right, draw.rcItem.bottom, dc, 0, 0, SRCCOPY);
    SelectObject(dc, old);
    DeleteObject(bitmap);
    DeleteDC(dc);
}

void App::paint(HDC destination) {
    acceptance.painted(destination);
    PAINTSTRUCT painting{};
    HDC target = destination ? destination : BeginPaint(window, &painting);
    RECT client{};
    GetClientRect(window, &client);
    HDC dc = CreateCompatibleDC(target);
    HBITMAP bitmap = CreateCompatibleBitmap(target, std::max(client.right, 1L), std::max(client.bottom, 1L));
    auto oldBitmap = SelectObject(dc, bitmap);
    FillRect(dc, &client, background);
    const int width = MulDiv(client.right, 96, static_cast<int>(dpi)),
              height = MulDiv(client.bottom, 96, static_cast<int>(dpi)), middle = width * 56 / 100;
    auto card = [&](int x, int y, int w, int h) {
        RECT rect{px(x), px(y), px(x + w), px(y + h)};
        rounded(dc, rect, RGB(255, 255, 255), RGB(221, 228, 233), 9);
    };
    card(16, 76, middle - 24, height - 156);
    card(middle + 8, 76, width - middle - 24, reverseMode ? 338 : height - 156);
    RECT toggle{px(width - 318), px(13), px(width - 14), px(51)};
    rounded(dc, toggle, RGB(237, 242, 245), RGB(222, 229, 235), 7);
    auto line = [&](int x, int y, int x2, int y2) {
        HPEN pen = CreatePen(PS_SOLID, 1, RGB(224, 231, 236));
        auto old = SelectObject(dc, pen);
        MoveToEx(dc, px(x), px(y), nullptr);
        LineTo(dc, px(x2), px(y2));
        SelectObject(dc, old);
        DeleteObject(pen);
    };
    line(0, 62, width, 62);
    line(middle + 24, 268, width - 32, 268);
    if (!reverseMode)
        line(middle + 24, 405, width - 32, 405);
    line(32, height - 126, middle - 24, height - 126);
    line(0, height - 72, width, height - 72);
    HPEN dashed = CreatePen(PS_DASH, 1, RGB(141, 194, 201));
    auto oldPen = SelectObject(dc, dashed);
    auto oldBrush = SelectObject(dc, GetStockObject(NULL_BRUSH));
    RoundRect(dc, px(32), px(124), px(middle - 24), px(180), px(10), px(10));
    SelectObject(dc, oldPen);
    SelectObject(dc, oldBrush);
    DeleteObject(dashed);
    BitBlt(target, 0, 0, client.right, client.bottom, dc, 0, 0, SRCCOPY);
    SelectObject(dc, oldBitmap);
    DeleteObject(bitmap);
    DeleteDC(dc);
    if (!destination)
        EndPaint(window, &painting);
}
