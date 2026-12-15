// 原生矢量图标。按当前窗口的 DPI 缩放，复用系统 GDI+ 和 DirectWrite。
#include "gui/main_window.h"

namespace {
void actionIcon(HDC dc, int id, float x, float y, float size, COLORREF rgb) {
    using namespace Gdiplus;
    Graphics g(dc);
    g.SetSmoothingMode(SmoothingModeAntiAlias);
    g.SetPixelOffsetMode(PixelOffsetModeHalf);
    g.TranslateTransform(x, y);
    g.ScaleTransform(size / 20.f, size / 20.f);
    const Color ink(255, GetRValue(rgb), GetGValue(rgb), GetBValue(rgb));
    Pen pen(ink, 1.65f);
    pen.SetLineCap(LineCapRound, LineCapRound, DashCapRound);
    pen.SetLineJoin(LineJoinRound);
    auto path = [&](std::initializer_list<PointF> p) { g.DrawLines(&pen, p.begin(), static_cast<int>(p.size())); };
    auto line = [&](float x0, float y0, float x1, float y1) { g.DrawLine(&pen, x0, y0, x1, y1); };
    switch (id) {
    case Advanced:
    case RebuildAdvanced: {
        pen.SetWidth(1.26f);
        SolidBrush paper(Color(255, 255, 255));
        for (int step = 0; step < 2; ++step) {
            const float cy = step ? 13.3f : 6.7f, cx = step ? 13.f : 7.f;
            line(2.f, cy, 18.f, cy);
            g.FillEllipse(&paper, cx - 2.f, cy - 2.f, 4.f, 4.f);
            g.DrawEllipse(&pen, cx - 2.f, cy - 2.f, 4.f, 4.f);
        }
        break;
    }
    case ClearQueue:
        line(2, 5, 18, 5);
        path({{7, 5}, {7, 2}, {13, 2}, {13, 5}});
        path({{4, 5}, {5, 17}, {5.8f, 18}, {14.2f, 18}, {15, 17}, {16, 5}});
        line(8, 8, 8.4f, 15);
        line(12, 8, 11.6f, 15);
        break;
    case FilePath:
        line(10, 1.5f, 10, 12);
        path({{5.5f, 7.5f}, {10, 12}, {14.5f, 7.5f}});
        path({{1.8f, 12.5f}, {1.8f, 16.5f}, {2.9f, 17.6f}, {17.1f, 17.6f}, {18.2f, 16.5f}, {18.2f, 12.5f}});
        break;
    case Choose:
        path(
            {{10, 18.5f}, {4, 18.5f}, {3, 17.5f}, {3, 2.6f}, {4, 1.5f}, {11.5f, 1.5f}, {16.5f, 6.5f}, {16.5f, 10}});
        path({{11.5f, 1.5f}, {11.5f, 6.5f}, {16.5f, 6.5f}});
        line(12, 15, 19, 15);
        line(15.5f, 11.5f, 15.5f, 18.5f);
        break;
    case AddFolder:
        path({{10, 16.8f},
              {2.8f, 16.8f},
              {1.6f, 15.6f},
              {1.6f, 4.3f},
              {2.7f, 3.2f},
              {7.6f, 3.2f},
              {9.8f, 5.8f},
              {16.8f, 5.8f},
              {18.2f, 7.2f},
              {18.2f, 10}});
        line(11.7f, 14.5f, 19, 14.5f);
        line(15.35f, 10.85f, 15.35f, 18.15f);
        break;
    case ResetDefaults:
        path({{2, 3.2f}, {2, 8.3f}, {7.1f, 8.3f}});
        g.DrawArc(&pen, 2.5f, 2.75f, 15.f, 14.5f, 201.f, 306.f);
        break;
    case RebuildNumbers:
    case Start: {
        // 轮廓略收圆，避免三角形和原来的圆角按钮风格冲突。
        GraphicsPath play;
        play.AddLine(4.25f, 3.65f, 4.25f, 16.35f);
        play.AddBezier(4.25f, 16.35f, 4.25f, 17.55f, 5.3f, 17.95f, 6.35f, 17.3f);
        play.AddLine(6.35f, 17.3f, 16.9f, 11.15f);
        play.AddBezier(16.9f, 11.15f, 17.95f, 10.5f, 17.95f, 9.5f, 16.9f, 8.85f);
        play.AddLine(16.9f, 8.85f, 6.35f, 2.7f);
        play.AddBezier(6.35f, 2.7f, 5.3f, 2.05f, 4.25f, 2.45f, 4.25f, 3.65f);
        play.CloseFigure();
        SolidBrush fill(ink);
        g.FillPath(&fill, &play);
        break;
    }
    case IDOK:
        pen.SetWidth(2.15f);
        path({{2.9f, 10.4f}, {7.6f, 15.f}, {17.f, 5.2f}});
        break;
    }
}
} // namespace

// 对齐图标和文字的整体宽度，文档数变化或切换语言时保留完整图标。
void App::drawIconCaption(HDC dc,
                          const RECT& rect,
                          int id,
                          const std::wstring& caption,
                          IDWriteTextFormat* font,
                          COLORREF text,
                          COLORREF ink,
                          int size) const {
    const bool settings = id == Advanced || id == RebuildAdvanced;
    const int side = px(size), gap = px(settings ? 3 : 6);
    if (rect.right - rect.left <= side + gap)
        return;
    int x = rect.left;
    if (id != FilePath) {
        ComPtr<IDWriteTextLayout> layout;
        check(textFactory->CreateTextLayout(caption.data(), static_cast<UINT32>(caption.size()), font, 600.f, 50.f,
                                            &layout),
              "Measure action text");
        DWRITE_TEXT_METRICS metrics{};
        check(layout->GetMetrics(&metrics), "Read action text width");
        const int textWidth = static_cast<int>(std::ceil(metrics.width * dpi / 96.f));
        const int spare = rect.right - rect.left - side - gap - textWidth;
        x += std::max(0, settings ? spare - px(2) : spare / 2);
    }
    const float y = std::round((rect.top + rect.bottom - side) * .5f);
    actionIcon(dc, id, static_cast<float>(x), y, static_cast<float>(side), ink);
    RECT label = rect;
    label.left = x + side + gap;
    drawText(dc, label, caption, text, font);
}

// 所有单选和复选沿用同一套尺寸、描边和选中色。
void App::drawChoice(HDC dc, const RECT& rect, bool enabled, bool selected, bool checkbox) const {
    const COLORREF color = !enabled ? DisabledTextColor : selected ? RGB(11, 145, 147) : RGB(99, 137, 150);
    using namespace Gdiplus;
    Graphics g(dc);
    g.SetSmoothingMode(SmoothingModeAntiAlias);
    g.SetPixelOffsetMode(PixelOffsetModeHalf);
    const float k = static_cast<float>(dpi) / 96.f;
    g.TranslateTransform(static_cast<float>(px(2)), rect.bottom * 0.5f - 6.f * k);
    g.ScaleTransform(k, k);
    const Color ink(255, GetRValue(color), GetGValue(color), GetBValue(color));
    Pen ring(ink, 1.05f);
    SolidBrush fill(ink);
    if (checkbox) {
        GraphicsPath box;
        box.AddArc(0.f, 0.f, 4.f, 4.f, 180.f, 90.f);
        box.AddArc(8.f, 0.f, 4.f, 4.f, 270.f, 90.f);
        box.AddArc(8.f, 8.f, 4.f, 4.f, 0.f, 90.f);
        box.AddArc(0.f, 8.f, 4.f, 4.f, 90.f, 90.f);
        box.CloseFigure();
        if (selected) {
            g.FillPath(&fill, &box);
            Pen mark(Color(255, 255, 255), 1.45f);
            mark.SetLineCap(LineCapRound, LineCapRound, DashCapRound);
            mark.SetLineJoin(LineJoinRound);
            const PointF tick[] = {{2.6f, 6.1f}, {5.f, 8.5f}, {9.5f, 3.7f}};
            g.DrawLines(&mark, tick, 3);
        }
        g.DrawPath(&ring, &box);
    } else {
        g.DrawEllipse(&ring, 0.f, 0.f, 12.f, 12.f);
        if (selected)
            g.FillEllipse(&fill, 3.2f, 3.2f, 5.6f, 5.6f);
    }
}
