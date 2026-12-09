using NewLife.Imaging.Drawing;
using NewLife.Imaging.Rendering;

namespace NewLife.Office.Rendering.Imaging;

/// <summary>内置位图字形绘制</summary>
/// <remarks>
/// 未扫描到 TrueType 字体时的兜底：用 8×8 ASCII 位图字形逐字绘制，按字号等比放大。
/// 只覆盖 ASCII，中文等字符显示为空白；生产环境应通过部署 <c>fonts</c> 目录提供 TrueType 字体。
/// </remarks>
internal static class RenderBitmapFallback
{
    private const Int32 BaseSize = 8;
    private const Int32 GlyphWidth = 8;
    private const Int32 GlyphHeight = 8;

    /// <summary>测量单行文本宽度（像素）</summary>
    /// <param name="text">文本内容</param>
    /// <param name="fontSize">字号（像素）</param>
    /// <returns>宽度</returns>
    public static Single MeasureText(String text, Single fontSize)
    {
        if (String.IsNullOrEmpty(text) || fontSize <= 0) return 0;

        var scale = ScaleOf(fontSize);

        return text.Length * GlyphWidth * scale;
    }

    /// <summary>计算行高（像素）</summary>
    /// <param name="fontSize">字号（像素）</param>
    /// <returns>行高</returns>
    public static Single LineHeight(Single fontSize) => GlyphHeight * ScaleOf(fontSize);

    /// <summary>在画布上绘制单行文本，起点为左上角</summary>
    /// <param name="canvas">渲染画布</param>
    /// <param name="text">文本内容</param>
    /// <param name="x">左上角 X 坐标</param>
    /// <param name="y">左上角 Y 坐标</param>
    /// <param name="fontSize">字号（像素）</param>
    /// <param name="color">文字颜色</param>
    public static void DrawText(RenderCanvas canvas, String text, Single x, Single y, Single fontSize, ImageColor color)
    {
        if (canvas == null || String.IsNullOrEmpty(text) || fontSize <= 0) return;

        var scale = ScaleOf(fontSize);
        var paint = new RenderPaint { Color = color, AntiAlias = false };
        var penX = x;

        foreach (var ch in text)
        {
            var glyph = BitmapFont.GetGlyph(ch);
            if (glyph != null && glyph.Length >= GlyphWidth * GlyphHeight)
            {
                for (var gy = 0; gy < GlyphHeight; gy++)
                {
                    for (var gx = 0; gx < GlyphWidth; gx++)
                    {
                        if (glyph[gy * GlyphWidth + gx] == 0) continue;

                        canvas.FillRect(penX + gx * scale, y + gy * scale, scale, scale, paint);
                    }
                }
            }

            penX += GlyphWidth * scale;
        }
    }

    private static Int32 ScaleOf(Single fontSize) => Math.Max(1, (Int32)Math.Round(fontSize / BaseSize));
}
