using NewLife.Imaging;
using NewLife.Imaging.Drawing;
using NewLife.Imaging.Rendering;

namespace NewLife.Office.Rendering.Imaging;

/// <summary>文字渲染器</summary>
/// <remarks>
/// 将文字渲染为 PNG 图片，支持多行、自动换行、字体指定。基于 NewLife.Imaging 纯托管字形栅格化，无原生依赖。
/// 字体来自扫描到的 TrueType 字体文件，未找到时降级为内置位图字形。
/// </remarks>
public static class TextRenderer
{
    /// <summary>将文字渲染为 PNG 图片</summary>
    /// <param name="text">要渲染的文字</param>
    /// <param name="fontFamily">字体族名，null 使用扫描到的首个 TrueType 字体</param>
    /// <param name="fontSize">字号（默认 16）</param>
    /// <param name="width">图片宽度（像素，默认 800）</param>
    /// <param name="foreColor">文字颜色，默认黑色</param>
    /// <param name="backColor">背景颜色，null 为透明</param>
    /// <param name="padding">内边距（像素，默认 20）</param>
    /// <returns>PNG 格式图片字节</returns>
    public static Byte[] Render(String text, String? fontFamily = null, Single fontSize = 16,
        Int32 width = 800, ImageColor? foreColor = null, ImageColor? backColor = null, Int32 padding = 20)
    {
        if (text == null) throw new ArgumentNullException(nameof(text));

        const Single lineSpacing = 4f;
        var color = foreColor ?? ImageColor.Black;
        var contentWidth = Math.Max(1, width - padding * 2);
        var paint = new RenderPaint { Color = color };

        Single contentHeight;
        RenderTextLayout? layout = null;
        var fonts = RenderingFontProvider.GetFonts(fontFamily, fontSize, text);
        if (fonts != null)
        {
            var lineHeight = fonts.DefaultFont.LineHeight + lineSpacing;
            layout = RenderTextLayout.Create(text, fonts, contentWidth, RenderTextAlignment.Left, lineHeight);
            contentHeight = layout.Height;
        }
        else
        {
            // 无 TrueType 字体时按字符宽度粗略换行，交给位图字形绘制
            var lineHeight = RenderBitmapFallback.LineHeight(fontSize) + lineSpacing;
            var perLine = Math.Max(1, (Int32)(contentWidth / Math.Max(1, RenderBitmapFallback.MeasureText("M", fontSize))));
            var lines = WrapByLength(text, perLine);
            contentHeight = lines.Count * lineHeight;
        }

        var totalHeight = Math.Max(1, (Int32)Math.Ceiling(contentHeight + padding * 2 + 10));
        var frame = new ImageFrame(width, totalHeight, PixelFormat.Rgba32);
        var canvas = new RenderCanvas(frame);
        if (backColor != null) canvas.Clear(backColor.Value);

        if (layout != null)
        {
            canvas.DrawTextLayout(layout, padding, padding, paint);
        }
        else
        {
            var lineHeight = RenderBitmapFallback.LineHeight(fontSize) + lineSpacing;
            var perLine = Math.Max(1, (Int32)(contentWidth / Math.Max(1, RenderBitmapFallback.MeasureText("M", fontSize))));
            var lines = WrapByLength(text, perLine);
            var y = (Single)padding;
            foreach (var line in lines)
            {
                RenderBitmapFallback.DrawText(canvas, line, padding, y, fontSize, color);
                y += lineHeight;
            }
        }

        return OfficeImage.Encode(frame, ImageFormat.Png);
    }

    #region 辅助
    private static List<String> WrapByLength(String text, Int32 perLine)
    {
        var lines = new List<String>();
        foreach (var paragraph in text.Replace("\r\n", "\n").Split('\n'))
        {
            if (paragraph.Length == 0)
            {
                lines.Add(String.Empty);
                continue;
            }

            for (var i = 0; i < paragraph.Length; i += perLine)
                lines.Add(paragraph.Substring(i, Math.Min(perLine, paragraph.Length - i)));
        }

        if (lines.Count == 0) lines.Add(String.Empty);

        return lines;
    }
    #endregion
}
