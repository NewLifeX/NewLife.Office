using NewLife.Imaging.Fonts;
using NewLife.Imaging.Rendering;
using NewLife.Office.Rendering.Imaging;

namespace NewLife.Office.Rendering.Pdf;

/// <summary>PDF 字体到渲染字体的映射器</summary>
/// <remarks>
/// 纯托管渲染引擎不查询系统字体族名，映射策略调整为：
///   1. 嵌入字体（TrueType 轮廓）优先
///   2. 按 BaseFont 名称在扫描到的字体文件中匹配族名
///   3. 回退到首个可用 TrueType 字体，最终回退到内置位图字形
/// </remarks>
internal sealed class PdfFontMapper
{
    private readonly Dictionary<String, RenderFont> _cache = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<String, Byte[]> _embedded = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>为页面预置嵌入字体字节（来自 PDF 字体字典）</summary>
    /// <param name="fontKey">PDF 字体名（如 "F1"）</param>
    /// <param name="fontData">嵌入字体字节</param>
    public void SetEmbeddedFont(String fontKey, Byte[]? fontData)
    {
        if (String.IsNullOrEmpty(fontKey)) return;

        if (fontData != null && fontData.Length > 0)
            _embedded[fontKey] = fontData;
    }

    /// <summary>获取或创建指定 PDF 字体对应的渲染字体</summary>
    /// <param name="pdfFontName">PDF 字体名（如 "F1" 或 "Helvetica"）</param>
    /// <param name="baseFontName">BaseFont 名称（来自 PDF 字体字典）</param>
    /// <param name="size">字号（像素）</param>
    /// <param name="text">待绘制文本，用于挑选字形覆盖最全的字体</param>
    /// <returns>渲染字体，不会返回 null</returns>
    public RenderFont GetFont(String pdfFontName, String? baseFontName, Single size, String? text = null)
    {
        var key = $"{pdfFontName}|{baseFontName}|{size}";
        if (text == null && _cache.TryGetValue(key, out var cached)) return cached;

        RenderFont? font = null;

        // 1. 嵌入字体优先
        if (_embedded.TryGetValue(pdfFontName, out var fontData) && fontData.Length > 0)
            font = TryLoadEmbedded(fontData, size);

        // 2. 优先挑选完整覆盖待绘制文本的字体，避免命中只含符号的字体文件
        font = RenderingFontProvider.FindCoveringFont(text, size);

        // 3. 按 BaseFont 名称匹配已扫描字体
        font ??= RenderingFontProvider.GetFont(baseFontName, size, text);

        // 4. 任意可用字体
        font ??= RenderingFontProvider.GetFont(null, size);

        if (font == null) throw new InvalidOperationException(Localization.Translate("No usable font is available for rendering."));

        var result = font;
        if (text == null) _cache[key] = result;
        return result;
    }

    private static RenderFont? TryLoadEmbedded(Byte[] fontData, Single size)
    {
        try
        {
            var ttf = TrueTypeFont.Load(fontData);
            return ttf.HasOutlines ? new RenderFont(ttf, size) : null;
        }
        catch
        {
            return null;
        }
    }

    /// <summary>判断是否为 CJK 字体名</summary>
    public static Boolean IsCjkFont(String? baseFontName)
    {
        if (baseFontName.IsNullOrEmpty()) return false;

        var upper = baseFontName!.ToUpperInvariant();
        return upper.Contains("CJK") || upper.Contains("SONG") ||
               upper.Contains("HEI") || upper.Contains("MING") ||
               upper.Contains("GOTHIC") || upper.Contains("MINCHO") ||
               upper.Contains("STSONG") || upper.Contains("KAITI") ||
               upper.Contains("FANGSONG") || upper.Contains("MS ") ||
               upper.Contains("KOZUKA") || upper.Contains("ADOBE") && upper.Contains("STD");
    }
}
