using NewLife.Imaging.Fonts;
using NewLife.Imaging.Rendering;

namespace NewLife.Office.Rendering.Imaging;

/// <summary>渲染字体提供器</summary>
/// <remarks>
/// 直接复用 <see cref="NewLife.Imaging.Rendering.FontProvider"/>：扫描应用程序目录下的 <c>fonts</c>/<c>Fonts</c>
/// 与系统字体目录，并按文本的书写系统与字符覆盖度挑选字体族；本类只是全局单例入口。
/// 扫描不到任何字体时由调用方降级为内置位图字形（<see cref="RenderBitmapFallback"/>）。
/// </remarks>
internal static class RenderingFontProvider
{
    private static readonly Lazy<FontProvider> _provider = new(FontProvider.CreateDefault);

    /// <summary>是否扫描到可用的 TrueType 字体</summary>
    public static Boolean HasFonts => _provider.Value.HasFonts;

    /// <summary>按字体族名查找 TrueType 字体，未找到返回 null</summary>
    /// <param name="familyName">字体族名（忽略大小写，兼容 "Helvetica-Bold" 这类带样式后缀的名称）</param>
    /// <returns>字体实例或 null</returns>
    public static TrueTypeFont? FindFont(String? familyName) => _provider.Value.FindFont(familyName);

    /// <summary>取得可绘制指定文本的字体集合，首个字体为默认字体</summary>
    /// <param name="familyName">首选字体族名，可为 null</param>
    /// <param name="size">字号（像素）</param>
    /// <param name="text">待绘制文本，用于挑选覆盖其字符的字体</param>
    /// <returns>字体集合；无可用字体时返回 null</returns>
    public static RenderFontCollection? GetFonts(String? familyName, Single size, String? text) => _provider.Value.GetFonts(familyName, size, text);

    /// <summary>取得指定字号的渲染字体，未找到时返回 null</summary>
    /// <param name="familyName">字体族名，可为 null</param>
    /// <param name="size">字号（像素）</param>
    /// <param name="text">待覆盖的文本，用于优先挑选字形覆盖最全的字体</param>
    /// <returns>渲染字体或 null</returns>
    public static RenderFont? GetFont(String? familyName, Single size, String? text = null) => _provider.Value.GetFont(familyName, size, text);

    /// <summary>查找完整覆盖指定文本的字体</summary>
    /// <param name="text">待绘制文本</param>
    /// <param name="size">字号（像素）</param>
    /// <returns>覆盖全部字符的渲染字体，未找到返回 null</returns>
    public static RenderFont? FindCoveringFont(String? text, Single size) => _provider.Value.FindCoveringFont(text, size);
}
