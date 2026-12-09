using NewLife.Imaging.Fonts;
using NewLife.Imaging.Rendering;

namespace NewLife.Office.Rendering.Imaging;

/// <summary>渲染字体提供器</summary>
/// <remarks>
/// 纯托管渲染引擎只识别字体文件，不查询系统字体族名。本类按约定目录扫描 TrueType 字体并缓存，
/// 按码点回退时由 <see cref="RenderFontCollection"/> 保证中文等字符覆盖；
/// 扫描顺序：应用程序目录下的 <c>fonts</c>/<c>Fonts</c> → 系统字体目录。
/// 扫描不到任何字体时由调用方降级为内置位图字形（<see cref="RenderBitmapFallback"/>）。
/// </remarks>
internal static class RenderingFontProvider
{
    private static readonly Object _lock = new();
    private static readonly List<TrueTypeFont> _fonts = [];
    private static readonly Dictionary<String, TrueTypeFont?> _byName = new(StringComparer.OrdinalIgnoreCase);
    private static Boolean _scanned;

    /// <summary>是否扫描到可用的 TrueType 字体</summary>
    public static Boolean HasFonts
    {
        get
        {
            EnsureScanned();
            lock (_lock) return _fonts.Count > 0;
        }
    }

    /// <summary>按字体族名查找 TrueType 字体，未找到返回 null</summary>
    /// <param name="familyName">字体族名（忽略大小写，兼容 "Helvetica-Bold" 这类带样式后缀的名称）</param>
    /// <returns>字体实例或 null</returns>
    public static TrueTypeFont? FindFont(String? familyName)
    {
        if (familyName == null) return null;

        EnsureScanned();
        lock (_lock)
        {
            if (_byName.TryGetValue(familyName, out var cached)) return cached;

            var font = MatchByName(familyName);
            _byName[familyName] = font;
            return font;
        }
    }

    /// <summary>取得可绘制指定文本的字体集合，首个字体为默认字体</summary>
    /// <param name="familyName">首选字体族名，可为 null</param>
    /// <param name="size">字号（像素）</param>
    /// <param name="text">待绘制文本，用于挑选覆盖其字符的字体</param>
    /// <returns>字体集合；无可用字体时返回 null</returns>
    public static RenderFontCollection? GetFonts(String? familyName, Single size, String? text)
    {
        if (size <= 0) return null;

        EnsureScanned();

        var list = new List<RenderFont>();
        var preferred = FindFont(familyName);
        if (preferred != null && !Contains(list, preferred))
        {
            var font = CreateFont(preferred, size);
            if (font != null) list.Add(font);
        }

        List<TrueTypeFont> snapshot;
        lock (_lock) snapshot = [.. _fonts];

        foreach (var item in snapshot)
        {
            if (!item.HasOutlines || Contains(list, item)) continue;
            if (list.Count > 0 && !IsUsable(item, text)) continue;

            var font = CreateFont(item, size);
            if (font != null) list.Add(font);
        }

        return list.Count > 0 ? new RenderFontCollection([.. list]) : null;
    }

    /// <summary>取得指定字号的渲染字体，未找到时返回 null</summary>
    /// <param name="familyName">字体族名，可为 null</param>
    /// <param name="size">字号（像素）</param>
    /// <param name="text">待覆盖的文本，用于优先挑选字形覆盖最全的字体</param>
    /// <returns>渲染字体或 null</returns>
    public static RenderFont? GetFont(String? familyName, Single size, String? text = null)
    {
        if (size <= 0) return null;

        EnsureScanned();

        // 指定族名且完全覆盖文本时直接使用
        if (!familyName.IsNullOrEmpty())
        {
            var specified = CreateFont(FindFont(familyName), size);
            if (specified != null && IsWellCovered(specified.Font, text)) return specified;
        }

        // 按书写系统候选族挑选完整覆盖文本的字体（西文 Arial、中文雅黑/宋体），再退化为全量扫描
        var covering = FindCoveringFont(text, size);
        if (covering != null) return covering;

        if (familyName.IsNullOrEmpty()) return null;

        return CreateFont(FindFont(familyName), size);
    }

    /// <summary>查找完整覆盖指定文本的字体</summary>
    /// <param name="text">待绘制文本</param>
    /// <param name="size">字号（像素）</param>
    /// <returns>覆盖全部字符的渲染字体，未找到返回 null</returns>
    public static RenderFont? FindCoveringFont(String? text, Single size)
    {
        if (String.IsNullOrEmpty(text) || size <= 0) return null;

        EnsureScanned();

        // 根据文本的书写系统给出候选字体族优先级，例如西文优先 Arial，中文优先雅黑/宋体
        var candidates = GetPreferredFamilies(text!);

        foreach (var family in candidates)
        {
            var ttf = FindFont(family);
            if (ttf == null) continue;

            var font = CreateFont(ttf, size);
            if (font != null && IsWellCovered(ttf, text)) return font;
        }

        List<TrueTypeFont> snapshot;
        lock (_lock) snapshot = [.. _fonts];

        // 全量扫描：优先完整覆盖；候选族字体不可用时退化为覆盖数最多的字体
        TrueTypeFont? best = null;
        var bestScore = -1;
        foreach (var item in snapshot)
        {
            if (!item.HasOutlines) continue;

            var covered = IsWellCovered(item, text);
            var score = covered ? 1000 + text!.Length : 0;
            if (!covered) score = CoverageScore(item, text!);
            if (score <= bestScore) continue;

            bestScore = score;
            best = item;
        }

        if (best == null) return null;

        return CreateFont(best, size);
    }

    /// <summary>统计字体对文本的字符覆盖数量</summary>
    private static Int32 CoverageScore(TrueTypeFont font, String text)
    {
        var score = 0;
        foreach (var ch in text)
        {
            if (ch is '\r' or '\n' or '\t' or ' ') continue;
            if (font.GetGlyphIndex(ch) > 0) score++;
        }

        return score;
    }

    private static String[] GetPreferredFamilies(String text)
    {
        var hasCjk = false;
        var hasLatin = false;
        foreach (var ch in text!)
        {
            if (ch < 128) hasLatin = true;
            else if (ch is >= '\u4e00' and <= '\u9fff' or >= '\u3000' and <= '\u303f' or >= '\uff00' and <= '\uffef') hasCjk = true;
        }

        if (hasCjk && !hasLatin) return ["Microsoft YaHei", "SimSun", "SimHei", "Noto Sans CJK SC", "Source Han Sans SC", "WenQuanYi Micro Hei"];
        if (hasLatin && !hasCjk) return ["Arial", "Helvetica", "Liberation Sans", "DejaVu Sans", "Verdana", "Segoe UI"];
        if (hasCjk) return ["Microsoft YaHei", "SimSun", "Arial", "Noto Sans CJK SC", "DejaVu Sans"];

        return ["Arial", "Helvetica", "Liberation Sans", "DejaVu Sans"];
    }

    /// <summary>判断字体是否完整覆盖文本（空格、制表符不参与判断）</summary>
    private static Boolean IsWellCovered(TrueTypeFont font, String? text)
    {
        if (String.IsNullOrEmpty(text)) return true;

        foreach (var ch in text!)
        {
            if (ch is '\r' or '\n' or '\t' or ' ') continue;
            if (font.GetGlyphIndex(ch) <= 0) return false;
        }

        return true;
    }

    private static RenderFont? CreateFont(TrueTypeFont? font, Single size)
    {
        if (font == null || !font.HasOutlines) return null;

        try
        {
            return new RenderFont(font, size);
        }
        catch (NotSupportedException)
        {
            return null;
        }
    }

    private static Boolean Contains(List<RenderFont> list, TrueTypeFont font)
    {
        foreach (var item in list)
            if (ReferenceEquals(item.Font, font)) return true;

        return false;
    }

    private static Boolean IsUsable(TrueTypeFont font, String? text)
    {
        if (text == null) return true;

        foreach (var ch in text!)
        {
            if (ch is '\r' or '\n' or '\t' or ' ') continue;
            if (font.GetGlyphIndex(ch) > 0) return true;
        }

        return false;
    }

    private static TrueTypeFont? MatchByName(String familyName)
    {
        foreach (var font in _fonts)
        {
            if (font.HasOutlines && String.Equals(font.FamilyName, familyName, StringComparison.OrdinalIgnoreCase)) return font;
        }

        // 族名可能带样式后缀（如 "Helvetica-Bold"），去掉后重试
        var index = familyName.LastIndexOf('-');
        if (index > 0)
        {
            var shortName = familyName[..index];
            foreach (var font in _fonts)
            {
                if (font.HasOutlines && String.Equals(font.FamilyName, shortName, StringComparison.OrdinalIgnoreCase)) return font;
            }
        }

        return null;
    }

    private static void EnsureScanned()
    {
        if (_scanned) return;

        lock (_lock)
        {
            if (_scanned) return;
            _scanned = true;

            foreach (var dir in EnumerateFontDirectories())
            {
                try
                {
                    if (!Directory.Exists(dir)) continue;

                    foreach (var file in Directory.GetFiles(dir, "*.ttf"))
                    {
                        try
                        {
                            var font = TrueTypeFont.LoadFromFile(file);
                            if (font.HasOutlines) _fonts.Add(font);
                        }
                        catch
                        {
                            // 单个字体损坏不影响其它字体扫描
                        }
                    }
                }
                catch
                {
                    // 目录不可访问时跳过
                }
            }
        }
    }

    private static List<String> EnumerateFontDirectories()
    {
        var dirs = new List<String>();

        try
        {
            var baseDir = AppContext.BaseDirectory;
            if (!baseDir.IsNullOrEmpty())
            {
                dirs.Add(Path.Combine(baseDir, "fonts"));
                dirs.Add(Path.Combine(baseDir, "Fonts"));
            }
        }
        catch
        {
            // AppContext 不可用时忽略
        }

        var windir = Environment.GetEnvironmentVariable("WINDIR");
        if (!windir.IsNullOrEmpty()) dirs.Add(Path.Combine(windir, "Fonts"));

        dirs.Add("/usr/share/fonts");
        dirs.Add("/System/Library/Fonts");
        dirs.Add("/Library/Fonts");

        return dirs;
    }
}
