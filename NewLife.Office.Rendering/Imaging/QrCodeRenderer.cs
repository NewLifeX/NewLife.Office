using System.IO.Compression;
using NewLife.Imaging;
using NewLife.Imaging.Drawing;
using NewLife.Imaging.Rendering;
using NewLife.Office.Pdf;

namespace NewLife.Office.Rendering.Imaging;

/// <summary>二维码渲染器</summary>
/// <remarks>
/// 基于 NewLife.Office 内置的 QR 码生成引擎（纯 C#），
/// 使用 NewLife.Imaging 纯托管渲染引擎提供更灵活的尺寸控制和格式输出。
/// </remarks>
public static class QrCodeRenderer
{
    /// <summary>生成 QR 码 PNG 图片</summary>
    /// <param name="content">要编码的内容（URL 或短文本）</param>
    /// <param name="moduleSize">每模块像素数（默认 4，推荐 2-8）</param>
    /// <returns>PNG 格式图片字节</returns>
    public static Byte[] Render(String content, Int32 moduleSize = 4)
    {
        // 直接复用内置 QR 码生成器（已输出 PNG）
        return PdfQRCode.Generate(content, moduleSize);
    }

    /// <summary>生成 QR 码图片（指定格式）</summary>
    /// <param name="content">要编码的内容</param>
    /// <param name="size">输出图片边长（像素），null 则自动计算</param>
    /// <param name="format">输出格式</param>
    /// <param name="foreColor">前景色，默认黑色</param>
    /// <param name="backColor">背景色，默认白色</param>
    /// <returns>图片字节</returns>
    public static Byte[] RenderStyled(String content, Int32? size = null,
        ImageFormat format = ImageFormat.Png, ImageColor? foreColor = null, ImageColor? backColor = null)
    {
        if (content == null) throw new ArgumentNullException(nameof(content));

        // 内置引擎生成 1:1 模块加 4 模块静区的标准 PNG，解析后按模块重绘
        var pngBytes = PdfQRCode.Generate(content, 1);
        var bitmap = ReadBitmap(pngBytes);
        var moduleCount = bitmap.Modules;
        var quietZone = bitmap.QuietZone;

        var dstSize = size ?? moduleCount * 4;
        if (dstSize <= 0) dstSize = moduleCount * 4;

        var frame = new ImageFrame(dstSize, dstSize, PixelFormat.Rgba32);
        var canvas = new RenderCanvas(frame);
        canvas.Clear(backColor ?? ImageColor.White);

        var fg = foreColor ?? ImageColor.Black;
        var paint = new RenderPaint { Color = fg, AntiAlias = false };
        var scale = (Single)dstSize / (moduleCount + quietZone * 2);
        var offset = quietZone * scale;

        for (var y = 0; y < moduleCount; y++)
        {
            for (var x = 0; x < moduleCount; x++)
            {
                if (!bitmap.Dark[y, x]) continue;

                canvas.FillRect(offset + x * scale, offset + y * scale, scale + 1, scale + 1, paint);
            }
        }

        return OfficeImage.Encode(frame, format, 100);
    }

    /// <summary>从单通道灰度 PNG 解析模块矩阵</summary>
    private static ModuleBitmap ReadBitmap(Byte[] png)
    {
        var (width, height, pixels) = DecodeGray8(png);
        if (width <= 0 || height <= 0 || width != height) throw new InvalidOperationException(Localization.Translate("Unable to decode the image data."));

        // 静区为纯白；从左上角向内找到第一个暗色像素即为静区边界
        var firstX = -1;
        for (var x = 0; x < width; x++)
        {
            if (pixels[x] < 128) { firstX = x; break; }
        }

        // quiet 参数为每边静区模块数（QR 码为 4），据此推导模块像素数
        const Int32 quietModules = 4;
        var moduleSize = firstX > 0 ? Math.Max(1, firstX / quietModules) : 1;
        var quietZone = firstX < 0 ? 0 : firstX;

        // 模块数 = 总边长减去两侧静区后除以模块像素数
        var modules = (width - quietZone * 2) / moduleSize;
        if (modules <= 0) throw new InvalidOperationException(Localization.Translate("Unable to decode the image data."));

        // 静区可能不是 4 的整数倍，按实际模块数反推几何参数
        var actualQuiet = (width - modules * moduleSize) / 2;

        var dark = new Boolean[modules, modules];
        for (var y = 0; y < modules; y++)
        {
            var row = (actualQuiet + y * moduleSize) * width;
            for (var x = 0; x < modules; x++)
                dark[y, x] = pixels[row + actualQuiet + x * moduleSize] < 128;
        }

        return new ModuleBitmap(modules, actualQuiet, dark);
    }

    /// <summary>解码 PNG 为单通道灰度像素</summary>
    private static (Int32 Width, Int32 Height, Byte[] Pixels) DecodeGray8(Byte[] png)
    {
        var pos = 8;
        var width = 0;
        var height = 0;
        var bitDepth = 8;
        var colorType = 6;
        using var idat = new MemoryStream();
        while (pos + 8 <= png.Length)
        {
            var length = (png[pos] << 24) | (png[pos + 1] << 16) | (png[pos + 2] << 8) | png[pos + 3];
            var type = System.Text.Encoding.ASCII.GetString(png, pos + 4, 4);
            var dataStart = pos + 8;
            if (type == "IHDR")
            {
                width = (png[dataStart] << 24) | (png[dataStart + 1] << 16) | (png[dataStart + 2] << 8) | png[dataStart + 3];
                height = (png[dataStart + 4] << 24) | (png[dataStart + 5] << 16) | (png[dataStart + 6] << 8) | png[dataStart + 7];
                bitDepth = png[dataStart + 8];
                colorType = png[dataStart + 9];
            }
            else if (type == "IDAT")
            {
                idat.Write(png, dataStart, length);
            }
            else if (type == "IEND")
            {
                break;
            }

            pos = dataStart + length + 4;
        }

        var bpp = colorType switch { 0 => 1, 2 => 3, 4 => 2, _ => 4 };
        if (bitDepth != 8 || width <= 0 || height <= 0) throw new InvalidOperationException(Localization.Translate("Unable to decode the image data."));

        idat.Position = 0;
        // 手工跳过 2 字节 zlib 头，再用 Deflate 解压（netstandard2.0/net462 无 ZLibStream）
        idat.ReadByte();
        idat.ReadByte();
        using var zlib = new DeflateStream(idat, CompressionMode.Decompress);
        var rowBytes = width * bpp;
        var raw = new Byte[height * (rowBytes + 1)];
        var read = 0;
        while (read < raw.Length)
        {
            var n = zlib.Read(raw, read, raw.Length - read);
            if (n <= 0) break;
            read += n;
        }
        if (read < raw.Length) throw new InvalidOperationException(Localization.Translate("Unable to decode the image data."));

        var pixels = new Byte[width * height];
        var previous = new Byte[rowBytes];
        var current = new Byte[rowBytes];
        for (var y = 0; y < height; y++)
        {
            var filter = raw[y * (rowBytes + 1)];
            Buffer.BlockCopy(raw, y * (rowBytes + 1) + 1, current, 0, rowBytes);
            Unfilter(filter, current, previous, bpp);

            for (var x = 0; x < width; x++)
                pixels[y * width + x] = current[x * bpp];

            var swap = previous;
            previous = current;
            current = swap;
        }

        return (width, height, pixels);
    }

    private static void Unfilter(Byte filter, Byte[] current, Byte[] previous, Int32 bpp)
    {
        for (var i = 0; i < current.Length; i++)
        {
            var left = i >= bpp ? current[i - bpp] : 0;
            var up = previous[i];
            var upLeft = i >= bpp ? previous[i - bpp] : 0;
            current[i] = filter switch
            {
                1 => (Byte)(current[i] + left),
                2 => (Byte)(current[i] + up),
                3 => (Byte)(current[i] + (left + up) / 2),
                4 => (Byte)(current[i] + Paeth(left, up, upLeft)),
                _ => current[i],
            };
        }
    }

    private static Int32 Paeth(Int32 a, Int32 b, Int32 c)
    {
        var p = a + b - c;
        var pa = Math.Abs(p - a);
        var pb = Math.Abs(p - b);
        var pc = Math.Abs(p - c);

        return pa <= pb && pa <= pc ? a : pb <= pc ? b : c;
    }

    private sealed class ModuleBitmap
    {
        public Int32 Modules { get; }
        public Int32 QuietZone { get; }
        public Boolean[,] Dark { get; }

        public ModuleBitmap(Int32 modules, Int32 quietZone, Boolean[,] dark)
        {
            Modules = modules;
            QuietZone = quietZone;
            Dark = dark;
        }
    }
}
