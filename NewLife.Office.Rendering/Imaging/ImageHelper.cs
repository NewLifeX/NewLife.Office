using NewLife.Imaging;
using NewLife.Imaging.Drawing;
using NewLife.Imaging.Processing;
using NewLife.Imaging.Rendering;

namespace NewLife.Office.Rendering.Imaging;

/// <summary>图片格式枚举</summary>
public enum ImageFormat
{
    /// <summary>PNG 格式</summary>
    Png,

    /// <summary>JPEG 格式</summary>
    Jpeg,

    /// <summary>WebP 格式</summary>
    Webp,

    /// <summary>BMP 格式</summary>
    Bmp
}

/// <summary>图片处理辅助类</summary>
/// <remarks>
/// 基于 NewLife.Imaging 纯托管实现图片缩放、裁剪、旋转、格式转换、水印叠加等功能，无原生依赖，NativeAOT 可用。
/// </remarks>
public static class ImageHelper
{
    #region 缩放
    /// <summary>缩放图片到指定尺寸</summary>
    /// <param name="imageData">源图片字节</param>
    /// <param name="width">目标宽度（像素）</param>
    /// <param name="height">目标高度（像素）</param>
    /// <param name="keepAspectRatio">是否保持宽高比（默认 true）</param>
    /// <param name="format">输出格式（默认 PNG）</param>
    /// <param name="quality">JPEG/WebP 质量（0-100，默认 85）</param>
    /// <returns>缩放后的图片字节</returns>
    /// <exception cref="ArgumentNullException">imageData 为 null</exception>
    public static Byte[] Resize(Byte[] imageData, Int32 width, Int32 height,
        Boolean keepAspectRatio = true, ImageFormat format = ImageFormat.Png, Int32 quality = 85)
    {
        if (imageData == null) throw new ArgumentNullException(nameof(imageData));

        var src = OfficeImage.Decode(imageData);

        Int32 dstW, dstH;
        if (keepAspectRatio)
        {
            var scale = Math.Min((Single)width / src.Width, (Single)height / src.Height);
            dstW = Math.Max(1, (Int32)(src.Width * scale));
            dstH = Math.Max(1, (Int32)(src.Height * scale));
        }
        else
        {
            dstW = width;
            dstH = height;
        }

        var dst = ImageProcessor.Resize(src, dstW, dstH, ImageResizeMode.Bilinear);

        return OfficeImage.Encode(dst, format, quality);
    }
    #endregion

    #region 格式转换
    /// <summary>转换图片格式</summary>
    /// <param name="imageData">源图片字节</param>
    /// <param name="format">目标格式</param>
    /// <param name="quality">JPEG/WebP 质量（0-100，默认 85）</param>
    /// <returns>转换后的图片字节</returns>
    public static Byte[] Convert(Byte[] imageData, ImageFormat format, Int32 quality = 85)
    {
        if (imageData == null) throw new ArgumentNullException(nameof(imageData));

        var src = OfficeImage.Decode(imageData);

        return OfficeImage.Encode(src, format, quality);
    }
    #endregion

    #region 裁剪
    /// <summary>裁剪图片</summary>
    /// <param name="imageData">源图片字节</param>
    /// <param name="x">裁剪区域左上角 X</param>
    /// <param name="y">裁剪区域左上角 Y</param>
    /// <param name="width">裁剪区域宽度</param>
    /// <param name="height">裁剪区域高度</param>
    /// <param name="format">输出格式（默认 PNG）</param>
    /// <returns>裁剪后的图片字节</returns>
    public static Byte[] Crop(Byte[] imageData, Int32 x, Int32 y, Int32 width, Int32 height,
        ImageFormat format = ImageFormat.Png)
    {
        if (imageData == null) throw new ArgumentNullException(nameof(imageData));

        var src = OfficeImage.Decode(imageData);
        var dst = ImageProcessor.Crop(src, x, y, width, height);

        return OfficeImage.Encode(dst, format);
    }
    #endregion

    #region 旋转
    /// <summary>旋转图片</summary>
    /// <param name="imageData">源图片字节</param>
    /// <param name="degrees">旋转角度（顺时针）</param>
    /// <param name="format">输出格式（默认 PNG）</param>
    /// <returns>旋转后的图片字节</returns>
    public static Byte[] Rotate(Byte[] imageData, Single degrees, ImageFormat format = ImageFormat.Png)
    {
        if (imageData == null) throw new ArgumentNullException(nameof(imageData));

        var src = OfficeImage.Decode(imageData);

        var radians = degrees * (Single)Math.PI / 180f;
        var cos = Math.Abs((Single)Math.Cos(radians));
        var sin = Math.Abs((Single)Math.Sin(radians));
        var dstW = Math.Max(1, (Int32)(src.Width * cos + src.Height * sin));
        var dstH = Math.Max(1, (Int32)(src.Width * sin + src.Height * cos));

        var dst = new ImageFrame(dstW, dstH, PixelFormat.Rgba32);
        var canvas = new RenderCanvas(dst);
        canvas.Clear(ImageColor.Transparent);
        canvas.Translate(dstW / 2f, dstH / 2f);
        canvas.RotateDegrees(degrees);
        canvas.Translate(-src.Width / 2f, -src.Height / 2f);
        canvas.DrawImage(src, 0, 0, null);

        return OfficeImage.Encode(dst, format);
    }
    #endregion

    #region 水印
    /// <summary>添加文字水印</summary>
    /// <param name="imageData">源图片字节</param>
    /// <param name="text">水印文字</param>
    /// <param name="fontSize">字号（默认 24）</param>
    /// <param name="opacity">透明度（0-1，默认 0.3）</param>
    /// <param name="format">输出格式（默认 PNG）</param>
    /// <param name="fontFamily">字体族名，null 使用扫描到的首个 TrueType 字体</param>
    /// <returns>带水印的图片字节</returns>
    public static Byte[] AddTextWatermark(Byte[] imageData, String text,
        Single fontSize = 24, Single opacity = 0.3f, ImageFormat format = ImageFormat.Png, String? fontFamily = null)
    {
        if (imageData == null) throw new ArgumentNullException(nameof(imageData));

        var src = OfficeImage.Decode(imageData);

        var dst = src.Clone();
        var canvas = new RenderCanvas(dst);
        var color = ImageColor.FromArgb((Byte)(opacity * 255), 255, 255, 255);
        var paint = new RenderPaint { Color = color };

        var fonts = RenderingFontProvider.GetFonts(fontFamily, fontSize, text);
        if (fonts != null)
        {
            var layout = RenderTextLayout.Create(text, fonts);
            var x = (src.Width - layout.Width) / 2f;
            var y = (src.Height - layout.Height) / 2f;
            canvas.DrawTextLayout(layout, x, y, paint);
        }
        else
        {
            var textWidth = RenderBitmapFallback.MeasureText(text, fontSize);
            var x = (src.Width - textWidth) / 2f;
            var y = (src.Height - RenderBitmapFallback.LineHeight(fontSize)) / 2f;
            RenderBitmapFallback.DrawText(canvas, text, x, y, fontSize, color);
        }

        return OfficeImage.Encode(dst, format);
    }

    /// <summary>叠加图片水印</summary>
    /// <param name="background">背景图片字节</param>
    /// <param name="overlay">叠加图片字节</param>
    /// <param name="x">叠加位置 X</param>
    /// <param name="y">叠加位置 Y</param>
    /// <param name="opacity">叠加图片透明度（0-1，默认 0.5）</param>
    /// <param name="format">输出格式（默认 PNG）</param>
    /// <returns>合成后的图片字节</returns>
    public static Byte[] OverlayImage(Byte[] background, Byte[] overlay,
        Int32 x, Int32 y, Single opacity = 0.5f, ImageFormat format = ImageFormat.Png)
    {
        if (background == null) throw new ArgumentNullException(nameof(background));
        if (overlay == null) throw new ArgumentNullException(nameof(overlay));

        var bg = OfficeImage.Decode(background);
        var ov = OfficeImage.Decode(overlay);

        var dst = bg.Clone();
        var canvas = new RenderCanvas(dst);
        var paint = new RenderPaint { Opacity = opacity };
        canvas.DrawImage(ov, x, y, paint);

        return OfficeImage.Encode(dst, format);
    }
    #endregion

    #region 辅助
    /// <summary>编码为 BMP（内部实现已统一走 NewLife.Imaging 编码器）</summary>
    /// <param name="frame">源图像帧</param>
    /// <returns>BMP 格式图片字节</returns>
    internal static Byte[] EncodeBmp(ImageFrame frame) => OfficeImage.Encode(frame, ImageFormat.Bmp);
    #endregion
}
