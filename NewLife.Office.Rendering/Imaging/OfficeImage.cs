using NewLife.Imaging;
using NewLife.Imaging.Codecs;

namespace NewLife.Office.Rendering.Imaging;

/// <summary>图片编解码辅助</summary>
/// <remarks>
/// 统一封装 <see cref="ImageCodecs"/> 的解码与编码，保持"解码失败抛 InvalidOperationException、尺寸非法抛 InvalidOperationException"的既有契约。
/// </remarks>
internal static class OfficeImage
{
    /// <summary>解码图片字节为 RGBA32 图像帧</summary>
    /// <param name="imageData">图片字节</param>
    /// <returns>RGBA32 图像帧</returns>
    /// <exception cref="InvalidOperationException">无法解码或尺寸非法</exception>
    public static ImageFrame Decode(Byte[] imageData)
    {
        ImageFrame frame;
        try
        {
            frame = ImageCodecs.Decode(imageData, PixelFormat.Rgba32);
        }
        catch (Exception ex)
        {
            throw new InvalidOperationException(Localization.Translate("Unable to decode the image data."), ex);
        }

        if (frame == null || frame.Width <= 0 || frame.Height <= 0)
            throw new InvalidOperationException(Localization.Translate("Unable to decode the image data."));

        return frame;
    }

    /// <summary>按指定格式编码图像帧</summary>
    /// <param name="frame">图像帧</param>
    /// <param name="format">输出格式</param>
    /// <param name="quality">JPEG/WebP 质量（0-100）</param>
    /// <returns>图片字节</returns>
    public static Byte[] Encode(ImageFrame frame, ImageFormat format, Int32 quality = 85)
    {
        if (frame == null || frame.Width <= 0 || frame.Height <= 0)
            throw new InvalidOperationException(Localization.Translate("Invalid image dimensions."));

        var name = format switch
        {
            ImageFormat.Jpeg => "jpeg",
            ImageFormat.Webp => "webp",
            ImageFormat.Bmp => "bmp",
            _ => "png",
        };
        var options = format is ImageFormat.Jpeg or ImageFormat.Webp ? new ImageEncodeOptions { Quality = quality } : null;

        return ImageCodecs.Encode(frame, name, options);
    }
}
