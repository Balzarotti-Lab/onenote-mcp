using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using PDFtoImage;
using SkiaSharp;

namespace OneNoteMcp.Model;

/// <summary>One rasterized PDF page: the encoded image bytes plus geometry, 1-based page number, and format.</summary>
public sealed record RasterPage(byte[] Bytes, int Width, int Height, int Page, string Format);

/// <summary>
/// Rasterizes a PDF (produced by the OneNote Publish API) to bounded PNG/JPEG images,
/// one per page. PDFium (via PDFtoImage) renders each page; SkiaSharp encodes the
/// bitmaps. Sizing is bounded either by a pixel box (maxWidth/maxHeight, aspect
/// preserved) or by DPI. Cropping to a bounding box is best-effort via PDFium's Bounds
/// (PDF points). The native PDFium is win-x64 in production; this path is NOT exercised
/// on the Linux test box (no PDFium native there).
/// </summary>
public static class PageRasterizer
{
    /// <summary>Returns the total number of pages in <paramref name="pdf"/> (via PDFium).</summary>
    public static int CountPages(byte[] pdf)
    {
        if (pdf is null || pdf.Length == 0)
            throw new ArgumentException("PDF bytes are empty.", nameof(pdf));
        return Conversion.GetPageCount(pdf, password: null);
    }

    /// <summary>
    /// Renders <paramref name="pdf"/> to images. When <paramref name="maxWidth"/> or
    /// <paramref name="maxHeight"/> is set, each page is fit within that pixel box with
    /// aspect ratio preserved; otherwise <paramref name="dpi"/> drives the size.
    /// <paramref name="crop"/> (PDF points) restricts rendering to a sub-rectangle.
    /// <paramref name="pages"/> (1-based) selects specific pages; null renders all.
    /// </summary>
    public static IReadOnlyList<RasterPage> RasterizePdf(
        byte[] pdf,
        int dpi,
        int? maxWidth,
        int? maxHeight,
        RectangleF? crop,
        string? format,
        int quality,
        IReadOnlyList<int>? pages = null)
    {
        if (pdf is null || pdf.Length == 0)
            throw new ArgumentException("PDF bytes are empty.", nameof(pdf));

        var fmt = ImageProcessing.NormalizeFormat(format);
        var skFormat = fmt == "jpeg" ? SKEncodedImageFormat.Jpeg : SKEncodedImageFormat.Png;
        var q = fmt == "jpeg" ? Math.Clamp(quality, 1, 100) : 100;

        var bounded = maxWidth.HasValue || maxHeight.HasValue;
        var options = new RenderOptions() with
        {
            Dpi = dpi < 1 ? 1 : dpi,
            Width = bounded ? maxWidth : null,
            Height = bounded ? maxHeight : null,
            WithAspectRatio = true,
            Bounds = crop,
        };

        var result = new List<RasterPage>();
        var index = 0;
        foreach (var bmp in Conversion.ToImages(pdf, password: null, options: options))
        {
            index++;
            using (bmp)
            {
                if (pages is not null && !pages.Contains(index))
                    continue;
                using var image = SKImage.FromBitmap(bmp);
                using var data = image.Encode(skFormat, q);
                result.Add(new RasterPage(data.ToArray(), bmp.Width, bmp.Height, index, fmt));
            }
        }

        return result;
    }
}
