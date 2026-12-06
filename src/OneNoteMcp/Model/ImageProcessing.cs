using System;
using SkiaSharp;

namespace OneNoteMcp.Model;

/// <summary>An image after optional downscale/re-encode: the bytes plus their final geometry and format.</summary>
public sealed record ProcessedImage(byte[] Bytes, int Width, int Height, string Format);

/// <summary>
/// Decode / resize / re-encode of raster images via SkiaSharp. Used to downscale
/// large page images before an agent views them (viewing full-size images costs many
/// tokens). The size math (<see cref="ComputeScaledSize"/>) and format normalisation
/// are pure and fully unit-testable; the decode/encode path needs a SkiaSharp native
/// (shipped win-x64 in production, Linux native added to the test project).
/// </summary>
public static class ImageProcessing
{
    /// <summary>
    /// Computes the target (width, height) when the longest side is bounded to
    /// <paramref name="maxDimension"/>, preserving aspect ratio. Never upscales: if the
    /// image already fits, or no bound is given, the original size is returned. A
    /// zero/negative input size is returned unchanged.
    /// </summary>
    public static (int Width, int Height) ComputeScaledSize(int width, int height, int? maxDimension)
    {
        if (width <= 0 || height <= 0)
            return (width, height);
        if (maxDimension is not int max || max <= 0)
            return (width, height);

        var longest = Math.Max(width, height);
        if (longest <= max)
            return (width, height); // already within bound — never upscale

        var scale = (double)max / longest;
        var w = Math.Max(1, (int)Math.Round(width * scale));
        var h = Math.Max(1, (int)Math.Round(height * scale));
        return (w, h);
    }

    /// <summary>
    /// Finds the bounding box of non-background content in <paramref name="bmp"/>. The
    /// background colour is taken as the majority of the four image corners; a pixel
    /// counts as content when any RGBA channel differs from the background by more than
    /// <paramref name="tolerance"/> (0-255). Returns null when the whole image is
    /// background (there is nothing to crop). This is a pure raster operation — it has no
    /// knowledge of OneNote/PDF coordinates, so it can never crop away visible content,
    /// only the uniform margins around it.
    /// </summary>
    public static SKRectI? FindContentBounds(SKBitmap bmp, int tolerance = 12)
    {
        if (bmp is null || bmp.Width <= 0 || bmp.Height <= 0)
            return null;

        var w = bmp.Width;
        var h = bmp.Height;
        var px = bmp.Pixels; // SKColor[] in row-major order
        var bg = MajorityCornerColor(px, w, h);

        int minX = w, minY = h, maxX = -1, maxY = -1;
        for (var y = 0; y < h; y++)
        {
            var row = y * w;
            for (var x = 0; x < w; x++)
            {
                if (!IsContentPixel(px[row + x], bg, tolerance))
                    continue;
                if (x < minX) minX = x;
                if (x > maxX) maxX = x;
                if (y < minY) minY = y;
                if (y > maxY) maxY = y;
            }
        }

        if (maxX < 0)
            return null; // entirely background

        return new SKRectI(minX, minY, maxX + 1, maxY + 1);
    }

    /// <summary>
    /// Decodes <paramref name="input"/>, trims the uniform background margins around its
    /// content (keeping <paramref name="padding"/> pixels of margin), and re-encodes to
    /// PNG or JPEG. Because it trims only the surrounding background, it never removes
    /// visible content; when the image is entirely background (nothing to trim) the full
    /// image is returned unchanged. Throws <see cref="ArgumentException"/> when the bytes
    /// cannot be decoded as an image.
    /// </summary>
    public static ProcessedImage TrimToContent(byte[] input, int padding, string? format, int quality)
    {
        SKBitmap? decoded;
        try
        {
            decoded = SKBitmap.Decode(input);
        }
        catch (Exception ex)
        {
            throw new ArgumentException("Could not decode the supplied bytes as an image.", nameof(input), ex);
        }
        using var original = decoded
            ?? throw new ArgumentException("Could not decode the supplied bytes as an image.", nameof(input));

        var fmt = NormalizeFormat(format);
        var skFormat = fmt == "jpeg" ? SKEncodedImageFormat.Jpeg : SKEncodedImageFormat.Png;
        var q = fmt == "jpeg" ? Math.Clamp(quality, 1, 100) : 100;

        SKBitmap target = original;
        var cropped = false;

        var bounds = FindContentBounds(original);
        if (bounds is SKRectI b)
        {
            var pad = Math.Max(0, padding);
            var x0 = Math.Max(0, b.Left - pad);
            var y0 = Math.Max(0, b.Top - pad);
            var x1 = Math.Min(original.Width, b.Right + pad);
            var y1 = Math.Min(original.Height, b.Bottom + pad);
            var rect = new SKRectI(x0, y0, x1, y1);

            // Only crop when it actually shrinks the image; never produce an empty crop.
            if (rect.Width > 0 && rect.Height > 0 &&
                (rect.Width < original.Width || rect.Height < original.Height))
            {
                var sub = new SKBitmap(rect.Width, rect.Height);
                if (original.ExtractSubset(sub, rect))
                {
                    target = sub;
                    cropped = true;
                }
                else
                {
                    sub.Dispose();
                }
            }
        }

        int outW = target.Width, outH = target.Height;
        using (var image = SKImage.FromBitmap(target))
        using (var data = image.Encode(skFormat, q))
        {
            var bytes = data.ToArray();
            if (cropped) target.Dispose();
            return new ProcessedImage(bytes, outW, outH, fmt);
        }
    }

    /// <summary>True when <paramref name="c"/> differs from <paramref name="bg"/> on any RGBA channel by more than <paramref name="tol"/>.</summary>
    private static bool IsContentPixel(SKColor c, SKColor bg, int tol) =>
        Math.Abs(c.Red - bg.Red) > tol
        || Math.Abs(c.Green - bg.Green) > tol
        || Math.Abs(c.Blue - bg.Blue) > tol
        || Math.Abs(c.Alpha - bg.Alpha) > tol;

    /// <summary>Returns the most common of the four image corners (ties favour the top-left), used as the background reference colour.</summary>
    private static SKColor MajorityCornerColor(SKColor[] px, int w, int h)
    {
        var tl = px[0];
        var tr = px[w - 1];
        var bl = px[(h - 1) * w];
        var br = px[(h - 1) * w + (w - 1)];

        int Votes(SKColor c) =>
            (c == tl ? 1 : 0) + (c == tr ? 1 : 0) + (c == bl ? 1 : 0) + (c == br ? 1 : 0);

        var best = tl;
        var bestVotes = Votes(tl);
        foreach (var c in new[] { tr, bl, br })
        {
            var v = Votes(c);
            if (v > bestVotes)
            {
                best = c;
                bestVotes = v;
            }
        }
        return best;
    }

    /// <summary>Normalises a caller format token to "png" (default) or "jpeg".</summary>
    public static string NormalizeFormat(string? format)
    {
        var f = (format ?? "png").Trim().ToLowerInvariant();
        return f switch
        {
            "jpg" or "jpeg" => "jpeg",
            _ => "png",
        };
    }

    /// <summary>
    /// Decodes <paramref name="input"/>, optionally downscales so its longest side is
    /// at most <paramref name="maxDimension"/>, and re-encodes to PNG or JPEG. Quality
    /// applies to JPEG only (1-100, clamped). Returns the encoded bytes and final size.
    /// Throws <see cref="ArgumentException"/> when the bytes cannot be decoded as an image.
    /// </summary>
    public static ProcessedImage Downscale(byte[] input, int? maxDimension, string? format, int quality)
    {
        // SKBitmap.Decode returns null for some undecodable inputs but throws
        // (ArgumentNullException: codec) for others; normalise both to a single clean
        // ArgumentException so callers can reliably fall back to the raw bytes.
        SKBitmap? decoded;
        try
        {
            decoded = SKBitmap.Decode(input);
        }
        catch (Exception ex)
        {
            throw new ArgumentException("Could not decode the supplied bytes as an image.", nameof(input), ex);
        }
        using var original = decoded
            ?? throw new ArgumentException("Could not decode the supplied bytes as an image.", nameof(input));

        var (tw, th) = ComputeScaledSize(original.Width, original.Height, maxDimension);

        SKBitmap target = original;
        var resized = false;
        if (tw != original.Width || th != original.Height)
        {
            var scaled = original.Resize(new SKImageInfo(tw, th), SKFilterQuality.Medium);
            if (scaled is not null)
            {
                target = scaled;
                resized = true;
            }
        }

        var fmt = NormalizeFormat(format);
        var skFormat = fmt == "jpeg" ? SKEncodedImageFormat.Jpeg : SKEncodedImageFormat.Png;
        var q = fmt == "jpeg" ? Math.Clamp(quality, 1, 100) : 100;

        int outW = target.Width, outH = target.Height;
        using (var image = SKImage.FromBitmap(target))
        using (var data = image.Encode(skFormat, q))
        {
            var bytes = data.ToArray();
            if (resized) target.Dispose();
            return new ProcessedImage(bytes, outW, outH, fmt);
        }
    }
}
