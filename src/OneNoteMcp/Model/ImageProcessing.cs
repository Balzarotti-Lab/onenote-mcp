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
