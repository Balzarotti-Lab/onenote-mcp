using System;
using OneNoteMcp.Model;
using SkiaSharp;
using Xunit;

namespace OneNoteMcp.Tests;

/// <summary>
/// Tests for <see cref="ImageProcessing"/>. The size math and format normalisation are
/// pure; the decode/resize/encode path runs against a generated bitmap using the
/// SkiaSharp Linux native referenced by the test project.
/// </summary>
public sealed class ImageProcessingTests
{
    [Theory]
    [InlineData(2000, 1000, 500, 500, 250)]  // bound longest side, aspect preserved
    [InlineData(1000, 2000, 500, 250, 500)]  // portrait
    [InlineData(400, 300, 800, 400, 300)]    // smaller than bound: never upscale
    [InlineData(400, 300, null, 400, 300)]   // no bound: unchanged
    public void ComputeScaledSize_BoundsLongestSideWithoutUpscaling(
        int w, int h, int? max, int expW, int expH)
    {
        var (gotW, gotH) = ImageProcessing.ComputeScaledSize(w, h, max);
        Assert.Equal(expW, gotW);
        Assert.Equal(expH, gotH);
    }

    [Theory]
    [InlineData(0, 100)]
    [InlineData(100, 0)]
    public void ComputeScaledSize_ZeroInput_ReturnedUnchanged(int w, int h)
    {
        var (gotW, gotH) = ImageProcessing.ComputeScaledSize(w, h, 50);
        Assert.Equal(w, gotW);
        Assert.Equal(h, gotH);
    }

    [Theory]
    [InlineData("jpg", "jpeg")]
    [InlineData("JPEG", "jpeg")]
    [InlineData("png", "png")]
    [InlineData(null, "png")]
    [InlineData("weird", "png")]
    public void NormalizeFormat_MapsAliases(string? input, string expected)
    {
        Assert.Equal(expected, ImageProcessing.NormalizeFormat(input));
    }

    private static byte[] MakePng(int w, int h)
    {
        using var bmp = new SKBitmap(w, h);
        using (var canvas = new SKCanvas(bmp))
            canvas.Clear(SKColors.CornflowerBlue);
        using var img = SKImage.FromBitmap(bmp);
        using var data = img.Encode(SKEncodedImageFormat.Png, 100);
        return data.ToArray();
    }

    [Fact]
    public void Downscale_ResizesLargeImageAndReportsSize()
    {
        var png = MakePng(1200, 600);

        var result = ImageProcessing.Downscale(png, maxDimension: 300, format: "png", quality: 80);

        Assert.Equal(300, result.Width);
        Assert.Equal(150, result.Height);
        Assert.Equal("png", result.Format);
        Assert.NotEmpty(result.Bytes);
    }

    [Fact]
    public void Downscale_ReEncodesToJpeg()
    {
        var png = MakePng(100, 100);

        var result = ImageProcessing.Downscale(png, maxDimension: null, format: "jpeg", quality: 70);

        Assert.Equal("jpeg", result.Format);
        Assert.Equal(100, result.Width);
        Assert.Equal(100, result.Height);
        // JPEG magic bytes.
        Assert.Equal(0xFF, result.Bytes[0]);
        Assert.Equal(0xD8, result.Bytes[1]);
    }

    [Fact]
    public void Downscale_NonImageBytes_Throws()
    {
        var notAnImage = new byte[] { 1, 2, 3, 4, 5 };
        Assert.Throws<ArgumentException>(
            () => ImageProcessing.Downscale(notAnImage, 100, "png", 80));
    }
}
