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

    // --- Trim-to-content (cropToInk) -------------------------------------------------

    /// <summary>
    /// Builds a white "published page" with dark content rectangles at the given boxes
    /// (x0,y0,x1,y1) and returns the encoded PNG bytes.
    /// </summary>
    private static byte[] MakePageWithContent(int w, int h, params (int X0, int Y0, int X1, int Y1)[] boxes)
    {
        using var bmp = new SKBitmap(w, h);
        using (var canvas = new SKCanvas(bmp))
        {
            canvas.Clear(SKColors.White);
            using var paint = new SKPaint { Color = SKColors.Black, IsStroke = false };
            foreach (var (x0, y0, x1, y1) in boxes)
                canvas.DrawRect(new SKRect(x0, y0, x1, y1), paint);
        }
        using var img = SKImage.FromBitmap(bmp);
        using var data = img.Encode(SKEncodedImageFormat.Png, 100);
        return data.ToArray();
    }

    /// <summary>True when the decoded image contains at least one dark (non-white) pixel in the given box.</summary>
    private static bool HasDarkPixelIn(byte[] png, int x0, int y0, int x1, int y1)
    {
        using var bmp = SKBitmap.Decode(png);
        for (var y = Math.Max(0, y0); y < Math.Min(bmp.Height, y1); y++)
            for (var x = Math.Max(0, x0); x < Math.Min(bmp.Width, x1); x++)
            {
                var c = bmp.GetPixel(x, y);
                if (c.Red < 128 && c.Green < 128 && c.Blue < 128)
                    return true;
            }
        return false;
    }

    [Fact]
    public void TrimToContent_KeepsTitleInkAndBullets_AndTrimsBlankMargins()
    {
        // Mirrors the user's reported ink page: a title above the ink, the ink block at
        // bbox (x45,y82,w386,h316), and two bullets below — on a Letter-ish white page.
        // The old ink-only crop dropped the title and the bullets; trimming blank margins
        // must keep ALL of them.
        const int W = 612, H = 792;
        var title = (45, 24, 431, 60);
        var ink = (45, 82, 45 + 386, 82 + 316); // 431 wide, 398 tall region incl. ink box
        var bullet1 = (45, 430, 300, 452);
        var bullet2 = (45, 460, 320, 482);
        var png = MakePageWithContent(W, H, title, ink, bullet1, bullet2);

        var result = ImageProcessing.TrimToContent(png, padding: 16, format: "png", quality: 80);

        // The crop is smaller than the full page (blank margins were trimmed)...
        Assert.True(result.Width < W, $"width {result.Width} should be < {W}");
        Assert.True(result.Height < H, $"height {result.Height} should be < {H}");
        // ...but still contains every content region (nothing silently removed).
        Assert.True(HasDarkPixelIn(result.Bytes, 0, 0, result.Width, 40),
            "title row must survive the crop");
        Assert.True(HasDarkPixelIn(result.Bytes, 0, 0, result.Width, result.Height),
            "ink must survive the crop");
        Assert.True(HasDarkPixelIn(result.Bytes, 0, result.Height - 80, result.Width, result.Height),
            "trailing bullets must survive the crop");
    }

    [Fact]
    public void TrimToContent_ContentBoundsSpanTitleToBullets()
    {
        // The trimmed height must cover from the title (top) through the bullets (bottom):
        // title top = 24, bullets bottom = 482 -> content span 458px; with 16px padding on
        // each side the crop height should be close to that, never just the ink's 316px.
        const int W = 612, H = 792;
        var png = MakePageWithContent(W, H,
            (45, 24, 431, 60),            // title
            (45, 82, 431, 398),           // ink
            (45, 430, 300, 452),          // bullet 1
            (45, 460, 320, 482));         // bullet 2

        var result = ImageProcessing.TrimToContent(png, padding: 16, format: "png", quality: 80);

        // content span (482-24)=458, +2*16 padding (clamped) => ~490; must far exceed the
        // ink-only height of 316 that the old crop produced.
        Assert.InRange(result.Height, 458, 492);
    }

    [Fact]
    public void FindContentBounds_ReturnsNull_ForBlankPage()
    {
        using var bmp = new SKBitmap(200, 200);
        using (var canvas = new SKCanvas(bmp))
            canvas.Clear(SKColors.White);
        Assert.Null(ImageProcessing.FindContentBounds(bmp));
    }

    [Fact]
    public void TrimToContent_BlankPage_ReturnedWhole()
    {
        // "When unsure, return the full page": a fully blank page has nothing to trim.
        var png = MakePageWithContent(300, 400); // no content boxes -> all white
        var result = ImageProcessing.TrimToContent(png, padding: 16, format: "png", quality: 80);
        Assert.Equal(300, result.Width);
        Assert.Equal(400, result.Height);
    }

    [Fact]
    public void FindContentBounds_TightlyBoundsASingleRect()
    {
        using var bmp = new SKBitmap(100, 100);
        using (var canvas = new SKCanvas(bmp))
        {
            canvas.Clear(SKColors.White);
            using var paint = new SKPaint { Color = SKColors.Black };
            canvas.DrawRect(new SKRect(20, 30, 60, 80), paint); // x:20..60, y:30..80
        }
        var r = ImageProcessing.FindContentBounds(bmp);
        Assert.NotNull(r);
        Assert.Equal(20, r!.Value.Left);
        Assert.Equal(30, r.Value.Top);
        Assert.Equal(60, r.Value.Right);
        Assert.Equal(80, r.Value.Bottom);
    }

    [Fact]
    public void TrimToContent_NonImageBytes_Throws()
    {
        var notAnImage = new byte[] { 9, 8, 7, 6 };
        Assert.Throws<ArgumentException>(
            () => ImageProcessing.TrimToContent(notAnImage, 16, "png", 80));
    }
}
