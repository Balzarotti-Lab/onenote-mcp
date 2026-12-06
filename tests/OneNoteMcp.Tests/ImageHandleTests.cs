using OneNoteMcp.Model;
using Xunit;

namespace OneNoteMcp.Tests;

/// <summary>Pure-logic tests for <see cref="ImageHandle"/> parsing and building. No COM/IO.</summary>
public sealed class ImageHandleTests
{
    [Fact]
    public void TryParse_CallbackHandle_SplitsPageIdAndCallbackId()
    {
        Assert.True(ImageHandle.TryParse("img:{P1}|cb-123", out var h));
        Assert.Equal("{P1}", h.PageId);
        Assert.Equal("cb-123", h.CallbackId);
        Assert.Null(h.ObjectId);
        Assert.True(h.IsCallback);
        Assert.False(h.IsObjectReference);
    }

    [Fact]
    public void TryParse_ObjectHandle_MarksObjectReference()
    {
        Assert.True(ImageHandle.TryParse("img:{P1}|obj:{O9}", out var h));
        Assert.Equal("{P1}", h.PageId);
        Assert.Null(h.CallbackId);
        Assert.Equal("{O9}", h.ObjectId);
        Assert.True(h.IsObjectReference);
        Assert.False(h.IsCallback);
    }

    [Fact]
    public void TryParse_BareCallbackId_TreatedAsCallbackWithEmptyPageId()
    {
        Assert.True(ImageHandle.TryParse("cb-xyz", out var h));
        Assert.Equal("", h.PageId);
        Assert.Equal("cb-xyz", h.CallbackId);
        Assert.True(h.IsCallback);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("   ")]
    [InlineData("img:no-separator")]
    public void TryParse_InvalidOrEmpty_ReturnsFalse(string? value)
    {
        Assert.False(ImageHandle.TryParse(value, out _));
    }

    [Fact]
    public void Build_And_Parse_RoundTrips()
    {
        var cb = ImageHandle.ForCallback("{P1}", "cb-1");
        Assert.True(ImageHandle.TryParse(cb, out var h1));
        Assert.Equal("{P1}", h1.PageId);
        Assert.Equal("cb-1", h1.CallbackId);

        var obj = ImageHandle.ForObject("{P1}", "{O1}");
        Assert.True(ImageHandle.TryParse(obj, out var h2));
        Assert.Equal("{P1}", h2.PageId);
        Assert.Equal("{O1}", h2.ObjectId);
    }
}
