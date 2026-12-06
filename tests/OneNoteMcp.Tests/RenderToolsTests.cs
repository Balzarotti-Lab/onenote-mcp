using System.Linq;
using OneNoteMcp.Tools;
using Xunit;

namespace OneNoteMcp.Tests;

/// <summary>
/// Pure-logic tests for the page-selection parser used by onenote_render_page. The COM
/// publish + PDFium raster path is Windows-only and not exercised here.
/// </summary>
public sealed class RenderToolsTests
{
    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("   ")]
    [InlineData("all")]
    [InlineData("ALL")]
    [InlineData(" All ")]
    public void ParsePageSelection_NullOrBlankOrAll_MeansAll(string? input)
    {
        Assert.Null(RenderTools.ParsePageSelection(input));
    }

    [Fact]
    public void ParsePageSelection_SingleNumber()
    {
        Assert.Equal(new[] { 2 }, RenderTools.ParsePageSelection("2")!.ToArray());
    }

    [Fact]
    public void ParsePageSelection_Range_IsInclusiveAndSorted()
    {
        Assert.Equal(new[] { 1, 2, 3 }, RenderTools.ParsePageSelection("1-3")!.ToArray());
    }

    [Fact]
    public void ParsePageSelection_List_DedupesAndSorts()
    {
        Assert.Equal(new[] { 1, 3, 5 }, RenderTools.ParsePageSelection("5,1,3,1")!.ToArray());
    }

    [Fact]
    public void ParsePageSelection_MixedListAndRange()
    {
        Assert.Equal(new[] { 1, 2, 3, 7 }, RenderTools.ParsePageSelection("1,2-3,7")!.ToArray());
    }

    [Theory]
    [InlineData("0,-2,x")]
    [InlineData("x")]
    [InlineData("0")]
    [InlineData("1,abc")]
    [InlineData("a-3")]
    [InlineData("2-x")]
    public void ParsePageSelection_Invalid_ThrowsInsteadOfMeaningAll(string input)
    {
        // Previously garbage silently meant "all pages" (an unintended full render).
        Assert.Throws<ArgumentException>(() => RenderTools.ParsePageSelection(input, 5));
    }

    [Fact]
    public void ParsePageSelection_OpenRange_RunsToTotalPages()
    {
        Assert.Equal(new[] { 2, 3, 4 }, RenderTools.ParsePageSelection("2-", 4)!.ToArray());
        Assert.Equal(new[] { 1, 4, 5 }, RenderTools.ParsePageSelection("1,4-", 5)!.ToArray());
    }

    [Fact]
    public void ParsePageSelection_ReversedRange_StillAscending()
    {
        Assert.Equal(new[] { 2, 3, 4 }, RenderTools.ParsePageSelection("4-2")!.ToArray());
    }
}
