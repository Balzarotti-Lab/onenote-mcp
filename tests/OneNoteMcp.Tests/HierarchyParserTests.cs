using System.Linq;
using OneNoteMcp.Model;
using Xunit;

namespace OneNoteMcp.Tests;

/// <summary>
/// Pure-logic tests for <see cref="HierarchyParser"/>. No COM: these exercise the
/// XML parsing against clean-room hierarchy samples in the OneNote 2013 schema,
/// so they run on every machine regardless of whether OneNote is installed.
/// </summary>
public sealed class HierarchyParserTests
{
    private const string Ns = "http://schemas.microsoft.com/office/onenote/2013/onenote";

    private const string NotebooksXml =
        "<?xml version=\"1.0\"?>" +
        "<one:Notebooks xmlns:one=\"" + Ns + "\">" +
        "<one:Notebook name=\"Personal\" ID=\"{N1}\" path=\"C:\\nb\\Personal\\\" " +
            "lastModifiedTime=\"2026-06-01T10:00:00.000Z\" color=\"#FFFFFF\" />" +
        "<one:Notebook name=\"Work\" ID=\"{N2}\" path=\"C:\\nb\\Work\\\" " +
            "lastModifiedTime=\"2026-06-02T12:00:00.000Z\" readOnly=\"true\" isUnread=\"true\" />" +
        "</one:Notebooks>";

    private const string PagesXml =
        "<?xml version=\"1.0\"?>" +
        "<one:Notebooks xmlns:one=\"" + Ns + "\">" +
        "<one:Notebook name=\"Personal\" ID=\"{N1}\" path=\"C:\\nb\\Personal\\\">" +
        "<one:Section name=\"Sec1\" ID=\"{S1}\" path=\"C:\\nb\\Personal\\Sec1.one\">" +
        "<one:Page name=\"Page A\" ID=\"{P1}\" pageLevel=\"1\" />" +
        "<one:Page name=\"Page B\" ID=\"{P2}\" pageLevel=\"1\" />" +
        "</one:Section>" +
        "<one:SectionGroup name=\"Grp\" ID=\"{G1}\">" +
        "<one:Section name=\"Sec2\" ID=\"{S2}\">" +
        "<one:Page name=\"Page C\" ID=\"{P3}\" />" +
        "</one:Section>" +
        "</one:SectionGroup>" +
        "</one:Notebook>" +
        "</one:Notebooks>";

    [Fact]
    public void ParseNotebooks_ReturnsIdNamePathForEachNotebook()
    {
        var notebooks = HierarchyParser.ParseNotebooks(NotebooksXml);

        Assert.Equal(2, notebooks.Count);

        var personal = notebooks.Single(n => n.Name == "Personal");
        Assert.Equal("{N1}", personal.Id);
        Assert.Equal("C:\\nb\\Personal\\", personal.Path);
        Assert.Equal("2026-06-01T10:00:00.000Z", personal.LastModified);
    }

    [Fact]
    public void ParseNotebooks_MapsReadOnlyAndUnreadFlags()
    {
        var notebooks = HierarchyParser.ParseNotebooks(NotebooksXml);

        var personal = notebooks.Single(n => n.Name == "Personal");
        Assert.False(personal.IsReadOnly);
        Assert.False(personal.IsUnread);

        var work = notebooks.Single(n => n.Name == "Work");
        Assert.True(work.IsReadOnly);
        Assert.True(work.IsUnread);
    }

    [Fact]
    public void ParseNotebooks_EmptyWhenNoNotebooks()
    {
        var xml = "<one:Notebooks xmlns:one=\"" + Ns + "\" />";
        Assert.Empty(HierarchyParser.ParseNotebooks(xml));
    }

    [Fact]
    public void ParsePages_ReturnsEachPageWithItsSectionId()
    {
        var pages = HierarchyParser.ParsePages(PagesXml);

        Assert.Equal(3, pages.Count);

        var a = pages.Single(p => p.Id == "{P1}");
        Assert.Equal("Page A", a.Title);
        Assert.Equal("{S1}", a.SectionId);

        // Page nested inside a SectionGroup still resolves to its immediate section.
        var c = pages.Single(p => p.Id == "{P3}");
        Assert.Equal("Page C", c.Title);
        Assert.Equal("{S2}", c.SectionId);
    }

    [Fact]
    public void ParsePages_EmptyWhenNoPages()
    {
        Assert.Empty(HierarchyParser.ParsePages(NotebooksXml));
    }

    private const string DatedPagesXml =
        "<?xml version=\"1.0\"?>" +
        "<one:Notebooks xmlns:one=\"" + Ns + "\">" +
        "<one:Notebook name=\"Personal\" ID=\"{N1}\" path=\"C:\\nb\\Personal\\\">" +
        "<one:Section name=\"Sec1\" ID=\"{S1}\">" +
        // Created early, modified recently.
        "<one:Page name=\"Old Created\" ID=\"{P1}\" " +
            "dateTime=\"2024-01-10T08:00:00.000Z\" lastModifiedTime=\"2024-06-15T09:00:00.000Z\" />" +
        // Created and modified in the middle of the range.
        "<one:Page name=\"Middle\" ID=\"{P2}\" " +
            "dateTime=\"2024-03-01T08:00:00.000Z\" lastModifiedTime=\"2024-03-02T09:00:00.000Z\" />" +
        // Created and modified after the range.
        "<one:Page name=\"Future\" ID=\"{P3}\" " +
            "dateTime=\"2025-01-01T08:00:00.000Z\" lastModifiedTime=\"2025-01-02T09:00:00.000Z\" />" +
        // No date attributes at all.
        "<one:Page name=\"Undated\" ID=\"{P4}\" />" +
        "</one:Section>" +
        "</one:Notebook>" +
        "</one:Notebooks>";

    [Fact]
    public void ParsePagesByDate_FiltersByModifiedTimeByDefault()
    {
        var start = DateTimeOffset.Parse("2024-01-01T00:00:00Z");
        var end = DateTimeOffset.Parse("2024-12-31T23:59:59Z");

        var pages = HierarchyParser.ParsePagesByDate(DatedPagesXml, start, end, useCreated: false);

        // Old Created was modified 2024-06-15 (in range); Middle modified 2024-03-02 (in range);
        // Future modified 2025 (out); Undated has no date (skipped).
        Assert.Equal(new[] { "{P1}", "{P2}" }, pages.Select(p => p.Id).OrderBy(id => id).ToArray());
        Assert.Equal("{S1}", pages.First().SectionId);
    }

    [Fact]
    public void ParsePagesByDate_FiltersByCreatedTimeWhenRequested()
    {
        var start = DateTimeOffset.Parse("2024-02-01T00:00:00Z");
        var end = DateTimeOffset.Parse("2024-12-31T23:59:59Z");

        var pages = HierarchyParser.ParsePagesByDate(DatedPagesXml, start, end, useCreated: true);

        // Only Middle was created (dateTime) within the range.
        var match = Assert.Single(pages);
        Assert.Equal("{P2}", match.Id);
        Assert.Equal("Middle", match.Title);
    }

    [Fact]
    public void ParsePagesByDate_RangeBoundsAreInclusive()
    {
        var start = DateTimeOffset.Parse("2024-03-02T09:00:00Z");
        var end = DateTimeOffset.Parse("2024-03-02T09:00:00Z");

        var pages = HierarchyParser.ParsePagesByDate(DatedPagesXml, start, end, useCreated: false);

        var match = Assert.Single(pages);
        Assert.Equal("{P2}", match.Id);
    }

    [Fact]
    public void ParsePagesByDate_SkipsPagesWithoutParseableDate()
    {
        var start = DateTimeOffset.MinValue;
        var end = DateTimeOffset.MaxValue;

        var pages = HierarchyParser.ParsePagesByDate(DatedPagesXml, start, end, useCreated: false);

        Assert.DoesNotContain(pages, p => p.Id == "{P4}");
    }

    [Fact]
    public void ParsePagesByDate_EmptyWhenNoPages()
    {
        var start = DateTimeOffset.MinValue;
        var end = DateTimeOffset.MaxValue;
        Assert.Empty(HierarchyParser.ParsePagesByDate(NotebooksXml, start, end, useCreated: false));
    }
}
