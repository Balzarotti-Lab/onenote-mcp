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

    // --- A4: ParsePageList / ParseHierarchyTree / ParsePageHits ----------------------

    [Fact]
    public void ParsePageList_ReturnsIdTitleLevelLastModified()
    {
        var xml =
            "<one:Notebooks xmlns:one=\"" + Ns + "\">" +
            "<one:Notebook name=\"N\" ID=\"{N1}\"><one:Section name=\"S\" ID=\"{S1}\">" +
            "<one:Page name=\"A\" ID=\"{P1}\" pageLevel=\"1\" lastModifiedTime=\"2026-01-01T00:00:00.000Z\" />" +
            "<one:Page name=\"B\" ID=\"{P2}\" pageLevel=\"2\" lastModifiedTime=\"2026-02-01T00:00:00.000Z\" />" +
            "</one:Section></one:Notebook></one:Notebooks>";

        var pages = HierarchyParser.ParsePageList(xml, limit: 0, offset: 0);

        Assert.Equal(2, pages.Count);
        Assert.Equal("{P1}", pages[0].Id);
        Assert.Equal("A", pages[0].Title);
        Assert.Equal(1, pages[0].Level);
        Assert.Equal("2026-01-01T00:00:00.000Z", pages[0].LastModified);
        Assert.Equal(2, pages[1].Level);
    }

    [Fact]
    public void ParsePageList_AppliesLimitAndOffset()
    {
        var xml =
            "<one:Notebooks xmlns:one=\"" + Ns + "\"><one:Section ID=\"{S1}\">" +
            "<one:Page name=\"A\" ID=\"{P1}\" />" +
            "<one:Page name=\"B\" ID=\"{P2}\" />" +
            "<one:Page name=\"C\" ID=\"{P3}\" />" +
            "</one:Section></one:Notebooks>";

        var page = HierarchyParser.ParsePageList(xml, limit: 1, offset: 1);

        var only = Assert.Single(page);
        Assert.Equal("{P2}", only.Id);
    }

    [Fact]
    public void ParsePageList_DefaultsMissingLevelToOne()
    {
        var xml =
            "<one:Notebooks xmlns:one=\"" + Ns + "\"><one:Section ID=\"{S1}\">" +
            "<one:Page name=\"A\" ID=\"{P1}\" />" +
            "</one:Section></one:Notebooks>";

        var only = Assert.Single(HierarchyParser.ParsePageList(xml, 0, 0));
        Assert.Equal(1, only.Level);
    }

    [Fact]
    public void ParseHierarchyTree_Depth1_ReturnsNotebooksWithoutChildren()
    {
        var tree = HierarchyParser.ParseHierarchyTree(PagesXml, depth: 1);

        var nb = Assert.Single(tree);
        Assert.Equal("Notebook", nb.Type);
        Assert.Equal("Personal", nb.Name);
        Assert.Null(nb.Children);
    }

    [Fact]
    public void ParseHierarchyTree_Depth2_IncludesSectionsAndGroupsButNotPages()
    {
        var tree = HierarchyParser.ParseHierarchyTree(PagesXml, depth: 2);

        var nb = Assert.Single(tree);
        Assert.NotNull(nb.Children);
        Assert.Contains(nb.Children!, c => c.Type == "Section" && c.Name == "Sec1");
        Assert.Contains(nb.Children!, c => c.Type == "SectionGroup" && c.Name == "Grp");
        // Pages are one level deeper than depth 2 allows.
        var sec1 = nb.Children!.Single(c => c.Name == "Sec1");
        Assert.Null(sec1.Children);
    }

    [Fact]
    public void ParseHierarchyTree_Depth3_ReachesPages()
    {
        var tree = HierarchyParser.ParseHierarchyTree(PagesXml, depth: 3);

        var sec1 = tree.Single().Children!.Single(c => c.Name == "Sec1");
        Assert.NotNull(sec1.Children);
        Assert.Contains(sec1.Children!, p => p.Type == "Page" && p.Name == "Page A");
    }

    private const string RankingXml =
        "<one:Notebooks xmlns:one=\"" + Ns + "\">" +
        "<one:Notebook name=\"Research\" ID=\"{N1}\">" +
        "<one:Section name=\"Lab\" ID=\"{S1}\">" +
        "<one:Page name=\"RNA observation summary\" ID=\"{P1}\" lastModifiedTime=\"2026-03-01T00:00:00.000Z\" />" +
        "<one:Page name=\"RNA observation summary (draft)\" ID=\"{P2}\" lastModifiedTime=\"2026-03-02T00:00:00.000Z\" />" +
        "</one:Section></one:Notebook>" +
        "<one:Notebook name=\"Misc\" ID=\"{N2}\">" +
        "<one:Section name=\"Notes\" ID=\"{S2}\">" +
        "<one:Page name=\"Old RNA observation summary notes\" ID=\"{P3}\" lastModifiedTime=\"2026-01-15T00:00:00.000Z\" />" +
        "<one:Page name=\"Unrelated\" ID=\"{P4}\" lastModifiedTime=\"2026-01-16T00:00:00.000Z\" />" +
        "</one:Section></one:Notebook>" +
        "</one:Notebooks>";

    [Fact]
    public void ParsePageHits_RanksExactTitleFirstAndCarriesNames()
    {
        var hits = HierarchyParser.ParsePageHits(RankingXml, "RNA observation summary");

        // Exact title match ranks first.
        Assert.Equal("{P1}", hits[0].Id);
        Assert.Equal("Research", hits[0].NotebookName);
        Assert.Equal("Lab", hits[0].SectionName);
        Assert.Equal("{N1}", hits[0].NotebookId);
        Assert.Equal("{S1}", hits[0].SectionId);

        // Prefix match ("… (draft)") ranks above the mid-string match.
        Assert.Equal("{P2}", hits[1].Id);
        // The substring match comes before the non-matching page.
        Assert.True(
            hits.Select(h => h.Id).ToList().IndexOf("{P3}") <
            hits.Select(h => h.Id).ToList().IndexOf("{P4}"));
    }

    [Fact]
    public void ParsePageHits_ScopesToNotebookId()
    {
        var hits = HierarchyParser.ParsePageHits(RankingXml, "RNA observation summary", notebookId: "{N1}");

        Assert.All(hits, h => Assert.Equal("{N1}", h.NotebookId));
        Assert.Equal(2, hits.Count);
    }

    [Fact]
    public void ParsePageHits_ScopesToSectionId()
    {
        // Scoping restricts to the section (the native FindPages does the text match);
        // within the section, the title-matching page ranks ahead of the unrelated one.
        var hits = HierarchyParser.ParsePageHits(RankingXml, "RNA observation summary", sectionId: "{S2}");

        Assert.All(hits, h => Assert.Equal("{S2}", h.SectionId));
        Assert.Equal("{P3}", hits[0].Id);
        Assert.Contains(hits, h => h.Id == "{P4}");
    }

    [Fact]
    public void ParsePageHits_FiltersByDateRange()
    {
        var start = DateTimeOffset.Parse("2026-02-01T00:00:00Z");
        var end = DateTimeOffset.Parse("2026-12-31T00:00:00Z");

        var hits = HierarchyParser.ParsePageHits(
            RankingXml, "RNA observation summary", start: start, end: end);

        // Only the two March pages fall in range; the January page is excluded.
        Assert.Equal(new[] { "{P1}", "{P2}" }, hits.Select(h => h.Id).OrderBy(x => x).ToArray());
    }

    [Fact]
    public void ParsePageHits_LimitCapsToBestRankedHits()
    {
        // D10: an unscoped search matches 3 pages; limit=1 keeps only the top-ranked one.
        var all = HierarchyParser.ParsePageHits(RankingXml, "RNA observation summary");
        Assert.True(all.Count >= 2);

        var limited = HierarchyParser.ParsePageHits(RankingXml, "RNA observation summary", limit: 1);
        Assert.Single(limited);
        Assert.Equal("{P1}", limited[0].Id); // exact-title match stays first

        // limit <= 0 means no cap.
        var unlimited = HierarchyParser.ParsePageHits(RankingXml, "RNA observation summary", limit: 0);
        Assert.Equal(all.Count, unlimited.Count);
    }
}
