using System.Xml.Linq;
using OneNoteMcp.Model;
using Xunit;

namespace OneNoteMcp.Tests;

public class PageMovePlannerTests
{
    private const string Ns = "http://schemas.microsoft.com/office/onenote/2013/onenote";
    private static string Section(params (string id, string name, int lvl)[] pages) =>
        $"<one:Section xmlns:one=\"{Ns}\" ID=\"S\">" + string.Concat(pages.Select(p => $"<one:Page ID=\"{p.id}\" name=\"{p.name}\" pageLevel=\"{p.lvl}\"/>")) + "</one:Section>";

    [Fact]
    public void PageWithSubpages_TakesFollowingDeeperPages()
    {
        var pages = PageMovePlanner.ParseSectionPages(Section(("a", "A", 1), ("b", "B", 1), ("c", "C", 2), ("d", "D", 3), ("e", "E", 1)));
        Assert.Equal(new[] { "b", "c", "d" }, PageMovePlanner.PageWithSubpages(pages, "b").Select(p => p.Id));
        Assert.Equal(new[] { "c", "d" }, PageMovePlanner.PageWithSubpages(pages, "c").Select(p => p.Id));
        Assert.Single(PageMovePlanner.PageWithSubpages(pages, "e"));
    }

    [Fact]
    public void MissingLevelDefaultsToOne_UnknownPageThrows()
    {
        var pages = PageMovePlanner.ParseSectionPages($"<one:Section xmlns:one=\"{Ns}\"><one:Page ID=\"a\" name=\"A\"/></one:Section>");
        Assert.Equal(1, pages[0].Level);
        Assert.Throws<InvalidOperationException>(() => PageMovePlanner.PageWithSubpages(pages, "zzz"));
    }

    [Fact]
    public void BuildMoveXml_KeepsOrderLevelsAndEscapesNames()
    {
        var xml = PageMovePlanner.BuildMoveXml(Ns, "T", new[] { new SectionPage("p1", "A & \"B\"", 1), new SectionPage("p2", "C", 2) });
        var sec = XDocument.Parse(xml).Root!;
        Assert.Equal("T", (string?)sec.Attribute("ID"));
        var ps = sec.Elements().ToList();
        Assert.Equal(new[] { "p1", "p2" }, ps.Select(p => (string?)p.Attribute("ID")));
        Assert.Equal("A & \"B\"", (string?)ps[0].Attribute("name"));
        Assert.Equal("2", (string?)ps[1].Attribute("pageLevel"));
    }

    [Fact]
    public void FindMovedTail_MatchesByTitleOrder()
    {
        var moved = new[] { new SectionPage("o1", "A", 1), new SectionPage("o2", "B", 2) };
        var after = new[] { new SectionPage("x", "Old", 1), new SectionPage("n1", "A", 1), new SectionPage("n2", "B", 2) };
        Assert.Equal(new[] { "n1", "n2" }, PageMovePlanner.FindMovedTail(after, moved)!.Select(p => p.Id));
        Assert.Null(PageMovePlanner.FindMovedTail(after.Take(2).ToArray(), moved));
        Assert.Null(PageMovePlanner.FindMovedTail(new[] { new SectionPage("n1", "A", 1), new SectionPage("n2", "X", 2) }, moved));
    }
}
