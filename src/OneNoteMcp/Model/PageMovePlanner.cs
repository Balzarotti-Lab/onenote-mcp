using System.Xml.Linq;

namespace OneNoteMcp.Model;

/// <summary>One page in a section as listed by the hierarchy (title, id, level).</summary>
public sealed record SectionPage(string Id, string Title, int Level);

/// <summary>Pure, COM-free helpers for onenote_move_page: pick the page + its subpages, build the UpdateHierarchy XML, verify the result.</summary>
public static class PageMovePlanner
{
    public static List<SectionPage> ParseSectionPages(string sectionHierarchyXml)
    {
        var root = XDocument.Parse(sectionHierarchyXml).Root!;
        var pages = root.Descendants().Where(e => e.Name.LocalName == "Page");
        return pages.Select(p => new SectionPage(
            (string?)p.Attribute("ID") ?? "",
            (string?)p.Attribute("name") ?? "",
            int.TryParse((string?)p.Attribute("pageLevel"), out var l) ? l : 1)).ToList();
    }

    /// <summary>The page plus the consecutive following pages with a deeper level (its subpages), in section order.</summary>
    public static List<SectionPage> PageWithSubpages(IReadOnlyList<SectionPage> pages, string pageId)
    {
        var i = -1;
        for (var k = 0; k < pages.Count; k++) if (pages[k].Id == pageId) { i = k; break; }
        if (i < 0) throw new InvalidOperationException("Page " + pageId + " was not found in its parent section.");
        var group = new List<SectionPage> { pages[i] };
        for (var k = i + 1; k < pages.Count && pages[k].Level > pages[i].Level; k++) group.Add(pages[k]);
        return group;
    }

    /// <summary>UpdateHierarchy XML that re-parents the pages (keeping their levels) under the target section, in order.</summary>
    public static string BuildMoveXml(string ns, string targetSectionId, IEnumerable<SectionPage> pages)
    {
        XNamespace n = ns;
        var sec = new XElement(n + "Section", new XAttribute("ID", targetSectionId));
        foreach (var p in pages)
            sec.Add(new XElement(n + "Page", new XAttribute("ID", p.Id), new XAttribute("name", p.Title), new XAttribute("pageLevel", p.Level)));
        return sec.ToString(SaveOptions.DisableFormatting);
    }

    /// <summary>The last <paramref name="moved"/>.Count pages of the target section after the move, if titles match in order; else null.</summary>
    public static List<SectionPage>? FindMovedTail(IReadOnlyList<SectionPage> targetAfter, IReadOnlyList<SectionPage> moved)
    {
        if (targetAfter.Count < moved.Count) return null;
        var tail = targetAfter.Skip(targetAfter.Count - moved.Count).ToList();
        for (var i = 0; i < moved.Count; i++) if (tail[i].Title != moved[i].Title) return null;
        return tail;
    }
}
