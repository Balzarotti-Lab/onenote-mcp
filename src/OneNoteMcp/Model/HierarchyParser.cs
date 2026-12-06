using System.Globalization;
using System.Xml.Linq;

namespace OneNoteMcp.Model;

/// <summary>A OneNote notebook surfaced from hierarchy XML.</summary>
public sealed record NotebookInfo(
    string Id, string Name, string Path, string LastModified, bool IsReadOnly, bool IsUnread);

/// <summary>A page matched by a search or hierarchy query, with its owning section.</summary>
public sealed record PageMatch(string Id, string Title, string SectionId);

/// <summary>A lean page entry for section listings: id, title, page level, last-modified time.</summary>
public sealed record PageListEntry(string Id, string Title, int Level, string LastModified);

/// <summary>
/// A depth-limited hierarchy node (names and ids only). <see cref="Type"/> is the
/// OneNote element kind (Notebook, SectionGroup, Section, or Page). <see cref="Children"/>
/// is null when the node has no children within the requested depth. <see cref="Level"/> is set
/// only for sub-pages (pageLevel &gt; 1) so the flat page list keeps its nesting; absent = top-level page.
/// </summary>
public sealed record HierarchyNode(
    string Type, string Id, string Name, IReadOnlyList<HierarchyNode>? Children, int? Level = null);

/// <summary>
/// A ranked page search hit, carrying both the owning section and notebook (id and name)
/// so an agent can tell apart same-titled pages across notebooks without a second call.
/// </summary>
public sealed record PageHit(
    string Id, string Title, string LastModified,
    string SectionId, string SectionName,
    string NotebookId, string NotebookName,
    string? SectionGroupPath = null);

/// <summary>A notebook / section group / section found by name; <see cref="Path"/> is the full chain from the notebook.</summary>
public sealed record NodeHit(string Type, string Id, string Name, string Path);

/// <summary>Result of a name search over containers: total matches, whether the limit hid some, and the hits.</summary>
public sealed record NodeSearchResult(int TotalMatches, bool Truncated, IReadOnlyList<NodeHit> Hits);

/// <summary>
/// Pure XML parsing of OneNote hierarchy documents. Matches by element/attribute
/// LocalName so it is agnostic to the schema namespace, which varies across the
/// 2007/2010/2013 OneNote schemas. Contains no COM dependency.
/// </summary>
public static class HierarchyParser
{
    /// <summary>Extracts every notebook from a hierarchy XML document.</summary>
    public static IReadOnlyList<NotebookInfo> ParseNotebooks(string hierarchyXml)
    {
        var root = XDocument.Parse(hierarchyXml).Root;
        if (root is null) return Array.Empty<NotebookInfo>();

        return DescendantsByLocalName(root, "Notebook")
            .Select(n => new NotebookInfo(
                Id: Attr(n, "ID"),
                Name: CleanName(Attr(n, "name")),
                Path: Attr(n, "path"),
                LastModified: Attr(n, "lastModifiedTime"),
                IsReadOnly: AttrBool(n, "readOnly"),
                IsUnread: AttrBool(n, "isUnread")))
            .ToList();
    }

    /// <summary>
    /// Extracts every page from a hierarchy XML document, resolving each page's
    /// section from its nearest ancestor Section element.
    /// </summary>
    public static IReadOnlyList<PageMatch> ParsePages(string hierarchyXml)
    {
        var root = XDocument.Parse(hierarchyXml).Root;
        if (root is null) return Array.Empty<PageMatch>();

        return DescendantsByLocalName(root, "Page")
            .Select(p => new PageMatch(
                Id: Attr(p, "ID"),
                Title: CleanName(Attr(p, "name")),
                SectionId: NearestSectionId(p)))
            .ToList();
    }

    /// <summary>
    /// Extracts the pages whose chosen date attribute falls within the inclusive
    /// [<paramref name="start"/>, <paramref name="end"/>] range. When
    /// <paramref name="useCreated"/> is true the page's creation time
    /// (<c>dateTime</c>) is used; otherwise its last-modified time
    /// (<c>lastModifiedTime</c>). Pages lacking a parseable date are skipped.
    /// Each page's section is resolved from its nearest ancestor Section element.
    /// </summary>
    public static IReadOnlyList<PageMatch> ParsePagesByDate(
        string hierarchyXml, DateTimeOffset start, DateTimeOffset end, bool useCreated)
    {
        var root = XDocument.Parse(hierarchyXml).Root;
        if (root is null) return Array.Empty<PageMatch>();

        var attributeName = useCreated ? "dateTime" : "lastModifiedTime";

        return DescendantsByLocalName(root, "Page")
            .Where(p => WithinRange(Attr(p, attributeName), start, end))
            .Select(p => new PageMatch(
                Id: Attr(p, "ID"),
                Title: CleanName(Attr(p, "name")),
                SectionId: NearestSectionId(p)))
            .ToList();
    }

    /// <summary>
    /// Extracts a lean, paginated list of pages from a section's hierarchy XML:
    /// id, title, page level, and last-modified time. <paramref name="offset"/> pages
    /// are skipped and at most <paramref name="limit"/> are returned (limit &lt;= 0 means
    /// "no limit"). Document order is preserved so paging is stable.
    /// </summary>
    public static IReadOnlyList<PageListEntry> ParsePageList(string hierarchyXml, int limit, int offset)
    {
        var root = XDocument.Parse(hierarchyXml).Root;
        if (root is null) return Array.Empty<PageListEntry>();

        IEnumerable<PageListEntry> pages = DescendantsByLocalName(root, "Page")
            .Select(p => new PageListEntry(
                Id: Attr(p, "ID"),
                Title: CleanName(Attr(p, "name")),
                Level: ParseInt(Attr(p, "pageLevel"), 1),
                LastModified: Attr(p, "lastModifiedTime")));

        if (offset > 0) pages = pages.Skip(offset);
        if (limit > 0) pages = pages.Take(limit);
        return pages.ToList();
    }

    /// <summary>
    /// Builds a depth-limited tree of the hierarchy (names and ids only).
    /// <paramref name="depth"/> counts levels of nodes returned BELOW the start point
    /// (1 = just the first level, 2 = + their children, …); values below 1 are treated
    /// as 1. Every nesting level counts as one level, INCLUDING section groups, so a
    /// section nested inside a section group is one level deeper than a section directly
    /// under a notebook. Only Notebook/SectionGroup/Section/Page elements are included.
    ///
    /// When <paramref name="startNodeId"/> is null/empty the start point is the document
    /// root, whose direct kind-children (the notebooks) are level 1. When it is set, the
    /// start point is the element carrying that ID wherever it sits in the returned
    /// wrapper, and its direct kind-children are level 1 — so depth is honoured relative
    /// to the start node regardless of how many section-group levels the wrapper nests
    /// above it. Returns an empty list when a requested start node is not found.
    /// </summary>
    public static IReadOnlyList<HierarchyNode> ParseHierarchyTree(
        string hierarchyXml, int depth, string? startNodeId = null)
    {
        var root = XDocument.Parse(hierarchyXml).Root;
        if (root is null) return Array.Empty<HierarchyNode>();

        var normalizedDepth = depth < 1 ? 1 : depth;

        if (string.IsNullOrEmpty(startNodeId))
            return BuildNodes(root, normalizedDepth);

        var anchor = root.DescendantsAndSelf()
            .FirstOrDefault(e =>
                Array.IndexOf(HierarchyKinds, e.Name.LocalName) >= 0 &&
                string.Equals(Attr(e, "ID"), startNodeId, StringComparison.OrdinalIgnoreCase));

        return anchor is null ? Array.Empty<HierarchyNode>() : BuildNodes(anchor, normalizedDepth);
    }

    /// <summary>
    /// Parses page search/hierarchy XML into ranked hits that carry the owning section
    /// and notebook (id + name). Optionally filters to a notebook and/or section by id,
    /// and to an inclusive date range on the created (<paramref name="useCreated"/>) or
    /// modified time. Results are ordered by title match quality — exact title first,
    /// then prefix, then substring, then the rest — and by title within each tier.
    /// </summary>
    public static IReadOnlyList<PageHit> ParsePageHits(
        string hierarchyXml, string query,
        string? notebookId = null, string? sectionId = null,
        DateTimeOffset? start = null, DateTimeOffset? end = null, bool useCreated = false,
        int limit = 0)
    {
        var root = XDocument.Parse(hierarchyXml).Root;
        if (root is null) return Array.Empty<PageHit>();

        var dateAttr = useCreated ? "dateTime" : "lastModifiedTime";
        var q = (query ?? "").Trim();

        var ranked = DescendantsByLocalName(root, "Page")
            .Select(p =>
            {
                var section = p.Ancestors().FirstOrDefault(a => a.Name.LocalName == "Section");
                var notebook = p.Ancestors().FirstOrDefault(a => a.Name.LocalName == "Notebook");
                return new
                {
                    Hit = new PageHit(
                        Id: Attr(p, "ID"),
                        Title: CleanName(Attr(p, "name")),
                        LastModified: Attr(p, dateAttr),
                        SectionId: section is null ? "" : Attr(section, "ID"),
                        SectionName: section is null ? "" : CleanName(Attr(section, "name")),
                        NotebookId: notebook is null ? "" : Attr(notebook, "ID"),
                        NotebookName: notebook is null ? "" : CleanName(Attr(notebook, "name")),
                        SectionGroupPath: GroupPath(section, notebook)),
                    Date = ParseDateOrNull(Attr(p, dateAttr)),
                };
            })
            .Where(x => string.IsNullOrEmpty(notebookId)
                || string.Equals(x.Hit.NotebookId, notebookId, StringComparison.OrdinalIgnoreCase))
            .Where(x => string.IsNullOrEmpty(sectionId)
                || string.Equals(x.Hit.SectionId, sectionId, StringComparison.OrdinalIgnoreCase))
            .Where(x => WithinOptionalRange(x.Date, start, end))
            .Select(x => new { x.Hit, Rank = RankTitle(x.Hit.Title, q) })
            .OrderBy(x => x.Rank)
            .ThenBy(x => x.Hit.Title, StringComparer.OrdinalIgnoreCase)
            .Select(x => x.Hit);

        return limit > 0 ? ranked.Take(limit).ToList() : ranked.ToList();
    }

    private static readonly string[] HierarchyKinds =
        { "Notebook", "SectionGroup", "Section", "Page" };

    /// <summary>Recursively builds hierarchy nodes from a parent's direct kind-children, bounded by depth.</summary>
    private static IReadOnlyList<HierarchyNode> BuildNodes(XElement parent, int remainingDepth)
    {
        if (remainingDepth < 1) return Array.Empty<HierarchyNode>();

        var nodes = new List<HierarchyNode>();
        foreach (var child in parent.Elements()
                     .Where(e => Array.IndexOf(HierarchyKinds, e.Name.LocalName) >= 0))
        {
            var kids = BuildNodes(child, remainingDepth - 1);
            nodes.Add(new HierarchyNode(
                Type: child.Name.LocalName,
                Id: Attr(child, "ID"),
                Name: CleanName(Attr(child, "name")),
                Children: kids.Count > 0 ? kids : null,
                Level: child.Name.LocalName == "Page" && ParseInt(Attr(child, "pageLevel"), 1) > 1
                    ? ParseInt(Attr(child, "pageLevel"), 1)
                    : null));
        }
        return nodes;
    }

    /// <summary>Names of the section groups between a notebook and a section, joined " / "; null when the section sits directly in the notebook.</summary>
    private static string? GroupPath(XElement? section, XElement? notebook)
    {
        if (section is null) return null;
        var groups = section.Ancestors()
            .TakeWhile(a => !ReferenceEquals(a, notebook))
            .Where(a => a.Name.LocalName == "SectionGroup")
            .Select(a => CleanName(Attr(a, "name")))
            .Reverse()
            .ToList();
        return groups.Count == 0 ? null : string.Join(" / ", groups);
    }

    private static string FoldForSearch(string value)
    {
        var d = (value ?? "").Normalize(System.Text.NormalizationForm.FormD);
        var sb = new System.Text.StringBuilder(d.Length);
        foreach (var c in d)
            if (System.Globalization.CharUnicodeInfo.GetUnicodeCategory(c) != UnicodeCategory.NonSpacingMark) sb.Append(c);
        return sb.ToString().ToLowerInvariant();
    }

    /// <summary>
    /// Finds notebooks / section groups / sections whose NAME matches <paramref name="query"/> (case- and accent-insensitive
    /// substring; exact first, then prefix, then substring). <paramref name="kinds"/> holds element names (Notebook,
    /// SectionGroup, Section). When <paramref name="startNodeId"/> is set only descendants of that node are searched.
    /// Recycle-bin groups are skipped. Names are matched as stored (a literal "^J" stays).
    /// </summary>
    public static NodeSearchResult FindNodes(
        string hierarchyXml, string query, IReadOnlyCollection<string> kinds, string? startNodeId, int limit)
    {
        var root = XDocument.Parse(hierarchyXml).Root;
        var q = FoldForSearch((query ?? "").Trim());
        if (root is null || q.Length == 0) return new NodeSearchResult(0, false, Array.Empty<NodeHit>());

        var found = new List<(int Rank, NodeHit Hit)>();
        var scoped = string.IsNullOrEmpty(startNodeId);

        void Walk(XElement parent, List<string> path, bool inScope)
        {
            foreach (var child in parent.Elements().Where(e => e.Name.LocalName is "Notebook" or "SectionGroup" or "Section"))
            {
                if (string.Equals(Attr(child, "isRecycleBin"), "true", StringComparison.OrdinalIgnoreCase)) continue;
                var kind = child.Name.LocalName;
                var name = CleanName(Attr(child, "name"));
                var here = new List<string>(path) { name };
                var childScope = inScope || string.Equals(Attr(child, "ID"), startNodeId, StringComparison.OrdinalIgnoreCase);
                if (inScope && kinds.Contains(kind))
                {
                    var f = FoldForSearch(name);
                    var rank = f == q ? 0 : f.StartsWith(q, StringComparison.Ordinal) ? 1 : f.Contains(q, StringComparison.Ordinal) ? 2 : 3;
                    if (rank < 3)
                        found.Add((rank, new NodeHit(kind, Attr(child, "ID"), name, string.Join(" / ", here))));
                }
                Walk(child, here, childScope);
            }
        }
        Walk(root, new List<string>(), scoped);

        var ordered = found.OrderBy(x => x.Rank).ThenBy(x => x.Hit.Path, StringComparer.OrdinalIgnoreCase).Select(x => x.Hit).ToList();
        var take = limit > 0 ? ordered.Take(limit).ToList() : ordered;
        return new NodeSearchResult(ordered.Count, take.Count < ordered.Count, take);
    }

    /// <summary>
    /// Replaces real control characters (e.g. an actual line feed) in a node name with a space so compact output
    /// stays on one line. A literal "^J" is NOT touched: live OneNote data showed such a name is stored that way
    /// (raw XML attribute and file path both contain it), so it is the section's true name (D14, closed by design).
    /// Raw get_hierarchy XML and ids are never altered.
    /// </summary>
    internal static string CleanName(string name)
    {
        if (string.IsNullOrEmpty(name)) return name ?? "";
        var sb = new System.Text.StringBuilder(name.Length);
        foreach (var c in name) sb.Append(char.IsControl(c) ? ' ' : c);
        return System.Text.RegularExpressions.Regex.Replace(sb.ToString(), @"\s{2,}", " ").Trim();
    }

    /// <summary>Scores a title against the query: 0 exact, 1 prefix, 2 substring, 3 otherwise.</summary>
    private static int RankTitle(string title, string query)
    {
        if (string.IsNullOrEmpty(query)) return 3;
        var t = title ?? "";
        if (string.Equals(t, query, StringComparison.OrdinalIgnoreCase)) return 0;
        if (t.StartsWith(query, StringComparison.OrdinalIgnoreCase)) return 1;
        if (t.Contains(query, StringComparison.OrdinalIgnoreCase)) return 2;
        return 3;
    }

    /// <summary>Parses an OneNote ISO-8601 timestamp, or returns null when absent/unparseable.</summary>
    private static DateTimeOffset? ParseDateOrNull(string value)
    {
        if (string.IsNullOrEmpty(value)) return null;
        return DateTimeOffset.TryParse(
            value, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out var when)
            ? when
            : (DateTimeOffset?)null;
    }

    /// <summary>Inclusive range test with optional open bounds; a null date fails any set bound.</summary>
    private static bool WithinOptionalRange(DateTimeOffset? when, DateTimeOffset? start, DateTimeOffset? end)
    {
        if (start is null && end is null) return true;
        if (when is null) return false;
        if (start is not null && when < start) return false;
        if (end is not null && when > end) return false;
        return true;
    }

    /// <summary>Parses an integer attribute value, returning <paramref name="fallback"/> when absent/invalid.</summary>
    private static int ParseInt(string value, int fallback) =>
        int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var n) ? n : fallback;

    /// <summary>
    /// Returns true when the OneNote ISO-8601 timestamp parses and falls within the
    /// inclusive range. Missing or unparseable timestamps return false.
    /// </summary>
    private static bool WithinRange(string value, DateTimeOffset start, DateTimeOffset end)
    {
        if (string.IsNullOrEmpty(value)) return false;
        if (!DateTimeOffset.TryParse(
                value, CultureInfo.InvariantCulture,
                DateTimeStyles.RoundtripKind, out var when))
            return false;
        return when >= start && when <= end;
    }

    /// <summary>Enumerates the element and its descendants whose LocalName matches.</summary>
    private static IEnumerable<XElement> DescendantsByLocalName(XElement root, string localName) =>
        root.DescendantsAndSelf().Where(e => e.Name.LocalName == localName);

    /// <summary>Reads an attribute by local name; attributes here carry no namespace.</summary>
    private static string Attr(XElement element, string localName) =>
        element.Attribute(localName)?.Value ?? "";

    /// <summary>Parses an attribute as a boolean; absent or unrecognised values are false.</summary>
    private static bool AttrBool(XElement element, string localName)
    {
        var value = element.Attribute(localName)?.Value;
        return string.Equals(value, "true", StringComparison.OrdinalIgnoreCase) || value == "1";
    }

    /// <summary>Returns the ID of the closest ancestor Section, or "" when none.</summary>
    private static string NearestSectionId(XElement page)
    {
        var section = page.Ancestors().FirstOrDefault(a => a.Name.LocalName == "Section");
        return section is null ? "" : Attr(section, "ID");
    }
}
