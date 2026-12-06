using System.ComponentModel;
using System.Globalization;
using System.Runtime.Versioning;
using System.Text.Json;
using ModelContextProtocol.Server;
using OneNoteMcp.Interop;
using OneNoteMcp.Model;

namespace OneNoteMcp.Tools;

/// <summary>
/// Read-only tools that surface the OneNote hierarchy: listing notebooks and pages,
/// returning a depth-limited tree or raw hierarchy XML for a node, and searching for
/// pages. All of these accept an optional <c>version</c> (auto-detected when omitted).
/// </summary>
[McpServerToolType]
[SupportedOSPlatform("windows")]
public static class HierarchyTools
{
    /// <summary>
    /// JSON options for the compact nav payloads: camelCase keys (consistent with the
    /// other tools' lowercase fields) and null properties omitted, so e.g. a hierarchy
    /// node with no children is just {"type","id","name"} rather than carrying
    /// "children":null noise.
    /// </summary>
    private static readonly JsonSerializerOptions NavJson = new()
    {
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        DefaultIgnoreCondition = System.Text.Json.Serialization.JsonIgnoreCondition.WhenWritingNull,
    };

    [McpServerTool(Name = "onenote_list_notebooks")]
    [Description(
        "Lists all open notebooks as compact JSON (id, name, path, lastModified, flags). Small. " +
        "Start here to discover notebook ids, then onenote_list_hierarchy or onenote_list_pages to drill down. " +
        "version is optional (auto-detected).")]
    public static string ListNotebooks(
        [Description("OneNote version token: 2007, 2010, 2013, 2016, an Office major, or a CLSID. Optional; auto-detected when omitted.")] string? version = null) =>
        ToolVersion.GuardedAuto(version, Capability.GetHierarchy, s =>
            JsonSerializer.Serialize(HierarchyParser.ParseNotebooks(
                s.GetHierarchy("", OneNoteScope.HsNotebooks, OneNoteXmlSchema.Xs2013)), NavJson));

    [McpServerTool(Name = "onenote_list_pages")]
    [Description(
        "Lists the pages of ONE section as compact JSON [{id,title,level,lastModified}], with limit/offset paging. " +
        "Small and cheap — prefer this over onenote_get_hierarchy when you just need a section's pages. " +
        "Usually followed by onenote_get_page_structured to read a page. version is optional (auto-detected).")]
    public static string ListPages(
        [Description("OneNote object ID of the section whose pages to list.")] string sectionId,
        [Description("OneNote version token. Optional; auto-detected when omitted.")] string? version = null,
        [Description("Maximum number of pages to return. Default 100; 0 or less means no limit.")] int limit = 100,
        [Description("Number of pages to skip from the start, for paging. Default 0.")] int offset = 0) =>
        ToolVersion.GuardedAuto(version, Capability.GetHierarchy, s =>
        {
            if (string.IsNullOrWhiteSpace(sectionId))
                throw new ArgumentException("sectionId is required.", nameof(sectionId));
            var xml = s.GetHierarchy(sectionId, OneNoteScope.HsPages, OneNoteXmlSchema.Xs2013);
            return JsonSerializer.Serialize(HierarchyParser.ParsePageList(xml, limit, offset), NavJson);
        });

    [McpServerTool(Name = "onenote_list_hierarchy")]
    [Description(
        "Returns a depth-limited tree of the hierarchy as compact JSON (names + ids only), much smaller than " +
        "onenote_get_hierarchy's raw XML. Each nesting level counts as ONE level, INCLUDING section groups, and depth " +
        "is the number of levels returned below the start point; nodes deeper than depth are never returned. From the " +
        "root (no startNodeId): depth 1 = notebooks, 2 = + their sections/section groups, 3 = + the next level (pages " +
        "under a section, or a section nested inside a section group). With startNodeId set, depth counts levels below " +
        "THAT node (e.g. a section at depth 1 returns its pages). Sub-pages carry \"level\" (2 or 3); a page without it is top-level. " +
        "Use to map structure cheaply before drilling in. " +
        "version is optional (auto-detected).")]
    public static string ListHierarchy(
        [Description("OneNote version token. Optional; auto-detected when omitted.")] string? version = null,
        [Description("Levels below the start point to return; every nesting level (notebook, section group, section, page) counts as one. From the root: 1 = notebooks, 2 = + sections/section groups, 3 = + the next level. Default 2. Clamped to 1..3.")] int depth = 2,
        [Description("OneNote object ID to start from; empty string for the whole hierarchy root.")] string? startNodeId = null) =>
        ToolVersion.GuardedAuto(version, Capability.GetHierarchy, s =>
        {
            var clamped = depth < 1 ? 1 : (depth > 3 ? 3 : depth);
            var hasStart = !string.IsNullOrEmpty(startNodeId);
            // From a start node, fetch the full subtree (pages scope) so depth counted
            // from that node can reach pages even when the node is a section; the parser
            // then trims to depth. From the whole-hierarchy root, fetch only as deep as
            // requested to stay cheap.
            var scope = hasStart
                ? OneNoteScope.HsPages
                : clamped switch
                {
                    1 => OneNoteScope.HsNotebooks,
                    2 => OneNoteScope.HsSections,
                    _ => OneNoteScope.HsPages,
                };
            var xml = s.GetHierarchy(startNodeId ?? "", scope, OneNoteXmlSchema.Xs2013);
            return JsonSerializer.Serialize(
                HierarchyParser.ParseHierarchyTree(xml, clamped, startNodeId), NavJson);
        });

    [McpServerTool(Name = "onenote_get_hierarchy")]
    [Description(
        "Returns RAW OneNote hierarchy XML for a node at a scope (notebooks|sections|pages). Verbose. " +
        "For reading structure prefer onenote_list_hierarchy / onenote_list_pages (compact JSON); use this only when " +
        "you need the raw XML. version is optional (auto-detected).")]
    public static string GetHierarchy(
        [Description("OneNote object ID of the start node; empty string for the root.")] string nodeId,
        [Description("Scope: notebooks, sections, or pages.")] string scope,
        [Description("OneNote version token. Optional; auto-detected when omitted.")] string? version = null) =>
        ToolVersion.GuardedAuto(version, Capability.GetHierarchy, s =>
            s.GetHierarchy(nodeId ?? "", MapScope(scope), OneNoteXmlSchema.Xs2013));

    [McpServerTool(Name = "onenote_find_pages")]
    [Description(
        "ROUTING: start here to locate a page, THEN read it with onenote_get_page_structured (then onenote_render_page for ink). " +
        "Searches OneNote for pages by title/content and returns compact JSON hits with notebook AND section names " +
        "(plus sectionGroupPath when the section is inside a group, so same-titled pages are distinguishable) and each hit's sectionId — " +
        "so you rarely need a separate hierarchy call. For common titles, first get a sectionId with onenote_find_nodes and scope with it. " +
        "Searches ALL open notebooks by default and can return unrelated hits — pass notebookId or sectionId to scope it, " +
        "or limit to cap the number of hits. Exact-title matches are ranked first. Optional startDate/endDate filter by " +
        "modified (or created) date. version is optional (auto-detected).")]
    public static string FindPages(
        [Description("Search query text (typically a page title).")] string query,
        [Description("OneNote version token. Optional; auto-detected when omitted.")] string? version = null,
        [Description("Optional notebook object ID to scope the search to.")] string? notebookId = null,
        [Description("Optional section object ID to scope the search to (narrower than notebookId).")] string? sectionId = null,
        [Description("Optional start of a date filter (inclusive), ISO 8601, e.g. 2026-01-01.")] string? startDate = null,
        [Description("Optional end of a date filter (inclusive), ISO 8601. Requires startDate.")] string? endDate = null,
        [Description("Which date the filter applies to: 'created' or 'modified'. Default 'modified'.")] string dateField = "modified",
        [Description("Optional max number of hits to return (ranked best-first). 0 or less means no limit. Use e.g. 3 to cut noise from an unscoped search.")] int limit = 0) =>
        ToolVersion.GuardedAuto(version, Capability.FindPages, s =>
        {
            // Scope the native search to the NOTEBOOK at most, never the section: when the
            // native FindPages is rooted at a section, OneNote returns a section-rooted XML
            // fragment with no <Notebook> ancestor, so every hit's notebookId/notebookName
            // came back empty (D4). Scoping to the notebook (or the whole hierarchy) keeps
            // the <Notebook> wrapper; the parser's sectionId filter then narrows to the
            // section, giving the same precise hits WITH notebook info.
            var startNode = !string.IsNullOrWhiteSpace(notebookId) ? notebookId! : "";

            DateTimeOffset? start = null, end = null;
            if (!string.IsNullOrWhiteSpace(startDate))
            {
                start = ParseDate(startDate!, nameof(startDate));
                end = string.IsNullOrWhiteSpace(endDate)
                    ? DateTimeOffset.UtcNow
                    : ParseDate(endDate!, nameof(endDate));
                if (end < start)
                    throw new ArgumentException(
                        $"endDate '{end:O}' must not be earlier than startDate '{start:O}'.", nameof(endDate));
            }
            else if (!string.IsNullOrWhiteSpace(endDate))
            {
                throw new ArgumentException("endDate was given without startDate.", nameof(endDate));
            }

            var useCreated = MapDateField(dateField);
            var xml = s.FindPages(query, OneNoteXmlSchema.Xs2013, startNode);
            return JsonSerializer.Serialize(HierarchyParser.ParsePageHits(
                xml, query, notebookId, sectionId, start, end, useCreated, limit), NavJson);
        });

    [McpServerTool(Name = "onenote_find_nodes")]
    [Description(
        "Finds notebooks, section groups and SECTIONS by NAME (not pages — use onenote_find_pages for pages). " +
        "Case- and accent-insensitive substring match; exact names rank first. Returns compact JSON " +
        "{totalMatches, truncated, hits:[{type,id,name,path}]} where path is the full chain (e.g. \"Notebook / Group / Section\") " +
        "so same-named sections in different places are distinguishable. Cheap (names only, no pages). " +
        "Use a returned id to scope other tools: sectionId/notebookId for onenote_find_pages, sectionId for onenote_list_pages, " +
        "startNodeId for onenote_list_hierarchy. If truncated is true, narrow the query or raise limit. version is optional (auto-detected).")]
    public static string FindNodes(
        [Description("Name text to look for (substring).")] string query,
        [Description("OneNote version token. Optional; auto-detected when omitted.")] string? version = null,
        [Description("Comma-separated kinds to search: notebook, sectionGroup, section. Default: all three.")] string? types = null,
        [Description("Optional object ID of a notebook or section group; only nodes inside it are searched.")] string? startNodeId = null,
        [Description("Max hits to return (best-first). Default 20; 0 or less means no limit.")] int limit = 20) =>
        ToolVersion.GuardedAuto(version, Capability.GetHierarchy, s =>
        {
            if (string.IsNullOrWhiteSpace(query))
                throw new ArgumentException("query must not be empty.", nameof(query));
            var kinds = new HashSet<string>();
            foreach (var t in (types ?? "notebook,sectionGroup,section")
                         .Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
            {
                kinds.Add(t.ToLowerInvariant() switch
                {
                    "notebook" => "Notebook",
                    "sectiongroup" => "SectionGroup",
                    "section" => "Section",
                    _ => throw new ArgumentException(
                        $"Unknown type '{t}'. Use notebook, sectionGroup, section (comma-separated).", nameof(types)),
                });
            }
            var xml = s.GetHierarchy("", OneNoteScope.HsSections, OneNoteXmlSchema.Xs2013);
            return JsonSerializer.Serialize(
                HierarchyParser.FindNodes(xml, query, kinds, startNodeId, limit), NavJson);
        });

    [McpServerTool(Name = "onenote_find_pages_by_date")]
    [Description(
        "Finds pages whose created or modified date falls within a range; returns compact JSON (id, title, section id). " +
        "Scope with notebookId to avoid scanning everything. For title search prefer onenote_find_pages. " +
        "version is optional (auto-detected).")]
    public static string FindPagesByDate(
        [Description("Start of the range (inclusive), ISO 8601, e.g. 2024-01-01 or 2024-01-01T00:00:00Z.")] string startDate,
        [Description("End of the range (inclusive), ISO 8601. Optional; defaults to now (UTC).")] string? endDate = null,
        [Description("OneNote object ID of a notebook to scope the search to; empty string searches all notebooks.")] string? notebookId = null,
        [Description("Which date to filter on: 'created' or 'modified'. Default 'modified'.")] string dateField = "modified",
        [Description("OneNote version token. Optional; auto-detected when omitted.")] string? version = null) =>
        ToolVersion.GuardedAuto(version, Capability.GetHierarchy, s =>
        {
            var start = ParseDate(startDate, nameof(startDate));
            var end = string.IsNullOrWhiteSpace(endDate)
                ? DateTimeOffset.UtcNow
                : ParseDate(endDate!, nameof(endDate));
            if (end < start)
                throw new ArgumentException(
                    $"endDate '{end:O}' must not be earlier than startDate '{start:O}'.", nameof(endDate));

            var useCreated = MapDateField(dateField);
            var xml = s.GetHierarchy(notebookId ?? "", OneNoteScope.HsPages, OneNoteXmlSchema.Xs2013);
            return JsonSerializer.Serialize(
                HierarchyParser.ParsePagesByDate(xml, start, end, useCreated), NavJson);
        });

    /// <summary>Parses a required ISO-8601 date/datetime argument, throwing a clear error on failure.</summary>
    private static DateTimeOffset ParseDate(string value, string paramName)
    {
        if (string.IsNullOrWhiteSpace(value))
            throw new ArgumentException($"{paramName} is required and must be a valid ISO 8601 date.", paramName);
        if (!DateTimeOffset.TryParse(
                value, CultureInfo.InvariantCulture,
                DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal, out var parsed))
            throw new ArgumentException(
                $"{paramName} '{value}' is not a valid ISO 8601 date. Expected e.g. 2024-01-01 or 2024-01-01T00:00:00Z.",
                paramName);
        return parsed;
    }

    /// <summary>Maps the caller-supplied date field name to a flag selecting creation vs. modification time.</summary>
    private static bool MapDateField(string dateField) => dateField?.ToLowerInvariant() switch
    {
        "created"  => true,
        "modified" => false,
        null or "" => false,
        _ => throw new ArgumentException(
            $"Unknown dateField '{dateField}'. Expected one of: created, modified.", nameof(dateField)),
    };

    /// <summary>Maps a caller-supplied scope name to its OneNote HierarchyScope value.</summary>
    private static int MapScope(string scope) => scope?.ToLowerInvariant() switch
    {
        "notebooks" => OneNoteScope.HsNotebooks,
        "sections"  => OneNoteScope.HsSections,
        "pages"     => OneNoteScope.HsPages,
        "self"      => OneNoteScope.HsSelf,
        "children"  => OneNoteScope.HsChildren,
        _ => throw new ArgumentException(
            $"Unknown scope '{scope}'. Expected one of: notebooks, sections, pages, self, children.", nameof(scope)),
    };
}
