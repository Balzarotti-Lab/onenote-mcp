using System.ComponentModel;
using System.Globalization;
using System.Runtime.Versioning;
using System.Text.Json;
using ModelContextProtocol.Server;
using OneNoteMcp.Interop;
using OneNoteMcp.Model;

namespace OneNoteMcp.Tools;

/// <summary>
/// Read-only tools that surface the OneNote hierarchy: listing notebooks,
/// returning raw hierarchy XML for a node, and searching for pages.
/// </summary>
[McpServerToolType]
[SupportedOSPlatform("windows")]
public static class HierarchyTools
{
    [McpServerTool(Name = "onenote_list_notebooks")]
    [Description("Lists all open OneNote notebooks with their object IDs, names, paths, and flags.")]
    public static string ListNotebooks(
        [Description("OneNote version token: 2007, 2010, 2013, 2016, an Office major (12/14/16), or a CLSID.")] string version) =>
        ToolVersion.Guarded(version, Capability.GetHierarchy, s =>
            JsonSerializer.Serialize(HierarchyParser.ParseNotebooks(
                s.GetHierarchy("", OneNoteScope.HsNotebooks, OneNoteXmlSchema.Xs2013))));

    [McpServerTool(Name = "onenote_get_hierarchy")]
    [Description("Returns raw OneNote hierarchy XML for a node ID at the given scope (notebooks|sections|pages).")]
    public static string GetHierarchy(
        [Description("OneNote version token: 2007, 2010, 2013, 2016, an Office major (12/14/16), or a CLSID.")] string version,
        [Description("OneNote object ID of the start node; empty string for the root.")] string nodeId,
        [Description("Scope: notebooks, sections, or pages.")] string scope) =>
        ToolVersion.Guarded(version, Capability.GetHierarchy, s =>
            s.GetHierarchy(nodeId ?? "", MapScope(scope), OneNoteXmlSchema.Xs2013));

    [McpServerTool(Name = "onenote_find_pages")]
    [Description("Searches OneNote for pages matching a query; returns matching pages with id, title, and section id.")]
    public static string FindPages(
        [Description("OneNote version token: 2007, 2010, 2013, 2016, an Office major (12/14/16), or a CLSID.")] string version,
        [Description("Search query text.")] string query) =>
        ToolVersion.Guarded(version, Capability.FindPages, s =>
            JsonSerializer.Serialize(HierarchyParser.ParsePages(
                s.FindPages(query, OneNoteXmlSchema.Xs2013))));

    [McpServerTool(Name = "onenote_find_pages_by_date")]
    [Description("Finds pages whose created or modified date falls within a range; returns matching pages with id, title, and section id.")]
    public static string FindPagesByDate(
        [Description("OneNote version token: 2007, 2010, 2013, 2016, an Office major (12/14/16), or a CLSID.")] string version,
        [Description("Start of the range (inclusive), ISO 8601, e.g. 2024-01-01 or 2024-01-01T00:00:00Z.")] string startDate,
        [Description("End of the range (inclusive), ISO 8601. Optional; defaults to now (UTC).")] string? endDate = null,
        [Description("OneNote object ID of a notebook to scope the search to; empty string searches all notebooks.")] string? notebookId = null,
        [Description("Which date to filter on: 'created' or 'modified'. Default 'modified'.")] string dateField = "modified") =>
        ToolVersion.Guarded(version, Capability.GetHierarchy, s =>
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
                HierarchyParser.ParsePagesByDate(xml, start, end, useCreated));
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
