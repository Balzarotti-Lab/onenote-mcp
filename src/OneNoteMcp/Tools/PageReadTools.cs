using System.ComponentModel;
using System.Runtime.Versioning;
using System.Text.Json;
using ModelContextProtocol.Server;
using OneNoteMcp.Interop;
using OneNoteMcp.Model;

namespace OneNoteMcp.Tools;

/// <summary>
/// Read-only tools that return the content and summary metadata of a OneNote page.
/// </summary>
[McpServerToolType]
[SupportedOSPlatform("windows")]
public static class PageReadTools
{
    [McpServerTool(Name = "onenote_get_page")]
    [Description("Returns the OneNote page XML for a page ID at the requested detail level.")]
    public static string GetPage(
        [Description("OneNote version token: 2007, 2010, 2013, 2016, an Office major (12/14/16), or a CLSID.")] string version,
        [Description("OneNote object ID of the page.")] string pageId,
        [Description("Detail level: basic, selection, binaryData, fileType, or all.")] string detail) =>
        ToolVersion.Guarded(version, Capability.GetPageContent, s =>
            s.GetPageContent(pageId, PageInfoMapper.MapDetail(detail), OneNoteXmlSchema.Xs2013));

    [McpServerTool(Name = "onenote_get_page_structured")]
    [Description("Returns a page as compact JSON — typically 10x smaller than onenote_get_page. Text, headings, lists, tables, and image handles. Use this for reading; use onenote_get_page for raw-XML edits.")]
    public static string GetPageStructured(
        [Description("OneNote version token: 2007, 2010, 2013, 2016, an Office major (12/14/16), or a CLSID.")] string version,
        [Description("OneNote object ID of the page.")] string pageId,
        [Description("Detail level: compact (default) or full (adds objectId, author, and timestamps to items).")] string detail = "compact",
        [Description("When true, joined OCR text is attached to images. Per-word OCR boxes are never emitted. Default false.")] bool includeOcr = false,
        [Description("When true, empty paragraphs and empty table rows are retained (layout-faithful). Default false.")] bool keepEmpty = false,
        [Description("Maximum number of items to emit; the result is marked truncated when exceeded. Default 2000.")] int maxItems = 2000) =>
        ToolVersion.Guarded(version, Capability.GetPageContent, s =>
        {
            // Fetch with detail="fileType" (structure + CallbackIDs) and NOT binaryData: the
            // binaryData flag inlines image bytes into <one:Data> and suppresses <one:CallbackID>,
            // which would leave image handles unresolvable. Structural XML (outlines, OEs, images
            // with CallbackID, tables) is returned regardless of these flags.
            var xml = s.GetPageContent(pageId, PageInfoMapper.MapDetail("fileType"), OneNoteXmlSchema.Xs2013);
            var page = CompactPageParser.ParsePage(xml, includeOcr, maxItems, detail, keepEmpty);
            return JsonSerializer.Serialize(page, CompactPageParser.SerializerOptions);
        });

    [McpServerTool(Name = "onenote_get_page_info")]
    [Description("Returns summary metadata (id, title, timestamps, author, level) for a OneNote page.")]
    public static string GetPageInfo(
        [Description("OneNote version token: 2007, 2010, 2013, 2016, an Office major (12/14/16), or a CLSID.")] string version,
        [Description("OneNote object ID of the page.")] string pageId) =>
        ToolVersion.Guarded(version, Capability.GetPageContent, s =>
        {
            var xml = s.GetPageContent(pageId, PageInfoMapper.MapDetail("basic"), OneNoteXmlSchema.Xs2013);
            return JsonSerializer.Serialize(PageInfoMapper.ParseMetadata(xml));
        });
}
