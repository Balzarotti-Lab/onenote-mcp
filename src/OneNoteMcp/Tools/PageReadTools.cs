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
    [Description(
        "Returns RAW OneNote page XML. Large (often 20-200 KB, mostly metadata and OCR boxes). " +
        "For READING a page, use onenote_get_page_structured (≈10x smaller); use this only to prepare XML edits " +
        "that you will write back with onenote_update_page. version is optional (auto-detected).")]
    public static string GetPage(
        [Description("OneNote object ID of the page.")] string pageId,
        [Description("Detail level: basic, selection, binaryData, fileType, or all.")] string detail,
        [Description("OneNote version token: 2007, 2010, 2013, 2016, an Office major, or a CLSID. Optional; auto-detected when omitted.")] string? version = null) =>
        ToolVersion.GuardedAuto(version, Capability.GetPageContent, s =>
            s.GetPageContent(pageId, PageInfoMapper.MapDetail(detail), OneNoteXmlSchema.Xs2013));

    [McpServerTool(Name = "onenote_get_page_structured")]
    [Description(
        "ROUTING: the main way to READ a page — call after onenote_find_pages; if the result has a hint or {\"kind\":\"ink\"}, " +
        "follow it to onenote_render_page. Returns a page as compact JSON (text, headings, lists, tables, image handles) — " +
        "typically ~10x smaller than onenote_get_page. By default it OMITS empty paragraphs/rows, author/timestamps, and " +
        "OCR text. Table cells are strings (multi-paragraph cells joined by \\n); a cell is an object only when it holds " +
        "non-text content. Images appear as img: handles, not pixels — fetch pixels only when needed with " +
        "onenote_get_binary_page_content. `unsupported` items are content the reader cannot convert to text; if one has " +
        "{\"kind\":\"ink\"} the page is handwriting and its text is NOT here (a top-level `hint` says so) — render it with " +
        "onenote_render_page. A page with no content at all is flagged \"empty\":true. On handwriting-heavy pages pass " +
        "collapseInk=true to replace the many ink-only outlines with one aggregated ink item. version is optional (auto-detected).")]
    public static string GetPageStructured(
        [Description("OneNote object ID of the page.")] string pageId,
        [Description("Detail level: compact (default) or full (adds objectId, author, and timestamps to items).")] string detail = "compact",
        [Description("When true, joined OCR text is attached to images. Good for text screenshots, but WEAK on charts/plots (often only tick numbers, no axis titles) and garbled on complex screenshots — for those, fetch the image with onenote_get_binary_page_content and view it. Per-word OCR boxes are never emitted. Default false.")] bool includeOcr = false,
        [Description("When true, empty paragraphs and empty table rows are retained (layout-faithful). Default false.")] bool keepEmpty = false,
        [Description("Maximum number of items to emit; the result is marked truncated when exceeded. Default 2000.")] int maxItems = 2000,
        [Description("OneNote version token. Optional; auto-detected when omitted.")] string? version = null,
        [Description("When true, outlines that contain only ink/handwriting are dropped and replaced by ONE aggregated {\"type\":\"unsupported\",\"kind\":\"ink\",\"count\"} item (no per-outline positions). Much smaller on handwriting pages; mixed text+ink outlines are kept. Default false.")] bool collapseInk = false) =>
        ToolVersion.GuardedAuto(version, Capability.GetPageContent, s =>
        {
            // Fetch with detail="fileType" (structure + CallbackIDs) and NOT binaryData: the
            // binaryData flag inlines image bytes into <one:Data> and suppresses <one:CallbackID>,
            // which would leave image handles unresolvable. Structural XML (outlines, OEs, images
            // with CallbackID, tables) is returned regardless of these flags.
            var xml = s.GetPageContent(pageId, PageInfoMapper.MapDetail("fileType"), OneNoteXmlSchema.Xs2013);
            var page = CompactPageParser.ParsePage(xml, includeOcr, maxItems, detail, keepEmpty, collapseInk);
            return JsonSerializer.Serialize(page, CompactPageParser.SerializerOptions);
        });

    [McpServerTool(Name = "onenote_get_page_info")]
    [Description(
        "Returns just a page's summary metadata (id, title, timestamps, author, level) as small JSON — no body. " +
        "Cheap; use when you only need the title/timestamps, not onenote_get_page_structured's full content. " +
        "version is optional (auto-detected).")]
    public static string GetPageInfo(
        [Description("OneNote object ID of the page.")] string pageId,
        [Description("OneNote version token. Optional; auto-detected when omitted.")] string? version = null) =>
        ToolVersion.GuardedAuto(version, Capability.GetPageContent, s =>
        {
            var xml = s.GetPageContent(pageId, PageInfoMapper.MapDetail("basic"), OneNoteXmlSchema.Xs2013);
            return JsonSerializer.Serialize(PageInfoMapper.ParseMetadata(xml));
        });
}
