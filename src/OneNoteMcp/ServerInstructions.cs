namespace OneNoteMcp;

/// <summary>
/// The MCP server <c>instructions</c> string advertised to clients at connect time
/// (via <c>McpServerOptions.ServerInstructions</c>). It teaches an agent how to use the
/// OneNote tools efficiently: which reader to prefer, how images and ink are handled,
/// and which operations are slow or destructive. Kept under ~400 words and referencing
/// tools by their current names — a test asserts it is non-empty and names key tools, so
/// a rename cannot silently leave this guidance stale.
/// </summary>
public static class ServerInstructions
{
    /// <summary>The instructions text shown by an MCP client when it connects.</summary>
    public const string Text =
        "ROUTING (the usual path): onenote_find_pages to locate a page → onenote_get_page_structured to read it → " +
        "onenote_render_page only if it is ink or you need exact layout → onenote_get_binary_page_content only to view a " +
        "specific image. find_pages already returns each hit's sectionId, so you rarely need a separate hierarchy call.\n\n" +

        "This server exposes Microsoft OneNote (Windows desktop, via COM) to agents. On reading/navigation " +
        "tools `version` is optional — auto-detected; pass it only to target a specific version.\n\n" +

        "Getting started: call onenote_ping to confirm the server is up and see which OneNote is detected. " +
        "Map structure cheaply with onenote_list_notebooks, then onenote_list_hierarchy (depth 1-3, names + ids) " +
        "or onenote_list_pages (one section). To find a page use onenote_find_pages: it searches ALL open " +
        "notebooks and can return unrelated hits, so pass notebookId/sectionId to scope it or limit to cap hits. " +
        "Exact-title matches rank first, and each hit carries its notebook and section name. For date windows use " +
        "onenote_find_pages_by_date.\n\n" +

        "Reading a page: use onenote_get_page_structured, NOT onenote_get_page. It returns compact JSON about " +
        "10x smaller and by default omits empty paragraphs/rows, author/timestamps, and OCR. Table cells are strings " +
        "(multi-paragraph cells joined by \\n). Images are returned as handles (\"img:...\") — copy a handle VERBATIM, " +
        "including any {..}{..} suffix. Fetch pixels only when you must look at an image, with " +
        "onenote_get_binary_page_content (the img: handle carries the pageId, so pageId is optional there); downscale " +
        "with maxDimension to save tokens. OCR (includeOcr=true, off by default) is fine for text screenshots but WEAK " +
        "on charts/plots and garbled on complex screenshots — for those, fetch and view the image instead.\n\n" +

        "Check `unsupported`, `hint`, and `warnings` in every result. If the page has {\"kind\":\"ink\"} items, the " +
        "content is handwriting and its text is NOT in the output (the `hint` field says so): render the page with " +
        "onenote_render_page and look at the image. Never report an ink page as empty. On big pages use maxItems and " +
        "check `truncated`. Use detail=\"full\" only when you need authors, timestamps, or object ids.\n\n" +

        "Writing/structure: read raw XML with onenote_get_page, edit it, and write it back with " +
        "onenote_update_page. The COM XML does not expose table cell spans or floating-object layout, and ink is " +
        "never converted to text.\n\n" +

        "Costs and cautions: publish/export operations (onenote_render_page, onenote_export_pdf) are slow " +
        "(seconds per page) and OneNote can wedge when they are hammered — do not loop them. Destructive tools " +
        "(onenote_delete_page, onenote_delete_node, onenote_delete_page_content, onenote_merge_sections, " +
        "onenote_convert_section) change or remove data and need explicit user intent.";
}
