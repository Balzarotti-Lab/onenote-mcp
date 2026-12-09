using System.ComponentModel;
using System.Runtime.Versioning;
using System.Xml.Linq;
using ModelContextProtocol.Server;
using OneNoteMcp.Interop;
using OneNoteMcp.Model;

namespace OneNoteMcp.Tools;

/// <summary>
/// Write tools that create, update, and delete OneNote pages. Per the project's
/// "no guardrails on destructive ops" decision these apply changes without a
/// conflict check; update payloads are validated for shape before the COM call.
/// </summary>
[McpServerToolType]
[SupportedOSPlatform("windows")]
public static class PageWriteTools
{
    private const string Ns2013 =
        "http://schemas.microsoft.com/office/onenote/2013/onenote";
    private const string Ns2007 =
        "http://schemas.microsoft.com/office/onenote/2007/onenote";

    [McpServerTool(Name = "onenote_create_page")]
    [Description(
        "Creates a new (blank) page in a section and optionally sets its title; returns the new page's object ID. " +
        "To add body content, follow with onenote_update_page (write the page XML). version is required.")]
    public static string CreatePage(
        [Description("OneNote version token: 2007, 2010, 2013, 2016, an Office major (12/14/16), or a CLSID.")] string version,
        [Description("OneNote object ID of the section to create the page in.")] string sectionId,
        [Description("Optional page title.")] string? title = null) =>
        ToolVersion.Guarded(version, Capability.CreateNewPage, (s, major) =>
        {
            var pageId = s.CreateNewPage(sectionId);
            if (!string.IsNullOrEmpty(title))
            {
                // v12 (2007) is schema-locked to the 2007 namespace/schema; everything
                // else uses 2013. Emitting the wrong namespace makes the 2007 COM server
                // reject the title write (0x80042001), orphaning an Untitled page.
                var schema = major == 12 ? OneNoteXmlSchema.Xs2007 : OneNoteXmlSchema.Xs2013;
                try
                {
                    s.UpdatePageContent(BuildTitleXml(pageId, title, major), schema);
                }
                catch
                {
                    // Keep create+title atomic: a failed title write must not leave an
                    // orphan page behind. Best-effort delete, then surface the original error.
                    try { s.DeleteHierarchy(pageId); } catch { /* best-effort cleanup */ }
                    throw;
                }
            }
            return pageId;
        });

    [McpServerTool(Name = "onenote_update_page")]
    [Description(
        "Writes full OneNote page XML back to a page, applying the changes it carries. The write path for edits: first read " +
        "the raw XML with onenote_get_page, modify it, then send it here. Note the COM XML cannot express table cell spans " +
        "or floating-object layout, and ink is not writable as text. version is required.")]
    public static string UpdatePage(
        [Description("OneNote version token: 2007, 2010, 2013, 2016, an Office major (12/14/16), or a CLSID.")] string version,
        [Description("Full OneNote page XML (root <one:Page> carrying the page ID) to write.")] string pageXml) =>
        ToolVersion.Guarded(version, Capability.UpdatePageContent, s =>
        {
            PageXmlValidator.Validate(pageXml);
            s.UpdatePageContent(pageXml, OneNoteXmlSchema.Xs2013);
            return "{\"updated\":true}";
        });

    [McpServerTool(Name = "onenote_append_to_table_cell")]
    [Description(
        "Appends text as new paragraph(s) at the end of ONE table cell, editing only that cell on the server (you send just the new text; " +
        "the rest of the page is untouched; the table itself is re-sent with all its cells and ids). Tables containing images, attachments, ink or nested tables are refused. Finds the row whose first cell starts with rowLabel (case-insensitive; rows with an empty first cell are " +
        "continuation rows and are never matched) and the column whose first-row header equals columnHeader. Newlines in text become separate paragraphs; an empty cell " +
        "is filled without a blank first line. Fails WITHOUT writing if there is no table, or the row/column is missing or matches more than once. " +
        "Returns {pageId, table, row, column, cell:[lines of the cell after the edit, nested lines indented]}. Prefer this over onenote_update_page for adding a line to a table. version is required.")]
    public static string AppendToTableCell(
        [Description("OneNote version token: 2007, 2010, 2013, 2016, an Office major (12/14/16), or a CLSID.")] string version,
        [Description("OneNote object ID of the page holding the table.")] string pageId,
        [Description("Text the row's first cell must start with, e.g. \"2026-12-07\". Must match exactly one row.")] string rowLabel,
        [Description("Header text of the target column (first row of the table), e.g. \"To do\". Must match exactly one column.")] string columnHeader,
        [Description("Text to append. Newlines create separate paragraphs.")] string text) =>
        ToolVersion.Guarded(version, Capability.UpdatePageContent, s =>
        {
            var before = s.GetPageContent(pageId, PageInfoMapper.MapDetail("basic"), OneNoteXmlSchema.Xs2013);
            // Throws CellAppendException (surfaced as the tool result) before any write.
            var plan = TableCellEditor.Plan(before, rowLabel, columnHeader, text);

            var beforeCells = TableCellEditor.AllCellTexts(before);
            s.UpdatePageContent(plan.UpdateXml, OneNoteXmlSchema.Xs2013);

            var after = s.GetPageContent(pageId, PageInfoMapper.MapDetail("basic"), OneNoteXmlSchema.Xs2013);
            var afterCells = TableCellEditor.AllCellTexts(after);
            var cell = TableCellEditor.FindCell(after, plan.TableIndex, plan.RowIndex, plan.ColumnIndex);
            var changed = beforeCells.Count == afterCells.Count
                ? Enumerable.Range(0, beforeCells.Count).Count(i => beforeCells[i] != afterCells[i])
                : -1;
            var restored = false;
            if (changed != 1)
            {
                // Something other than the one target cell changed: put the original table back and say so.
                s.UpdatePageContent(plan.RestoreXml, OneNoteXmlSchema.Xs2013);
                var again = TableCellEditor.AllCellTexts(s.GetPageContent(pageId, PageInfoMapper.MapDetail("basic"), OneNoteXmlSchema.Xs2013));
                restored = again.SequenceEqual(beforeCells);
                throw new InvalidOperationException(
                    $"The edit changed {changed} cells instead of 1 (cell count {beforeCells.Count} -> {afterCells.Count}). " +
                    (restored ? "The original table was restored and verified." : "Restoring the original table could NOT be verified; check the page in OneNote (page history/undo)."));
            }
            return System.Text.Json.JsonSerializer.Serialize(new
            {
                pageId,
                table = plan.TableIndex,
                row = plan.RowIndex,
                column = plan.ColumnIndex,
                cell = cell == null ? new List<string>() : TableCellEditor.CellLines(cell),
                cellsChanged = changed
            }, CompactPageParser.SerializerOptions);
        });

    [McpServerTool(Name = "onenote_move_page")]
    [Description(
        "Moves a page (with its subpages) into another section, in any section group or notebook, using OneNote's native move: the page content (text, tables, tags, images, ink, attachments) is not copied, " +
        "and nothing is deleted. The page gets a NEW page ID (the old one stops working); the moved pages are appended at the end of the target section. Subpages: if the page has subpages (the pages directly below it with a deeper level) " +
        "they are moved along with it, in order, keeping their levels, never left behind; moving a subpage moves only that page and its own subpages. " +
        "Returns {oldPageId, pageId, title, level, sectionId, sectionPath, subpages:[{pageId,title,level}]} and fails with an error (page left where it was) if the target is not a section, is the page's current section, or the result cannot be confirmed. " +
        "Find the target with onenote_find_nodes. version is required.")]
    public static string MovePage(
        [Description("OneNote version token: 2007, 2010, 2013, 2016, an Office major (12/14/16), or a CLSID.")] string version,
        [Description("OneNote object ID of the page to move.")] string pageId,
        [Description("OneNote object ID of the destination section (from onenote_find_nodes or onenote_list_hierarchy).")] string targetSectionId) =>
        ToolVersion.Guarded(version, Capability.UpdateHierarchy, (s, major) =>
        {
            var schema = major == 12 ? OneNoteXmlSchema.Xs2007 : OneNoteXmlSchema.Xs2013;
            var ns = major == 12 ? Ns2007 : Ns2013;

            var targetSelf = XDocument.Parse(s.GetHierarchy(targetSectionId, OneNoteScope.HsSelf, schema)).Root!;
            if (targetSelf.Name.LocalName != "Section")
                throw new InvalidOperationException($"targetSectionId is a {targetSelf.Name.LocalName}, not a Section. Nothing was moved.");
            var sourceSectionId = s.GetHierarchyParent(pageId);
            if (string.Equals(sourceSectionId, targetSectionId, StringComparison.Ordinal))
                throw new InvalidOperationException("The page is already in that section. Nothing was moved.");

            var sourcePages = PageMovePlanner.ParseSectionPages(s.GetHierarchy(sourceSectionId, OneNoteScope.HsPages, schema));
            var group = PageMovePlanner.PageWithSubpages(sourcePages, pageId);
            var targetBefore = PageMovePlanner.ParseSectionPages(s.GetHierarchy(targetSectionId, OneNoteScope.HsPages, schema));

            s.UpdateHierarchy(PageMovePlanner.BuildMoveXml(ns, targetSectionId, group), schema);

            var targetAfter = PageMovePlanner.ParseSectionPages(s.GetHierarchy(targetSectionId, OneNoteScope.HsPages, schema));
            var tail = PageMovePlanner.FindMovedTail(targetAfter, group);
            if (targetAfter.Count != targetBefore.Count + group.Count || tail == null)
                throw new InvalidOperationException(
                    $"OneNote accepted the move but the target section does not show the expected {group.Count} page(s) at its end (before {targetBefore.Count}, after {targetAfter.Count}). " +
                    "Check both sections in OneNote before retrying; no page was deleted.");

            // Full path: notebook / section groups / section.
            var names = new List<string>();
            var id = targetSectionId;
            for (var i = 0; i < 12 && !string.IsNullOrEmpty(id); i++)
            {
                var self = XDocument.Parse(s.GetHierarchy(id, OneNoteScope.HsSelf, schema)).Root!;
                names.Add(HierarchyParser.CleanName((string?)self.Attribute("name") ?? ""));
                if (self.Name.LocalName == "Notebook") break;
                try { id = s.GetHierarchyParent(id); } catch { break; }
            }
            names.Reverse();

            return System.Text.Json.JsonSerializer.Serialize(new
            {
                oldPageId = pageId,
                pageId = tail[0].Id,
                title = tail[0].Title,
                level = tail[0].Level,
                sectionId = targetSectionId,
                sectionPath = string.Join(" / ", names),
                subpages = tail.Skip(1).Select(t => new { pageId = t.Id, title = t.Title, level = t.Level }).ToList(),
            }, CompactPageParser.SerializerOptions);
        });

    [McpServerTool(Name = "onenote_delete_page")]
    [Description("Deletes a OneNote page by its object ID.")]
    public static string DeletePage(
        [Description("OneNote version token: 2007, 2010, 2013, 2016, an Office major (12/14/16), or a CLSID.")] string version,
        [Description("OneNote object ID of the page to delete.")] string pageId) =>
        ToolVersion.Guarded(version, Capability.DeleteHierarchy, s =>
        {
            s.DeleteHierarchy(pageId);
            return "{\"deleted\":true}";
        });

    /// <summary>
    /// Builds minimal page XML that sets just the title for a page ID. Built with
    /// System.Xml.Linq so the title text is auto-escaped against XML injection.
    /// </summary>
    internal static string BuildTitleXml(string pageId, string title, int major)
    {
        XNamespace one = major == 12 ? Ns2007 : Ns2013;
        var page = new XElement(one + "Page",
            new XAttribute(XNamespace.Xmlns + "one", one.NamespaceName),
            new XAttribute("ID", pageId),
            new XElement(one + "Title",
                new XElement(one + "OE",
                    new XElement(one + "T", title))));

        return page.ToString(SaveOptions.DisableFormatting);
    }
}
