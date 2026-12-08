using System.Net;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace OneNoteMcp.Model;

/// <summary>Result of planning a table-cell append: a minimal partial-page XML plus a description of the target.</summary>
public sealed record CellAppendPlan(string UpdateXml, int TableIndex, int RowIndex, int ColumnIndex, string RowText, string ColumnHeader, string RestoreXml);

/// <summary>
/// Pure, COM-free planner for "append text to one table cell". It never touches the rest of the page:
/// it builds a PARTIAL page update that re-sends only the one table paragraph (every row and cell, all objectIDs kept) with new
/// paragraphs added to one cell (or fills the cell's single empty paragraph). All failures throw
/// <see cref="CellAppendException"/> before any write happens.
/// </summary>
public static class TableCellEditor
{
    public sealed class CellAppendException : Exception
    {
        public CellAppendException(string message) : base(message + " Nothing was written; the page is unchanged.") { }
    }

    private static string Norm(string s) => Regex.Replace(s, @"\s+", " ").Trim();

    /// <summary>Visible text of a &lt;T&gt; (inline HTML flattened, entities decoded).</summary>
    public static string PlainText(string html)
    {
        var s = Regex.Replace(html ?? "", @"<br\s*/?>", "\n", RegexOptions.IgnoreCase);
        s = Regex.Replace(s, "<[^>]+>", "");
        return WebUtility.HtmlDecode(s).Replace(' ', ' ');
    }

    private static IEnumerable<XElement> Kids(XElement? e, string local) =>
        e == null ? Enumerable.Empty<XElement>() : e.Elements().Where(x => x.Name.LocalName == local);

    private static XElement? Kid(XElement? e, string local) => Kids(e, local).FirstOrDefault();

    /// <summary>Top-level paragraphs (OE) of a cell.</summary>
    private static List<XElement> CellParagraphs(XElement cell) => Kids(Kid(cell, "OEChildren"), "OE").ToList();

    /// <summary>Text of one OE (its own T children only, joined).</summary>
    private static string OeText(XElement oe) => string.Concat(Kids(oe, "T").Select(t => PlainText(t.Value)));

    /// <summary>Text of a cell: top-level paragraph texts joined by newline.</summary>
    public static string CellText(XElement cell) => string.Join("\n", CellParagraphs(cell).Select(OeText));

    /// <summary>All paragraph lines of a cell including nested ones, indented two spaces per level (for returning the new content).</summary>
    public static List<string> CellLines(XElement cell)
    {
        var lines = new List<string>();
        void Walk(XElement? children, int depth)
        {
            foreach (var oe in Kids(children, "OE"))
            {
                var t = OeText(oe);
                var bullet = Kid(oe, "List") != null ? "• " : "";
                if (t.Length > 0 || Kid(oe, "List") != null) lines.Add(new string(' ', depth * 2) + bullet + t);
                Walk(Kid(oe, "OEChildren"), depth + 1);
            }
        }
        Walk(Kid(cell, "OEChildren"), 0);
        return lines;
    }

    /// <summary>Finds the single (table,row,column) target and builds the partial update. Throws CellAppendException otherwise.</summary>
    public static CellAppendPlan Plan(string pageXml, string rowLabel, string columnHeader, string text)
    {
        if (string.IsNullOrWhiteSpace(rowLabel)) throw new CellAppendException("rowLabel must not be empty.");
        if (string.IsNullOrWhiteSpace(columnHeader)) throw new CellAppendException("columnHeader must not be empty.");
        if (string.IsNullOrEmpty(text)) throw new CellAppendException("text must not be empty.");

        XDocument doc;
        try { doc = XDocument.Parse(pageXml); }
        catch (Exception ex) { throw new CellAppendException("Page XML could not be parsed: " + ex.Message); }
        var page = doc.Root ?? throw new CellAppendException("Page XML has no root element.");

        var tables = page.Descendants().Where(e => e.Name.LocalName == "Table").ToList();
        if (tables.Count == 0) throw new CellAppendException("The page contains no table.");

        var wantedRow = Norm(rowLabel);
        var wantedCol = Norm(columnHeader);
        var matches = new List<(int t, int r, int c, XElement table, XElement row, XElement cell)>();
        var seenAnyColumn = false;
        for (var ti = 0; ti < tables.Count; ti++)
        {
            var rows = Kids(tables[ti], "Row").ToList();
            if (rows.Count == 0) continue;
            var headerCells = Kids(rows[0], "Cell").ToList();
            var cols = Enumerable.Range(0, headerCells.Count)
                .Where(i => string.Equals(Norm(CellText(headerCells[i])), wantedCol, StringComparison.OrdinalIgnoreCase)).ToList();
            if (cols.Count > 0) seenAnyColumn = true;
            if (cols.Count > 1) throw new CellAppendException($"Column header '{columnHeader}' matches {cols.Count} columns in table {ti + 1}; refusing to guess.");
            if (cols.Count == 0) continue;
            for (var ri = 1; ri < rows.Count; ri++)
            {
                var cells = Kids(rows[ri], "Cell").ToList();
                if (cells.Count == 0) continue;
                var first = Norm(CellText(cells[0]));
                if (first.Length == 0) continue; // continuation row: never a target
                if (first.StartsWith(wantedRow, StringComparison.OrdinalIgnoreCase))
                {
                    if (cols[0] >= cells.Count) throw new CellAppendException($"Row '{first}' has no cell in column '{columnHeader}'.");
                    matches.Add((ti, ri, cols[0], tables[ti], rows[ri], cells[cols[0]]));
                }
            }
        }

        if (!seenAnyColumn) throw new CellAppendException($"No table on the page has a header cell '{columnHeader}' in its first row.");
        if (matches.Count == 0) throw new CellAppendException($"No row whose first cell starts with '{rowLabel}' in a table with column '{columnHeader}'.");
        if (matches.Count > 1)
            throw new CellAppendException($"Row label '{rowLabel}' matches {matches.Count} rows ({string.Join("; ", matches.Select(m => $"table {m.t + 1} row {m.r + 1}"))}); use a more specific label.");

        var (tIdx, rIdx, cIdx, table, row, cell) = matches[0];
        var lines = text.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n').Select(l => l.TrimEnd()).ToList();
        while (lines.Count > 0 && lines[^1].Length == 0) lines.RemoveAt(lines.Count - 1);
        while (lines.Count > 0 && lines[0].Length == 0) lines.RemoveAt(0);
        if (lines.Count == 0) throw new CellAppendException("text contains no visible characters.");

        var ns = cell.Name.Namespace;
        var tableOe = table.Parent ?? throw new CellAppendException("Table has no parent paragraph.");
        var tableOeId = (string?)tableOe.Attribute("objectID");
        if (tableOeId == null)
            throw new CellAppendException("Page XML lacks an objectID for the table; read the page with onenote_get_page detail=basic or higher.");
        // OneNote treats a partial update of a table as a REPLACEMENT of the table's rows (verified live: sending one row deleted the rest),
        // so the whole table is re-sent with every objectID. Content OneNote would need binary data to restore is refused.
        var risky = table.Descendants().FirstOrDefault(e => e.Name.LocalName is "Image" or "InsertedFile" or "InkDrawing" or "MediaFile" or "Table" && e != table);
        if (risky != null)
            throw new CellAppendException($"The table contains a {risky.Name.LocalName} (image/attachment/ink/nested table), which this tool will not rewrite safely.");

        // Work on clones of the table paragraph: one to modify, one to restore from if the result looks wrong.
        var work = new XElement(tableOe);
        var workTable = work.Descendants().First(e => e.Name.LocalName == "Table");
        var workCell = Kids(Kids(workTable, "Row").ElementAt(rIdx), "Cell").ElementAt(cIdx);
        var workChildren = Kid(workCell, "OEChildren") ?? throw new CellAppendException("Target cell has no OEChildren.");
        var paras = CellParagraphs(cell);

        XElement NewOe(string line)
        {
            var oe = new XElement(ns + "OE");
            var style = paras.Select(p => (string?)p.Attribute("style")).LastOrDefault(st => !string.IsNullOrEmpty(st));
            if (style != null) oe.SetAttributeValue("style", style);
            oe.Add(new XElement(ns + "T", new XCData(WebUtility.HtmlEncode(line))));
            return oe;
        }

        // Empty cell (all paragraphs blank, no nested content): fill the first blank paragraph, append the rest.
        var onlyBlank = paras.Count > 0 && paras.All(p => OeText(p).Length == 0 && Kid(p, "OEChildren") == null && Kid(p, "List") == null);
        var linesToAdd = lines.ToList();
        if (onlyBlank)
        {
            var first = Kids(workChildren, "OE").First();
            foreach (var t in Kids(first, "T").ToList()) t.Remove();
            first.AddFirst(new XElement(ns + "T", new XCData(WebUtility.HtmlEncode(linesToAdd[0]))));
            linesToAdd.RemoveAt(0);
        }
        foreach (var l in linesToAdd) workChildren.Add(NewOe(l));

        var chain = new List<XElement>();
        for (var e = tableOe.Parent; e != null && e != page; e = e.Parent) chain.Add(e);
        chain.Reverse();
        string Wrap(XElement oe)
        {
            var root = new XElement(page.Name, new XAttribute("ID", (string?)page.Attribute("ID") ?? ""));
            // Tags used inside the resent table must be defined in the update too (else OneNote: 0x80042001 invalid XML, verified live).
            // QuickStyleDefs are deliberately NOT re-sent: re-sending them made OneNote append a duplicate definition on every edit.
            foreach (var def in page.Elements().Where(e => e.Name.LocalName == "TagDef")) root.Add(new XElement(def));
            XElement cursor = root;
            foreach (var anc in chain)
            {
                var sh = new XElement(anc.Name);
                if (anc.Attribute("objectID") is { } id) sh.SetAttributeValue("objectID", id.Value);
                cursor.Add(sh); cursor = sh;
            }
            cursor.Add(oe);
            return root.ToString(SaveOptions.DisableFormatting);
        }

        return new CellAppendPlan(Wrap(work), tIdx + 1, rIdx + 1, cIdx + 1, Norm(CellText(Kids(row, "Cell").First())), wantedCol, Wrap(new XElement(tableOe)));
    }

    /// <summary>Finds a cell by (table index, row index, column index), all 1-based, in page XML.</summary>
    public static XElement? FindCell(string pageXml, int table, int row, int column)
    {
        var page = XDocument.Parse(pageXml).Root!;
        var t = page.Descendants().Where(e => e.Name.LocalName == "Table").ElementAtOrDefault(table - 1);
        var r = Kids(t, "Row").ElementAtOrDefault(row - 1);
        return Kids(r, "Cell").ElementAtOrDefault(column - 1);
    }

    /// <summary>Flattened text of every cell in every table (before/after comparison helper).</summary>
    public static List<string> AllCellTexts(string pageXml) =>
        XDocument.Parse(pageXml).Root!.Descendants().Where(e => e.Name.LocalName == "Cell").Select(c => string.Join("\n", CellLines(c))).ToList();
}
