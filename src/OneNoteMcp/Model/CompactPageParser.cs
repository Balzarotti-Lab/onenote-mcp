using System.Globalization;
using System.Net;
using System.Text;
using System.Text.Json.Serialization;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace OneNoteMcp.Model;

// Compact structured-read schema inspired by noelroehrig/onenote (MIT); reimplemented
// from scratch in C#. See docs/structured-read-design.md for the full schema rationale.

// ─── Output records ─────────────────────────────────────────────────────────────

/// <summary>A page reduced to a compact, token-efficient structure (see design doc §2.2).</summary>
public sealed class CompactPage
{
    [JsonPropertyName("id")] public string Id { get; init; } = "";
    [JsonPropertyName("title")] public string Title { get; init; } = "";
    [JsonPropertyName("level")] public int Level { get; init; } = 1;
    [JsonPropertyName("outlines")] public IReadOnlyList<CompactOutline> Outlines { get; init; } = Array.Empty<CompactOutline>();
    [JsonPropertyName("truncated")] public bool Truncated { get; init; }
}

/// <summary>A single OneNote text-box (<c>one:Outline</c>) with its layout and ordered items.</summary>
public sealed class CompactOutline
{
    [JsonPropertyName("position")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public CompactPosition? Position { get; init; }

    [JsonPropertyName("width")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public double? Width { get; init; }

    // Declared as object so System.Text.Json serializes each element by its runtime
    // type (polymorphic items) without a $type discriminator.
    [JsonPropertyName("items")] public IReadOnlyList<object> Items { get; init; } = Array.Empty<object>();
}

/// <summary>An (x, y) layout position in OneNote points.</summary>
public sealed class CompactPosition
{
    [JsonPropertyName("x")] public double X { get; init; }
    [JsonPropertyName("y")] public double Y { get; init; }
}

/// <summary>Marker for every compact item; all implementors carry a <c>type</c> discriminator.</summary>
public interface ICompactItem
{
    [JsonPropertyName("type")]
    [JsonPropertyOrder(-100)]
    string Type { get; }
}

/// <summary>Optional per-item provenance, emitted only under <c>detail="full"</c>.</summary>
public abstract class CompactItemBase : ICompactItem
{
    [JsonPropertyName("type")][JsonPropertyOrder(-100)] public abstract string Type { get; }

    [JsonPropertyName("objectId")]
    [JsonPropertyOrder(100)]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public string? ObjectId { get; set; }

    [JsonPropertyName("author")]
    [JsonPropertyOrder(101)]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public string? Author { get; set; }

    [JsonPropertyName("lastModified")]
    [JsonPropertyOrder(102)]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public string? LastModified { get; set; }
}

/// <summary>A plain paragraph of text (inline styling flattened; links as markdown).</summary>
public sealed class ParagraphItem : CompactItemBase
{
    public override string Type => "paragraph";
    [JsonPropertyName("text")] public string Text { get; init; } = "";
}

/// <summary>A heading resolved from the page's QuickStyleDef table; level 1-6.</summary>
public sealed class HeadingItem : CompactItemBase
{
    public override string Type => "heading";
    [JsonPropertyName("level")] public int Level { get; init; }
    [JsonPropertyName("text")] public string Text { get; init; } = "";
}

/// <summary>A bulleted or numbered list item, with indent depth and optional number.</summary>
public sealed class ListItem : CompactItemBase
{
    public override string Type => "list_item";
    [JsonPropertyName("list")] public string List { get; init; } = "bullet";
    [JsonPropertyName("indent")] public int Indent { get; init; }
    [JsonPropertyName("text")] public string Text { get; init; } = "";

    [JsonPropertyName("number")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public int? Number { get; init; }
}

/// <summary>An image referenced by handle (pixels fetched on demand); OCR is opt-in.</summary>
public sealed class ImageItem : CompactItemBase
{
    public override string Type => "image";
    [JsonPropertyName("handle")] public string Handle { get; init; } = "";
    [JsonPropertyName("layout")] public string Layout { get; init; } = "inline";

    [JsonPropertyName("width")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public double? Width { get; init; }

    [JsonPropertyName("height")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public double? Height { get; init; }

    [JsonPropertyName("alt")] public string Alt { get; init; } = "";

    [JsonPropertyName("ocr")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public string? Ocr { get; init; }
}

/// <summary>A table; cells hold nested item arrays so they can contain any content.</summary>
public sealed class TableItem : CompactItemBase
{
    public override string Type => "table";
    [JsonPropertyName("columns")] public int Columns { get; init; }
    [JsonPropertyName("has_header")] public bool HasHeader { get; init; }
    [JsonPropertyName("rows")] public IReadOnlyList<CompactRow> Rows { get; init; } = Array.Empty<CompactRow>();
}

/// <summary>A table row of cells.</summary>
public sealed class CompactRow
{
    [JsonPropertyName("cells")] public IReadOnlyList<CompactCell> Cells { get; init; } = Array.Empty<CompactCell>();
}

/// <summary>A table cell holding an ordered list of nested items.</summary>
public sealed class CompactCell
{
    [JsonPropertyName("items")] public IReadOnlyList<object> Items { get; init; } = Array.Empty<object>();
}

/// <summary>An embedded file attachment referenced by handle.</summary>
public sealed class AttachmentItem : CompactItemBase
{
    public override string Type => "attachment";
    [JsonPropertyName("handle")] public string Handle { get; init; } = "";
    [JsonPropertyName("name")] public string Name { get; init; } = "";

    [JsonPropertyName("mime")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public string? Mime { get; init; }
}

/// <summary>A construct that cannot be represented as text (ink, audio, video, unknown).</summary>
public sealed class UnsupportedItem : CompactItemBase
{
    public override string Type => "unsupported";
    [JsonPropertyName("kind")] public string Kind { get; init; } = "unknown";
}

// ─── Parser ─────────────────────────────────────────────────────────────────────

/// <summary>
/// Pure, COM-free parser that converts raw OneNote page XML into the compact
/// structured schema. Matches by element/attribute LocalName so it is agnostic to
/// the schema namespace (OneNote 2007/2010/2013 differ only by namespace URI).
/// </summary>
public static class CompactPageParser
{
    /// <summary>Tracks the running item count against the cap and records truncation.</summary>
    private sealed class Budget
    {
        private readonly int _limit;
        public bool Truncated { get; private set; }
        public Budget(int limit) => _limit = limit < 0 ? 0 : limit;

        /// <summary>Reserves room for one more item; false (and sets Truncated) when the cap is hit.</summary>
        public bool TryTake()
        {
            if (Count >= _limit) { Truncated = true; return false; }
            Count++;
            return true;
        }
        public int Count { get; private set; }
    }

    /// <summary>
    /// Parses a OneNote page XML document into a <see cref="CompactPage"/>.
    /// </summary>
    /// <param name="pageXml">Raw page XML (typically fetched with detail="all").</param>
    /// <param name="includeOcr">When true, joined OCR text is attached to images (never per-word boxes).</param>
    /// <param name="maxItems">Upper bound on total items; the result is marked truncated when hit.</param>
    /// <param name="detail">"compact" (default) or "full" (adds objectId/author/timestamp to items).</param>
    public static CompactPage ParsePage(string pageXml, bool includeOcr, int maxItems, string detail = "compact")
    {
        var root = XDocument.Parse(pageXml).Root
            ?? throw new ArgumentException("Page XML has no root element.", nameof(pageXml));

        var full = string.Equals(detail, "full", StringComparison.OrdinalIgnoreCase);
        var styles = ParseQuickStyles(root);
        var budget = new Budget(maxItems);

        var outlines = new List<CompactOutline>();
        foreach (var outline in TopLevelOutlines(root))
        {
            if (budget.Truncated) break;
            outlines.Add(BuildOutline(outline, styles, includeOcr, full, budget));
        }

        return new CompactPage
        {
            Id = Attr(root, "ID"),
            Title = Title(root),
            Level = ParseInt(Attr(root, "pageLevel")) ?? 1,
            Outlines = outlines,
            Truncated = budget.Truncated,
        };
    }

    // ── Hierarchy walking ─────────────────────────────────────────────────────

    /// <summary>Outlines not nested inside another outline (page-level text boxes).</summary>
    private static IEnumerable<XElement> TopLevelOutlines(XElement root) =>
        Descendants(root, "Outline").Where(o => !HasAncestor(o, "Outline"));

    private static CompactOutline BuildOutline(
        XElement outline, IReadOnlyDictionary<int, string> styles, bool includeOcr, bool full, Budget budget)
    {
        var items = new List<ICompactItem>();
        foreach (var children in DirectChildren(outline, "OEChildren"))
            WalkOeChildren(children, 0, styles, includeOcr, full, budget, items);

        var position = DirectChildren(outline, "Position").FirstOrDefault();
        var size = DirectChildren(outline, "Size").FirstOrDefault();

        return new CompactOutline
        {
            Position = position is null
                ? null
                : new CompactPosition { X = ParseDouble(Attr(position, "x")) ?? 0, Y = ParseDouble(Attr(position, "y")) ?? 0 },
            Width = size is null ? null : ParseDouble(Attr(size, "width")),
            Items = items,
        };
    }

    /// <summary>Walks the OEs directly under an OEChildren container at a given indent depth.</summary>
    private static void WalkOeChildren(
        XElement oeChildren, int indent, IReadOnlyDictionary<int, string> styles,
        bool includeOcr, bool full, Budget budget, List<ICompactItem> sink)
    {
        foreach (var oe in DirectChildren(oeChildren, "OE"))
        {
            if (budget.Truncated) return;
            ProcessOe(oe, indent, styles, includeOcr, full, budget, sink);
        }
    }

    /// <summary>Emits the item(s) for one OE, then recurses into any nested OEChildren.</summary>
    private static void ProcessOe(
        XElement oe, int indent, IReadOnlyDictionary<int, string> styles,
        bool includeOcr, bool full, Budget budget, List<ICompactItem> sink)
    {
        var item = BuildItem(oe, indent, styles, includeOcr, full, budget);
        if (item is not null)
        {
            if (!budget.TryTake()) return;
            if (full) ApplyProvenance(item, oe);
            sink.Add(item);
        }

        // Nested OEChildren represent indented sub-content (sub-lists, grouped paras).
        foreach (var nested in DirectChildren(oe, "OEChildren"))
        {
            if (budget.Truncated) return;
            WalkOeChildren(nested, indent + 1, styles, includeOcr, full, budget, sink);
        }
    }

    /// <summary>Resolves a single OE to its compact item, or null when it only groups children.</summary>
    private static ICompactItem? BuildItem(
        XElement oe, int indent, IReadOnlyDictionary<int, string> styles,
        bool includeOcr, bool full, Budget budget)
    {
        // Ink first — an ink OE carries no usable text.
        if (DirectChildren(oe, "InkDrawing").Any() || DirectChildren(oe, "InkParagraph").Any()
            || DirectChildren(oe, "InkWord").Any())
            return new UnsupportedItem { Kind = "ink" };

        var image = DirectChildren(oe, "Image").FirstOrDefault();
        if (image is not null) return BuildImage(image, includeOcr);

        var table = DirectChildren(oe, "Table").FirstOrDefault();
        if (table is not null) return BuildTable(table, styles, includeOcr, full, budget);

        var file = DirectChildren(oe, "InsertedFile").FirstOrDefault()
                   ?? DirectChildren(oe, "MediaFile").FirstOrDefault();
        if (file is not null) return BuildAttachment(file);

        var media = DirectChildren(oe, "MediaIndex").FirstOrDefault();
        if (media is not null) return new UnsupportedItem { Kind = "media" };

        // Text-bearing OE (paragraph / heading / list item).
        var text = ExtractText(oe);
        var list = DirectChildren(oe, "List").FirstOrDefault();
        if (list is not null)
            return BuildListItem(list, indent, text);

        if (text.Length == 0 && !DirectChildren(oe, "T").Any())
            return null; // Pure grouping OE: no own item, children handled by caller.

        var styleName = ResolveStyleName(oe, styles);
        var headingLevel = HeadingLevel(styleName);
        return headingLevel is int level
            ? new HeadingItem { Level = level, Text = text }
            : new ParagraphItem { Text = text };
    }

    private static ListItem BuildListItem(XElement list, int indent, string text)
    {
        var number = DirectChildren(list, "Number").FirstOrDefault();
        if (number is not null)
        {
            return new ListItem
            {
                List = "number",
                Indent = indent,
                Text = text,
                Number = ParseInt(Attr(number, "n")) ?? ParseLeadingInt(Attr(number, "text")),
            };
        }
        return new ListItem { List = "bullet", Indent = indent, Text = text };
    }

    private static ImageItem BuildImage(XElement image, bool includeOcr)
    {
        var callbackId = DirectChildren(image, "CallbackID").FirstOrDefault() is { } cb
            ? Attr(cb, "callbackID")
            : "";
        var size = DirectChildren(image, "Size").FirstOrDefault();
        var floating = DirectChildren(image, "Position").Any();

        string? ocr = null;
        if (includeOcr)
        {
            // Join only OCRText values; per-word OCRToken boxes are never emitted.
            var parts = Descendants(image, "OCRText")
                .Select(t => t.Value.Trim())
                .Where(s => s.Length > 0)
                .ToArray();
            if (parts.Length > 0) ocr = string.Join(" ", parts);
        }

        return new ImageItem
        {
            Handle = $"img:{callbackId}",
            Layout = floating ? "floating" : "inline",
            Width = size is null ? null : ParseDouble(Attr(size, "width")),
            Height = size is null ? null : ParseDouble(Attr(size, "height")),
            Alt = Attr(image, "alt"),
            Ocr = ocr,
        };
    }

    private static TableItem BuildTable(
        XElement table, IReadOnlyDictionary<int, string> styles, bool includeOcr, bool full, Budget budget)
    {
        var columnDefs = DirectChildren(table, "Columns").FirstOrDefault();
        var declaredColumns = columnDefs is null ? 0 : DirectChildren(columnDefs, "Column").Count();

        var rows = new List<CompactRow>();
        var maxCells = 0;
        foreach (var row in DirectChildren(table, "Row"))
        {
            var cells = new List<CompactCell>();
            foreach (var cell in DirectChildren(row, "Cell"))
            {
                var cellItems = new List<ICompactItem>();
                foreach (var children in DirectChildren(cell, "OEChildren"))
                    WalkOeChildren(children, 0, styles, includeOcr, full, budget, cellItems);
                cells.Add(new CompactCell { Items = cellItems });
            }
            maxCells = Math.Max(maxCells, cells.Count);
            rows.Add(new CompactRow { Cells = cells });
            if (budget.Truncated) break;
        }

        return new TableItem
        {
            Columns = declaredColumns > 0 ? declaredColumns : maxCells,
            HasHeader = AttrBool(table, "hasHeaderRow"),
            Rows = rows,
        };
    }

    private static AttachmentItem BuildAttachment(XElement file)
    {
        var callbackId = DirectChildren(file, "CallbackID").FirstOrDefault() is { } cb
            ? Attr(cb, "callbackID")
            : "";
        var name = Attr(file, "preferredName");
        if (name.Length == 0) name = Attr(file, "fileName");
        return new AttachmentItem
        {
            Handle = $"file:{callbackId}",
            Name = name,
            Mime = GuessMime(name),
        };
    }

    /// <summary>Copies OneNote provenance attributes onto a full-detail item.</summary>
    private static void ApplyProvenance(ICompactItem item, XElement oe)
    {
        if (item is not CompactItemBase b) return;
        var objectId = Attr(oe, "objectID");
        var author = Attr(oe, "author");
        var modified = Attr(oe, "lastModifiedTime");
        b.ObjectId = objectId.Length == 0 ? null : objectId;
        b.Author = author.Length == 0 ? null : author;
        b.LastModified = modified.Length == 0 ? null : modified;
    }

    // ── Text extraction ───────────────────────────────────────────────────────

    /// <summary>Concatenates an OE's own <c>one:T</c> runs and flattens inline HTML.</summary>
    private static string ExtractText(XElement oe)
    {
        var raw = string.Concat(DirectChildren(oe, "T").Select(t => t.Value));
        return FlattenInlineHtml(raw);
    }

    private static readonly Regex AnchorRegex = new(
        "<a\\b[^>]*?href\\s*=\\s*(?:\"([^\"]*)\"|'([^']*)')[^>]*>(.*?)</a>",
        RegexOptions.IgnoreCase | RegexOptions.Singleline | RegexOptions.Compiled);

    private static readonly Regex TagRegex = new("<[^>]+>", RegexOptions.Compiled);

    /// <summary>
    /// Flattens inline HTML to plain text, preserving links as <c>[text](url)</c>
    /// markdown. All other tags (bold, italic, span, …) are stripped; entities decoded.
    /// </summary>
    internal static string FlattenInlineHtml(string input)
    {
        if (string.IsNullOrEmpty(input)) return "";

        // Links → markdown. Inner HTML of the anchor is stripped to plain text.
        var withLinks = AnchorRegex.Replace(input, m =>
        {
            var url = m.Groups[1].Success ? m.Groups[1].Value : m.Groups[2].Value;
            var inner = TagRegex.Replace(m.Groups[3].Value, "");
            inner = WebUtility.HtmlDecode(inner).Trim();
            url = WebUtility.HtmlDecode(url).Trim();
            return $"[{inner}]({url})";
        });

        var stripped = TagRegex.Replace(withLinks, "");
        return WebUtility.HtmlDecode(stripped).Trim();
    }

    // ── QuickStyle resolution ──────────────────────────────────────────────────

    /// <summary>Builds the page's quick-style index→name table (e.g. 1→"h1").</summary>
    private static IReadOnlyDictionary<int, string> ParseQuickStyles(XElement root)
    {
        var map = new Dictionary<int, string>();
        foreach (var def in Descendants(root, "QuickStyleDef"))
        {
            var index = ParseInt(Attr(def, "index"));
            var name = Attr(def, "name");
            if (index is int i && name.Length > 0) map[i] = name;
        }
        return map;
    }

    /// <summary>Resolves an OE's quick-style name via its quickStyleIndex, or "" when none.</summary>
    private static string ResolveStyleName(XElement oe, IReadOnlyDictionary<int, string> styles)
    {
        var idx = ParseInt(Attr(oe, "quickStyleIndex"));
        return idx is int i && styles.TryGetValue(i, out var name) ? name : "";
    }

    private static readonly Regex HeadingRegex = new("^h([1-6])$", RegexOptions.IgnoreCase | RegexOptions.Compiled);

    /// <summary>Returns the heading level for an "h1".."h6" style name, else null.</summary>
    private static int? HeadingLevel(string styleName)
    {
        var m = HeadingRegex.Match(styleName);
        return m.Success ? int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture) : null;
    }

    // ── Small helpers ──────────────────────────────────────────────────────────

    private static string Title(XElement page)
    {
        var title = Descendants(page, "Title").FirstOrDefault();
        var text = title is null ? null : Descendants(title, "T").FirstOrDefault()?.Value;
        var resolved = string.IsNullOrEmpty(text) ? Attr(page, "name") : FlattenInlineHtml(text);
        return resolved.Trim();
    }

    private static IEnumerable<XElement> Descendants(XElement root, string localName) =>
        root.Descendants().Where(e => e.Name.LocalName == localName);

    private static IEnumerable<XElement> DirectChildren(XElement parent, string localName) =>
        parent.Elements().Where(e => e.Name.LocalName == localName);

    private static bool HasAncestor(XElement element, string localName) =>
        element.Ancestors().Any(a => a.Name.LocalName == localName);

    private static string Attr(XElement element, string localName) =>
        element.Attribute(localName)?.Value ?? "";

    private static bool AttrBool(XElement element, string localName)
    {
        var v = element.Attribute(localName)?.Value;
        return string.Equals(v, "true", StringComparison.OrdinalIgnoreCase) || v == "1";
    }

    private static int? ParseInt(string value) =>
        int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var n) ? n : null;

    private static int? ParseLeadingInt(string value)
    {
        var digits = new string(value.TakeWhile(char.IsDigit).ToArray());
        return digits.Length > 0 ? int.Parse(digits, CultureInfo.InvariantCulture) : null;
    }

    private static double? ParseDouble(string value) =>
        double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var d) ? d : null;

    private static string? GuessMime(string name)
    {
        var dot = name.LastIndexOf('.');
        if (dot < 0 || dot == name.Length - 1) return null;
        var ext = name[(dot + 1)..].ToLowerInvariant();
        return ext switch
        {
            "pdf" => "application/pdf",
            "doc" => "application/msword",
            "docx" => "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            "xls" => "application/vnd.ms-excel",
            "xlsx" => "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            "ppt" => "application/vnd.ms-powerpoint",
            "pptx" => "application/vnd.openxmlformats-officedocument.presentationml.presentation",
            "txt" => "text/plain",
            "csv" => "text/csv",
            "zip" => "application/zip",
            "png" => "image/png",
            "jpg" or "jpeg" => "image/jpeg",
            "gif" => "image/gif",
            _ => null,
        };
    }
}
