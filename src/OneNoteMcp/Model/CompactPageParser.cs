using System.Globalization;
using System.Net;
using System.Text.Encodings.Web;
using System.Text.Json;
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

    /// <summary>Page-level floating content that lives outside any outline (ink aggregates, floating images/files).</summary>
    [JsonPropertyName("items")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public IReadOnlyList<object>? Items { get; init; }

    /// <summary>Summary of anything skipped or not representable as text (kind → count). Absent when nothing was skipped.</summary>
    [JsonPropertyName("unsupported")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public IReadOnlyDictionary<string, int>? Unsupported { get; init; }

    /// <summary>
    /// A machine-actionable next-step hint, present only when the result alone is not
    /// enough to read the page — e.g. the page has ink/handwriting whose text is NOT in
    /// this JSON and must be viewed via onenote_render_page. Absent when the structured
    /// text is complete.
    /// </summary>
    [JsonPropertyName("hint")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public string? Hint { get; init; }

    /// <summary>
    /// True only when the page genuinely has no content at all (no text, images, ink or other
    /// objects). Absent otherwise, so non-empty pages serialize exactly as before. (D15)
    /// </summary>
    [JsonPropertyName("empty")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public bool? Empty { get; init; }

    [JsonPropertyName("truncated")] public bool Truncated { get; init; }

    [JsonPropertyName("truncatedReason")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public string? TruncatedReason { get; init; }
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

/// <summary>A bounding box in OneNote points (x, y = top-left; w, h = size).</summary>
public sealed class CompactBbox
{
    [JsonPropertyName("x")] public double X { get; init; }
    [JsonPropertyName("y")] public double Y { get; init; }
    [JsonPropertyName("w")] public double W { get; init; }
    [JsonPropertyName("h")] public double H { get; init; }
}

/// <summary>Pure marker for every compact item. The <c>type</c> discriminator lives on
/// <see cref="CompactItemBase"/> only, so each item serializes exactly one <c>type</c> key.</summary>
public interface ICompactItem { }

/// <summary>Carries the single <c>type</c> discriminator plus optional per-item provenance (detail="full").</summary>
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

    /// <summary>Fetch handle "img:{pageId}|{callbackID}" (or "|obj:{objectID}" for inline images).
    /// Pass the pageId + callbackID to onenote_get_binary_page_content to retrieve the pixels.</summary>
    [JsonPropertyName("handle")] public string Handle { get; init; } = "";
    [JsonPropertyName("layout")] public string Layout { get; init; } = "inline";

    [JsonPropertyName("width")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public double? Width { get; init; }

    [JsonPropertyName("height")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public double? Height { get; init; }

    [JsonPropertyName("alt")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public string? Alt { get; init; }

    [JsonPropertyName("ocr")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public string? Ocr { get; init; }
}

/// <summary>
/// A table. Rows are arrays: each row is an ordered list of cells, where a simple cell
/// is a bare JSON string (empty cell → ""), and a rich cell (multiple paragraphs or
/// non-text content) falls back to a <see cref="CompactCell"/> object with <c>items</c>.
/// This array-of-strings shape is markedly smaller than the previous per-cell
/// <c>{"text":…}</c> object form (see A3). The declared element type is
/// <c>object</c> so System.Text.Json serializes each cell by its runtime type.
/// </summary>
public sealed class TableItem : CompactItemBase
{
    public override string Type => "table";
    [JsonPropertyName("columns")] public int Columns { get; init; }
    [JsonPropertyName("has_header")] public bool HasHeader { get; init; }
    [JsonPropertyName("rows")] public IReadOnlyList<IReadOnlyList<object>> Rows { get; init; } = Array.Empty<IReadOnlyList<object>>();
}

/// <summary>A rich table cell: used only when a cell holds multiple paragraphs or
/// non-text content (simple cells are emitted as bare strings instead).</summary>
public sealed class CompactCell
{
    [JsonPropertyName("items")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public IReadOnlyList<object>? Items { get; init; }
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

/// <summary>A construct that cannot be represented as text (ink, audio, video, unknown).
/// Ink is aggregated: one item carries the total <c>count</c> and a combined <c>bbox</c>.</summary>
public sealed class UnsupportedItem : CompactItemBase
{
    public override string Type => "unsupported";
    [JsonPropertyName("kind")] public string Kind { get; init; } = "unknown";

    [JsonPropertyName("count")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public int? Count { get; init; }

    [JsonPropertyName("bbox")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public CompactBbox? Bbox { get; init; }
}

// ─── Parser ─────────────────────────────────────────────────────────────────────

/// <summary>
/// Pure, COM-free parser that converts raw OneNote page XML into the compact
/// structured schema. Matches by element/attribute LocalName so it is agnostic to
/// the schema namespace (OneNote 2007/2010/2013 differ only by namespace URI).
/// </summary>
public static class CompactPageParser
{
    /// <summary>Serializer options for the compact output: camelCase default, relaxed
    /// escaping (literal &gt; ' "), nulls dropped. Items serialize by runtime type.</summary>
    public static readonly JsonSerializerOptions SerializerOptions = new()
    {
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping,
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull,
    };

    /// <summary>Local names of floating objects that can live directly under the page, outside any outline.</summary>
    private static readonly string[] InkNames = { "InkDrawing", "InkParagraph", "InkWord" };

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

    /// <summary>Shared parse state, threaded through the walk to keep method signatures small.</summary>
    private sealed class Ctx
    {
        public required IReadOnlyDictionary<int, string> Styles { get; init; }
        public required bool IncludeOcr { get; init; }
        public required bool Full { get; init; }
        public required bool KeepEmpty { get; init; }
        public required string PageId { get; init; }
        public required Budget Budget { get; init; }
        public Dictionary<string, int> Unsupported { get; } = new();

        public void NoteUnsupported(string kind, int count = 1) =>
            Unsupported[kind] = Unsupported.TryGetValue(kind, out var n) ? n + count : count;
    }

    /// <summary>
    /// Parses a OneNote page XML document into a <see cref="CompactPage"/>.
    /// </summary>
    /// <param name="pageXml">Raw page XML. Fetch WITHOUT binaryData so images carry CallbackIDs.</param>
    /// <param name="includeOcr">When true, joined OCR text is attached to images (never per-word boxes).</param>
    /// <param name="maxItems">Upper bound on total items; the result is marked truncated when hit.</param>
    /// <param name="detail">"compact" (default) or "full" (adds objectId/author/timestamp to items).</param>
    /// <param name="keepEmpty">When true, empty paragraphs and empty rows are retained (layout-faithful).</param>
    /// <param name="collapseInk">When true, outlines that hold ONLY ink are dropped and replaced by one aggregated
    /// ink item (count only). Opt-in; default false keeps the original per-outline output. (D11)</param>
    public static CompactPage ParsePage(
        string pageXml, bool includeOcr, int maxItems, string detail = "compact", bool keepEmpty = false,
        bool collapseInk = false)
    {
        var root = XDocument.Parse(pageXml).Root
            ?? throw new ArgumentException("Page XML has no root element.", nameof(pageXml));

        var ctx = new Ctx
        {
            Styles = ParseQuickStyles(root),
            IncludeOcr = includeOcr,
            Full = string.Equals(detail, "full", StringComparison.OrdinalIgnoreCase),
            KeepEmpty = keepEmpty,
            PageId = Attr(root, "ID"),
            Budget = new Budget(maxItems),
        };

        var outlines = new List<CompactOutline>();
        foreach (var outline in TopLevelOutlines(root))
        {
            if (ctx.Budget.Truncated) break;
            outlines.Add(BuildOutline(outline, ctx));
        }

        // Page-level floating objects live OUTSIDE any outline and would otherwise be
        // silently dropped (e.g. a handwriting-only page with hundreds of InkDrawings).
        var floating = CollectFloating(root, ctx);

        if (collapseInk) CollapseInkOutlines(outlines, floating);

        // When the page has ink, its handwriting text is NOT in this JSON; surface an
        // explicit next-step so an agent doesn't need to have read the tool description
        // (which may not reach it) to know to render the page. (D9)
        var hasInk = ctx.Unsupported.TryGetValue("ink", out var inkCount) && inkCount > 0;
        var hint = hasInk
            ? "This page contains ink/handwriting whose text is NOT in this result. " +
              "Call onenote_render_page on this pageId and view the image to read it. " +
              "A long handwritten page can publish to several pages and render_page returns only page 1 by default: " +
              "check pageCount in its result and pass pages=\"all\" to read the rest."
            : null;

        var isEmpty = !ctx.Budget.Truncated
            && floating.Count == 0
            && ctx.Unsupported.Count == 0
            && outlines.All(o => o.Items.Count == 0);

        return new CompactPage
        {
            Id = ctx.PageId,
            Title = Title(root),
            Level = ParseInt(Attr(root, "pageLevel")) ?? 1,
            Outlines = outlines,
            Items = floating.Count > 0 ? floating : null,
            Unsupported = ctx.Unsupported.Count > 0 ? new Dictionary<string, int>(ctx.Unsupported) : null,
            Hint = hint,
            Empty = isEmpty ? true : null,
            Truncated = ctx.Budget.Truncated,
            TruncatedReason = ctx.Budget.Truncated ? $"maxItems={maxItems} reached" : null,
        };
    }

    /// <summary>
    /// D11: replaces outlines whose every item is an ink marker with a single aggregated ink item
    /// (count only; the per-outline positions carry no readable text). Mixed outlines are kept.
    /// If a page-level ink item already exists the counts are merged and its bbox is dropped, since
    /// it would no longer describe the merged set.
    /// </summary>
    private static void CollapseInkOutlines(List<CompactOutline> outlines, List<object> floating)
    {
        static bool InkOnly(CompactOutline o) =>
            o.Items.Count > 0 && o.Items.All(i => i is UnsupportedItem { Kind: "ink" });

        var collapsed = outlines.Where(InkOnly).ToList();
        if (collapsed.Count == 0) return;

        var total = collapsed.Sum(o => o.Items.Cast<UnsupportedItem>().Sum(i => i.Count ?? 1));
        outlines.RemoveAll(o => InkOnly(o));

        var existingIdx = floating.FindIndex(f => f is UnsupportedItem { Kind: "ink" });
        if (existingIdx >= 0)
        {
            var existing = (UnsupportedItem)floating[existingIdx];
            floating[existingIdx] = new UnsupportedItem { Kind = "ink", Count = (existing.Count ?? 0) + total };
        }
        else
        {
            floating.Add(new UnsupportedItem { Kind = "ink", Count = total });
        }
    }

    // ── Page-level floating content ─────────────────────────────────────────────

    /// <summary>
    /// Collects objects that sit outside every outline: ink (aggregated into one item
    /// per page) plus floating images/attachments (converted normally). Anything found
    /// here is also recorded in the page-level unsupported summary when not text-convertible.
    /// </summary>
    private static List<object> CollectFloating(XElement root, Ctx ctx)
    {
        var result = new List<object>();

        // Ink: aggregate all page-level ink elements into a single item + a combined bbox.
        var inkElems = InkNames
            .SelectMany(n => Descendants(root, n))
            .Where(e => !HasAncestor(e, "Outline"))
            .ToList();
        if (inkElems.Count > 0)
        {
            ctx.NoteUnsupported("ink", inkElems.Count);
            if (ctx.Budget.TryTake())
                result.Add(new UnsupportedItem { Kind = "ink", Count = inkElems.Count, Bbox = CombinedBbox(inkElems) });
        }

        // Floating images (outside any outline) are real content — convert, don't drop.
        foreach (var image in Descendants(root, "Image").Where(e => !HasAncestor(e, "Outline")))
        {
            if (!ctx.Budget.TryTake()) break;
            result.Add(BuildImage(image, ctx));
        }

        // Floating attachments.
        foreach (var file in Descendants(root, "InsertedFile").Concat(Descendants(root, "MediaFile"))
                     .Where(e => !HasAncestor(e, "Outline")))
        {
            if (!ctx.Budget.TryTake()) break;
            result.Add(BuildAttachment(file));
        }

        return result;
    }

    /// <summary>Computes the union bounding box over elements carrying Position + Size children.</summary>
    private static CompactBbox? CombinedBbox(IEnumerable<XElement> elems)
    {
        double minX = double.MaxValue, minY = double.MaxValue, maxX = double.MinValue, maxY = double.MinValue;
        var any = false;
        foreach (var e in elems)
        {
            var pos = DirectChildren(e, "Position").FirstOrDefault();
            var size = DirectChildren(e, "Size").FirstOrDefault();
            if (pos is null) continue;
            var x = ParseDouble(Attr(pos, "x")) ?? 0;
            var y = ParseDouble(Attr(pos, "y")) ?? 0;
            var w = size is null ? 0 : ParseDouble(Attr(size, "width")) ?? 0;
            var h = size is null ? 0 : ParseDouble(Attr(size, "height")) ?? 0;
            minX = Math.Min(minX, x); minY = Math.Min(minY, y);
            maxX = Math.Max(maxX, x + w); maxY = Math.Max(maxY, y + h);
            any = true;
        }
        if (!any) return null;
        return new CompactBbox { X = minX, Y = minY, W = maxX - minX, H = maxY - minY };
    }

    // ── Hierarchy walking ─────────────────────────────────────────────────────

    /// <summary>Outlines not nested inside another outline (page-level text boxes).</summary>
    private static IEnumerable<XElement> TopLevelOutlines(XElement root) =>
        Descendants(root, "Outline").Where(o => !HasAncestor(o, "Outline"));

    private static CompactOutline BuildOutline(XElement outline, Ctx ctx)
    {
        var items = new List<ICompactItem>();
        foreach (var children in DirectChildren(outline, "OEChildren"))
            WalkOeChildren(children, 0, ctx, items);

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
    private static void WalkOeChildren(XElement oeChildren, int indent, Ctx ctx, List<ICompactItem> sink)
    {
        foreach (var oe in DirectChildren(oeChildren, "OE"))
        {
            if (ctx.Budget.Truncated) return;
            ProcessOe(oe, indent, ctx, sink);
        }
    }

    /// <summary>Emits the item(s) for one OE, then recurses into any nested OEChildren.</summary>
    private static void ProcessOe(XElement oe, int indent, Ctx ctx, List<ICompactItem> sink)
    {
        var item = BuildItem(oe, indent, ctx);
        if (item is not null)
        {
            if (!ctx.Budget.TryTake()) return;
            if (ctx.Full) ApplyProvenance(item, oe);
            sink.Add(item);
        }

        // Nested OEChildren represent indented sub-content (sub-lists, grouped paras).
        foreach (var nested in DirectChildren(oe, "OEChildren"))
        {
            if (ctx.Budget.Truncated) return;
            WalkOeChildren(nested, indent + 1, ctx, sink);
        }
    }

    /// <summary>Resolves a single OE to its compact item, or null when it only groups children / is empty.</summary>
    private static ICompactItem? BuildItem(XElement oe, int indent, Ctx ctx)
    {
        // Ink first — an ink OE carries no usable text.
        if (DirectChildren(oe, "InkDrawing").Any() || DirectChildren(oe, "InkParagraph").Any()
            || DirectChildren(oe, "InkWord").Any())
        {
            ctx.NoteUnsupported("ink");
            return new UnsupportedItem { Kind = "ink", Count = 1 };
        }

        var image = DirectChildren(oe, "Image").FirstOrDefault();
        if (image is not null) return BuildImage(image, ctx);

        var table = DirectChildren(oe, "Table").FirstOrDefault();
        if (table is not null) return BuildTable(table, ctx);

        var file = DirectChildren(oe, "InsertedFile").FirstOrDefault()
                   ?? DirectChildren(oe, "MediaFile").FirstOrDefault();
        if (file is not null) return BuildAttachment(file);

        var media = DirectChildren(oe, "MediaIndex").FirstOrDefault();
        if (media is not null) { ctx.NoteUnsupported("media"); return new UnsupportedItem { Kind = "media", Count = 1 }; }

        // Text-bearing OE (paragraph / heading / list item).
        var text = ExtractText(oe);
        var list = DirectChildren(oe, "List").FirstOrDefault();
        var hasT = DirectChildren(oe, "T").Any();

        // Pure grouping OE (no text run at all): no own item; children are walked by caller.
        if (!hasT && text.Length == 0) return null;

        // Empty text run: drop by default; keep only when layout-faithful output is requested.
        if (text.Length == 0 && !ctx.KeepEmpty) return null;

        if (list is not null)
            return BuildListItem(list, indent, text);

        var styleName = ResolveStyleName(oe, ctx.Styles);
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

    private static ImageItem BuildImage(XElement image, Ctx ctx)
    {
        var callbackId = DirectChildren(image, "CallbackID").FirstOrDefault() is { } cb
            ? Attr(cb, "callbackID")
            : "";
        var objectId = Attr(image, "objectID");
        var size = DirectChildren(image, "Size").FirstOrDefault();
        var floating = DirectChildren(image, "Position").Any();

        // Handle must be round-trippable: onenote_get_binary_page_content needs pageId + callbackID.
        // Inline images (binary in <one:Data>, no CallbackID) fall back to the objectID reference.
        var handle = callbackId.Length > 0
            ? $"img:{ctx.PageId}|{callbackId}"
            : $"img:{ctx.PageId}|obj:{objectId}";

        string? ocr = null;
        if (ctx.IncludeOcr)
        {
            // Join only OCRText values; per-word OCRToken boxes are never emitted.
            var parts = Descendants(image, "OCRText")
                .Select(t => t.Value.Trim())
                .Where(s => s.Length > 0)
                .ToArray();
            if (parts.Length > 0) ocr = string.Join(" ", parts);
        }

        var alt = Attr(image, "alt");
        if (alt.Length == 0) alt = Attr(image, "altText");

        return new ImageItem
        {
            Handle = handle,
            Layout = floating ? "floating" : "inline",
            Width = size is null ? null : ParseDouble(Attr(size, "width")),
            Height = size is null ? null : ParseDouble(Attr(size, "height")),
            Alt = alt.Length == 0 ? null : alt,
            Ocr = ocr,
        };
    }

    private static TableItem BuildTable(XElement table, Ctx ctx)
    {
        var columnDefs = DirectChildren(table, "Columns").FirstOrDefault();
        var declaredColumns = columnDefs is null ? 0 : DirectChildren(columnDefs, "Column").Count();

        var rows = new List<IReadOnlyList<object>>();
        var maxCells = 0;
        foreach (var row in DirectChildren(table, "Row"))
        {
            var cells = new List<object>();
            var rowHasContent = false;
            foreach (var cell in DirectChildren(row, "Cell"))
            {
                var cellItems = new List<ICompactItem>();
                foreach (var children in DirectChildren(cell, "OEChildren"))
                    WalkOeChildren(children, 0, ctx, cellItems);

                cells.Add(FlattenCell(cellItems, ctx));
                if (cellItems.Count > 0) rowHasContent = true;
            }
            maxCells = Math.Max(maxCells, cells.Count);

            // Drop fully empty rows by default; keep for layout-faithful output.
            if (rowHasContent || ctx.KeepEmpty)
                rows.Add(cells);

            if (ctx.Budget.Truncated) break;
        }

        return new TableItem
        {
            Columns = declaredColumns > 0 ? declaredColumns : maxCells,
            HasHeader = AttrBool(table, "hasHeaderRow"),
            Rows = rows,
        };
    }

    /// <summary>
    /// Collapses a cell to the smallest faithful form. An empty cell is "". A cell whose
    /// items are ALL plain paragraphs (headings count too) becomes a single bare string
    /// with the paragraphs joined by "\n" — so a multi-paragraph text cell is still a
    /// string, not an object (D5: header/body cells are then consistently typed). Only a
    /// cell that holds non-text content (an image, nested table, attachment, ink, …) — or
    /// any cell under detail="full", where per-item provenance must be preserved — keeps
    /// the <see cref="CompactCell"/> object with its items. Returns <c>object</c> so the
    /// table row serializes as a mixed array.
    /// </summary>
    private static object FlattenCell(List<ICompactItem> items, Ctx ctx)
    {
        if (items.Count == 0)
            return "";

        // Full-detail mode keeps the object form so objectId/author/timestamps survive.
        // A cell made only of text-bearing paragraphs/headings collapses to one string.
        if (!ctx.Full && items.All(IsPlainText))
            return string.Join("\n", items.Select(PlainText));

        return new CompactCell { Items = items.Cast<object>().ToList() };
    }

    /// <summary>True for items whose whole content is plain text (paragraph or heading).</summary>
    private static bool IsPlainText(ICompactItem item) => item is ParagraphItem or HeadingItem;

    /// <summary>The plain text of a paragraph/heading item (empty for anything else).</summary>
    private static string PlainText(ICompactItem item) => item switch
    {
        ParagraphItem p => p.Text,
        HeadingItem h => h.Text,
        _ => "",
    };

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
