using System;
using System.Linq;
using System.Text;
using System.Text.Json;
using OneNoteMcp.Model;
using Xunit;
using Xunit.Abstractions;

namespace OneNoteMcp.Tests;

/// <summary>
/// COM-free tests for <see cref="CompactPageParser"/>. Every fixture is inline
/// OneNote 2013-schema XML, so these run on any machine without OneNote installed.
/// </summary>
public sealed class CompactPageParserTests
{
    private const string Ns = "http://schemas.microsoft.com/office/onenote/2013/onenote";
    private const string PageId = "{PAGE}";
    private readonly ITestOutputHelper _output;

    public CompactPageParserTests(ITestOutputHelper output) => _output = output;

    /// <summary>Wraps body XML in a Page with a standard QuickStyleDef table and a single outline.</summary>
    private static string Page(string outlineBody, string pageAttrs = "", string extraStyles = "") =>
        "<?xml version=\"1.0\"?>" +
        $"<one:Page xmlns:one=\"{Ns}\" ID=\"{PageId}\" name=\"Weekly notes\" pageLevel=\"1\" {pageAttrs}>" +
        "<one:QuickStyleDef index=\"0\" name=\"p\"/>" +
        "<one:QuickStyleDef index=\"1\" name=\"h1\"/>" +
        "<one:QuickStyleDef index=\"2\" name=\"h2\"/>" +
        "<one:QuickStyleDef index=\"3\" name=\"h3\"/>" +
        extraStyles +
        "<one:Title><one:OE><one:T><![CDATA[Weekly notes]]></one:T></one:OE></one:Title>" +
        "<one:Outline>" +
        "<one:Position x=\"36.0\" y=\"84.0\"/>" +
        "<one:Size width=\"468.0\" height=\"200.0\"/>" +
        "<one:OEChildren>" + outlineBody + "</one:OEChildren>" +
        "</one:Outline>" +
        "</one:Page>";

    /// <summary>Wraps raw page-level body (no outline) directly under one:Page — for floating-object fixtures.</summary>
    private static string BarePage(string pageBody, string pageAttrs = "") =>
        "<?xml version=\"1.0\"?>" +
        $"<one:Page xmlns:one=\"{Ns}\" ID=\"{PageId}\" name=\"Floating\" pageLevel=\"1\" {pageAttrs}>" +
        "<one:QuickStyleDef index=\"0\" name=\"p\"/>" +
        "<one:Title><one:OE><one:T><![CDATA[Floating]]></one:T></one:OE></one:Title>" +
        pageBody +
        "</one:Page>";

    private static string Serialize(CompactPage page) =>
        JsonSerializer.Serialize(page, CompactPageParser.SerializerOptions);

    private static JsonElement SerializeAndParse(CompactPage page) =>
        JsonDocument.Parse(Serialize(page)).RootElement;

    [Fact]
    public void Paragraph_PlainText()
    {
        var xml = Page("<one:OE quickStyleIndex=\"0\"><one:T><![CDATA[Shipped the date filter today.]]></one:T></one:OE>");
        var page = CompactPageParser.ParsePage(xml, includeOcr: false, maxItems: 2000);

        var item = Assert.Single(page.Outlines.Single().Items);
        var p = Assert.IsType<ParagraphItem>(item);
        Assert.Equal("paragraph", p.Type);
        Assert.Equal("Shipped the date filter today.", p.Text);
    }

    [Fact]
    public void Heading_ResolvedFromQuickStyleTable()
    {
        var xml = Page("<one:OE quickStyleIndex=\"2\"><one:T><![CDATA[Open questions]]></one:T></one:OE>");
        var page = CompactPageParser.ParsePage(xml, includeOcr: false, maxItems: 2000);

        var h = Assert.IsType<HeadingItem>(page.Outlines.Single().Items.Single());
        Assert.Equal("heading", h.Type);
        Assert.Equal(2, h.Level);
        Assert.Equal("Open questions", h.Text);
    }

    [Fact]
    public void ListItem_Bullet()
    {
        var xml = Page(
            "<one:OE><one:List><one:Bullet bullet=\"2\"/></one:List><one:T><![CDATA[First point]]></one:T></one:OE>");
        var page = CompactPageParser.ParsePage(xml, includeOcr: false, maxItems: 2000);

        var li = Assert.IsType<ListItem>(page.Outlines.Single().Items.Single());
        Assert.Equal("bullet", li.List);
        Assert.Equal(0, li.Indent);
        Assert.Equal("First point", li.Text);
        Assert.Null(li.Number);
    }

    [Fact]
    public void ListItem_Numbered_CarriesNumberAndIndent()
    {
        var xml = Page(
            "<one:OE><one:List><one:Number n=\"1\"/></one:List><one:T><![CDATA[Top]]></one:T>" +
            "<one:OEChildren>" +
            "<one:OE><one:List><one:Number n=\"2\"/></one:List><one:T><![CDATA[Sub-point]]></one:T></one:OE>" +
            "</one:OEChildren>" +
            "</one:OE>");
        var page = CompactPageParser.ParsePage(xml, includeOcr: false, maxItems: 2000);

        var items = page.Outlines.Single().Items;
        Assert.Equal(2, items.Count);

        var top = Assert.IsType<ListItem>(items[0]);
        Assert.Equal("number", top.List);
        Assert.Equal(0, top.Indent);
        Assert.Equal(1, top.Number);

        var sub = Assert.IsType<ListItem>(items[1]);
        Assert.Equal("number", sub.List);
        Assert.Equal(1, sub.Indent);
        Assert.Equal(2, sub.Number);
        Assert.Equal("Sub-point", sub.Text);
    }

    [Fact]
    public void Image_NoOcr_EmitsHandleGeometryNoOcrField()
    {
        var xml = Page(
            "<one:OE><one:Image alt=\"whiteboard sketch\" objectID=\"{IMG-1}\">" +
            "<one:CallbackID callbackID=\"{CB-1}\"/>" +
            "<one:Size width=\"320.0\" height=\"180.0\"/>" +
            "<one:OCRData><one:OCRText><![CDATA[hidden ocr]]></one:OCRText>" +
            "<one:OCRToken region=\"0\" x=\"1\" y=\"2\"/></one:OCRData>" +
            "</one:Image></one:OE>");
        var page = CompactPageParser.ParsePage(xml, includeOcr: false, maxItems: 2000);

        var img = Assert.IsType<ImageItem>(page.Outlines.Single().Items.Single());
        Assert.Equal("img:{PAGE}|{CB-1}", img.Handle);
        Assert.Equal("inline", img.Layout);
        Assert.Equal(320.0, img.Width);
        Assert.Equal(180.0, img.Height);
        Assert.Equal("whiteboard sketch", img.Alt);
        Assert.Null(img.Ocr);

        var json = SerializeAndParse(page);
        var imgJson = json.GetProperty("outlines")[0].GetProperty("items")[0];
        Assert.False(imgJson.TryGetProperty("ocr", out _));
    }

    [Fact]
    public void Image_WithOcr_JoinsTextButNeverTokenBoxes()
    {
        var xml = Page(
            "<one:OE><one:Image alt=\"\" objectID=\"{IMG-2}\">" +
            "<one:CallbackID callbackID=\"{CB-2}\"/>" +
            "<one:Size width=\"100.0\" height=\"50.0\"/>" +
            "<one:OCRData>" +
            "<one:OCRText><![CDATA[Quarterly]]></one:OCRText>" +
            "<one:OCRText><![CDATA[revenue chart]]></one:OCRText>" +
            "<one:OCRToken region=\"0\" x=\"10\" y=\"20\" width=\"5\" height=\"6\"/>" +
            "<one:OCRToken region=\"1\" x=\"30\" y=\"20\" width=\"5\" height=\"6\"/>" +
            "</one:OCRData>" +
            "</one:Image></one:OE>");
        var page = CompactPageParser.ParsePage(xml, includeOcr: true, maxItems: 2000);

        var img = Assert.IsType<ImageItem>(page.Outlines.Single().Items.Single());
        Assert.Equal("Quarterly revenue chart", img.Ocr);

        var json = Serialize(page);
        Assert.DoesNotContain("OCRToken", json);
        Assert.DoesNotContain("region", json);
        Assert.DoesNotContain("\"x\":10", json);
    }

    [Fact]
    public void Image_FloatingLayout_DetectedFromPosition()
    {
        var xml = Page(
            "<one:OE><one:Image alt=\"\" objectID=\"{IMG-3}\">" +
            "<one:Position x=\"12.0\" y=\"24.0\"/>" +
            "<one:CallbackID callbackID=\"{CB-3}\"/>" +
            "<one:Size width=\"64.0\" height=\"64.0\"/>" +
            "</one:Image></one:OE>");
        var page = CompactPageParser.ParsePage(xml, includeOcr: false, maxItems: 2000);

        var img = Assert.IsType<ImageItem>(page.Outlines.Single().Items.Single());
        Assert.Equal("floating", img.Layout);
    }

    [Fact]
    public void Image_InlineWithoutCallback_FallsBackToObjectIdHandle()
    {
        // Inline images fetched with binaryData have no CallbackID; the handle must still
        // be round-trippable via the objectID reference.
        var xml = Page(
            "<one:OE><one:Image alt=\"\" objectID=\"{IMG-INLINE}\">" +
            "<one:Size width=\"10.0\" height=\"10.0\"/>" +
            "<one:Data><![CDATA[iVBORw0KGgo=]]></one:Data>" +
            "</one:Image></one:OE>");
        var page = CompactPageParser.ParsePage(xml, includeOcr: false, maxItems: 2000);

        var img = Assert.IsType<ImageItem>(page.Outlines.Single().Items.Single());
        Assert.Equal("img:{PAGE}|obj:{IMG-INLINE}", img.Handle);
    }

    [Fact]
    public void Image_AltTextAttribute_Supported()
    {
        var xml = Page(
            "<one:OE><one:Image altText=\"alt via altText\" objectID=\"{IMG-ALT}\">" +
            "<one:CallbackID callbackID=\"{CB-ALT}\"/>" +
            "</one:Image></one:OE>");
        var page = CompactPageParser.ParsePage(xml, includeOcr: false, maxItems: 2000);

        var img = Assert.IsType<ImageItem>(page.Outlines.Single().Items.Single());
        Assert.Equal("alt via altText", img.Alt);
    }

    [Fact]
    public void Table_SingleParagraphCells_CollapseToText()
    {
        var xml = Page(
            "<one:OE><one:Table hasHeaderRow=\"true\">" +
            "<one:Columns><one:Column index=\"0\" width=\"100\"/><one:Column index=\"1\" width=\"50\"/></one:Columns>" +
            "<one:Row>" +
            "<one:Cell><one:OEChildren><one:OE><one:T><![CDATA[Name]]></one:T></one:OE></one:OEChildren></one:Cell>" +
            "<one:Cell><one:OEChildren><one:OE><one:T><![CDATA[Qty]]></one:T></one:OE></one:OEChildren></one:Cell>" +
            "</one:Row>" +
            "<one:Row>" +
            "<one:Cell><one:OEChildren><one:OE><one:T><![CDATA[Widget]]></one:T></one:OE></one:OEChildren></one:Cell>" +
            "<one:Cell><one:OEChildren><one:OE><one:T><![CDATA[4]]></one:T></one:OE></one:OEChildren></one:Cell>" +
            "</one:Row>" +
            "</one:Table></one:OE>");
        var page = CompactPageParser.ParsePage(xml, includeOcr: false, maxItems: 2000);

        var table = Assert.IsType<TableItem>(page.Outlines.Single().Items.Single());
        Assert.Equal(2, table.Columns);
        Assert.True(table.HasHeader);
        Assert.Equal(2, table.Rows.Count);

        // A3: simple cells are bare strings, not {"text":…} objects.
        Assert.Equal("Name", Assert.IsType<string>(table.Rows[0][0]));
        Assert.Equal("4", Assert.IsType<string>(table.Rows[1][1]));

        // The serialized rows are arrays of strings.
        var json = SerializeAndParse(page);
        var rows = json.GetProperty("outlines")[0].GetProperty("items")[0].GetProperty("rows");
        Assert.Equal(JsonValueKind.Array, rows.ValueKind);
        Assert.Equal(JsonValueKind.Array, rows[0].ValueKind);
        Assert.Equal("Name", rows[0][0].GetString());
        Assert.Equal("4", rows[1][1].GetString());
    }

    [Fact]
    public void Table_MultiParagraphTextCell_JoinsToOneString()
    {
        // D5: a cell with several plain paragraphs must still be a single string
        // (paragraphs joined by "\n"), so header/body cells are consistently typed.
        var xml = Page(
            "<one:OE><one:Table>" +
            "<one:Row><one:Cell><one:OEChildren>" +
            "<one:OE><one:T><![CDATA[line one]]></one:T></one:OE>" +
            "<one:OE><one:T><![CDATA[line two]]></one:T></one:OE>" +
            "</one:OEChildren></one:Cell></one:Row>" +
            "</one:Table></one:OE>");
        var page = CompactPageParser.ParsePage(xml, includeOcr: false, maxItems: 2000);

        var table = Assert.IsType<TableItem>(page.Outlines.Single().Items.Single());
        Assert.Equal("line one\nline two", Assert.IsType<string>(table.Rows[0][0]));

        // Serialized: the cell is a bare string, not an object.
        var json = SerializeAndParse(page);
        var cellJson = json.GetProperty("outlines")[0].GetProperty("items")[0].GetProperty("rows")[0][0];
        Assert.Equal(JsonValueKind.String, cellJson.ValueKind);
        Assert.Equal("line one\nline two", cellJson.GetString());
    }

    [Fact]
    public void Table_NonTextCell_KeepsItemsObject()
    {
        // D5: only a cell holding non-text content (here an image) keeps the object form.
        var xml = Page(
            "<one:OE><one:Table>" +
            "<one:Row><one:Cell><one:OEChildren>" +
            "<one:OE><one:Image alt=\"sketch\" objectID=\"{IMG-9}\">" +
            "<one:CallbackID callbackID=\"{CB-9}\"/>" +
            "<one:Size width=\"10\" height=\"10\"/>" +
            "</one:Image></one:OE>" +
            "</one:OEChildren></one:Cell></one:Row>" +
            "</one:Table></one:OE>");
        var page = CompactPageParser.ParsePage(xml, includeOcr: false, maxItems: 2000);

        var table = Assert.IsType<TableItem>(page.Outlines.Single().Items.Single());
        var cell = Assert.IsType<CompactCell>(table.Rows[0][0]);
        Assert.NotNull(cell.Items);
        Assert.Single(cell.Items!);

        var json = SerializeAndParse(page);
        var cellJson = json.GetProperty("outlines")[0].GetProperty("items")[0].GetProperty("rows")[0][0];
        Assert.Equal(JsonValueKind.Object, cellJson.ValueKind);
        Assert.True(cellJson.TryGetProperty("items", out _));
    }

    [Fact]
    public void Table_HasHeaderFalseWhenAttributeAbsent()
    {
        var xml = Page(
            "<one:OE><one:Table>" +
            "<one:Row><one:Cell><one:OEChildren><one:OE><one:T><![CDATA[a]]></one:T></one:OE></one:OEChildren></one:Cell></one:Row>" +
            "</one:Table></one:OE>");
        var page = CompactPageParser.ParsePage(xml, includeOcr: false, maxItems: 2000);

        var table = Assert.IsType<TableItem>(page.Outlines.Single().Items.Single());
        Assert.False(table.HasHeader);
        Assert.Equal(1, table.Columns);
    }

    [Fact]
    public void Attachment_HandleNameAndMime()
    {
        var xml = Page(
            "<one:OE><one:InsertedFile preferredName=\"report.pdf\" pathCache=\"C:\\cache\\report.pdf\">" +
            "<one:CallbackID callbackID=\"{CB-F}\"/>" +
            "</one:InsertedFile></one:OE>");
        var page = CompactPageParser.ParsePage(xml, includeOcr: false, maxItems: 2000);

        var att = Assert.IsType<AttachmentItem>(page.Outlines.Single().Items.Single());
        Assert.Equal("file:{CB-F}", att.Handle);
        Assert.Equal("report.pdf", att.Name);
        Assert.Equal("application/pdf", att.Mime);
    }

    [Fact]
    public void Ink_InsideOutline_EmitsUnsupportedMarkerAndSummary()
    {
        var xml = Page(
            "<one:OE><one:InkParagraph><one:CallbackID callbackID=\"{INK}\"/></one:InkParagraph></one:OE>" +
            "<one:OE><one:InkDrawing/></one:OE>");
        var page = CompactPageParser.ParsePage(xml, includeOcr: false, maxItems: 2000);

        var items = page.Outlines.Single().Items;
        Assert.Equal(2, items.Count);
        foreach (var it in items)
        {
            var u = Assert.IsType<UnsupportedItem>(it);
            Assert.Equal("unsupported", u.Type);
            Assert.Equal("ink", u.Kind);
        }

        Assert.NotNull(page.Unsupported);
        Assert.Equal(2, page.Unsupported!["ink"]);

        // D9: an ink page carries a next-step hint pointing to onenote_render_page.
        Assert.NotNull(page.Hint);
        Assert.Contains("onenote_render_page", page.Hint!);
    }

    [Fact]
    public void NoHint_WhenPageHasNoInk()
    {
        // D9: a plain text page must NOT carry the ink hint.
        var xml = Page("<one:OE quickStyleIndex=\"0\"><one:T><![CDATA[plain text only]]></one:T></one:OE>");
        var page = CompactPageParser.ParsePage(xml, includeOcr: false, maxItems: 2000);

        Assert.Null(page.Hint);

        // And it is omitted from the serialized JSON (null-ignored).
        var json = SerializeAndParse(page);
        Assert.False(json.TryGetProperty("hint", out _));
    }

    [Fact]
    public void Link_BecomesMarkdown_BoldStrippedToPlainText()
    {
        var xml = Page(
            "<one:OE quickStyleIndex=\"0\"><one:T><![CDATA[See <a href=\"https://example.com/docs\">the <b>docs</b></a> and <b>be bold</b> now.]]></one:T></one:OE>");
        var page = CompactPageParser.ParsePage(xml, includeOcr: false, maxItems: 2000);

        var p = Assert.IsType<ParagraphItem>(page.Outlines.Single().Items.Single());
        Assert.Equal("See [the docs](https://example.com/docs) and be bold now.", p.Text);
    }

    [Fact]
    public void Truncation_StopsAtMaxItemsAndSetsFlagWithReason()
    {
        var body = string.Concat(Enumerable.Range(0, 10).Select(i =>
            $"<one:OE quickStyleIndex=\"0\"><one:T><![CDATA[Para {i}]]></one:T></one:OE>"));
        var xml = Page(body);

        var page = CompactPageParser.ParsePage(xml, includeOcr: false, maxItems: 3);

        Assert.True(page.Truncated);
        Assert.Equal(3, page.Outlines.Sum(o => o.Items.Count));
        Assert.NotNull(page.TruncatedReason);
        Assert.Contains("3", page.TruncatedReason!);

        // The reason must surface in the serialized JSON.
        var json = Serialize(page);
        Assert.Contains("truncatedReason", json);
    }

    [Fact]
    public void NotTruncated_WhenUnderCap_NoReason()
    {
        var xml = Page("<one:OE quickStyleIndex=\"0\"><one:T><![CDATA[only one]]></one:T></one:OE>");
        var page = CompactPageParser.ParsePage(xml, includeOcr: false, maxItems: 2000);
        Assert.False(page.Truncated);
        Assert.Null(page.TruncatedReason);
    }

    [Fact]
    public void FullDetail_AddsObjectIdAuthorAndTimestamp()
    {
        var xml = Page(
            "<one:OE quickStyleIndex=\"0\" objectID=\"{OE-1}\" author=\"Ada\" lastModifiedTime=\"2026-01-02T03:04:05.000Z\">" +
            "<one:T><![CDATA[tracked]]></one:T></one:OE>");
        var page = CompactPageParser.ParsePage(xml, includeOcr: false, maxItems: 2000, detail: "full");

        var p = Assert.IsType<ParagraphItem>(page.Outlines.Single().Items.Single());
        Assert.Equal("{OE-1}", p.ObjectId);
        Assert.Equal("Ada", p.Author);
        Assert.Equal("2026-01-02T03:04:05.000Z", p.LastModified);

        var compact = CompactPageParser.ParsePage(xml, includeOcr: false, maxItems: 2000);
        var cp = Assert.IsType<ParagraphItem>(compact.Outlines.Single().Items.Single());
        Assert.Null(cp.ObjectId);
    }

    [Fact]
    public void TitleAndTopLevelFields_Populated()
    {
        var xml = Page("<one:OE quickStyleIndex=\"0\"><one:T><![CDATA[body]]></one:T></one:OE>");
        var page = CompactPageParser.ParsePage(xml, includeOcr: false, maxItems: 2000);

        Assert.Equal("{PAGE}", page.Id);
        Assert.Equal("Weekly notes", page.Title);
        Assert.Equal(1, page.Level);

        var outline = page.Outlines.Single();
        Assert.NotNull(outline.Position);
        Assert.Equal(36.0, outline.Position!.X);
        Assert.Equal(84.0, outline.Position.Y);
        Assert.Equal(468.0, outline.Width);
    }

    // ── Round-2 acceptance tests (from the three live fixtures) ─────────────────

    [Fact]
    public void Acceptance_InkOnlyPage_AggregatesUnsupportedAndNeverLooksEmpty()
    {
        // "RNA observation summary": entirely handwriting — many page-level InkDrawings
        // directly under one:Page, outside any outline.
        var ink = string.Concat(Enumerable.Range(0, 347).Select(i =>
            $"<one:InkDrawing><one:Position x=\"{i}.0\" y=\"{i * 2}.0\"/>" +
            $"<one:Size width=\"20.0\" height=\"10.0\"/><one:CallbackID callbackID=\"{{INK-{i}}}\"/></one:InkDrawing>"));
        var xml = BarePage(ink);
        var page = CompactPageParser.ParsePage(xml, includeOcr: false, maxItems: 2000);

        // One aggregated item, NOT 347 separate ones.
        var floating = page.Items;
        Assert.NotNull(floating);
        var json = SerializeAndParse(page);
        var items = json.GetProperty("items");
        Assert.Equal(1, items.GetArrayLength());

        var only = items[0];
        Assert.Equal("unsupported", only.GetProperty("type").GetString());
        Assert.Equal("ink", only.GetProperty("kind").GetString());
        Assert.Equal(347, only.GetProperty("count").GetInt32());
        Assert.True(only.TryGetProperty("bbox", out var bbox));
        Assert.True(bbox.TryGetProperty("w", out _));

        // Page-level unsupported summary present.
        Assert.True(json.TryGetProperty("unsupported", out var summary));
        Assert.Equal(347, summary.GetProperty("ink").GetInt32());

        // Never looks empty: there IS content to report.
        Assert.NotNull(page.Unsupported);
        Assert.Equal(347, page.Unsupported!["ink"]);
    }

    [Fact]
    public void Acceptance_NoUnsupportedSummary_WhenNothingSkipped()
    {
        var xml = Page("<one:OE quickStyleIndex=\"0\"><one:T><![CDATA[plain text only]]></one:T></one:OE>");
        var page = CompactPageParser.ParsePage(xml, includeOcr: false, maxItems: 2000);

        Assert.Null(page.Unsupported);
        Assert.Null(page.Items);
        var json = Serialize(page);
        Assert.DoesNotContain("unsupported", json);
    }

    [Fact]
    public void Acceptance_FloatingImage_OutsideOutline_IsConvertedNotDropped()
    {
        var xml = BarePage(
            "<one:Image alt=\"floating figure\" objectID=\"{IMG-FLOAT}\">" +
            "<one:Position x=\"50.0\" y=\"60.0\"/>" +
            "<one:CallbackID callbackID=\"{CB-FLOAT}\"/>" +
            "<one:Size width=\"120.0\" height=\"90.0\"/>" +
            "</one:Image>");
        var page = CompactPageParser.ParsePage(xml, includeOcr: false, maxItems: 2000);

        var floating = Assert.Single(page.Items!);
        var img = Assert.IsType<ImageItem>(floating);
        Assert.Equal("img:{PAGE}|{CB-FLOAT}", img.Handle);
    }

    [Fact]
    public void Acceptance_EveryImageHasNonEmptyRoundTrippableHandle()
    {
        var body = string.Concat(Enumerable.Range(0, 4).Select(i =>
            $"<one:OE><one:Image alt=\"\" objectID=\"{{IMG-{i}}}\">" +
            $"<one:CallbackID callbackID=\"{{CB-{i}}}\"/>" +
            $"<one:Size width=\"100.0\" height=\"80.0\"/></one:Image></one:OE>"));
        var xml = Page(body);
        var page = CompactPageParser.ParsePage(xml, includeOcr: false, maxItems: 2000);

        var images = page.Outlines.SelectMany(o => o.Items).OfType<ImageItem>().ToList();
        Assert.Equal(4, images.Count);
        foreach (var img in images)
        {
            Assert.False(string.IsNullOrEmpty(img.Handle));
            Assert.NotEqual("img:", img.Handle);
            // Round-trippable: handle encodes pageId + a callback/object reference.
            var payload = img.Handle["img:".Length..];
            var parts = payload.Split('|');
            Assert.Equal(2, parts.Length);
            Assert.Equal("{PAGE}", parts[0]);
            Assert.False(string.IsNullOrEmpty(parts[1]));
        }

        Assert.DoesNotContain("\"handle\":\"img:\"", Serialize(page));
    }

    [Fact]
    public void Acceptance_NoItemHasBothTypeAndUppercaseType()
    {
        // A page that exercises every item kind.
        var xml = Page(
            "<one:OE quickStyleIndex=\"2\"><one:T><![CDATA[Heading]]></one:T></one:OE>" +
            "<one:OE quickStyleIndex=\"0\"><one:T><![CDATA[Paragraph]]></one:T></one:OE>" +
            "<one:OE><one:List><one:Bullet/></one:List><one:T><![CDATA[Bullet]]></one:T></one:OE>" +
            "<one:OE><one:Image alt=\"\" objectID=\"{IMG}\"><one:CallbackID callbackID=\"{CB}\"/></one:Image></one:OE>" +
            "<one:OE><one:Table><one:Row><one:Cell><one:OEChildren>" +
            "<one:OE><one:T><![CDATA[cell]]></one:T></one:OE></one:OEChildren></one:Cell></one:Row></one:Table></one:OE>" +
            "<one:OE><one:InkDrawing/></one:OE>");
        var page = CompactPageParser.ParsePage(xml, includeOcr: false, maxItems: 2000);

        var json = Serialize(page);
        Assert.Contains("\"type\":", json);
        Assert.DoesNotContain("\"Type\":", json);
    }

    [Fact]
    public void Acceptance_RelaxedEncoder_LeavesAngleBracketsAndQuotesLiteral()
    {
        var xml = Page(
            "<one:OE quickStyleIndex=\"0\"><one:T><![CDATA[a > b and it's \"quoted\"]]></one:T></one:OE>");
        var page = CompactPageParser.ParsePage(xml, includeOcr: false, maxItems: 2000);

        var json = Serialize(page);
        Assert.Contains("a > b", json);
        Assert.Contains("it's", json);
        Assert.DoesNotContain("\\u003E", json);
        Assert.DoesNotContain("\\u0027", json);
    }

    [Fact]
    public void Acceptance_EmptyParagraphsAndRows_DroppedByDefault_KeptWithKeepEmpty()
    {
        var xml = Page(
            "<one:OE quickStyleIndex=\"0\"><one:T><![CDATA[real text]]></one:T></one:OE>" +
            "<one:OE quickStyleIndex=\"0\"><one:T><![CDATA[]]></one:T></one:OE>" +
            "<one:OE quickStyleIndex=\"0\"><one:T><![CDATA[   ]]></one:T></one:OE>");
        var defaultPage = CompactPageParser.ParsePage(xml, includeOcr: false, maxItems: 2000);
        Assert.Single(defaultPage.Outlines.Single().Items);

        var kept = CompactPageParser.ParsePage(xml, includeOcr: false, maxItems: 2000, keepEmpty: true);
        Assert.Equal(3, kept.Outlines.Single().Items.Count);
    }

    [Fact]
    public void Acceptance_EmptyTableRow_DroppedByDefault_KeptWithKeepEmpty()
    {
        var xml = Page(
            "<one:OE><one:Table>" +
            "<one:Row><one:Cell><one:OEChildren><one:OE><one:T><![CDATA[data]]></one:T></one:OE></one:OEChildren></one:Cell></one:Row>" +
            "<one:Row><one:Cell><one:OEChildren></one:OEChildren></one:Cell></one:Row>" +
            "</one:Table></one:OE>");

        var defaultTable = Assert.IsType<TableItem>(
            CompactPageParser.ParsePage(xml, includeOcr: false, maxItems: 2000).Outlines.Single().Items.Single());
        Assert.Single(defaultTable.Rows);

        var keptTable = Assert.IsType<TableItem>(
            CompactPageParser.ParsePage(xml, includeOcr: false, maxItems: 2000, keepEmpty: true).Outlines.Single().Items.Single());
        Assert.Equal(2, keptTable.Rows.Count);
    }

    [Fact]
    public void Acceptance_TextPlusImagePage_NoOcr_IsUnderFourKilobytes()
    {
        // Mirrors the live "2026-11-24 Drift measurement" page: some text + 4 images, no OCR.
        var sb = new StringBuilder();
        for (int i = 0; i < 8; i++)
            sb.Append($"<one:OE quickStyleIndex=\"0\"><one:T><![CDATA[Measurement note {i}: drift observed across the run, values recorded.]]></one:T></one:OE>");
        for (int i = 0; i < 4; i++)
            sb.Append($"<one:OE><one:Image alt=\"\" objectID=\"{{IMG-{i}}}\">" +
                      $"<one:CallbackID callbackID=\"{{CB-{i}}}\"/>" +
                      $"<one:Size width=\"468.0\" height=\"300.0\"/></one:Image></one:OE>");

        var xml = Page(sb.ToString());
        var page = CompactPageParser.ParsePage(xml, includeOcr: false, maxItems: 2000);
        var bytes = Encoding.UTF8.GetByteCount(Serialize(page));

        _output.WriteLine($"[text+image no-ocr] compact JSON bytes = {bytes} (target < 4096)");
        Assert.True(bytes < 4096, $"compact JSON was {bytes} bytes; expected < ~4 KB.");
    }

    [Fact]
    public void Acceptance_TablePage_RowsAreStringArrays_AndRatioUnderFivePercent()
    {
        // A realistic table page echoing "Unlimited exposures in MF FPGA": 8 columns, ~20 rows.
        // Includes empty cells so we verify they serialize as "" inside the row array.
        var sb = new StringBuilder();
        sb.Append("<one:OE><one:Table hasHeaderRow=\"true\">");
        sb.Append("<one:Columns>");
        for (int c = 0; c < 8; c++) sb.Append($"<one:Column index=\"{c}\" width=\"60\"/>");
        sb.Append("</one:Columns>");
        for (int r = 0; r < 20; r++)
        {
            sb.Append("<one:Row>");
            for (int c = 0; c < 8; c++)
            {
                // Every 7th cell is empty, to exercise the "" bare-string path.
                var text = (r * 8 + c) % 7 == 0 ? "" : $"r{r}c{c}";
                sb.Append($"<one:Cell><one:OEChildren><one:OE objectID=\"{{OE-{r}-{c}}}\" " +
                          $"author=\"Alex Johnson\" lastModifiedTime=\"2026-05-01T10:00:00.000Z\">" +
                          $"<one:T><![CDATA[{text}]]></one:T></one:OE></one:OEChildren></one:Cell>");
            }
            sb.Append("</one:Row>");
        }
        sb.Append("</one:Table></one:OE>");

        var xml = Page(sb.ToString());
        var rawBytes = Encoding.UTF8.GetByteCount(xml);

        var page = CompactPageParser.ParsePage(xml, includeOcr: false, maxItems: 2000, keepEmpty: true);
        var json = Serialize(page);
        var compactBytes = Encoding.UTF8.GetByteCount(json);
        var ratio = (double)compactBytes / rawBytes;

        _output.WriteLine($"[table-page] raw={rawBytes} compact={compactBytes} ratio={ratio:P2} (target <= 5%)");

        Assert.DoesNotContain("\"Type\":", json);
        // No per-cell {"text":…} objects remain; rows are arrays of strings.
        Assert.DoesNotContain("\"text\":", json);

        var rows = JsonDocument.Parse(json).RootElement
            .GetProperty("outlines")[0].GetProperty("items")[0].GetProperty("rows");
        Assert.Equal(JsonValueKind.Array, rows.ValueKind);
        Assert.Equal(JsonValueKind.Array, rows[0].ValueKind);
        Assert.Equal(JsonValueKind.String, rows[0][0].ValueKind);
        // The r0c0 cell was forced empty -> "".
        Assert.Equal("", rows[0][0].GetString());

        Assert.True(ratio <= 0.05, $"table compact JSON was {ratio:P2} of raw XML; expected <= 5%.");
    }

    [Fact]
    public void SizeRatio_TypicalPage_CompactIsAtMost15PercentOfRawXml()
    {
        var sb = new StringBuilder();
        for (int i = 0; i < 10; i++)
        {
            sb.Append($"<one:OE quickStyleIndex=\"0\" objectID=\"{{OE-P{i}}}\" author=\"Alex Johnson\" " +
                      $"authorInitials=\"AJ\" lastModifiedTime=\"2026-05-0{i % 9 + 1}T10:1{i}:00.000Z\" " +
                      $"creationTime=\"2026-05-0{i % 9 + 1}T09:0{i}:00.000Z\" style=\"font-family:Calibri;font-size:11pt;color:#1f1f1f\">" +
                      $"<one:T><![CDATA[<span style='font-weight:normal'>Paragraph {i}: project status update describing the week's progress, blockers, and next steps in some detail.</span>]]></one:T>" +
                      "</one:OE>");
        }
        for (int i = 0; i < 4; i++)
        {
            var tokens = new StringBuilder();
            for (int w = 0; w < 25; w++)
                tokens.Append($"<one:OCRToken region=\"{w}\" x=\"{w * 13}\" y=\"{i * 40}\" width=\"12\" height=\"10\" " +
                              $"baseline=\"{i * 40 + 9}\"><![CDATA[word{w}]]></one:OCRToken>");
            sb.Append($"<one:OE objectID=\"{{OE-IMG{i}}}\" author=\"Alex Johnson\" lastModifiedTime=\"2026-05-0{i + 1}T11:00:00.000Z\">" +
                      $"<one:Image format=\"png\" originalPageNumber=\"0\" alt=\"figure {i}\" objectID=\"{{IMG{i}}}\">" +
                      $"<one:Position x=\"36.0\" y=\"{100 + i * 200}.0\"/>" +
                      $"<one:Size width=\"468.0\" height=\"300.0\"/>" +
                      $"<one:CallbackID callbackID=\"{{CB-IMG{i}}}\"/>" +
                      $"<one:OCRData lang=\"en-US\"><one:OCRText><![CDATA[Figure {i}: diagram with assorted labels and measured values across the chart area]]></one:OCRText>" +
                      tokens + "</one:OCRData>" +
                      "</one:Image></one:OE>");
        }

        var xml = Page(sb.ToString());
        var rawBytes = Encoding.UTF8.GetByteCount(xml);

        var page = CompactPageParser.ParsePage(xml, includeOcr: true, maxItems: 2000);
        var json = Serialize(page);
        var compactBytes = Encoding.UTF8.GetByteCount(json);

        var ratio = (double)compactBytes / rawBytes;

        var compactNoOcr = Serialize(CompactPageParser.ParsePage(xml, includeOcr: false, maxItems: 2000));
        var noOcrBytes = Encoding.UTF8.GetByteCount(compactNoOcr);

        _output.WriteLine($"[size-ratio] raw XML bytes        = {rawBytes}");
        _output.WriteLine($"[size-ratio] compact JSON (ocr)   = {compactBytes}");
        _output.WriteLine($"[size-ratio] compact/raw (ocr)    = {ratio:P2} (target <= 15%)");
        _output.WriteLine($"[size-ratio] compact JSON (no-ocr)= {noOcrBytes}");
        _output.WriteLine($"[size-ratio] compact/raw (no-ocr) = {(double)noOcrBytes / rawBytes:P2}");

        Assert.Equal(14, page.Outlines.Sum(o => o.Items.Count));
        Assert.DoesNotContain("OCRToken", json);
        Assert.True(ratio <= 0.15, $"compact JSON was {ratio:P2} of raw XML ({compactBytes}/{rawBytes}); expected <= 15%.");
    }

    // ── D11 / D13 / D15 additions ───────────────────────────────────────────────

    [Fact]
    public void EmptyPage_IsFlaggedEmpty_AndNonEmptyPageIsNot()
    {
        var empty = CompactPageParser.ParsePage(Page(""), includeOcr: false, maxItems: 2000);
        Assert.True(SerializeAndParse(empty).GetProperty("empty").GetBoolean());

        var text = CompactPageParser.ParsePage(
            Page("<one:OE quickStyleIndex=\"0\"><one:T><![CDATA[hello]]></one:T></one:OE>"), false, 2000);
        Assert.False(SerializeAndParse(text).TryGetProperty("empty", out _));
    }

    [Fact]
    public void InkPage_IsNeverFlaggedEmpty_AndHintMentionsPagesAll()
    {
        var page = CompactPageParser.ParsePage(
            Page("<one:OE><one:InkDrawing/></one:OE>"), false, 2000);
        Assert.Null(page.Empty);
        Assert.Contains("pages=\"all\"", page.Hint!);
    }

    [Fact]
    public void CollapseInk_ReplacesInkOnlyOutlinesWithOneAggregate_KeepsMixedOutlines()
    {
        var xml = BarePage(
            "<one:Outline><one:OEChildren><one:OE><one:InkDrawing/></one:OE></one:OEChildren></one:Outline>" +
            "<one:Outline><one:OEChildren><one:OE><one:InkDrawing/></one:OE></one:OEChildren></one:Outline>" +
            "<one:Outline><one:OEChildren><one:OE quickStyleIndex=\"0\"><one:T><![CDATA[keep me]]></one:T></one:OE>" +
            "<one:OE><one:InkDrawing/></one:OE></one:OEChildren></one:Outline>");

        var plain = CompactPageParser.ParsePage(xml, false, 2000);
        Assert.Equal(3, plain.Outlines.Count);

        var collapsed = CompactPageParser.ParsePage(xml, false, 2000, collapseInk: true);
        Assert.Single(collapsed.Outlines);                       // only the mixed outline remains
        var agg = Assert.IsType<UnsupportedItem>(Assert.Single(collapsed.Items!));
        Assert.Equal("ink", agg.Kind);
        Assert.Equal(2, agg.Count);                              // the two ink-only outlines
        Assert.Equal(3, collapsed.Unsupported!["ink"]);          // summary still counts all ink
        Assert.NotNull(collapsed.Hint);
        Assert.Null(collapsed.Empty);
    }
}
