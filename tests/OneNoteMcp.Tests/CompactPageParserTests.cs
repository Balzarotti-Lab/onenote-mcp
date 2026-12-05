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
    private readonly ITestOutputHelper _output;

    public CompactPageParserTests(ITestOutputHelper output) => _output = output;

    /// <summary>Wraps body XML in a Page with a standard QuickStyleDef table and a single outline.</summary>
    private static string Page(string outlineBody, string pageAttrs = "", string extraStyles = "") =>
        "<?xml version=\"1.0\"?>" +
        $"<one:Page xmlns:one=\"{Ns}\" ID=\"{{PAGE}}\" name=\"Weekly notes\" pageLevel=\"1\" {pageAttrs}>" +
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

    private static JsonElement SerializeAndParse(CompactPage page)
    {
        var json = JsonSerializer.Serialize(page);
        return JsonDocument.Parse(json).RootElement;
    }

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
        // Outer numbered item with a nested numbered sub-item (indent 1).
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
            "<one:OE><one:Image alt=\"whiteboard sketch\">" +
            "<one:CallbackID callbackID=\"{CB-1}\"/>" +
            "<one:Size width=\"320.0\" height=\"180.0\"/>" +
            "<one:OCRData><one:OCRText><![CDATA[hidden ocr]]></one:OCRText>" +
            "<one:OCRToken region=\"0\" x=\"1\" y=\"2\"/></one:OCRData>" +
            "</one:Image></one:OE>");
        var page = CompactPageParser.ParsePage(xml, includeOcr: false, maxItems: 2000);

        var img = Assert.IsType<ImageItem>(page.Outlines.Single().Items.Single());
        Assert.Equal("img:{CB-1}", img.Handle);
        Assert.Equal("inline", img.Layout);
        Assert.Equal(320.0, img.Width);
        Assert.Equal(180.0, img.Height);
        Assert.Equal("whiteboard sketch", img.Alt);
        Assert.Null(img.Ocr);

        // And confirm no ocr key leaks into the JSON.
        var json = SerializeAndParse(page);
        var imgJson = json.GetProperty("outlines")[0].GetProperty("items")[0];
        Assert.False(imgJson.TryGetProperty("ocr", out _));
    }

    [Fact]
    public void Image_WithOcr_JoinsTextButNeverTokenBoxes()
    {
        var xml = Page(
            "<one:OE><one:Image alt=\"\">" +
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

        // The full serialized JSON must not contain OCR token geometry anywhere.
        var json = JsonSerializer.Serialize(page);
        Assert.DoesNotContain("OCRToken", json);
        Assert.DoesNotContain("region", json);
        Assert.DoesNotContain("\"x\":10", json);
    }

    [Fact]
    public void Image_FloatingLayout_DetectedFromPosition()
    {
        var xml = Page(
            "<one:OE><one:Image alt=\"\">" +
            "<one:Position x=\"12.0\" y=\"24.0\"/>" +
            "<one:CallbackID callbackID=\"{CB-3}\"/>" +
            "<one:Size width=\"64.0\" height=\"64.0\"/>" +
            "</one:Image></one:OE>");
        var page = CompactPageParser.ParsePage(xml, includeOcr: false, maxItems: 2000);

        var img = Assert.IsType<ImageItem>(page.Outlines.Single().Items.Single());
        Assert.Equal("floating", img.Layout);
    }

    [Fact]
    public void Table_RowsCellsAndNestedItems()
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

        var firstCell = table.Rows[0].Cells[0];
        var cellPara = Assert.IsType<ParagraphItem>(firstCell.Items.Single());
        Assert.Equal("Name", cellPara.Text);
        Assert.Equal("4", Assert.IsType<ParagraphItem>(table.Rows[1].Cells[1].Items.Single()).Text);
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
    public void Ink_EmitsUnsupportedMarker()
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
    public void Truncation_StopsAtMaxItemsAndSetsFlag()
    {
        var body = string.Concat(Enumerable.Range(0, 10).Select(i =>
            $"<one:OE quickStyleIndex=\"0\"><one:T><![CDATA[Para {i}]]></one:T></one:OE>"));
        var xml = Page(body);

        var page = CompactPageParser.ParsePage(xml, includeOcr: false, maxItems: 3);

        Assert.True(page.Truncated);
        Assert.Equal(3, page.Outlines.Sum(o => o.Items.Count));
    }

    [Fact]
    public void NotTruncated_WhenUnderCap()
    {
        var xml = Page("<one:OE quickStyleIndex=\"0\"><one:T><![CDATA[only one]]></one:T></one:OE>");
        var page = CompactPageParser.ParsePage(xml, includeOcr: false, maxItems: 2000);
        Assert.False(page.Truncated);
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

        // Compact (default) must NOT carry provenance.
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

    [Fact]
    public void SizeRatio_TypicalPage_CompactIsAtMost15PercentOfRawXml()
    {
        // A representative page: 4 images (each with OCR text + per-word OCR token
        // boxes, the single biggest source of raw-XML bloat) and ~10 paragraphs.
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
            // ~25 per-word OCR token boxes per image — the noise the compact format drops.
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
        var json = JsonSerializer.Serialize(page);
        var compactBytes = Encoding.UTF8.GetByteCount(json);

        var ratio = (double)compactBytes / rawBytes;

        // Default read (OCR text omitted) — the typical reading path, for reference.
        var compactNoOcr = JsonSerializer.Serialize(
            CompactPageParser.ParsePage(xml, includeOcr: false, maxItems: 2000));
        var noOcrBytes = Encoding.UTF8.GetByteCount(compactNoOcr);

        _output.WriteLine($"[size-ratio] raw XML bytes        = {rawBytes}");
        _output.WriteLine($"[size-ratio] compact JSON (ocr)   = {compactBytes}");
        _output.WriteLine($"[size-ratio] compact/raw (ocr)    = {ratio:P2} (target <= 15%)");
        _output.WriteLine($"[size-ratio] compact JSON (no-ocr)= {noOcrBytes}");
        _output.WriteLine($"[size-ratio] compact/raw (no-ocr) = {(double)noOcrBytes / rawBytes:P2}");

        // Sanity: all 14 items present, OCR included, no token boxes leaked.
        Assert.Equal(14, page.Outlines.Sum(o => o.Items.Count));
        Assert.DoesNotContain("OCRToken", json);
        Assert.True(ratio <= 0.15, $"compact JSON was {ratio:P2} of raw XML ({compactBytes}/{rawBytes}); expected <= 15%.");
    }
}
