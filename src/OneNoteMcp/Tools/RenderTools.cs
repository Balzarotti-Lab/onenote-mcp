using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.IO;
using System.Linq;
using System.Runtime.Versioning;
using System.Text.Json;
using System.Threading;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;
using OneNoteMcp.Interop;
using OneNoteMcp.Model;

namespace OneNoteMcp.Tools;

/// <summary>
/// Renders a OneNote page to a viewable image in one call: publishes the page to a
/// temporary PDF (reusing the Publish API's "wait for the file to settle" safeguard),
/// rasterizes it to bounded PNG/JPEG, and writes one file per page. This is the only
/// way to actually READ ink/handwriting pages, which the structured reader can only
/// report as an aggregated {"type":"unsupported","kind":"ink"} marker.
/// </summary>
[McpServerToolType]
[SupportedOSPlatform("windows")]
public static class RenderTools
{
    // Publishing is asynchronous; OneNote returns before the PDF is fully written.
    private static readonly TimeSpan PublishFileTimeout = TimeSpan.FromSeconds(30);

    [McpServerTool(Name = "onenote_render_page")]
    [Description(
        "ROUTING: use AFTER onenote_get_page_structured when a page has {\"kind\":\"ink\"} (its handwriting text is not in the " +
        "structured JSON) or you must see exact layout. Renders a page to image file(s) in ONE call: publishes it to PDF, " +
        "rasterizes to bounded PNG/JPEG, writes one file per page to a temp dir, and returns JSON " +
        "[{path,bytes,width,height,page,pageCount}] (no base64). pageCount is the total pages the page published to. " +
        "By default renders ONLY page 1 (most notes are one page); pass pages=\"all\", a range, or \"2-\" (page 2 to the end) to get the rest. " +
        "Slow (seconds per page) because it publishes — do not loop it. Size is bounded by maxWidth/maxHeight (aspect " +
        "preserved) or dpi. To view a page cheaply pass format=jpeg with maxWidth 500-800: measured ~40 KB vs ~146 KB " +
        "for a default PNG — maxWidth+jpeg is the real size lever. cropToInk=true trims uniform blank margins only (never " +
        "removes content); on ruled/lined paper the rules, red margin line and footer count as content, so its saving is " +
        "small. includeImage=true ALSO returns the rendered page(s) inline as image content (at most " +
        "4 images / 3 MB in total), for clients that cannot open the file path — e.g. a cloud-linked session whose " +
        "path is on another machine; the JSON text is unchanged. version is optional (auto-detected).")]
    public static CallToolResult RenderPage(
        [Description("OneNote object ID of the page to render.")] string pageId,
        [Description("OneNote version token: 2007, 2010, 2013, 2016, an Office major, or a CLSID. Optional; auto-detected when omitted.")] string? version = null,
        [Description("Render DPI when maxWidth/maxHeight are not given. Default 96 (small/cheap). Ignored when a pixel bound is set.")] int dpi = 96,
        [Description("Optional max width in pixels; the page is fit within maxWidth/maxHeight with aspect ratio preserved.")] int? maxWidth = null,
        [Description("Optional max height in pixels; see maxWidth.")] int? maxHeight = null,
        [Description("Output format: png (default) or jpeg.")] string format = "png",
        [Description("JPEG quality 1-100 (ignored for png). Default 80.")] int quality = 80,
        [Description("Pages to render, 1-based: \"1\" (default), \"1-3\", \"1,3\", or \"all\" for every page. Check pageCount in the result to see if there are more.")] string? pages = "1",
        [Description("When true, trim the blank page margins only (never removes content). On ruled/lined paper the saving is small; prefer maxWidth/jpeg to reduce size.")] bool cropToInk = false,
        [Description("Optional directory to write images to; created if missing. Defaults to a temp directory.")] string? outputDir = null,
        [Description("When true, also return the rendered page image(s) inline as image content (max 4 images / 3 MB total; files are still written). Use when the file path is not reachable from the caller. Default false.")] bool includeImage = false)
    {
        var inline = new List<(byte[] Bytes, string Mime)>();
        var text = ToolVersion.GuardedAuto(version, Capability.Publish, session =>
        {
            ParsePageSelection(pages);   // fail fast on an invalid selection BEFORE the slow publish
            var pdfBytes = PublishToPdf(session, pageId);

            var totalPages = PageRasterizer.CountPages(pdfBytes);
            var pageList = ParsePageSelection(pages, totalPages);
            // Always rasterize the FULL page. Cropping to ink is done afterwards in pixel
            // space (ImageProcessing.TrimToContent): OneNote ink coordinates (points, from
            // the page origin) do NOT map cleanly onto PDFium's crop box (PDF points, plus
            // the publish margins/header), so an upstream crop silently dropped the title
            // and trailing bullets. Trimming uniform background from the rendered bitmap
            // can only remove blank margins, never content.
            var rasters = PageRasterizer.RasterizePdf(
                pdfBytes, dpi, maxWidth, maxHeight, crop: null, format, quality, pageList);

            if (rasters.Count == 0)
                throw new InvalidOperationException(
                    "The published PDF produced no pages to render. The page may be empty, or the selected page range matched nothing.");

            var dir = BinaryExtractor.ResolveOutputDir(outputDir);
            var results = new List<object>();
            foreach (var r in rasters)
            {
                var bytes = r.Bytes;
                var width = r.Width;
                var height = r.Height;
                if (cropToInk)
                {
                    var trimmed = ImageProcessing.TrimToContent(r.Bytes, InkCropPaddingPx, format, quality);
                    bytes = trimmed.Bytes;
                    width = trimmed.Width;
                    height = trimmed.Height;
                }

                var ext = r.Format == "jpeg" ? "jpg" : "png";
                var fileName = BinaryExtractor.BuildFileName("page", r.Page, ext);
                var path = BinaryExtractor.WriteBinary(dir, fileName, bytes);
                results.Add(new { path, bytes = bytes.Length, width, height, page = r.Page, pageCount = totalPages });
                if (includeImage) inline.Add((bytes, r.Format == "jpeg" ? "image/jpeg" : "image/png"));
            }

            return JsonSerializer.Serialize(results);
        });

        var content = new List<ContentBlock> { new TextContentBlock { Text = text } };
        long total = 0;
        foreach (var (bytes, mime) in inline.Take(MaxInlineImages))
        {
            total += bytes.Length;
            if (total > MaxInlineBytes) break;
            content.Add(ImageContentBlock.FromBytes(bytes, mime));
        }
        return new CallToolResult { Content = content };
    }

    private const int MaxInlineImages = 4;
    private const long MaxInlineBytes = 3L * 1024 * 1024;

    /// <summary>Margin (pixels) kept around the content when cropToInk trims the blank page margins.</summary>
    private const int InkCropPaddingPx = 16;

    /// <summary>
    /// Publishes the page to a temporary PDF and returns its bytes, cleaning up the temp
    /// file. Wraps publish failures with an explicit retry hint (OneNote wedges when
    /// publishes are hammered or a modal dialog is open).
    /// </summary>
    private static byte[] PublishToPdf(OneNoteSession session, string pageId)
    {
        var pdfPath = Path.Combine(
            Path.GetTempPath(), "onenote-mcp", Guid.NewGuid().ToString("N") + ".pdf");
        Directory.CreateDirectory(Path.GetDirectoryName(pdfPath)!);

        try
        {
            DeleteIfExists(pdfPath);
            session.Publish(pageId, pdfPath, OneNotePublishFormat.PfPdf);
            WaitForFile(pdfPath);
            return File.ReadAllBytes(pdfPath);
        }
        catch (Exception ex)
        {
            throw new IOException(
                $"Failed to render the page: publishing it to PDF did not complete ({ex.Message}). " +
                "OneNote may be busy, wedged, or showing a modal dialog. Wait a few seconds and retry; " +
                "if it persists, bring OneNote to the foreground and dismiss any open dialog.", ex);
        }
        finally
        {
            DeleteIfExists(pdfPath);
        }
    }

    /// <summary>
    /// Parses a 1-based page selection ("1", "1-3", "1,3", "2-" = page 2 to the end) to a sorted list, or null for "all".
    /// Entries that are not valid selections raise an ArgumentException instead of silently meaning "all".
    /// </summary>
    internal static IReadOnlyList<int>? ParsePageSelection(string? pages, int totalPages = 10000)
    {
        if (string.IsNullOrWhiteSpace(pages) || pages.Trim().Equals("all", StringComparison.OrdinalIgnoreCase))
            return null;

        var result = new SortedSet<int>();
        foreach (var part in pages.Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
        {
            var dash = part.IndexOf('-');
            if (dash > 0)
            {
                var hiText = part[(dash + 1)..];
                if (!int.TryParse(part[..dash], out var lo)) throw BadPages(pages);
                var hi = hiText.Length == 0 ? Math.Max(lo, totalPages) : (int.TryParse(hiText, out var h) ? h : throw BadPages(pages));
                for (var i = Math.Min(lo, hi); i <= Math.Max(lo, hi); i++)
                    if (i >= 1) result.Add(i);
            }
            else if (int.TryParse(part, out var n) && n >= 1)
            {
                result.Add(n);
            }
            else
            {
                throw BadPages(pages);
            }
        }

        return result.Count > 0 ? result.ToList() : throw BadPages(pages);
    }

    private static ArgumentException BadPages(string pages) =>
        new($"Invalid pages value '{pages}'. Use \"1\", \"1-3\", \"1,3\", \"2-\" (page 2 to the end) or \"all\".", "pages");

    /// <summary>Publish refuses to overwrite, so remove any stale target beforehand.</summary>
    private static void DeleteIfExists(string path)
    {
        if (File.Exists(path))
            File.Delete(path);
    }

    /// <summary>
    /// Blocks until the published PDF is fully written or the timeout elapses — the same
    /// settle-then-confirm-lock-released wait used by onenote_export_pdf.
    /// </summary>
    private static void WaitForFile(string path)
    {
        var deadline = DateTime.UtcNow + PublishFileTimeout;
        long lastLength = -1;
        while (true)
        {
            if (DateTime.UtcNow >= deadline)
                throw new IOException($"OneNote did not finish producing '{path}' within {PublishFileTimeout.TotalSeconds:0}s.");

            try
            {
                var info = new FileInfo(path);
                if (info.Exists && info.Length > 0 && info.Length == lastLength)
                {
                    using var _ = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.Read);
                    return;
                }
                lastLength = info.Exists ? info.Length : -1;
            }
            catch (IOException)
            {
                // Still being written/locked — keep waiting.
            }

            Thread.Sleep(150);
        }
    }
}
