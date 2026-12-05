using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Runtime.Versioning;
using System.Text.Json;
using System.Threading;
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
        "Renders a page to image file(s) in ONE call: publishes it to PDF, rasterizes to bounded PNG/JPEG, " +
        "writes one file per page to a temp dir, and returns JSON [{path,bytes,width,height,page}] (no base64). " +
        "This is the ONLY way to read an ink/handwriting page (onenote_get_page_structured can only flag ink as " +
        "unsupported). Slow (seconds per page) because it publishes — do not loop it. Set cropToInk=true to crop to " +
        "the handwriting's bounding box. Size is bounded by maxWidth/maxHeight (aspect preserved) or dpi (default small). " +
        "version is optional (auto-detected).")]
    public static string RenderPage(
        [Description("OneNote object ID of the page to render.")] string pageId,
        [Description("OneNote version token: 2007, 2010, 2013, 2016, an Office major, or a CLSID. Optional; auto-detected when omitted.")] string? version = null,
        [Description("Render DPI when maxWidth/maxHeight are not given. Default 96 (small/cheap). Ignored when a pixel bound is set.")] int dpi = 96,
        [Description("Optional max width in pixels; the page is fit within maxWidth/maxHeight with aspect ratio preserved.")] int? maxWidth = null,
        [Description("Optional max height in pixels; see maxWidth.")] int? maxHeight = null,
        [Description("Output format: png (default) or jpeg.")] string format = "png",
        [Description("JPEG quality 1-100 (ignored for png). Default 80.")] int quality = 80,
        [Description("Pages to render, 1-based: e.g. \"1\", \"1-3\", \"1,3\". Omit to render all pages.")] string? pages = null,
        [Description("When true, crop to the bounding box of the page's ink/handwriting (best-effort; PDF/OneNote point offset is approximate).")] bool cropToInk = false,
        [Description("Optional directory to write images to; created if missing. Defaults to a temp directory.")] string? outputDir = null) =>
        ToolVersion.GuardedAuto(version, Capability.Publish, session =>
        {
            RectangleF? crop = cropToInk ? FindInkBbox(session, pageId) : null;

            var pdfBytes = PublishToPdf(session, pageId);

            var pageList = ParsePageSelection(pages);
            var rasters = PageRasterizer.RasterizePdf(
                pdfBytes, dpi, maxWidth, maxHeight, crop, format, quality, pageList);

            if (rasters.Count == 0)
                throw new InvalidOperationException(
                    "The published PDF produced no pages to render. The page may be empty, or the selected page range matched nothing.");

            var dir = BinaryExtractor.ResolveOutputDir(outputDir);
            var results = new List<object>();
            foreach (var r in rasters)
            {
                var ext = r.Format == "jpeg" ? "jpg" : "png";
                var fileName = BinaryExtractor.BuildFileName("page", r.Page, ext);
                var path = BinaryExtractor.WriteBinary(dir, fileName, r.Bytes);
                results.Add(new { path, bytes = r.Bytes.Length, width = r.Width, height = r.Height, page = r.Page });
            }

            return JsonSerializer.Serialize(results);
        });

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
    /// Parses the structured page and returns the bounding box of its aggregated ink
    /// item (in OneNote points), or null when the page has no ink bbox. Used for
    /// cropToInk; the OneNote→PDF point offset is not exact, so the crop is approximate.
    /// </summary>
    private static RectangleF? FindInkBbox(OneNoteSession session, string pageId)
    {
        var xml = session.GetPageContent(pageId, PageInfoMapper.MapDetail("fileType"), OneNoteXmlSchema.Xs2013);
        var page = CompactPageParser.ParsePage(xml, includeOcr: false, maxItems: 5000);

        var bbox = page.Items?
            .OfType<UnsupportedItem>()
            .FirstOrDefault(u => u.Kind == "ink" && u.Bbox is not null)?.Bbox;

        return bbox is null
            ? null
            : new RectangleF((float)bbox.X, (float)bbox.Y, (float)bbox.W, (float)bbox.H);
    }

    /// <summary>Parses a 1-based page selection ("1", "1-3", "1,3") to a list, or null for "all".</summary>
    internal static IReadOnlyList<int>? ParsePageSelection(string? pages)
    {
        if (string.IsNullOrWhiteSpace(pages))
            return null;

        var result = new SortedSet<int>();
        foreach (var part in pages.Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
        {
            var dash = part.IndexOf('-');
            if (dash > 0)
            {
                if (int.TryParse(part[..dash], out var lo) && int.TryParse(part[(dash + 1)..], out var hi))
                    for (var i = Math.Min(lo, hi); i <= Math.Max(lo, hi); i++)
                        if (i >= 1) result.Add(i);
            }
            else if (int.TryParse(part, out var n) && n >= 1)
            {
                result.Add(n);
            }
        }

        return result.Count > 0 ? result.ToList() : null;
    }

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
