using System.ComponentModel;
using System.Runtime.Versioning;
using System.Text.Json;
using ModelContextProtocol.Server;
using OneNoteMcp.Interop;
using OneNoteMcp.Model;

namespace OneNoteMcp.Tools;

/// <summary>
/// Tools that operate on individual binary/content objects within a page: fetching
/// a callback-backed binary to disk, and deleting a single content object.
/// </summary>
[McpServerToolType]
[SupportedOSPlatform("windows")]
public static class BinaryContentTools
{
    [McpServerTool(Name = "onenote_get_binary_page_content")]
    [Description(
        "ROUTING: last step — fetch pixels only after onenote_get_page_structured gave you an img: handle and you must view it. " +
        "Fetches ONE image/file by a full img: handle (img:{pageId}|{callbackId}, as emitted by the structured reader) OR by a " +
        "bare callback id. Writes it to a file and returns JSON {path,bytes[,width,height,format]}. When you pass a full img: " +
        "handle, pageId is NOT needed (the handle already carries it); pass pageId only with a bare callback id. " +
        "Set maxDimension to downscale large images before viewing (saves tokens) and format=png|jpeg (+quality) to re-encode. " +
        "version is optional (auto-detected).")]
    public static string GetBinaryPageContent(
        [Description("Full img: handle from the structured reader (img:{pageId}|{callbackId}), OR a bare callback id of the binary object.")] string callbackId,
        [Description("OneNote object ID of the page. OPTIONAL when callbackId is a full img: handle (the handle embeds the page id); REQUIRED when callbackId is a bare callback id.")] string? pageId = null,
        [Description("OneNote version token: 2007, 2010, 2013, 2016, an Office major, or a CLSID. Optional; auto-detected when omitted.")] string? version = null,
        [Description("Optional: downscale so the image's longest side is at most this many pixels (never upscales). Images only.")] int? maxDimension = null,
        [Description("Optional: re-encode the image to png or jpeg. When omitted, the original bytes are written unchanged.")] string? format = null,
        [Description("JPEG quality 1-100 (ignored for png). Default 80.")] int quality = 80,
        [Description("Optional directory to write the decoded file to; created if missing. Defaults to a temp directory.")] string? outputDir = null) =>
        ToolVersion.GuardedAuto(version, Capability.GetBinaryPageContent, s =>
        {
            // Accept either a bare callback id or a full "img:" handle (so clients need not
            // split "img:{pageId}|{callbackId}" themselves).
            if (!ImageHandle.TryParse(callbackId, out var handle))
                throw new ArgumentException(
                    $"'{callbackId}' is not a valid callback id or img: handle.", nameof(callbackId));
            if (handle.IsObjectReference)
                throw new ArgumentException(
                    "This is an inline-image handle (img:…|obj:…): the bytes are embedded in the page XML, not fetchable " +
                    "by callback. Use onenote_extract_page_files to get inline images instead.", nameof(callbackId));

            var effectiveCallbackId = handle.CallbackId!;
            var effectivePageId = !string.IsNullOrWhiteSpace(handle.PageId) ? handle.PageId : pageId;
            if (string.IsNullOrWhiteSpace(effectivePageId))
                throw new ArgumentException(
                    "pageId is required: the callbackId is a bare callback id that does not carry a page id. " +
                    "Either pass pageId, or pass the full img: handle (img:{pageId}|{callbackId}) from onenote_get_page_structured.",
                    nameof(pageId));

            var b64 = s.GetBinaryPageContent(effectivePageId!, effectiveCallbackId);
            // Convert.FromBase64String rejects stray whitespace/newlines, so strip all.
            var stripped = string.Concat(b64.Where(c => !char.IsWhiteSpace(c)));
            var bytes = Convert.FromBase64String(stripped);

            var dir = BinaryExtractor.ResolveOutputDir(outputDir);

            // Downscale / re-encode only when asked AND the bytes decode as an image.
            if (maxDimension.HasValue || !string.IsNullOrWhiteSpace(format))
            {
                try
                {
                    var processed = ImageProcessing.Downscale(bytes, maxDimension, format, quality);
                    var ext = processed.Format == "jpeg" ? "jpg" : "png";
                    var fileName = BinaryExtractor.BuildFileName("binary", 1, ext);
                    var path = BinaryExtractor.WriteBinary(dir, fileName, processed.Bytes);
                    return JsonSerializer.Serialize(new
                    {
                        path,
                        bytes = processed.Bytes.Length,
                        width = processed.Width,
                        height = processed.Height,
                        format = processed.Format,
                    });
                }
                catch (ArgumentException)
                {
                    // Not a decodable image (e.g. a non-image attachment): fall through and
                    // write the raw bytes unchanged rather than failing the fetch.
                }
            }

            var rawExt = BinaryExtractor.InferExtension(null, bytes);
            var rawName = BinaryExtractor.BuildFileName("binary", 1, rawExt);
            var rawPath = BinaryExtractor.WriteBinary(dir, rawName, bytes);
            return JsonSerializer.Serialize(new { path = rawPath, bytes = bytes.Length });
        });

    [McpServerTool(Name = "onenote_delete_page_content")]
    [Description("Deletes a single content object (by its object ID) from a page.")]
    public static string DeletePageContent(
        [Description("OneNote version token: 2007, 2010, 2013, 2016, an Office major (12/14/16), or a CLSID.")] string version,
        [Description("OneNote object ID of the page.")] string pageId,
        [Description("Object ID of the content element to delete.")] string objectId) =>
        ToolVersion.Guarded(version, Capability.DeletePageContent, s =>
        {
            s.DeletePageContent(pageId, objectId);
            return "{\"deleted\":true}";
        });
}
