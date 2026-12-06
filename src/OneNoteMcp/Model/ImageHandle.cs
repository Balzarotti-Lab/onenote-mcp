namespace OneNoteMcp.Model;

/// <summary>
/// A parsed image fetch handle. The structured reader emits handles of the form
/// <c>img:{pageId}|{callbackId}</c> for callback-backed images and
/// <c>img:{pageId}|obj:{objectId}</c> for inline images (binary embedded in the
/// page XML, no callback). Pure value object with no COM/IO dependency so it is
/// fully unit-testable.
/// </summary>
public sealed record ImageHandle(string PageId, string? CallbackId, string? ObjectId)
{
    private const string Prefix = "img:";
    private const string ObjMarker = "obj:";

    /// <summary>True when this handle points at a callback-backed binary (fetchable
    /// via onenote_get_binary_page_content).</summary>
    public bool IsCallback => !string.IsNullOrEmpty(CallbackId);

    /// <summary>True when this handle points at an inline image by object id (NOT
    /// fetchable via GetBinaryPageContent — the bytes live in the page XML).</summary>
    public bool IsObjectReference => !string.IsNullOrEmpty(ObjectId);

    /// <summary>
    /// Parses a handle string. Accepts three forms, so callers may pass either the
    /// full handle from the structured reader OR a bare callback id (back-compat):
    ///   • <c>img:{pageId}|{callbackId}</c>            → PageId + CallbackId
    ///   • <c>img:{pageId}|obj:{objectId}</c>          → PageId + ObjectId
    ///   • <c>{callbackId}</c> (no "img:" prefix)      → CallbackId only, PageId=""
    /// A bare value is treated as a raw callback id; the caller supplies the pageId.
    /// Returns false only for an "img:" handle that lacks the required "|" separator.
    /// </summary>
    public static bool TryParse(string? value, out ImageHandle handle)
    {
        handle = new ImageHandle("", null, null);
        if (string.IsNullOrWhiteSpace(value))
            return false;

        var text = value.Trim();

        if (!text.StartsWith(Prefix, StringComparison.OrdinalIgnoreCase))
        {
            // Bare callback id — pageId comes from the caller's own argument.
            handle = new ImageHandle("", text, null);
            return true;
        }

        var body = text[Prefix.Length..];
        var pipe = body.IndexOf('|');
        if (pipe < 0)
            return false; // malformed: "img:" with no pageId|ref separator

        var pageId = body[..pipe];
        var reference = body[(pipe + 1)..];

        if (reference.StartsWith(ObjMarker, StringComparison.OrdinalIgnoreCase))
            handle = new ImageHandle(pageId, null, reference[ObjMarker.Length..]);
        else
            handle = new ImageHandle(pageId, reference, null);

        return true;
    }

    /// <summary>Builds a callback handle: <c>img:{pageId}|{callbackId}</c>.</summary>
    public static string ForCallback(string pageId, string callbackId) =>
        $"{Prefix}{pageId}|{callbackId}";

    /// <summary>Builds an inline-object handle: <c>img:{pageId}|obj:{objectId}</c>.</summary>
    public static string ForObject(string pageId, string objectId) =>
        $"{Prefix}{pageId}|{ObjMarker}{objectId}";
}
