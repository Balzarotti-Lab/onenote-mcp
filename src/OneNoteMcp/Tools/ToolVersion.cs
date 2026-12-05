using System.Globalization;
using System.Linq;
using OneNoteMcp.Interop;
using OneNoteMcp.Model;

namespace OneNoteMcp.Tools;

/// <summary>
/// Shared helper that resolves a caller-supplied version token to a CLSID+major pair,
/// capability-gates the request, and routes it to the correct per-CLSID session.
/// Centralised here so every tool gets the same resolution, gating, and error mapping.
/// </summary>
internal static class ToolVersion
{
    /// <summary>
    /// Resolves a version token to (CLSID, Major). Unknown tokens or CLSIDs not
    /// in the catalog throw <see cref="ArgumentException"/>.
    /// </summary>
    public static (string Clsid, int Major) Resolve(string version)
    {
        // VersionResolver.Resolve throws ArgumentException on empty or unknown token.
        var clsid = VersionResolver.Resolve(version);
        var known = OneNoteVersionCatalog.All
            .FirstOrDefault(k => string.Equals(k.Clsid, clsid, StringComparison.OrdinalIgnoreCase));
        if (known is null)
            throw new ArgumentException(
                $"Version '{version}' resolved to CLSID {clsid}, which is not a known OneNote version.",
                nameof(version));
        return (clsid, known.Major);
    }

    /// <summary>
    /// Resolves the version and gates against a required capability BEFORE touching
    /// COM. Throws <see cref="NotSupportedInVersionException"/> when the capability
    /// is absent on that major, so COM is never reached for unsupported calls.
    /// Returns the correctly-keyed session for the CLSID.
    /// </summary>
    public static OneNoteSession Route(string version, Capability cap)
    {
        var (clsid, major) = Resolve(version);
        if (!OneNoteCapabilities.Supports(major, cap))
            throw new NotSupportedInVersionException(major, cap.ToString());
        return OneNoteSession.For(clsid);
    }

    /// <summary>
    /// Route + body wrapped in <see cref="ToolError.Guard"/> so any exception
    /// (ArgumentException, NotSupportedInVersionException, COMException, …) is
    /// mapped to a human-readable error string instead of propagating as an
    /// unhandled exception.
    /// </summary>
    public static string Guarded(string version, Capability cap, Func<OneNoteSession, string> body) =>
        ToolError.Guard(() => body(Route(version, cap)));

    /// <summary>
    /// Variant of <see cref="Guarded(string, Capability, Func{OneNoteSession, string})"/>
    /// that also passes the resolved OneNote major to the body, so callers can
    /// select the version-correct XML schema/namespace (e.g. 2007 for major 12).
    /// </summary>
    public static string Guarded(string version, Capability cap, Func<OneNoteSession, int, string> body) =>
        ToolError.Guard(() =>
        {
            var (clsid, major) = Resolve(version);
            if (!OneNoteCapabilities.Supports(major, cap))
                throw new NotSupportedInVersionException(major, cap.ToString());
            return body(OneNoteSession.For(clsid), major);
        });

    /// <summary>
    /// Resolves a version like <see cref="Resolve"/>, but when the token is null/empty
    /// it auto-detects the installed OneNote from the registry and uses that. Throws a
    /// clear <see cref="ArgumentException"/> when nothing is supplied and detection
    /// fails, so the caller knows to pass <c>version</c> explicitly. Used by the
    /// reading/navigation tools where <c>version</c> is optional; export/mutation tools
    /// keep <see cref="Resolve"/> and a required version by design.
    /// </summary>
    public static (string Clsid, int Major) ResolveOrDetect(string? version)
    {
        if (!string.IsNullOrWhiteSpace(version))
            return Resolve(version);

        var detected = OneNoteVersion.Detect()
            ?? throw new ArgumentException(
                "No OneNote version was supplied and none could be detected from the registry. " +
                "Pass version explicitly (e.g. 2016, 2013, 2010, 2007).");
        return Resolve(detected.Major.ToString(CultureInfo.InvariantCulture));
    }

    /// <summary>Auto-detecting counterpart of <see cref="Route"/>.</summary>
    public static OneNoteSession RouteAuto(string? version, Capability cap)
    {
        var (clsid, major) = ResolveOrDetect(version);
        if (!OneNoteCapabilities.Supports(major, cap))
            throw new NotSupportedInVersionException(major, cap.ToString());
        return OneNoteSession.For(clsid);
    }

    /// <summary>Auto-detecting counterpart of <see cref="Guarded(string, Capability, Func{OneNoteSession, string})"/>.</summary>
    public static string GuardedAuto(string? version, Capability cap, Func<OneNoteSession, string> body) =>
        ToolError.Guard(() => body(RouteAuto(version, cap)));

    /// <summary>Auto-detecting counterpart that also passes the resolved OneNote major.</summary>
    public static string GuardedAuto(string? version, Capability cap, Func<OneNoteSession, int, string> body) =>
        ToolError.Guard(() =>
        {
            var (clsid, major) = ResolveOrDetect(version);
            if (!OneNoteCapabilities.Supports(major, cap))
                throw new NotSupportedInVersionException(major, cap.ToString());
            return body(OneNoteSession.For(clsid), major);
        });
}
