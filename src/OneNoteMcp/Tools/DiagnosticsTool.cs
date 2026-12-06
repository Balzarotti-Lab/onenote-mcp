using System;
using System.ComponentModel;
using System.Reflection;
using System.Runtime.Versioning;
using System.Text.Json;
using ModelContextProtocol.Server;
using OneNoteMcp.Interop;
using OneNoteMcp.Model;

namespace OneNoteMcp.Tools;

/// <summary>Immutable snapshot of server/OneNote health for a single diagnostics report.</summary>
public sealed record DiagnosticsInfo(
    string ServerVersion,
    string OneNoteVersion,
    bool Running,
    int? OpenNotebookCount,
    string? LastError);

/// <summary>
/// Diagnostics tool reporting server health, detected OneNote version, and COM
/// availability. Never launches OneNote — version detection is registry-only and
/// the COM probe runs only when OneNote is already running.
/// </summary>
[McpServerToolType]
[SupportedOSPlatform("windows")]
public static class DiagnosticsTool
{
    [McpServerTool(Name = "onenote_ping")]
    [Description(
        "Fast health check: returns compact JSON {server, oneNote, running} — the server version, the detected OneNote " +
        "version, and whether OneNote is running. Never launches OneNote and makes no COM call. Use this first to confirm " +
        "the server is up and which OneNote it will talk to; for open-notebook count and last error use onenote_diagnostics.")]
    public static string Ping() =>
        JsonSerializer.Serialize(new
        {
            server = ServerVersion,
            oneNote = OneNoteVersion.Detect()?.DisplayName ?? "not detected",
            running = System.Diagnostics.Process.GetProcessesByName("ONENOTE").Length > 0,
        });

    [McpServerTool(Name = "onenote_diagnostics")]
    [Description(
        "Returns a one-line diagnostics report: server version, detected OneNote version, running state, open-notebook " +
        "count, and last error. Probes COM only when OneNote is already running (never launches it). For a quick up/down " +
        "check prefer onenote_ping. version is optional (auto-detected).")]
    public static string OneNoteDiagnostics(
        [Description("OneNote version token: 2007, 2010, 2013, 2016, an Office major (12/14/16), or a CLSID. Optional; auto-detected when omitted.")] string? version = null) =>
        Format(Collect(version));

    /// <summary>
    /// Renders a diagnostics snapshot to a single stable line. Pure: no process or
    /// COM access, so callers get a complete report regardless of machine state.
    /// </summary>
    public static string Format(DiagnosticsInfo info) =>
        $"OneNoteMcp server {info.ServerVersion} | OneNote {info.OneNoteVersion} | running {(info.Running ? "yes" : "no")} | open notebooks {(info.OpenNotebookCount?.ToString() ?? "n/a")} | last error {info.LastError ?? "none"}";

    /// <summary>
    /// Gathers live diagnostics. The open-notebook probe runs only when OneNote is
    /// already running and COM is available, so it never launches OneNote or trips
    /// the first-run modal dialog.
    /// </summary>
    private static DiagnosticsInfo Collect(string? version)
    {
        var oneNoteVersion = OneNoteVersion.Detect()?.DisplayName ?? "not detected";
        var running = System.Diagnostics.Process.GetProcessesByName("ONENOTE").Length > 0;

        int? openNotebookCount = null;
        string? probeError = null;

        // Defensively resolve the version (auto-detecting when omitted) — a bad or
        // missing token must not crash diagnostics.
        string? clsid = null;
        try { (clsid, _) = ToolVersion.ResolveOrDetect(version); } catch { /* leave clsid null */ }

        if (running && OneNoteSession.IsComAvailable && clsid is not null)
        {
            try
            {
                var xml = OneNoteSession.For(clsid).GetHierarchy(
                    "", OneNoteScope.HsNotebooks, OneNoteXmlSchema.Xs2013);
                openNotebookCount = HierarchyParser.ParseNotebooks(xml).Count;
            }
            catch (Exception ex)
            {
                probeError = ComErrorMapper.Describe(ex);
            }
        }

        return new DiagnosticsInfo(
            ServerVersion,
            oneNoteVersion,
            running,
            openNotebookCount,
            probeError ?? OneNoteSession.LastComError);
    }

    /// <summary>Informational assembly version, e.g. "1.0.0".</summary>
    public static string ServerVersion =>
        typeof(DiagnosticsTool).Assembly
            .GetCustomAttribute<AssemblyInformationalVersionAttribute>()?.InformationalVersion
        ?? typeof(DiagnosticsTool).Assembly.GetName().Version?.ToString()
        ?? "0.0.0";
}
