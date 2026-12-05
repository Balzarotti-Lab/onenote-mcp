using System;
using System.Linq;
using System.Reflection;
using ModelContextProtocol.Server;
using OneNoteMcp;
using OneNoteMcp.Tools;
using Xunit;

namespace OneNoteMcp.Tests;

/// <summary>
/// Guards the server <c>instructions</c> string (advertised to MCP clients at connect):
/// it must be present, reasonably sized, and reference tools by their CURRENT names, so a
/// tool rename cannot silently leave the connect-time guidance stale.
/// </summary>
public sealed class ServerInstructionsTests
{
    [Fact]
    public void Instructions_text_is_non_empty()
    {
        Assert.False(string.IsNullOrWhiteSpace(ServerInstructions.Text));
    }

    [Fact]
    public void Instructions_stay_under_the_word_budget()
    {
        var words = ServerInstructions.Text
            .Split(new[] { ' ', '\n', '\r', '\t' }, StringSplitOptions.RemoveEmptyEntries)
            .Length;
        Assert.InRange(words, 150, 400);
    }

    [Theory]
    [InlineData("onenote_ping")]
    [InlineData("onenote_find_pages")]
    [InlineData("onenote_get_page_structured")]
    [InlineData("onenote_get_page")]
    [InlineData("onenote_get_binary_page_content")]
    [InlineData("onenote_render_page")]
    [InlineData("onenote_update_page")]
    [InlineData("onenote_list_hierarchy")]
    [InlineData("onenote_list_pages")]
    public void Instructions_mention_key_tools_by_current_name(string toolName)
    {
        Assert.Contains(toolName, ServerInstructions.Text);
    }

    [Fact]
    public void Every_tool_named_in_instructions_actually_exists()
    {
        // Every onenote_* token the instructions mention must be a real, registered tool —
        // this is the assertion that fails if a tool is renamed but the guidance is not.
        var registered = DiscoverToolNames(typeof(DiagnosticsTool).Assembly);

        var mentioned = System.Text.RegularExpressions.Regex
            .Matches(ServerInstructions.Text, @"onenote_[a-z_]+")
            .Select(m => m.Value.TrimEnd('_'))
            .Distinct();

        foreach (var name in mentioned)
            Assert.Contains(name, registered);
    }

    private static System.Collections.Generic.HashSet<string> DiscoverToolNames(Assembly assembly) =>
        assembly.GetTypes()
            .Where(t => t.GetCustomAttribute<McpServerToolTypeAttribute>() is not null)
            .SelectMany(t => t.GetMethods(BindingFlags.Public | BindingFlags.Static | BindingFlags.Instance))
            .Select(m => (method: m, attr: m.GetCustomAttribute<McpServerToolAttribute>()))
            .Where(x => x.attr is not null)
            .Select(x => x.attr!.Name ?? x.method.Name)
            .ToHashSet();
}
