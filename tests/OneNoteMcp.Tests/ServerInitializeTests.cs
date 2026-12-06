using System.IO.Pipelines;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Logging.Abstractions;
using ModelContextProtocol.Client;
using ModelContextProtocol.Protocol;
using OneNoteMcp;
using Xunit;

namespace OneNoteMcp.Tests;

/// <summary>
/// D1 regression guard: proves the server advertises <see cref="ServerInstructions.Text"/>
/// in the <c>initialize</c> response's top-level <c>instructions</c> field, and that
/// <c>serverInfo</c> is present. Uses the SDK's in-memory stream client/server pair with the
/// SAME MCP configuration as production (<see cref="ServerHost"/>): the MCP server is built with
/// <c>ServerInstructions.Text</c> and all tools discovered from the assembly; only the transport
/// differs (an in-memory pipe pair instead of stdio), so no real stdin/stdout or COM is involved.
/// This is COM-free and runs on Linux CI.
/// </summary>
public class ServerInitializeTests
{
    [Fact]
    public async Task Initialize_advertises_instructions_and_serverInfo()
    {
        using var cts = new CancellationTokenSource(TimeSpan.FromSeconds(30));

        // Two one-way pipes form a full-duplex channel between client and server.
        var clientToServer = new Pipe();
        var serverToClient = new Pipe();

        using var host = Host.CreateDefaultBuilder(Array.Empty<string>())
            .ConfigureLogging(logging => logging.ClearProviders())
            .ConfigureServices(services =>
            {
                services
                    .AddMcpServer(options => options.ServerInstructions = ServerInstructions.Text)
                    .WithStreamServerTransport(
                        clientToServer.Reader.AsStream(),
                        serverToClient.Writer.AsStream())
                    .WithToolsFromAssembly(typeof(ServerHost).Assembly);
            })
            .Build();

        await host.StartAsync(cts.Token);
        try
        {
            var clientTransport = new StreamClientTransport(
                clientToServer.Writer.AsStream(),
                serverToClient.Reader.AsStream(),
                NullLoggerFactory.Instance);

            // CreateAsync performs the initialize handshake, so once it returns the
            // negotiated server info and instructions are available on the client.
            await using var client = await McpClient.CreateAsync(
                clientTransport,
                new McpClientOptions
                {
                    ClientInfo = new Implementation { Name = "d1-test", Version = "1.0" },
                },
                NullLoggerFactory.Instance,
                cts.Token);

            // The instructions advertised in the initialize result must be EXACTLY the
            // const — this is the field that an MCP client surfaces to the agent.
            Assert.Equal(ServerInstructions.Text, client.ServerInstructions);

            // serverInfo must be present and named.
            Assert.NotNull(client.ServerInfo);
            Assert.False(string.IsNullOrWhiteSpace(client.ServerInfo!.Name));

            // A protocol version must have been negotiated (reported for the record).
            Assert.False(string.IsNullOrWhiteSpace(client.NegotiatedProtocolVersion));
        }
        finally
        {
            await host.StopAsync(cts.Token);
        }
    }
}
