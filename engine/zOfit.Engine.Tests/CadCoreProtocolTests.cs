using System.Net;
using System.Net.Sockets;
using System.Text;
using System.Text.Json;
using Xunit;
using ZOfit.Cad.Core;
using ZOfit.Engine.Parsers;

namespace ZOfit.Engine.Tests;

public class CadCoreProtocolTests
{
    [Fact]
    public void ActionRegistry_GetApiDocs_Includes_Every_Registered_Action_ZeroDocDrift()
    {
        var registry = new ActionRegistry(new InMemoryMockCadHost());
        var docs = registry.GetApiDocs(9879);

        Assert.Equal(registry.RegisteredActions.Count, docs.ActionCount);
        Assert.True(docs.ActionCount >= 30);
        foreach (var regAction in registry.RegisteredActions)
        {
            Assert.Contains(docs.Actions, a => string.Equals(a.Name, regAction.Name, StringComparison.OrdinalIgnoreCase));
        }
    }

    [Fact]
    public async Task CadTcpServer_And_AutoCadMcpClient_Roundtrip_Draw_Query_Takeoff_Highlight_And_Nod()
    {
        var host = new InMemoryMockCadHost();
        var registry = new ActionRegistry(host);
        using var server = new CadTcpServer(registry);
        int port = server.Start(0);

        var client = new AutoCadMcpClient("127.0.0.1", port);

        // Batch draw primitives
        string batchRaw = await client.BatchExecuteAsync(new object[]
        {
            new { action = "create_layer", parameters = new { name = "ZOFIT_SLAB", colorIndex = 3 } },
            new { action = "draw_rectangle", parameters = new { min = new[] { 0.0, 0.0 }, max = new[] { 4000.0, 5000.0 }, layer = "ZOFIT_SLAB" } },
            new { action = "draw_text", parameters = new { position = new[] { 1000.0, 2000.0 }, text = "S1 h=120", layer = "ZOFIT_SLAB" } },
            new { action = "nod_save", parameters = new { key = "SLAB_S1", payloadJson = "{\"mark\":\"S1\",\"thickness\":120}" } }
        });
        using (var batchDoc = JsonDocument.Parse(batchRaw))
        {
            Assert.True(batchDoc.RootElement.GetProperty("success").GetBoolean());
            Assert.Equal(4, batchDoc.RootElement.GetProperty("executedCount").GetInt32());
        }

        // Read drawing info & query entities
        var info = await client.GetDrawingInfoAsync();
        Assert.Equal("MockDrawing.dwg", info.FileName);
        Assert.Equal(2, info.EntityCount);

        var slabItems = await client.QueryEntitiesAsync(layer: "ZOFIT_SLAB");
        Assert.Equal(2, slabItems.Count);
        string rectHandle = slabItems.First(x => x.Type == "LWPOLYLINE").Handle;

        // Inspect & takeoff
        var inspected = await client.InspectEntitiesAsync(new[] { rectHandle });
        Assert.Single(inspected);
        Assert.Equal(20000000.0, inspected[0].Area); // 4000x5000 mm2

        var takeoff = await client.MeasureAndTakeoffAsync(layer: "ZOFIT_SLAB");
        Assert.Single(takeoff.Layers);
        Assert.Equal(20000000.0, takeoff.GrandTotalArea);

        // Visual QS Audit highlight
        await client.HighlightEntitiesAsync(new[] { rectHandle }, colorIndex: 1, zoomToFit: true);
        Assert.Contains(rectHandle, host.LastHighlightedHandles);

        // Verify NOD persistence roundtrip
        string nodGetRaw = await client.ExecuteActionAsync("nod_get", new { key = "SLAB_S1" });
        using var nodDoc = JsonDocument.Parse(nodGetRaw);
        Assert.True(nodDoc.RootElement.GetProperty("success").GetBoolean());
        string payloadStr = nodDoc.RootElement.GetProperty("data").GetProperty("payloadJson").GetString()!;
        using var innerDoc = JsonDocument.Parse(payloadStr);
        Assert.Equal("S1", innerDoc.RootElement.GetProperty("mark").GetString());
        Assert.Equal(120, innerDoc.RootElement.GetProperty("thickness").GetInt32());
    }

    [Fact]
    public async Task AutoCadMcpClient_ResolvePort_HonorsExplicitAndEnvPort()
    {
        var explicitClient = new AutoCadMcpClient("127.0.0.1", 12345);
        Assert.Equal(12345, await explicitClient.ResolvePortAsync());

        string? prev = Environment.GetEnvironmentVariable("ZOFIT_CAD_PORT");
        try
        {
            Environment.SetEnvironmentVariable("ZOFIT_CAD_PORT", "9899");
            var envClient = new AutoCadMcpClient("127.0.0.1", 0);
            Assert.Equal(9899, await envClient.ResolvePortAsync());
        }
        finally
        {
            Environment.SetEnvironmentVariable("ZOFIT_CAD_PORT", prev);
        }

        // Loopback probe test when env is unset and a listener is open on ephemeral/explicit port
        using var listener = new TcpListener(IPAddress.Loopback, 0);
        listener.Start();
        int livePort = ((IPEndPoint)listener.LocalEndpoint).Port;
        var direct = new AutoCadMcpClient("127.0.0.1", livePort);
        Assert.Equal(livePort, await direct.ResolvePortAsync());
    }
}
