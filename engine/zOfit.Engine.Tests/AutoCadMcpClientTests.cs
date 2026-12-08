using System.Net;
using System.Net.Sockets;
using System.Text;
using System.Text.Json;
using Xunit;
using ZOfit.Engine.Parsers;

namespace ZOfit.Engine.Tests;

public class AutoCadMcpClientTests
{
    [Fact]
    public void ParseEntityItems_ParsesItemsAndSelectionFormats()
    {
        string itemsJson = """
        {
          "items": [
            {
              "handle": "1A2B",
              "type": "TEXT",
              "layer": "REBAR",
              "text": "6D22",
              "position": [100.5, 200.0, 0.0],
              "bounds": { "width": 50.0, "height": 12.0 },
              "attributes": { "TENCK": "1MBX1" }
            }
          ]
        }
        """;
        var parsedItems = AutoCadMcpClient.ParseEntityItems(itemsJson);
        Assert.Single(parsedItems);
        Assert.Equal("1A2B", parsedItems[0].Handle);
        Assert.Equal("TEXT", parsedItems[0].Type);
        Assert.Equal("6D22", parsedItems[0].Text);
        Assert.Equal(100.5, parsedItems[0].Position[0]);
        Assert.Equal(50.0, parsedItems[0].Bounds!.Width);
        Assert.Equal("1MBX1", parsedItems[0].Attributes!["TENCK"]);

        string selJson = """{ "selection": [ { "handle": "FF", "type": "LINE", "layer": "0", "text": "" } ] }""";
        var parsedSel = AutoCadMcpClient.ParseEntityItems(selJson);
        Assert.Single(parsedSel);
        Assert.Equal("FF", parsedSel[0].Handle);
    }

    [Fact]
    public void ParseEntityItems_EmptyReturnsEmpty_MalformedThrowsInvalidDataException()
    {
        Assert.Empty(AutoCadMcpClient.ParseEntityItems(""));
        Assert.Empty(AutoCadMcpClient.ParseEntityItems("[]"));
        Assert.Empty(AutoCadMcpClient.ParseEntityItems("""{"items":[]}"""));

        Assert.Throws<InvalidDataException>(() => AutoCadMcpClient.ParseEntityItems("{not valid json"));
    }

    [Fact]
    public async Task GetSelectionAsync_RoundtripsViaLoopbackTcpAndSurfacesRpcErrors()
    {
        using var listener = new TcpListener(IPAddress.Loopback, 0);
        listener.Start();
        int port = ((IPEndPoint)listener.LocalEndpoint).Port;

        var serverTask = Task.Run(async () =>
        {
            // Request 1: valid selection
            using (var client = await listener.AcceptTcpClientAsync())
            using (var stream = client.GetStream())
            using (var reader = new StreamReader(stream, Encoding.UTF8))
            {
                string? reqLine = await reader.ReadLineAsync();
                Assert.NotNull(reqLine);
                Assert.Contains("get_selection", reqLine);
                string resp = JsonSerializer.Serialize(new
                {
                    id = 1,
                    result = new
                    {
                        items = new[]
                        {
                            new { handle = "H1", type = "TEXT", layer = "DIM", text = "C1 (400x400)", position = new[] { 10.0, 20.0 } }
                        }
                    }
                }) + "\n";
                byte[] bytes = Encoding.UTF8.GetBytes(resp);
                await stream.WriteAsync(bytes);
            }

            // Request 2: RPC error
            using (var client2 = await listener.AcceptTcpClientAsync())
            using (var stream2 = client2.GetStream())
            using (var reader2 = new StreamReader(stream2, Encoding.UTF8))
            {
                await reader2.ReadLineAsync();
                string errResp = "{\"id\":2,\"error\":\"No active AutoCAD document\"}\n";
                await stream2.WriteAsync(Encoding.UTF8.GetBytes(errResp));
            }
        });

        var mcp = new AutoCadMcpClient("127.0.0.1", port, 3000);
        var items = await mcp.GetSelectionAsync();
        Assert.Single(items);
        Assert.Equal("C1 (400x400)", items[0].Text);

        var ex = await Assert.ThrowsAsync<InvalidOperationException>(() => mcp.GetSelectionAsync());
        Assert.Contains("No active AutoCAD document", ex.Message);

        await serverTask;
    }

    [Fact]
    public async Task QueryEntitiesAsync_SendsFilterParametersOverTcp()
    {
        using var listener = new TcpListener(IPAddress.Loopback, 0);
        listener.Start();
        int port = ((IPEndPoint)listener.LocalEndpoint).Port;
        string? capturedReq = null;

        var serverTask = Task.Run(async () =>
        {
            using var client = await listener.AcceptTcpClientAsync();
            using var stream = client.GetStream();
            using var reader = new StreamReader(stream, Encoding.UTF8);
            capturedReq = await reader.ReadLineAsync();
            string resp = "{\"id\":1,\"result\":{\"items\":[{\"handle\":\"A1\",\"type\":\"MTEXT\",\"layer\":\"STR\",\"text\":\"1MBX2 (400x700)\",\"position\":[0,0]}]}}\n";
            await stream.WriteAsync(Encoding.UTF8.GetBytes(resp));
        });

        var mcp = new AutoCadMcpClient("127.0.0.1", port, 3000);
        var items = await mcp.QueryEntitiesAsync(new[] { 0.0, 0.0 }, new[] { 5000.0, 5000.0 }, "1MBX2", 50);

        await serverTask;
        Assert.NotNull(capturedReq);
        Assert.Contains("query_entities", capturedReq);
        Assert.Contains("1MBX2", capturedReq);
        Assert.Single(items);
        Assert.Equal("A1", items[0].Handle);
    }

    [Fact]
    public void ParseEntityItems_IgnoresNonArrayRootCleanly()
    {
        var res = AutoCadMcpClient.ParseEntityItems("""{"status":"ok","count":0}""");
        Assert.Empty(res);
    }

    [Fact]
    public void ParseExtendedRpcs_DrawingInfoInspectAndTakeoff_ParseCleanly()
    {
        string infoJson = """{"fileName":"S05.dwg","fullPath":"S05.dwg","entityCount":420,"layers":["0","STR_BEAM","STR_COL"],"blockDefinitions":["HA-COL"]}""";
        var info = AutoCadMcpClient.ParseDrawingInfo(infoJson);
        Assert.Equal("S05.dwg", info.FileName);
        Assert.Equal(420, info.EntityCount);
        Assert.Contains("STR_COL", info.Layers);
        Assert.Contains("HA-COL", info.BlockNames);

        string inspectJson = """{"entities":[{"handle":"A1","type":"LWPOLYLINE","layer":"WALL","length":12500.0,"area":0.0},{"handle":"B2","type":"HATCH","layer":"SLAB","length":0.0,"area":24000000.0}]}""";
        var inspected = AutoCadMcpClient.ParseInspectedEntities(inspectJson);
        Assert.Equal(2, inspected.Count);
        Assert.Equal(12500.0, inspected[0].Length);
        Assert.Equal(24000000.0, inspected[1].Area);

        string takeoffJson = """{"layers":[{"layer":"WALL","entityCount":3,"totalLength":36000.0,"totalArea":0.0,"blockCounts":{"DOOR":2}}]}""";
        var takeoff = AutoCadMcpClient.ParseTakeoffSummary(takeoffJson);
        Assert.Single(takeoff.Layers);
        Assert.Equal(36000.0, takeoff.GrandTotalLength);
        Assert.Equal(2, takeoff.Layers[0].BlockCounts["DOOR"]);
    }
}
