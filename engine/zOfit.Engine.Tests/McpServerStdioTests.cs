using System.Text.Json;
using Xunit;
using ZOfit.Cad.Core;
using ZOfit.Engine.Mcp;
using ZOfit.Engine.Sync;

namespace ZOfit.Engine.Tests;

public class McpServerStdioTests
{
    [Fact]
    public async Task McpProtocolRouter_Initialize_ToolsList_Audit_And_SelfDocs_Work()
    {
        var mockHost = new InMemoryMockCadHost();
        var reg = new ActionRegistry(mockHost);
        var router = new McpProtocolRouter((method, p) =>
        {
            var res = reg.DispatchRpc(method, p as JsonElement?);
            return Task.FromResult(JsonSerializer.Serialize(res, new JsonSerializerOptions { PropertyNamingPolicy = JsonNamingPolicy.CamelCase }));
        });

        string? initReply = await router.HandleLineAsync("""{"jsonrpc":"2.0","id":1,"method":"initialize","params":{}}""");
        Assert.NotNull(initReply);
        Assert.Contains("zofit-mcp", initReply);

        string? listReply = await router.HandleLineAsync("""{"jsonrpc":"2.0","id":2,"method":"tools/list"}""");
        Assert.NotNull(listReply);
        using (var doc = JsonDocument.Parse(listReply!))
        {
            var tools = doc.RootElement.GetProperty("result").GetProperty("tools");
            Assert.Equal(11, tools.GetArrayLength());
        }

        // Call zofit_get_api_docs
        string? docsReply = await router.HandleLineAsync("""{"jsonrpc":"2.0","id":3,"method":"tools/call","params":{"name":"zofit_get_api_docs","arguments":{}}}""");
        Assert.NotNull(docsReply);
        Assert.Contains("detail_beam", docsReply);
        Assert.Contains("plot_to_pdf", docsReply);

        // Call zofit_qs_audit on slab
        string? auditReply = await router.HandleLineAsync("""{"jsonrpc":"2.0","id":4,"method":"tools/call","params":{"name":"zofit_qs_audit","arguments":{"kind":"slab","payload":{"mark":"S1","panels":[{"mark":"S1","widthMm":5000,"heightMm":4000,"thicknessMm":100,"bottomSpacingXMm":250}]}}}}""");
        Assert.NotNull(auditReply);
        Assert.Contains("W02", auditReply);
        Assert.Contains("W04", auditReply);

        // Call zofit_qs_audit on wall, stair, general_notes, shop_cut_1d
        string? wallAudit = await router.HandleLineAsync("""{"jsonrpc":"2.0","id":6,"method":"tools/call","params":{"name":"zofit_qs_audit","arguments":{"kind":"wall","payload":{"mark":"V1","thicknessMm":120,"isTank":true}}}}""");
        Assert.Contains("TCVN_WALL_THK", wallAudit);

        string? stairAudit = await router.HandleLineAsync("""{"jsonrpc":"2.0","id":7,"method":"tools/call","params":{"name":"zofit_qs_audit","arguments":{"kind":"stair","payload":{"mark":"ST1","waistThicknessMm":90}}}}""");
        Assert.Contains("TCVN_STAIR_THK", stairAudit);

        string? notesAudit = await router.HandleLineAsync("""{"jsonrpc":"2.0","id":8,"method":"tools/call","params":{"name":"zofit_qs_audit","arguments":{"kind":"general_notes","autoFix":true,"payload":{"standardCodes":["TCVN 5574:2012","TCVN 2737:1995"]}}}}""");
        Assert.Contains("TCVN 5574:2018", notesAudit);
        Assert.Contains("TCVN 2737:2023", notesAudit);

        string? cutAudit = await router.HandleLineAsync("""{"jsonrpc":"2.0","id":9,"method":"tools/call","params":{"name":"zofit_qs_audit","arguments":{"kind":"shop_cut_1d","payload":{"elementMark":"BM1","stockLengthMm":11700,"items":[{"mark":"1","dia":22,"lengthMm":15000,"countPerMember":2,"memberCount":1}]}}}}""");
        Assert.Contains("totalCouplers", cutAudit);

        // Call zofit_sync_cad_excel in serialize_trace mode
        string? syncReply = await router.HandleLineAsync("""{"jsonrpc":"2.0","id":5,"method":"tools/call","params":{"name":"zofit_sync_cad_excel","arguments":{"mode":"serialize_trace","workbookKey":"B49","entries":[{"elementId":"B49-FTG-PC1","cadHandle":"1A2B","nodKey":"FTG_PC1","sheetName":"49_Detail","detailRow":15}]}}}""");
        Assert.NotNull(syncReply);
        Assert.Contains("zOfitTrace", syncReply);
    }

    [Fact]
    public void CustomXmlTraceStore_Serialize_And_Parse_Roundtrips_Cleanly()
    {
        var entries = new[]
        {
            new CustomXmlTraceEntry { ElementId = "B49-BM-D1", CadHandle = "A12F", NodKey = "BEAM_D1", SheetName = "49_Detail", DetailRow = 22, ContentHash = "abc123" },
            new CustomXmlTraceEntry { ElementId = "B49-SL-S1", CadHandle = "B401", NodKey = "SLAB_S1", SheetName = "49_Detail", DetailRow = 35, ContentHash = "def456" }
        };

        string xml = CustomXmlTraceStore.Serialize("B49", entries);
        var (wbKey, parsed) = CustomXmlTraceStore.Parse(xml);

        Assert.Equal("B49", wbKey);
        Assert.Equal(2, parsed.Count);
        Assert.Equal("A12F", parsed[0].CadHandle);
        Assert.Equal(35, parsed[1].DetailRow);
    }
}
