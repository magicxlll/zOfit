using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;
using ZOfit.Cad.Core;
using ZOfit.Cad.Core.Structural;
using ZOfit.Engine.Parsers;
using ZOfit.Engine.Sync;

namespace ZOfit.Engine.Mcp;

/// <summary>
/// Compressed-surface Model Context Protocol (MCP) JSON-RPC 2.0 router unifying
/// independent CAD Host TCP control (9879 -&gt; 9877 fallback), headless TCVN 5574:2018
/// structural checks, and zOfit Excel QS audit/sync tools. Shared by both
/// <c>zofit-engine --mcp</c> and <c>zofit-mcp</c>.
/// </summary>
public sealed class McpProtocolRouter
{
    private readonly Func<string, object?, Task<string>> _cadRpcInvoker;

    private static readonly JsonSerializerOptions JsonOpts = new()
    {
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        PropertyNameCaseInsensitive = true,
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull
    };

    public McpProtocolRouter(Func<string, object?, Task<string>>? cadRpcInvoker = null)
    {
        _cadRpcInvoker = cadRpcInvoker ?? DefaultCadRpcInvokerAsync;
    }

    private static async Task<string> DefaultCadRpcInvokerAsync(string method, object? parameters)
    {
        var client = new AutoCadMcpClient("127.0.0.1", 0);
        return await client.SendRpcAsync(method, parameters).ConfigureAwait(false);
    }

    public static async Task<int> RunStdioLoopAsync()
    {
        Console.InputEncoding = Encoding.UTF8;
        Console.OutputEncoding = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false);

        var router = new McpProtocolRouter();
        string? line;
        while ((line = await Console.In.ReadLineAsync().ConfigureAwait(false)) != null)
        {
            if (string.IsNullOrWhiteSpace(line)) continue;
            try
            {
                string? reply = await router.HandleLineAsync(line).ConfigureAwait(false);
                if (!string.IsNullOrEmpty(reply))
                {
                    await Console.Out.WriteLineAsync(reply).ConfigureAwait(false);
                    await Console.Out.FlushAsync().ConfigureAwait(false);
                }
            }
            catch (Exception ex)
            {
                await Console.Error.WriteLineAsync($"[zofit-mcp][ERR] {ex.Message}").ConfigureAwait(false);
            }
        }
        return 0;
    }

    public IReadOnlyList<object> GetToolDefinitions() => new object[]
    {
        ToolDef("zofit_cad_info", "Read active AutoCAD/ZWCAD drawing info (layers, blocks, units, entity count, extents).", "{}"),
        ToolDef("zofit_cad_selection", "Read currently selected CAD entities (Handle, type, layer, coordinates, text, attributes).", "{}"),
        ToolDef("zofit_cad_query", "Query CAD ModelSpace entities by layer, entityType, textContains, blockName, windowMin/Max, maxCount.",
            """{"type":"object","properties":{"layer":{"type":"string"},"entityType":{"type":"string"},"textContains":{"type":"string"},"blockName":{"type":"string"},"maxCount":{"type":"integer"}}}"""),
        ToolDef("zofit_cad_inspect", "Inspect CAD entity vertices, length, area, attributes by handles.",
            """{"type":"object","required":["handles"],"properties":{"handles":{"type":"array","items":{"type":"string"}}}}"""),
        ToolDef("zofit_cad_takeoff", "Aggregate entity lengths, closed areas and block counts by layer.",
            """{"type":"object","properties":{"layer":{"type":"string"},"handles":{"type":"array","items":{"type":"string"}}}}"""),
        ToolDef("zofit_qs_audit", "Run headless TCVN 5574:2018 / 5575:2024 checks (beam, slab, column, foundation, wall, stair, general_notes, shop_cut_1d) & generate D01..D41 rebar quantities.",
            """{"type":"object","required":["kind"],"properties":{"kind":{"type":"string","enum":["beam","slab","column","foundation","wall","stair","general_notes","shop_cut_1d"]},"autoFix":{"type":"boolean"},"payload":{"type":"object"}}}"""),
        ToolDef("zofit_sync_cad_excel", "Highlight CAD handles for Visual QS Audit or build/parse OOXML CustomXMLParts ElementId<->CadHandle trace.",
            """{"type":"object","required":["mode"],"properties":{"mode":{"type":"string","enum":["highlight","serialize_trace"]},"handles":{"type":"array","items":{"type":"string"}},"colorIndex":{"type":"integer"},"zoomToFit":{"type":"boolean"},"workbookKey":{"type":"string"}}}"""),
        ToolDef("zofit_excel_info", "Query local zOfit Engine version, distribution profile and command capabilities.", "{}"),
        ToolDef("zofit_execute_action", "Execute any registered CAD or StructuralKernel action (detail_*, list_*, get_*, delete_*, draw_*, layer, block, transform, nod_*, check_*, generate_general_notes, optimize_shop_cut_1d, plot_to_pdf).",
            """{"type":"object","required":["action"],"properties":{"action":{"type":"string"},"parameters":{"type":"object"}}}"""),
        ToolDef("zofit_batch_execute", "Execute multiple CAD/QS actions in a single batched roundtrip.",
            """{"type":"object","required":["actions"],"properties":{"actions":{"type":"array","items":{"type":"object"}}}}"""),
        ToolDef("zofit_get_api_docs", "Return live Code-First ActionRegistry documentation (0% doc-drift) plus zOfit QS workflow.", "{}")
    };

    private static object ToolDef(string name, string description, string schemaJson)
        => new { name, description, inputSchema = JsonDocument.Parse(schemaJson).RootElement };

    public async Task<string?> HandleLineAsync(string rawLine)
    {
        if (string.IsNullOrWhiteSpace(rawLine)) return null;

        using var doc = JsonDocument.Parse(rawLine);
        var root = doc.RootElement;
        JsonElement? idEl = root.TryGetProperty("id", out var idProp) ? idProp.Clone() : null;
        string method = root.TryGetProperty("method", out var mProp) ? (mProp.GetString() ?? "") : "";
        JsonElement? paramsEl = root.TryGetProperty("params", out var pProp) ? pProp.Clone() : null;

        // Notifications have no id -> no response emitted
        if (!idEl.HasValue && method.StartsWith("notifications/", StringComparison.OrdinalIgnoreCase))
            return null;

        try
        {
            object result = method switch
            {
                "initialize" => new
                {
                    protocolVersion = "2024-11-05",
                    capabilities = new { tools = new { } },
                    serverInfo = new { name = "zofit-mcp", version = Program.GetAppVersion() }
                },
                "ping" => new { ok = true, server = "zofit-mcp" },
                "tools/list" => new { tools = GetToolDefinitions() },
                "tools/call" => await HandleToolCallAsync(paramsEl).ConfigureAwait(false),
                _ => throw new InvalidOperationException($"Unknown MCP method: {method}")
            };

            return JsonSerializer.Serialize(new { jsonrpc = "2.0", id = idEl, result }, JsonOpts);
        }
        catch (Exception ex)
        {
            return JsonSerializer.Serialize(new
            {
                jsonrpc = "2.0",
                id = idEl,
                error = new { code = -32603, message = ex.Message }
            }, JsonOpts);
        }
    }

    private async Task<object> HandleToolCallAsync(JsonElement? paramsEl)
    {
        string toolName = paramsEl.HasValue && paramsEl.Value.TryGetProperty("name", out var nProp)
            ? (nProp.GetString() ?? "")
            : throw new InvalidOperationException("Missing tool name.");
        JsonElement? args = paramsEl.Value.TryGetProperty("arguments", out var aProp) ? aProp : null;

        string payloadText = toolName switch
        {
            "zofit_cad_info" => await _cadRpcInvoker("get_drawing_info", new { }).ConfigureAwait(false),
            "zofit_cad_selection" => await _cadRpcInvoker("get_selection", new { }).ConfigureAwait(false),
            "zofit_cad_query" => await _cadRpcInvoker("query_entities", ToObj(args)).ConfigureAwait(false),
            "zofit_cad_inspect" => await _cadRpcInvoker("inspect_entities", ToObj(args)).ConfigureAwait(false),
            "zofit_cad_takeoff" => await _cadRpcInvoker("measure_and_takeoff", ToObj(args)).ConfigureAwait(false),
            "zofit_execute_action" => await _cadRpcInvoker("execute_action", ToObj(args)).ConfigureAwait(false),
            "zofit_batch_execute" => await _cadRpcInvoker("batch_execute", ToObj(args)).ConfigureAwait(false),
            "zofit_qs_audit" => ExecuteHeadlessAudit(args),
            "zofit_sync_cad_excel" => await ExecuteSyncOrHighlightAsync(args).ConfigureAwait(false),
            "zofit_excel_info" => Program.Dispatch("ping", "{}"),
            "zofit_get_api_docs" => BuildSelfDocs(),
            _ => throw new InvalidOperationException($"Unknown tool: {toolName}")
        };

        return new
        {
            content = new[]
            {
                new { type = "text", text = payloadText }
            }
        };
    }

    private static object? ToObj(JsonElement? el) => el.HasValue ? el.Value : new { };

    private static string ExecuteHeadlessAudit(JsonElement? args)
    {
        if (!args.HasValue || !args.Value.TryGetProperty("kind", out var kProp))
            throw new InvalidOperationException("Missing 'kind' argument for zofit_qs_audit.");

        string kind = (kProp.GetString() ?? "").Trim().ToLowerInvariant();
        string payloadJson = args.Value.TryGetProperty("payload", out var pProp) ? pProp.GetRawText() : "{}";
        bool autoFix = args.Value.TryGetProperty("autoFix", out var afProp) && afProp.ValueKind == JsonValueKind.True;

        object res = kind switch
        {
            "beam" => StructuralCheckKernel.CheckBeam(JsonSerializer.Deserialize<BeamCheckInput>(payloadJson, JsonOpts) ?? new BeamCheckInput()),
            "slab" => StructuralCheckKernel.CheckSlab(JsonSerializer.Deserialize<SlabCheckInput>(payloadJson, JsonOpts) ?? new SlabCheckInput()),
            "column" => StructuralCheckKernel.CheckColumn(JsonSerializer.Deserialize<ColumnCheckInput>(payloadJson, JsonOpts) ?? new ColumnCheckInput()),
            "foundation" => StructuralCheckKernel.CheckFoundation(JsonSerializer.Deserialize<FoundationCheckInput>(payloadJson, JsonOpts) ?? new FoundationCheckInput()),
            "wall" => WallTankDetailingEngine.CheckWall(JsonSerializer.Deserialize<WallDetailInput>(payloadJson, JsonOpts) ?? new WallDetailInput()),
            "stair" => StairDetailingEngine.CheckStair(JsonSerializer.Deserialize<StairDetailInput>(payloadJson, JsonOpts) ?? new StairDetailInput()),
            "general_notes" => GeneralNotesEngine.AuditStandards(JsonSerializer.Deserialize<GeneralNotesInput>(payloadJson, JsonOpts) ?? new GeneralNotesInput(), autoFix),
            "shop_cut_1d" => ShopCut1DEngine.Optimize(JsonSerializer.Deserialize<ShopCut1DInput>(payloadJson, JsonOpts) ?? new ShopCut1DInput()),
            _ => throw new InvalidOperationException($"Unsupported audit kind: {kind}")
        };

        return JsonSerializer.Serialize(res, JsonOpts);
    }

    private async Task<string> ExecuteSyncOrHighlightAsync(JsonElement? args)
    {
        string mode = args.HasValue && args.Value.TryGetProperty("mode", out var mProp)
            ? (mProp.GetString() ?? "highlight").Trim().ToLowerInvariant()
            : "highlight";

        if (mode == "serialize_trace")
        {
            string wbKey = args!.Value.TryGetProperty("workbookKey", out var wProp) ? (wProp.GetString() ?? "zOfit") : "zOfit";
            var entries = args.Value.TryGetProperty("entries", out var eProp) && eProp.ValueKind == JsonValueKind.Array
                ? (JsonSerializer.Deserialize<List<CustomXmlTraceEntry>>(eProp.GetRawText(), JsonOpts) ?? new List<CustomXmlTraceEntry>())
                : new List<CustomXmlTraceEntry>();
            string xml = CustomXmlTraceStore.Serialize(wbKey, entries);
            return JsonSerializer.Serialize(new { ok = true, count = entries.Count, xml }, JsonOpts);
        }

        return await _cadRpcInvoker("execute_action", new
        {
            action = "highlight_entities",
            parameters = ToObj(args)
        }).ConfigureAwait(false);
    }

    private static string BuildSelfDocs()
    {
        var reg = new ActionRegistry(new InMemoryMockCadHost());
        var docs = reg.GetApiDocs(CadTcpServer.DefaultPort);
        docs.Workflow = "1) zofit_cad_info -> 2) zofit_cad_selection/query -> 3) zofit_qs_audit (TCVN) -> 4) zofit_execute_action/batch -> 5) zofit_sync_cad_excel (NOD <-> CustomXMLParts)";
        return JsonSerializer.Serialize(docs, JsonOpts);
    }
}
