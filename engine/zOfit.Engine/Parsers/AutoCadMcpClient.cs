using System.Net.Sockets;
using System.Text;
using System.Text.Json;
using ZOfit.Engine.Models;

namespace ZOfit.Engine.Parsers;

/// <summary>
/// Direct TCP client to communicate with zOfit Independent CAD Host (port 9879)
/// with automatic fallback to legacy bridge port 9877 on 127.0.0.1.
/// </summary>
public sealed class AutoCadMcpClient
{
    public const int PrimaryIndependentPort = 9879;
    public const int LegacyBridgePort = 9877;

    private readonly string _host;
    private readonly int _port;
    private readonly int _timeoutMs;

    public AutoCadMcpClient(string host = "127.0.0.1", int port = 0, int timeoutMs = 8000)
    {
        _host = host;
        _port = port;
        _timeoutMs = timeoutMs;
    }

    public async Task<int> ResolvePortAsync(CancellationToken ct = default)
    {
        if (_port > 0) return _port;

        string? envPort = Environment.GetEnvironmentVariable("ZOFIT_CAD_PORT");
        if (int.TryParse(envPort, out int custom) && custom > 0 && custom < 65536)
            return custom;

        foreach (int candidate in new[] { PrimaryIndependentPort, LegacyBridgePort })
        {
            try
            {
                using var probe = new TcpClient();
                using var probeCts = CancellationTokenSource.CreateLinkedTokenSource(ct);
                probeCts.CancelAfter(250);
                await probe.ConnectAsync(_host, candidate, probeCts.Token);
                return candidate;
            }
            catch
            {
                // Try next port
            }
        }

        return PrimaryIndependentPort;
    }

    public async Task<string> SendRpcAsync(string method, object? parameters = null)
    {
        using var client = new TcpClient();
        using var cts = new CancellationTokenSource(_timeoutMs);
        int targetPort = await ResolvePortAsync(cts.Token);

        await client.ConnectAsync(_host, targetPort, cts.Token);
        using var stream = client.GetStream();
        stream.ReadTimeout = _timeoutMs;
        stream.WriteTimeout = _timeoutMs;

        var payload = new
        {
            id = DateTimeOffset.UtcNow.ToUnixTimeMilliseconds(),
            method = method,
            @params = parameters ?? new { }
        };

        string jsonRequest = JsonSerializer.Serialize(payload) + "\n";
        byte[] reqBytes = Encoding.UTF8.GetBytes(jsonRequest);
        await stream.WriteAsync(reqBytes, cts.Token);

        var sb = new StringBuilder();
        byte[] buf = new byte[8192];
        while (!cts.IsCancellationRequested)
        {
            int read = await stream.ReadAsync(buf, cts.Token);
            if (read == 0) break;
            string chunk = Encoding.UTF8.GetString(buf, 0, read);
            sb.Append(chunk);
            if (chunk.Contains('\n')) break;
        }

        string rawResponse = sb.ToString().Trim();
        using var doc = JsonDocument.Parse(rawResponse);
        if (doc.RootElement.TryGetProperty("error", out var errProp) && errProp.ValueKind == JsonValueKind.String)
        {
            throw new InvalidOperationException($"AutoCAD MCP Error: {errProp.GetString()}");
        }

        if (doc.RootElement.TryGetProperty("result", out var resProp))
        {
            return resProp.GetRawText();
        }

        return rawResponse;
    }

    public async Task<CadDrawingInfoDto> GetDrawingInfoAsync()
    {
        string raw = await SendRpcAsync("get_drawing_info");
        return ParseDrawingInfo(raw);
    }

    public async Task<List<CadEntityItemDto>> GetSelectionAsync()
    {
        string raw = await SendRpcAsync("get_selection");
        return ParseEntityItems(raw);
    }

    public async Task<List<CadEntityItemDto>> QueryEntitiesAsync(
        double[]? windowMin = null,
        double[]? windowMax = null,
        string? textContains = null,
        int maxCount = 300,
        string? layer = null,
        string? entityType = null,
        string? blockName = null)
    {
        var p = new Dictionary<string, object>();
        if (windowMin != null) p["windowMin"] = windowMin;
        if (windowMax != null) p["windowMax"] = windowMax;
        if (!string.IsNullOrEmpty(textContains)) p["textContains"] = textContains;
        if (!string.IsNullOrEmpty(layer)) p["layer"] = layer;
        if (!string.IsNullOrEmpty(entityType)) p["entityType"] = entityType;
        if (!string.IsNullOrEmpty(blockName)) p["blockName"] = blockName;
        p["maxCount"] = maxCount;

        string raw = await SendRpcAsync("query_entities", p);
        return ParseEntityItems(raw);
    }

    public async Task<List<CadInspectedEntityDto>> InspectEntitiesAsync(IEnumerable<string> handles)
    {
        var handleList = handles.Where(h => !string.IsNullOrWhiteSpace(h)).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
        if (handleList.Count == 0) return new List<CadInspectedEntityDto>();
        string raw = await SendRpcAsync("inspect_entities", new { handles = handleList });
        return ParseInspectedEntities(raw);
    }

    public async Task<CadTakeoffSummaryDto> MeasureAndTakeoffAsync(IEnumerable<string>? handles = null, string? layer = null)
    {
        var p = new Dictionary<string, object>();
        if (handles != null)
        {
            var list = handles.Where(h => !string.IsNullOrWhiteSpace(h)).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
            if (list.Count > 0) p["handles"] = list;
        }
        if (!string.IsNullOrEmpty(layer)) p["layer"] = layer;
        string raw = await SendRpcAsync("measure_and_takeoff", p);
        return ParseTakeoffSummary(raw);
    }

    public async Task<string> ExecuteActionAsync(string action, object? parameters = null)
    {
        return await SendRpcAsync("execute_action", new { action, parameters = parameters ?? new { } });
    }

    public async Task<string> BatchExecuteAsync(IEnumerable<object> actions)
    {
        return await SendRpcAsync("batch_execute", new { actions });
    }

    public async Task<string> HighlightEntitiesAsync(IEnumerable<string> handles, int colorIndex = 3, bool zoomToFit = true)
    {
        var list = handles.Where(h => !string.IsNullOrWhiteSpace(h)).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
        return await ExecuteActionAsync("highlight_entities", new { handles = list, colorIndex, zoomToFit });
    }

    public static CadDrawingInfoDto ParseDrawingInfo(string rawResultJson)
    {
        var info = new CadDrawingInfoDto();
        if (string.IsNullOrWhiteSpace(rawResultJson)) return info;
        try
        {
            using var doc = JsonDocument.Parse(rawResultJson);
            var root = doc.RootElement;
            if (root.ValueKind != JsonValueKind.Object) return info;
            if (root.TryGetProperty("fileName", out var fn)) info.FileName = fn.GetString() ?? "";
            if (root.TryGetProperty("drawingName", out var dn) && string.IsNullOrEmpty(info.FileName)) info.FileName = dn.GetString() ?? "";
            if (root.TryGetProperty("name", out var nm) && string.IsNullOrEmpty(info.FileName)) info.FileName = nm.GetString() ?? "";
            if (root.TryGetProperty("fullPath", out var fp)) info.FullPath = fp.GetString() ?? "";
            if (root.TryGetProperty("drawingPath", out var dp) && string.IsNullOrEmpty(info.FullPath)) info.FullPath = dp.GetString() ?? "";
            if (root.TryGetProperty("entityCount", out var ec) && ec.TryGetInt32(out int cnt)) info.EntityCount = cnt;
            if (root.TryGetProperty("modelEntityCount", out var mec) && mec.TryGetInt32(out int mcnt)) info.EntityCount = mcnt;
            if (root.TryGetProperty("layers", out var ly) && ly.ValueKind == JsonValueKind.Array)
            {
                foreach (var el in ly.EnumerateArray())
                {
                    string? s = el.ValueKind == JsonValueKind.String ? el.GetString() : (el.TryGetProperty("name", out var ln) ? ln.GetString() : null);
                    if (!string.IsNullOrWhiteSpace(s)) info.Layers.Add(s);
                }
            }
            if (root.TryGetProperty("blockDefinitions", out var bd) && bd.ValueKind == JsonValueKind.Array)
            {
                foreach (var el in bd.EnumerateArray())
                {
                    string? s = el.ValueKind == JsonValueKind.String ? el.GetString() : (el.TryGetProperty("name", out var bn) ? bn.GetString() : null);
                    if (!string.IsNullOrWhiteSpace(s)) info.BlockNames.Add(s);
                }
            }
        }
        catch (JsonException ex)
        {
            throw new InvalidDataException($"Malformed AutoCAD drawing_info JSON: {ex.Message}", ex);
        }
        return info;
    }

    public static List<CadInspectedEntityDto> ParseInspectedEntities(string rawResultJson)
    {
        var list = new List<CadInspectedEntityDto>();
        if (string.IsNullOrWhiteSpace(rawResultJson)) return list;
        try
        {
            using var doc = JsonDocument.Parse(rawResultJson);
            var root = doc.RootElement;
            var arr = root;
            if (root.ValueKind == JsonValueKind.Object)
            {
                if (root.TryGetProperty("entities", out var ep) && ep.ValueKind == JsonValueKind.Array) arr = ep;
                else if (root.TryGetProperty("items", out var ip) && ip.ValueKind == JsonValueKind.Array) arr = ip;
            }
            if (arr.ValueKind != JsonValueKind.Array) return list;
            foreach (var el in arr.EnumerateArray())
            {
                var dto = new CadInspectedEntityDto();
                if (el.TryGetProperty("handle", out var h)) dto.Handle = h.GetString() ?? "";
                if (el.TryGetProperty("type", out var tp)) dto.Type = tp.GetString() ?? "";
                if (el.TryGetProperty("layer", out var l)) dto.Layer = l.GetString() ?? "";
                if (el.TryGetProperty("length", out var len) && len.TryGetDouble(out double lv)) dto.Length = lv;
                if (el.TryGetProperty("area", out var ar) && ar.TryGetDouble(out double av)) dto.Area = av;
                if (el.TryGetProperty("text", out var tx)) dto.Text = tx.GetString() ?? "";
                if (el.TryGetProperty("blockName", out var bn)) dto.BlockName = bn.GetString() ?? "";
                if (el.TryGetProperty("attributes", out var attr) && attr.ValueKind == JsonValueKind.Object)
                {
                    dto.Attributes = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                    foreach (var p in attr.EnumerateObject()) dto.Attributes[p.Name] = p.Value.GetString() ?? "";
                }
                list.Add(dto);
            }
        }
        catch (JsonException ex)
        {
            throw new InvalidDataException($"Malformed AutoCAD inspect_entities JSON: {ex.Message}", ex);
        }
        return list;
    }

    public static CadTakeoffSummaryDto ParseTakeoffSummary(string rawResultJson)
    {
        var summary = new CadTakeoffSummaryDto();
        if (string.IsNullOrWhiteSpace(rawResultJson)) return summary;
        try
        {
            using var doc = JsonDocument.Parse(rawResultJson);
            var root = doc.RootElement;
            if (root.ValueKind != JsonValueKind.Object) return summary;
            JsonElement? lyProp = null;
            if (root.TryGetProperty("byLayer", out var byLy) && byLy.ValueKind == JsonValueKind.Array) lyProp = byLy;
            else if (root.TryGetProperty("layers", out var lyAlt) && lyAlt.ValueKind == JsonValueKind.Array) lyProp = lyAlt;

            if (lyProp.HasValue)
            {
                foreach (var el in lyProp.Value.EnumerateArray())
                {
                    var row = new CadTakeoffLayerSummaryDto();
                    if (el.TryGetProperty("layer", out var l)) row.Layer = l.GetString() ?? "";
                    if (el.TryGetProperty("entityCount", out var ec) && ec.TryGetInt32(out int cnt)) row.EntityCount = cnt;
                    if (el.TryGetProperty("totalLength", out var tl) && tl.TryGetDouble(out double lv)) row.TotalLength = lv;
                    if (el.TryGetProperty("totalClosedArea", out var tca) && tca.TryGetDouble(out double cav)) row.TotalArea = cav;
                    else if (el.TryGetProperty("totalArea", out var ta) && ta.TryGetDouble(out double av)) row.TotalArea = av;
                    if (el.TryGetProperty("blockCounts", out var bc) && bc.ValueKind == JsonValueKind.Object)
                    {
                        foreach (var p in bc.EnumerateObject())
                        {
                            if (p.Value.TryGetInt32(out int bv)) row.BlockCounts[p.Name] = bv;
                        }
                    }
                    summary.Layers.Add(row);
                    summary.GrandTotalLength += row.TotalLength;
                    summary.GrandTotalArea += row.TotalArea;
                }
            }
        }
        catch (JsonException ex)
        {
            throw new InvalidDataException($"Malformed AutoCAD measure_and_takeoff JSON: {ex.Message}", ex);
        }
        return summary;
    }

    public static List<CadEntityItemDto> ParseEntityItems(string rawResultJson)
    {
        var items = new List<CadEntityItemDto>();
        if (string.IsNullOrWhiteSpace(rawResultJson))
        {
            return items;
        }

        try
        {
            using var doc = JsonDocument.Parse(rawResultJson);
            JsonElement root = doc.RootElement;
            JsonElement arr = root;

            if (root.ValueKind == JsonValueKind.Object)
            {
                if (root.TryGetProperty("items", out var itProp) && itProp.ValueKind == JsonValueKind.Array)
                {
                    arr = itProp;
                }
                else if (root.TryGetProperty("selection", out var selProp) && selProp.ValueKind == JsonValueKind.Array)
                {
                    arr = selProp;
                }
            }

            if (arr.ValueKind == JsonValueKind.Array)
            {
                foreach (var el in arr.EnumerateArray())
                {
                    var dto = new CadEntityItemDto();
                    if (el.TryGetProperty("handle", out var h)) dto.Handle = h.GetString() ?? "";
                    if (el.TryGetProperty("type", out var tp)) dto.Type = tp.GetString() ?? "";
                    if (el.TryGetProperty("entityType", out var etp) && string.IsNullOrEmpty(dto.Type)) dto.Type = etp.GetString() ?? "";
                    if (el.TryGetProperty("layer", out var l)) dto.Layer = l.GetString() ?? "";
                    if (el.TryGetProperty("text", out var tx)) dto.Text = tx.GetString() ?? "";
                    if (el.TryGetProperty("blockName", out var bn)) dto.BlockName = bn.GetString() ?? "";

                    if (el.TryGetProperty("position", out var pos) && pos.ValueKind == JsonValueKind.Array)
                    {
                        var coords = new List<double>();
                        foreach (var c in pos.EnumerateArray())
                        {
                            if (c.TryGetDouble(out double d)) coords.Add(d);
                        }
                        dto.Position = coords.ToArray();
                    }

                    if (el.TryGetProperty("bounds", out var bnd) && bnd.ValueKind == JsonValueKind.Object)
                    {
                        var b = new CadBoundsDto();
                        if (bnd.TryGetProperty("width", out var w)) b.Width = w.GetDouble();
                        if (bnd.TryGetProperty("height", out var ht)) b.Height = ht.GetDouble();
                        dto.Bounds = b;
                    }

                    if (el.TryGetProperty("attributes", out var attr) && attr.ValueKind == JsonValueKind.Object)
                    {
                        dto.Attributes = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                        foreach (var prop in attr.EnumerateObject())
                        {
                            dto.Attributes[prop.Name] = prop.Value.GetString() ?? "";
                        }
                    }

                    items.Add(dto);
                }
            }
        }
        catch (JsonException ex)
        {
            string snippet = rawResultJson.Length > 120 ? rawResultJson.Substring(0, 120) + "..." : rawResultJson;
            throw new InvalidDataException($"Malformed AutoCAD MCP JSON payload: {ex.Message} (snippet: {snippet})", ex);
        }

        return items;
    }
}
