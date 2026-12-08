using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.Json;

namespace ZOfit.Cad.Core;

public sealed class ActionDescriptor
{
    public string Name { get; set; } = string.Empty;
    public string Category { get; set; } = string.Empty;
    public string Description { get; set; } = string.Empty;
    public string ParametersSchema { get; set; } = "{}";
    public Func<JsonElement?, CadActionResult> Handler { get; set; } = _ => new CadActionResult { Success = false };
}

/// <summary>
/// Code-first action dispatcher whose registered descriptors automatically populate
/// <see cref="GetApiDocs"/> to prevent doc-drift between code and MCP tool metadata.
/// </summary>
public sealed class ActionRegistry
{
    private readonly ICadHostAdapter _host;
    private readonly Dictionary<string, ActionDescriptor> _actions = new(StringComparer.OrdinalIgnoreCase);

    private static readonly JsonSerializerOptions JsonOpts = new()
    {
        PropertyNameCaseInsensitive = true
    };

    public ActionRegistry(ICadHostAdapter host)
    {
        _host = host ?? throw new ArgumentNullException(nameof(host));
        RegisterBuiltInActions();
    }

    public IReadOnlyCollection<ActionDescriptor> RegisteredActions => _actions.Values;

    public CadApiDocsResponse GetApiDocs(int port)
    {
        return new CadApiDocsResponse
        {
            Port = port,
            Host = $"{_host.HostName} ({_host.HostVersion})",
            ActionCount = _actions.Count,
            Actions = _actions.Values
                .OrderBy(a => a.Category, StringComparer.OrdinalIgnoreCase)
                .ThenBy(a => a.Name, StringComparer.OrdinalIgnoreCase)
                .Select(a => new CadApiActionDoc
                {
                    Name = a.Name,
                    Category = a.Category,
                    Description = a.Description,
                    ParametersSchema = a.ParametersSchema
                })
                .ToList()
        };
    }

    public object DispatchRpc(string method, JsonElement? paramsEl, int port = 9879)
    {
        switch ((method ?? string.Empty).Trim().ToLowerInvariant())
        {
            case "ping":
                return new { ok = true, host = _host.HostName, version = _host.HostVersion, port };
            case "get_api_docs":
                return GetApiDocs(port);
            case "get_drawing_info":
                return _host.GetDrawingInfo();
            case "get_selection":
            {
                var items = _host.GetSelection();
                return new { count = items.Count, items };
            }
            case "query_entities":
            {
                var filter = paramsEl.HasValue && paramsEl.Value.ValueKind == JsonValueKind.Object
                    ? (JsonSerializer.Deserialize<CadQueryFilter>(paramsEl.Value.GetRawText(), JsonOpts) ?? new CadQueryFilter())
                    : new CadQueryFilter();
                var items = _host.QueryEntities(filter);
                return new { totalMatched = items.Count, returnedCount = items.Count, items };
            }
            case "inspect_entities":
            {
                var handles = GetStringList(paramsEl, "handles");
                var items = _host.InspectEntities(handles);
                return new { count = items.Count, items };
            }
            case "measure_and_takeoff":
            {
                var handles = GetStringList(paramsEl, "handles");
                string? layer = GetString(paramsEl, "layer");
                return _host.MeasureAndTakeoff(handles.Count > 0 ? handles : null, layer);
            }
            case "execute_action":
            {
                string actionName = GetString(paramsEl, "action")
                    ?? throw new InvalidOperationException("Missing required parameter 'action'.");
                JsonElement? actionParams = TryGetProp(paramsEl, "parameters");
                return ExecuteAction(actionName, actionParams);
            }
            case "batch_execute":
            {
                var calls = new List<CadActionCall>();
                var actionsProp = TryGetProp(paramsEl, "actions");
                if (actionsProp.HasValue && actionsProp.Value.ValueKind == JsonValueKind.Array)
                {
                    foreach (var el in actionsProp.Value.EnumerateArray())
                    {
                        var call = JsonSerializer.Deserialize<CadActionCall>(el.GetRawText(), JsonOpts);
                        if (call != null && !string.IsNullOrWhiteSpace(call.Action))
                            calls.Add(call);
                    }
                }
                var batch = new CadBatchResult();
                foreach (var c in calls)
                {
                    var res = ExecuteAction(c.Action, c.Parameters);
                    batch.Results.Add(res);
                    if (!res.Success) batch.Success = false;
                }
                batch.ExecutedCount = batch.Results.Count;
                return batch;
            }
            default:
                throw new InvalidOperationException($"Unsupported RPC method: '{method}'.");
        }
    }

    public CadActionResult ExecuteAction(string actionName, JsonElement? parameters)
    {
        if (!_actions.TryGetValue(actionName.Trim(), out var desc))
            throw new InvalidOperationException($"[zOfit CAD Bridge] Action khong duoc ho tro: {actionName}");
        return desc.Handler(parameters);
    }

    private void Register(string name, string category, string description, string schema, Func<JsonElement?, CadActionResult> handler)
    {
        _actions[name] = new ActionDescriptor
        {
            Name = name,
            Category = category,
            Description = description,
            ParametersSchema = schema,
            Handler = handler
        };
    }

    private void RegisterBuiltInActions()
    {
        // Primitives & Annotations
        Register("draw_line", "Primitives", "Draw a LINE in ModelSpace.", "{ start: [x,y,z?], end: [x,y,z?], layer?, colorIndex? }", p =>
        {
            string h = _host.DrawLine(GetPoint(p, "start"), GetPoint(p, "end"), GetString(p, "layer"), GetNullableInt(p, "colorIndex"));
            return Ok("draw_line", "Created LINE", new[] { h });
        });

        Register("draw_polyline", "Primitives", "Draw a LWPOLYLINE in ModelSpace.", "{ points: [[x,y],...], closed?, constantWidth?, layer?, colorIndex? }", p =>
        {
            string h = _host.DrawPolyline(GetPointList(p, "points"), GetBool(p, "closed"), GetDouble(p, "constantWidth"), GetString(p, "layer"), GetNullableInt(p, "colorIndex"));
            return Ok("draw_polyline", "Created LWPOLYLINE", new[] { h });
        });

        Register("draw_rectangle", "Primitives", "Draw closed rectangle polyline.", "{ min: [x,y], max: [x,y], constantWidth?, layer?, colorIndex? }", p =>
        {
            string h = _host.DrawRectangle(GetPoint(p, "min"), GetPoint(p, "max"), GetDouble(p, "constantWidth"), GetString(p, "layer"), GetNullableInt(p, "colorIndex"));
            return Ok("draw_rectangle", "Created Rectangle", new[] { h });
        });

        Register("draw_circle", "Primitives", "Draw CIRCLE.", "{ center: [x,y,z?], radius, layer?, colorIndex? }", p =>
        {
            string h = _host.DrawCircle(GetPoint(p, "center"), GetDouble(p, "radius", 100), GetString(p, "layer"), GetNullableInt(p, "colorIndex"));
            return Ok("draw_circle", "Created CIRCLE", new[] { h });
        });

        Register("draw_arc", "Primitives", "Draw ARC.", "{ center: [x,y,z?], radius, startAngleDeg, endAngleDeg, layer?, colorIndex? }", p =>
        {
            string h = _host.DrawArc(GetPoint(p, "center"), GetDouble(p, "radius", 100), GetDouble(p, "startAngleDeg"), GetDouble(p, "endAngleDeg", 90), GetString(p, "layer"), GetNullableInt(p, "colorIndex"));
            return Ok("draw_arc", "Created ARC", new[] { h });
        });

        Register("draw_text", "Annotation", "Draw single-line DBText.", "{ position: [x,y], text, height?, rotationDeg?, layer?, colorIndex? }", p =>
        {
            string h = _host.DrawText(GetPoint(p, "position"), GetString(p, "text") ?? "", GetDouble(p, "height", 250), GetDouble(p, "rotationDeg"), GetString(p, "layer"), GetNullableInt(p, "colorIndex"));
            return Ok("draw_text", "Created DBText", new[] { h });
        });

        Register("draw_mtext", "Annotation", "Draw multi-line MText.", "{ position: [x,y], text, height?, width?, layer?, colorIndex? }", p =>
        {
            string h = _host.DrawMText(GetPoint(p, "position"), GetString(p, "text") ?? "", GetDouble(p, "height", 250), GetDouble(p, "width", 2000), GetString(p, "layer"), GetNullableInt(p, "colorIndex"));
            return Ok("draw_mtext", "Created MText", new[] { h });
        });

        Register("draw_dimension", "Annotation", "Draw aligned dimension.", "{ p1: [x,y], p2: [x,y], offset?, text?, layer? }", p =>
        {
            string h = _host.DrawDimension(GetPoint(p, "p1"), GetPoint(p, "p2"), GetDouble(p, "offset", 500), GetString(p, "text"), GetString(p, "layer"));
            return Ok("draw_dimension", "Created Dimension", new[] { h });
        });

        Register("draw_hatch", "Annotation", "Draw HATCH boundary.", "{ points: [[x,y],...], pattern?, scale?, layer?, colorIndex? }", p =>
        {
            string h = _host.DrawHatch(GetPointList(p, "points"), GetString(p, "pattern") ?? "SOLID", GetDouble(p, "scale", 1.0), GetString(p, "layer"), GetNullableInt(p, "colorIndex"));
            return Ok("draw_hatch", "Created Hatch", new[] { h });
        });

        Register("draw_table", "Annotation", "Draw native CAD Table.", "{ position: [x,y], title?, headers: [...], rows: [[...]], rowHeight?, columnWidth?, textHeight?, layer? }", p =>
        {
            var headers = GetStringList(p, "headers");
            var rows = GetStringMatrix(p, "rows");
            string h = _host.DrawTable(GetPoint(p, "position"), GetString(p, "title"), headers, rows, GetDouble(p, "rowHeight", 600), GetDouble(p, "columnWidth", 2200), GetDouble(p, "textHeight", 220), GetString(p, "layer"));
            return Ok("draw_table", "Created Table", new[] { h });
        });

        // Layer & Block Ops
        Register("create_layer", "LayersBlocks", "Create or ensure layer exists.", "{ name, colorIndex? }", p =>
        {
            bool ok = _host.CreateLayer(GetString(p, "name") ?? "ZOFIT", GetNullableInt(p, "colorIndex") ?? 7);
            return new CadActionResult { Success = ok, Action = "create_layer", Message = ok ? "Layer ready" : "Failed" };
        });

        Register("set_active_layer", "LayersBlocks", "Set active layer.", "{ name }", p =>
        {
            bool ok = _host.SetActiveLayer(GetString(p, "name") ?? "0");
            return new CadActionResult { Success = ok, Action = "set_active_layer", Message = ok ? "Active layer updated" : "Layer not found" };
        });

        Register("manage_layer", "LayersBlocks", "Toggle visibility/lock/freeze/color of a layer.", "{ name, isOff?, isLocked?, isFrozen?, colorIndex? }", p =>
        {
            bool ok = _host.ManageLayer(GetString(p, "name") ?? "0", GetNullableBool(p, "isOff"), GetNullableBool(p, "isLocked"), GetNullableBool(p, "isFrozen"), GetNullableInt(p, "colorIndex"));
            return new CadActionResult { Success = ok, Action = "manage_layer", Message = ok ? "Layer updated" : "Layer not found" };
        });

        Register("insert_block", "LayersBlocks", "Insert block reference with optional attributes.", "{ blockName, position: [x,y], scale?, rotationDeg?, layer?, attributes? }", p =>
        {
            string h = _host.InsertBlock(GetString(p, "blockName") ?? "", GetPoint(p, "position"), GetDouble(p, "scale", 1.0), GetDouble(p, "rotationDeg"), GetString(p, "layer"), GetStringDict(p, "attributes"));
            return Ok("insert_block", "Inserted block", new[] { h });
        });

        Register("create_block", "LayersBlocks", "Create block definition from handles.", "{ name, basePoint: [x,y], handles: [...], eraseSource? }", p =>
        {
            bool ok = _host.CreateBlock(GetString(p, "name") ?? "ZOFIT_BLK", GetPoint(p, "basePoint"), GetStringList(p, "handles"), GetBool(p, "eraseSource"));
            return new CadActionResult { Success = ok, Action = "create_block", Message = ok ? "Block created" : "Failed" };
        });

        Register("update_block_attributes", "LayersBlocks", "Update block attributes by handle.", "{ handle, attributes: { TAG: Val } }", p =>
        {
            int n = _host.UpdateBlockAttributes(GetString(p, "handle") ?? "", GetStringDict(p, "attributes") ?? new Dictionary<string, string>());
            return new CadActionResult { Success = n > 0, Action = "update_block_attributes", Message = $"Updated {n} attribute(s)" };
        });

        // Geometry Transforms
        Register("delete_entities", "Transforms", "Delete entities by handles.", "{ handles: [...] }", p =>
        {
            int n = _host.DeleteEntities(GetStringList(p, "handles"));
            return new CadActionResult { Success = true, Action = "delete_entities", Message = $"Deleted {n} entities" };
        });

        Register("move_entities", "Transforms", "Move entities by displacement vector.", "{ handles: [...], displacement: [dx,dy,dz?] }", p =>
        {
            int n = _host.MoveEntities(GetStringList(p, "handles"), GetPoint(p, "displacement"));
            return new CadActionResult { Success = true, Action = "move_entities", Message = $"Moved {n} entities" };
        });

        Register("copy_entities", "Transforms", "Copy entities by displacement vector.", "{ handles: [...], displacement: [dx,dy,dz?] }", p =>
        {
            var created = _host.CopyEntities(GetStringList(p, "handles"), GetPoint(p, "displacement"));
            return Ok("copy_entities", $"Copied {created.Count} entities", created);
        });

        Register("rotate_entities", "Transforms", "Rotate entities around basePoint.", "{ handles: [...], basePoint: [x,y], angleDeg }", p =>
        {
            int n = _host.RotateEntities(GetStringList(p, "handles"), GetPoint(p, "basePoint"), GetDouble(p, "angleDeg"));
            return new CadActionResult { Success = true, Action = "rotate_entities", Message = $"Rotated {n} entities" };
        });

        Register("scale_entities", "Transforms", "Scale entities around basePoint.", "{ handles: [...], basePoint: [x,y], scaleFactor }", p =>
        {
            int n = _host.ScaleEntities(GetStringList(p, "handles"), GetPoint(p, "basePoint"), GetDouble(p, "scaleFactor", 1.0));
            return new CadActionResult { Success = true, Action = "scale_entities", Message = $"Scaled {n} entities" };
        });

        Register("mirror_entities", "Transforms", "Mirror entities across axisStart->axisEnd.", "{ handles: [...], axisStart: [x,y], axisEnd: [x,y], eraseSource? }", p =>
        {
            var created = _host.MirrorEntities(GetStringList(p, "handles"), GetPoint(p, "axisStart"), GetPoint(p, "axisEnd"), GetBool(p, "eraseSource"));
            return Ok("mirror_entities", $"Mirrored {created.Count} entities", created);
        });

        Register("change_layer", "Transforms", "Assign layer and optional ACI color to entities.", "{ handles: [...], layer, colorIndex? }", p =>
        {
            var handles = GetStringList(p, "handles");
            int n = _host.ChangeLayer(handles, GetString(p, "layer") ?? "0", GetNullableInt(p, "colorIndex"));
            return new CadActionResult { Success = true, Action = "change_layer", Message = $"Updated layer on {n} entities", Handles = handles };
        });

        // View & Visual QS Audit
        Register("zoom_extents", "ViewAudit", "Zoom CAD viewport to drawing extents.", "{}", _ =>
        {
            bool ok = _host.ZoomExtents();
            return new CadActionResult { Success = ok, Action = "zoom_extents", Message = "Zoomed to extents" };
        });

        Register("zoom_window", "ViewAudit", "Zoom CAD viewport to [min, max] window.", "{ min: [x,y], max: [x,y] }", p =>
        {
            bool ok = _host.ZoomWindow(GetPoint(p, "min"), GetPoint(p, "max"));
            return new CadActionResult { Success = ok, Action = "zoom_window", Message = "Zoomed to window" };
        });

        Register("highlight_entities", "ViewAudit", "Highlight CAD entities (ACI color + optional zoom) for Visual QS Audit.", "{ handles: [...], colorIndex?: 3, zoomToFit?: true }", p =>
        {
            var handles = GetStringList(p, "handles");
            int colorIdx = GetNullableInt(p, "colorIndex") ?? 3;
            bool zoom = GetNullableBool(p, "zoomToFit") ?? true;
            int n = _host.HighlightEntities(handles, colorIdx, zoom);
            return new CadActionResult { Success = true, Action = "highlight_entities", Message = $"Highlighted {n} entities", Handles = handles };
        });

        Register("regen", "ViewAudit", "Regenerate CAD view.", "{}", _ =>
        {
            bool ok = _host.Regen();
            return new CadActionResult { Success = ok, Action = "regen", Message = "Regenerated view" };
        });

        Register("send_command", "ViewAudit", "Send raw command string to AutoCAD command line.", "{ command }", p =>
        {
            bool ok = _host.SendCommand(GetString(p, "command") ?? "");
            return new CadActionResult { Success = ok, Action = "send_command", Message = ok ? "Command dispatched" : "Failed" };
        });

        // DWG NOD Persistence
        Register("nod_save", "NodPersistence", "Save structured JSON payload under ZOFIT_NOD_ROOT.", "{ key, payloadJson }", p =>
        {
            string key = GetString(p, "key") ?? throw new InvalidOperationException("Missing NOD key.");
            string payload = GetString(p, "payloadJson") ?? TryGetProp(p, "payload")?.GetRawText() ?? "{}";
            var rec = _host.SaveNodRecord(key, payload);
            return new CadActionResult { Success = true, Action = "nod_save", Message = $"Saved NOD '{rec.Key}'", Data = rec };
        });

        Register("nod_get", "NodPersistence", "Read NOD record by key.", "{ key }", p =>
        {
            string key = GetString(p, "key") ?? throw new InvalidOperationException("Missing NOD key.");
            var rec = _host.GetNodRecord(key);
            return new CadActionResult { Success = rec != null, Action = "nod_get", Message = rec != null ? "Found NOD record" : "Not found", Data = rec };
        });

        Register("nod_list", "NodPersistence", "List NOD keys saved under ZOFIT_NOD_ROOT.", "{ prefix? }", p =>
        {
            var list = _host.ListNodRecords(GetString(p, "prefix"));
            return new CadActionResult { Success = true, Action = "nod_list", Message = $"Found {list.Count} NOD record(s)", Data = list };
        });

        Register("nod_delete", "NodPersistence", "Delete NOD record by key.", "{ key }", p =>
        {
            bool ok = _host.DeleteNodRecord(GetString(p, "key") ?? "");
            return new CadActionResult { Success = ok, Action = "nod_delete", Message = ok ? "Deleted NOD record" : "Not found" };
        });

        // Clean-Room Headless Structural Checkers (TCVN 5574:2018 -> D01..D41)
        Register("check_beam", "StructuralKernel", "Check beam per TCVN 5574:2018 & generate D01..D41 rebar schedule.", "{ mark?, widthMm?, heightMm?, coverMm?, topMain?, bottomMain?, sideBars?, spans:[{lengthMm, stirrups}] }", p =>
        {
            var input = DeserializeOrDefault<BeamCheckInput>(p);
            var res = StructuralCheckKernel.CheckBeam(input);
            return new CadActionResult { Success = true, Action = "check_beam", Message = $"Beam {res.Mark}: {res.TotalSteelWeightKg:0.##} kg ({res.SteelRatioKgM3:0.#} kg/m3)", Data = res };
        });

        Register("check_slab", "StructuralKernel", "Check slab per TCVN 5574:2018 (W02/W04/W14) & generate rebar schedule.", "{ mark?, panels:[...], openings:[...] }", p =>
        {
            var input = DeserializeOrDefault<SlabCheckInput>(p);
            var res = StructuralCheckKernel.CheckSlab(input);
            return new CadActionResult { Success = true, Action = "check_slab", Message = $"Slab {res.Mark}: {res.TotalSteelWeightKg:0.##} kg ({res.Issues.Count} issues)", Data = res };
        });

        Register("check_column", "StructuralKernel", "Check column per TCVN 5574:2018 & generate D06/D39 rebar schedule.", "{ mark?, widthMm, depthMm, heightMm, mainBars, stirrups }", p =>
        {
            var input = DeserializeOrDefault<ColumnCheckInput>(p);
            var res = StructuralCheckKernel.CheckColumn(input);
            return new CadActionResult { Success = true, Action = "check_column", Message = $"Column {res.Mark}: {res.TotalSteelWeightKg:0.##} kg", Data = res };
        });

        Register("check_foundation", "StructuralKernel", "Check footing per TCVN 5574:2018 & generate D07 rebar schedule.", "{ mark?, lengthMm, widthMm, heightMm, bottomDiaXMm, bottomSpacingXMm }", p =>
        {
            var input = DeserializeOrDefault<FoundationCheckInput>(p);
            var res = StructuralCheckKernel.CheckFoundation(input);
            return new CadActionResult { Success = true, Action = "check_foundation", Message = $"Foundation {res.Mark}: {res.TotalSteelWeightKg:0.##} kg", Data = res };
        });
    }

    private static CadActionResult Ok(string action, string msg, IEnumerable<string> handles)
        => new() { Success = true, Action = action, Message = msg, Handles = handles.ToList() };

    private static T DeserializeOrDefault<T>(JsonElement? el) where T : new()
    {
        if (!el.HasValue || el.Value.ValueKind != JsonValueKind.Object) return new T();
        return JsonSerializer.Deserialize<T>(el.Value.GetRawText(), JsonOpts) ?? new T();
    }

    private static JsonElement? TryGetProp(JsonElement? el, string name)
    {
        if (!el.HasValue || el.Value.ValueKind != JsonValueKind.Object) return null;
        foreach (var prop in el.Value.EnumerateObject())
        {
            if (string.Equals(prop.Name, name, StringComparison.OrdinalIgnoreCase))
                return prop.Value;
        }
        return null;
    }

    private static string? GetString(JsonElement? el, string name)
    {
        var p = TryGetProp(el, name);
        return p.HasValue && p.Value.ValueKind == JsonValueKind.String ? p.Value.GetString() : null;
    }

    private static int? GetNullableInt(JsonElement? el, string name)
    {
        var p = TryGetProp(el, name);
        return p.HasValue && p.Value.ValueKind == JsonValueKind.Number && p.Value.TryGetInt32(out int v) ? v : null;
    }

    private static bool? GetNullableBool(JsonElement? el, string name)
    {
        var p = TryGetProp(el, name);
        if (!p.HasValue) return null;
        if (p.Value.ValueKind == JsonValueKind.True) return true;
        if (p.Value.ValueKind == JsonValueKind.False) return false;
        return null;
    }

    private static bool GetBool(JsonElement? el, string name, bool def = false) => GetNullableBool(el, name) ?? def;

    private static double GetDouble(JsonElement? el, string name, double def = 0.0)
    {
        var p = TryGetProp(el, name);
        return p.HasValue && p.Value.ValueKind == JsonValueKind.Number && p.Value.TryGetDouble(out double v) ? v : def;
    }

    private static double[] GetPoint(JsonElement? el, string name)
    {
        var p = TryGetProp(el, name);
        if (!p.HasValue || p.Value.ValueKind != JsonValueKind.Array) return new[] { 0.0, 0.0, 0.0 };
        var arr = new List<double>(3);
        foreach (var item in p.Value.EnumerateArray())
            arr.Add(item.ValueKind == JsonValueKind.Number ? item.GetDouble() : 0.0);
        while (arr.Count < 3) arr.Add(0.0);
        return new[] { arr[0], arr[1], arr[2] };
    }

    private static List<double[]> GetPointList(JsonElement? el, string name)
    {
        var list = new List<double[]>();
        var p = TryGetProp(el, name);
        if (!p.HasValue || p.Value.ValueKind != JsonValueKind.Array) return list;
        foreach (var ptEl in p.Value.EnumerateArray())
        {
            if (ptEl.ValueKind != JsonValueKind.Array) continue;
            var coords = new List<double>(3);
            foreach (var c in ptEl.EnumerateArray())
                coords.Add(c.ValueKind == JsonValueKind.Number ? c.GetDouble() : 0.0);
            while (coords.Count < 3) coords.Add(0.0);
            list.Add(new[] { coords[0], coords[1], coords[2] });
        }
        return list;
    }

    private static List<string> GetStringList(JsonElement? el, string name)
    {
        var list = new List<string>();
        var p = TryGetProp(el, name);
        if (!p.HasValue || p.Value.ValueKind != JsonValueKind.Array) return list;
        foreach (var item in p.Value.EnumerateArray())
        {
            if (item.ValueKind == JsonValueKind.String)
            {
                string? s = item.GetString();
                if (!string.IsNullOrWhiteSpace(s)) list.Add(s!);
            }
        }
        return list;
    }

    private static List<List<string>> GetStringMatrix(JsonElement? el, string name)
    {
        var rows = new List<List<string>>();
        var p = TryGetProp(el, name);
        if (!p.HasValue || p.Value.ValueKind != JsonValueKind.Array) return rows;
        foreach (var rowEl in p.Value.EnumerateArray())
        {
            if (rowEl.ValueKind != JsonValueKind.Array) continue;
            var row = new List<string>();
            foreach (var cell in rowEl.EnumerateArray())
                row.Add(cell.ToString());
            rows.Add(row);
        }
        return rows;
    }

    private static Dictionary<string, string>? GetStringDict(JsonElement? el, string name)
    {
        var p = TryGetProp(el, name);
        if (!p.HasValue || p.Value.ValueKind != JsonValueKind.Object) return null;
        var dict = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var prop in p.Value.EnumerateObject())
            dict[prop.Name] = prop.Value.ToString();
        return dict;
    }
}
