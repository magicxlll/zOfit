using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.Json;
using ZOfit.Cad.Core.Structural;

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

        // M3-M5 Drafting, TitleBlock, Axes, PlotToPdf
        Register("setup_drawing_standard", "Drafting", "Ensure standard zOfit TCVN layers in mm.", "{ sheetScale? }", p =>
        {
            var layers = DraftingPrimitivesHelper.SetupDrawingStandard(_host, GetDouble(p, "sheetScale", 100));
            return new CadActionResult { Success = true, Action = "setup_drawing_standard", Message = $"Initialized {layers.Count} TCVN layers", Data = layers };
        });
        Register("insert_title_block", "Drafting", "Draw TCVN title block (A0..A4) scaled by sheetScale.", "{ paper?, sheetScale?, origin?, projectName?, itemName?, drawingCode? }", p =>
        {
            var res = DraftingPrimitivesHelper.InsertTitleBlock(_host, DeserializeOrDefault<TitleBlockInput>(p));
            return new CadActionResult { Success = true, Action = "insert_title_block", Message = $"Inserted {res.Paper} frame", Handles = res.Handles, Data = res };
        });
        Register("draw_grid_axes", "Drafting", "Draw X/Y grid axes with 8mm paper bubbles and 2-layer dims.", "{ xCoords, yCoords, xLabels?, yLabels?, sheetScale? }", p =>
        {
            var handles = DraftingPrimitivesHelper.DrawGridAxes(_host, DeserializeOrDefault<GridAxesInput>(p));
            return Ok("draw_grid_axes", $"Drew grid axes ({handles.Count} entities)", handles);
        });
        Register("draw_rc_section", "Drafting", "Draw RC rectangular/circular cross section with stirrups and bars.", "{ position, scale?, name?, shape?, widthMm?, heightMm?, coverMm? }", p =>
        {
            var handles = DraftingPrimitivesHelper.DrawRcSection(_host, DeserializeOrDefault<RcSectionDrawInput>(p));
            return Ok("draw_rc_section", $"Drew RC section ({handles.Count} entities)", handles);
        });
        Register("draw_rebar_schedule", "Drafting", "Draw D01..D41 rebar schedule table on CAD.", "{ position, title?, items, sheetScale? }", p =>
        {
            var items = p.HasValue && p.Value.TryGetProperty("items", out var itProp)
                ? (JsonSerializer.Deserialize<List<StructuralRebarItem>>(itProp.GetRawText(), JsonOpts) ?? new List<StructuralRebarItem>())
                : new List<StructuralRebarItem>();
            string h = DraftingPrimitivesHelper.DrawRebarScheduleTable(_host, GetPoint(p, "position"), GetString(p, "title") ?? "BANG THONG KE THEP", items, GetDouble(p, "sheetScale", 50));
            return Ok("draw_rebar_schedule", "Drew rebar schedule table", new[] { h });
        });
        Register("plot_to_pdf", "Drafting", "Plot drawing extents to PDF using AutoCAD DWG To PDF.pc3.", "{ outputFolder?, fileName?, paperSize?, styleSheet?, printer? }", p =>
        {
            var res = _host.PlotToPdf(DeserializeOrDefault<PlotToPdfInput>(p));
            return new CadActionResult { Success = res.Success, Action = "plot_to_pdf", Message = res.Message, Data = res };
        });

        // M3 Beam Detailing & 10 Scenarios
        Register("detail_beam", "Beam", "Draw RC beam elevation, 3-zone sections, D01..D41 schedule + save NOD BEAM_*.", "{ mark, widthMm, heightMm, spans:[...], position?, useShopStockSplit? }", p =>
        {
            var res = BeamDetailingEngine.DetailBeam(_host, DeserializeOrDefault<BeamDetailInput>(p));
            return new CadActionResult { Success = true, Action = "detail_beam", Message = $"Detailed beam {res.Mark} ({res.CheckResult.TotalSteelWeightKg:0.##} kg)", Handles = res.Handles, Data = res };
        });
        Register("list_beams", "Beam", "List detailed beams stored in DWG NOD.", "{}", _ =>
        {
            var list = BeamDetailingEngine.ListBeams(_host);
            return new CadActionResult { Success = true, Action = "list_beams", Message = $"Found {list.Count} beam(s)", Data = list };
        });
        Register("get_beam", "Beam", "Read stored beam model by mark from DWG NOD.", "{ mark }", p =>
        {
            var b = BeamDetailingEngine.GetBeam(_host, GetString(p, "mark") ?? "D1");
            return new CadActionResult { Success = b != null, Action = "get_beam", Message = b != null ? "Found beam" : "Beam not found", Data = b };
        });
        Register("delete_beam", "Beam", "Delete beam entities & NOD record by mark.", "{ mark }", p =>
        {
            bool ok = BeamDetailingEngine.DeleteBeam(_host, GetString(p, "mark") ?? "");
            return new CadActionResult { Success = ok, Action = "delete_beam", Message = ok ? "Deleted beam" : "Beam not found" };
        });
        Register("list_beam_scenarios", "Beam", "List 10 Golden Beam scenarios SC01..SC10.", "{}", _ =>
        {
            var list = BeamScenarioCatalog.ListScenarios();
            return new CadActionResult { Success = true, Action = "list_beam_scenarios", Message = $"{list.Count} beam scenarios", Data = list };
        });
        Register("detail_beam_scenario", "Beam", "Detail one of SC01..SC10 beam scenarios.", "{ code, position? }", p =>
        {
            var b = BeamScenarioCatalog.BuildScenario(GetString(p, "code") ?? "SC01");
            if (p.HasValue && TryGetProp(p, "position") != null) b.Position = GetPoint(p, "position");
            var res = BeamDetailingEngine.DetailBeam(_host, b);
            return new CadActionResult { Success = true, Action = "detail_beam_scenario", Message = $"Detailed scenario {b.Mark}", Handles = res.Handles, Data = res };
        });

        // M3 Slab Detailing, Plan Recognizer & 26 Scenarios
        Register("detail_slab", "Slab", "Draw RC slab plan, rebar schedule + save NOD SLAB_*.", "{ mark, panels:[...], openings:[...], origin?, useShopStockSplit? }", p =>
        {
            var res = SlabDetailingEngine.DetailSlab(_host, DeserializeOrDefault<SlabDetailInput>(p));
            return new CadActionResult { Success = true, Action = "detail_slab", Message = $"Detailed slab {res.Mark} ({res.CheckResult.TotalSteelWeightKg:0.##} kg)", Handles = res.Handles, Data = res };
        });
        Register("list_slabs", "Slab", "List detailed slabs stored in DWG NOD.", "{}", _ =>
        {
            var list = SlabDetailingEngine.ListSlabs(_host);
            return new CadActionResult { Success = true, Action = "list_slabs", Message = $"Found {list.Count} slab(s)", Data = list };
        });
        Register("get_slab", "Slab", "Read stored slab model by mark from DWG NOD.", "{ mark }", p =>
        {
            var s = SlabDetailingEngine.GetSlab(_host, GetString(p, "mark") ?? "S1");
            return new CadActionResult { Success = s != null, Action = "get_slab", Message = s != null ? "Found slab" : "Slab not found", Data = s };
        });
        Register("delete_slab", "Slab", "Delete slab entities & NOD record by mark.", "{ mark }", p =>
        {
            bool ok = SlabDetailingEngine.DeleteSlab(_host, GetString(p, "mark") ?? "");
            return new CadActionResult { Success = ok, Action = "delete_slab", Message = ok ? "Deleted slab" : "Slab not found" };
        });
        Register("list_slab_scenarios", "Slab", "List 26 Golden Slab scenarios SL-01..SL-26.", "{ group? }", p =>
        {
            var list = SlabScenarioCatalog.ListScenarios(GetString(p, "group"));
            return new CadActionResult { Success = true, Action = "list_slab_scenarios", Message = $"{list.Count} slab scenarios", Data = list };
        });
        Register("detail_slab_scenario", "Slab", "Detail one of SL-01..SL-26 slab scenarios.", "{ code, origin? }", p =>
        {
            var s = SlabScenarioCatalog.BuildScenario(GetString(p, "code") ?? "SL-01");
            if (p.HasValue && TryGetProp(p, "origin") != null) s.Origin = GetPoint(p, "origin");
            var res = SlabDetailingEngine.DetailSlab(_host, s);
            return new CadActionResult { Success = true, Action = "detail_slab_scenario", Message = $"Detailed slab scenario {s.Mark}", Handles = res.Handles, Data = res };
        });
        Register("recognize_slab_plan", "Slab", "Recognize slab panels & openings from CAD polylines and labels.", "{ handles?, layer?, floorMark?, defaultThicknessMm? }", p =>
        {
            var handles = GetStringList(p, "handles");
            var ents = handles.Count > 0
                ? _host.QueryEntities(new CadQueryFilter { Layer = GetString(p, "layer"), MaxCount = 500 })
                : _host.GetSelection();
            if (ents.Count == 0) ents = _host.QueryEntities(new CadQueryFilter { Layer = GetString(p, "layer"), MaxCount = 500 });
            var polyHandles = handles.Count > 0 ? handles : ents.Where(e => e.EntityType == "LWPOLYLINE").Select(e => e.Handle).ToList();
            var inspected = polyHandles.Count > 0 ? _host.InspectEntities(polyHandles) : new List<CadInspectedEntity>();
            var rec = SlabPlanRecognizer.Recognize(ents, inspected, DeserializeOrDefault<SlabRecognizeOptions>(p));
            return new CadActionResult { Success = true, Action = "recognize_slab_plan", Message = rec.Messages.FirstOrDefault() ?? "Recognized", Data = rec };
        });

        // M4 Column, Foundation/Pile, Wall/Tank
        Register("detail_column", "Column", "Draw RC column elevation + section + schedule & save NOD COL_*.", "{ mark, widthMm, depthMm, heightMm, mainBars, stirrups }", p =>
        {
            var res = ColumnDetailingEngine.DetailColumn(_host, DeserializeOrDefault<ColumnDetailInput>(p));
            return new CadActionResult { Success = true, Action = "detail_column", Message = $"Detailed column {res.Mark}", Handles = res.Handles, Data = res };
        });
        Register("list_columns", "Column", "List detailed columns in DWG NOD.", "{}", _ =>
        {
            var list = ColumnDetailingEngine.ListColumns(_host);
            return new CadActionResult { Success = true, Action = "list_columns", Message = $"Found {list.Count} column(s)", Data = list };
        });
        Register("get_column", "Column", "Read stored column model by mark.", "{ mark }", p =>
        {
            var c = ColumnDetailingEngine.GetColumn(_host, GetString(p, "mark") ?? "C1");
            return new CadActionResult { Success = c != null, Action = "get_column", Message = c != null ? "Found column" : "Column not found", Data = c };
        });
        Register("delete_column", "Column", "Delete column entities & NOD record.", "{ mark }", p =>
        {
            bool ok = ColumnDetailingEngine.DeleteColumn(_host, GetString(p, "mark") ?? "");
            return new CadActionResult { Success = ok, Action = "delete_column", Message = ok ? "Deleted column" : "Not found" };
        });
        Register("list_column_scenarios", "Column", "List 8 column scenarios COL-01..COL-08.", "{}", _ =>
        {
            var list = ColumnDetailingEngine.ListScenarios();
            return new CadActionResult { Success = true, Action = "list_column_scenarios", Message = $"{list.Count} column scenarios", Data = list };
        });
        Register("detail_column_scenario", "Column", "Detail one of COL-01..COL-08 scenarios.", "{ code, position? }", p =>
        {
            var c = ColumnDetailingEngine.BuildScenario(GetString(p, "code") ?? "COL-01");
            if (p.HasValue && TryGetProp(p, "position") != null) c.Position = GetPoint(p, "position");
            var res = ColumnDetailingEngine.DetailColumn(_host, c);
            return new CadActionResult { Success = true, Action = "detail_column_scenario", Message = $"Detailed column {c.Mark}", Handles = res.Handles, Data = res };
        });

        Register("detail_foundation", "Foundation", "Draw footing/pile cap/strip/pile + lean concrete + schedule & save NOD FTG_*.", "{ mark, family?, lengthMm, widthMm, heightMm, pileCount? }", p =>
        {
            var res = FoundationPileDetailingEngine.DetailFoundation(_host, DeserializeOrDefault<FoundationDetailInput>(p));
            return new CadActionResult { Success = true, Action = "detail_foundation", Message = $"Detailed foundation {res.Mark}", Handles = res.Handles, Data = res };
        });
        Register("list_foundations", "Foundation", "List detailed foundations/piles in DWG NOD.", "{}", _ =>
        {
            var list = FoundationPileDetailingEngine.ListFoundations(_host);
            return new CadActionResult { Success = true, Action = "list_foundations", Message = $"Found {list.Count} foundation(s)", Data = list };
        });
        Register("get_foundation", "Foundation", "Read stored foundation model by mark.", "{ mark }", p =>
        {
            var f = FoundationPileDetailingEngine.GetFoundation(_host, GetString(p, "mark") ?? "M1");
            return new CadActionResult { Success = f != null, Action = "get_foundation", Message = f != null ? "Found foundation" : "Not found", Data = f };
        });
        Register("delete_foundation", "Foundation", "Delete foundation entities & NOD record.", "{ mark }", p =>
        {
            bool ok = FoundationPileDetailingEngine.DeleteFoundation(_host, GetString(p, "mark") ?? "");
            return new CadActionResult { Success = ok, Action = "delete_foundation", Message = ok ? "Deleted foundation" : "Not found" };
        });
        Register("list_foundation_scenarios", "Foundation", "List 51 foundation & pile scenarios (MD/DC/MB/CP).", "{}", _ =>
        {
            var list = FoundationScenarioCatalog.ListScenarios();
            return new CadActionResult { Success = true, Action = "list_foundation_scenarios", Message = $"{list.Count} scenarios", Data = list };
        });
        Register("detail_foundation_scenario", "Foundation", "Detail one of 51 foundation/pile scenarios.", "{ code, position? }", p =>
        {
            var f = FoundationScenarioCatalog.BuildScenario(GetString(p, "code") ?? "MD-01");
            if (p.HasValue && TryGetProp(p, "position") != null) f.Position = GetPoint(p, "position");
            var res = FoundationPileDetailingEngine.DetailFoundation(_host, f);
            return new CadActionResult { Success = true, Action = "detail_foundation_scenario", Message = $"Detailed foundation {f.Mark}", Handles = res.Handles, Data = res };
        });

        Register("check_wall", "WallTank", "Check RC shear/tank wall per TCVN 5574:2018.", "{ mark, lengthMm, thicknessMm, heightMm, isTank? }", p =>
        {
            var res = WallTankDetailingEngine.CheckWall(DeserializeOrDefault<WallDetailInput>(p));
            return new CadActionResult { Success = true, Action = "check_wall", Message = $"Wall {res.Mark}: {res.TotalSteelWeightKg:0.##} kg", Data = res };
        });
        Register("detail_wall", "WallTank", "Draw shear/tank wall plan + section + schedule & save NOD WALL_*.", "{ mark, lengthMm, thicknessMm, heightMm, isTank? }", p =>
        {
            var res = WallTankDetailingEngine.DetailWall(_host, DeserializeOrDefault<WallDetailInput>(p));
            return new CadActionResult { Success = true, Action = "detail_wall", Message = $"Detailed wall {res.Mark}", Handles = res.Handles, Data = res };
        });
        Register("list_walls", "WallTank", "List detailed walls in DWG NOD.", "{}", _ =>
        {
            var list = WallTankDetailingEngine.ListWalls(_host);
            return new CadActionResult { Success = true, Action = "list_walls", Message = $"Found {list.Count} wall(s)", Data = list };
        });
        Register("get_wall", "WallTank", "Read stored wall model by mark.", "{ mark }", p =>
        {
            var w = WallTankDetailingEngine.GetWall(_host, GetString(p, "mark") ?? "V1");
            return new CadActionResult { Success = w != null, Action = "get_wall", Message = w != null ? "Found wall" : "Not found", Data = w };
        });
        Register("delete_wall", "WallTank", "Delete wall entities & NOD record.", "{ mark }", p =>
        {
            bool ok = WallTankDetailingEngine.DeleteWall(_host, GetString(p, "mark") ?? "");
            return new CadActionResult { Success = ok, Action = "delete_wall", Message = ok ? "Deleted wall" : "Not found" };
        });

        // M5 Stair, General Notes (35 SK_*), ShopCut1D & zOfit Exclusive Feeds
        Register("check_stair", "Stair", "Check RC stair per TCVN 5574:2018.", "{ mark, floorHeightMm, flightWidthMm, waistThicknessMm }", p =>
        {
            var res = StairDetailingEngine.CheckStair(DeserializeOrDefault<StairDetailInput>(p));
            return new CadActionResult { Success = true, Action = "check_stair", Message = $"Stair {res.Mark}: {res.TotalSteelWeightKg:0.##} kg", Data = res };
        });
        Register("detail_stair", "Stair", "Draw RC stair plan & crossed-corner section + schedule & save NOD STAIR_*.", "{ mark, floorHeightMm, flightWidthMm, waistThicknessMm }", p =>
        {
            var res = StairDetailingEngine.DetailStair(_host, DeserializeOrDefault<StairDetailInput>(p));
            return new CadActionResult { Success = true, Action = "detail_stair", Message = $"Detailed stair {res.Mark}", Handles = res.Handles, Data = res };
        });
        Register("detail_stair_batch", "Stair", "Detail multiple stairs in batch.", "{ stairs:[...] }", p =>
        {
            var list = p.HasValue && p.Value.TryGetProperty("stairs", out var stProp)
                ? (JsonSerializer.Deserialize<List<StairDetailInput>>(stProp.GetRawText(), JsonOpts) ?? new List<StairDetailInput>())
                : new List<StairDetailInput> { new() };
            var res = StairDetailingEngine.DetailStairBatch(_host, list);
            return new CadActionResult { Success = true, Action = "detail_stair_batch", Message = $"Detailed {res.Count} stair(s)", Data = res };
        });
        Register("list_stairs", "Stair", "List detailed stairs in DWG NOD.", "{}", _ =>
        {
            var list = StairDetailingEngine.ListStairs(_host);
            return new CadActionResult { Success = true, Action = "list_stairs", Message = $"Found {list.Count} stair(s)", Data = list };
        });
        Register("get_stair", "Stair", "Read stored stair model by mark.", "{ mark }", p =>
        {
            var st = StairDetailingEngine.GetStair(_host, GetString(p, "mark") ?? "ST1");
            return new CadActionResult { Success = st != null, Action = "get_stair", Message = st != null ? "Found stair" : "Not found", Data = st };
        });
        Register("delete_stair", "Stair", "Delete stair entities & NOD record.", "{ mark }", p =>
        {
            bool ok = StairDetailingEngine.DeleteStair(_host, GetString(p, "mark") ?? "");
            return new CadActionResult { Success = ok, Action = "delete_stair", Message = ok ? "Deleted stair" : "Not found" };
        });

        Register("generate_general_notes", "GeneralNotes", "Generate General Notes sheet + 35 SK_* sketches + save NOD GNOTE_*.", "{ preset?, language?, steelProfile?, seismicProfile?, paper?, includeSketches?, autoFixLegal? }", p =>
        {
            var res = GeneralNotesEngine.Generate(_host, DeserializeOrDefault<GeneralNotesInput>(p));
            return new CadActionResult { Success = true, Action = "generate_general_notes", Message = $"Generated General Notes {res.Id}", Handles = res.Handles, Data = res };
        });
        Register("list_general_notes", "GeneralNotes", "List stored General Notes documents in DWG NOD.", "{}", _ =>
        {
            var list = GeneralNotesEngine.List(_host);
            return new CadActionResult { Success = true, Action = "list_general_notes", Message = $"Found {list.Count} notes document(s)", Data = list };
        });
        Register("get_general_notes", "GeneralNotes", "Read stored General Notes document by id.", "{ id }", p =>
        {
            var gn = GeneralNotesEngine.Get(_host, GetString(p, "id") ?? "");
            return new CadActionResult { Success = gn != null, Action = "get_general_notes", Message = gn != null ? "Found General Notes" : "Not found", Data = gn };
        });
        Register("update_general_notes", "GeneralNotes", "Re-render & update General Notes document in-place.", "{ id, preset?, language?, autoFixLegal? }", p =>
        {
            var res = GeneralNotesEngine.Generate(_host, DeserializeOrDefault<GeneralNotesInput>(p));
            return new CadActionResult { Success = true, Action = "update_general_notes", Message = $"Updated General Notes {res.Id}", Handles = res.Handles, Data = res };
        });
        Register("list_general_notes_presets", "GeneralNotes", "List 5 presets, language/seismic options, and 35 SK_* standard sketches.", "{}", _ =>
            new CadActionResult { Success = true, Action = "list_general_notes_presets", Message = "35 SK_* sketches & 5 presets", Data = GeneralNotesEngine.GetPresetsCatalog() });
        Register("audit_general_notes_standards", "GeneralNotes", "Audit obsolete standards (2012/1995 -> TCVN 2018/2023/2024) with optional autoFix.", "{ preset?, standardCodes?, autoFix? }", p =>
        {
            var doc = DeserializeOrDefault<GeneralNotesInput>(p);
            bool autoFix = GetBool(p, "autoFix") || doc.AutoFixLegal;
            var rep = GeneralNotesEngine.AuditStandards(doc, autoFix);
            return new CadActionResult { Success = true, Action = "audit_general_notes_standards", Message = $"Audited {rep.IssueCountBefore} issue(s), fixed {rep.AutoFixedCount}", Data = rep };
        });

        Register("optimize_rebar_cut_1d", "ZofitExclusive", "Optimize 11.7m/12m 1D rebar cutting + Coupler split.", "{ elementMark?, stockLengthMm?, couplerMinDiaMm?, items:[...] }", p =>
        {
            var res = ShopCut1DEngine.Optimize(DeserializeOrDefault<ShopCut1DInput>(p));
            return new CadActionResult { Success = true, Action = "optimize_rebar_cut_1d", Message = $"1D Cut: {res.TotalStockBars} bars, waste={res.OverallWastePercent:0.##}%, couplers={res.TotalCouplers}", Data = res };
        });
        Register("extract_finishing_rooms_from_cad", "ZofitExclusive", "Extract closed room polygons + labels for QS_Rooms (Finishing).", "{ layer?, unitScaleToM? }", p =>
        {
            var ents = _host.QueryEntities(new CadQueryFilter { Layer = GetString(p, "layer"), MaxCount = 500 });
            var rooms = FinishingInfraCadFeed.ExtractFinishingRooms(ents, GetDouble(p, "unitScaleToM", 0.001));
            return new CadActionResult { Success = true, Action = "extract_finishing_rooms_from_cad", Message = $"Extracted {rooms.Count} finishing room(s)", Data = rooms };
        });
        Register("extract_infra_lengths_from_cad", "ZofitExclusive", "Extract pipe/road/fence polylines by layer for QS_Infra.", "{ layer?, unitScaleToM? }", p =>
        {
            var ents = _host.QueryEntities(new CadQueryFilter { Layer = GetString(p, "layer"), MaxCount = 500 });
            var items = FinishingInfraCadFeed.ExtractInfraLengths(ents, GetDouble(p, "unitScaleToM", 0.001));
            return new CadActionResult { Success = true, Action = "extract_infra_lengths_from_cad", Message = $"Extracted {items.Count} infra layer group(s)", Data = items };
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
