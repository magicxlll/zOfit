using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace ZOfit.Cad.Core;

/// <summary>
/// Full in-memory implementation of <see cref="ICadHostAdapter"/> for fast headless
/// protocol &amp; workflow testing without requiring a running AutoCAD instance.
/// </summary>
public sealed class InMemoryMockCadHost : ICadHostAdapter
{
    private long _nextHandle = 0x100;
    private readonly List<CadEntityItem> _entities = new();
    private readonly Dictionary<string, List<double[]>> _verticesByHandle = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, CadLayerInfo> _layers = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, CadNodRecord> _nod = new(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<string> _selectedHandles = new(StringComparer.OrdinalIgnoreCase);

    public string HostName => "zOfit InMemory CAD Host";
    public string HostVersion => "5.0.0-test";
    public string ActiveLayer { get; private set; } = "0";
    public List<string> SentCommands { get; } = new();
    public CadExtents? LastZoomWindow { get; private set; }
    public List<string> LastHighlightedHandles { get; } = new();

    public InMemoryMockCadHost()
    {
        _layers["0"] = new CadLayerInfo { Name = "0", ColorIndex = 7 };
    }

    private string NextHandle()
    {
        _nextHandle++;
        return _nextHandle.ToString("X", CultureInfo.InvariantCulture);
    }

    public void SeedSelection(IEnumerable<string> handles)
    {
        _selectedHandles.Clear();
        foreach (string h in handles) _selectedHandles.Add(h);
    }

    public CadDrawingInfo GetDrawingInfo()
    {
        return new CadDrawingInfo
        {
            DrawingName = "MockDrawing.dwg",
            DrawingPath = "MockDrawing.dwg",
            ActiveLayer = ActiveLayer,
            ModelEntityCount = _entities.Count,
            LayersCount = _layers.Count,
            Layers = _layers.Values.ToList(),
            Layouts = new List<string> { "Model", "Layout1" }
        };
    }

    public List<CadEntityItem> GetSelection()
    {
        if (_selectedHandles.Count == 0) return new List<CadEntityItem>();
        return _entities.Where(e => _selectedHandles.Contains(e.Handle)).ToList();
    }

    public List<CadEntityItem> QueryEntities(CadQueryFilter filter)
    {
        IEnumerable<CadEntityItem> q = _entities;
        if (!string.IsNullOrWhiteSpace(filter.Layer))
            q = q.Where(e => string.Equals(e.Layer, filter.Layer, StringComparison.OrdinalIgnoreCase));
        if (!string.IsNullOrWhiteSpace(filter.EntityType))
            q = q.Where(e => string.Equals(e.EntityType, filter.EntityType, StringComparison.OrdinalIgnoreCase));
        if (!string.IsNullOrWhiteSpace(filter.BlockName))
            q = q.Where(e => string.Equals(e.BlockName, filter.BlockName, StringComparison.OrdinalIgnoreCase));
        if (!string.IsNullOrWhiteSpace(filter.TextContains))
            q = q.Where(e => e.Text.IndexOf(filter.TextContains, StringComparison.OrdinalIgnoreCase) >= 0);
        if (filter.WindowMin != null && filter.WindowMin.Length >= 2 && filter.WindowMax != null && filter.WindowMax.Length >= 2)
        {
            q = q.Where(e => e.Position != null &&
                             e.Position[0] >= filter.WindowMin[0] && e.Position[0] <= filter.WindowMax[0] &&
                             e.Position[1] >= filter.WindowMin[1] && e.Position[1] <= filter.WindowMax[1]);
        }
        int limit = filter.MaxCount > 0 ? filter.MaxCount : 300;
        return q.Take(limit).ToList();
    }

    public List<CadInspectedEntity> InspectEntities(IReadOnlyList<string> handles)
    {
        var set = new HashSet<string>(handles, StringComparer.OrdinalIgnoreCase);
        return _entities.Where(e => set.Contains(e.Handle)).Select(e => new CadInspectedEntity
        {
            Handle = e.Handle,
            EntityType = e.EntityType,
            Layer = e.Layer,
            Length = e.Length,
            Area = e.Area,
            Closed = e.Area > 0,
            Vertices = _verticesByHandle.TryGetValue(e.Handle, out var v) ? v : new List<double[]>(),
            Attributes = e.Attributes,
            BoundingBox = e.BoundingBox
        }).ToList();
    }

    public CadTakeoffSummary MeasureAndTakeoff(IReadOnlyList<string>? handles, string? layer)
    {
        IEnumerable<CadEntityItem> q = _entities;
        if (handles != null && handles.Count > 0)
        {
            var set = new HashSet<string>(handles, StringComparer.OrdinalIgnoreCase);
            q = q.Where(e => set.Contains(e.Handle));
        }
        if (!string.IsNullOrWhiteSpace(layer))
            q = q.Where(e => string.Equals(e.Layer, layer, StringComparison.OrdinalIgnoreCase));

        var items = q.ToList();
        var byLayer = items.GroupBy(e => e.Layer, StringComparer.OrdinalIgnoreCase)
            .Select(g => new CadTakeoffLayerSummary
            {
                Layer = g.Key,
                EntityCount = g.Count(),
                TotalLength = Math.Round(g.Sum(x => x.Length), 3),
                TotalClosedArea = Math.Round(g.Sum(x => x.Area), 3)
            }).ToList();

        var blocks = items.Where(x => !string.IsNullOrWhiteSpace(x.BlockName))
            .GroupBy(x => x.BlockName, StringComparer.OrdinalIgnoreCase)
            .ToDictionary(g => g.Key, g => g.Count(), StringComparer.OrdinalIgnoreCase);

        return new CadTakeoffSummary
        {
            TotalEntities = items.Count,
            GrandTotalLength = Math.Round(items.Sum(x => x.Length), 3),
            GrandTotalClosedArea = Math.Round(items.Sum(x => x.Area), 3),
            ByLayer = byLayer,
            BlockCounts = blocks
        };
    }

    public CadNodRecord SaveNodRecord(string key, string jsonPayload)
    {
        var rec = new CadNodRecord
        {
            Key = key,
            PayloadJson = jsonPayload,
            UpdatedAtUtc = DateTimeOffset.UtcNow.ToString("O", CultureInfo.InvariantCulture)
        };
        _nod[key] = rec;
        return rec;
    }

    public CadNodRecord? GetNodRecord(string key) => _nod.TryGetValue(key, out var rec) ? rec : null;

    public List<CadNodRecord> ListNodRecords(string? prefix = null)
    {
        if (string.IsNullOrWhiteSpace(prefix)) return _nod.Values.ToList();
        return _nod.Values.Where(v => v.Key.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)).ToList();
    }

    public bool DeleteNodRecord(string key) => _nod.Remove(key);

    public string DrawLine(double[] start, double[] end, string? layer = null, int? colorIndex = null)
    {
        string h = NextHandle();
        double len = Math.Sqrt(Math.Pow(end[0] - start[0], 2) + Math.Pow(end[1] - start[1], 2));
        _entities.Add(new CadEntityItem
        {
            Handle = h, EntityType = "LINE", Layer = layer ?? ActiveLayer,
            Position = start, Length = Math.Round(len, 3)
        });
        _verticesByHandle[h] = new List<double[]> { start, end };
        return h;
    }

    public string DrawPolyline(IReadOnlyList<double[]> points, bool closed = false, double constantWidth = 0.0, string? layer = null, int? colorIndex = null)
    {
        string h = NextHandle();
        double len = 0;
        for (int i = 1; i < points.Count; i++)
            len += Math.Sqrt(Math.Pow(points[i][0] - points[i - 1][0], 2) + Math.Pow(points[i][1] - points[i - 1][1], 2));
        if (closed && points.Count >= 3)
            len += Math.Sqrt(Math.Pow(points[0][0] - points[points.Count - 1][0], 2) + Math.Pow(points[0][1] - points[points.Count - 1][1], 2));

        double area = 0;
        if (closed && points.Count >= 3)
        {
            for (int i = 0; i < points.Count; i++)
            {
                var p1 = points[i];
                var p2 = points[(i + 1) % points.Count];
                area += (p1[0] * p2[1]) - (p2[0] * p1[1]);
            }
            area = Math.Abs(area) / 2.0;
        }

        _entities.Add(new CadEntityItem
        {
            Handle = h, EntityType = "LWPOLYLINE", Layer = layer ?? ActiveLayer,
            Position = points.Count > 0 ? points[0] : new[] { 0.0, 0.0, 0.0 },
            Length = Math.Round(len, 3), Area = Math.Round(area, 3)
        });
        _verticesByHandle[h] = points.ToList();
        return h;
    }

    public string DrawRectangle(double[] min, double[] max, double constantWidth = 0.0, string? layer = null, int? colorIndex = null)
    {
        var pts = new[]
        {
            new[] { min[0], min[1], 0.0 },
            new[] { max[0], min[1], 0.0 },
            new[] { max[0], max[1], 0.0 },
            new[] { min[0], max[1], 0.0 }
        };
        return DrawPolyline(pts, true, constantWidth, layer, colorIndex);
    }

    public string DrawCircle(double[] center, double radius, string? layer = null, int? colorIndex = null)
    {
        string h = NextHandle();
        _entities.Add(new CadEntityItem
        {
            Handle = h, EntityType = "CIRCLE", Layer = layer ?? ActiveLayer,
            Position = center, Length = Math.Round(2 * Math.PI * radius, 3), Area = Math.Round(Math.PI * radius * radius, 3)
        });
        return h;
    }

    public string DrawArc(double[] center, double radius, double startAngleDeg, double endAngleDeg, string? layer = null, int? colorIndex = null)
    {
        string h = NextHandle();
        _entities.Add(new CadEntityItem { Handle = h, EntityType = "ARC", Layer = layer ?? ActiveLayer, Position = center });
        return h;
    }

    public string DrawText(double[] position, string text, double height = 250.0, double rotationDeg = 0.0, string? layer = null, int? colorIndex = null)
    {
        string h = NextHandle();
        _entities.Add(new CadEntityItem { Handle = h, EntityType = "TEXT", Layer = layer ?? ActiveLayer, Position = position, Text = text });
        return h;
    }

    public string DrawMText(double[] position, string text, double height = 250.0, double width = 2000.0, string? layer = null, int? colorIndex = null)
    {
        string h = NextHandle();
        _entities.Add(new CadEntityItem { Handle = h, EntityType = "MTEXT", Layer = layer ?? ActiveLayer, Position = position, Text = text });
        return h;
    }

    public string DrawDimension(double[] p1, double[] p2, double offset = 500.0, string? text = null, string? layer = null)
    {
        string h = NextHandle();
        double len = Math.Sqrt(Math.Pow(p2[0] - p1[0], 2) + Math.Pow(p2[1] - p1[1], 2));
        _entities.Add(new CadEntityItem { Handle = h, EntityType = "DIMENSION", Layer = layer ?? ActiveLayer, Position = p1, Length = len, Text = text ?? len.ToString("0", CultureInfo.InvariantCulture) });
        return h;
    }

    public string DrawHatch(IReadOnlyList<double[]> boundaryPoints, string pattern = "SOLID", double scale = 1.0, string? layer = null, int? colorIndex = null)
    {
        string h = NextHandle();
        _entities.Add(new CadEntityItem { Handle = h, EntityType = "HATCH", Layer = layer ?? ActiveLayer, Text = pattern });
        return h;
    }

    public string DrawTable(double[] position, string? title, IReadOnlyList<string> headers, IReadOnlyList<IReadOnlyList<string>> rows, double rowHeight = 600.0, double columnWidth = 2200.0, double textHeight = 220.0, string? layer = null)
    {
        string h = NextHandle();
        _entities.Add(new CadEntityItem { Handle = h, EntityType = "TABLE", Layer = layer ?? ActiveLayer, Position = position, Text = title ?? string.Join("|", headers) });
        return h;
    }

    public bool CreateLayer(string name, int colorIndex = 7)
    {
        _layers[name] = new CadLayerInfo { Name = name, ColorIndex = colorIndex };
        return true;
    }

    public bool SetActiveLayer(string name)
    {
        if (!_layers.ContainsKey(name)) return false;
        ActiveLayer = name;
        return true;
    }

    public bool ManageLayer(string name, bool? isOff = null, bool? isLocked = null, bool? isFrozen = null, int? colorIndex = null)
    {
        if (!_layers.TryGetValue(name, out var l)) return false;
        if (isOff.HasValue) l.IsOff = isOff.Value;
        if (isLocked.HasValue) l.IsLocked = isLocked.Value;
        if (isFrozen.HasValue) l.IsFrozen = isFrozen.Value;
        if (colorIndex.HasValue) l.ColorIndex = colorIndex.Value;
        return true;
    }

    public string InsertBlock(string blockName, double[] position, double scale = 1.0, double rotationDeg = 0.0, string? layer = null, Dictionary<string, string>? attributes = null)
    {
        string h = NextHandle();
        _entities.Add(new CadEntityItem
        {
            Handle = h, EntityType = "INSERT", Layer = layer ?? ActiveLayer,
            BlockName = blockName, Position = position, Attributes = attributes ?? new Dictionary<string, string>()
        });
        return h;
    }

    public bool CreateBlock(string name, double[] basePoint, IReadOnlyList<string> handles, bool eraseSource = false) => true;

    public int UpdateBlockAttributes(string handle, Dictionary<string, string> attributes)
    {
        var ent = _entities.FirstOrDefault(e => string.Equals(e.Handle, handle, StringComparison.OrdinalIgnoreCase));
        if (ent == null) return 0;
        int n = 0;
        foreach (var kv in attributes)
        {
            ent.Attributes[kv.Key] = kv.Value;
            n++;
        }
        return n;
    }

    public int DeleteEntities(IReadOnlyList<string> handles)
    {
        var set = new HashSet<string>(handles, StringComparer.OrdinalIgnoreCase);
        return _entities.RemoveAll(e => set.Contains(e.Handle));
    }

    public int MoveEntities(IReadOnlyList<string> handles, double[] displacement)
    {
        var set = new HashSet<string>(handles, StringComparer.OrdinalIgnoreCase);
        int n = 0;
        foreach (var e in _entities.Where(e => set.Contains(e.Handle)))
        {
            if (e.Position != null)
            {
                e.Position[0] += displacement[0];
                e.Position[1] += displacement[1];
            }
            n++;
        }
        return n;
    }

    public List<string> CopyEntities(IReadOnlyList<string> handles, double[] displacement)
    {
        var set = new HashSet<string>(handles, StringComparer.OrdinalIgnoreCase);
        var created = new List<string>();
        foreach (var e in _entities.Where(x => set.Contains(x.Handle)).ToList())
        {
            string h = NextHandle();
            _entities.Add(new CadEntityItem
            {
                Handle = h, EntityType = e.EntityType, Layer = e.Layer, Text = e.Text, BlockName = e.BlockName,
                Length = e.Length, Area = e.Area,
                Position = e.Position != null ? new[] { e.Position[0] + displacement[0], e.Position[1] + displacement[1], e.Position.Length > 2 ? e.Position[2] : 0.0 } : null
            });
            created.Add(h);
        }
        return created;
    }

    public int RotateEntities(IReadOnlyList<string> handles, double[] basePoint, double angleDeg) => handles.Count;
    public int ScaleEntities(IReadOnlyList<string> handles, double[] basePoint, double scaleFactor) => handles.Count;
    public List<string> MirrorEntities(IReadOnlyList<string> handles, double[] axisStart, double[] axisEnd, bool eraseSource = false) => CopyEntities(handles, new[] { 0.0, 0.0, 0.0 });

    public int ChangeLayer(IReadOnlyList<string> handles, string layer, int? colorIndex = null)
    {
        if (!_layers.ContainsKey(layer)) CreateLayer(layer, colorIndex ?? 7);
        var set = new HashSet<string>(handles, StringComparer.OrdinalIgnoreCase);
        int n = 0;
        foreach (var e in _entities.Where(e => set.Contains(e.Handle)))
        {
            e.Layer = layer;
            n++;
        }
        return n;
    }

    public bool ZoomExtents() => true;
    public bool ZoomWindow(double[] min, double[] max)
    {
        LastZoomWindow = new CadExtents { Min = min, Max = max };
        return true;
    }

    public int HighlightEntities(IReadOnlyList<string> handles, int colorIndex = 3, bool zoomToFit = true)
    {
        LastHighlightedHandles.Clear();
        LastHighlightedHandles.AddRange(handles);
        return handles.Count;
    }

    public bool Regen() => true;
    public bool SendCommand(string command)
    {
        SentCommands.Add(command);
        return true;
    }

    public PlotToPdfResult PlotToPdf(PlotToPdfInput input)
    {
        string dir = string.IsNullOrWhiteSpace(input.OutputFolder) ? Path.GetTempPath() : input.OutputFolder;
        string file = string.IsNullOrWhiteSpace(input.FileName) ? "HoSo_zOfit.pdf" : input.FileName;
        return new PlotToPdfResult
        {
            Success = true,
            OutputPath = Path.Combine(dir, file),
            Message = $"Mock plotted {file} via {input.Printer} ({input.StyleSheet})"
        };
    }
}
