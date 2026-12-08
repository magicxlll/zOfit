using ZOfit.Engine.Models;

namespace ZOfit.Engine.Parsers;

/// <summary>
/// Converts selected AutoCAD LWPOLYLINE / LINE / HATCH / DIMENSION / INSERT geometry
/// (returned from measure_and_takeoff & inspect_entities) into clean metric takeoff rows.
/// </summary>
public sealed class CadGeometryTakeoffService
{
    public CadGeometryTakeoffResponse BuildTakeoff(CadGeometryTakeoffRequest req)
    {
        var resp = new CadGeometryTakeoffResponse();
        var entities = req.Entities ?? new List<CadInspectedEntityDto>();
        var summaryLayers = req.Summary?.Layers ?? new List<CadTakeoffLayerSummaryDto>();

        if (entities.Count == 0 && summaryLayers.Count == 0)
        {
            resp.Messages.Add("Không có dữ liệu hình học CAD nào để tổng hợp (cần chọn đối tượng trên AutoCAD).");
            return resp;
        }

        // Determine unit scale (mm -> m vs already m)
        double maxLenRaw = entities.Select(e => e.Length).Concat(summaryLayers.Select(l => l.TotalLength)).DefaultIfEmpty(0).Max();
        double maxAreaRaw = entities.Select(e => e.Area).Concat(summaryLayers.Select(l => l.TotalArea)).DefaultIfEmpty(0).Max();

        double lenScale = req.UnitScaleToM > 0
            ? req.UnitScaleToM
            : ((maxLenRaw > 200.0 || maxAreaRaw > 10000.0) ? 0.001 : 1.0);
        double areaScale = lenScale * lenScale;

        if (entities.Count > 0)
        {
            var grouped = entities
                .GroupBy(e => (
                    Layer: string.IsNullOrWhiteSpace(e.Layer) ? "0" : e.Layer.Trim(),
                    Type: string.IsNullOrWhiteSpace(e.Type) ? "ENTITY" : e.Type.Trim().ToUpperInvariant(),
                    Block: (e.BlockName ?? string.Empty).Trim()
                ))
                .OrderBy(g => g.Key.Layer, StringComparer.OrdinalIgnoreCase)
                .ThenBy(g => g.Key.Type, StringComparer.OrdinalIgnoreCase);

            foreach (var g in grouped)
            {
                double lenM = Math.Round(g.Sum(x => x.Length) * lenScale, 3);
                double areaM2 = Math.Round(g.Sum(x => x.Area) * areaScale, 3);
                string dimTxt = string.Join("; ", g
                    .Where(x => x.Type.Equals("DIMENSION", StringComparison.OrdinalIgnoreCase) && !string.IsNullOrWhiteSpace(x.Text))
                    .Select(x => Tcvn3Converter.ToUnicode(x.Text).Trim())
                    .Distinct());

                resp.Rows.Add(new CadGeometryTakeoffRowDto
                {
                    Layer = g.Key.Layer,
                    EntityType = g.Key.Type,
                    BlockName = g.Key.Block,
                    Count = g.Count(),
                    LengthM = lenM,
                    AreaM2 = areaM2,
                    DimensionText = dimTxt
                });
            }
        }
        else
        {
            foreach (var layer in summaryLayers.OrderBy(l => l.Layer, StringComparer.OrdinalIgnoreCase))
            {
                string layerName = string.IsNullOrWhiteSpace(layer.Layer) ? "0" : layer.Layer.Trim();
                double lenM = Math.Round(layer.TotalLength * lenScale, 3);
                double areaM2 = Math.Round(layer.TotalArea * areaScale, 3);
                resp.Rows.Add(new CadGeometryTakeoffRowDto
                {
                    Layer = layerName,
                    EntityType = "LAYER_SUMMARY",
                    Count = layer.EntityCount,
                    LengthM = lenM,
                    AreaM2 = areaM2
                });

                foreach (var bc in layer.BlockCounts.OrderBy(kv => kv.Key, StringComparer.OrdinalIgnoreCase))
                {
                    resp.Rows.Add(new CadGeometryTakeoffRowDto
                    {
                        Layer = layerName,
                        EntityType = "INSERT",
                        BlockName = bc.Key,
                        Count = bc.Value
                    });
                }
            }
        }

        resp.RowCount = resp.Rows.Count;
        resp.TotalLengthM = Math.Round(resp.Rows.Sum(r => r.LengthM), 3);
        resp.TotalAreaM2 = Math.Round(resp.Rows.Sum(r => r.AreaM2), 3);
        resp.DistinctLayers = resp.Rows
            .Select(r => r.Layer)
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToList();
        resp.Messages.Add($"Đã tổng hợp {resp.RowCount} nhóm hình học trên {resp.DistinctLayers.Count} Layer (L={resp.TotalLengthM:0.##}m, S={resp.TotalAreaM2:0.##}m2).");
        return resp;
    }
}
