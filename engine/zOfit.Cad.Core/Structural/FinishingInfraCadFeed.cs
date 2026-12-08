using System;
using System.Collections.Generic;
using System.Linq;

namespace ZOfit.Cad.Core.Structural;

public sealed class FinishingRoomCadDto
{
    public string Handle { get; set; } = string.Empty;
    public string RoomName { get; set; } = string.Empty;
    public string Layer { get; set; } = string.Empty;
    public double AreaM2 { get; set; }
    public double PerimeterM { get; set; }
    public string IsWetArea { get; set; } = "N";
}

public sealed class InfraCadFeedDto
{
    public string Category { get; set; } = "PIPE"; // PIPE | ROAD_BTXM | ROAD_ASPHALT | FENCE
    public string Code { get; set; } = string.Empty;
    public string Layer { get; set; } = string.Empty;
    public double LengthM { get; set; }
    public double AreaM2 { get; set; }
    public List<string> Handles { get; set; } = new();
}

/// <summary>
/// zOfit-exclusive CAD-to-QS adapters feeding closed room polygons into <c>QS_Rooms</c> (Finishing)
/// and utility pipe/road/fence polylines into <c>QS_Infra</c> (Infrastructure).
/// </summary>
public static class FinishingInfraCadFeed
{
    public static List<FinishingRoomCadDto> ExtractFinishingRooms(IReadOnlyList<CadEntityItem> entities, double unitScaleToM = 0.001)
    {
        double areaScale = unitScaleToM * unitScaleToM;
        var polys = entities.Where(e =>
        {
            if (!string.Equals(e.EntityType, "LWPOLYLINE", StringComparison.OrdinalIgnoreCase) || e.Area <= 0)
                return false;
            string lyr = (e.Layer ?? string.Empty).ToUpperInvariant();
            return !lyr.Contains("INFRA") && !lyr.Contains("ROAD") && !lyr.Contains("PIPE") && !lyr.Contains("FENCE");
        }).ToList();
        var texts = entities.Where(e => !string.IsNullOrWhiteSpace(e.Text) && e.Position != null && e.Position.Length >= 2).ToList();

        var rooms = new List<FinishingRoomCadDto>();
        int idx = 1;
        foreach (var p in polys)
        {
            string roomName = $"ROOM-{idx++}";
            if (p.BoundingBox != null && p.BoundingBox.Min.Length >= 2 && p.BoundingBox.Max.Length >= 2)
            {
                var lbl = texts.FirstOrDefault(t =>
                    t.Position![0] >= p.BoundingBox.Min[0] && t.Position[0] <= p.BoundingBox.Max[0] &&
                    t.Position[1] >= p.BoundingBox.Min[1] && t.Position[1] <= p.BoundingBox.Max[1]);
                if (lbl != null) roomName = lbl.Text.Trim();
            }

            string up = roomName.ToUpperInvariant();
            bool isWet = up.Contains("WC") || up.Contains("TOILET") || up.Contains("BATH") || up.Contains("VS");
            rooms.Add(new FinishingRoomCadDto
            {
                Handle = p.Handle,
                RoomName = roomName,
                Layer = p.Layer,
                AreaM2 = Math.Round(p.Area * areaScale, 2),
                PerimeterM = Math.Round(p.Length * unitScaleToM, 2),
                IsWetArea = isWet ? "Y" : "N"
            });
        }
        return rooms;
    }

    public static List<InfraCadFeedDto> ExtractInfraLengths(IReadOnlyList<CadEntityItem> entities, double unitScaleToM = 0.001)
    {
        double areaScale = unitScaleToM * unitScaleToM;
        var linear = entities.Where(e =>
            (string.Equals(e.EntityType, "LINE", StringComparison.OrdinalIgnoreCase) ||
             string.Equals(e.EntityType, "LWPOLYLINE", StringComparison.OrdinalIgnoreCase)) &&
            e.Length > 0).ToList();

        var groups = linear.GroupBy(e => e.Layer, StringComparer.OrdinalIgnoreCase);
        var res = new List<InfraCadFeedDto>();
        foreach (var g in groups)
        {
            string up = g.Key.ToUpperInvariant();
            if (up.Contains("ROOM") || up.Contains("PHONG")) continue;
            string cat = up.Contains("ROAD") || up.Contains("DUONG")
                ? (up.Contains("ASP") ? "ROAD_ASPHALT" : "ROAD_BTXM")
                : (up.Contains("FENCE") || up.Contains("RAO") ? "FENCE" : "PIPE");

            res.Add(new InfraCadFeedDto
            {
                Category = cat,
                Code = g.Key,
                Layer = g.Key,
                LengthM = Math.Round(g.Sum(x => x.Length) * unitScaleToM, 2),
                AreaM2 = Math.Round(g.Sum(x => x.Area) * areaScale, 2),
                Handles = g.Select(x => x.Handle).ToList()
            });
        }
        return res;
    }
}
