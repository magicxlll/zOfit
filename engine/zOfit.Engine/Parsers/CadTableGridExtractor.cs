using ZOfit.Engine.Models;

namespace ZOfit.Engine.Parsers;

public interface ICadScheduleParser
{
    string Category { get; }
    CadScheduleParseResponse Parse(CadScheduleParseRequest req);
}

/// <summary>
/// Shared coordinate-based CAD text normalization & row/column grouping helper.
/// Used by Beam, Column, Footing, and Wall/Slab schedule parsers.
/// </summary>
public static class CadTableGridExtractor
{
    public static List<CadEntityItemDto> NormalizeEntities(IEnumerable<CadEntityItemDto>? entities)
    {
        var list = (entities ?? Enumerable.Empty<CadEntityItemDto>()).ToList();
        foreach (var e in list)
        {
            e.Text = Tcvn3Converter.ToUnicode(e.Text).Trim();
        }
        return list;
    }

    public static List<List<CadEntityItemDto>> GroupRowsByY(
        IEnumerable<CadEntityItemDto> entities,
        double yTolerance = 50.0,
        bool requirePosition = true)
    {
        var ordered = entities
            .Where(e => !string.IsNullOrWhiteSpace(e.Text) && (!requirePosition || e.Position.Length >= 2))
            .OrderByDescending(e => e.Position.Length >= 2 ? e.Position[1] : 0.0)
            .ToList();

        var rowGroups = new List<List<CadEntityItemDto>>();
        foreach (var item in ordered)
        {
            double y = item.Position.Length >= 2 ? item.Position[1] : 0.0;
            var grp = rowGroups.FirstOrDefault(g =>
                g[0].Position.Length >= 2 && item.Position.Length >= 2 &&
                Math.Abs(g[0].Position[1] - y) < yTolerance);

            if (grp != null) grp.Add(item);
            else rowGroups.Add(new List<CadEntityItemDto> { item });
        }

        foreach (var grp in rowGroups)
        {
            grp.Sort((a, b) =>
            {
                double ax = a.Position.Length >= 1 ? a.Position[0] : 0.0;
                double bx = b.Position.Length >= 1 ? b.Position[0] : 0.0;
                return ax.CompareTo(bx);
            });
        }
        return rowGroups;
    }

    public static Dictionary<string, double> DetectColumnAnchors(
        IEnumerable<CadEntityItemDto> rowItems,
        IReadOnlyDictionary<string, string[]> keywordMap)
    {
        var anchors = new Dictionary<string, double>(StringComparer.OrdinalIgnoreCase);
        foreach (var item in rowItems)
        {
            if (item.Position.Length < 1) continue;
            string up = item.Text.ToUpperInvariant();
            foreach (var kv in keywordMap)
            {
                if (anchors.ContainsKey(kv.Key)) continue;
                if (kv.Value.Any(k => up.Contains(k, StringComparison.OrdinalIgnoreCase)))
                {
                    anchors[kv.Key] = item.Position[0];
                }
            }
        }
        return anchors;
    }

    public static Dictionary<string, string> AssignRowToColumns(
        IReadOnlyList<CadEntityItemDto> rowItems,
        IReadOnlyDictionary<string, double> anchors)
    {
        var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        if (anchors.Count == 0) return result;

        foreach (var item in rowItems)
        {
            if (item.Position.Length < 1 || string.IsNullOrWhiteSpace(item.Text)) continue;
            double x = item.Position[0];
            string bestCol = "";
            double bestDist = double.MaxValue;
            foreach (var kv in anchors)
            {
                double dist = Math.Abs(x - kv.Value);
                if (dist < bestDist)
                {
                    bestDist = dist;
                    bestCol = kv.Key;
                }
            }
            if (!string.IsNullOrEmpty(bestCol))
            {
                result[bestCol] = result.TryGetValue(bestCol, out string? existing) && !string.IsNullOrEmpty(existing)
                    ? $"{existing} {item.Text}"
                    : item.Text;
            }
        }
        return result;
    }
}
