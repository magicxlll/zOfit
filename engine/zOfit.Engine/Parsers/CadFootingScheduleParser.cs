using System.Globalization;
using System.Text.RegularExpressions;
using ZOfit.Engine.Models;

namespace ZOfit.Engine.Parsers;

/// <summary>
/// Parses AutoCAD footing / pile cap schedule tables (Mark, L x W x H, Bottom/Top X-Y rebar)
/// into QS_Data (ElementDataDto) and QS_RebarConfig (RebarConfigRowDto).
/// </summary>
public sealed partial class CadFootingScheduleParser : ICadScheduleParser
{
    public string Category => "Foundation";

    [GeneratedRegex(@"\b(?<mark>(?:PC|M|MD|F|FTG|DC)[A-Z0-9._-]*)\b", RegexOptions.IgnoreCase)]
    private static partial Regex FootingMarkRegex();

    [GeneratedRegex(@"(?<l>\d+(?:\.\d+)?)\s*[xX*×]\s*(?<w>\d+(?:\.\d+)?)\s*[xX*×]\s*(?<h>\d+(?:\.\d+)?)", RegexOptions.IgnoreCase)]
    private static partial Regex Dim3DRegex();

    [GeneratedRegex(@"(?:D|d|phi|%%c|Ø)\s*(?<dia>\d+)\s*[@aA]\s*(?<sp>\d+)", RegexOptions.IgnoreCase)]
    private static partial Regex MeshBarRegex();

    public CadScheduleParseResponse Parse(CadScheduleParseRequest req)
    {
        var resp = new CadScheduleParseResponse { ElementCategory = Category };
        var entities = CadTableGridExtractor.NormalizeEntities(req.Entities);
        var rowGroups = CadTableGridExtractor.GroupRowsByY(entities, 50.0);

        if (rowGroups.Count == 0 && req.RawTextLines.Count > 0)
        {
            foreach (var line in req.RawTextLines)
            {
                string norm = Tcvn3Converter.ToUnicode(line).Trim();
                if (!string.IsNullOrWhiteSpace(norm))
                {
                    rowGroups.Add(new List<CadEntityItemDto> { new() { Text = norm, Position = new[] { 0.0, 0.0 } } });
                }
            }
        }

        var headerKeywords = new Dictionary<string, string[]>
        {
            ["MARK"] = new[] { "TÊN", "MÓNG", "ĐÀI", "MARK", "KÝ HIỆU" },
            ["DIM"] = new[] { "KÍCH THƯỚC", "L×W×H", "LXWXH", "SIZE" },
            ["BOT"] = new[] { "THÉP DƯỚI", "LỚP DƯỚI", "BOT" },
            ["TOP"] = new[] { "THÉP TRÊN", "LỚP TRÊN", "TOP" }
        };

        Dictionary<string, double>? anchors = null;
        foreach (var grp in rowGroups)
        {
            if (grp.Count >= 2)
            {
                var detected = CadTableGridExtractor.DetectColumnAnchors(grp, headerKeywords);
                if (detected.Count >= 2)
                {
                    anchors = detected;
                    continue;
                }
            }

            string fullLine = string.Join(" | ", grp.Select(g => g.Text));
            if (fullLine.ToUpperInvariant().Contains("BẢNG THỐNG KÊ")) continue;

            var cols = anchors != null
                ? CadTableGridExtractor.AssignRowToColumns(grp, anchors)
                : new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

            var mMark = FootingMarkRegex().Match(cols.GetValueOrDefault("MARK", fullLine));
            if (!mMark.Success) mMark = FootingMarkRegex().Match(fullLine);
            if (!mMark.Success) continue;

            var mDim = Dim3DRegex().Match(cols.GetValueOrDefault("DIM", fullLine));
            if (!mDim.Success) mDim = Dim3DRegex().Match(fullLine);
            if (!mDim.Success) continue;

            string mark = mMark.Groups["mark"].Value.ToUpperInvariant();
            double l = ToMeters(double.Parse(mDim.Groups["l"].Value, CultureInfo.InvariantCulture));
            double w = ToMeters(double.Parse(mDim.Groups["w"].Value, CultureInfo.InvariantCulture));
            double h = ToMeters(double.Parse(mDim.Groups["h"].Value, CultureInfo.InvariantCulture));

            string eid = $"{req.Building}-{req.Floor}-FTG-{mark}";
            if (resp.Elements.Any(x => x.Element.ElementId.Equals(eid, StringComparison.OrdinalIgnoreCase)))
                continue;

            var el = new ElementDataDto
            {
                ElementId = eid,
                Building = req.Building,
                Group = "Foundation",
                Mark = mark,
                Description = $"Móng {mark} {l:0.##}x{w:0.##}x{h:0.##}m",
                Qty = 1,
                LengthM = l,
                WidthM = w,
                HeightM = h,
                IsBuried = "Y",
                ConcGrade = "M350",
                RebarTemplate = "FTG_2WAY",
                BoqBucket = "Substructure"
            };

            string botText = cols.GetValueOrDefault("BOT", fullLine);
            string topText = cols.GetValueOrDefault("TOP", "");
            if (string.IsNullOrWhiteSpace(topText) && fullLine.ToUpperInvariant().Contains("TRÊN"))
            {
                int idxTop = fullLine.ToUpperInvariant().IndexOf("TRÊN", StringComparison.Ordinal);
                topText = fullLine[idxTop..];
            }

            var rows = BuildFootingRows(el, botText, topText);
            resp.Elements.Add(new ParsedElementScheduleResultDto
            {
                Element = el,
                RebarRows = rows,
                Metadata = new Dictionary<string, string>
                {
                    ["DimensionsM"] = $"{l:0.###}x{w:0.###}x{h:0.###}",
                    ["SourceLine"] = fullLine
                }
            });
        }

        resp.ElementCount = resp.Elements.Count;
        resp.Messages.Add(resp.ElementCount > 0
            ? $"Đã nhận diện {resp.ElementCount} móng/đài cọc từ bảng CAD."
            : "Không tìm thấy dòng bảng móng/đài cọc hợp lệ trong vùng chọn CAD.");
        return resp;
    }

    private static double ToMeters(double raw) => raw >= 50.0 ? Math.Round(raw / 1000.0, 3) : Math.Round(raw, 3);

    private static List<RebarConfigRowDto> BuildFootingRows(ElementDataDto el, string botText, string topText)
    {
        var rows = new List<RebarConfigRowDto>();
        var botMatches = MeshBarRegex().Matches(botText);

        double bxDia = botMatches.Count > 0 ? double.Parse(botMatches[0].Groups["dia"].Value, CultureInfo.InvariantCulture) : 14;
        double bxSp = botMatches.Count > 0 ? double.Parse(botMatches[0].Groups["sp"].Value, CultureInfo.InvariantCulture) : 150;
        double byDia = botMatches.Count > 1 ? double.Parse(botMatches[1].Groups["dia"].Value, CultureInfo.InvariantCulture) : bxDia;
        double bySp = botMatches.Count > 1 ? double.Parse(botMatches[1].Groups["sp"].Value, CultureInfo.InvariantCulture) : bxSp;

        rows.Add(MakeMeshRow(el, "BX", "BOT.X", "D07", bxDia, "X", "Y", bxSp, "150", $"Thép đáy phương X (D{bxDia:0}@{bxSp:0})"));
        rows.Add(MakeMeshRow(el, "BY", "BOT.Y", "D07", byDia, "Y", "X", bySp, "150", $"Thép đáy phương Y (D{byDia:0}@{bySp:0})"));

        var topMatches = MeshBarRegex().Matches(topText);
        if (topMatches.Count > 0)
        {
            double txDia = double.Parse(topMatches[0].Groups["dia"].Value, CultureInfo.InvariantCulture);
            double txSp = double.Parse(topMatches[0].Groups["sp"].Value, CultureInfo.InvariantCulture);
            double tyDia = topMatches.Count > 1 ? double.Parse(topMatches[1].Groups["dia"].Value, CultureInfo.InvariantCulture) : txDia;
            double tySp = topMatches.Count > 1 ? double.Parse(topMatches[1].Groups["sp"].Value, CultureInfo.InvariantCulture) : txSp;

            rows.Add(MakeMeshRow(el, "TX", "TOP.X", "D07", txDia, "X", "Y", txSp, "120", $"Thép mặt trên phương X (D{txDia:0}@{txSp:0})"));
            rows.Add(MakeMeshRow(el, "TY", "TOP.Y", "D07", tyDia, "Y", "X", tySp, "120", $"Thép mặt trên phương Y (D{tyDia:0}@{tySp:0})"));
        }

        return rows;
    }

    private static RebarConfigRowDto MakeMeshRow(
        ElementDataDto el, string barId, string role, string shape,
        double dia, string barDir, string distDir, double spMm, string hook, string note) => new()
    {
        ElementId = el.ElementId,
        Building = el.Building,
        Group = el.Group,
        BarId = barId,
        Role = role,
        ShapeCode = shape,
        Dia = dia,
        BarDir = barDir,
        DistDir = distDir,
        HookLExpr = hook,
        HookRExpr = hook,
        Space1Mm = spMm,
        CoverExpr = "SPEC_Cover_Ftg",
        Note = note
    };
}
