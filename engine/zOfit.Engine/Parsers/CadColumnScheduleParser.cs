using System.Globalization;
using System.Text.RegularExpressions;
using ZOfit.Engine.Models;

namespace ZOfit.Engine.Parsers;

/// <summary>
/// Parses AutoCAD column schedule tables (Mark, b x h, Height, Main longitudinal bars, Stirrups, C-ties)
/// into QS_Data (ElementDataDto) and QS_RebarConfig (RebarConfigRowDto).
/// </summary>
public sealed partial class CadColumnScheduleParser : ICadScheduleParser
{
    public string Category => "Column";

    [GeneratedRegex(@"\b(?<mark>(?:C|COL|K|COT)[A-Z0-9._-]*)\b", RegexOptions.IgnoreCase)]
    private static partial Regex ColumnMarkRegex();

    [GeneratedRegex(@"(?<b>\d{3,4})\s*[xX*×]\s*(?<h>\d{3,4})(?:\s*[xX*×]\s*(?<len>\d{3,5}))?", RegexOptions.IgnoreCase)]
    private static partial Regex SectionMmRegex();

    [GeneratedRegex(@"(?<count>\d+)\s*(?:D|d|phi|%%c|Ø)\s*(?<dia>\d+)", RegexOptions.IgnoreCase)]
    private static partial Regex MainBarRegex();

    [GeneratedRegex(@"(?:D|d|phi|%%c|Ø)\s*(?<dia>\d+)\s*[@aA]\s*(?<s1>\d+)(?:\s*/\s*(?<s2>\d+))?", RegexOptions.IgnoreCase)]
    private static partial Regex StirrupRegex();

    [GeneratedRegex(@"(?:H\s*=|CAO\s*=)\s*(?<hval>[\d.]+)\s*(?<unit>mm|m)?", RegexOptions.IgnoreCase)]
    private static partial Regex HeightRegex();

    public CadScheduleParseResponse Parse(CadScheduleParseRequest req)
    {
        var resp = new CadScheduleParseResponse { ElementCategory = Category };
        var entities = CadTableGridExtractor.NormalizeEntities(req.Entities);
        var rowGroups = CadTableGridExtractor.GroupRowsByY(entities, 50.0);

        // Also support raw text lines when passed without coordinates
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

        // Optional header column anchor map
        var headerKeywords = new Dictionary<string, string[]>
        {
            ["MARK"] = new[] { "TÊN", "KÝ HIỆU", "CỘT", "MARK", "NAME" },
            ["SIZE"] = new[] { "TIẾT DIỆN", "KÍCH THƯỚC", "SIZE", "B×H", "BXH" },
            ["MAIN"] = new[] { "THÉP CHỦ", "THÉP DỌC", "MAIN", "LONG" },
            ["STIR"] = new[] { "THÉP ĐAI", "ĐAI", "STIR", "TIE" },
            ["HEIGHT"] = new[] { "CHIỀU CAO", "CAO", "HEIGHT", "TẦNG" }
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
            if (IsHeaderNoise(fullLine)) continue;

            var cols = anchors != null
                ? CadTableGridExtractor.AssignRowToColumns(grp, anchors)
                : new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

            string markText = cols.GetValueOrDefault("MARK", fullLine);
            var mMark = ColumnMarkRegex().Match(markText);
            if (!mMark.Success) mMark = ColumnMarkRegex().Match(fullLine);
            if (!mMark.Success) continue;

            string sizeText = cols.GetValueOrDefault("SIZE", fullLine);
            var mSize = SectionMmRegex().Match(sizeText);
            if (!mSize.Success) mSize = SectionMmRegex().Match(fullLine);
            if (!mSize.Success) continue;

            string mark = mMark.Groups["mark"].Value.ToUpperInvariant();
            double bMm = double.Parse(mSize.Groups["b"].Value, CultureInfo.InvariantCulture);
            double hMm = double.Parse(mSize.Groups["h"].Value, CultureInfo.InvariantCulture);
            double colHeightM = ResolveColumnHeight(cols.GetValueOrDefault("HEIGHT", fullLine), req.DefaultHeightM);

            string mainText = cols.GetValueOrDefault("MAIN", fullLine);
            var mainMatches = MainBarRegex().Matches(mainText);
            if (mainMatches.Count == 0) mainMatches = MainBarRegex().Matches(fullLine);

            string stirText = cols.GetValueOrDefault("STIR", fullLine);
            var mStir = StirrupRegex().Match(stirText);
            if (!mStir.Success) mStir = StirrupRegex().Match(fullLine);

            string eid = $"{req.Building}-{req.Floor}-COL-{mark}";
            if (resp.Elements.Any(x => x.Element.ElementId.Equals(eid, StringComparison.OrdinalIgnoreCase)))
                continue;

            var el = new ElementDataDto
            {
                ElementId = eid,
                Building = req.Building,
                Group = "Column",
                Mark = mark,
                Description = $"Cột {mark} {bMm:0}x{hMm:0}",
                Qty = 1,
                LengthM = Math.Round(bMm / 1000.0, 3),
                WidthM = Math.Round(hMm / 1000.0, 3),
                HeightM = colHeightM,
                ConcGrade = "M350",
                RebarTemplate = "COL_STAGGER",
                BoqBucket = "Superstructure"
            };

            var rows = BuildColumnRebarRows(el, mainMatches, mStir, fullLine);
            resp.Elements.Add(new ParsedElementScheduleResultDto
            {
                Element = el,
                RebarRows = rows,
                Metadata = new Dictionary<string, string>
                {
                    ["SectionMm"] = $"{bMm:0}x{hMm:0}",
                    ["SourceLine"] = fullLine
                }
            });
        }

        resp.ElementCount = resp.Elements.Count;
        resp.Messages.Add(resp.ElementCount > 0
            ? $"Đã nhận diện {resp.ElementCount} cột từ bảng CAD."
            : "Không tìm thấy dòng bảng cột hợp lệ trong vùng chọn CAD.");
        return resp;
    }

    private static bool IsHeaderNoise(string line)
    {
        string up = line.ToUpperInvariant();
        return up.Contains("BẢNG THỐNG KÊ") || up.Contains("KÝ HIỆU") || up.Contains("TIẾT DIỆN");
    }

    private static double ResolveColumnHeight(string text, double defaultM)
    {
        var m = HeightRegex().Match(text);
        if (m.Success && double.TryParse(m.Groups["hval"].Value, NumberStyles.Any, CultureInfo.InvariantCulture, out double v) && v > 0)
        {
            bool isMm = m.Groups["unit"].Value.Equals("mm", StringComparison.OrdinalIgnoreCase) || v >= 100;
            return Math.Round(isMm ? v / 1000.0 : v, 3);
        }
        return defaultM > 0 ? defaultM : 3.6;
    }

    private static List<RebarConfigRowDto> BuildColumnRebarRows(
        ElementDataDto el,
        MatchCollection mainMatches,
        Match mStir,
        string fullLine)
    {
        var rows = new List<RebarConfigRowDto>();
        double mainDiaA = 20, qtyA = 4, mainDiaB = 20, qtyB = 4;

        if (mainMatches.Count >= 2)
        {
            qtyA = double.Parse(mainMatches[0].Groups["count"].Value, CultureInfo.InvariantCulture);
            mainDiaA = double.Parse(mainMatches[0].Groups["dia"].Value, CultureInfo.InvariantCulture);
            qtyB = double.Parse(mainMatches[1].Groups["count"].Value, CultureInfo.InvariantCulture);
            mainDiaB = double.Parse(mainMatches[1].Groups["dia"].Value, CultureInfo.InvariantCulture);
        }
        else if (mainMatches.Count == 1)
        {
            double totalQty = double.Parse(mainMatches[0].Groups["count"].Value, CultureInfo.InvariantCulture);
            double dia = double.Parse(mainMatches[0].Groups["dia"].Value, CultureInfo.InvariantCulture);
            qtyA = Math.Ceiling(totalQty / 2.0);
            qtyB = Math.Max(0, totalQty - qtyA);
            mainDiaA = mainDiaB = dia;
        }

        rows.Add(new RebarConfigRowDto
        {
            ElementId = el.ElementId,
            Building = el.Building,
            Group = el.Group,
            BarId = "CA",
            Role = "MAIN.A",
            ShapeCode = "D06",
            Dia = mainDiaA,
            BarDir = "H",
            DistDir = "FIXED",
            OverrideQtyExpr = qtyA.ToString("0", CultureInfo.InvariantCulture),
            HookLExpr = "30",
            HookRExpr = "0",
            CoverExpr = "SPEC_Cover_Col",
            DeltaLenExpr = "=SPEC_Llap_Mult*L{r}+SPEC_Col_StaggerOffset",
            Note = $"Thép chủ nhóm A nối sole ({qtyA:0}D{mainDiaA:0})"
        });

        if (qtyB > 0)
        {
            rows.Add(new RebarConfigRowDto
            {
                ElementId = el.ElementId,
                Building = el.Building,
                Group = el.Group,
                BarId = "CB",
                Role = "MAIN.B",
                ShapeCode = "D06",
                Dia = mainDiaB,
                BarDir = "H",
                DistDir = "FIXED",
                OverrideQtyExpr = qtyB.ToString("0", CultureInfo.InvariantCulture),
                HookLExpr = "30",
                HookRExpr = "0",
                CoverExpr = "SPEC_Cover_Col",
                DeltaLenExpr = "=SPEC_Llap_Mult*L{r}",
                Note = $"Thép chủ nhóm B nối chuẩn ({qtyB:0}D{mainDiaB:0})"
            });
        }

        double stirDia = mStir.Success ? double.Parse(mStir.Groups["dia"].Value, CultureInfo.InvariantCulture) : 10;
        double s1 = mStir.Success ? double.Parse(mStir.Groups["s1"].Value, CultureInfo.InvariantCulture) : 100;
        double s2 = mStir.Success && mStir.Groups["s2"].Success
            ? double.Parse(mStir.Groups["s2"].Value, CultureInfo.InvariantCulture)
            : s1;

        rows.Add(new RebarConfigRowDto
        {
            ElementId = el.ElementId,
            Building = el.Building,
            Group = el.Group,
            BarId = "SC",
            Role = "STIR.R",
            ShapeCode = "D39",
            Dia = stirDia,
            BarDir = "PERIM_XY",
            DistDir = "ZONE2_H",
            HookLExpr = "10",
            HookRExpr = "10",
            Space1Mm = s1,
            Space2Mm = s2,
            CoverExpr = "SPEC_Cover_Col",
            Note = $"Đai bao cột (D{stirDia:0}@{s1:0}/{s2:0})"
        });

        string up = fullLine.ToUpperInvariant();
        if (up.Contains("ĐAI C") || up.Contains("C-TIE") || el.LengthM >= 0.6 || el.WidthM >= 0.6)
        {
            rows.Add(new RebarConfigRowDto
            {
                ElementId = el.ElementId,
                Building = el.Building,
                Group = el.Group,
                BarId = "TC",
                Role = "STIR.C",
                ShapeCode = "D24",
                Dia = stirDia,
                BarDir = "TIE_Y",
                DistDir = "ZONE2_H",
                HookLExpr = "10",
                HookRExpr = "10",
                Space1Mm = s1,
                Space2Mm = s2,
                CoverExpr = "SPEC_Cover_Col",
                Note = $"Đai C giằng cột (D{stirDia:0}@{s1:0}/{s2:0})"
            });
        }

        return rows;
    }
}
