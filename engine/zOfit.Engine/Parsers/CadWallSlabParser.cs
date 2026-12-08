using System.Globalization;
using System.Text.RegularExpressions;
using ZOfit.Engine.Models;

namespace ZOfit.Engine.Parsers;

/// <summary>
/// Parses AutoCAD Wall / Tank and Slab reinforcement tables into QS_Data and QS_RebarConfig.
/// </summary>
public sealed partial class CadWallSlabParser : ICadScheduleParser
{
    public string Category => "WallSlab";

    [GeneratedRegex(@"\b(?<mark>(?:W|V|TW|TANK|BE|S|GS|SL)[A-Z0-9._-]*)\b", RegexOptions.IgnoreCase)]
    private static partial Regex MarkRegex();

    [GeneratedRegex(@"(?:t|h|B|DÀY)\s*=?\s*(?<thk>\d+(?:\.\d+)?)\s*(?<unit>mm|m)?", RegexOptions.IgnoreCase)]
    private static partial Regex ThicknessRegex();

    [GeneratedRegex(@"(?:(?<l>\d+(?:\.\d+)?)\s*[xX*×]\s*(?<w>\d+(?:\.\d+)?))", RegexOptions.IgnoreCase)]
    private static partial Regex PlanDimRegex();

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

        foreach (var grp in rowGroups)
        {
            string fullLine = string.Join(" | ", grp.Select(g => g.Text));
            string up = fullLine.ToUpperInvariant();
            if (up.Contains("BẢNG THỐNG KÊ")) continue;

            var mMark = MarkRegex().Match(fullLine);
            if (!mMark.Success) continue;
            string mark = mMark.Groups["mark"].Value.ToUpperInvariant();

            bool isWall = mark.StartsWith("W") || mark.StartsWith("V") || mark.StartsWith("TW") ||
                          mark.StartsWith("TANK") || mark.StartsWith("BE") ||
                          up.Contains("VÁCH") || up.Contains("WALL") || up.Contains("BỂ");

            double thkM = ResolveThicknessM(fullLine, isWall ? 0.25 : 0.15);
            var barMatches = MeshBarRegex().Matches(fullLine);
            if (barMatches.Count == 0) continue;

            var mPlan = PlanDimRegex().Match(fullLine);
            double dimA = req.DefaultLengthM > 0 ? req.DefaultLengthM : 6.0;
            double dimB = isWall ? thkM : 4.0;
            double dimH = isWall ? (req.DefaultHeightM > 0 ? req.DefaultHeightM : 3.6) : thkM;

            if (mPlan.Success)
            {
                double p1 = ToMeters(double.Parse(mPlan.Groups["l"].Value, CultureInfo.InvariantCulture));
                double p2 = ToMeters(double.Parse(mPlan.Groups["w"].Value, CultureInfo.InvariantCulture));
                dimA = p1;
                if (isWall) dimH = p2;
                else dimB = p2;
            }

            string groupName = isWall ? "Wall" : "Slab";
            string eid = $"{req.Building}-{req.Floor}-{(isWall ? "WALL" : "SLAB")}-{mark}";
            if (resp.Elements.Any(x => x.Element.ElementId.Equals(eid, StringComparison.OrdinalIgnoreCase)))
                continue;

            var el = new ElementDataDto
            {
                ElementId = eid,
                Building = req.Building,
                Group = groupName,
                Mark = mark,
                Description = isWall ? $"Vách/Bể {mark} dày {thkM * 1000:0}mm" : $"Sàn {mark} dày {thkM * 1000:0}mm",
                Qty = 1,
                LengthM = dimA,
                WidthM = dimB,
                HeightM = dimH,
                ConcGrade = "M350",
                RebarTemplate = isWall ? "WALL_2FACE" : "SLAB_2WAY_2LAYER",
                BoqBucket = "Superstructure"
            };

            var rows = isWall
                ? BuildWallRows(el, barMatches, up)
                : BuildSlabRows(el, barMatches, up);

            resp.Elements.Add(new ParsedElementScheduleResultDto
            {
                Element = el,
                RebarRows = rows,
                Metadata = new Dictionary<string, string>
                {
                    ["ThicknessMm"] = (thkM * 1000.0).ToString("0", CultureInfo.InvariantCulture),
                    ["SourceLine"] = fullLine
                }
            });
        }

        resp.ElementCount = resp.Elements.Count;
        resp.Messages.Add(resp.ElementCount > 0
            ? $"Đã nhận diện {resp.ElementCount} cấu kiện Vách/Sàn từ bảng CAD."
            : "Không tìm thấy dòng bảng Vách/Sàn hợp lệ trong vùng chọn CAD.");
        return resp;
    }

    private static double ToMeters(double raw) => raw >= 50.0 ? Math.Round(raw / 1000.0, 3) : Math.Round(raw, 3);

    private static double ResolveThicknessM(string line, double fallbackM)
    {
        var m = ThicknessRegex().Match(line);
        if (m.Success && double.TryParse(m.Groups["thk"].Value, NumberStyles.Any, CultureInfo.InvariantCulture, out double v) && v > 0)
        {
            bool isMm = m.Groups["unit"].Value.Equals("mm", StringComparison.OrdinalIgnoreCase) || v >= 50;
            return Math.Round(isMm ? v / 1000.0 : v, 3);
        }
        return fallbackM;
    }

    private static List<RebarConfigRowDto> BuildWallRows(ElementDataDto el, MatchCollection bars, string up)
    {
        var rows = new List<RebarConfigRowDto>();
        double vDia = double.Parse(bars[0].Groups["dia"].Value, CultureInfo.InvariantCulture);
        double vSp = double.Parse(bars[0].Groups["sp"].Value, CultureInfo.InvariantCulture);
        double hDia = bars.Count > 1 ? double.Parse(bars[1].Groups["dia"].Value, CultureInfo.InvariantCulture) : vDia;
        double hSp = bars.Count > 1 ? double.Parse(bars[1].Groups["sp"].Value, CultureInfo.InvariantCulture) : vSp;

        rows.Add(new RebarConfigRowDto
        {
            ElementId = el.ElementId,
            Building = el.Building,
            Group = el.Group,
            BarId = "VD",
            Role = "MAIN.V",
            ShapeCode = "D06",
            Dia = vDia,
            LayerMult = 2,
            BarDir = "H",
            DistDir = "X",
            HookLExpr = "40",
            HookRExpr = "0",
            Space1Mm = vSp,
            CoverExpr = "SPEC_Cover_Wall",
            Note = $"Thép đứng vách 2 mặt (D{vDia:0}@{vSp:0})"
        });

        rows.Add(new RebarConfigRowDto
        {
            ElementId = el.ElementId,
            Building = el.Building,
            Group = el.Group,
            BarId = "HN",
            Role = "MAIN.H",
            ShapeCode = "D07",
            Dia = hDia,
            LayerMult = 2,
            BarDir = "X",
            DistDir = "H",
            HookLExpr = "100",
            HookRExpr = "100",
            Space1Mm = hSp,
            CoverExpr = "SPEC_Cover_Wall",
            Note = $"Thép ngang vách 2 mặt (D{hDia:0}@{hSp:0})"
        });

        double tieDia = bars.Count > 2 ? double.Parse(bars[2].Groups["dia"].Value, CultureInfo.InvariantCulture) : 8;
        double tieSp = bars.Count > 2 ? double.Parse(bars[2].Groups["sp"].Value, CultureInfo.InvariantCulture) : 600;
        if (bars.Count > 2 || up.Contains("ĐAI C") || up.Contains("C-TIE") || up.Contains("2 MẶT"))
        {
            rows.Add(new RebarConfigRowDto
            {
                ElementId = el.ElementId,
                Building = el.Building,
                Group = el.Group,
                BarId = "DW",
                Role = "TIE.C",
                ShapeCode = "D24",
                Dia = tieDia,
                BarDir = "TIE_Y",
                DistDir = "XH_GRID",
                HookLExpr = "10",
                HookRExpr = "10",
                Space1Mm = tieSp,
                Space2Mm = tieSp,
                CoverExpr = "SPEC_Cover_Wall",
                Note = $"Đai C giữ 2 mặt vách (D{tieDia:0}@{tieSp:0}x{tieSp:0})"
            });
        }

        return rows;
    }

    private static List<RebarConfigRowDto> BuildSlabRows(ElementDataDto el, MatchCollection bars, string up)
    {
        var rows = new List<RebarConfigRowDto>();
        double bxDia = double.Parse(bars[0].Groups["dia"].Value, CultureInfo.InvariantCulture);
        double bxSp = double.Parse(bars[0].Groups["sp"].Value, CultureInfo.InvariantCulture);
        double byDia = bars.Count > 1 ? double.Parse(bars[1].Groups["dia"].Value, CultureInfo.InvariantCulture) : bxDia;
        double bySp = bars.Count > 1 ? double.Parse(bars[1].Groups["sp"].Value, CultureInfo.InvariantCulture) : bxSp;

        rows.Add(MakeSlabBar(el, "BX", "BOT.X", bxDia, "X", "Y", bxSp, $"Thép sàn dưới X (D{bxDia:0}@{bxSp:0})"));
        rows.Add(MakeSlabBar(el, "BY", "BOT.Y", byDia, "Y", "X", bySp, $"Thép sàn dưới Y (D{byDia:0}@{bySp:0})"));

        if (bars.Count >= 3 || up.Contains("2 LỚP") || up.Contains("MŨ") || up.Contains("TRÊN"))
        {
            double txDia = bars.Count >= 3 ? double.Parse(bars[2].Groups["dia"].Value, CultureInfo.InvariantCulture) : bxDia;
            double txSp = bars.Count >= 3 ? double.Parse(bars[2].Groups["sp"].Value, CultureInfo.InvariantCulture) : bxSp;
            double tyDia = bars.Count >= 4 ? double.Parse(bars[3].Groups["dia"].Value, CultureInfo.InvariantCulture) : txDia;
            double tySp = bars.Count >= 4 ? double.Parse(bars[3].Groups["sp"].Value, CultureInfo.InvariantCulture) : txSp;

            bool isHat = up.Contains("MŨ") || up.Contains("GỐI") || up.Contains("HAT");
            string xDir = isHat ? "X*0.25" : "X";
            string yDir = isHat ? "Y*0.25" : "Y";
            string xRole = isHat ? "HAT.X" : "TOP.X";
            string yRole = isHat ? "HAT.Y" : "TOP.Y";

            rows.Add(MakeSlabBar(el, "TX", xRole, txDia, xDir, "Y", txSp, $"Thép sàn trên/mũ X (D{txDia:0}@{txSp:0})"));
            rows.Add(MakeSlabBar(el, "TY", yRole, tyDia, yDir, "X", tySp, $"Thép sàn trên/mũ Y (D{tyDia:0}@{tySp:0})"));

            rows.Add(new RebarConfigRowDto
            {
                ElementId = el.ElementId,
                Building = el.Building,
                Group = el.Group,
                BarId = "CK",
                Role = "CHAIR",
                ShapeCode = "D07",
                Dia = 10,
                BarDir = "CHAIR_H",
                DistDir = "XY_GRID",
                HookLExpr = "12",
                HookRExpr = "12",
                Space1Mm = 600,
                Space2Mm = 600,
                CoverExpr = "SPEC_Cover_Slab",
                Note = "Chân chó kê thép sàn lớp trên (@600x@600)"
            });
        }

        return rows;
    }

    private static RebarConfigRowDto MakeSlabBar(
        ElementDataDto el, string barId, string role, double dia, string barDir, string distDir, double sp, string note) => new()
    {
        ElementId = el.ElementId,
        Building = el.Building,
        Group = el.Group,
        BarId = barId,
        Role = role,
        ShapeCode = "D07",
        Dia = dia,
        BarDir = barDir,
        DistDir = distDir,
        HookLExpr = "120",
        HookRExpr = "120",
        Space1Mm = sp,
        CoverExpr = "SPEC_Cover_Slab",
        Note = note
    };
}
