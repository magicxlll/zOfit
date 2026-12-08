using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;

namespace ZOfit.Cad.Core;

public sealed class TcvnCheckIssue
{
    public string Code { get; set; } = string.Empty;
    public string Severity { get; set; } = "Warning";
    public string Clause { get; set; } = string.Empty;
    public string Message { get; set; } = string.Empty;
    public double ActualValue { get; set; }
    public double LimitValue { get; set; }
}

public sealed class StructuralRebarItem
{
    public string Mark { get; set; } = string.Empty;
    public string ShapeCode { get; set; } = "D01";
    public string Dims { get; set; } = string.Empty;
    public double Dia { get; set; }
    public double LengthMm { get; set; }
    public int CountPerMember { get; set; }
    public int MemberCount { get; set; } = 1;
    public double WeightKg { get; set; }
}

public sealed class StructuralCheckResult
{
    public bool Success { get; set; } = true;
    public string Category { get; set; } = string.Empty;
    public string Mark { get; set; } = string.Empty;
    public bool HasErrors { get; set; }
    public List<TcvnCheckIssue> Issues { get; set; } = new();
    public double ConcreteM3 { get; set; }
    public double FormworkM2 { get; set; }
    public double TotalSteelWeightKg { get; set; }
    public double SteelRatioKgM3 { get; set; }
    public List<StructuralRebarItem> Schedule { get; set; } = new();
}

public sealed class BeamSpanInput
{
    public double LengthMm { get; set; } = 6000;
    public string Stirrups { get; set; } = "d8a100/200";
    public string? TopAddLeft { get; set; }
    public string? TopAddRight { get; set; }
    public string? BottomAdd { get; set; }
}

public sealed class BeamCheckInput
{
    public string Mark { get; set; } = "D1";
    public int Count { get; set; } = 1;
    public double WidthMm { get; set; } = 220;
    public double HeightMm { get; set; } = 500;
    public double CoverMm { get; set; } = 25;
    public double SupportWidthMm { get; set; } = 300;
    public double SlabThicknessMm { get; set; } = 120;
    public string TopMain { get; set; } = "2d20";
    public string BottomMain { get; set; } = "2d20";
    public string? SideBars { get; set; }
    public List<BeamSpanInput> Spans { get; set; } = new();
}

public sealed class SlabOpeningInput
{
    public double WidthMm { get; set; }
    public double HeightMm { get; set; }
}

public sealed class SlabPanelInput
{
    public string Mark { get; set; } = "S1";
    public double WidthMm { get; set; } = 4000;
    public double HeightMm { get; set; } = 5000;
    public double ThicknessMm { get; set; } = 120;
    public double BottomSpacingXMm { get; set; } = 150;
    public double BottomSpacingYMm { get; set; } = 150;
    public double TopSpacingXMm { get; set; } = 150;
    public double TopSpacingYMm { get; set; } = 150;
    public double BottomDiaMm { get; set; } = 10;
    public double TopDiaMm { get; set; } = 10;
    public bool IsCantilever { get; set; }
}

public sealed class SlabCheckInput
{
    public string Mark { get; set; } = "S1";
    public int Count { get; set; } = 1;
    public double CoverMm { get; set; } = 20;
    public List<SlabPanelInput> Panels { get; set; } = new();
    public List<SlabOpeningInput> Openings { get; set; } = new();
}

public sealed class ColumnCheckInput
{
    public string Mark { get; set; } = "C1";
    public int Count { get; set; } = 1;
    public double WidthMm { get; set; } = 400;
    public double DepthMm { get; set; } = 400;
    public double HeightMm { get; set; } = 3600;
    public double CoverMm { get; set; } = 30;
    public string MainBars { get; set; } = "8d20";
    public string Stirrups { get; set; } = "d8a150";
}

public sealed class FoundationCheckInput
{
    public string Mark { get; set; } = "M1";
    public int Count { get; set; } = 1;
    public double LengthMm { get; set; } = 2000;
    public double WidthMm { get; set; } = 1800;
    public double HeightMm { get; set; } = 600;
    public double CoverMm { get; set; } = 50;
    public double BottomDiaXMm { get; set; } = 14;
    public double BottomSpacingXMm { get; set; } = 150;
    public double BottomDiaYMm { get; set; } = 14;
    public double BottomSpacingYMm { get; set; } = 150;
    public bool HasTopMesh { get; set; }
    public double TopDiaMm { get; set; } = 12;
    public double TopSpacingMm { get; set; } = 200;
}

/// <summary>
/// Clean-room TCVN 5574:2018 engineering checker &amp; rebar quantity calculator
/// natively emitting zOfit <c>D01..D41</c> bar shape codes.
/// Zero AutoCAD API dependencies so all rules run in headless <c>dotnet test</c> &amp; MCP checks.
/// </summary>
public static partial class StructuralCheckKernel
{
    private static readonly Regex CountDiaRegex = new(@"(?<c>\d+)\s*[dD\u00D8]\s*(?<d>\d+)", RegexOptions.Compiled);
    private static readonly Regex StirrupRegex = new(@"[dD\u00D8]?(?<d>\d+)\s*[@aA]\s*(?<s1>\d+)(?:\s*/\s*(?<s2>\d+))?", RegexOptions.Compiled);

    private static double UnitWeightKgPerM(double diaMm) => Math.Round(0.0061654 * diaMm * diaMm, 4);

    private static (int Count, double Dia) ParseCountDia(string? spec, int defCount, double defDia)
    {
        if (string.IsNullOrWhiteSpace(spec)) return (defCount, defDia);
        var m = CountDiaRegex.Match(spec);
        if (!m.Success) return (defCount, defDia);
        return (
            int.Parse(m.Groups["c"].Value, CultureInfo.InvariantCulture),
            double.Parse(m.Groups["d"].Value, CultureInfo.InvariantCulture)
        );
    }

    private static (double Dia, double S1, double S2) ParseStirrup(string? spec)
    {
        if (string.IsNullOrWhiteSpace(spec)) return (8, 150, 200);
        var m = StirrupRegex.Match(spec);
        if (!m.Success) return (8, 150, 200);
        double d = double.Parse(m.Groups["d"].Value, CultureInfo.InvariantCulture);
        double s1 = double.Parse(m.Groups["s1"].Value, CultureInfo.InvariantCulture);
        double s2 = m.Groups["s2"].Success ? double.Parse(m.Groups["s2"].Value, CultureInfo.InvariantCulture) : s1;
        return (d, Math.Max(50, s1), Math.Max(50, s2));
    }

    public static StructuralCheckResult CheckBeam(BeamCheckInput input)
    {
        var spans = input.Spans.Count > 0 ? input.Spans : new List<BeamSpanInput> { new() };
        double totalSpanMm = spans.Sum(s => s.LengthMm);
        double beamTotalLenMm = totalSpanMm + input.SupportWidthMm;
        double effectiveHeightMm = Math.Max(100, input.HeightMm - input.CoverMm - 20);

        double concM3 = Math.Round((input.WidthMm / 1000.0) * (input.HeightMm / 1000.0) * (totalSpanMm / 1000.0) * input.Count, 3);
        double sideH = Math.Max(0, input.HeightMm - input.SlabThicknessMm);
        double fwM2 = Math.Round(((input.WidthMm + 2.0 * sideH) / 1000.0) * (totalSpanMm / 1000.0) * input.Count, 2);

        var res = new StructuralCheckResult
        {
            Category = "Beam",
            Mark = input.Mark,
            ConcreteM3 = concM3,
            FormworkM2 = fwM2
        };

        // Check stirrup spacing & multi-leg TCVN 5574:2018 rules
        double maxAllowedStir = Math.Min(300.0, Math.Round(0.5 * effectiveHeightMm));
        for (int i = 0; i < spans.Count; i++)
        {
            var (_, s1, s2) = ParseStirrup(spans[i].Stirrups);
            double sMax = Math.Max(s1, s2);
            if (sMax > maxAllowedStir)
            {
                res.Issues.Add(new TcvnCheckIssue
                {
                    Code = "TCVN_STIRRUP_MAX",
                    Severity = "Warning",
                    Clause = "TCVN 5574:2018 §10.3.13",
                    Message = $"Nhịp {i + 1}: bước cốt đai a = {sMax:0} mm vượt giới hạn tối đa {maxAllowedStir:0} mm.",
                    ActualValue = sMax,
                    LimitValue = maxAllowedStir
                });
            }
            if (input.WidthMm >= 400)
            {
                res.Issues.Add(new TcvnCheckIssue
                {
                    Code = "TCVN_STIRRUP_LEGS",
                    Severity = "Info",
                    Clause = "TCVN 5574:2018 Cấu tạo đai",
                    Message = $"Nhịp {i + 1}: bề rộng b = {input.WidthMm:0} mm >= 400 mm nên bố trí cốt đai >= 4 nhánh (kèm C-tie D24).",
                    ActualValue = input.WidthMm,
                    LimitValue = 400
                });
            }
        }

        if (input.CoverMm < 20)
        {
            res.Issues.Add(new TcvnCheckIssue
            {
                Code = "TCVN_COVER_MIN",
                Severity = "Warning",
                Clause = "TCVN 5574:2018 §10.3.1",
                Message = $"Lớp bê tông bảo vệ {input.CoverMm:0} mm nhỏ hơn tối thiểu 20 mm cho dầm.",
                ActualValue = input.CoverMm,
                LimitValue = 20
            });
        }

        int markIdx = 1;
        var topMain = ParseCountDia(input.TopMain, 2, 20);
        double hookTop = Math.Max(15 * topMain.Dia, 200);
        double topLen = Math.Round((beamTotalLenMm - 2 * input.CoverMm) + 2 * hookTop, 0);
        res.Schedule.Add(new StructuralRebarItem
        {
            Mark = (markIdx++).ToString(CultureInfo.InvariantCulture),
            ShapeCode = "D07",
            Dims = $"L={(beamTotalLenMm - 2 * input.CoverMm):0} H1={hookTop:0} H2={hookTop:0}",
            Dia = topMain.Dia,
            LengthMm = topLen,
            CountPerMember = topMain.Count,
            MemberCount = input.Count,
            WeightKg = Math.Round(topMain.Count * input.Count * (topLen / 1000.0) * UnitWeightKgPerM(topMain.Dia), 2)
        });

        var botMain = ParseCountDia(input.BottomMain, 2, 20);
        double hookBot = Math.Max(15 * botMain.Dia, 200);
        double botLen = Math.Round((beamTotalLenMm - 2 * input.CoverMm) + 2 * hookBot, 0);
        res.Schedule.Add(new StructuralRebarItem
        {
            Mark = (markIdx++).ToString(CultureInfo.InvariantCulture),
            ShapeCode = "D07",
            Dims = $"L={(beamTotalLenMm - 2 * input.CoverMm):0} H1={hookBot:0} H2={hookBot:0}",
            Dia = botMain.Dia,
            LengthMm = botLen,
            CountPerMember = botMain.Count,
            MemberCount = input.Count,
            WeightKg = Math.Round(botMain.Count * input.Count * (botLen / 1000.0) * UnitWeightKgPerM(botMain.Dia), 2)
        });

        if (!string.IsNullOrWhiteSpace(input.SideBars))
        {
            var side = ParseCountDia(input.SideBars, 2, 12);
            double sideLen = Math.Round(beamTotalLenMm - 2 * input.CoverMm, 0);
            res.Schedule.Add(new StructuralRebarItem
            {
                Mark = (markIdx++).ToString(CultureInfo.InvariantCulture),
                ShapeCode = "D01",
                Dims = $"L={sideLen:0}",
                Dia = side.Dia,
                LengthMm = sideLen,
                CountPerMember = side.Count,
                MemberCount = input.Count,
                WeightKg = Math.Round(side.Count * input.Count * (sideLen / 1000.0) * UnitWeightKgPerM(side.Dia), 2)
            });
        }

        // Stirrups D39 + C-ties D24 when b >= 350mm
        var firstStir = ParseStirrup(spans[0].Stirrups);
        double stirW = Math.Max(100, input.WidthMm - 2 * input.CoverMm);
        double stirH = Math.Max(150, input.HeightMm - 2 * input.CoverMm);
        double hookStir = Math.Max(10 * firstStir.Dia, 75);
        double stirLen = Math.Round(2 * (stirW + stirH) + 2 * hookStir, 0);
        int stirCount = 0;
        foreach (var sp in spans)
        {
            var (_, s1, s2) = ParseStirrup(sp.Stirrups);
            double supportZoneLen = sp.LengthMm * 0.5;
            double midZoneLen = sp.LengthMm * 0.5;
            stirCount += (int)Math.Ceiling(supportZoneLen / s1) + (int)Math.Ceiling(midZoneLen / s2);
        }

        res.Schedule.Add(new StructuralRebarItem
        {
            Mark = (markIdx++).ToString(CultureInfo.InvariantCulture),
            ShapeCode = "D39",
            Dims = $"A={stirW:0} B={stirH:0} M={hookStir:0}",
            Dia = firstStir.Dia,
            LengthMm = stirLen,
            CountPerMember = stirCount,
            MemberCount = input.Count,
            WeightKg = Math.Round(stirCount * input.Count * (stirLen / 1000.0) * UnitWeightKgPerM(firstStir.Dia), 2)
        });

        if (input.WidthMm >= 400)
        {
            double cTieLen = Math.Round(stirW + 2 * hookStir, 0);
            res.Schedule.Add(new StructuralRebarItem
            {
                Mark = (markIdx++).ToString(CultureInfo.InvariantCulture),
                ShapeCode = "D24",
                Dims = $"L={stirW:0} H={hookStir:0}",
                Dia = firstStir.Dia,
                LengthMm = cTieLen,
                CountPerMember = stirCount,
                MemberCount = input.Count,
                WeightKg = Math.Round(stirCount * input.Count * (cTieLen / 1000.0) * UnitWeightKgPerM(firstStir.Dia), 2)
            });
        }

        res.TotalSteelWeightKg = Math.Round(res.Schedule.Sum(x => x.WeightKg), 2);
        res.SteelRatioKgM3 = concM3 > 0 ? Math.Round(res.TotalSteelWeightKg / concM3, 1) : 0;
        return res;
    }

    public static StructuralCheckResult CheckSlab(SlabCheckInput input)
    {
        var panels = input.Panels.Count > 0 ? input.Panels : new List<SlabPanelInput> { new() { Mark = input.Mark } };
        double openAreaMm2 = input.Openings.Sum(o => Math.Max(0, o.WidthMm * o.HeightMm));
        double grossAreaMm2 = panels.Sum(p => Math.Max(0, p.WidthMm * p.HeightMm));
        double netRatio = grossAreaMm2 > 0 ? Math.Max(0.0, (grossAreaMm2 - openAreaMm2) / grossAreaMm2) : 1.0;

        double concM3 = Math.Round(panels.Sum(p => (p.WidthMm / 1000.0) * (p.HeightMm / 1000.0) * (p.ThicknessMm / 1000.0)) * netRatio * input.Count, 4);
        double fwM2 = Math.Round(panels.Sum(p => (p.WidthMm / 1000.0) * (p.HeightMm / 1000.0)) * netRatio * input.Count, 2);

        var res = new StructuralCheckResult
        {
            Category = "Slab",
            Mark = input.Mark,
            ConcreteM3 = concM3,
            FormworkM2 = fwM2
        };

        int markIdx = 1;
        for (int i = 0; i < panels.Count; i++)
        {
            var p = panels[i];
            double shortSide = Math.Min(p.WidthMm, p.HeightMm);
            double slenderness = p.ThicknessMm > 0 ? shortSide / p.ThicknessMm : 0;
            if (slenderness > 32.0)
            {
                res.Issues.Add(new TcvnCheckIssue
                {
                    Code = "W04",
                    Severity = "Warning",
                    Clause = "TCVN 5574:2018 (Độ võng sơ bộ)",
                    Message = $"Ô sàn {p.Mark}: tỷ số độ mảnh L/h = {shortSide:0}/{p.ThicknessMm:0} = {slenderness:0.0} > 32.",
                    ActualValue = Math.Round(slenderness, 2),
                    LimitValue = 32
                });
            }

            double maxAllowSpacing = Math.Min(200.0, 1.5 * p.ThicknessMm);
            foreach (var (lbl, sp) in new[] { ("Dưới X", p.BottomSpacingXMm), ("Dưới Y", p.BottomSpacingYMm), ("Trên X", p.TopSpacingXMm), ("Trên Y", p.TopSpacingYMm) })
            {
                if (sp > maxAllowSpacing)
                {
                    res.Issues.Add(new TcvnCheckIssue
                    {
                        Code = "W02",
                        Severity = "Warning",
                        Clause = "TCVN 5574:2018 §10.3.8",
                        Message = $"Ô sàn {p.Mark} ({lbl}): bước thép a = {sp:0} mm > giới hạn min(200; 1.5*h) = {maxAllowSpacing:0} mm.",
                        ActualValue = sp,
                        LimitValue = maxAllowSpacing
                    });
                }
            }

            if (i > 0 && Math.Abs(panels[i].ThicknessMm - panels[i - 1].ThicknessMm) > 1.0)
            {
                res.Issues.Add(new TcvnCheckIssue
                {
                    Code = "W14",
                    Severity = "Warning",
                    Clause = "TCVN 5574:2018 (Giật cấp chiều dày sàn)",
                    Message = $"Ô sàn kề cận {panels[i - 1].Mark}/{p.Mark}: lệch chiều dày ({panels[i - 1].ThicknessMm:0} mm vs {p.ThicknessMm:0} mm).",
                    ActualValue = Math.Abs(panels[i].ThicknessMm - panels[i - 1].ThicknessMm),
                    LimitValue = 0
                });
            }

            int nx = (int)Math.Ceiling(p.HeightMm / Math.Max(50, p.BottomSpacingXMm)) + 1;
            int ny = (int)Math.Ceiling(p.WidthMm / Math.Max(50, p.BottomSpacingYMm)) + 1;
            double lenX = Math.Round(p.WidthMm - 2 * input.CoverMm, 0);
            double lenY = Math.Round(p.HeightMm - 2 * input.CoverMm, 0);

            res.Schedule.Add(new StructuralRebarItem
            {
                Mark = (markIdx++).ToString(CultureInfo.InvariantCulture),
                ShapeCode = "D01",
                Dims = $"L={lenX:0}",
                Dia = p.BottomDiaMm,
                LengthMm = lenX,
                CountPerMember = nx * 2,
                MemberCount = input.Count,
                WeightKg = Math.Round(nx * 2 * input.Count * (lenX / 1000.0) * UnitWeightKgPerM(p.BottomDiaMm), 2)
            });

            res.Schedule.Add(new StructuralRebarItem
            {
                Mark = (markIdx++).ToString(CultureInfo.InvariantCulture),
                ShapeCode = "D01",
                Dims = $"L={lenY:0}",
                Dia = p.BottomDiaMm,
                LengthMm = lenY,
                CountPerMember = ny * 2,
                MemberCount = input.Count,
                WeightKg = Math.Round(ny * 2 * input.Count * (lenY / 1000.0) * UnitWeightKgPerM(p.BottomDiaMm), 2)
            });
        }

        res.TotalSteelWeightKg = Math.Round(res.Schedule.Sum(x => x.WeightKg), 2);
        res.SteelRatioKgM3 = concM3 > 0 ? Math.Round(res.TotalSteelWeightKg / concM3, 1) : 0;
        return res;
    }

    public static StructuralCheckResult CheckColumn(ColumnCheckInput input)
    {
        double concM3 = Math.Round((input.WidthMm / 1000.0) * (input.DepthMm / 1000.0) * (input.HeightMm / 1000.0) * input.Count, 3);
        double fwM2 = Math.Round(2.0 * ((input.WidthMm + input.DepthMm) / 1000.0) * (input.HeightMm / 1000.0) * input.Count, 2);

        var res = new StructuralCheckResult
        {
            Category = "Column",
            Mark = input.Mark,
            ConcreteM3 = concM3,
            FormworkM2 = fwM2
        };

        var main = ParseCountDia(input.MainBars, 8, 20);
        double asMm2 = main.Count * Math.PI * main.Dia * main.Dia / 4.0;
        double acMm2 = input.WidthMm * input.DepthMm;
        double muPct = acMm2 > 0 ? (asMm2 / acMm2) * 100.0 : 0;
        if (muPct < 0.4 || muPct > 6.0)
        {
            res.Issues.Add(new TcvnCheckIssue
            {
                Code = muPct < 0.4 ? "TCVN_COL_MU_MIN" : "TCVN_COL_MU_MAX",
                Severity = "Warning",
                Clause = "TCVN 5574:2018 §10.3.3",
                Message = $"Cột {input.Mark}: hàm lượng thép dọc mu = {muPct:0.00}% ngoài khoảng khuyến nghị 0.4%..6.0%.",
                ActualValue = Math.Round(muPct, 2),
                LimitValue = muPct < 0.4 ? 0.4 : 6.0
            });
        }

        double mainLen = Math.Round(input.HeightMm + 30 * main.Dia, 0);
        res.Schedule.Add(new StructuralRebarItem
        {
            Mark = "1",
            ShapeCode = "D06",
            Dims = $"H={input.HeightMm:0} Llap={30 * main.Dia:0}",
            Dia = main.Dia,
            LengthMm = mainLen,
            CountPerMember = main.Count,
            MemberCount = input.Count,
            WeightKg = Math.Round(main.Count * input.Count * (mainLen / 1000.0) * UnitWeightKgPerM(main.Dia), 2)
        });

        var stir = ParseStirrup(input.Stirrups);
        double sw = Math.Max(100, input.WidthMm - 2 * input.CoverMm);
        double sd = Math.Max(100, input.DepthMm - 2 * input.CoverMm);
        double sLen = Math.Round(2 * (sw + sd) + 2 * Math.Max(10 * stir.Dia, 75), 0);
        int sCount = (int)Math.Ceiling(input.HeightMm / stir.S1) + 1;
        res.Schedule.Add(new StructuralRebarItem
        {
            Mark = "2",
            ShapeCode = "D39",
            Dims = $"A={sw:0} B={sd:0}",
            Dia = stir.Dia,
            LengthMm = sLen,
            CountPerMember = sCount,
            MemberCount = input.Count,
            WeightKg = Math.Round(sCount * input.Count * (sLen / 1000.0) * UnitWeightKgPerM(stir.Dia), 2)
        });

        res.TotalSteelWeightKg = Math.Round(res.Schedule.Sum(x => x.WeightKg), 2);
        res.SteelRatioKgM3 = concM3 > 0 ? Math.Round(res.TotalSteelWeightKg / concM3, 1) : 0;
        return res;
    }

    public static StructuralCheckResult CheckFoundation(FoundationCheckInput input)
    {
        double concM3 = Math.Round((input.LengthMm / 1000.0) * (input.WidthMm / 1000.0) * (input.HeightMm / 1000.0) * input.Count, 3);
        double fwM2 = Math.Round(2.0 * ((input.LengthMm + input.WidthMm) / 1000.0) * (input.HeightMm / 1000.0) * input.Count, 2);

        var res = new StructuralCheckResult
        {
            Category = "Foundation",
            Mark = input.Mark,
            ConcreteM3 = concM3,
            FormworkM2 = fwM2
        };

        if (input.CoverMm < 40)
        {
            res.Issues.Add(new TcvnCheckIssue
            {
                Code = "TCVN_FTG_COVER",
                Severity = "Warning",
                Clause = "TCVN 5574:2018 §10.3.1",
                Message = $"Móng {input.Mark}: lớp bảo vệ {input.CoverMm:0} mm nhỏ hơn tối thiểu 40 mm khi có BT lót.",
                ActualValue = input.CoverMm,
                LimitValue = 40
            });
        }

        double hookH = Math.Max(100, input.HeightMm - 2 * input.CoverMm);
        double lenX = Math.Round(input.LengthMm - 2 * input.CoverMm + 2 * hookH, 0);
        int cntX = (int)Math.Ceiling(input.WidthMm / Math.Max(50, input.BottomSpacingXMm)) + 1;
        res.Schedule.Add(new StructuralRebarItem
        {
            Mark = "1",
            ShapeCode = "D07",
            Dims = $"L={(input.LengthMm - 2 * input.CoverMm):0} H={hookH:0}",
            Dia = input.BottomDiaXMm,
            LengthMm = lenX,
            CountPerMember = cntX,
            MemberCount = input.Count,
            WeightKg = Math.Round(cntX * input.Count * (lenX / 1000.0) * UnitWeightKgPerM(input.BottomDiaXMm), 2)
        });

        double lenY = Math.Round(input.WidthMm - 2 * input.CoverMm + 2 * hookH, 0);
        int cntY = (int)Math.Ceiling(input.LengthMm / Math.Max(50, input.BottomSpacingYMm)) + 1;
        res.Schedule.Add(new StructuralRebarItem
        {
            Mark = "2",
            ShapeCode = "D07",
            Dims = $"L={(input.WidthMm - 2 * input.CoverMm):0} H={hookH:0}",
            Dia = input.BottomDiaYMm,
            LengthMm = lenY,
            CountPerMember = cntY,
            MemberCount = input.Count,
            WeightKg = Math.Round(cntY * input.Count * (lenY / 1000.0) * UnitWeightKgPerM(input.BottomDiaYMm), 2)
        });

        res.TotalSteelWeightKg = Math.Round(res.Schedule.Sum(x => x.WeightKg), 2);
        res.SteelRatioKgM3 = concM3 > 0 ? Math.Round(res.TotalSteelWeightKg / concM3, 1) : 0;
        return res;
    }
}
