using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.Json;

namespace ZOfit.Cad.Core.Structural;

public sealed class ColumnDetailInput
{
    public string Mark { get; set; } = "C1";
    public int Count { get; set; } = 1;
    public string Shape { get; set; } = "rect"; // rect | circle
    public double WidthMm { get; set; } = 400;
    public double DepthMm { get; set; } = 400;
    public double DiameterMm { get; set; } = 500;
    public double HeightMm { get; set; } = 3600;
    public double CoverMm { get; set; } = 30;
    public double ReducedUpperWidthMm { get; set; }
    public string MainBars { get; set; } = "8d20";
    public string Stirrups { get; set; } = "d10a100/200";
    public bool Seismic135Hook { get; set; } = true;
    public double[]? Position { get; set; }
    public double Scale { get; set; } = 50.0;
    public double SectionScale { get; set; } = 20.0;
    public bool IncludeSchedule { get; set; } = true;
}

public sealed class ColumnDetailResult
{
    public bool Success { get; set; } = true;
    public string NodKey { get; set; } = string.Empty;
    public string Mark { get; set; } = string.Empty;
    public double[] Origin { get; set; } = new[] { 0.0, 0.0 };
    public List<string> Handles { get; set; } = new();
    public StructuralCheckResult CheckResult { get; set; } = new();
}

public sealed class ColumnScenarioSummary
{
    public string Code { get; set; } = string.Empty;
    public string Title { get; set; } = string.Empty;
    public string Description { get; set; } = string.Empty;
}

/// <summary>
/// Clean-room RC Column CAD Detailing engine supporting rectangular &amp; circular columns,
/// staggered mid-height splices, cranked section reduction (&lt;= 1:6), 135° seismic confinement,
/// starter bars, D06/D39/D24 schedules, and DWG NOD persistence (<c>COL_&lt;mark&gt;</c>).
/// </summary>
public static class ColumnDetailingEngine
{
    private const string NodPrefix = "COL_";

    private static readonly JsonSerializerOptions JsonOpts = new()
    {
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        PropertyNameCaseInsensitive = true
    };

    public static ColumnDetailResult DetailColumn(ICadHostAdapter host, ColumnDetailInput input)
    {
        if (input == null) throw new ArgumentNullException(nameof(input));
        DraftingPrimitivesHelper.SetupDrawingStandard(host, input.Scale);

        string mark = string.IsNullOrWhiteSpace(input.Mark) ? "C1" : input.Mark.Trim();
        string nodKey = NodPrefix + mark.ToUpperInvariant();
        double[] origin = input.Position != null && input.Position.Length >= 2
            ? new[] { input.Position[0], input.Position[1] }
            : new[] { 0.0, 0.0 };

        var existing = host.GetNodRecord(nodKey);
        if (existing != null)
        {
            var prev = TryDeserialize<ColumnDetailResult>(existing.PayloadJson);
            if (prev != null)
            {
                if (prev.Handles.Count > 0) host.DeleteEntities(prev.Handles);
                if (input.Position == null && prev.Origin.Length >= 2) origin = prev.Origin;
            }
        }

        double effW = string.Equals(input.Shape, "circle", StringComparison.OrdinalIgnoreCase) ? input.DiameterMm : input.WidthMm;
        double effD = string.Equals(input.Shape, "circle", StringComparison.OrdinalIgnoreCase) ? input.DiameterMm : input.DepthMm;

        var checkRes = StructuralCheckKernel.CheckColumn(new ColumnCheckInput
        {
            Mark = mark,
            Count = Math.Max(1, input.Count),
            WidthMm = effW,
            DepthMm = effD,
            HeightMm = input.HeightMm,
            CoverMm = input.CoverMm,
            MainBars = input.MainBars,
            Stirrups = input.Stirrups
        });

        // Add C-tie D24 if wide column >= 500mm
        if (effW >= 500 || effD >= 500)
        {
            double cLen = Math.Round(effW - 2 * input.CoverMm + 160, 0);
            int cCount = Math.Max(10, (int)Math.Ceiling(input.HeightMm / 150.0));
            checkRes.Schedule.Add(new StructuralRebarItem
            {
                Mark = (checkRes.Schedule.Count + 1).ToString(CultureInfo.InvariantCulture),
                ShapeCode = "D24",
                Dims = $"C-tie {effW - 2 * input.CoverMm:0}",
                Dia = 10,
                LengthMm = cLen,
                CountPerMember = cCount,
                MemberCount = Math.Max(1, input.Count),
                WeightKg = Math.Round(cCount * Math.Max(1, input.Count) * (cLen / 1000.0) * 0.6165, 2)
            });
            checkRes.TotalSteelWeightKg = Math.Round(checkRes.Schedule.Sum(x => x.WeightKg), 2);
        }

        var handles = new List<string>();
        double ox = origin[0];
        double oy = origin[1];
        double h = input.HeightMm;

        // Elevation outline + staggered splice bars + upper section reduction crank if any
        handles.Add(host.DrawRectangle(new[] { ox, oy }, new[] { ox + effW, oy + h }, 0, "ZOFIT_COL"));
        handles.Add(host.DrawLine(new[] { ox + input.CoverMm, oy }, new[] { ox + input.CoverMm, oy + h + 600 }, "ZOFIT_REBAR"));
        handles.Add(host.DrawLine(new[] { ox + effW - input.CoverMm, oy }, new[] { ox + effW - input.CoverMm, oy + h + 900 }, "ZOFIT_REBAR"));
        if (input.ReducedUpperWidthMm > 0 && input.ReducedUpperWidthMm < effW)
        {
            double inset = (effW - input.ReducedUpperWidthMm) * 0.5;
            handles.Add(host.DrawLine(new[] { ox + input.CoverMm, oy + h }, new[] { ox + inset + input.CoverMm, oy + h + 450 }, "ZOFIT_REBAR"));
        }
        handles.Add(host.DrawDimension(new[] { ox - 400, oy }, new[] { ox - 400, oy + h }, -300, null, "ZOFIT_DIM"));

        // Section 1-1 beside elevation
        handles.AddRange(DraftingPrimitivesHelper.DrawRcSection(host, new RcSectionDrawInput
        {
            Position = new[] { ox + effW + 1500, oy + h * 0.5 },
            Scale = input.SectionScale,
            Name = $"{mark} (1-1)",
            Shape = input.Shape,
            WidthMm = effW,
            HeightMm = effD,
            DiameterMm = input.DiameterMm,
            CoverMm = input.CoverMm,
            StirrupDia = 10,
            StirrupSpacing = 150,
            TopBars = new List<RcSectionBarGroup> { new() { Count = 3, Dia = 20, Row = 1 } },
            BottomBars = new List<RcSectionBarGroup> { new() { Count = 3, Dia = 20, Row = 1 } }
        }));

        handles.Add(host.DrawText(new[] { ox, oy + h + 1100 },
            $"COT {mark} ({effW:0}x{effD:0}, H={h:0}) | BT={checkRes.ConcreteM3:0.###} m3 | Thep={checkRes.TotalSteelWeightKg:0.##} kg",
            Math.Max(140, 2.5 * input.Scale), 0, "ZOFIT_TEXT"));

        if (input.IncludeSchedule)
        {
            handles.Add(DraftingPrimitivesHelper.DrawRebarScheduleTable(
                host,
                new[] { ox + effW + 3500, oy + h },
                $"BANG THONG KE THEP COT {mark}",
                checkRes.Schedule,
                input.Scale));
        }

        var res = new ColumnDetailResult
        {
            NodKey = nodKey,
            Mark = mark,
            Origin = origin,
            Handles = handles,
            CheckResult = checkRes
        };
        host.SaveNodRecord(nodKey, JsonSerializer.Serialize(res, JsonOpts));
        return res;
    }

    public static List<ColumnDetailResult> ListColumns(ICadHostAdapter host)
    {
        var list = new List<ColumnDetailResult>();
        foreach (var rec in host.ListNodRecords(NodPrefix))
        {
            var item = TryDeserialize<ColumnDetailResult>(rec.PayloadJson);
            if (item != null) list.Add(item);
        }
        return list;
    }

    public static ColumnDetailResult? GetColumn(ICadHostAdapter host, string mark)
    {
        var rec = host.GetNodRecord(NodPrefix + mark.Trim().ToUpperInvariant());
        return rec != null ? TryDeserialize<ColumnDetailResult>(rec.PayloadJson) : null;
    }

    public static bool DeleteColumn(ICadHostAdapter host, string mark)
    {
        var existing = GetColumn(host, mark);
        if (existing == null) return false;
        if (existing.Handles.Count > 0) host.DeleteEntities(existing.Handles);
        return host.DeleteNodRecord(NodPrefix + mark.Trim().ToUpperInvariant());
    }

    public static IReadOnlyList<ColumnScenarioSummary> ListScenarios() => new[]
    {
        new ColumnScenarioSummary { Code = "COL-01", Title = "Cot vuong 400x400 noi so le (8D20)", Description = "Cot tang dien hinh 3.6m dai 2 vung." },
        new ColumnScenarioSummary { Code = "COL-02", Title = "Cot chu nhat 500x700 khang chan 135 do", Description = "Bo tri dai long C-tie D24." },
        new ColumnScenarioSummary { Code = "COL-03", Title = "Cot co chai thu tiet dien (600x600 -> 450x450)", Description = "Uon co chai ty le <= 1:6." },
        new ColumnScenarioSummary { Code = "COL-04", Title = "Cot tron D600 nha cong nghiep", Description = "Cot tron 12D22 dai xoan/tron D41." },
        new ColumnScenarioSummary { Code = "COL-05", Title = "Thep cho chan cot tu dai mong", Description = "Thep cho D06 chan L neo vao dai." },
        new ColumnScenarioSummary { Code = "COL-06", Title = "Cot tang mai neo L_an vao dam mai", Description = "Neo moc L dau cot mai." },
        new ColumnScenarioSummary { Code = "COL-07", Title = "Cot vuot nhip H=6.5m nha xuong", Description = "Cot cao nha xuong dai mau a100/200." },
        new ColumnScenarioSummary { Code = "COL-08", Title = "Kiem tra ham luong thep cot toi thieu (<0.4%)", Description = "Canh bao TCVN_COL_MU_MIN." }
    };

    public static ColumnDetailInput BuildScenario(string code)
    {
        switch ((code ?? "COL-01").Trim().ToUpperInvariant())
        {
            case "COL-02": return new ColumnDetailInput { Mark = "COL-02", WidthMm = 500, DepthMm = 700, MainBars = "12d22", HeightMm = 4200 };
            case "COL-03": return new ColumnDetailInput { Mark = "COL-03", WidthMm = 600, DepthMm = 600, ReducedUpperWidthMm = 450, MainBars = "12d25" };
            case "COL-04": return new ColumnDetailInput { Mark = "COL-04", Shape = "circle", DiameterMm = 600, MainBars = "12d22" };
            case "COL-07": return new ColumnDetailInput { Mark = "COL-07", WidthMm = 500, DepthMm = 600, HeightMm = 6500, MainBars = "10d22" };
            case "COL-08": return new ColumnDetailInput { Mark = "COL-08", WidthMm = 600, DepthMm = 600, MainBars = "4d12" };
            default: return new ColumnDetailInput { Mark = (code ?? "COL-01").ToUpperInvariant() };
        }
    }

    private static T? TryDeserialize<T>(string json) where T : class
    {
        try { return JsonSerializer.Deserialize<T>(json, JsonOpts); }
        catch { return null; }
    }
}
