using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.Json;

namespace ZOfit.Cad.Core.Structural;

public sealed class BeamWebOpeningInput
{
    public int SpanIndex { get; set; } = 1;
    public double OffsetFromLeftMm { get; set; } = 2500.0;
    public double WidthMm { get; set; } = 300.0;
    public double HeightMm { get; set; } = 200.0;
    public bool IsRound { get; set; }
}

public sealed class BeamSecondaryHitInput
{
    public int SpanIndex { get; set; } = 1;
    public double OffsetFromLeftMm { get; set; } = 4200.0;
    public double SecondaryWidthMm { get; set; } = 220.0;
    public double SecondaryHeightMm { get; set; } = 450.0;
}

public sealed class BeamDetailInput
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
    public double CantileverLeftMm { get; set; }
    public double CantileverRightMm { get; set; }
    public double StepDownMm { get; set; }
    public List<BeamWebOpeningInput> WebOpenings { get; set; } = new();
    public List<BeamSecondaryHitInput> SecondaryBeams { get; set; } = new();
    public double[]? Position { get; set; }
    public double ElevationScale { get; set; } = 50.0;
    public double SectionScale { get; set; } = 20.0;
    public bool UseShopStockSplit { get; set; }
    public double StockLengthMm { get; set; } = 11700.0;
    public bool IncludeSchedule { get; set; } = true;
}

public sealed class BeamDetailResult
{
    public bool Success { get; set; } = true;
    public string NodKey { get; set; } = string.Empty;
    public string Mark { get; set; } = string.Empty;
    public double[] Origin { get; set; } = new[] { 0.0, 0.0 };
    public List<string> Handles { get; set; } = new();
    public StructuralCheckResult CheckResult { get; set; } = new();
    public ShopCut1DResult? ShopCut { get; set; }
}

public sealed class BeamScenarioSummary
{
    public string Id { get; set; } = string.Empty;
    public string Title { get; set; } = string.Empty;
    public string Description { get; set; } = string.Empty;
    public List<string> Marks { get; set; } = new();
}

/// <summary>
/// Clean-room RC Beam CAD Detailing engine emitting D01..D41 schedules, 3-zone cross-sections,
/// hanger/cantilever/MEP-opening details, 11.7m ShopCut, and in-place DWG NOD redraw (<c>BEAM_&lt;mark&gt;</c>).
/// </summary>
public static class BeamDetailingEngine
{
    private const string NodPrefix = "BEAM_";

    private static readonly JsonSerializerOptions JsonOpts = new()
    {
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        PropertyNameCaseInsensitive = true
    };

    public static BeamDetailResult DetailBeam(ICadHostAdapter host, BeamDetailInput input)
    {
        if (input == null) throw new ArgumentNullException(nameof(input));
        DraftingPrimitivesHelper.SetupDrawingStandard(host, input.ElevationScale);

        string mark = string.IsNullOrWhiteSpace(input.Mark) ? "D1" : input.Mark.Trim();
        string nodKey = NodPrefix + mark.ToUpperInvariant();

        // In-place redraw: preserve original placement if existing BEAM_<mark> exists
        double[] origin = input.Position != null && input.Position.Length >= 2
            ? new[] { input.Position[0], input.Position[1] }
            : new[] { 0.0, 0.0 };

        var existingNod = host.GetNodRecord(nodKey);
        if (existingNod != null)
        {
            var prev = TryDeserialize<BeamDetailResult>(existingNod.PayloadJson);
            if (prev != null)
            {
                if (prev.Handles.Count > 0) host.DeleteEntities(prev.Handles);
                if (input.Position == null && prev.Origin.Length >= 2)
                    origin = prev.Origin;
            }
        }

        var checkReq = new BeamCheckInput
        {
            Mark = mark,
            Count = Math.Max(1, input.Count),
            WidthMm = input.WidthMm,
            HeightMm = input.HeightMm,
            CoverMm = input.CoverMm,
            SupportWidthMm = input.SupportWidthMm,
            SlabThicknessMm = input.SlabThicknessMm,
            TopMain = input.TopMain,
            BottomMain = input.BottomMain,
            SideBars = input.SideBars,
            Spans = input.Spans.Count > 0 ? input.Spans : new List<BeamSpanInput> { new() }
        };
        var checkRes = StructuralCheckKernel.CheckBeam(checkReq);

        // Add extra hanger / opening rebar items if modeled
        if (input.SecondaryBeams.Count > 0)
        {
            checkRes.Schedule.Add(new StructuralRebarItem
            {
                Mark = (checkRes.Schedule.Count + 1).ToString(CultureInfo.InvariantCulture),
                ShapeCode = "D39",
                Dims = "Dai treo dam phu (6 dai/vi tri)",
                Dia = 10,
                LengthMm = Math.Round(2 * (input.WidthMm + input.HeightMm - 4 * input.CoverMm) + 150, 0),
                CountPerMember = input.SecondaryBeams.Count * 6,
                MemberCount = checkReq.Count,
                WeightKg = Math.Round(input.SecondaryBeams.Count * 6 * checkReq.Count * ((2 * (input.WidthMm + input.HeightMm) / 1000.0)) * 0.6165, 2)
            });
            checkRes.TotalSteelWeightKg = Math.Round(checkRes.Schedule.Sum(x => x.WeightKg), 2);
        }

        if (input.WebOpenings.Count > 0)
        {
            checkRes.Schedule.Add(new StructuralRebarItem
            {
                Mark = (checkRes.Schedule.Count + 1).ToString(CultureInfo.InvariantCulture),
                ShapeCode = "D01",
                Dims = "Gia cuong lo mo MEP (thang + xien 45)",
                Dia = 14,
                LengthMm = 1400,
                CountPerMember = input.WebOpenings.Count * 8,
                MemberCount = checkReq.Count,
                WeightKg = Math.Round(input.WebOpenings.Count * 8 * checkReq.Count * 1.4 * 1.208, 2)
            });
            checkRes.TotalSteelWeightKg = Math.Round(checkRes.Schedule.Sum(x => x.WeightKg), 2);
        }

        ShopCut1DResult? shopCut = input.UseShopStockSplit
            ? ShopCut1DEngine.Optimize(new ShopCut1DInput
            {
                ElementMark = mark,
                StockLengthMm = input.StockLengthMm,
                Items = checkRes.Schedule
            })
            : null;

        // Draw elevation & 3-zone sections onto CAD
        var handles = new List<string>();
        double ox = origin[0];
        double oy = origin[1];
        double curX = ox + input.CantileverLeftMm;
        double beamBottomY = oy - input.HeightMm;

        if (input.CantileverLeftMm > 0)
        {
            handles.Add(host.DrawRectangle(new[] { ox, oy - input.HeightMm * 0.85 }, new[] { curX, oy }, 0, "ZOFIT_CONC"));
            handles.Add(host.DrawLine(new[] { ox + input.CoverMm, oy - input.CoverMm }, new[] { curX + input.SupportWidthMm, oy - input.CoverMm }, "ZOFIT_REBAR"));
        }

        for (int i = 0; i < checkReq.Spans.Count; i++)
        {
            var sp = checkReq.Spans[i];
            double dropY = (i > 0 && input.StepDownMm > 0) ? input.StepDownMm : 0;
            // Support column stub
            handles.Add(host.DrawRectangle(new[] { curX, oy - input.HeightMm - 600 }, new[] { curX + input.SupportWidthMm, oy + 400 }, 0, "ZOFIT_COL"));
            double spanStart = curX + input.SupportWidthMm;
            double spanEnd = curX + sp.LengthMm;
            handles.Add(host.DrawRectangle(new[] { curX, oy - input.HeightMm - dropY }, new[] { spanEnd, oy - dropY }, 0, "ZOFIT_CONC"));
            // Top & Bottom rebar lines
            handles.Add(host.DrawLine(new[] { spanStart, oy - dropY - input.CoverMm }, new[] { spanEnd, oy - dropY - input.CoverMm }, "ZOFIT_REBAR"));
            handles.Add(host.DrawLine(new[] { spanStart, oy - dropY - input.HeightMm + input.CoverMm }, new[] { spanEnd, oy - dropY - input.HeightMm + input.CoverMm }, "ZOFIT_REBAR"));
            // Dimension
            handles.Add(host.DrawDimension(new[] { curX, oy - input.HeightMm - 800 }, new[] { spanEnd, oy - input.HeightMm - 800 }, -300, null, "ZOFIT_DIM"));
            curX = spanEnd;
        }
        // End support
        handles.Add(host.DrawRectangle(new[] { curX, oy - input.HeightMm - 600 }, new[] { curX + input.SupportWidthMm, oy + 400 }, 0, "ZOFIT_COL"));

        if (input.CantileverRightMm > 0)
        {
            double cStart = curX + input.SupportWidthMm;
            handles.Add(host.DrawRectangle(new[] { cStart, oy - input.HeightMm * 0.85 }, new[] { cStart + input.CantileverRightMm, oy }, 0, "ZOFIT_CONC"));
        }

        // Draw MEP web openings
        foreach (var op in input.WebOpenings)
        {
            double opX = ox + input.CantileverLeftMm + op.OffsetFromLeftMm;
            double opY = oy - input.HeightMm * 0.5;
            if (op.IsRound)
                handles.Add(host.DrawCircle(new[] { opX, opY }, op.WidthMm * 0.5, "ZOFIT_OPEN"));
            else
                handles.Add(host.DrawRectangle(new[] { opX - op.WidthMm * 0.5, opY - op.HeightMm * 0.5 }, new[] { opX + op.WidthMm * 0.5, opY + op.HeightMm * 0.5 }, 0, "ZOFIT_OPEN"));
        }

        // Draw 3-zone RC cross-sections (1-1 Support, 2-2 Midspan, 3-3 Support)
        double secBaseY = beamBottomY - Math.Max(1500.0, input.HeightMm * 2.2);
        string[] secNames = { "1-1 (GOI TRAI)", "2-2 (GIUA NHIP)", "3-3 (GOI PHAI)" };
        for (int s = 0; s < 3; s++)
        {
            handles.AddRange(DraftingPrimitivesHelper.DrawRcSection(host, new RcSectionDrawInput
            {
                Position = new[] { ox + 800 + s * Math.Max(1400.0, input.WidthMm * 3.5), secBaseY },
                Scale = input.SectionScale,
                Name = secNames[s],
                WidthMm = input.WidthMm,
                HeightMm = input.HeightMm,
                CoverMm = input.CoverMm,
                TopBars = new List<RcSectionBarGroup> { new() { Count = 3, Dia = 20, Row = 1 } },
                BottomBars = new List<RcSectionBarGroup> { new() { Count = 3, Dia = 20, Row = 1 } }
            }));
        }

        handles.Add(host.DrawText(new[] { ox, oy + 700 },
            $"DAM {mark} ({input.WidthMm:0}x{input.HeightMm:0}) | BT={checkRes.ConcreteM3:0.###} m3 | Thep={checkRes.TotalSteelWeightKg:0.##} kg ({checkRes.SteelRatioKgM3:0.#} kg/m3)",
            Math.Max(160, 3.0 * input.ElevationScale), 0, "ZOFIT_TEXT"));

        if (input.IncludeSchedule)
        {
            handles.Add(DraftingPrimitivesHelper.DrawRebarScheduleTable(
                host,
                new[] { curX + input.SupportWidthMm + 1500, oy },
                $"BANG THONG KE THEP DAM {mark}",
                checkRes.Schedule,
                input.ElevationScale));
        }

        if (shopCut != null)
        {
            handles.Add(ShopCut1DEngine.DrawCuttingSchedule(
                host,
                new[] { curX + input.SupportWidthMm + 1500, oy - 3500 },
                shopCut,
                input.ElevationScale));
        }

        var result = new BeamDetailResult
        {
            NodKey = nodKey,
            Mark = mark,
            Origin = origin,
            Handles = handles,
            CheckResult = checkRes,
            ShopCut = shopCut
        };

        host.SaveNodRecord(nodKey, JsonSerializer.Serialize(result, JsonOpts));
        return result;
    }

    public static List<BeamDetailResult> ListBeams(ICadHostAdapter host)
    {
        var list = new List<BeamDetailResult>();
        foreach (var rec in host.ListNodRecords(NodPrefix))
        {
            var item = TryDeserialize<BeamDetailResult>(rec.PayloadJson);
            if (item != null) list.Add(item);
        }
        return list;
    }

    public static BeamDetailResult? GetBeam(ICadHostAdapter host, string mark)
    {
        var rec = host.GetNodRecord(NodPrefix + mark.Trim().ToUpperInvariant());
        return rec != null ? TryDeserialize<BeamDetailResult>(rec.PayloadJson) : null;
    }

    public static bool DeleteBeam(ICadHostAdapter host, string mark)
    {
        var existing = GetBeam(host, mark);
        if (existing == null) return false;
        if (existing.Handles.Count > 0) host.DeleteEntities(existing.Handles);
        return host.DeleteNodRecord(NodPrefix + mark.Trim().ToUpperInvariant());
    }

    private static T? TryDeserialize<T>(string json) where T : class
    {
        try { return JsonSerializer.Deserialize<T>(json, JsonOpts); }
        catch { return null; }
    }
}

/// <summary>
/// Clean-room 10 Golden Beam Scenarios (SC01..SC10) covering continuous spans, cantilevers,
/// step-downs, MEP web openings, hanger stirrups, and multi-leg stirrups.
/// </summary>
public static class BeamScenarioCatalog
{
    public static IReadOnlyList<BeamScenarioSummary> ListScenarios() => new[]
    {
        S("SC01", "SC01 – Dam chinh 2 nhip deu D1 (220x500)", "Dam lien tuc 2 nhip 6.0m tieu chuan.", "D1"),
        S("SC02", "SC02 – Dam 4 nhip dai 26.4m D2 (300x650)", "Thep chu 2 lop chay suot + ShopCut 11.7m.", "D2"),
        S("SC03", "SC03 – Dam cong xon 2 dau D3 (300x600)", "Cong xon trai 1.5m va phai 1.8m.", "D3"),
        S("SC04", "SC04 – Dam giat cap WC (-50mm/-200mm) D4", "Giat cap cao do giua nhip.", "D4"),
        S("SC05", "SC05 – Dam chinh D5 (350x750) do 2 dam phu", "Dai treo day + vai bo 45 do.", "D5"),
        S("SC06", "SC06 – Dam khung nang bien DK1 (500x900)", "Dai long 4-6 nhanh + thep gia.", "DK1"),
        S("SC07", "SC07 – Dam co lo mo MEP xuyen bung D7", "Lo tron D200 va lo chu nhat 400x200.", "D7"),
        S("SC08", "SC08 – Toan bo Tang 2 dien hinh (D2-1..D2-5)", "Gop dam tang dien hinh.", "D2-1"),
        S("SC09", "SC09 – Cot dai 2/3/4/6 nhanh & Dai C D9", "Kiem thu day du ma dai D39/D24.", "D9"),
        S("SC10", "SC10 – Du cac goc Hook neo & Tag 2 chu so", "Neo 0/90/135/180 do & U-cap.", "D10A")
    };

    private static BeamScenarioSummary S(string id, string title, string desc, string mark)
        => new() { Id = id, Title = title, Description = desc, Marks = new List<string> { mark } };

    public static BeamDetailInput BuildScenario(string code)
    {
        switch ((code ?? "SC01").Trim().ToUpperInvariant())
        {
            case "SC02":
                return new BeamDetailInput
                {
                    Mark = "D2", WidthMm = 300, HeightMm = 650, TopMain = "4d22", BottomMain = "4d22",
                    SideBars = "2d12", UseShopStockSplit = true,
                    Spans = new List<BeamSpanInput> { new() { LengthMm = 6600 }, new() { LengthMm = 6600 }, new() { LengthMm = 6600 }, new() { LengthMm = 6600 } }
                };
            case "SC03":
                return new BeamDetailInput
                {
                    Mark = "D3", WidthMm = 300, HeightMm = 600, CantileverLeftMm = 1500, CantileverRightMm = 1800,
                    Spans = new List<BeamSpanInput> { new() { LengthMm = 6000 } }
                };
            case "SC04":
                return new BeamDetailInput
                {
                    Mark = "D4", WidthMm = 250, HeightMm = 550, StepDownMm = 200,
                    Spans = new List<BeamSpanInput> { new() { LengthMm = 5000 }, new() { LengthMm = 4500 } }
                };
            case "SC05":
                return new BeamDetailInput
                {
                    Mark = "D5", WidthMm = 350, HeightMm = 750, SideBars = "2d14",
                    Spans = new List<BeamSpanInput> { new() { LengthMm = 8400 } },
                    SecondaryBeams = new List<BeamSecondaryHitInput> { new() { OffsetFromLeftMm = 2800 }, new() { OffsetFromLeftMm = 5600 } }
                };
            case "SC06":
                return new BeamDetailInput
                {
                    Mark = "DK1", WidthMm = 500, HeightMm = 900, TopMain = "6d25", BottomMain = "6d25", SideBars = "4d14",
                    Spans = new List<BeamSpanInput> { new() { LengthMm = 7200, Stirrups = "d10a100/200" }, new() { LengthMm = 7200, Stirrups = "d10a100/200" } }
                };
            case "SC07":
                return new BeamDetailInput
                {
                    Mark = "D7", WidthMm = 300, HeightMm = 700, SideBars = "2d12",
                    Spans = new List<BeamSpanInput> { new() { LengthMm = 6000 }, new() { LengthMm = 6000 } },
                    WebOpenings = new List<BeamWebOpeningInput>
                    {
                        new() { SpanIndex = 1, OffsetFromLeftMm = 2200, WidthMm = 200, HeightMm = 200, IsRound = true },
                        new() { SpanIndex = 2, OffsetFromLeftMm = 3000, WidthMm = 400, HeightMm = 200, IsRound = false }
                    }
                };
            case "SC08":
                return new BeamDetailInput
                {
                    Mark = "D2-1", Count = 3, WidthMm = 250, HeightMm = 550,
                    Spans = new List<BeamSpanInput> { new() { LengthMm = 5500 }, new() { LengthMm = 5500 } }
                };
            case "SC09":
                return new BeamDetailInput
                {
                    Mark = "D9", WidthMm = 450, HeightMm = 750,
                    Spans = new List<BeamSpanInput> { new() { LengthMm = 6800, Stirrups = "d10a100/150" } }
                };
            case "SC10":
                return new BeamDetailInput
                {
                    Mark = "D10A", WidthMm = 400, HeightMm = 700, TopMain = "10d20", BottomMain = "10d20",
                    Spans = new List<BeamSpanInput> { new() { LengthMm = 7000 } }
                };
            default: // SC01
                return new BeamDetailInput
                {
                    Mark = "D1", WidthMm = 220, HeightMm = 500,
                    Spans = new List<BeamSpanInput> { new() { LengthMm = 6000 }, new() { LengthMm = 6000 } }
                };
        }
    }
}
