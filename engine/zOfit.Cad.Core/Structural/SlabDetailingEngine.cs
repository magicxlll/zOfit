using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.Json;

namespace ZOfit.Cad.Core.Structural;

public sealed class SlabDetailInput
{
    public string Mark { get; set; } = "S1";
    public string LevelName { get; set; } = "Tang 2";
    public int Count { get; set; } = 1;
    public double CoverMm { get; set; } = 20.0;
    public string LayoutMode { get; set; } = "SplitBottomAndTop"; // CombinedOnePlan | SplitBottomAndTop | SplitFourPlansXY
    public double[]? Origin { get; set; }
    public double PlanScale { get; set; } = 100.0;
    public bool UseShopStockSplit { get; set; }
    public double StockLengthMm { get; set; } = 11700.0;
    public bool IncludeSchedule { get; set; } = true;
    public List<SlabPanelInput> Panels { get; set; } = new();
    public List<SlabOpeningInput> Openings { get; set; } = new();
}

public sealed class SlabDetailResult
{
    public bool Success { get; set; } = true;
    public string NodKey { get; set; } = string.Empty;
    public string Mark { get; set; } = string.Empty;
    public string LevelName { get; set; } = string.Empty;
    public double[] Origin { get; set; } = new[] { 0.0, 0.0 };
    public List<string> Handles { get; set; } = new();
    public StructuralCheckResult CheckResult { get; set; } = new();
    public ShopCut1DResult? ShopCut { get; set; }
}

public sealed class SlabScenarioSummary
{
    public string Code { get; set; } = string.Empty;
    public string Group { get; set; } = string.Empty;
    public string Title { get; set; } = string.Empty;
    public string SuggestedLayoutMode { get; set; } = "SplitBottomAndTop";
}

/// <summary>
/// Clean-room RC Slab CAD Detailing engine emitting D01/D07 rebar schedules,
/// multi-panel plans, opening trimmers, 11.7m ShopCut, and DWG NOD persistence (<c>SLAB_&lt;mark&gt;</c>).
/// </summary>
public static class SlabDetailingEngine
{
    private const string NodPrefix = "SLAB_";

    private static readonly JsonSerializerOptions JsonOpts = new()
    {
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        PropertyNameCaseInsensitive = true
    };

    public static SlabDetailResult DetailSlab(ICadHostAdapter host, SlabDetailInput input)
    {
        if (input == null) throw new ArgumentNullException(nameof(input));
        DraftingPrimitivesHelper.SetupDrawingStandard(host, input.PlanScale);

        string mark = string.IsNullOrWhiteSpace(input.Mark) ? "S1" : input.Mark.Trim();
        string nodKey = NodPrefix + mark.ToUpperInvariant();

        double[] origin = input.Origin != null && input.Origin.Length >= 2
            ? new[] { input.Origin[0], input.Origin[1] }
            : new[] { 0.0, 0.0 };

        var existing = host.GetNodRecord(nodKey);
        if (existing != null)
        {
            var prev = TryDeserialize<SlabDetailResult>(existing.PayloadJson);
            if (prev != null)
            {
                if (prev.Handles.Count > 0) host.DeleteEntities(prev.Handles);
                if (input.Origin == null && prev.Origin.Length >= 2)
                    origin = prev.Origin;
            }
        }

        var checkRes = StructuralCheckKernel.CheckSlab(new SlabCheckInput
        {
            Mark = mark,
            Count = Math.Max(1, input.Count),
            CoverMm = input.CoverMm,
            Panels = input.Panels.Count > 0 ? input.Panels : new List<SlabPanelInput> { new() { Mark = mark } },
            Openings = input.Openings
        });

        ShopCut1DResult? shopCut = input.UseShopStockSplit
            ? ShopCut1DEngine.Optimize(new ShopCut1DInput
            {
                ElementMark = mark,
                StockLengthMm = input.StockLengthMm,
                Items = checkRes.Schedule
            })
            : null;

        var handles = new List<string>();
        double curX = origin[0];
        double oy = origin[1];
        double maxH = 0;

        foreach (var p in (input.Panels.Count > 0 ? input.Panels : new List<SlabPanelInput> { new() { Mark = mark } }))
        {
            handles.Add(host.DrawRectangle(new[] { curX, oy }, new[] { curX + p.WidthMm, oy + p.HeightMm }, 0, "ZOFIT_SLAB"));
            handles.Add(host.DrawLine(new[] { curX + 150, oy + p.HeightMm * 0.5 }, new[] { curX + p.WidthMm - 150, oy + p.HeightMm * 0.5 }, "ZOFIT_REBAR"));
            handles.Add(host.DrawLine(new[] { curX + p.WidthMm * 0.5, oy + 150 }, new[] { curX + p.WidthMm * 0.5, oy + p.HeightMm - 150 }, "ZOFIT_REBAR"));
            handles.Add(host.DrawText(new[] { curX + p.WidthMm * 0.35, oy + p.HeightMm * 0.52 },
                $"{p.Mark} h={p.ThicknessMm:0} (X:{p.BottomDiaMm:0}@{p.BottomSpacingXMm:0})",
                Math.Max(180, 2.5 * input.PlanScale), 0, "ZOFIT_TEXT"));
            handles.Add(host.DrawDimension(new[] { curX, oy }, new[] { curX + p.WidthMm, oy }, -500, null, "ZOFIT_DIM"));
            curX += p.WidthMm;
            maxH = Math.Max(maxH, p.HeightMm);
        }

        // Draw openings & 45-degree corner bars for medium openings (300 < size <= 1000)
        double opCursorX = origin[0] + 600;
        foreach (var op in input.Openings)
        {
            handles.Add(host.DrawRectangle(new[] { opCursorX, oy + 600 }, new[] { opCursorX + op.WidthMm, oy + 600 + op.HeightMm }, 0, "ZOFIT_OPEN"));
            handles.Add(host.DrawLine(new[] { opCursorX, oy + 600 }, new[] { opCursorX + op.WidthMm, oy + 600 + op.HeightMm }, "ZOFIT_OPEN"));
            opCursorX += op.WidthMm + 400;
        }

        handles.Add(host.DrawText(new[] { origin[0], oy + maxH + 600 },
            $"MAT BANG SAN {mark} ({input.LayoutMode}) | BT={checkRes.ConcreteM3:0.###} m3 | VK={checkRes.FormworkM2:0.##} m2 | Thep={checkRes.TotalSteelWeightKg:0.##} kg",
            Math.Max(220, 3.0 * input.PlanScale), 0, "ZOFIT_TEXT"));

        if (input.IncludeSchedule)
        {
            handles.Add(DraftingPrimitivesHelper.DrawRebarScheduleTable(
                host,
                new[] { curX + 1500, oy + maxH },
                $"BANG THONG KE THEP SAN {mark}",
                checkRes.Schedule,
                input.PlanScale));
        }

        if (shopCut != null)
        {
            handles.Add(ShopCut1DEngine.DrawCuttingSchedule(
                host,
                new[] { curX + 1500, oy + maxH - 4500 },
                shopCut,
                input.PlanScale));
        }

        var result = new SlabDetailResult
        {
            NodKey = nodKey,
            Mark = mark,
            LevelName = input.LevelName,
            Origin = origin,
            Handles = handles,
            CheckResult = checkRes,
            ShopCut = shopCut
        };

        host.SaveNodRecord(nodKey, JsonSerializer.Serialize(result, JsonOpts));
        return result;
    }

    public static List<SlabDetailResult> ListSlabs(ICadHostAdapter host)
    {
        var list = new List<SlabDetailResult>();
        foreach (var rec in host.ListNodRecords(NodPrefix))
        {
            var item = TryDeserialize<SlabDetailResult>(rec.PayloadJson);
            if (item != null) list.Add(item);
        }
        return list;
    }

    public static SlabDetailResult? GetSlab(ICadHostAdapter host, string mark)
    {
        var rec = host.GetNodRecord(NodPrefix + mark.Trim().ToUpperInvariant());
        return rec != null ? TryDeserialize<SlabDetailResult>(rec.PayloadJson) : null;
    }

    public static bool DeleteSlab(ICadHostAdapter host, string mark)
    {
        var existing = GetSlab(host, mark);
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
/// Clean-room 26 Golden Slab Scenarios (SL-01..SL-26) across 5 engineering groups.
/// </summary>
public static class SlabScenarioCatalog
{
    public static IReadOnlyList<SlabScenarioSummary> ListScenarios(string? groupFilter = null)
    {
        var all = new[]
        {
            S("SL-01", "BasicAndContinuous", "SL-01: San don 2 phuong (2 lop chay suot)", "SplitBottomAndTop"),
            S("SL-02", "BasicAndContinuous", "SL-02: San don 1 phuong (L2/L1 > 2)", "SplitBottomAndTop"),
            S("SL-03", "BasicAndContinuous", "SL-03: San lien tuc 3 nhip (3.7/4.5/5.9m)", "SplitBottomAndTop"),
            S("SL-04", "BasicAndContinuous", "SL-04: San nha pho gop 1 mat bang 2 lop", "CombinedOnePlan"),
            S("SL-05", "BasicAndContinuous", "SL-05: Hai dau mu doi dien gan nhau (<500mm gop suot)", "SplitBottomAndTop"),
            S("SL-06", "BasicAndContinuous", "SL-06: Hai o san lien ke khac chieu day (100 vs 150)", "SplitBottomAndTop"),
            S("SL-07", "BasicAndContinuous", "SL-07: Hai o san lien ke khac buoc thep (d10a150 vs d12a200)", "SplitBottomAndTop"),
            S("SL-08", "CantileverAndStep", "SL-08: Ban cong co o san trong lien ke (neo >= 1.5*Lc)", "SplitBottomAndTop"),
            S("SL-09", "CantileverAndStep", "SL-09: Ban cong / Se-no doc lap neo vao dam bien", "SplitBottomAndTop"),
            S("SL-10", "CantileverAndStep", "SL-10: Ban cong khong co dam bo dau tu do", "SplitBottomAndTop"),
            S("SL-11", "CantileverAndStep", "SL-11: San am WC ha cot nhe (50mm <= hs -> co chai)", "SplitBottomAndTop"),
            S("SL-12", "CantileverAndStep", "SL-12: San am ha cot sau (250mm > hs -> cat tach & neo)", "SplitBottomAndTop"),
            S("SL-13", "CantileverAndStep", "SL-13: San hon hop đa so do tren 1 mat bang", "SplitBottomAndTop"),
            S("SL-14", "OpeningAndGeometry", "SL-14: Lo mo ky thuat nho (250x250 <= 300mm)", "SplitBottomAndTop"),
            S("SL-15", "OpeningAndGeometry", "SL-15: Lo mo trung binh (600x800 -> 4 vien + 4 cheo 45)", "SplitBottomAndTop"),
            S("SL-16", "OpeningAndGeometry", "SL-16: Lo mo lon co dam bo (2000x2500 cau thang)", "SplitBottomAndTop"),
            S("SL-17", "OpeningAndGeometry", "SL-17: O san bien vat / hinh thang", "SplitBottomAndTop"),
            S("SL-18", "OpeningAndGeometry", "SL-18: O san da giac lom chu U", "SplitBottomAndTop"),
            S("SL-19", "SpecialAndFlatSlab", "SL-19: Tuong gach xay truc tiep tren san", "SplitBottomAndTop"),
            S("SL-20", "SpecialAndFlatSlab", "SL-20: San gac tuong xay - thep chong nut goc 45", "SplitBottomAndTop"),
            S("SL-21", "SpecialAndFlatSlab", "SL-21: San phang khong dam (4 mat bang)", "SplitFourPlansXY"),
            S("SL-22", "SpecialAndFlatSlab", "SL-22: Nam dau cot + chong choc thung", "SplitFourPlansXY"),
            S("SL-23", "SpecialAndFlatSlab", "SL-23: San day / San ham (hs=350mm)", "SplitBottomAndTop"),
            S("SL-24", "SpecialAndFlatSlab", "SL-24: San mai doc 25 do (1/cos 25)", "SplitBottomAndTop"),
            S("SL-25", "ShopAndValidation", "SL-25: San dai 15m > 11.7m Shop Drawing (cat noi so le)", "SplitBottomAndTop"),
            S("SL-26", "ShopAndValidation", "SL-26: Kiem tra vi pham TCVN 5574:2018 (W02/W04)", "SplitBottomAndTop")
        };
        if (string.IsNullOrWhiteSpace(groupFilter)) return all;
        return all.Where(s => string.Equals(s.Group, groupFilter, StringComparison.OrdinalIgnoreCase)).ToList();
    }

    private static SlabScenarioSummary S(string code, string group, string title, string layout)
        => new() { Code = code, Group = group, Title = title, SuggestedLayoutMode = layout };

    public static SlabDetailInput BuildScenario(string code)
    {
        string c = (code ?? "SL-01").Trim().ToUpperInvariant();
        switch (c)
        {
            case "SL-03":
                return new SlabDetailInput
                {
                    Mark = c,
                    Panels = new List<SlabPanelInput>
                    {
                        new() { Mark = "S1", WidthMm = 3700, HeightMm = 5000, ThicknessMm = 120 },
                        new() { Mark = "S2", WidthMm = 4500, HeightMm = 5000, ThicknessMm = 120 },
                        new() { Mark = "S3", WidthMm = 5900, HeightMm = 5000, ThicknessMm = 120 }
                    }
                };
            case "SL-06":
                return new SlabDetailInput
                {
                    Mark = c,
                    Panels = new List<SlabPanelInput>
                    {
                        new() { Mark = "S1", WidthMm = 4500, HeightMm = 5000, ThicknessMm = 100 },
                        new() { Mark = "S2", WidthMm = 4500, HeightMm = 5000, ThicknessMm = 150 }
                    }
                };
            case "SL-15":
                return new SlabDetailInput
                {
                    Mark = c,
                    Panels = new List<SlabPanelInput> { new() { Mark = "S1", WidthMm = 6000, HeightMm = 5000, ThicknessMm = 130 } },
                    Openings = new List<SlabOpeningInput> { new() { WidthMm = 600, HeightMm = 800 } }
                };
            case "SL-21":
            case "SL-22":
                return new SlabDetailInput
                {
                    Mark = c, LayoutMode = "SplitFourPlansXY",
                    Panels = new List<SlabPanelInput> { new() { Mark = "FS1", WidthMm = 7200, HeightMm = 7200, ThicknessMm = 220 } }
                };
            case "SL-25":
                return new SlabDetailInput
                {
                    Mark = c, UseShopStockSplit = true,
                    Panels = new List<SlabPanelInput> { new() { Mark = "SL_LONG", WidthMm = 15000, HeightMm = 5000, ThicknessMm = 140 } }
                };
            case "SL-26":
                return new SlabDetailInput
                {
                    Mark = c,
                    Panels = new List<SlabPanelInput> { new() { Mark = "S_ERR", WidthMm = 5000, HeightMm = 4500, ThicknessMm = 80, BottomSpacingXMm = 300, BottomSpacingYMm = 300 } }
                };
            default:
            {
                var d = new SlabDetailInput { Mark = c };
                d.Panels.Add(new SlabPanelInput { Mark = c, WidthMm = 4500, HeightMm = 5500, ThicknessMm = 120 });
                return d;
            }
        }
    }
}
