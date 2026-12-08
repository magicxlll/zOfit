using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.Json;

namespace ZOfit.Cad.Core.Structural;

public sealed class WallDetailInput
{
    public string Mark { get; set; } = "V1";
    public int Count { get; set; } = 1;
    public double LengthMm { get; set; } = 4000;
    public double ThicknessMm { get; set; } = 250;
    public double HeightMm { get; set; } = 3600;
    public double CoverMm { get; set; } = 25;
    public double VerticalDiaMm { get; set; } = 14;
    public double VerticalSpacingMm { get; set; } = 150;
    public double HorizontalDiaMm { get; set; } = 12;
    public double HorizontalSpacingMm { get; set; } = 150;
    public bool IsTank { get; set; }
    public double[]? Position { get; set; }
    public double Scale { get; set; } = 50.0;
    public bool IncludeSchedule { get; set; } = true;
}

public sealed class WallDetailResult
{
    public bool Success { get; set; } = true;
    public string NodKey { get; set; } = string.Empty;
    public string Mark { get; set; } = string.Empty;
    public double[] Origin { get; set; } = new[] { 0.0, 0.0 };
    public List<string> Handles { get; set; } = new();
    public StructuralCheckResult CheckResult { get; set; } = new();
}

/// <summary>
/// Clean-room RC Shear Wall &amp; Tank Wall Detailing engine with 2-face vertical/horizontal meshes,
/// PVC waterstop kicker option for water tanks, TCVN checks, and DWG NOD persistence (<c>WALL_&lt;mark&gt;</c>).
/// </summary>
public static class WallTankDetailingEngine
{
    private const string NodPrefix = "WALL_";

    private static readonly JsonSerializerOptions JsonOpts = new()
    {
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        PropertyNameCaseInsensitive = true
    };

    public static StructuralCheckResult CheckWall(WallDetailInput input)
    {
        double concM3 = Math.Round((input.LengthMm / 1000.0) * (input.ThicknessMm / 1000.0) * (input.HeightMm / 1000.0) * Math.Max(1, input.Count), 3);
        double fwM2 = Math.Round(2.0 * (input.LengthMm / 1000.0) * (input.HeightMm / 1000.0) * Math.Max(1, input.Count), 2);
        var res = new StructuralCheckResult
        {
            Category = input.IsTank ? "TankWall" : "Wall",
            Mark = input.Mark,
            ConcreteM3 = concM3,
            FormworkM2 = fwM2
        };

        if (input.ThicknessMm < 150)
        {
            res.Issues.Add(new TcvnCheckIssue
            {
                Code = "TCVN_WALL_THK",
                Severity = "Warning",
                Clause = "TCVN 5574:2018 Cấu tạo vách",
                Message = $"Vách {input.Mark}: bề dày t = {input.ThicknessMm:0} mm nhỏ hơn tối thiểu 150 mm.",
                ActualValue = input.ThicknessMm,
                LimitValue = 150
            });
        }

        if (input.VerticalSpacingMm > 200 || input.HorizontalSpacingMm > 200)
        {
            res.Issues.Add(new TcvnCheckIssue
            {
                Code = "TCVN_WALL_SPACING",
                Severity = "Warning",
                Clause = "TCVN 5574:2018",
                Message = $"Vách {input.Mark}: bước thép vượt giới hạn 200 mm.",
                ActualValue = Math.Max(input.VerticalSpacingMm, input.HorizontalSpacingMm),
                LimitValue = 200
            });
        }

        double uwV = Math.Round(0.0061654 * input.VerticalDiaMm * input.VerticalDiaMm, 4);
        int cntV = ((int)Math.Ceiling(input.LengthMm / Math.Max(50, input.VerticalSpacingMm)) + 1) * 2;
        double lenV = Math.Round(input.HeightMm + 35 * input.VerticalDiaMm, 0);
        res.Schedule.Add(new StructuralRebarItem
        {
            Mark = "1",
            ShapeCode = "D06",
            Dims = $"Thep dung 2 mat H={input.HeightMm:0}",
            Dia = input.VerticalDiaMm,
            LengthMm = lenV,
            CountPerMember = cntV,
            MemberCount = Math.Max(1, input.Count),
            WeightKg = Math.Round(cntV * Math.Max(1, input.Count) * (lenV / 1000.0) * uwV, 2)
        });

        double uwH = Math.Round(0.0061654 * input.HorizontalDiaMm * input.HorizontalDiaMm, 4);
        int cntH = ((int)Math.Ceiling(input.HeightMm / Math.Max(50, input.HorizontalSpacingMm)) + 1) * 2;
        double lenH = Math.Round(input.LengthMm - 2 * input.CoverMm + 300, 0);
        res.Schedule.Add(new StructuralRebarItem
        {
            Mark = "2",
            ShapeCode = "D07",
            Dims = $"Thep ngang 2 mat L={input.LengthMm:0}",
            Dia = input.HorizontalDiaMm,
            LengthMm = lenH,
            CountPerMember = cntH,
            MemberCount = Math.Max(1, input.Count),
            WeightKg = Math.Round(cntH * Math.Max(1, input.Count) * (lenH / 1000.0) * uwH, 2)
        });

        // C-ties holding 2 faces
        int cntC = Math.Max(6, (cntV / 4) * (cntH / 4));
        double lenC = Math.Round(input.ThicknessMm - 2 * input.CoverMm + 160, 0);
        res.Schedule.Add(new StructuralRebarItem
        {
            Mark = "3",
            ShapeCode = "D24",
            Dims = "Dai C giu 2 mat vach",
            Dia = 8,
            LengthMm = lenC,
            CountPerMember = cntC,
            MemberCount = Math.Max(1, input.Count),
            WeightKg = Math.Round(cntC * Math.Max(1, input.Count) * (lenC / 1000.0) * 0.3946, 2)
        });

        res.TotalSteelWeightKg = Math.Round(res.Schedule.Sum(x => x.WeightKg), 2);
        res.SteelRatioKgM3 = concM3 > 0 ? Math.Round(res.TotalSteelWeightKg / concM3, 1) : 0;
        return res;
    }

    public static WallDetailResult DetailWall(ICadHostAdapter host, WallDetailInput input)
    {
        if (input == null) throw new ArgumentNullException(nameof(input));
        DraftingPrimitivesHelper.SetupDrawingStandard(host, input.Scale);

        string mark = string.IsNullOrWhiteSpace(input.Mark) ? "V1" : input.Mark.Trim();
        string nodKey = NodPrefix + mark.ToUpperInvariant();
        double[] origin = input.Position != null && input.Position.Length >= 2
            ? new[] { input.Position[0], input.Position[1] }
            : new[] { 0.0, 0.0 };

        var existing = host.GetNodRecord(nodKey);
        if (existing != null)
        {
            var prev = TryDeserialize<WallDetailResult>(existing.PayloadJson);
            if (prev != null)
            {
                if (prev.Handles.Count > 0) host.DeleteEntities(prev.Handles);
                if (input.Position == null && prev.Origin.Length >= 2) origin = prev.Origin;
            }
        }

        var checkRes = CheckWall(input);
        var handles = new List<string>();
        double ox = origin[0];
        double oy = origin[1];

        // Plan view + vertical section
        handles.Add(host.DrawRectangle(new[] { ox, oy }, new[] { ox + input.LengthMm, oy + input.ThicknessMm }, 0, "ZOFIT_WALL"));
        handles.Add(host.DrawRectangle(new[] { ox + input.LengthMm + 1200, oy }, new[] { ox + input.LengthMm + 1200 + input.ThicknessMm, oy + input.HeightMm }, 0, "ZOFIT_CONC"));
        if (input.IsTank)
        {
            handles.Add(host.DrawText(new[] { ox + input.LengthMm + 1200, oy + 200 }, "PVC WATERSTOP + MACH NGUNG", 120, 0, "ZOFIT_TEXT"));
        }
        handles.Add(host.DrawText(new[] { ox, oy + input.HeightMm + 400 },
            $"VACH/BE {mark} ({input.LengthMm:0}x{input.ThicknessMm:0}x{input.HeightMm:0}) | BT={checkRes.ConcreteM3:0.###} m3 | Thep={checkRes.TotalSteelWeightKg:0.##} kg",
            Math.Max(140, 2.5 * input.Scale), 0, "ZOFIT_TEXT"));

        if (input.IncludeSchedule)
        {
            handles.Add(DraftingPrimitivesHelper.DrawRebarScheduleTable(
                host,
                new[] { ox + input.LengthMm + 2500, oy + input.HeightMm },
                $"BANG THONG KE THEP VACH {mark}",
                checkRes.Schedule,
                input.Scale));
        }

        var res = new WallDetailResult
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

    public static List<WallDetailResult> ListWalls(ICadHostAdapter host)
    {
        var list = new List<WallDetailResult>();
        foreach (var rec in host.ListNodRecords(NodPrefix))
        {
            var item = TryDeserialize<WallDetailResult>(rec.PayloadJson);
            if (item != null) list.Add(item);
        }
        return list;
    }

    public static WallDetailResult? GetWall(ICadHostAdapter host, string mark)
    {
        var rec = host.GetNodRecord(NodPrefix + mark.Trim().ToUpperInvariant());
        return rec != null ? TryDeserialize<WallDetailResult>(rec.PayloadJson) : null;
    }

    public static bool DeleteWall(ICadHostAdapter host, string mark)
    {
        var existing = GetWall(host, mark);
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
