using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.Json;

namespace ZOfit.Cad.Core.Structural;

public sealed class StairDetailInput
{
    public string Mark { get; set; } = "ST1";
    public int Count { get; set; } = 1;
    public int FlightCount { get; set; } = 2;
    public double FloorHeightMm { get; set; } = 3600;
    public double FlightWidthMm { get; set; } = 1200;
    public double LandingLengthMm { get; set; } = 1400;
    public double WaistThicknessMm { get; set; } = 140;
    public double CoverMm { get; set; } = 20;
    public double MainDiaMm { get; set; } = 12;
    public double MainSpacingMm { get; set; } = 150;
    public double DistDiaMm { get; set; } = 8;
    public double DistSpacingMm { get; set; } = 200;
    public double[]? Position { get; set; }
    public double Scale { get; set; } = 50.0;
    public bool IncludeSchedule { get; set; } = true;
}

public sealed class StairDetailResult
{
    public bool Success { get; set; } = true;
    public string NodKey { get; set; } = string.Empty;
    public string Mark { get; set; } = string.Empty;
    public double[] Origin { get; set; } = new[] { 0.0, 0.0 };
    public List<string> Handles { get; set; } = new();
    public StructuralCheckResult CheckResult { get; set; } = new();
}

/// <summary>
/// Clean-room RC Stair Detailing engine generating plan + waist-landing section with
/// re-entrant corner crossed rebar detailing, TCVN checks, D01/D06/D07 BBS, and NOD persistence (<c>STAIR_&lt;mark&gt;</c>).
/// </summary>
public static class StairDetailingEngine
{
    private const string NodPrefix = "STAIR_";

    private static readonly JsonSerializerOptions JsonOpts = new()
    {
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        PropertyNameCaseInsensitive = true
    };

    public static StructuralCheckResult CheckStair(StairDetailInput input)
    {
        int flights = Math.Max(1, input.FlightCount);
        double horizRunPerFlight = Math.Max(2000.0, (input.FloorHeightMm / flights) * 1.65);
        double slopeLen = Math.Sqrt(horizRunPerFlight * horizRunPerFlight + Math.Pow(input.FloorHeightMm / flights, 2));
        double totalSlope = (slopeLen + input.LandingLengthMm) * flights;

        double concM3 = Math.Round((totalSlope / 1000.0) * (input.FlightWidthMm / 1000.0) * (input.WaistThicknessMm / 1000.0) * Math.Max(1, input.Count), 3);
        double fwM2 = Math.Round((totalSlope / 1000.0) * (input.FlightWidthMm / 1000.0) * Math.Max(1, input.Count), 2);

        var res = new StructuralCheckResult
        {
            Category = "Stair",
            Mark = input.Mark,
            ConcreteM3 = concM3,
            FormworkM2 = fwM2
        };

        if (input.WaistThicknessMm < 100)
        {
            res.Issues.Add(new TcvnCheckIssue
            {
                Code = "TCVN_STAIR_THK",
                Severity = "Warning",
                Clause = "TCVN 5574:2018",
                Message = $"Cau thang {input.Mark}: chieu day ban thang {input.WaistThicknessMm:0} mm nho hon 100 mm.",
                ActualValue = input.WaistThicknessMm,
                LimitValue = 100
            });
        }

        double uwMain = Math.Round(0.0061654 * input.MainDiaMm * input.MainDiaMm, 4);
        int cntMain = ((int)Math.Ceiling(input.FlightWidthMm / Math.Max(50, input.MainSpacingMm)) + 1) * flights;
        double lenMain = Math.Round(slopeLen + input.LandingLengthMm + 40 * input.MainDiaMm, 0);
        // Bottom continuous + top crossed corner bars at re-entrant waist-landing knee
        res.Schedule.Add(new StructuralRebarItem
        {
            Mark = "1",
            ShapeCode = "D06",
            Dims = "Thep chiu luc duoi (cat cheo goc lom chieu nghi)",
            Dia = input.MainDiaMm,
            LengthMm = lenMain,
            CountPerMember = cntMain,
            MemberCount = Math.Max(1, input.Count),
            WeightKg = Math.Round(cntMain * Math.Max(1, input.Count) * (lenMain / 1000.0) * uwMain, 2)
        });

        double lenTop = Math.Round((slopeLen * 0.45) + input.LandingLengthMm + 35 * input.MainDiaMm, 0);
        res.Schedule.Add(new StructuralRebarItem
        {
            Mark = "2",
            ShapeCode = "D06",
            Dims = "Thep mu goi tren & goc lom ban thang",
            Dia = input.MainDiaMm,
            LengthMm = lenTop,
            CountPerMember = cntMain,
            MemberCount = Math.Max(1, input.Count),
            WeightKg = Math.Round(cntMain * Math.Max(1, input.Count) * (lenTop / 1000.0) * uwMain, 2)
        });

        double uwDist = Math.Round(0.0061654 * input.DistDiaMm * input.DistDiaMm, 4);
        int cntDist = (int)Math.Ceiling(totalSlope / Math.Max(50, input.DistSpacingMm)) + 1;
        double lenDist = Math.Round(input.FlightWidthMm - 2 * input.CoverMm, 0);
        res.Schedule.Add(new StructuralRebarItem
        {
            Mark = "3",
            ShapeCode = "D01",
            Dims = $"Thep phan bo L={lenDist:0}",
            Dia = input.DistDiaMm,
            LengthMm = lenDist,
            CountPerMember = cntDist * 2,
            MemberCount = Math.Max(1, input.Count),
            WeightKg = Math.Round(cntDist * 2 * Math.Max(1, input.Count) * (lenDist / 1000.0) * uwDist, 2)
        });

        res.TotalSteelWeightKg = Math.Round(res.Schedule.Sum(x => x.WeightKg), 2);
        res.SteelRatioKgM3 = concM3 > 0 ? Math.Round(res.TotalSteelWeightKg / concM3, 1) : 0;
        return res;
    }

    public static StairDetailResult DetailStair(ICadHostAdapter host, StairDetailInput input)
    {
        if (input == null) throw new ArgumentNullException(nameof(input));
        DraftingPrimitivesHelper.SetupDrawingStandard(host, input.Scale);

        string mark = string.IsNullOrWhiteSpace(input.Mark) ? "ST1" : input.Mark.Trim();
        string nodKey = NodPrefix + mark.ToUpperInvariant();
        double[] origin = input.Position != null && input.Position.Length >= 2
            ? new[] { input.Position[0], input.Position[1] }
            : new[] { 0.0, 0.0 };

        var existing = host.GetNodRecord(nodKey);
        if (existing != null)
        {
            var prev = TryDeserialize<StairDetailResult>(existing.PayloadJson);
            if (prev != null)
            {
                if (prev.Handles.Count > 0) host.DeleteEntities(prev.Handles);
                if (input.Position == null && prev.Origin.Length >= 2) origin = prev.Origin;
            }
        }

        var checkRes = CheckStair(input);
        var handles = new List<string>();
        double ox = origin[0];
        double oy = origin[1];
        double run = Math.Max(2200, input.FloorHeightMm * 0.85);
        double halfH = input.FloorHeightMm * 0.5;

        // Draw Plan (2 flights + landing) and Section (waist + landing + crossed re-entrant bars)
        handles.Add(host.DrawRectangle(new[] { ox, oy }, new[] { ox + run + input.LandingLengthMm, oy + input.FlightWidthMm * 2 + 150 }, 0, "ZOFIT_CONC"));
        handles.Add(host.DrawPolyline(new[]
        {
            new[] { ox, oy - 2200 },
            new[] { ox + run, oy - 2200 + halfH },
            new[] { ox + run + input.LandingLengthMm, oy - 2200 + halfH },
            new[] { ox + run + input.LandingLengthMm, oy - 2200 + halfH - input.WaistThicknessMm },
            new[] { ox + run, oy - 2200 + halfH - input.WaistThicknessMm },
            new[] { ox, oy - 2200 - input.WaistThicknessMm }
        }, true, 0, "ZOFIT_CONC"));
        // Crossed re-entrant bars at waist/landing knee
        handles.Add(host.DrawLine(new[] { ox + run - 450, oy - 2200 + halfH - 250 }, new[] { ox + run + 450, oy - 2200 + halfH - 30 }, "ZOFIT_REBAR"));
        handles.Add(host.DrawLine(new[] { ox + run + input.LandingLengthMm - 30, oy - 2200 + halfH - 30 }, new[] { ox + run - 350, oy - 2200 + halfH - 30 }, "ZOFIT_REBAR"));

        handles.Add(host.DrawText(new[] { ox, oy + input.FlightWidthMm * 2 + 500 },
            $"CAU THANG {mark} (H={input.FloorHeightMm:0}, Ban={input.WaistThicknessMm:0}) | BT={checkRes.ConcreteM3:0.###} m3 | Thep={checkRes.TotalSteelWeightKg:0.##} kg",
            Math.Max(140, 2.5 * input.Scale), 0, "ZOFIT_TEXT"));

        if (input.IncludeSchedule)
        {
            handles.Add(DraftingPrimitivesHelper.DrawRebarScheduleTable(
                host,
                new[] { ox + run + input.LandingLengthMm + 1500, oy + input.FlightWidthMm * 2 },
                $"BANG THONG KE THEP THANG {mark}",
                checkRes.Schedule,
                input.Scale));
        }

        var res = new StairDetailResult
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

    public static List<StairDetailResult> DetailStairBatch(ICadHostAdapter host, IEnumerable<StairDetailInput> stairs, double[]? startOrigin = null)
    {
        var results = new List<StairDetailResult>();
        double ox = startOrigin != null && startOrigin.Length >= 2 ? startOrigin[0] : 0.0;
        double oy = startOrigin != null && startOrigin.Length >= 2 ? startOrigin[1] : 0.0;
        int idx = 0;
        foreach (var st in stairs)
        {
            if (st.Position == null) st.Position = new[] { ox, oy - idx * 8000 };
            results.Add(DetailStair(host, st));
            idx++;
        }
        return results;
    }

    public static List<StairDetailResult> ListStairs(ICadHostAdapter host)
    {
        var list = new List<StairDetailResult>();
        foreach (var rec in host.ListNodRecords(NodPrefix))
        {
            var item = TryDeserialize<StairDetailResult>(rec.PayloadJson);
            if (item != null) list.Add(item);
        }
        return list;
    }

    public static StairDetailResult? GetStair(ICadHostAdapter host, string mark)
    {
        var rec = host.GetNodRecord(NodPrefix + mark.Trim().ToUpperInvariant());
        return rec != null ? TryDeserialize<StairDetailResult>(rec.PayloadJson) : null;
    }

    public static bool DeleteStair(ICadHostAdapter host, string mark)
    {
        var existing = GetStair(host, mark);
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
