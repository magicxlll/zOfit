using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.Json;

namespace ZOfit.Cad.Core.Structural;

public sealed class FoundationDetailInput
{
    public string Mark { get; set; } = "M1";
    public string Family { get; set; } = "Isolated"; // Isolated | PileCap | Strip | Pile
    public int Count { get; set; } = 1;
    public double LengthMm { get; set; } = 2000;
    public double WidthMm { get; set; } = 1800;
    public double HeightMm { get; set; } = 600;
    public double CoverMm { get; set; } = 50;
    public double LeanThicknessMm { get; set; } = 100;
    public double LeanExtendMm { get; set; } = 100;
    public int PileCount { get; set; } = 4;
    public double PileDiaOrWidthMm { get; set; } = 400;
    public double PileLengthM { get; set; } = 18.0;
    public double BottomDiaXMm { get; set; } = 14;
    public double BottomSpacingXMm { get; set; } = 150;
    public double BottomDiaYMm { get; set; } = 14;
    public double BottomSpacingYMm { get; set; } = 150;
    public bool HasTopMesh { get; set; }
    public double[]? Position { get; set; }
    public double Scale { get; set; } = 50.0;
    public bool IncludeSchedule { get; set; } = true;
}

public sealed class FoundationDetailResult
{
    public bool Success { get; set; } = true;
    public string NodKey { get; set; } = string.Empty;
    public string Mark { get; set; } = string.Empty;
    public string Family { get; set; } = "Isolated";
    public double[] Origin { get; set; } = new[] { 0.0, 0.0 };
    public List<string> Handles { get; set; } = new();
    public StructuralCheckResult CheckResult { get; set; } = new();
}

public sealed class FoundationScenarioSummary
{
    public string Code { get; set; } = string.Empty;
    public string Title { get; set; } = string.Empty;
    public string Check { get; set; } = string.Empty;
}

/// <summary>
/// Clean-room Foundation &amp; Pile CAD Detailing engine supporting Isolated/Combined Footings (MD),
/// Pile Caps (DC), Strip Foundations (MB), Square/Bored/PHC Piles (CP), and DWG NOD persistence (<c>FTG_&lt;mark&gt;</c>).
/// </summary>
public static class FoundationPileDetailingEngine
{
    private const string NodPrefix = "FTG_";

    private static readonly JsonSerializerOptions JsonOpts = new()
    {
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        PropertyNameCaseInsensitive = true
    };

    public static FoundationDetailResult DetailFoundation(ICadHostAdapter host, FoundationDetailInput input)
    {
        if (input == null) throw new ArgumentNullException(nameof(input));
        DraftingPrimitivesHelper.SetupDrawingStandard(host, input.Scale);

        string mark = string.IsNullOrWhiteSpace(input.Mark) ? "M1" : input.Mark.Trim();
        string nodKey = NodPrefix + mark.ToUpperInvariant();
        double[] origin = input.Position != null && input.Position.Length >= 2
            ? new[] { input.Position[0], input.Position[1] }
            : new[] { 0.0, 0.0 };

        var existing = host.GetNodRecord(nodKey);
        if (existing != null)
        {
            var prev = TryDeserialize<FoundationDetailResult>(existing.PayloadJson);
            if (prev != null)
            {
                if (prev.Handles.Count > 0) host.DeleteEntities(prev.Handles);
                if (input.Position == null && prev.Origin.Length >= 2) origin = prev.Origin;
            }
        }

        var checkRes = StructuralCheckKernel.CheckFoundation(new FoundationCheckInput
        {
            Mark = mark,
            Count = Math.Max(1, input.Count),
            LengthMm = input.LengthMm,
            WidthMm = input.WidthMm,
            HeightMm = input.HeightMm,
            CoverMm = input.CoverMm,
            BottomDiaXMm = input.BottomDiaXMm,
            BottomSpacingXMm = input.BottomSpacingXMm,
            BottomDiaYMm = input.BottomDiaYMm,
            BottomSpacingYMm = input.BottomSpacingYMm,
            HasTopMesh = input.HasTopMesh
        });

        // Add Family-specific bars (top mesh / perimeter hanger U / pile dowel bars / pile core rebar)
        if (input.HasTopMesh || string.Equals(input.Family, "PileCap", StringComparison.OrdinalIgnoreCase))
        {
            double topLen = Math.Round(input.LengthMm - 2 * input.CoverMm + 300, 0);
            int topCnt = (int)Math.Ceiling(input.WidthMm / 200.0) + 1;
            checkRes.Schedule.Add(new StructuralRebarItem
            {
                Mark = (checkRes.Schedule.Count + 1).ToString(CultureInfo.InvariantCulture),
                ShapeCode = "D07",
                Dims = $"Luoi tren L={input.LengthMm - 2 * input.CoverMm:0}",
                Dia = 12,
                LengthMm = topLen,
                CountPerMember = topCnt,
                MemberCount = Math.Max(1, input.Count),
                WeightKg = Math.Round(topCnt * Math.Max(1, input.Count) * (topLen / 1000.0) * 0.888, 2)
            });
        }

        if (string.Equals(input.Family, "PileCap", StringComparison.OrdinalIgnoreCase) && input.PileCount > 0)
        {
            int dowelCnt = input.PileCount * 4;
            checkRes.Schedule.Add(new StructuralRebarItem
            {
                Mark = (checkRes.Schedule.Count + 1).ToString(CultureInfo.InvariantCulture),
                ShapeCode = "D06",
                Dims = "Thep rau dau coc neo vao dai",
                Dia = 18,
                LengthMm = 1400,
                CountPerMember = dowelCnt,
                MemberCount = Math.Max(1, input.Count),
                WeightKg = Math.Round(dowelCnt * Math.Max(1, input.Count) * 1.4 * 1.998, 2)
            });
        }

        if (string.Equals(input.Family, "Pile", StringComparison.OrdinalIgnoreCase))
        {
            double pileLenMm = Math.Max(6000, input.PileLengthM * 1000.0);
            checkRes.Schedule.Add(new StructuralRebarItem
            {
                Mark = (checkRes.Schedule.Count + 1).ToString(CultureInfo.InvariantCulture),
                ShapeCode = "D01",
                Dims = $"Thep chu coc L={pileLenMm:0}",
                Dia = 20,
                LengthMm = pileLenMm,
                CountPerMember = 8,
                MemberCount = Math.Max(1, input.Count),
                WeightKg = Math.Round(8 * Math.Max(1, input.Count) * (pileLenMm / 1000.0) * 2.466, 2)
            });
        }

        checkRes.TotalSteelWeightKg = Math.Round(checkRes.Schedule.Sum(x => x.WeightKg), 2);
        checkRes.SteelRatioKgM3 = checkRes.ConcreteM3 > 0 ? Math.Round(checkRes.TotalSteelWeightKg / checkRes.ConcreteM3, 1) : 0;

        var handles = new List<string>();
        double ox = origin[0];
        double oy = origin[1];

        // Lean concrete footprint + Footing Plan + Section
        handles.Add(host.DrawRectangle(
            new[] { ox - input.LeanExtendMm, oy - input.LeanExtendMm },
            new[] { ox + input.LengthMm + input.LeanExtendMm, oy + input.WidthMm + input.LeanExtendMm },
            0, "ZOFIT_LEAN"));
        handles.Add(host.DrawRectangle(new[] { ox, oy }, new[] { ox + input.LengthMm, oy + input.WidthMm }, 0, "ZOFIT_CAP"));

        // Draw piles on plan if PileCap
        if (string.Equals(input.Family, "PileCap", StringComparison.OrdinalIgnoreCase))
        {
            double pr = Math.Max(120, input.PileDiaOrWidthMm * 0.5);
            for (int p = 0; p < Math.Min(9, Math.Max(1, input.PileCount)); p++)
            {
                double px = ox + ((p % 2 == 0) ? input.LengthMm * 0.28 : input.LengthMm * 0.72);
                double py = oy + ((p / 2 == 0) ? input.WidthMm * 0.28 : input.WidthMm * 0.72);
                handles.Add(host.DrawCircle(new[] { px, py }, pr, "ZOFIT_PILE"));
            }
        }

        // Cross-section below plan
        double secY = oy - input.HeightMm - 1400;
        handles.Add(host.DrawRectangle(new[] { ox - input.LeanExtendMm, secY - input.LeanThicknessMm }, new[] { ox + input.LengthMm + input.LeanExtendMm, secY }, 0, "ZOFIT_LEAN"));
        handles.Add(host.DrawRectangle(new[] { ox, secY }, new[] { ox + input.LengthMm, secY + input.HeightMm }, 0, "ZOFIT_CONC"));
        handles.Add(host.DrawLine(new[] { ox + input.CoverMm, secY + input.CoverMm }, new[] { ox + input.LengthMm - input.CoverMm, secY + input.CoverMm }, "ZOFIT_REBAR"));
        handles.Add(host.DrawDimension(new[] { ox, oy }, new[] { ox + input.LengthMm, oy }, -450, null, "ZOFIT_DIM"));

        handles.Add(host.DrawText(new[] { ox, oy + input.WidthMm + 500 },
            $"MONG/COC {mark} [{input.Family}] ({input.LengthMm:0}x{input.WidthMm:0}x{input.HeightMm:0}) | BT={checkRes.ConcreteM3:0.###} m3 | Thep={checkRes.TotalSteelWeightKg:0.##} kg",
            Math.Max(150, 2.5 * input.Scale), 0, "ZOFIT_TEXT"));

        if (input.IncludeSchedule)
        {
            handles.Add(DraftingPrimitivesHelper.DrawRebarScheduleTable(
                host,
                new[] { ox + input.LengthMm + 1600, oy + input.WidthMm },
                $"BANG THONG KE THEP {mark}",
                checkRes.Schedule,
                input.Scale));
        }

        var res = new FoundationDetailResult
        {
            NodKey = nodKey,
            Mark = mark,
            Family = input.Family,
            Origin = origin,
            Handles = handles,
            CheckResult = checkRes
        };
        host.SaveNodRecord(nodKey, JsonSerializer.Serialize(res, JsonOpts));
        return res;
    }

    public static List<FoundationDetailResult> ListFoundations(ICadHostAdapter host)
    {
        var list = new List<FoundationDetailResult>();
        foreach (var rec in host.ListNodRecords(NodPrefix))
        {
            var item = TryDeserialize<FoundationDetailResult>(rec.PayloadJson);
            if (item != null) list.Add(item);
        }
        return list;
    }

    public static FoundationDetailResult? GetFoundation(ICadHostAdapter host, string mark)
    {
        var rec = host.GetNodRecord(NodPrefix + mark.Trim().ToUpperInvariant());
        return rec != null ? TryDeserialize<FoundationDetailResult>(rec.PayloadJson) : null;
    }

    public static bool DeleteFoundation(ICadHostAdapter host, string mark)
    {
        var existing = GetFoundation(host, mark);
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
/// Clean-room 51 Foundation &amp; Pile Scenarios covering Isolated/Combined (MD-01..10),
/// Pile Caps (DC-01..12, DC-09 intentionally omitted -> 11 DC), Strip Foundations (MB-01..12), and Piles (CP-01..18).
/// </summary>
public static class FoundationScenarioCatalog
{
    public static IReadOnlyList<FoundationScenarioSummary> ListScenarios() => new[]
    {
        F("MD-01", "Mong don phang dung tam 1800x2200x500", "Luoi canh dai nam duoi"),
        F("MD-02", "Mong vat 2200x2200 H600 mep 300", "Mat cat hinh thang"),
        F("MD-03", "Mong bac 2400x2400 + bac 1200x1200x300", "Bien mat cat nhieu bac"),
        F("MD-04", "Mong lech tam 1 phuong", "Dinh vi cot"),
        F("MD-05", "Mong goc lech tam 2 phuong", "Cot sat 2 mep"),
        F("MD-06", "Mong co luoi tren", "2 lop luoi"),
        F("MD-07", "Mong mong 1200x1200x300 luoi thang", "Thanh thang D01"),
        F("MD-08", "Co cot cao 1000 + dai dinh vi", "Thep cho co mong"),
        F("MD-09", "Mong doi 2 cot 4200x2000x700", "Luoi tren momen am"),
        F("MD-10", "Mong doi 2 cot khac tiet dien", "Dim toi truc"),
        F("DC-01", "Dai 1 coc vuong 300", "Luoi tren dau coc"),
        F("DC-02", "Dai 2 coc", "Phuong dai theo hang coc"),
        F("DC-03", "Dai 4 coc vuong", "Thep gia chu vi 2U"),
        F("DC-04", "Dai 5 coc", "Coc giua"),
        F("DC-05", "Dai 3 coc tam giac vat goc", "Cat thanh theo bien"),
        F("DC-06", "Dai 6 coc PHC D400", "Thep rau coc ong"),
        F("DC-07", "Dai 9 coc H1500 co luoi tren", "Thep gia nhieu lop"),
        F("DC-08", "Dai 1 coc khoan nhoi D1000", "Thep rau 12D20"),
        F("DC-10", "Coc sat mep canh bao khoang cach", "Canh bao coc"),
        F("DC-11", "Dai luc giac 6 canh", "Cat luoi luc giac"),
        F("DC-12", "Dai coc lech tam nhom coc", "Dinh vi cot + cho"),
        F("MB-01", "Mong bang 1 nhip 2 dau thua", "Gia cuong duoi tai cot"),
        F("MB-02", "Mong bang 3 nhip deu 4.5m", "Dao chieu gia cuong"),
        F("MB-03", "Ban mong phang khong vat", "Mat cat chu T nguoc"),
        F("MB-04", "Mong bang dai > 11.7m", "Noi thep dung vung"),
        F("MB-05", "Mong bang duoi tuong gach 220", "Chi ban + phan bo"),
        F("MB-06", "Mong bang suon co thep gia", "Thep gia + dai C"),
        F("MB-07", "Mong bang khong dau thua trai", "Dau suon tai cot bien"),
        F("MB-08", "Giao T: mong phu dung tai mong chinh", "Nang luoi 1 lop"),
        F("MB-09", "Giao +: mong phu di qua mong chinh", "Phan bo dung tai mep"),
        F("MB-10", "Giao goc L: mong chinh tai cot goc", "Ghi ten mong giao"),
        F("MB-11", "Giao T: mong chinh nhan mong phu", "Chay suot"),
        F("MB-12", "Mong bang duoi tuong BTCT 250", "Thep cho tuong 2 mat"),
        F("CP-01", "Coc BTCT 300x300 doan mui L=12m", "Luoi dau coc + moc cau"),
        F("CP-02", "Coc BTCT 350x350 doan noi L=10m", "2 dau ban ma"),
        F("CP-03", "Coc BTCT 250x250 L=7m", "Coc nho"),
        F("CP-04", "CKN D1000 L=30m 16D22", "Long thep noi chong"),
        F("CP-05", "CKN D800 L=25m dai xoan", "Long 2/3 chieu dai"),
        F("CP-06", "Coc ong PHC D400 L=12m", "Thep PC"),
        F("CP-07", "CKN Dai tra D1000 L=46m", "Cat giam 50% mui + 2 SA"),
        F("CP-08", "CKN Dai tra D800 L=46m", "16D20/8D20 + SA"),
        F("CP-09", "CKN Thi nghiem D1200 L=46m", "Vanh thep + casing 9m"),
        F("CP-10", "CKN D1000 tang cuong dau L=47.98m", "Tang cuong xen ke"),
        F("CP-11", "CKN Thi nghiem B45 L=52m", "Vanh thep cao 1000"),
        F("CP-12", "CKN D600 nha pho L=25m", "10D18 long 18m"),
        F("CP-13", "Coc vuong 250x250 to hop 3 doan KCS", "Hop noi + 4 ban tap"),
        F("CP-14", "Coc vuong 250x250 ban ma A1", "Chot dinh tam + 5 luoi"),
        F("CP-15", "Coc vuong 300x300 L=21m", "To hop 3x7m"),
        F("CP-16", "Coc ly tam PHC D400-A L=18m", "Nhoi loi 1.5m + 4D16"),
        F("CP-17", "Coc ly tam PHC D500-AB L=30m", "Nhoi loi 1.8m + 6D18"),
        F("CP-18", "Coc ly tam PHC D600-B L=36m", "Nhoi loi 2.0m + 6D20")
    };

    private static FoundationScenarioSummary F(string code, string title, string check)
        => new() { Code = code, Title = title, Check = check };

    public static FoundationDetailInput BuildScenario(string code)
    {
        string c = (code ?? "MD-01").Trim().ToUpperInvariant();
        if (c.StartsWith("DC"))
        {
            return new FoundationDetailInput { Mark = c, Family = "PileCap", LengthMm = 2600, WidthMm = 2600, HeightMm = 1200, PileCount = 4, HasTopMesh = true };
        }
        if (c.StartsWith("MB"))
        {
            return new FoundationDetailInput { Mark = c, Family = "Strip", LengthMm = 9000, WidthMm = 1400, HeightMm = 500, HasTopMesh = true };
        }
        if (c.StartsWith("CP"))
        {
            return new FoundationDetailInput { Mark = c, Family = "Pile", LengthMm = 1000, WidthMm = 1000, HeightMm = 1000, PileLengthM = 24.0 };
        }
        return new FoundationDetailInput { Mark = c, Family = "Isolated", LengthMm = 2200, WidthMm = 1800, HeightMm = 500, HasTopMesh = c == "MD-06" || c == "MD-09" };
    }
}
