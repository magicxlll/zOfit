using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.Json;

namespace ZOfit.Cad.Core.Structural;

public sealed class SketchCatalogItem
{
    public string Id { get; set; } = string.Empty;
    public string Group { get; set; } = string.Empty;
    public string TitleVi { get; set; } = string.Empty;
    public string TitleEn { get; set; } = string.Empty;
    public double AspectRatio { get; set; } = 1.8;
    public double MinWidthMm { get; set; } = 100.0;
}

public sealed class StandardsAuditIssue
{
    public string RuleId { get; set; } = string.Empty;
    public string LegacyCode { get; set; } = string.Empty;
    public string ModernCode { get; set; } = string.Empty;
    public string Message { get; set; } = string.Empty;
    public bool Fixed { get; set; }
}

public sealed class StandardsAuditReport
{
    public bool Success { get; set; } = true;
    public int IssueCountBefore { get; set; }
    public int AutoFixedCount { get; set; }
    public int IssueCount { get; set; }
    public List<StandardsAuditIssue> Issues { get; set; } = new();
}

public sealed class GeneralNotesInput
{
    public string Id { get; set; } = string.Empty;
    public string Preset { get; set; } = "IndustrialRc"; // TownhouseVilla | HighRiseSeismic | IndustrialRc | PebSteelFactory | DeepBasement
    public string Language { get; set; } = "Bilingual"; // Vietnamese | English | Bilingual
    public string SteelProfile { get; set; } = "Tcvn5575_2024"; // Tcvn5575_2024 | UsAisc360_22
    public string SeismicProfile { get; set; } = "Dcl"; // NonSeismic | Dcl | Dcm | Dch
    public string Paper { get; set; } = "A1";
    public double SheetScale { get; set; } = 100.0;
    public string ProjectName { get; set; } = "DU AN XAY DUNG CONG NGHIEP";
    public string ItemName { get; set; } = "GHI CHU CHUNG KET CAU";
    public List<string> StandardCodes { get; set; } = new();
    public List<string> Notes { get; set; } = new();
    public bool IncludeSketches { get; set; } = true;
    public bool AutoFixLegal { get; set; } = true;
    public double[]? Origin { get; set; }
}

public sealed class GeneralNotesResult
{
    public bool Success { get; set; } = true;
    public string NodKey { get; set; } = string.Empty;
    public string Id { get; set; } = string.Empty;
    public double[] Origin { get; set; } = new[] { 0.0, 0.0 };
    public GeneralNotesInput Document { get; set; } = new();
    public StandardsAuditReport Audit { get; set; } = new();
    public List<string> Handles { get; set; } = new();
}

/// <summary>
/// Clean-room General Notes, TCVN/QCVN 2026 Legal Standards Auditor (auto-upgrade obsolete 2012/1995 codes),
/// and parametric 35-Sketch Structural Detail Generator (<c>SK_BEND_HOOK..SK_STEEL_BOLT</c>) with DWG NOD persistence (<c>GNOTE_&lt;id&gt;</c>).
/// </summary>
public static class GeneralNotesEngine
{
    private const string NodPrefix = "GNOTE_";

    private static readonly JsonSerializerOptions JsonOpts = new()
    {
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        PropertyNameCaseInsensitive = true
    };

    private static readonly (string RuleId, string Legacy, string Modern, string Msg)[] ObsoleteCodeRules =
    {
        ("STD-RC-01", "TCVN 5574:2012", "TCVN 5574:2018", "Tieu chuan BTCT cu TCVN 5574:2012 phai cap nhat sang TCVN 5574:2018."),
        ("STD-RC-02", "TCXDVN 356:2005", "TCVN 5574:2018", "TCXDVN 356:2005 da het hieu luc, thay bang TCVN 5574:2018."),
        ("STD-LOAD-01", "TCVN 2737:1995", "TCVN 2737:2023", "Tai trong va tac dong cu TCVN 2737:1995 phai thay bang TCVN 2737:2023."),
        ("STD-STEEL-01", "TCVN 5575:2012", "TCVN 5575:2024", "Ket cau thep cu TCVN 5575:2012 phai cap nhat sang TCVN 5575:2024."),
        ("STD-SEISMIC-01", "TCVN 9386:2012", "QCVN 02:2022/BXD + TCVN 9386", "Can bo sung dan chieu QCVN 02:2022/BXD cung TCVN 9386.")
    };

    public static object GetPresetsCatalog() => new
    {
        success = true,
        presets = new[] { "TownhouseVilla", "HighRiseSeismic", "IndustrialRc", "PebSteelFactory", "DeepBasement" },
        languages = new[] { "Vietnamese", "English", "Bilingual" },
        papers = new[] { "A3", "A2", "A1", "A0", "Custom" },
        steelProfiles = new[] { "Tcvn5575_2024", "UsAisc360_22" },
        seismicProfiles = new[] { "NonSeismic", "Dcl", "Dcm", "Dch" },
        sketchCount = SketchesCatalog.Count,
        sketches = SketchesCatalog
    };

    public static IReadOnlyList<SketchCatalogItem> SketchesCatalog => new[]
    {
        Sk("SK_BEND_HOOK", "GENERAL", "MOC UON CHUAN 90/135/180 & GOI UON D", "STANDARD 90/135/180 HOOKS & MANDREL D"),
        Sk("SK_REBAR_SPACE", "GENERAL", "KHOANG HO THONG THUY TOI THIEU COT THEP", "MINIMUM CLEAR REBAR SPACING"),
        Sk("SK_LAP_STAGGER", "GENERAL", "NOI CHONG SO LE COT THEP (<=50%, >=1.3 L,lap)", "STAGGERED LAP SPLICING"),
        Sk("SK_COUPLER", "GENERAL", "NOI ONG REN COUPLER (TCVN 13711:2023)", "MECHANICAL COUPLER SPLICE"),
        Sk("SK_PILE_BORED", "FOUNDATION", "LIEN KET DAU COC KHOAN NHOI VAO DAI", "BORED PILE HEAD EMBEDMENT"),
        Sk("SK_PILE_PRECAST", "FOUNDATION", "LIEN KET DAU COC VUONG / PHC VAO DAI", "PRECAST / PHC PILE EMBEDMENT"),
        Sk("SK_FTG_STEP", "FOUNDATION", "MONG GIAT CAP (<=1:2) & DAM MONG", "STEPPED FOUNDATION & GROUND BEAM"),
        Sk("SK_WATERSTOP", "FOUNDATION", "MACH NGUNG THI CONG & PVC WATERSTOP", "CONSTRUCTION JOINTS & WATERSTOP"),
        Sk("SK_COL_ELEV", "COLWALL", "NOI THEP COT DIEN HINH GIUA TANG", "TYPICAL MID-HEIGHT COLUMN SPLICE"),
        Sk("SK_COL_CRANK", "COLWALL", "CO CHAI COT DOI TIET DIEN (<=1:6)", "COLUMN CRANKED BARS (<=1:6)"),
        Sk("SK_COL_ROOF", "COLWALL", "NEO COT THEP DAU COT TANG MAI", "ROOF COLUMN TOP ANCHORAGE"),
        Sk("SK_COL_STARTER", "COLWALL", "THEP CHO CHAN COT TU DAI MONG", "COLUMN STARTER BARS"),
        Sk("SK_COL_SEC11", "COLWALL", "MAT CAT COT 1-1 & DAI KHANG CHAN 135", "COLUMN SEC 1-1 & 135 TIES"),
        Sk("SK_WALL_INT", "COLWALL", "GIAO VACH CHU T, CHU L & DAU TU DO", "SHEAR WALL T / L INTERSECTIONS"),
        Sk("SK_WALL_OPEN", "COLWALL", "GIA CUONG LO MO QUA VACH", "WALL OPENING REINFORCEMENT"),
        Sk("SK_WALL_SLAB", "COLWALL", "LIEN KET VACH LOI - SAN", "CORE WALL - SLAB CONNECTIONS"),
        Sk("SK_BEAM_ZONE", "BEAM", "VUNG CHO PHEP NOI THEP DAM", "PERMITTED BEAM SPLICE ZONES"),
        Sk("SK_BEAM_CONT", "BEAM", "CHI TIET DAM LIEN TUC & CONSOLE", "CONTINUOUS & CANTILEVER BEAM"),
        Sk("SK_BEAM_STEP", "BEAM", "DAM GIAT CAP & DOI CHIEU CAO", "BEAM DEPTH CHANGE & STEP"),
        Sk("SK_BEAM_SEC", "BEAM", "MAT CAT NGANG DAM & 3 LOAI DAI", "BEAM SECTION & 3 STIRRUP TYPES"),
        Sk("SK_BEAM_INT", "BEAM", "GIAO DAM PHU-CHINH & DAI TREO", "BEAM-TO-BEAM HANGER"),
        Sk("SK_BEAM_MEP", "BEAM", "GIA CUONG LO MO MEP XUYEN BUNG DAM", "MEP WEB OPENING IN RC BEAMS"),
        Sk("SK_SLAB_ZONE", "SLAB", "VUNG NOI THEP SAN & CON KE LOP TREN", "SLAB SPLICE ZONES & CHAIRS"),
        Sk("SK_SLAB_TYP", "SLAB", "SAN DIEN HINH, LUOI MAI & CONSOLE", "TYPICAL SLAB & CANTILEVER"),
        Sk("SK_SLAB_OPEN", "SLAB", "GIA CUONG LO MO SAN & QUAT GOC 45", "SLAB OPENING TRIMMING & 45 FAN"),
        Sk("SK_SLAB_STEP", "SLAB", "SAN GIAT CAP & SAN GAY KHUC", "SLAB ELEVATION STEP"),
        Sk("SK_STAIR_CORNER", "SLAB", "CAT CHEO THEP GOC LOM BAN THANG", "STAIR RE-ENTRANT CORNER"),
        Sk("SK_MASONRY", "MASONRY", "LANH TO, BO TRU, GIANG TUONG", "MASONRY LINTEL & STIFFENER"),
        Sk("SK_WALL_DOWEL", "MASONRY", "RAU THEP LIEN KET TUONG XAY", "MASONRY WALL DOWEL BARS"),
        Sk("SK_HOIST_HOOK", "MASONRY", "MOC CAU THANG MAY 60 kN", "ELEVATOR HOIST HOOK 60 kN"),
        Sk("SK_MISC_KERB", "MASONRY", "GO LAN CAN, MUONG THOAT NUOC", "RAILING KERB & DRAIN CHANNEL"),
        Sk("SK_CHEM_ANCHOR", "MASONRY", "KHOAN CAY THEP / BU LONG HOA CHAT", "CHEMICAL ANCHOR / POST-INSTALLED"),
        Sk("SK_STEEL_ANCHOR", "STEEL", "BU LONG NEO & LO BAN DE", "ANCHOR BOLT DETAIL & BASEPLATE"),
        Sk("SK_STEEL_WELD", "STEEL", "MOI HAN GOC & NOI TO HOP SO LE", "WEB-FLANGE WELD & STAGGER SPLICE"),
        Sk("SK_STEEL_BOLT", "STEEL", "BU LONG CUONG DO CAO 8.8/10.9", "HIGH-STRENGTH BOLT CONNECTION")
    };

    private static SketchCatalogItem Sk(string id, string grp, string vi, string en)
        => new() { Id = id, Group = grp, TitleVi = vi, TitleEn = en };

    public static StandardsAuditReport AuditStandards(GeneralNotesInput doc, bool autoFix = false)
    {
        if (doc.StandardCodes.Count == 0)
            PopulateDefaultCodes(doc);

        var report = new StandardsAuditReport();
        for (int i = 0; i < doc.StandardCodes.Count; i++)
        {
            string code = doc.StandardCodes[i];
            foreach (var rule in ObsoleteCodeRules)
            {
                if (code.IndexOf(rule.Legacy, StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    bool didFix = autoFix;
                    if (autoFix)
                        doc.StandardCodes[i] = rule.Modern;

                    report.Issues.Add(new StandardsAuditIssue
                    {
                        RuleId = rule.RuleId,
                        LegacyCode = rule.Legacy,
                        ModernCode = rule.Modern,
                        Message = rule.Msg,
                        Fixed = didFix
                    });
                }
            }
        }

        report.IssueCountBefore = report.Issues.Count;
        report.AutoFixedCount = report.Issues.Count(x => x.Fixed);
        report.IssueCount = report.Issues.Count(x => !x.Fixed);
        return report;
    }

    public static GeneralNotesResult Generate(ICadHostAdapter host, GeneralNotesInput input)
    {
        if (input == null) throw new ArgumentNullException(nameof(input));
        DraftingPrimitivesHelper.SetupDrawingStandard(host, input.SheetScale);

        string id = string.IsNullOrWhiteSpace(input.Id) ? Guid.NewGuid().ToString("D") : input.Id.Trim();
        string nodKey = NodPrefix + id.ToUpperInvariant();
        double[] origin = input.Origin != null && input.Origin.Length >= 2
            ? new[] { input.Origin[0], input.Origin[1] }
            : new[] { 0.0, 0.0 };

        var existing = host.GetNodRecord(nodKey);
        if (existing != null)
        {
            var prev = TryDeserialize<GeneralNotesResult>(existing.PayloadJson);
            if (prev != null)
            {
                if (prev.Handles.Count > 0) host.DeleteEntities(prev.Handles);
                if (input.Origin == null && prev.Origin.Length >= 2) origin = prev.Origin;
            }
        }

        if (input.StandardCodes.Count == 0) PopulateDefaultCodes(input);
        var audit = AuditStandards(input, input.AutoFixLegal);
        if (input.Notes.Count == 0) PopulateDefaultNotes(input);

        var handles = new List<string>();
        var frame = DraftingPrimitivesHelper.InsertTitleBlock(host, new TitleBlockInput
        {
            Paper = input.Paper,
            SheetScale = input.SheetScale,
            Origin = origin,
            ProjectName = input.ProjectName,
            ItemName = $"{input.ItemName} ({input.Preset} / {input.Language})",
            DrawingCode = "KC-00"
        });
        handles.AddRange(frame.Handles);

        double sc = Math.Max(1.0, input.SheetScale);
        double curX = frame.InnerMin[0] + 10 * sc;
        double curY = frame.InnerMax[1] - 10 * sc;
        handles.Add(host.DrawText(new[] { curX, curY }, $"GHI CHU CHUNG ({input.Preset} - {input.SeismicProfile})", 4.0 * sc, 0, "ZOFIT_TITLE"));

        double lineStep = 5.0 * sc;
        for (int i = 0; i < input.StandardCodes.Count; i++)
        {
            curY -= lineStep;
            handles.Add(host.DrawText(new[] { curX, curY }, $"  - {input.StandardCodes[i]}", 2.5 * sc, 0, "ZOFIT_TEXT"));
        }
        foreach (string note in input.Notes)
        {
            curY -= lineStep;
            handles.Add(host.DrawText(new[] { curX, curY }, note, 2.5 * sc, 0, "ZOFIT_TEXT"));
        }

        if (input.IncludeSketches)
        {
            double skBaseX = frame.InnerMin[0] + 240 * sc;
            double skTopY = frame.InnerMax[1] - 12 * sc;
            double cellW = 110 * sc;
            double cellH = 65 * sc;
            for (int idx = 0; idx < SketchesCatalog.Count; idx++)
            {
                var sk = SketchesCatalog[idx];
                int col = idx % 5;
                int row = idx / 5;
                double sx = skBaseX + col * (cellW + 8 * sc);
                double sy = skTopY - row * (cellH + 8 * sc);
                handles.Add(host.DrawRectangle(new[] { sx, sy - cellH }, new[] { sx + cellW, sy }, 0, "ZOFIT_CONC"));
                handles.Add(host.DrawLine(new[] { sx + 10 * sc, sy - cellH * 0.5 }, new[] { sx + cellW - 10 * sc, sy - cellH * 0.5 }, "ZOFIT_REBAR"));
                string title = string.Equals(input.Language, "English", StringComparison.OrdinalIgnoreCase) ? sk.TitleEn : sk.TitleVi;
                handles.Add(host.DrawText(new[] { sx + 4 * sc, sy - 6 * sc }, $"{sk.Id}: {title}", 2.0 * sc, 0, "ZOFIT_TEXT"));
            }
        }

        var result = new GeneralNotesResult
        {
            NodKey = nodKey,
            Id = id,
            Origin = origin,
            Document = input,
            Audit = audit,
            Handles = handles
        };
        host.SaveNodRecord(nodKey, JsonSerializer.Serialize(result, JsonOpts));
        return result;
    }

    public static List<GeneralNotesResult> List(ICadHostAdapter host)
    {
        var list = new List<GeneralNotesResult>();
        foreach (var rec in host.ListNodRecords(NodPrefix))
        {
            var item = TryDeserialize<GeneralNotesResult>(rec.PayloadJson);
            if (item != null) list.Add(item);
        }
        return list;
    }

    public static GeneralNotesResult? Get(ICadHostAdapter host, string id)
    {
        var rec = host.GetNodRecord(NodPrefix + id.Trim().ToUpperInvariant());
        return rec != null ? TryDeserialize<GeneralNotesResult>(rec.PayloadJson) : null;
    }

    private static void PopulateDefaultCodes(GeneralNotesInput doc)
    {
        doc.StandardCodes.Add("TCVN 5574:2018 - Ket cau be tong va be tong cot thep");
        doc.StandardCodes.Add("TCVN 2737:2023 - Tai trong va tac dong");
        doc.StandardCodes.Add(string.Equals(doc.SteelProfile, "UsAisc360_22", StringComparison.OrdinalIgnoreCase)
            ? "ANSI/AISC 360-22 - Specification for Structural Steel Buildings"
            : "TCVN 5575:2024 - Ket cau thep - Tieu chuan thiet ke");
        doc.StandardCodes.Add("TCVN 13711:2023 - Noi thep bang ong ren co khi Coupler");
        doc.StandardCodes.Add("TCVN 9386 / QCVN 02:2022/BXD - Thiet ke chiu dong dat");
    }

    private static void PopulateDefaultNotes(GeneralNotesInput doc)
    {
        doc.Notes.Add("1. Vat lieu: Be tong cap ben chiu nen B25..B35; thep CB400-V / CB300-V / CB240-T.");
        doc.Notes.Add("2. Noi chong so le <= 50% tai mot mat cat; thep D >= 20 uu tien noi Coupler theo TCVN 13711:2023.");
        doc.Notes.Add("3. Lop bao ve toi thieu: Mong 50mm (co BT lot), Cot/Dam 25-30mm, San/Vach 20-25mm.");
    }

    private static T? TryDeserialize<T>(string json) where T : class
    {
        try { return JsonSerializer.Deserialize<T>(json, JsonOpts); }
        catch { return null; }
    }
}
