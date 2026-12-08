using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace ZOfit.Cad.Core.Structural;

public sealed class TitleBlockInput
{
    public string Paper { get; set; } = "A1";
    public double SheetScale { get; set; } = 100.0;
    public double[] Origin { get; set; } = new[] { 0.0, 0.0 };
    public string Company { get; set; } = "zOfit QS Pro";
    public string ProjectName { get; set; } = "CONG TRINH KET CAU BTCT";
    public string ItemName { get; set; } = "BAN VE TRIỂN KHAI KET CAU";
    public string DrawingCode { get; set; } = "KC-01";
}

public sealed class TitleBlockResult
{
    public bool Success { get; set; } = true;
    public string Paper { get; set; } = "A1";
    public double SheetScale { get; set; }
    public double[] Min { get; set; } = new[] { 0.0, 0.0 };
    public double[] Max { get; set; } = new[] { 84100.0, 59400.0 };
    public double[] InnerMin { get; set; } = new[] { 2000.0, 1000.0 };
    public double[] InnerMax { get; set; } = new[] { 83100.0, 58400.0 };
    public List<string> Handles { get; set; } = new();
}

public sealed class GridAxesInput
{
    public double[] Origin { get; set; } = new[] { 0.0, 0.0 };
    public double SheetScale { get; set; } = 100.0;
    public List<double> XCoords { get; set; } = new();
    public List<double> YCoords { get; set; } = new();
    public List<string> XLabels { get; set; } = new();
    public List<string> YLabels { get; set; } = new();
    public bool DrawDimensions { get; set; } = true;
}

public sealed class RcSectionBarGroup
{
    public int Count { get; set; } = 2;
    public double Dia { get; set; } = 20;
    public string Mark { get; set; } = "1";
    public int Row { get; set; } = 1;
}

public sealed class RcSectionDrawInput
{
    public double[] Position { get; set; } = new[] { 0.0, 0.0 };
    public double Scale { get; set; } = 20.0;
    public string Name { get; set; } = "1-1";
    public string Shape { get; set; } = "rect";
    public double WidthMm { get; set; } = 300;
    public double HeightMm { get; set; } = 600;
    public double DiameterMm { get; set; } = 500;
    public double CoverMm { get; set; } = 25;
    public double StirrupDia { get; set; } = 8;
    public double StirrupSpacing { get; set; } = 150;
    public List<RcSectionBarGroup> TopBars { get; set; } = new();
    public List<RcSectionBarGroup> BottomBars { get; set; } = new();
    public int SideBarsPerFace { get; set; }
    public double SideBarDia { get; set; } = 12;
}

/// <summary>
/// Clean-room drafting helpers generating standard TCVN CAD layers, title blocks (A0..A4),
/// structural grid axes with scaled bubbles, RC cross-sections, and BBS tables via <see cref="ICadHostAdapter"/>.
/// </summary>
public static class DraftingPrimitivesHelper
{
    private static readonly (string Name, int ColorIndex)[] StandardLayers =
    {
        ("ZOFIT_AXIS", 8),
        ("ZOFIT_COL", 3),
        ("ZOFIT_WALL", 4),
        ("ZOFIT_BEAM", 2),
        ("ZOFIT_SLAB", 6),
        ("ZOFIT_OPEN", 1),
        ("ZOFIT_CONC", 7),
        ("ZOFIT_REBAR", 1),
        ("ZOFIT_STIR", 5),
        ("ZOFIT_DIM", 8),
        ("ZOFIT_TEXT", 7),
        ("ZOFIT_TITLE", 7),
        ("ZOFIT_HATCH", 9),
        ("ZOFIT_PILE", 3),
        ("ZOFIT_CAP", 4),
        ("ZOFIT_LEAN", 8),
        ("ZOFIT_FRAME", 7),
        ("ZOFIT_MANUAL", 30)
    };

    public static List<string> SetupDrawingStandard(ICadHostAdapter host, double sheetScale = 100.0)
    {
        var created = new List<string>();
        foreach (var (name, color) in StandardLayers)
        {
            if (host.CreateLayer(name, color))
                created.Add(name);
        }
        host.SetActiveLayer("ZOFIT_TEXT");
        return created;
    }

    public static (double WidthMm, double HeightMm) GetPaperSizeMm(string? paper)
    {
        switch ((paper ?? "A1").Trim().ToUpperInvariant())
        {
            case "A0": return (1189.0, 841.0);
            case "A1": return (841.0, 594.0);
            case "A2": return (594.0, 420.0);
            case "A4": return (297.0, 210.0);
            default: return (420.0, 297.0); // A3 default fallback
        }
    }

    public static TitleBlockResult InsertTitleBlock(ICadHostAdapter host, TitleBlockInput input)
    {
        SetupDrawingStandard(host, input.SheetScale);
        var (pw, ph) = GetPaperSizeMm(input.Paper);
        double sc = Math.Max(1.0, input.SheetScale);
        double x0 = input.Origin.Length > 0 ? input.Origin[0] : 0.0;
        double y0 = input.Origin.Length > 1 ? input.Origin[1] : 0.0;
        double w = pw * sc;
        double h = ph * sc;

        var handles = new List<string>
        {
            host.DrawRectangle(new[] { x0, y0 }, new[] { x0 + w, y0 + h }, 0, "ZOFIT_FRAME"),
            host.DrawRectangle(new[] { x0 + 20 * sc, y0 + 10 * sc }, new[] { x0 + w - 10 * sc, y0 + h - 10 * sc }, 0.35 * sc, "ZOFIT_FRAME")
        };

        double tbW = 185 * sc;
        double tbH = 50 * sc;
        double tbX = x0 + w - 10 * sc - tbW;
        double tbY = y0 + 10 * sc + tbH;
        handles.Add(host.DrawTable(
            new[] { tbX, tbY },
            input.Company,
            new[] { "CONG TRINH", "TEN BAN VE", "SO HIEU", "TY LE" },
            new[]
            {
                new[] { input.ProjectName, input.ItemName, input.DrawingCode, $"1/{sc:0}" }
            },
            rowHeight: 12 * sc,
            columnWidth: tbW / 4.0,
            textHeight: 2.5 * sc,
            layer: "ZOFIT_TITLE"));

        return new TitleBlockResult
        {
            Paper = (input.Paper ?? "A1").ToUpperInvariant(),
            SheetScale = sc,
            Min = new[] { x0, y0 },
            Max = new[] { x0 + w, y0 + h },
            InnerMin = new[] { x0 + 25 * sc, y0 + 15 * sc },
            InnerMax = new[] { x0 + w - 15 * sc, y0 + h - 15 * sc },
            Handles = handles
        };
    }

    public static List<string> DrawGridAxes(ICadHostAdapter host, GridAxesInput input)
    {
        SetupDrawingStandard(host, input.SheetScale);
        double sc = Math.Max(1.0, input.SheetScale);
        double ox = input.Origin.Length > 0 ? input.Origin[0] : 0.0;
        double oy = input.Origin.Length > 1 ? input.Origin[1] : 0.0;
        var xs = input.XCoords.Count > 0 ? input.XCoords : new List<double> { 0, 5000, 10000 };
        var ys = input.YCoords.Count > 0 ? input.YCoords : new List<double> { 0, 5000 };

        double minX = xs.Min() - 20 * sc;
        double maxX = xs.Max() + 20 * sc;
        double minY = ys.Min() - 20 * sc;
        double maxY = ys.Max() + 20 * sc;
        double bubbleR = 4.0 * sc;
        double txtH = 3.0 * sc;

        var handles = new List<string>();
        for (int i = 0; i < xs.Count; i++)
        {
            double x = ox + xs[i];
            string lbl = i < input.XLabels.Count ? input.XLabels[i] : (i + 1).ToString(CultureInfo.InvariantCulture);
            handles.Add(host.DrawLine(new[] { x, oy + minY }, new[] { x, oy + maxY }, "ZOFIT_AXIS"));
            handles.Add(host.DrawCircle(new[] { x, oy + minY - bubbleR }, bubbleR, "ZOFIT_AXIS"));
            handles.Add(host.DrawText(new[] { x - txtH * 0.4, oy + minY - bubbleR - txtH * 0.5 }, lbl, txtH, 0, "ZOFIT_TEXT"));
            if (input.DrawDimensions && i > 0)
            {
                handles.Add(host.DrawDimension(new[] { ox + xs[i - 1], oy + minY }, new[] { x, oy + minY }, -6 * sc, null, "ZOFIT_DIM"));
            }
        }

        for (int j = 0; j < ys.Count; j++)
        {
            double y = oy + ys[j];
            string lbl = j < input.YLabels.Count ? input.YLabels[j] : ((char)('A' + (j % 26))).ToString();
            handles.Add(host.DrawLine(new[] { ox + minX, y }, new[] { ox + maxX, y }, "ZOFIT_AXIS"));
            handles.Add(host.DrawCircle(new[] { ox + minX - bubbleR, y }, bubbleR, "ZOFIT_AXIS"));
            handles.Add(host.DrawText(new[] { ox + minX - bubbleR - txtH * 0.4, y - txtH * 0.5 }, lbl, txtH, 0, "ZOFIT_TEXT"));
            if (input.DrawDimensions && j > 0)
            {
                handles.Add(host.DrawDimension(new[] { ox + minX, oy + ys[j - 1] }, new[] { ox + minX, y }, 6 * sc, null, "ZOFIT_DIM"));
            }
        }

        if (input.DrawDimensions && xs.Count >= 2)
            handles.Add(host.DrawDimension(new[] { ox + xs.First(), oy + minY }, new[] { ox + xs.Last(), oy + minY }, -14 * sc, null, "ZOFIT_DIM"));
        if (input.DrawDimensions && ys.Count >= 2)
            handles.Add(host.DrawDimension(new[] { ox + minX, oy + ys.First() }, new[] { ox + minX, oy + ys.Last() }, 14 * sc, null, "ZOFIT_DIM"));

        return handles;
    }

    public static List<string> DrawRcSection(ICadHostAdapter host, RcSectionDrawInput input)
    {
        SetupDrawingStandard(host, input.Scale);
        double cx = input.Position.Length > 0 ? input.Position[0] : 0.0;
        double cy = input.Position.Length > 1 ? input.Position[1] : 0.0;
        double txtH = Math.Max(45.0, 2.5 * input.Scale);
        var handles = new List<string>();

        if (string.Equals(input.Shape, "circle", StringComparison.OrdinalIgnoreCase))
        {
            double r = Math.Max(50.0, input.DiameterMm * 0.5);
            double rStir = Math.Max(25.0, r - input.CoverMm);
            handles.Add(host.DrawCircle(new[] { cx, cy }, r, "ZOFIT_CONC"));
            handles.Add(host.DrawCircle(new[] { cx, cy }, rStir, "ZOFIT_STIR"));
            int totalBars = Math.Max(4, input.TopBars.Sum(g => g.Count) + input.BottomBars.Sum(g => g.Count));
            double barR = Math.Max(8.0, (input.TopBars.FirstOrDefault()?.Dia ?? 20) * 0.5);
            for (int i = 0; i < totalBars; i++)
            {
                double ang = (2.0 * Math.PI * i) / totalBars;
                handles.Add(host.DrawCircle(new[] { cx + (rStir - barR) * Math.Cos(ang), cy + (rStir - barR) * Math.Sin(ang) }, barR, "ZOFIT_REBAR"));
            }
            handles.Add(host.DrawText(new[] { cx - r, cy - r - txtH * 2.2 }, $"MCN {input.Name} (D{input.DiameterMm:0}, d{input.StirrupDia:0}a{input.StirrupSpacing:0})", txtH, 0, "ZOFIT_TEXT"));
            return handles;
        }

        double x0 = cx - input.WidthMm * 0.5;
        double y0 = cy - input.HeightMm * 0.5;
        double x1 = cx + input.WidthMm * 0.5;
        double y1 = cy + input.HeightMm * 0.5;
        handles.Add(host.DrawRectangle(new[] { x0, y0 }, new[] { x1, y1 }, 0, "ZOFIT_CONC"));
        handles.Add(host.DrawRectangle(new[] { x0 + input.CoverMm, y0 + input.CoverMm }, new[] { x1 - input.CoverMm, y1 - input.CoverMm }, 0, "ZOFIT_STIR"));

        DrawBarRow(host, handles, input.TopBars, x0 + input.CoverMm + 15, x1 - input.CoverMm - 15, y1 - input.CoverMm - 15, -1);
        DrawBarRow(host, handles, input.BottomBars, x0 + input.CoverMm + 15, x1 - input.CoverMm - 15, y0 + input.CoverMm + 15, 1);

        if (input.SideBarsPerFace > 0)
        {
            double barR = Math.Max(5.0, input.SideBarDia * 0.5);
            for (int k = 1; k <= input.SideBarsPerFace; k++)
            {
                double sy = y0 + (input.HeightMm * k) / (input.SideBarsPerFace + 1);
                handles.Add(host.DrawCircle(new[] { x0 + input.CoverMm + barR + 4, sy }, barR, "ZOFIT_REBAR"));
                handles.Add(host.DrawCircle(new[] { x1 - input.CoverMm - barR - 4, sy }, barR, "ZOFIT_REBAR"));
            }
        }

        handles.Add(host.DrawDimension(new[] { x0, y0 }, new[] { x1, y0 }, -input.Scale * 6, null, "ZOFIT_DIM"));
        handles.Add(host.DrawDimension(new[] { x1, y0 }, new[] { x1, y1 }, -input.Scale * 6, null, "ZOFIT_DIM"));
        handles.Add(host.DrawText(new[] { x0, y0 - txtH * 4.5 }, $"MCN {input.Name} ({input.WidthMm:0}x{input.HeightMm:0})", txtH, 0, "ZOFIT_TEXT"));
        return handles;
    }

    private static void DrawBarRow(ICadHostAdapter host, List<string> handles, List<RcSectionBarGroup> groups, double minX, double maxX, double startY, int dirY)
    {
        for (int gIdx = 0; gIdx < groups.Count; gIdx++)
        {
            var g = groups[gIdx];
            int n = Math.Max(1, g.Count);
            double barR = Math.Max(6.0, g.Dia * 0.5);
            double y = startY + dirY * (Math.Max(0, g.Row - 1) * Math.Max(30.0, g.Dia * 2.0));
            for (int i = 0; i < n; i++)
            {
                double t = n == 1 ? 0.5 : (double)i / (n - 1);
                double x = minX + t * (maxX - minX);
                handles.Add(host.DrawCircle(new[] { x, y }, barR, "ZOFIT_REBAR"));
            }
        }
    }

    public static string DrawRebarScheduleTable(
        ICadHostAdapter host,
        double[] position,
        string title,
        IReadOnlyList<StructuralRebarItem> items,
        double sheetScale = 50.0)
    {
        SetupDrawingStandard(host, sheetScale);
        var headers = new[] { "SH", "Hinh (zOfit)", "Quy cach", "D (mm)", "L (mm)", "SL/CK", "So CK", "KL (kg)" };
        var rows = new List<IReadOnlyList<string>>();
        foreach (var it in items)
        {
            rows.Add(new[]
            {
                it.Mark,
                it.ShapeCode,
                it.Dims,
                it.Dia.ToString("0.#", CultureInfo.InvariantCulture),
                it.LengthMm.ToString("0", CultureInfo.InvariantCulture),
                it.CountPerMember.ToString(CultureInfo.InvariantCulture),
                it.MemberCount.ToString(CultureInfo.InvariantCulture),
                it.WeightKg.ToString("0.00", CultureInfo.InvariantCulture)
            });
        }
        double totalKg = items.Sum(i => i.WeightKg);
        rows.Add(new[] { "", "TONG CONG", "", "", "", "", "", totalKg.ToString("0.00", CultureInfo.InvariantCulture) });

        double sc = Math.Max(1.0, sheetScale);
        return host.DrawTable(position, title, headers, rows, 8 * sc, 24 * sc, 2.5 * sc, "ZOFIT_TEXT");
    }
}
