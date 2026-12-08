using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;

namespace ZOfit.Cad.Core.Structural;

public sealed class SlabRecognizeOptions
{
    public string FloorMark { get; set; } = "S1";
    public string LevelName { get; set; } = "Tang 2";
    public double DefaultThicknessMm { get; set; } = 120.0;
    public double MinPanelAreaMm2 { get; set; } = 500000.0; // >= 0.5 m2 -> panel; smaller closed poly inside -> opening
}

public sealed class RecognizedOpeningInfo
{
    public string Handle { get; set; } = string.Empty;
    public double WidthMm { get; set; }
    public double HeightMm { get; set; }
    public string Tier { get; set; } = "MediumTrim"; // SmallMep <= 300 | MediumTrim <= 1000 | LargeFramed > 1000
}

public sealed class SlabRecognizeResult
{
    public bool Success { get; set; } = true;
    public SlabCheckInput RecognizedSlab { get; set; } = new();
    public List<RecognizedOpeningInfo> Openings { get; set; } = new();
    public List<string> Messages { get; set; } = new();
}

/// <summary>
/// Clean-room structural slab plan recognizer converting raw CAD entities
/// (<c>LWPOLYLINE</c> closed loops + <c>TEXT/MTEXT</c> thickness/label tokens) into <see cref="SlabCheckInput"/>.
/// </summary>
public static class SlabPlanRecognizer
{
    private static readonly Regex ThicknessTextRegex = new(@"(?:h|t|hs|day)\s*=?\s*(?<th>\d{2,3})", RegexOptions.IgnoreCase | RegexOptions.Compiled);

    public static SlabRecognizeResult Recognize(
        IReadOnlyList<CadEntityItem> entities,
        IReadOnlyList<CadInspectedEntity> inspected,
        SlabRecognizeOptions? opts = null)
    {
        var options = opts ?? new SlabRecognizeOptions();
        var slab = new SlabCheckInput { Mark = options.FloorMark };
        var result = new SlabRecognizeResult { RecognizedSlab = slab };

        var closedLoops = new List<(CadInspectedEntity Insp, double MinX, double MinY, double MaxX, double MaxY, double W, double H, double Area)>();
        foreach (var insp in inspected)
        {
            if (!insp.Closed && insp.Area <= 0) continue;
            if (insp.Vertices.Count < 3) continue;

            double minX = insp.Vertices.Min(v => v[0]);
            double maxX = insp.Vertices.Max(v => v[0]);
            double minY = insp.Vertices.Min(v => v[1]);
            double maxY = insp.Vertices.Max(v => v[1]);
            double w = Math.Max(1.0, maxX - minX);
            double h = Math.Max(1.0, maxY - minY);
            double area = insp.Area > 0 ? insp.Area : w * h;
            closedLoops.Add((insp, minX, minY, maxX, maxY, w, h, area));
        }

        // Order descending by area: largest loops are slab panels, smaller enclosed loops are openings
        var ordered = closedLoops.OrderByDescending(x => x.Area).ToList();
        var texts = entities.Where(e => !string.IsNullOrWhiteSpace(e.Text) && e.Position != null && e.Position.Length >= 2).ToList();
        var acceptedPanels = new List<(double MinX, double MinY, double MaxX, double MaxY)>();

        int panelIdx = 1;
        foreach (var loop in ordered)
        {
            bool insideExistingPanel = acceptedPanels.Any(p =>
                loop.MinX >= p.MinX - 1.0 && loop.MaxX <= p.MaxX + 1.0 &&
                loop.MinY >= p.MinY - 1.0 && loop.MaxY <= p.MaxY + 1.0);

            if (insideExistingPanel && loop.Area < options.MinPanelAreaMm2 * 4)
            {
                double maxDim = Math.Max(loop.W, loop.H);
                string tier = maxDim <= 300 ? "SmallMep" : (maxDim <= 1000 ? "MediumTrim" : "LargeFramed");
                slab.Openings.Add(new SlabOpeningInput { WidthMm = Math.Round(loop.W, 0), HeightMm = Math.Round(loop.H, 0) });
                result.Openings.Add(new RecognizedOpeningInfo
                {
                    Handle = loop.Insp.Handle,
                    WidthMm = Math.Round(loop.W, 0),
                    HeightMm = Math.Round(loop.H, 0),
                    Tier = tier
                });
                continue;
            }

            if (loop.Area < options.MinPanelAreaMm2) continue;

            // Find text labels located inside this loop
            var innerTexts = texts.Where(t =>
                t.Position![0] >= loop.MinX && t.Position[0] <= loop.MaxX &&
                t.Position[1] >= loop.MinY && t.Position[1] <= loop.MaxY).ToList();

            double thk = options.DefaultThicknessMm;
            string mark = $"{options.FloorMark}-{panelIdx++}";
            bool isCantilever = false;

            foreach (var txt in innerTexts)
            {
                string upper = txt.Text.Trim().ToUpperInvariant();
                if (upper.Contains("BC") || upper.Contains("CAN")) isCantilever = true;
                var mThk = ThicknessTextRegex.Match(txt.Text);
                if (mThk.Success && double.TryParse(mThk.Groups["th"].Value, NumberStyles.Any, CultureInfo.InvariantCulture, out double parsedThk))
                    thk = parsedThk;
                if (upper.StartsWith("S") || upper.StartsWith("WC") || upper.StartsWith("BC"))
                {
                    string tok = txt.Text.Trim().Split(' ')[0];
                    if (tok.Length <= 10) mark = tok;
                }
            }

            slab.Panels.Add(new SlabPanelInput
            {
                Mark = mark,
                WidthMm = Math.Round(loop.W, 0),
                HeightMm = Math.Round(loop.H, 0),
                ThicknessMm = thk,
                IsCantilever = isCantilever
            });
            acceptedPanels.Add((loop.MinX, loop.MinY, loop.MaxX, loop.MaxY));
        }

        result.Messages.Add($"Nhan dien {slab.Panels.Count} o san va {slab.Openings.Count} lo mo tu mat bang CAD.");
        return result;
    }
}
