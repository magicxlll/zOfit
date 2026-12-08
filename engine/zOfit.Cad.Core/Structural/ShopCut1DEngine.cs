using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace ZOfit.Cad.Core.Structural;

public sealed class ShopCut1DInput
{
    public string ElementMark { get; set; } = "ALL";
    public double StockLengthMm { get; set; } = 11700.0;
    public double CouplerMinDiaMm { get; set; } = 20.0;
    public double LapFactorD { get; set; } = 40.0;
    public List<StructuralRebarItem> Items { get; set; } = new();
}

public sealed class ShopCutPattern
{
    public int StockBarIndex { get; set; }
    public List<double> SegmentLengthsMm { get; set; } = new();
    public double UsedMm { get; set; }
    public double WasteMm { get; set; }
}

public sealed class ShopCutDiaSummary
{
    public double Dia { get; set; }
    public int StockBarCount { get; set; }
    public double TotalDemandMm { get; set; }
    public double TotalStockMm { get; set; }
    public double WastePercent { get; set; }
    public int CouplerCount { get; set; }
    public int LapSpliceCount { get; set; }
    public List<ShopCutPattern> Patterns { get; set; } = new();
}

public sealed class ShopCut1DResult
{
    public string ElementMark { get; set; } = "ALL";
    public double StockLengthMm { get; set; } = 11700.0;
    public int TotalStockBars { get; set; }
    public int TotalCouplers { get; set; }
    public int TotalLapSplices { get; set; }
    public double OverallWastePercent { get; set; }
    public List<ShopCutDiaSummary> ByDiameter { get; set; } = new();
}

/// <summary>
/// First-Fit-Decreasing (FFD) 1D steel bar cutting optimizer supporting 11.7m/12m stock lengths,
/// automatic coupler split (<c>D &gt;= CouplerMinDiaMm</c>) and staggered lap splice (<c>40*D</c>).
/// </summary>
public static class ShopCut1DEngine
{
    public static ShopCut1DResult Optimize(ShopCut1DInput input)
    {
        double stockLen = input.StockLengthMm > 1000 ? input.StockLengthMm : 11700.0;
        var res = new ShopCut1DResult
        {
            ElementMark = input.ElementMark,
            StockLengthMm = stockLen
        };

        var byDia = new Dictionary<double, List<double>>();
        var couplerByDia = new Dictionary<double, int>();
        var lapByDia = new Dictionary<double, int>();

        foreach (var item in input.Items)
        {
            int qty = Math.Max(1, item.CountPerMember) * Math.Max(1, item.MemberCount);
            if (item.LengthMm <= 0 || item.Dia <= 0) continue;

            if (!byDia.TryGetValue(item.Dia, out var segList))
            {
                segList = new List<double>();
                byDia[item.Dia] = segList;
                couplerByDia[item.Dia] = 0;
                lapByDia[item.Dia] = 0;
            }

            bool useCoupler = item.Dia >= input.CouplerMinDiaMm;
            double lapMm = useCoupler ? 0.0 : input.LapFactorD * item.Dia;

            for (int q = 0; q < qty; q++)
            {
                if (item.LengthMm <= stockLen)
                {
                    segList.Add(Math.Round(item.LengthMm, 0));
                }
                else
                {
                    double remaining = item.LengthMm;
                    int joints = 0;
                    while (remaining > stockLen)
                    {
                        double cut = stockLen;
                        segList.Add(cut);
                        remaining = remaining - cut + lapMm;
                        joints++;
                    }
                    if (remaining > 0) segList.Add(Math.Round(remaining, 0));
                    if (useCoupler) couplerByDia[item.Dia] += joints;
                    else lapByDia[item.Dia] += joints;
                }
            }
        }

        double grandDemand = 0;
        double grandStock = 0;

        foreach (var dia in byDia.Keys.OrderBy(d => d))
        {
            var segs = byDia[dia].OrderByDescending(s => s).ToList();
            var bins = new List<List<double>>();
            var binUsed = new List<double>();

            foreach (double len in segs)
            {
                bool placed = false;
                for (int b = 0; b < bins.Count; b++)
                {
                    if (binUsed[b] + len <= stockLen + 0.001)
                    {
                        bins[b].Add(len);
                        binUsed[b] += len;
                        placed = true;
                        break;
                    }
                }
                if (!placed)
                {
                    bins.Add(new List<double> { len });
                    binUsed.Add(len);
                }
            }

            double diaDemand = segs.Sum();
            double diaStock = bins.Count * stockLen;
            double wastePct = diaStock > 0 ? Math.Round(((diaStock - diaDemand) / diaStock) * 100.0, 2) : 0;

            var patterns = new List<ShopCutPattern>();
            for (int b = 0; b < bins.Count; b++)
            {
                patterns.Add(new ShopCutPattern
                {
                    StockBarIndex = b + 1,
                    SegmentLengthsMm = bins[b],
                    UsedMm = Math.Round(binUsed[b], 0),
                    WasteMm = Math.Round(stockLen - binUsed[b], 0)
                });
            }

            var diaSummary = new ShopCutDiaSummary
            {
                Dia = dia,
                StockBarCount = bins.Count,
                TotalDemandMm = Math.Round(diaDemand, 0),
                TotalStockMm = Math.Round(diaStock, 0),
                WastePercent = wastePct,
                CouplerCount = couplerByDia[dia],
                LapSpliceCount = lapByDia[dia],
                Patterns = patterns
            };

            res.ByDiameter.Add(diaSummary);
            res.TotalStockBars += diaSummary.StockBarCount;
            res.TotalCouplers += diaSummary.CouplerCount;
            res.TotalLapSplices += diaSummary.LapSpliceCount;
            grandDemand += diaDemand;
            grandStock += diaStock;
        }

        res.OverallWastePercent = grandStock > 0 ? Math.Round(((grandStock - grandDemand) / grandStock) * 100.0, 2) : 0;
        return res;
    }

    public static string DrawCuttingSchedule(ICadHostAdapter host, double[] position, ShopCut1DResult res, double sheetScale = 50.0)
    {
        DraftingPrimitivesHelper.SetupDrawingStandard(host, sheetScale);
        var headers = new[] { "Duong kinh", "So cay 11.7m", "Chieu dai dung (m)", "Hao hut (%)", "Coupler", "Noi chong" };
        var rows = res.ByDiameter.Select(d => (IReadOnlyList<string>)new[]
        {
            $"D{d.Dia:0}",
            d.StockBarCount.ToString(CultureInfo.InvariantCulture),
            (d.TotalDemandMm / 1000.0).ToString("0.00", CultureInfo.InvariantCulture),
            d.WastePercent.ToString("0.00", CultureInfo.InvariantCulture) + "%",
            d.CouplerCount.ToString(CultureInfo.InvariantCulture),
            d.LapSpliceCount.ToString(CultureInfo.InvariantCulture)
        }).ToList();

        double sc = Math.Max(1.0, sheetScale);
        return host.DrawTable(
            position,
            $"TOI UU CAT THEP 1D ({res.ElementMark} - {res.StockLengthMm:0} mm)",
            headers,
            rows,
            8 * sc,
            26 * sc,
            2.5 * sc,
            "ZOFIT_TEXT");
    }
}
