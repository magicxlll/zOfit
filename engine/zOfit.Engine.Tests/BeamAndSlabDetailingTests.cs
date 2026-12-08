using System;
using System.Collections.Generic;
using System.Linq;
using Xunit;
using ZOfit.Cad.Core;
using ZOfit.Cad.Core.Structural;

namespace ZOfit.Engine.Tests;

public class BeamAndSlabDetailingTests
{
    [Fact]
    public void BeamScenarioCatalog_Covers_All_10_Golden_Scenarios_And_Redraws_InPlace()
    {
        var host = new InMemoryMockCadHost();
        var scenarios = BeamScenarioCatalog.ListScenarios();
        Assert.Equal(10, scenarios.Count);

        foreach (var sc in scenarios)
        {
            var input = BeamScenarioCatalog.BuildScenario(sc.Id);
            var res = BeamDetailingEngine.DetailBeam(host, input);
            Assert.True(res.Success, $"{sc.Id} failed");
            Assert.NotEmpty(res.Handles);
            Assert.True(res.CheckResult.ConcreteM3 > 0);
            Assert.NotEmpty(res.CheckResult.Schedule);
        }

        // Verify NOD CRUD + in-place redraw preserves original origin and removes stale handles
        var sc01 = BeamScenarioCatalog.BuildScenario("SC01");
        sc01.Position = new[] { 10000.0, 20000.0 };
        var first = BeamDetailingEngine.DetailBeam(host, sc01);
        int countAfterFirst = host.GetDrawingInfo().ModelEntityCount;

        sc01.Position = null;
        sc01.HeightMm = 600;
        var second = BeamDetailingEngine.DetailBeam(host, sc01);
        Assert.Equal(10000.0, second.Origin[0], 3);
        Assert.Equal(20000.0, second.Origin[1], 3);
        Assert.NotEqual(first.Handles[0], second.Handles[0]);
        Assert.NotNull(BeamDetailingEngine.GetBeam(host, "D1"));
        Assert.True(BeamDetailingEngine.ListBeams(host).Count >= 10);
        Assert.True(BeamDetailingEngine.DeleteBeam(host, "D1"));
        Assert.Null(BeamDetailingEngine.GetBeam(host, "D1"));
        Assert.True(countAfterFirst > 0);
    }

    [Fact]
    public void SlabScenarioCatalog_Covers_All_26_Scenarios_Across_5_Groups()
    {
        var host = new InMemoryMockCadHost();
        var all = SlabScenarioCatalog.ListScenarios();
        Assert.Equal(26, all.Count);
        Assert.Equal(5, all.Select(x => x.Group).Distinct().Count());

        foreach (var sc in all)
        {
            var input = SlabScenarioCatalog.BuildScenario(sc.Code);
            var res = SlabDetailingEngine.DetailSlab(host, input);
            Assert.True(res.Success);
            Assert.NotEmpty(res.Handles);
            Assert.NotEmpty(res.CheckResult.Schedule);
            if (sc.Code == "SL-25")
            {
                Assert.NotNull(res.ShopCut);
                Assert.True(res.ShopCut!.TotalCouplers + res.ShopCut.TotalLapSplices > 0);
            }
            if (sc.Code == "SL-26")
            {
                Assert.Contains(res.CheckResult.Issues, i => i.Code == "W02");
                Assert.Contains(res.CheckResult.Issues, i => i.Code == "W04");
            }
        }

        Assert.NotNull(SlabDetailingEngine.GetSlab(host, "SL-01"));
        Assert.Equal(26, SlabDetailingEngine.ListSlabs(host).Count);
        Assert.True(SlabDetailingEngine.DeleteSlab(host, "SL-26"));
    }

    [Fact]
    public void SlabPlanRecognizer_Extracts_Panels_And_Three_Opening_Tiers()
    {
        var host = new InMemoryMockCadHost();
        host.DrawPolyline(new[] { new[] { 0.0, 0.0 }, new[] { 6000.0, 0.0 }, new[] { 6000.0, 5000.0 }, new[] { 0.0, 5000.0 } }, closed: true);
        host.DrawPolyline(new[] { new[] { 500.0, 500.0 }, new[] { 700.0, 500.0 }, new[] { 700.0, 700.0 }, new[] { 500.0, 700.0 } }, closed: true);
        host.DrawPolyline(new[] { new[] { 1500.0, 1000.0 }, new[] { 2100.0, 1000.0 }, new[] { 2100.0, 1800.0 }, new[] { 1500.0, 1800.0 } }, closed: true);
        host.DrawText(new[] { 3000.0, 2500.0 }, "S1 h=140");

        var entities = host.QueryEntities(new CadQueryFilter { MaxCount = 50 });
        var inspected = host.InspectEntities(entities.Select(e => e.Handle).ToList());
        var rec = SlabPlanRecognizer.Recognize(entities, inspected, new SlabRecognizeOptions { FloorMark = "S1" });

        Assert.True(rec.Success);
        Assert.Single(rec.RecognizedSlab.Panels);
        Assert.Equal(140.0, rec.RecognizedSlab.Panels[0].ThicknessMm);
        Assert.Equal(2, rec.Openings.Count);
        Assert.Contains(rec.Openings, o => o.Tier == "SmallMep");
        Assert.Contains(rec.Openings, o => o.Tier == "MediumTrim");
    }
}
