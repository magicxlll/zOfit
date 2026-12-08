using Xunit;
using ZOfit.Cad.Core;
using ZOfit.Cad.Core.Structural;

namespace ZOfit.Engine.Tests;

public class FoundationColumnWallTests
{
    [Fact]
    public void ColumnDetailingEngine_Supports_8_Scenarios_Rect_Circle_Cranked_And_Nod_Crud()
    {
        var host = new InMemoryMockCadHost();
        var scenarios = ColumnDetailingEngine.ListScenarios();
        Assert.Equal(8, scenarios.Count);

        foreach (var sc in scenarios)
        {
            var input = ColumnDetailingEngine.BuildScenario(sc.Code);
            var res = ColumnDetailingEngine.DetailColumn(host, input);
            Assert.True(res.Success);
            Assert.NotEmpty(res.Handles);
            Assert.NotEmpty(res.CheckResult.Schedule);
        }

        Assert.NotNull(ColumnDetailingEngine.GetColumn(host, "COL-04"));
        Assert.Equal(8, ColumnDetailingEngine.ListColumns(host).Count);
        Assert.True(ColumnDetailingEngine.DeleteColumn(host, "COL-08"));
    }

    [Fact]
    public void FoundationScenarioCatalog_Covers_All_51_Scenarios_And_Nod_Crud()
    {
        var host = new InMemoryMockCadHost();
        var scenarios = FoundationScenarioCatalog.ListScenarios();
        Assert.Equal(51, scenarios.Count);

        foreach (var sc in scenarios)
        {
            var input = FoundationScenarioCatalog.BuildScenario(sc.Code);
            var res = FoundationPileDetailingEngine.DetailFoundation(host, input);
            Assert.True(res.Success, $"{sc.Code} failed");
            Assert.NotEmpty(res.Handles);
            Assert.NotEmpty(res.CheckResult.Schedule);
        }

        Assert.NotNull(FoundationPileDetailingEngine.GetFoundation(host, "DC-07"));
        Assert.Equal(51, FoundationPileDetailingEngine.ListFoundations(host).Count);
        Assert.True(FoundationPileDetailingEngine.DeleteFoundation(host, "CP-18"));
    }

    [Fact]
    public void WallTankDetailingEngine_Supports_Waterstop_Tank_Kicker_And_Nod_Crud()
    {
        var host = new InMemoryMockCadHost();
        var res = WallTankDetailingEngine.DetailWall(host, new WallDetailInput
        {
            Mark = "TW1",
            LengthMm = 5000,
            ThicknessMm = 300,
            HeightMm = 4200,
            IsTank = true
        });

        Assert.True(res.Success);
        Assert.Equal("WALL_TW1", res.NodKey);
        Assert.NotEmpty(res.Handles);
        Assert.Contains(res.CheckResult.Schedule, s => s.ShapeCode == "D24");
        Assert.NotNull(WallTankDetailingEngine.GetWall(host, "TW1"));
        Assert.Single(WallTankDetailingEngine.ListWalls(host));
        Assert.True(WallTankDetailingEngine.DeleteWall(host, "TW1"));
    }
}
