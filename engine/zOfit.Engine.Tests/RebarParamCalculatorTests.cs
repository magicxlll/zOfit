using Xunit;
using ZOfit.Engine.Models;
using ZOfit.Engine.UI;

namespace ZOfit.Engine.Tests;

public class RebarParamCalculatorTests
{
    [Fact]
    public void ResolveCoverAndHook_HandlesMultipliersLiteralsAndSpecRanges()
    {
        var spec = new ProjectSpecDto
        {
            CoverFtgMm = 50,
            CoverColMm = 35,
            CoverBeamMm = 30,
            CoverWallMm = 30,
            CoverSlabMm = 20
        };

        var beam = new ElementDataDto { Group = "Beam" };
        var col = new ElementDataDto { Group = "Column" };

        Assert.Equal(30, RebarParamCalculator.ResolveCoverMm(spec, beam, "SPEC_Cover_Beam"));
        Assert.Equal(35, RebarParamCalculator.ResolveCoverMm(spec, col, ""));
        Assert.Equal(45, RebarParamCalculator.ResolveCoverMm(spec, beam, "45"));

        // < 50 means multiplier * D; >= 50 means literal mm
        Assert.Equal(700, RebarParamCalculator.ResolveHookMm("35", 20));
        Assert.Equal(150, RebarParamCalculator.ResolveHookMm("150", 14));
        Assert.Equal(0, RebarParamCalculator.ResolveHookMm("0", 20));
    }

    [Fact]
    public void ComputeRow_CalculatesMainBarLapStirrupAndGridChairs()
    {
        var spec = new ProjectSpecDto
        {
            CoverBeamMm = 30,
            CoverSlabMm = 20,
            LlapMult = 45,
            CouplerMinD = 20,
            StdBarLenMm = 11700
        };

        // Long beam bar D18 (L=14m > 11.7m and D18 < CouplerMinD 20 -> gets 1 lap)
        var longBeam = new ElementDataDto
        {
            ElementId = "B1",
            Group = "Beam",
            Qty = 2,
            LengthM = 14.0,
            WidthM = 0.4,
            HeightM = 0.7
        };
        var mainBar = new RebarConfigRowDto
        {
            ElementId = "B1",
            Dia = 18,
            LayerMult = 1,
            BarDir = "X",
            DistDir = "FIXED",
            OverrideQtyExpr = "4",
            HookLExpr = "35",
            HookRExpr = "35",
            CoverExpr = "SPEC_Cover_Beam"
        };
        var pMain = RebarParamCalculator.ComputeRow(spec, longBeam, mainBar);
        Assert.Equal(630, pMain.LeftMm);
        Assert.Equal(13940, pMain.MidMm);
        Assert.Equal(630, pMain.RightMm);
        Assert.Equal(15200, pMain.LbarMm);
        Assert.Equal(810, pMain.LapMm); // 1 * 18 * 45
        Assert.True(pMain.WeightKg > 0);

        // Stirrup ZONE2_X on beam
        var stir = new RebarConfigRowDto
        {
            ElementId = "B1",
            Dia = 10,
            BarDir = "PERIM_YH",
            DistDir = "ZONE2_X",
            HookLExpr = "10",
            HookRExpr = "10",
            Space1Mm = 100,
            Space2Mm = 200,
            CoverExpr = "SPEC_Cover_Beam"
        };
        var pStir = RebarParamCalculator.ComputeRow(spec, longBeam, stir);
        Assert.Equal(2 * (400 + 700 - 120), pStir.MidMm);
        Assert.Equal(107, pStir.QtyBar); // round(7000/100) + round(7000/200) + 2 = 70 + 35 + 2

        // Slab chair XY_GRID
        var slab = new ElementDataDto { ElementId = "S1", Group = "Slab", Qty = 1, LengthM = 6.0, WidthM = 3.0, HeightM = 0.2 };
        var chair = new RebarConfigRowDto
        {
            ElementId = "S1",
            Dia = 10,
            BarDir = "CHAIR_H",
            DistDir = "XY_GRID",
            HookLExpr = "12",
            HookRExpr = "12",
            Space1Mm = 600,
            Space2Mm = 600
        };
        var pChair = RebarParamCalculator.ComputeRow(spec, slab, chair);
        Assert.Equal(66, pChair.QtyBar); // (10+1) * (5+1)
        Assert.Equal((200 - 40) * 2 + 150, pChair.MidMm);
    }

    [Fact]
    public void CreateQuickRoleRow_ProducesValidPresetsForBeamAndColumn()
    {
        var spec = new ProjectSpecDto();
        var col = new ElementDataDto { ElementId = "C1", Building = "MAIN", Group = "Column", Mark = "C1" };

        var mainA = RebarParamCalculator.CreateQuickRoleRow(col, spec, "MAIN.A", 1);
        Assert.Equal("D06", mainA.ShapeCode);
        Assert.Equal("H", mainA.BarDir);
        Assert.Contains("SPEC_Col_StaggerOffset", mainA.DeltaLenExpr);

        var stirCol = RebarParamCalculator.CreateQuickRoleRow(col, spec, "STIR.COL", 2);
        Assert.Equal("D39", stirCol.ShapeCode);
        Assert.Equal("ZONE2_H", stirCol.DistDir);
    }

    [Fact]
    public void ComputeRow_UsesCouplerZeroLapWhenDiaMeetsCouplerMinD()
    {
        var spec = new ProjectSpecDto { CoverBeamMm = 30, LlapMult = 45, CouplerMinD = 20, StdBarLenMm = 11700 };
        var beam = new ElementDataDto { ElementId = "B2", Group = "Beam", Qty = 1, LengthM = 15.0, WidthM = 0.5, HeightM = 0.8 };
        var barD25 = new RebarConfigRowDto
        {
            ElementId = "B2",
            Dia = 25,
            BarDir = "X",
            DistDir = "FIXED",
            OverrideQtyExpr = "4",
            HookLExpr = "35",
            HookRExpr = "35"
        };
        var p = RebarParamCalculator.ComputeRow(spec, beam, barD25);
        Assert.Equal(0, p.LapMm);
        Assert.True(p.LbarMm > 11700);
    }

    [Fact]
    public void EvalOptionalExpr_ResolvesSpecFormulasAndNumericLiterals()
    {
        var spec = new ProjectSpecDto
        {
            LanTensionMult = 40,
            LanCompMult = 30,
            LlapMult = 45,
            ColStaggerOffsetMm = 600,
            PileCutHeadM = 0.5
        };

        Assert.Equal(250, RebarParamCalculator.EvalOptionalExpr("250", spec, 16));
        Assert.Equal(45 * 20 + 600, RebarParamCalculator.EvalOptionalExpr("=SPEC_Llap_Mult*L5+SPEC_Col_StaggerOffset", spec, 20));
        Assert.Equal(40 * 18, RebarParamCalculator.EvalOptionalExpr("=SPEC_Lan_Tension*L5", spec, 18));
        Assert.Equal(30 * 18, RebarParamCalculator.EvalOptionalExpr("=SPEC_Lan_Comp*L5", spec, 18));
        Assert.Equal(1500, RebarParamCalculator.EvalOptionalExpr("=SPEC_Pile_CutHead*1000+1000", spec, 12));
    }

    [Theory]
    [InlineData("BOT.X", "D07", "X", "Y")]
    [InlineData("MAIN.V", "D06", "H", "X")]
    [InlineData("TIE.C.WALL", "D24", "TIE_Y", "XH_GRID")]
    [InlineData("ST-01", "D15", "SLOPED_XH", "Y")]
    [InlineData("UNKNOWN_KEY", "D07", "X", "FIXED")]
    public void CreateQuickRoleRow_MapsRolesUniformly(string roleKey, string expectedShape, string expectedBarDir, string expectedDistDir)
    {
        var spec = new ProjectSpecDto();
        var el = new ElementDataDto { ElementId = "E1", Building = "MAIN", Group = "Wall", Mark = "W1" };
        var row = RebarParamCalculator.CreateQuickRoleRow(el, spec, roleKey, 1);
        Assert.Equal(expectedShape, row.ShapeCode);
        Assert.Equal(expectedBarDir, row.BarDir);
        Assert.Equal(expectedDistDir, row.DistDir);
    }
}
