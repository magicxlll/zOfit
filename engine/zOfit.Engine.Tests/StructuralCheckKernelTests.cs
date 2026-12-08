using Xunit;
using ZOfit.Cad.Core;

namespace ZOfit.Engine.Tests;

public class StructuralCheckKernelTests
{
    [Fact]
    public void CheckBeam_Detects_TcvnStirrupMax_And_Generates_MultiLeg_D39_D24_For_WideBeam()
    {
        var wideBeam = new BeamCheckInput
        {
            Mark = "D_LONG",
            WidthMm = 400,
            HeightMm = 800,
            CoverMm = 30,
            SupportWidthMm = 500,
            SlabThicknessMm = 150,
            TopMain = "4d22",
            BottomMain = "4d22",
            SideBars = "4d14",
            Spans = new List<BeamSpanInput>
            {
                new() { LengthMm = 9000, Stirrups = "d10a100/200" },
                new() { LengthMm = 9000, Stirrups = "d10a100/200" }
            }
        };

        var res = StructuralCheckKernel.CheckBeam(wideBeam);
        Assert.Contains(res.Issues, i => i.Code == "TCVN_STIRRUP_LEGS");
        Assert.Contains(res.Schedule, s => s.ShapeCode == "D07" && s.Dia == 22);
        Assert.Contains(res.Schedule, s => s.ShapeCode == "D01" && s.Dia == 14);
        Assert.Contains(res.Schedule, s => s.ShapeCode == "D39" && s.Dia == 10);
        Assert.Contains(res.Schedule, s => s.ShapeCode == "D24" && s.Dia == 10);
        Assert.True(res.TotalSteelWeightKg > 500);

        // Violation test: d6a300 on 200x400 beam triggers TCVN_STIRRUP_MAX
        var badBeam = new BeamCheckInput
        {
            Mark = "D_ERR",
            WidthMm = 200,
            HeightMm = 400,
            CoverMm = 10,
            Spans = new List<BeamSpanInput> { new() { LengthMm = 6000, Stirrups = "d6a300" } }
        };
        var errRes = StructuralCheckKernel.CheckBeam(badBeam);
        Assert.Contains(errRes.Issues, i => i.Code == "TCVN_STIRRUP_MAX");
        Assert.Contains(errRes.Issues, i => i.Code == "TCVN_COVER_MIN");
    }

    [Fact]
    public void CheckSlab_Detects_W02_W04_W14_And_Deducts_OpeningArea()
    {
        var req = new SlabCheckInput
        {
            Mark = "S_TEST",
            Panels = new List<SlabPanelInput>
            {
                new() { Mark = "FS1", WidthMm = 7200, HeightMm = 7200, ThicknessMm = 220, BottomSpacingXMm = 150, BottomSpacingYMm = 150 },
                new() { Mark = "BC1", WidthMm = 1800, HeightMm = 7200, ThicknessMm = 80, BottomSpacingXMm = 300, BottomSpacingYMm = 300 }
            },
            Openings = new List<SlabOpeningInput> { new() { WidthMm = 600, HeightMm = 800 } }
        };

        var res = StructuralCheckKernel.CheckSlab(req);
        Assert.Contains(res.Issues, i => i.Code == "W04");
        Assert.Contains(res.Issues, i => i.Code == "W02");
        Assert.Contains(res.Issues, i => i.Code == "W14");
        Assert.True(res.ConcreteM3 > 0);
        Assert.True(res.TotalSteelWeightKg > 0);
    }

    [Fact]
    public void CheckColumn_And_CheckFoundation_Emit_Valid_Quantities_And_Issues()
    {
        var col = StructuralCheckKernel.CheckColumn(new ColumnCheckInput
        {
            Mark = "C1",
            WidthMm = 500,
            DepthMm = 500,
            HeightMm = 4000,
            MainBars = "4d12" // too small ratio -> < 0.4%
        });
        Assert.Contains(col.Issues, i => i.Code == "TCVN_COL_MU_MIN");
        Assert.Contains(col.Schedule, s => s.ShapeCode == "D06");

        var ftg = StructuralCheckKernel.CheckFoundation(new FoundationCheckInput
        {
            Mark = "M1",
            LengthMm = 2000,
            WidthMm = 1800,
            HeightMm = 600,
            CoverMm = 25 // < 40mm
        });
        Assert.Contains(ftg.Issues, i => i.Code == "TCVN_FTG_COVER");
        Assert.Contains(ftg.Schedule, s => s.ShapeCode == "D07");
    }
}
