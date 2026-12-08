using Xunit;
using ZOfit.Engine.Models;
using ZOfit.Engine.Parsers;

namespace ZOfit.Engine.Tests;

public class CadWallSlabParserTests
{
    [Fact]
    public void ParsesTwoFaceWallWithCTies()
    {
        var req = new CadScheduleParseRequest
        {
            Building = "50.WWT",
            Floor = "B1",
            DefaultLengthM = 8.0,
            DefaultHeightM = 4.0,
            RawTextLines = new List<string>
            {
                "VÁCH W1 t=300mm 2 MẶT ĐỨNG D16@150 NGANG D14@200 ĐAI C D8@600"
            }
        };

        var res = new CadWallSlabParser().Parse(req);
        Assert.Single(res.Elements);
        var w1 = res.Elements[0];
        Assert.Equal("Wall", w1.Element.Group);
        Assert.Equal("W1", w1.Element.Mark);
        Assert.Equal(0.3, w1.Element.WidthM);
        Assert.Contains(w1.RebarRows, r => r.Role == "MAIN.V" && r.LayerMult == 2 && r.Dia == 16);
        Assert.Contains(w1.RebarRows, r => r.Role == "MAIN.H" && r.LayerMult == 2 && r.Dia == 14);
        Assert.Contains(w1.RebarRows, r => r.Role == "TIE.C" && r.ShapeCode == "D24" && r.Space1Mm == 600);
    }

    [Fact]
    public void ParsesTwoLayerSlabWithHatsAndChairs()
    {
        var req = new CadScheduleParseRequest
        {
            Building = "MAIN",
            Floor = "2F",
            Entities = new List<CadEntityItemDto>
            {
                new() { Text = "S1", Position = new[] { 0.0, 200.0 } },
                new() { Text = "h=150mm 6000x4500", Position = new[] { 150.0, 200.0 } },
                new() { Text = "D10@150 / D10@150 MŨ GỐI D12@150 / D12@150", Position = new[] { 350.0, 200.0 } }
            }
        };

        var res = new CadWallSlabParser().Parse(req);
        Assert.Single(res.Elements);
        var s1 = res.Elements[0];
        Assert.Equal("Slab", s1.Element.Group);
        Assert.Equal(6.0, s1.Element.LengthM);
        Assert.Equal(4.5, s1.Element.WidthM);
        Assert.Equal(0.15, s1.Element.HeightM);
        Assert.Contains(s1.RebarRows, r => r.Role == "BOT.X" && r.Dia == 10);
        Assert.Contains(s1.RebarRows, r => r.Role == "HAT.X" && r.Dia == 12 && r.BarDir == "X*0.25");
        Assert.Contains(s1.RebarRows, r => r.Role == "CHAIR" && r.DistDir == "XY_GRID");
    }

    [Fact]
    public void EmptyInput_ReturnsZeroWallSlabElements()
    {
        var res = new CadWallSlabParser().Parse(new CadScheduleParseRequest());
        Assert.Equal(0, res.ElementCount);
    }
}
