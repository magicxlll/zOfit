using Xunit;
using ZOfit.Engine.Models;
using ZOfit.Engine.Parsers;

namespace ZOfit.Engine.Tests;

public class CadColumnScheduleParserTests
{
    [Fact]
    public void ParsesSquareAndMultiLayerRectangularColumns()
    {
        var req = new CadScheduleParseRequest
        {
            Building = "49.ELECTRIC",
            Floor = "1F",
            DefaultHeightM = 4.2,
            Entities = new List<CadEntityItemDto>
            {
                new() { Text = "KÝ HIỆU", Position = new[] { 0.0, 500.0 } },
                new() { Text = "TIẾT DIỆN", Position = new[] { 200.0, 500.0 } },
                new() { Text = "THÉP CHỦ", Position = new[] { 400.0, 500.0 } },
                new() { Text = "THÉP ĐAI", Position = new[] { 600.0, 500.0 } },

                new() { Text = "C1", Position = new[] { 0.0, 400.0 } },
                new() { Text = "400x400", Position = new[] { 200.0, 400.0 } },
                new() { Text = "8D22", Position = new[] { 400.0, 400.0 } },
                new() { Text = "D10@100/200", Position = new[] { 600.0, 400.0 } },

                new() { Text = "C2", Position = new[] { 0.0, 300.0 } },
                new() { Text = "600x800", Position = new[] { 200.0, 300.0 } },
                new() { Text = "4D25 + 8D20", Position = new[] { 400.0, 300.0 } },
                new() { Text = "D10a100/150 ĐAI C", Position = new[] { 600.0, 300.0 } },
            }
        };

        var res = new CadColumnScheduleParser().Parse(req);
        Assert.Equal(2, res.ElementCount);

        var c1 = res.Elements[0];
        Assert.Equal("C1", c1.Element.Mark);
        Assert.Equal("Column", c1.Element.Group);
        Assert.Equal(0.4, c1.Element.LengthM);
        Assert.Equal(0.4, c1.Element.WidthM);
        Assert.Equal(4.2, c1.Element.HeightM);
        Assert.Contains(c1.RebarRows, r => r.Role == "MAIN.A" && r.Dia == 22 && r.OverrideQtyExpr == "4");
        Assert.Contains(c1.RebarRows, r => r.Role == "MAIN.B" && r.Dia == 22 && r.OverrideQtyExpr == "4");
        Assert.Contains(c1.RebarRows, r => r.Role == "STIR.R" && r.Space1Mm == 100 && r.Space2Mm == 200);

        var c2 = res.Elements[1];
        Assert.Equal("C2", c2.Element.Mark);
        Assert.Contains(c2.RebarRows, r => r.Role == "MAIN.A" && r.Dia == 25 && r.OverrideQtyExpr == "4");
        Assert.Contains(c2.RebarRows, r => r.Role == "MAIN.B" && r.Dia == 20 && r.OverrideQtyExpr == "8");
        Assert.Contains(c2.RebarRows, r => r.Role == "STIR.C" && r.ShapeCode == "D24");
    }

    [Fact]
    public void ParsesTcvn3TextLinesAndExplicitHeight()
    {
        var req = new CadScheduleParseRequest
        {
            Building = "MAIN",
            Floor = "T2",
            RawTextLines = new List<string>
            {
                "CéT C3A 500x500 H=4.5m THÐP CHó 12D20 §AI D8@150"
            }
        };

        var res = new CadColumnScheduleParser().Parse(req);
        Assert.Single(res.Elements);
        Assert.Equal("C3A", res.Elements[0].Element.Mark);
        Assert.Equal(4.5, res.Elements[0].Element.HeightM);
        Assert.Contains(res.Elements[0].RebarRows, r => r.Role == "STIR.R" && r.Dia == 8 && r.Space1Mm == 150);
    }

    [Fact]
    public void EmptyInput_ReturnsZeroElementsCleanly()
    {
        var res = new CadColumnScheduleParser().Parse(new CadScheduleParseRequest());
        Assert.Equal(0, res.ElementCount);
        Assert.NotEmpty(res.Messages);
    }
}
