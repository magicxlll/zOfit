using Xunit;
using ZOfit.Engine.Models;
using ZOfit.Engine.Parsers;

namespace ZOfit.Engine.Tests;

public class CadFootingScheduleParserTests
{
    [Fact]
    public void ParsesSingleLayerAndTwoLayerFootings()
    {
        var req = new CadScheduleParseRequest
        {
            Building = "49.ELECTRIC",
            Floor = "FTG",
            Entities = new List<CadEntityItemDto>
            {
                new() { Text = "KÝ HIỆU", Position = new[] { 0.0, 400.0 } },
                new() { Text = "KÍCH THƯỚC", Position = new[] { 200.0, 400.0 } },
                new() { Text = "THÉP DƯỚI", Position = new[] { 400.0, 400.0 } },
                new() { Text = "THÉP TRÊN", Position = new[] { 650.0, 400.0 } },

                new() { Text = "PC1", Position = new[] { 0.0, 300.0 } },
                new() { Text = "2000x2000x1000", Position = new[] { 200.0, 300.0 } },
                new() { Text = "D16@150 / D16@150", Position = new[] { 400.0, 300.0 } },

                new() { Text = "PC2", Position = new[] { 0.0, 200.0 } },
                new() { Text = "3.2x2.4x1.2", Position = new[] { 200.0, 200.0 } },
                new() { Text = "D18a150 / D16a150", Position = new[] { 400.0, 200.0 } },
                new() { Text = "D14a200 / D14a200", Position = new[] { 650.0, 200.0 } },
            }
        };

        var res = new CadFootingScheduleParser().Parse(req);
        Assert.Equal(2, res.ElementCount);

        var pc1 = res.Elements[0];
        Assert.Equal("PC1", pc1.Element.Mark);
        Assert.Equal("Foundation", pc1.Element.Group);
        Assert.Equal("Y", pc1.Element.IsBuried);
        Assert.Equal(2.0, pc1.Element.LengthM);
        Assert.Equal(2.0, pc1.Element.WidthM);
        Assert.Equal(1.0, pc1.Element.HeightM);
        Assert.Equal(2, pc1.RebarRows.Count);

        var pc2 = res.Elements[1];
        Assert.Equal("PC2", pc2.Element.Mark);
        Assert.Equal(3.2, pc2.Element.LengthM);
        Assert.Equal(4, pc2.RebarRows.Count); // BOT.X, BOT.Y, TOP.X, TOP.Y
        Assert.Contains(pc2.RebarRows, r => r.Role == "TOP.X" && r.Dia == 14 && r.Space1Mm == 200);
    }

    [Fact]
    public void ParsesTcvn3FootingLine()
    {
        var req = new CadScheduleParseRequest
        {
            RawTextLines = new List<string> { "MãNG M1 1800x1800x600 THÐP D¦íI D14@150" }
        };
        var res = new CadFootingScheduleParser().Parse(req);
        Assert.Single(res.Elements);
        Assert.Equal("M1", res.Elements[0].Element.Mark);
        Assert.Equal(1.8, res.Elements[0].Element.LengthM);
    }

    [Fact]
    public void EmptyInput_ReturnsZeroFootings()
    {
        var res = new CadFootingScheduleParser().Parse(new CadScheduleParseRequest());
        Assert.Equal(0, res.ElementCount);
    }
}
