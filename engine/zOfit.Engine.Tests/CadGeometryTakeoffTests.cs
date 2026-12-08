using Xunit;
using ZOfit.Engine.Models;
using ZOfit.Engine.Parsers;

namespace ZOfit.Engine.Tests;

public class CadGeometryTakeoffTests
{
    [Fact]
    public void BuildTakeoff_GroupsPolylinesHatchesDimensionsAndBlocksWithMmToMeterScale()
    {
        var req = new CadGeometryTakeoffRequest
        {
            Entities = new List<CadInspectedEntityDto>
            {
                new() { Handle = "1", Type = "LWPOLYLINE", Layer = "WALL_EXT", Length = 12000.0, Area = 0 },
                new() { Handle = "2", Type = "LWPOLYLINE", Layer = "WALL_EXT", Length = 8500.0, Area = 0 },
                new() { Handle = "3", Type = "HATCH", Layer = "SLAB_AREA", Length = 0, Area = 25000000.0 },
                new() { Handle = "4", Type = "INSERT", Layer = "DOOR", BlockName = "SD1" },
                new() { Handle = "5", Type = "INSERT", Layer = "DOOR", BlockName = "SD1" },
                new() { Handle = "6", Type = "DIMENSION", Layer = "DIM", Length = 4500.0, Text = "4500" }
            }
        };

        var res = new CadGeometryTakeoffService().BuildTakeoff(req);
        Assert.Equal(4, res.RowCount);
        Assert.Equal(25.0, res.TotalLengthM); // (12000 + 8500 + 4500) mm -> 25.0 m
        Assert.Equal(25.0, res.TotalAreaM2);  // 25,000,000 mm2 -> 25.0 m2
        Assert.Contains(res.Rows, r => r.Layer == "DOOR" && r.BlockName == "SD1" && r.Count == 2);
        Assert.Contains(res.Rows, r => r.Layer == "DIM" && r.DimensionText == "4500");
    }

    [Fact]
    public void BuildTakeoff_UsesLayerSummaryFallbackWhenEntitiesAbsent()
    {
        var req = new CadGeometryTakeoffRequest
        {
            UnitScaleToM = 1.0,
            Summary = new CadTakeoffSummaryDto
            {
                Layers = new List<CadTakeoffLayerSummaryDto>
                {
                    new()
                    {
                        Layer = "PIPE_D200",
                        EntityCount = 3,
                        TotalLength = 44.0,
                        TotalArea = 0,
                        BlockCounts = new Dictionary<string, int> { ["MH1"] = 4 }
                    }
                }
            }
        };

        var res = new CadGeometryTakeoffService().BuildTakeoff(req);
        Assert.Equal(2, res.RowCount);
        Assert.Equal(44.0, res.TotalLengthM);
        Assert.Contains(res.Rows, r => r.BlockName == "MH1" && r.Count == 4);
    }

    [Fact]
    public void BuildTakeoff_EmptyInputReturnsZeroRowsWithGuidance()
    {
        var res = new CadGeometryTakeoffService().BuildTakeoff(new CadGeometryTakeoffRequest());
        Assert.Equal(0, res.RowCount);
        Assert.NotEmpty(res.Messages);
    }
}
