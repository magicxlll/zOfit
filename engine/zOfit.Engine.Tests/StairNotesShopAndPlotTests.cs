using System.Collections.Generic;
using System.Text.Json;
using Xunit;
using ZOfit.Cad.Core;
using ZOfit.Cad.Core.Structural;

namespace ZOfit.Engine.Tests;

public class StairNotesShopAndPlotTests
{
    [Fact]
    public void StairDetailingEngine_Details_Batch_With_ReEntrant_Crossed_Bars()
    {
        var host = new InMemoryMockCadHost();
        var batch = StairDetailingEngine.DetailStairBatch(host, new[]
        {
            new StairDetailInput { Mark = "ST1", FlightCount = 2, FloorHeightMm = 3600 },
            new StairDetailInput { Mark = "ST2", FlightCount = 3, FloorHeightMm = 4200 }
        });

        Assert.Equal(2, batch.Count);
        Assert.All(batch, b => Assert.True(b.Success));
        Assert.Equal(2, StairDetailingEngine.ListStairs(host).Count);
        Assert.NotNull(StairDetailingEngine.GetStair(host, "ST1"));
        Assert.True(StairDetailingEngine.DeleteStair(host, "ST2"));
    }

    [Fact]
    public void GeneralNotesEngine_Supports_5Presets_35Sketches_And_AutoFix_ObsoleteCodes()
    {
        var host = new InMemoryMockCadHost();
        Assert.Equal(35, GeneralNotesEngine.SketchesCatalog.Count);

        foreach (string preset in new[] { "TownhouseVilla", "HighRiseSeismic", "IndustrialRc", "PebSteelFactory", "DeepBasement" })
        {
            var res = GeneralNotesEngine.Generate(host, new GeneralNotesInput
            {
                Id = $"GN_{preset}",
                Preset = preset,
                Language = "Bilingual",
                IncludeSketches = true
            });
            Assert.True(res.Success);
            Assert.NotEmpty(res.Document.StandardCodes);
            Assert.NotEmpty(res.Handles);
        }

        var auditDoc = new GeneralNotesInput
        {
            StandardCodes = new List<string> { "TCVN 5574:2012", "TCVN 2737:1995", "TCVN 5575:2012" }
        };
        var report = GeneralNotesEngine.AuditStandards(auditDoc, autoFix: true);
        Assert.Equal(3, report.IssueCountBefore);
        Assert.Equal(3, report.AutoFixedCount);
        Assert.Equal(0, report.IssueCount);
        Assert.Contains("TCVN 5574:2018", auditDoc.StandardCodes);
        Assert.Contains("TCVN 2737:2023", auditDoc.StandardCodes);
        Assert.Contains("TCVN 5575:2024", auditDoc.StandardCodes);
    }

    [Fact]
    public void ShopCut1DEngine_And_FinishingInfraCadFeed_Work()
    {
        var cut = ShopCut1DEngine.Optimize(new ShopCut1DInput
        {
            ElementMark = "D2",
            StockLengthMm = 11700,
            Items = new List<StructuralRebarItem>
            {
                new() { Mark = "1", Dia = 22, LengthMm = 18500, CountPerMember = 4, MemberCount = 1 },
                new() { Mark = "2", Dia = 10, LengthMm = 4500, CountPerMember = 8, MemberCount = 1 }
            }
        });
        Assert.True(cut.TotalStockBars > 0);
        Assert.True(cut.TotalCouplers > 0);

        var entities = new List<CadEntityItem>
        {
            new() { Handle = "R1", EntityType = "LWPOLYLINE", Layer = "A-ROOM", Area = 16_000_000, Length = 16000, BoundingBox = new CadExtents { Min = new[] { 0.0, 0.0 }, Max = new[] { 4000.0, 4000.0 } } },
            new() { Handle = "T1", EntityType = "TEXT", Layer = "A-TEXT", Text = "WC-01", Position = new[] { 2000.0, 2000.0 } },
            new() { Handle = "P1", EntityType = "LWPOLYLINE", Layer = "INFRA-ROAD-ASP", Length = 50000, Area = 300_000_000 }
        };

        var rooms = FinishingInfraCadFeed.ExtractFinishingRooms(entities);
        Assert.Single(rooms);
        Assert.Equal("WC-01", rooms[0].RoomName);
        Assert.Equal("Y", rooms[0].IsWetArea);
        Assert.Equal(16.0, rooms[0].AreaM2);

        var infra = FinishingInfraCadFeed.ExtractInfraLengths(entities);
        Assert.Single(infra);
        Assert.Equal("ROAD_ASPHALT", infra[0].Category);
        Assert.Equal(50.0, infra[0].LengthM);
    }

    [Fact]
    public void ActionRegistry_Exposes_AtLeast_68_Actions_And_PlotToPdf_Works()
    {
        var host = new InMemoryMockCadHost();
        var reg = new ActionRegistry(host);
        var docs = reg.GetApiDocs(CadTcpServer.DefaultPort);

        Assert.True(docs.Actions.Count >= 68, $"Expected >= 68 actions, got {docs.Actions.Count}");

        using var pDoc = JsonDocument.Parse("""{"action":"plot_to_pdf","parameters":{"paperSize":"ISO_A1_(841.00_x_594.00_MM)","fileName":"Sheet_S1.pdf"}}""");
        var res = reg.DispatchRpc("execute_action", pDoc.RootElement);
        string json = JsonSerializer.Serialize(res);
        Assert.Contains("Sheet_S1.pdf", json);
        Assert.Contains("\"success\":true", json.ToLowerInvariant());
    }
}
