using System.Collections.Generic;
using System.Text.Json;
using System.Text.Json.Serialization;

namespace ZOfit.Cad.Core;

public sealed class CadLayerInfo
{
    public string Name { get; set; } = string.Empty;
    public int ColorIndex { get; set; } = 7;
    public bool IsOff { get; set; }
    public bool IsFrozen { get; set; }
    public bool IsLocked { get; set; }
}

public sealed class CadTextStyleInfo
{
    public string Name { get; set; } = string.Empty;
    public string FileName { get; set; } = string.Empty;
    public double TextSize { get; set; }
    public double XScale { get; set; } = 1.0;
}

public sealed class CadExtents
{
    public double[] Min { get; set; } = new[] { 0.0, 0.0, 0.0 };
    public double[] Max { get; set; } = new[] { 0.0, 0.0, 0.0 };
}

public sealed class CadDrawingInfo
{
    public string DrawingName { get; set; } = string.Empty;
    public string DrawingPath { get; set; } = string.Empty;
    public bool IsModelSpaceActive { get; set; } = true;
    public string ActiveLayer { get; set; } = "0";
    public string Insunits { get; set; } = "Millimeters";
    public int ModelEntityCount { get; set; }
    public int LayersCount { get; set; }
    public List<CadLayerInfo> Layers { get; set; } = new();
    public List<string> BlockDefinitions { get; set; } = new();
    public List<CadTextStyleInfo> TextStyles { get; set; } = new();
    public List<string> DimStyles { get; set; } = new();
    public List<string> Layouts { get; set; } = new();
    public CadExtents Extents { get; set; } = new();
}

public sealed class CadEntityItem
{
    public string Handle { get; set; } = string.Empty;
    public string EntityType { get; set; } = string.Empty;
    public string Layer { get; set; } = "0";
    public string Text { get; set; } = string.Empty;
    public string BlockName { get; set; } = string.Empty;
    public double[]? Position { get; set; }
    public double Length { get; set; }
    public double Area { get; set; }
    public CadExtents? BoundingBox { get; set; }
    public Dictionary<string, string> Attributes { get; set; } = new();
}

public sealed class CadInspectedEntity
{
    public string Handle { get; set; } = string.Empty;
    public string EntityType { get; set; } = string.Empty;
    public string Layer { get; set; } = "0";
    public double Length { get; set; }
    public double Area { get; set; }
    public bool Closed { get; set; }
    public List<double[]> Vertices { get; set; } = new();
    public Dictionary<string, string> Attributes { get; set; } = new();
    public CadExtents? BoundingBox { get; set; }
}

public sealed class CadTakeoffLayerSummary
{
    public string Layer { get; set; } = string.Empty;
    public int EntityCount { get; set; }
    public double TotalLength { get; set; }
    public double TotalClosedArea { get; set; }
}

public sealed class CadTakeoffSummary
{
    public int TotalEntities { get; set; }
    public double GrandTotalLength { get; set; }
    public double GrandTotalClosedArea { get; set; }
    public List<CadTakeoffLayerSummary> ByLayer { get; set; } = new();
    public Dictionary<string, int> BlockCounts { get; set; } = new();
}

public sealed class CadQueryFilter
{
    public string? Layer { get; set; }
    public string? EntityType { get; set; }
    public string? TextContains { get; set; }
    public string? BlockName { get; set; }
    public double[]? WindowMin { get; set; }
    public double[]? WindowMax { get; set; }
    public int MaxCount { get; set; } = 300;
}

public sealed class CadActionCall
{
    public string Action { get; set; } = string.Empty;
    public JsonElement? Parameters { get; set; }
}

public sealed class CadActionResult
{
    public bool Success { get; set; } = true;
    public string Action { get; set; } = string.Empty;
    public string Message { get; set; } = string.Empty;
    public List<string> Handles { get; set; } = new();
    public object? Data { get; set; }
}

public sealed class CadBatchResult
{
    public bool Success { get; set; } = true;
    public int ExecutedCount { get; set; }
    public List<CadActionResult> Results { get; set; } = new();
}

public sealed class CadNodRecord
{
    public string Key { get; set; } = string.Empty;
    public string PayloadJson { get; set; } = "{}";
    public string UpdatedAtUtc { get; set; } = string.Empty;
}

public sealed class PlotToPdfInput
{
    public string OutputFolder { get; set; } = string.Empty;
    public string FileName { get; set; } = "HoSo_zOfit.pdf";
    public string PaperSize { get; set; } = "ISO_full_bleed_A1_(841.00_x_594.00_MM)";
    public string StyleSheet { get; set; } = "monochrome.ctb";
    public string Printer { get; set; } = "DWG To PDF.pc3";
}

public sealed class PlotToPdfResult
{
    public bool Success { get; set; } = true;
    public string OutputPath { get; set; } = string.Empty;
    public string Message { get; set; } = string.Empty;
}

public sealed class CadApiActionDoc
{
    public string Name { get; set; } = string.Empty;
    public string Category { get; set; } = string.Empty;
    public string Description { get; set; } = string.Empty;
    public string ParametersSchema { get; set; } = string.Empty;
}

public sealed class CadApiDocsResponse
{
    public string Server { get; set; } = "zOfit Independent CAD & QS Bridge";
    public int Port { get; set; } = 9879;
    public string Host { get; set; } = string.Empty;
    public int ActionCount { get; set; }
    public List<CadApiActionDoc> Actions { get; set; } = new();
    public string Workflow { get; set; } = "1) get_drawing_info -> 2) get_selection / query_entities -> 3) execute_action / batch_execute -> 4) sync DWG NOD <-> Excel CustomXMLParts";
}

public sealed class CadRpcRequest
{
    [JsonPropertyName("id")]
    public long Id { get; set; }

    [JsonPropertyName("method")]
    public string Method { get; set; } = string.Empty;

    [JsonPropertyName("params")]
    public JsonElement? Params { get; set; }
}
