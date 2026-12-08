using System.Collections.Generic;

namespace ZOfit.Cad.Core;

/// <summary>
/// Clean-room host abstraction decoupling AutoCAD / ZWCAD version-specific APIs
/// (<c>net48</c>, <c>net8.0-windows</c>, <c>net10.0-windows</c>) from <see cref="ActionRegistry"/> and <see cref="CadTcpServer"/>.
/// </summary>
public interface ICadHostAdapter
{
    string HostName { get; }
    string HostVersion { get; }

    // 1. Read & Inspection
    CadDrawingInfo GetDrawingInfo();
    List<CadEntityItem> GetSelection();
    List<CadEntityItem> QueryEntities(CadQueryFilter filter);
    List<CadInspectedEntity> InspectEntities(IReadOnlyList<string> handles);
    CadTakeoffSummary MeasureAndTakeoff(IReadOnlyList<string>? handles, string? layer);

    // 2. Named Object Dictionary (NOD) Persistence
    CadNodRecord SaveNodRecord(string key, string jsonPayload);
    CadNodRecord? GetNodRecord(string key);
    List<CadNodRecord> ListNodRecords(string? prefix = null);
    bool DeleteNodRecord(string key);

    // 3. Primitives & Annotations
    string DrawLine(double[] start, double[] end, string? layer = null, int? colorIndex = null);
    string DrawPolyline(IReadOnlyList<double[]> points, bool closed = false, double constantWidth = 0.0, string? layer = null, int? colorIndex = null);
    string DrawRectangle(double[] min, double[] max, double constantWidth = 0.0, string? layer = null, int? colorIndex = null);
    string DrawCircle(double[] center, double radius, string? layer = null, int? colorIndex = null);
    string DrawArc(double[] center, double radius, double startAngleDeg, double endAngleDeg, string? layer = null, int? colorIndex = null);
    string DrawText(double[] position, string text, double height = 250.0, double rotationDeg = 0.0, string? layer = null, int? colorIndex = null);
    string DrawMText(double[] position, string text, double height = 250.0, double width = 2000.0, string? layer = null, int? colorIndex = null);
    string DrawDimension(double[] p1, double[] p2, double offset = 500.0, string? text = null, string? layer = null);
    string DrawHatch(IReadOnlyList<double[]> boundaryPoints, string pattern = "SOLID", double scale = 1.0, string? layer = null, int? colorIndex = null);
    string DrawTable(double[] position, string? title, IReadOnlyList<string> headers, IReadOnlyList<IReadOnlyList<string>> rows, double rowHeight = 600.0, double columnWidth = 2200.0, double textHeight = 220.0, string? layer = null);

    // 4. Layers, Blocks & Geometry Transforms
    bool CreateLayer(string name, int colorIndex = 7);
    bool SetActiveLayer(string name);
    bool ManageLayer(string name, bool? isOff = null, bool? isLocked = null, bool? isFrozen = null, int? colorIndex = null);
    string InsertBlock(string blockName, double[] position, double scale = 1.0, double rotationDeg = 0.0, string? layer = null, Dictionary<string, string>? attributes = null);
    bool CreateBlock(string name, double[] basePoint, IReadOnlyList<string> handles, bool eraseSource = false);
    int UpdateBlockAttributes(string handle, Dictionary<string, string> attributes);
    int DeleteEntities(IReadOnlyList<string> handles);
    int MoveEntities(IReadOnlyList<string> handles, double[] displacement);
    List<string> CopyEntities(IReadOnlyList<string> handles, double[] displacement);
    int RotateEntities(IReadOnlyList<string> handles, double[] basePoint, double angleDeg);
    int ScaleEntities(IReadOnlyList<string> handles, double[] basePoint, double scaleFactor);
    List<string> MirrorEntities(IReadOnlyList<string> handles, double[] axisStart, double[] axisEnd, bool eraseSource = false);
    int ChangeLayer(IReadOnlyList<string> handles, string layer, int? colorIndex = null);

    // 5. View & Visual QS Audit
    bool ZoomExtents();
    bool ZoomWindow(double[] min, double[] max);
    int HighlightEntities(IReadOnlyList<string> handles, int colorIndex = 3, bool zoomToFit = true);
    bool Regen();
    bool SendCommand(string command);
    PlotToPdfResult PlotToPdf(PlotToPdfInput input);
}
