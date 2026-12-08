using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using Autodesk.AutoCAD.Colors;
using Autodesk.AutoCAD.DatabaseServices;
using Autodesk.AutoCAD.EditorInput;
using Autodesk.AutoCAD.Geometry;
using ZOfit.Cad.Core;
using AcadApp = Autodesk.AutoCAD.ApplicationServices.Application;
using AcadColor = Autodesk.AutoCAD.Colors.Color;

namespace ZOfit.CadHost.Acad;

/// <summary>
/// Clean-room Autodesk ObjectARX / Managed .NET host implementation of <see cref="ICadHostAdapter"/>
/// supporting AutoCAD 2021-2024 (<c>net48</c>), 2025-2026 (<c>net8.0-windows</c>), and 2027+ (<c>net10.0-windows</c>).
/// </summary>
public sealed class AutoCadHostAdapter : ICadHostAdapter
{
    private const string NodRootName = "ZOFIT_NOD_ROOT";

    public string HostName => "Autodesk AutoCAD";

    public string HostVersion
    {
        get
        {
            try { return AcadApp.Version.ToString(); }
            catch { return "Unknown"; }
        }
    }

    private static (Autodesk.AutoCAD.ApplicationServices.Document Doc, Database Db, Editor Ed) ActiveDoc()
    {
        var doc = AcadApp.DocumentManager.MdiActiveDocument
            ?? throw new InvalidOperationException("Không có bản vẽ AutoCAD nào đang mở.");
        return (doc, doc.Database, doc.Editor);
    }

    private static T WithReadTx<T>(Func<Autodesk.AutoCAD.ApplicationServices.Document, Database, Editor, Transaction, T> fn)
    {
        var (doc, db, ed) = ActiveDoc();
        using (doc.LockDocument())
        using (var tr = db.TransactionManager.StartTransaction())
        {
            return fn(doc, db, ed, tr);
        }
    }

    private static T WithWriteTx<T>(Func<Autodesk.AutoCAD.ApplicationServices.Document, Database, Editor, Transaction, BlockTableRecord, T> fn)
    {
        var (doc, db, ed) = ActiveDoc();
        using (doc.LockDocument())
        using (var tr = db.TransactionManager.StartTransaction())
        {
            var bt = (BlockTable)tr.GetObject(db.BlockTableId, OpenMode.ForRead);
            var ms = (BlockTableRecord)tr.GetObject(bt[BlockTableRecord.ModelSpace], OpenMode.ForWrite);
            T res = fn(doc, db, ed, tr, ms);
            tr.Commit();
            return res;
        }
    }

    public CadDrawingInfo GetDrawingInfo()
    {
        return WithReadTx((doc, db, _, tr) =>
        {
            string fullPath = doc.Name ?? "Drawing.dwg";
            var info = new CadDrawingInfo
            {
                DrawingName = Path.GetFileName(fullPath),
                DrawingPath = fullPath,
                IsModelSpaceActive = db.TileMode,
                Insunits = db.Insunits.ToString()
            };

            var lt = (LayerTable)tr.GetObject(db.LayerTableId, OpenMode.ForRead);
            var curLayer = (LayerTableRecord)tr.GetObject(db.Clayer, OpenMode.ForRead);
            info.ActiveLayer = curLayer.Name;

            foreach (ObjectId lid in lt)
            {
                var ltr = (LayerTableRecord)tr.GetObject(lid, OpenMode.ForRead);
                info.Layers.Add(new CadLayerInfo
                {
                    Name = ltr.Name,
                    ColorIndex = ltr.Color.ColorIndex,
                    IsOff = ltr.IsOff,
                    IsFrozen = ltr.IsFrozen,
                    IsLocked = ltr.IsLocked
                });
            }
            info.LayersCount = info.Layers.Count;

            var bt = (BlockTable)tr.GetObject(db.BlockTableId, OpenMode.ForRead);
            foreach (ObjectId bid in bt)
            {
                var btr = (BlockTableRecord)tr.GetObject(bid, OpenMode.ForRead);
                if (!btr.IsLayout && !btr.IsAnonymous && !btr.Name.StartsWith("*"))
                    info.BlockDefinitions.Add(btr.Name);
            }

            var ms = (BlockTableRecord)tr.GetObject(bt[BlockTableRecord.ModelSpace], OpenMode.ForRead);
            int modelCount = 0;
            foreach (ObjectId entId in ms) { if (!entId.IsNull) modelCount++; }
            info.ModelEntityCount = modelCount;

            var tst = (TextStyleTable)tr.GetObject(db.TextStyleTableId, OpenMode.ForRead);
            foreach (ObjectId tid in tst)
            {
                var tsr = (TextStyleTableRecord)tr.GetObject(tid, OpenMode.ForRead);
                info.TextStyles.Add(new CadTextStyleInfo
                {
                    Name = tsr.Name,
                    FileName = tsr.FileName,
                    TextSize = tsr.TextSize,
                    XScale = tsr.XScale
                });
            }

            var dst = (DimStyleTable)tr.GetObject(db.DimStyleTableId, OpenMode.ForRead);
            foreach (ObjectId did in dst)
            {
                var dsr = (DimStyleTableRecord)tr.GetObject(did, OpenMode.ForRead);
                info.DimStyles.Add(dsr.Name);
            }

            var layoutDict = (DBDictionary)tr.GetObject(db.LayoutDictionaryId, OpenMode.ForRead);
            foreach (DBDictionaryEntry entry in layoutDict)
                info.Layouts.Add(entry.Key);

            info.Extents = new CadExtents
            {
                Min = new[] { db.Extmin.X, db.Extmin.Y, db.Extmin.Z },
                Max = new[] { db.Extmax.X, db.Extmax.Y, db.Extmax.Z }
            };
            return info;
        });
    }

    public List<CadEntityItem> GetSelection()
    {
        return WithReadTx((_, _, ed, tr) =>
        {
            var items = new List<CadEntityItem>();
            var psr = ed.SelectImplied();
            if (psr.Status != PromptStatus.OK || psr.Value == null)
                return items;

            foreach (SelectedObject so in psr.Value)
            {
                if (so == null || so.ObjectId.IsNull) continue;
                var ent = tr.GetObject(so.ObjectId, OpenMode.ForRead) as Entity;
                if (ent != null) items.Add(MapEntity(ent, tr));
            }
            return items;
        });
    }

    public List<CadEntityItem> QueryEntities(CadQueryFilter filter)
    {
        return WithReadTx((_, db, _, tr) =>
        {
            var items = new List<CadEntityItem>();
            var bt = (BlockTable)tr.GetObject(db.BlockTableId, OpenMode.ForRead);
            var ms = (BlockTableRecord)tr.GetObject(bt[BlockTableRecord.ModelSpace], OpenMode.ForRead);
            int max = filter.MaxCount > 0 ? filter.MaxCount : 300;

            foreach (ObjectId id in ms)
            {
                if (items.Count >= max) break;
                if (tr.GetObject(id, OpenMode.ForRead) is not Entity ent) continue;

                if (!string.IsNullOrWhiteSpace(filter.Layer) &&
                    !string.Equals(ent.Layer, filter.Layer, StringComparison.OrdinalIgnoreCase))
                    continue;

                var mapped = MapEntity(ent, tr);
                if (!string.IsNullOrWhiteSpace(filter.EntityType) &&
                    !string.Equals(mapped.EntityType, filter.EntityType, StringComparison.OrdinalIgnoreCase))
                    continue;

                if (!string.IsNullOrWhiteSpace(filter.BlockName) &&
                    !string.Equals(mapped.BlockName, filter.BlockName, StringComparison.OrdinalIgnoreCase))
                    continue;

                if (!string.IsNullOrWhiteSpace(filter.TextContains) &&
                    mapped.Text.IndexOf(filter.TextContains, StringComparison.OrdinalIgnoreCase) < 0)
                    continue;

                if (filter.WindowMin != null && filter.WindowMin.Length >= 2 &&
                    filter.WindowMax != null && filter.WindowMax.Length >= 2 &&
                    mapped.Position != null)
                {
                    if (mapped.Position[0] < filter.WindowMin[0] || mapped.Position[0] > filter.WindowMax[0] ||
                        mapped.Position[1] < filter.WindowMin[1] || mapped.Position[1] > filter.WindowMax[1])
                        continue;
                }

                items.Add(mapped);
            }
            return items;
        });
    }

    public List<CadInspectedEntity> InspectEntities(IReadOnlyList<string> handles)
    {
        return WithReadTx((_, db, _, tr) =>
        {
            var res = new List<CadInspectedEntity>();
            foreach (string hStr in handles)
            {
                if (!TryResolveHandle(db, hStr, out ObjectId id)) continue;
                if (tr.GetObject(id, OpenMode.ForRead) is not Entity ent) continue;

                var item = MapEntity(ent, tr);
                var insp = new CadInspectedEntity
                {
                    Handle = item.Handle,
                    EntityType = item.EntityType,
                    Layer = item.Layer,
                    Length = item.Length,
                    Area = item.Area,
                    Attributes = item.Attributes,
                    BoundingBox = item.BoundingBox
                };

                if (ent is Polyline pl)
                {
                    insp.Closed = pl.Closed;
                    for (int i = 0; i < pl.NumberOfVertices; i++)
                    {
                        var pt = pl.GetPoint3dAt(i);
                        insp.Vertices.Add(new[] { Math.Round(pt.X, 4), Math.Round(pt.Y, 4), Math.Round(pt.Z, 4) });
                    }
                }
                else if (ent is Line ln)
                {
                    insp.Vertices.Add(new[] { ln.StartPoint.X, ln.StartPoint.Y, ln.StartPoint.Z });
                    insp.Vertices.Add(new[] { ln.EndPoint.X, ln.EndPoint.Y, ln.EndPoint.Z });
                }

                res.Add(insp);
            }
            return res;
        });
    }

    public CadTakeoffSummary MeasureAndTakeoff(IReadOnlyList<string>? handles, string? layer)
    {
        return WithReadTx((_, db, _, tr) =>
        {
            var mappedList = new List<CadEntityItem>();
            if (handles != null && handles.Count > 0)
            {
                foreach (string h in handles)
                {
                    if (!TryResolveHandle(db, h, out ObjectId id)) continue;
                    if (tr.GetObject(id, OpenMode.ForRead) is Entity ent)
                    {
                        if (string.IsNullOrWhiteSpace(layer) || string.Equals(ent.Layer, layer, StringComparison.OrdinalIgnoreCase))
                            mappedList.Add(MapEntity(ent, tr));
                    }
                }
            }
            else
            {
                var bt = (BlockTable)tr.GetObject(db.BlockTableId, OpenMode.ForRead);
                var ms = (BlockTableRecord)tr.GetObject(bt[BlockTableRecord.ModelSpace], OpenMode.ForRead);
                foreach (ObjectId id in ms)
                {
                    if (tr.GetObject(id, OpenMode.ForRead) is not Entity ent) continue;
                    if (!string.IsNullOrWhiteSpace(layer) && !string.Equals(ent.Layer, layer, StringComparison.OrdinalIgnoreCase))
                        continue;
                    mappedList.Add(MapEntity(ent, tr));
                }
            }

            var byLayer = mappedList.GroupBy(e => e.Layer, StringComparer.OrdinalIgnoreCase)
                .Select(g => new CadTakeoffLayerSummary
                {
                    Layer = g.Key,
                    EntityCount = g.Count(),
                    TotalLength = Math.Round(g.Sum(x => x.Length), 4),
                    TotalClosedArea = Math.Round(g.Sum(x => x.Area), 4)
                }).ToList();

            var blocks = mappedList.Where(e => !string.IsNullOrWhiteSpace(e.BlockName))
                .GroupBy(e => e.BlockName, StringComparer.OrdinalIgnoreCase)
                .ToDictionary(g => g.Key, g => g.Count(), StringComparer.OrdinalIgnoreCase);

            return new CadTakeoffSummary
            {
                TotalEntities = mappedList.Count,
                GrandTotalLength = Math.Round(mappedList.Sum(x => x.Length), 4),
                GrandTotalClosedArea = Math.Round(mappedList.Sum(x => x.Area), 4),
                ByLayer = byLayer,
                BlockCounts = blocks
            };
        });
    }

    public CadNodRecord SaveNodRecord(string key, string jsonPayload)
    {
        return WithWriteTx((_, db, _, tr, _) =>
        {
            var nod = (DBDictionary)tr.GetObject(db.NamedObjectsDictionaryId, OpenMode.ForWrite);
            DBDictionary rootDict;
            if (nod.Contains(NodRootName))
            {
                rootDict = (DBDictionary)tr.GetObject(nod.GetAt(NodRootName), OpenMode.ForWrite);
            }
            else
            {
                rootDict = new DBDictionary();
                nod.SetAt(NodRootName, rootDict);
                tr.AddNewlyCreatedDBObject(rootDict, true);
            }

            string stamp = DateTimeOffset.UtcNow.ToString("O", CultureInfo.InvariantCulture);
            var xrec = new Xrecord
            {
                Data = new ResultBuffer(
                    new TypedValue((int)DxfCode.Text, jsonPayload),
                    new TypedValue((int)DxfCode.Text, stamp))
            };
            rootDict.SetAt(key, xrec);
            tr.AddNewlyCreatedDBObject(xrec, true);

            return new CadNodRecord { Key = key, PayloadJson = jsonPayload, UpdatedAtUtc = stamp };
        });
    }

    public CadNodRecord? GetNodRecord(string key)
    {
        return WithReadTx((_, db, _, tr) =>
        {
            var nod = (DBDictionary)tr.GetObject(db.NamedObjectsDictionaryId, OpenMode.ForRead);
            if (!nod.Contains(NodRootName)) return null;
            var rootDict = (DBDictionary)tr.GetObject(nod.GetAt(NodRootName), OpenMode.ForRead);
            if (!rootDict.Contains(key)) return null;
            var xrec = tr.GetObject(rootDict.GetAt(key), OpenMode.ForRead) as Xrecord;
            var tv = xrec?.Data?.AsArray();
            if (tv == null || tv.Length == 0) return null;
            return new CadNodRecord
            {
                Key = key,
                PayloadJson = tv[0].Value?.ToString() ?? "{}",
                UpdatedAtUtc = tv.Length > 1 ? (tv[1].Value?.ToString() ?? "") : ""
            };
        });
    }

    public List<CadNodRecord> ListNodRecords(string? prefix = null)
    {
        return WithReadTx((_, db, _, tr) =>
        {
            var list = new List<CadNodRecord>();
            var nod = (DBDictionary)tr.GetObject(db.NamedObjectsDictionaryId, OpenMode.ForRead);
            if (!nod.Contains(NodRootName)) return list;
            var rootDict = (DBDictionary)tr.GetObject(nod.GetAt(NodRootName), OpenMode.ForRead);
            foreach (DBDictionaryEntry entry in rootDict)
            {
                if (!string.IsNullOrWhiteSpace(prefix) && !entry.Key.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
                    continue;
                var xrec = tr.GetObject(entry.Value, OpenMode.ForRead) as Xrecord;
                var tv = xrec?.Data?.AsArray();
                list.Add(new CadNodRecord
                {
                    Key = entry.Key,
                    PayloadJson = tv != null && tv.Length > 0 ? (tv[0].Value?.ToString() ?? "{}") : "{}",
                    UpdatedAtUtc = tv != null && tv.Length > 1 ? (tv[1].Value?.ToString() ?? "") : ""
                });
            }
            return list;
        });
    }

    public bool DeleteNodRecord(string key)
    {
        return WithWriteTx((_, db, _, tr, _) =>
        {
            var nod = (DBDictionary)tr.GetObject(db.NamedObjectsDictionaryId, OpenMode.ForRead);
            if (!nod.Contains(NodRootName)) return false;
            var rootDict = (DBDictionary)tr.GetObject(nod.GetAt(NodRootName), OpenMode.ForWrite);
            if (!rootDict.Contains(key)) return false;
            rootDict.Remove(key);
            return true;
        });
    }

    public string DrawLine(double[] start, double[] end, string? layer = null, int? colorIndex = null)
    {
        return WithWriteTx((_, db, _, tr, ms) =>
        {
            var ent = new Line(Pt3(start), Pt3(end));
            ApplyLayerAndColor(db, tr, ent, layer, colorIndex);
            ms.AppendEntity(ent);
            tr.AddNewlyCreatedDBObject(ent, true);
            return ent.Handle.ToString();
        });
    }

    public string DrawPolyline(IReadOnlyList<double[]> points, bool closed = false, double constantWidth = 0.0, string? layer = null, int? colorIndex = null)
    {
        return WithWriteTx((_, db, _, tr, ms) =>
        {
            var pl = new Polyline(points.Count);
            for (int i = 0; i < points.Count; i++)
                pl.AddVertexAt(i, Pt2(points[i]), 0, constantWidth, constantWidth);
            pl.Closed = closed;
            ApplyLayerAndColor(db, tr, pl, layer, colorIndex);
            ms.AppendEntity(pl);
            tr.AddNewlyCreatedDBObject(pl, true);
            return pl.Handle.ToString();
        });
    }

    public string DrawRectangle(double[] min, double[] max, double constantWidth = 0.0, string? layer = null, int? colorIndex = null)
    {
        var pts = new[]
        {
            new[] { min[0], min[1], 0.0 },
            new[] { max[0], min[1], 0.0 },
            new[] { max[0], max[1], 0.0 },
            new[] { min[0], max[1], 0.0 }
        };
        return DrawPolyline(pts, true, constantWidth, layer, colorIndex);
    }

    public string DrawCircle(double[] center, double radius, string? layer = null, int? colorIndex = null)
    {
        return WithWriteTx((_, db, _, tr, ms) =>
        {
            var c = new Circle(Pt3(center), Vector3d.ZAxis, Math.Max(0.01, radius));
            ApplyLayerAndColor(db, tr, c, layer, colorIndex);
            ms.AppendEntity(c);
            tr.AddNewlyCreatedDBObject(c, true);
            return c.Handle.ToString();
        });
    }

    public string DrawArc(double[] center, double radius, double startAngleDeg, double endAngleDeg, string? layer = null, int? colorIndex = null)
    {
        return WithWriteTx((_, db, _, tr, ms) =>
        {
            var a = new Arc(Pt3(center), Math.Max(0.01, radius), startAngleDeg * Math.PI / 180.0, endAngleDeg * Math.PI / 180.0);
            ApplyLayerAndColor(db, tr, a, layer, colorIndex);
            ms.AppendEntity(a);
            tr.AddNewlyCreatedDBObject(a, true);
            return a.Handle.ToString();
        });
    }

    public string DrawText(double[] position, string text, double height = 250.0, double rotationDeg = 0.0, string? layer = null, int? colorIndex = null)
    {
        return WithWriteTx((_, db, _, tr, ms) =>
        {
            var t = new DBText
            {
                Position = Pt3(position),
                TextString = text,
                Height = Math.Max(1.0, height),
                Rotation = rotationDeg * Math.PI / 180.0
            };
            ApplyLayerAndColor(db, tr, t, layer, colorIndex);
            ms.AppendEntity(t);
            tr.AddNewlyCreatedDBObject(t, true);
            return t.Handle.ToString();
        });
    }

    public string DrawMText(double[] position, string text, double height = 250.0, double width = 2000.0, string? layer = null, int? colorIndex = null)
    {
        return WithWriteTx((_, db, _, tr, ms) =>
        {
            var mt = new MText
            {
                Location = Pt3(position),
                Contents = text,
                TextHeight = Math.Max(1.0, height),
                Width = Math.Max(10.0, width)
            };
            ApplyLayerAndColor(db, tr, mt, layer, colorIndex);
            ms.AppendEntity(mt);
            tr.AddNewlyCreatedDBObject(mt, true);
            return mt.Handle.ToString();
        });
    }

    public string DrawDimension(double[] p1, double[] p2, double offset = 500.0, string? text = null, string? layer = null)
    {
        return WithWriteTx((_, db, _, tr, ms) =>
        {
            var pt1 = Pt3(p1);
            var pt2 = Pt3(p2);
            var dir = (pt2 - pt1);
            var perp = dir.Length > 1e-6 ? new Vector3d(-dir.Y, dir.X, 0).GetNormal() : Vector3d.YAxis;
            var dimPt = new Point3d((pt1.X + pt2.X) * 0.5 + perp.X * offset, (pt1.Y + pt2.Y) * 0.5 + perp.Y * offset, 0);
            var dim = new AlignedDimension(pt1, pt2, dimPt, text ?? string.Empty, db.Dimstyle);
            ApplyLayerAndColor(db, tr, dim, layer, null);
            ms.AppendEntity(dim);
            tr.AddNewlyCreatedDBObject(dim, true);
            return dim.Handle.ToString();
        });
    }

    public string DrawHatch(IReadOnlyList<double[]> boundaryPoints, string pattern = "SOLID", double scale = 1.0, string? layer = null, int? colorIndex = null)
    {
        return WithWriteTx((_, db, _, tr, ms) =>
        {
            var boundary = new Polyline(boundaryPoints.Count);
            for (int i = 0; i < boundaryPoints.Count; i++)
                boundary.AddVertexAt(i, Pt2(boundaryPoints[i]), 0, 0, 0);
            boundary.Closed = true;
            ApplyLayerAndColor(db, tr, boundary, layer, colorIndex);
            ms.AppendEntity(boundary);
            tr.AddNewlyCreatedDBObject(boundary, true);

            var hatch = new Hatch();
            ApplyLayerAndColor(db, tr, hatch, layer, colorIndex);
            hatch.SetHatchPattern(HatchPatternType.PreDefined, pattern);
            hatch.PatternScale = Math.Max(0.01, scale);
            ms.AppendEntity(hatch);
            tr.AddNewlyCreatedDBObject(hatch, true);
            hatch.Associative = false;
            hatch.AppendLoop(HatchLoopTypes.Outermost, new ObjectIdCollection(new[] { boundary.ObjectId }));
            hatch.EvaluateHatch(true);
            return hatch.Handle.ToString();
        });
    }

    public string DrawTable(double[] position, string? title, IReadOnlyList<string> headers, IReadOnlyList<IReadOnlyList<string>> rows, double rowHeight = 600.0, double columnWidth = 2200.0, double textHeight = 220.0, string? layer = null)
    {
        return WithWriteTx((_, db, _, tr, ms) =>
        {
            int colCount = Math.Max(1, headers.Count > 0 ? headers.Count : (rows.Count > 0 ? rows[0].Count : 1));
            int titleRows = string.IsNullOrWhiteSpace(title) ? 0 : 1;
            int headerRows = headers.Count > 0 ? 1 : 0;
            int totalRows = titleRows + headerRows + rows.Count;

            var tb = new Table
            {
                TableStyle = db.Tablestyle,
                Position = Pt3(position)
            };
            tb.SetSize(Math.Max(1, totalRows), colCount);
            tb.SetRowHeight(Math.Max(100, rowHeight));
            tb.SetColumnWidth(Math.Max(300, columnWidth));

            int r = 0;
            if (titleRows == 1)
            {
                if (colCount > 1) tb.MergeCells(CellRange.Create(tb, 0, 0, 0, colCount - 1));
                tb.Cells[0, 0].TextString = title!;
                tb.Cells[0, 0].TextHeight = textHeight * 1.15;
                r++;
            }
            if (headerRows == 1)
            {
                for (int c = 0; c < headers.Count && c < colCount; c++)
                {
                    tb.Cells[r, c].TextString = headers[c];
                    tb.Cells[r, c].TextHeight = textHeight;
                }
                r++;
            }
            foreach (var row in rows)
            {
                for (int c = 0; c < row.Count && c < colCount; c++)
                {
                    tb.Cells[r, c].TextString = row[c];
                    tb.Cells[r, c].TextHeight = textHeight;
                }
                r++;
            }
            tb.GenerateLayout();
            ApplyLayerAndColor(db, tr, tb, layer, null);
            ms.AppendEntity(tb);
            tr.AddNewlyCreatedDBObject(tb, true);
            return tb.Handle.ToString();
        });
    }

    public bool CreateLayer(string name, int colorIndex = 7)
    {
        return WithWriteTx((_, db, _, tr, _) =>
        {
            EnsureLayer(db, tr, name, colorIndex);
            return true;
        });
    }

    public bool SetActiveLayer(string name)
    {
        return WithWriteTx((_, db, _, tr, _) =>
        {
            var lt = (LayerTable)tr.GetObject(db.LayerTableId, OpenMode.ForRead);
            if (!lt.Has(name)) return false;
            db.Clayer = lt[name];
            return true;
        });
    }

    public bool ManageLayer(string name, bool? isOff = null, bool? isLocked = null, bool? isFrozen = null, int? colorIndex = null)
    {
        return WithWriteTx((_, db, _, tr, _) =>
        {
            var lt = (LayerTable)tr.GetObject(db.LayerTableId, OpenMode.ForRead);
            if (!lt.Has(name)) return false;
            var ltr = (LayerTableRecord)tr.GetObject(lt[name], OpenMode.ForWrite);
            if (isOff.HasValue) ltr.IsOff = isOff.Value;
            if (isLocked.HasValue) ltr.IsLocked = isLocked.Value;
            if (isFrozen.HasValue) ltr.IsFrozen = isFrozen.Value;
            if (colorIndex.HasValue) ltr.Color = AcadColor.FromColorIndex(ColorMethod.ByAci, (short)colorIndex.Value);
            return true;
        });
    }

    public string InsertBlock(string blockName, double[] position, double scale = 1.0, double rotationDeg = 0.0, string? layer = null, Dictionary<string, string>? attributes = null)
    {
        return WithWriteTx((_, db, _, tr, ms) =>
        {
            var bt = (BlockTable)tr.GetObject(db.BlockTableId, OpenMode.ForRead);
            if (!bt.Has(blockName))
                throw new InvalidOperationException($"Block '{blockName}' không tồn tại trong bản vẽ.");

            var blkDefId = bt[blockName];
            var br = new BlockReference(Pt3(position), blkDefId)
            {
                ScaleFactors = new Scale3d(scale),
                Rotation = rotationDeg * Math.PI / 180.0
            };
            ApplyLayerAndColor(db, tr, br, layer, null);
            ms.AppendEntity(br);
            tr.AddNewlyCreatedDBObject(br, true);

            var btr = (BlockTableRecord)tr.GetObject(blkDefId, OpenMode.ForRead);
            foreach (ObjectId attDefId in btr)
            {
                if (tr.GetObject(attDefId, OpenMode.ForRead) is AttributeDefinition ad && !ad.Constant)
                {
                    var ar = new AttributeReference();
                    ar.SetAttributeFromBlock(ad, br.BlockTransform);
                    if (attributes != null && attributes.TryGetValue(ad.Tag, out var val))
                        ar.TextString = val;
                    br.AttributeCollection.AppendAttribute(ar);
                    tr.AddNewlyCreatedDBObject(ar, true);
                }
            }
            return br.Handle.ToString();
        });
    }

    public bool CreateBlock(string name, double[] basePoint, IReadOnlyList<string> handles, bool eraseSource = false)
    {
        return WithWriteTx((_, db, _, tr, ms) =>
        {
            var bt = (BlockTable)tr.GetObject(db.BlockTableId, OpenMode.ForWrite);
            if (bt.Has(name)) return false;

            var btr = new BlockTableRecord { Name = name, Origin = Pt3(basePoint) };
            bt.Add(btr);
            tr.AddNewlyCreatedDBObject(btr, true);

            var ids = new ObjectIdCollection();
            foreach (string h in handles)
            {
                if (TryResolveHandle(db, h, out ObjectId id)) ids.Add(id);
            }
            var map = new IdMapping();
            db.DeepCloneObjects(ids, btr.ObjectId, map, false);
            if (eraseSource)
            {
                foreach (ObjectId id in ids)
                {
                    if (tr.GetObject(id, OpenMode.ForWrite) is Entity ent) ent.Erase();
                }
            }
            return true;
        });
    }

    public int UpdateBlockAttributes(string handle, Dictionary<string, string> attributes)
    {
        return WithWriteTx((_, db, _, tr, _) =>
        {
            if (!TryResolveHandle(db, handle, out ObjectId id)) return 0;
            if (tr.GetObject(id, OpenMode.ForRead) is not BlockReference br) return 0;
            int n = 0;
            foreach (ObjectId attId in br.AttributeCollection)
            {
                if (tr.GetObject(attId, OpenMode.ForWrite) is AttributeReference ar &&
                    attributes.TryGetValue(ar.Tag, out var val))
                {
                    ar.TextString = val;
                    n++;
                }
            }
            return n;
        });
    }

    public int DeleteEntities(IReadOnlyList<string> handles)
    {
        return WithWriteTx((_, db, _, tr, _) =>
        {
            int n = 0;
            foreach (string h in handles)
            {
                if (TryResolveHandle(db, h, out ObjectId id) && tr.GetObject(id, OpenMode.ForWrite) is Entity ent)
                {
                    ent.Erase();
                    n++;
                }
            }
            return n;
        });
    }

    public int MoveEntities(IReadOnlyList<string> handles, double[] displacement)
    {
        var mat = Matrix3d.Displacement(new Vector3d(displacement[0], displacement[1], displacement.Length > 2 ? displacement[2] : 0));
        return TransformEntities(handles, mat);
    }

    public List<string> CopyEntities(IReadOnlyList<string> handles, double[] displacement)
    {
        return WithWriteTx((_, db, _, tr, ms) =>
        {
            var mat = Matrix3d.Displacement(new Vector3d(displacement[0], displacement[1], displacement.Length > 2 ? displacement[2] : 0));
            var created = new List<string>();
            foreach (string h in handles)
            {
                if (!TryResolveHandle(db, h, out ObjectId id)) continue;
                if (tr.GetObject(id, OpenMode.ForRead) is not Entity ent) continue;
                var clone = (Entity)ent.Clone();
                clone.TransformBy(mat);
                ms.AppendEntity(clone);
                tr.AddNewlyCreatedDBObject(clone, true);
                created.Add(clone.Handle.ToString());
            }
            return created;
        });
    }

    public int RotateEntities(IReadOnlyList<string> handles, double[] basePoint, double angleDeg)
    {
        var mat = Matrix3d.Rotation(angleDeg * Math.PI / 180.0, Vector3d.ZAxis, Pt3(basePoint));
        return TransformEntities(handles, mat);
    }

    public int ScaleEntities(IReadOnlyList<string> handles, double[] basePoint, double scaleFactor)
    {
        var mat = Matrix3d.Scaling(scaleFactor, Pt3(basePoint));
        return TransformEntities(handles, mat);
    }

    public List<string> MirrorEntities(IReadOnlyList<string> handles, double[] axisStart, double[] axisEnd, bool eraseSource = false)
    {
        return WithWriteTx((_, db, _, tr, ms) =>
        {
            var mat = Matrix3d.Mirroring(new Line3d(Pt3(axisStart), Pt3(axisEnd)));
            var created = new List<string>();
            foreach (string h in handles)
            {
                if (!TryResolveHandle(db, h, out ObjectId id)) continue;
                if (tr.GetObject(id, OpenMode.ForWrite) is not Entity ent) continue;
                var clone = (Entity)ent.Clone();
                clone.TransformBy(mat);
                ms.AppendEntity(clone);
                tr.AddNewlyCreatedDBObject(clone, true);
                created.Add(clone.Handle.ToString());
                if (eraseSource) ent.Erase();
            }
            return created;
        });
    }

    public int ChangeLayer(IReadOnlyList<string> handles, string layer, int? colorIndex = null)
    {
        return WithWriteTx((_, db, _, tr, _) =>
        {
            EnsureLayer(db, tr, layer, colorIndex ?? 7);
            int n = 0;
            foreach (string h in handles)
            {
                if (TryResolveHandle(db, h, out ObjectId id) && tr.GetObject(id, OpenMode.ForWrite) is Entity ent)
                {
                    ent.Layer = layer;
                    if (colorIndex.HasValue)
                        ent.Color = AcadColor.FromColorIndex(ColorMethod.ByAci, (short)colorIndex.Value);
                    n++;
                }
            }
            return n;
        });
    }

    public bool ZoomExtents()
    {
        return WithReadTx((doc, db, ed, _) =>
        {
            db.UpdateExt(true);
            return ZoomBox(ed, db.Extmin, db.Extmax);
        });
    }

    public bool ZoomWindow(double[] min, double[] max)
    {
        return WithReadTx((_, _, ed, _) => ZoomBox(ed, Pt3(min), Pt3(max)));
    }

    public int HighlightEntities(IReadOnlyList<string> handles, int colorIndex = 3, bool zoomToFit = true)
    {
        return WithWriteTx((_, db, ed, tr, _) =>
        {
            var totalExt = new Extents3d();
            bool hasExt = false;
            var ids = new List<ObjectId>();

            foreach (string h in handles)
            {
                if (!TryResolveHandle(db, h, out ObjectId id)) continue;
                if (tr.GetObject(id, OpenMode.ForWrite) is not Entity ent) continue;
                ent.Color = AcadColor.FromColorIndex(ColorMethod.ByAci, (short)colorIndex);
                ids.Add(id);
                try
                {
                    var ext = ent.GeometricExtents;
                    if (!hasExt) { totalExt = ext; hasExt = true; }
                    else totalExt.AddExtents(ext);
                }
                catch { }
            }

            if (ids.Count > 0)
            {
                ed.SetImpliedSelection(ids.ToArray());
                if (zoomToFit && hasExt)
                {
                    var pad = Math.Max(totalExt.MaxPoint.X - totalExt.MinPoint.X, totalExt.MaxPoint.Y - totalExt.MinPoint.Y) * 0.25 + 500;
                    ZoomBox(ed, new Point3d(totalExt.MinPoint.X - pad, totalExt.MinPoint.Y - pad, 0),
                                new Point3d(totalExt.MaxPoint.X + pad, totalExt.MaxPoint.Y + pad, 0));
                }
            }
            ed.Regen();
            return ids.Count;
        });
    }

    public bool Regen()
    {
        return WithReadTx((_, _, ed, _) => { ed.Regen(); return true; });
    }

    public bool SendCommand(string command)
    {
        var (doc, _, _) = ActiveDoc();
        doc.SendStringToExecute(command.EndsWith("\n") ? command : command + "\n", true, false, false);
        return true;
    }

    public PlotToPdfResult PlotToPdf(PlotToPdfInput input)
    {
        var (doc, _, _) = ActiveDoc();
        string outDir = string.IsNullOrWhiteSpace(input.OutputFolder)
            ? (Path.GetDirectoryName(doc.Name) ?? Path.GetTempPath())
            : input.OutputFolder;
        Directory.CreateDirectory(outDir);
        string fileName = string.IsNullOrWhiteSpace(input.FileName) ? "HoSo_zOfit.pdf" : input.FileName;
        if (!fileName.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase)) fileName += ".pdf";
        string fullOut = Path.Combine(outDir, fileName);

        // Clean non-modal AutoCAD -PLOT command sequence (ModelSpace Extents -> PDF)
        string printer = string.IsNullOrWhiteSpace(input.Printer) ? "DWG To PDF.pc3" : input.Printer;
        string paper = string.IsNullOrWhiteSpace(input.PaperSize) ? "ISO_full_bleed_A1_(841.00_x_594.00_MM)" : input.PaperSize;
        string ctb = string.IsNullOrWhiteSpace(input.StyleSheet) ? "monochrome.ctb" : input.StyleSheet;
        string plotCmd = $"-PLOT\nY\nModel\n{printer}\n{paper}\nM\nL\nN\nE\nF\nC\nY\n{ctb}\nY\nA\n\"{fullOut}\"\nN\nY\n";
        doc.SendStringToExecute(plotCmd, true, false, false);

        return new PlotToPdfResult
        {
            Success = true,
            OutputPath = fullOut,
            Message = $"Dispatched AutoCAD PlotToPdf -> {fullOut}"
        };
    }

    private int TransformEntities(IReadOnlyList<string> handles, Matrix3d mat)
    {
        return WithWriteTx((_, db, _, tr, _) =>
        {
            int n = 0;
            foreach (string h in handles)
            {
                if (TryResolveHandle(db, h, out ObjectId id) && tr.GetObject(id, OpenMode.ForWrite) is Entity ent)
                {
                    ent.TransformBy(mat);
                    n++;
                }
            }
            return n;
        });
    }

    private static bool ZoomBox(Editor ed, Point3d minPt, Point3d maxPt)
    {
        double w = Math.Max(100, Math.Abs(maxPt.X - minPt.X));
        double h = Math.Max(100, Math.Abs(maxPt.Y - minPt.Y));
        using var view = ed.GetCurrentView();
        view.CenterPoint = new Point2d((minPt.X + maxPt.X) * 0.5, (minPt.Y + maxPt.Y) * 0.5);
        view.Width = w * 1.15;
        view.Height = h * 1.15;
        ed.SetCurrentView(view);
        return true;
    }

    private static void EnsureLayer(Database db, Transaction tr, string layerName, int colorIndex)
    {
        var lt = (LayerTable)tr.GetObject(db.LayerTableId, OpenMode.ForRead);
        if (lt.Has(layerName)) return;
        lt.UpgradeOpen();
        var ltr = new LayerTableRecord
        {
            Name = layerName,
            Color = AcadColor.FromColorIndex(ColorMethod.ByAci, (short)colorIndex)
        };
        lt.Add(ltr);
        tr.AddNewlyCreatedDBObject(ltr, true);
    }

    private static void ApplyLayerAndColor(Database db, Transaction tr, Entity ent, string? layer, int? colorIndex)
    {
        if (!string.IsNullOrWhiteSpace(layer))
        {
            EnsureLayer(db, tr, layer!, colorIndex ?? 7);
            ent.Layer = layer!;
        }
        if (colorIndex.HasValue)
            ent.Color = AcadColor.FromColorIndex(ColorMethod.ByAci, (short)colorIndex.Value);
    }

    private static bool TryResolveHandle(Database db, string handleHex, out ObjectId id)
    {
        id = ObjectId.Null;
        if (!long.TryParse(handleHex, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out long val))
            return false;
        return db.TryGetObjectId(new Handle(val), out id);
    }

    private static CadEntityItem MapEntity(Entity ent, Transaction tr)
    {
        var item = new CadEntityItem
        {
            Handle = ent.Handle.ToString(),
            EntityType = ent.GetType().Name.ToUpperInvariant(),
            Layer = ent.Layer
        };

        if (ent is DBText dbt)
        {
            item.EntityType = "TEXT";
            item.Text = dbt.TextString;
            item.Position = new[] { dbt.Position.X, dbt.Position.Y, dbt.Position.Z };
        }
        else if (ent is MText mt)
        {
            item.EntityType = "MTEXT";
            item.Text = mt.Text;
            item.Position = new[] { mt.Location.X, mt.Location.Y, mt.Location.Z };
        }
        else if (ent is Dimension dim)
        {
            item.EntityType = "DIMENSION";
            item.Text = string.IsNullOrWhiteSpace(dim.DimensionText) ? dim.Measurement.ToString("0.###", CultureInfo.InvariantCulture) : dim.DimensionText;
            item.Position = new[] { dim.TextPosition.X, dim.TextPosition.Y, dim.TextPosition.Z };
            item.Length = Math.Round(dim.Measurement, 4);
        }
        else if (ent is Polyline pl)
        {
            item.EntityType = "LWPOLYLINE";
            item.Length = Math.Round(pl.Length, 4);
            try { item.Area = pl.Closed ? Math.Round(pl.Area, 4) : 0; } catch { }
            if (pl.NumberOfVertices > 0)
            {
                var p0 = pl.GetPoint3dAt(0);
                item.Position = new[] { p0.X, p0.Y, p0.Z };
            }
        }
        else if (ent is Line ln)
        {
            item.EntityType = "LINE";
            item.Length = Math.Round(ln.Length, 4);
            item.Position = new[] { ln.StartPoint.X, ln.StartPoint.Y, ln.StartPoint.Z };
        }
        else if (ent is Circle cir)
        {
            item.EntityType = "CIRCLE";
            item.Length = Math.Round(cir.Circumference, 4);
            item.Area = Math.Round(cir.Area, 4);
            item.Position = new[] { cir.Center.X, cir.Center.Y, cir.Center.Z };
        }
        else if (ent is Hatch ht)
        {
            item.EntityType = "HATCH";
            try { item.Area = Math.Round(ht.Area, 4); } catch { }
        }
        else if (ent is BlockReference br)
        {
            item.EntityType = "INSERT";
            item.BlockName = br.Name;
            item.Position = new[] { br.Position.X, br.Position.Y, br.Position.Z };
            foreach (ObjectId attId in br.AttributeCollection)
            {
                if (tr.GetObject(attId, OpenMode.ForRead) is AttributeReference ar)
                    item.Attributes[ar.Tag] = ar.TextString;
            }
            item.Text = string.Join(" | ", item.Attributes.Select(kv => $"{kv.Key}={kv.Value}"));
        }

        try
        {
            var ext = ent.GeometricExtents;
            item.BoundingBox = new CadExtents
            {
                Min = new[] { ext.MinPoint.X, ext.MinPoint.Y, ext.MinPoint.Z },
                Max = new[] { ext.MaxPoint.X, ext.MaxPoint.Y, ext.MaxPoint.Z }
            };
        }
        catch { }

        return item;
    }

    private static Point3d Pt3(double[] p) => new(p.Length > 0 ? p[0] : 0, p.Length > 1 ? p[1] : 0, p.Length > 2 ? p[2] : 0);
    private static Point2d Pt2(double[] p) => new(p.Length > 0 ? p[0] : 0, p.Length > 1 ? p[1] : 0);
}
