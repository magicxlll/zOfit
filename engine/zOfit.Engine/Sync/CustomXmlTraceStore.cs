using System.Globalization;
using System.Security;
using System.Xml.Linq;

namespace ZOfit.Engine.Sync;

public sealed class CustomXmlTraceEntry
{
    public string ElementId { get; set; } = string.Empty;
    public string CadHandle { get; set; } = string.Empty;
    public string NodKey { get; set; } = string.Empty;
    public string SheetName { get; set; } = string.Empty;
    public int DetailRow { get; set; }
    public string ContentHash { get; set; } = string.Empty;
    public string SyncedAtUtc { get; set; } = string.Empty;
}

/// <summary>
/// Generates and parses OOXML <c>CustomXMLParts</c> XML payloads (<c>&lt;zOfitTrace&gt;</c>)
/// to store bidirectional <c>ElementId &lt;-&gt; CadHandle &lt;-&gt; NodKey</c> links invisibly inside
/// standard Excel 2007-365 workbooks without affecting cell formulas or formatting.
/// </summary>
public static class CustomXmlTraceStore
{
    public const string XmlNamespace = "urn:zofit:qs:trace:v1";

    public static string Serialize(string workbookKey, IEnumerable<CustomXmlTraceEntry> entries)
    {
        XNamespace ns = XmlNamespace;
        var root = new XElement(ns + "zOfitTrace",
            new XAttribute("version", "1.0"),
            new XAttribute("workbookKey", SecurityElement.Escape(workbookKey) ?? string.Empty),
            new XAttribute("updatedAtUtc", DateTimeOffset.UtcNow.ToString("O", CultureInfo.InvariantCulture)));

        foreach (var e in entries)
        {
            root.Add(new XElement(ns + "link",
                new XAttribute("elementId", e.ElementId ?? string.Empty),
                new XAttribute("cadHandle", e.CadHandle ?? string.Empty),
                new XAttribute("nodKey", e.NodKey ?? string.Empty),
                new XAttribute("sheetName", e.SheetName ?? string.Empty),
                new XAttribute("detailRow", e.DetailRow.ToString(CultureInfo.InvariantCulture)),
                new XAttribute("contentHash", e.ContentHash ?? string.Empty),
                new XAttribute("syncedAtUtc", string.IsNullOrWhiteSpace(e.SyncedAtUtc)
                    ? DateTimeOffset.UtcNow.ToString("O", CultureInfo.InvariantCulture)
                    : e.SyncedAtUtc)));
        }

        return new XDocument(new XDeclaration("1.0", "utf-8", "yes"), root).ToString(SaveOptions.DisableFormatting);
    }

    public static (string WorkbookKey, List<CustomXmlTraceEntry> Entries) Parse(string xml)
    {
        if (string.IsNullOrWhiteSpace(xml))
            throw new InvalidDataException("Empty CustomXMLParts trace XML.");

        var doc = XDocument.Parse(xml);
        var root = doc.Root ?? throw new InvalidDataException("Missing XML root element.");
        if (!string.Equals(root.Name.LocalName, "zOfitTrace", StringComparison.Ordinal))
            throw new InvalidDataException($"Unexpected root element '{root.Name.LocalName}'.");

        string wbKey = root.Attribute("workbookKey")?.Value ?? string.Empty;
        var list = new List<CustomXmlTraceEntry>();
        foreach (var el in root.Elements())
        {
            if (!string.Equals(el.Name.LocalName, "link", StringComparison.Ordinal)) continue;
            list.Add(new CustomXmlTraceEntry
            {
                ElementId = el.Attribute("elementId")?.Value ?? string.Empty,
                CadHandle = el.Attribute("cadHandle")?.Value ?? string.Empty,
                NodKey = el.Attribute("nodKey")?.Value ?? string.Empty,
                SheetName = el.Attribute("sheetName")?.Value ?? string.Empty,
                DetailRow = int.TryParse(el.Attribute("detailRow")?.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int r) ? r : 0,
                ContentHash = el.Attribute("contentHash")?.Value ?? string.Empty,
                SyncedAtUtc = el.Attribute("syncedAtUtc")?.Value ?? string.Empty
            });
        }
        return (wbKey, list);
    }
}
