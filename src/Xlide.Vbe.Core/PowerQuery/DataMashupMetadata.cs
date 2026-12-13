using System.Buffers.Binary;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;

namespace Xlide.Vbe.Core.PowerQuery;

/// <summary>
/// Read-only parser for Excel's <c>DataMashup</c> CustomXMLPart (<c>[MS-QDEFF]</c>).
/// Extracts Power Query folders (QueryGroups), per-query group assignment, UI order,
/// and result-type hints that <c>Workbook.Queries</c> does not expose.
/// Never writes back to CustomXMLParts.
/// </summary>
public static class DataMashupMetadata
{
    public const string MashupNamespace = "http://schemas.microsoft.com/DataMashup";

    public sealed record QueryGroupInfo(
        string Id,
        string Name,
        string Description,
        string? ParentId,
        int Order);

    public sealed record QueryEntryInfo(
        string QueryName,
        string? GroupId,
        int? Order,
        bool IsParameterQuery,
        string? ResultType);

    public sealed record MashupSnapshot(
        IReadOnlyList<QueryGroupInfo> Groups,
        IReadOnlyDictionary<string, QueryEntryInfo> Entries)
    {
        public static MashupSnapshot Empty { get; } = new(
            [],
            new Dictionary<string, QueryEntryInfo>(StringComparer.OrdinalIgnoreCase));
    }

    /// <summary>
    /// Parses the XML text of a <c>DataMashup</c> CustomXMLPart into query groups and entry metadata.
    /// Returns <see cref="MashupSnapshot.Empty"/> if the XML is absent, malformed, or uses an unknown layout.
    /// </summary>
    public static MashupSnapshot ParseCustomXml(string? customXml)
    {
        if (string.IsNullOrWhiteSpace(customXml))
        {
            return MashupSnapshot.Empty;
        }

        string base64;
        try
        {
            var doc = XDocument.Parse(customXml, LoadOptions.None);
            base64 = doc.Root?.Value?.Trim() ?? string.Empty;
        }
        catch
        {
            return MashupSnapshot.Empty;
        }

        if (base64.Length == 0)
        {
            return MashupSnapshot.Empty;
        }

        byte[] bytes;
        try
        {
            bytes = Convert.FromBase64String(base64);
        }
        catch
        {
            return MashupSnapshot.Empty;
        }

        return ParseBinary(bytes);
    }

    /// <summary>
    /// Parses the raw binary <c>[MS-QDEFF]</c> payload decoded from Base64.
    /// </summary>
    public static MashupSnapshot ParseBinary(ReadOnlySpan<byte> payload)
    {
        // Header: uint32 Version (0) + uint32 PackagePartsLength
        if (payload.Length < 8)
        {
            return MashupSnapshot.Empty;
        }

        var version = BinaryPrimitives.ReadUInt32LittleEndian(payload[..4]);
        if (version != 0)
        {
            return MashupSnapshot.Empty;
        }

        var packageLength = BinaryPrimitives.ReadUInt32LittleEndian(payload.Slice(4, 4));
        var offset = 8L + packageLength;
        if (offset + 4 > payload.Length)
        {
            return MashupSnapshot.Empty;
        }

        // Permissions section: uint32 PermissionsLength + bytes
        var permissionsLength = BinaryPrimitives.ReadUInt32LittleEndian(payload.Slice((int)offset, 4));
        offset += 4L + permissionsLength;
        if (offset + 4 > payload.Length)
        {
            return MashupSnapshot.Empty;
        }

        // Metadata section: uint32 MetadataLength + (uint32 MetaVersion + uint32 MetaXmlLength + UTF-8 XML + ...)
        var metadataLength = BinaryPrimitives.ReadUInt32LittleEndian(payload.Slice((int)offset, 4));
        offset += 4L;
        if (metadataLength < 8 || offset + metadataLength > payload.Length)
        {
            return MashupSnapshot.Empty;
        }

        var metadataSlice = payload.Slice((int)offset, (int)metadataLength);
        var metaXmlLength = BinaryPrimitives.ReadUInt32LittleEndian(metadataSlice.Slice(4, 4));
        if (metaXmlLength == 0 || 8L + metaXmlLength > metadataSlice.Length)
        {
            return MashupSnapshot.Empty;
        }

        var xmlBytes = metadataSlice.Slice(8, (int)metaXmlLength);
        // Strip optional UTF-8 BOM if present
        if (xmlBytes.Length >= 3 && xmlBytes[0] == 0xEF && xmlBytes[1] == 0xBB && xmlBytes[2] == 0xBF)
        {
            xmlBytes = xmlBytes[3..];
        }

        string xmlText;
        try
        {
            xmlText = Encoding.UTF8.GetString(xmlBytes);
        }
        catch
        {
            return MashupSnapshot.Empty;
        }

        return ParseMetadataXml(xmlText);
    }

    /// <summary>
    /// Parses the inner <c>LocalPackageMetadataFile</c> XML extracted from the metadata section.
    /// </summary>
    public static MashupSnapshot ParseMetadataXml(string? metadataXml)
    {
        if (string.IsNullOrWhiteSpace(metadataXml))
        {
            return MashupSnapshot.Empty;
        }

        XDocument doc;
        try
        {
            doc = XDocument.Parse(metadataXml, LoadOptions.None);
        }
        catch
        {
            return MashupSnapshot.Empty;
        }

        var groups = new List<QueryGroupInfo>();
        var entries = new Dictionary<string, QueryEntryInfo>(StringComparer.OrdinalIgnoreCase);

        foreach (var item in doc.Descendants().Where(e => e.Name.LocalName == "Item"))
        {
            var location = item.Elements().FirstOrDefault(e => e.Name.LocalName == "ItemLocation");
            var itemType = location?.Elements().FirstOrDefault(e => e.Name.LocalName == "ItemType")?.Value ?? string.Empty;
            var itemPath = location?.Elements().FirstOrDefault(e => e.Name.LocalName == "ItemPath")?.Value ?? string.Empty;

            var stableEntries = item.Elements().FirstOrDefault(e => e.Name.LocalName == "StableEntries");
            if (stableEntries is null)
            {
                continue;
            }

            string? groupId = null;
            int? order = null;
            var isParameter = false;
            string? resultType = null;

            foreach (var entry in stableEntries.Elements().Where(e => e.Name.LocalName == "Entry"))
            {
                var typeAttr = entry.Attribute("Type")?.Value ?? string.Empty;
                var rawVal = entry.Attribute("Value")?.Value ?? string.Empty;

                if (string.Equals(typeAttr, "QueryGroups", StringComparison.OrdinalIgnoreCase))
                {
                    var json = UnwrapStringEntry(rawVal);
                    ParseQueryGroupsJson(json, groups);
                }
                else if (string.Equals(typeAttr, "QueryGroupID", StringComparison.OrdinalIgnoreCase))
                {
                    var decoded = UnwrapStringEntry(rawVal);
                    if (!string.IsNullOrWhiteSpace(decoded))
                    {
                        groupId = decoded;
                    }
                }
                else if (string.Equals(typeAttr, "Order", StringComparison.OrdinalIgnoreCase))
                {
                    if (TryUnwrapIntEntry(rawVal, out var parsedOrder))
                    {
                        order = parsedOrder;
                    }
                }
                else if (string.Equals(typeAttr, "IsParameterQuery", StringComparison.OrdinalIgnoreCase))
                {
                    if (TryUnwrapIntEntry(rawVal, out var flag))
                    {
                        isParameter = flag != 0;
                    }
                    else if (string.Equals(UnwrapStringEntry(rawVal), "true", StringComparison.OrdinalIgnoreCase))
                    {
                        isParameter = true;
                    }
                }
                else if (string.Equals(typeAttr, "ResultType", StringComparison.OrdinalIgnoreCase))
                {
                    var decoded = UnwrapStringEntry(rawVal);
                    if (!string.IsNullOrWhiteSpace(decoded))
                    {
                        resultType = decoded;
                    }
                }
            }

            if (string.Equals(itemType, "Formula", StringComparison.OrdinalIgnoreCase)
                && itemPath.StartsWith("Section1/", StringComparison.OrdinalIgnoreCase))
            {
                var rawName = itemPath["Section1/".Length..];
                string queryName;
                try
                {
                    queryName = Uri.UnescapeDataString(rawName);
                }
                catch
                {
                    queryName = rawName;
                }

                if (!string.IsNullOrWhiteSpace(queryName))
                {
                    entries[queryName] = new QueryEntryInfo(
                        queryName,
                        groupId,
                        order,
                        isParameter,
                        resultType);
                }
            }
        }

        groups.Sort(static (a, b) =>
        {
            var cmp = a.Order.CompareTo(b.Order);
            return cmp != 0 ? cmp : StringComparer.OrdinalIgnoreCase.Compare(a.Name, b.Name);
        });

        return new MashupSnapshot(groups, entries);
    }

    private static string UnwrapStringEntry(string raw)
    {
        if (raw.Length > 0 && raw[0] == 's')
        {
            return raw[1..];
        }

        return raw;
    }

    private static bool TryUnwrapIntEntry(string raw, out int value)
    {
        var span = raw.AsSpan();
        if (span.Length > 0 && (span[0] == 'l' || span[0] == 'd' || span[0] == 'r'))
        {
            span = span[1..];
        }

        return int.TryParse(span, System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out value);
    }

    private static void ParseQueryGroupsJson(string json, List<QueryGroupInfo> target)
    {
        if (string.IsNullOrWhiteSpace(json))
        {
            return;
        }

        try
        {
            using var doc = JsonDocument.Parse(json);
            if (doc.RootElement.ValueKind != JsonValueKind.Array)
            {
                return;
            }

            foreach (var elem in doc.RootElement.EnumerateArray())
            {
                if (elem.ValueKind != JsonValueKind.Object)
                {
                    continue;
                }

                var id = GetJsonString(elem, "id");
                var name = GetJsonString(elem, "name");
                if (string.IsNullOrWhiteSpace(id) || string.IsNullOrWhiteSpace(name))
                {
                    continue;
                }

                var description = GetJsonString(elem, "description");
                var parentId = GetJsonString(elem, "parentId");
                var order = 0;
                if (elem.TryGetProperty("order", out var orderEl) && orderEl.TryGetInt32(out var ord))
                {
                    order = ord;
                }

                target.Add(new QueryGroupInfo(
                    id,
                    name,
                    description,
                    string.IsNullOrWhiteSpace(parentId) ? null : parentId,
                    order));
            }
        }
        catch
        {
            // Ignore malformed QueryGroups metadata; queries still load flat.
        }
    }

    private static string GetJsonString(JsonElement obj, string propertyName)
    {
        if (obj.TryGetProperty(propertyName, out var el) && el.ValueKind == JsonValueKind.String)
        {
            return el.GetString() ?? string.Empty;
        }

        return string.Empty;
    }
}
