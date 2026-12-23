using System.Buffers.Binary;
using System.Globalization;
using System.IO;
using System.Text;
using System.Text.Json;
using System.Xml;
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
    private const int MaxCustomXmlChars = 16 * 1024 * 1024;
    private const int MaxBase64Chars = 12 * 1024 * 1024;
    private const int MaxMetadataXmlBytes = 4 * 1024 * 1024;

    public sealed record QueryGroupInfo(string Id, string Name, string Description, string? ParentId, int Order);

    public sealed record QueryEntryInfo(
        string QueryName,
        string? GroupId,
        int? Order,
        bool IsParameterQuery,
        string? ResultType
    );

    public sealed record MashupSnapshot(
        IReadOnlyList<QueryGroupInfo> Groups,
        IReadOnlyDictionary<string, QueryEntryInfo> Entries
    )
    {
        public static MashupSnapshot Empty { get; } = new(
            [],
            new Dictionary<string, QueryEntryInfo>(StringComparer.OrdinalIgnoreCase)
        );
    }

    /// <summary>
    /// Parses the XML text of a <c>DataMashup</c> CustomXMLPart into query groups and entry metadata.
    /// Returns <see cref="MashupSnapshot.Empty"/> if the XML is absent, malformed, or uses an unknown layout.
    /// </summary>
    public static MashupSnapshot ParseCustomXml(string? customXml)
    {
        if (string.IsNullOrWhiteSpace(customXml) || customXml.Length > MaxCustomXmlChars)
        {
            return MashupSnapshot.Empty;
        }

        string base64;

        try
        {
            var doc = LoadSafeXml(customXml, MaxCustomXmlChars);
            base64 = doc.Root?.Value?.Trim() ?? string.Empty;
        }

        catch
        {
            return MashupSnapshot.Empty;
        }

        if (base64.Length == 0 || base64.Length > MaxBase64Chars)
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
        var metaVersion = BinaryPrimitives.ReadUInt32LittleEndian(metadataSlice[..4]);

        if (metaVersion != 0)
        {
            return MashupSnapshot.Empty;
        }

        var metaXmlLength = BinaryPrimitives.ReadUInt32LittleEndian(metadataSlice.Slice(4, 4));

        if (metaXmlLength == 0 || metaXmlLength > MaxMetadataXmlBytes || 8L + metaXmlLength > metadataSlice.Length)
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
        if (string.IsNullOrWhiteSpace(metadataXml) || metadataXml.Length > MaxMetadataXmlBytes)
        {
            return MashupSnapshot.Empty;
        }

        XDocument doc;

        try
        {
            doc = LoadSafeXml(metadataXml, MaxMetadataXmlBytes);
        }

        catch
        {
            return MashupSnapshot.Empty;
        }

        var groupsById = new Dictionary<string, QueryGroupInfo>(StringComparer.OrdinalIgnoreCase);
        var entries = new Dictionary<string, QueryEntryInfo>(StringComparer.OrdinalIgnoreCase);

        foreach (var item in doc
            .Descendants()
            .Where(e => e.Name.LocalName == "Item"))
        {
            var location = item
                .Elements()
                .FirstOrDefault(e => e.Name.LocalName == "ItemLocation");
            var itemType = location
                ?.Elements()
                .FirstOrDefault(e => e.Name.LocalName == "ItemType")?.Value
                ?? string.Empty;
            var itemPath = location
                ?.Elements()
                .FirstOrDefault(e => e.Name.LocalName == "ItemPath")?.Value
                ?? string.Empty;

            var stableEntries = item
                .Elements()
                .FirstOrDefault(e => e.Name.LocalName == "StableEntries");

            if (stableEntries is null)
            {
                continue;
            }

            string? groupId = null;
            int? order = null;
            var isParameter = false;
            string? resultType = null;

            foreach (var entry in stableEntries
                .Elements()
                .Where(e => e.Name.LocalName == "Entry"))
            {
                var typeAttr = entry.Attribute("Type")?.Value ?? string.Empty;
                var rawVal = entry.Attribute("Value")?.Value ?? string.Empty;

                if (string.Equals(typeAttr, "QueryGroups", StringComparison.OrdinalIgnoreCase))
                {
                    var json = UnwrapStringEntry(rawVal);
                    ParseQueryGroupsJson(json, groupsById);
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

            if (
                string.Equals(itemType, "Formula", StringComparison.OrdinalIgnoreCase)
                && itemPath.StartsWith("Section1/", StringComparison.OrdinalIgnoreCase)
            )
            {
                var rawName = itemPath["Section1/".Length..];

                // Step-level metadata uses unencoded '/' separators ("Section1/Sales/Step1"),
                // whereas a query whose name contains '/' encodes it as "%2F" ("Section1/Sales%2FQ1").
                if (rawName.Contains('/'))
                {
                    continue;
                }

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
                    entries[queryName] = new QueryEntryInfo(queryName, groupId, order, isParameter, resultType);
                }
            }
        }

        var groups = BreakGroupParentCycles(groupsById);
        groups.Sort(static (a, b) =>
        {
            var cmp = a.Order.CompareTo(b.Order);
            return cmp != 0 ? cmp : StringComparer.OrdinalIgnoreCase.Compare(a.Name, b.Name);
        });

        return new MashupSnapshot(groups, entries);
    }

    private static XDocument LoadSafeXml(string xml, long maxCharacters)
    {
        var settings = new XmlReaderSettings
        {
            DtdProcessing = DtdProcessing.Prohibit,
            XmlResolver = null,
            IgnoreComments = true,
            MaxCharactersInDocument = maxCharacters,
            MaxCharactersFromEntities = 1024
        };
        using var stringReader = new StringReader(xml);
        using var reader = XmlReader.Create(stringReader, settings);
        return XDocument.Load(reader, LoadOptions.None);
    }

    private static List<QueryGroupInfo> BreakGroupParentCycles(Dictionary<string, QueryGroupInfo> groupsById)
    {
        var result = new List<QueryGroupInfo>(groupsById.Count);

        foreach (var group in groupsById.Values)
        {
            var parentId = group.ParentId;

            if (!string.IsNullOrWhiteSpace(parentId))
            {
                if (string.Equals(parentId, group.Id, StringComparison.OrdinalIgnoreCase))
                {
                    parentId = null;
                }

                else
                {
                    var visited = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { group.Id };
                    var cursor = parentId;

                    while (!string.IsNullOrWhiteSpace(cursor))
                    {
                        if (!visited.Add(cursor))
                        {
                            parentId = null;
                            break;
                        }

                        cursor = groupsById.TryGetValue(cursor, out var parent) ? parent.ParentId : null;
                    }
                }
            }

            result.Add(parentId == group.ParentId ? group : group with { ParentId = parentId });
        }

        return result;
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

        if (int.TryParse(span, NumberStyles.Integer, CultureInfo.InvariantCulture, out value))
        {
            return true;
        }

        if (
            double.TryParse(span, NumberStyles.Float, CultureInfo.InvariantCulture, out var dbl)
            && double.IsFinite(dbl)
            && dbl >= int.MinValue
            && dbl <= int.MaxValue
        )
        {
            value = (int)Math.Truncate(dbl);
            return true;
        }

        value = 0;
        return false;
    }

    private static void ParseQueryGroupsJson(string json, Dictionary<string, QueryGroupInfo> target)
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

                if (
                    elem.TryGetProperty("order", out var orderEl)
                    && orderEl.ValueKind == JsonValueKind.Number
                    && orderEl.TryGetInt32(out var ord)
                )
                {
                    order = ord;
                }

                target[id] = new QueryGroupInfo(
                    id,
                    name,
                    description,
                    string.IsNullOrWhiteSpace(parentId) ? null : parentId,
                    order
                );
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
