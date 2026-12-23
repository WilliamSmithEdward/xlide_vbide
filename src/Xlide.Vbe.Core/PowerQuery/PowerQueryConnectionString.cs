using System.Text;

namespace Xlide.Vbe.Core.PowerQuery;

/// <summary>
/// Quote-aware OLE DB connection string utilities for Excel Power Query
/// (<c>Microsoft.Mashup.OleDb.1</c>) connections.
/// </summary>
public static class PowerQueryConnectionString
{
    /// <summary>True when <paramref name="connString"/> targets the Power Query Mashup OLE DB provider.</summary>
    public static bool IsMashupProvider(string? connString) =>
        !string.IsNullOrWhiteSpace(connString)
            && connString.Contains("Microsoft.Mashup.OleDb", StringComparison.OrdinalIgnoreCase);

    /// <summary>
    /// Extracts the unquoted value of <paramref name="key"/> from an OLE DB connection string,
    /// handling double-quoted (<c>"..."</c> with <c>""</c> escapes) and single-quoted
    /// (<c>'...'</c> with <c>''</c> escapes) values that may contain <c>;</c>, <c>=</c>, or quotes.
    /// </summary>
    public static string? ExtractProperty(string? connString, string key)
    {
        if (string.IsNullOrWhiteSpace(connString) || string.IsNullOrWhiteSpace(key))
        {
            return null;
        }

        foreach (var seg in ParseSegments(connString))
        {
            if (seg.Key is not null && string.Equals(seg.Key, key, StringComparison.OrdinalIgnoreCase))
            {
                return seg.Value;
            }
        }

        return null;
    }

    /// <summary>
    /// Quotes and escapes a property value for an OLE DB connection string whenever it contains
    /// semicolons, quotes, equals signs, or leading/trailing whitespace.
    /// </summary>
    public static string FormatPropertyValue(string value)
    {
        ArgumentNullException.ThrowIfNull(value);

        if (value.Length == 0)
        {
            return "\"\"";
        }

        var needsQuotes = char.IsWhiteSpace(value[0])
            || char.IsWhiteSpace(value[^1])
            || value.IndexOfAny([';', '"', '\'', '=']) >= 0;

        if (!needsQuotes)
        {
            return value;
        }

        return "\"" + value.Replace("\"", "\"\"", StringComparison.Ordinal) + "\"";
    }

    /// <summary>Builds an Excel Mashup OLE DB connection string targeting <paramref name="queryName"/>.</summary>
    public static string BuildMashupConnectionString(string queryName)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(queryName);
        return $"OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location={FormatPropertyValue(queryName)};Extended Properties=\"\"";
    }

    /// <summary>Builds the SQL <c>SELECT * FROM [...]</c> command text for a Power Query name.</summary>
    public static string BuildSelectCommandText(string queryName)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(queryName);
        return $"SELECT * FROM [{queryName.Replace("]", "]]", StringComparison.Ordinal)}]";
    }

    /// <summary>
    /// Replaces the <c>Location</c> property in an existing Mashup connection string while preserving
    /// all other connection properties. Returns <c>null</c> if no <c>Location</c> property was present.
    /// </summary>
    public static string? RewriteLocation(string? connString, string newQueryName)
    {
        if (string.IsNullOrWhiteSpace(connString) || string.IsNullOrWhiteSpace(newQueryName))
        {
            return null;
        }

        var segments = ParseSegments(connString);
        var replaced = false;
        var sb = new StringBuilder(connString.Length + 16);

        for (var i = 0; i < segments.Count; i++)
        {
            if (i > 0)
            {
                sb.Append(';');
            }

            var seg = segments[i];

            if (seg.Key is not null && string.Equals(seg.Key, "Location", StringComparison.OrdinalIgnoreCase))
            {
                sb.Append(seg.RawKey);
                sb.Append('=');
                sb.Append(FormatPropertyValue(newQueryName));
                replaced = true;
            }

            else
            {
                sb.Append(seg.RawSegment);
            }
        }

        return replaced ? sb.ToString() : null;
    }

    private readonly record struct Segment(string RawSegment, string? RawKey, string? Key, string? Value);

    private static List<Segment> ParseSegments(string text)
    {
        var list = new List<Segment>();
        var i = 0;
        var len = text.Length;

        while (i <= len)
        {
            if (i == len)
            {
                break;
            }

            var segStart = i;
            var eqPos = -1;
            var quote = '\0';

            while (i < len)
            {
                var ch = text[i];

                if (quote != '\0')
                {
                    if (ch == quote)
                    {
                        if (i + 1 < len && text[i + 1] == quote)
                        {
                            i += 2;
                            continue;
                        }

                        quote = '\0';
                    }

                    i++;
                    continue;
                }

                if (ch == ';')
                {
                    break;
                }

                if (eqPos < 0 && ch == '=')
                {
                    eqPos = i;
                    i++;

                    while (i < len && char.IsWhiteSpace(text[i]))
                    {
                        i++;
                    }

                    if (i < len && (text[i] == '"' || text[i] == '\''))
                    {
                        quote = text[i];
                        i++;
                    }

                    continue;
                }

                i++;
            }

            var rawSeg = text[segStart..i];

            if (eqPos > segStart)
            {
                var rawKey = text[segStart..eqPos];
                var key = rawKey.Trim();
                var rawVal = text[(eqPos + 1)..i].Trim();
                var val = UnquoteValue(rawVal);
                list.Add(new Segment(rawSeg, rawKey, key, val));
            }

            else
            {
                list.Add(new Segment(rawSeg, null, null, null));
            }

            if (i < len && text[i] == ';')
            {
                i++;
            }
        }

        return list;
    }

    private static string UnquoteValue(string raw)
    {
        if (raw.Length >= 2 && ((raw[0] == '"' && raw[^1] == '"') || (raw[0] == '\'' && raw[^1] == '\'')))
        {
            var q = raw[0];
            var inner = raw[1..^1];
            var doubled = q == '"' ? "\"\"" : "''";
            return inner.Replace(doubled, q.ToString(), StringComparison.Ordinal);
        }

        return raw;
    }
}
