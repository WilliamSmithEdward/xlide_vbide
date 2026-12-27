using System.Text;

namespace Xlide.Vbe.Core.Editor;

/// <summary>
/// Converts 1-based line columns between UTF-16 character offsets (used by Monaco and the XLIDE UI)
/// and active-ANSI-code-page byte offsets (used by VBE7's <c>CodePane.SetSelection</c> and
/// <c>CodePane.GetSelection</c>).
///
/// On single-byte Windows locales (such as CP1252) each BMP character occupies one byte, so both
/// conversions are the identity function. On DBCS locales (such as Japanese CP932 / Shift-JIS,
/// Simplified Chinese CP936, Korean CP949, and Traditional Chinese CP950) full-width characters
/// occupy two bytes while ASCII and half-width Katakana occupy one byte (#546).
/// </summary>
public static class VbeColumnEncoding
{
    /// <summary>
    /// Converts a 1-based UTF-16 character column on <paramref name="line"/> to the 1-based byte
    /// column expected by <c>CodePane.SetSelection</c>.
    /// </summary>
    public static int CharColumnToByteColumn(string? line, int charColumn1Based, Encoding encoding)
    {
        ArgumentNullException.ThrowIfNull(encoding);

        if (charColumn1Based <= 1)
        {
            return 1;
        }

        if (string.IsNullOrEmpty(line))
        {
            return charColumn1Based;
        }

        var zeroBased = charColumn1Based - 1;
        var inLine = Math.Min(zeroBased, line.Length);
        var beyondEnd = Math.Max(0, zeroBased - line.Length);
        return encoding.GetByteCount(line.AsSpan(0, inLine)) + beyondEnd + 1;
    }

    /// <summary>
    /// Converts a 1-based byte column returned by <c>CodePane.GetSelection</c> on
    /// <paramref name="line"/> to the 1-based UTF-16 character column expected by Monaco.
    /// </summary>
    public static int ByteColumnToCharColumn(string? line, int byteColumn1Based, Encoding encoding)
    {
        ArgumentNullException.ThrowIfNull(encoding);

        if (byteColumn1Based <= 1)
        {
            return 1;
        }

        if (string.IsNullOrEmpty(line))
        {
            return byteColumn1Based;
        }

        var targetBytes = byteColumn1Based - 1;
        var bytesSoFar = 0;
        var index = 0;

        while (index < line.Length)
        {
            if (bytesSoFar >= targetBytes)
            {
                return index + 1;
            }

            var step = char.IsHighSurrogate(line[index])
                && index + 1 < line.Length
                && char.IsLowSurrogate(line[index + 1])
                ? 2
                : 1;
            var charBytes = encoding.GetByteCount(line.AsSpan(index, step));

            // A byte offset that lands inside a multi-byte character snaps to that character's start
            // rather than overshooting past it.
            if (bytesSoFar + charBytes > targetBytes)
            {
                return index + 1;
            }

            bytesSoFar += charBytes;
            index += step;
        }

        return line.Length + 1 + Math.Max(0, targetBytes - bytesSoFar);
    }
}
