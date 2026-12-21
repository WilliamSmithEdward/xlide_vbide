using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace Xlide.Vbe.Core.Dax;

/*
 * What Excel's Data Model engine says, made readable.
 *
 * A DAX query the engine refuses comes back through the workbook's ADO connection with no text at
 * all: the error's Description is empty and only its NativeError, an engine code, says what went
 * wrong. The engine's own messages are in its resource file (msmdsrvi_xl.rll, beside the engine in
 * Office's DataModel folder), as a string table whose ids follow from the code: each facility's
 * messages start at an id of their own, and the code's low 16 bits count from there. Found by
 * looking, not documented, so only the facilities checked are mapped:
 *
 *   0x10A  MDX's binding:     0xC10A0007 -> 33407 "The hierarchy '%{name/}' was not found in the cube..."
 *                             0xC10A0009 -> 33409, 0xC10A0012 -> 33418, 0xC10A0004 -> 33404
 *   0x10E  the parser:        0xC10E0001 -> 34861 "The end of the input was reached."
 *   0x13A  DAX's semantics:   0xC13A002C -> 45644 "The value for '%{column/}' cannot be determined..."
 *                             0xC13A0004 -> 45604 "Column '%{column/}' in table '%{table/}' cannot be found..."
 *
 * The messages are templates whose blanks the engine would have filled in (%{column/}); the
 * values never reach ADO, so the blanks are shown as what they stand for.
 */
public static partial class DaxEngine
{
    /// <summary>The first string id of each engine facility whose messages are mapped.</summary>
    private static readonly Dictionary<int, int> FacilityBase = new()
    {
        [0x10A] = 33400,
        [0x10E] = 34860,
        [0x13A] = 45600,
    };

    /// <summary>The engine's message id for an error code, or null when the code's facility is not mapped.</summary>
    public static int? MessageIdOf(int nativeError)
    {
        var code = unchecked((uint)nativeError);
        if ((code & 0xC0000000) != 0xC0000000)
        {
            return null;
        }

        var facility = (int)((code >> 16) & 0x0FFF);
        var index = (int)(code & 0xFFFF);
        return FacilityBase.TryGetValue(facility, out var first) ? first + index : null;
    }

    /// <summary>An error code as Analysis Services writes it: 0xC13A002C.</summary>
    public static string CodeText(int nativeError) =>
        "0x" + unchecked((uint)nativeError).ToString("X8", CultureInfo.InvariantCulture);

    /// <summary>
    /// A message template with its blanks named: "The value for '%{column/}' cannot be determined"
    /// reads "The value for '‹column›' cannot be determined".
    /// </summary>
    public static string FillBlanks(string template)
    {
        ArgumentNullException.ThrowIfNull(template);
        return Blank().Replace(template, match => "‹" + Friendly(match.Groups[1].Value) + "›").Trim();
    }

    /// <summary>A blank's name in words: strToken is "token", calccolumn "calc column".</summary>
    private static string Friendly(string name)
    {
        var bare = name;
        foreach (var prefix in new[] { "str", "i", "n", "dbl" })
        {
            if (bare.Length > prefix.Length && bare.StartsWith(prefix, StringComparison.Ordinal) && char.IsUpper(bare[prefix.Length]))
            {
                bare = bare[prefix.Length..];
                break;
            }
        }

        var words = new StringBuilder();
        for (var i = 0; i < bare.Length; i++)
        {
            if (i > 0 && char.IsUpper(bare[i]) && !char.IsUpper(bare[i - 1]))
            {
                words.Append(' ');
            }

            words.Append(char.ToLowerInvariant(bare[i]));
        }

        return words.ToString();
    }

    [GeneratedRegex(@"%\{(\w+)/?\}")]
    private static partial Regex Blank();

    /// <summary>
    /// A Data Model column's type, from ModelTableColumn.DataType (an ADO type number), as Power
    /// Pivot names it.
    /// </summary>
    public static string ColumnTypeOf(int adoType) => adoType switch
    {
        2 or 3 or 16 or 17 or 18 or 19 or 20 or 21 => "Whole Number",
        4 or 5 or 14 or 131 or 139 => "Decimal Number",
        6 => "Currency",
        7 or 133 or 134 or 135 => "Date",
        11 => "True/False",
        8 or 129 or 130 or 200 or 201 or 202 or 203 => "Text",
        128 or 204 or 205 => "Binary",
        _ => "Unknown",
    };

    /// <summary>
    /// Where Excel's refusal of a measure points, in the measure's own formula.
    ///
    /// Excel writes a measure into the model as a script and quotes it when the engine refuses it:
    /// "MdxScript(Model) (6, 55) The syntax for ';' is incorrect. (---...--- CREATE MEASURE
    /// 'Sales'[Total Amount]=SUM(Sales[Amount];)." The position counts in that script, so it is
    /// moved to the formula: lines from the CREATE MEASURE line, and columns on that line less
    /// what comes before the formula.
    /// </summary>
    /// <returns>The message without the script, and the 1-based line and column in the formula when one was given.</returns>
    public static (string Message, int? Line, int? Column) MeasureRefusal(string excelMessage)
    {
        ArgumentNullException.ThrowIfNull(excelMessage);
        var text = excelMessage.Replace("\r\n", "\n", StringComparison.Ordinal).Replace('\r', '\n');
        var match = ScriptPosition().Match(text);
        if (!match.Success)
        {
            return (text.Trim(), null, null);
        }

        var line = int.Parse(match.Groups[1].Value, CultureInfo.InvariantCulture);
        var column = int.Parse(match.Groups[2].Value, CultureInfo.InvariantCulture);
        var rest = text[(match.Index + match.Length)..];

        // The message runs to the script's opening parenthesis.
        var scriptAt = rest.IndexOf("(-", StringComparison.Ordinal);
        var message = (scriptAt >= 0 ? rest[..scriptAt] : rest).Trim();
        if (scriptAt < 0)
        {
            return (message, null, null);
        }

        var script = rest[(scriptAt + 1)..].Split('\n');
        var createAt = Array.FindIndex(script, one => one.TrimStart().StartsWith("CREATE MEASURE", StringComparison.OrdinalIgnoreCase));
        if (createAt < 0)
        {
            return (message, null, null);
        }

        var createLine = createAt + 1;
        var formulaAt = script[createAt].IndexOf("]=", StringComparison.Ordinal);
        if (line < createLine || formulaAt < 0)
        {
            return (message, null, null);
        }

        var formulaLine = line - createLine + 1;
        var formulaColumn = formulaLine == 1 ? column - (formulaAt + 2) : column;
        return (message, formulaLine, Math.Max(1, formulaColumn));
    }

    [GeneratedRegex(@"MdxScript\([^)]*\)\s*\((\d+),\s*(\d+)\)\s*")]
    private static partial Regex ScriptPosition();
}
