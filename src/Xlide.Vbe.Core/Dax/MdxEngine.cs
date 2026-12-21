using System.Globalization;
using System.Text.RegularExpressions;

namespace Xlide.Vbe.Core.Dax;

/*
 * MDX against Excel's Data Model, made readable: what the engine's flattened rowsets call their
 * columns, and where in a PivotTable set's formula Excel's refusal points.
 *
 * An MDX query run through the model's ADO connection comes back flattened: a column per level on
 * the row axes, named for the level and the property ([Sales].[Region].[Region].[MEMBER_CAPTION]),
 * then a column per member on the column axis ([Measures].[Total Amount]). The grid shows them
 * by their last useful part (Region, Total Amount).
 *
 * A set Excel refuses (CalculatedMembers.Add) comes back with the engine's message and its place
 * in the statement Excel wraps the formula in: "Query (1, 42) The hierarchy '[Regio]' was not
 * found...". On the statement's first line the formula starts after 38 characters and the set's
 * name; its later lines are the formula's own (measured on 2026-12-20: [B] gave column 42, and
 * [Bbbbbbbbbb] 51, for a formula's first character).
 */
public static partial class MdxEngine
{
    /// <summary>What Excel's wrapper statement puts on its first line before a set's name.</summary>
    private const int SetStatementLead = 38;

    /// <summary>The part of a set's tab name between the set and its PivotTable.</summary>
    public const string SetTabSeparator = " @ ";

    /// <summary>
    /// A flattened MDX column's title: a level's caption column is the level ("Region"), another of
    /// its properties the level and the property ("Region.MEMBER_UNIQUE_NAME"), and a member the
    /// member ("Total Amount"). Anything else (a DAX column such as Sales[Region]) stays as it was.
    /// </summary>
    public static string ColumnTitle(string raw)
    {
        var parts = BracketParts(raw);
        if (parts is null || parts.Count < 2)
        {
            return raw;
        }

        var last = parts[^1];
        if (parts.Count >= 4 && last.StartsWith("MEMBER_", StringComparison.Ordinal) && last.All(c => char.IsAsciiLetterUpper(c) || c == '_'))
        {
            var level = parts[^2];
            return last == "MEMBER_CAPTION" ? level : $"{level}.{last}";
        }

        return last;
    }

    /// <summary>
    /// Excel's refusal of a set: the engine's message without Excel's lead-in or the statement's
    /// place, and that place moved into the formula (1-based), when Excel gave one inside it.
    /// </summary>
    public static (string Message, int? Line, int? Column) SetRefusal(string excelMessage, string setName)
    {
        var text = excelMessage.ReplaceLineEndings("\n");
        var lead = text.IndexOf("Here's the error message we got:", StringComparison.Ordinal);
        if (lead >= 0)
        {
            text = text[(lead + "Here's the error message we got:".Length)..];
        }

        text = text.Trim();
        var place = QueryPlace().Match(text);
        if (!place.Success)
        {
            return (text, null, null);
        }

        var message = text[place.Length..].Trim();
        var line = int.Parse(place.Groups["line"].Value, CultureInfo.InvariantCulture);
        var column = int.Parse(place.Groups["column"].Value, CultureInfo.InvariantCulture);
        if (line == 1)
        {
            column -= SetStatementLead + setName.Length;
        }

        return column >= 1 ? (message, line, column) : (message, null, null);
    }

    /// <summary>A set's tab name: the set, then the PivotTable it belongs to ([Top Two] @ Pivot!PT1).</summary>
    public static string SetTabName(string set, string sheet, string pivot) =>
        $"{set}{SetTabSeparator}{sheet}!{pivot}";

    /// <summary>Whether a tab name is a set's, and the set's name when it is.</summary>
    public static bool TrySetOfTab(string? tab, out string set)
    {
        set = string.Empty;
        if (tab is null)
        {
            return false;
        }

        var at = tab.LastIndexOf(SetTabSeparator, StringComparison.Ordinal);
        if (at <= 0 || tab[0] != '[')
        {
            return false;
        }

        set = tab[..at];
        return true;
    }

    /// <summary>A bracketed MDX name's parts ([A].[B]]C] gives A and B]C), or null when the text is not one.</summary>
    private static List<string>? BracketParts(string raw)
    {
        var parts = new List<string>();
        var i = 0;
        while (i < raw.Length)
        {
            if (raw[i] != '[')
            {
                return null;
            }

            var part = new System.Text.StringBuilder();
            i++;
            while (true)
            {
                if (i >= raw.Length)
                {
                    return null;
                }

                if (raw[i] == ']')
                {
                    if (i + 1 < raw.Length && raw[i + 1] == ']')
                    {
                        part.Append(']');
                        i += 2;
                        continue;
                    }

                    i++;
                    break;
                }

                part.Append(raw[i]);
                i++;
            }

            parts.Add(part.ToString());
            if (i < raw.Length)
            {
                if (raw[i] != '.')
                {
                    return null;
                }

                i++;
            }
        }

        return parts;
    }

    [GeneratedRegex(@"^Query \((?<line>\d+), (?<column>\d+)\)\s*")]
    private static partial Regex QueryPlace();
}
