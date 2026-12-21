using System.Text;
using System.Text.RegularExpressions;
using Xlide.Vbe.Core.Names;

namespace Xlide.Vbe.Core.Python;

/// <summary>
/// What a Python cell gives the sheet: Excel's "Python output" switch, the PY function's second
/// argument. Seen live (2026-12-20): a cell returning a two-item list spilled 5 and 10 down the
/// sheet with 0, and showed one "list" object card with 1.
/// </summary>
public enum PythonOutput
{
    /// <summary>The result converted to Excel values, spilled if it has rows: <c>=PY("...",0)</c>.</summary>
    ExcelValue = 0,

    /// <summary>The Python object itself (a DataFrame card, say): <c>=PY("...",1)</c>. What Excel makes a new cell return.</summary>
    PythonObject = 1,
}

/// <summary>
/// The parts of Python in Excel cells that need no Excel to work out.
///
/// A Python cell is an ordinary formula, probed in a live Excel on 2026-12-20 (16.0.20625):
/// <c>Range.Formula2</c> reads <c>=PY("1+1",0)</c>, the code a string literal with its quotes
/// doubled and its line breaks kept as they are (<c>=PY("import math\nmath.pi",1)</c>), and the
/// second argument the output switch. Writing that same text to <c>Formula2</c> makes the cell;
/// building the code out of <c>&amp;CHAR(10)&amp;</c> pieces is refused, so a line break goes
/// in as itself. An older build may show the function with its storage prefix,
/// <c>_xlfn._xlws.PY</c>, which reads the same.
/// </summary>
public static partial class PythonCells
{
    private static readonly string[] Heads = ["=PY(\"", "=_xlfn._xlws.PY(\"", "=_xlws.PY(\""];

    /// <summary>
    /// The longest formula Excel takes, the PY call and its doubled quotes included. Probed live
    /// (2026-12-20): 8,192 characters went in, 8,193 were refused with E_OUTOFMEMORY, which .NET
    /// reports as "Insufficient memory", nothing to do with memory.
    /// </summary>
    public const int MaxFormulaLength = 8_192;

    /// <summary>The largest row and column a worksheet has.</summary>
    public const int MaxRow = 1_048_576;

    /// <summary>XFD.</summary>
    public const int MaxColumn = 16_384;

    /// <summary>
    /// True when the formula is a Python cell: one <c>PY</c> call holding a string literal and an
    /// output switch, and nothing else. A formula that merely mentions PY somewhere is not one.
    /// </summary>
    public static bool TryParse(string? formula, out string code, out PythonOutput output)
    {
        code = string.Empty;
        output = PythonOutput.ExcelValue;
        if (string.IsNullOrEmpty(formula))
        {
            return false;
        }

        var start = -1;
        foreach (var head in Heads)
        {
            if (formula.StartsWith(head, StringComparison.OrdinalIgnoreCase))
            {
                start = head.Length;
                break;
            }
        }

        if (start < 0)
        {
            return false;
        }

        // The literal: "" is a quote inside it, a lone " ends it.
        var text = new StringBuilder();
        var i = start;
        for (; i < formula.Length; i++)
        {
            var ch = formula[i];
            if (ch != '"')
            {
                text.Append(ch);
                continue;
            }

            if (i + 1 < formula.Length && formula[i + 1] == '"')
            {
                text.Append('"');
                i++;
                continue;
            }

            break;
        }

        if (i >= formula.Length)
        {
            return false;
        }

        var tail = formula[(i + 1)..];
        var match = TailPattern().Match(tail);
        if (!match.Success)
        {
            return false;
        }

        code = text.ToString().Replace("\r\n", "\n", StringComparison.Ordinal).Replace('\r', '\n');
        output = match.Groups[1].Value == "1" ? PythonOutput.PythonObject : PythonOutput.ExcelValue;
        return true;
    }

    /// <summary>
    /// The formula that makes a Python cell: the code with Windows line breaks made single, its
    /// trailing blank space dropped, and its quotes doubled. Null when there is no code.
    /// </summary>
    public static string? ToFormula(string? code, PythonOutput output)
    {
        var tidy = Normalize(code);
        if (tidy.Length == 0)
        {
            return null;
        }

        return $"=PY(\"{tidy.Replace("\"", "\"\"", StringComparison.Ordinal)}\",{(int)output})";
    }

    /// <summary>Code as a cell keeps it, so a draft and what Excel holds compare like for like.</summary>
    public static string Normalize(string? code) =>
        (code ?? string.Empty).Replace("\r\n", "\n", StringComparison.Ordinal).Replace('\r', '\n').TrimEnd();

    /// <summary>A column number as its letters: 1 is A, 27 is AA, 16384 is XFD.</summary>
    public static string ColumnLetters(int column)
    {
        if (column < 1 || column > MaxColumn)
        {
            throw new ArgumentOutOfRangeException(nameof(column), column, "A worksheet's columns run from 1 (A) to 16384 (XFD).");
        }

        Span<char> letters = stackalloc char[3];
        var at = letters.Length;
        while (column > 0)
        {
            column--;
            letters[--at] = (char)('A' + (column % 26));
            column /= 26;
        }

        return new string(letters[at..]);
    }

    /// <summary>A cell's A1 address, without dollar signs.</summary>
    public static string Address(int row, int column) =>
        row < 1 || row > MaxRow
            ? throw new ArgumentOutOfRangeException(nameof(row), row, "A worksheet's rows run from 1 to 1048576.")
            : ColumnLetters(column) + row.ToString(System.Globalization.CultureInfo.InvariantCulture);

    /// <summary>How a Python cell is known everywhere: <c>Sheet1!B2</c>, the sheet quoted when it needs it.</summary>
    public static string FullName(string sheet, string address) => WorkbookNames.QualifiedName(sheet, address);

    /// <summary>
    /// Reads what someone typed for a cell: <c>Sheet1!B2</c>, <c>'My Sheet'!$B$2</c>, or <c>b2</c>
    /// alone (no sheet). The address comes back in capitals without dollar signs. False for a
    /// range, a name, or a cell past the sheet's edge.
    /// </summary>
    public static bool TryParseCell(string? text, out string? sheet, out string address)
    {
        sheet = null;
        address = string.Empty;
        if (string.IsNullOrWhiteSpace(text))
        {
            return false;
        }

        var (scope, cell) = WorkbookNames.SplitScope(text.Trim());
        var match = CellPattern().Match(cell.Trim());
        if (!match.Success)
        {
            return false;
        }

        var letters = match.Groups[1].Value.ToUpperInvariant();
        var column = 0;
        foreach (var ch in letters)
        {
            column = (column * 26) + (ch - 'A' + 1);
        }

        if (!int.TryParse(match.Groups[2].Value, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out var row)
            || row < 1 || row > MaxRow || column > MaxColumn)
        {
            return false;
        }

        sheet = string.IsNullOrWhiteSpace(scope) ? null : scope;
        address = letters + row.ToString(System.Globalization.CultureInfo.InvariantCulture);
        return true;
    }

    [GeneratedRegex(@"^\s*,\s*([01])\s*\)\s*$")]
    private static partial Regex TailPattern();

    [GeneratedRegex(@"^\$?([A-Za-z]{1,3})\$?([0-9]{1,7})$")]
    private static partial Regex CellPattern();
}
