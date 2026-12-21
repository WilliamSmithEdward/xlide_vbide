using Xlide.Vbe.Core.Dax;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

/// <summary>
/// The Data Model engine's answers made readable: its error codes to its message templates, and
/// Excel's refusal of a measure to a place in the measure's formula. The codes and the refusal
/// text are what Excel 365 gave on 2026-12-20.
/// </summary>
public class DaxEngineTests
{
    [Theory]
    [InlineData(-1053163476, 45644)] // 0xC13A002C: [No Such Measure]
    [InlineData(-1053163516, 45604)] // 0xC13A0004: Sales[NoSuchColumn]
    [InlineData(-1053163475, 45645)] // 0xC13A002D: a function this engine does not have
    [InlineData(-1056047103, 34861)] // 0xC10E0001: the query stopped short
    [InlineData(-1056047102, 34862)] // 0xC10E0002: a token in the wrong place
    public void CodesMapToTheEngineMessageIds(int code, int id) =>
        Assert.Equal(id, DaxEngine.MessageIdOf(code));

    [Theory]
    [InlineData(-1055719414)] // 0xC113000A: ADO's own wrapper, no engine message
    [InlineData(0x0000002C)]  // not an error code at all
    public void CodesOfOtherFacilitiesHaveNoMessage(int code) =>
        Assert.Null(DaxEngine.MessageIdOf(code));

    [Fact]
    public void ACodeReadsAsHexadecimal() =>
        Assert.Equal("0xC13A002C", DaxEngine.CodeText(-1053163476));

    [Theory]
    [InlineData("The value for '%{column/}' cannot be determined.", "The value for '‹column›' cannot be determined.")]
    [InlineData("The syntax for '%{strToken/}' is incorrect.", "The syntax for '‹token›' is incorrect.")]
    [InlineData("Column '%{column/}' in table '%{table/}' cannot be found.", "Column '‹column›' in table '‹table›' cannot be found.")]
    [InlineData("The calculated column '%{dimension/}[%{calccolumn/}]' contains a syntax error.", "The calculated column '‹dimension›[‹calccolumn›]' contains a syntax error.")]
    [InlineData("A circular dependency was detected: %{strCycle/}.", "A circular dependency was detected: ‹cycle›.")]
    public void BlanksAreNamed(string template, string expected) =>
        Assert.Equal(expected, DaxEngine.FillBlanks(template));

    [Theory]
    [InlineData(20, "Whole Number")]
    [InlineData(5, "Decimal Number")]
    [InlineData(6, "Currency")]
    [InlineData(7, "Date")]
    [InlineData(11, "True/False")]
    [InlineData(130, "Text")]
    [InlineData(999, "Unknown")]
    public void ColumnTypesAreNamedAsPowerPivotNamesThem(int adoType, string expected) =>
        Assert.Equal(expected, DaxEngine.ColumnTypeOf(adoType));

    private const string SyntaxRefusal =
        "We couldn't get data from the Data Model. Here's the error message we got:\n\n"
        + "MdxScript(Model) (6, 55) The syntax for ';' is incorrect. (----------------------------------------------------------\n"
        + "-- PowerPivot measures command (do not modify manually) --\n"
        + "----------------------------------------------------------\n"
        + "\n"
        + "\n"
        + "CREATE MEASURE 'Sales'[Total Amount]=SUM(Sales[Amount];\n"
        + ").";

    [Fact]
    public void ARefusedMeasurePointsIntoItsFormula()
    {
        var (message, line, column) = DaxEngine.MeasureRefusal(SyntaxRefusal);

        Assert.Equal("The syntax for ';' is incorrect.", message);
        Assert.Equal(1, line);
        // Just past "SUM(Sales[Amount]", where Excel's own ';' landed.
        Assert.Equal(18, column);
    }

    [Fact]
    public void ARefusalOnALaterLineCountsLinesFromTheFormula()
    {
        var refusal = SyntaxRefusal
            .Replace("(6, 55)", "(7, 3)", StringComparison.Ordinal)
            .Replace("SUM(Sales[Amount];", "SUM(\nSales[Amount];", StringComparison.Ordinal);

        var (_, line, column) = DaxEngine.MeasureRefusal(refusal);

        Assert.Equal(2, line);
        Assert.Equal(3, column);
    }

    [Fact]
    public void ARefusalWithoutAScriptKeepsItsText()
    {
        var (message, line, column) = DaxEngine.MeasureRefusal("A measure with the name 'Total' already exists.");

        Assert.Equal("A measure with the name 'Total' already exists.", message);
        Assert.Null(line);
        Assert.Null(column);
    }
}
