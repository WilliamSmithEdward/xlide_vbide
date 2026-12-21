using Xlide.Vbe.Core.Dax;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

/// <summary>
/// MDX against the Data Model made readable: the flattened rowset's column names, and Excel's
/// refusal of a PivotTable set moved into the set's formula. The names and messages are what
/// Excel 365 gave on 2026-12-20.
/// </summary>
public class MdxEngineTests
{
    [Theory]
    [InlineData(-1056309241, 33407)] // 0xC10A0007: [Sales].[Regio].Members
    [InlineData(-1056309239, 33409)] // 0xC10A0009: [Measures].[Nope]
    [InlineData(-1056309230, 33418)] // 0xC10A0012: Head with four arguments
    [InlineData(-1056309244, 33404)] // 0xC10A0004: FROM [Nope]
    public void MdxCodesMapToTheEngineMessageIds(int code, int id) =>
        Assert.Equal(id, DaxEngine.MessageIdOf(code));

    [Theory]
    [InlineData("[Sales].[Region].[Region].[MEMBER_CAPTION]", "Region")]
    [InlineData("[Sales].[Region].[Region].[MEMBER_UNIQUE_NAME]", "Region.MEMBER_UNIQUE_NAME")]
    [InlineData("[Measures].[Total Amount]", "Total Amount")]
    [InlineData("[Measures].[A]]B]", "A]B")]
    [InlineData("Sales[Region]", "Sales[Region]")]
    [InlineData("[Total]", "[Total]")]
    [InlineData("CUBE_NAME", "CUBE_NAME")]
    public void FlattenedColumnsAreNamedForTheirLevelOrMember(string raw, string expected) =>
        Assert.Equal(expected, MdxEngine.ColumnTitle(raw));

    private const string Lead = "The query did not run or the Data Model could not be accessed. Here's the error message we got:\r\n\r\n";

    [Fact]
    public void ARefusalOnTheFirstLineMovesPastTheStatementAndTheName()
    {
        var (message, line, column) = MdxEngine.SetRefusal(
            Lead + "Query (1, 42) The hierarchy '[Regio]' was not found in the cube when the string, [Sales].[Regio], was parsed.", "[B]");
        Assert.Equal("The hierarchy '[Regio]' was not found in the cube when the string, [Sales].[Regio], was parsed.", message);
        Assert.Equal(1, line);
        Assert.Equal(1, column);
    }

    [Theory]
    [InlineData("[Bbbbbbbbbb]", 51, 1)]
    [InlineData("[B]", 45, 4)]
    public void TheNameLengthCounts(string set, int excelColumn, int expected) =>
        Assert.Equal(expected, MdxEngine.SetRefusal($"{Lead}Query (1, {excelColumn}) The hierarchy was not found.", set).Column);

    [Fact]
    public void ALaterLineIsTheFormulasOwn()
    {
        var (_, line, column) = MdxEngine.SetRefusal(Lead + "Query (2, 3) The hierarchy was not found.", "[B]");
        Assert.Equal(2, line);
        Assert.Equal(3, column);
    }

    [Fact]
    public void ARefusalWithoutAPlaceKeepsItsText()
    {
        var (message, line, column) = MdxEngine.SetRefusal(Lead + "The end of the input was reached.", "[B]");
        Assert.Equal("The end of the input was reached.", message);
        Assert.Null(line);
        Assert.Null(column);
    }

    [Fact]
    public void ASetsTabNameNamesItsPivotTable()
    {
        Assert.Equal("[Top Two] @ Pivot!PT1", MdxEngine.SetTabName("[Top Two]", "Pivot", "PT1"));
        Assert.True(MdxEngine.TrySetOfTab("[Top Two] @ Pivot!PT1", out var set));
        Assert.Equal("[Top Two]", set);
        Assert.False(MdxEngine.TrySetOfTab("MDX Query 1", out _));
    }
}
