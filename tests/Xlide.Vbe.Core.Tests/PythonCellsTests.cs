using Xlide.Vbe.Core.Python;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

/// <summary>
/// Python in Excel cells as Excel's object model gave them back in a live probe (2026-12-20):
/// what counts as one, how its code is read out of the formula, and what is written back.
/// </summary>
public class PythonCellsTests
{
    [Theory]
    [InlineData("=PY(\"1+1\",0)", "1+1", PythonOutput.ExcelValue)]
    [InlineData("=PY(\"import math\nmath.pi\",1)", "import math\nmath.pi", PythonOutput.PythonObject)]
    [InlineData("=PY(\"df = xl(\"\"A1:B10\"\", headers=True)\",0)", "df = xl(\"A1:B10\", headers=True)", PythonOutput.ExcelValue)]
    [InlineData("=_xlfn._xlws.PY(\"x\",1)", "x", PythonOutput.PythonObject)]
    [InlineData("=py(\"x\" , 1 )", "x", PythonOutput.PythonObject)]
    [InlineData("=PY(\"a\r\nb\",0)", "a\nb", PythonOutput.ExcelValue)]
    [InlineData("=PY(\"\"\"\"\"\",0)", "\"\"", PythonOutput.ExcelValue)]
    public void APythonCellGivesUpItsCodeAndOutput(string formula, string code, PythonOutput output)
    {
        Assert.True(PythonCells.TryParse(formula, out var readCode, out var readOutput));
        Assert.Equal(code, readCode);
        Assert.Equal(output, readOutput);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("=SUM(A1:A3)")]
    [InlineData("=1+PY(\"1\",0)")]
    [InlineData("=PY(\"1\",0)+1")]
    [InlineData("=PY(\"1\",2)")]
    [InlineData("=PY(\"1\")")]
    [InlineData("=PY(\"unclosed,0)")]
    [InlineData("=PY(A1,0)")]
    [InlineData("PY(\"1\",0)")]
    public void AnythingElseIsNotOne(string? formula) => Assert.False(PythonCells.TryParse(formula, out _, out _));

    [Fact]
    public void WritingDoublesQuotesAndKeepsLineBreaksAsThemselves()
    {
        Assert.Equal(
            "=PY(\"df = xl(\"\"A1\"\")\nprint(\"\"hi\"\")\",1)",
            PythonCells.ToFormula("df = xl(\"A1\")\r\nprint(\"hi\")\r\n\r\n", PythonOutput.PythonObject));
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("  \r\n\t")]
    public void NoCodeMakesNoFormula(string? code) => Assert.Null(PythonCells.ToFormula(code, PythonOutput.PythonObject));

    [Theory]
    [InlineData("x = 1\ny = \"two\"")]
    [InlineData("s = '\"\"'")]
    [InlineData("\"")]
    public void WhatIsWrittenReadsBackTheSame(string code)
    {
        var formula = PythonCells.ToFormula(code, PythonOutput.ExcelValue);
        Assert.True(PythonCells.TryParse(formula, out var back, out var output));
        Assert.Equal(code, back);
        Assert.Equal(PythonOutput.ExcelValue, output);
    }

    [Theory]
    [InlineData(1, "A")]
    [InlineData(26, "Z")]
    [InlineData(27, "AA")]
    [InlineData(52, "AZ")]
    [InlineData(53, "BA")]
    [InlineData(702, "ZZ")]
    [InlineData(703, "AAA")]
    [InlineData(16384, "XFD")]
    public void ColumnsHaveTheirLetters(int column, string letters) => Assert.Equal(letters, PythonCells.ColumnLetters(column));

    [Theory]
    [InlineData(0)]
    [InlineData(16385)]
    public void ColumnsPastTheSheetAreRefused(int column) =>
        Assert.Throws<ArgumentOutOfRangeException>(() => PythonCells.ColumnLetters(column));

    [Fact]
    public void AnAddressIsLettersThenRow() => Assert.Equal("AB12", PythonCells.Address(12, 28));

    [Theory]
    [InlineData("Sheet1", "B2", "Sheet1!B2")]
    [InlineData("My Sheet", "B2", "'My Sheet'!B2")]
    [InlineData("O'Brien", "A1", "'O''Brien'!A1")]
    public void ACellIsKnownBySheetAndAddress(string sheet, string address, string fullName) =>
        Assert.Equal(fullName, PythonCells.FullName(sheet, address));

    [Theory]
    [InlineData("Sheet1!B2", "Sheet1", "B2")]
    [InlineData("'My Sheet'!$c$10", "My Sheet", "C10")]
    [InlineData("b2", null, "B2")]
    [InlineData(" Sheet1!XFD1048576 ", "Sheet1", "XFD1048576")]
    public void TypedCellsAreRead(string text, string? sheet, string address)
    {
        Assert.True(PythonCells.TryParseCell(text, out var readSheet, out var readAddress));
        Assert.Equal(sheet, readSheet);
        Assert.Equal(address, readAddress);
    }

    [Theory]
    [InlineData("")]
    [InlineData("Sheet1!A1:B2")]
    [InlineData("TaxRate")]
    [InlineData("Sheet1!XFE1")]
    [InlineData("A1048577")]
    [InlineData("A0")]
    [InlineData("1A")]
    public void OtherTextIsNotACell(string text) => Assert.False(PythonCells.TryParseCell(text, out _, out _));
}
