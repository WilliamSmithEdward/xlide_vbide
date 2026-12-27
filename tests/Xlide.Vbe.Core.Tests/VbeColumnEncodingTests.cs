using Xlide.Vbe.Core.Editor;
using Xlide.Vbe.Core.Vba;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

public sealed class VbeColumnEncodingTests
{
    [Fact]
    public void ShiftJisConvertsJapaneseIdentifierSelectionWithoutTruncation()
    {
        // Issue #546 concrete repro: `    合計 = 10` on Japanese CP932 (Shift-JIS).
        var cp932 = AnsiText.For(932);
        var line = "    合計 = 10";

        // Monaco 1-based UTF-16 columns for "合計": start=5, end=7 (exclusive).
        Assert.Equal(5, VbeColumnEncoding.CharColumnToByteColumn(line, 5, cp932));
        Assert.Equal(9, VbeColumnEncoding.CharColumnToByteColumn(line, 7, cp932));

        // Round-trip back from VBE byte columns to UTF-16 char columns.
        Assert.Equal(5, VbeColumnEncoding.ByteColumnToCharColumn(line, 5, cp932));
        Assert.Equal(7, VbeColumnEncoding.ByteColumnToCharColumn(line, 9, cp932));
    }

    [Fact]
    public void ShiftJisHandlesMixedAsciiAndFullWidthVariableNames()
    {
        // Issue #546 second concrete repro: `zl件数` (2 ASCII + 2 full-width = 4 chars, 6 bytes).
        var cp932 = AnsiText.For(932);
        var line = "    Dim zl件数 As Long: zl件数 = 42";

        // First occurrence of `zl件数`: char cols 9..13 -> byte cols 9..15.
        Assert.Equal(9, VbeColumnEncoding.CharColumnToByteColumn(line, 9, cp932));
        Assert.Equal(15, VbeColumnEncoding.CharColumnToByteColumn(line, 13, cp932));

        // Second occurrence of `zl件数` after earlier Japanese text (shifted by +2 bytes!):
        var secondCharStart = line.IndexOf("zl件数", 14, StringComparison.Ordinal) + 1; // 1-based
        var secondCharEnd = secondCharStart + 4;
        var secondByteStart = VbeColumnEncoding.CharColumnToByteColumn(line, secondCharStart, cp932);
        var secondByteEnd = VbeColumnEncoding.CharColumnToByteColumn(line, secondCharEnd, cp932);

        Assert.Equal(secondCharStart + 2, secondByteStart);
        Assert.Equal(secondByteStart + 6, secondByteEnd);
        Assert.Equal(secondCharStart, VbeColumnEncoding.ByteColumnToCharColumn(line, secondByteStart, cp932));
        Assert.Equal(secondCharEnd, VbeColumnEncoding.ByteColumnToCharColumn(line, secondByteEnd, cp932));
    }

    [Fact]
    public void ShiftJisHandlesHalfWidthAndFullWidthKatakanaAccurately()
    {
        var cp932 = AnsiText.For(932);
        // Half-width Katakana (ｱｲｳ) is 1 byte each in CP932; full-width (アイウ) is 2 bytes each.
        var line = "ｱｲｳアイウx";

        Assert.Equal(1, VbeColumnEncoding.CharColumnToByteColumn(line, 1, cp932));
        Assert.Equal(4, VbeColumnEncoding.CharColumnToByteColumn(line, 4, cp932)); // after ｱｲｳ (3 bytes)
        Assert.Equal(10, VbeColumnEncoding.CharColumnToByteColumn(line, 7, cp932)); // after アイウ (+6 bytes)
        Assert.Equal(11, VbeColumnEncoding.CharColumnToByteColumn(line, 8, cp932)); // after x (+1 byte)

        Assert.Equal(4, VbeColumnEncoding.ByteColumnToCharColumn(line, 4, cp932));
        Assert.Equal(7, VbeColumnEncoding.ByteColumnToCharColumn(line, 10, cp932));
        Assert.Equal(8, VbeColumnEncoding.ByteColumnToCharColumn(line, 11, cp932));
    }

    [Fact]
    public void ByteColumnLandingMidDbcsCharacterSnapsToCharacterStart()
    {
        var cp932 = AnsiText.For(932);
        var line = "合計";

        // '合' occupies bytes 1..2 (0-based 0..1). Byte column 2 is inside '合' -> snap to char 1.
        Assert.Equal(1, VbeColumnEncoding.ByteColumnToCharColumn(line, 2, cp932));
        // Byte column 3 is the start of '計' -> char 2.
        Assert.Equal(2, VbeColumnEncoding.ByteColumnToCharColumn(line, 3, cp932));
        // Byte column 4 is inside '計' -> snap to char 2.
        Assert.Equal(2, VbeColumnEncoding.ByteColumnToCharColumn(line, 4, cp932));
        // Byte column 5 is past '計' -> char 3.
        Assert.Equal(3, VbeColumnEncoding.ByteColumnToCharColumn(line, 5, cp932));
    }

    [Theory]
    [InlineData(1252, "    résumé = 10", 5, 11, 5, 11)]
    [InlineData(936, "    合计 = 10", 5, 7, 5, 9)]
    [InlineData(949, "    합계 = 10", 5, 7, 5, 9)]
    [InlineData(950, "    合計 = 10", 5, 7, 5, 9)]
    public void SupportsSingleByteAndAllEastAsianDbcsCodePages(
        int codePage,
        string line,
        int charStart,
        int charEnd,
        int expectedByteStart,
        int expectedByteEnd
    )
    {
        var encoding = AnsiText.For(codePage);
        Assert.Equal(expectedByteStart, VbeColumnEncoding.CharColumnToByteColumn(line, charStart, encoding));
        Assert.Equal(expectedByteEnd, VbeColumnEncoding.CharColumnToByteColumn(line, charEnd, encoding));
        Assert.Equal(charStart, VbeColumnEncoding.ByteColumnToCharColumn(line, expectedByteStart, encoding));
        Assert.Equal(charEnd, VbeColumnEncoding.ByteColumnToCharColumn(line, expectedByteEnd, encoding));
    }

    [Fact]
    public void HandlesEdgeColumnsEmptyAndBeyondEndOfLine()
    {
        var cp932 = AnsiText.For(932);
        Assert.Equal(1, VbeColumnEncoding.CharColumnToByteColumn("合計", 0, cp932));
        Assert.Equal(1, VbeColumnEncoding.CharColumnToByteColumn("合計", 1, cp932));
        Assert.Equal(1, VbeColumnEncoding.ByteColumnToCharColumn("合計", 0, cp932));
        Assert.Equal(1, VbeColumnEncoding.ByteColumnToCharColumn("合計", 1, cp932));
        Assert.Equal(5, VbeColumnEncoding.CharColumnToByteColumn("", 5, cp932));
        Assert.Equal(5, VbeColumnEncoding.ByteColumnToCharColumn("", 5, cp932));
        Assert.Equal(5, VbeColumnEncoding.CharColumnToByteColumn(null, 5, cp932));
        Assert.Equal(5, VbeColumnEncoding.ByteColumnToCharColumn(null, 5, cp932));
        // Beyond end of 2-char (4-byte) line: char 5 (2 beyond end) -> byte 4 + 2 + 1 = 7.
        Assert.Equal(7, VbeColumnEncoding.CharColumnToByteColumn("合計", 5, cp932));
        Assert.Equal(5, VbeColumnEncoding.ByteColumnToCharColumn("合計", 7, cp932));
    }
}
