using Xlide.Vbe.Core.Vba;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

/// <summary>
/// The code page the editor's files are in, and the fallback that carries bytes through when
/// the page is unknown.
/// </summary>
public class AnsiTextTests
{
    [Fact]
    public void AWesternCodePageSpellsTheCharactersLatin1CannotRead()
    {
        // 0x92 is a right single quotation mark on a Western machine and a C1 control in Latin-1;
        // 0x80 is the euro sign. Both sat in descriptions that never matched under Latin-1.
        var western = AnsiText.For(1252);

        Assert.Equal("’€", western.GetString([0x92, 0x80]));
        Assert.Equal(new byte[] { 0x92, 0x80 }, western.GetBytes("’€"));
    }

    [Fact]
    public void AMultiByteCodePageIsAvailable()
    {
        // Japanese: a two-byte character comes back as the one character, not two.
        var japanese = AnsiText.For(932);

        Assert.Equal("あ", japanese.GetString([0x82, 0xa0]));
    }

    [Theory]
    [InlineData(0)]
    [InlineData(-1)]
    [InlineData(99999)]
    public void AnUnknownOrAbsentCodePageFallsBackToLatin1(int codePage)
    {
        var fallback = AnsiText.For(codePage);

        // Every byte to a character and back, so an unedited file is carried through unchanged.
        var bytes = new byte[256];

        for (var at = 0; at < bytes.Length; at++)
        {
            bytes[at] = (byte)at;
        }

        Assert.Equal(bytes, fallback.GetBytes(fallback.GetString(bytes)));
    }

    [Fact]
    public void DecodeUtf8OrAnsiReadsUtf8WithAndWithoutBom()
    {
        var japanese = AnsiText.For(932);
        var source = "Attribute VB_Name = \"Module1\"\r\n' 日本語コメント\r\n";

        var utf8NoBom = new System.Text.UTF8Encoding(false).GetBytes(source);
        var decodedNoBom = AnsiText.DecodeUtf8OrAnsi(utf8NoBom, japanese, out var wasUnicodeNoBom);
        Assert.True(wasUnicodeNoBom);
        Assert.Equal(source, decodedNoBom);

        var utf8WithBom = new System.Text.UTF8Encoding(true)
            .GetPreamble()
            .Concat(utf8NoBom)
            .ToArray();
        var decodedWithBom = AnsiText.DecodeUtf8OrAnsi(utf8WithBom, japanese, out var wasUnicodeWithBom);
        Assert.True(wasUnicodeWithBom);
        Assert.Equal(source, decodedWithBom);
    }

    [Fact]
    public void DecodeUtf8OrAnsiFallsBackToAnsiForNativeVbeExports()
    {
        var japanese = AnsiText.For(932);
        var source = "Attribute VB_Name = \"UserForm1\"\r\n' テスト\r\n";
        var shiftJisBytes = japanese.GetBytes(source);

        var decoded = AnsiText.DecodeUtf8OrAnsi(shiftJisBytes, japanese, out var wasUnicode);
        Assert.False(wasUnicode);
        Assert.Equal(source, decoded);
    }

    [Fact]
    public void DecodeUtf8OrAnsiTreatsPureAsciiAsNonUnicode()
    {
        var western = AnsiText.For(1252);
        var asciiBytes = System.Text.Encoding.ASCII.GetBytes("Option Explicit\r\n");

        var decoded = AnsiText.DecodeUtf8OrAnsi(asciiBytes, western, out var wasUnicode);
        Assert.False(wasUnicode);
        Assert.Equal("Option Explicit\r\n", decoded);
    }
}
