using Xlide.Vbe.Core.Editor;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

/// <summary>
/// Pins <see cref="AdoptedLineCasing.WithOurCasing"/> across ASCII, CP1252 Unicode-leading
/// identifiers, CJK suffixes, hex/octal literals, and VBE multi-word expansions (#669).
/// </summary>
public class AdoptedLineCasingTests
{
    [Fact]
    public void KeepsEditorIdentifierCasingWhileAdoptingVbeOperatorSpacing()
    {
        var result = AdoptedLineCasing.WithOurCasing("    nextItem=1+2", "    NextItem = 1 + 2");

        Assert.Equal("    nextItem = 1 + 2", result);
    }

    [Fact]
    public void PreservesUnicodeLeadingIdentifierCasing()
    {
        var result = AdoptedLineCasing.WithOurCasing("    étoile=1+2", "    Étoile = 1 + 2");

        Assert.Equal("    étoile = 1 + 2", result);
    }

    [Fact]
    public void PreservesCjkAndUnicodeSuffixedIdentifierCasing()
    {
        var result = AdoptedLineCasing.WithOurCasing("    case数=1+2", "    Case数 = 1 + 2");

        Assert.Equal("    case数 = 1 + 2", result);
    }

    [Fact]
    public void PreservesKeywordCasingWhenVbeCapitalizesStandAloneKeyword()
    {
        var result = AdoptedLineCasing.WithOurCasing("    next", "    Next");

        Assert.Equal("    next", result);
    }

    [Fact]
    public void IgnoresHexAndOctalLiteralsAfterAmpersand()
    {
        var result = AdoptedLineCasing.WithOurCasing("    mask=&h1a+1", "    Mask = &H1A + 1");

        Assert.Equal("    mask = &H1A + 1", result);
    }

    [Fact]
    public void FallsBackToStoredLineWhenVbeChangesWordCountOrSpelling()
    {
        Assert.Equal("    End If", AdoptedLineCasing.WithOurCasing("    endif", "    End If"));
        Assert.Equal("    Print 1", AdoptedLineCasing.WithOurCasing("    ? 1", "    Print 1"));
    }
}
