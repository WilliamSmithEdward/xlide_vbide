using Xlide.Vbe.Core.Editor;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

public sealed class CallStackFrameParserTests
{
    [Fact]
    public void ParseThreePartNativeFrameExtractsProjectModuleAndProcedure()
    {
        var frame = CallStackFrameParser.Parse("VBAProject.Module1.ProcC", 0, 12);

        Assert.NotNull(frame);
        Assert.Equal(0, frame.Index);
        Assert.Equal("VBAProject", frame.Project);
        Assert.Equal("Module1", frame.Module);
        Assert.Equal("ProcC", frame.Procedure);
        Assert.Equal(12, frame.Line);
        Assert.True(frame.IsNavigable);
    }

    [Fact]
    public void ParseTwoPartFrameExtractsModuleAndProcedure()
    {
        var frame = CallStackFrameParser.Parse("Helper.ProcB", 1);

        Assert.NotNull(frame);
        Assert.Equal(1, frame.Index);
        Assert.Null(frame.Project);
        Assert.Equal("Helper", frame.Module);
        Assert.Equal("ProcB", frame.Procedure);
        Assert.Null(frame.Line);
        Assert.True(frame.IsNavigable);
    }

    [Fact]
    public void ParseNonBasicFrameIsMarkedNonNavigableAcrossLocales()
    {
        var english = CallStackFrameParser.Parse("[<Non-Basic Code>]", 2);
        var japanese = CallStackFrameParser.Parse("[<非 Basic コード>]", 3);

        Assert.NotNull(english);
        Assert.False(english.IsNavigable);
        Assert.Equal(string.Empty, english.Module);
        Assert.Equal("[<Non-Basic Code>]", english.Procedure);

        Assert.NotNull(japanese);
        Assert.False(japanese.IsNavigable);
        Assert.Equal("[<非 Basic コード>]", japanese.Procedure);
    }

    [Fact]
    public void ParseBlankInputReturnsNull()
    {
        Assert.Null(CallStackFrameParser.Parse(null, 0));
        Assert.Null(CallStackFrameParser.Parse("   ", 0));
    }

    [Theory]
    [InlineData("<Non-Basic Code>")]
    [InlineData("［＜非 Basic コード＞］")]
    [InlineData("【Non-Basic】")]
    [InlineData("SingleTokenFrame")]
    [InlineData(".")]
    [InlineData("...")]
    public void ParseNonStandardAndMalformedFramesAreNonNavigable(string raw)
    {
        var frame = CallStackFrameParser.Parse(raw, 4);

        Assert.NotNull(frame);
        Assert.False(frame.IsNavigable);
        Assert.Equal(string.Empty, frame.Module);
        Assert.Equal(raw, frame.Procedure);
    }

    [Fact]
    public void ParseStripsBidiControlsAndHandlesWhitespaceOrExtraDots()
    {
        var bidi = CallStackFrameParser.Parse("\u200FVBAProject.Module1.ProcA\u200E", 0, 9);
        Assert.NotNull(bidi);
        Assert.True(bidi.IsNavigable);
        Assert.Equal("VBAProject", bidi.Project);
        Assert.Equal("Module1", bidi.Module);
        Assert.Equal("ProcA", bidi.Procedure);
        Assert.Equal(9, bidi.Line);

        var dotted = CallStackFrameParser.Parse("  My.Project . Mod1 . RunIt  ", 1);
        Assert.NotNull(dotted);
        Assert.True(dotted.IsNavigable);
        Assert.Equal("My.Project", dotted.Project);
        Assert.Equal("Mod1", dotted.Module);
        Assert.Equal("RunIt", dotted.Procedure);
    }
}
