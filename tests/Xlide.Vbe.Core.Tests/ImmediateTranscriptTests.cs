using Xlide.Vbe.Core.Editor;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

public class ImmediateTranscriptTests
{
    [Theory]
    [InlineData("", "new", "new")]
    [InlineData("old\r\n", "old\r\nnew\r\n", "new\r\n")]
    [InlineData("old\r\nkept\r\n", "kept\r\nnew\r\n", "new\r\n")]
    [InlineData("one\r\nsame\r\nsame\r\n", "same\r\nsame\r\nnew\r\n", "new\r\n")]
    [InlineData("same", "same", "")]
    [InlineData("old output", "rewritten output", null)]
    [InlineData("prefixvalue", "value\r\nnew", null)]
    public void FindsNewOutputAcrossWholeLineHistoryRollover(string previous, string current, string? added) =>
        Assert.Equal(added, ImmediateTranscript.Added(previous, current));

    [Fact]
    public void EmitsSurvivingLinesWhenFullBufferRollsOverWithNoOverlap()
    {
        var previous = "short-1\r\nshort-2\r\nshort-3\r\n";
        var current = string.Join(
            "\r\n",
            Enumerable
                .Range(107, 144)
                .Select(i => $"trace-{i}")
        )
            + "\r\n";

        Assert.Equal(current, ImmediateTranscript.Added(previous, current));
    }

    [Theory]
    [InlineData(" 2 \r\n", " 2 ")]
    [InlineData("  padded  \r\n", "  padded  ")]
    [InlineData("\r\n", "")]
    [InlineData("", "")]
    [InlineData("first\r\n\r\nlast\r\n", "first\r\n\r\nlast")]
    [InlineData("tail without newline", "tail without newline")]
    public void PreservesOutputAndRemovesOnlyNativeFurniture(string output, string expected) =>
        Assert.Equal(
            expected,
            ImmediateTranscript.Output("old output\r\n? expression 'tag\r\n" + output + "\r\n\0", "'tag")
        );

    [Theory]
    [InlineData(null)]
    [InlineData("result without the command\r\n\0")]
    [InlineData("? expression 'tag\r\npartial")]
    public void MissingOrIncompleteOutputIsNotReportedAsSuccess(string? text) =>
        Assert.Null(ImmediateTranscript.Output(text, "'tag"));

    [Fact]
    public void TruncatesDbcsTrailingGarbageAfterFirstNulInFastPathAndOutput()
    {
        // Reproduces #522: on Japanese CP932, VBE7 sizes the UIA GetText BSTR by DBCS byte
        // length instead of UTF-16 char count, leaving trailing garbage chars after the first NUL.
        const string poll1Raw = "abc1\r\nabc2\r\nabc3\r\n出力1\r\n\r\n\0\u0195\0";
        const string poll2Raw = "abc1\r\nabc2\r\nabc3\r\n出力1\r\n出力2\r\n\r\n\0\0\0c\0";

        var read1 = ImmediateChunkReader.ReadAll(poll1Raw, () => null);
        var read2 = ImmediateChunkReader.ReadAll(poll2Raw, () => null);

        Assert.Equal("abc1\r\nabc2\r\nabc3\r\n出力1\r\n\r\n\0", read1);
        Assert.Equal("abc1\r\nabc2\r\nabc3\r\n出力1\r\n出力2\r\n\r\n\0", read2);

        var norm1 = read1![..^3];
        var norm2 = read2![..^3];
        Assert.Equal("出力1\r\n", ImmediateTranscript.Added("abc1\r\nabc2\r\nabc3\r\n", norm1));
        Assert.Equal("出力2\r\n", ImmediateTranscript.Added(norm1, norm2));

        // Break-mode ImmediateTranscript.Output also handles raw DBCS BSTRs with garbage after NUL.
        var breakOut = ImmediateTranscript.Output("? x 'tag\r\n出力1\r\n\r\n\0\u0195\0", "'tag");
        Assert.Equal("出力1", breakOut);
    }

    [Fact]
    public void TruncatesDbcsTrailingGarbageAcrossChunkedReads()
    {
        var chunk1Clean = new string('あ', 400) + "\r\n";
        var chunk2Clean = new string('い', 350) + "\r\n\r\n";
        // Simulate DBCS byte-sized BSTRs exceeding FastPathLimit with trailing garbage after NUL.
        var initialRaw = chunk1Clean + "\0" + new string('\u0195', 700);
        var chunks = new[]
        {
            chunk1Clean + "\0\u0195\0garbage",
            chunk2Clean + "\0\0trailing"
        };
        var index = 0;
        var cursor = new FakeDbcsChunkCursor(chunks, () => index, v => index = v);

        var result = ImmediateChunkReader.ReadAll(initialRaw, () => cursor);

        Assert.Equal(chunk1Clean + chunk2Clean + "\0", result);
    }

    private sealed class FakeDbcsChunkCursor(
        string[] chunks,
        Func<int> getIndex,
        Action<int> setIndex
    ) : IImmediateTextCursor
    {
        public bool TryExtendEnd(int units, out int moved)
        {
            moved = units;
            return getIndex() < chunks.Length;
        }

        public bool TryGetText(out string text)
        {
            text = chunks[getIndex()];
            return true;
        }

        public bool TryCompareEndToDocumentEnd(out int compared)
        {
            compared = getIndex() >= chunks.Length - 1 ? 0 : -1;
            return true;
        }

        public bool TryStepStartBackOne() => false;

        public bool TryAdvanceStartToEnd()
        {
            setIndex(getIndex() + 1);
            return true;
        }

        public void Dispose() { }
    }
}
