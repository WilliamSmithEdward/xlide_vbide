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

    [Theory]
    [InlineData("n = 20 'tag\r\n\0")]
    [InlineData("n = 20 'tag\r\n\0\u0195\0")]
    [InlineData("old\r\nn = 20 'tag\r\n\0")]
    public void SilentBreakModeStatementReturnsEmptyInsteadOfNull(string transcript)
    {
        // Reproduces #528 (3b): silent break-mode statements such as `n = 20` leave only "\0"
        // after `marker + "\r\n"` without a second "\r\n\0".
        Assert.Equal(string.Empty, ImmediateTranscript.Output(transcript, "'tag"));
        Assert.True(ImmediateTranscript.TryOutput(transcript, "'tag", out var output, out var hadOutput));
        Assert.Equal(string.Empty, output);
        Assert.False(hadOutput);
    }

    [Theory]
    [InlineData("Debug.Print \"\" 'tag\r\n\r\n\0", "")]
    [InlineData("? \"\" 'tag\r\n\r\n\0", "")]
    [InlineData("Debug.Print \"  printed  \" 'tag\r\n  printed  \r\n\r\n\0", "  printed  ")]
    public void PrintedEmptyAndNonEmptyLinesReportHadOutputTrue(string transcript, string expected)
    {
        Assert.True(ImmediateTranscript.TryOutput(transcript, "'tag", out var output, out var hadOutput));
        Assert.Equal(expected, output);
        Assert.True(hadOutput);
    }

    [Fact]
    public void SplitLinesPreservesBlankLinesFromDebugPrintAndConsecutiveLineBreaks()
    {
        // Reproduces #532: Debug.Print "USA" / Debug.Print "" / Debug.Print "Japan"
        Assert.Equal(["USA", "", "Japan"], ImmediateTranscript.SplitLines("USA\r\n\r\nJapan\r\n"));

        // Standalone blank print between two polls when previous baseline ended with a newline
        Assert.Equal([""], ImmediateTranscript.SplitLines("\r\n", previousEndedWithNewline: true));
        Assert.Equal(["", ""], ImmediateTranscript.SplitLines("\r\n\r\n", previousEndedWithNewline: true));

        // Consecutive vbCrLf inside one Debug.Print
        Assert.Equal(["A", "", "", "B"], ImmediateTranscript.SplitLines("A\r\n\r\n\r\nB\r\n"));

        // Leading separator stripped when previous baseline had no trailing newline
        Assert.Equal(["Japan"], ImmediateTranscript.SplitLines("\r\nJapan", previousEndedWithNewline: false));
        Assert.Equal(["", "Japan"], ImmediateTranscript.SplitLines("\r\n\r\nJapan", previousEndedWithNewline: false));
        Assert.Empty(ImmediateTranscript.SplitLines("\r\n", previousEndedWithNewline: false));
        Assert.Empty(ImmediateTranscript.SplitLines("", previousEndedWithNewline: true));
    }

    [Fact]
    public void WholeLineChunkingAvoidsDbcsBoundaryCorruptionAndRolloverReplay()
    {
        // Reproduces #528 (1): 200 Japanese lines ("行番号1".."行番号100" twice) rolled by 1 line
        // when "行番号終わり" is printed. Whole-line chunking keeps every chunk cleanly on "\r\n"
        // so suffix overlap in ImmediateTranscript.Added() appends ONLY the single new line.
        var linesBefore = Enumerable
            .Range(1, 100)
            .Concat(Enumerable.Range(1, 100))
            .Skip(1)
            .Select(i => $"行番号{i}\r\n")
            .ToArray();
        var linesAfter = linesBefore
            .Skip(1)
            .Append("行番号終わり\r\n")
            .ToArray();

        var beforeDoc = string.Concat(linesBefore) + "\r\n\0";
        var afterDoc = string.Concat(linesAfter) + "\r\n\0";

        var cursorBefore = new FakeLineCursor(linesBefore);
        var cursorAfter = new FakeLineCursor(linesAfter);

        var readBefore = ImmediateChunkReader.ReadAll(beforeDoc[..1022], () => cursorBefore);
        var readAfter = ImmediateChunkReader.ReadAll(afterDoc[..1022], () => cursorAfter);

        Assert.Equal(beforeDoc, readBefore);
        Assert.Equal(afterDoc, readAfter);
        Assert.True(cursorBefore.LineCalls > 0);
        Assert.Equal(0, cursorBefore.CharCalls);

        var normBefore = readBefore![..^3];
        var normAfter = readAfter![..^3];
        Assert.Equal("行番号終わり\r\n", ImmediateTranscript.Added(normBefore, normAfter));
    }

    [Theory]
    [InlineData("?r.eof 'xlide:2100c393bda142d98b05d40fb6328626", true)]
    [InlineData("? objconnection.Open 'xlide:fb8a382bfe2744b5a0ac444362c177bf", true)]
    [InlineData("? x 'XLIDE:0123456789ABCDEF0123456789abcdef   ", true)]
    [InlineData("'xlide:0123456789abcdef0123456789abcdef", true)]
    [InlineData("normal output", false)]
    [InlineData("'xlide:not-a-guid", false)]
    [InlineData("'xlide:0123456789abcdef0123456789abcdefExtra", false)]
    [InlineData("", false)]
    [InlineData(null, false)]
    public void DetectsInternalEvaluationSentinelLines(string? line, bool expected) =>
        Assert.Equal(expected, ImmediateTranscript.ContainsInternalMarker(line));

    [Theory]
    [InlineData("", 0)]
    [InlineData(" 15 ", 1)]
    [InlineData(" 15 \r\n", 2)]
    [InlineData("a\r\nb\r\nc", 3)]
    public void CountsLinesAccurately(string text, int expected) =>
        Assert.Equal(expected, ImmediateTranscript.CountLines(text));

    [Theory]
    [InlineData(0, false)]
    [InlineData(139, false)]
    [InlineData(140, true)]
    [InlineData(199, true)]
    public void DecidesPreExecutionCompactionFromWatermark(int seenLines, bool expected) =>
        Assert.Equal(expected, ImmediateTranscript.ShouldCompactBeforeExecution(seenLines));

    [Theory]
    [InlineData(139, 1, false)]
    [InlineData(140, 1, true)]
    [InlineData(199, 5, true)]
    [InlineData(199, 100, false)]
    [InlineData(199, 199, false)]
    public void CompactsIncrementalFillImmediatelyAndDefersLargeBurst(int seenLines, int addedLines, bool expected) =>
        Assert.Equal(expected, ImmediateTranscript.ShouldAutoCompactAfterPoll(seenLines, addedLines));

    [Theory]
    [InlineData(139, 10000, false)]
    [InlineData(140, 3999, false)]
    [InlineData(140, 4000, true)]
    [InlineData(199, 5000, true)]
    public void CompactsIdleLargeBurstAfterSettleWindow(int seenLines, long idleMs, bool expected) =>
        Assert.Equal(expected, ImmediateTranscript.ShouldAutoCompactOnIdle(seenLines, idleMs));

    private sealed class FakeLineCursor(string[] lines) : IImmediateTextCursor
    {
        private readonly string[] _lines = [.. lines, "\r\n"];
        private int _start;
        private int _end;

        public int LineCalls { get; private set; }
        public int CharCalls { get; private set; }

        public bool TryExtendEnd(int units, out int moved)
        {
            CharCalls++;
            moved = 0;
            return false;
        }

        public bool TryExtendEndByLine(int count, out int moved)
        {
            LineCalls++;
            var remaining = _lines.Length - _end;
            moved = Math.Min(count, remaining);
            _end += moved;
            return true;
        }

        public bool TryResetEndToStart()
        {
            _end = _start;
            return true;
        }

        public bool TryGetText(out string text)
        {
            text = string.Concat(_lines[_start.._end]) + "\0";
            return true;
        }

        public bool TryStepStartBackOne() => false;

        public bool TryCompareEndToDocumentEnd(out int comparison)
        {
            comparison = _end >= _lines.Length ? 0 : -1;
            return true;
        }

        public bool TryAdvanceStartToEnd()
        {
            _start = _end;
            return true;
        }

        public void Dispose() { }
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
