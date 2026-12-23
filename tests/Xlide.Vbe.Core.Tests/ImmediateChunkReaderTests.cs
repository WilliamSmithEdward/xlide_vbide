using Xlide.Vbe.Core.Editor;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

public class ImmediateChunkReaderTests
{
    [Fact]
    public void ReturnsShortReadingDirectlyWithoutAllocatingCursor()
    {
        var cursorRequested = false;
        var text = " 1 \r\n 2 \r\n\r\n\0";

        var result = ImmediateChunkReader.ReadAll(text, () =>
        {
            cursorRequested = true;
            return null;
        });

        Assert.Equal(text, result);
        Assert.False(cursorRequested);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RecoversIssue458Exact200LineOutputAcrossBrokenEolBoundary(bool inProcessTrailingNul)
    {
        // Reproduces For i = 1 To 200: Debug.Print i: Next after VBE rolls off line 1 (lines 2..200).
        // Tests both out-of-process ("") and in-process ("\0") empty BSTR responses from VBE7.
        var body = string.Join(
            "\r\n",
            Enumerable
                .Range(2, 199)
                .Select(i => $" {i} ")
        )
            + "\r\n\r\n";
        var fullDocument = body + "\0";
        var fakeProvider = new FakeVbe7Provider(fullDocument, inProcessTrailingNul: inProcessTrailingNul);

        var initialRaw = fakeProvider.InitialGetText();
        Assert.Equal(inProcessTrailingNul ? 1024 : 1023, initialRaw.Length);

        var result = ImmediateChunkReader.ReadAll(initialRaw, () => fakeProvider.CreateCursor());

        Assert.Equal(fullDocument, result);
        Assert.True(fakeProvider.EmptyBoundaryHits >= 1);
        Assert.True(fakeProvider.CursorDisposed);
    }

    [Theory]
    [InlineData(195)]
    [InlineData(199)]
    [InlineData(200)]
    [InlineData(201)]
    [InlineData(203)]
    [InlineData(206)]
    [InlineData(207)]
    [InlineData(210)]
    [InlineData(300)]
    public void ReadsEveryCountAcrossRolloverAndChunkBoundariesLosslessly(int count)
    {
        var first = Math.Max(1, count - 198);
        var body = string.Join(
            "\r\n",
            Enumerable
                .Range(first, count - first + 1)
                .Select(i => $" {i} ")
        )
            + "\r\n\r\n";
        var fullDocument = body + "\0";
        var fakeProvider = new FakeVbe7Provider(fullDocument);

        var result = ImmediateChunkReader.ReadAll(fakeProvider.InitialGetText(), () => fakeProvider.CreateCursor());

        Assert.Equal(fullDocument, result);
    }

    [Fact]
    public void RecoversAcrossMultipleConsecutiveBrokenEolBoundariesAnd1022Cap()
    {
        // 20 lines of 49 'A's = 1000 units = 1020 chars (+ \r\n\0 = 1023 chars).
        // VBE7's single-call GetText can truncate at 1022 chars (dropping '\0').
        var body = string.Concat(Enumerable.Repeat(new string('A', 49) + "\r\n", 20)) + "\r\n";
        var fullDocument = body + "\0";
        var fakeProvider = new FakeVbe7Provider(fullDocument, initialCap: 1022);

        var result = ImmediateChunkReader.ReadAll(fakeProvider.InitialGetText(), () => fakeProvider.CreateCursor());

        Assert.Equal(fullDocument, result);
        Assert.True(fakeProvider.EmptyBoundaryHits >= 2);
    }

    [Fact]
    public void RecoversWhenBlankLineLandsDirectlyOnChunkBoundary()
    {
        var body = new string('A', 498) + "\r\n\r\n" + new string('B', 600) + "\r\n\r\n";
        var fullDocument = body + "\0";
        var fakeProvider = new FakeVbe7Provider(fullDocument);

        var result = ImmediateChunkReader.ReadAll(fakeProvider.InitialGetText(), () => fakeProvider.CreateCursor());

        Assert.Equal(fullDocument, result);
        Assert.True(fakeProvider.EmptyBoundaryHits >= 1);
    }

    [Fact]
    public void RecoversThreeConsecutive500UnitLinesWithFinal2UnitTail()
    {
        var body = new string('A', 499) + "\r\n" + new string('B', 499) + "\r\n" + new string('C', 499) + "\r\n\r\n";
        var fullDocument = body + "\0";
        var fakeProvider = new FakeVbe7Provider(fullDocument);

        var result = ImmediateChunkReader.ReadAll(fakeProvider.InitialGetText(), () => fakeProvider.CreateCursor());

        Assert.Equal(fullDocument, result);
        Assert.Equal(3, fakeProvider.EmptyBoundaryHits);
    }

    [Fact]
    public void RecoversInProcessNulOnlyFinalChunkWhenPreviousChunkLandedOnEol()
    {
        // In-process VBE7 returns "\0" (length 1, trimmed length 0) when the final chunk's Start
        // is stranded on a broken EOL; stepping Start back 1 unit recovers the missing tail.
        var body = new string('A', 499) + "\r\n" + new string('B', 499) + "\r\n" + "TAIL\r\n\r\n";
        var cursor = new ScriptedCursor(
            new ScriptedChunk(500, body[..499] + "\0", -2),
            new ScriptedChunk(500, "\0", -1, RecoveredText: "\r\n" + new string('B', 499) + "\0"),
            new ScriptedChunk(8, "\0", 0, RecoveredText: "\r\nTAIL\r\n\r\n\0")
        );

        var result = ImmediateChunkReader.ReadAll(body[..1000] + "\0", () => cursor);

        Assert.Equal(body + "\0", result);
        Assert.Equal(2, cursor.StepBackCalls);
        Assert.True(cursor.Disposed);
    }

    [Fact]
    public void DiscardsReadingWhenMidBufferChunkRemainsEmptyAfterRecovery()
    {
        var initialRaw = new string('X', 1023);
        var cursor = new ScriptedCursor(
            new ScriptedChunk(500, new string('X', 500), -2),
            new ScriptedChunk(500, string.Empty, -1, RecoveredText: string.Empty),
            new ScriptedChunk(200, new string('X', 200), 0)
        );

        var result = ImmediateChunkReader.ReadAll(initialRaw, () => cursor);

        Assert.Null(result);
        Assert.Equal(1, cursor.StepBackCalls);
        Assert.True(cursor.Disposed);
    }

    [Fact]
    public void DiscardsReadingWhenAssembledLengthIsShorterThanInitialRaw()
    {
        var initialRaw = new string('X', 1023);
        var cursor = new ScriptedCursor(
            new ScriptedChunk(500, new string('X', 500), -1),
            new ScriptedChunk(200, new string('X', 190), 0)
        );

        var result = ImmediateChunkReader.ReadAll(initialRaw, () => cursor);

        Assert.Null(result);
        Assert.True(cursor.Disposed);
    }

    [Fact]
    public void DiscardsReadingWhenFirstChunkReturnsEmpty()
    {
        var initialRaw = new string('X', 1023);
        var cursor = new ScriptedCursor(new ScriptedChunk(500, string.Empty, -1, RecoveredText: new string('X', 500)));

        var result = ImmediateChunkReader.ReadAll(initialRaw, () => cursor);

        Assert.Null(result);
        Assert.Equal(0, cursor.StepBackCalls);
        Assert.True(cursor.Disposed);
    }

    /// <summary>
    /// Models VBE7's UIA TextRange character-unit model and both observed defects:
    /// (1) single-call GetText caps around 1022-1023 chars, and (2) when MoveEndpointByUnit
    /// lands immediately after an EOL unit ("\r\n"), GetText omits that trailing "\r\n", and
    /// after MoveEndpointByRange(Start, End) copies that broken endpoint, the next chunk's
    /// GetText returns "" until Start is stepped back by one character unit.
    /// </summary>
    private sealed class FakeVbe7Provider
    {
        private readonly string _document;
        private readonly int _initialCap;
        private readonly bool _inProcessTrailingNul;
        private readonly List<string> _units = [];

        public FakeVbe7Provider(string document, int initialCap = 1023, bool inProcessTrailingNul = true)
        {
            _document = document;
            _initialCap = initialCap;
            _inProcessTrailingNul = inProcessTrailingNul;

            for (var i = 0; i < document.Length; i++)
            {
                if (document[i] == '\r' && i + 1 < document.Length && document[i + 1] == '\n')
                {
                    _units.Add("\r\n");
                    i++;
                }

                else
                {
                    _units.Add(document[i].ToString());
                }
            }
        }

        public int EmptyBoundaryHits { get; private set; }
        public bool CursorDisposed { get; private set; }

        public string InitialGetText()
        {
            var slice = _document.Length <= _initialCap ? _document : _document[.._initialCap];
            return _inProcessTrailingNul && !slice.EndsWith('\0') ? slice + "\0" : slice;
        }

        public IImmediateTextCursor CreateCursor() => new FakeCursor(this);

        private sealed class FakeCursor : IImmediateTextCursor
        {
            private readonly FakeVbe7Provider _provider;
            private int _start;
            private int _end;
            private bool _startOnBrokenEol;
            private bool _endOnBrokenEol;

            public FakeCursor(FakeVbe7Provider provider) => _provider = provider;

            public bool TryExtendEnd(int units, out int moved)
            {
                var remaining = _provider._units.Count - _end;
                moved = Math.Min(units, remaining);
                _end += moved;
                // Landing immediately after an "\r\n" unit (before document end) triggers VBE7's
                // broken EOL coordinate, which omits that trailing "\r\n" from the current chunk.
                _endOnBrokenEol = _end > 0 && _end < _provider._units.Count && _provider._units[_end - 1] == "\r\n";
                return true;
            }

            public bool TryGetText(out string text)
            {
                if (_startOnBrokenEol)
                {
                    _provider.EmptyBoundaryHits++;
                    text = _provider._inProcessTrailingNul ? "\0" : string.Empty;
                    return true;
                }

                var effectiveEnd = _endOnBrokenEol ? _end - 1 : _end;

                if (effectiveEnd <= _start)
                {
                    text = _provider._inProcessTrailingNul ? "\0" : string.Empty;
                    return true;
                }

                var raw = string.Concat(_provider._units.GetRange(_start, effectiveEnd - _start));
                var capped = raw.Length <= 1023 ? raw : raw[..1023];
                text = _provider._inProcessTrailingNul && !capped.EndsWith('\0') ? capped + "\0" : capped;
                return true;
            }

            public bool TryStepStartBackOne()
            {
                if (_start <= 0)
                {
                    return false;
                }

                _start--;
                _startOnBrokenEol = false;
                return true;
            }

            public bool TryCompareEndToDocumentEnd(out int comparison)
            {
                comparison = _end - _provider._units.Count;
                return true;
            }

            public bool TryAdvanceStartToEnd()
            {
                _start = _end;
                _startOnBrokenEol = _endOnBrokenEol;
                return true;
            }

            public void Dispose() => _provider.CursorDisposed = true;
        }
    }

    private sealed record ScriptedChunk(int Moved, string Text, int Comparison, string? RecoveredText = null);

    private sealed class ScriptedCursor : IImmediateTextCursor
    {
        private readonly ScriptedChunk[] _chunks;
        private int _index = -1;
        private bool _steppedBack;

        public ScriptedCursor(params ScriptedChunk[] chunks) => _chunks = chunks;

        public int StepBackCalls { get; private set; }
        public bool Disposed { get; private set; }

        public bool TryExtendEnd(int units, out int moved)
        {
            _index++;
            _steppedBack = false;

            if (_index >= _chunks.Length)
            {
                moved = 0;
                return false;
            }

            moved = _chunks[_index].Moved;
            return true;
        }

        public bool TryGetText(out string text)
        {
            var current = _chunks[_index];
            text = _steppedBack && current.RecoveredText is not null ? current.RecoveredText : current.Text;
            return true;
        }

        public bool TryStepStartBackOne()
        {
            StepBackCalls++;
            _steppedBack = true;
            return true;
        }

        public bool TryCompareEndToDocumentEnd(out int comparison)
        {
            comparison = _chunks[_index].Comparison;
            return true;
        }

        public bool TryAdvanceStartToEnd() => true;

        public void Dispose() => Disposed = true;
    }
}
