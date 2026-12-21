using System.IO.Pipes;
using System.Text;
using Xlide.Vbe.Core.Standalone;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

/// <summary>
/// The pipe between the add-in and xlide.exe: one JSON object per line, with the page's own
/// message carried as a string. What can go wrong is a frame split or merged, so that is what
/// these press on.
/// </summary>
public class PageFramesTests
{
    [Fact]
    public void APageMessageWithNewlinesInItArrivesWhole()
    {
        // A module's text is full of line breaks; one raw newline in a frame would end it early.
        var page = "{\"type\":\"openDocument\",\"text\":\"Sub A()\\r\\nEnd Sub\\n\",\"note\":\"line\nbreak\"}";
        var frame = PageFrames.EncodePage(page);

        Assert.Equal((byte)'\n', frame[^1]);
        Assert.Equal(1, frame.Count(b => b == (byte)'\n'));

        using var stream = new MemoryStream(frame);
        using var parsed = new FrameReader(stream).Next();
        Assert.NotNull(parsed);
        Assert.Equal(PageFrames.Page, parsed.RootElement.GetProperty("k").GetString());
        Assert.Equal(page, parsed.RootElement.GetProperty("d").GetString());
    }

    [Fact]
    public void FramesArrivingInPiecesAndTogetherAreReadOneByOne()
    {
        var bytes = PageFrames.EncodeKey(0x74, shift: true, control: false)
            .Concat(PageFrames.EncodePage(new string('x', 200_000)))
            .Concat(PageFrames.Encode(PageFrames.Reveal))
            .ToArray();

        // A stream that hands out three bytes at a time: every frame boundary lands mid-read.
        using var stream = new TrickleStream(bytes, 3);
        var reader = new FrameReader(stream);

        using (var key = reader.Next())
        {
            Assert.Equal(PageFrames.Key, key!.RootElement.GetProperty("k").GetString());
            Assert.Equal(0x74u, key.RootElement.GetProperty("vk").GetUInt32());
            Assert.True(key.RootElement.GetProperty("shift").GetBoolean());
            Assert.False(key.RootElement.GetProperty("ctrl").GetBoolean());
        }

        using (var page = reader.Next())
        {
            Assert.Equal(200_000, page!.RootElement.GetProperty("d").GetString()!.Length);
        }

        using (var reveal = reader.Next())
        {
            Assert.Equal(PageFrames.Reveal, reveal!.RootElement.GetProperty("k").GetString());
        }

        Assert.Null(reader.Next());
    }

    [Fact]
    public void AFrameKeptWhileLaterOnesAreReadStillSaysWhatItSaid()
    {
        // xlide.exe queues frames for its window thread and goes on reading. Each frame must
        // own its bytes: the reader's buffer is reused by the very next read.
        var bytes = PageFrames.EncodeHello("addin", "Excel")
            .Concat(PageFrames.Encode(PageFrames.Load))
            .Concat(PageFrames.EncodeZoom(1.25))
            .ToArray();
        using var stream = new TrickleStream(bytes, 7);
        var reader = new FrameReader(stream);

        var kept = new List<System.Text.Json.JsonDocument>();
        while (reader.Next() is { } frame)
        {
            kept.Add(frame);
        }

        Assert.Equal(
            new[] { PageFrames.Hello, PageFrames.Load, PageFrames.Zoom },
            kept.Select(f => f.RootElement.GetProperty("k").GetString()));
        Assert.Equal("Excel", kept[0].RootElement.GetProperty("host").GetString());
        kept.ForEach(f => f.Dispose());
    }

    [Fact]
    public void AFrameThatIsNotJsonIsRefusedRatherThanGuessedAt()
    {
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes("not json\n"));
        Assert.ThrowsAny<System.Text.Json.JsonException>(() => new FrameReader(stream).Next());
    }

    [Fact]
    public void PipeNamesCarryTheHostProcessAndNothingElseParses()
    {
        Assert.Equal("xlide-page-4242", PageFrames.PipeName(4242));
        Assert.True(PageFrames.TryParsePipeName("xlide-page-4242", out var pid));
        Assert.Equal(4242, pid);

        Assert.False(PageFrames.TryParsePipeName("xlide-page-", out _));
        Assert.False(PageFrames.TryParsePipeName("xlide-page--1", out _));
        Assert.False(PageFrames.TryParsePipeName("xlide-page-0", out _));
        Assert.False(PageFrames.TryParsePipeName("xlide-page-12x", out _));
        Assert.False(PageFrames.TryParsePipeName("other-page-12", out _));
    }

    [Fact]
    public void TheHelloSaysTheProtocolAndWhoIsSpeaking()
    {
        using var stream = new MemoryStream(PageFrames.EncodeHello("addin", "Excel"));
        using var hello = new FrameReader(stream).Next();

        Assert.Equal("addin", hello!.RootElement.GetProperty("role").GetString());
        Assert.Equal(PageFrames.ProtocolVersion, hello.RootElement.GetProperty("version").GetInt32());
        Assert.Equal("Excel", hello.RootElement.GetProperty("host").GetString());
        Assert.Equal(Environment.ProcessId, hello.RootElement.GetProperty("pid").GetInt32());
    }

    [Fact]
    public async Task TheWriterDeliversInOrderOverARealPipeAndDrainsOnDispose()
    {
        var name = $"xlide-test-{Guid.NewGuid():N}";
        using var server = new NamedPipeServerStream(name, PipeDirection.InOut, 1, PipeTransmissionMode.Byte, PipeOptions.Asynchronous);
        using var client = new NamedPipeClientStream(".", name, PipeDirection.InOut, PipeOptions.Asynchronous);
        var accepted = server.WaitForConnectionAsync(TestContext.Current.CancellationToken);
        await client.ConnectAsync(TestContext.Current.CancellationToken);
        await accepted;

        Exception? failure = null;
        var writer = new FrameWriter(server, "test writer", reason => failure = reason);
        for (var i = 0; i < 500; i++)
        {
            Assert.True(writer.Send(PageFrames.EncodePage($"{{\"n\":{i}}}")));
        }

        // Read on another thread while the writer is disposed: what was queued still arrives.
        var reading = Task.Run(() =>
        {
            var reader = new FrameReader(client);
            var seen = new List<string>();
            for (var i = 0; i < 500; i++)
            {
                using var frame = reader.Next();
                seen.Add(frame!.RootElement.GetProperty("d").GetString()!);
            }

            return seen;
        }, TestContext.Current.CancellationToken);

        var seen = await reading;
        writer.Dispose();

        Assert.Null(failure);
        Assert.Equal(Enumerable.Range(0, 500).Select(i => $"{{\"n\":{i}}}"), seen);
        Assert.False(writer.Send(PageFrames.Encode(PageFrames.Reveal)));
    }

    /// <summary>Hands out at most a few bytes per read.</summary>
    private sealed class TrickleStream(byte[] data, int step) : Stream
    {
        private int _position;

        public override int Read(byte[] buffer, int offset, int count)
        {
            var n = Math.Min(Math.Min(step, count), data.Length - _position);
            Array.Copy(data, _position, buffer, offset, n);
            _position += n;
            return n;
        }

        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => data.Length;
        public override long Position { get => _position; set => throw new NotSupportedException(); }
        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }
}
