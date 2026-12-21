using System.Buffers;
using System.Globalization;
using System.Text.Json;

namespace Xlide.Vbe.Core.Standalone;

/// <summary>
/// The pipe between the add-in and xlide.exe, as bytes: one JSON object per line, UTF-8.
///
/// Every frame carries its kind in "k". The page's own messages ride as a STRING in "d", not as
/// a nested object, because that is what they already are on both ends - the page posts text and
/// the surface parses it - and nesting would mean parsing and re-serialising every keystroke's
/// worth of traffic on the way through. The writer escapes any newline inside that string, so a
/// module whose text holds one cannot split a frame.
///
/// Both ends compile this one file - it is in Core, which the add-in and xlide.exe both build
/// on - so the two cannot disagree about a kind's spelling. See docs/standalone-window.md for the whole protocol.
/// </summary>
public static class PageFrames
{
    /// <summary>Bumped when a frame changes meaning. Both sides say theirs in hello.</summary>
    public const int ProtocolVersion = 1;

    /// <summary>The pipe a session listens on is this followed by the host's process id.</summary>
    public const string PipePrefix = "xlide-page-";

    /// <summary>
    /// The largest frame either end accepts. A module's whole text rides in one frame when it is
    /// opened, and the surface treats anything past 200,000 characters as large; this is two
    /// orders of magnitude past that, and small enough that a broken peer cannot ask for the
    /// machine.
    /// </summary>
    public const int MaxFrameBytes = 64 * 1024 * 1024;

    // Kinds. Add-in to xlide.exe: hello, load, page, reveal, focus, zoom, raise, notice.
    // xlide.exe to add-in: hello, page, key.
    public const string Hello = "hello";
    public const string Load = "load";
    public const string Page = "page";
    public const string Reveal = "reveal";
    public const string Focus = "focus";
    public const string Zoom = "zoom";
    public const string Raise = "raise";
    public const string Notice = "notice";
    public const string Key = "key";

    public static string PipeName(int processId) =>
        PipePrefix + processId.ToString(CultureInfo.InvariantCulture);

    /// <summary>The host process id a pipe name carries, for a name this side made.</summary>
    public static bool TryParsePipeName(string name, out int processId)
    {
        processId = 0;
        return name.StartsWith(PipePrefix, StringComparison.Ordinal)
            && int.TryParse(name.AsSpan(PipePrefix.Length), NumberStyles.None, CultureInfo.InvariantCulture, out processId)
            && processId > 0;
    }

    /// <summary>One frame, newline included, ready to write.</summary>
    public static byte[] Encode(string kind, Action<Utf8JsonWriter>? body = null)
    {
        var buffer = new ArrayBufferWriter<byte>(64);
        using (var writer = new Utf8JsonWriter(buffer))
        {
            writer.WriteStartObject();
            writer.WriteString("k", kind);
            body?.Invoke(writer);
            writer.WriteEndObject();
        }

        var frame = new byte[buffer.WrittenCount + 1];
        buffer.WrittenSpan.CopyTo(frame);
        frame[^1] = (byte)'\n';
        return frame;
    }

    public static byte[] EncodePage(string json) => Encode(Page, w => w.WriteString("d", json));

    public static byte[] EncodeHello(string role, string? host = null) => Encode(Hello, w =>
    {
        w.WriteString("role", role);
        w.WriteNumber("version", ProtocolVersion);
        w.WriteNumber("pid", Environment.ProcessId);
        if (host is not null)
        {
            w.WriteString("host", host);
        }
    });

    public static byte[] EncodeKey(uint virtualKey, bool shift, bool control) => Encode(Key, w =>
    {
        w.WriteNumber("vk", virtualKey);
        w.WriteBoolean("shift", shift);
        w.WriteBoolean("ctrl", control);
    });

    public static byte[] EncodeZoom(double factor) => Encode(Zoom, w => w.WriteNumber("f", factor));

    public static byte[] EncodeNotice(string text) => Encode(Notice, w => w.WriteString("text", text));
}

/// <summary>
/// Reads newline-delimited frames off a stream. Blocking, for a thread that does nothing else.
/// </summary>
public sealed class FrameReader(Stream stream)
{
    private byte[] _buffer = new byte[64 * 1024];
    private int _start;
    private int _end;

    /// <summary>
    /// The next frame, parsed. Null at the end of the stream. Throws when a frame is not JSON or
    /// is larger than <see cref="PageFrames.MaxFrameBytes"/>: a peer that sends either is broken,
    /// and the caller drops the connection rather than guessing where the next frame starts.
    /// </summary>
    public JsonDocument? Next()
    {
        while (true)
        {
            var newline = Array.IndexOf(_buffer, (byte)'\n', _start, _end - _start);
            if (newline >= 0)
            {
                var length = newline - _start;
                var start = _start;
                _start = newline + 1;
                if (length == 0)
                {
                    continue;
                }

                // COPIED, not parsed in place. A JsonDocument made from memory keeps reading that
                // memory for as long as it lives, and this buffer is compacted and refilled by the
                // very next read. A caller that queues frames for another thread - xlide.exe does,
                // for its window - then reads the next frame's bytes through the last one's
                // document: a hello that came out as 'zoom"', and a page that never loaded.
                return JsonDocument.Parse(_buffer.AsMemory(start, length).ToArray());
            }

            if (_start > 0)
            {
                Array.Copy(_buffer, _start, _buffer, 0, _end - _start);
                _end -= _start;
                _start = 0;
            }

            if (_end == _buffer.Length)
            {
                if (_buffer.Length >= PageFrames.MaxFrameBytes)
                {
                    throw new InvalidDataException($"a frame is larger than {PageFrames.MaxFrameBytes} bytes");
                }

                Array.Resize(ref _buffer, Math.Min(_buffer.Length * 2, PageFrames.MaxFrameBytes));
            }

            var read = stream.Read(_buffer, _end, _buffer.Length - _end);
            if (read <= 0)
            {
                return null;
            }

            _end += read;
        }
    }
}

/// <summary>
/// Writes frames on a thread of its own, so the host thread never waits on the far end.
///
/// The host thread is Excel's. A peer that stops reading must not be able to stall it, so
/// frames are queued and written from here; and a queue that grows past a bound means the peer
/// is not reading at all, which closes the connection rather than holding the module text of a
/// whole session in memory for it.
/// </summary>
public sealed class FrameWriter : IDisposable
{
    private const long MaxQueuedBytes = 256L * 1024 * 1024;

    private readonly Stream _stream;
    private readonly System.Collections.Concurrent.BlockingCollection<byte[]> _queue = new();
    private readonly Thread _thread;
    private readonly Action<Exception?> _failed;
    private long _queuedBytes;
    private int _closed;

    public FrameWriter(Stream stream, string name, Action<Exception?> failed)
    {
        _stream = stream;
        _failed = failed;
        _thread = new Thread(Run) { IsBackground = true, Name = name };
        _thread.Start();
    }

    /// <summary>Queues one frame. False once the writer is closed or the far end has fallen behind.</summary>
    public bool Send(byte[] frame)
    {
        if (Volatile.Read(ref _closed) != 0)
        {
            return false;
        }

        if (Interlocked.Add(ref _queuedBytes, frame.Length) > MaxQueuedBytes)
        {
            Close(new IOException("the far end stopped reading"));
            return false;
        }

        try
        {
            _queue.Add(frame);
            return true;
        }
        catch (InvalidOperationException)
        {
            return false;
        }
    }

    private void Run()
    {
        try
        {
            foreach (var frame in _queue.GetConsumingEnumerable())
            {
                _stream.Write(frame);
                Interlocked.Add(ref _queuedBytes, -frame.Length);
                if (_queue.Count == 0)
                {
                    _stream.Flush();
                }
            }
        }
        catch (Exception ex) when (ex is IOException or ObjectDisposedException or InvalidOperationException)
        {
            Close(ex);
        }
    }

    private void Close(Exception? reason)
    {
        if (Interlocked.Exchange(ref _closed, 1) != 0)
        {
            return;
        }

        _queue.CompleteAdding();
        _failed(reason);
    }

    public void Dispose()
    {
        if (Interlocked.Exchange(ref _closed, 1) == 0)
        {
            _queue.CompleteAdding();
        }

        // What is already queued is let go: the writer finishes its frame or fails on the
        // closed stream, and the collection's handle goes with the thread.
        _thread.Join(500);
        _queue.Dispose();
    }
}
