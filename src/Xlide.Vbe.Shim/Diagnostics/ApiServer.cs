using System.Globalization;
using System.Net;
using System.Net.Sockets;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json.Serialization;
using Xlide.Vbe.Core;
using Xlide.Vbe.Core.Editor;

namespace Xlide.Vbe.Shim.Diagnostics;

/// <summary>
/// The xlide api's local door: a token-gated HTTP endpoint on 127.0.0.1 that answers questions
/// about the running session and acts on it by name, so a caller can ask and act semantically
/// instead of posting mouse messages at measured pixels (developer, 2026-08-05). The route
/// shapes were product-grade from the first day on the stated bet that xlide_vscode and
/// xlide_vbide would talk over this api one day, so routes are noun-shaped and stable and the
/// discovery file carries a schema number.
///
/// THAT BET WAS CALLED IN (the owner, 2026-08-22): this shipped in the release build, as ONE
/// api rather than a debug one and a product one that would drift apart. It was `#if DEBUG` for
/// its whole life before that, which is why so much of the surface below reads like a harness -
/// because it was one, and the routes a harness needs turn out to be the routes an agent needs.
///
/// WHAT SHIPPING IT COSTS, and why the gate is where it is: an open door is a local listener
/// that can read, write and run code in every project this editor can reach. So a release build
/// opens it for nobody until someone turns it on from the agent card, the choice is written to
/// the settings file, and the switch says in plain words what it is switching on. The port is
/// random, the token is random, and both are announced in the shim log and in a per-process
/// discovery file that the session deletes when it stops.
///
/// The server owns sockets and nothing else. Every answer comes from the delegate its
/// owner provides; marshaling to the host thread is the owner's business, and a slow
/// answer is the owner saying so, not this class guessing.
/// </summary>
internal sealed class ApiServer : IDisposable
{
    /// <summary>One parsed request: the route, its query arguments, and its body when it sent one.</summary>
    public sealed record ApiRequest(string Route, IReadOnlyDictionary<string, string> Query, string Body);

    /// <summary>One answer: its content type and its bytes. JSON is the norm; capture is not.</summary>
    public sealed record ApiReply(string ContentType, byte[] Bytes)
    {
        public static ApiReply Json(string body) =>
            new("application/json; charset=utf-8", Encoding.UTF8.GetBytes(body));
    }

    /// <summary>The discovery file's schema number; bumped on breaking shape changes.</summary>
    private const int ApiVersion = 1;
    private const int MaxConcurrentConnections = 32;
    private readonly TcpListener _listener;
    private int _activeConnections;
    private readonly Func<ApiRequest, ApiReply> _answer;
    private readonly string _token;
    private readonly string _discoveryPath;
    private volatile bool _stopped;

    /// <summary>This door's root, token included: what every advertised URL is built on.</summary>
    public string BaseUrl { get; }

    /// <summary>The port this door is listening on, for the card that shows the address.</summary>
    public int Port { get; }

    /// <summary>This door's token. Read from the LIVE server, never from anything remembered.</summary>
    public string Token => _token;

    /// <summary>The per-process file a client discovers this door through.</summary>
    public string DiscoveryPath => _discoveryPath;

    private ApiServer(TcpListener listener, string token, string discoveryPath, Func<ApiRequest, ApiReply> answer)
    {
        _listener = listener;
        _token = token;
        _discoveryPath = discoveryPath;
        _answer = answer;
        Port = ((IPEndPoint)listener.LocalEndpoint).Port;
        BaseUrl = $"http://127.0.0.1:{Port}/{token}";
    }

    public static ApiServer? Start(Func<ApiRequest, ApiReply> answer)
    {
        TcpListener? listener = null;

        try
        {
            listener = new TcpListener(IPAddress.Loopback, 0);
            listener.Start();

            var port = ((IPEndPoint)listener.LocalEndpoint).Port;
            var token = Convert
                .ToHexString(RandomNumberGenerator.GetBytes(8))
                .ToLowerInvariant();

            var directory = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                ProductIdentity.DataFolderName
            );
            Directory.CreateDirectory(directory);
            SweepDeadDiscoveryFiles(directory);
            var discoveryPath = Path.Combine(directory, $"xlide-api-{Environment.ProcessId}.json");

            var server = new ApiServer(listener, token, discoveryPath, answer);

            // Everything a client needs to pick THIS instance from several running Excels:
            // the file is per pid, and the state route answers with the shown workbook. A
            // client discovers by globbing xlide-api-*.json and probing each state.
            //
            // `host` and `agent` are for a caller that knows NOTHING yet - an agent handed this
            // file cold. The host token says which Office application answered (the add-in loads
            // in Word and PowerPoint as readily as Excel, and an agent about to write VBA needs
            // to know which object model it is writing against), and `agent` is a ready-to-fetch
            // URL whose reply teaches the rest of the api. One file read, one GET, oriented.
            var discoveryJson = $"{{\"api\":{ApiVersion},\"port\":{port},\"token\":\"{token}\","
                + $"\"devtoolsPort\":{WebView.WebView2Surface.DevToolsPort},\"pid\":{Environment.ProcessId},"
                + $"\"startedAt\":\"{DateTime.UtcNow:O}\","
                + $"\"product\":\"{ProductIdentity.DataFolderName}\",\"host\":\"{Engine.HostApp.Name}\","
                + $"\"agent\":\"{server.BaseUrl}/agent\"}}";
            var discoveryTemp = $"{discoveryPath}.{Guid.NewGuid():N}.tmp";
            File.WriteAllText(discoveryTemp, discoveryJson);
            File.Move(discoveryTemp, discoveryPath, overwrite: true);

            _ = Task.Run(server.Loop);
            Log.Info($"xlide api: listening on 127.0.0.1:{port}/{token}");
            return server;
        }

        catch (Exception ex)
        {
            try
            {
                listener?.Stop();
            }

            catch
            {
                // Ignore cleanup failure when startup already failed.
            }

            Log.Info($"xlide api: could not start ({ex.GetType().Name}: {ex.Message})");
            return null;
        }
    }

    /// <summary>
    /// Deletes discovery files whose process is gone. Clean stops delete their own file, but
    /// a killed Excel leaves one naming a dead port, and a client that globs the directory
    /// would probe corpses. Each new session sweeps for all of them.
    /// </summary>
    private static void SweepDeadDiscoveryFiles(string directory)
    {
        foreach (var stale in Directory.EnumerateFiles(directory, "xlide-api-*.json"))
        {
            try
            {
                var name = Path.GetFileNameWithoutExtension(stale);

                if (int.TryParse(name["xlide-api-".Length..], out var pid) && pid != Environment.ProcessId)
                {
                    using var process = System.Diagnostics.Process.GetProcessById(pid);
                }
            }

            catch (ArgumentException)
            {
                // No such process: the file names a corpse.
                try
                {
                    File.Delete(stale);
                }

                catch
                {
                    // Another session may be sweeping the same file; losing the race is fine.
                }
            }

            catch
            {
                // A file that cannot be judged is left alone.
            }
        }
    }

    private async Task Loop()
    {
        while (!_stopped)
        {
            TcpClient client;

            try
            {
                client = await _listener
                    .AcceptTcpClientAsync()
                    .ConfigureAwait(false);
            }

            catch
            {
                // The listener stopping is the one way out of Accept, and it is not news.
                return;
            }

            if (Interlocked.Increment(ref _activeConnections) > MaxConcurrentConnections)
            {
                Interlocked.Decrement(ref _activeConnections);

                try
                {
                    client.Dispose();
                }

                catch
                {
                    // Refusing an excess connection cleanly.
                }

                continue;
            }

            _ = Task.Run(() =>
            {
                try
                {
                    Serve(client);
                }

                finally
                {
                    Interlocked.Decrement(ref _activeConnections);
                }
            });
        }
    }

    private void Serve(TcpClient client)
    {
        try
        {
            using var owned = client;
            owned.NoDelay = true;
            using var stream = owned.GetStream();
            stream.ReadTimeout = 5000;
            stream.WriteTimeout = 15000;

            var (parsed, errorStatus, errorBody) = ReadRequest(stream, _token);

            if (errorStatus is not null)
            {
                WriteReply(stream, errorStatus, ApiReply.Json(errorBody ?? """{"error":"bad request"}"""));
                return;
            }

            if (parsed is not { } request)
            {
                return;
            }

            var (method, target, requestBody) = request;

            if (method is not ("GET" or "POST"))
            {
                WriteReply(stream, "405 Method Not Allowed", ApiReply.Json("""{"error":"GET or POST"}"""));
                return;
            }

            var path = target;
            var query = new Dictionary<string, string>(StringComparer.Ordinal);
            var mark = path.IndexOf('?', StringComparison.Ordinal);

            if (mark >= 0)
            {
                try
                {
                    foreach (var pair in path[(mark + 1)..].Split('&'))
                    {
                        var eq = pair.IndexOf('=', StringComparison.Ordinal);

                        if (eq > 0)
                        {
                            query[Uri.UnescapeDataString(pair[..eq])] = Uri.UnescapeDataString(pair[(eq + 1)..]);
                        }
                    }
                }

                catch (UriFormatException)
                {
                    WriteReply(stream, "400 Bad Request", ApiReply.Json("""{"error":"malformed query string"}"""));
                    return;
                }

                path = path[..mark];
            }

            var prefix = $"/{_token}/";

            if (!path.StartsWith(prefix, StringComparison.Ordinal))
            {
                WriteReply(stream, "404 Not Found", ApiReply.Json("""{"error":"unknown"}"""));
                return;
            }

            var route = path[prefix.Length..];
            RecordRequest(method, route, query);

            ApiReply body;
            var servedFrom = Environment.TickCount64;

            try
            {
                body = _answer(new ApiRequest(route, query, requestBody));
            }

            catch (Exception ex)
            {
                WriteReply(
                    stream,
                    "500 Internal Server Error",
                    ApiReply.Json($"{{\"error\":\"{ex.GetType().Name}\"}}")
                );
                return;
            }

            // Timed around the answer, not around the write: a slow client reading its bytes
            // is not a slow route, and conflating the two sends a perf hunt at the network.
            RecordDuration(route, Environment.TickCount64 - servedFrom);

            WriteReply(stream, "200 OK", body);
        }

        catch
        {
            // A connection the client abandoned is routine.
        }
    }

    /*
     * Every request this door has served, so a session that went somewhere interesting can be
     * replayed instead of remembered. What actually happens after a live investigation is
     * that the useful sequence is reconstructed from a scrollback, badly; this keeps it.
     * The history route hands it back as a runnable script. Bounded, and no bodies: a module
     * write's payload is large and belongs to the workbook, not to a transcript.
     */
    private const int HistoryKept = 300;
    private static readonly Queue<string> History = new(HistoryKept + 1);
    private static readonly Lock HistoryGate = new();

    private static void RecordRequest(string method, string route, Dictionary<string, string> query)
    {
        if (route is "history" or "log" or "journal" or "state" or "dialogs")
        {
            // The routes a probe polls would otherwise be the whole transcript.
            return;
        }

        var arguments = query.Count == 0
            ? string.Empty
            : "?" + string.Join("&", query.Select(pair => $"{pair.Key}={pair.Value}"));

        lock (HistoryGate)
        {
            History.Enqueue($"{method} {route}{arguments}");

            while (History.Count > HistoryKept)
            {
                History.Dequeue();
            }
        }
    }

    /// <summary>What this door has been asked to do, oldest first.</summary>
    public static string[] Requests()
    {
        lock (HistoryGate)
        {
            return [.. History];
        }
    }

    /*
     * How long each route takes, in aggregate.
     *
     * The door is the instrument every other measurement is taken through, so a route that has
     * quietly become slow makes everything measured with it look slow, and there was no way to
     * notice. Ranked by TOTAL rather than worst case: the route to look at is the one a session
     * actually spends its seconds in.
     */
    private const int MaxTrackedRoutes = 128;
    private static readonly Dictionary<string, (long Count, long TotalMs, long MaxMs)> Durations = new(
        StringComparer.Ordinal
    );

    private static void RecordDuration(string route, long elapsedMs)
    {
        lock (HistoryGate)
        {
            if (Durations.TryGetValue(route, out var seen))
            {
                Durations[route] = (seen.Count + 1, seen.TotalMs + elapsedMs, Math.Max(seen.MaxMs, elapsedMs));
            }

            else if (Durations.Count < MaxTrackedRoutes)
            {
                Durations[route] = (1, elapsedMs, elapsedMs);
            }
        }
    }

    /// <summary>Each route's count, total and worst, slowest total first.</summary>
    public static DebugRouteCost[] RouteCosts()
    {
        lock (HistoryGate)
        {
            return
            [
                .. Durations
                    .Select(
                        entry => new DebugRouteCost(
                            entry.Key,
                            entry.Value.Count,
                            entry.Value.TotalMs,
                            entry.Value.MaxMs
                        )
                    )
                    .OrderByDescending(row => row.TotalMs)
            ];
        }
    }

    /// <summary>
    /// The largest request body this door will read: 32 MB.
    ///
    /// Sized from what a module can legally be rather than from what is convenient. VBA holds up
    /// to 65,534 lines in one module, which at the shape of ordinary code is around 13 MB, and
    /// this is a BYTE count so a Cyrillic or CJK module of the same length costs two to three
    /// times that. Anything beyond is refused loudly rather than truncated quietly, which is the
    /// property this reader exists to keep.
    /// </summary>
    private const int LargestBody = 32 * 1024 * 1024;
    private const int RequestDeadlineMs = 15_000;

    private static (
        (string Method, string Target, string Body)? Request,
        string? ErrorStatus,
        string? ErrorBody
    ) ReadRequest(NetworkStream stream, string expectedToken)
    {
        var deadline = Environment.TickCount64 + RequestDeadlineMs;

        // Headers first, into a buffer sized for headers. The BODY is read into its own buffer,
        // sized from Content-Length, because the two have nothing to do with each other and
        // treating them as one thing set the body's ceiling to whatever was left over after the
        // headers.
        //
        // That ceiling was 1 MB, and the biggest legitimate body is a module's text: VBA holds up
        // to 65,534 lines in one module, which at the shape of ordinary code is some 13 MB. So a
        // module a developer can legally write was more than ten times what could be sent through
        // here, and the refusal it earned looked like `fetch failed` at the caller (2026-08-08,
        // found while building a fixture at the line ceiling).
        var buffer = new byte[64 * 1024];
        var held = 0;
        var headerEnd = -1;

        while (held < buffer.Length)
        {
            var remaining = deadline - Environment.TickCount64;

            if (remaining <= 0)
            {
                return (null, null, null);
            }

            stream.ReadTimeout = (int)Math.Clamp(remaining, 1, 5000);
            var read = stream.Read(buffer, held, buffer.Length - held);

            if (read <= 0)
            {
                return (null, null, null);
            }

            held += read;
            headerEnd = buffer
                .AsSpan(0, held)
                .IndexOf("\r\n\r\n"u8);

            if (headerEnd >= 0)
            {
                break;
            }
        }

        if (headerEnd < 0)
        {
            return (null, "431 Request Header Fields Too Large", """{"error":"request headers too large"}""");
        }

        var head = Encoding.ASCII.GetString(buffer, 0, headerEnd);
        var lineEnd = head.IndexOf("\r\n", StringComparison.Ordinal);
        var requestLine = lineEnd < 0 ? head : head[..lineEnd];
        var parts = requestLine.Split(' ');

        if (parts.Length != 3)
        {
            return (null, "400 Bad Request", """{"error":"malformed request line"}""");
        }

        long? declaredLength = null;

        foreach (var header in head
            .Split("\r\n")
            .Skip(1))
        {
            if (header.StartsWith("Transfer-Encoding:", StringComparison.OrdinalIgnoreCase))
            {
                return (null, "501 Not Implemented", """{"error":"Transfer-Encoding is not supported"}""");
            }

            if (header.StartsWith("Content-Length:", StringComparison.OrdinalIgnoreCase))
            {
                var raw = header["Content-Length:".Length..].Trim();

                if (!long.TryParse(raw, NumberStyles.None, CultureInfo.InvariantCulture, out var parsed))
                {
                    return (null, "400 Bad Request", """{"error":"invalid Content-Length"}""");
                }

                if (declaredLength is not null && declaredLength.Value != parsed)
                {
                    return (null, "400 Bad Request", """{"error":"conflicting Content-Length headers"}""");
                }

                // REFUSED rather than clamped. A body larger than the buffer used to be silently
                // shortened to whatever fitted, and the caller most likely to send one is
                // `module` POST - so an oversized module would be written to the workbook
                // TRUNCATED, losing the developer's code behind a reply that said it worked. "A
                // write that fails must fail in its reply, not only in the log" applies to the
                // door as much as it did to the writer (lessons-2026-08-07).
                //
                // Non-ASCII brings the ceiling closer than it looks: this is a BYTE count, and a
                // Cyrillic or CJK module costs two to three bytes a character.
                if (parsed > LargestBody)
                {
                    Log.Info(
                        $"xlide api: a body of {parsed} bytes exceeded {LargestBody} and was refused rather than truncated"
                    );
                    return (null, "413 Payload Too Large", """{"error":"request body too large"}""");
                }

                declaredLength = parsed;
            }
        }

        var contentLength = (int)(declaredLength ?? 0L);

        // Validate method and auth token prefix before allocating and reading up to 32 MB of body.
        var reqMethod = parts[0];

        if (reqMethod is not ("GET" or "POST"))
        {
            return (null, "405 Method Not Allowed", """{"error":"GET or POST"}""");
        }

        var reqTarget = parts[1];
        var qMark = reqTarget.IndexOf('?', StringComparison.Ordinal);
        var reqPath = qMark >= 0 ? reqTarget[..qMark] : reqTarget;

        if (!reqPath.StartsWith($"/{expectedToken}/", StringComparison.Ordinal))
        {
            return (null, "404 Not Found", """{"error":"unknown"}""");
        }

        // The body gets its own buffer, sized to what was declared, with whatever of it already
        // arrived alongside the headers copied in first.
        var bodyStart = headerEnd + 4;
        var alreadyHere = Math.Min(contentLength, held - bodyStart);
        var bodyBytes = new byte[contentLength];

        if (alreadyHere > 0)
        {
            Array.Copy(buffer, bodyStart, bodyBytes, 0, alreadyHere);
        }

        var bodyHeld = Math.Max(0, alreadyHere);

        while (bodyHeld < contentLength)
        {
            var remaining = deadline - Environment.TickCount64;

            if (remaining <= 0)
            {
                return (null, null, null);
            }

            stream.ReadTimeout = (int)Math.Clamp(remaining, 1, 5000);
            var read = stream.Read(bodyBytes, bodyHeld, contentLength - bodyHeld);

            if (read <= 0)
            {
                return (null, null, null);
            }

            bodyHeld += read;
        }

        var body = bodyHeld > 0 ? Encoding.UTF8.GetString(bodyBytes, 0, bodyHeld) : string.Empty;

        return ((parts[0], parts[1], body), null, null);
    }

    private static void WriteReply(NetworkStream stream, string status, ApiReply reply)
    {
        var header = $"HTTP/1.1 {status}\r\n"
            + $"Content-Type: {reply.ContentType}\r\n"
            + $"Content-Length: {reply.Bytes.Length}\r\n"
            + "Cache-Control: no-store\r\n"
            + "Connection: close\r\n"
            + "\r\n";
        stream.Write(Encoding.ASCII.GetBytes(header));
        stream.Write(reply.Bytes);
    }

    public void Dispose()
    {
        _stopped = true;

        try
        {
            _listener.Stop();
        }

        catch
        {
            // Stopping twice, or after a socket fault, changes nothing.
        }

        try
        {
            File.Delete(_discoveryPath);
        }

        catch
        {
            // A leftover discovery file names a dead port; the next session overwrites it.
        }
    }
}

/// <summary>
/// Renders a native window into a bottom-up 32bpp BMP for the capture route. Plain GDI
/// through its own imports - the shim is ahead-of-time compiled and carries no drawing
/// library. PW_RENDERFULLCONTENT is what makes a composited browser child appear.
/// </summary>
internal static partial class DebugCapture
{
    [LibraryImport("user32.dll")]
    private static partial nint GetDC(nint window);

    [LibraryImport("user32.dll")]
    private static partial int ReleaseDC(nint window, nint dc);

    [LibraryImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static partial bool PrintWindow(nint window, nint dc, uint flags);

    [LibraryImport("gdi32.dll")]
    private static partial nint CreateCompatibleDC(nint dc);

    [LibraryImport("gdi32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static partial bool DeleteDC(nint dc);

    [LibraryImport("gdi32.dll")]
    private static unsafe partial nint CreateDIBSection(
        nint dc,
        BitmapInfo* info,
        uint usage,
        out nint bits,
        nint section,
        uint offset
    );

    /// <summary>
    /// A window's bounds through Interop's own import, which takes a pointer where this file used
    /// to declare a second one taking `out`.
    ///
    /// Four declarations here duplicated Interop/Win32 exactly - GetWindowRect, SelectObject,
    /// DeleteObject and the Rect struct itself, field for field. Two declarations of one native
    /// function are not a style question: they are two places to get a calling convention or a
    /// struct layout wrong, in the file whose subject is what happens when you do (the 16-byte
    /// VARIANT on x64 cost a day of crashes). The six imports left below are genuinely this
    /// file's own, because nothing else in the shim captures a window.
    /// </summary>
    private static unsafe bool ReadWindowRect(nint window, out Interop.Rect rect)
    {
        Interop.Rect read = default;
        var ok = Interop.Win32.GetWindowRect(window, &read);
        rect = read;
        return ok;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct BitmapInfo
    {
        public uint Size;
        public int Width;
        public int Height;
        public ushort Planes;
        public ushort BitCount;
        public uint Compression;
        public uint SizeImage;
        public int XPelsPerMeter;
        public int YPelsPerMeter;
        public uint ClrUsed;
        public uint ClrImportant;
    }

    /// <summary>The window as a BMP file's bytes, or null when it would not render.</summary>
    public static unsafe byte[]? CaptureBmp(nint window)
    {
        if (window == 0 || !ReadWindowRect(window, out var rect))
        {
            return null;
        }

        var width = rect.Right - rect.Left;
        var height = rect.Bottom - rect.Top;

        if (width <= 0 || height <= 0)
        {
            return null;
        }

        var screen = GetDC(0);
        var memory = CreateCompatibleDC(screen);
        nint bitmap = 0;
        nint previous = 0;

        try
        {
            var info = new BitmapInfo
            {
                Size = (uint)sizeof(BitmapInfo),
                Width = width,
                Height = height,
                Planes = 1,
                BitCount = 32,
                Compression = 0
            };

            bitmap = CreateDIBSection(memory, &info, 0, out var bits, 0, 0);

            if (bitmap == 0)
            {
                return null;
            }

            previous = Interop.Win32.SelectObject(memory, bitmap);

            if (!PrintWindow(window, memory, 0x2))
            {
                return null;
            }

            var pixelBytes = width * height * 4;
            var file = new byte[14 + 40 + pixelBytes];

            // BITMAPFILEHEADER: BM, file size, reserved, offset to pixels.
            file[0] = (byte)'B';
            file[1] = (byte)'M';
            BitConverter
                .GetBytes(file.Length)
                .CopyTo(file, 2);
            BitConverter
                .GetBytes(14 + 40)
                .CopyTo(file, 10);

            // BITMAPINFOHEADER, the same shape the section was made with.
            BitConverter
                .GetBytes(40)
                .CopyTo(file, 14);
            BitConverter
                .GetBytes(width)
                .CopyTo(file, 18);
            BitConverter
                .GetBytes(height)
                .CopyTo(file, 22);
            BitConverter
                .GetBytes((ushort)1)
                .CopyTo(file, 26);
            BitConverter
                .GetBytes((ushort)32)
                .CopyTo(file, 28);
            BitConverter
                .GetBytes(pixelBytes)
                .CopyTo(file, 34);

            new ReadOnlySpan<byte>((void*)bits, pixelBytes).CopyTo(file.AsSpan(54));
            return file;
        }

        finally
        {
            if (previous != 0)
            {
                Interop.Win32.SelectObject(memory, previous);
            }

            if (bitmap != 0)
            {
                Interop.Win32.DeleteObject(bitmap);
            }

            DeleteDC(memory);
            _ = ReleaseDC(0, screen);
        }
    }

    /// <summary>
    /// Cuts a rectangle out of a captured bitmap, in the SCREEN coordinates a page reports.
    ///
    /// A whole editor frame is a big picture in which a 54-pixel drop zone is invisible, and
    /// a surface built by measuring numbers rather than looking at it is a surface built with
    /// one eye shut. The page can say where a widget is (`inspect`); this cuts that out of
    /// the frame so it can actually be seen.
    ///
    /// The rows of a bottom-up DIB run last to first, which is why the copy walks backwards.
    /// </summary>
    public static byte[]? CropBmp(byte[] source, int frameLeft, int frameTop, int x, int y, int width, int height)
    {
        ArgumentNullException.ThrowIfNull(source);

        if (source.Length < 54 || width <= 0 || height <= 0)
        {
            return null;
        }

        var fullWidth = BitConverter.ToInt32(source, 18);
        var fullHeight = BitConverter.ToInt32(source, 22);

        if (fullWidth <= 0 || fullHeight <= 0)
        {
            return null;
        }

        // Screen coordinates into the frame's own.
        var left = x - frameLeft;
        var top = y - frameTop;

        // Clamped rather than refused: a widget half off the frame is still worth seeing.
        left = Math.Clamp(left, 0, Math.Max(0, fullWidth - 1));
        top = Math.Clamp(top, 0, Math.Max(0, fullHeight - 1));
        width = Math.Clamp(width, 1, fullWidth - left);
        height = Math.Clamp(height, 1, fullHeight - top);

        var pixelBytes = width * height * 4;
        var file = new byte[54 + pixelBytes];

        file[0] = (byte)'B';
        file[1] = (byte)'M';
        BitConverter
            .GetBytes(file.Length)
            .CopyTo(file, 2);
        BitConverter
            .GetBytes(54)
            .CopyTo(file, 10);
        BitConverter
            .GetBytes(40)
            .CopyTo(file, 14);
        BitConverter
            .GetBytes(width)
            .CopyTo(file, 18);
        BitConverter
            .GetBytes(height)
            .CopyTo(file, 22);
        BitConverter
            .GetBytes((ushort)1)
            .CopyTo(file, 26);
        BitConverter
            .GetBytes((ushort)32)
            .CopyTo(file, 28);
        BitConverter
            .GetBytes(pixelBytes)
            .CopyTo(file, 34);

        for (var row = 0; row < height; row++)
        {
            // Row 0 of the crop is its BOTTOM, which sits at (top + height - 1) from the
            // frame's top, and that row lives at (fullHeight - 1 - thatRow) in the file.
            var sourceRow = fullHeight - 1 - (top + height - 1 - row);
            var from = 54 + ((sourceRow * fullWidth) + left) * 4;
            var to = 54 + row * width * 4;

            if (from < 54 || from + width * 4 > source.Length)
            {
                continue;
            }

            Array.Copy(source, from, file, to, width * 4);
        }

        return file;
    }
}

/// <summary>What GET state answers.</summary>
public sealed record DebugStateReply(
    [property: JsonPropertyName("configuration")] string Configuration,
    [property: JsonPropertyName("shownModule")] string? ShownModule,
    [property: JsonPropertyName("shownProject")] string? ShownProject,
    [property: JsonPropertyName("debugMode")] string? DebugMode,
    [property: JsonPropertyName("hasUnwrittenEdits")] bool HasUnwrittenEdits,
    [property: JsonPropertyName("engineUp")] bool EngineUp,
    [property: JsonPropertyName("frame")] string Frame,
    /// <summary>
    /// What the frame's title bar ACTUALLY READS, off the window rather than out of our record of
    /// what we last wrote there. The distinction is the whole point: the host rewrites that window
    /// underneath us, and nothing here could see it happen until this was added.
    /// </summary>
    [property: JsonPropertyName("frameCaption")] string? FrameCaption,
    /// <summary>
    /// Whether the editor window is on screen, read off the window itself. The frame HANDLE was
    /// always here; whether the developer could see it was not, and closing the editor is the
    /// one gesture whose effect the door could not observe (frame?action=close posts the close
    /// and answers before the pump delivers it, so THIS is where its outcome is read).
    /// </summary>
    [property: JsonPropertyName("frameVisible")] bool FrameVisible,
    [property: JsonPropertyName("frameRect")] string FrameRect,
    [property: JsonPropertyName("documentArea")] string DocumentArea,
    [property: JsonPropertyName("documentAreaRect")] string DocumentAreaRect,
    [property: JsonPropertyName("paletteOpen")] bool PaletteOpen,
    [property: JsonPropertyName("paletteVisible")] bool PaletteVisible,
    [property: JsonPropertyName("surfaceReady")] bool SurfaceReady,
    [property: JsonPropertyName("devtoolsPort")] int DevToolsPort,
    /// <summary>The page's caret line, as the host last heard it; 0 before any selection arrived.</summary>
    [property: JsonPropertyName("caretLine")] int CaretLine = 0,
    /// <summary>
    /// The procedure that line is in, by the editor's own ProcOfLine on the shown module - the
    /// native answer the page's status-bar readout is held to. Null in the declarations section,
    /// and with nothing shown.
    /// </summary>
    [property: JsonPropertyName("procedureAtCaret")] string? ProcedureAtCaret = null,
    /// <summary>
    /// Whether the Object Browser palette's window carries an icon, read back off the window.
    /// The palette stamps the editor's own icon onto itself when it opens, so a palette reading
    /// false here is one the taskbar and Alt+Tab show as a blank window. False while none exists.
    /// </summary>
    [property: JsonPropertyName("paletteIcon")] bool PaletteIcon = false,
    /// <summary>Whether the developer temporarily switched out of XLIDE into the native VBE (#464).</summary>
    [property: JsonPropertyName("nativeVbeMode")] bool NativeVbeMode = false,
    /// <summary>Whether the floating native Immediate window toggle is currently open (#464).</summary>
    [property: JsonPropertyName("nativeImmediateOpen")] bool NativeImmediateOpen = false
);

/// <summary>
/// What a window action came to: whether the action itself TOOK, and what the window's
/// visibility reads now. For a posted close, `did` means posted and `visible` still reads true
/// at answer time - the pump has not delivered yet - so a caller polls `state.frameVisible`,
/// which is the same rule every posted effect on this door lives by.
/// </summary>
public sealed record DebugVisibilityReply(
    [property: JsonPropertyName("did")] bool Did,
    [property: JsonPropertyName("detail")] string Detail,
    [property: JsonPropertyName("visible")] bool Visible
);

/// <summary>One native editor window, as GET windows lists them. `hwnd` is the window's own
/// handle, for matching an object-model row to what enumeration or a screenshot found.</summary>
public sealed record DebugWindowRow(
    [property: JsonPropertyName("type")] int Type,
    [property: JsonPropertyName("caption")] string Caption,
    [property: JsonPropertyName("visible")] bool Visible,
    [property: JsonPropertyName("hwnd")] int Hwnd = 0
);

public sealed record DebugWindowsReply([property: JsonPropertyName("windows")] DebugWindowRow[] Windows);

/// <summary>The captions of every RUNNING form, as GET userform lists them.</summary>
public sealed record DebugUserFormsReply([property: JsonPropertyName("forms")] string[] Forms);

/// <summary>
/// One live session on this machine, as GET sessions lists them: the fleet the inside door's
/// `@` prefix addresses. Deliberately WITHOUT ports, tokens, or agent urls: one door's caller
/// must not be handed the keys to every other door - a caller with file access reads the
/// discovery files itself, and the `@` proxy uses the keys without ever showing them.
/// </summary>
public sealed record DebugSessionRow(
    [property: JsonPropertyName("pid")] int Pid,
    [property: JsonPropertyName("host")] string Host,
    [property: JsonPropertyName("startedAt")] string StartedAt,
    [property: JsonPropertyName("self")] bool Self
);

public sealed record DebugSessionsReply([property: JsonPropertyName("sessions")] DebugSessionRow[] Sessions);

/// <summary>
/// The tests route's whole answer: what an action said, the support module's state, whether a
/// run is in flight, and every discovered test with its latest outcome - the same rows the
/// Tests pane paints, because the two are one snapshot.
/// </summary>
public sealed record DebugTestsReply(
    [property: JsonPropertyName("detail")] string Detail,
    [property: JsonPropertyName("support")] string Support,
    [property: JsonPropertyName("running")] bool Running,
    [property: JsonPropertyName("currentTest")] string? CurrentTest,
    [property: JsonPropertyName("ranAt")] string? RanAt,
    [property: JsonPropertyName("files")] Xlide.Vbe.Shim.Editor.TestFileMessage[] Files,
    [property: JsonPropertyName("rows")] Xlide.Vbe.Shim.Editor.TestRowMessage[] Rows
);

/// <summary>
/// One control of one editor menu, as GET menus lists them. `suppressed` is whether the surface
/// leaves it out - the difference between the editor's menu and the product's.
/// </summary>
public sealed record DebugMenuRow(
    [property: JsonPropertyName("index")] int Index,
    [property: JsonPropertyName("id")] int Id,
    [property: JsonPropertyName("caption")] string Caption,
    [property: JsonPropertyName("popup")] bool Popup,
    [property: JsonPropertyName("enabled")] bool Enabled,
    [property: JsonPropertyName("suppressed")] bool Suppressed
);

/// <summary>One analyzer rule as GET analysis lists it, with its legal severity moves.</summary>
public sealed record DebugAnalysisRuleRow(
    [property: JsonPropertyName("code")] string Code,
    [property: JsonPropertyName("title")] string Title,
    [property: JsonPropertyName("category")] string Category,
    [property: JsonPropertyName("defaultSeverity")] string DefaultSeverity,
    [property: JsonPropertyName("allowed")] string[] Allowed,
    [property: JsonPropertyName("suppressionScopes")] string[] SuppressionScopes,
    [property: JsonPropertyName("override")] string? Override
);

/// <summary>
/// The analyzer's rule catalog with the machine's standing overrides folded in, and - when the
/// request changed something - what happened, in words. `detail` is null on a bare read.
/// </summary>
public sealed record DebugAnalysisReply(
    [property: JsonPropertyName("detail")] string? Detail,
    [property: JsonPropertyName("settingsPath")] string SettingsPath,
    [property: JsonPropertyName("rules")] DebugAnalysisRuleRow[] Rules
);

public sealed record DebugMenusReply(
    [property: JsonPropertyName("path")] string Path,
    [property: JsonPropertyName("items")] DebugMenuRow[] Items
);

/// <summary>
/// One control carrying a command, as GET bars lists them: the bar it sits on, whether that bar
/// is on screen, and what this copy says about itself.
/// </summary>
public sealed record DebugBarRow(
    [property: JsonPropertyName("bar")] string Bar,
    [property: JsonPropertyName("barVisible")] bool BarVisible,
    [property: JsonPropertyName("enabled")] bool Enabled,
    [property: JsonPropertyName("state")] int State
);

/// <summary>
/// Every copy of one editor command, with the live project mode beside it.
///
/// `publishedMode` is what the page was last told and `mode` is what the active project says
/// RIGHT NOW - they are separate fields because the poll that publishes swallows its failures,
/// so the two can drift apart and a session can go on reporting break with nothing stopped.
/// `modeError` is why the live read failed, when it did.
/// </summary>
public sealed record DebugBarsReply(
    [property: JsonPropertyName("name")] string Name,
    [property: JsonPropertyName("id")] int Id,
    [property: JsonPropertyName("places")] DebugBarRow[] Places,
    [property: JsonPropertyName("enabledCount")] int EnabledCount,
    [property: JsonPropertyName("activeProject")] string? ActiveProject,
    [property: JsonPropertyName("mode")] int Mode,
    [property: JsonPropertyName("publishedMode")] string? PublishedMode,
    [property: JsonPropertyName("modeError")] string? ModeError
);

/// <summary>
/// What POST command, placement, breakpoint, and immediate answer.
///
/// `ran` means the editor ran it, not that the door was asked to. It used to mean the second thing:
/// the session method that executes a command computed the answer and returned void, so every one
/// of these replies said true and a script pressing Step Over outside break mode was told it had
/// stepped. `detail` carries the reason a false came back, because "this host has no such command"
/// and "the item was greyed" want different responses from a caller.
/// </summary>
public sealed record DebugCommandReply(
    [property: JsonPropertyName("ran")] bool Ran,
    [property: JsonPropertyName("command")] int Command,
    [property: JsonPropertyName("detail")] string Detail = ""
);

/// <summary>
/// A workbook closed through the door: which one, and what happened to its changes. The one
/// close no other route can perform safely - the immediate window's line runs inside the very
/// project a close would tear down (#13).
/// </summary>
public sealed record DebugFileReply(
    [property: JsonPropertyName("closed")] bool Closed,
    [property: JsonPropertyName("project")] string Project,
    [property: JsonPropertyName("savedChanges")] bool SavedChanges
);

/// <summary>A slice of the shim log, from a byte offset the caller advances.</summary>
public sealed record DebugLogReply(
    [property: JsonPropertyName("lines")] string[] Lines,
    [property: JsonPropertyName("next")] long Next
);

/// <summary>One message over a surface's wire, as GET messages lists them.</summary>
public sealed record DebugMessageRow(
    [property: JsonPropertyName("seq")] long Seq,
    [property: JsonPropertyName("at")] string At,
    [property: JsonPropertyName("surface")] string Surface,
    [property: JsonPropertyName("direction")] string Direction,
    [property: JsonPropertyName("text")] string Text
);

public sealed record DebugMessagesReply([property: JsonPropertyName("messages")] DebugMessageRow[] Messages);

public sealed record DebugErrorReply([property: JsonPropertyName("error")] string Error);

/// <summary>
/// A timeout that knows why. The editor's commonest reason for one is a modal dialog owning
/// the host thread, and window enumeration can see that without the thread the dialog is
/// holding - so a blocked answer names the dialog, its buttons, how long the host thread has
/// been silent, and whether the door answered a dialog it had raised itself.
/// </summary>
public sealed record DebugBlockedReply(
    [property: JsonPropertyName("error")] string Error,
    [property: JsonPropertyName("heartbeatAgeMs")] long HeartbeatAgeMs,
    [property: JsonPropertyName("blockedBy")] string? BlockedBy,
    [property: JsonPropertyName("buttons")] string[] Buttons,
    [property: JsonPropertyName("dismissed")] string? Dismissed
);

/// <summary>
/// One native dialog standing in the process.
///
/// Text, not just Caption: every VBA compile error wears the caption "Microsoft Visual Basic for
/// Applications", so the caption alone cannot tell one from another and a harness reading only
/// captions learns that something is wrong but never what.
/// </summary>
public sealed record DebugDialogRow(
    [property: JsonPropertyName("window")] string Window,
    [property: JsonPropertyName("caption")] string Caption,
    [property: JsonPropertyName("text")] string Text,
    [property: JsonPropertyName("buttons")] string[] Buttons,
    [property: JsonPropertyName("enabled")] bool Enabled
);

public sealed record DebugDialogsReply(
    [property: JsonPropertyName("dialogs")] DebugDialogRow[] Dialogs,
    [property: JsonPropertyName("heartbeatAgeMs")] long HeartbeatAgeMs,
    /// <summary>
    /// WHAT THE WATCHER TOOK OFF THE SCREEN BEFORE THIS WAS ASKED, newest last.
    ///
    /// This route observes a thing that another part of this door is actively removing, and an
    /// instrument that changes what it measures has to say so in its own answer. An empty
    /// `dialogs` means one of two opposite things - nothing opened, or something opened and was
    /// cancelled a second ago - and reading it as the first when it was the second is a mistake
    /// that has been made here (2026-08-09: a menu item was driven, its dialog was cancelled by
    /// the guard, `dialogs` answered empty, and it read exactly like an item that never ran).
    ///
    /// The `guard` route has always reported this. Nobody checking whether a dialog appeared
    /// thinks to ask a route about the guard, so it is answered here as well.
    /// </summary>
    [property: JsonPropertyName("recentlyCleared")] string[] RecentlyCleared
);

/// <summary>
/// The dialog guard: whether it is on, and what it has taken off the screen.
///
/// Cleared is the important half. A guard that silently swallows a compile error turns a hang
/// into a mystery, which is a worse trade than the hang.
/// </summary>
public sealed record DebugGuardReply(
    [property: JsonPropertyName("on")] bool On,
    [property: JsonPropertyName("cleared")] string[] Cleared,
    [property: JsonPropertyName("standing")] int Standing
);

/// <summary>
/// What a compile said, as data rather than as a modal nobody can read from a script. Errors
/// is empty when the project compiles, which is the only summary worth trusting.
/// </summary>
public sealed record DebugCompileReply(
    [property: JsonPropertyName("compiled")] bool Compiled,
    [property: JsonPropertyName("errors")] string[] Errors,
    [property: JsonPropertyName("project")] string Project,
    [property: JsonPropertyName("started")] bool Started = true,
    [property: JsonPropertyName("detail")] string Detail = ""
);

/// <summary>
/// What an undo rename restored. `stopped` is the half that matters: an undo can put four modules
/// back and refuse the fifth, which leaves the project in neither state and is worth more than the
/// bare true this used to answer.
/// </summary>
public sealed record DebugUndoRenameReply(
    [property: JsonPropertyName("undone")] bool Undone,
    [property: JsonPropertyName("from")] string? From,
    [property: JsonPropertyName("to")] string? To,
    [property: JsonPropertyName("modules")] string[] Modules,
    [property: JsonPropertyName("stopped")] string? Stopped
);

/// <summary>
/// What became of a close the door asked for. Three answers rather than two: the tab went, the tab
/// stayed and here is why, or the developer is being asked and nothing has happened yet. That last
/// one is the reason this is not a bare boolean - a confirm standing on screen is neither a success
/// nor a failure, and a caller that knows which it got can answer the question instead of polling
/// to find out what happened.
/// </summary>
public sealed record DebugCloseReply(
    [property: JsonPropertyName("closed")] bool Closed,
    [property: JsonPropertyName("detail")] string Detail,
    [property: JsonPropertyName("awaiting")] string? Awaiting
);

/// <summary>
/// What became of a component the door was asked to add, rename or remove.
///
/// Name is read BACK from the component rather than echoed: the editor normalises names it
/// dislikes, and a fixture built on the name that was asked for rather than the one that exists
/// is a fixture that addresses something else.
/// </summary>
public sealed record DebugComponentReply(
    [property: JsonPropertyName("ok")] bool Ok,
    [property: JsonPropertyName("name")] string Name,
    [property: JsonPropertyName("action")] string Action,
    [property: JsonPropertyName("files"), JsonIgnore(
        Condition = JsonIgnoreCondition.WhenWritingNull
    )] string[]? Files = null
);

/// <summary>One component of a VBA project, as the object model has it.</summary>
public sealed record DebugComponentRow(
    [property: JsonPropertyName("name")] string Name,
    [property: JsonPropertyName("kind")] string Kind,
    [property: JsonPropertyName("type")] int Type,
    [property: JsonPropertyName("lines")] int Lines,
    [property: JsonPropertyName("hasPane")] bool HasPane,
    /// <summary>
    /// For a CLASS module, whether it carries `Attribute VB_PredeclaredId = True` and so has a
    /// default instance - which decides whether its own bare name is a value or a type, and
    /// therefore whether the analyzer reports `Ticket.ChangeTest`.
    ///
    /// Null for every other kind, and for a class the saved document cannot answer for: the
    /// attribute is invisible in a code pane, so it is read from the package on disk, and a class
    /// added since the last save is not in it. Null here is what the analyzer is sent, and what
    /// keeps it silent - so this field is how a caller sees WHY a finding did or did not appear.
    /// </summary>
    [property: JsonPropertyName("predeclaredId")] bool? PredeclaredId = null,
    /// <summary>
    /// The folder the module's <c>'@Folder("Parent.Child")</c> annotation names, normalized, or
    /// null for a module carrying none. The same answer the explorer's folder view draws.
    /// </summary>
    [property: JsonPropertyName("folder")] string? Folder = null,
    /// <summary>
    /// For a DOCUMENT module, what its object is as the analyzer is told: `worksheet`, `chart`
    /// or `workbook` in Excel, `document` in Word. Null for every other kind and for a document
    /// that could not be classified, which the analyzer then holds only to what a worksheet and
    /// a chart share - so this is WHY `Public Sub Calculate()` in a sheet is or is not reported.
    /// </summary>
    [property: JsonPropertyName("documentType")] string? DocumentType = null
);

/// <summary>
/// What a workbook's VBA project actually contains, read from the object model.
///
/// The one question a harness could not ask without "Trust access to the VBA project object
/// model": not what the surface is SHOWING, but what is THERE. Building a fixture and then
/// checking it is the same question twice, and both were reaching outside for it.
/// </summary>
public sealed record DebugProjectReply(
    [property: JsonPropertyName("project")] string Project,
    [property: JsonPropertyName("projectId")] string? ProjectId,
    [property: JsonPropertyName("mode")] int Mode,
    [property: JsonPropertyName("components")] DebugComponentRow[] Components,
    /// <summary>
    /// The type libraries the project references, in the order it holds them.
    ///
    /// Here for the same reason <c>predeclaredId</c> is: it is WHY a finding did or did not
    /// appear. A project that references Word may write `Dim wd As Word.Application`, and one
    /// that does not gets `missing-library-reference` on the same line - a difference that lives
    /// nowhere in the text, so without this a caller looking at the finding has nothing to look
    /// at. Read from the same walk the engine's seed is built from, so the two cannot disagree.
    /// </summary>
    [property: JsonPropertyName("references")] DebugReferenceRow[]? References = null,
    /// <summary>
    /// Whether every reference was read. Only then are their NAMES sent, and only then does the
    /// analyzer report a type qualified by a library the project does not reference
    /// (`Dim c As ADODB.Connection` without ADO); false keeps that silent.
    /// </summary>
    [property: JsonPropertyName("referencesComplete")] bool ReferencesComplete = false
);

/// <summary>
/// What adding a library reference came to: which library, and whether it went on.
///
/// `added: false` with `ok: true` is the project having had it already, which is an answer
/// rather than a failure - the same shape the quick fix reports it with.
/// </summary>
public sealed record DebugReferenceAddedReply(
    [property: JsonPropertyName("ok")] bool Ok,
    [property: JsonPropertyName("library")] string Library,
    [property: JsonPropertyName("guid")] string LibraryId,
    [property: JsonPropertyName("added")] bool Added
);

/// <summary>One type library a project references, as the reference declares itself.</summary>
public sealed record DebugReferenceRow(
    [property: JsonPropertyName("name")] string Name,
    /// <summary>
    /// Its identity, empty for a broken one, which cannot be asked. Named `guid` on the wire
    /// because that is what the VBE calls the property this is read from.
    /// </summary>
    [property: JsonPropertyName("guid")] string LibraryId,
    /// <summary>
    /// Whether the VBE cannot resolve it. A broken reference is not sent to the engine, because
    /// the compiler cannot use it either - and a project whose Word reference is broken looks
    /// exactly like one that never had it if only the findings are read.
    /// </summary>
    [property: JsonPropertyName("broken")] bool Broken,
    /// <summary>
    /// Whether it is another VBA project rather than a type library (#207): an .xlam, a Word
    /// template. Such a reference has no GUID, so without this it reads as a library that lost one.
    /// </summary>
    [property: JsonPropertyName("project")] bool IsProject = false,
    /// <summary>The referenced file, for a project reference; null for a type library.</summary>
    [property: JsonPropertyName("path")] string? Path = null
);

/// <summary>
/// What an Immediate window line came to.
///
/// The route used to answer that an evaluation had been ASKED FOR: it posted the line to the host
/// thread and returned without waiting, so what the expression evaluated to, and whether it
/// failed, went only to the page. That is why the Immediate window had a route and no suite.
///
/// With no `text` the route reads instead, and `text` carries the whole window as it stands.
/// </summary>
public sealed record DebugImmediateReply(
    /// <summary>False when the evaluation did not finish inside the wait. The line still went in.</summary>
    [property: JsonPropertyName("ran")] bool Ran,
    [property: JsonPropertyName("text")] string Text,
    [property: JsonPropertyName("failed")] bool Failed
);

/// <summary>
/// One open workbook, named the way the tree and the tab strip name it.
///
/// The plural of `project`, which answers about one. With two workbooks open there was no way to
/// discover the other's name from the host at all: a probe either knew it in advance or read the
/// page's tree, which is the surface's view rather than the object model's. Two workbooks holding
/// a module of the same name is a designed case here, and three separate defects have lived in
/// it, so a suite that cannot name the workbook it means cannot test any of them.
/// </summary>
public sealed record DebugProjectRow(
    [property: JsonPropertyName("project")] string Project,
    [property: JsonPropertyName("projectId")] string ProjectId,
    /// <summary>Components, with this product's own scratch module left out of the count.</summary>
    [property: JsonPropertyName("components")] int Components,
    /// <summary>Whether the surface is showing a module of this workbook.</summary>
    [property: JsonPropertyName("shown")] bool Shown
);

public sealed record DebugProjectsReply([property: JsonPropertyName("projects")] DebugProjectRow[] Projects);

/// <summary>
/// The ENGINE's copy of a module against the surface's.
///
/// Every finding is computed against the engine's copy, and it is maintained incrementally by
/// didChange rather than re-sent whole. When a squiggle is drawn in the wrong place, this is the
/// question that settles which side drifted, and it could not be asked before 2026-08-08.
/// </summary>
public sealed record DebugEngineSourceReply(
    [property: JsonPropertyName("module")] string Module,
    [property: JsonPropertyName("engineHolds")] bool EngineHolds,
    [property: JsonPropertyName("engineLines")] int EngineLines,
    [property: JsonPropertyName("surfaceLines")] int SurfaceLines,
    [property: JsonPropertyName("engineContent")] string? EngineContent,
    [property: JsonPropertyName("surfaceContent")] string? SurfaceContent,
    [property: JsonPropertyName("engineText")] string? EngineText,
    [property: JsonPropertyName("surfaceText")] string? SurfaceText,
    /// <summary>True while a second engine process answers hover and completions (#219).</summary>
    [property: JsonPropertyName("quickLane")] bool QuickLane = false,
    /// <summary>Whether that process holds a live copy, and the copy reduced as the others are.
    /// It is told what the first is told, so these match engineHolds and engineContent.</summary>
    [property: JsonPropertyName("quickHolds")] bool QuickHolds = false,
    [property: JsonPropertyName("quickContent")] string? QuickContent = null
);

/// <summary>One pane the host's own editor holds open.</summary>
public sealed record DebugNativePaneRow(
    [property: JsonPropertyName("module")] string Module,
    [property: JsonPropertyName("project")] string? Project,
    /// <summary>The workbook's text for this module, reduced to a comparable form.</summary>
    [property: JsonPropertyName("hostContent")] string? HostContent,
    /// <summary>
    /// The surface's copy of the same module, reduced the same way. Null when the surface holds
    /// no text for it, which is a different answer from holding the wrong text.
    /// </summary>
    [property: JsonPropertyName("surfaceContent")] string? SurfaceContent
);

/// <summary>
/// The HOST's editor, underneath the surface that covers it.
///
/// Run, Step, Compile and ToggleBreakpoint all act on the native active code pane and the caret
/// inside it, not on the page. When the two disagree, a Run executes somewhere the developer is
/// not looking and a breakpoint lands on the wrong line, with nothing on screen to say so. The
/// surface's own idea is carried alongside so the comparison is one reply rather than two.
/// </summary>
public sealed record DebugNativeReply(
    [property: JsonPropertyName("activeModule")] string? ActiveModule,
    [property: JsonPropertyName("activeProject")] string? ActiveProject,
    [property: JsonPropertyName("caretLine")] int CaretLine,
    [property: JsonPropertyName("caretColumn")] int CaretColumn,
    [property: JsonPropertyName("panes")] DebugNativePaneRow[] Panes,
    /// <summary>What the SURFACE believes it is showing, for the same-reply comparison.</summary>
    [property: JsonPropertyName("surfaceModule")] string? SurfaceModule,
    [property: JsonPropertyName("surfaceProject")] string? SurfaceProject,
    /// <summary>Lines in the native pane's code module. Names agreeing is not parity.</summary>
    [property: JsonPropertyName("nativeLines")] int NativeLines,
    /// <summary>Lines the surface holds for what it is showing.</summary>
    [property: JsonPropertyName("surfaceLines")] int SurfaceLines,
    /// <summary>
    /// The native pane's text reduced to a comparable form: length and hash, with line endings
    /// normalised and trailing blanks dropped. Null when there is no pane.
    /// </summary>
    [property: JsonPropertyName("nativeContent")] string? NativeContent,
    /// <summary>The same reduction of what the surface holds, so the two compare exactly.</summary>
    [property: JsonPropertyName("surfaceContent")] string? SurfaceContent,
    /// <summary>The native text itself, only when asked with `text=1`.</summary>
    [property: JsonPropertyName("nativeText")] string? NativeText,
    /// <summary>The surface's text itself, only when asked with `text=1`.</summary>
    [property: JsonPropertyName("surfaceText")] string? SurfaceText
);

/// <summary>The breakpoints one module carries, in line order.</summary>
public sealed record DebugBreakpointRow(
    [property: JsonPropertyName("module")] string Module,
    /// <summary>The workbook it belongs to. Two open workbooks can each hold the same module.</summary>
    [property: JsonPropertyName("project")] string? Project,
    [property: JsonPropertyName("lines")] int[] Lines
);

/// <summary>
/// Every breakpoint the session is holding, and the mode it is in.
///
/// There was a way to SET one from the moment this door landed and no way to ask what is set,
/// which makes every debugger assertion a matter of remembering what the test did.
/// </summary>
public sealed record DebugBreakpointsReply(
    [property: JsonPropertyName("breakpoints")] DebugBreakpointRow[] Breakpoints,
    [property: JsonPropertyName("mode")] string? Mode
);

/// <summary>The developer's settings as they stand, after any change this request asked for.</summary>
public sealed record DebugSettingsReply(
    [property: JsonPropertyName("blockLayout")] string BlockLayout,
    [property: JsonPropertyName("continueCommentOnNewline")] bool ContinueCommentOnNewline,
    [property: JsonPropertyName("mirrorCommentSpacing")] bool MirrorCommentSpacing,
    /// <summary>A module xlide creates starts with Option Explicit.</summary>
    [property: JsonPropertyName("insertOptionExplicit")] bool InsertOptionExplicit,
    [property: JsonPropertyName("treeFollowsEditor")] bool TreeFollowsEditor,
    [property: JsonPropertyName("formatIndentSize")] int FormatIndentSize,
    /// <summary>Which planner decides an import or export: "xlide" or "builtIn".</summary>
    [property: JsonPropertyName("syncEngine")] string SyncEngine,
    /// <summary>What the designer canvas snaps POINTER gestures to: grid, objects or off.</summary>
    [property: JsonPropertyName("designerSnap")] string DesignerSnap,
    /// <summary>The grid's spacing in points.</summary>
    [property: JsonPropertyName("designerGridSize")] int DesignerGridSize,
    /// <summary>Which explorer layout is showing: "tree" or "folders".</summary>
    [property: JsonPropertyName("explorerView")] string ExplorerView = "tree",
    /// <summary>Whether a save first writes every module's attribute annotations into its attributes.</summary>
    [property: JsonPropertyName("applyAttributesOnSave")] bool ApplyAttributesOnSave = true,
    /// <summary>How an unfolded module lists its members: "code", "name" or "kind".</summary>
    [property: JsonPropertyName("explorerSort")] string ExplorerSort = "code",
    /// <summary>The editor's colours: "system", "light" or "dark".</summary>
    [property: JsonPropertyName("theme")] string Theme = "system",
    /// <summary>Whether the editor asks GitHub for the newest release when it opens.</summary>
    [property: JsonPropertyName("updateCheckOnStart")] bool UpdateCheckOnStart = true,
    /// <summary>Whether lenses are drawn above procedures.</summary>
    [property: JsonPropertyName("codeLens")] bool CodeLens = true,
    /// <summary>Whether the code editors take Vim's modes and keys.</summary>
    [property: JsonPropertyName("vimMode")] bool VimMode = false,
    /// <summary>The size of the code text, as a percentage.</summary>
    [property: JsonPropertyName("editorZoom")] int EditorZoom = 100,
    /// <summary>The size of the text outside the code, in pixels.</summary>
    [property: JsonPropertyName("uiFontSize")] int UiFontSize = 12,
    /// <summary>Separate font size for bottom tool panes in pixels, or 0 to follow uiFontSize (#506).</summary>
    [property: JsonPropertyName("toolPaneFontSize")] int ToolPaneFontSize = 0,
    /// <summary>Whether the code editors show the minimap.</summary>
    [property: JsonPropertyName("minimap")] bool Minimap = true,
    /// <summary>Projects excluded from linting, Problems, and Tests (#344).</summary>
    [property: JsonPropertyName("ignoredProjects")] string[]? IgnoredProjects = null,
    /// <summary>Whether the Outline pane auto-expands the active member on cursor follow.</summary>
    [property: JsonPropertyName("outlineAutoExpand")] bool OutlineAutoExpand = true,
    /// <summary>Explicitly configured display/analyzer language code, or empty when unset.</summary>
    [property: JsonPropertyName("language")] string Language = "",
    /// <summary>Whether the startup language welcome popup has been dismissed.</summary>
    [property: JsonPropertyName("languageWelcomeDismissed")] bool LanguageWelcomeDismissed = false,
    /// <summary>Detected Office or Windows display language tag (BCP-47).</summary>
    [property: JsonPropertyName("detectedLanguage")] string DetectedLanguage = "en-US",
    /// <summary>Configured monospace font family for code editors, or empty for default (#462).</summary>
    [property: JsonPropertyName("editorFontFamily")] string EditorFontFamily = "",
    /// <summary>Installed Windows TrueType/OpenType monospace font families (#462).</summary>
    [property: JsonPropertyName("installedMonospaceFonts")] string[]? InstalledMonospaceFonts = null,
    /// <summary>Ordered command ids pinned to the custom toolbar tray (#463).</summary>
    [property: JsonPropertyName("toolbarPinnedCommands")] string[]? ToolbarPinnedCommands = null,
    /// <summary>Custom keyboard shortcut overrides keyed by command id (#477).</summary>
    [property: JsonPropertyName("editorKeybindings")] Dictionary<string, string>? EditorKeybindings = null,
    /// <summary>Editor indentation guide style: "solid", "dashed", "dotted", or "off" (#465).</summary>
    [property: JsonPropertyName("indentGuideStyle")] string IndentGuideStyle = "solid",
    /// <summary>Hides diagnostic problem count badges on Explorer rows (#470).</summary>
    [property: JsonPropertyName("explorerHideProblemBadges")] bool ExplorerHideProblemBadges = false,
    /// <summary>Pins PERSONAL.XLSB to the bottom of the Explorer tree (#470).</summary>
    [property: JsonPropertyName("explorerPinPersonalToBottom")] bool ExplorerPinPersonalToBottom = true,
    /// <summary>How PERSONAL.XLSB is shown: "noChange", "pinToBottom", or "hidden" (#514).</summary>
    [property: JsonPropertyName("explorerPersonalWorkbookMode")] string ExplorerPersonalWorkbookMode = "pinToBottom",
    /// <summary>Hides diagnostic problem count badges on editor tabs (#470).</summary>
    [property: JsonPropertyName("editorHideTabProblemBadges")] bool EditorHideTabProblemBadges = false,
    /// <summary>Enables native VBE-style single-buffer free-edit mode in the Immediate pane (#471).</summary>
    [property: JsonPropertyName("immediateFreeEditMode")] bool ImmediateFreeEditMode = false,
    /// <summary>Omits the loop variable name on Smart Enter `Next` closers (#472).</summary>
    [property: JsonPropertyName("smartEnterOmitNextVariable")] bool SmartEnterOmitNextVariable = false,
    /// <summary>Auto-inserts `On Error GoTo 0` after `On Error Resume Next` on Enter (#472).</summary>
    [property: JsonPropertyName("smartEnterAutoOnErrorGoto0")] bool SmartEnterAutoOnErrorGoto0 = false,
    /// <summary>Automatically aligns `As` keywords on line commit and Format Document (#468).</summary>
    [property: JsonPropertyName("autoAlignAsKeywords")] bool AutoAlignAsKeywords = false,
    /// <summary>User-defined custom color themes keyed by slug id (#473).</summary>
    [property: JsonPropertyName("customThemes")] Dictionary<string, CustomThemeDefinition>? CustomThemes = null
);

/// <summary>Where a marker landed in the log, so a caller can read back from exactly there.</summary>
public sealed record DebugMarkReply(
    [property: JsonPropertyName("marked")] string Marked,
    [property: JsonPropertyName("at")] long At
);

/// <summary>One procedure in a module, as the analyzer sees it.</summary>
public sealed record DebugProcedureRow(
    [property: JsonPropertyName("name")] string Name,
    [property: JsonPropertyName("kind")] string Kind,
    [property: JsonPropertyName("line")] int Line
);

/// <summary>One attribute annotation as read from a module's code.</summary>
public sealed record DebugAnnotationRow(
    [property: JsonPropertyName("kind")] string Kind,
    [property: JsonPropertyName("line")] int Line,
    [property: JsonPropertyName("argument")] string? Argument,
    /// <summary>The procedure or variable it binds to; null for a module annotation.</summary>
    [property: JsonPropertyName("target")] string? Target,
    [property: JsonPropertyName("targetLine")] int? TargetLine,
    /// <summary>The spelling this product writes for it.</summary>
    [property: JsonPropertyName("canonical")] string Canonical
);

/// <summary>An annotation that cannot mean what it says where it sits.</summary>
public sealed record DebugAnnotationProblemRow(
    [property: JsonPropertyName("line")] int Line,
    [property: JsonPropertyName("message")] string Message
);

/// <summary>One procedure's hidden attributes.</summary>
public sealed record DebugMemberAttributesRow(
    [property: JsonPropertyName("member")] string Member,
    [property: JsonPropertyName("description")] string? Description,
    [property: JsonPropertyName("userMemId")] int? UserMemId,
    [property: JsonPropertyName("hotkey")] string? Hotkey
);

/// <summary>One module-level variable's description attribute.</summary>
public sealed record DebugVariableDescriptionRow(
    [property: JsonPropertyName("variable")] string Variable,
    [property: JsonPropertyName("description")] string Description
);

/// <summary>The attributes the saved module carries, module-level and per member.</summary>
public sealed record DebugAttributeSetRow(
    [property: JsonPropertyName("description")] string? Description,
    [property: JsonPropertyName("predeclaredId")] bool? PredeclaredId,
    [property: JsonPropertyName("exposed")] bool? Exposed,
    [property: JsonPropertyName("members")] DebugMemberAttributesRow[] Members,
    [property: JsonPropertyName("variables")] DebugVariableDescriptionRow[] Variables
);

/// <summary>One disagreement between an annotation and an attribute, as the Problems pane files it.</summary>
public sealed record DebugDriftRow(
    [property: JsonPropertyName("code")] string Code,
    [property: JsonPropertyName("severity")] string Severity,
    [property: JsonPropertyName("line")] int Line,
    [property: JsonPropertyName("message")] string Message,
    [property: JsonPropertyName("annotation")] string? Annotation,
    [property: JsonPropertyName("target")] string? Target,
    [property: JsonPropertyName("occurrence")] int Occurrence
);

/// <summary>
/// A module's attribute annotations, the attributes its saved copy carries, and the drift between
/// them. `attributesKnown` false means the saved workbook cannot vouch for the module (never saved
/// since it was added) and `attributes` is null; `asserted` true means this session wrote the
/// attributes and the file has not been saved since, so `attributes` is what was written.
/// </summary>
public sealed record DebugAttributesReply(
    [property: JsonPropertyName("module")] string Module,
    [property: JsonPropertyName("project")] string? Project,
    [property: JsonPropertyName("kind")] string Kind,
    /// <summary>Whether attributes can be written to this module at all: a standard or class module.</summary>
    [property: JsonPropertyName("writable")] bool Writable,
    [property: JsonPropertyName("attributesKnown")] bool AttributesKnown,
    [property: JsonPropertyName("asserted")] bool Asserted,
    [property: JsonPropertyName("annotations")] DebugAnnotationRow[] Annotations,
    [property: JsonPropertyName("problems")] DebugAnnotationProblemRow[] Problems,
    [property: JsonPropertyName("attributes")] DebugAttributeSetRow? Attributes,
    [property: JsonPropertyName("drift")] DebugDriftRow[] Drift
);

/// <summary>What an apply or a remove came to: each change in words, and what was skipped with its reason.</summary>
public sealed record DebugAttributesAppliedReply(
    [property: JsonPropertyName("ok")] bool Ok,
    [property: JsonPropertyName("module")] string Module,
    [property: JsonPropertyName("changes")] string[] Changes,
    [property: JsonPropertyName("skipped")] string[] Skipped
);

/// <summary>A module's shape without reading its text and parsing it again in the caller.</summary>
public sealed record DebugOutlineReply(
    [property: JsonPropertyName("module")] string Module,
    [property: JsonPropertyName("procedures")] DebugProcedureRow[] Procedures
);

/// <summary>One document the HOST is holding text for, and whether the page was given it.</summary>
public sealed record DebugDocumentRow(
    [property: JsonPropertyName("module")] string Module,
    [property: JsonPropertyName("project")] string? Project,
    [property: JsonPropertyName("lines")] int Lines,
    [property: JsonPropertyName("unwritten")] bool Unwritten,
    [property: JsonPropertyName("active")] bool Active
);

/// <summary>
/// The documents the surface holds. Which modules have TEXT and which merely have tabs are
/// different lists, and two defects came from nothing ever showing the difference.
/// </summary>
public sealed record DebugDocumentsReply(
    [property: JsonPropertyName("documents")] DebugDocumentRow[] Documents,
    [property: JsonPropertyName("shownModule")] string? ShownModule
);

/// <summary>
/// The start-of-session questions, answered together: is this session running the code that
/// was just built, and is everything that should be attached attached. Findings is empty when
/// nothing is wrong, which is the only summary worth trusting.
/// </summary>
public sealed record DebugDoctorReply(
    [property: JsonPropertyName("healthy")] bool Healthy,
    [property: JsonPropertyName("shimPath")] string ShimPath,
    [property: JsonPropertyName("shimBuiltUtc")] string ShimBuiltUtc,
    [property: JsonPropertyName("bundleBuiltUtc")] string BundleBuiltUtc,
    [property: JsonPropertyName("pageBuildStamp")] string PageBuildStamp,
    [property: JsonPropertyName("engineUp")] bool EngineUp,
    [property: JsonPropertyName("ghostReadersUp")] bool GhostReadersUp,
    [property: JsonPropertyName("surfaceReady")] bool SurfaceReady,
    [property: JsonPropertyName("findings")] string[] Findings,
    /// <summary>
    /// The native editor's windows and toolbars this session hid and will show again when it
    /// stops (#191). Null before the session has hidden anything.
    /// </summary>
    [property: JsonPropertyName("nativeLayout")] Xlide.Vbe.Core.Editor.NativeLayout? NativeLayout = null
);

/// <summary>
/// Everything a bug report needs, captured at one moment. Evidence gathered request by
/// request describes several different moments, and the interesting one is usually the one
/// that has already passed.
/// </summary>
public sealed record DebugJournalReply(
    [property: JsonPropertyName("capturedAt")] string CapturedAt,
    [property: JsonPropertyName("pid")] int Pid,
    [property: JsonPropertyName("state")] string State,
    [property: JsonPropertyName("heartbeatAgeMs")] long HeartbeatAgeMs,
    [property: JsonPropertyName("dialogs")] DebugDialogRow[] Dialogs,
    [property: JsonPropertyName("placementMs")] long[] PlacementMs,
    [property: JsonPropertyName("marshalMs")] long[] MarshalMs,
    [property: JsonPropertyName("messages")] DebugMessageRow[] Messages,
    [property: JsonPropertyName("log")] string[] Log
);

/// <summary>Whether a stated claim held, and what was there instead when it did not.</summary>
public sealed record DebugAssertReply(
    [property: JsonPropertyName("held")] bool Held,
    [property: JsonPropertyName("claim")] string Claim,
    [property: JsonPropertyName("expected")] string Expected,
    [property: JsonPropertyName("saw")] string Saw
);

/// <summary>The requests this door has served, as a script that can be replayed.</summary>
/// <summary>One route's share of the door's own time.</summary>
public sealed record DebugRouteCost(
    [property: JsonPropertyName("route")] string Route,
    [property: JsonPropertyName("count")] long Count,
    [property: JsonPropertyName("totalMs")] long TotalMs,
    [property: JsonPropertyName("maxMs")] long MaxMs
);

public sealed record DebugHistoryReply(
    [property: JsonPropertyName("requests")] string[] Requests,
    [property: JsonPropertyName("script")] string Script,
    /// <summary>Each route's count, total and worst time, slowest total first.</summary>
    [property: JsonPropertyName("routeCosts")] DebugRouteCost[] RouteCosts
);

/// <summary>Recent raw durations, for percentiles a running maximum cannot give.</summary>
public sealed record DebugPerfReply(
    [property: JsonPropertyName("placementMs")] long[] PlacementMs,
    [property: JsonPropertyName("marshalMs")] long[] MarshalMs,
    [property: JsonPropertyName("heartbeatAgeMs")] long HeartbeatAgeMs,
    /// <summary>Per analyzer method, most time spent first. The largest cost in the product.</summary>
    [property: JsonPropertyName("engine")] EngineMethodCost[] Engine,
    /// <summary>Individual analyzer calls over the slow threshold, newest first: the tail.</summary>
    [property: JsonPropertyName("engineSlowest")] EngineSlowCall[] EngineSlowest,
    /// <summary>How long the engine figures cover, since they can be reset per experiment.</summary>
    [property: JsonPropertyName("engineWindowMs")] long EngineWindowMs,
    /// <summary>
    /// The host-thread reads of module source over COM, timed: the tab-switch and analysis-pass
    /// cost of C7/C8. `hostReadMs` is the recent durations; `charsLast`/`fullTransfersLast` are
    /// the size and component count of the last read; `skippedTotal` counts components a
    /// pre-check let through without transferring their text (0 until that skip exists).
    /// </summary>
    [property: JsonPropertyName("hostReadMs")] long[] HostReadMs,
    [property: JsonPropertyName("hostReadCharsLast")] long HostReadCharsLast,
    [property: JsonPropertyName("hostReadFullTransfersLast")] long HostReadFullTransfersLast,
    [property: JsonPropertyName("hostReadSkippedTotal")] long HostReadSkippedTotal,
    /// <summary>
    /// PublishModules passes, timed in MICROSECONDS because the unchanged pass sits under a
    /// millisecond: the per-tick cost of the pane walk and the per-workbook Saved reads that
    /// run before the change-key can say nothing changed (the audit's B23).
    /// </summary>
    [property: JsonPropertyName("publishUs")] long[] PublishUs,
    [property: JsonPropertyName("publishCount")] long PublishCount,
    /// One page edit handled on the host thread, in MICROSECONDS: the shadow rebuilt and the
    /// engine told. The first edit to a module carries its whole text to the engine (#105).
    [property: JsonPropertyName("editUs")] long[] EditUs,
    [property: JsonPropertyName("editCount")] long EditCount
);

/// <summary>
/// What a script run in the page answered with.
///
/// Two fields for one answer, because the encoding bit twice. `result` is the browser's own JSON
/// of the value, so a script returning a STRING comes back quoted - and a script returning a
/// JSON string comes back quoted twice. One parse then leaves a string that reads as an object
/// right up until every property of it is undefined, which is a probe reporting false for
/// something that worked (2026-08-07). `value` is that unwrapped as far as it goes, so a caller
/// that wants the answer can read the answer.
/// </summary>
public sealed record DebugEvalReply(
    [property: JsonPropertyName("answered")] bool Answered,
    [property: JsonPropertyName("errorCode")] int ErrorCode,
    [property: JsonPropertyName("result")] string Result,
    [property: JsonPropertyName("value")] System.Text.Json.Nodes.JsonNode? Value
);

/// <summary>
/// A condition waited for in the page: whether it came true, and how long it took. Elapsed
/// is the interesting half when it did - a condition met in 4ms and one met in 4 seconds are
/// different facts about the same PASS.
/// </summary>
public sealed record DebugAwaitReply(
    [property: JsonPropertyName("met")] bool Met,
    [property: JsonPropertyName("elapsedMs")] int ElapsedMs,
    [property: JsonPropertyName("detail")] string Detail
);

/// <summary>
/// One element the page holds: where it is, what it is, and - when asked - which CSS rules
/// claim a property and what the winner computed to. The rule list is the point: a page
/// sharing a stylesheet with a large bundle loses arguments it never knew it was having.
/// </summary>
public sealed record DebugElementRow(
    [property: JsonPropertyName("tag")] string Tag,
    [property: JsonPropertyName("id")] string Id,
    [property: JsonPropertyName("classes")] string Classes,
    [property: JsonPropertyName("hidden")] bool Hidden,
    [property: JsonPropertyName("x")] int X,
    [property: JsonPropertyName("y")] int Y,
    [property: JsonPropertyName("w")] int W,
    [property: JsonPropertyName("h")] int H,
    [property: JsonPropertyName("styles")] Dictionary<string, string> Styles,
    [property: JsonPropertyName("rules")] string[] Rules
);

/// <summary>One timed run of a named scenario, in milliseconds.</summary>
public sealed record DebugBenchReply(
    [property: JsonPropertyName("what")] string What,
    [property: JsonPropertyName("runs")] int Runs,
    [property: JsonPropertyName("minMs")] double MinMs,
    [property: JsonPropertyName("medianMs")] double MedianMs,
    [property: JsonPropertyName("p95Ms")] double P95Ms,
    [property: JsonPropertyName("maxMs")] double MaxMs,
    [property: JsonPropertyName("samplesMs")] double[] SamplesMs,
    [property: JsonPropertyName("detail")] string Detail
);

/// <summary>A page reload, and what came back: how long to ready, and which bundle it is.</summary>
public sealed record DebugReloadReply(
    [property: JsonPropertyName("ready")] bool Ready,
    [property: JsonPropertyName("elapsedMs")] int ElapsedMs,
    [property: JsonPropertyName("pageBuildStamp")] string PageBuildStamp,
    [property: JsonPropertyName("bundleBuiltUtc")] string BundleBuiltUtc,
    [property: JsonPropertyName("stale")] bool Stale
);

/// <summary>One property of an untouched control: what it is called, and what it holds.</summary>
public sealed record DebugDefaultRow(
    [property: JsonPropertyName("name")] string Name,
    [property: JsonPropertyName("value")] string Value
);

/// <summary>A kind's whole inventory, measured from a bare instance of its coclass.</summary>
public sealed record DebugDefaultsReply(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("count")] int Count,
    [property: JsonPropertyName("properties")] DebugDefaultRow[] Properties
);

/// <summary>The Locals ghost's feed as data, for the debug-side suite.</summary>
public sealed record DebugLocalsReply(
    [property: JsonPropertyName("context")] string? Context,
    [property: JsonPropertyName("rows")] Editor.SurfaceLocalRow[] Rows
);

/// <summary>The Watch ghost's feed as data.</summary>
public sealed record DebugWatchesReply(
    [property: JsonPropertyName("stopped")] bool Stopped,
    [property: JsonPropertyName("rows")] Editor.SurfaceWatchRow[] Rows
);

/// <summary>One analyzer finding, as GET problems lists them.</summary>
public sealed record DebugFindingRow(
    [property: JsonPropertyName("module")] string Module,
    [property: JsonPropertyName("line")] int Line,
    [property: JsonPropertyName("column")] int Column,
    [property: JsonPropertyName("severity")] string Severity,
    [property: JsonPropertyName("code")] string Code,
    [property: JsonPropertyName("message")] string Message,
    /// <summary>
    /// `unnecessary` where the range is code the module does not need, null otherwise. The
    /// surface fades such a range rather than underlining it, so a caller that draws findings
    /// can draw them the way the editor does - which is the api mirroring the UI rather than
    /// describing a different product.
    /// </summary>
    [property: JsonPropertyName("tag")] string? Tag = null,
    [property: JsonPropertyName("project")] string? Project = null,
    [property: JsonPropertyName("projectId")] string? ProjectId = null
);

public sealed record DebugProblemsReply([property: JsonPropertyName("findings")] DebugFindingRow[] Findings);

/// <summary>
/// What a forced finalizer drain saw. `survived: true` in the reply is the whole answer: if a
/// leaked wrapper had been waiting, this call would not have returned at all.
/// </summary>
public sealed record DebugDrainReply(
    [property: JsonPropertyName("wrappersLiveBefore")] long WrappersLiveBefore,
    [property: JsonPropertyName("wrappersLiveAfter")] long WrappersLiveAfter,
    [property: JsonPropertyName("survived")] bool Survived
);

/// <summary>A module's text, read through the session's own reader.</summary>
public sealed record DebugModuleReply(
    [property: JsonPropertyName("module")] string Module,
    [property: JsonPropertyName("project")] string? Project,
    [property: JsonPropertyName("text")] string Text,
    [property: JsonPropertyName("projectId")] string? ProjectId = null
);

/// <summary>Confirmation reply for POST module, preserving ran/command/detail alongside write metadata.</summary>
public sealed record DebugModuleWriteReply(
    [property: JsonPropertyName("ran")] bool Ran,
    [property: JsonPropertyName("command")] int Command,
    [property: JsonPropertyName("detail")] string Detail,
    [property: JsonPropertyName("module")] string Module,
    [property: JsonPropertyName("project")] string? Project,
    [property: JsonPropertyName("projectId")] string? ProjectId,
    [property: JsonPropertyName("round")] int? Round,
    [property: JsonPropertyName("syncedBuffer")] bool SyncedBuffer
);

/// <summary>
/// A UserForm's design: the form's own look, then every control with its identity, geometry
/// and the first ring of appearance. A property a control does not carry is null rather than
/// guessed, which is the difference between an honest canvas and an approximation that lies.
/// </summary>
public sealed record DebugDesignerReply(
    [property: JsonPropertyName("module")] string Module,
    [property: JsonPropertyName("project")] string? Project,
    [property: JsonPropertyName("form")] DebugDesignerForm Form,
    [property: JsonPropertyName("controls")] DebugDesignerControl[] Controls
);

public sealed record DebugDesignerForm(
    [property: JsonPropertyName("caption")] string? Caption,
    [property: JsonPropertyName("width")] double? Width,
    [property: JsonPropertyName("height")] double? Height,
    [property: JsonPropertyName("insideWidth")] double? InsideWidth,
    [property: JsonPropertyName("insideHeight")] double? InsideHeight,
    [property: JsonPropertyName("backColor")] int? BackColor,
    [property: JsonPropertyName("foreColor")] int? ForeColor,
    [property: JsonPropertyName("zoom")] int? Zoom,
    [property: JsonPropertyName("picture")] DebugDesignerPicture? Picture
);

public sealed record DebugDesignerControl(
    [property: JsonPropertyName("name")] string Name,
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("parent")] string? Parent,
    [property: JsonPropertyName("left")] double? Left,
    [property: JsonPropertyName("top")] double? Top,
    [property: JsonPropertyName("width")] double? Width,
    [property: JsonPropertyName("height")] double? Height,
    [property: JsonPropertyName("tabIndex")] int? TabIndex,
    /// <summary>Whether Tab STOPS here, which is a different question from whether the control
    /// holds a place in the order. A Label is in the sequence with this false - Tab walks past it
    /// and its accelerator moves focus to the control after it - and an Image, which has no
    /// TabStop at all, answers null beside a null TabIndex.</summary>
    [property: JsonPropertyName("tabStop")] bool? TabStop,
    [property: JsonPropertyName("visible")] bool? Visible,
    [property: JsonPropertyName("enabled")] bool? Enabled,
    [property: JsonPropertyName("caption")] string? Caption,
    [property: JsonPropertyName("foreColor")] int? ForeColor,
    [property: JsonPropertyName("backColor")] int? BackColor,
    [property: JsonPropertyName("borderStyle")] int? BorderStyle,
    [property: JsonPropertyName("specialEffect")] int? SpecialEffect,
    [property: JsonPropertyName("groupName")] string? GroupName,
    [property: JsonPropertyName("font")] DebugDesignerFont? Font,
    /// <summary>What the control's Picture HOLDS, and how it is placed. The pixels are not
    /// here on purpose - a bitmap in base64 is megabytes and this route is read in loops - so
    /// it answers the kind, the size in pixels, and the placement properties.</summary>
    [property: JsonPropertyName("picture")] DebugDesignerPicture? Picture
);

/// <summary>
/// A picture as the api describes one: what it is, how big, and where it sits. Enough to assert
/// that a picture arrived, that it is the one that was written, and that it was placed - without
/// the bytes, which belong in a photograph of the running form rather than in a JSON reply.
/// </summary>
public sealed record DebugDesignerPicture(
    [property: JsonPropertyName("kind")] string Kind,
    [property: JsonPropertyName("width")] int? Width,
    [property: JsonPropertyName("height")] int? Height,
    [property: JsonPropertyName("sizeMode")] int? SizeMode,
    [property: JsonPropertyName("alignment")] int? Alignment,
    [property: JsonPropertyName("tiling")] bool? Tiling,
    [property: JsonPropertyName("position")] int? Position
);

public sealed record DebugDesignerFont(
    [property: JsonPropertyName("name")] string? Name,
    [property: JsonPropertyName("size")] double? Size,
    [property: JsonPropertyName("bold")] bool? Bold,
    [property: JsonPropertyName("italic")] bool? Italic
);

/// <summary>What a designer edit came to, with the name the designer actually assigned.</summary>
public sealed record DebugDesignerEditReply(
    [property: JsonPropertyName("ok")] bool Ok,
    [property: JsonPropertyName("action")] string Action,
    [property: JsonPropertyName("name")] string? Name,
    [property: JsonPropertyName("type")] string? Type,
    [property: JsonPropertyName("detail")] string? Detail
);

/// <summary>
/// The SAVED baseline for one form: which properties the workbook's own storage records as not
/// the file format default, per control. `saved` false means there is nothing on disk to read -
/// a workbook never saved, or a form added since the last save - and the walk falls back to
/// comparing against a bare coclass.
///
/// It exists so the two implementations of the same read can be pointed at one workbook and
/// diffed: this one, and tools\harness\saved-design.mjs.
/// </summary>
public sealed record DebugDesignerBaselineReply(
    [property: JsonPropertyName("module")] string Module,
    [property: JsonPropertyName("project")] string? Project,
    /// <summary>The host document's path on disk: a file, whatever host holds the project.</summary>
    [property: JsonPropertyName("file")] string? File,
    [property: JsonPropertyName("saved")] bool Saved,
    [property: JsonPropertyName("controls")] DebugDesignerBaselineRow[] Controls
);

/// <summary>One control's path under the form, and what its masks name.</summary>
public sealed record DebugDesignerBaselineRow(
    [property: JsonPropertyName("path")] string Path,
    [property: JsonPropertyName("changed")] string[] Changed
);

/// <summary>The form as markup: the same walk the JSON read makes, projected through Core's printer.</summary>
public sealed record DebugDesignerMarkupReply(
    [property: JsonPropertyName("module")] string Module,
    [property: JsonPropertyName("project")] string? Project,
    [property: JsonPropertyName("markup")] string Markup
);

/// <summary>
/// What a markup apply came to. `ok` false means it stopped partway: what is listed landed
/// before the refusal, `detail` says where it stopped, and `notes` carries the rows the diff
/// deliberately would not touch (pages, unknown kinds without a ProgId).
/// </summary>
public sealed record DebugDesignerApplyReply(
    [property: JsonPropertyName("ok")] bool Ok,
    [property: JsonPropertyName("added")] string[] Added,
    [property: JsonPropertyName("removed")] string[] Removed,
    [property: JsonPropertyName("set")] int Set,
    [property: JsonPropertyName("detail")] string? Detail,
    [property: JsonPropertyName("notes")] string[] Notes
);

/// <summary>The counters behind the regression classes this product has lived through.</summary>
public sealed record DebugStatsReply(
    [property: JsonPropertyName("uptimeSeconds")] long UptimeSeconds,
    [property: JsonPropertyName("managedMemoryBytes")] long ManagedMemoryBytes,
    [property: JsonPropertyName("workingSetBytes")] long WorkingSetBytes,
    [property: JsonPropertyName("handleCount")] int HandleCount,
    [property: JsonPropertyName("gcCounts")] int[] GcCounts,
    [property: JsonPropertyName("placementFullPasses")] long PlacementFullPasses,
    [property: JsonPropertyName("placementFastPasses")] long PlacementFastPasses,
    [property: JsonPropertyName("placementFastTotalMs")] long PlacementFastTotalMs,
    [property: JsonPropertyName("placementFastMaxMs")] long PlacementFastMaxMs,
    [property: JsonPropertyName("windowEvents")] long WindowEvents,
    [property: JsonPropertyName("refreshPasses")] long RefreshPasses,
    [property: JsonPropertyName("refreshTotalMs")] long RefreshTotalMs,
    [property: JsonPropertyName("refreshMaxMs")] long RefreshMaxMs,
    [property: JsonPropertyName("overlayMs")] long OverlayMs,
    [property: JsonPropertyName("browserMs")] long BrowserMs,
    [property: JsonPropertyName("browserCalls")] long BrowserCalls,
    [property: JsonPropertyName("placementLastMs")] long PlacementLastMs,
    [property: JsonPropertyName("placementMaxMs")] long PlacementMaxMs,
    [property: JsonPropertyName("marshalCount")] long MarshalCount,
    [property: JsonPropertyName("marshalLastMs")] long MarshalLastMs,
    [property: JsonPropertyName("marshalMaxMs")] long MarshalMaxMs,
    [property: JsonPropertyName("logLines")] long LogLines,
    [property: JsonPropertyName("pollIntervalMs")] long PollIntervalMs,
    [property: JsonPropertyName("messagesToPage")] long MessagesToPage,
    [property: JsonPropertyName("messagesToHost")] long MessagesToHost,
    [property: JsonPropertyName("heartbeatAgeMs")] long HeartbeatAgeMs,
    [property: JsonPropertyName("dialogsStanding")] int DialogsStanding,
    /// <summary>
    /// Wrappers built over the editor's objects, given back, and still held.
    ///
    /// COUNTED BECAUSE THE ALTERNATIVE IS A CRASH REPORT. A wrapper holds its own reference on an
    /// apartment-threaded object; one that is never disposed is given back by the FINALIZER
    /// THREAD instead, where releasing it is an access violation the runtime cannot throw and so
    /// ends the host process. The damage also surfaces late and elsewhere: on 2026-08-07 one leak
    /// was reported once against this library, once against VBE7.DLL, and twice as heap
    /// corruption inside ntdll. `live` should return to its resting level after an operation; one
    /// that only climbs is that crash, seen early enough to fix.
    /// </summary>
    [property: JsonPropertyName("comWrappersTaken")] long ComWrappersTaken,
    [property: JsonPropertyName("comWrappersGivenBack")] long ComWrappersGivenBack,
    [property: JsonPropertyName("comWrappersDisposed")] long ComWrappersDisposed,
    [property: JsonPropertyName("comWrappersLive")] long ComWrappersLive,
    /// <summary>
    /// The marshal lane's own eyes. The lane is a single file of work items crossing to the
    /// host thread, and one item that will not finish starves every request behind it while
    /// the heartbeat ticks on - a door dark for four minutes read as "VBA is running your
    /// code" when the holder was a reload's teardown (#12, chaos seed 2009959200). `laneHolder`
    /// is the route whose work is ON the host thread right now, null when the lane is free;
    /// `laneHeldMs` is how long it has held. Served without the host thread, which is the
    /// point: this is readable precisely when the lane is not.
    /// </summary>
    [property: JsonPropertyName("laneHolder")] string? LaneHolder,
    [property: JsonPropertyName("laneHeldMs")] long LaneHeldMs,
    /// <summary>
    /// The marshal QUEUE, the layer under the lane holder. `marshalQueueDepth` is how many
    /// actions are waiting to reach the host thread; `marshalLastDrainMs` how long since the
    /// drain last ran; `marshalLastEnqueueMs` how long since one was queued. laneHolder says
    /// what is EXECUTING; this says what is WAITING and whether the drain is running at all -
    /// depth high with a stale drain age is the WndProc not dispatching the drain, which is
    /// the shape #12's freeze wore while the debug poll's own timer kept firing. -1 ages mean
    /// the counter has not fired yet.
    /// </summary>
    [property: JsonPropertyName("marshalQueueDepth")] int MarshalQueueDepth,
    [property: JsonPropertyName("marshalLastDrainMs")] long MarshalLastDrainMs,
    [property: JsonPropertyName("marshalLastEnqueueMs")] long MarshalLastEnqueueMs,
    /// <summary>
    /// The .NET thread pool, which is what actually runs this door: the listener hands every
    /// connection to `Task.Run`, and a request that is waiting on the host thread OCCUPIES its
    /// pool thread for the whole three-second budget. Enough of those at once and the pool has
    /// no thread left to start the next `Serve` - so a request arrives at the socket and is
    /// never processed at all, which looks from outside exactly like a door that has gone dark
    /// while the machinery it would have used sits idle. That is the shape #12's freeze wore
    /// (marshal queue empty, requests not arriving), and these three are how it is told apart
    /// from a genuinely stuck host thread. `poolBusyWorkers` is threads in use, `poolPending`
    /// work items queued and not yet started, `poolThreads` the pool's current size.
    /// </summary>
    [property: JsonPropertyName("poolBusyWorkers")] int PoolBusyWorkers,
    [property: JsonPropertyName("poolPending")] long PoolPending,
    [property: JsonPropertyName("poolThreads")] int PoolThreads
);

/// <summary>The `agent` front door: identity, orientation, and the trail onward.</summary>
public sealed record DebugAgentReply(
    [property: JsonPropertyName("product")] string Product,
    [property: JsonPropertyName("what")] string What,
    [property: JsonPropertyName("host")] string Host,
    [property: JsonPropertyName("pid")] int Pid,
    [property: JsonPropertyName("shimBuiltUtc")] string ShimBuiltUtc,
    [property: JsonPropertyName("engineUp")] bool EngineUp,
    [property: JsonPropertyName("baseUrl")] string BaseUrl,
    [property: JsonPropertyName("howToCall")] string HowToCall,
    [property: JsonPropertyName("insideDoor")] string InsideDoor,
    [property: JsonPropertyName("startHere")] string[] StartHere,
    [property: JsonPropertyName("next")] Dictionary<string, string> Next
);

/// <summary>One route as `agent/routes` and `agent/route` teach it.</summary>
public sealed record DebugAgentRouteRow(
    [property: JsonPropertyName("name")] string Name,
    [property: JsonPropertyName("method")] string Method,
    [property: JsonPropertyName("args")] string Args,
    [property: JsonPropertyName("what")] string What,
    [property: JsonPropertyName("example")] string Example,
    [property: JsonPropertyName("bareGetIsSafe")] bool BareGetIsSafe,
    [property: JsonPropertyName("insideDoor")] string InsideDoor,
    [property: JsonPropertyName("note")] string? Note
);

public sealed record DebugAgentRoutesReply(
    [property: JsonPropertyName("count")] int Count,
    [property: JsonPropertyName("methodNote")] string MethodNote,
    [property: JsonPropertyName("insideDoorNote")] string InsideDoorNote,
    [property: JsonPropertyName("routes")] DebugAgentRouteRow[] Routes,
    [property: JsonPropertyName("next")] Dictionary<string, string> Next
);

/// <summary>One recipe: a goal and the ordered request lines that reach it.</summary>
public sealed record DebugAgentExample(
    [property: JsonPropertyName("goal")] string Goal,
    [property: JsonPropertyName("steps")] string[] Steps,
    [property: JsonPropertyName("note")] string? Note
);

public sealed record DebugAgentExamplesReply(
    [property: JsonPropertyName("examples")] DebugAgentExample[] Examples,
    [property: JsonPropertyName("next")] Dictionary<string, string> Next
);

[JsonSourceGenerationOptions(PropertyNamingPolicy = JsonKnownNamingPolicy.CamelCase)]
[JsonSerializable(typeof(DebugStateReply))]
[JsonSerializable(typeof(DebugVisibilityReply))]
[JsonSerializable(typeof(DebugWindowRow))]
[JsonSerializable(typeof(DebugWindowsReply))]
[JsonSerializable(typeof(DebugUserFormsReply))]
[JsonSerializable(typeof(DebugSessionsReply))]
[JsonSerializable(typeof(DebugTestsReply))]
[JsonSerializable(typeof(DebugMenusReply))]
[JsonSerializable(typeof(DebugAnalysisRuleRow))]
[JsonSerializable(typeof(DebugAnalysisReply))]
[JsonSerializable(typeof(DebugBarsReply))]
[JsonSerializable(typeof(DebugCommandReply))]
[JsonSerializable(typeof(DebugFileReply))]
[JsonSerializable(typeof(DebugCloseReply))]
[JsonSerializable(typeof(DebugUndoRenameReply))]
[JsonSerializable(typeof(DebugLogReply))]
[JsonSerializable(typeof(DebugMessageRow))]
[JsonSerializable(typeof(DebugMessagesReply))]
[JsonSerializable(typeof(DebugDefaultsReply))]
[JsonSerializable(typeof(DebugLocalsReply))]
[JsonSerializable(typeof(DebugWatchesReply))]
[JsonSerializable(typeof(DebugFindingRow))]
[JsonSerializable(typeof(DebugProblemsReply))]
[JsonSerializable(typeof(DebugDrainReply))]
[JsonSerializable(typeof(DebugModuleReply))]
[JsonSerializable(typeof(DebugModuleWriteReply))]
[JsonSerializable(typeof(DebugDesignerReply))]
[JsonSerializable(typeof(DebugDesignerForm))]
[JsonSerializable(typeof(DebugDesignerControl))]
[JsonSerializable(typeof(DebugDesignerControl[]))]
[JsonSerializable(typeof(DebugDesignerFont))]
[JsonSerializable(typeof(DebugDesignerEditReply))]
[JsonSerializable(typeof(DebugDesignerBaselineReply))]
[JsonSerializable(typeof(DebugDesignerBaselineRow))]
[JsonSerializable(typeof(DebugDesignerBaselineRow[]))]
[JsonSerializable(typeof(DebugDesignerMarkupReply))]
[JsonSerializable(typeof(DebugDesignerApplyReply))]
[JsonSerializable(typeof(DebugStatsReply))]
[JsonSerializable(typeof(DebugErrorReply))]
[JsonSerializable(typeof(DebugBlockedReply))]
[JsonSerializable(typeof(DebugDialogRow))]
[JsonSerializable(typeof(DebugDialogsReply))]
[JsonSerializable(typeof(DebugGuardReply))]
[JsonSerializable(typeof(DebugComponentReply))]
[JsonSerializable(typeof(DebugImmediateReply))]
[JsonSerializable(typeof(DebugProjectsReply))]
[JsonSerializable(typeof(DebugProjectRow))]
[JsonSerializable(typeof(DebugProjectReply))]
[JsonSerializable(typeof(DebugReferenceAddedReply))]
[JsonSerializable(typeof(DebugSettingsReply))]
[JsonSerializable(typeof(Xlide.Vbe.Shim.Updates.UpdateStateReply))]
[JsonSerializable(typeof(DebugEngineSourceReply))]
[JsonSerializable(typeof(DebugNativeReply))]
[JsonSerializable(typeof(DebugNativePaneRow))]
[JsonSerializable(typeof(DebugNativePaneRow[]))]
[JsonSerializable(typeof(DebugBreakpointsReply))]
[JsonSerializable(typeof(DebugMarkReply))]
[JsonSerializable(typeof(DebugOutlineReply))]
[JsonSerializable(typeof(DebugAttributesReply))]
[JsonSerializable(typeof(DebugAttributesAppliedReply))]
[JsonSerializable(typeof(DebugCompileReply))]
[JsonSerializable(typeof(DebugDocumentsReply))]
[JsonSerializable(typeof(DebugEvalReply))]
[JsonSerializable(typeof(DebugAwaitReply))]
[JsonSerializable(typeof(DebugReloadReply))]
[JsonSerializable(typeof(DebugElementRow))]
[JsonSerializable(typeof(DebugBenchReply))]
[JsonSerializable(typeof(DebugDoctorReply))]
[JsonSerializable(typeof(DebugPerfReply))]
[JsonSerializable(typeof(EngineMethodCost))]
[JsonSerializable(typeof(EngineMethodCost[]))]
[JsonSerializable(typeof(EngineSlowCall))]
[JsonSerializable(typeof(EngineSlowCall[]))]
[JsonSerializable(typeof(DebugJournalReply))]
[JsonSerializable(typeof(DebugAssertReply))]
[JsonSerializable(typeof(DebugHistoryReply))]
[JsonSerializable(typeof(DebugRouteCost))]
[JsonSerializable(typeof(DebugRouteCost[]))]
[JsonSerializable(typeof(DebugAgentReply))]
[JsonSerializable(typeof(DebugAgentRouteRow))]
[JsonSerializable(typeof(DebugAgentRoutesReply))]
[JsonSerializable(typeof(DebugAgentExample))]
[JsonSerializable(typeof(DebugAgentExamplesReply))]
[JsonSerializable(typeof(Dictionary<string, string>))]
internal sealed partial class DebugJsonContext : JsonSerializerContext;
