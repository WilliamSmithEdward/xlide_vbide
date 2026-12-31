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
internal sealed partial class ApiServer : IDisposable
{
    /// <summary>One parsed request: the route, its query arguments, and its body when it sent one.</summary>
    public sealed record ApiRequest(
        string Route,
        IReadOnlyDictionary<string, string> Query,
        string Body,
        string Method = "GET"
    );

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
                body = _answer(new ApiRequest(route, query, requestBody, method));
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
