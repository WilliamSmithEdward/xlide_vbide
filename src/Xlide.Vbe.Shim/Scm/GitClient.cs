using System.ComponentModel;
using System.Diagnostics;
using System.Text;
using Xlide.Vbe.Core;
using Xlide.Vbe.Core.Scm;
using Xlide.Vbe.Shim.Diagnostics;

namespace Xlide.Vbe.Shim.Scm;

/// <summary>What one git invocation answered.</summary>
/// <param name="StdOutBytes">
/// Standard output as bytes, for `cat-file --batch`, whose sizes count bytes and cannot be walked
/// through a decoded string.
/// </param>
/// <param name="TimedOut">The deadline passed and the process was killed with its tree.</param>
internal sealed record GitResult(
    int ExitCode,
    string StdOut,
    string StdErr,
    byte[] StdOutBytes,
    long ElapsedMs,
    bool TimedOut
)
{
    public bool Ok => ExitCode == 0 && !TimedOut;

    /// <summary>
    /// What git said, for a reply: stderr when it wrote any, else stdout, trimmed. Git puts its
    /// refusals on stderr and its progress there too, so a failure's words are nearly always the
    /// stderr text.
    /// </summary>
    public string Words =>
        TimedOut
            ? "git did not finish in time and was stopped"
            : StdErr.Trim().Length > 0 ? StdErr.Trim() : StdOut.Trim();
}

/// <summary>
/// The one way git.exe is run. Hidden window, both streams drained, UTF-8, no terminal prompt, a
/// deadline per call, and the process tree killed when it passes: a credential prompt in a hidden
/// console would otherwise wait forever for a keyboard nobody can reach. Never on the host thread
/// - the callers run it from the pool - and never throws for a non-zero exit, only when git cannot
/// be started at all.
/// </summary>
internal sealed class GitClient
{
    private static readonly UTF8Encoding Utf8NoBom = new(encoderShouldEmitUTF8Identifier: false);

    private GitClient(string executablePath, string version, IReadOnlyList<string> pathPrefix)
    {
        ExecutablePath = executablePath;
        Version = version;
        PathPrefix = pathPrefix;
    }

    public string ExecutablePath { get; }

    /// <summary>What `git --version` printed, e.g. "git version 2.55.0.windows.5".</summary>
    public string Version { get; }

    /// <summary>
    /// The folders put at the head of PATH for every call: what Git for Windows' launcher would
    /// have done before starting the binary this client starts directly. Empty when the git
    /// found is not that launcher.
    /// </summary>
    public IReadOnlyList<string> PathPrefix { get; }

    /// <summary>
    /// Finds git.exe once per session: every PATH entry, then Git for Windows' three standard
    /// places. Null when none holds one, which the pane reports as noGit; nothing else in the
    /// product changes.
    /// </summary>
    public static GitClient? Locate()
    {
        // Inside a 32-bit Office both special folders below name "Program Files (x86)", and the
        // 64-bit Git for Windows almost everyone installs is under the other one. ProgramW6432
        // names that folder to a process of either width; it is absent only on 32-bit Windows.
        var programFiles = Environment.GetEnvironmentVariable("ProgramW6432") is { Length: > 0 } native
            ? native
            : Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles);

        var candidates = GitLocator.Candidates(
            Environment.GetEnvironmentVariable("PATH"),
            programFiles,
            Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86),
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData)
        );

        var existing = candidates
            .Where(File.Exists)
            .ToList();

        if (existing.Count == 0)
        {
            Log.Info($"scm: git was not found ({candidates.Count} places looked)");
            return null;
        }

        // THE BINARY, NOT THE LAUNCHER. Git for Windows' cmd\git.exe starts a process that
        // starts git, and this product runs git ten times per status: the launcher's process was
        // 7 of every 18 milliseconds (measured 2026-09-09). The real binary is started with the
        // PATH the launcher would have given it, so ssh and the credential manager are found
        // exactly as before.
        foreach (var found in existing)
        {
            var real = GitLocator.RealBinary(found, File.Exists);
            var exe = real ?? found;
            var prefix = real is null ? [] : GitLocator.WrapperPath(real);

            var probe = new GitClient(exe, string.Empty, prefix);

            try
            {
                var version = probe
                    .RunAsync(Path.GetTempPath(), ["--version"], TimeSpan.FromSeconds(20))
                    .GetAwaiter()
                    .GetResult();

                if (!version.Ok)
                {
                    var why = version.TimedOut ? "timed out" : $"exit {version.ExitCode}";
                    Log.Warn($"scm: git at {exe} failed --version ({why}); trying next candidate");
                    continue;
                }

                var words = version.StdOut.Trim();
                Log.Info(
                    $"scm: git at {exe} ({(words.Length > 0 ? words : "version unknown")})"
                        + (real is null ? string.Empty : $", started directly rather than through {found}")
                );
                return new GitClient(exe, words.Length > 0 ? words : "git", prefix);
            }

            catch (Exception ex)
            {
                Log.Warn($"scm: git at {exe} would not run ({ex.Message.Trim()})");
            }
        }

        return null;
    }

    /// <summary>
    /// Runs git with <see cref="GitArguments.Prefix"/> first, then <paramref name="args"/>, in
    /// <paramref name="workingDirectory"/>. Standard input, when given, is written whole and
    /// closed before the output is read, which is what `cat-file --batch` needs.
    /// </summary>
    /// <exception cref="Win32Exception">git.exe could not be started.</exception>
    /// <exception cref="InvalidOperationException">Process.Start answered nothing.</exception>
    public async Task<GitResult> RunAsync(
        string workingDirectory,
        IReadOnlyList<string> args,
        TimeSpan deadline,
        byte[]? standardInput = null
    )
    {
        ArgumentNullException.ThrowIfNull(args);

        var startInfo = new ProcessStartInfo(ExecutablePath)
        {
            UseShellExecute = false,
            CreateNoWindow = true,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            RedirectStandardInput = standardInput is not null,
            WorkingDirectory = workingDirectory,
            StandardErrorEncoding = Utf8NoBom
        };

        foreach (var prefix in GitArguments.Prefix)
        {
            startInfo.ArgumentList.Add(prefix);
        }

        // Prevent detached background auto-gc or fsmonitor children from keeping redirected pipes open.
        startInfo.ArgumentList.Add("-c");
        startInfo.ArgumentList.Add("gc.auto=0");
        startInfo.ArgumentList.Add("-c");
        startInfo.ArgumentList.Add("core.fsmonitor=false");

        foreach (var arg in args)
        {
            startInfo.ArgumentList.Add(arg);
        }

        // No terminal to answer a prompt in: a missing credential fails in words instead of
        // hanging. The language is pinned so the words a reply carries are the ones the docs and
        // the harness match.
        startInfo.Environment["GIT_TERMINAL_PROMPT"] = "0";
        startInfo.Environment["LC_ALL"] = "C";

        if (PathPrefix.Count > 0)
        {
            // What the launcher does before starting this binary: its bin folders first on PATH,
            // for ssh and the other tools git may start, and the MSYS system name those read.
            startInfo.Environment["PATH"] = string.Join(
                Path.PathSeparator,
                [
                    .. PathPrefix,
                    Environment.GetEnvironmentVariable("PATH") ?? string.Empty
                ]
            );
            startInfo.Environment["MSYSTEM"] = MsysSystemFor(ExecutablePath);
        }

        var began = Stopwatch.GetTimestamp();
        using var process = Process.Start(startInfo)
            ?? throw new InvalidOperationException($"{ProductIdentity.GitFileName} did not start");

        // Drain stdout and stderr BEFORE writing stdin so a child that fills either output pipe
        // while reading stdin cannot deadlock against WriteAsync. Bound drain after exit/kill with
        // Task.WhenAny because Windows anonymous pipes created by Process.Start are synchronous
        // (non-overlapped), so ReadAsync/CopyToAsync ignore CancellationToken once blocked.
        using var drainCts = new CancellationTokenSource();
        var stdoutGate = new object();
        var stdoutBuffer = new MemoryStream();
        var stderrGate = new object();
        var stderrBuffer = new StringBuilder();
        var stdoutTask = ReadAllAsync(process.StandardOutput.BaseStream, stdoutBuffer, stdoutGate, drainCts.Token);
        var stderrTask = ReadTextAsync(process.StandardError, stderrBuffer, stderrGate, drainCts.Token);

        var timedOut = false;

        using (var timeout = new CancellationTokenSource(deadline))
        {
            try
            {
                if (standardInput is not null)
                {
                    var stdinTask = Task.Run(
                        () =>
                        {
                            try
                            {
                                process.StandardInput.BaseStream.Write(standardInput);
                            }

                            catch (IOException)
                            {
                                // Git exited before reading its input; its exit code and stderr say why.
                            }

                            catch (ObjectDisposedException)
                            {
                                // Process exited or was killed while writing stdin.
                            }

                            finally
                            {
                                try
                                {
                                    process.StandardInput.Close();
                                }

                                catch (IOException) { }

                                catch (ObjectDisposedException) { }
                            }
                        }
                    );
                    await stdinTask
                        .WaitAsync(timeout.Token)
                        .ConfigureAwait(false);
                }

                await process
                    .WaitForExitAsync(timeout.Token)
                    .ConfigureAwait(false);
            }

            catch (OperationCanceledException)
            {
                timedOut = true;

                try
                {
                    process.Kill(entireProcessTree: true);
                }

                catch (Exception ex) when (ex is InvalidOperationException or Win32Exception)
                {
                    // Already gone between the deadline and the kill.
                }

                using var killWait = new CancellationTokenSource(TimeSpan.FromSeconds(2));

                try
                {
                    await process
                        .WaitForExitAsync(killWait.Token)
                        .ConfigureAwait(false);
                }

                catch (OperationCanceledException)
                {
                    // The process did not finish exiting within the post-kill grace window.
                }
            }
        }

        drainCts.CancelAfter(TimeSpan.FromSeconds(2));
        var bothDrained = Task.WhenAll(stdoutTask, stderrTask);

        try
        {
            await bothDrained
                .WaitAsync(TimeSpan.FromSeconds(2))
                .ConfigureAwait(false);
        }

        catch (TimeoutException)
        {
            // A detached child inherited the synchronous pipe handle; keep what arrived so far.
        }

        byte[] stdoutBytes;

        lock (stdoutGate)
        {
            stdoutBytes = stdoutBuffer.ToArray();
        }

        string stderr;

        lock (stderrGate)
        {
            stderr = stderrBuffer.ToString();
        }

        var elapsed = (long)Stopwatch.GetElapsedTime(began).TotalMilliseconds;
        var exitCode = timedOut || !process.HasExited ? -1 : process.ExitCode;

        // Decoded once here for every caller that reads text, BOM tolerated.
        var stdout = Utf8NoBom.GetString(stdoutBytes);

        if (stdout.Length > 0 && stdout[0] == (char)0xFEFF)
        {
            stdout = stdout[1..];
        }

        Log.Info(
            $"scm: git {Spelled(args)} -> exit {exitCode}{(timedOut ? " (killed at the deadline)" : string.Empty)} in {elapsed}ms"
        );

        if (Log.VerboseEnabled && stderr.Trim().Length > 0)
        {
            Log.Verbose($"scm: git stderr: {stderr.Trim()}");
        }

        return new GitResult(exitCode, stdout, stderr, stdoutBytes, elapsed, timedOut);
    }

    private static async Task ReadAllAsync(
        Stream stream,
        MemoryStream target,
        object gate,
        CancellationToken cancellationToken
    )
    {
        var buffer = new byte[8192];

        try
        {
            while (true)
            {
                var read = await stream
                    .ReadAsync(buffer, cancellationToken)
                    .ConfigureAwait(false);

                if (read == 0)
                {
                    break;
                }

                lock (gate)
                {
                    target.Write(buffer, 0, read);
                }
            }
        }

        catch (Exception ex) when (ex is OperationCanceledException or ObjectDisposedException or IOException)
        {
            // Keep bytes already received if a detached child held the pipe open past grace.
        }
    }

    private static async Task ReadTextAsync(
        StreamReader reader,
        StringBuilder target,
        object gate,
        CancellationToken cancellationToken
    )
    {
        var buffer = new char[4096];

        try
        {
            while (true)
            {
                var read = await reader
                    .ReadAsync(buffer.AsMemory(), cancellationToken)
                    .ConfigureAwait(false);

                if (read == 0)
                {
                    break;
                }

                lock (gate)
                {
                    target.Append(buffer, 0, read);
                }
            }
        }

        catch (Exception ex) when (ex is OperationCanceledException or ObjectDisposedException or IOException)
        {
            // Keep stderr already received if a detached child held the pipe open past grace.
        }
    }

    /// <summary>The arguments as a shell would read them, for the log.</summary>
    private static string Spelled(IReadOnlyList<string> args) =>
        string.Join(
            ' ',
            args.Select(
                arg => arg.Length == 0 || arg.Any(char.IsWhiteSpace)
                    ? $"\"{arg.Replace("\"", "\\\"", StringComparison.Ordinal)}\""
                    : arg
            )
        );

    private static string MsysSystemFor(string executablePath)
    {
        foreach (var segment in executablePath.Split(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar))
        {
            if (string.Equals(segment, "ucrt64", StringComparison.OrdinalIgnoreCase)) return "UCRT64";

            if (string.Equals(segment, "clangarm64", StringComparison.OrdinalIgnoreCase)) return "CLANGARM64";

            if (string.Equals(segment, "mingw32", StringComparison.OrdinalIgnoreCase)) return "MINGW32";

            if (string.Equals(segment, "mingw64", StringComparison.OrdinalIgnoreCase)) return "MINGW64";
        }

        return "MINGW64";
    }
}
