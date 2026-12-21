using System.Diagnostics;
using System.Globalization;
using System.IO.Pipes;
using Xlide.Vbe.Core.Standalone;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Interop;
using Xlide.Vbe.Shim.Standalone;

namespace Xlide.App;

/// <summary>One Office process whose add-in is listening for this window.</summary>
internal sealed record OfficeSession(int ProcessId, string PipeName, string Application, DateTime Started);

/// <summary>
/// Finds the Office sessions xlide can attach to, and connects to one.
///
/// A session is a pipe named <c>xlide-page-&lt;pid&gt;</c>. A pipe's name is no proof of who made
/// it, so before anything is sent the server end is checked as the add-in checks this end: the
/// process the kernel says is serving the pipe must be the one the name says, and it must be an
/// Office application. A process that made a pipe with a matching name to catch what xlide sends
/// fails that check and is never written to.
/// </summary>
internal static class OfficeSessions
{
    private static readonly Dictionary<string, string> Applications = new(StringComparer.OrdinalIgnoreCase)
    {
        ["EXCEL.EXE"] = "Excel",
        ["WINWORD.EXE"] = "Word",
        ["POWERPNT.EXE"] = "PowerPoint",
        ["MSACCESS.EXE"] = "Access",
        ["OUTLOOK.EXE"] = "Outlook",
    };

    /// <summary>Every listening session, newest first.</summary>
    public static List<OfficeSession> Find()
    {
        var found = new List<OfficeSession>();
        string[] pipes;
        try
        {
            pipes = Directory.GetFiles(@"\\.\pipe\");
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            Log.Warn($"xlide.exe: could not list pipes ({ex.Message})");
            return found;
        }

        foreach (var path in pipes)
        {
            var name = Path.GetFileName(path);
            if (!PageFrames.TryParsePipeName(name, out var pid))
            {
                continue;
            }

            if (ApplicationOf((uint)pid) is not { } application)
            {
                continue;
            }

            var started = DateTime.MinValue;
            try
            {
                using var process = Process.GetProcessById(pid);
                started = process.StartTime;
            }
            catch (Exception ex) when (ex is ArgumentException or InvalidOperationException or System.ComponentModel.Win32Exception)
            {
                continue;
            }

            found.Add(new OfficeSession(pid, name, application, started));
        }

        found.Sort((a, b) => b.Started.CompareTo(a.Started));
        return found;
    }

    /// <summary>The Office application a process is, or null when it is not one.</summary>
    private static string? ApplicationOf(uint processId) =>
        Win32.ProcessImagePath(processId) is { } path && Applications.TryGetValue(Path.GetFileName(path), out var application)
            ? application
            : null;

    /// <summary>Picks the session to show: the one named with --pid, or else the newest.</summary>
    public static OfficeSession? Pick(IReadOnlyList<OfficeSession> sessions, string[] args)
    {
        for (var i = 0; i < args.Length - 1; i++)
        {
            if (args[i] is "--pid" or "/pid"
                && int.TryParse(args[i + 1], NumberStyles.None, CultureInfo.InvariantCulture, out var wanted))
            {
                return sessions.FirstOrDefault(s => s.ProcessId == wanted);
            }
        }

        return sessions.Count > 0 ? sessions[0] : null;
    }

    /// <summary>
    /// Connects and proves the far end. Null with <paramref name="refusal"/> set when the session
    /// is taken by another window, gone, or not what its name says.
    /// </summary>
    public static NamedPipeClientStream? Connect(OfficeSession session, out string? refusal)
    {
        refusal = null;
        var pipe = new NamedPipeClientStream(
            ".",
            session.PipeName,
            PipeDirection.InOut,
            // CurrentUserOnly: the pipe must belong to this user, or the connection is refused.
            PipeOptions.Asynchronous | PipeOptions.CurrentUserOnly);

        try
        {
            pipe.Connect(3000);
        }
        catch (TimeoutException)
        {
            pipe.Dispose();
            refusal = $"xlide is already open for this {session.Application} session in another window.";
            return null;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            pipe.Dispose();
            refusal = $"Could not reach {session.Application}: {ex.Message}";
            return null;
        }

        if (!Win32.GetNamedPipeServerProcessId(pipe.SafePipeHandle.DangerousGetHandle(), out var server)
            || server != (uint)session.ProcessId
            || ApplicationOf(server) is null)
        {
            Log.Warn($"xlide.exe: {session.PipeName} is served by process {server}, not Office process {session.ProcessId}; not using it");
            pipe.Dispose();
            refusal = "The session that answered is not the Office application it claimed to be, so xlide did not connect to it.";
            return null;
        }

        return pipe;
    }
}
