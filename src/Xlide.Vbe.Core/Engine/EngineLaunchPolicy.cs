using System.ComponentModel;
using System.Globalization;
using System.Text;

namespace Xlide.Vbe.Core.Engine;

/// <summary>Structured category explaining why the background analysis engine failed to start (#576).</summary>
public enum EngineStartFailureKind
{
    MissingExecutable,
    BlockedBySecurity,
    LaunchFailed,
    ExitedEarly,
    ExitedUnexpectedly,
    PipeTimeout,
    HandshakeFailed,
    UnexpectedError
}

/// <summary>
/// Actionable diagnostic summary of an analysis engine start failure, used for both the shim log
/// and user-visible status details in Problems, References, and Retry Analysis (#576).
/// </summary>
public sealed record EngineStartFailure(
    EngineStartFailureKind Kind,
    string Detail,
    int? ExitCode = null,
    int? Win32ErrorCode = null,
    string? StderrSnippet = null
)
{
    public static EngineStartFailure MissingExecutable(string executablePath) =>
        new(
            EngineStartFailureKind.MissingExecutable,
            $"xlide-engine.exe not found at {EngineLaunchPolicy.NormalizeSingleLine(executablePath, 160)} "
                + "(it may have been removed or quarantined by antivirus)"
        );

    public static EngineStartFailure FromLaunchException(Exception exception, string executablePath)
    {
        ArgumentNullException.ThrowIfNull(exception);

        if (exception is Win32Exception win32)
        {
            var reason = EngineLaunchPolicy.NormalizeSingleLine(win32.Message, 120);

            if (EngineLaunchPolicy.IsSecurityBlockWin32Error(win32.NativeErrorCode))
            {
                return new(
                    EngineStartFailureKind.BlockedBySecurity,
                    $"Windows security or antivirus blocked xlide-engine.exe "
                        + $"(Win32 error {win32.NativeErrorCode.ToString(CultureInfo.InvariantCulture)}: {reason})",
                    Win32ErrorCode: win32.NativeErrorCode
                );
            }

            return new(
                EngineStartFailureKind.LaunchFailed,
                $"could not start xlide-engine.exe "
                    + $"(Win32 error {win32.NativeErrorCode.ToString(CultureInfo.InvariantCulture)}: {reason})",
                Win32ErrorCode: win32.NativeErrorCode
            );
        }

        return new(
            EngineStartFailureKind.LaunchFailed,
            $"could not start {Path.GetFileName(executablePath)} "
                + $"({exception.GetType().Name}: {EngineLaunchPolicy.NormalizeSingleLine(exception.Message, 140)})"
        );
    }

    public static EngineStartFailure ExitedEarly(int? exitCode, string? stderrSnippet = null)
    {
        var codeText = exitCode.HasValue ? exitCode.Value.ToString(CultureInfo.InvariantCulture) : "unknown";
        var normalizedStderr = EngineLaunchPolicy.NormalizeSingleLine(stderrSnippet, 140);
        var detail = normalizedStderr.Length > 0
            ? $"xlide-engine.exe exited before connecting (code {codeText}: {normalizedStderr})"
            : $"xlide-engine.exe exited before connecting (code {codeText})";

        return new(
            EngineStartFailureKind.ExitedEarly,
            detail,
            ExitCode: exitCode,
            StderrSnippet: normalizedStderr.Length > 0 ? normalizedStderr : null
        );
    }

    public static EngineStartFailure ExitedUnexpectedly(int? exitCode, string? stderrSnippet = null)
    {
        var codeText = exitCode.HasValue ? exitCode.Value.ToString(CultureInfo.InvariantCulture) : "unknown";
        var normalizedStderr = EngineLaunchPolicy.NormalizeSingleLine(stderrSnippet, 140);
        var detail = normalizedStderr.Length > 0
            ? $"xlide-engine.exe exited unexpectedly (code {codeText}: {normalizedStderr})"
            : $"xlide-engine.exe exited unexpectedly (code {codeText})";

        return new(
            EngineStartFailureKind.ExitedUnexpectedly,
            detail,
            ExitCode: exitCode,
            StderrSnippet: normalizedStderr.Length > 0 ? normalizedStderr : null
        );
    }

    public static EngineStartFailure PipeTimeout(TimeSpan timeout, string? stderrSnippet = null)
    {
        var seconds = Math.Max(1, (int)Math.Ceiling(timeout.TotalSeconds));
        var normalizedStderr = EngineLaunchPolicy.NormalizeSingleLine(stderrSnippet, 120);
        var detail = normalizedStderr.Length > 0
            ? $"xlide-engine.exe did not connect within {seconds.ToString(CultureInfo.InvariantCulture)}s ({normalizedStderr})"
            : $"xlide-engine.exe did not connect within {seconds.ToString(CultureInfo.InvariantCulture)}s";

        return new(
            EngineStartFailureKind.PipeTimeout,
            detail,
            StderrSnippet: normalizedStderr.Length > 0 ? normalizedStderr : null
        );
    }

    public static EngineStartFailure HandshakeFailed(Exception exception)
    {
        ArgumentNullException.ThrowIfNull(exception);
        return new(
            EngineStartFailureKind.HandshakeFailed,
            $"xlide-engine.exe pipe handshake failed "
                + $"({exception.GetType().Name}: {EngineLaunchPolicy.NormalizeSingleLine(exception.Message, 140)})"
        );
    }

    public static EngineStartFailure FromException(Exception exception)
    {
        ArgumentNullException.ThrowIfNull(exception);
        return new(
            EngineStartFailureKind.UnexpectedError,
            $"{exception.GetType().Name}: {EngineLaunchPolicy.NormalizeSingleLine(exception.Message, 160)}"
        );
    }
}

/// <summary>
/// Pure launch hygiene and error-classification helpers for spawning the embedded Node.js
/// single-executable analysis engine from an Office host process (#576).
/// </summary>
public static class EngineLaunchPolicy
{
    /// <summary>
    /// Inherited Node.js environment variables that can make the embedded single-executable
    /// engine exit immediately or alter its module/flag behavior when set globally or by another tool.
    /// </summary>
    public static IReadOnlyList<string> StrippedEnvironmentVariables { get; } = [
        "NODE_OPTIONS", "NODE_PATH", "NODE_REPL_EXTERNAL_MODULE", "NODE_REDIRECT_WARNINGS", "NODE_EXTRA_CA_CERTS",
        "NODE_ICU_DATA", "NODE_V8_COVERAGE", "NODE_COMPILE_CACHE", "NODE_COMPILE_CACHE_PORTABLE"
    ];

    /// <summary>
    /// Removes inherited Node.js variables that can break the bundled SEA binary.
    /// Returns the number of variables removed.
    /// </summary>
    public static int SanitizeEnvironment(IDictionary<string, string?> environment)
    {
        ArgumentNullException.ThrowIfNull(environment);

        List<string>? toRemove = null;

        foreach (var key in environment.Keys)
        {
            for (var i = 0; i < StrippedEnvironmentVariables.Count; i++)
            {
                if (string.Equals(key, StrippedEnvironmentVariables[i], StringComparison.OrdinalIgnoreCase))
                {
                    toRemove ??= [];
                    toRemove.Add(key);
                    break;
                }
            }
        }

        if (toRemove is null)
        {
            return 0;
        }

        foreach (var key in toRemove)
        {
            environment.Remove(key);
        }

        return toRemove.Count;
    }

    /// <summary>
    /// Resolves a safe working directory beside the engine executable instead of inheriting the
    /// Office host's current working directory (which may be a disconnected share or locked folder).
    /// </summary>
    public static string? ResolveWorkingDirectory(string? executablePath, Func<string, bool>? directoryExists = null)
    {
        if (string.IsNullOrWhiteSpace(executablePath))
        {
            return null;
        }

        var directory = Path.GetDirectoryName(executablePath);

        if (string.IsNullOrWhiteSpace(directory))
        {
            return null;
        }

        var exists = directoryExists ?? Directory.Exists;
        return exists(directory) ? directory : null;
    }

    /// <summary>
    /// Returns true for Windows Win32 error codes that indicate a transient file lock (for
    /// example an antivirus scanner holding the executable briefly while scanning it).
    /// </summary>
    public static bool IsTransientLaunchWin32Error(int nativeErrorCode) =>
        nativeErrorCode is 32 // ERROR_SHARING_VIOLATION
            or 33; // ERROR_LOCK_VIOLATION

    /// <summary>
    /// Returns true for Windows Win32 error codes that indicate antivirus, Smart App Control,
    /// AppLocker/WDAC, or file-permission execution blocks.
    /// </summary>
    public static bool IsSecurityBlockWin32Error(int nativeErrorCode) =>
        nativeErrorCode is 5 // ERROR_ACCESS_DENIED
            or 225 // ERROR_VIRUS_INFECTED
            or 226 // ERROR_VIRUS_DELETED
            or 740 // ERROR_ELEVATION_REQUIRED
            or 1260 // ERROR_ACCESS_DISABLED_BY_POLICY
            or 4551; // ERROR_SYSTEM_INTEGRITY_POLICY_VIOLATION (Smart App Control / WDAC)

    /// <summary>
    /// Extracts a concise single-line summary from captured child stderr lines.
    /// </summary>
    public static string? ExtractStderrSnippet(IEnumerable<string?> lines, int maxLength = 180)
    {
        ArgumentNullException.ThrowIfNull(lines);

        var combined = new StringBuilder();

        foreach (var line in lines)
        {
            var cleaned = NormalizeSingleLine(line, maxLength);

            if (cleaned.Length == 0)
            {
                continue;
            }

            if (combined.Length > 0)
            {
                combined.Append(" | ");
            }

            combined.Append(cleaned);

            if (combined.Length >= maxLength)
            {
                break;
            }
        }

        if (combined.Length == 0)
        {
            return null;
        }

        return NormalizeSingleLine(combined.ToString(), maxLength);
    }

    /// <summary>
    /// Collapses newlines, tabs, and ASCII control characters into single spaces and truncates cleanly.
    /// </summary>
    public static string NormalizeSingleLine(string? text, int maxLength = 220)
    {
        if (string.IsNullOrWhiteSpace(text) || maxLength <= 0)
        {
            return string.Empty;
        }

        var sb = new StringBuilder(Math.Min(text.Length, maxLength + 4));
        var lastWasSpace = true;

        foreach (var ch in text)
        {
            if (char.IsWhiteSpace(ch) || char.IsControl(ch))
            {
                if (!lastWasSpace)
                {
                    sb.Append(' ');
                    lastWasSpace = true;
                }

                continue;
            }

            sb.Append(ch);
            lastWasSpace = false;

            if (sb.Length > maxLength + 3)
            {
                break;
            }
        }

        var result = sb
            .ToString()
            .Trim();

        if (result.Length <= maxLength)
        {
            return result;
        }

        return maxLength <= 3 ? result[..maxLength] : result[..(maxLength - 3)].TrimEnd() + "...";
    }
}
