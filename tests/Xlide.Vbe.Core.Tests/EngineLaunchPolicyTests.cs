using System.ComponentModel;
using Xlide.Vbe.Core.Engine;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

public class EngineLaunchPolicyTests
{
    [Fact]
    public void SanitizeEnvironmentRemovesInheritedNodeVariablesCaseInsensitively()
    {
        var env = new Dictionary<string, string?>(StringComparer.Ordinal)
        {
            ["PATH"] = @"C:\Windows\System32",
            ["NODE_OPTIONS"] = "--inspect-brk --require=./hook.js",
            ["node_path"] = @"C:\custom\node_modules",
            ["NODE_EXTRA_CA_CERTS"] = @"C:\certs\corp.pem",
            ["NODE_V8_COVERAGE"] = @"C:\cov",
            ["NODE_COMPILE_CACHE"] = @"C:\locked-cache",
            ["TEMP"] = @"C:\Temp"
        };

        var removed = EngineLaunchPolicy.SanitizeEnvironment(env);

        Assert.Equal(5, removed);
        Assert.Equal(@"C:\Windows\System32", env["PATH"]);
        Assert.Equal(@"C:\Temp", env["TEMP"]);
        Assert.False(env.ContainsKey("NODE_OPTIONS"));
        Assert.False(env.ContainsKey("node_path"));
        Assert.False(env.ContainsKey("NODE_EXTRA_CA_CERTS"));
        Assert.False(env.ContainsKey("NODE_V8_COVERAGE"));
        Assert.False(env.ContainsKey("NODE_COMPILE_CACHE"));
    }

    [Theory]
    [InlineData(32, true)]
    [InlineData(33, true)]
    [InlineData(5, false)]
    [InlineData(4551, false)]
    public void IsTransientLaunchWin32ErrorMatchesSharingAndLockViolations(int nativeError, bool expected) =>
        Assert.Equal(expected, EngineLaunchPolicy.IsTransientLaunchWin32Error(nativeError));

    [Fact]
    public void SanitizeEnvironmentReturnsZeroWhenClean()
    {
        var env = new Dictionary<string, string?>
        {
            ["PATH"] = @"C:\Windows",
            ["USERPROFILE"] = @"C:\Users\dev"
        };

        Assert.Equal(0, EngineLaunchPolicy.SanitizeEnvironment(env));
        Assert.Equal(2, env.Count);
    }

    [Fact]
    public void ResolveWorkingDirectoryReturnsExecutableFolderWhenItExists()
    {
        var dir = EngineLaunchPolicy.ResolveWorkingDirectory(
            @"C:\Users\dev\AppData\Local\Programs\xlide\xlide-engine.exe",
            candidate => string.Equals(
                candidate,
                @"C:\Users\dev\AppData\Local\Programs\xlide",
                StringComparison.OrdinalIgnoreCase
            )
        );

        Assert.Equal(@"C:\Users\dev\AppData\Local\Programs\xlide", dir);
    }

    [Fact]
    public void ResolveWorkingDirectoryReturnsNullWhenMissingOrBlank()
    {
        Assert.Null(EngineLaunchPolicy.ResolveWorkingDirectory(null, _ => true));
        Assert.Null(EngineLaunchPolicy.ResolveWorkingDirectory("   ", _ => true));
        Assert.Null(EngineLaunchPolicy.ResolveWorkingDirectory(@"C:\missing\xlide-engine.exe", _ => false));
    }

    [Theory]
    [InlineData(5)]
    [InlineData(225)]
    [InlineData(226)]
    [InlineData(740)]
    [InlineData(1260)]
    [InlineData(4551)]
    public void FromLaunchExceptionClassifiesSecurityAndAntivirusBlocks(int nativeError)
    {
        var ex = new Win32Exception(nativeError, "Operation blocked by policy");
        var failure = EngineStartFailure.FromLaunchException(ex, @"C:\Program Files\xlide\xlide-engine.exe");

        Assert.Equal(EngineStartFailureKind.BlockedBySecurity, failure.Kind);
        Assert.Equal(nativeError, failure.Win32ErrorCode);
        Assert.Contains($"Win32 error {nativeError}", failure.Detail, StringComparison.Ordinal);
        Assert.Contains("blocked xlide-engine.exe", failure.Detail, StringComparison.Ordinal);
    }

    [Fact]
    public void FromLaunchExceptionClassifiesOtherWin32ErrorsAsLaunchFailed()
    {
        var ex = new Win32Exception(193, "Not a valid Win32 application");
        var failure = EngineStartFailure.FromLaunchException(ex, @"C:\xlide\xlide-engine.exe");

        Assert.Equal(EngineStartFailureKind.LaunchFailed, failure.Kind);
        Assert.Equal(193, failure.Win32ErrorCode);
        Assert.Contains("Win32 error 193", failure.Detail, StringComparison.Ordinal);
    }

    [Fact]
    public void MissingExecutableDescribesPathAndAntivirusPossibility()
    {
        var failure = EngineStartFailure.MissingExecutable(
            @"C:\Users\dev\AppData\Local\Programs\xlide\xlide-engine.exe"
        );

        Assert.Equal(EngineStartFailureKind.MissingExecutable, failure.Kind);
        Assert.Contains("xlide-engine.exe not found", failure.Detail, StringComparison.Ordinal);
        Assert.Contains("antivirus", failure.Detail, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void ExitedEarlyIncludesExitCodeAndSanitizedStderrSnippet()
    {
        var failure = EngineStartFailure.ExitedEarly(9, "Error:\r\n  bad\toption\x07 --bad-flag");

        Assert.Equal(EngineStartFailureKind.ExitedEarly, failure.Kind);
        Assert.Equal(9, failure.ExitCode);
        Assert.Equal("Error: bad option --bad-flag", failure.StderrSnippet);
        Assert.Equal(
            "xlide-engine.exe exited before connecting (code 9: Error: bad option --bad-flag)",
            failure.Detail
        );
    }

    [Fact]
    public void ExitedEarlyHandlesMissingExitCodeAndEmptyStderr()
    {
        var failure = EngineStartFailure.ExitedEarly(null, "   \r\n ");

        Assert.Equal(EngineStartFailureKind.ExitedEarly, failure.Kind);
        Assert.Null(failure.ExitCode);
        Assert.Null(failure.StderrSnippet);
        Assert.Equal("xlide-engine.exe exited before connecting (code unknown)", failure.Detail);
    }

    [Fact]
    public void ExitedUnexpectedlyIncludesExitCodeAndSanitizedStderrSnippet()
    {
        var failure = EngineStartFailure.ExitedUnexpectedly(134, "FATAL:\r\n  heap\tlimit\x07 reached");

        Assert.Equal(EngineStartFailureKind.ExitedUnexpectedly, failure.Kind);
        Assert.Equal(134, failure.ExitCode);
        Assert.Equal("FATAL: heap limit reached", failure.StderrSnippet);
        Assert.Equal("xlide-engine.exe exited unexpectedly (code 134: FATAL: heap limit reached)", failure.Detail);
    }

    [Fact]
    public void ExitedUnexpectedlyHandlesMissingExitCodeAndEmptyStderr()
    {
        var failure = EngineStartFailure.ExitedUnexpectedly(null, "   \r\n ");

        Assert.Equal(EngineStartFailureKind.ExitedUnexpectedly, failure.Kind);
        Assert.Null(failure.ExitCode);
        Assert.Null(failure.StderrSnippet);
        Assert.Equal("xlide-engine.exe exited unexpectedly (code unknown)", failure.Detail);
    }

    [Fact]
    public void PipeTimeoutFormatsSecondsAndOptionalStderr()
    {
        var bare = EngineStartFailure.PipeTimeout(TimeSpan.FromSeconds(45));
        Assert.Equal(EngineStartFailureKind.PipeTimeout, bare.Kind);
        Assert.Equal("xlide-engine.exe did not connect within 45s", bare.Detail);

        var withStderr = EngineStartFailure.PipeTimeout(TimeSpan.FromSeconds(45), "EACCES listen");
        Assert.Equal("xlide-engine.exe did not connect within 45s (EACCES listen)", withStderr.Detail);
    }

    [Fact]
    public void ExtractStderrSnippetJoinsNonEmptyLinesAndTruncates()
    {
        var snippet = EngineLaunchPolicy.ExtractStderrSnippet(
            [null, "   ", "first error line", "second\tline\r\n"],
            maxLength: 80
        );

        Assert.Equal("first error line | second line", snippet);

        var clipped = EngineLaunchPolicy.ExtractStderrSnippet([new string('a', 100)], maxLength: 20);
        Assert.NotNull(clipped);
        Assert.Equal(20, clipped!.Length);
        Assert.EndsWith("...", clipped, StringComparison.Ordinal);
    }
}
