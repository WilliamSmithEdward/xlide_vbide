using System.ComponentModel;
using System.Diagnostics;
using Xlide.Vbe.Core.Hosting;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

/// <summary>
/// Ending a host and what it started while the process asking is one of the things it started.
///
/// The installer's force close failed when an update had started it from inside the host: the
/// runtime will not end a tree that contains its caller (#262).
/// </summary>
public sealed class ProcessTreeTests
{
    private static readonly DateTime Start = new(2026, 12, 5, 9, 0, 0, DateTimeKind.Utc);

    private static ProcessNode Node(int id, int parent, int startedAfterSeconds) =>
        new(id, parent, Start.AddSeconds(startedAfterSeconds));

    [Fact]
    public void EverythingTheHostStartedIsFoundExceptTheInstaller()
    {
        ProcessNode[] processes =
        [
            Node(100, 1, 0), // the host
            Node(200, 100, 5), // an engine
            Node(201, 200, 6), // something the engine started
            Node(300, 100, 7), // the installer
            Node(301, 300, 8), // the installer's console
            Node(400, 1, 9) // unrelated
        ];

        var found = ProcessTree.DescendantsSparing(processes, root: 100, spare: 300);

        Assert.Equal([200, 201], found.Order());
    }

    [Fact]
    public void AProcessBetweenTheHostAndTheInstallerIsSparedAndItsOtherChildrenAreNot()
    {
        ProcessNode[] processes =
        [
            Node(100, 1, 0),
            Node(150, 100, 2), // a launcher the host started
            Node(300, 150, 3), // the installer, started by the launcher
            Node(160, 150, 4) // something else the launcher started
        ];

        var found = ProcessTree.DescendantsSparing(processes, root: 100, spare: 300);

        Assert.Equal([160], found);
    }

    [Fact]
    public void WithTheCallerOutsideTheTreeTheWholeTreeIsFound()
    {
        ProcessNode[] processes =
        [
            Node(100, 1, 0),
            Node(200, 100, 5),
            Node(300, 1, 7)
        ];

        Assert.Equal([200], ProcessTree.DescendantsSparing(processes, root: 100, spare: 300));
    }

    [Fact]
    public void AParentIdReusedByAYoungerProcessIsNotAParent()
    {
        ProcessNode[] processes =
        [
            Node(100, 1, 50), // the host, which took the id 100 at second 50
            Node(200, 100, 5), // started by an earlier process that had the id 100
            Node(201, 100, 60)
        ];

        Assert.Equal([201], ProcessTree.DescendantsSparing(processes, root: 100, spare: 999));
    }

    /// <summary>
    /// The real thing, with real processes: a command prompt that starts two pings. One ping
    /// stands in for the installer. Ending the tree must end the prompt and the other ping and
    /// leave that one running.
    /// </summary>
    [Fact]
    public void EndingARealTreeSparesTheOneProcessAskedFor()
    {
        using var root =
            Process.Start(new ProcessStartInfo(
                "cmd.exe",
                "/c start /b ping -n 120 127.0.0.1 >nul & ping -n 121 127.0.0.1 >nul"
            )
            {
                UseShellExecute = false,
                CreateNoWindow = true
            })!;

        var spared = 0;

        try
        {
            int[] pings = [];
            var waited = Stopwatch.StartNew();

            while (pings.Length < 2 && waited.Elapsed < TimeSpan.FromSeconds(20))
            {
                Thread.Sleep(100);
                pings =
                [
                    .. ProcessTree
                        .Snapshot()
                        .Where(node => node.Parent == root.Id && IsNamed(node.Id, "PING"))
                        .Select(node => node.Id)
                ];
            }

            Assert.Equal(2, pings.Length);
            spared = pings[0];
            var other = pings[1];

            var failures = new List<int>();
            ProcessTree.KillSparing(root, spared, (id, _) => failures.Add(id));

            Assert.True(root.WaitForExit(10_000), "the root did not end");
            Assert.True(HasEnded(other), "the other child did not end");
            Assert.False(HasEnded(spared), "the spared process was ended");
            Assert.Empty(failures);
        }

        finally
        {
            var snapshot = ProcessTree.Snapshot();

            foreach (var process in Process.GetProcessesByName("PING"))
            {
                using (process)
                {
                    if (process.Id == spared || snapshot.Any(n => n.Id == process.Id && n.Parent == root.Id))
                    {
                        try
                        {
                            process.Kill();
                        }

                        catch (Exception ex) when (ex is InvalidOperationException or Win32Exception) { }
                    }
                }
            }

            try
            {
                if (!root.HasExited)
                {
                    root.Kill();
                }
            }

            catch (Exception ex) when (ex is InvalidOperationException or Win32Exception) { }
        }
    }

    private static bool IsNamed(int id, string name)
    {
        try
        {
            using var process = Process.GetProcessById(id);
            return string.Equals(process.ProcessName, name, StringComparison.OrdinalIgnoreCase);
        }

        catch (ArgumentException)
        {
            return false;
        }
    }

    private static bool HasEnded(int id)
    {
        try
        {
            using var process = Process.GetProcessById(id);
            return process.WaitForExit(5_000);
        }

        catch (ArgumentException)
        {
            return true;
        }
    }
}
