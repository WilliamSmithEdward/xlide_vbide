using System.ComponentModel;
using System.Diagnostics;
using System.Runtime.InteropServices;

namespace Xlide.Vbe.Core.Hosting;

/// <summary>One running process, with the process that started it and when it started.</summary>
public readonly record struct ProcessNode(int Id, int Parent, DateTime Started);

/// <summary>
/// Ends a process and everything it started, except one process and what that one stands on.
///
/// The installer needs this because of where an update starts it: the editor runs the installer
/// from inside the Office host, so the installer is the host's child. When the developer then
/// asks the installer to force close the host, the runtime's own tree kill refuses, because the
/// tree it was asked to end contains the process asking (#262). What is wanted is the host and
/// its helpers gone and the installer still standing.
/// </summary>
public static class ProcessTree
{
    /// <summary>
    /// The processes <paramref name="root"/> started, directly or through one another, leaving
    /// out <paramref name="spare"/>, everything between the root and it, and everything it
    /// started. The root itself is not in the answer.
    ///
    /// A process counts as started by another only when it began no earlier than that other.
    /// Windows reuses process ids, so a recorded parent id can name an unrelated process that
    /// took the number after the real parent ended.
    /// </summary>
    public static IReadOnlyList<int> DescendantsSparing(IReadOnlyCollection<ProcessNode> processes, int root, int spare)
    {
        ArgumentNullException.ThrowIfNull(processes);

        var byId = new Dictionary<int, ProcessNode>();

        foreach (var node in processes)
        {
            byId[node.Id] = node;
        }

        bool StartedBy(ProcessNode child, int parent) =>
            child.Parent == parent
                && child.Id != parent
                && byId.TryGetValue(parent, out var owner)
                && child.Started >= owner.Started;

        // What the spared process stands on: itself and each process above it, up to the root.
        var kept = new HashSet<int>();

        for (var at = spare; byId.TryGetValue(at, out var node) && kept.Add(at) && at != root;)
        {
            if (!StartedBy(node, node.Parent))
            {
                break;
            }

            at = node.Parent;
        }

        var found = new List<int>();
        var seen = new HashSet<int> { root };
        var queue = new Queue<int>();
        queue.Enqueue(root);

        while (queue.Count > 0)
        {
            var parent = queue.Dequeue();

            foreach (var node in processes)
            {
                if (!StartedBy(node, parent) || !seen.Add(node.Id))
                {
                    continue;
                }

                if (node.Id == spare)
                {
                    // Not ended, and not walked into: what it started is its own.
                    continue;
                }

                if (!kept.Contains(node.Id))
                {
                    found.Add(node.Id);
                }

                queue.Enqueue(node.Id);
            }
        }

        // A process between the root and the spared one was walked into so that its other
        // children are found. What the spared one started hangs under it and was never reached.
        return found;
    }

    /// <summary>Every process this user can ask about, with its parent and its start time.</summary>
    public static IReadOnlyList<ProcessNode> Snapshot()
    {
        var nodes = new List<ProcessNode>();

        foreach (var process in Process.GetProcesses())
        {
            using (process)
            {
                if (TryReadNode(process.Id, out var node))
                {
                    nodes.Add(node);
                }
            }
        }

        return nodes;
    }

    /// <summary>
    /// Ends <paramref name="root"/> and what it started, sparing the process with the id
    /// <paramref name="spare"/> as <see cref="DescendantsSparing"/> describes. The root goes
    /// first so it cannot start anything more. <paramref name="failed"/> hears of each process
    /// that could not be ended; one that was already gone is not a failure.
    /// </summary>
    public static void KillSparing(Process root, int spare, Action<int, Exception>? failed = null)
    {
        ArgumentNullException.ThrowIfNull(root);

        var snapshot = Snapshot();
        var rootId = root.Id;
        var rest = DescendantsSparing(snapshot, rootId, spare);
        var startedById = new Dictionary<int, DateTime>(snapshot.Count);

        foreach (var node in snapshot)
        {
            startedById[node.Id] = node.Started;
        }

        try
        {
            root.Kill();
        }

        catch (Exception ex) when (ex is InvalidOperationException or Win32Exception)
        {
            var rootExited = false;

            try
            {
                rootExited = root.HasExited;
            }

            catch (Exception) { }

            if (!rootExited)
            {
                failed?.Invoke(rootId, ex);
            }
        }

        var killed = new List<Process>();

        try
        {
            foreach (var id in rest)
            {
                Process? process = null;
                var retained = false;

                try
                {
                    process = Process.GetProcessById(id);

                    if (startedById.TryGetValue(id, out var started) && process.StartTime != started)
                    {
                        continue;
                    }

                    process.Kill();
                    killed.Add(process);
                    retained = true;
                }

                catch (ArgumentException)
                {
                    // Already gone, most often because it ended with the root.
                }

                catch (Exception ex) when (ex is InvalidOperationException or Win32Exception)
                {
                    var exited = false;

                    try
                    {
                        exited = process?.HasExited == true;
                    }

                    catch (Exception) { }

                    if (!exited)
                    {
                        failed?.Invoke(id, ex);
                    }
                }

                finally
                {
                    if (!retained)
                    {
                        process?.Dispose();
                    }
                }
            }

            // Wait for killed descendants to release their mapped images and file handles before
            // returning, bounded by a shared deadline so a stuck process cannot hang the caller.
            var deadline = Environment.TickCount64 + 5_000;

            foreach (var descendant in killed)
            {
                try
                {
                    if (!descendant.HasExited)
                    {
                        var remaining = (int)Math.Clamp(deadline - Environment.TickCount64, 0, 5_000);

                        if (remaining > 0)
                        {
                            descendant.WaitForExit(remaining);
                        }
                    }
                }

                catch (Exception ex) when (ex is InvalidOperationException or Win32Exception) { }
            }
        }

        finally
        {
            foreach (var descendant in killed)
            {
                descendant.Dispose();
            }
        }
    }

    private const uint ProcessQueryLimitedInformation = 0x1000;

    /// <summary>
    /// Reads a process's parent id and creation time from one <c>PROCESS_QUERY_LIMITED_INFORMATION</c>
    /// handle, avoiding a second kernel handle open and first-chance <see cref="Win32Exception"/>s
    /// from <see cref="Process.StartTime"/> on protected processes.
    /// </summary>
    private static bool TryReadNode(int processId, out ProcessNode node)
    {
        node = default;

        if (processId <= 0)
        {
            return false;
        }

        var handle = OpenProcess(ProcessQueryLimitedInformation, 0, (uint)processId);

        if (handle == 0)
        {
            return false;
        }

        try
        {
            var status = NtQueryInformationProcess(
                handle,
                0,
                out var basic,
                (uint)Marshal.SizeOf<ProcessBasicInformation>(),
                out _
            );

            if (status != 0 || GetProcessTimes(handle, out var creation, out _, out _, out _) == 0)
            {
                return false;
            }

            var ticks = creation.ToFileTime();

            if (ticks < 0 || ticks > MaxFileTimeTicks)
            {
                return false;
            }

            node = new ProcessNode(processId, (int)basic.InheritedFromUniqueProcessId, DateTime.FromFileTime(ticks));
            return true;
        }

        finally
        {
            _ = CloseHandle(handle);
        }
    }

    private static readonly long MaxFileTimeTicks = DateTime.MaxValue.ToFileTimeUtc();

    [StructLayout(LayoutKind.Sequential)]
    private struct FileTime
    {
        public uint Low;
        public uint High;

        public readonly long ToFileTime() => ((long)High << 32) | Low;
    }

    /// <summary>PROCESS_BASIC_INFORMATION: six pointer-sized fields at either width.</summary>
    [StructLayout(LayoutKind.Sequential)]
    private struct ProcessBasicInformation
    {
        public nint ExitStatus;
        public nint PebBaseAddress;
        public nint AffinityMask;
        public nint BasePriority;
        public nint UniqueProcessId;
        public nint InheritedFromUniqueProcessId;
    }

    [DllImport("kernel32.dll", ExactSpelling = true)]
    [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
    private static extern nint OpenProcess(uint access, int inherit, uint processId);

    [DllImport("kernel32.dll", ExactSpelling = true)]
    [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
    private static extern int CloseHandle(nint handle);

    [DllImport("kernel32.dll", ExactSpelling = true)]
    [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
    private static extern int GetProcessTimes(
        nint process,
        out FileTime creationTime,
        out FileTime exitTime,
        out FileTime kernelTime,
        out FileTime userTime
    );

    [DllImport("ntdll.dll", ExactSpelling = true)]
    [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
    private static extern int NtQueryInformationProcess(
        nint process,
        int informationClass,
        out ProcessBasicInformation information,
        uint length,
        out uint returned
    );
}
