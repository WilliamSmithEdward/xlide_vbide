using Microsoft.Win32;
using System.Diagnostics;
using System.IO.Compression;
using System.Reflection;
using Xlide.Vbe.Core;
using Xlide.Vbe.Core.Hosting;
using Xlide.Vbe.Core.Registration;

namespace Xlide.Setup;

/// <summary>
/// Installs and removes the product for the current user, for 64-bit and 32-bit Office alike:
/// one folder, a library of each width in it, and each registered with the Office that can
/// load it. See <see cref="InstallLayout"/>.
///
/// The primary registration lives under the user's own profile and registry hive and needs no
/// administrator rights - the editor resolves class registration through the user hive, and a
/// development tool that demands elevation excludes exactly the people most likely to want it.
///
/// Click-to-Run Office resolves some registry namespaces through its own overlay. When the
/// installer happens to run elevated on such a machine it plants the same registration inside the
/// overlay as well; it never asks for elevation itself, because the per-user registration is the
/// documented, complete mechanism. The --overlay-only verb exists for running that one step
/// deliberately.
///
/// The installer reuses the same registration description the product and its tests use, so there
/// is no second copy of the registry layout that could disagree with the first.
/// </summary>
internal static class Program
{
    private const string PayloadPrefix = "payload/";
    private const string CompressedSuffix = ".br";
    private const string UninstallerFileName = "xlide-setup.exe";
    private const string UninstallKey = @"Software\Microsoft\Windows\CurrentVersion\Uninstall\xlide";

    /// <summary>
    /// The Office applications that load the add-in, by process name and by the name a person
    /// knows them by. Replacing files under any of them produces an installation that appears
    /// to succeed and takes effect at the next restart, which is the one outcome worse than
    /// waiting.
    /// </summary>
    private static readonly (string Process, string Name)[] Hosts =
    [
        ("EXCEL", "Excel"),
        ("WINWORD", "Word"),
        ("POWERPNT", "PowerPoint"),
        ("MSACCESS", "Access")
    ];

    /// <summary>
    /// Set by <c>--close-hosts</c>: the update dialog already asked "any unsaved work may be
    /// lost, proceed?" and was told yes, so the hosts are closed here without another question
    /// (#262). An install started by hand never carries it, and keeps its prompt.
    /// </summary>
    private static bool _closeHosts;

    private static int Main(string[] args)
    {
        // Which installer this is, for a support question and for the harness that drives the
        // updater: it answers and exits, touching nothing.
        if (args.Contains("--version", StringComparer.OrdinalIgnoreCase))
        {
            Console.WriteLine(
                Assembly
                    .GetExecutingAssembly()
                    .GetName()
                    .Version?.ToString(3)
                    ?? "0.0.0"
            );
            return 0;
        }

        var silent = args.Contains("--silent", StringComparer.OrdinalIgnoreCase);
        var uninstall = args.Contains("--uninstall", StringComparer.OrdinalIgnoreCase);
        var relaunched = args.Contains("--relaunched", StringComparer.OrdinalIgnoreCase);
        _closeHosts = args.Contains("--close-hosts", StringComparer.OrdinalIgnoreCase);
        var reopen = HostToReopen(args);

        // The elevated pass of this same executable: touch only the Click-to-Run overlay and exit.
        if (args.Contains("--overlay-only", StringComparer.OrdinalIgnoreCase))
        {
            try
            {
                return uninstall ? RemoveOverlayRegistration() : WriteOverlayRegistration(ShimArgument(args));
            }

            catch (Exception ex)
            {
                Console.Error.WriteLine($"The overlay step failed: {ex.Message}");
                return 1;
            }
        }

        try
        {
            CleanupStaleTempInstallers();
            var keepData = args.Contains("--keep-data", StringComparer.OrdinalIgnoreCase);

            // A running executable cannot delete itself, so an uninstall started from the copy in
            // the installation folder re-runs from a temporary one. The process that hands over
            // must then exit AT ONCE: while it lives, its own image stays mapped, and the copy
            // trying to delete it is refused by Windows. Waiting for a keypress here is what made
            // an uninstall started from the installed-apps list fail on its own executable.
            if (uninstall && !relaunched && RelaunchFromTemp(silent, keepData))
            {
                return 0;
            }

            var result = uninstall ? Uninstall(silent, keepData) : Install(silent);

            // An update ends where it started: in the application, on the file it had open. The
            // window then has nothing left to say, so it does not wait to be dismissed. A failed
            // install opens nothing and stays up, because what it printed is the only account
            // of why.
            if (result == 0 && !uninstall && reopen is { } host && Reopen(host, ArgumentAfter(args, "--reopen-file")))
            {
                return result;
            }

            if (!silent)
            {
                WaitForAcknowledgement();
            }

            return result;
        }

        catch (Exception ex)
        {
            Console.Error.WriteLine();
            Console.Error.WriteLine($"The operation failed: {ex.Message}");

            if (!silent)
            {
                WaitForAcknowledgement();
            }

            return 1;
        }
    }

    private static string? ArgumentAfter(string[] args, string name)
    {
        for (var i = 0; i < args.Length - 1; i++)
        {
            if (args[i].Equals(name, StringComparison.OrdinalIgnoreCase))
            {
                return args[i + 1];
            }
        }

        return null;
    }

    /// <summary>
    /// The application <c>--reopen</c> names, when it is one of the Office hosts and is there.
    /// Anything else is refused: this program starts what it is handed, and the only thing it
    /// has any business starting is the application it just closed.
    /// </summary>
    private static string? HostToReopen(string[] args)
    {
        if (ArgumentAfter(args, "--reopen") is not { Length: > 0 } path)
        {
            return null;
        }

        try
        {
            var name = Path.GetFileNameWithoutExtension(path);
            return Path.IsPathFullyQualified(path)
                && Path
                    .GetExtension(path)
                    .Equals(".exe", StringComparison.OrdinalIgnoreCase)
                && Hosts.Any(host => host.Process.Equals(name, StringComparison.OrdinalIgnoreCase))
                && File.Exists(path)
                ? path
                : null;
        }

        catch (Exception ex) when (ex is ArgumentException or IOException or UnauthorizedAccessException)
        {
            return null;
        }
    }

    /// <summary>
    /// Starts the application again, on <paramref name="file"/> when it is still there. Returns
    /// false when it could not, and the window then stays up to say so.
    /// </summary>
    private static bool Reopen(string host, string? file)
    {
        try
        {
            var start = new ProcessStartInfo(host) { UseShellExecute = false };

            if (file is { Length: > 0 } && Path.IsPathFullyQualified(file) && File.Exists(file))
            {
                start.ArgumentList.Add(file);
            }

            using var started = Process.Start(start);
            Console.WriteLine($"Opening {Path.GetFileNameWithoutExtension(host)} again.");
            return started is not null;
        }

        catch (Exception ex) when (
            ex is System.ComponentModel.Win32Exception
                or InvalidOperationException
                or ArgumentException
                or IOException
                or UnauthorizedAccessException
        )
        {
            Console.Error.WriteLine($"Could not open {host} again: {ex.Message}");
            return false;
        }
    }

    private readonly record struct PayloadEntry(string Name, string ResourceName, bool Compressed);

    private static int Install(bool silent)
    {
        var payload = ReadPayloadManifest();

        if (payload.Count == 0)
        {
            Console.Error.WriteLine("This installer was built without a payload and cannot install anything.");
            return 2;
        }

        var target = DefaultInstallFolder();

        Report(silent, $"Installing {ProductIdentity.FriendlyName} to {target}");

        if (!WaitForHostToClose(silent))
        {
            return 3;
        }

        if (
            !payload.Any(
                entry => string.Equals(entry.Name, ProductIdentity.ShimFileName, StringComparison.OrdinalIgnoreCase)
            )
        )
        {
            throw new InvalidOperationException($"The payload did not contain {ProductIdentity.ShimFileName}.");
        }

        var self = Environment.ProcessPath;
        var runningFromTarget = self is not null && IsPathUnder(self, target);
        long installedBytes;

        if (runningFromTarget)
        {
            // Fallback when launched directly from inside the install folder itself: keep the
            // running executable in place while replacing the rest.
            ClearPreviousInstall(target, silent);
            Directory.CreateDirectory(target);
            installedBytes = WritePayloadFiles(target, payload, silent);
        }

        else
        {
            // Stage into a sibling folder on the same volume, then swap atomically with rollback
            // so a locked DLL or engine binary leaves the existing installation intact.
            installedBytes = InstallWithStaging(target, payload, silent);
        }

        // The retained uninstaller lives in the data folder, not among the program files, so that
        // deleting the installation by hand does not strand the entry in Windows' installed-apps
        // list pointing at an executable that is no longer there. Deleting a program folder is a
        // thing people do; the entry has to survive it and still be able to clean up what is left.
        var uninstaller = Path.Combine(DataFolder(), UninstallerFileName);

        if (self is not null && !string.Equals(self, uninstaller, StringComparison.OrdinalIgnoreCase))
        {
            Directory.CreateDirectory(DataFolder());
            File.Copy(self, uninstaller, overwrite: true);
        }

        var shim = Path.Combine(target, ProductIdentity.ShimFileName);

        if (!File.Exists(shim))
        {
            throw new InvalidOperationException($"The payload did not contain {ProductIdentity.ShimFileName}.");
        }

        var bothWidths = ApplyRegistration(target);
        WriteUninstallEntry(target, uninstaller, installedBytes);

        Report(silent, string.Empty);
        Report(
            silent,
            bothWidths
                ? "Registered for the current user, for 64-bit and 32-bit Office. No administrator rights were needed."
                : "Registered for the current user, for 64-bit Office. No administrator rights were needed."
        );

        if (!bothWidths)
        {
            Report(silent, "This installer carries no 32-bit library, so a 32-bit Office will not show it.");
        }

        SupplementOverlay(shim, silent);

        if (!HasWebViewRuntime())
        {
            Report(silent, string.Empty);
            Report(silent, "Note: the WebView2 runtime was not detected. Panels will not render until it is present.");
            Report(silent, "It ships with Windows 11 and with Microsoft Edge, so this is unusual.");
        }

        Report(silent, string.Empty);
        Report(silent, "Start Excel and open the Visual Basic Editor to use it.");
        return 0;
    }

    private static int Uninstall(bool silent, bool keepData)
    {
        var target = DefaultInstallFolder();

        Report(silent, $"Removing {ProductIdentity.FriendlyName}");

        if (!WaitForHostToClose(silent))
        {
            return 3;
        }

        RemoveRegistration();

        // Symmetric with install: neither asks for elevation, and both act on the machine hive only
        // when the run already has the rights. What we planted, we remove under the same condition.
        RemoveOverlaySupplement(silent);

        // A folder someone already deleted is a folder that is gone, which is the outcome this step
        // exists to reach. It is not a failure, and treating it as one would keep the entry in
        // Windows' list forever with nothing left to remove.
        var removed = !Directory.Exists(target) || TryDeleteDirectory(target);

        // The installed-apps entry and retained data/uninstaller stay if the program folder could
        // not be removed. Removing the data folder before checking this would destroy settings,
        // snippets, and the retained uninstaller referenced by Settings while files remain behind.
        if (!removed)
        {
            Console.Error.WriteLine();
            Console.Error.WriteLine(
                $"Files remain under {target}, so {ProductIdentity.FriendlyName} is still listed in Settings."
            );
            Console.Error.WriteLine("Close anything using them and run the uninstall again.");
            return 4;
        }

        // Logs and the browser surface's cache are ours, not the user's work. Their VBA lives in
        // their workbooks and is never touched by any of this, so removing the data folder leaves
        // the machine as it was before installation.
        var data = DataFolder();

        if (!keepData)
        {
            TryDeleteDirectory(data);
        }

        else
        {
            // The retained uninstaller goes even when the logs stay. Keeping data means keeping
            // what is worth reading, not a copy of the installer for a product that is gone.
            TryDeleteFile(Path.Combine(data, UninstallerFileName));
        }

        DeleteKeyIfPresent(UninstallKey);
        Report(silent, "Removed.");
        return 0;
    }

    private static string DefaultInstallFolder() =>
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Programs", "xlide");

    /// <summary>
    /// Logs, the browser surface's cache, and the retained uninstaller. Separate from the program
    /// files on purpose: this is the copy that has to still be there when the other folder is not.
    /// </summary>
    private static string DataFolder() =>
        Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            ProductIdentity.DataFolderName
        );

    private static List<PayloadEntry> ReadPayloadManifest()
    {
        var assembly = Assembly.GetExecutingAssembly();
        var byPath = new Dictionary<string, PayloadEntry>(StringComparer.OrdinalIgnoreCase);

        foreach (var resource in assembly.GetManifestResourceNames())
        {
            if (!resource.StartsWith(PayloadPrefix, StringComparison.Ordinal))
            {
                continue;
            }

            var name = resource[PayloadPrefix.Length..];
            var compressed = name.EndsWith(CompressedSuffix, StringComparison.OrdinalIgnoreCase);

            if (compressed)
            {
                name = name[..^CompressedSuffix.Length];
            }

            // tools\Xlide.Payload.Pack compresses the payload before it is embedded, because most of
            // it is a language runtime and a runtime binary is about seventy per cent air. An
            // uncompressed entry is still honoured, so a payload staged by hand installs too.
            // If both exist for the same path, prefer the compressed entry and ignore the duplicate.
            var relative = name.Replace('/', Path.DirectorySeparatorChar);

            if (!byPath.TryGetValue(relative, out var existing) || (compressed && !existing.Compressed))
            {
                byPath[relative] = new PayloadEntry(relative, resource, compressed);
            }
        }

        return [.. byPath.Values];
    }

    /// <summary>
    /// Registers the library of each width with the Office of that width, and answers whether
    /// the 32-bit one was there to register.
    ///
    /// Both are registered whichever Office is installed. Nothing here asks which one the
    /// machine has: each width reads its own add-in key and resolves the class through its own
    /// view of the registry, so the registration a machine's Office does not read lies inert,
    /// and an Office replaced by one of the other width finds xlide already there.
    /// </summary>
    private static bool ApplyRegistration(string installFolder)
    {
        var shim = Path.Combine(installFolder, ProductIdentity.ShimFileName);

        foreach (var entry in RegistrationPlan.Build(shim, HostBitness.X64, RegistryScope.CurrentUser))
        {
            WriteEntry(Registry.CurrentUser, entry.Path, entry);
        }

        var shim32 = InstallLayout.X86ShimPath(installFolder);

        if (!File.Exists(shim32))
        {
            return false;
        }

        foreach (var entry in RegistrationPlan.Build(shim32, HostBitness.X86, RegistryScope.CurrentUser))
        {
            WriteEntry(Registry.CurrentUser, entry.Path, entry);
        }

        return true;
    }

    private static void WriteEntry(RegistryKey hive, string path, RegistryEntry entry)
    {
        using var key = hive.CreateSubKey(path, writable: true)
            ?? throw new InvalidOperationException($"Could not create {hive.Name}\\{path}.");

        if (entry.IsDword)
        {
            key.SetValue(
                entry.Name,
                int.Parse(entry.Value, System.Globalization.CultureInfo.InvariantCulture),
                RegistryValueKind.DWord
            );
        }

        else
        {
            key.SetValue(entry.Name, entry.Value, RegistryValueKind.String);
        }
    }

    /// <summary>
    /// Plants the registration inside the Click-to-Run overlay too, when that is possible without
    /// asking anyone for anything: only on C2R machines, and only when already elevated.
    ///
    /// The 64-bit registration only. Where a 32-bit Click-to-Run Office keeps this namespace in
    /// its overlay has not been seen on a real machine, and a key written on a guess under the
    /// machine hive is worse than one not written.
    /// </summary>
    private static void SupplementOverlay(string shimPath, bool silent)
    {
        using var overlay = Registry.LocalMachine.OpenSubKey(RegistrationPlan.OverlayVbaKey);

        if (overlay is null)
        {
            return;
        }

        // Never prompt for elevation: the per-user registration is the documented, complete
        // mechanism. The overlay copy is written only when the installer already runs elevated,
        // or explicitly via --overlay-only, for machines whose virtualized view hides HKLM.
        if (IsElevated())
        {
            try
            {
                WriteOverlayRegistration(shimPath);
                ReportOverlayWritten(silent);
            }

            catch (Exception ex) when (ex is UnauthorizedAccessException or System.Security.SecurityException)
            {
                Report(
                    silent,
                    $"Click-to-Run overlay key is not writable ({ex.Message.Trim()}); per-user registration stands."
                );
            }
        }
    }

    private static void ReportOverlayWritten(bool silent)
    {
        Report(silent, "Registered inside Office's Click-to-Run overlay as well.");
        Report(
            silent,
            "Office updates can rebuild that overlay; if xlide disappears after one, run this installer again."
        );
    }

    /// <summary>Removes the overlay supplement, elevating only when there is one to remove.</summary>
    private static void RemoveOverlaySupplement(bool silent)
    {
        var addInKey =
            $@"{RegistrationPlan.OverlayPath(RegistrationPlan.AddInsKeyPath(HostBitness.X64))}\{ProductIdentity.AddInProgId}";

        using (var probe = Registry.LocalMachine.OpenSubKey(addInKey))
        {
            if (probe is null)
            {
                return;
            }
        }

        if (IsElevated())
        {
            try
            {
                RemoveOverlayRegistration();
                return;
            }

            catch (Exception ex) when (ex is UnauthorizedAccessException or System.Security.SecurityException)
            {
                Report(silent, $"Could not remove overlay registration under HKLM\\{addInKey} ({ex.Message.Trim()}).");
                Report(silent, "It is inert without the program files; continuing per-user uninstall.");
                return;
            }
        }

        Report(silent, $"An overlay registration under HKLM\\{addInKey} remains. It is inert without the");
        Report(silent, "files; an elevated run with --uninstall --overlay-only removes it.");
    }

    private static int WriteOverlayRegistration(string shimPath)
    {
        foreach (var entry in RegistrationPlan.Build(shimPath, HostBitness.X64, RegistryScope.CurrentUser))
        {
            WriteEntry(Registry.LocalMachine, RegistrationPlan.OverlayPath(entry.Path), entry);
        }

        return 0;
    }

    private static int RemoveOverlayRegistration()
    {
        var classes = RegistrationPlan.OverlayPath(RegistrationPlan.ClassesRoot(RegistryScope.CurrentUser));

        foreach (var path in new[]
        {
            $@"{RegistrationPlan.OverlayPath(RegistrationPlan.AddInsKeyPath(HostBitness.X64))}\{ProductIdentity.AddInProgId}",
            $@"{classes}\CLSID\{{{ProductIdentity.AddInClsid}}}",
            $@"{classes}\{ProductIdentity.AddInProgId}"
        })
        {
            using var probe = Registry.LocalMachine.OpenSubKey(path);

            if (probe is null)
            {
                continue;
            }

            probe.Dispose();
            Registry.LocalMachine.DeleteSubKeyTree(path, throwOnMissingSubKey: false);
        }

        return 0;
    }

    private static string ShimArgument(string[] args)
    {
        for (var i = 0; i < args.Length - 1; i++)
        {
            if (args[i].Equals("--shim", StringComparison.OrdinalIgnoreCase))
            {
                var path = Path.GetFullPath(args[i + 1]);
                return File.Exists(path) ? path : throw new FileNotFoundException($"No shim at {path}.", path);
            }
        }

        throw new ArgumentException("--overlay-only needs --shim <path> when installing.");
    }

    private static bool IsElevated()
    {
        using var identity = System.Security.Principal.WindowsIdentity.GetCurrent();
        return new System.Security.Principal.WindowsPrincipal(identity).IsInRole(
            System.Security.Principal.WindowsBuiltInRole.Administrator
        );
    }

    private static void RemoveRegistration()
    {
        foreach (var bitness in new[] { HostBitness.X64, HostBitness.X86 })
        {
            DeleteKeyIfPresent($@"{RegistrationPlan.AddInsKeyPath(bitness)}\{ProductIdentity.AddInProgId}");
            DeleteKeyIfPresent(RegistrationPlan.ClassKeyPath(bitness, RegistryScope.CurrentUser));
        }

        DeleteKeyIfPresent($@"{RegistrationPlan.ClassesRoot(RegistryScope.CurrentUser)}\{ProductIdentity.AddInProgId}");
        DeleteKeyIfPresent($@"{RegistrationPlan.ClassesRoot(RegistryScope.CurrentUser)}\{ProductIdentity.ApiProgId}");
    }

    private static void WriteUninstallEntry(string target, string uninstaller, long payloadBytes)
    {
        using var key = Registry.CurrentUser.CreateSubKey(UninstallKey, writable: true)
            ?? throw new InvalidOperationException("Could not write the uninstall entry.");

        var version = Assembly
            .GetExecutingAssembly()
            .GetName()
            .Version?.ToString(3)
            ?? "0.1.0";

        key.SetValue("DisplayName", ProductIdentity.FriendlyName);
        key.SetValue("DisplayVersion", version);
        key.SetValue("Publisher", "William Smith Edward");
        key.SetValue("InstallLocation", target);

        // Without this the installed-apps list draws a generic placeholder. The icon comes from the
        // copy of this executable kept in the install folder, which is the only file here that
        // carries one: the shim is a DLL with no icon resource.
        key.SetValue("DisplayIcon", uninstaller);
        key.SetValue("UninstallString", $"\"{uninstaller}\" --uninstall");
        key.SetValue("QuietUninstallString", $"\"{uninstaller}\" --uninstall --silent");
        key.SetValue("NoModify", 1, RegistryValueKind.DWord);
        key.SetValue("NoRepair", 1, RegistryValueKind.DWord);
        key.SetValue("EstimatedSize", (int)Math.Clamp(payloadBytes / 1024L, 1L, int.MaxValue), RegistryValueKind.DWord);
    }

    private static void DeleteKeyIfPresent(string path)
    {
        using var probe = Registry.CurrentUser.OpenSubKey(path);

        if (probe is null)
        {
            return;
        }

        probe.Dispose();
        Registry.CurrentUser.DeleteSubKeyTree(path, throwOnMissingSubKey: false);
    }

    /// <summary>
    /// Removes a directory and everything under it, reporting whether it actually went. Windows
    /// refuses with UnauthorizedAccessException, not IOException, when a file is a mapped
    /// executable image, and catching only the latter is what turned a locked file into an
    /// unhandled failure at the top of the program.
    /// </summary>
    private static void TryClearReadOnly(string path)
    {
        try
        {
            var attrs = File.GetAttributes(path);

            if ((attrs & FileAttributes.ReadOnly) != 0)
            {
                File.SetAttributes(path, attrs & ~FileAttributes.ReadOnly);
            }
        }

        catch (Exception ex) when (
            ex is IOException
                or UnauthorizedAccessException
                or FileNotFoundException
                or DirectoryNotFoundException
        )
        { }
    }

    private static bool TryDeleteDirectory(string path)
    {
        // The process that handed this uninstall over may still be exiting, and its image stays
        // mapped until it does. A few short retries cover the handover rather than reporting a
        // failure that would have resolved itself in a fraction of a second.
        for (
            var attempt = 0;
            ;
            attempt++
        )
        {
            if (!Directory.Exists(path))
            {
                return true;
            }

            try
            {
                foreach (var file in Directory.EnumerateFiles(path, "*", SearchOption.AllDirectories))
                {
                    try
                    {
                        TryClearReadOnly(file);
                        File.Delete(file);
                    }

                    catch (Exception ex) when (
                        ex is IOException
                            or UnauthorizedAccessException
                            or DirectoryNotFoundException
                    )
                    {
                        // Reported by the directory removal below rather than one line per file.
                    }
                }

                foreach (var dir in Directory.EnumerateDirectories(path, "*", SearchOption.AllDirectories))
                {
                    TryClearReadOnly(dir);
                }
            }

            catch (DirectoryNotFoundException)
            {
                if (!Directory.Exists(path))
                {
                    return true;
                }
            }

            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                // Transient disappearance or locked child; retry below.
            }

            try
            {
                TryClearReadOnly(path);
                Directory.Delete(path, recursive: true);
                return true;
            }

            catch (DirectoryNotFoundException)
            {
                return true;
            }

            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                if (attempt >= 20)
                {
                    Console.Error.WriteLine($"Some files under {path} are in use and remain.");
                    return false;
                }

                Thread.Sleep(250);
            }
        }
    }

    private static void TryDeleteFile(string path)
    {
        try
        {
            File.Delete(path);
        }

        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            // Nothing here is load-bearing once the registration is gone.
        }
    }

    /// <summary>
    /// Hands an uninstall started from inside the installation folder to a copy in the temporary
    /// folder, because a running executable cannot delete itself. Returns true when the work has
    /// been handed over, in which case this process must exit at once: while it lives its own
    /// image stays mapped, and the copy trying to remove it is refused.
    /// </summary>
    private static bool IsPathUnder(string filePath, string folderPath)
    {
        var fullFile = Path.GetFullPath(filePath);
        var fullFolder = Path
            .GetFullPath(folderPath)
            .TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar)
            + Path.DirectorySeparatorChar;
        return fullFile.StartsWith(fullFolder, StringComparison.OrdinalIgnoreCase);
    }

    private static void CleanupStaleTempInstallers()
    {
        var self = Environment.ProcessPath;

        try
        {
            foreach (var candidate in Directory.EnumerateFiles(Path.GetTempPath(), "xlide-setup-*.exe"))
            {
                if (
                    self is not null
                        && string.Equals(
                            Path.GetFullPath(candidate),
                            Path.GetFullPath(self),
                            StringComparison.OrdinalIgnoreCase
                        )
                )
                {
                    continue;
                }

                TryDeleteFile(candidate);
            }
        }

        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
    }

    private static bool RelaunchFromTemp(bool silent, bool keepData)
    {
        var self = Environment.ProcessPath;

        // Either folder: the program files, and the data folder where the retained uninstaller
        // lives. Both are removed by an uninstall, so running from inside either one means this
        // process is standing on something it is about to delete.
        if (self is null || !(IsPathUnder(self, DefaultInstallFolder()) || IsPathUnder(self, DataFolder())))
        {
            return false;
        }

        // Reuse one predictable temp path when free so repeated uninstalls do not accumulate
        // per-PID installer copies in %TEMP%.
        var staged = Path.Combine(Path.GetTempPath(), "xlide-setup-uninstall.exe");

        try
        {
            File.Copy(self, staged, overwrite: true);
        }

        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            staged = Path.Combine(Path.GetTempPath(), $"xlide-setup-{Environment.ProcessId}.exe");
            File.Copy(self, staged, overwrite: true);
        }

        var arguments = "--uninstall --relaunched"
            + (silent ? " --silent" : string.Empty)
            + (keepData ? " --keep-data" : string.Empty)
            + (_closeHosts ? " --close-hosts" : string.Empty);

        using var child = Process.Start(new ProcessStartInfo(staged, arguments) { UseShellExecute = false });
        return true;
    }

    /// <summary>
    /// Waits while an Office host is open, continuing on its own the moment it closes, and
    /// offering to close it, instead of making someone start over. Returns false when they gave
    /// up, or when there is nobody to ask.
    ///
    /// It says the host is open rather than that it holds the add-in open, because whether the
    /// add-in is loaded in that process is not known here and often it is not: a first install has
    /// nothing registered to load. What is true in every case is that the host is running and these
    /// files cannot safely be replaced while it might pick them up.
    ///
    /// An update does not wait here at all: its dialog asks whether to close the applications,
    /// and on a yes this program is started with <c>--close-hosts</c> and closes them itself.
    /// </summary>
    private static bool WaitForHostToClose(bool silent)
    {
        if (!IsHostRunning(out var processId, out var host))
        {
            return true;
        }

        // Told to by the update dialog, which asked first. No key: the answer was already given.
        if (_closeHosts)
        {
            Console.WriteLine();
            ForceCloseHosts();

            for (var waited = 0; waited < 40 && IsHostRunning(out _, out _); waited++)
            {
                Thread.Sleep(250);
            }

            if (!IsHostRunning(out processId, out host))
            {
                Console.WriteLine("The Office applications have closed. Continuing.");
                return true;
            }

            // One would not end. Fall through to the wait a hand-run install has, which says
            // which one and offers the same choices.
        }

        if (silent || Console.IsInputRedirected)
        {
            Console.Error.WriteLine();
            Console.Error.WriteLine($"{host} is open (process {processId}). Close it and run this again.");
            return false;
        }

        Console.WriteLine();
        Console.WriteLine($"{host} is open (process {processId}).");
        Console.WriteLine(
            $"Close {host} and this continues on its own. F force closes it (unsaved work is lost). Esc cancels."
        );
        var waitingFor = host;

        while (IsHostRunning(out _, out host))
        {
            if (!string.Equals(host, waitingFor, StringComparison.Ordinal))
            {
                // Excel closed and Word is still up: say which one the wait is for now.
                Console.WriteLine($"{host} is open too. Close {host} and this continues on its own.");
                waitingFor = host;
            }

            try
            {
                if (Console.KeyAvailable)
                {
                    var key = Console.ReadKey(intercept: true);

                    if (key.Key == ConsoleKey.Escape)
                    {
                        Console.WriteLine("Cancelled. Nothing was changed.");
                        return false;
                    }

                    if (key.Key == ConsoleKey.F)
                    {
                        ForceCloseHosts();
                        continue;
                    }
                }
            }

            catch (InvalidOperationException)
            {
                Console.WriteLine();
                return false;
            }

            Thread.Sleep(500);
        }

        Console.WriteLine($"{waitingFor} has closed. Continuing.");
        return true;
    }

    /// <summary>
    /// Ends every Office host, without asking it to close first. The prompt that offers this says
    /// unsaved work is lost, so someone pressing F has said what they want; a polite close that
    /// then sits behind an unanswered save prompt would not be doing it.
    ///
    /// An update starts this program from inside the host, so the host being closed is often
    /// this program's own parent. The runtime's tree kill refuses a tree that contains its
    /// caller, which made F fail in exactly the case it was offered for (#262). This ends the
    /// host and what it started and leaves this process, and what it stands on, alone.
    /// </summary>
    private static void ForceCloseHosts()
    {
        foreach (var (processName, name) in Hosts)
        {
            foreach (var process in Process.GetProcessesByName(processName))
            {
                Console.WriteLine($"Force closing {name} (process {process.Id}).");

                try
                {
                    // The tree, because Office starts helpers, and one surviving child can keep a
                    // file locked after the window everyone was looking at has gone.
                    ProcessTree.KillSparing(
                        process,
                        Environment.ProcessId,
                        (id, ex) => Console.Error.WriteLine($"Could not end process {id}: {ex.Message}")
                    );
                    process.WaitForExit(10_000);
                }

                catch (Exception ex) when (ex is InvalidOperationException or System.ComponentModel.Win32Exception)
                {
                    Console.Error.WriteLine($"Could not end process {process.Id}: {ex.Message}");
                }

                finally
                {
                    process.Dispose();
                }
            }
        }
    }

    /// <summary>
    /// Empties a previous installation so that what ends up on disk is this version, not this
    /// version merged with whatever an older one left behind. The running executable is skipped:
    /// an install started from the installed copy cannot delete itself, and that file is replaced
    /// by a fresh copy at the end of the install anyway.
    /// </summary>
    private static long WritePayloadFiles(string folder, List<PayloadEntry> payload, bool silent)
    {
        var assembly = Assembly.GetExecutingAssembly();
        long totalBytes = 0;

        foreach (var entry in payload)
        {
            using var stream = assembly.GetManifestResourceStream(entry.ResourceName);

            if (stream is null)
            {
                continue;
            }

            var destination = Path.Combine(folder, entry.Name);
            Directory.CreateDirectory(Path.GetDirectoryName(destination)!);
            long written;

            using (var output = new FileStream(destination, FileMode.Create, FileAccess.Write, FileShare.None, 81920))
            {
                if (entry.Compressed)
                {
                    using var brotli = new BrotliStream(stream, CompressionMode.Decompress);
                    brotli.CopyTo(output);
                }

                else
                {
                    stream.CopyTo(output);
                }

                written = output.Length;
            }

            totalBytes += written;
            Report(silent, $"  {entry.Name} ({written / 1024.0:N0} KB)");
        }

        return totalBytes;
    }

    private static long InstallWithStaging(string target, List<PayloadEntry> payload, bool silent)
    {
        var parent = Path.GetDirectoryName(target)
            ?? throw new InvalidOperationException($"Invalid installation folder {target}.");
        Directory.CreateDirectory(parent);

        // Sweep stale staging/backup directories left behind by interrupted prior installs.
        SweepStaleStagingDirectories(parent);

        var runId = Guid
            .NewGuid()
            .ToString("N");
        var staged = Path.Combine(parent, $"xlide.new-{runId}");
        var backup = Path.Combine(parent, $"xlide.old-{runId}");

        var movedPrevious = false;
        var movedNew = false;
        long totalBytes;

        try
        {
            Directory.CreateDirectory(staged);
            totalBytes = WritePayloadFiles(staged, payload, silent);

            if (Directory.Exists(target))
            {
                // Directory.Move on the same volume fails cleanly without deleting any files if a
                // DLL or executable inside target is still mapped or locked by another process.
                if (!TryMoveDirectoryWithRetry(target, backup, out var moveError))
                {
                    throw new InvalidOperationException(
                        $"{target} has files in use and could not be replaced. Close whatever is using it and run this again.",
                        moveError
                    );
                }

                movedPrevious = true;
            }

            if (!TryMoveDirectoryWithRetry(staged, target, out var placeError))
            {
                throw new InvalidOperationException(
                    $"Could not move the staged files into {target}. Antivirus or another process may be scanning the folder; try again.",
                    placeError
                );
            }

            movedNew = true;
        }

        catch
        {
            if (movedPrevious && !movedNew && !Directory.Exists(target) && Directory.Exists(backup))
            {
                if (!TryMoveDirectoryWithRetry(backup, target, out _))
                {
                    Report(
                        silent,
                        $"Previous installation could not be restored automatically; backup remains at {backup}."
                    );
                }
            }

            if (Directory.Exists(staged))
            {
                TryDeleteDirectory(staged);
            }

            throw;
        }

        if (movedPrevious && Directory.Exists(backup))
        {
            try
            {
                TryDeleteDirectory(backup);
            }

            catch (Exception)
            {
                // Never abort registration of the swapped installation over backup cleanup.
            }
        }

        return totalBytes;
    }

    private static void SweepStaleStagingDirectories(string parent)
    {
        try
        {
            foreach (var pattern in new[] { "xlide.new-*", "xlide.old-*" })
            {
                foreach (var dir in Directory.EnumerateDirectories(parent, pattern))
                {
                    TryDeleteDirectory(dir);
                }
            }
        }

        catch (Exception) { }
    }

    private static bool TryMoveDirectoryWithRetry(string source, string destination, out Exception? error)
    {
        for (var attempt = 0; ; attempt++)
        {
            try
            {
                Directory.Move(source, destination);
                error = null;
                return true;
            }

            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                if (attempt >= 20)
                {
                    error = ex;
                    return false;
                }

                Thread.Sleep(200);
            }
        }
    }

    private static void ClearPreviousInstall(string target, bool silent)
    {
        if (!Directory.Exists(target))
        {
            return;
        }

        var self = Environment.ProcessPath;
        var removed = 0;

        foreach (var file in Directory.EnumerateFiles(target, "*", SearchOption.AllDirectories))
        {
            if (self is not null && string.Equals(file, self, StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            if (!TryDeleteWithRetry(file, out var deleteError))
            {
                // Refusing here beats installing over the top of it. A half-replaced folder is an
                // installation nobody can reason about, including us when it is reported.
                throw new InvalidOperationException(
                    $"{file} is in use and could not be replaced. Close whatever is using it and run this again.",
                    deleteError
                );
            }

            removed++;
        }

        foreach (var directory in Directory
            .EnumerateDirectories(target, "*", SearchOption.AllDirectories)
            .OrderByDescending(d => d.Length))
        {
            try
            {
                if (
                    !Directory
                        .EnumerateFileSystemEntries(directory)
                        .Any()
                )
                {
                    Directory.Delete(directory);
                }
            }

            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                // An empty folder left behind changes nothing about what runs.
            }
        }

        if (removed > 0)
        {
            Report(silent, $"  cleared {removed} file(s) from the previous installation");
        }
    }

    private static bool TryDeleteWithRetry(string path, out Exception? error)
    {
        for (var attempt = 0; ; attempt++)
        {
            try
            {
                File.Delete(path);
                error = null;
                return true;
            }

            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                if (attempt >= 20)
                {
                    error = ex;
                    return false;
                }

                Thread.Sleep(200);
            }
        }
    }

    /// <summary>
    /// Reports whether an Office host that loads the add-in is running, and which. Overwriting a
    /// loaded library silently produces an installation that appears to succeed and does not take
    /// effect until the next restart.
    /// </summary>
    private static bool IsHostRunning(out int processId, out string host)
    {
        foreach (var (processName, name) in Hosts)
        {
            var matches = Process.GetProcessesByName(processName);

            try
            {
                if (matches.Length > 0)
                {
                    processId = matches[0].Id;
                    host = name;
                    return true;
                }
            }

            finally
            {
                foreach (var process in matches)
                {
                    process.Dispose();
                }
            }
        }

        processId = 0;
        host = string.Empty;
        return false;
    }

    private static bool HasWebViewRuntime()
    {
        const string clients = @"Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}";

        foreach (var (hive, subKey) in new (RegistryKey Hive, string SubKey)[]
        {
            (Registry.LocalMachine, $@"SOFTWARE\WOW6432Node\{clients}"),
            (Registry.LocalMachine, $@"SOFTWARE\{clients}"),
            (Registry.CurrentUser, $@"SOFTWARE\{clients}")
        })
        {
            using var root = hive.OpenSubKey(subKey);

            if (root?.GetValue("pv") is string version && version.Length > 0 && version != "0.0.0.0")
            {
                return true;
            }
        }

        return false;
    }

    private static void Report(bool silent, string message)
    {
        if (!silent)
        {
            Console.WriteLine(message);
        }
    }

    private static void WaitForAcknowledgement()
    {
        if (Console.IsInputRedirected)
        {
            return;
        }

        Console.WriteLine();
        Console.Write("Press any key to close. ");

        try
        {
            Console.ReadKey(intercept: true);
        }

        catch (InvalidOperationException)
        {
            // No console is attached. Nothing to wait for.
        }

        Console.WriteLine();
    }
}
