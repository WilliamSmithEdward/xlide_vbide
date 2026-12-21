using Microsoft.Win32;
using Xlide.Vbe.Core;
using Xlide.Vbe.Core.Registration;

namespace Xlide.Vbe.Register;

/// <summary>
/// Applies, removes, or prints the add-in registration.
///
/// The installer writes the same values from its own authoring. Both come from
/// <see cref="RegistrationPlan"/>, and a test asserts the two agree, so this tool and a real
/// installation cannot drift apart.
/// </summary>
internal static class Program
{
    private static int Main(string[] args)
    {
        try
        {
            var options = Options.Parse(args);
            if (options is null)
            {
                PrintUsage();
                return 2;
            }

            var entries = RegistrationPlan.Build(options.ShimPath, options.Bitness, RegistryScope.CurrentUser);

            switch (options.Action)
            {
                case Action.Print:
                    foreach (var entry in entries)
                    {
                        var name = entry.Name ?? "(default)";
                        var kind = entry.IsDword ? "DWORD" : "SZ";
                        Console.WriteLine($"HKCU\\{entry.Path}\\{name} = {entry.Value} [{kind}]");
                    }

                    break;

                case Action.Apply:
                    Apply(entries);
                    Console.WriteLine($"Registered {ProductIdentity.AddInProgId} for {options.Bitness} Office.");
                    Console.WriteLine($"Server: {options.ShimPath}");
                    break;

                case Action.Remove:
                    Remove();
                    Console.WriteLine($"Removed {ProductIdentity.AddInProgId}.");
                    break;
            }

            return 0;
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"error: {ex.Message}");
            return 1;
        }
    }

    private static void Apply(IReadOnlyList<RegistryEntry> entries)
    {
        foreach (var entry in entries)
        {
            using var key = Registry.CurrentUser.CreateSubKey(entry.Path, writable: true);
            if (key is null)
            {
                throw new InvalidOperationException($"Could not create HKCU\\{entry.Path}.");
            }

            if (entry.IsDword)
            {
                key.SetValue(entry.Name, int.Parse(entry.Value, System.Globalization.CultureInfo.InvariantCulture), RegistryValueKind.DWord);
            }
            else
            {
                key.SetValue(entry.Name, entry.Value, RegistryValueKind.String);
            }
        }
    }

    private static void Remove()
    {
        // Inspect before deleting: only remove keys that name this product.
        //
        // Both widths, whichever one was registered. They share the ProgID, so taking one
        // width's class and the ProgID while leaving the other's add-in key would leave an
        // entry the editor lists and cannot load.
        foreach (var bitness in new[] { HostBitness.X64, HostBitness.X86 })
        {
            DeleteSubTreeIfPresent($@"{RegistrationPlan.AddInsKeyPath(bitness)}\{ProductIdentity.AddInProgId}");
            DeleteSubTreeIfPresent(RegistrationPlan.ClassKeyPath(bitness, RegistryScope.CurrentUser));
            DeleteSubTreeIfPresent(RegistrationPlan.ExcelClassKeyPath(bitness, RegistryScope.CurrentUser));
        }

        DeleteSubTreeIfPresent($@"{RegistrationPlan.ClassesRoot(RegistryScope.CurrentUser)}\{ProductIdentity.AddInProgId}");
        DeleteSubTreeIfPresent(RegistrationPlan.ExcelAddInKeyPath);
        DeleteSubTreeIfPresent($@"{RegistrationPlan.ClassesRoot(RegistryScope.CurrentUser)}\{ProductIdentity.ExcelAddInProgId}");
    }

    private static void DeleteSubTreeIfPresent(string path)
    {
        using var probe = Registry.CurrentUser.OpenSubKey(path);
        if (probe is null)
        {
            return;
        }

        probe.Dispose();
        Registry.CurrentUser.DeleteSubKeyTree(path, throwOnMissingSubKey: false);
        Console.WriteLine($"removed HKCU\\{path}");
    }

    private static void PrintUsage()
    {
        Console.WriteLine("""
            xlide-register --apply|--remove|--print [options]

              --shim <path>       Path to Xlide.Vbe.Shim.dll. Required for --apply and --print.
              --bitness x64|x86   Office bitness to register for. Defaults to x64. The shim
                                  named must be of that width. --remove removes both.

            Registration is per user and needs no administrator rights.
            """);
    }

    private enum Action
    {
        Apply,
        Remove,
        Print,
    }

    private sealed record Options(Action Action, string ShimPath, HostBitness Bitness)
    {
        public static Options? Parse(string[] args)
        {
            Action? action = null;
            string? shim = null;
            var bitness = HostBitness.X64;

            for (var i = 0; i < args.Length; i++)
            {
                switch (args[i])
                {
                    case "--apply":
                        action = Action.Apply;
                        break;
                    case "--remove":
                        action = Action.Remove;
                        break;
                    case "--print":
                        action = Action.Print;
                        break;
                    case "--shim" when i + 1 < args.Length:
                        shim = Path.GetFullPath(args[++i]);
                        break;
                    case "--bitness" when i + 1 < args.Length:
                        bitness = args[++i].Equals("x86", StringComparison.OrdinalIgnoreCase)
                            ? HostBitness.X86
                            : HostBitness.X64;
                        break;
                    default:
                        return null;
                }
            }

            if (action is null)
            {
                return null;
            }

            if (action != Action.Remove)
            {
                if (shim is null)
                {
                    Console.Error.WriteLine("error: --shim is required.");
                    return null;
                }

                if (!File.Exists(shim))
                {
                    Console.Error.WriteLine($"error: no such file: {shim}");
                    return null;
                }
            }

            return new Options(action.Value, shim ?? string.Empty, bitness);
        }
    }
}
