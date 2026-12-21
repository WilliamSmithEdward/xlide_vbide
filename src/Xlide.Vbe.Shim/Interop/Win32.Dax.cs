using System.Globalization;
using System.Runtime.InteropServices;

namespace Xlide.Vbe.Shim.Interop;

/// <summary>
/// The Data Model engine's messages, read from its resource file in Excel's own process: the
/// text ADO leaves out of a refused DAX query (Core's DaxEngine says how a code finds its message).
/// </summary>
internal static unsafe partial class Win32
{
    private const uint LoadLibraryAsDatafile = 0x00000002;
    private const uint LoadLibraryAsImageResource = 0x00000020;

    /// <summary>The engine's resource file; Excel loads it beside the engine, one folder per language.</summary>
    private const string EngineMessages = "msmdsrvi_xl.rll";

    /// <summary>The engine itself, whose folder holds the resource file when Excel has not loaded it.</summary>
    private const string EngineLibrary = "msmdlocal_xl.dll";

    private static nint _engineMessages;

    [LibraryImport("kernel32.dll", EntryPoint = "GetModuleHandleW", StringMarshalling = StringMarshalling.Utf16)]
    private static partial nint GetModuleHandle(string name);

    [LibraryImport("kernel32.dll", EntryPoint = "LoadLibraryExW", SetLastError = true, StringMarshalling = StringMarshalling.Utf16)]
    private static partial nint LoadLibraryEx(string path, nint file, uint flags);

    [LibraryImport("user32.dll", EntryPoint = "LoadStringW")]
    private static partial int LoadString(nint module, uint id, char* buffer, int size);

    /// <summary>The engine's message with this id, or null when the engine is not loaded or has none.</summary>
    public static string? DataModelMessage(int id)
    {
        var module = EngineMessagesModule();
        if (module == 0 || id <= 0)
        {
            return null;
        }

        const int Size = 2048;
        var buffer = stackalloc char[Size];
        var length = LoadString(module, (uint)id, buffer, Size);
        return length > 0 ? new string(buffer, 0, length) : null;
    }

    private static nint EngineMessagesModule()
    {
        if (_engineMessages != 0)
        {
            return _engineMessages;
        }

        var loaded = GetModuleHandle(EngineMessages);
        if (loaded != 0)
        {
            return _engineMessages = loaded;
        }

        // Not loaded: it is in the engine's Resources folder, under a language's number.
        var engine = GetModuleHandle(EngineLibrary);
        if (engine == 0)
        {
            return 0;
        }

        const int PathSize = 1024;
        var path = stackalloc char[PathSize];
        var length = GetModuleFileName(engine, path, PathSize);
        if (length == 0 || length >= PathSize)
        {
            return 0;
        }

        var folder = Path.Combine(Path.GetDirectoryName(new string(path, 0, (int)length)) ?? string.Empty, "Resources");
        foreach (var language in new[] { CultureInfo.CurrentUICulture.LCID, 1033 })
        {
            var candidate = Path.Combine(folder, language.ToString(CultureInfo.InvariantCulture), EngineMessages);
            if (File.Exists(candidate))
            {
                var module = LoadLibraryEx(candidate, 0, LoadLibraryAsDatafile | LoadLibraryAsImageResource);
                if (module != 0)
                {
                    return _engineMessages = module;
                }
            }
        }

        return 0;
    }
}
