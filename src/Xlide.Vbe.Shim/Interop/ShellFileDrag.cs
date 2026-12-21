using System.Runtime.InteropServices;
using Xlide.Vbe.Shim.Diagnostics;

namespace Xlide.Vbe.Shim.Interop;

/// <summary>
/// Initiates a native Windows Shell file drag (<c>CF_HDROP</c> and shell item formats) for
/// real exported files staged on disk so modules dragged out of Explorer can be dropped directly
/// onto Windows Explorer folders, the Desktop, or browser file-upload targets (#453).
/// </summary>
internal static unsafe partial class ShellFileDrag
{
    public const string TempDirectoryPrefix = "xlide-drag-";

    private const uint DropEffectCopy = 1;
    private const uint DropEffectMove = 2;
    private const ushort CfHdrop = 15;
    private const uint DvAspectContent = 1;
    private const uint TymedHGlobal = 1;

    private static readonly Guid BhidDataObject = new("b8c0bd9f-ed24-455c-83e6-d5390c4fe8c4");
    private static readonly Guid IidDataObject = new("0000010e-0000-0000-C000-000000000046");

    [StructLayout(LayoutKind.Sequential)]
    private struct FormatEtc
    {
        public ushort CfFormat;
        public nint Ptd;
        public uint DwAspect;
        public int Lindex;
        public uint Tymed;
    }

    public static bool IsMouseButtonDown() =>
        ((GetAsyncKeyState(0x01) | GetAsyncKeyState(0x02)) & unchecked((short)0x8000)) != 0;

    /// <summary>
    /// Builds a Shell <c>IDataObject</c> for one or more existing file paths on disk.
    /// Caller owns the returned COM pointer and must call <see cref="ReleaseComPointer"/>.
    /// </summary>
    public static nint CreateFileDataObject(IReadOnlyList<string> filePaths)
    {
        if (filePaths.Count == 0)
        {
            return 0;
        }

        var pidls = new nint[filePaths.Count];
        var created = 0;
        try
        {
            for (var i = 0; i < filePaths.Count; i++)
            {
                var full = Path.GetFullPath(filePaths[i]);
                var pidl = ILCreateFromPathW(full);
                if (pidl == 0)
                {
                    return 0;
                }

                pidls[created++] = pidl;
            }

            nint itemArray;
            int hr;
            fixed (nint* pidlPtr = pidls)
            {
                hr = SHCreateShellItemArrayFromIDLists((uint)created, pidlPtr, out itemArray);
            }

            if (hr < 0 || itemArray == 0)
            {
                return 0;
            }

            try
            {
                var vtbl = *(nint**)itemArray;
                var bindToHandler = (delegate* unmanaged[Stdcall]<nint, nint, Guid*, Guid*, nint*, int>)vtbl[3];
                var bhid = BhidDataObject;
                var iid = IidDataObject;
                nint dataObject = 0;
                hr = bindToHandler(itemArray, 0, &bhid, &iid, &dataObject);
                return hr >= 0 ? dataObject : 0;
            }
            finally
            {
                ReleaseComPointer(itemArray);
            }
        }
        finally
        {
            for (var i = 0; i < created; i++)
            {
                ILFree(pidls[i]);
            }
        }
    }

    public static bool HasCfHdrop(nint dataObject)
    {
        if (dataObject == 0)
        {
            return false;
        }

        var vtbl = *(nint**)dataObject;
        var queryGetData = (delegate* unmanaged[Stdcall]<nint, FormatEtc*, int>)vtbl[5];
        var format = new FormatEtc
        {
            CfFormat = CfHdrop,
            Ptd = 0,
            DwAspect = DvAspectContent,
            Lindex = -1,
            Tymed = TymedHGlobal,
        };
        return queryGetData(dataObject, &format) == 0;
    }

    public static void ReleaseComPointer(nint unknown)
    {
        if (unknown == 0)
        {
            return;
        }

        var vtbl = *(nint**)unknown;
        var release = (delegate* unmanaged[Stdcall]<nint, uint>)vtbl[2];
        release(unknown);
    }

    public static bool TryDragFiles(nint ownerHwnd, IReadOnlyList<string> filePaths, out uint performedEffect)
    {
        performedEffect = 0;
        if (filePaths.Count == 0 || !IsMouseButtonDown())
        {
            return false;
        }

        var dataObject = CreateFileDataObject(filePaths);
        if (dataObject == 0)
        {
            return false;
        }

        try
        {
            ReleaseCapture();
            var hr = SHDoDragDrop(
                ownerHwnd,
                dataObject,
                0,
                DropEffectCopy | DropEffectMove,
                out performedEffect);
            return hr >= 0 && performedEffect != 0;
        }
        catch (Exception ex)
        {
            Log.Warn($"drag-export: SHDoDragDrop failed ({ex.GetType().Name}: {ex.Message})");
            return false;
        }
        finally
        {
            ReleaseComPointer(dataObject);
        }
    }

    public static void SweepStaleStagingDirectories(TimeSpan maxAge)
    {
        try
        {
            var cutoff = DateTime.UtcNow - maxAge;
            foreach (var dir in Directory.EnumerateDirectories(Path.GetTempPath(), TempDirectoryPrefix + "*"))
            {
                try
                {
                    if (Directory.GetCreationTimeUtc(dir) < cutoff)
                    {
                        Directory.Delete(dir, recursive: true);
                    }
                }
                catch
                {
                    // Best-effort temp cleanup.
                }
            }
        }
        catch
        {
            // Ignore temp enumeration errors.
        }
    }

    [LibraryImport("shell32.dll", StringMarshalling = StringMarshalling.Utf16)]
    private static partial nint ILCreateFromPathW(string pszPath);

    [LibraryImport("shell32.dll")]
    private static partial void ILFree(nint pidl);

    [LibraryImport("shell32.dll")]
    private static partial int SHCreateShellItemArrayFromIDLists(uint cidl, nint* rgpidl, out nint ppsiItemArray);

    [LibraryImport("shell32.dll")]
    private static partial int SHDoDragDrop(nint hwnd, nint pdata, nint pdsrc, uint dwEffect, out uint pdwEffect);

    [LibraryImport("user32.dll")]
    private static partial short GetAsyncKeyState(int vKey);

    [LibraryImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static partial bool ReleaseCapture();
}
