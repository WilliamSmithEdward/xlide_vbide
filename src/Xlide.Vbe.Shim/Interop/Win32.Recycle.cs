using System.Runtime.InteropServices;

namespace Xlide.Vbe.Shim.Interop;

/// <summary>
/// Moving a file to the Recycle Bin rather than deleting it, so a script deleted from the
/// Explorer can be brought back the way any file can.
/// </summary>
internal static unsafe partial class Win32
{
    private const uint FileOperationDelete = 3;          // FO_DELETE
    private const ushort FileOperationSilent = 0x0004;   // FOF_SILENT
    private const ushort FileOperationNoConfirm = 0x0010; // FOF_NOCONFIRMATION: the page asked already
    private const ushort FileOperationAllowUndo = 0x0040; // FOF_ALLOWUNDO: the Recycle Bin
    private const ushort FileOperationNoErrorUi = 0x0400; // FOF_NOERRORUI: the caller reports

    // SHFILEOPSTRUCTW. shellapi.h packs it to 1 byte in 32-bit builds only, so the BOOL after
    // fFlags sits at a different offset there: one layout for each width.
    [StructLayout(LayoutKind.Sequential)]
    private struct FileOperation64
    {
        public nint Window;
        public uint Function;
        public nint From;
        public nint To;
        public ushort Flags;
        public int AnyAborted;
        public nint NameMappings;
        public nint ProgressTitle;
    }

    [StructLayout(LayoutKind.Sequential, Pack = 1)]
    private struct FileOperation32
    {
        public nint Window;
        public uint Function;
        public nint From;
        public nint To;
        public ushort Flags;
        public int AnyAborted;
        public nint NameMappings;
        public nint ProgressTitle;
    }

    [LibraryImport("shell32.dll", EntryPoint = "SHFileOperationW")]
    private static partial int FileOperationRun64(FileOperation64* operation);

    [LibraryImport("shell32.dll", EntryPoint = "SHFileOperationW")]
    private static partial int FileOperationRun32(FileOperation32* operation);

    /// <summary>Moves one file to the Recycle Bin. True when it is gone from where it was.</summary>
    public static bool RecycleFile(string path)
    {
        // pFrom is a list of paths ended by an empty one: two NULs after the last path.
        var from = Marshal.StringToHGlobalUni(path + "\0");
        try
        {
            const ushort flags = FileOperationSilent | FileOperationNoConfirm | FileOperationAllowUndo | FileOperationNoErrorUi;
            int result;
            int aborted;
            if (sizeof(nint) == 8)
            {
                var operation = new FileOperation64 { Function = FileOperationDelete, From = from, Flags = flags };
                result = FileOperationRun64(&operation);
                aborted = operation.AnyAborted;
            }
            else
            {
                var operation = new FileOperation32 { Function = FileOperationDelete, From = from, Flags = flags };
                result = FileOperationRun32(&operation);
                aborted = operation.AnyAborted;
            }

            return result == 0 && aborted == 0 && !File.Exists(path);
        }
        finally
        {
            Marshal.FreeHGlobal(from);
        }
    }
}
