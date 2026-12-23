using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using Xlide.Vbe.Shim.Diagnostics;

namespace Xlide.Vbe.Shim.Interop;

/// <summary>
/// The system's own "choose a folder" window.
///
/// The page cannot raise one for itself: a browser will offer a file, and only with a gesture it
/// trusts, and neither gets you a folder path. So the dialog asks the host for one and the host
/// shows the real thing, which is also the one a developer already knows how to drive: it has
/// their pinned places, their recent folders, and the address bar they can paste into.
///
/// This is the older SHBrowseForFolder rather than the Common Item Dialog, deliberately. The modern
/// one is a COM object with three interfaces to declare and an event sink to implement to preselect
/// a folder, all of it hand-written under ahead-of-time compilation where nothing can be generated
/// at run time. This is two calls and a callback, it honours a starting folder, and the window it
/// shows is the same shell control underneath.
/// </summary>
internal static unsafe partial class FolderPicker
{
    /// <summary>Show an edit box, and the newer visual style rather than the Windows 95 tree.</summary>
    private const uint BrowseNewDialogStyle = 0x0040;
    private const uint BrowseReturnOnlyFileSystemDirectories = 0x0001;

    /// <summary>Sent as the dialog comes up, which is the only chance to select a starting folder.</summary>
    private const uint OnInitialised = 1;

    /// <summary>Tells the dialog to select a folder, given as a string rather than an id list.</summary>
    private const uint SelectPathMessage = 0x0467;

    /// <summary>
    /// Asks the developer for a folder. Answers null when they close it without choosing one.
    /// </summary>
    /// <param name="owner">The window it belongs to, so it is modal to the editor rather than lost behind it.</param>
    /// <param name="title">The line above the tree, which is where the direction is said.</param>
    /// <param name="startAt">The folder to open on, when there is a sensible one.</param>
    public static string? Choose(nint owner, string title, string? startAt)
    {
        var initial = string.IsNullOrWhiteSpace(startAt) ? null : startAt;
        var idList = nint.Zero;

        try
        {
            fixed (char* titleAt = title)
            fixed (char* startAtPtr = initial)
            {
                var info = new BrowseInfo
                {
                    Owner = owner,
                    Title = (nint)titleAt,
                    Flags = BrowseNewDialogStyle | BrowseReturnOnlyFileSystemDirectories,
                    Callback = initial is null
                        ? 0
                        : (nint)(delegate* unmanaged[Stdcall]<nint, uint, nint, nint, int>)&OnBrowseEvent,
                    CallbackData = initial is null ? 0 : (nint)startAtPtr
                };

                idList = SHBrowseForFolderW(ref info);
            }

            if (idList == nint.Zero)
            {
                return null;
            }

            var path = new char[260];

            fixed (char* pathAt = path)
            {
                if (!SHGetPathFromIDListW(idList, pathAt))
                {
                    return null;
                }
            }

            var nul = Array.IndexOf(path, '\0');
            var chosen = nul >= 0 ? new string(path, 0, nul) : new string(path);
            return chosen.Length == 0 ? null : chosen;
        }

        catch (Exception ex)
        {
            Log.Error("folder: the chooser could not be shown", ex);
            return null;
        }

        finally
        {
            if (idList != nint.Zero)
            {
                // The id list is the shell's allocation and is freed with the shell's allocator.
                CoTaskMemFree(idList);
            }
        }
    }

    [UnmanagedCallersOnly(CallConvs = [typeof(CallConvStdcall)])]
    private static int OnBrowseEvent(nint dialog, uint message, nint parameter, nint data)
    {
        if (message == OnInitialised && data != 0)
        {
            _ = Win32.SendMessage(dialog, SelectPathMessage, 1, data);
        }

        return 0;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct BrowseInfo
    {
        public nint Owner;
        public nint Root;
        public nint DisplayNameBuffer;
        public nint Title;
        public uint Flags;
        public nint Callback;
        public nint CallbackData;
        public int Image;
    }

    [LibraryImport("shell32.dll")]
    private static partial nint SHBrowseForFolderW(ref BrowseInfo info);

    [LibraryImport("shell32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static partial bool SHGetPathFromIDListW(nint idList, char* path);

    [LibraryImport("ole32.dll")]
    private static partial void CoTaskMemFree(nint memory);
}
