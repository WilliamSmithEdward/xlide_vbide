using System.Runtime.InteropServices;
using Xlide.Vbe.Shim.Diagnostics;

namespace Xlide.Vbe.Shim.Interop;

/// <summary>
/// The system's own "choose a file" window, for the same reason the folder one exists next door:
/// a page can offer a file's BYTES, only behind a gesture the browser trusts, and never its path.
/// The host shows the real dialog instead - the one with the developer's pinned places, their
/// recent folders and an address bar - and hands back a path, which is what the picture loader
/// takes.
///
/// GetOpenFileName rather than the Common Item Dialog, the same call the folder picker's note
/// argues for: the modern one is three COM interfaces to hand-write under ahead-of-time
/// compilation, and this is one call with a structure. The window is the same shell control.
/// </summary>
internal static unsafe partial class FilePicker
{
    private const uint OverwritePrompt = 0x00000002; // OFN_OVERWRITEPROMPT
    private const uint MustExist = 0x00001000 | 0x00000800; // FILEMUSTEXIST | PATHMUSTEXIST
    private const uint PathMustExist = 0x00000800; // OFN_PATHMUSTEXIST
    private const uint HideReadOnly = 0x00000004;
    private const uint NoChangeDir = 0x00000008; // OFN_NOCHANGEDIR: never mutate host CurDir
    private const uint ExplorerStyle = 0x00080000;

    /// <summary>
    /// Asks the developer for a file. Answers null when they close the dialog without choosing.
    /// </summary>
    /// <param name="owner">The window it belongs to, so it is modal to the editor.</param>
    /// <param name="title">The dialog's caption, which is where the purpose is said.</param>
    /// <param name="filter">
    /// The kinds offered, as pairs of description and pattern - `[("Pictures", "*.bmp;*.png")]`.
    /// Written on the wire as the double-null-terminated run the API wants, which is the one
    /// piece of this that has to be built by hand.
    /// </param>
    /// <param name="startAt">A file or folder to open on, when there is a sensible one.</param>
    public static string? Choose(
        nint owner,
        string title,
        IReadOnlyList<(string What, string Pattern)> filter,
        string? startAt
    )
    {
        var patterns = string.Concat(filter.Select(one => $"{one.What} ({one.Pattern})\0{one.Pattern}\0")) + "\0";

        // The dialog writes the chosen path into this buffer, so it is sized for the longest
        // path Windows will hand back rather than for the longest anyone expects.
        var chosen = new char[1024];

        var directory = startAt is { Length: > 0 }
            ? (Directory.Exists(startAt) ? startAt : Path.GetDirectoryName(startAt))
            : null;

        try
        {
            fixed (char* patternsAt = patterns)
            fixed (char* chosenAt = chosen)
            fixed (char* titleAt = title)
            fixed (char* directoryAt = directory)
            {
                var request = new OpenFileName
                {
                    Size = sizeof(OpenFileName),
                    Owner = owner,
                    Filter = (nint)patternsAt,
                    FilterIndex = 1,
                    File = (nint)chosenAt,
                    MaxFile = (uint)chosen.Length,
                    InitialDirectory = directory is null ? 0 : (nint)directoryAt,
                    Title = (nint)titleAt,
                    Flags = MustExist | HideReadOnly | NoChangeDir | ExplorerStyle
                };

                if (!GetOpenFileNameW(ref request))
                {
                    return null;
                }
            }

            var nul = Array.IndexOf(chosen, '\0');
            var path = nul >= 0 ? new string(chosen, 0, nul) : new string(chosen);
            return path.Length == 0 ? null : path;
        }

        catch (Exception ex)
        {
            Log.Error("file: the chooser could not be shown", ex);
            return null;
        }
    }

    /// <summary>
    /// Asks the developer where to save a file. Answers null when they cancel the dialog.
    /// </summary>
    public static string? Save(
        nint owner,
        string title,
        IReadOnlyList<(string What, string Pattern)> filter,
        string defaultFileName,
        string defaultExtension,
        string? startAt
    )
    {
        var patterns = string.Concat(filter.Select(one => $"{one.What} ({one.Pattern})\0{one.Pattern}\0")) + "\0";
        var chosen = new char[1024];

        if (defaultFileName.Length > 0)
        {
            var copyLen = Math.Min(defaultFileName.Length, chosen.Length - 1);
            defaultFileName
                .AsSpan(0, copyLen)
                .CopyTo(chosen);
        }

        var directory = startAt is { Length: > 0 }
            ? (Directory.Exists(startAt) ? startAt : Path.GetDirectoryName(startAt))
            : null;

        try
        {
            int selectedFilterIndex;

            fixed (char* patternsAt = patterns)
            fixed (char* chosenAt = chosen)
            fixed (char* titleAt = title)
            fixed (char* directoryAt = directory)
            fixed (char* extAt = defaultExtension)
            {
                var request = new OpenFileName
                {
                    Size = sizeof(OpenFileName),
                    Owner = owner,
                    Filter = (nint)patternsAt,
                    FilterIndex = 1,
                    File = (nint)chosenAt,
                    MaxFile = (uint)chosen.Length,
                    InitialDirectory = directory is null ? 0 : (nint)directoryAt,
                    Title = (nint)titleAt,
                    DefaultExtension = defaultExtension.Length == 0 ? 0 : (nint)extAt,
                    Flags = OverwritePrompt | PathMustExist | HideReadOnly | NoChangeDir | ExplorerStyle
                };

                if (!GetSaveFileNameW(ref request))
                {
                    return null;
                }

                selectedFilterIndex = (int)request.FilterIndex;
            }

            var nul = Array.IndexOf(chosen, '\0');
            var path = nul >= 0 ? new string(chosen, 0, nul) : new string(chosen);

            if (path.Length == 0)
            {
                return null;
            }

            if (Path.GetExtension(path).Length == 0 && selectedFilterIndex >= 1 && selectedFilterIndex <= filter.Count)
            {
                var pattern = filter[selectedFilterIndex - 1].Pattern.Trim();

                if (
                    pattern.StartsWith("*.", StringComparison.Ordinal)
                    && pattern.Length > 2
                    && pattern
                        .AsSpan(2)
                        .IndexOfAny('*', '?', ';')
                        < 0
                )
                {
                    path = path.TrimEnd('.') + pattern[1..];
                }
            }

            return path;
        }

        catch (Exception ex)
        {
            Log.Error("file: the save dialog could not be shown", ex);
            return null;
        }
    }

    /// <summary>OPENFILENAMEW. Every pointer is passed as one and pinned by the caller, which is
    /// what keeps this a blittable structure the source generator will marshal.</summary>
    [StructLayout(LayoutKind.Sequential)]
    private struct OpenFileName
    {
        public int Size;
        public nint Owner;
        public nint Instance;
        public nint Filter;
        public nint CustomFilter;
        public uint MaxCustomFilter;
        public uint FilterIndex;
        public nint File;
        public uint MaxFile;
        public nint FileTitle;
        public uint MaxFileTitle;
        public nint InitialDirectory;
        public nint Title;
        public uint Flags;
        public ushort FileOffset;
        public ushort FileExtension;
        public nint DefaultExtension;
        public nint CustomData;
        public nint Hook;
        public nint Template;
        public nint Reserved;
        public uint ReservedToo;
        public uint FlagsEx;
    }

    [LibraryImport("comdlg32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static partial bool GetOpenFileNameW(ref OpenFileName request);

    [LibraryImport("comdlg32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static partial bool GetSaveFileNameW(ref OpenFileName request);
}
