using System.Runtime.InteropServices;

namespace Xlide.Vbe.Shim.Diagnostics;

/// <summary>
/// Renders a native window into a bottom-up 32bpp BMP for the capture route. Plain GDI
/// through its own imports - the shim is ahead-of-time compiled and carries no drawing
/// library. PW_RENDERFULLCONTENT is what makes a composited browser child appear.
/// </summary>
internal static partial class DebugCapture
{
    [LibraryImport("user32.dll")]
    private static partial nint GetDC(nint window);

    [LibraryImport("user32.dll")]
    private static partial int ReleaseDC(nint window, nint dc);

    [LibraryImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static partial bool PrintWindow(nint window, nint dc, uint flags);

    [LibraryImport("gdi32.dll")]
    private static partial nint CreateCompatibleDC(nint dc);

    [LibraryImport("gdi32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static partial bool DeleteDC(nint dc);

    [LibraryImport("gdi32.dll")]
    private static unsafe partial nint CreateDIBSection(
        nint dc,
        BitmapInfo* info,
        uint usage,
        out nint bits,
        nint section,
        uint offset
    );

    /// <summary>
    /// A window's bounds through Interop's own import, which takes a pointer where this file used
    /// to declare a second one taking `out`.
    ///
    /// Four declarations here duplicated Interop/Win32 exactly - GetWindowRect, SelectObject,
    /// DeleteObject and the Rect struct itself, field for field. Two declarations of one native
    /// function are not a style question: they are two places to get a calling convention or a
    /// struct layout wrong, in the file whose subject is what happens when you do (the 16-byte
    /// VARIANT on x64 cost a day of crashes). The six imports left below are genuinely this
    /// file's own, because nothing else in the shim captures a window.
    /// </summary>
    private static unsafe bool ReadWindowRect(nint window, out Interop.Rect rect)
    {
        Interop.Rect read = default;
        var ok = Interop.Win32.GetWindowRect(window, &read);
        rect = read;
        return ok;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct BitmapInfo
    {
        public uint Size;
        public int Width;
        public int Height;
        public ushort Planes;
        public ushort BitCount;
        public uint Compression;
        public uint SizeImage;
        public int XPelsPerMeter;
        public int YPelsPerMeter;
        public uint ClrUsed;
        public uint ClrImportant;
    }

    /// <summary>The window as a BMP file's bytes, or null when it would not render.</summary>
    public static unsafe byte[]? CaptureBmp(nint window)
    {
        if (window == 0 || !ReadWindowRect(window, out var rect))
        {
            return null;
        }

        var width = rect.Right - rect.Left;
        var height = rect.Bottom - rect.Top;

        if (width <= 0 || height <= 0)
        {
            return null;
        }

        var screen = GetDC(0);
        var memory = CreateCompatibleDC(screen);
        nint bitmap = 0;
        nint previous = 0;

        try
        {
            var info = new BitmapInfo
            {
                Size = (uint)sizeof(BitmapInfo),
                Width = width,
                Height = height,
                Planes = 1,
                BitCount = 32,
                Compression = 0
            };

            bitmap = CreateDIBSection(memory, &info, 0, out var bits, 0, 0);

            if (bitmap == 0)
            {
                return null;
            }

            previous = Interop.Win32.SelectObject(memory, bitmap);

            if (!PrintWindow(window, memory, 0x2))
            {
                return null;
            }

            var pixelBytes = width * height * 4;
            var file = new byte[14 + 40 + pixelBytes];

            // BITMAPFILEHEADER: BM, file size, reserved, offset to pixels.
            file[0] = (byte)'B';
            file[1] = (byte)'M';
            BitConverter
                .GetBytes(file.Length)
                .CopyTo(file, 2);
            BitConverter
                .GetBytes(14 + 40)
                .CopyTo(file, 10);

            // BITMAPINFOHEADER, the same shape the section was made with.
            BitConverter
                .GetBytes(40)
                .CopyTo(file, 14);
            BitConverter
                .GetBytes(width)
                .CopyTo(file, 18);
            BitConverter
                .GetBytes(height)
                .CopyTo(file, 22);
            BitConverter
                .GetBytes((ushort)1)
                .CopyTo(file, 26);
            BitConverter
                .GetBytes((ushort)32)
                .CopyTo(file, 28);
            BitConverter
                .GetBytes(pixelBytes)
                .CopyTo(file, 34);

            new ReadOnlySpan<byte>((void*)bits, pixelBytes).CopyTo(file.AsSpan(54));
            return file;
        }

        finally
        {
            if (previous != 0)
            {
                Interop.Win32.SelectObject(memory, previous);
            }

            if (bitmap != 0)
            {
                Interop.Win32.DeleteObject(bitmap);
            }

            DeleteDC(memory);
            _ = ReleaseDC(0, screen);
        }
    }

    /// <summary>
    /// Cuts a rectangle out of a captured bitmap, in the SCREEN coordinates a page reports.
    ///
    /// A whole editor frame is a big picture in which a 54-pixel drop zone is invisible, and
    /// a surface built by measuring numbers rather than looking at it is a surface built with
    /// one eye shut. The page can say where a widget is (`inspect`); this cuts that out of
    /// the frame so it can actually be seen.
    ///
    /// The rows of a bottom-up DIB run last to first, which is why the copy walks backwards.
    /// </summary>
    public static byte[]? CropBmp(byte[] source, int frameLeft, int frameTop, int x, int y, int width, int height)
    {
        ArgumentNullException.ThrowIfNull(source);

        if (source.Length < 54 || width <= 0 || height <= 0)
        {
            return null;
        }

        var fullWidth = BitConverter.ToInt32(source, 18);
        var fullHeight = BitConverter.ToInt32(source, 22);

        if (fullWidth <= 0 || fullHeight <= 0)
        {
            return null;
        }

        // Screen coordinates into the frame's own.
        var left = x - frameLeft;
        var top = y - frameTop;

        // Clamped rather than refused: a widget half off the frame is still worth seeing.
        left = Math.Clamp(left, 0, Math.Max(0, fullWidth - 1));
        top = Math.Clamp(top, 0, Math.Max(0, fullHeight - 1));
        width = Math.Clamp(width, 1, fullWidth - left);
        height = Math.Clamp(height, 1, fullHeight - top);

        var pixelBytes = width * height * 4;
        var file = new byte[54 + pixelBytes];

        file[0] = (byte)'B';
        file[1] = (byte)'M';
        BitConverter
            .GetBytes(file.Length)
            .CopyTo(file, 2);
        BitConverter
            .GetBytes(54)
            .CopyTo(file, 10);
        BitConverter
            .GetBytes(40)
            .CopyTo(file, 14);
        BitConverter
            .GetBytes(width)
            .CopyTo(file, 18);
        BitConverter
            .GetBytes(height)
            .CopyTo(file, 22);
        BitConverter
            .GetBytes((ushort)1)
            .CopyTo(file, 26);
        BitConverter
            .GetBytes((ushort)32)
            .CopyTo(file, 28);
        BitConverter
            .GetBytes(pixelBytes)
            .CopyTo(file, 34);

        for (var row = 0; row < height; row++)
        {
            // Row 0 of the crop is its BOTTOM, which sits at (top + height - 1) from the
            // frame's top, and that row lives at (fullHeight - 1 - thatRow) in the file.
            var sourceRow = fullHeight - 1 - (top + height - 1 - row);
            var from = 54 + ((sourceRow * fullWidth) + left) * 4;
            var to = 54 + row * width * 4;

            if (from < 54 || from + width * 4 > source.Length)
            {
                continue;
            }

            Array.Copy(source, from, file, to, width * 4);
        }

        return file;
    }
}
