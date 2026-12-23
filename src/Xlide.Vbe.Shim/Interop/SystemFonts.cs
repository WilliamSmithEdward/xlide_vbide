using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;

namespace Xlide.Vbe.Shim.Interop;

/// <summary>
/// Enumerates installed TrueType/OpenType monospace font families on Windows via GDI
/// <c>EnumFontFamiliesExW</c> so the Settings dialog can offer the user's own installed
/// monospace fonts (including CJK/Japanese monospace fonts) offline (#462).
/// </summary>
internal static unsafe partial class SystemFonts
{
    private const byte DefaultCharSet = 1;
    private const byte PitchMask = 0x03;
    private const byte FixedPitch = 0x01;
    private const uint TrueTypeFontType = 0x0004;
    private static readonly Lazy<string[]> CachedMonospace = new(EnumerateMonospace);

    /// <summary>Installed TrueType/OpenType monospace font family names, sorted alphabetically.</summary>
    public static string[] InstalledMonospace() => CachedMonospace.Value;

    private static string[] EnumerateMonospace()
    {
        var hdc = GetDC(0);

        if (hdc == 0)
        {
            return [];
        }

        var found = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var handle = GCHandle.Alloc(found);

        try
        {
            var query = new LogFontW { CharSet = DefaultCharSet };
            _ = EnumFontFamiliesEx(hdc, ref query, &OnFont, GCHandle.ToIntPtr(handle), 0);
        }

        finally
        {
            handle.Free();
            _ = ReleaseDC(0, hdc);
        }

        var sorted = new string[found.Count];
        found.CopyTo(sorted);
        Array.Sort(sorted, StringComparer.OrdinalIgnoreCase);
        return sorted;
    }

    [UnmanagedCallersOnly(CallConvs = [typeof(CallConvStdcall)])]
    private static int OnFont(LogFontW* logFont, nint textMetric, uint fontType, nint lParam)
    {
        if (logFont is null || lParam == 0)
        {
            return 1;
        }

        // Only TrueType/OpenType fixed-pitch fonts render reliably in WebView2/DirectWrite.
        if ((fontType & TrueTypeFontType) == 0 || (logFont->PitchAndFamily & PitchMask) != FixedPitch)
        {
            return 1;
        }

        var raw = new ReadOnlySpan<char>(logFont->FaceName, 32);
        var nul = raw.IndexOf('\0');
        var slice = (nul >= 0 ? raw[..nul] : raw).Trim();

        // Skip empty faces and '@'-prefixed vertical CJK writing variants.
        if (slice.IsEmpty || slice[0] == '@')
        {
            return 1;
        }

        if (GCHandle.FromIntPtr(lParam).Target is HashSet<string> set)
        {
            set.Add(slice.ToString());
        }

        return 1;
    }

    [StructLayout(LayoutKind.Sequential, CharSet = System.Runtime.InteropServices.CharSet.Unicode)]
    private struct LogFontW
    {
        public int Height;
        public int Width;
        public int Escapement;
        public int Orientation;
        public int Weight;
        public byte Italic;
        public byte Underline;
        public byte StrikeOut;
        public byte CharSet;
        public byte OutPrecision;
        public byte ClipPrecision;
        public byte Quality;
        public byte PitchAndFamily;
        public fixed char FaceName[32];
    }

    [LibraryImport("gdi32.dll", EntryPoint = "EnumFontFamiliesExW")]
    private static partial int EnumFontFamiliesEx(
        nint hdc,
        ref LogFontW logFont,
        delegate* unmanaged[Stdcall]<LogFontW*, nint, uint, nint, int> callback,
        nint lParam,
        uint flags
    );

    [LibraryImport("user32.dll")]
    private static partial nint GetDC(nint hwnd);

    [LibraryImport("user32.dll")]
    private static partial int ReleaseDC(nint hwnd, nint hdc);
}
