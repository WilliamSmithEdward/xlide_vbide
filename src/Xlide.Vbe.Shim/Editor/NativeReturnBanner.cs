using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Interop;

namespace Xlide.Vbe.Shim.Editor;

/// <summary>
/// A lightweight Native AOT-safe floating Win32 pill owned by the native VBE frame while the
/// developer has temporarily switched out of XLIDE into the native VBE (#464). One click returns
/// to XLIDE without polluting Office's saved CommandBar customizations or relying on COM event sinks.
/// </summary>
internal sealed unsafe partial class NativeReturnBanner : IDisposable
{
    private const string ClassName = "XlideNativeReturnBanner";
    private const string DefaultLabelText = "Return to XLIDE";
    private const uint WsPopup = 0x80000000;
    private const uint WsClipChildren = 0x02000000;
    private const uint WsExToolWindow = 0x00000080;
    private const uint WsExNoActivate = 0x08000000;
    private const uint WmPaint = 0x000F;
    private const uint WmEraseBkgnd = 0x0014;
    private const uint WmSetCursor = 0x0020;
    private const uint WmMouseMove = 0x0200;
    private const uint WmLButtonUp = 0x0202;
    private const uint WmMouseLeave = 0x02A3;
    private const uint TmeLeave = 0x00000002;
    private const uint SwpNoActivate = 0x0010;
    private const uint SwpShowWindow = 0x0040;
    private const uint SwpHideWindow = 0x0080;
    private const int SwHide = 0;
    private const uint DtCenter = 0x00000001;
    private const uint DtVCenter = 0x00000004;
    private const uint DtSingleLine = 0x00000020;
    private const uint DtCalcRect = 0x00000400;
    private const uint DtRtlReading = 0x00020000;
    private const int Transparent = 1;
    private const int IdcHand = 32649;
    private static readonly object ClassLock = new();
    private static bool s_registered;
    private static readonly Dictionary<nint, NativeReturnBanner> s_instances = [];
    private nint _hwnd;
    private nint _font;
    private string _labelText = DefaultLabelText;
    private bool _rtl;
    private bool _hovered;
    private bool _trackingLeave;
    private bool _disposed;

    public Action? ReturnRequested { get; set; }
    public bool IsVisible => _hwnd != 0 && Win32.IsWindowVisible(_hwnd);

    public void SetLabel(string text, bool rtl = false)
    {
        var next = string.IsNullOrWhiteSpace(text) ? DefaultLabelText : text.Trim();

        if (string.Equals(_labelText, next, StringComparison.Ordinal) && _rtl == rtl)
        {
            return;
        }

        _labelText = next;
        _rtl = rtl;

        if (_hwnd != 0)
        {
            Win32.SetWindowText(_hwnd, _labelText);
            InvalidateRect(_hwnd, 0, true);
        }
    }

    public void Follow(nint frame, bool visible)
    {
        if (_disposed)
        {
            return;
        }

        if (!visible || frame == 0 || !Win32.IsWindowVisible(frame))
        {
            Hide();
            return;
        }

        if (_hwnd == 0)
        {
            Create(frame);

            if (_hwnd == 0)
            {
                return;
            }
        }

        if (!GetWindowRect(frame, out var rect))
        {
            return;
        }

        var dpi = GetDpiForWindow(frame);

        if (dpi == 0)
        {
            dpi = 96;
        }

        var minWidth = (int)Math.Round(136.0 * dpi / 96.0);
        var maxWidth = (int)Math.Round(320.0 * dpi / 96.0);
        var width = Math.Clamp(MeasureLabelWidth(_hwnd, _font, _labelText, dpi), minWidth, maxWidth);
        var height = (int)Math.Round(24.0 * dpi / 96.0);
        // Clear the native MDI child's minimize/restore/close buttons at the far right of the menu bar.
        var marginRight = (int)Math.Round(84.0 * dpi / 96.0);
        var marginTop = (int)Math.Round(34.0 * dpi / 96.0);

        var left = Math.Max(rect.Left + 8, rect.Right - width - marginRight);
        var top = rect.Top + marginTop;

        SetWindowPos(_hwnd, 0, left, top, width, height, SwpNoActivate | SwpShowWindow);
        InvalidateRect(_hwnd, 0, true);
    }

    public void Hide()
    {
        if (_hwnd != 0)
        {
            ShowWindow(_hwnd, SwHide);
        }
    }

    public void Dispose()
    {
        if (_disposed)
        {
            return;
        }

        _disposed = true;

        if (_hwnd != 0)
        {
            lock (ClassLock)
            {
                s_instances.Remove(_hwnd);
            }

            DestroyWindow(_hwnd);
            _hwnd = 0;
        }

        if (_font != 0)
        {
            DeleteObject(_font);
            _font = 0;
        }
    }

    private void Create(nint ownerFrame)
    {
        EnsureRegistered();

        var hInstance = GetModuleHandleW(null);
        var dpi = GetDpiForWindow(ownerFrame);

        if (dpi == 0)
        {
            dpi = 96;
        }

        var fontHeight = -(int)Math.Round(9.0 * dpi / 72.0);
        _font = CreateFontW(fontHeight, 0, 0, 0, 600, 0, 0, 0, 1, 0, 0, 5, 0, "Segoe UI");

        _hwnd = CreateWindowExW(
            WsExToolWindow | WsExNoActivate,
            ClassName,
            _labelText,
            WsPopup | WsClipChildren,
            0,
            0,
            136,
            26,
            ownerFrame,
            0,
            hInstance,
            0
        );

        if (_hwnd == 0)
        {
            Log.Info("native return banner: CreateWindowExW failed");
            return;
        }

        lock (ClassLock)
        {
            s_instances[_hwnd] = this;
        }
    }

    private static void EnsureRegistered()
    {
        lock (ClassLock)
        {
            if (s_registered)
            {
                return;
            }

            var hInstance = GetModuleHandleW(null);

            fixed (char* classNamePtr = ClassName)
            {
                var wc = new WndClassExW
                {
                    Size = (uint)sizeof(WndClassExW),
                    Style = 0x0003, // CS_HREDRAW | CS_VREDRAW
                    WndProc = &StaticWndProc,
                    Instance = hInstance,
                    Cursor = LoadCursorW(0, IdcHand),
                    ClassName = classNamePtr
                };
                RegisterClassExW(ref wc);
            }

            s_registered = true;
        }
    }

    [UnmanagedCallersOnly(CallConvs = [typeof(CallConvStdcall)])]
    private static nint StaticWndProc(nint hwnd, uint msg, nuint wParam, nint lParam)
    {
        NativeReturnBanner? banner;

        lock (ClassLock)
        {
            s_instances.TryGetValue(hwnd, out banner);
        }

        if (banner is not null)
        {
            switch (msg)
            {
                case WmEraseBkgnd:
                    return 1;

                case WmPaint:
                    banner.OnPaint(hwnd);
                    return 0;

                case WmSetCursor:
                    SetCursor(LoadCursorW(0, IdcHand));
                    return 1;

                case WmMouseMove:
                    banner.OnMouseMove(hwnd);
                    return 0;

                case WmMouseLeave:
                    banner._hovered = false;
                    banner._trackingLeave = false;
                    InvalidateRect(hwnd, 0, false);
                    return 0;

                case WmLButtonUp:
                    banner._hovered = false;
                    banner.ReturnRequested?.Invoke();
                    return 0;
            }
        }

        return DefWindowProcW(hwnd, msg, wParam, lParam);
    }

    private void OnMouseMove(nint hwnd)
    {
        if (!_hovered)
        {
            _hovered = true;
            InvalidateRect(hwnd, 0, false);
        }

        if (!_trackingLeave)
        {
            var tme = new TrackMouseEventStruct
            {
                Size = (uint)sizeof(TrackMouseEventStruct),
                Flags = TmeLeave,
                HwndTrack = hwnd,
                HoverTime = 0
            };
            _trackingLeave = TrackMouseEvent(ref tme);
        }
    }

    private void OnPaint(nint hwnd)
    {
        var hdc = BeginPaint(hwnd, out var ps);

        if (hdc == 0)
        {
            return;
        }

        try
        {
            GetClientRect(hwnd, out var rect);
            // COLORREF is 0x00BBGGRR: accent blue #0078D4 on hover, rich slate #1F1F1F at rest.
            var bgColor = _hovered ? 0x00D47800u : 0x00242424u;
            var borderColor = _hovered ? 0x00F0A030u : 0x00D47800u;

            var bgBrush = CreateSolidBrush(bgColor);
            var borderBrush = CreateSolidBrush(borderColor);

            try
            {
                FillRect(hdc, ref rect, bgBrush);
                FrameRect(hdc, ref rect, borderBrush);
            }

            finally
            {
                DeleteObject(bgBrush);
                DeleteObject(borderBrush);
            }

            var oldFont = _font != 0 ? SelectObject(hdc, _font) : 0;

            try
            {
                _ = SetBkMode(hdc, Transparent);
                _ = SetTextColor(hdc, 0x00FFFFFFu);
                var flags = DtCenter | DtVCenter | DtSingleLine | (_rtl ? DtRtlReading : 0u);
                _ = DrawTextW(hdc, _labelText, _labelText.Length, ref rect, flags);
            }

            finally
            {
                if (oldFont != 0)
                {
                    SelectObject(hdc, oldFont);
                }
            }
        }

        finally
        {
            EndPaint(hwnd, ref ps);
        }
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct NativeRect
    {
        public int Left;
        public int Top;
        public int Right;
        public int Bottom;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct PaintStruct
    {
        public nint Hdc;
        public int Erase;
        public NativeRect PaintRect;
        public int Restore;
        public int IncUpdate;
        public fixed byte Reserved[32];
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct TrackMouseEventStruct
    {
        public uint Size;
        public uint Flags;
        public nint HwndTrack;
        public uint HoverTime;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct WndClassExW
    {
        public uint Size;
        public uint Style;
        public delegate* unmanaged[Stdcall]<nint, uint, nuint, nint, nint> WndProc;
        public int ClsExtra;
        public int WndExtra;
        public nint Instance;
        public nint Icon;
        public nint Cursor;
        public nint Background;
        public char* MenuName;
        public char* ClassName;
        public nint IconSm;
    }

    [LibraryImport("kernel32.dll", StringMarshalling = StringMarshalling.Utf16)]
    private static partial nint GetModuleHandleW(string? moduleName);

    [LibraryImport("user32.dll")]
    private static partial ushort RegisterClassExW(ref WndClassExW wc);

    [LibraryImport("user32.dll", StringMarshalling = StringMarshalling.Utf16)]
    private static partial nint CreateWindowExW(
        uint exStyle,
        string className,
        string windowName,
        uint style,
        int x,
        int y,
        int width,
        int height,
        nint parent,
        nint menu,
        nint instance,
        nint param
    );

    [LibraryImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static partial bool DestroyWindow(nint hwnd);

    [LibraryImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static partial bool ShowWindow(nint hwnd, int cmdShow);

    [LibraryImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static partial bool SetWindowPos(nint hwnd, nint insertAfter, int x, int y, int cx, int cy, uint flags);

    [LibraryImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static partial bool GetWindowRect(nint hwnd, out NativeRect rect);

    [LibraryImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static partial bool GetClientRect(nint hwnd, out NativeRect rect);

    [LibraryImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static partial bool InvalidateRect(nint hwnd, nint rect, [MarshalAs(UnmanagedType.Bool)] bool erase);

    [LibraryImport("user32.dll")]
    private static partial nint DefWindowProcW(nint hwnd, uint msg, nuint wParam, nint lParam);

    [LibraryImport("user32.dll")]
    private static partial nint BeginPaint(nint hwnd, out PaintStruct ps);

    [LibraryImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static partial bool EndPaint(nint hwnd, ref PaintStruct ps);

    [LibraryImport("user32.dll")]
    private static partial int FillRect(nint hdc, ref NativeRect rect, nint brush);

    [LibraryImport("user32.dll")]
    private static partial int FrameRect(nint hdc, ref NativeRect rect, nint brush);

    [LibraryImport("user32.dll", StringMarshalling = StringMarshalling.Utf16)]
    private static partial int DrawTextW(nint hdc, string text, int count, ref NativeRect rect, uint format);

    [LibraryImport("user32.dll")]
    private static partial nint LoadCursorW(nint instance, int cursorId);

    [LibraryImport("user32.dll")]
    private static partial nint SetCursor(nint cursor);

    [LibraryImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static partial bool TrackMouseEvent(ref TrackMouseEventStruct tme);

    [LibraryImport("user32.dll")]
    private static partial uint GetDpiForWindow(nint hwnd);

    [LibraryImport("gdi32.dll")]
    private static partial nint CreateSolidBrush(uint color);

    [LibraryImport("gdi32.dll", StringMarshalling = StringMarshalling.Utf16)]
    private static partial nint CreateFontW(
        int height,
        int width,
        int escapement,
        int orientation,
        int weight,
        uint italic,
        uint underline,
        uint strikeOut,
        uint charSet,
        uint outPrecision,
        uint clipPrecision,
        uint quality,
        uint pitchAndFamily,
        string faceName
    );

    private static int MeasureLabelWidth(nint hwnd, nint font, string text, uint dpi)
    {
        var fallback = (int)Math.Round(136.0 * dpi / 96.0);
        var hdc = GetDC(hwnd);

        if (hdc == 0)
        {
            return fallback;
        }

        try
        {
            var oldFont = font != 0 ? SelectObject(hdc, font) : 0;

            try
            {
                var measure = new NativeRect();
                _ = DrawTextW(hdc, text, text.Length, ref measure, DtCalcRect | DtSingleLine);
                var padding = (int)Math.Round(24.0 * dpi / 96.0);
                return Math.Max(fallback, (measure.Right - measure.Left) + padding);
            }

            finally
            {
                if (oldFont != 0)
                {
                    SelectObject(hdc, oldFont);
                }
            }
        }

        finally
        {
            _ = ReleaseDC(hwnd, hdc);
        }
    }

    [LibraryImport("user32.dll")]
    private static partial nint GetDC(nint hwnd);

    [LibraryImport("user32.dll")]
    private static partial int ReleaseDC(nint hwnd, nint hdc);

    [LibraryImport("gdi32.dll")]
    private static partial nint SelectObject(nint hdc, nint obj);

    [LibraryImport("gdi32.dll")]
    private static partial int SetBkMode(nint hdc, int mode);

    [LibraryImport("gdi32.dll")]
    private static partial uint SetTextColor(nint hdc, uint color);

    [LibraryImport("gdi32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static partial bool DeleteObject(nint obj);
}
