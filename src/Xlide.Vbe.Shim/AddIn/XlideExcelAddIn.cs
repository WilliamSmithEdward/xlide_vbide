using System.Runtime.InteropServices;
using System.Runtime.InteropServices.Marshalling;
using Xlide.Vbe.Shim.Com;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Editor;
using Xlide.Vbe.Shim.Interop;

namespace Xlide.Vbe.Shim.AddIn;

/// <summary>
/// THE EXCEL COM ADD-IN: the xlide button on Excel's ribbon (Developer tab, beside Visual Basic).
///
/// The same library as the VBE's add-in, as a second class Excel loads at its own start
/// (Software\Microsoft\Office\Excel\Addins\Xlide.ExcelAddIn). It is only the button: everything
/// xlide does stays in the VBE's add-in, which owns the session. The VBE's add-in is loaded by the
/// VBE when it comes up, and before that there is no session to show, so a click that finds none
/// brings the VBE up first:
///
///  - through the object model (Application.VBE) when VBA project access is trusted. That makes
///    the VBE, and loads its add-ins, without its window ever showing;
///  - otherwise through the ribbon's own Visual Basic command, which needs no trust and shows the
///    VBE's window. The window is hidden again once xlide is up, as if the developer had closed it.
///
/// Then the session starts xlide.exe (or brings it forward). With editor.window set to draw over
/// the VBE instead, opening xlide IS opening the VBE, and the button does that.
/// </summary>
[GeneratedComClass]
internal sealed partial class XlideExcelAddIn : IDTExtensibility2, IRibbonExtensibility, IDispatch, IDisposable
{
    private DispatchObject? _excel;

    private const int OpenDispId = 0x101;
    private const int ImageDispId = 0x102;

    /// <summary>The ribbon id of Excel's workbook window: the only ribbon the button belongs on.</summary>
    private const string WorkbookRibbon = "Microsoft.Excel.Workbook";

    private const string RibbonXml =
        """
        <customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui">
          <ribbon>
            <tabs>
              <tab idMso="TabDeveloper">
                <group id="XlideGroup" label="xlide" insertAfterMso="GroupCode">
                  <button id="XlideOpen" label="xlide" size="large" onAction="XlideOpen" getImage="XlideImage"
                          screentip="Open xlide" />
                </group>
              </tab>
            </tabs>
          </ribbon>
        </customUI>
        """;

    public void Dispose()
    {
        _excel?.Dispose();
        _excel = null;
    }

    public int OnConnection(nint application, ExtConnectMode connectMode, nint addInInstance, nint custom)
    {
        try
        {
            Log.Initialize();
            Log.Info($"excel add-in: connected, mode {connectMode}");
            _excel?.Dispose();
            _excel = DispatchObject.AttachBorrowed(application);
            if (_excel is null)
            {
                Log.Error("excel add-in: the application is not an automation object");
            }
        }
        catch (Exception ex)
        {
            Log.Error("excel add-in: OnConnection failed", ex);
        }

        // A failure would make Excel disable the add-in for the user; the button just does nothing.
        return HResult.Ok;
    }

    public int OnDisconnection(ExtDisconnectMode disconnectMode, nint custom)
    {
        Log.Info($"excel add-in: disconnected, mode {disconnectMode}");
        Dispose();
        return HResult.Ok;
    }

    public int OnAddInsUpdate(nint custom) => HResult.Ok;

    public int OnStartupComplete(nint custom) => HResult.Ok;

    public int OnBeginShutdown(nint custom) => HResult.Ok;

    public int GetCustomUI(nint ribbonId, out nint ribbonXml)
    {
        ribbonXml = 0;
        try
        {
            var id = ribbonId == 0 ? string.Empty : Marshal.PtrToStringBSTR(ribbonId);
            Log.Info($"excel add-in: ribbon asked for {id}");
            if (string.Equals(id, WorkbookRibbon, StringComparison.Ordinal))
            {
                ribbonXml = Marshal.StringToBSTR(RibbonXml);
            }
        }
        catch (Exception ex)
        {
            Log.Error("excel add-in: the ribbon markup could not be given", ex);
        }

        return HResult.Ok;
    }

    /// <summary>
    /// The button. Runs on Excel's thread, inside the click; it never waits for anything, because
    /// what it waits for (the VBE's add-in) comes up on this same thread.
    /// </summary>
    private void Open()
    {
        if (XlideAddIn.Current?.Session is { IsReadyForRibbon: true } running)
        {
            Log.Info("excel add-in: the session is up, opening xlide");
            running.OpenFromRibbon(hideEditor: false);
            return;
        }

        if (_excel is null)
        {
            return;
        }

        var frame = CodePaneTracker.MainWindow();
        var editorWasShown = frame != 0 && Win32.IsWindowVisible(frame);
        RibbonOpen.Request(hideEditor: false);

        // The quiet way: the VBE made through the object model loads its add-ins with no window.
        if (!editorWasShown && Environment.GetEnvironmentVariable("XLIDE_RIBBON_NO_VBOM") != "1")
        {
            try
            {
                using var vbe = _excel.GetObject("VBE");
                Log.Info(vbe is null ? "excel add-in: Application.VBE answered nothing" : "excel add-in: the VBE came up through the object model");
            }
            catch (Exception ex)
            {
                // Error 1004 when VBA project access is not trusted: the expected answer then.
                Log.Info($"excel add-in: Application.VBE refused ({ex.Message.Trim()}); opening the VBE instead");
            }

            if (XlideAddIn.Current?.Session is { } quiet)
            {
                quiet.TakeRibbonOpen();
                return;
            }
        }

        // The ribbon's own command: no trust needed, and the VBE's window shows.
        RibbonOpen.Request(hideEditor: !editorWasShown);
        try
        {
            using var bars = _excel.GetObject("CommandBars");
            bars?.Invoke("ExecuteMso", "VisualBasic");
        }
        catch (Exception ex)
        {
            Log.Error("excel add-in: the VBE could not be opened", ex);
        }

        if (XlideAddIn.Current?.Session is { } session)
        {
            session.TakeRibbonOpen();
            if (!editorWasShown)
            {
                session.HideEditorWindowAfterRibbon();
            }

            return;
        }

        Log.Warn("excel add-in: the VBE is up but xlide's VBE add-in did not connect");
        _ = MessageBox(GetForegroundWindow(),
            "The xlide add-in for the Visual Basic Editor did not load.\n\n"
            + "In the Visual Basic Editor, open Add-Ins > Add-In Manager, and tick Loaded/Unloaded and Load on Startup for xlide.",
            "xlide", 0x40);
    }

    /// <summary>
    /// The button's picture: xlide's icon, as the IPictureDisp a getImage callback answers. A
    /// 32-bit bitmap with its alpha, which is what the ribbon draws; it does not draw an icon-type
    /// picture at all. Sized for the screen, so a high-DPI ribbon is not scaling a 32-pixel image up.
    /// </summary>
    private static unsafe nint Image()
    {
        if (ShimModule.SharedDirectory is not { } directory)
        {
            return 0;
        }

        var file = Path.Combine(directory, "xlide.ico");
        if (!File.Exists(file))
        {
            Log.Warn($"excel add-in: no icon at {file}");
            return 0;
        }

        var size = (int)Math.Clamp(32 * GetDpiForSystem() / 96, 32, 128);
        var icon = Win32.LoadImage(0, file, Win32.ImageIcon, size, size, Win32.LrLoadFromFile);
        if (icon == 0)
        {
            Log.Warn($"excel add-in: {file} could not be loaded at {size}px");
            return 0;
        }

        var dc = CreateCompatibleDC(0);
        nint bitmap = 0;
        try
        {
            var header = new BitmapInfoHeader
            {
                Size = sizeof(BitmapInfoHeader),
                Width = size,
                Height = -size,
                Planes = 1,
                BitCount = 32,
            };
            bitmap = CreateDIBSection(dc, ref header, 0, out _, 0, 0);
            if (bitmap == 0)
            {
                return 0;
            }

            var previous = SelectObject(dc, bitmap);
            _ = DrawIconEx(dc, 0, 0, icon, size, size, 0, 0, 3);
            _ = SelectObject(dc, previous);
        }
        finally
        {
            _ = DeleteDC(dc);
            _ = Win32.DestroyIcon(icon);
        }

        var described = new PictureDescription { Size = sizeof(PictureDescription), Type = PictureTypeBitmap, Handle = bitmap };
        var iid = PictureDispIid;

        // fOwn: the picture frees the bitmap with itself.
        if (OleCreatePictureIndirect(ref described, ref iid, 1, out var picture) < 0 || picture == 0)
        {
            _ = DeleteObject(bitmap);
            return 0;
        }

        Log.Info($"excel add-in: gave the ribbon its picture ({size}px)");
        return picture;
    }

    public int GetTypeInfoCount(out uint count) => Dispatch.NoTypeInfoCount(out count);

    public int GetTypeInfo(uint typeInfoIndex, uint lcid, out nint typeInfo) => Dispatch.NoTypeInfo(out typeInfo);

    public int GetIDsOfNames(in Guid riid, nint names, uint nameCount, uint lcid, nint dispIds) =>
        Dispatch.ResolveNames(names, nameCount, dispIds, static name => name switch
        {
            "XlideOpen" => OpenDispId,
            "XlideImage" => ImageDispId,
            _ => DispId.Unknown,
        });

    public unsafe int Invoke(
        int dispIdMember,
        in Guid riid,
        uint lcid,
        ushort flags,
        nint dispParams,
        nint result,
        nint exceptionInfo,
        nint argumentError)
    {
        try
        {
            switch (dispIdMember)
            {
                case OpenDispId:
                    Open();
                    return HResult.Ok;

                case ImageDispId:
                    var picture = Image();
                    if (result != 0)
                    {
                        *(ComVariant*)result = picture == 0
                            ? default
                            : ComVariant.CreateRaw(VarEnum.VT_DISPATCH, picture);
                    }
                    else if (picture != 0)
                    {
                        _ = Marshal.Release(picture);
                    }

                    return HResult.Ok;

                default:
                    return HResult.DispMemberNotFound;
            }
        }
        catch (Exception ex)
        {
            Log.Error($"excel add-in: ribbon callback {dispIdMember} failed", ex);
            return HResult.Ok;
        }
    }

    private const int PictureTypeBitmap = 1;

    /// <summary>BITMAPINFOHEADER, with no colour table after it: 32-bit pixels need none.</summary>
    [StructLayout(LayoutKind.Sequential)]
    private struct BitmapInfoHeader
    {
        public int Size;
        public int Width;
        public int Height;
        public short Planes;
        public short BitCount;
        public int Compression;
        public int SizeImage;
        public int XPelsPerMeter;
        public int YPelsPerMeter;
        public int ClrUsed;
        public int ClrImportant;
    }

    [LibraryImport("user32.dll")]
    private static partial uint GetDpiForSystem();

    [LibraryImport("gdi32.dll")]
    private static partial nint CreateCompatibleDC(nint dc);

    [LibraryImport("gdi32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static partial bool DeleteDC(nint dc);

    [LibraryImport("gdi32.dll")]
    private static partial nint CreateDIBSection(nint dc, ref BitmapInfoHeader header, uint usage, out nint bits, nint section, uint offset);

    [LibraryImport("gdi32.dll")]
    private static partial nint SelectObject(nint dc, nint gdiObject);

    [LibraryImport("gdi32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static partial bool DeleteObject(nint gdiObject);

    [LibraryImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static partial bool DrawIconEx(nint dc, int x, int y, nint icon, int width, int height, uint step, nint brush, uint flags);

    /// <summary>IID_IPictureDisp.</summary>
    private static readonly Guid PictureDispIid = new("7bf80981-bf32-101a-8bbb-00aa00300cab");

    /// <summary>PICTDESC for a bitmap: the handle, then the palette (none).</summary>
    [StructLayout(LayoutKind.Sequential)]
    private struct PictureDescription
    {
        public int Size;
        public int Type;
        public nint Handle;
        public nint Unused;
    }

    [LibraryImport("oleaut32.dll")]
    private static partial int OleCreatePictureIndirect(ref PictureDescription described, ref Guid iid, int own, out nint picture);

    [LibraryImport("user32.dll")]
    private static partial nint GetForegroundWindow();

    [LibraryImport("user32.dll", EntryPoint = "MessageBoxW", StringMarshalling = StringMarshalling.Utf16)]
    private static partial int MessageBox(nint owner, string text, string caption, uint type);
}
