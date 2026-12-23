using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using Xlide.Vbe.Shim.Diagnostics;

namespace Xlide.Vbe.Shim.Interop;

/// <summary>
/// Initiates native Windows Shell file drags (<c>CF_HDROP</c>) and plain-text OLE drags
/// (<c>CF_UNICODETEXT</c>) so modules and procedures dragged out of Explorer can be dropped onto
/// Windows Explorer, text editors, or browsers (#453), and seamlessly cancels back to XLIDE's
/// internal drag mode when the pointer re-enters the XLIDE window.
/// </summary>
internal static unsafe partial class ShellFileDrag
{
    public const string TempDirectoryPrefix = "xlide-drag-";
    private const uint DropEffectCopy = 1;
    private const uint DropEffectMove = 2;
    private const ushort CfUnicodeText = 13;
    private const ushort CfHdrop = 15;
    private const uint DvAspectContent = 1;
    private const uint TymedHGlobal = 1;
    private const uint DataDirGet = 1;
    private const uint GmemMoveable = 0x0002;
    private const uint MkLButton = 0x0001;
    private const int S_OK = 0;
    private const int DRAGDROP_S_DROP = 0x00040100;
    private const int DRAGDROP_S_CANCEL = 0x00040101;
    private const int DRAGDROP_S_USEDEFAULTCURSORS = 0x00040102;
    private const int DATA_S_SAMEFORMATETC = 0x00040130;
    private const int E_NOINTERFACE = unchecked((int)0x80004002);
    private const int E_NOTIMPL = unchecked((int)0x80004001);
    private const int E_POINTER = unchecked((int)0x80004003);
    private const int E_OUTOFMEMORY = unchecked((int)0x8007000E);
    private const int DV_E_FORMATETC = unchecked((int)0x80040064);
    private const int OLE_E_ADVISENOTSUPPORTED = unchecked((int)0x80040003);
    private static readonly Guid BhidDataObject = new("b8c0bd9f-ed24-455c-83e6-d5390c4fe8c4");
    private static readonly Guid IidIUnknown = new("00000000-0000-0000-C000-000000000046");
    private static readonly Guid IidDataObject = new("0000010e-0000-0000-C000-000000000046");
    private static readonly Guid IidDropSource = new("00000121-0000-0000-C000-000000000046");
    private static readonly DropSourceVtbl* SharedDropSourceVtbl = CreateDropSourceVtbl();
    private static readonly DataObjectVtbl* SharedDataObjectVtbl = CreateDataObjectVtbl();

    [StructLayout(LayoutKind.Sequential)]
    private struct FormatEtc
    {
        public ushort CfFormat;
        public nint Ptd;
        public uint DwAspect;
        public int Lindex;
        public uint Tymed;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct StgMedium
    {
        public uint Tymed;
        public nint HGlobal;
        public nint PUnkForRelease;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct Point
    {
        public int X;
        public int Y;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct Rect
    {
        public int Left;
        public int Top;
        public int Right;
        public int Bottom;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct DropSourceVtbl
    {
        public delegate* unmanaged[Stdcall]<nint, Guid*, nint*, int> QueryInterface;
        public delegate* unmanaged[Stdcall]<nint, uint> AddRef;
        public delegate* unmanaged[Stdcall]<nint, uint> Release;
        public delegate* unmanaged[Stdcall]<nint, int, uint, int> QueryContinueDrag;
        public delegate* unmanaged[Stdcall]<nint, uint, int> GiveFeedback;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct ReentryDropSource
    {
        public DropSourceVtbl* Vtbl;
        public int RefCount;
        public int HasBounds;
        public int Left;
        public int Top;
        public int Right;
        public int Bottom;
        public int WasOutside;
        public int Reentered;
        public int LastX;
        public int LastY;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct DataObjectVtbl
    {
        public delegate* unmanaged[Stdcall]<nint, Guid*, nint*, int> QueryInterface;
        public delegate* unmanaged[Stdcall]<nint, uint> AddRef;
        public delegate* unmanaged[Stdcall]<nint, uint> Release;
        public delegate* unmanaged[Stdcall]<nint, FormatEtc*, StgMedium*, int> GetData;
        public delegate* unmanaged[Stdcall]<nint, FormatEtc*, StgMedium*, int> GetDataHere;
        public delegate* unmanaged[Stdcall]<nint, FormatEtc*, int> QueryGetData;
        public delegate* unmanaged[Stdcall]<nint, FormatEtc*, FormatEtc*, int> GetCanonicalFormatEtc;
        public delegate* unmanaged[Stdcall]<nint, FormatEtc*, StgMedium*, int, int> SetData;
        public delegate* unmanaged[Stdcall]<nint, uint, nint*, int> EnumFormatEtc;
        public delegate* unmanaged[Stdcall]<nint, FormatEtc*, uint, nint, uint*, int> DAdvise;
        public delegate* unmanaged[Stdcall]<nint, uint, int> DUnadvise;
        public delegate* unmanaged[Stdcall]<nint, nint*, int> EnumDAdvise;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct UnicodeTextDataObject
    {
        public DataObjectVtbl* Vtbl;
        public int RefCount;
        public char* TextBuffer;
        public int CharCount;
    }

    public static bool IsMouseButtonDown() =>
        ((GetAsyncKeyState(0x01) | GetAsyncKeyState(0x02)) & unchecked((short)0x8000)) != 0;

    public static bool IsShiftDown() => (GetAsyncKeyState(0x10) & unchecked((short)0x8000)) != 0;

    public static bool IsEscapeDown() => (GetAsyncKeyState(0x1B) & unchecked((short)0x8000)) != 0;

    public static bool TryGetCursorPosition(out int screenX, out int screenY)
    {
        if (GetCursorPos(out var pt))
        {
            screenX = pt.X;
            screenY = pt.Y;
            return true;
        }

        screenX = 0;
        screenY = 0;
        return false;
    }

    public static bool IsPointInsideWindow(nint hwnd, int screenX, int screenY)
    {
        if (hwnd == 0 || !GetWindowRect(hwnd, out var rect))
        {
            return false;
        }

        return screenX >= rect.Left && screenX <= rect.Right && screenY >= rect.Top && screenY <= rect.Bottom;
    }

    /// <summary>
    /// Converts a screen-space cursor coordinate into WebView2 CSS client coordinates on
    /// <paramref name="hwnd"/>.
    /// </summary>
    public static bool TryScreenToClientCss(nint hwnd, int screenX, int screenY, out double clientX, out double clientY)
    {
        clientX = 0;
        clientY = 0;

        if (hwnd == 0)
        {
            return false;
        }

        var pt = new Point
        {
            X = screenX,
            Y = screenY
        };

        if (!ScreenToClient(hwnd, ref pt))
        {
            return false;
        }

        var dpi = GetDpiForWindow(hwnd);
        var scale = dpi > 0 ? dpi / 96.0 : 1.0;
        clientX = pt.X / scale;
        clientY = pt.Y / scale;
        return true;
    }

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
            Tymed = TymedHGlobal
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

    public static bool TryDragFiles(
        nint ownerHwnd,
        nint reentryHwnd,
        IReadOnlyList<string> filePaths,
        out uint performedEffect,
        out bool reenteredWindow,
        out int reentryScreenX,
        out int reentryScreenY
    )
    {
        performedEffect = 0;
        reenteredWindow = false;
        reentryScreenX = 0;
        reentryScreenY = 0;

        if (filePaths.Count == 0 || !IsMouseButtonDown())
        {
            return false;
        }

        var dataObject = CreateFileDataObject(filePaths);

        if (dataObject == 0)
        {
            return false;
        }

        var dropSource = CreateReentryDropSource(reentryHwnd);

        try
        {
            ReleaseCapture();
            var hr = SHDoDragDrop(
                ownerHwnd,
                dataObject,
                (nint)dropSource,
                DropEffectCopy | DropEffectMove,
                out performedEffect
            );

            if (dropSource != null && dropSource->Reentered != 0)
            {
                reenteredWindow = true;
                reentryScreenX = dropSource->LastX;
                reentryScreenY = dropSource->LastY;
                return false;
            }

            return hr >= 0 && performedEffect != 0;
        }

        catch (Exception ex)
        {
            Log.Warn($"drag-export: SHDoDragDrop failed ({ex.GetType().Name}: {ex.Message})");
            return false;
        }

        finally
        {
            if (dropSource != null)
            {
                ReleaseDropSource(dropSource);
            }

            ReleaseComPointer(dataObject);
        }
    }

    /// <summary>
    /// Initiates a plain-text (<c>CF_UNICODETEXT</c>) OLE drag for a VBA procedure dragged out of
    /// Explorer, cancelling back to XLIDE if the pointer re-enters <paramref name="reentryHwnd"/>.
    /// </summary>
    public static bool TryDragText(
        nint reentryHwnd,
        string text,
        out uint performedEffect,
        out bool reenteredWindow,
        out int reentryScreenX,
        out int reentryScreenY
    )
    {
        performedEffect = 0;
        reenteredWindow = false;
        reentryScreenX = 0;
        reentryScreenY = 0;

        if (string.IsNullOrEmpty(text) || !IsMouseButtonDown())
        {
            return false;
        }

        var dataObject = CreateUnicodeTextDataObject(text);

        if (dataObject == null)
        {
            return false;
        }

        var dropSource = CreateReentryDropSource(reentryHwnd);

        try
        {
            ReleaseCapture();
            var hr = DoDragDrop((nint)dataObject, (nint)dropSource, DropEffectCopy, out performedEffect);

            if (dropSource != null && dropSource->Reentered != 0)
            {
                reenteredWindow = true;
                reentryScreenX = dropSource->LastX;
                reentryScreenY = dropSource->LastY;
                return false;
            }

            return hr >= 0 && performedEffect != 0;
        }

        catch (Exception ex)
        {
            Log.Warn($"drag-text: DoDragDrop failed ({ex.GetType().Name}: {ex.Message})");
            return false;
        }

        finally
        {
            if (dropSource != null)
            {
                ReleaseDropSource(dropSource);
            }

            ReleaseDataObject(dataObject);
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

    private static ReentryDropSource* CreateReentryDropSource(nint reentryHwnd)
    {
        var src = (ReentryDropSource*)NativeMemory.AllocZeroed((nuint)sizeof(ReentryDropSource));
        src->Vtbl = SharedDropSourceVtbl;
        src->RefCount = 1;

        if (reentryHwnd != 0 && GetWindowRect(reentryHwnd, out var rect))
        {
            // Inset by 4px so hovering right on the 1px window border does not thrash modes.
            const int inset = 4;
            src->HasBounds = 1;
            src->Left = rect.Left + inset;
            src->Top = rect.Top + inset;
            src->Right = Math.Max(src->Left, rect.Right - inset);
            src->Bottom = Math.Max(src->Top, rect.Bottom - inset);

            if (GetCursorPos(out var pt))
            {
                src->LastX = pt.X;
                src->LastY = pt.Y;
                var inside = pt.X >= src->Left && pt.X <= src->Right && pt.Y >= src->Top && pt.Y <= src->Bottom;
                src->WasOutside = inside ? 0 : 1;
            }
        }

        return src;
    }

    private static UnicodeTextDataObject* CreateUnicodeTextDataObject(string text)
    {
        var charCount = text.Length + 1;
        var buffer = (char*)NativeMemory.Alloc((nuint)(charCount * sizeof(char)));
        text
            .AsSpan()
            .CopyTo(new Span<char>(buffer, text.Length));
        buffer[text.Length] = '\0';

        var obj = (UnicodeTextDataObject*)NativeMemory.AllocZeroed((nuint)sizeof(UnicodeTextDataObject));
        obj->Vtbl = SharedDataObjectVtbl;
        obj->RefCount = 1;
        obj->TextBuffer = buffer;
        obj->CharCount = charCount;
        return obj;
    }

    private static DropSourceVtbl* CreateDropSourceVtbl()
    {
        var vtbl = (DropSourceVtbl*)NativeMemory.AllocZeroed((nuint)sizeof(DropSourceVtbl));
        vtbl->QueryInterface = &DropSourceQueryInterface;
        vtbl->AddRef = &DropSourceAddRef;
        vtbl->Release = &DropSourceRelease;
        vtbl->QueryContinueDrag = &DropSourceQueryContinueDrag;
        vtbl->GiveFeedback = &DropSourceGiveFeedback;
        return vtbl;
    }

    private static DataObjectVtbl* CreateDataObjectVtbl()
    {
        var vtbl = (DataObjectVtbl*)NativeMemory.AllocZeroed((nuint)sizeof(DataObjectVtbl));
        vtbl->QueryInterface = &DataObjectQueryInterface;
        vtbl->AddRef = &DataObjectAddRef;
        vtbl->Release = &DataObjectRelease;
        vtbl->GetData = &DataObjectGetData;
        vtbl->GetDataHere = &DataObjectGetDataHere;
        vtbl->QueryGetData = &DataObjectQueryGetData;
        vtbl->GetCanonicalFormatEtc = &DataObjectGetCanonicalFormatEtc;
        vtbl->SetData = &DataObjectSetData;
        vtbl->EnumFormatEtc = &DataObjectEnumFormatEtc;
        vtbl->DAdvise = &DataObjectDAdvise;
        vtbl->DUnadvise = &DataObjectDUnadvise;
        vtbl->EnumDAdvise = &DataObjectEnumDAdvise;
        return vtbl;
    }

    private static uint ReleaseDropSource(ReentryDropSource* src)
    {
        var count = Interlocked.Decrement(ref src->RefCount);

        if (count <= 0)
        {
            NativeMemory.Free(src);
            return 0;
        }

        return (uint)count;
    }

    private static uint ReleaseDataObject(UnicodeTextDataObject* obj)
    {
        var count = Interlocked.Decrement(ref obj->RefCount);

        if (count <= 0)
        {
            if (obj->TextBuffer != null)
            {
                NativeMemory.Free(obj->TextBuffer);
                obj->TextBuffer = null;
            }

            NativeMemory.Free(obj);
            return 0;
        }

        return (uint)count;
    }

    [UnmanagedCallersOnly(CallConvs = [typeof(CallConvStdcall)])]
    private static int DropSourceQueryInterface(nint self, Guid* riid, nint* ppvObject)
    {
        if (ppvObject == null || riid == null)
        {
            return E_POINTER;
        }

        if (*riid == IidIUnknown || *riid == IidDropSource)
        {
            *ppvObject = self;
            Interlocked.Increment(ref ((ReentryDropSource*)self)->RefCount);
            return S_OK;
        }

        *ppvObject = 0;
        return E_NOINTERFACE;
    }

    [UnmanagedCallersOnly(CallConvs = [typeof(CallConvStdcall)])]
    private static uint DropSourceAddRef(nint self)
    {
        var src = (ReentryDropSource*)self;
        return (uint)Interlocked.Increment(ref src->RefCount);
    }

    [UnmanagedCallersOnly(CallConvs = [typeof(CallConvStdcall)])]
    private static uint DropSourceRelease(nint self) => ReleaseDropSource((ReentryDropSource*)self);

    [UnmanagedCallersOnly(CallConvs = [typeof(CallConvStdcall)])]
    private static int DropSourceQueryContinueDrag(nint self, int fEscapePressed, uint grfKeyState)
    {
        if (fEscapePressed != 0)
        {
            return DRAGDROP_S_CANCEL;
        }

        if ((grfKeyState & MkLButton) == 0)
        {
            return DRAGDROP_S_DROP;
        }

        var src = (ReentryDropSource*)self;

        if (src->HasBounds != 0 && GetCursorPos(out var pt))
        {
            src->LastX = pt.X;
            src->LastY = pt.Y;
            var inside = pt.X >= src->Left && pt.X <= src->Right && pt.Y >= src->Top && pt.Y <= src->Bottom;

            if (!inside)
            {
                src->WasOutside = 1;
            }

            else if (src->WasOutside != 0)
            {
                src->Reentered = 1;
                return DRAGDROP_S_CANCEL;
            }
        }

        return S_OK;
    }

    [UnmanagedCallersOnly(CallConvs = [typeof(CallConvStdcall)])]
    private static int DropSourceGiveFeedback(nint self, uint dwEffect) => DRAGDROP_S_USEDEFAULTCURSORS;

    [UnmanagedCallersOnly(CallConvs = [typeof(CallConvStdcall)])]
    private static int DataObjectQueryInterface(nint self, Guid* riid, nint* ppvObject)
    {
        if (ppvObject == null || riid == null)
        {
            return E_POINTER;
        }

        if (*riid == IidIUnknown || *riid == IidDataObject)
        {
            *ppvObject = self;
            Interlocked.Increment(ref ((UnicodeTextDataObject*)self)->RefCount);
            return S_OK;
        }

        *ppvObject = 0;
        return E_NOINTERFACE;
    }

    [UnmanagedCallersOnly(CallConvs = [typeof(CallConvStdcall)])]
    private static uint DataObjectAddRef(nint self)
    {
        var obj = (UnicodeTextDataObject*)self;
        return (uint)Interlocked.Increment(ref obj->RefCount);
    }

    [UnmanagedCallersOnly(CallConvs = [typeof(CallConvStdcall)])]
    private static uint DataObjectRelease(nint self) => ReleaseDataObject((UnicodeTextDataObject*)self);

    private static bool IsUnicodeTextFormat(FormatEtc* format) =>
        format != null
            && format->CfFormat == CfUnicodeText
            && (format->Tymed & TymedHGlobal) != 0
            && format->DwAspect == DvAspectContent;

    [UnmanagedCallersOnly(CallConvs = [typeof(CallConvStdcall)])]
    private static int DataObjectQueryGetData(nint self, FormatEtc* pformatetc) =>
        IsUnicodeTextFormat(pformatetc) ? S_OK : DV_E_FORMATETC;

    [UnmanagedCallersOnly(CallConvs = [typeof(CallConvStdcall)])]
    private static int DataObjectGetData(nint self, FormatEtc* pformatetc, StgMedium* pmedium)
    {
        if (pformatetc == null || pmedium == null)
        {
            return E_POINTER;
        }

        *pmedium = default;

        if (!IsUnicodeTextFormat(pformatetc))
        {
            return DV_E_FORMATETC;
        }

        var obj = (UnicodeTextDataObject*)self;
        var byteCount = (nuint)(obj->CharCount * sizeof(char));
        var hMem = GlobalAlloc(GmemMoveable, byteCount);

        if (hMem == 0)
        {
            return E_OUTOFMEMORY;
        }

        var dest = GlobalLock(hMem);

        if (dest == 0)
        {
            GlobalFree(hMem);
            return E_OUTOFMEMORY;
        }

        try
        {
            Buffer.MemoryCopy(obj->TextBuffer, (void*)dest, byteCount, byteCount);
        }

        finally
        {
            GlobalUnlock(hMem);
        }

        pmedium->Tymed = TymedHGlobal;
        pmedium->HGlobal = hMem;
        pmedium->PUnkForRelease = 0;
        return S_OK;
    }

    [UnmanagedCallersOnly(CallConvs = [typeof(CallConvStdcall)])]
    private static int DataObjectGetDataHere(nint self, FormatEtc* pformatetc, StgMedium* pmedium) => E_NOTIMPL;

    [UnmanagedCallersOnly(CallConvs = [typeof(CallConvStdcall)])]
    private static int DataObjectGetCanonicalFormatEtc(nint self, FormatEtc* pformatectIn, FormatEtc* pformatetcOut)
    {
        if (pformatetcOut != null)
        {
            *pformatetcOut = default;
            pformatetcOut->Ptd = 0;
        }

        return DATA_S_SAMEFORMATETC;
    }

    [UnmanagedCallersOnly(CallConvs = [typeof(CallConvStdcall)])]
    private static int DataObjectSetData(nint self, FormatEtc* pformatetc, StgMedium* pmedium, int fRelease) =>
        E_NOTIMPL;

    [UnmanagedCallersOnly(CallConvs = [typeof(CallConvStdcall)])]
    private static int DataObjectEnumFormatEtc(nint self, uint dwDirection, nint* ppenumFormatEtc)
    {
        if (ppenumFormatEtc == null)
        {
            return E_POINTER;
        }

        *ppenumFormatEtc = 0;

        if (dwDirection != DataDirGet)
        {
            return E_NOTIMPL;
        }

        var format = new FormatEtc
        {
            CfFormat = CfUnicodeText,
            Ptd = 0,
            DwAspect = DvAspectContent,
            Lindex = -1,
            Tymed = TymedHGlobal
        };
        return SHCreateStdEnumFmtEtc(1, &format, ppenumFormatEtc);
    }

    [UnmanagedCallersOnly(CallConvs = [typeof(CallConvStdcall)])]
    private static int DataObjectDAdvise(
        nint self,
        FormatEtc* pformatetc,
        uint advf,
        nint pAdvSink,
        uint* pdwConnection
    ) => OLE_E_ADVISENOTSUPPORTED;

    [UnmanagedCallersOnly(CallConvs = [typeof(CallConvStdcall)])]
    private static int DataObjectDUnadvise(nint self, uint dwConnection) => OLE_E_ADVISENOTSUPPORTED;

    [UnmanagedCallersOnly(CallConvs = [typeof(CallConvStdcall)])]
    private static int DataObjectEnumDAdvise(nint self, nint* ppenumAdvise) => OLE_E_ADVISENOTSUPPORTED;

    [LibraryImport("shell32.dll", StringMarshalling = StringMarshalling.Utf16)]
    private static partial nint ILCreateFromPathW(string pszPath);

    [LibraryImport("shell32.dll")]
    private static partial void ILFree(nint pidl);

    [LibraryImport("shell32.dll")]
    private static partial int SHCreateShellItemArrayFromIDLists(uint cidl, nint* rgpidl, out nint ppsiItemArray);

    [LibraryImport("shell32.dll")]
    private static partial int SHDoDragDrop(nint hwnd, nint pdata, nint pdsrc, uint dwEffect, out uint pdwEffect);

    [LibraryImport("shell32.dll")]
    private static partial int SHCreateStdEnumFmtEtc(uint cfmt, FormatEtc* afmt, nint* ppenumFormatEtc);

    [LibraryImport("ole32.dll")]
    private static partial int DoDragDrop(nint pDataObj, nint pDropSource, uint dwOKEffects, out uint pdwEffect);

    [LibraryImport("kernel32.dll")]
    private static partial nint GlobalAlloc(uint uFlags, nuint dwBytes);

    [LibraryImport("kernel32.dll")]
    private static partial nint GlobalLock(nint hMem);

    [LibraryImport("kernel32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static partial bool GlobalUnlock(nint hMem);

    [LibraryImport("kernel32.dll")]
    private static partial nint GlobalFree(nint hMem);

    [LibraryImport("user32.dll")]
    private static partial short GetAsyncKeyState(int vKey);

    [LibraryImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static partial bool ReleaseCapture();

    [LibraryImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static partial bool GetCursorPos(out Point lpPoint);

    [LibraryImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static partial bool GetWindowRect(nint hWnd, out Rect lpRect);

    [LibraryImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static partial bool ScreenToClient(nint hWnd, ref Point lpPoint);

    [LibraryImport("user32.dll")]
    private static partial uint GetDpiForWindow(nint hWnd);
}
