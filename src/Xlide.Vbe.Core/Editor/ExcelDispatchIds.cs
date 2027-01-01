namespace Xlide.Vbe.Core.Editor;

/// <summary>
/// Verified Excel COM dispatch identifiers used strictly as a fallback when an aggregated VBA
/// document object (<c>ThisWorkbook</c>, <c>Sheet1</c>, <c>Chart1</c>) returns
/// <see cref="BrokenDocumentDispatchHr"/> (<c>0x800A9C64</c>, VBA error 40036) from
/// <c>IDispatch::GetIDsOfNames</c> due to a syntax error in its declaration section (#670).
/// </summary>
public static class ExcelDispatchIds
{
    /// <summary>
    /// HRESULT returned by Excel's aggregated <c>IDispatch::GetIDsOfNames</c> on a
    /// <c>Workbook</c>, <c>Worksheet</c>, or <c>Chart</c> whose VBA declaration section fails
    /// to compile (VBA error 40036).
    /// </summary>
    public const int BrokenDocumentDispatchHr = unchecked((int)0x800A9C64);

    /// <summary>Matches COM <c>DISPID_UNKNOWN</c>.</summary>
    public const int UnknownDispId = -1;

    /// <summary>Verified <c>_Workbook</c> DISPIDs from Excel's embedded type library.</summary>
    public static class Workbook
    {
        public const int Name = 110;
        public const int Close = 277;
        public const int Save = 283;
        public const int FullName = 289;
        public const int Path = 291;
        public const int ReadOnly = 296;
        public const int Saved = 298;
        public const int Activate = 304;
        public const int ActiveSheet = 307;
        public const int Sheets = 485;
        public const int Worksheets = 494;
        public const int ProtectStructure = 588;
        public const int CodeName = 1373;
        public const int Connections = 2513;
        public const int CustomXmlParts = 2530;
        public const int Model = 3059;
        public const int Queries = 3186;
        public const int AutoSaveOn = 3232;
    }

    /// <summary>Verified <c>_Worksheet</c> and <c>_Chart</c> DISPIDs from Excel's embedded type library.</summary>
    public static class Sheet
    {
        public const int Name = 110;
        public const int Delete = 117;
        public const int Range = 197;
        public const int Activate = 304;
        public const int Index = 486;
        public const int Visible = 558;
        public const int CodeName = 1373;
        public const int ListObjects = 2259;
    }

    /// <summary>
    /// Resolves a COM <c>GetIDsOfNames</c> result with an optional fallback DISPID that activates
    /// strictly when <paramref name="hr"/> equals <see cref="BrokenDocumentDispatchHr"/>.
    /// Other failures (such as <c>DISP_E_UNKNOWNNAME</c>) remain <see cref="UnknownDispId"/>.
    /// </summary>
    public static int ResolveDispId(int hr, int dispId, int? fallbackDispId)
    {
        if (hr >= 0)
        {
            return dispId;
        }

        return hr == BrokenDocumentDispatchHr && fallbackDispId is { } fallback ? fallback : UnknownDispId;
    }

    /// <summary>
    /// Returns the verified Excel <c>_Workbook</c> DISPID for <paramref name="memberName"/> when
    /// <paramref name="hr"/> is <see cref="BrokenDocumentDispatchHr"/>, or <c>null</c> otherwise.
    /// </summary>
    public static int? TryResolveWorkbookFallback(int hr, string? memberName)
    {
        if (hr != BrokenDocumentDispatchHr || string.IsNullOrEmpty(memberName))
        {
            return null;
        }

        if (memberName.Equals("Name", StringComparison.OrdinalIgnoreCase))
        {
            return Workbook.Name;
        }

        if (memberName.Equals("Saved", StringComparison.OrdinalIgnoreCase))
        {
            return Workbook.Saved;
        }

        if (memberName.Equals("Save", StringComparison.OrdinalIgnoreCase))
        {
            return Workbook.Save;
        }

        if (memberName.Equals("Path", StringComparison.OrdinalIgnoreCase))
        {
            return Workbook.Path;
        }

        if (memberName.Equals("ReadOnly", StringComparison.OrdinalIgnoreCase))
        {
            return Workbook.ReadOnly;
        }

        if (memberName.Equals("FullName", StringComparison.OrdinalIgnoreCase))
        {
            return Workbook.FullName;
        }

        if (memberName.Equals("AutoSaveOn", StringComparison.OrdinalIgnoreCase))
        {
            return Workbook.AutoSaveOn;
        }

        if (memberName.Equals("CodeName", StringComparison.OrdinalIgnoreCase))
        {
            return Workbook.CodeName;
        }

        if (memberName.Equals("Sheets", StringComparison.OrdinalIgnoreCase))
        {
            return Workbook.Sheets;
        }

        if (memberName.Equals("Worksheets", StringComparison.OrdinalIgnoreCase))
        {
            return Workbook.Worksheets;
        }

        if (memberName.Equals("Queries", StringComparison.OrdinalIgnoreCase))
        {
            return Workbook.Queries;
        }

        if (memberName.Equals("Connections", StringComparison.OrdinalIgnoreCase))
        {
            return Workbook.Connections;
        }

        if (memberName.Equals("CustomXMLParts", StringComparison.OrdinalIgnoreCase))
        {
            return Workbook.CustomXmlParts;
        }

        if (memberName.Equals("Model", StringComparison.OrdinalIgnoreCase))
        {
            return Workbook.Model;
        }

        if (memberName.Equals("ProtectStructure", StringComparison.OrdinalIgnoreCase))
        {
            return Workbook.ProtectStructure;
        }

        if (memberName.Equals("ActiveSheet", StringComparison.OrdinalIgnoreCase))
        {
            return Workbook.ActiveSheet;
        }

        if (memberName.Equals("Activate", StringComparison.OrdinalIgnoreCase))
        {
            return Workbook.Activate;
        }

        if (memberName.Equals("Close", StringComparison.OrdinalIgnoreCase))
        {
            return Workbook.Close;
        }

        return null;
    }

    /// <summary>
    /// Returns the verified Excel <c>_Worksheet</c>/<c>_Chart</c> DISPID for
    /// <paramref name="memberName"/> when <paramref name="hr"/> is
    /// <see cref="BrokenDocumentDispatchHr"/>, or <c>null</c> otherwise.
    /// </summary>
    public static int? TryResolveSheetFallback(int hr, string? memberName)
    {
        if (hr != BrokenDocumentDispatchHr || string.IsNullOrEmpty(memberName))
        {
            return null;
        }

        if (memberName.Equals("Name", StringComparison.OrdinalIgnoreCase))
        {
            return Sheet.Name;
        }

        if (memberName.Equals("CodeName", StringComparison.OrdinalIgnoreCase))
        {
            return Sheet.CodeName;
        }

        if (memberName.Equals("Visible", StringComparison.OrdinalIgnoreCase))
        {
            return Sheet.Visible;
        }

        if (memberName.Equals("Index", StringComparison.OrdinalIgnoreCase))
        {
            return Sheet.Index;
        }

        if (memberName.Equals("ListObjects", StringComparison.OrdinalIgnoreCase))
        {
            return Sheet.ListObjects;
        }

        if (memberName.Equals("Range", StringComparison.OrdinalIgnoreCase))
        {
            return Sheet.Range;
        }

        if (memberName.Equals("Delete", StringComparison.OrdinalIgnoreCase))
        {
            return Sheet.Delete;
        }

        if (memberName.Equals("Activate", StringComparison.OrdinalIgnoreCase))
        {
            return Sheet.Activate;
        }

        return null;
    }
}
