using System.Globalization;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.Marshalling;

namespace Xlide.Vbe.Shim.Com;

/// <summary>
/// Owns one automation object obtained from the editor and calls it by member name.
///
/// Ownership is single and explicit: an instance releases exactly the reference it was created
/// with, exactly once, and objects it hands back are owned by their new holder. Disposing a parent
/// does not dispose a child that was already returned to a caller.
///
/// Calls go through dispatch rather than a compiled vtable. For control-plane work, which happens
/// once per user action or per editor event, the cost is irrelevant and it removes any dependency
/// on the member ordering of a particular typelib build. Hot paths that run per keystroke use
/// early-bound interfaces instead.
/// </summary>
internal enum ComCellKind : byte
{
    Null,
    String,
    Number,
    Int64,
    Decimal,
    SpecialNumber,
    Boolean,
    Date,
    DateTime,
    Error,
}

/// <summary>
/// A scalar value copied out of a COM <c>VARIANT</c> or <c>SAFEARRAY(VARIANT)</c> element
/// without ever materialising a managed wrapper over an interface pointer.
/// </summary>
internal readonly record struct ComCellValue(
    ComCellKind Kind,
    string? Text = null,
    double Number = 0,
    bool Bool = false,
    long Int64 = 0,
    decimal Decimal = 0)
{
    public static ComCellValue Null => new(ComCellKind.Null);
}

internal sealed unsafe partial class DispatchObject : IDisposable
{
    private static readonly Guid NullGuid = Guid.Empty;

    private nint _pointer;
    private IDispatch? _dispatch;
    private Func<int, string, int?>? _brokenDispatchFallback;
    private Func<int, string, int?>? _itemBrokenDispatchFallback;

    private DispatchObject(nint pointer, IDispatch dispatch)
    {
        _pointer = pointer;
        _dispatch = dispatch;
    }

    /// <summary>
    /// Attaches a member-name DISPID fallback consulted only when <c>IDispatch::GetIDsOfNames</c>
    /// fails (used for Excel document objects returning <c>0x800A9C64</c>, #670).
    /// </summary>
    public DispatchObject WithBrokenDispatchFallback(Func<int, string, int?> fallback)
    {
        _brokenDispatchFallback = fallback;
        return this;
    }

    /// <summary>
    /// Attaches a member-name DISPID fallback inherited by items fetched from this collection
    /// through <see cref="GetItem(int)"/>, <see cref="GetItem(string)"/>, or <c>CallObject("Item", ...)</c>.
    /// </summary>
    public DispatchObject WithItemBrokenDispatchFallback(Func<int, string, int?> itemFallback)
    {
        _itemBrokenDispatchFallback = itemFallback;
        return this;
    }

    /// <summary>True when this wrapper still holds a live reference.</summary>
    public bool IsAlive => _pointer != 0;

    /// <summary>
    /// The underlying automation pointer, borrowed. Callers pass it into another automation call
    /// and never release it; this wrapper remains the owner.
    /// </summary>
    public nint Pointer => _pointer;

    /// <summary>
    /// Takes ownership of a raw automation pointer. The pointer must already be AddRef'd for us,
    /// which is the case for anything COM hands to a callback or returns from a call.
    /// </summary>
    public static DispatchObject? Attach(nint pointer)
    {
        if (pointer == 0)
        {
            return null;
        }

        var managed = ComRuntime.TakeWrapper(pointer);
        if (managed is not IDispatch dispatch)
        {
            // The wrapper too, for the same reason Dispose gives: left to the finalizer thread,
            // its release of an apartment-threaded object is an access violation.
            ComRuntime.GiveBackWrapper(managed);
            Marshal.Release(pointer);
            return null;
        }

        return new DispatchObject(pointer, dispatch);
    }

    /// <summary>
    /// Adds a reference to a borrowed pointer and wraps it. Use when the caller keeps its own
    /// reference, such as a pointer received as an inbound call argument.
    /// </summary>
    public static DispatchObject? AttachBorrowed(nint pointer)
    {
        if (pointer == 0)
        {
            return null;
        }

        Marshal.AddRef(pointer);
        return Attach(pointer);
    }

    /// <summary>Resolves a member name to its dispatch identifier.</summary>
    public int GetDispId(string name) => GetDispId(name, fallbackDispId: null);

    /// <summary>
    /// Resolves a member name to its dispatch identifier, optionally applying a fixed fallback
    /// DISPID when <c>IDispatch::GetIDsOfNames</c> returns <c>0x800A9C64</c> (#670).
    /// </summary>
    public int GetDispId(string name, int? fallbackDispId)
    {
        ObjectDisposedException.ThrowIf(_dispatch is null, this);

        fixed (char* namePointer = name)
        {
            var namePointers = stackalloc nint[1];
            namePointers[0] = (nint)namePointer;

            var dispIds = stackalloc int[1];
            dispIds[0] = DispId.Unknown;

            var hr = _dispatch.GetIDsOfNames(NullGuid, (nint)namePointers, 1, 0, (nint)dispIds);
            if (hr >= 0)
            {
                return dispIds[0];
            }

            if (fallbackDispId is { } explicitFallback)
            {
                return Core.Editor.ExcelDispatchIds.ResolveDispId(hr, DispId.Unknown, explicitFallback);
            }

            return _brokenDispatchFallback?.Invoke(hr, name) ?? DispId.Unknown;
        }
    }

    /// <summary>Reads a property if the member exists, avoiding a second GetIDsOfNames roundtrip.</summary>
    public bool TryGetProperty(string name, out ComVariant value)
    {
        var dispId = GetDispId(name);
        if (dispId == DispId.Unknown)
        {
            value = default;
            return false;
        }

        value = InvokeCore(dispId, InvokeKind.PropertyGet, []);
        return true;
    }

    /// <summary>Reads a text property in one GetIDsOfNames lookup, returning false when absent.</summary>
    public bool TryGetString(string name, out string? result)
    {
        if (!TryGetProperty(name, out var value))
        {
            result = null;
            return false;
        }

        using (value)
        {
            result = VariantToString(value);
            return true;
        }
    }

    /// <summary>Reads an integer property in one GetIDsOfNames lookup, returning false when absent.</summary>
    public bool TryGetInt32(string name, out int result)
    {
        if (!TryGetProperty(name, out var value))
        {
            result = 0;
            return false;
        }

        using (value)
        {
            return TryConvertInt32(value, out result);
        }
    }

    /// <summary>Reads a boolean property in one GetIDsOfNames lookup, returning false when absent.</summary>
    public bool TryGetBool(string name, out bool result)
    {
        if (!TryGetProperty(name, out var value))
        {
            result = false;
            return false;
        }

        using (value)
        {
            return TryConvertBool(value, out result);
        }
    }

    /// <summary>Reads a double property in one GetIDsOfNames lookup, returning false when absent.</summary>
    public bool TryGetDouble(string name, out double result)
    {
        if (!TryGetProperty(name, out var value))
        {
            result = 0;
            return false;
        }

        using (value)
        {
            return TryConvertDouble(value, out result);
        }
    }

    /// <summary>Reads an Automation VT_DATE property, returning false when absent or zero.</summary>
    public bool TryGetDateTime(string name, out DateTime result)
    {
        if (!TryGetProperty(name, out var value))
        {
            result = default;
            return false;
        }

        using (value)
        {
            if (value.VarType == VarEnum.VT_DATE)
            {
                var oaDate = value.GetRawDataRef<double>();
                if (oaDate > 0 && oaDate < 2958466d)
                {
                    result = DateTime.FromOADate(oaDate);
                    return true;
                }
            }

            result = default;
            return false;
        }
    }

    /// <summary>Reads a property and returns its raw variant. The caller disposes the result.</summary>
    public ComVariant GetProperty(string name)
    {
        var dispId = GetDispId(name);
        if (dispId == DispId.Unknown)
        {
            throw new InvalidOperationException($"The object has no member named '{name}'.");
        }

        return InvokeCore(dispId, InvokeKind.PropertyGet, []);
    }

    /// <summary>Reads a property as text, or null when it is absent or empty.</summary>
    public string? GetString(string name)
    {
        using var value = GetProperty(name);
        return VariantToString(value);
    }

    /// <summary>Reads a property as a 32-bit integer.</summary>
    public int GetInt32(string name)
    {
        using var value = GetProperty(name);
        if (TryConvertInt32(value, out var result))
        {
            return result;
        }

        // Named rather than coerced. Reading a variant as object is not supported and throws
        // "UnsupportedType", which says nothing about which member was read or what it held:
        // a boolean property read through here failed with exactly that and looked like a
        // marshalling fault rather than the wrong reader for the type.
        throw new InvalidOperationException(
            $"'{name}' is a {value.VarType} and cannot be read as a number.");
    }

    /// <summary>
    /// Reads a property as a boolean.
    ///
    /// Automation booleans are not the same width as a language boolean and true is not 1, so this
    /// goes through the variant's own conversion rather than comparing a number.
    /// </summary>
    public bool GetBool(string name)
    {
        using var value = GetProperty(name);
        return TryConvertBool(value, out var result)
            ? result
            : throw new InvalidOperationException(
                $"'{name}' is a {value.VarType} and cannot be read as a boolean.");
    }

    /// <summary>
    /// Reads a property as a double.
    ///
    /// The forms designer measures in points and answers VT_R4, which none of the integer readers
    /// accept; the currency case is for the older automation objects that store sizes that way.
    /// </summary>
    public double GetDouble(string name)
    {
        using var value = GetProperty(name);
        return TryConvertDouble(value, out var result)
            ? result
            : throw new InvalidOperationException(
                $"'{name}' is a {value.VarType} and cannot be read as a double.");
    }

    private static bool TryConvertInt32(in ComVariant value, out int result)
    {
        switch (value.VarType)
        {
            case VarEnum.VT_I4 or VarEnum.VT_INT:
                result = value.As<int>();
                return true;
            case VarEnum.VT_I2:
                result = value.As<short>();
                return true;
            case VarEnum.VT_BOOL:
                result = value.As<bool>() ? 1 : 0;
                return true;
            case VarEnum.VT_EMPTY or VarEnum.VT_NULL:
                result = 0;
                return true;
            default:
                result = 0;
                return false;
        }
    }

    private static bool TryConvertBool(in ComVariant value, out bool result)
    {
        switch (value.VarType)
        {
            case VarEnum.VT_BOOL:
                result = value.As<bool>();
                return true;
            case VarEnum.VT_I4:
                result = value.As<int>() != 0;
                return true;
            case VarEnum.VT_I2:
                result = value.As<short>() != 0;
                return true;
            case VarEnum.VT_EMPTY or VarEnum.VT_NULL:
                result = false;
                return true;
            default:
                result = false;
                return false;
        }
    }

    private static bool TryConvertDouble(in ComVariant value, out double result)
    {
        switch (value.VarType)
        {
            case VarEnum.VT_R4:
                result = value.As<float>();
                return true;
            case VarEnum.VT_R8:
                result = value.As<double>();
                return true;
            case VarEnum.VT_I4 or VarEnum.VT_INT:
                result = value.As<int>();
                return true;
            case VarEnum.VT_I2:
                result = value.As<short>();
                return true;
            // Currency is a scaled long on the wire, and the generic reader will not touch it:
            // a font's Size is VT_CY and read null until this case read the raw representation.
            case VarEnum.VT_CY:
                result = value.GetRawDataRef<long>() / 10000d;
                return true;
            case VarEnum.VT_DECIMAL:
                result = (double)value.As<decimal>();
                return true;
            case VarEnum.VT_EMPTY or VarEnum.VT_NULL:
                result = 0;
                return true;
            default:
                result = 0;
                return false;
        }
    }

    /// <summary>
    /// The coclass name the object's type info carries - "CommandButton", "Frame" - or null when
    /// the object declines to describe itself.
    ///
    /// This is how a designer control names its kind. The collection hands out extender objects
    /// that aggregate the real control, and the type info answers for the real one while the
    /// properties arrive through the same dispatch - so the name here is the name a developer
    /// would use, not the extender's.
    /// </summary>
    /// <summary>
    /// The object's own type information, for the callers that need more than its name - what a
    /// property MEANS, which is the type library's answer rather than the object model's. Null
    /// when the object offers none, which plenty do.
    ///
    /// CALLER-OWNED: dispose the handle. Every other pointer this class hands out follows the
    /// same rule, and the type machinery is the one place where forgetting shows up as a leak
    /// the wrapper counters cannot see.
    /// </summary>
    public ComHandle<Interop.ITypeInfo>? TypeInfo()
    {
        ObjectDisposedException.ThrowIf(_dispatch is null, this);

        return _dispatch.GetTypeInfo(0, 0, out var infoPointer) < 0 || infoPointer == 0
            ? null
            : ComHandle<Interop.ITypeInfo>.Own(infoPointer);
    }

    public string? TypeName()
    {
        ObjectDisposedException.ThrowIf(_dispatch is null, this);

        if (_dispatch.GetTypeInfo(0, 0, out var infoPointer) < 0 || infoPointer == 0)
        {
            return null;
        }

        using var info = ComHandle<Interop.ITypeInfo>.Own(infoPointer);
        if (info is null)
        {
            return null;
        }

        // MEMBERID_NIL: the documentation of the type itself rather than of one member.
        if (info.Target.GetDocumentation(-1, out var name, out var documentation, out _, out var helpFile) < 0)
        {
            return null;
        }

        try
        {
            return name == 0 ? null : Marshal.PtrToStringBSTR(name);
        }
        finally
        {
            if (name != 0) { Marshal.FreeBSTR(name); }
            if (documentation != 0) { Marshal.FreeBSTR(documentation); }
            if (helpFile != 0) { Marshal.FreeBSTR(helpFile); }
        }
    }

    /// <summary>
    /// Reads a property that takes two numbers and returns text. This is how a code module hands
    /// over a range of lines, which is the only way to read a module's source in one call rather
    /// than one call per line.
    /// </summary>
    public string? GetStringIndexed(string name, int first, int second)
    {
        var dispId = GetDispId(name);
        if (dispId == DispId.Unknown)
        {
            throw new InvalidOperationException($"The object has no member named '{name}'.");
        }

        using var a = ComVariant.Create(first);
        using var b = ComVariant.Create(second);
        using var value = InvokeCore(dispId, InvokeKind.PropertyGet | InvokeKind.Method, [a, b]);

        return VariantToString(value);
    }

    /// <summary>
    /// Reads an indexed numeric property or single-argument method (such as Office's
    /// <c>LanguageSettings.LanguageID(msoLanguageIDUI)</c>), returning false when absent or failing.
    /// </summary>
    public bool TryGetInt32Indexed(string name, int argument, out int result)
    {
        var dispId = GetDispId(name);
        if (dispId == DispId.Unknown)
        {
            result = 0;
            return false;
        }

        try
        {
            using var a = ComVariant.Create(argument);
            using var value = InvokeCore(dispId, InvokeKind.PropertyGet | InvokeKind.Method, [a]);
            (var ok, result) = value.VarType switch
            {
                VarEnum.VT_I4 or VarEnum.VT_INT => (true, value.As<int>()),
                VarEnum.VT_I2 => (true, (int)value.As<short>()),
                VarEnum.VT_UI4 or VarEnum.VT_UINT => (true, unchecked((int)value.As<uint>())),
                VarEnum.VT_UI2 => (true, (int)value.As<ushort>()),
                VarEnum.VT_BOOL => (true, value.As<bool>() ? 1 : 0),
                _ => (false, 0),
            };
            return ok;
        }
        catch (Exception)
        {
            result = 0;
            return false;
        }
    }

    /// <summary>Writes a numeric property.</summary>
    public void SetInt32(string name, int value) => SetProperty(name, ComVariant.Create(value));

    /// <summary>Writes a floating-point property.</summary>
    public void SetDouble(string name, double value) => SetProperty(name, ComVariant.Create(value));

    /// <summary>The variant type a property currently holds, which is how its kind is learned.</summary>
    public VarEnum GetVarType(string name)
    {
        using var value = GetProperty(name);
        return value.VarType;
    }

    /// <summary>
    /// Reads a property once and reports both the type it held and how it prints.
    ///
    /// One read, deliberately. A property is read by running its getter, a getter is code that can
    /// do anything, and some do a great deal: reading a workbook's mail session starts the mail
    /// system. Callers that need both answers must not pay that price twice.
    /// </summary>
    public (VarEnum Kind, string Display) ReadProperty(string name)
    {
        using var value = GetProperty(name);
        return (value.VarType, Display(value));
    }

    /// <summary>Reads a property's variant type and display text in one GetIDsOfNames lookup.</summary>
    public bool TryReadProperty(string name, out (VarEnum Kind, string Display) result)
    {
        if (!TryGetProperty(name, out var value))
        {
            result = default;
            return false;
        }

        using (value)
        {
            result = (value.VarType, Display(value));
            return true;
        }
    }

    /// <summary>Writes a text property.</summary>
    public void SetString(string name, string value)
    {
        ArgumentNullException.ThrowIfNull(value);
        SetProperty(name, ComVariant.Create(value));
    }

    /// <summary>
    /// Calls a method that takes another automation object, which is how a collection is asked to
    /// remove one of its members.
    /// </summary>
    public void InvokeWithObject(string name, DispatchObject argument)
    {
        ArgumentNullException.ThrowIfNull(argument);
        ObjectDisposedException.ThrowIf(!argument.IsAlive, argument);

        var dispId = GetDispId(name);
        if (dispId == DispId.Unknown)
        {
            throw new InvalidOperationException($"The object has no member named '{name}'.");
        }

        // The variant releases what it holds when it is cleared, so it is given a reference of its
        // own rather than the caller's. Without this the argument is released twice.
        Marshal.AddRef(argument.Pointer);

        using var value = ComVariant.CreateRaw(VarEnum.VT_DISPATCH, argument.Pointer);
        using var result = InvokeCore(dispId, InvokeKind.Method, [value]);
    }

    /// <summary>Calls a method that takes one number and returns another automation object.</summary>
    public DispatchObject? CallObject(string name, int argument)
    {
        var dispId = GetDispId(name);
        if (dispId == DispId.Unknown)
        {
            throw new InvalidOperationException($"The object has no member named '{name}'.");
        }

        using var value = ComVariant.Create(argument);
        using var result = InvokeCore(dispId, InvokeKind.Method | InvokeKind.PropertyGet, [value]);
        var item = FromVariant(result);
        if (
            item is not null
            && _itemBrokenDispatchFallback is not null
            && string.Equals(name, "Item", StringComparison.OrdinalIgnoreCase)
        )
        {
            item.WithBrokenDispatchFallback(_itemBrokenDispatchFallback);
        }

        return item;
    }

    /// <summary>Calls a method with one string argument and returns another automation object.</summary>
    public DispatchObject? CallObject(string name, string argument)
    {
        ArgumentNullException.ThrowIfNull(argument);

        var dispId = GetDispId(name);
        if (dispId == DispId.Unknown)
        {
            throw new InvalidOperationException($"The object has no member named '{name}'.");
        }

        using var value = ComVariant.Create(argument);
        using var result = InvokeCore(dispId, InvokeKind.Method | InvokeKind.PropertyGet, [value]);
        var item = FromVariant(result);
        if (
            item is not null
            && _itemBrokenDispatchFallback is not null
            && string.Equals(name, "Item", StringComparison.OrdinalIgnoreCase)
        )
        {
            item.WithBrokenDispatchFallback(_itemBrokenDispatchFallback);
        }

        return item;
    }

    /// <summary>
    /// Calls a method with two string arguments and returns another automation object, which is
    /// how a designer's controls collection is asked to add a control: a ProgID and a name in,
    /// the new control out.
    /// </summary>
    public DispatchObject? CallObject(string name, string first, string second)
    {
        ArgumentNullException.ThrowIfNull(first);
        ArgumentNullException.ThrowIfNull(second);

        var dispId = GetDispId(name);
        if (dispId == DispId.Unknown)
        {
            throw new InvalidOperationException($"The object has no member named '{name}'.");
        }

        using var a = ComVariant.Create(first);
        using var b = ComVariant.Create(second);
        using var result = InvokeCore(dispId, InvokeKind.Method | InvokeKind.PropertyGet, [a, b]);
        return FromVariant(result);
    }

    /// <summary>
    /// Calls a method with three string arguments and returns another automation object
    /// (for example <c>Workbook.Queries.Add(Name, Formula, Description)</c>).
    /// </summary>
    public DispatchObject? CallObject(string name, string first, string second, string third)
    {
        ArgumentNullException.ThrowIfNull(first);
        ArgumentNullException.ThrowIfNull(second);
        ArgumentNullException.ThrowIfNull(third);

        var dispId = GetDispId(name);
        if (dispId == DispId.Unknown)
        {
            throw new InvalidOperationException($"The object has no member named '{name}'.");
        }

        using var a = ComVariant.Create(first);
        using var b = ComVariant.Create(second);
        using var c = ComVariant.Create(third);
        using var result = InvokeCore(dispId, InvokeKind.Method | InvokeKind.PropertyGet, [a, b, c]);
        return FromVariant(result);
    }

    /// <summary>
    /// Calls <c>Worksheet.ListObjects.Add(SourceType, Source, Missing, XlListObjectHasHeaders, Destination)</c>
    /// to bind a Power Query Mashup OLEDB source directly to an Excel Table.
    /// </summary>
    public DispatchObject? CallAddExternalListObject(int sourceType, string source, int hasHeaders, DispatchObject destination)
    {
        ArgumentNullException.ThrowIfNull(source);
        ArgumentNullException.ThrowIfNull(destination);
        ObjectDisposedException.ThrowIf(!destination.IsAlive, destination);

        var dispId = GetDispId("Add");
        if (dispId == DispId.Unknown)
        {
            throw new InvalidOperationException("The object has no member named 'Add'.");
        }

        var vSourceType = ComVariant.Create(sourceType);
        using var vSource = ComVariant.Create(source);
        var vMissing = ComVariant.CreateRaw(VarEnum.VT_ERROR, unchecked((int)0x80020004));
        var vHeaders = ComVariant.Create(hasHeaders);
        Marshal.AddRef(destination.Pointer);
        using var destVar = ComVariant.CreateRaw(VarEnum.VT_DISPATCH, destination.Pointer);
        using var result = InvokeCore(dispId, InvokeKind.Method | InvokeKind.PropertyGet, [vSourceType, vSource, vMissing, vHeaders, destVar]);
        return FromVariant(result);
    }

    /// <summary>
    /// Reads a single COM property as a typed scalar cell without materialising any COM interface wrapper.
    /// </summary>
    public ComCellValue ReadVariantCell(string propertyName)
    {
        using var raw = GetProperty(propertyName);
        return VariantToCell(raw);
    }

    /// <summary>
    /// Reads an Excel <c>Range.Value</c> or <c>Range.Value2</c> property as a 2D matrix of scalar cells.
    /// Handles single-cell scalars, 1D SAFEARRAYs, and 2D column-major Excel SAFEARRAYs directly via
    /// <c>oleaut32.dll</c> without calling <c>ComVariant.As&lt;object&gt;()</c>.
    /// </summary>
    public ComCellValue[][] ReadRangeMatrix(string propertyName, int maxRows, int maxCols)
    {
        using var raw = GetProperty(propertyName);
        return ReadMatrixFromVariant(raw, maxRows, maxCols, transposed: false);
    }

    /// <summary>
    /// Calls ADODB <c>Recordset.GetRows(maxRows)</c> and extracts the returned column-first
    /// <c>(col, row)</c> 2D <c>SAFEARRAY(VARIANT)</c> into row-major <c>ComCellValue[][]</c>
    /// in a single COM call.
    /// </summary>
    public ComCellValue[][] ReadAdoGetRowsMatrix(int maxRows, int maxCols)
    {
        if (maxRows <= 0 || maxCols <= 0)
        {
            return [];
        }

        var dispId = GetDispId("GetRows");
        if (dispId == DispId.Unknown)
        {
            return [];
        }

        var variants = new[] { ComVariant.Create(maxRows) };
        using var raw = InvokeCore(dispId, InvokeKind.Method, variants);
        return ReadMatrixFromVariant(raw, maxRows, maxCols, transposed: true);
    }

    private static ComCellValue[][] ReadMatrixFromVariant(in ComVariant raw, int maxRows, int maxCols, bool transposed)
    {
        if (maxRows <= 0 || maxCols <= 0)
        {
            return [];
        }

        var vt = raw.VarType;
        var baseVt = vt & ~VarEnum.VT_BYREF;
        if (baseVt == (VarEnum.VT_ARRAY | VarEnum.VT_VARIANT))
        {
            var psa = (vt & VarEnum.VT_BYREF) != 0
                ? ReadByRefPtr(raw.GetRawDataRef<nint>())
                : raw.GetRawDataRef<nint>();
            if (psa == 0)
            {
                return [];
            }

            var dims = SafeArrayGetDim(psa);
            if (dims == 0)
            {
                return [];
            }

            if (dims == 1)
            {
                if (SafeArrayGetLBound(psa, 1, out var l1) < 0 || SafeArrayGetUBound(psa, 1, out var u1) < 0)
                {
                    return [];
                }

                var count = u1 - l1 + 1;
                if (count <= 0)
                {
                    return [];
                }

                var cols = Math.Min(count, maxCols);
                if (SafeArrayAccessData(psa, out var dataPtr) < 0 || dataPtr == 0)
                {
                    return [];
                }

                try
                {
                    var items = (ComVariant*)dataPtr;
                    var row = new ComCellValue[cols];
                    for (var c = 0; c < cols; c++)
                    {
                        row[c] = VariantToCell(items[c]);
                    }

                    return [row];
                }
                finally
                {
                    _ = SafeArrayUnaccessData(psa);
                }
            }

            if (dims == 2)
            {
                if (SafeArrayGetLBound(psa, 1, out var l1) < 0
                    || SafeArrayGetUBound(psa, 1, out var u1) < 0
                    || SafeArrayGetLBound(psa, 2, out var l2) < 0
                    || SafeArrayGetUBound(psa, 2, out var u2) < 0)
                {
                    return [];
                }

                var dim1 = u1 - l1 + 1;
                var dim2 = u2 - l2 + 1;
                if (dim1 <= 0 || dim2 <= 0)
                {
                    return [];
                }

                // OLE SAFEARRAY multidimensional storage is column-major: dimension 1 varies fastest.
                // Excel Range.Value uses dim1 = row, dim2 = col (transposed == false).
                // ADODB Recordset.GetRows uses dim1 = col, dim2 = row (transposed == true).
                var totalRows = transposed ? dim2 : dim1;
                var totalCols = transposed ? dim1 : dim2;
                var rows = Math.Min(totalRows, maxRows);
                var cols = Math.Min(totalCols, maxCols);
                if (SafeArrayAccessData(psa, out var dataPtr) < 0 || dataPtr == 0)
                {
                    return [];
                }

                try
                {
                    var items = (ComVariant*)dataPtr;
                    var matrix = new ComCellValue[rows][];
                    var stride = (nuint)dim1;
                    for (var r = 0; r < rows; r++)
                    {
                        var row = new ComCellValue[cols];
                        for (var c = 0; c < cols; c++)
                        {
                            var idx = transposed
                                ? ((nuint)r * stride) + (nuint)c
                                : ((nuint)c * stride) + (nuint)r;
                            row[c] = VariantToCell(items[idx]);
                        }

                        matrix[r] = row;
                    }

                    return matrix;
                }
                finally
                {
                    _ = SafeArrayUnaccessData(psa);
                }
            }

            return [];
        }

        if (vt is VarEnum.VT_EMPTY or VarEnum.VT_NULL && transposed)
        {
            return [];
        }

        // Single-cell Range returns a scalar VARIANT instead of a 2D SAFEARRAY.
        return [[VariantToCell(raw)]];
    }

    private static nint ReadByRefPtr(nint ptr) => ptr == 0 ? 0 : *(nint*)ptr;

    private static ComCellValue VariantToCell(in ComVariant value, int depth = 0)
    {
        var vt = value.VarType;
        if ((vt & VarEnum.VT_BYREF) != 0)
        {
            var ptr = value.GetRawDataRef<nint>();
            if (ptr == 0)
            {
                return ComCellValue.Null;
            }

            var innerVt = vt & ~VarEnum.VT_BYREF;
            if (innerVt == VarEnum.VT_VARIANT && depth < 4)
            {
                return VariantToCell(*(ComVariant*)ptr, depth + 1);
            }

            return innerVt switch
            {
                VarEnum.VT_BSTR => new ComCellValue(ComCellKind.String, Text: *(nint*)ptr == 0 ? string.Empty : Marshal.PtrToStringBSTR(*(nint*)ptr)),
                VarEnum.VT_BOOL => new ComCellValue(ComCellKind.Boolean, Bool: *(short*)ptr != 0),
                VarEnum.VT_I1 => new ComCellValue(ComCellKind.Number, Number: *(sbyte*)ptr),
                VarEnum.VT_UI1 => new ComCellValue(ComCellKind.Number, Number: *(byte*)ptr),
                VarEnum.VT_I2 => new ComCellValue(ComCellKind.Number, Number: *(short*)ptr),
                VarEnum.VT_UI2 => new ComCellValue(ComCellKind.Number, Number: *(ushort*)ptr),
                VarEnum.VT_I4 or VarEnum.VT_INT => new ComCellValue(ComCellKind.Number, Number: *(int*)ptr),
                VarEnum.VT_UI4 or VarEnum.VT_UINT => new ComCellValue(ComCellKind.Number, Number: *(uint*)ptr),
                VarEnum.VT_I8 => new ComCellValue(ComCellKind.Int64, Int64: *(long*)ptr),
                VarEnum.VT_UI8 => *(ulong*)ptr <= long.MaxValue
                    ? new ComCellValue(ComCellKind.Int64, Int64: (long)*(ulong*)ptr)
                    : new ComCellValue(ComCellKind.Decimal, Decimal: *(ulong*)ptr),
                VarEnum.VT_R4 => DoubleToCell(*(float*)ptr),
                VarEnum.VT_R8 => DoubleToCell(*(double*)ptr),
                VarEnum.VT_CY => new ComCellValue(ComCellKind.Decimal, Decimal: *(long*)ptr / 10000m),
                VarEnum.VT_DECIMAL => ReadComDecimal((byte*)ptr),
                VarEnum.VT_DATE => OaDateToCell(*(double*)ptr),
                VarEnum.VT_ERROR => ErrorCodeToCell(*(int*)ptr),
                _ => new ComCellValue(ComCellKind.String, Text: $"({vt})"),
            };
        }

        switch (vt)
        {
            case VarEnum.VT_EMPTY:
            case VarEnum.VT_NULL:
                return ComCellValue.Null;

            case VarEnum.VT_BSTR:
                return new ComCellValue(ComCellKind.String, Text: value.As<string?>() ?? string.Empty);

            case VarEnum.VT_BOOL:
                return new ComCellValue(ComCellKind.Boolean, Bool: value.As<bool>());

            case VarEnum.VT_I1:
                return new ComCellValue(ComCellKind.Number, Number: value.As<sbyte>());
            case VarEnum.VT_UI1:
                return new ComCellValue(ComCellKind.Number, Number: value.As<byte>());
            case VarEnum.VT_I2:
                return new ComCellValue(ComCellKind.Number, Number: value.As<short>());
            case VarEnum.VT_UI2:
                return new ComCellValue(ComCellKind.Number, Number: value.As<ushort>());
            case VarEnum.VT_I4:
            case VarEnum.VT_INT:
                return new ComCellValue(ComCellKind.Number, Number: value.As<int>());
            case VarEnum.VT_UI4:
            case VarEnum.VT_UINT:
                return new ComCellValue(ComCellKind.Number, Number: value.As<uint>());
            case VarEnum.VT_I8:
                return new ComCellValue(ComCellKind.Int64, Int64: value.As<long>());
            case VarEnum.VT_UI8:
            {
                var u = value.As<ulong>();
                return u <= long.MaxValue
                    ? new ComCellValue(ComCellKind.Int64, Int64: (long)u)
                    : new ComCellValue(ComCellKind.Decimal, Decimal: u);
            }
            case VarEnum.VT_R4:
                return DoubleToCell(value.As<float>());
            case VarEnum.VT_R8:
                return DoubleToCell(value.As<double>());
            case VarEnum.VT_CY:
                return new ComCellValue(ComCellKind.Decimal, Decimal: value.GetRawDataRef<long>() / 10000m);
            case VarEnum.VT_DECIMAL:
                return new ComCellValue(ComCellKind.Decimal, Decimal: value.As<decimal>());
            case VarEnum.VT_DATE:
                return OaDateToCell(value.GetRawDataRef<double>());
            case VarEnum.VT_ERROR:
                return ErrorCodeToCell(value.As<int>());
            case VarEnum.VT_DISPATCH:
                return new ComCellValue(ComCellKind.String, Text: "(object)");
            case VarEnum.VT_UNKNOWN:
                return new ComCellValue(ComCellKind.String, Text: "(unknown)");
            default:
                return new ComCellValue(ComCellKind.String, Text: $"({vt})");
        }
    }

    private static unsafe ComCellValue ReadComDecimal(byte* ptr)
    {
        // COM tagDEC layout: wReserved (2), scale (1), sign (1), Hi32 (4), Lo32 (4), Mid32 (4).
        // Construct System.Decimal explicitly so non-zero wReserved bytes never violate CLR invariants.
        var scale = *(ptr + 2);
        if (scale > 28)
        {
            return new ComCellValue(ComCellKind.String, Text: "(VT_DECIMAL)");
        }

        var isNegative = (*(ptr + 3) & 0x80) != 0;
        var hi = *(int*)(ptr + 4);
        var lo = *(int*)(ptr + 8);
        var mid = *(int*)(ptr + 12);
        return new ComCellValue(ComCellKind.Decimal, Decimal: new decimal(lo, mid, hi, isNegative, scale));
    }

    private static ComCellValue DoubleToCell(double d)
    {
        if (double.IsNaN(d)) return new ComCellValue(ComCellKind.SpecialNumber, Text: "NaN");
        if (double.IsPositiveInfinity(d)) return new ComCellValue(ComCellKind.SpecialNumber, Text: "Infinity");
        if (double.IsNegativeInfinity(d)) return new ComCellValue(ComCellKind.SpecialNumber, Text: "-Infinity");
        return new ComCellValue(ComCellKind.Number, Number: d);
    }

    private static ComCellValue OaDateToCell(double oa)
    {
        if (!double.IsFinite(oa) || oa <= -657435.0 || oa >= 2958466.0)
        {
            return new ComCellValue(ComCellKind.Error, Text: "#NUM!");
        }

        var dt = DateTime.FromOADate(oa);
        if (dt.TimeOfDay == TimeSpan.Zero)
        {
            return new ComCellValue(ComCellKind.Date, Text: dt.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture));
        }

        return new ComCellValue(ComCellKind.DateTime, Text: dt.ToString("yyyy-MM-ddTHH:mm:ss.fff", CultureInfo.InvariantCulture));
    }

    private static ComCellValue ErrorCodeToCell(int code)
    {
        var label = code switch
        {
            unchecked((int)0x800A07D0) => "#NULL!",
            unchecked((int)0x800A07D7) => "#DIV/0!",
            unchecked((int)0x800A07DF) => "#VALUE!",
            unchecked((int)0x800A07E7) => "#REF!",
            unchecked((int)0x800A07ED) => "#NAME?",
            unchecked((int)0x800A07F4) => "#NUM!",
            unchecked((int)0x800A07FA) => "#N/A",
            unchecked((int)0x800A07FB) => "#GETTING_DATA",
            unchecked((int)0x800A07FD) => "#SPILL!",
            unchecked((int)0x800A07FE) => "#CONNECT!",
            unchecked((int)0x800A07FF) => "#BLOCKED!",
            unchecked((int)0x800A0800) => "#UNKNOWN!",
            unchecked((int)0x800A0801) => "#FIELD!",
            unchecked((int)0x800A0802) => "#CALC!",
            _ => $"Error 0x{code:X8}",
        };
        return new ComCellValue(ComCellKind.Error, Text: label);
    }

    [LibraryImport("oleaut32.dll")]
    private static partial uint SafeArrayGetDim(nint psa);

    [LibraryImport("oleaut32.dll")]
    private static partial int SafeArrayGetLBound(nint psa, uint nDim, out int plLbound);

    [LibraryImport("oleaut32.dll")]
    private static partial int SafeArrayGetUBound(nint psa, uint nDim, out int plUbound);

    [LibraryImport("oleaut32.dll")]
    private static partial int SafeArrayAccessData(nint psa, out nint ppvData);

    [LibraryImport("oleaut32.dll")]
    private static partial int SafeArrayUnaccessData(nint psa);

    /// <summary>
    /// Calls <c>Workbook.Connections.Add2(Name, Description, ConnectionString, CommandText, lCmdtype, CreateModelConnection, ImportRelationships)</c>.
    /// </summary>
    public DispatchObject? CallAddModelConnection(
        string name,
        string description,
        string connectionString,
        string commandText,
        int cmdType,
        bool createModelConnection,
        bool importRelationships)
    {
        ArgumentNullException.ThrowIfNull(name);
        ArgumentNullException.ThrowIfNull(description);
        ArgumentNullException.ThrowIfNull(connectionString);
        ArgumentNullException.ThrowIfNull(commandText);

        var dispId = GetDispId("Add2");
        if (dispId == DispId.Unknown)
        {
            throw new InvalidOperationException("The object has no member named 'Add2'.");
        }

        using var vName = ComVariant.Create(name);
        using var vDesc = ComVariant.Create(description);
        using var vConn = ComVariant.Create(connectionString);
        using var vCmd = ComVariant.Create(commandText);
        var vCmdType = ComVariant.Create(cmdType);
        var vModel = ComVariant.Create(createModelConnection);
        var vRel = ComVariant.Create(importRelationships);
        using var result = InvokeCore(
            dispId,
            InvokeKind.Method | InvokeKind.PropertyGet,
            [vName, vDesc, vConn, vCmd, vCmdType, vModel, vRel]);
        return FromVariant(result);
    }

    /// <summary>
    /// Calls a method with two integer arguments and renders whatever it returns as text - the
    /// shape of `CodeModule.Lines(1, CountOfLines)`, a module's whole text in one read.
    /// </summary>
    public string CallToString(string name, int first, int second)
    {
        var dispId = GetDispId(name);
        if (dispId == DispId.Unknown)
        {
            throw new InvalidOperationException($"The object has no member named '{name}'.");
        }

        using var a = ComVariant.Create(first);
        using var b = ComVariant.Create(second);
        using var result = InvokeCore(dispId, InvokeKind.Method | InvokeKind.PropertyGet, [a, b]);
        return Display(result);
    }

    /// <summary>
    /// Calls a method with two string arguments and renders whatever it returns as text - the
    /// shape of `Application.Run "<runner>", "<testId>"`, where the runner's String return is
    /// the test's result JSON.
    /// </summary>
    public string CallToString(string name, string first, string second)
    {
        ArgumentNullException.ThrowIfNull(first);
        ArgumentNullException.ThrowIfNull(second);

        var dispId = GetDispId(name);
        if (dispId == DispId.Unknown)
        {
            throw new InvalidOperationException($"The object has no member named '{name}'.");
        }

        using var a = ComVariant.Create(first);
        using var b = ComVariant.Create(second);
        using var result = InvokeCore(dispId, InvokeKind.Method | InvokeKind.PropertyGet, [a, b]);
        return Display(result);
    }

    /// <summary>
    /// Calls a method with one string argument and renders whatever it returns as text.
    ///
    /// The result is shown to a developer, so it is rendered the way the language spells things
    /// rather than the way this runtime does: True rather than true, Empty and Null by name.
    /// </summary>
    public string CallToString(string name, string argument)
    {
        ArgumentNullException.ThrowIfNull(argument);

        var dispId = GetDispId(name);
        if (dispId == DispId.Unknown)
        {
            throw new InvalidOperationException($"The object has no member named '{name}'.");
        }

        using var value = ComVariant.Create(argument);
        using var result = InvokeCore(dispId, InvokeKind.Method | InvokeKind.PropertyGet, [value]);
        return Display(result);
    }

    /// <summary>
    /// Calls a method with one string argument for the text it returns, or null when it returns
    /// anything other than text. Unlike <see cref="CallToString(string, string)"/> nothing is
    /// rendered: an Empty answer is no text, not the word "Empty".
    /// </summary>
    public string? CallString(string name, string argument)
    {
        ArgumentNullException.ThrowIfNull(argument);

        var dispId = GetDispId(name);
        if (dispId == DispId.Unknown)
        {
            throw new InvalidOperationException($"The object has no member named '{name}'.");
        }

        using var value = ComVariant.Create(argument);
        using var result = InvokeCore(dispId, InvokeKind.Method | InvokeKind.PropertyGet, [value]);
        return result.VarType == VarEnum.VT_BSTR ? VariantToString(result) : null;
    }

    /// <summary>Renders a variant the way VBA would print it.</summary>
    private static string Display(in ComVariant value) => value.VarType switch
    {
        VarEnum.VT_EMPTY => "Empty",
        VarEnum.VT_NULL => "Null",
        VarEnum.VT_BOOL => value.As<bool>() ? "True" : "False",
        VarEnum.VT_I2 => value.As<short>().ToString(CultureInfo.InvariantCulture),
        VarEnum.VT_I4 or VarEnum.VT_INT => value.As<int>().ToString(CultureInfo.InvariantCulture),
        VarEnum.VT_R4 => value.As<float>().ToString(CultureInfo.InvariantCulture),
        VarEnum.VT_R8 => value.As<double>().ToString(CultureInfo.InvariantCulture),

        // Currency is a scaled long on the wire; the generic reader throws on it, and this
        // rendered as the literal text "VT_CY" - which is what a font's Size printed as.
        VarEnum.VT_CY => (value.GetRawDataRef<long>() / 10000m).ToString(CultureInfo.InvariantCulture),
        VarEnum.VT_DECIMAL => value.As<decimal>().ToString(CultureInfo.InvariantCulture),
        VarEnum.VT_DATE => FormatOaDate(value, "yyyy-MM-dd HH:mm:ss"),
        VarEnum.VT_BSTR => VariantToString(value) ?? string.Empty,
        VarEnum.VT_DISPATCH or VarEnum.VT_UNKNOWN => "[object]",
        var vt when (vt & VarEnum.VT_ARRAY) != 0 => FormatArrayDisplay(value),
        _ => value.VarType.ToString(),
    };

    private static string FormatOaDate(in ComVariant value, string? format = null)
    {
        var oa = value.GetRawDataRef<double>();
        if (oa > -657435.0 && oa < 2958466.0)
        {
            var dt = DateTime.FromOADate(oa);
            return format is null
                ? dt.ToString(CultureInfo.InvariantCulture)
                : dt.ToString(format, CultureInfo.InvariantCulture);
        }

        return oa.ToString(CultureInfo.InvariantCulture);
    }

    private static string FormatArrayDisplay(in ComVariant value)
    {
        var vt = value.VarType;
        var psa = (vt & VarEnum.VT_BYREF) != 0
            ? ReadByRefPtr(value.GetRawDataRef<nint>())
            : value.GetRawDataRef<nint>();
        if (psa == 0)
        {
            return "<Array>";
        }

        var dims = SafeArrayGetDim(psa);
        if (dims == 1 && SafeArrayGetLBound(psa, 1, out var l1) >= 0 && SafeArrayGetUBound(psa, 1, out var u1) >= 0)
        {
            return u1 < l1 ? "<Array()>" : $"<Array({l1} To {u1})>";
        }

        if (dims == 2
            && SafeArrayGetLBound(psa, 1, out var l21) >= 0
            && SafeArrayGetUBound(psa, 1, out var u21) >= 0
            && SafeArrayGetLBound(psa, 2, out var l22) >= 0
            && SafeArrayGetUBound(psa, 2, out var u22) >= 0)
        {
            return $"<Array({l21} To {u21}, {l22} To {u22})>";
        }

        if (dims > 2 && dims <= 60)
        {
            var sb = new System.Text.StringBuilder("<Array(");
            for (uint d = 1; d <= dims; d++)
            {
                if (d > 1)
                {
                    sb.Append(", ");
                }

                if (SafeArrayGetLBound(psa, d, out var ld) < 0 || SafeArrayGetUBound(psa, d, out var ud) < 0)
                {
                    return "<Array>";
                }

                sb.Append(CultureInfo.InvariantCulture, $"{ld} To {ud}");
            }

            sb.Append(")>");
            return sb.ToString();
        }

        return "<Array>";
    }

    /// <summary>Reads a property that returns another automation object.</summary>
    public DispatchObject? GetObject(string name)
    {
        using var value = GetProperty(name);
        var child = FromVariant(value);
        if (
            child is not null
            && _brokenDispatchFallback == Core.Editor.ExcelDispatchIds.TryResolveWorkbookFallback
        )
        {
            if (
                string.Equals(name, "Sheets", StringComparison.OrdinalIgnoreCase)
                || string.Equals(name, "Worksheets", StringComparison.OrdinalIgnoreCase)
            )
            {
                child.WithItemBrokenDispatchFallback(Core.Editor.ExcelDispatchIds.TryResolveSheetFallback);
            }
            else if (string.Equals(name, "ActiveSheet", StringComparison.OrdinalIgnoreCase))
            {
                child.WithBrokenDispatchFallback(Core.Editor.ExcelDispatchIds.TryResolveSheetFallback);
            }
        }

        return child;
    }

    /// <summary>Calls a method that returns an object, with no arguments.</summary>
    public DispatchObject? CallObject(string name)
    {
        var dispId = GetDispId(name);
        if (dispId == DispId.Unknown)
        {
            throw new InvalidOperationException($"The object has no member named '{name}'.");
        }

        using var value = InvokeCore(dispId, InvokeKind.Method | InvokeKind.PropertyGet, []);
        return FromVariant(value);
    }

    /// <summary>Calls a method that takes numbers and returns another automation object.</summary>
    public DispatchObject? CallObject(string name, params ReadOnlySpan<int> arguments)
    {
        var dispId = GetDispId(name);
        if (dispId == DispId.Unknown)
        {
            throw new InvalidOperationException($"The object has no member named '{name}'.");
        }

        // Numbers own nothing, so there is nothing to release per argument.
        var variants = new ComVariant[arguments.Length];
        for (var i = 0; i < arguments.Length; i++)
        {
            variants[i] = ComVariant.Create(arguments[i]);
        }

        using var value = InvokeCore(dispId, InvokeKind.Method | InvokeKind.PropertyGet, variants);
        return FromVariant(value);
    }

    /// <summary>Calls a method that returns nothing and takes no arguments.</summary>
    public void Invoke(string name)
    {
        var dispId = GetDispId(name);
        if (dispId == DispId.Unknown)
        {
            throw new InvalidOperationException($"The object has no member named '{name}'.");
        }

        using var result = InvokeCore(dispId, InvokeKind.Method, []);
    }

    /// <summary>
    /// Calls a method that returns nothing and takes numbers, which is every positioning call on
    /// the editor object model.
    /// </summary>
    public void Invoke(string name, params ReadOnlySpan<int> arguments)
    {
        var dispId = GetDispId(name);
        if (dispId == DispId.Unknown)
        {
            throw new InvalidOperationException($"The object has no member named '{name}'.");
        }

        // Numbers own nothing, so there is no per-argument cleanup here. Anything that allocates
        // (a string, an object) must be released through the array element rather than a copy of
        // it, which is why this overload is deliberately limited to numbers.
        var variants = new ComVariant[arguments.Length];
        for (var i = 0; i < arguments.Length; i++)
        {
            variants[i] = ComVariant.Create(arguments[i]);
        }

        using var result = InvokeCore(dispId, InvokeKind.Method, variants);
    }

    /// <summary>
    /// Calls a method whose arguments are all numbers the callee writes into.
    ///
    /// This is how the editor reports where the caret is: it has no property for it, only a method
    /// with four out parameters. The storage has to be ours and has to outlive the call, and each
    /// descriptor points straight at one of the slots rather than at a second variant, because a
    /// variant of a variant would only reach the callee through the dispatch layer's coercion and
    /// whether that runs depends on how the callee implements Invoke.
    /// </summary>
    public void InvokeInt32s(string name, Span<int> results)
    {
        var dispId = GetDispId(name);
        if (dispId == DispId.Unknown)
        {
            throw new InvalidOperationException($"The object has no member named '{name}'.");
        }

        fixed (int* values = results)
        {
            var variants = new ComVariant[results.Length];
            for (var i = 0; i < results.Length; i++)
            {
                variants[i] = ComVariant.CreateRaw(VarEnum.VT_BYREF | VarEnum.VT_I4, (nint)(values + i));
            }

            // Nothing is freed for a by-reference variant: the storage is the caller's, which is
            // this stack frame.
            using var result = InvokeCore(dispId, InvokeKind.Method, variants);
        }
    }

    /// <summary>
    /// Calls a method that takes one string and returns nothing, which is how a module is given
    /// its source.
    /// </summary>
    public void Invoke(string name, string argument)
    {
        ArgumentNullException.ThrowIfNull(argument);

        var dispId = GetDispId(name);
        if (dispId == DispId.Unknown)
        {
            throw new InvalidOperationException($"The object has no member named '{name}'.");
        }

        // The variant owns the string it was built from and frees it when it is cleared, so it is
        // disposed here rather than after the call returns.
        using var value = ComVariant.Create(argument);
        using var result = InvokeCore(dispId, InvokeKind.Method, [value]);
    }

    /// <summary>Calls a method that takes one boolean argument and returns nothing.</summary>
    public void Invoke(string name, bool argument)
    {
        var dispId = GetDispId(name);
        if (dispId == DispId.Unknown)
        {
            throw new InvalidOperationException($"The object has no member named '{name}'.");
        }

        using var value = ComVariant.Create(argument);
        using var result = InvokeCore(dispId, InvokeKind.Method, [value]);
    }

    /// <summary>
    /// Calls a method that takes a number and then a string, which is how lines are inserted
    /// into a module at a position.
    /// </summary>
    public void Invoke(string name, int first, string second)
    {
        ArgumentNullException.ThrowIfNull(second);

        var dispId = GetDispId(name);
        if (dispId == DispId.Unknown)
        {
            throw new InvalidOperationException($"The object has no member named '{name}'.");
        }

        // The string variant owns what it was built from and frees it when cleared; the number
        // owns nothing.
        using var text = ComVariant.Create(second);
        var position = ComVariant.Create(first);
        using var result = InvokeCore(dispId, InvokeKind.Method, [position, text]);
    }

    /// <summary>
    /// Calls a method that takes a string and then two numbers, which is how a type library
    /// reference is added by identity: `References.AddFromGuid(guid, major, minor)`.
    /// </summary>
    public void Invoke(string name, string first, int second, int third)
    {
        ArgumentNullException.ThrowIfNull(first);

        var dispId = GetDispId(name);
        if (dispId == DispId.Unknown)
        {
            throw new InvalidOperationException($"The object has no member named '{name}'.");
        }

        // The string variant owns what it was built from and frees it when cleared; the numbers
        // own nothing.
        using var text = ComVariant.Create(first);
        var major = ComVariant.Create(second);
        var minor = ComVariant.Create(third);
        using var result = InvokeCore(dispId, InvokeKind.Method, [text, major, minor]);
    }

    /// <summary>
    /// Reads an indexed member, which is how automation collections expose their items. Editor
    /// collections are one-based.
    /// </summary>
    public DispatchObject? GetItem(string collectionMember, int index)
    {
        using var collection = GetObject(collectionMember);
        return collection?.GetItem(index);
    }

    /// <summary>Reads item <paramref name="index"/> from a collection object.</summary>
    public DispatchObject? GetItem(int index)
    {
        var dispId = GetDispId("Item");
        if (dispId == DispId.Unknown)
        {
            dispId = DispId.Value;
        }

        using var argument = ComVariant.Create(index);
        using var value = InvokeCore(dispId, InvokeKind.Method | InvokeKind.PropertyGet, [argument]);
        var item = FromVariant(value);
        if (item is not null && _itemBrokenDispatchFallback is not null)
        {
            item.WithBrokenDispatchFallback(_itemBrokenDispatchFallback);
        }

        return item;
    }

    /// <summary>Reads a named item from a collection that indexes by name as well as position.</summary>
    public DispatchObject? GetItem(string name)
    {
        ArgumentException.ThrowIfNullOrEmpty(name);

        var dispId = GetDispId("Item");
        if (dispId == DispId.Unknown)
        {
            dispId = DispId.Value;
        }

        // The variant owns the string it was built from and frees it when disposed.
        using var argument = ComVariant.Create(name);
        using var value = InvokeCore(dispId, InvokeKind.Method | InvokeKind.PropertyGet, [argument]);
        var item = FromVariant(value);
        if (item is not null && _itemBrokenDispatchFallback is not null)
        {
            item.WithBrokenDispatchFallback(_itemBrokenDispatchFallback);
        }

        return item;
    }

    /// <summary>
    /// Returns the first item in a 1-based collection matching <paramref name="predicate"/>,
    /// disposing every non-matching item and transferring ownership of the match to the caller.
    /// Individual items that raise <see cref="COMException"/> or <see cref="InvalidOperationException"/>
    /// are skipped cleanly rather than aborting enumeration for later healthy items (#670).
    /// </summary>
    public DispatchObject? FirstItemMatching(Func<DispatchObject, bool> predicate)
    {
        ArgumentNullException.ThrowIfNull(predicate);

        var count = GetInt32("Count");
        for (var i = 1; i <= count; i++)
        {
            DispatchObject? item;
            try
            {
                item = GetItem(i);
            }
            catch (COMException)
            {
                continue;
            }
            catch (InvalidOperationException)
            {
                continue;
            }

            if (item is null)
            {
                continue;
            }

            var matched = false;
            try
            {
                if (predicate(item))
                {
                    matched = true;
                    return item;
                }
            }
            catch (COMException)
            {
                // Skip unreadable collection members rather than failing the scan.
            }
            catch (InvalidOperationException)
            {
                // Skip members whose IDispatch refused lookup rather than failing the scan.
            }
            finally
            {
                if (!matched)
                {
                    item.Dispose();
                }
            }
        }

        return null;
    }

    /// <summary>Writes a boolean property.</summary>
    public void SetBool(string name, bool value) => SetProperty(name, ComVariant.Create(value));

    /// <summary>
    /// Writes a property that takes another automation object, which is how the active pane is
    /// chosen. The variant is given a reference of its own, because clearing it releases one.
    ///
    /// Assigned by reference, which is its own invoke kind: an object property put that arrives
    /// as an ordinary put asks the callee to copy a value, and the editor refuses that outright.
    /// </summary>
    public void SetObject(string name, DispatchObject value)
    {
        ArgumentNullException.ThrowIfNull(value);
        ObjectDisposedException.ThrowIf(!value.IsAlive, value);

        Marshal.AddRef(value.Pointer);
        SetProperty(name, ComVariant.CreateRaw(VarEnum.VT_DISPATCH, value.Pointer), InvokeKind.PropertyPutRef);
    }

    /// <summary>
    /// Writes NOTHING to an object property - `Set x.Picture = Nothing`, which is how a picture
    /// is taken off a control. By reference like any object assignment, because a null handed to
    /// an ordinary put is a value the callee is asked to copy rather than a reference to clear.
    /// </summary>
    public void ClearObject(string name) =>
        SetProperty(name, ComVariant.CreateRaw(VarEnum.VT_DISPATCH, nint.Zero), InvokeKind.PropertyPutRef);

    /// <summary>
    /// Writes an object property as an ORDINARY put - the opposite convention from
    /// <see cref="SetObject"/>, and needed because callees disagree: the editor refuses a plain
    /// put where a reference assignment was meant, and the VBE's AddIn object refuses the
    /// reference form on its `Object` property. The caller picks the convention its callee
    /// speaks; trying one and falling back to the other is legitimate.
    /// </summary>
    public void SetObjectByValue(string name, DispatchObject value)
    {
        ArgumentNullException.ThrowIfNull(value);
        ObjectDisposedException.ThrowIf(!value.IsAlive, value);

        Marshal.AddRef(value.Pointer);
        SetProperty(name, ComVariant.CreateRaw(VarEnum.VT_DISPATCH, value.Pointer), InvokeKind.PropertyPut);
    }

    /// <summary>
    /// Writes any property.
    ///
    /// A property assignment is the one call shape that carries a named argument: the value being
    /// assigned is identified by a reserved dispatch identifier rather than by position. Without it
    /// the call arrives with a value the callee cannot account for and is refused.
    ///
    /// This is worth stating plainly because it was got wrong once and the wrong conclusion was
    /// drawn from it. Two setters here passed the value positionally, every assignment through them
    /// failed, and the failures were read as the editor refusing to allow those properties to be
    /// set. They were refusals of a malformed call.
    /// </summary>
    private void SetProperty(string name, ComVariant value, InvokeKind kind = InvokeKind.PropertyPut)
    {
        try
        {
            ObjectDisposedException.ThrowIf(_dispatch is null, this);

            var dispId = GetDispId(name);
            if (dispId == DispId.Unknown)
            {
                throw new InvalidOperationException($"The object has no member named '{name}'.");
            }

            var namedArgument = DispId.PropertyPut;
            var parameters = default(DispatchParameters);
            parameters.Arguments = (nint)(&value);
            parameters.ArgumentCount = 1;
            parameters.NamedArguments = (nint)(&namedArgument);
            parameters.NamedArgumentCount = 1;

            var exception = default(ExcepInfo);

            var hr = _dispatch.Invoke(
                dispId,
                NullGuid,
                0,
                (ushort)kind,
                (nint)(&parameters),
                0,
                (nint)(&exception),
                0);

            if (hr < 0)
            {
                Throw(hr, ref exception);
            }
        }
        finally
        {
            value.Dispose();
        }
    }

    private static readonly Guid DispatchIid = new("00020400-0000-0000-C000-000000000046");

    private static DispatchObject? FromVariant(in ComVariant value)
    {
        if (value.VarType is not (VarEnum.VT_DISPATCH or VarEnum.VT_UNKNOWN))
        {
            return null;
        }

        var pointer = value.GetRawDataRef<nint>();
        if (pointer == 0)
        {
            return null;
        }

        if (value.VarType == VarEnum.VT_UNKNOWN)
        {
            var iid = DispatchIid;
            return Marshal.QueryInterface(pointer, in iid, out var dispatchPtr) >= 0 && dispatchPtr != 0
                ? Attach(dispatchPtr)
                : null;
        }

        // The variant still owns its reference and will release on dispose, so take our own.
        return AttachBorrowed(pointer);
    }

    /// <summary>
    /// A variant as text, WITHOUT materialising a wrapper for an interface it happens to hold.
    ///
    /// THE SECOND WRAPPER THAT KILLED EXCEL, and it hid from the counter built to catch the first.
    /// The fallback here was `value.As&lt;object&gt;()?.ToString()`, which for a variant holding
    /// VT_DISPATCH or VT_UNKNOWN asks the runtime to build a managed wrapper over that interface.
    /// That wrapper is nobody's: it is not taken through ComRuntime, so the live count never sees
    /// it, and it is never disposed, so the FINALIZER THREAD releases it. Releasing an
    /// apartment-threaded object there is an access violation the runtime cannot throw, and the
    /// stack is the same one as lessons 36: ComObject.Finalize, Marshal.Release, FailFast.
    ///
    /// It was invisible to the leak sweep for exactly the reason it was dangerous: the sweep
    /// measures wrappers this product TOOK, and this one was taken behind its back. What found it
    /// was the crash reporter reading the fault out of the event log the moment a suite could not
    /// connect (2026-08-07).
    ///
    /// So an interface-valued variant is described rather than converted. Nothing that reads a
    /// property as text wants the object anyway; the callers that do want it go through
    /// FromVariant, which takes its own counted reference.
    /// </summary>
    private static string? VariantToString(in ComVariant value) => value.VarType switch
    {
        VarEnum.VT_BSTR => value.As<string?>(),
        VarEnum.VT_EMPTY or VarEnum.VT_NULL => null,

        // Named, not built. Asking for the object here is what leaked one per read.
        VarEnum.VT_DISPATCH => "(object)",
        VarEnum.VT_UNKNOWN => "(unknown)",

        VarEnum.VT_I1 => value.As<sbyte>().ToString(CultureInfo.InvariantCulture),
        VarEnum.VT_UI1 => value.As<byte>().ToString(CultureInfo.InvariantCulture),
        VarEnum.VT_I2 => value.As<short>().ToString(CultureInfo.InvariantCulture),
        VarEnum.VT_UI2 => value.As<ushort>().ToString(CultureInfo.InvariantCulture),
        VarEnum.VT_I4 or VarEnum.VT_INT => value.As<int>().ToString(CultureInfo.InvariantCulture),
        VarEnum.VT_UI4 or VarEnum.VT_UINT => value.As<uint>().ToString(CultureInfo.InvariantCulture),
        VarEnum.VT_I8 => value.As<long>().ToString(CultureInfo.InvariantCulture),
        VarEnum.VT_UI8 => value.As<ulong>().ToString(CultureInfo.InvariantCulture),
        VarEnum.VT_R4 => value.As<float>().ToString(CultureInfo.InvariantCulture),
        VarEnum.VT_R8 => value.As<double>().ToString(CultureInfo.InvariantCulture),
        VarEnum.VT_CY => (value.GetRawDataRef<long>() / 10000m).ToString(CultureInfo.InvariantCulture),
        VarEnum.VT_DECIMAL => value.As<decimal>().ToString(CultureInfo.InvariantCulture),
        VarEnum.VT_BOOL => value.As<bool>() ? "True" : "False",
        VarEnum.VT_DATE => FormatOaDate(value),
        VarEnum.VT_ERROR => $"(error 0x{value.As<int>():X8})",

        /*
         * NAMED, NEVER BUILT. This was `value.As<object>()?.ToString()` and it is the SAME leak
         * as the one described above, left in the one branch the fix for it did not cover.
         *
         * VT_DISPATCH and VT_UNKNOWN were handled by name, and a variant that carries an
         * interface WITH A FLAG ON IT does not match either: `VT_BYREF | VT_DISPATCH` is not
         * `VT_DISPATCH`, and `VT_ARRAY | VT_VARIANT` holds whatever its elements hold. Every one
         * of those fell to the default and asked the runtime to build a wrapper nobody owns,
         * which the finalizer thread then released - an access violation on an apartment-threaded
         * object, and Excel with it. Found 2026-08-08 by a crash carrying the identical stack
         * (ComObject.Finalize, Marshal.Release, FailFast) hours after the sweep was reading a
         * balanced 13.
         *
         * So there is no object-materialising path left in this method at all. Nothing that reads
         * a property AS TEXT wants the object; callers that do want it go through FromVariant,
         * which takes its own counted reference. A type this does not name is described by its
         * type rather than converted, which is a worse string and not a dead host.
         */
        _ => $"({value.VarType})",
    };

    /// <summary>DISP_E_EXCEPTION: the callee raised an error and filled in the description.</summary>
    private const int DispatchException = unchecked((int)0x80020009);

    /// <summary>
    /// Raises the failure, preferring what the callee said over what the runtime would say.
    ///
    /// The strings in the block belong to the caller once it has been filled in, so they are freed
    /// here whether or not they are used.
    /// </summary>
    private static unsafe void Throw(int hr, ref ExcepInfo exception)
    {
        try
        {
            if (hr != DispatchException)
            {
                Marshal.ThrowExceptionForHR(hr);
                return;
            }

            if (exception.DeferredFillIn != 0)
            {
                var fillIn = (delegate* unmanaged[Stdcall]<ExcepInfo*, int>)exception.DeferredFillIn;
                exception.DeferredFillIn = 0;
                fixed (ExcepInfo* pException = &exception)
                {
                    _ = fillIn(pException);
                }
            }

            var description = exception.Description == 0 ? null : Marshal.PtrToStringBSTR(exception.Description);
            var source = exception.Source == 0 ? null : Marshal.PtrToStringBSTR(exception.Source);

            if (string.IsNullOrWhiteSpace(description))
            {
                Marshal.ThrowExceptionForHR(exception.ErrorCode != 0 ? exception.ErrorCode : hr);
                return;
            }

            throw new InvalidOperationException(
                string.IsNullOrWhiteSpace(source) ? description.Trim() : $"{source.Trim()}: {description.Trim()}");
        }
        finally
        {
            FreeBstr(ref exception.Source);
            FreeBstr(ref exception.Description);
            FreeBstr(ref exception.HelpFile);
        }
    }

    private static void FreeBstr(ref nint value)
    {
        if (value != 0)
        {
            Marshal.FreeBSTR(value);
            value = 0;
        }
    }

    private ComVariant InvokeCore(int dispId, InvokeKind kind, ReadOnlySpan<ComVariant> arguments)
    {
        ObjectDisposedException.ThrowIf(_dispatch is null, this);

        var result = default(ComVariant);
        var parameters = default(DispatchParameters);

        // Automation expects arguments in reverse order.
        var reversed = arguments.Length == 0 ? [] : new ComVariant[arguments.Length];
        for (var i = 0; i < arguments.Length; i++)
        {
            reversed[i] = arguments[arguments.Length - 1 - i];
        }

        // Rich error information is asked for and used.
        //
        // When a call fails because the callee raised an error, the interesting part is the
        // description the callee wrote, not the HRESULT: "Type mismatch" against "Arg_COMException".
        // Passing nothing here throws the second one away, which for anything the developer typed
        // means the answer is discarded and a generic wrapper shown in its place.
        var exception = default(ExcepInfo);

        fixed (ComVariant* argumentBlock = reversed)
        {
            parameters.Arguments = arguments.Length == 0 ? 0 : (nint)argumentBlock;
            parameters.ArgumentCount = (uint)arguments.Length;

            var hr = _dispatch.Invoke(
                dispId,
                NullGuid,
                0,
                (ushort)kind,
                (nint)(&parameters),
                (nint)(&result),
                (nint)(&exception),
                0);

            if (hr < 0)
            {
                result.Dispose();
                Throw(hr, ref exception);
            }
        }

        return result;
    }

    /// <summary>
    /// Gives back BOTH references: the wrapper's and ours.
    ///
    /// THE ONE THAT WAS MISSING KILLED EXCEL. `GetOrCreateObjectForComInstance` builds a wrapper
    /// that takes its own reference on the pointer, and a `UniqueInstance` wrapper is not cached,
    /// so nothing else will ever give that reference back. Releasing only ours left the wrapper
    /// alive holding a live VBE object until the garbage collector got to it, and what runs then
    /// is `ComObject.Finalize` on the FINALIZER THREAD.
    ///
    /// The editor's objects are apartment-threaded and belong to the host's thread. Releasing one
    /// from the finalizer thread is not slow or untidy, it is invalid: it read as an access
    /// violation inside `Marshal.Release`, which ahead-of-time compilation cannot throw and so
    /// turns into a FailFast that takes the whole of Excel with it. Three crashes on 2026-08-07
    /// were this, wearing three different faces: one access violation reported against this
    /// library, one against VBE7.DLL, and two heap corruptions blamed on ntdll, because a release
    /// on the wrong thread corrupts COM's own bookkeeping and the damage is noticed somewhere
    /// else entirely, later, by whoever touches it next.
    ///
    /// ComHandle.Dispose has always done this and says why. This is the same rule, on the type
    /// that does nearly all the control-plane work.
    /// </summary>
    public void Dispose()
    {
        var pointer = Interlocked.Exchange(ref _pointer, 0);
        var dispatch = Interlocked.Exchange(ref _dispatch, null);

        // The wrapper's reference first: releasing ours while the wrapper still holds one is safe,
        // the reverse ordering reads as if the wrapper could outlive the object.
        ComRuntime.GiveBackWrapper(dispatch);

        if (pointer != 0)
        {
            Marshal.Release(pointer);
        }
    }
}
