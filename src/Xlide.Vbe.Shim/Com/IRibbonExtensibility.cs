using System.Runtime.InteropServices;
using System.Runtime.InteropServices.Marshalling;

namespace Xlide.Vbe.Shim.Com;

/// <summary>
/// The interface Office asks a COM add-in for when it builds the ribbon: one method that answers
/// the customUI markup for a ribbon id. Dual, so the four dispatch slots come first and the order
/// below is the vtable's.
///
/// The markup names its callbacks (onAction, getImage) by name, and Office reaches them through
/// the add-in's IDispatch: GetIDsOfNames, then Invoke with the IRibbonControl.
/// </summary>
[GeneratedComInterface]
[Guid("000C0396-0000-0000-C000-000000000046")]
internal partial interface IRibbonExtensibility
{
    [PreserveSig]
    int GetTypeInfoCount(out uint count);

    [PreserveSig]
    int GetTypeInfo(uint typeInfoIndex, uint lcid, out nint typeInfo);

    [PreserveSig]
    int GetIDsOfNames(in Guid riid, nint names, uint nameCount, uint lcid, nint dispIds);

    [PreserveSig]
    int Invoke(
        int dispIdMember,
        in Guid riid,
        uint lcid,
        ushort flags,
        nint dispParams,
        nint result,
        nint exceptionInfo,
        nint argumentError);

    /// <summary>The ribbon markup for <paramref name="ribbonId"/> (a BSTR), as a BSTR the caller frees.</summary>
    [PreserveSig]
    int GetCustomUI(nint ribbonId, out nint ribbonXml);
}
