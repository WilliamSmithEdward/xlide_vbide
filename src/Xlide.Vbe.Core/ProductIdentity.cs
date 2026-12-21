namespace Xlide.Vbe.Core;

/// <summary>
/// The identifiers that outlive everything else. These appear in the registry, in the MSI, and in
/// the add-in list the VBE shows the user. Changing one after release orphans installed copies.
/// </summary>
public static class ProductIdentity
{
    /// <summary>ProgID the VBE uses as the add-in key name, and to resolve the CLSID.</summary>
    public const string AddInProgId = "Xlide.VbeAddIn";

    /// <summary>CLSID of the add-in coclass.</summary>
    public const string AddInClsid = "588903F2-4CDE-4607-828A-6870A1F3FDC1";

    /// <summary>
    /// ProgID of the Excel COM add-in: the same library, loaded by Excel at its own start rather
    /// than by the VBE, which puts the xlide button on the ribbon. It is the key name under
    /// Software\Microsoft\Office\Excel\Addins.
    /// </summary>
    public const string ExcelAddInProgId = "Xlide.ExcelAddIn";

    /// <summary>CLSID of the Excel COM add-in coclass.</summary>
    public const string ExcelAddInClsid = "E9245E6C-8292-4F10-A6DD-3FADD2AAADE2";

    /// <summary>Description shown in Excel's COM Add-ins dialog.</summary>
    public const string ExcelAddInDescription = "Opens xlide from the ribbon, without opening the Visual Basic Editor first.";

    /// <summary>Name shown in the VBE add-in manager.</summary>
    public const string FriendlyName = "xlide";

    /// <summary>Description shown in the VBE add-in manager.</summary>
    public const string Description = "Modern VBA development inside the Visual Basic Editor.";

    /// <summary>
    /// ProgID of the running api door: `GetObject(, "Xlide.Api")` from VBA, or GetActiveObject
    /// from any automation client. Registered in the Running Object Table by a live dev session;
    /// distinct from <see cref="AddInProgId"/>, which names the add-in for the VBE loader.
    /// </summary>
    public const string ApiProgId = "Xlide.Api";

    /// <summary>CLSID behind <see cref="ApiProgId"/>.</summary>
    public const string ApiClsid = "B71F7E4E-C5A6-4FA4-9A6F-9A85B20778CE";

    /// <summary>Folder name used under LOCALAPPDATA for logs and state.</summary>
    public const string DataFolderName = "xlide";

    /// <summary>File name of the native shim library.</summary>
    public const string ShimFileName = "Xlide.Vbe.Shim.dll";

    /// <summary>File name of the language engine sidecar.</summary>
    public const string EngineFileName = "xlide-engine.exe";

    /// <summary>File name of the git the Source Control pane looks for. Never bundled.</summary>
    public const string GitFileName = "git.exe";

    /// <summary>
    /// The GitHub repository releases are published from. The updater asks its releases API for
    /// the newest release and accepts an installer only from its own download path, so these two
    /// names are the whole of what decides where a new build may come from. A unit test holds
    /// them to the RepositoryUrl in Directory.Build.props.
    /// </summary>
    public const string RepositoryOwner = "gabey9";

    /// <summary>The repository's name under <see cref="RepositoryOwner"/>.</summary>
    public const string RepositoryName = "xlide";
}
