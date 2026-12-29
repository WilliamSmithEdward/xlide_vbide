namespace Xlide.Vbe.Core.Editor;

/// <summary>
/// Classifies a host VBA document component (such as an Excel Worksheet, Workbook, or Chart sheet)
/// from its enumerated property names and returns the allow-list of browsable properties that are
/// safe to read in the Properties panel.
/// </summary>
/// <remarks>
/// Enumerating property names on a VBE <c>Properties</c> collection invokes nothing; reading
/// values invokes COM getters, some of which trigger host side effects (for example, reading mail
/// routing properties can launch an OS mail profile wizard). These allow-lists mirror the browsable
/// properties exposed by the native VBE Properties window (#585).
/// </remarks>
public static class DocumentPropertyClassifier
{
    /// <summary>Browsable properties for an Excel <c>Worksheet</c> document component.</summary>
    public static readonly IReadOnlyList<string> WorksheetProperties = [
        "Name", "DisplayPageBreaks", "DisplayRightToLeft", "EnableAutoFilter", "EnableCalculation",
        "EnableFormatConditionsCalculation", "EnableOutlining", "EnablePivotTable", "EnableSelection", "ScrollArea",
        "StandardWidth", "Visible"
    ];

    /// <summary>Browsable properties for an Excel <c>Workbook</c> document component.</summary>
    public static readonly IReadOnlyList<string> WorkbookProperties = [
        "AccuracyVersion", "AutoUpdateFrequency", "AutoUpdateSaveChanges", "ChangeHistoryDuration",
        "ConflictResolution", "Date1904", "DisplayDrawingObjects", "DisplayInkComments", "EnableAutoRecover",
        "EncryptionProvider", "EnvelopeVisible", "Final", "ForceFullCalculation", "HighlightChangesOnScreen",
        "InactiveListBorderVisible", "IsAddin", "KeepChangeHistory", "ListChangesOnNewSheet", "Password",
        "PrecisionAsDisplayed", "ReadOnlyRecommended", "RemovePersonalInformation", "Saved", "SaveLinkValues",
        "ShowConflictHistory", "ShowPivotChartActiveFields", "ShowPivotTableFieldList", "TemplateRemoveExtData",
        "UpdateLinks", "UpdateRemoteReferences"
    ];

    /// <summary>Browsable properties for an Excel <c>Chart</c> sheet document component (#585).</summary>
    public static readonly IReadOnlyList<string> ChartProperties = [
        "AutoScaling", "BarShape", "CategoryLabelLevel", "ChartColor", "ChartStyle", "ChartType", "DepthPercent",
        "DisplayBlanksAs", "DisplayValueNotAvailableAsBlank", "Elevation", "GapDepth", "HasDataTable", "HasLegend",
        "HasTitle", "HeightPercent", "Name", "Perspective", "PlotBy", "PlotVisibleOnly", "ProtectData",
        "ProtectFormatting", "ProtectSelection", "RightAngleAxes", "Rotation", "SeriesNameLevel", "ShowAllFieldButtons",
        "ShowDataLabelsOverMaximum", "ShowExpandCollapseEntireFieldButtons", "Visible"
    ];

    /// <summary>Conservative fallback allow-list for unrecognized document components.</summary>
    public static readonly IReadOnlyList<string> FallbackDocumentProperties = ["Name"];

    /// <summary>
    /// Classifies a document component by its property-name set (case-insensitive) and returns the
    /// display kind alongside the safe browsable property allow-list.
    /// </summary>
    public static (string Kind, IReadOnlyList<string> Allowed) Classify(IReadOnlySet<string> propertyNames)
    {
        ArgumentNullException.ThrowIfNull(propertyNames);

        var names = propertyNames is HashSet<string> set && Equals(set.Comparer, StringComparer.OrdinalIgnoreCase)
            ? set
            : new HashSet<string>(propertyNames, StringComparer.OrdinalIgnoreCase);

        if (names.Contains("StandardWidth"))
        {
            return ("Worksheet", WorksheetProperties);
        }

        if (names.Contains("Date1904"))
        {
            return ("Workbook", WorkbookProperties);
        }

        if (names.Contains("ChartType") || names.Contains("HasLegend"))
        {
            return ("Chart", ChartProperties);
        }

        return ("Document", FallbackDocumentProperties);
    }
}
