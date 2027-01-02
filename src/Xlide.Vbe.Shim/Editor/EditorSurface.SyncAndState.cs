using System.Text.Json;
using Xlide.Vbe.Core.Editor;
using Xlide.Vbe.Core.Engine;
using Xlide.Vbe.Core.Hosting;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Interop;
using Xlide.Vbe.Shim.WebView;

namespace Xlide.Vbe.Shim.Editor;

/// <summary>
/// The modern editing surface, positioned over a code pane.
///
/// The native pane underneath is never removed. It remains the text of record, the compile target,
/// and what the debugger drives, so everything the host does keeps working. It is simply not what
/// the developer looks at.
///
/// Placement follows the pane rather than being set once. Panes are document children of the
/// editor: they move, resize, and restack whenever the user rearranges anything, and a surface that
/// sampled a rectangle at creation would drift away from the pane within seconds.
/// </summary>
internal sealed partial class EditorSurface : IDisposable
{
    public void PublishFormMarkup(
        string moduleName,
        string? project,
        string? markup,
        string? reason,
        Core.Forms.FormSpec? spec = null
    )
    {
        if (!_loaded)
        {
            FormDesignService.ClearLastWalk();
            return;
        }

        // The DTOs restate the spec rather than serializing Core's records straight: the wire
        // contract lives in EditorMessages beside every other message, and Core stays free of
        // page concerns. The display half - fonts, colours, real client areas - comes from
        // the SAME walk (FormDesignService leaves it beside the spec), so the canvas's
        // parity truths and the document describe one moment of the form.
        FormMarkupBox? form;
        FormMarkupControl[]? controls;

        try
        {
            var rows = FormDesignService.lastWalkRows;
            var buttonFace = FormDesignService.OleColorToCss(FormDesignService.DefaultFormBackColor);
            form = spec is null
                ? null
                : new FormMarkupBox(
                    spec.Caption,
                    spec.Width,
                    spec.Height,
                    FormDesignService.lastWalkFormBack is { } fb ? FormDesignService.OleColorToCss(fb) : null,
                    FormDesignService.lastWalkFormFore is { } ff ? FormDesignService.OleColorToCss(ff) : null,
                    FormDesignService.lastWalkFormInsideWidth,
                    FormDesignService.lastWalkFormInsideHeight,
                    Painted(FormDesignService.lastWalkFormPicture),
                    buttonFace
                );
            controls = spec is null ? null : [.. spec.Controls.Select(control =>
                    {
                        var row = rows?.FirstOrDefault(r => ReferenceEquals(r.Spec, control));
                        return new FormMarkupControl(
                            control.Type,
                            control.Name,
                            control.Caption,
                            control.Left,
                            control.Top,
                            control.Width,
                            control.Height,
                            control.Parent,
                            row?.FontName,
                            row?.FontSize,
                            row?.FontBold,
                            row?.FontItalic,
                            row?.BackColor is { } bc ? FormDesignService.OleColorToCss(bc) : null,
                            row?.ForeColor is { } fc ? FormDesignService.OleColorToCss(fc) : null,
                            row?.InsideWidth,
                            row?.InsideHeight,
                            row?.Tabs is { Count: > 0 } tabs ? [.. tabs] : null,
                            row?.TabIndex,
                            Painted(row?.Picture),
                            row?.TabStop,
                            row?.BackStyle,
                            row?.BorderStyle,
                            row?.BorderColor is { } bdr ? FormDesignService.OleColorToCss(bdr) : null,
                            row?.SpecialEffect,
                            row?.TextAlign,
                            row?.Alignment,
                            row?.Checked,
                            row?.Enabled,
                            row?.WordWrap,
                            row?.Text,
                            row?.PasswordChar,
                            row?.MultiLine,
                            row?.TabStyle,
                            row?.TabOrientation,
                            row?.FontUnderline,
                            row?.FontStrikethrough,
                            row?.Orientation,
                            row?.ShowDropButtonWhen,
                            row?.MultiRow,
                            row?.Accelerator
                        );
                    })];
        }

        finally
        {
            FormDesignService.ClearLastWalk();
        }

        Post(
            JsonSerializer.Serialize(
                new FormMarkupMessage("formMarkup", moduleName, project, markup, reason, form, controls),
                EditorMessageContext.Default.FormMarkupMessage
            )
        );
    }

    /// <summary>The walk's picture as the wire's, which is the same record one layer out: the
    /// DTOs restate the walk rather than serialising it, for the reason above.</summary>
    private static FormMarkupPicture? Painted(FormDesignService.PictureFace? face) =>
        face is null
            ? null
            : new FormMarkupPicture(face.DataUri, face.SizeMode, face.Alignment, face.Tiling, face.Position);

    /// <summary>Asks the designer tab's view to apply its document and call back for the raw
    /// save - the designer's half of the host's Ctrl+S. With <paramref name="run"/> the callback
    /// asks for the form to be launched INSTEAD of the save, which is F5's half: Run never
    /// saves, it only needs the form to hold the document before it stands.</summary>
    public bool RequestDesignerApplySave(string moduleName, string? project, bool run = false)
    {
        if (!_loaded)
        {
            return false;
        }

        Post(
            JsonSerializer.Serialize(
                new DesignerApplySaveMessage("designerApplySave", moduleName, project, run),
                EditorMessageContext.Default.DesignerApplySaveMessage
            )
        );
        return true;
    }

    /// <summary>The squiggles for the markup tab's document as it stands - and the DRAFT the
    /// document describes when it parses, so the canvas can follow the typing.</summary>
    public void PublishFormMarkupLint(
        string moduleName,
        string? project,
        IReadOnlyList<Core.Forms.FormMarkupFinding> findings,
        Core.Forms.FormSpec? draft = null
    )
    {
        if (!_loaded)
        {
            return;
        }

        // Dialect fields only: the draft is TEXT, so no walk rides beside it - no fonts, no
        // client areas, no colours beyond the property lines it speaks. The page carries the
        // display extras over from the last applied projection by name, which keeps the
        // preview steady instead of flickering between dressed and bare.
        //
        // A CONTROL'S OWN SPOKEN COLOURS RIDE TOO, which they did not until 2026-08-17: the form's
        // did and a control's were dropped, so a colour the DOCUMENT spelled could never reach
        // the canvas while the document was dirty - the page had nothing to prefer over the last
        // applied projection, and dressed the draft in the old colour. Typing one showed nothing,
        // and so did the Properties panel once its edits became document edits.
        var draftForm = draft is null
            ? null
            : new FormMarkupBox(
                draft.Caption,
                draft.Width,
                draft.Height,
                DraftColour(draft.Properties, "BackColor"),
                DraftColour(draft.Properties, "ForeColor"),
                ButtonFace: FormDesignService.OleColorToCss(FormDesignService.DefaultFormBackColor)
            );
        var draftControls = draft?.Controls
            .Select(
                control => new FormMarkupControl(
                    control.Type,
                    control.Name,
                    control.Caption,
                    control.Left,
                    control.Top,
                    control.Width,
                    control.Height,
                    control.Parent,
                    FontName: DraftText(control.Properties, "Font.Name"),
                    FontSize: DraftDouble(control.Properties, "Font.Size"),
                    FontBold: DraftBool(control.Properties, "Font.Bold"),
                    FontItalic: DraftBool(control.Properties, "Font.Italic"),
                    BackColor: DraftColour(control.Properties, "BackColor"),
                    ForeColor: DraftColour(control.Properties, "ForeColor"),
                    BackStyle: DraftEnumOrInt(control.Properties, "BackStyle", DraftBackStyleNames),
                    BorderStyle: DraftEnumOrInt(control.Properties, "BorderStyle", DraftBorderStyleNames),
                    BorderColor: DraftColour(control.Properties, "BorderColor"),
                    SpecialEffect: DraftEnumOrInt(control.Properties, "SpecialEffect", DraftSpecialEffectNames),
                    TextAlign: DraftEnumOrInt(control.Properties, "TextAlign", DraftTextAlignNames),
                    Alignment: DraftEnumOrInt(control.Properties, "Alignment", DraftAlignmentNames),
                    Checked: DraftBool(control.Properties, "Value"),
                    Enabled: DraftBool(control.Properties, "Enabled"),
                    WordWrap: DraftBool(control.Properties, "WordWrap"),
                    Text: DraftText(control.Properties, "Text"),
                    PasswordChar: DraftText(control.Properties, "PasswordChar"),
                    MultiLine: DraftBool(control.Properties, "MultiLine"),
                    TabStyle: DraftEnumOrInt(control.Properties, "Style", DraftTabStyleNames),
                    TabOrientation: DraftEnumOrInt(control.Properties, "TabOrientation", DraftTabOrientationNames),
                    FontUnderline: DraftBool(control.Properties, "Font.Underline"),
                    FontStrikethrough: DraftBool(control.Properties, "Font.Strikethrough"),
                    Orientation: DraftEnumOrInt(control.Properties, "Orientation", DraftOrientationNames),
                    ShowDropButtonWhen: DraftEnumOrInt(control.Properties, "ShowDropButtonWhen", DraftShowDropButtonNames),
                    MultiRow: DraftBool(control.Properties, "MultiRow"),
                    Accelerator: DraftText(control.Properties, "Accelerator")
                )
            )
            .ToArray();

        Post(
            JsonSerializer.Serialize(
                new FormMarkupLintMessage(
                    "formMarkupLint",
                    moduleName,
                    project,
                    [
                        .. findings.Select(
                            finding => new FormMarkupLintFinding(
                                finding.Line,
                                finding.Message,
                                finding.Severity == Core.Forms.FormMarkupSeverity.Error ? "error" : "warning"
                            )
                        )
                    ],
                    draftForm,
                    draftControls
                ),
                EditorMessageContext.Default.FormMarkupLintMessage
            )
        );
    }

    /// <summary>The markup language's vocabulary: what the tab's completions and hovers answer
    /// from. Sent once per session - measured from coclasses and type libraries that do not
    /// change while Excel is up - so no keystroke ever waits on a round trip.</summary>
    public void PublishFormMarkupVocabulary(FormMarkupKind[] kinds)
    {
        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new FormMarkupVocabularyMessage("formMarkupVocabulary", kinds),
                EditorMessageContext.Default.FormMarkupVocabularyMessage
            )
        );
    }

    /// <summary>A colour property's value as CSS, when the draft speaks it - for a control's own
    /// property list as readily as for the form's, which is the point of taking the list.</summary>
    private static string? DraftColour(IReadOnlyList<Core.Forms.PropertySpec> properties, string name)
    {
        var line = properties.FirstOrDefault(p => string.Equals(p.Path, name, StringComparison.OrdinalIgnoreCase));
        return line is not null
            && int.TryParse(
                line.Value,
                System.Globalization.NumberStyles.Integer,
                System.Globalization.CultureInfo.InvariantCulture,
                out var ole
            )
            ? FormDesignService.OleColorToCss(ole)
            : null;
    }

    private static readonly Dictionary<string, int> DraftBackStyleNames = new(StringComparer.OrdinalIgnoreCase)
    {
        ["fmBackStyleTransparent"] = 0,
        ["fmBackStyleOpaque"] = 1,
    };

    private static readonly Dictionary<string, int> DraftBorderStyleNames = new(StringComparer.OrdinalIgnoreCase)
    {
        ["fmBorderStyleNone"] = 0,
        ["fmBorderStyleSingle"] = 1,
    };

    private static readonly Dictionary<string, int> DraftSpecialEffectNames = new(StringComparer.OrdinalIgnoreCase)
    {
        ["fmSpecialEffectFlat"] = 0,
        ["fmSpecialEffectRaised"] = 1,
        ["fmSpecialEffectSunken"] = 2,
        ["fmSpecialEffectEtched"] = 3,
        ["fmSpecialEffectBump"] = 6,
    };

    private static readonly Dictionary<string, int> DraftTextAlignNames = new(StringComparer.OrdinalIgnoreCase)
    {
        ["fmTextAlignLeft"] = 1,
        ["fmTextAlignCenter"] = 2,
        ["fmTextAlignRight"] = 3,
    };

    private static readonly Dictionary<string, int> DraftAlignmentNames = new(StringComparer.OrdinalIgnoreCase)
    {
        ["fmAlignmentLeft"] = 0,
        ["fmAlignmentRight"] = 1,
    };

    private static readonly Dictionary<string, int> DraftTabStyleNames = new(StringComparer.OrdinalIgnoreCase)
    {
        ["fmTabStyleTabs"] = 0,
        ["fmTabStyleButtons"] = 1,
        ["fmTabStyleNone"] = 2,
    };

    private static readonly Dictionary<string, int> DraftTabOrientationNames = new(StringComparer.OrdinalIgnoreCase)
    {
        ["fmTabOrientationTop"] = 0,
        ["fmTabOrientationBottom"] = 1,
        ["fmTabOrientationLeft"] = 2,
        ["fmTabOrientationRight"] = 3,
    };

    private static readonly Dictionary<string, int> DraftOrientationNames = new(StringComparer.OrdinalIgnoreCase)
    {
        ["fmOrientationAuto"] = -1,
        ["fmOrientationVertical"] = 0,
        ["fmOrientationHorizontal"] = 1,
    };

    private static readonly Dictionary<string, int> DraftShowDropButtonNames = new(StringComparer.OrdinalIgnoreCase)
    {
        ["fmShowDropButtonWhenNever"] = 0,
        ["fmShowDropButtonWhenFocus"] = 1,
        ["fmShowDropButtonWhenAlways"] = 2,
    };

    private static string? DraftText(IReadOnlyList<Core.Forms.PropertySpec> properties, string name) =>
        properties.FirstOrDefault(p => string.Equals(p.Path, name, StringComparison.OrdinalIgnoreCase))?.Value;

    private static double? DraftDouble(IReadOnlyList<Core.Forms.PropertySpec> properties, string name)
    {
        var raw = DraftText(properties, name);
        return raw is not null
            && double.TryParse(
                raw.Trim(),
                System.Globalization.NumberStyles.Float,
                System.Globalization.CultureInfo.InvariantCulture,
                out var parsed
            )
            ? parsed
            : null;
    }

    private static bool? DraftBool(IReadOnlyList<Core.Forms.PropertySpec> properties, string name)
    {
        var raw = DraftText(properties, name)?.Trim();
        return raw is null
            ? null
            : raw.Equals("true", StringComparison.OrdinalIgnoreCase) || raw is "1" or "-1"
                ? true
                : raw.Equals("false", StringComparison.OrdinalIgnoreCase) || raw == "0"
                    ? false
                    : null;
    }

    private static int? DraftEnumOrInt(
        IReadOnlyList<Core.Forms.PropertySpec> properties,
        string name,
        Dictionary<string, int> enumNames
    )
    {
        var raw = DraftText(properties, name)?.Trim();

        if (raw is null)
        {
            return null;
        }

        if (enumNames.TryGetValue(raw, out var named))
        {
            return named;
        }

        return int.TryParse(
            raw,
            System.Globalization.NumberStyles.Integer,
            System.Globalization.CultureInfo.InvariantCulture,
            out var numeric
        )
            ? numeric
            : null;
    }

    /// <summary>How an apply ended; the fresh formMarkup that follows carries the truth.</summary>
    public void PublishFormMarkupApplied(
        string moduleName,
        string? project,
        bool ok,
        IReadOnlyList<string> added,
        IReadOnlyList<string> removed,
        int set,
        string? refused
    )
    {
        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new FormMarkupAppliedMessage(
                    "formMarkupApplied",
                    moduleName,
                    project,
                    ok,
                    [.. added],
                    [.. removed],
                    set,
                    refused
                ),
                EditorMessageContext.Default.FormMarkupAppliedMessage
            )
        );
    }

    private void PostSyncDocument(OpenDoc doc)
    {
        // Numbered whether or not it is sent, for the same reason an open is.
        doc.Seq++;

        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new SyncDocumentMessage("syncDocument", doc.Module, doc.Project, doc.Text, doc.Seq),
                EditorMessageContext.Default.SyncDocumentMessage
            )
        );
    }

    /// <summary>
    /// Shows the VBE's rewrite of a write on the page, as the native editor shows a line the
    /// moment it is left: `x=1+2` as `x = 1 + 2`, a string closed, `1.0` as `1#`. Only rewrites
    /// that keep every line where it was - one line for one - and only while this side's copy is
    /// still the text that was written; the page then skips any line the caret is on or that has
    /// changed since. A rewrite that adds lines (the VBE completing a Sub header) is left alone:
    /// sending those back duplicated what was being typed.
    /// </summary>
    public void AdoptLines(string moduleName, string? project, string written, string stored)
    {
        if (!_docs.TryGetValue(DocKey(moduleName, project), out var doc))
        {
            return;
        }

        doc.LastWritten = written;
        doc.StoredLines = RewrittenLines(moduleName, written, stored);
        OfferStoredLines(doc);
    }

    /// <summary>
    /// Offers the VBE's rewrite again once the caret has left the line it was on: a write lands
    /// on a pause in typing, usually with the caret still on the line, and the page leaves that
    /// line alone until then.
    /// </summary>
    private void OfferStoredLinesOnLineLeave()
    {
        if (_activeKey is { } key && _docs.TryGetValue(key, out var doc))
        {
            OfferStoredLines(doc);
        }
    }

    private void OfferStoredLines(OpenDoc doc)
    {
        // Remains valid across partial adoptions (when a multi-line paste rewrites several lines
        // while the caret still sits on one of them, #607): as long as every line on the page
        // still matches what was written or what VBE7 stored for that commit, any remaining
        // unadopted line is offered once the caret leaves it.
        if (
            !_loaded
            || doc.StoredLines is not { Length: > 0 } lines
            || doc.Unwritten
            || !IsCleanAgainstLastCommit(doc, doc.Text)
        )
        {
            return;
        }

        if (!HasPendingStoredLineInText(doc.Text, lines))
        {
            doc.StoredLines = null;
            return;
        }

        Log.Info(
            $"surface: {doc.Module}: showing the VBE's rewrite of {lines.Length} line(s): "
                + string.Join(
                    "; ",
                    lines
                        .Take(4)
                        .Select(one => $"{one.Line}: '{one.Expected}' -> '{one.Text}'")
                )
        );
        Post(
            JsonSerializer.Serialize(
                new AdoptLinesMessage("adoptLines", doc.Module, doc.Project, doc.Seq, lines),
                EditorMessageContext.Default.AdoptLinesMessage
            )
        );
    }

    private static bool HasPendingStoredLineInText(string currentText, AdoptedLine[] lines)
    {
        var current = currentText
            .Replace("\r\n", "\n")
            .Split('\n');

        foreach (var one in lines)
        {
            if (
                one.Line >= 1
                && one.Line <= current.Length
                && string.Equals(current[one.Line - 1], one.Expected, StringComparison.Ordinal)
            )
            {
                return true;
            }
        }

        return false;
    }

    private static bool IsCleanAgainstLastCommit(OpenDoc doc, string candidateText)
    {
        if (
            doc.NativeBaseline is not null
                && string.Equals(candidateText, doc.NativeBaseline, StringComparison.Ordinal)
        )
        {
            return true;
        }

        if (doc.LastWritten is not null && string.Equals(candidateText, doc.LastWritten, StringComparison.Ordinal))
        {
            return true;
        }

        if (doc.LastWritten is null || doc.NativeBaseline is null)
        {
            return false;
        }

        var cand = candidateText
            .Replace("\r\n", "\n")
            .Split('\n');
        var writ = doc.LastWritten
            .Replace("\r\n", "\n")
            .Split('\n');
        var nat = doc.NativeBaseline
            .Replace("\r\n", "\n")
            .Split('\n');

        if (cand.Length != writ.Length)
        {
            return false;
        }

        var count = Math.Min(writ.Length, nat.Length);

        if (
            Math.Abs(writ.Length - nat.Length) > 1
            || (writ.Length != nat.Length && (writ.Length > count ? writ[count] : nat[count]).Length > 0)
        )
        {
            return false;
        }

        for (var at = 0; at < cand.Length; at++)
        {
            var c = cand[at];
            var w = writ[at];

            if (string.Equals(c, w, StringComparison.Ordinal))
            {
                continue;
            }

            if (at < nat.Length)
            {
                var n = nat[at];

                if (
                    string.Equals(c, n, StringComparison.Ordinal)
                    || string.Equals(c, AdoptedLineCasing.WithOurCasing(w, n), StringComparison.Ordinal)
                )
                {
                    continue;
                }
            }

            return false;
        }

        return true;
    }

    /// <summary>The lines the VBE rewrote one for one, or none when its rewrite moved lines.</summary>
    private static AdoptedLine[]? RewrittenLines(string moduleName, string written, string stored)
    {
        if (string.Equals(written, stored, StringComparison.Ordinal))
        {
            return null;
        }

        var before = written
            .Replace("\r\n", "\n")
            .Split('\n');
        var after = stored
            .Replace("\r\n", "\n")
            .Split('\n');

        // The VBE keeps an empty line after a final break that the page's text may not have.
        var count = Math.Min(before.Length, after.Length);

        if (
            Math.Abs(before.Length - after.Length) > 1
            || (before.Length != after.Length && (before.Length > count ? before[count] : after[count]).Length > 0)
        )
        {
            Log.Info(
                $"surface: {moduleName}: the VBE's rewrite moved lines ({before.Length} to {after.Length}); not shown"
            );
            return null;
        }

        var lines = new List<AdoptedLine>();

        for (var at = 0; at < count; at++)
        {
            if (string.Equals(before[at], after[at], StringComparison.Ordinal))
            {
                continue;
            }

            if (
                AdoptedLineCasing.WithOurCasing(before[at], after[at]) is { } shown
                && !string.Equals(before[at], shown, StringComparison.Ordinal)
            )
            {
                lines.Add(new AdoptedLine(at + 1, before[at], shown));
            }
        }

        return lines.Count is > 0 and <= 200 ? [.. lines] : null;
    }

    /// <summary>Asks the page for a document's whole text, the shadow having lost track of it.</summary>
    private void RequestPageText(OpenDoc doc, string why)
    {
        Log.Warn($"surface: {doc.Module}: {why}; asking the page for its text");

        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new ResendDocumentMessage("resendDocument", doc.Module, doc.Project),
                EditorMessageContext.Default.ResendDocumentMessage
            )
        );
    }

    /// <summary>
    /// Shows nothing: every pane is closed, and the workspace says so instead of showing the last
    /// module as if it were still open. Unwritten edits are flushed first, not dropped.
    /// </summary>
    public void Clear()
    {
        FlushEdits();
        var hostInBreak = IsHostInBreakMode?.Invoke() == true;

        foreach (var (key, doc) in _docs.ToArray())
        {
            if (doc.DeferredInBreak || (doc.Unwritten && hostInBreak))
            {
                doc.Unwritten = true;
                doc.DeferredInBreak = true;
                doc.ClosedWhileDeferred = true;
                continue;
            }

            _docs.Remove(key);
        }

        _activeKey = null;
        _heldForLineLeave = null;

        // Squiggles held for a page that never arrived describe models that no longer exist.
        _lastMarkers.Clear();

        foreach (var kind in _sentByKind.Keys
            .Where(k => k.StartsWith("setDiagnostics:", StringComparison.Ordinal))
            .ToArray())
        {
            _sentByKind.Remove(kind);
        }

        foreach (var kind in _pendingOrder
            .Where(k => k.StartsWith("setDiagnostics:", StringComparison.Ordinal))
            .ToArray())
        {
            Drop(kind);
        }

        // Posted, never held: the empty document table already IS the cleared state, and the
        // ready handler re-opens from the table alone. A held clear replayed after ready's
        // re-opens would wrongly clear documents shown again since (the order a boot flushes
        // in is not the order a session said things in).
        if (_loaded)
        {
            Post(
                JsonSerializer.Serialize(
                    new ClearDocumentMessage("clearDocuments"),
                    EditorMessageContext.Default.ClearDocumentMessage
                )
            );
        }
    }

    /// <summary>
    /// Drops every document that is no longer in the editor's open list, flushing any unwritten
    /// edits first - a pane closed natively mid-debounce still gets its write. The page prunes
    /// its own models from the same open list, so no message is needed.
    /// </summary>
    public void PruneDocuments(IReadOnlyCollection<(string Module, string? Project)> open)
    {
        ArgumentNullException.ThrowIfNull(open);

        var keep = new HashSet<string>(open.Select(pair => DocKey(pair.Module, pair.Project)), StringComparer.Ordinal);

        // Removed from the table BEFORE any flush callback runs: a flush reaches WriteModule,
        // which republishes, which prunes again - and the re-entrant pass must see a table
        // without the closing documents, not a half-walked one.
        List<OpenDoc>? closing = null;

        var hostInBreak = IsHostInBreakMode?.Invoke() == true;

        foreach (var (key, doc) in _docs.ToArray())
        {
            if (keep.Contains(key))
            {
                doc.ClosedWhileDeferred = false;
                continue;
            }

            if (_activeKey == key)
            {
                _activeKey = null;
            }

            if (_heldForLineLeave is { } heldClosing && heldClosing.DocKey == key)
            {
                _heldForLineLeave = null;
            }

            // Never drop deferred break-mode edits when a tab/pane closes without an explicit
            // DiscardEdits call (for example in an unsaved workbook or newly added module, #607).
            if (doc.DeferredInBreak || (doc.Unwritten && hostInBreak))
            {
                doc.Unwritten = true;
                doc.DeferredInBreak = true;
                doc.ClosedWhileDeferred = true;
                continue;
            }

            _docs.Remove(key);
            var diagKind = DiagnosticsKind(doc.Module, doc.Project);
            _lastMarkers.Remove(diagKind);
            _sentByKind.Remove(diagKind);
            Drop(diagKind);

            if (doc.Unwritten)
            {
                doc.Unwritten = false;
                (closing ??= []).Add(doc);
            }
        }

        foreach (var doc in closing ?? [])
        {
            TextChanged?.Invoke(doc.Module, doc.Project, doc.Text);
        }
    }

    /// <summary>
    /// Drops unwritten surface edits belonging to a workbook being explicitly closed with
    /// <c>saveChanges=0</c>, so post-close pruning does not attempt to flush discarded buffers
    /// into a torn-down project.
    /// </summary>
    public void DiscardProjectEdits(string? project)
    {
        if (string.IsNullOrEmpty(project))
        {
            return;
        }

        foreach (var (key, doc) in _docs)
        {
            if (!string.Equals(doc.Project, project, StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            doc.Unwritten = false;
            doc.DeferredInBreak = false;
            doc.ClosedWhileDeferred = false;

            if (_heldForLineLeave is { } held && held.DocKey == key)
            {
                _heldForLineLeave = null;
            }
        }

        if (!_docs.Values.Any(other => other.Unwritten && !other.DeferredInBreak))
        {
            _overlay?.StopWriteTimer();
        }
    }

    /// <summary>
    /// Adopts the editor's version of a module without disturbing what the developer is doing.
    ///
    /// The editor is the text of record and it rewrites what it is given: it respells keywords and
    /// normalises spacing as it takes a module in. So the moment after an edit is written, the two
    /// disagree, and every later comparison would see a difference that is not the developer's.
    /// Adopting its version closes that immediately, at the one moment the difference is known to
    /// be the editor's doing and not an edit in flight.
    /// </summary>
    public bool Sync(string moduleName, string? project, string text, bool clearUnwritten = false)
    {
        ArgumentNullException.ThrowIfNull(text);

        var key = DocKey(moduleName, project);

        if (!_docs.TryGetValue(key, out var doc))
        {
            return false;
        }

        // A deferred break-mode edit lives only in this model until committed or Reset applies it.
        // An unrelated native refresh must not replace the developer's only copy. An explicit host
        // rewrite (POST module with clearUnwritten: true) deliberately supersedes the buffer, so
        // it clears Unwritten/DeferredInBreak and stops any pending deferred flush that would
        // otherwise overwrite the API write.
        if (clearUnwritten)
        {
            doc.Unwritten = false;
            doc.DeferredInBreak = false;
            doc.ClosedWhileDeferred = false;

            if (_heldForLineLeave is { } heldSync && heldSync.DocKey == key)
            {
                _heldForLineLeave = null;
            }

            if (!_docs.Values.Any(other => other.Unwritten && !other.DeferredInBreak))
            {
                _overlay?.StopWriteTimer();
            }
        }

        else if (doc.DeferredInBreak)
        {
            if (doc.Mirrored)
            {
                LiveTextPushed?.Invoke(doc.Module, doc.Project, doc.Text, null, null);
            }

            return false;
        }

        doc.NativeBaseline = text;
        doc.LastWritten = null;
        doc.StoredLines = null;
        Replace(doc, text);
        PostSyncDocument(doc);
        return true;
    }

    /// <summary>
    /// Tells the developer something briefly.
    ///
    /// For the cases where an action is legitimately declined and silence would read as a fault.
    /// Not held for a page that is not up: a notice about something that happened before the
    /// surface existed is not worth showing when it finally does.
    /// </summary>
    public void Notify(string text)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(text);

        if (!_loaded)
        {
            return;
        }

        Post(JsonSerializer.Serialize(new NoticeMessage("notice", text), EditorMessageContext.Default.NoticeMessage));
    }

    /// <summary>
    /// A notice that stays until it is taken away, for a condition rather than an event. Called
    /// with an empty text to take it away.
    ///
    /// The timed notice above cannot say "this is still happening": it clears after five seconds,
    /// which is either too early or too late for anything whose end it does not know about. The
    /// case that forced this is the engine, which takes about 3.4 seconds to come up from a cold
    /// start while the editor sits on screen looking finished and answering nothing (lesson 64).
    /// </summary>
    public void Hold(string text)
    {
        ArgumentNullException.ThrowIfNull(text);

        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new NoticeMessage("notice", text, Sticky: true),
                EditorMessageContext.Default.NoticeMessage
            )
        );
    }

    /// <summary>
    /// Runs one of the surface's own commands.
    ///
    /// Used for keys the host would otherwise take. A key claimed at the browser's accelerator hook
    /// never reaches the document, so the command the developer wanted has to be asked for
    /// explicitly rather than left to the page's own key handling.
    /// </summary>
    public void RunEditorCommand(string id)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(id);

        if (!_loaded)
        {
            Log.Info($"surface: command {id} dropped, the page is not up");
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new EditorCommandMessage("editorCommand", id),
                EditorMessageContext.Default.EditorCommandMessage
            )
        );
    }

    /// <summary>
    /// Answers a menu request with the items the editor holds right now.
    ///
    /// Never held: a reply only exists because the page asked, so the page is up, and a menu's
    /// contents are true at the moment they are read. Replaying them later would drop a menu down
    /// that nobody has open.
    /// </summary>
    public void ShowMenu(int[] path, SurfaceMenuItem[] items)
    {
        ArgumentNullException.ThrowIfNull(path);
        ArgumentNullException.ThrowIfNull(items);

        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new SetMenuMessage("setMenu", path, items),
                EditorMessageContext.Default.SetMenuMessage
            )
        );
    }

    /// <summary>The chrome state last sent, so a placement pass repeating it costs nothing.</summary>
    private bool? _chromeSent;

    /// <summary>Shows or withdraws the surface's own menu bar.</summary>
    public void SetChrome(bool menuBar)
    {
        // Placement re-derives on every resize tick and almost never changes this; a message
        // per tick is a cross-process hop the page answers by doing nothing.
        if (_chromeSent == menuBar)
        {
            return;
        }

        _chromeSent = menuBar;

        Send(
            "setChrome",
            JsonSerializer.Serialize(
                new SetChromeMessage("setChrome", menuBar),
                EditorMessageContext.Default.SetChromeMessage
            )
        );
    }

    /// <summary>Tells the Immediate panel whether the floating native Immediate window is open (#464).</summary>
    public void SetNativeImmediateOpen(bool open) =>
        Send(
            "setNativeImmediate",
            JsonSerializer.Serialize(
                new SetNativeImmediateMessage("setNativeImmediate", open),
                EditorMessageContext.Default.SetNativeImmediateMessage
            )
        );

    /// <summary>Drives internal XLIDE drag-and-drop after an external OLE drag re-enters the editor window.</summary>
    public void ResumeDocumentDrag(
        string phase,
        string module,
        string? project,
        int? line,
        string? member,
        int? kind,
        bool isProjectMap,
        double clientX,
        double clientY
    ) =>
        Send(
            "resumeDocumentDrag",
            JsonSerializer.Serialize(
                new ResumeDocumentDragMessage(
                    "resumeDocumentDrag",
                    phase,
                    module,
                    project,
                    line,
                    member,
                    kind,
                    isProjectMap,
                    clientX,
                    clientY
                ),
                EditorMessageContext.Default.ResumeDocumentDragMessage
            )
        );

    /// <summary>
    /// Tells the surface where this library is loaded from, so its About dialog can say whether it
    /// is the installed build or one published straight out of the repository.
    /// </summary>
    public void ShowInstallPath(string? path) =>
        Send(
            "setInstallPath",
            JsonSerializer.Serialize(
                new SetInstallPathMessage("setInstallPath", path),
                EditorMessageContext.Default.SetInstallPathMessage
            )
        );

    /// <summary>
    /// Tells the surface where the self-updater stands. `open` asks the page to put its dialog
    /// up: an automatic check that found a newer release, any outcome of a check the developer
    /// asked for by hand, or a step that failed. Progress while the dialog already stands rides
    /// with it false.
    /// </summary>
    public void ShowUpdate(Updates.UpdateStateReply state, bool open)
    {
        ArgumentNullException.ThrowIfNull(state);

        Send(
            "setUpdate",
            JsonSerializer.Serialize(
                new Updates.SetUpdateMessage("setUpdate", open, state),
                EditorMessageContext.Default.SetUpdateMessage
            )
        );
    }

    /// <summary>Tells the surface what this machine's system colours are, for the colour
    /// picker's System half. Sent with the install path, at load, for the same reason: it is a
    /// fact about the machine that the page cannot ask for itself.</summary>
    public void ShowSystemColours() =>
        Send(
            "setSystemColours",
            JsonSerializer.Serialize(
                new SetSystemColoursMessage(
                    "setSystemColours",
                    [.. SystemColours.All.Select(one => new SystemColourEntry(one.Name, one.Value, one.Css))]
                ),
                EditorMessageContext.Default.SetSystemColoursMessage
            )
        );

    /// <summary>Replaces the properties panel's contents with the selected component's properties.</summary>
    public void ShowProperties(string component, string kind, SurfacePropertyEntry[] properties)
    {
        ArgumentNullException.ThrowIfNull(component);
        ArgumentNullException.ThrowIfNull(kind);
        ArgumentNullException.ThrowIfNull(properties);

        Send(
            "setProperties",
            JsonSerializer.Serialize(
                new SetPropertiesMessage("setProperties", component, kind, properties),
                EditorMessageContext.Default.SetPropertiesMessage
            )
        );
    }

    /// <summary>Adds a line to the Immediate panel's output.</summary>
    public void ShowImmediateResult(string text, bool failed)
    {
        ArgumentNullException.ThrowIfNull(text);

        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new ImmediateResultMessage("immediateResult", text, failed),
                EditorMessageContext.Default.ImmediateResultMessage
            )
        );
    }

    /// <summary>True when any open document holds typing that has not reached its module.</summary>
    public bool HasUnwrittenEdits => _docs.Values.Any(doc => doc.Unwritten);

    /// <summary>The active document's text, or null when nothing is shown.</summary>
    public string? Text => ActiveDoc?.Text;

    /// <summary>A document's text as the surface holds it, or null when it is not open.</summary>
    public string? TextOf(string moduleName, string? project) => TextOf(moduleName, project, out _, out _);

    /// <summary>
    /// A document's text as the surface holds it, plus its owning project display name. When
    /// <paramref name="project"/> is null, prefers the active document if it matches
    /// <paramref name="moduleName"/>, otherwise returns the unique open document with that name.
    /// </summary>
    public string? TextOf(string moduleName, string? project, out string? resolvedProject) =>
        TextOf(moduleName, project, out resolvedProject, out _);

    /// <summary>
    /// Overload that also reports <paramref name="ambiguous"/> when <paramref name="project"/>
    /// is null and multiple non-active open documents share <paramref name="moduleName"/>.
    /// </summary>
    public string? TextOf(string moduleName, string? project, out string? resolvedProject, out bool ambiguous)
    {
        ambiguous = false;

        if (project is not null)
        {
            if (_docs.TryGetValue(DocKey(moduleName, project), out var exact))
            {
                resolvedProject = exact.Project;
                return exact.Text;
            }

            resolvedProject = null;
            return null;
        }

        if (ActiveDoc is { } active && string.Equals(active.Module, moduleName, StringComparison.OrdinalIgnoreCase))
        {
            resolvedProject = active.Project;
            return active.Text;
        }

        OpenDoc? match = null;

        foreach (var doc in _docs.Values)
        {
            if (!string.Equals(doc.Module, moduleName, StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            if (match is not null)
            {
                resolvedProject = null;
                ambiguous = true;
                return null;
            }

            match = doc;
        }

        resolvedProject = match?.Project;
        return match?.Text;
    }

    /// <summary>True when this one document holds typing that has not reached its module.</summary>
    public bool HasUnwritten(string moduleName, string? project) =>
        _docs.TryGetValue(DocKey(moduleName, project), out var doc) && doc.Unwritten;

    /// <summary>The last native module baseline seen when this document opened or synced, or null.</summary>
    public string? NativeBaselineOf(string moduleName, string? project) =>
        _docs.TryGetValue(DocKey(moduleName, project), out var doc) ? doc.NativeBaseline : null;

    /// <summary>
    /// Updates the remembered native VBE baseline for an open document after a successful host
    /// write or rollback so subsequent Break Mode diffs and Undo checks compare against what the
    /// native CodeModule actually holds rather than stale tab-open text (#607).
    /// </summary>
    public void NoteNativeBaseline(string moduleName, string? project, string nativeText)
    {
        ArgumentNullException.ThrowIfNull(nativeText);

        if (_docs.TryGetValue(DocKey(moduleName, project), out var doc))
        {
            doc.NativeBaseline = nativeText;
            doc.LastWritten = null;
            doc.StoredLines = null;
        }

        else if (project is not null && _docs.TryGetValue(DocKey(moduleName, null), out var bareDoc))
        {
            bareDoc.NativeBaseline = nativeText;
            bareDoc.LastWritten = null;
            bareDoc.StoredLines = null;
        }
    }

    /// <summary>
    /// Every document this surface holds text for, with enough to tell them apart.
    ///
    /// Which modules have TEXT and which merely have tabs are different lists - text arrives when
    /// a module is activated, a tab exists because its pane does - and two defects came from
    /// nothing ever showing the difference (2026-08-07).
    /// </summary>
    public IReadOnlyList<(string Module, string? Project, int Lines, bool Unwritten, bool Active)> DocumentTable =>
    [
        .. _docs.Select(
            entry => (
                entry.Value.Module,
                entry.Value.Project,
                entry.Value.Text.Length == 0
                    ? 0
                    : entry.Value.Text
                        .AsSpan()
                        .Count('\n')
                        + 1,
                entry.Value.Unwritten,
                entry.Key == _activeKey
            )
        )
    ];

    /// <summary>Every open document, as (module, workbook display name) pairs.</summary>
    public IReadOnlyList<(string Module, string? Project)> OpenDocuments =>
    [
        .. _docs.Values
            .Where(doc => !doc.ClosedWhileDeferred)
            .Select(doc => (doc.Module, doc.Project))
    ];

    private static string DiagnosticsKind(string moduleName, string? project) =>
        $"setDiagnostics:{(project ?? string.Empty).ToLowerInvariant()}/{moduleName.ToLowerInvariant()}";

    /// <summary>Replaces the squiggles shown on one open document's model. Returns true when a message was sent.</summary>
    public bool ShowDiagnostics(string moduleName, string? project, EditorMarker[] markers)
    {
        ArgumentNullException.ThrowIfNull(markers);

        // Keyed per document rather than one held slot: with several models live, the newest
        // set for one module must not evict the newest set for another.
        var docKind = DiagnosticsKind(moduleName, project);

        if (
            _lastMarkers.TryGetValue(docKind, out var had)
            && had
                .AsSpan()
                .SequenceEqual(markers.AsSpan())
        )
        {
            return false;
        }

        _lastMarkers[docKind] = markers;
        SendIfChanged(
            docKind,
            JsonSerializer.Serialize(
                new SetDiagnosticsMessage("setDiagnostics", moduleName, project, markers),
                EditorMessageContext.Default.SetDiagnosticsMessage
            )
        );
        return true;
    }

    /// <summary>
    /// Tells the page that an analysis pass re-seeded at least one project even though every open
    /// document's markers were unchanged, so cross-module CodeLens counts and semantic caches refresh.
    /// </summary>
    public void NotifyAnalysisMoved()
    {
        if (!_loaded)
        {
            return;
        }

        Post("{\"type\":\"analysisMoved\"}");
    }

    /// <summary>
    /// Reports the analysis engine's current lifecycle state ("starting", "ready", "restarting",
    /// or "unavailable") so Problems and References reflect engine availability honestly (#567).
    /// </summary>
    public void ShowAnalysisStatus(string status, string? detail = null) =>
        SendIfChanged(
            "setAnalysisStatus",
            JsonSerializer.Serialize(
                new SetAnalysisStatusMessage("setAnalysisStatus", status, detail),
                EditorMessageContext.Default.SetAnalysisStatusMessage
            )
        );

    /// <summary>
    /// The settings as last sent to the page, which is the closest thing this side has to the
    /// file's contents. A change message that omits a field means "leave that one alone", and
    /// without somewhere to leave it alone TO, the only available answer was the shipped default -
    /// so an omitted field did not fail to change a setting, it reset one.
    /// </summary>
    private ProductSettings _settingsAsSent = new();

    /// <summary>Answers a `referenceMap` request from the page (#494).</summary>
    public void SendReferenceMap(int requestId, ReferenceMapResult? map, string? error = null) =>
        Send(
            "referenceMapResult",
            JsonSerializer.Serialize(
                new ReferenceMapResultMessage("referenceMapResult", requestId, map, error),
                EditorMessageContext.Default.ReferenceMapResultMessage
            )
        );

    /// <summary>Sends the developer's settings, for the page's dialog and typing behaviour.</summary>
    public void ShowSettings(
        ProductSettings settings,
        string detectedLanguage = "en-US",
        bool suppressLanguageWelcome = false
    )
    {
        ArgumentNullException.ThrowIfNull(settings);

        _settingsAsSent = settings;

        Send(
            "setSettings",
            JsonSerializer.Serialize(
                new SetSettingsMessage(
                    "setSettings",
                    settings.BlockLayout,
                    settings.ContinueCommentOnNewline,
                    settings.MirrorCommentSpacing,
                    settings.InsertOptionExplicit,
                    settings.TreeFollowsEditor,
                    settings.FormatIndentSize,
                    settings.SyncEngine,
                    settings.DesignerSnap,
                    settings.DesignerGridSize,
                    settings.ExplorerView,
                    settings.ApplyAttributesOnSave,
                    settings.ExplorerSort,
                    settings.Theme,
                    settings.UpdateCheckOnStart,
                    settings.CodeLens,
                    settings.VimMode,
                    settings.EditorZoom,
                    settings.UiFontSize,
                    settings.ToolPaneFontSize,
                    settings.Minimap,
                    settings.IgnoredProjects?.ToArray() ?? [],
                    settings.OutlineAutoExpand,
                    settings.Language,
                    settings.LanguageWelcomeDismissed,
                    detectedLanguage,
                    suppressLanguageWelcome,
                    settings.EditorFontFamily,
                    SystemFonts.InstalledMonospace(),
                    settings.ToolbarPinnedCommands?.ToArray() ?? [],
                    settings.EditorKeybindings ?? new(StringComparer.Ordinal),
                    settings.IndentGuideStyle,
                    settings.ExplorerHideProblemBadges,
                    settings.ExplorerPinPersonalToBottom,
                    settings.ExplorerPersonalWorkbookMode ?? "pinToBottom",
                    settings.EditorHideTabProblemBadges,
                    settings.ImmediateFreeEditMode,
                    settings.SmartEnterOmitNextVariable,
                    settings.SmartEnterAutoOnErrorGoto0,
                    settings.AutoAlignAsKeywords,
                    settings.DeclareVariablePosition,
                    settings.CustomThemes ?? new(StringComparer.Ordinal),
                    settings.HiddenPaneBadges?.ToArray() ?? [],
                    settings.ExplorerFolderAutoCollapse ?? "keepOpen",
                    settings.ExplorerModuleAutoCollapse ?? "always",
                    settings.CallStackMode ?? "current",
                    settings.CodeStyle,
                    settings.CodeStyleWelcomeDismissed,
                    settings.HighlightOccurrences,
                    settings.WordNavigation ?? "wordStart",
                    settings.HoverPopup ?? "always"
                ),
                EditorMessageContext.Default.SetSettingsMessage
            )
        );
    }

    public void ShowUiState(Dictionary<string, string> values, bool preferShared) =>
        Send(
            "setUiState",
            JsonSerializer.Serialize(
                new SetUiStateMessage("setUiState", values, preferShared),
                EditorMessageContext.Default.SetUiStateMessage
            )
        );

    /// <summary>Replaces the tab strip: every module the editor has open, and which one is shown.
    /// Faces runs parallel to modules when any tab is not a code pane (a form's designer tab).</summary>
    public void ShowModules(
        string[] modules,
        string?[] projects,
        string? active,
        string? activeProject,
        bool[]? dirty = null,
        string?[]? faces = null,
        string? activeFace = null
    )
    {
        ArgumentNullException.ThrowIfNull(modules);
        ArgumentNullException.ThrowIfNull(projects);

        _modulesRevision++;
        Send(
            "setModules",
            JsonSerializer.Serialize(
                new SetModulesMessage(
                    "setModules",
                    modules,
                    projects,
                    active,
                    activeProject,
                    dirty,
                    faces,
                    activeFace,
                    _modulesRevision
                ),
                EditorMessageContext.Default.SetModulesMessage
            )
        );

        if (
            _departedDocPendingStoredLines is { } departedKey
            && !string.Equals(departedKey, _activeKey, StringComparison.Ordinal)
        )
        {
            _departedDocPendingStoredLines = null;

            if (_docs.TryGetValue(departedKey, out var departedDoc))
            {
                OfferStoredLines(departedDoc);
            }
        }

        if (
            activeFace is not null
                && _activeKey is { } backgroundCodeKey
                && _docs.TryGetValue(backgroundCodeKey, out var backgroundCodeDoc)
        )
        {
            OfferStoredLines(backgroundCodeDoc);
        }
    }

    /// <summary>
    /// How many tab lists have been sent. Host thread only, like every send. The page answers a
    /// list with an activation of its own in two cases, and says which list it was answering; an
    /// answer to a list that has since been replaced is not honoured.
    /// </summary>
    private long _modulesRevision;

    /// <summary>Replaces the project explorer's contents.</summary>
    public void ShowProjects(SurfaceProject[] projects)
    {
        ArgumentNullException.ThrowIfNull(projects);

        Send(
            "setProjects",
            JsonSerializer.Serialize(
                new SetProjectsMessage("setProjects", projects, Engine.HostApp.Name),
                EditorMessageContext.Default.SetProjectsMessage
            )
        );
    }

    /// <summary>The Tests pane's whole picture, replacing whatever it held.</summary>
    public void ShowTests(SetTestsMessage message)
    {
        ArgumentNullException.ThrowIfNull(message);

        Send("setTests", JsonSerializer.Serialize(message, EditorMessageContext.Default.SetTestsMessage));
    }

    /// <summary>The Tags pane's whole picture, replacing whatever it held.</summary>
    public void ShowTags(SetTagsMessage message)
    {
        ArgumentNullException.ThrowIfNull(message);

        Send("setTags", JsonSerializer.Serialize(message, EditorMessageContext.Default.SetTagsMessage));
    }

    /// <summary>
    /// Marks the line execution is stopped on, or clears the mark.
    ///
    /// Not held for a page that is still loading: where execution was stopped seconds ago is not
    /// where it is stopped now, and a stale arrow is worse than none.
    /// </summary>
    public void ShowCurrentLine(int? line)
    {
        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new SetCurrentLineMessage("setCurrentLine", line),
                EditorMessageContext.Default.SetCurrentLineMessage
            )
        );
    }

    /// <summary>
    /// Replaces what the Locals panel shows. Stopped false is the idle state; stopped true with
    /// no rows is a break whose variables cannot be read, shown honestly as an empty break.
    /// Not held for a loading page for the same reason as the current line: stale variables are
    /// worse than none.
    /// </summary>
    public void ShowLocals(bool stopped, string? context, SurfaceLocalRow[] rows)
    {
        ArgumentNullException.ThrowIfNull(rows);

        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new SetLocalsMessage("setLocals", stopped, context, rows),
                EditorMessageContext.Default.SetLocalsMessage
            )
        );
    }

    /// <summary>Which debug mode the editor is in; held so a late page still learns it.</summary>
    public void ShowDebugMode(
        string mode,
        string? pendingEdits = null,
        string? blockingModule = null,
        string? blockingReason = null
    ) =>
        Send(
            "setDebugState",
            JsonSerializer.Serialize(
                new SetDebugStateMessage("setDebugState", mode, pendingEdits, blockingModule, blockingReason),
                EditorMessageContext.Default.SetDebugStateMessage
            )
        );

    /// <summary>Replaces the Watch panel's rows along with the paused frame context when stopped (#636).</summary>
    public void ShowWatches(bool stopped, SurfaceWatchRow[] rows, string? context = null)
    {
        ArgumentNullException.ThrowIfNull(rows);

        Send(
            "setWatches",
            JsonSerializer.Serialize(
                new SetWatchesMessage("setWatches", stopped, rows, context),
                EditorMessageContext.Default.SetWatchesMessage
            )
        );
    }

    /// <summary>
    /// Pushes the active Break-Mode Call Stack frames (full native VBE chain when enabled, or
    /// clears back to idle/single-frame mode) (#560).
    /// </summary>
    public void ShowCallStack(bool stopped, SurfaceCallStackFrame[] frames, int activeIndex, bool fullChain)
    {
        ArgumentNullException.ThrowIfNull(frames);

        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new SetCallStackMessage("setCallStack", stopped, frames, activeIndex, fullChain),
                EditorMessageContext.Default.SetCallStackMessage
            )
        );
    }

    /// <summary>
    /// Asks the developer what to do about a module's unsaved changes before its tab closes.
    /// Not held: the request answers a close the page just asked for, so the page is there.
    /// </summary>
    public void ConfirmClose(string module, string? project)
    {
        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new ConfirmCloseMessage("confirmClose", module, project),
                EditorMessageContext.Default.ConfirmCloseMessage
            )
        );
    }

    /// <summary>Offers Reset when a structural edit cannot be applied to the paused frame (#607).</summary>
    public void ConfirmBreakEdit(
        string module,
        string? project,
        string? reason = null,
        string? followUp = null,
        string? closeModule = null,
        string? closeProject = null
    )
    {
        if (!_loaded) return;

        Post(
            JsonSerializer.Serialize(
                new ConfirmBreakEditMessage(
                    "confirmBreakEdit",
                    module,
                    project,
                    reason,
                    followUp,
                    closeModule,
                    closeProject
                ),
                EditorMessageContext.Default.ConfirmBreakEditMessage
            )
        );
    }

    /// <summary>Replaces the breakpoints shown on the module currently displayed.</summary>
    public void ShowBreakpoints(int[] lines, bool clearAll = false)
    {
        ArgumentNullException.ThrowIfNull(lines);

        Send(
            "setBreakpoints",
            JsonSerializer.Serialize(
                new SetBreakpointsMessage("setBreakpoints", lines, Module, Project, clearAll),
                EditorMessageContext.Default.SetBreakpointsMessage
            )
        );
    }

    /// <summary>Raised on every tick of the poll timer, on the host thread.</summary>
    public Action? Polled { get; set; }

    /// <summary>Starts or stops the poll timer, which is how execution state is watched.</summary>
    public void Poll(uint milliseconds)
    {
        if (milliseconds == 0)
        {
            _overlay?.StopPollTimer();
        }

        else
        {
            _overlay?.StartPollTimer(milliseconds);
        }
    }

    /// <summary>Raised when the developer clicks the glyph margin to toggle a breakpoint.</summary>
    public Action<int>? BreakpointToggleRequested { get; set; }

    /// <summary>Replaces the panel's contents, across every module.</summary>
    public void ShowFindings(SurfaceFinding[] findings)
    {
        ArgumentNullException.ThrowIfNull(findings);

        // COMPARED BEFORE IT IS BUILT. Serialising and then finding the page already has it
        // still pays for the serialising, and that is the expensive half here: one malformed
        // End Function in a 7,200-procedure module is 7,199 findings and 1,490 KB of JSON, built
        // on the host thread on every activation and every pass. Switching tabs with that
        // standing cost 415-1044ms a time and stalled Excel's message pump for as long as 424ms
        // - which is what Windows calls not responding (measured 2026-08-21).
        //
        // The records compare by value, so this is a walk of what is already in hand.
        if (
            _lastFindings is { } was
            && was
                .AsSpan()
                .SequenceEqual(findings.AsSpan())
        )
        {
            return;
        }

        _lastFindings = findings;
        SendIfChanged(
            "setFindings",
            JsonSerializer.Serialize(
                new SetFindingsMessage("setFindings", findings),
                EditorMessageContext.Default.SetFindingsMessage
            )
        );
    }

    /// <summary>The findings the page was last given, so an unchanged set is never rebuilt.</summary>
    private SurfaceFinding[]? _lastFindings;

    /// <summary>The squiggles each document was last given, for the same reason.</summary>
    private readonly Dictionary<string, EditorMarker[]> _lastMarkers = new(StringComparer.Ordinal);

    /// <summary>
    /// Scrolls a one-based line into view. Not held: where the developer wanted to be some seconds
    /// before the page existed is not where they want to be now.
    /// </summary>
    public void Reveal(int line)
    {
        if (!_loaded || line < 1)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new RevealLineMessage("revealLine", line),
                EditorMessageContext.Default.RevealLineMessage
            )
        );
    }

    /// <summary>Puts the caret on a line and reveals it. See SetCaretMessage for why both.</summary>
    public void SetCaret(int line, int column)
    {
        if (!_loaded || line < 1)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new SetCaretMessage("setCaret", line, Math.Max(1, column)),
                EditorMessageContext.Default.SetCaretMessage
            )
        );
    }

    /// <summary>
    /// Selects a span in a module, caret at its end, once that module is the one showing: what a
    /// compile error or host-initiated navigation points at. The page activates documents on its
    /// own time, so the landing is named with its module and waits for it rather than hitting
    /// whichever editor is active. If called before the page has finished loading, the last
    /// module-scoped landing is queued and posted immediately on ready (#686).
    /// </summary>
    public void Select(
        string module,
        string? project,
        int line,
        int column,
        int endLine,
        int endColumn,
        bool preserveFocus = false
    )
    {
        if (line < 1 || endLine < line)
        {
            return;
        }

        var message = new SetCaretMessage(
            "setCaret",
            line,
            Math.Max(1, column),
            endLine,
            Math.Max(1, endColumn),
            module,
            project,
            preserveFocus ? true : null
        );

        if (!_loaded)
        {
            _pendingSelectBeforeLoad = message;
            return;
        }

        Post(JsonSerializer.Serialize(message, EditorMessageContext.Default.SetCaretMessage));
    }

    /// <summary>
    /// Writes pending edits back to their native modules now, skipping break-mode deferred
    /// documents so typing, timers, tab switches, and read-only operations never interrupt
    /// debugging (#607).
    /// </summary>
    public void FlushEdits() => FlushEdits(includeDeferredBreak: false);

    /// <summary>
    /// Writes pending edits back to their native modules. When <paramref name="includeDeferredBreak"/>
    /// is true (after leaving Break Mode into Design Mode), also flushes documents deferred while
    /// debugging.
    /// </summary>
    public void FlushEdits(bool includeDeferredBreak)
    {
        _overlay?.StopWriteTimer();
        _heldForLineLeave = null;

        var hostInBreak = !includeDeferredBreak && IsHostInBreakMode?.Invoke() == true;

        // Flags drop before the callbacks run: a flush reaches WriteModule and republishes,
        // and the re-entrant pass must find nothing left to flush.
        List<OpenDoc>? unwritten = null;

        foreach (var doc in _docs.Values)
        {
            if (!doc.Unwritten && !doc.DeferredInBreak)
            {
                continue;
            }

            if (!includeDeferredBreak && (doc.DeferredInBreak || hostInBreak))
            {
                doc.Unwritten = true;
                doc.DeferredInBreak = true;
                continue;
            }

            doc.Unwritten = false;
            doc.DeferredInBreak = false;
            (unwritten ??= []).Add(doc);
        }

        foreach (var doc in unwritten ?? [])
        {
            TextChanged?.Invoke(doc.Module, doc.Project, doc.Text);

            if (doc.ClosedWhileDeferred && !doc.Unwritten && !doc.DeferredInBreak)
            {
                _docs.Remove(DocKey(doc.Module, doc.Project));
            }
        }
    }

    /// <summary>Marks a document's pending edit as deferred during Break Mode so passive flushes
    /// and native refreshes preserve the surface's copy until committed or Reset applies it.</summary>
    public void MarkDeferredBreak(string moduleName, string? project)
    {
        if (_docs.TryGetValue(DocKey(moduleName, project), out var doc))
        {
            doc.Unwritten = true;
            doc.DeferredInBreak = true;
        }
    }

    /// <summary>Clears deferred/unwritten flags for a document after an explicit break-mode commit,
    /// only when its text still matches the committed snapshot (so concurrent keystrokes survive),
    /// preserving the VBE-stored native baseline recorded by <c>WriteModule</c> and immediately
    /// offering any VBE line rewrites (#607).</summary>
    public void ClearCommittedPending(
        string moduleName,
        string? project,
        string committedText,
        string? nativeBaseline = null
    )
    {
        var key = DocKey(moduleName, project);

        if (
            _docs.TryGetValue(key, out var doc)
            && (string.Equals(doc.Text, committedText, StringComparison.Ordinal)
                || IsCleanAgainstLastCommit(doc, doc.Text))
        )
        {
            var wasClosed = doc.ClosedWhileDeferred;

            if (nativeBaseline is not null)
            {
                doc.NativeBaseline = nativeBaseline;
                doc.LastWritten = null;
                doc.StoredLines = null;
            }

            doc.Unwritten = false;
            doc.DeferredInBreak = false;
            doc.ClosedWhileDeferred = false;

            if (wasClosed)
            {
                _docs.Remove(key);
            }

            else
            {
                OfferStoredLines(doc);
            }

            if (_heldForLineLeave is { } held && held.DocKey == key)
            {
                _heldForLineLeave = null;
            }
        }
    }

    public bool HasDeferredBreakEdits => _docs.Values.Any(doc => doc.DeferredInBreak);
    public bool HasPendingEdits => _docs.Values.Any(doc => doc.Unwritten || doc.DeferredInBreak);

    /// <summary>Snapshot of all documents holding unwritten or break-deferred edits.</summary>
    public IReadOnlyList<(string Module, string? Project, string Text)> PendingDocuments() =>
    [
        .. _docs.Values
            .Where(doc => doc.Unwritten || doc.DeferredInBreak)
            .Select(doc => (doc.Module, doc.Project, doc.Text))
    ];

    /// <summary>Snapshot of all documents holding unwritten or break-deferred edits alongside their cached native baselines (#607).</summary>
    public IReadOnlyList<(
        string Module,
        string? Project,
        string Text,
        string? NativeBaseline
    )> PendingDocumentsWithBaselines() =>
    [
        .. _docs.Values
            .Where(doc => doc.Unwritten || doc.DeferredInBreak)
            .Select(doc => (doc.Module, doc.Project, doc.Text, doc.NativeBaseline))
    ];

    /// <summary>
    /// Applies a host-initiated edit (such as inline rule suppression, Replace, or a single-module
    /// Quick Fix) directly into an open or break-held document's deferred Break Mode buffer (#607).
    /// </summary>
    public bool ApplyDeferredHostEdit(string moduleName, string? project, string updatedText)
    {
        ArgumentNullException.ThrowIfNull(updatedText);

        var key = DocKey(moduleName, project);

        if (!_docs.TryGetValue(key, out var doc))
        {
            return false;
        }

        doc.Mirrored = true;
        Replace(doc, updatedText);

        if (!doc.ClosedWhileDeferred)
        {
            PostSyncDocument(doc);
        }

        UpdateDeferredBreakState(doc, updatedText, forceNotify: true);
        return true;
    }

    private void UpdateDeferredBreakState(OpenDoc doc, string updatedText, bool forceNotify = false)
    {
        var wasDeferred = doc.DeferredInBreak;
        var matchesNative = IsCleanAgainstLastCommit(doc, updatedText)
            || (doc.NativeBaseline is not null
                && Core.Editor.BreakModeEditPlan.Plan(doc.NativeBaseline, updatedText).Kind
                    == Core.Editor.BreakModeEditKind.NoChange);

        if (matchesNative)
        {
            doc.Unwritten = false;
            doc.DeferredInBreak = false;

            if (wasDeferred || forceNotify)
            {
                DeferredEditStateChanged?.Invoke();
            }
        }

        else
        {
            doc.Unwritten = true;
            doc.DeferredInBreak = true;

            if (!wasDeferred || forceNotify)
            {
                DeferredEditStateChanged?.Invoke();
            }
        }
    }

    /// <summary>Reads a document's deferred break-mode text if that document currently has pending edits.</summary>
    public bool TryGetPendingDocText(string moduleName, string? project, out string text)
    {
        if (_docs.TryGetValue(DocKey(moduleName, project), out var doc) && (doc.Unwritten || doc.DeferredInBreak))
        {
            text = doc.Text;
            return true;
        }

        text = string.Empty;
        return false;
    }

    /// <summary>
    /// Forgets one document's unwritten edits instead of writing them. For the moment the
    /// developer has chosen to discard: the module is about to be put back to its saved text,
    /// and the debounced write of the abandoned text must not land on top of it. Only this
    /// document forgets - a sibling tab's pending edits are not the developer's answer here.
    /// </summary>
    public void DiscardEdits(string moduleName, string? project)
    {
        var key = DocKey(moduleName, project);

        if (_docs.TryGetValue(key, out var doc))
        {
            var wasClosed = doc.ClosedWhileDeferred;
            doc.Unwritten = false;
            doc.DeferredInBreak = false;
            doc.ClosedWhileDeferred = false;

            if (wasClosed)
            {
                _docs.Remove(key);
            }
        }

        if (_heldForLineLeave is { } heldDiscard && heldDiscard.DocKey == key)
        {
            _heldForLineLeave = null;
        }

        // The write timer stays armed if some other non-deferred document still owes a write.
        if (!_docs.Values.Any(other => other.Unwritten && !other.DeferredInBreak))
        {
            _overlay?.StopWriteTimer();
        }
    }

    /// <summary>
    /// Re-keys the surface's per-document state after a component rename so the immediately
    /// following Sync(newName, ...) hits the open document instead of missing on the old name.
    /// </summary>
    public void AdoptRename(string oldName, string newName, string? project)
    {
        var oldKey = DocKey(oldName, project);
        var newKey = DocKey(newName, project);

        if (string.Equals(oldKey, newKey, StringComparison.OrdinalIgnoreCase))
        {
            if (_docs.TryGetValue(oldKey, out var same))
            {
                same.Module = newName;
                PostOpenDocument(same);
            }

            return;
        }

        if (_heldForLineLeave is { } heldRename && heldRename.DocKey == oldKey)
        {
            _heldForLineLeave = (newKey, heldRename.CaretLine);
        }

        var wasActive = _activeKey == oldKey;

        if (_docs.Remove(oldKey, out var doc))
        {
            doc.Module = newName;
            _docs[newKey] = doc;

            if (wasActive)
            {
                _activeKey = newKey;
            }

            PostOpenDocument(doc);
        }

        else if (wasActive)
        {
            _activeKey = newKey;
        }

        var oldDiag = DiagnosticsKind(oldName, project);
        var newDiag = DiagnosticsKind(newName, project);

        if (_lastMarkers.Remove(oldDiag, out var markers))
        {
            _lastMarkers[newDiag] = markers;
        }

        _sentByKind.Remove(oldDiag);
        Drop(oldDiag);
    }

    /// <summary>
    /// Re-keys open documents, diagnostics caches, and the page's live Monaco models when an
    /// unsaved project (<c>Book1</c>) changes display name under <c>Save As</c> (#658), preserving
    /// Undo/Redo history and open tabs without pruning and reloading models.
    /// </summary>
    public void AdoptProjectRename(string oldProject, string newProject)
    {
        if (
            string.IsNullOrEmpty(oldProject)
            || string.IsNullOrEmpty(newProject)
            || string.Equals(oldProject, newProject, StringComparison.Ordinal)
        )
        {
            return;
        }

        var moving = _docs
            .Where(pair => string.Equals(pair.Value.Project, oldProject, StringComparison.OrdinalIgnoreCase))
            .ToArray();

        foreach (var (oldKey, doc) in moving)
        {
            _docs.Remove(oldKey);
            doc.Project = newProject;
            var newKey = DocKey(doc.Module, newProject);
            _docs[newKey] = doc;

            if (_activeKey == oldKey)
            {
                _activeKey = newKey;
            }

            if (_heldForLineLeave is { } held && held.DocKey == oldKey)
            {
                _heldForLineLeave = (newKey, held.CaretLine);
            }

            var oldDiag = DiagnosticsKind(doc.Module, oldProject);
            var newDiag = DiagnosticsKind(doc.Module, newProject);

            if (_lastMarkers.Remove(oldDiag, out var markers))
            {
                _lastMarkers[newDiag] = markers;
            }

            _sentByKind.Remove(oldDiag);
            Drop(oldDiag);
        }

        Send(
            $"renameProject:{oldProject}->{newProject}",
            JsonSerializer.Serialize(
                new RenameProjectMessage("renameProject", oldProject, newProject),
                EditorMessageContext.Default.RenameProjectMessage
            )
        );
    }

    /// <summary>
    /// What was last sent under each kind, for the messages that are pure STATE - the findings
    /// list and a document's squiggles. The same set twice says nothing to the page and costs
    /// the machine everything: one broken `End Function` in a 7,200-procedure module has the
    /// analyzer report every later procedure as declared inside one, and each pass then pushed
    /// 1,490 KB of identical findings across the bridge for the page to parse and rebuild
    /// 36,005 nodes from, at 182ms of layout a time (measured 2026-08-21).
    /// </summary>
    private readonly Dictionary<string, string> _sentByKind = new(StringComparer.Ordinal);

    /// <summary>
    /// Sends a state message unless the page already has exactly this one. Only for messages
    /// whose meaning is "here is the whole state now" - never for anything that ACTS, where
    /// sending the same thing twice is two of something rather than one.
    /// </summary>
    private void SendIfChanged(string kind, string json)
    {
        if (_sentByKind.TryGetValue(kind, out var was) && was == json)
        {
            return;
        }

        _sentByKind[kind] = json;
        Send(kind, json);
    }

    /// <summary>Sends a message, or holds it until the page is ready for it.</summary>
    private void Send(string kind, string json)
    {
        if (_loaded)
        {
            Post(json);
            return;
        }

        Log.Verbose($"page <- {kind} held for a page that is not ready, {json.Length} chars");

        if (!_pending.ContainsKey(kind))
        {
            _pendingOrder.Add(kind);
        }

        _pending[kind] = json;
    }

    private void Drop(string kind)
    {
        if (_pending.Remove(kind))
        {
            _pendingOrder.Remove(kind);
        }
    }

    private void Flush()
    {
        foreach (var kind in _pendingOrder)
        {
            Post(_pending[kind]);
        }

        _pendingOrder.Clear();
        _pending.Clear();
    }
}
