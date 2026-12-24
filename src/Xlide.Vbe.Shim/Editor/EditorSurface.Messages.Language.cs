using System.Text.Json;
using Xlide.Vbe.Shim.Diagnostics;

namespace Xlide.Vbe.Shim.Editor;

/// <summary>
/// Inbound language-intelligence, refactoring, navigation, analysis, and search messages for
/// <see cref="EditorSurface"/>.
/// </summary>
internal sealed partial class EditorSurface : IDisposable
{
    private bool TryHandleLanguageMessage(string messageType, JsonElement root)
    {
        switch (messageType)
        {
            case "completion":
                if (
                    root.TryGetProperty("id", out var completionId)
                    && completionId.TryGetInt32(out var requestId)
                    && root.TryGetProperty("offset", out var caretOffset)
                    && caretOffset.TryGetInt32(out var offset)
                    && offset >= 0
                )
                {
                    var triggerCharacter = root.TryGetProperty("triggerCharacter", out var triggerProp)
                        && triggerProp.ValueKind == JsonValueKind.String
                        ? triggerProp.GetString()
                        : null;
                    CompletionRequested?.Invoke(requestId, offset, triggerCharacter);
                }

                return true;

            case "immediateCompletion":
            case "immediateHover":
            case "immediateSignatureHelp":
                if (
                    root.TryGetProperty("id", out var immediateId)
                    && immediateId.TryGetInt32(out var immediateRequestId)
                    && root.TryGetProperty("text", out var immediateText)
                    && immediateText.GetString() is { } immediateLine
                    && root.TryGetProperty("offset", out var immediateOffsetElement)
                    && immediateOffsetElement.TryGetInt32(out var immediateOffset)
                    && immediateOffset >= 0
                    && immediateOffset <= immediateLine.Length
                )
                {
                    var immediateTrigger = root.TryGetProperty("triggerCharacter", out var immediateTriggerProp)
                        && immediateTriggerProp.ValueKind == JsonValueKind.String
                        ? immediateTriggerProp.GetString()
                        : null;
                    ImmediateQuestionAsked?.Invoke(
                        messageType switch
                        {
                            "immediateCompletion" => "completion",
                            "immediateHover" => "hover",
                            _ => "signatureHelp"
                        },
                        immediateRequestId,
                        immediateLine,
                        immediateOffset,
                        immediateTrigger
                    );
                }

                return true;

            case "hover":
                if (
                    root.TryGetProperty("id", out var hoverId)
                    && hoverId.TryGetInt32(out var hoverRequestId)
                    && root.TryGetProperty("offset", out var hoverOffsetElement)
                    && hoverOffsetElement.TryGetInt32(out var hoverOffset)
                    && hoverOffset >= 0
                )
                {
                    HoverRequested?.Invoke(hoverRequestId, hoverOffset);
                }

                return true;

            case "signatureHelp":
                if (
                    root.TryGetProperty("id", out var signatureId)
                    && signatureId.TryGetInt32(out var signatureRequestId)
                    && root.TryGetProperty("offset", out var signatureOffsetElement)
                    && signatureOffsetElement.TryGetInt32(out var signatureOffset)
                    && signatureOffset >= 0
                )
                {
                    SignatureHelpRequested?.Invoke(signatureRequestId, signatureOffset);
                }

                return true;

            case "smartEnter":
                if (
                    root.TryGetProperty("id", out var smartEnterId)
                    && smartEnterId.TryGetInt32(out var smartEnterRequestId)
                    && root.TryGetProperty("offset", out var smartEnterOffsetElement)
                    && smartEnterOffsetElement.TryGetInt32(out var smartEnterOffset)
                    && smartEnterOffset >= 0
                )
                {
                    SmartEnterRequested?.Invoke(smartEnterRequestId, smartEnterOffset);
                }

                return true;

            case "canonicalCase":
                if (
                    root.TryGetProperty("id", out var caseId)
                    && caseId.TryGetInt32(out var caseRequestId)
                    && root.TryGetProperty("start", out var caseStartElement)
                    && caseStartElement.TryGetInt32(out var caseStart)
                    && root.TryGetProperty("end", out var caseEndElement)
                    && caseEndElement.TryGetInt32(out var caseEnd)
                    && caseStart >= 0
                    && caseEnd >= caseStart
                )
                {
                    var single = root.TryGetProperty("single", out var singleElement)
                        && singleElement.ValueKind == JsonValueKind.True;
                    var completeHeader = root.TryGetProperty("completeHeader", out var headerElement)
                        && headerElement.ValueKind == JsonValueKind.True;

                    // THE TEXT THE OFFSETS NAME, not whatever this shadow holds now. The
                    // offsets are the page's; the engine is handed this shadow, which the
                    // page's own changes rebuild - so a request that overtakes the change
                    // carrying them is answered against the previous text, where the same
                    // offsets sit inside other words. That is how a quick fix's
                    // `Option Explicit` came back as `Option Explicit()` with the procedure
                    // header it was inserted above eaten, on a developer's own module
                    // (xlide_vbide#25 and #27, lessons.md 83). The page is ordered to post
                    // the change first; this refuses the answer if it ever does not.
                    var shadowLength = ActiveDoc?.Text?.Length ?? -1;

                    if (
                        root.TryGetProperty("fullLength", out var caseLengthElement)
                        && caseLengthElement.TryGetInt32(out var caseFullLength)
                        && caseFullLength != shadowLength
                    )
                    {
                        Log.Info(
                            $"canonicalCase: refused, the page holds {caseFullLength} character(s) where this shadow holds {shadowLength}"
                        );
                        ShowCanonicalCase(caseRequestId, []);
                        return true;
                    }

                    CanonicalCaseRequested?.Invoke(caseRequestId, caseStart, caseEnd, single, completeHeader);
                }

                return true;

            case "analysisRules":
                if (root.TryGetProperty("id", out var rulesId) && rulesId.TryGetInt32(out var rulesRequestId))
                {
                    AnalysisRulesRequested?.Invoke(rulesRequestId);
                }

                return true;

            case "suppressFinding":
                if (
                    root.TryGetProperty("module", out var suppressModuleElement)
                    && suppressModuleElement.GetString() is { Length: > 0 } suppressModule
                    && root.TryGetProperty("line", out var suppressLineElement)
                    && suppressLineElement.TryGetInt32(out var suppressLine)
                    && suppressLine >= 1
                    && root.TryGetProperty("code", out var suppressCodeElement)
                    && suppressCodeElement.GetString() is { Length: > 0 } suppressCode
                )
                {
                    var suppressProject = root.TryGetProperty("project", out var suppressProjectElement)
                        ? suppressProjectElement.GetString()
                        : null;
                    SuppressFindingRequested?.Invoke(suppressModule, suppressProject, suppressLine, suppressCode);
                }

                return true;

            case "setRuleSeverity":
                if (
                    root.TryGetProperty("code", out var ruleCodeElement)
                    && ruleCodeElement.GetString() is { Length: > 0 } ruleCode
                    && root.TryGetProperty("severity", out var ruleSeverityElement)
                    && ruleSeverityElement.GetString() is { Length: > 0 } ruleSeverity
                )
                {
                    RuleSeverityChangeRequested?.Invoke(ruleCode, ruleSeverity);
                }

                return true;

            case "codeAction":
                if (
                    root.TryGetProperty("id", out var fixId)
                    && fixId.TryGetInt32(out var fixRequestId)
                    && root.TryGetProperty("start", out var fixStartElement)
                    && fixStartElement.TryGetInt32(out var fixStart)
                    && root.TryGetProperty("end", out var fixEndElement)
                    && fixEndElement.TryGetInt32(out var fixEnd)
                    && fixStart >= 0
                    && fixEnd >= fixStart
                )
                {
                    var fixModule = root.TryGetProperty("module", out var fixModuleElement)
                        && fixModuleElement.ValueKind == JsonValueKind.String
                        ? fixModuleElement.GetString()
                        : null;
                    var fixProject = root.TryGetProperty("project", out var fixProjectElement)
                        && fixProjectElement.ValueKind == JsonValueKind.String
                        ? fixProjectElement.GetString()
                        : null;
                    CodeActionsRequested?.Invoke(fixRequestId, fixStart, fixEnd, fixModule, fixProject);
                }

                return true;

            case "refactorings":
                if (
                    root.TryGetProperty("id", out var refactoringsIdElement)
                    && refactoringsIdElement.TryGetInt32(out var refactoringsRequestId)
                )
                {
                    // Checked here, at the boundary, before anything is relayed. A request the
                    // page built wrong is answered at once with no verdicts, which the page
                    // reads as nothing vouched for, rather than left to time out.
                    if (
                        root.TryGetProperty("candidates", out var refactoringsCandidatesElement)
                        && Xlide.Vbe.Core.Engine.EngineRefactorCandidate.TryReadAll(
                            refactoringsCandidatesElement,
                            out var refactoringsCandidates
                        )
                    )
                    {
                        RefactoringsRequested?.Invoke(refactoringsRequestId, refactoringsCandidates);
                    }

                    else
                    {
                        Log.Warn("refactorings: the page asked with candidates this boundary will not relay");
                        ShowRefactorings(refactoringsRequestId, []);
                    }
                }

                return true;

            case "undoRename":
                if (root.TryGetProperty("id", out var undoId) && undoId.TryGetInt32(out var undoRequestId))
                {
                    RenameUndoRequested?.Invoke(undoRequestId);
                }

                return true;

            case "rename":
                if (
                    root.TryGetProperty("id", out var renameId)
                    && renameId.TryGetInt32(out var renameRequestId)
                    && root.TryGetProperty("offset", out var renameOffsetElement)
                    && renameOffsetElement.TryGetInt32(out var renameOffset)
                    && renameOffset >= 0
                    && root.TryGetProperty("newName", out var newNameElement)
                    && newNameElement.GetString() is { Length: > 0 } renameNewName
                )
                {
                    RenameRequested?.Invoke(renameRequestId, renameOffset, renameNewName);
                }

                return true;

            case "introduceParameter":
                if (
                    root.TryGetProperty("id", out var introduceId)
                    && introduceId.TryGetInt32(out var introduceRequestId)
                    && root.TryGetProperty("offset", out var introduceOffsetElement)
                    && introduceOffsetElement.TryGetInt32(out var introduceOffset)
                    && introduceOffset >= 0
                )
                {
                    IntroduceParameterRequested?.Invoke(introduceRequestId, introduceOffset);
                }

                return true;

            case "moveToModule":
                if (
                    root.TryGetProperty("id", out var moveId)
                    && moveId.TryGetInt32(out var moveRequestId)
                    && root.TryGetProperty("offset", out var moveOffsetElement)
                    && moveOffsetElement.TryGetInt32(out var moveOffset)
                    && moveOffset >= 0
                    && root.TryGetProperty("targetModule", out var moveTargetElement)
                    && moveTargetElement.GetString() is { Length: > 0 } moveTarget
                )
                {
                    MoveToModuleRequested?.Invoke(moveRequestId, moveOffset, moveTarget);
                }

                return true;

            case "inlineVariable":
                if (
                    root.TryGetProperty("id", out var inlineId)
                    && inlineId.TryGetInt32(out var inlineRequestId)
                    && root.TryGetProperty("offset", out var inlineOffsetElement)
                    && inlineOffsetElement.TryGetInt32(out var inlineOffset)
                    && inlineOffset >= 0
                )
                {
                    InlineVariableRequested?.Invoke(inlineRequestId, inlineOffset);
                }

                return true;

            case "extractVariable":
                if (
                    root.TryGetProperty("id", out var variableId)
                    && variableId.TryGetInt32(out var variableRequestId)
                    && root.TryGetProperty("startOffset", out var variableStartElement)
                    && variableStartElement.TryGetInt32(out var variableStart)
                    && root.TryGetProperty("endOffset", out var variableEndElement)
                    && variableEndElement.TryGetInt32(out var variableEnd)
                    && variableStart >= 0
                    && variableEnd > variableStart
                    && root.TryGetProperty("newName", out var variableNameElement)
                    && variableNameElement.GetString() is { Length: > 0 } variableName
                )
                {
                    ExtractVariableRequested?.Invoke(variableRequestId, variableStart, variableEnd, variableName);
                }

                return true;

            case "encapsulateField":
                if (
                    root.TryGetProperty("id", out var encapsulateId)
                    && encapsulateId.TryGetInt32(out var encapsulateRequestId)
                    && root.TryGetProperty("fieldName", out var encapsulateName)
                    && encapsulateName.GetString() is { Length: > 0 } encapsulateField
                )
                {
                    EncapsulateFieldRequested?.Invoke(encapsulateRequestId, encapsulateField);
                }

                return true;

            case "implementInterface":
                if (
                    root.TryGetProperty("id", out var implementId)
                    && implementId.TryGetInt32(out var implementRequestId)
                )
                {
                    var wantedInterface = root.TryGetProperty("interfaceName", out var implementName)
                        ? implementName.GetString()
                        : null;
                    ImplementInterfaceRequested?.Invoke(implementRequestId, wantedInterface);
                }

                return true;

            case "extractMethod":
                if (
                    root.TryGetProperty("id", out var extractId)
                    && extractId.TryGetInt32(out var extractRequestId)
                    && root.TryGetProperty("startLine", out var extractStartElement)
                    && extractStartElement.TryGetInt32(out var extractStart)
                    && root.TryGetProperty("endLine", out var extractEndElement)
                    && extractEndElement.TryGetInt32(out var extractEnd)
                    && extractStart >= 1
                    && extractEnd >= extractStart
                    && root.TryGetProperty("newName", out var extractNameElement)
                    && extractNameElement.GetString() is { Length: > 0 } extractName
                )
                {
                    ExtractMethodRequested?.Invoke(extractRequestId, extractStart, extractEnd, extractName);
                }

                return true;

            case "renameModule":
                if (
                    root.TryGetProperty("id", out var modRenameId)
                    && modRenameId.TryGetInt32(out var modRenameRequestId)
                    && root.TryGetProperty("module", out var modRenameElement)
                    && modRenameElement.GetString() is { Length: > 0 } modRenameModule
                    && root.TryGetProperty("newName", out var modNewNameElement)
                    && modNewNameElement.GetString() is { Length: > 0 } modNewName
                )
                {
                    var modProject = root.TryGetProperty("project", out var modOwner) ? modOwner.GetString() : null;
                    ModuleRenameRequested?.Invoke(modRenameRequestId, modRenameModule, modProject, modNewName);
                }

                return true;

            case "definition":
            case "references":
                if (
                    root.TryGetProperty("id", out var navId)
                    && navId.TryGetInt32(out var navRequestId)
                    && root.TryGetProperty("offset", out var navOffsetElement)
                    && navOffsetElement.TryGetInt32(out var navOffset)
                    && navOffset >= 0
                )
                {
                    // The declaration counts as a use unless the page says otherwise, which
                    // is what the editor's own "find all references" means by the word.
                    var includeDeclaration = !root.TryGetProperty("includeDeclaration", out var declElement)
                        || declElement.ValueKind != JsonValueKind.False;

                    // Named by the page when it knows which module it means: a lens in
                    // the other half of a split. Unnamed, the shown module is the one asked.
                    var navModule = root.TryGetProperty("module", out var navModuleElement)
                        && navModuleElement.ValueKind == JsonValueKind.String
                        ? navModuleElement.GetString()
                        : null;
                    var navProject = root.TryGetProperty("project", out var navProjectElement)
                        && navProjectElement.ValueKind == JsonValueKind.String
                        ? navProjectElement.GetString()
                        : null;

                    NavigationRequested?.Invoke(
                        navRequestId,
                        navOffset,
                        messageType == "references",
                        includeDeclaration,
                        string.IsNullOrEmpty(navModule) ? null : navModule,
                        navProject
                    );
                }

                return true;

            case "referenceCount":
                if (
                    root.TryGetProperty("id", out var countId)
                    && countId.TryGetInt32(out var countRequestId)
                    && root.TryGetProperty("module", out var countModuleElement)
                    && countModuleElement.ValueKind == JsonValueKind.String
                    && countModuleElement.GetString() is { Length: > 0 } countModule
                    && root.TryGetProperty("offset", out var countOffsetElement)
                    && countOffsetElement.TryGetInt32(out var countOffset)
                    && countOffset >= 0
                )
                {
                    var countProject = root.TryGetProperty("project", out var countOwner)
                        && countOwner.ValueKind == JsonValueKind.String
                        ? countOwner.GetString()
                        : null;
                    ReferenceCountRequested?.Invoke(countRequestId, countModule, countProject, countOffset);
                }

                return true;

            case "loopSync":
                if (
                    root.TryGetProperty("id", out var loopId)
                    && loopId.TryGetInt32(out var loopRequestId)
                    && root.TryGetProperty("offset", out var loopOffsetElement)
                    && loopOffsetElement.TryGetInt32(out var loopOffset)
                    && loopOffset >= 0
                )
                {
                    LoopSyncRequested?.Invoke(loopRequestId, loopOffset);
                }

                return true;

            case "outline":
                if (
                    root.TryGetProperty("id", out var outlineId)
                    && outlineId.TryGetInt32(out var outlineRequestId)
                    && root.TryGetProperty("module", out var outlineModuleElement)
                    && outlineModuleElement.GetString() is { Length: > 0 } outlineModule
                )
                {
                    var outlineProject = root.TryGetProperty("project", out var outlineOwner)
                        ? outlineOwner.GetString()
                        : null;
                    OutlineRequested?.Invoke(outlineRequestId, outlineModule, outlineProject);
                }

                return true;

            case "codeObjects":
                if (
                    root.TryGetProperty("id", out var objectsId)
                    && objectsId.TryGetInt32(out var objectsRequestId)
                    && root.TryGetProperty("module", out var objectsModuleElement)
                    && objectsModuleElement.GetString() is { Length: > 0 } objectsModule
                )
                {
                    CodeObjectsRequested?.Invoke(
                        objectsRequestId,
                        objectsModule,
                        root.TryGetProperty("project", out var objectsOwner) ? objectsOwner.GetString() : null,
                        root.TryGetProperty("text", out var objectsText) ? objectsText.GetString() : null
                    );
                }

                return true;

            case "eventHandler":
                if (
                    root.TryGetProperty("module", out var handlerModuleElement)
                    && handlerModuleElement.GetString() is { Length: > 0 } handlerModule
                    && root.TryGetProperty("object", out var handlerObjectElement)
                    && handlerObjectElement.GetString() is { Length: > 0 } handlerObject
                    && root.TryGetProperty("event", out var handlerEventElement)
                    && handlerEventElement.GetString() is { Length: > 0 } handlerEvent
                )
                {
                    EventHandlerRequested?.Invoke(
                        handlerModule,
                        root.TryGetProperty("project", out var handlerOwner) ? handlerOwner.GetString() : null,
                        handlerObject,
                        handlerEvent
                    );
                }

                return true;

            case "semanticTokens":
                if (
                    root.TryGetProperty("id", out var colourId)
                    && colourId.TryGetInt32(out var colourRequestId)
                    && root.TryGetProperty("module", out var colourModuleElement)
                    && colourModuleElement.GetString() is { Length: > 0 } colourModule
                )
                {
                    var colourProject = root.TryGetProperty("project", out var colourOwner)
                        ? colourOwner.GetString()
                        : null;
                    SemanticTokensRequested?.Invoke(colourRequestId, colourModule, colourProject);
                }

                return true;

            case "search":
            case "replaceAll":
                if (
                    root.TryGetProperty("id", out var searchId)
                    && searchId.TryGetInt32(out var searchRequestId)
                    && root.TryGetProperty("query", out var queryElement)
                    && queryElement.GetString() is { Length: > 0 } query
                )
                {
                    var matchCase = root.TryGetProperty("matchCase", out var caseElement)
                        && caseElement.ValueKind is JsonValueKind.True;
                    var wholeWord = root.TryGetProperty("wholeWord", out var wordElement)
                        && wordElement.ValueKind is JsonValueKind.True;
                    var asPattern = root.TryGetProperty("regex", out var patternElement)
                        && patternElement.ValueKind is JsonValueKind.True;
                    var codeOnly = root.TryGetProperty("codeOnly", out var codeOnlyElement)
                        && codeOnlyElement.ValueKind is JsonValueKind.True;
                    var preserveCase = root.TryGetProperty("preserveCase", out var preserveCaseElement)
                        && preserveCaseElement.ValueKind is JsonValueKind.True;
                    var scope = root.TryGetProperty("scope", out var scopeElement)
                        ? scopeElement.GetString() ?? "module"
                        : "module";

                    if (messageType == "search")
                    {
                        SearchRequested?.Invoke(
                            searchRequestId,
                            query,
                            matchCase,
                            wholeWord,
                            asPattern,
                            codeOnly,
                            scope
                        );
                    }

                    else
                    {
                        var replacement = root.TryGetProperty("replacement", out var replacementElement)
                            ? replacementElement.GetString() ?? string.Empty
                            : string.Empty;
                        ReplaceAllRequested?.Invoke(
                            searchRequestId,
                            query,
                            matchCase,
                            wholeWord,
                            asPattern,
                            codeOnly,
                            preserveCase,
                            scope,
                            replacement
                        );
                    }
                }

                return true;

            default:
                return false;
        }
    }
}
