import * as monaco from "monaco-editor/editor/editor.api.js";

// monaco-editor 0.56 ships contributions as opt-in feature registrations; editor.api.js alone
// is a bare widget. Only the ones this surface actually uses are pulled in, which is what
// keeps the bundle from growing to the full editor.main.js size.
import "monaco-editor/features/bracketMatching/register.js";
import "monaco-editor/features/clipboard/register.js";
// The lightbulb and its menu. A code-action provider without this registered answers into a void,
// the same way a completion provider does without suggest.
import "monaco-editor/features/codeAction/register.js";
// CodeLens: this register module does import the controller, which is the whole feature (read
// 2026-11-27), unlike the four below whose names promise more than they import.
import "monaco-editor/features/codelens/register.js";
import "monaco-editor/features/codicon/register.js";
import "monaco-editor/features/comment/register.js";
import "monaco-editor/features/contextmenu/register.js";
import "monaco-editor/features/cursorUndo/register.js";
import "monaco-editor/features/find/register.js";
import "monaco-editor/features/folding/register.js";
import "monaco-editor/features/format/register.js";
import "monaco-editor/features/gotoError/register.js";
import "monaco-editor/features/gotoLine/register.js";
// Ctrl+click on a symbol. The commands the same feature is named for - F12, Shift+F12, the peek
// windows, and their right-click entries - live in a module its register never imports, so they
// come in by their own path. That is the third feature here whose register module covers less
// than its name does; the pattern is worth expecting rather than rediscovering.
import "monaco-editor/features/gotoSymbol/register.js";
import "monaco-editor/editor/contrib/gotoSymbol/browser/goToCommands.js";
// And the window those commands open. goToCommands asks ReferencesController for the peek, and
// the STANDALONE editor registers that controller in a module of its own that nothing else
// imports - so Find All References ran, resolved, and showed nothing. Fourth feature here whose
// pieces arrive separately.
import "monaco-editor/editor/standalone/browser/referenceSearch/standaloneReferenceSearch.js";
import "monaco-editor/features/hover/register.js";
import "monaco-editor/features/indentation/register.js";
import "monaco-editor/features/lineSelection/register.js";
import "monaco-editor/features/linesOperations/register.js";
import "monaco-editor/features/multicursor/register.js";
import "monaco-editor/features/parameterHints/register.js";
import "monaco-editor/features/quickCommand/register.js";
// The rename input box and its F2 binding.
import "monaco-editor/features/rename/register.js";
// What asks a semantic-tokens provider for tokens and paints the answer. The feature's register
// module imports only the VIEWPORT contribution, which serves registerDocumentRangeSemanticTokens
// providers; the whole-document feature is a separate module it never touches, so registering the
// feature alone leaves a document provider registered and never called. Found the same way the
// suggest controller below was: by watching a running editor ask for nothing.
import "monaco-editor/features/semanticTokens/register.js";
import "monaco-editor/editor/contrib/semanticTokens/browser/documentSemanticTokens.js";
import "monaco-editor/features/smartSelect/register.js";
// Suggest is the completion widget itself; snippet expands the placeholders completions insert.
// A completion provider without these registered answers into a void.
//
// The suggest controller is imported by its own path, deliberately. The feature's register
// module imports ONLY the inline-completions adapter and never the controller, so registering
// the feature grows the bundle and changes nothing on screen; this was found by asking a
// running editor for editor.action.triggerSuggest and being told there is no such action.
import "monaco-editor/features/snippet/register.js";
import "monaco-editor/features/suggest/register.js";
import "monaco-editor/editor/contrib/suggest/browser/suggestController.js";
import "monaco-editor/features/tokenization/register.js";
import "monaco-editor/features/wordHighlighter/register.js";
import "monaco-editor/features/wordOperations/register.js";
import "monaco-editor/features/wordPartOperations/register.js";

// Not a contribution but the registry the right-click menu is built from, and the expression the
// menu asks before drawing an entry. Reached directly because one entry the editor registers
// unconditionally has to be moved rather than merely not registered - see foldPeekIntoTheMenu.
import { MenuId, MenuRegistry } from "monaco-editor/platform/actions/common/actions.js";
import { ContextKeyExpr } from "monaco-editor/platform/contextkey/common/contextkey.js";
import { EditorExtensionsRegistry } from "monaco-editor/editor/browser/editorExtensions.js";

import "./styles.css";
import { EditorBridge, MARKER_OWNER, demoTransport, webView2Transport, type HostCodeAction, type HostCompletionItem, type HostHoverPayload, type HostLocation, type HostRefactorCandidate, type HostRenameAnswer } from "./bridge.js";
import { showContextMenu } from "./contextmenu.js";
import { installDevSurface, reportSemanticMisfits } from "./devsurface.js";
import { tokensFitTheText } from "./semanticfit.js";
import { openReferencesDialog } from "./referencesdialog.js";
import { isQuickOpenOpen, openQuickOpenDialog } from "./quickopen.js";
import { pqQueryGlyphClass } from "./membericons.js";
import { openExtractDialog } from "./extractdialog.js";
import { DocumentStore, NAME_FACE, POWER_QUERY_FACE, docKeyOf, docUriOf, historyShortOf, historyUriOf, isDaxFace, isMdxFace, isDesignFace, isHistoryFace, isItemFace, isLibraryFace, isNameFace, isPowerQueryFace, isPythonFace, isRibbonFace, isScriptFace, namesTheSameProject, type DocumentId } from "./documents.js";
import { registerExcelFormulaLanguage, setFormulaNameSuggestions } from "./names/formulaLanguage.js";
import { NameStore, type NamesListReply, type NamesMutationReply } from "./names/nameStore.js";
import { confirmDeleteName } from "./names/nameDialogs.js";
import { registerPythonLanguage } from "./python/pythonLanguage.js";
import { PythonCells } from "./python/pythonCells.js";
import { registerRibbonLanguage } from "./ribbon/ribbonLanguage.js";
import { RibbonEditor } from "./ribbon/ribbonEditor.js";
import { registerDaxLanguage, setDaxFormatIndent } from "./dax/daxLanguage.js";
import { DaxEditor } from "./dax/daxEditor.js";
import { DAX_BAR_FACE, DaxCodeBar, type CodeBarFace } from "./dax/daxbar.js";
import { registerMdxLanguage, setMdxFormatIndent } from "./mdx/mdxLanguage.js";
import { MdxEditor } from "./mdx/mdxEditor.js";
import { isSetTab, setNameOf } from "./mdx/mdxStore.js";
import { registerScriptLanguage } from "./scripts/scriptLanguage.js";
import { OfficeScripts } from "./scripts/officeScripts.js";
import { CodeLibrary } from "./library/codeLibrary.js";
import type { LibraryKind } from "./library/libraryStore.js";
import { openModal } from "./modal.js";
import type { ExplorerProcedure } from "./explorer.js";
import {
  POWER_QUERY_LANGUAGE_ID,
  applyPowerQueryMarkers,
  getModelMParse,
  registerPowerQueryLanguage,
  setPowerQueryLanguageCallbacks,
} from "./powerquery/mLanguage.js";
import {
  adaptUpstreamPqDiagnostics,
  type UpstreamPqDiagnostic,
  type UpstreamPqGraphCycle,
} from "./powerquery/pqDiagnosticsProvider.js";
import { formatMDocument } from "./powerquery/mFormat.js";
import { computeWorkbookLineage, findQueryReferences, rewriteQueryReferences } from "./powerquery/mLineage.js";
import {
  findInnermostScopeAtOffset,
  resolveBindingInScope,
  type MOutlineItem,
} from "./powerquery/mParser.js";
import { unquoteMIdentifier } from "./powerquery/mCatalog.js";
import { PqCodeBar } from "./powerquery/pqbar.js";
import { confirmDeletePowerQuery, createPowerQueryModal, type PowerQueryLoadPayload } from "./powerquery/pqmodal.js";
import { pqAnalyze, pqCatalog, pqFormat, pqLineage, pqOutline, pqReferences, pqRewriteReferences } from "./powerquery/pqApi.js";
import type { PreviewRequestOptions } from "./powerquery/pqpreview.js";
import {
  PowerQueryStore,
  loadTargetBadge,
  type PowerQueryListReply,
  type PowerQueryMutationReply,
  type PowerQueryPreviewReply,
} from "./powerquery/pqStore.js";
import { DesignerView } from "./designerview.js";
import { SearchWidget } from "./searchwidget.js";
import { registerFormatting } from "./format.js";
import { currentSettings, editorFontPixels, onSettingsApplied, type EditorSettings } from "./settings.js";
import { Lenses } from "./lenses.js";
import { openPanesMenu, openSettingsDialog } from "./settingsdialog.js";
import { openAnalysisRulesDialog } from "./analysisrulesdialog.js";
import { registerSnippetCompletion } from "./snippetcompletion.js";
import { openSnippetsDialog } from "./snippetsdialog.js";

/**
 * The rule codes the analyzer permits turning off machine-wide, once the catalog has answered;
 * null is "not known yet", never "none". Shared between the lightbulb, the editor context menu's
 * precondition, and the problems pane's menu, so all three offer the same truth.
 */
let turnOffableCodes: Set<string> | null = null;

/** Re-evaluators for the per-editor context keys, run when the catalog lands. */
const refreshRuleKeys: Array<() => void> = [];

/** The directive rule's own findings take no suppression comment - suppressing the suppression
 * machinery with itself is a loop nobody means. Upstream's quick fix excludes it the same way. */
const SUPPRESSION_DIRECTIVE_CODE = "analysis-suppression-directive";
import { ChangesPane } from "./changespane.js";
import { ScmPane } from "./scmpane.js";
import { Blame } from "./blame.js";
import { openSyncDialog } from "./syncdialog.js";
import { openAgentDialog } from "./agentdialog.js";
import { openHelpDialog } from "./helpdialog.js";
import { openSponsorDialog } from "./sponsordialog.js";
import { installUpdateHandlers, openUpdateDialog, pressUpdateButton } from "./updatedialog.js";
import { Bookmarks } from "./bookmarks.js";
import { BookmarksPane } from "./bookmarkspane.js";
import { TagsPane } from "./tagspane.js";
import { bootObjectBrowserPage } from "./objectbrowser.js";
import { Shell } from "./shell.js";
import { registerTestDirectiveCompletion } from "./testdirectives.js";
import { TestsPane } from "./testspane.js";
import { defineThemes, preferredTheme, watchPreferredTheme } from "./theme.js";
import { installTypingAutomation, type TypingAutomationHandle } from "./typing.js";
import { VimModeController } from "./vimmode.js";
import { installOverflowTips } from "./overflowtips.js";
import { addZoomActions, installEditorZoom } from "./editorzoom.js";
import { Workspace } from "./workspace.js";
import { VBA_LANGUAGE_ID, registerVba } from "./vba.js";
import { isImmediateModel } from "./immediateentry.js";
import { CodeBar } from "./codebar.js";
import { hasOpenModal } from "./modal.js";

// Stamped by the build; reported to the host so the log names the running bundle.
declare const __XLIDE_BUILD__: string;

// Read out of Directory.Build.props at build time, so the surface and the add-in cannot disagree
// about which release this is.
declare const __XLIDE_VERSION__: string;

// The worker is a sibling of index.html in dist, addressed relative to the document base so a
// virtual host mapping, a static server and a subdirectory deployment all resolve the same.
globalThis.MonacoEnvironment = {
  getWorker: () => new Worker(new URL("./editor.worker.js", document.baseURI), { type: "module" }),
};

// Taken at the top of the module body, which esbuild places after every import has been evaluated.
// So this is the cost of fetching, parsing and running the whole bundle, and it is the number that
// decides whether the surface is worth putting over a pane at all.
const scriptMs = performance.now();

/**
 * The semantic-token legend, which is the extension's own. An index into these lists is what
 * crosses to the editor, so the order is a contract with the theme rather than a preference:
 * theme.ts colours a token by matching its type and modifiers against its rule scopes.
 */
// `function` is appended rather than sorted in: an index into this list is the wire format,
// so appending is what keeps every already-painted token meaning what it meant.
// `enumMember` (2026-08-19): a resolved host constant - xlLandscape, wdOrientPortrait,
// acNormal - painted the tint the companion renders them in (xlide_vscode#35).
const SEMANTIC_TOKEN_TYPES = ["class", "enum", "struct", "type", "variable", "function", "enumMember"];

/** `defaultLibrary` marks a host-injected global - Application, ThisWorkbook, ActiveSheet. */
const SEMANTIC_TOKEN_MODIFIERS = ["defaultLibrary"];

/**
 * Where each URI the editor was handed came from, so the opener below can name a module to the
 * host the way the host spelled it. A URI has to lowercase the project to be a stable identity;
 * the host wants its own spelling back. Bounded by the project: one entry per module ever
 * offered as a target.
 */
const offeredTargets = new Map<string, HostLocation>();

/**
 * The host's answers as the editor wants them.
 *
 * A module with no tab open has no model, and its URI is built rather than the location dropped.
 * Dropping it is how the definition provider came to navigate from inside itself: with nothing
 * left to return there was no way to reach the module but to go there - and a provider that moves
 * the caret cancels the very request that asked for it, because the editor watches the position
 * while a provider runs. That is why Peek Definition jumped instead of peeking. The provider
 * answers the question; the opener is what acts on the answer.
 */
function toEditorLocations(
  bridge: EditorBridge,
  locations: readonly HostLocation[],
): monaco.languages.Location[] {
  return locations.map((location) => {
    // An open module's own model URI, not a rebuilt one: both come from the same parts, but the
    // model already exists and its spelling is the one the editor knows it by.
    const uri = bridge.modelForLocation(location)?.uri
      ?? docUriOf(location.module, location.project ?? null);
    if (offeredTargets.size >= 512 && !offeredTargets.has(uri.toString())) {
      const oldest = offeredTargets.keys().next().value;
      if (oldest !== undefined) offeredTargets.delete(oldest);
    }
    offeredTargets.set(uri.toString(), location);

    return {
      uri,
      range: new monaco.Range(
        location.line,
        location.column,
        location.line,
        location.column + location.length),
    };
  });
}

/**
 * What to tell the developer a rename did. The count of modules matters more than the count of
 * uses: a rename that reached four modules is a rename that reached modules they cannot see, and
 * that is the fact worth putting on screen.
 */
function renameSummary(answer: HostRenameAnswer, newName: string): string {
  const uses = `${answer.replaced} use${answer.replaced === 1 ? "" : "s"}`;
  const modules = answer.modules.length === 1
    ? answer.modules[0]
    : `${answer.modules.length} modules: ${answer.modules.join(", ")}`;
  return `Renamed to ${newName}: ${uses} in ${modules}.`;
}

/**
 * The lines an extraction would take, or null when the selection is not one it can work on.
 *
 * WHOLE LINES, whatever was dragged. A selection that starts mid-statement is a selection of a
 * statement as far as a developer is concerned, and rounding it here - once - is what keeps the
 * surface, the api and the engine from each rounding it differently. A trailing line the caret
 * merely landed on, column 1 with nothing selected on it, is not part of the selection.
 */
function extractRange(
  selection: monaco.IRange | null,
): { startLine: number; endLine: number } | null {
  if (!selection) {
    return null;
  }

  const empty = selection.startLineNumber === selection.endLineNumber
    && selection.startColumn === selection.endColumn;
  if (empty) {
    return null;
  }

  const startLine = selection.startLineNumber;
  const endLine = selection.endLineNumber > startLine && selection.endColumn === 1
    ? selection.endLineNumber - 1
    : selection.endLineNumber;

  return { startLine, endLine };
}

/**
 * The interface named by an `Implements` line, or null when the line is not one.
 *
 * Read off the text rather than asked of the host, because the answer decides whether a menu entry
 * is even offered and that decision happens on every caret move. The engine is asked the real
 * question - what the class still owes - only once the entry is chosen.
 */
function implementsOn(model: monaco.editor.ITextModel | null, line: number): string | null {
  if (!model || line < 1 || line > model.getLineCount()) {
    return null;
  }

  // The qualified `Project.IStore` form is legal and the engine takes either, so both are matched
  // and the bare name is what the menu says.
  const named = /^\s*Implements\s+([\p{L}_][\p{L}\p{M}\p{N}_]*(?:\.[\p{L}_][\p{L}\p{M}\p{N}_]*)?)/iu
    .exec(model.getLineContent(line));
  if (!named) {
    return null;
  }

  const whole = named[1] as string;
  const dot = whole.lastIndexOf(".");
  return dot < 0 ? whole : whole.slice(dot + 1);
}

/**
 * The module variable declared on a line, or null when the line declares none.
 *
 * Read off the text, like the Implements scan above and for the same reason: it decides whether a
 * menu entry appears, which is asked on every caret move. The engine settles whether the variable
 * can actually be encapsulated - Const, WithEvents, an array, a shared declaration - once the
 * entry is chosen, and says so in words.
 */
function fieldOn(model: monaco.editor.ITextModel | null, line: number): string | null {
  if (!model || line < 1 || line > model.getLineCount()) {
    return null;
  }

  // NOT `Dim`, which at module level means Private - a thing Encapsulate Field refuses anyway -
  // and inside a procedure means a LOCAL, where the entry was appearing on every `Dim` a
  // developer had their caret in, and taking the place of the Inline entry that belongs there.
  const declared = /^\s*(?:Public|Friend|Global)\s+(?:WithEvents\s+)?([\p{L}_][\p{L}\p{M}\p{N}_]*)/iu
    .exec(model.getLineContent(line));
  if (!declared) {
    return null;
  }

  // `Public Sub Travel()` is a procedure, not a variable called `Sub`, and the entry was appearing
  // on every one of them offering to encapsulate the keyword.
  const name = declared[1] as string;
  return /^(?:Sub|Function|Property|Type|Enum|Const|Declare|Event)$/i.test(name) ? null : name;
}

/**
 * The procedure a line declares, when the line is a procedure's header: where the lightbulb asks
 * about moving it, the way a declaration line asks about its variable and an `Implements` line
 * about its members. A `Declare` is not a procedure of this module's own and does not match.
 */
function procedureOn(model: monaco.editor.ITextModel | null, line: number): string | null {
  if (!model || line < 1 || line > model.getLineCount()) {
    return null;
  }

  const declared = /^\s*(?:(?:Public|Private|Friend)\s+)?(?:Static\s+)?(?:Sub|Function|Property\s+(?:Get|Let|Set))\s+([\p{L}_][\p{L}\p{M}\p{N}_]*)/iu
    .exec(model.getLineContent(line));
  return declared ? (declared[1] as string) : null;
}

/** Encapsulate Field, from the lightbulb or the menu. Nothing to name: the property takes the
 * variable's own name, which is what keeps every use of it working. */
function beginEncapsulateField(bridge: EditorBridge, fieldName: string): void {
  void bridge.requestEncapsulateField(fieldName).then((answer) => {
    if (answer.refused) {
      bridge.shell?.notify(answer.refused);
      return;
    }

    bridge.shell?.notify(
      `${answer.field} is now a property over ${answer.backingField}: ${answer.accessors.join(" and ")}`);
  });
}

/**
 * Implement Interface, from wherever it was asked for. Nothing is asked of the developer: the
 * members, their names and their signatures all belong to the interface.
 */
function beginImplementInterface(bridge: EditorBridge, interfaceName?: string): void {
  void bridge.requestImplementInterface(interfaceName).then((answer) => {
    if (answer.refused) {
      bridge.shell?.notify(answer.refused);
      return;
    }

    const members = `${answer.added.length} member${answer.added.length === 1 ? "" : "s"}`;
    bridge.shell?.notify(`Implemented ${members} of ${answer.interfaces.join(", ")}: ${answer.added.join(", ")}`);
  });
}

/**
 * Move to Module, from the menu. The module to move INTO is the one thing the developer has to
 * say, so it comes through the same dialog the other two use, with its own words.
 */
function beginMoveToModule(bridge: EditorBridge, offset: number): void {
  openExtractDialog(
    "",
    async (name) => {
      const answer = await bridge.requestMoveToModule(offset, name);
      if (!answer.refused) {
        const also = answer.requalified > 0
          ? `, and ${answer.requalified} qualified call${answer.requalified === 1 ? "" : "s"} repointed`
          : "";
        bridge.shell?.notify(`Moved ${answer.moved} from ${answer.from} to ${answer.to}${also}`);
      }

      return { signature: answer.to, refused: answer.refused };
    },
    "Move to module",
    "Module to move it into");
}

/**
 * Introduce Parameter, from the lightbulb or the menu. Nothing to name: the parameter takes the
 * local's own name, and the value the callers pass is what the local was assigned.
 */
function beginIntroduceParameter(bridge: EditorBridge, offset: number): void {
  void bridge.requestIntroduceParameter(offset).then((answer) => {
    if (answer.refused) {
      bridge.shell?.notify(answer.refused);
      return;
    }

    const sites = `${answer.callSites} call site${answer.callSites === 1 ? "" : "s"}`;
    bridge.shell?.notify(
      `${answer.parameter} is now a parameter of ${answer.procedure}; ${sites} pass ${answer.value}`);
  });
}

/** Inline Variable, from the lightbulb or the menu. Nothing to name: the value is in the code. */
function beginInlineVariable(bridge: EditorBridge, offset: number): void {
  void bridge.requestInlineVariable(offset).then((answer) => {
    if (answer.refused) {
      bridge.shell?.notify(answer.refused);
      return;
    }

    const uses = `${answer.replaced} use${answer.replaced === 1 ? "" : "s"}`;
    bridge.shell?.notify(`${answer.variable} is now ${answer.value}, in ${uses}`);
  });
}

/**
 * Extract Variable, from the lightbulb or the menu. The name is asked for in the same dialog
 * Extract Method uses - one field, and it stays up carrying a refusal.
 */
function beginExtractVariable(bridge: EditorBridge, startOffset: number, endOffset: number): void {
  openExtractDialog(
    suggestedVariableName(bridge.hostActiveModel()),
    async (name) => {
      const answer = await bridge.requestExtractVariable(startOffset, endOffset, name);
      if (!answer.refused) {
        bridge.shell?.notify(
          `${answer.variable} As ${answer.declaredType} = ${answer.expression}`);
      }

      return { signature: answer.declaredType, refused: answer.refused };
    },
    "Extract variable",
    "New variable name");
}

/** `valueN`, counting up so a second extraction does not open on the name the first took. */
function suggestedVariableName(model: monaco.editor.ITextModel | null): string {
  const text = model?.getValue() ?? "";
  let number = 1;
  while (new RegExp(`\\bvalue${number}\\b`, "i").test(text)) {
    number += 1;
  }

  return `value${number}`;
}

/**
 * Extract Method, from wherever it was asked for: the lightbulb, the right-click menu, or the
 * api. One function, so the three cannot come to mean three different things.
 *
 * The name is asked for here and the work is the host's. Nothing is edited on this side even
 * when the module has a tab open, because the module is the host's copy and the surface's job
 * is to show what it says afterwards - which the ordinary document sync does.
 */
function beginExtractMethod(bridge: EditorBridge, startLine: number, endLine: number): void {
  openExtractDialog(
    suggestedName(bridge.hostActiveModel()),
    async (name) => {
      const answer = await bridge.requestExtractMethod(startLine, endLine, name);
      if (!answer.refused) {
        bridge.shell?.notify(
          `Extracted ${answer.procedure} from ${answer.from}: ${answer.signature}`);
      }

      return { signature: answer.signature, refused: answer.refused };
    });
}

/**
 * A name to start from, which is deliberately not clever: the caller retypes it nearly every
 * time, and a suggestion that looks like it was thought about is one a developer reads before
 * replacing. `ExtractedN` counts up so a second extraction in the same module does not open on
 * a name the first one took.
 */
function suggestedName(model: monaco.editor.ITextModel | null): string {
  const text = model?.getValue() ?? "";
  let number = 1;
  while (new RegExp(`\\bExtracted${number}\\b`, "i").test(text)) {
    number += 1;
  }

  return `Extracted${number}`;
}

/**
 * Every use of the symbol at the caret, in xlide's own list. One function, so the key and the
 * right-click entry cannot show two different things.
 */
async function referencesAt(
  bridge: EditorBridge,
  model: monaco.editor.ITextModel,
  position: monaco.Position,
  named?: DocumentId | null,
): Promise<{ word: string; found: HostLocation[] } | null> {
  // The same refusal every language provider opens with: this answers for the module the host
  // believes is active and for no other, because that is what the menu entry does.
  //
  // UNLESS THE ASKER NAMES THE MODULE, which a lens does. A lens is clicked in whichever half of
  // a split it is drawn in, and the click is also what makes that half the active one - two
  // messages, and the host need not have read the first when the second arrives. Named, the
  // question is about that module whichever the host is showing.
  if (!named && model !== bridge.hostActiveModel()) {
    return null;
  }

  return {
    word: model.getWordAtPosition(position)?.word ?? "",
    found: await bridge.requestNavigation(model.getOffsetAt(position), true, true, named),
  };
}

async function showReferences(
  bridge: EditorBridge,
  editor: monaco.editor.ICodeEditor,
): Promise<void> {
  const model = editor.getModel();
  const position = editor.getPosition();
  if (!model || !position) {
    return;
  }

  await showReferencesAt(bridge, model, position);
}

/**
 * Opens the references dialog for one position, which is the FEATURE - the dialog renders a
 * module with no tab open, which monaco's own peek cannot. The menu entry (Shift+F12) and the
 * `references` act's open form both come here, through the same referencesAt lookup, so the two
 * cannot list a different set. Answers whether a dialog was opened.
 */
async function showReferencesAt(
  bridge: EditorBridge,
  model: monaco.editor.ITextModel,
  position: monaco.Position,
  named?: DocumentId | null,
): Promise<boolean> {
  const answer = await referencesAt(bridge, model, position, named);
  if (!answer) {
    return false;
  }

  openReferencesDialog(answer.word || "this symbol", answer.found, {
    navigate: (module, line, column, project) =>
      bridge.navigate(module, line, column, false, project ?? undefined),
  });

  return true;
}

/** A range of nothing, which is what a refused rename has to carry alongside its reason. */
function emptyRangeAt(position: monaco.Position): monaco.Range {
  return new monaco.Range(position.lineNumber, position.column, position.lineNumber, position.column);
}

function modifierBits(modifiers: readonly string[] | null | undefined): number {
  let bits = 0;
  for (const modifier of modifiers ?? []) {
    const at = SEMANTIC_TOKEN_MODIFIERS.indexOf(modifier);
    if (at >= 0) {
      bits |= 1 << at;
    }
  }
  return bits;
}

function boot(): void {
  const editorArea = document.getElementById("editor-area");
  const emptyView = document.getElementById("empty-view");
  if (!editorArea || !emptyView) {
    throw new Error("missing #editor-area or #empty-view");
  }

  // The wordmark's version, filled in here rather than baked into the skeleton, so the number
  // lives in exactly one place in the bundle.
  const brandVersion = document.getElementById("brand-version");
  if (brandVersion) {
    brandVersion.textContent = __XLIDE_VERSION__;
  }

  // A page exception is invisible without a DevTools client attached, which is exactly the
  // situation during a live test: the surface misbehaves, the shim log says nothing, and the
  // developer is left describing symptoms. Both failure channels are forwarded to the host,
  // where they land in the log beside everything else that happened at that moment. Errors
  // only - never ordinary console noise, which would drown the log it is trying to help.
  //
  // BOUNDED, because this ships to users. The host log collapses consecutive IDENTICAL lines
  // but not ones that vary, and every forwarded error is also a message across the bridge
  // handled on the host's user interface thread - so a fault thrown once per animation frame
  // with a changing value in its text would flood the log and push the editor around while
  // doing it. The first errors are the ones that explain a session anyway: the first failure
  // usually causes the rest.
  const errorBudget = 20;
  let errorsForwarded = 0;
  let lastReported = "";

  const reportToHost = (what: string, detail: string) => {
    const line = `page error: ${what}: ${detail}`;

    // A repeat costs nothing and buys nothing; it must not spend the budget either.
    if (line === lastReported || errorsForwarded > errorBudget) {
      return;
    }

    lastReported = line;
    errorsForwarded += 1;

    try {
      bridge?.trace(errorsForwarded > errorBudget
        ? `page error: too many page errors this session; the rest are in DevTools only`
        : line);
    } catch {
      // The bridge may not exist yet; a page that fails before it is built is a page that
      // never reached ready, which the loader already reports.
    }
  };

  window.addEventListener("error", (event) => {
    const where = event.filename ? ` (${event.filename}:${event.lineno}:${event.colno})` : "";
    reportToHost("uncaught", `${event.message}${where}\n${event.error?.stack ?? ""}`.trim());
  });

  window.addEventListener("unhandledrejection", (event) => {
    const reason = event.reason;
    reportToHost("unhandled rejection",
      reason instanceof Error ? `${reason.message}\n${reason.stack ?? ""}`.trim() : String(reason));
  });

  registerVba();
  registerPowerQueryLanguage();
  registerExcelFormulaLanguage();
  registerPythonLanguage();
  registerRibbonLanguage();
  registerDaxLanguage();
  setDaxFormatIndent(() => Math.max(1, currentSettings().formatIndentSize));
  registerMdxLanguage();
  setMdxFormatIndent(() => Math.max(1, currentSettings().formatIndentSize));
  registerScriptLanguage();
  withdrawBlockCommentActions();
  defineThemes();

  // The formatter reads the developer's choices at each run, so a change in the settings
  // dialog is the very next Format Module's behaviour.
  registerFormatting(() => {
    const settings = currentSettings();
    return {
      indentSize: settings.formatIndentSize,
      /*
       * ALWAYS ON, and no longer a setting.
       *
       * Two paths canonicalise keywords before the formatter is ever asked and neither consults a
       * setting: the HOST respells them as it takes a module, and the page runs its own recase per
       * touched line. Typing `public sub go()` with the switch OFF still produced `Public Sub go()`
       * (2026-08-09). So the switch promised something it could not deliver, on a row in a dialog
       * that was already too tall.
       *
       * The respell stays because it still covers a real window: paste, then Format Module inside
       * the 200ms before the recase timer fires.
       */
      canonicalKeywords: true,
    };
  });

  // What every group's editor is created with. The companion editor's minimap, its settings
  // included: blocks rather than characters, the slider always visible (the developer's
  // request: it is the indicator, not a control to be discovered). The find widget floats
  // over the text instead of reserving a band above it (2026-08-04).
  const editorOptions: monaco.editor.IStandaloneEditorConstructionOptions = {
    value: "",
    language: VBA_LANGUAGE_ID,
    theme: preferredTheme(),
    automaticLayout: true,
    glyphMargin: true,
    lineNumbersMinChars: 4,
    // On unless the developer hid it (#283), the one switch for every group; kept below.
    minimap: {
      enabled: currentSettings().minimap,
      renderCharacters: false,
      showMarkSectionHeaders: false,
      showRegionSectionHeaders: false,
      showSlider: "always",
    },
    scrollBeyondLastLine: false,
    // Room above the first line and below the last. Line one sat hard against the tab strip, so
    // the top of a module read as clipped rather than as the start of something (the developer,
    // 2026-08-07). Below matters too: the last line otherwise sits on the status bar, which
    // scrollBeyondLastLine: false is what leaves it doing.
    padding: {
      top: 8,
      bottom: 8,
    },
    find: {
      addExtraSpaceOnTop: false,
    },
    renderLineHighlight: "line",
    renderWhitespace: "selection",
    fontFamily: '"Cascadia Mono", Consolas, "Courier New", monospace',
    fontSize: editorFontPixels(currentSettings()),
    // The width is the DEVELOPER'S choice, not a constant; the character is not a choice at all.
    //
    // Spaces, always: VBA's code store will not hold a tab, and expands any it is handed, so a
    // module indented with tabs read back as spaces and the page disagreed with the project for
    // as long as it stayed open. The "indent with tabs" setting was removed the day that was
    // measured (2026-08-07).
    //
    // `useTabStops` is what makes that bearable, and is load-bearing rather than incidental:
    // Backspace in a line's leading whitespace takes back a whole indent level rather than one
    // space, so spaces behave like tabs where a developer actually feels the difference.
    // detectIndentation stays off, or monaco would guess from the file and overrule the width.
    tabSize: currentSettings().formatIndentSize,
    insertSpaces: true,
    useTabStops: true,
    detectIndentation: false,
    autoIndent: "full",
    // A BLANK LINE KEEPS THE INDENT IT WAS GIVEN, which is what the editor underneath does.
    //
    // On by default, this removes indentation the editor inserted as soon as the caret leaves
    // the line without typing anything - so pressing Enter twice left the first of the two
    // lines at column 1, and arrowing back up landed there instead of at the indent the code
    // around it sits on (the owner, 2026-08-21). The native VBE keeps that whitespace and so
    // does the module it writes, so trimming it was this editor disagreeing with the thing it
    // covers.
    trimAutoWhitespace: false,
    wordWrap: (() => {
      try {
        return localStorage.getItem("xlide.wordWrap") === "on" ? "on" : "off";
      } catch {
        return "off";
      }
    })(),
    smoothScrolling: false,
    fixedOverflowWidgets: true,
    // Snappier hover popup (Monaco defaults to 300ms).
    hover: {
      delay: 120,
    },
    // Asked for outright. The default defers to the theme, and a standalone theme has no way to
    // say yes: the flag is hardcoded off on every one of them, so a provider would be registered,
    // asked nothing, and paint nothing.
    "semanticHighlighting.enabled": true,
    // The developer's switch (Settings). The lenses' own provider answers nothing when it is off,
    // and this takes the feature's line of space away with them.
    codeLens: currentSettings().codeLens,
  };

  const transport = webView2Transport();
  const documents = new DocumentStore();
  const bookmarks = new Bookmarks();

  // Indentation follows the setting for the WHOLE session, not only for editors made after the
  // change. A developer who switches to spaces mid-session and finds the open module still
  // inserting tabs has been given a switch that half works.
  onSettingsApplied((next) => {
    // The shared options too: an editor made after the change is built from them.
    editorOptions.tabSize = next.formatIndentSize;
    editorOptions.fontSize = editorFontPixels(next);
    // The minimap the same way (#283): hidden in one group is hidden in every group, and in each
    // one split off afterwards, because they are all built from these options.
    editorOptions.minimap = { ...editorOptions.minimap, enabled: next.minimap };
    for (const editor of workspace.editors()) {
      editor.updateOptions({
        tabSize: next.formatIndentSize,
        fontSize: editorFontPixels(next),
        minimap: { enabled: next.minimap },
      });
    }
    for (const view of historyViews.values()) {
      view.editor.updateOptions({ fontSize: editorFontPixels(next), minimap: { enabled: next.minimap } });
    }
  });

  // Bridge, workspace, and shell reference each other, so they are built in dependency
  // order and stitched by assignment: the bridge first (it only needs the transport), the
  // workspace next (its editor factory wires each new editor into everything), the search
  // widget on the workspace's active editor, and the shell last - its toolbar keeps only
  // the commands that resolve as actions at build time, so every per-editor action must be
  // registered before it looks. Nothing host-driven runs before bridge.start().
  const bridge = new EditorBridge(transport ?? demoTransport(), documents);

  // The lenses: Run test and Debug test above a test, a count of uses above every procedure.
  // Built here, ahead of the panes and providers, because three of them tell it when to look
  // again: the runner's list, the analysis, and the developer's switch.
  const lenses = new Lenses({
    enabled: () => currentSettings().codeLens,
    idOf: (model) => documents.idOf(model),
    procedures: (model) => bridge.proceduresIn(model),
    tests: () => bridge.tests(),
    countReferences: (model, offset) => bridge.requestReferenceCount(model, offset),
    runTest: (id, file) => bridge.testsAction("runOne", id, file),
    debugTest: (id, file) => bridge.testsAction("debug", id, file),
    showReferences: (model, position) => void showReferencesAt(bridge, model, position, documents.idOf(model)),
  });
  onSettingsApplied((next) => {
    editorOptions.codeLens = next.codeLens;
    for (const editor of workspace.editors()) {
      editor.updateOptions({ codeLens: next.codeLens });
    }
    lenses.switched();
  });

  // The blame layer asks the source control brain through the same channel the pane does, and
  // paints only documents the store owns - a history tab's model is nobody's document.
  const blame = new Blame((args) => bridge.requestScm(args), (model) => documents.idOf(model));

  let searchWidget: SearchWidget;
  let workspace: Workspace;
  // Declared before the workspace: its constructor announces the first active group, and the
  // callback below must find an undefined shell, not a const still in its dead zone.
  let shell: Shell | undefined;
  let testsPane: TestsPane | undefined;
  let changesPane: ChangesPane | undefined;
  let scmPane: ScmPane | undefined;
  let tagsPane: TagsPane | undefined;

  // Vim mode (#173), on the group editors and only on them: the Immediate line, a designer's
  // markup and a past version's tab keep the plain keys. The developer's switch, read as the
  // host's settings arrive and on every change after.
  const typingOf = new WeakMap<monaco.editor.IStandaloneCodeEditor, TypingAutomationHandle>();
  const pqContextRefreshers = new Set<() => void>();
  const vimMode = new VimModeController(document.getElementById("status-vim") as HTMLElement, {
    save: () => {
      bridge.runCommand({ id: "save", target: "host", icon: "", label: "Save" });
    },
    closeTab: (save) => workspace.closeActive(save ? "save" : undefined),
    undo: (editor) => bridge.undoOnSurface(editor),
    automated: (editor) => bridge.isApplyingHostEdit || suppressPqCodeEcho || typingOf.get(editor)?.isApplying() === true,
    activeEditor: () => workspace.activeEditor(),
  });
  onSettingsApplied((next) => vimMode.setEnabled(next.vimMode));

  const openQuickOpen = (): void => {
    if (!shell) {
      return;
    }
    const snap = workspace.snapshot();
    const activeDoc = workspace.activeDocument();
    const recent: Array<{ module: string; project?: string | null; active?: boolean }> = [];
    const pqOpenRank = new Map<string, { rank: number; active: boolean }>();
    let rankIdx = 0;
    for (const group of snap.groups) {
      for (const tab of group.tabs) {
        const isActive = activeDoc !== null
          && (activeDoc.face ?? "") === (tab.face ?? "")
          && activeDoc.module.toLowerCase() === tab.module.toLowerCase()
          && (activeDoc.project ?? "").toLowerCase() === (tab.project ?? "").toLowerCase();
        if (isPowerQueryFace(tab)) {
          const key = `${(tab.project ?? "").toLowerCase()}\0${tab.module.toLowerCase()}`;
          if (!pqOpenRank.has(key)) {
            pqOpenRank.set(key, { rank: rankIdx++, active: isActive });
          }
          continue;
        }
        if (tab.face) {
          continue;
        }
        recent.push({ module: tab.module, project: tab.project ?? null, active: isActive });
        rankIdx++;
      }
    }
    // Place non-active open tabs first so Ctrl+P + Enter acts as a quick switch, with active right after.
    recent.sort((a, b) => Number(a.active === true) - Number(b.active === true));

    const powerQueries = (): Array<{
      project: string;
      name: string;
      group?: string;
      description?: string;
      loadTarget?: string;
      iconClass?: string;
      isOpen?: boolean;
      isActive?: boolean;
      openRank?: number;
    }> => {
      if (!pqStore.isSupported()) return [];
      const list: Array<{
        project: string;
        name: string;
        group?: string;
        description?: string;
        loadTarget?: string;
        iconClass?: string;
        isOpen?: boolean;
        isActive?: boolean;
        openRank?: number;
      }> = [];
      for (const wb of pqStore.getSnapshot().workbooks) {
        if (!wb.supported) continue;
        const groupNameById = new Map(wb.groups.map((g) => [g.id, g.name]));
        for (const q of wb.queries) {
          const key = `${wb.display.toLowerCase()}\0${q.name.toLowerCase()}`;
          const match = pqOpenRank.get(key);
          const group = q.groupId ? groupNameById.get(q.groupId) : undefined;
          const analysis = pqStore.getAnalysis(wb.display, q.name);
          list.push({
            project: wb.display,
            name: q.name,
            ...(group ? { group } : {}),
            ...(q.description ? { description: q.description } : {}),
            loadTarget: loadTargetBadge(q.connection),
            iconClass: pqQueryGlyphClass(q.isParameterQuery, analysis.queryKind),
            isOpen: match !== undefined,
            isActive: match?.active === true,
            openRank: match ? (match.active ? match.rank + 1000 : match.rank) : Number.MAX_SAFE_INTEGER,
          });
        }
      }
      return list;
    };

    openQuickOpenDialog({
      projects: () => shell?.currentProjects() ?? [],
      recent: () => recent,
      powerQueries,
      open: (module, project) => bridge.activateModule(module, project),
      openDesigner: (module, project) => bridge.activateModule(module, project, "design"),
      openPowerQuery: (project, queryName, modal) => {
        if (modal) {
          pqModal.open({ project, queryName });
        } else {
          openPowerQueryCodeTab(project, queryName);
        }
      },
      closed: () => workspace.activeEditor().focus(),
    });
  };

  /** Everything a new group's editor gets, the moment the workspace creates it. */
  const wireEditor = (editor: monaco.editor.IStandaloneCodeEditor): void => {
    bridge.attachEditor(editor);
    searchWidget.registerOn(editor);
    typingOf.set(editor, installTypingAutomation(editor, bridge));
    bookmarks.attach(editor);
    blame.attach(editor);
    registerHostActions(editor, bridge, {
      findPowerQueryReferences: (target) => {
        const m = target.getModel();
        const pos = target.getPosition();
        if (!m || !pos || m.getLanguageId() !== "powerquery") return false;
        const docId = documents.idOf(m);
        const proj = docId?.project ?? pqStore.getSnapshot().workbooks[0]?.display ?? "";
        const word = unquoteMIdentifier(m.getWordAtPosition(pos)?.word ?? "");
        if (!word) return true;

        // Check local let-step / parameter bindings first so a local symbol sharing a name with
        // a workbook query resolves to its lexical scope instead of cross-query matches.
        if (docId) {
          const offset = m.getOffsetAt(pos);
          const analysis = getModelMParse(m);
          const scope = findInnermostScopeAtOffset(analysis.scopes, offset);
          const refAtPos = analysis.identifierRefs.find((r) => offset >= r.token.start && offset <= r.token.end);
          const exclude = refAtPos?.excludeBindingStarts ?? refAtPos?.excludeBindingStart;
          const binding = resolveBindingInScope(analysis.scopes, refAtPos ? refAtPos.scopeId : scope.id, word, exclude);
          if (binding && binding.name !== "_") {
            const lines = m.getLinesContent();
            const hits: { module: string; project: string; line: number; column: number; length: number; preview: string }[] = [
              {
                module: docId.module,
                project: proj,
                line: binding.token.startLine,
                column: binding.token.startColumn,
                length: binding.token.end - binding.token.start,
                preview: (lines[binding.token.startLine - 1] ?? "").trim(),
              },
            ];
            for (const r of analysis.identifierRefs) {
              if (r.token.value !== binding.name) continue;
              const resolved = resolveBindingInScope(
                analysis.scopes,
                r.scopeId,
                r.token.value,
                r.excludeBindingStarts ?? r.excludeBindingStart,
              );
              if (resolved?.token.start === binding.token.start) {
                hits.push({
                  module: docId.module,
                  project: proj,
                  line: r.token.startLine,
                  column: r.token.startColumn,
                  length: r.token.end - r.token.start,
                  preview: (lines[r.token.startLine - 1] ?? "").trim(),
                });
              }
            }
            openReferencesDialog(
              binding.name,
              hits,
              { navigate: (mod, line, col) => openPowerQueryCodeTab(proj, mod, line, col) },
            );
            return true;
          }
        }

        const wb = pqStore.findWorkbook(proj);
        if (wb) {
          const matches = findQueryReferences(
            wb.queries.map((q) => ({ name: q.name, formula: pqStore.getEffectiveFormula(proj, q.name) })),
            word,
          );
          if (matches.length > 0) {
            openReferencesDialog(
              word,
              matches.map((r) => ({
                module: r.queryName,
                project: proj,
                line: r.line,
                column: r.column,
                length: r.end - r.start,
                preview: r.preview,
              })),
              { navigate: (mod, line, col) => openPowerQueryCodeTab(proj, mod, line, col) },
            );
            return true;
          }
        }
        return true;
      },
      openPowerQueryExplorer: () => {
        if (!pqStore.isSupported()) {
          shell?.notify("Power Query is only available in Microsoft Excel.");
          return;
        }
        const activeDoc = workspace.activeDocument();
        pqModal.open({
          project: activeDoc?.project ?? undefined,
          queryName: activeDoc && isPowerQueryFace(activeDoc) ? activeDoc.module : undefined,
        });
      },
      refreshAllPowerQueries: () => {
        if (!pqStore.isSupported()) {
          shell?.notify("Power Query is only available in Microsoft Excel.");
          return;
        }
        const proj = workspace.activeDocument()?.project ?? pqStore.getSnapshot().workbooks[0]?.display;
        if (!proj) return;
        shell?.notify(`Refreshing all queries in ${proj}...`);
        void pqRefreshAll(proj).then((reply) => {
          shell?.notify(reply.ok ? (reply.detail ?? "Refreshed all queries.") : (reply.refusal ?? "RefreshAll failed."));
        });
      },
      applyCurrentPowerQuery: () => {
        const active = workspace.activeDocument();
        if (!active || !isPowerQueryFace(active) || !active.project) return;
        if (!pqStore.isDirty(active.project, active.module)) {
          shell?.notify(`No unapplied changes in '${active.module}'.`);
          return;
        }
        void applyPowerQueryTabDraft(active.project, active.module, false);
      },
      discardCurrentPowerQuery: () => {
        const active = workspace.activeDocument();
        if (!active || !isPowerQueryFace(active) || !active.project) return;
        discardPowerQueryDraft(active.project, active.module);
      },
      refreshCurrentPowerQuery: () => {
        const active = workspace.activeDocument();
        if (!active || !isPowerQueryFace(active) || !active.project) return;
        shell?.notify(`Refreshing Power Query '${active.module}'...`);
        void pqRefreshQuery(active.project, active.module).then((reply) => {
          shell?.notify(reply.ok ? (reply.detail ?? `Refreshed '${active.module}'.`) : (reply.refusal ?? "Refresh failed."));
        });
      },
      togglePowerQueryPreview: () => {
        workspace.activePqBar()?.togglePreview();
      },
      formatCurrentPowerQuery: (target) => {
        const m = target.getModel();
        if (!m || m.getLanguageId() !== POWER_QUERY_LANGUAGE_ID) return;
        const formatted = formatMDocument(
          m.getValue(),
          " ".repeat(currentSettings().formatIndentSize),
          m.getEOL(),
        );
        if (formatted !== m.getValue()) {
          m.pushEditOperations([], [{ range: m.getFullModelRange(), text: formatted }], () => null);
        }
      },
      newPowerQuery: () => {
        if (!pqStore.isSupported()) {
          shell?.notify("Power Query is only available in Microsoft Excel.");
          return;
        }
        const proj = workspace.activeDocument()?.project ?? pqStore.getSnapshot().workbooks[0]?.display;
        if (!proj) return;
        promptNewPowerQuery(proj);
      },
      reloadPowerQueryList: () => {
        if (!pqStore.isSupported()) return;
        void refreshPowerQueryList().then(() => shell?.notify("Reloaded Power Query list from Excel."));
      },
      isPowerQueryHost: () => pqStore.isSupported(),
      registerHostContextRefresher: (fn) => {
        pqContextRefreshers.add(fn);
        return () => pqContextRefreshers.delete(fn);
      },
    });
    addZoomActions(editor);
    // The setting, flipped from the editor. Posted like the dialog's switch: every group follows
    // when the host's echo lands, and the settings file keeps it for the next session.
    const minimapAction = editor.addAction({
      id: "xlide.toggleMinimap",
      label: "Toggle Minimap",
      run: () => bridge.changeSetting("minimap", !currentSettings().minimap),
    });
    const wordWrapAction = editor.addAction({
      id: "xlide.toggleWordWrap",
      label: "Toggle Word Wrap",
      keybindings: [monaco.KeyMod.Alt | monaco.KeyCode.KeyZ],
      run: () => {
        const next = editorOptions.wordWrap === "on" ? "off" : "on";
        editorOptions.wordWrap = next;
        try {
          localStorage.setItem("xlide.wordWrap", next);
        } catch {
          // Storage disabled; session-only toggle still applies.
        }
        workspace.forEachEditor((ed) => ed.updateOptions({ wordWrap: next }));
      },
    });
    const quickOpenAction = editor.addAction({
      id: "xlide.quickOpen",
      label: "Go to Module or Power Query...",
      run: () => openQuickOpen(),
    });
    const copyLineRefAction = editor.addAction({
      id: "xlide.copyLineReference",
      label: "Copy Line Reference",
      run: (ed) => {
        const model = ed.getModel();
        const pos = ed.getPosition();
        if (!model || !pos) {
          return;
        }
        const id = documents.idOf(model);
        if (!id) {
          return;
        }
        const multi = (shell?.currentProjects().length ?? 0) > 1;
        const suffix = isPowerQueryFace(id) ? " [PQ]" : "";
        const ref = multi && id.project
          ? `${id.project}!${id.module}${suffix}:${pos.lineNumber}`
          : `${id.module}${suffix}:${pos.lineNumber}`;
        void navigator.clipboard?.writeText(ref).catch(() => {});
      },
    });
    editor.onDidDispose(() => {
      minimapAction.dispose();
      wordWrapAction.dispose();
      quickOpenAction.dispose();
      copyLineRefAction.dispose();
    });
    installMarginMenu(editor, bridge, documents, () => (shell?.currentProjects().length ?? 0) > 1);
    vimMode.attach(editor);
  };

  installEditorZoom({
    status: document.getElementById("status-zoom") as HTMLElement,
    editorArea,
    post: (zoom) => bridge.changeSetting("editorZoom", zoom),
    focusBack: () => workspace.activeEditor().focus(),
  });

  searchWidget = new SearchWidget(() => workspace.activeEditor(), {
    search: (query, matchCase, wholeWord, regex, codeOnly, scope) =>
      bridge.requestSearch(query, matchCase, wholeWord, regex, codeOnly, scope),
    replaceAll: (query, matchCase, wholeWord, regex, codeOnly, preserveCase, scope, replacement) =>
      bridge.requestReplaceAll(query, matchCase, wholeWord, regex, codeOnly, preserveCase, scope, replacement),
    navigate: (module, line, column, selectLine, project) => {
      bridge.navigate(module, line, column, selectLine, project);
    },
  });
  bridge.searchWidget = searchWidget;

  // The designer views, one per form, living as long as their tab does. The workspace mounts
  // a view's root into whichever group shows its tab; membership comes back from the host's
  // list through designerRetain, which is what disposes a view - a move between groups never
  // touches the host's list, so a move can never be mistaken for a close.
  const designerViews = new Map<string, DesignerView>();

  /**
   * Applies and saves every designer document holding unwritten edits, answering who was
   * saved and who refused. The two consumers are sync's export flush - the dialog's wrapper
   * here and the xlide api's pre-step through the designerSaveDirty act - so both doors ship
   * what is on screen, never the last save (decision 15's sibling rule; the Run command keeps
   * the same one).
   */
  const saveDirtyDesigners = async (): Promise<{ saved: string[]; refused: string[] }> => {
    const saved: string[] = [];
    const refused: string[] = [];
    for (const view of designerViews.values()) {
      if (!view.isDirty()) {
        continue;
      }

      const outcome = await view.saveNow();
      if (outcome !== null && !outcome.ok) {
        refused.push(`${view.id.module}: ${outcome.refused ?? "The form could not be updated."}`);
      } else {
        saved.push(view.id.module);
      }
    }

    return { saved, refused };
  };

  const designerViewFor = (id: DocumentId): DesignerView => {
    const key = docKeyOf(id.module, id.project, id.face);
    let view = designerViews.get(key);
    if (!view) {
      view = new DesignerView(id, {
        request: () => bridge.requestFormMarkup(id.module, id.project ?? null),
        watch: (listener) => bridge.onFormMarkup(id.module, id.project ?? null, listener),
        apply: (markup) => bridge.applyFormMarkup(id.module, id.project ?? null, markup),
        watchApplied: (listener) => bridge.onFormMarkupApplied(id.module, id.project ?? null, listener),
        dirtyChanged: (dirty) => workspace?.setFaceDirty(id, dirty),
        lint: (markup) => bridge.lintFormMarkup(id.module, id.project ?? null, markup),
        watchLint: (listener) => bridge.onFormMarkupLint(id.module, id.project ?? null, listener),
        // The language's own vocabulary, not this form's: the module travels only so the host
        // can describe the Form itself from a live one.
        requestVocabulary: () => bridge.requestFormMarkupVocabulary(id.module, id.project ?? null),
        watchVocabulary: (listener) => bridge.onFormMarkupVocabulary(listener),
        // The RAW File Save - "saveOnly" skips the host's designer branch, which is what
        // asked this view to apply in the first place; "save" here would loop forever. F5
        // comes back through "runOnly", the launch alone: the native editor never saves on
        // Run, and the save that used to ride here raised Save As over a never-saved
        // project, wedged it behind the modal form, and cancelling that dialog after the
        // form closed could take the host down (the owner, 2026-08-27).
        saveOrRun: (run) => {
          if (!run && pqStore.hasAnyDirtyDrafts()) {
            bridge.powerQueryApplySaveRequested?.("", null);
            return;
          }
          bridge.runCommand({
            id: run ? "runOnly" : "saveOnly", target: "host", icon: "", label: run ? "Run" : "Save",
          });
        },
        watchApplySave: (listener) => bridge.onDesignerApplySave(id.module, id.project ?? null, listener),
        eventStub: (control) => {
          // The gesture ends IN the code half, focused on the Sub (the owner, 2026-08-19).
          // Marked BEFORE the request, and the reveal happens when the host's own caret
          // arrives with the stub's real line - a placeholder navigate raced that caret and
          // whoever landed last won (measured: 5ms apart, either order).
          bridge.expectStubReveal(id.module, id.project ?? null);
          bridge.designerEventStub(id.module, id.project ?? null, control);
        },
        selection: (control) => bridge.designerSelection(id.module, id.project ?? null, control),
        zorder: (control, front) => bridge.designerZOrder(id.module, id.project ?? null, control, front),
        viewCode: () => bridge.activateModule(id.module, id.project ?? undefined),
        setProperty: (control, property, value) =>
          bridge.designerSetProperty(id.module, id.project ?? null, control, property, value),
        // One setting posted from the page, which is the call every control in the settings
        // dialog makes: the grid's switch on the canvas is one more of them.
        changeSetting: (key, value) => bridge.changeSetting(key as keyof EditorSettings, value as never),
        // Read at CALL time, not captured: `shell` is built after the views' factory is
        // declared, so binding it here would bind the undefined it holds now.
        handlers: () => bridge.requestOutline(id.module, id.project ?? undefined),
        // The handler is in this form's OWN code half, so the navigation names the same module.
        // It lands on the code face because a navigation takes the slot from a designer tab -
        // which is the fix that made clicking a Sub in the tree work at all.
        openHandler: (line) => bridge.navigate(id.module, line, 1, true, id.project ?? undefined),
        autoSize: (control) => bridge.requestDesignerAutoSize(id.module, id.project ?? null, control),
        notify: (text) => { shell?.notify(text); },
      });
      designerViews.set(key, view);
    }
    return view;
  };

  /*
   * A PAST VERSION'S TAB: a module's text at a commit, read-only, in an editor of its own.
   *
   * Host-listed with the face `history:<short>`, the way a designer tab is listed with `design`,
   * so the strip, the `ui` route and the host agree about it and it survives every republish.
   * The body is built on demand the first time the tab is shown and disposed when the host's
   * list drops it, through the same retain callback the designer views use.
   *
   * NOT through wireEditor. That would attach breakpoint toggling, typing automation, bookmarks,
   * host actions and the margin menu to text that is not the module's - and the model wears a
   * scheme of its own so that nothing else in the page mistakes it for the live document.
   */
  interface HistoryView {
    root: HTMLElement;
    editor: monaco.editor.IStandaloneCodeEditor;
    model: monaco.editor.ITextModel;
    shown(): void;
    layout(): void;
    dispose(): void;
  }

  const historyViews = new Map<string, HistoryView>();

  const historyViewFor = (id: DocumentId): HistoryView => {
    const key = docKeyOf(id.module, id.project, id.face);
    let view = historyViews.get(key);
    if (view) {
      return view;
    }

    const short = historyShortOf(id.face);
    const root = document.createElement("div");
    root.className = "history-view";
    root.dataset.module = id.module;
    root.dataset.project = id.project ?? "";
    root.dataset.short = short;

    const host = document.createElement("div");
    host.className = "history-editor";
    root.appendChild(host);

    const model = monaco.editor.createModel("", VBA_LANGUAGE_ID, historyUriOf(id.module, id.project, short));
    const editor = monaco.editor.create(host, {
      ...editorOptions,
      model,
      readOnly: true,
      domReadOnly: true,
      readOnlyMessage: { value: `${id.module} @ ${short} is a past version. Restore it from the Source Control pane.` },
      glyphMargin: false,
    });
    addZoomActions(editor);

    // The text arrives from the host, which reads it out of the repository; until it does, the
    // tab is an empty read-only editor rather than a spinner nobody asked for.
    void bridge.requestScm({
      action: "show",
      module: id.module,
      ref: short,
      ...(id.project ? { project: id.project } : {}),
    }).then((answer) => {
      if (model.isDisposed()) {
        return;
      }

      const text = typeof answer.text === "string" ? answer.text : null;
      model.setValue(text ?? `' ${typeof answer.error === "string" ? answer.error : "This version could not be loaded."}`);
    });

    view = {
      root,
      editor,
      model,
      shown: () => editor.layout(),
      layout: () => editor.layout(),
      dispose: () => {
        editor.dispose();
        model.dispose();
        root.remove();
      },
    };
    historyViews.set(key, view);
    return view;
  };

  const pqStore = new PowerQueryStore();
  const pqDiagTimers = new Map<string, ReturnType<typeof setTimeout>>();
  const pqEngineQuerySeq = new Map<string, number>();
  const pqWatchedDispose = new WeakSet<monaco.editor.ITextModel>();
  let pqRefreshSeq = 0;
  let pqEngineBatchSeq = 0;
  let lastPqBadgeKey = "";
  let lastPqProjectsKey: string | null = null;
  let suppressPqCodeEcho = false;
  let pendingPqJump: { project: string; queryName: string; line: number; column: number } | null = null;

  const bumpPqEngineQuerySeq = (key: string): number => {
    if (pqEngineQuerySeq.size >= 512 && !pqEngineQuerySeq.has(key)) {
      const oldest = pqEngineQuerySeq.keys().next().value;
      if (oldest !== undefined) pqEngineQuerySeq.delete(oldest);
    }
    const seq = (pqEngineQuerySeq.get(key) ?? 0) + 1;
    pqEngineQuerySeq.set(key, seq);
    return seq;
  };

  const clearPqDiagTimer = (project: string, queryName: string): void => {
    const canonProj = pqStore.canonicalProject(project);
    const timerKey = `${canonProj.toLowerCase()}\0${queryName.toLowerCase()}`;
    const prev = pqDiagTimers.get(timerKey);
    if (prev !== undefined) {
      clearTimeout(prev);
      pqDiagTimers.delete(timerKey);
    }
    // Invalidate any in-flight engine analysis for this query so stale responses cannot resurrect findings.
    bumpPqEngineQuerySeq(timerKey);
  };

  const toExplorerOutline = (items: readonly MOutlineItem[]): ExplorerProcedure[] =>
    items.map((item) => ({
      name: item.name,
      kind: item.kind,
      line: item.line,
      endLine: item.endLine,
      detail: item.isResultStep ? (item.operation ? `${item.operation} (in)` : "in") : (item.operation || item.detail),
      ...(item.children.length > 0 ? { children: toExplorerOutline(item.children) } : {}),
    }));

  const pushPowerQueryFindingsToShell = (): void => {
    const all = pqStore.allDiagnostics();
    shell?.setPowerQueryFindings(
      all.map(({ project, queryName, diagnostic }) => ({
        project,
        module: queryName,
        face: POWER_QUERY_FACE,
        line: diagnostic.startLine,
        column: diagnostic.startColumn,
        severity: diagnostic.severity,
        code: diagnostic.code,
        message: diagnostic.message,
      })),
    );
    const counts = new Map<string, number>();
    for (const item of all) {
      const k = `${item.project.toLowerCase()}\0${item.queryName.toLowerCase()}`;
      counts.set(k, (counts.get(k) ?? 0) + 1);
    }
    const badgeKey = [...counts.entries()].sort((a, b) => a[0].localeCompare(b[0])).map(([k, v]) => `${k}=${v}`).join("|");
    if (badgeKey !== lastPqBadgeKey) {
      lastPqBadgeKey = badgeKey;
      workspace?.redrawTabs();
    }
  };

  const applyTextMinimal = (model: monaco.editor.ITextModel, nextText: string): void => {
    if (model.getValue() === nextText) return;
    suppressPqCodeEcho = true;
    try {
      model.pushStackElement();
      model.pushEditOperations(
        [],
        [{ range: model.getFullModelRange(), text: nextText }],
        () => null,
      );
      model.pushStackElement();
    } finally {
      suppressPqCodeEcho = false;
    }
  };

  const syncPowerQueryAvailable = (): void => {
    shell?.setPowerQueryAvailable(pqStore.isSupported());
    pqContextRefreshers.forEach((refresh) => refresh());
  };

  const syncCleanOpenPqModelsFromSnapshot = (snap: PowerQueryListReply): void => {
    let activePqUpdated = false;
    const activeDoc = workspace?.activeDocument();
    const existingKeys = new Set<string>();
    for (const wb of snap.workbooks) {
      for (const q of wb.queries) {
        existingKeys.add(`${wb.display.toLowerCase()}\0${q.name.toLowerCase()}`);
        const m = documents.get(q.name, wb.display, POWER_QUERY_FACE);
        if (!m) continue;
        const isDirty = pqStore.isDirty(wb.display, q.name);
        if (!isDirty && m.getValue() !== q.formula) {
          applyTextMinimal(m, q.formula);
          if (
            activeDoc &&
            isPowerQueryFace(activeDoc) &&
            activeDoc.module.toLowerCase() === q.name.toLowerCase() &&
            (!activeDoc.project || namesTheSameProject(activeDoc.project, wb.display))
          ) {
            activePqUpdated = true;
          }
        }
        // Apply current upstream diagnostics as Monaco markers on open PQ tabs.
        applyPowerQueryMarkers(m, pqStore.getDiagnostics(wb.display, q.name));
      }
    }

    // Close open Power Query tabs whose query was deleted externally in Excel.
    if (snap.ok && snap.supported && workspace) {
      for (const group of workspace.snapshot().groups) {
        for (const tab of group.tabs) {
          if (!isPowerQueryFace(tab)) continue;
          const proj = pqStore.canonicalProject(tab.project ?? "");
          const key = `${proj.toLowerCase()}\0${tab.module.toLowerCase()}`;
          if (!existingKeys.has(key)) {
            if (proj) {
              clearPqDiagTimer(proj, tab.module);
              pqStore.clearDraft(proj, tab.module);
            }
            if (
              pendingPqJump
              && pendingPqJump.queryName.toLowerCase() === tab.module.toLowerCase()
              && (!tab.project || namesTheSameProject(tab.project, pendingPqJump.project))
            ) {
              pendingPqJump = null;
            }
            bridge.closeModule(tab.module, tab.project ?? undefined, "discard", POWER_QUERY_FACE);
          }
        }
      }
    }

    pushPowerQueryFindingsToShell();
    if (activePqUpdated) {
      refreshOutlineNow(false);
    }
  };

  const analyzePowerQueryWithEngine = (project: string, queryName: string, formula: string): void => {
    const canonProj = pqStore.canonicalProject(project);
    if (!canonProj) return;
    const key = `${canonProj.toLowerCase()}\0${queryName.toLowerCase()}`;
    const seq = bumpPqEngineQuerySeq(key);

    // Include the workbook dependency graph so single-query edits preserve and recompute cross-query cycles.
    const wb = pqStore.findWorkbook(canonProj);
    let graph: { name: string; dependencies: string[] }[] | undefined;
    if (wb && wb.queries.length > 0) {
      const lowerName = queryName.toLowerCase();
      const queries = wb.queries.map((q) => ({
        name: q.name,
        formula: q.name.toLowerCase() === lowerName ? formula : pqStore.getEffectiveFormula(wb.display, q.name),
      }));
      const lineage = computeWorkbookLineage(queries);
      graph = queries.map((q) => ({
        name: q.name,
        dependencies: [...(lineage.get(q.name)?.upstream ?? [])],
      }));
    }

    void bridge.requestPowerQuery(
      { action: "engineAnalyze" },
      JSON.stringify(graph ? { formula, graph } : { formula }),
    ).then((raw) => {
      if (pqEngineQuerySeq.get(key) !== seq) return;
      if (!pqStore.findQuery(canonProj, queryName)) return;
      const upstream = Array.isArray(raw?.diagnostics) ? (raw.diagnostics as UpstreamPqDiagnostic[]) : null;
      if (!upstream) return;
      const cycles = Array.isArray(raw?.cycles) ? (raw.cycles as UpstreamPqGraphCycle[]) : [];
      const adapted = adaptUpstreamPqDiagnostics(formula, upstream, cycles, queryName);
      pqStore.setDiagnostics(canonProj, queryName, adapted);
      const existing = documents.get(queryName, canonProj, POWER_QUERY_FACE);
      if (existing && !existing.isDisposed() && existing.getValue() === formula) {
        applyPowerQueryMarkers(existing, adapted);
      }
      pushPowerQueryFindingsToShell();
    });
  };

  const analyzeWorkbookPowerQueriesWithEngine = (snap: PowerQueryListReply): void => {
    if (!snap.ok || !snap.supported || snap.workbooks.length === 0) return;
    const batchSeq = ++pqEngineBatchSeq;
    for (const wb of snap.workbooks) {
      if (wb.queries.length === 0) continue;
      const queries = wb.queries.map((q) => ({
        name: q.name,
        formula: pqStore.getEffectiveFormula(wb.display, q.name),
      }));
      const seqSnapshot = new Map<string, number>();
      for (const item of queries) {
        const key = `${wb.display.toLowerCase()}\0${item.name.toLowerCase()}`;
        seqSnapshot.set(key, pqEngineQuerySeq.get(key) ?? 0);
      }
      const lineage = computeWorkbookLineage(queries);
      const graph = queries.map((q) => ({
        name: q.name,
        dependencies: [...(lineage.get(q.name)?.upstream ?? [])],
      }));
      void bridge.requestPowerQuery({ action: "engineAnalyze" }, JSON.stringify({ queries, graph })).then((raw) => {
        if (batchSeq !== pqEngineBatchSeq) return;
        const byQuery = raw?.byQuery as Record<string, UpstreamPqDiagnostic[]> | undefined;
        if (!byQuery || typeof byQuery !== "object") return;
        const cycles = Array.isArray(raw?.cycles) ? (raw.cycles as UpstreamPqGraphCycle[]) : [];
        for (const item of queries) {
          const key = `${wb.display.toLowerCase()}\0${item.name.toLowerCase()}`;
          if ((pqEngineQuerySeq.get(key) ?? 0) !== seqSnapshot.get(key)) continue;
          if (!pqStore.findQuery(wb.display, item.name)) continue;
          const upstream = Array.isArray(byQuery[item.name]) ? byQuery[item.name]! : [];
          const adapted = adaptUpstreamPqDiagnostics(item.formula, upstream, cycles, item.name);
          pqStore.setDiagnostics(wb.display, item.name, adapted);
          const existing = documents.get(item.name, wb.display, POWER_QUERY_FACE);
          if (existing && !existing.isDisposed() && existing.getValue() === item.formula) {
            applyPowerQueryMarkers(existing, adapted);
          }
        }
        pushPowerQueryFindingsToShell();
      });
    }
  };

  const refreshPowerQueryList = async (): Promise<void> => {
    const seq = ++pqRefreshSeq;
    const raw = await bridge.requestPowerQuery({ action: "list" });
    if (seq !== pqRefreshSeq) return;
    const reply = raw as unknown as PowerQueryListReply;
    if (reply && typeof reply.ok === "boolean" && Array.isArray(reply.workbooks)) {
      pqStore.setSnapshot(reply);
      syncPowerQueryAvailable();
      syncCleanOpenPqModelsFromSnapshot(reply);
      analyzeWorkbookPowerQueriesWithEngine(reply);
    }
  };

  const applyMutationReply = (raw: Record<string, unknown>): PowerQueryMutationReply => {
    const reply = raw as unknown as PowerQueryMutationReply;
    if (reply?.state && Array.isArray(reply.state.workbooks)) {
      pqStore.setSnapshot(reply.state);
      syncPowerQueryAvailable();
      syncCleanOpenPqModelsFromSnapshot(reply.state);
      analyzeWorkbookPowerQueriesWithEngine(reply.state);
    }
    return reply ?? { ok: false, action: "unknown", refusal: "Unexpected Power Query response." };
  };

  const pqCreateQuery = async (project: string, name: string, formula: string, description: string): Promise<PowerQueryMutationReply> => {
    const raw = await bridge.requestPowerQuery(
      { action: "create", project },
      JSON.stringify({ name, formula, description }),
    );
    return applyMutationReply(raw);
  };

  const pqUpdateQuery = async (
    project: string,
    queryName: string,
    payload: { formula?: string; description?: string; newName?: string; relatedUpdates?: { name: string; formula: string }[] },
  ): Promise<PowerQueryMutationReply> => {
    const raw = await bridge.requestPowerQuery(
      { action: "update", project, name: queryName },
      JSON.stringify({ name: queryName, ...payload }),
    );
    return applyMutationReply(raw);
  };

  const pqDeleteQuery = async (project: string, queryName: string, deleteConnection: boolean): Promise<PowerQueryMutationReply> => {
    const raw = await bridge.requestPowerQuery(
      { action: "delete", project, name: queryName, deleteConnection: deleteConnection ? "1" : "0" },
      JSON.stringify({ name: queryName, deleteConnection }),
    );
    const reply = applyMutationReply(raw);
    if (reply.ok) {
      const canonProj = pqStore.canonicalProject(project);
      clearPqDiagTimer(canonProj, queryName);
      pqStore.clearDraft(canonProj, queryName);
      if (
        pendingPqJump
        && pendingPqJump.queryName.toLowerCase() === queryName.toLowerCase()
        && namesTheSameProject(pendingPqJump.project, canonProj)
      ) {
        pendingPqJump = null;
      }
      pushPowerQueryFindingsToShell();
    }
    return reply;
  };

  const pqRefreshQuery = async (project: string, queryName: string): Promise<PowerQueryMutationReply> => {
    const raw = await bridge.requestPowerQuery({ action: "refresh", project, name: queryName });
    const reply = applyMutationReply(raw);
    if (reply.ok) pqStore.invalidatePreview(project, queryName);
    return reply;
  };

  const pqRefreshAll = async (project: string): Promise<PowerQueryMutationReply> => {
    const raw = await bridge.requestPowerQuery({ action: "refreshAll", project });
    const reply = applyMutationReply(raw);
    if (reply.ok) pqStore.invalidatePreview(project);
    return reply;
  };

  const pqLoadQuery = async (
    project: string,
    queryName: string,
    payload: PowerQueryLoadPayload,
  ): Promise<PowerQueryMutationReply> => {
    const raw = await bridge.requestPowerQuery(
      { action: "load", project, name: queryName, target: payload.target },
      JSON.stringify({ name: queryName, ...payload }),
    );
    const reply = applyMutationReply(raw);
    if (reply.ok) pqStore.invalidatePreview(project, queryName);
    return reply;
  };

  const pqPreviewQuery = async (
    project: string,
    queryName: string,
    opts: PreviewRequestOptions & { readonly formula?: string },
  ): Promise<PowerQueryPreviewReply> => {
    const raw = await bridge.requestPowerQuery(
      {
        action: "preview",
        project,
        name: queryName,
        mode: opts.mode,
        maxRows: opts.maxRows,
        ...(opts.step ? { step: opts.step } : {}),
      },
      JSON.stringify({
        name: queryName,
        mode: opts.mode,
        maxRows: opts.maxRows,
        ...(opts.step ? { step: opts.step } : {}),
        ...(opts.formula !== undefined ? { formula: opts.formula } : {}),
        ...(opts.drillPath.length > 0 ? { drillPath: opts.drillPath } : {}),
      }),
    );
    return raw as unknown as PowerQueryPreviewReply;
  };

  const syncOpenCodeModel = (project: string, queryName: string, formula: string, skipAnalyze = false): void => {
    const canonProj = pqStore.canonicalProject(project);
    const existing = documents.get(queryName, canonProj, POWER_QUERY_FACE);
    if (existing) {
      if (existing.getValue() !== formula) {
        applyTextMinimal(existing, formula);
      }
      applyPowerQueryMarkers(existing, pqStore.getDiagnostics(canonProj, queryName));
      if (!skipAnalyze) {
        analyzePowerQueryWithEngine(canonProj, queryName, formula);
      }
      const activeDoc = workspace?.activeDocument();
      if (
        activeDoc
        && isPowerQueryFace(activeDoc)
        && activeDoc.module.toLowerCase() === queryName.toLowerCase()
        && (!activeDoc.project || namesTheSameProject(activeDoc.project, canonProj))
      ) {
        refreshOutlineNow(false);
      }
    } else if (!skipAnalyze) {
      analyzePowerQueryWithEngine(canonProj, queryName, formula);
    }
    const dirty = pqStore.isDirty(canonProj, queryName);
    workspace?.setFaceDirty({ module: queryName, project: canonProj, face: POWER_QUERY_FACE }, dirty);
  };

  const discardPowerQueryDraft = (project: string, queryName: string): void => {
    const canonProj = pqStore.canonicalProject(project);
    const found = pqStore.findQuery(canonProj, queryName);
    if (!found) return;
    if (!pqStore.isDirty(canonProj, queryName)) {
      shell?.notify(`No unapplied changes in '${queryName}'.`);
      return;
    }
    clearPqDiagTimer(canonProj, queryName);
    pqStore.clearDraft(canonProj, queryName);
    syncOpenCodeModel(canonProj, queryName, found.query.formula);
    shell?.notify(`Discarded unapplied changes in '${queryName}'.`);
  };

  /*
   * DEFINED NAMES. The workbooks' names come from the host (Workbook.Names); a name's tab holds
   * its definition, and what is typed there stays a draft until it is applied: Ctrl+S, or Save
   * when the tab closes. Excel then checks it, and a refusal comes back in Excel's own words.
   */
  const nameStore = new NameStore();
  let nameRefreshSeq = 0;
  let suppressNameEcho = false;
  let lastReportedNamesDirty = false;

  // PYTHON IN EXCEL CELLS share the names' tabs, channel and Ctrl+S (python/pythonCells.ts).
  const pythonCells = new PythonCells({
    bridge,
    documents,
    shell: () => shell,
    workspace: () => workspace,
    replaceText: (model, text) => applyTextMinimal(model, text),
    prompt: (title, label, initial, confirm, submit) => openQuickPqPrompt(title, label, initial, confirm, submit),
    reportDirty: () => reportNamesDirty(),
    saveToLibrary: (name, code, source) => codeLibrary.saveToLibrary("python", name, code, "", source),
  });

  // RIBBON XML (the custom UI parts in a workbook's file) shares them too (ribbon/ribbonEditor.ts).
  const ribbonEditor = new RibbonEditor({
    bridge,
    documents,
    shell: () => shell,
    workspace: () => workspace,
    replaceText: (model, text) => applyTextMinimal(model, text),
    prompt: (title, label, initial, confirm, submit) => openQuickPqPrompt(title, label, initial, confirm, submit),
    reportDirty: () => reportNamesDirty(),
  });

  // DAX (the Data Model's measures, and queries run against it) shares them too (dax/daxEditor.ts).
  const daxEditor = new DaxEditor({
    bridge,
    documents,
    shell: () => shell,
    workspace: () => workspace,
    replaceText: (model, text) => applyTextMinimal(model, text),
    prompt: (title, label, initial, confirm, submit) => openQuickPqPrompt(title, label, initial, confirm, submit),
    reportDirty: () => reportNamesDirty(),
    formatIndent: () => Math.max(1, currentSettings().formatIndentSize),
  });

  // MDX (queries against the model's cube, and the named sets of its PivotTables) too (mdx/mdxEditor.ts).
  const mdxEditor = new MdxEditor({
    bridge,
    documents,
    shell: () => shell,
    workspace: () => workspace,
    replaceText: (model, text) => applyTextMinimal(model, text),
    prompt: (title, label, initial, confirm, submit) => openQuickPqPrompt(title, label, initial, confirm, submit),
    reportDirty: () => reportNamesDirty(),
    formatIndent: () => Math.max(1, currentSettings().formatIndentSize),
  });
  const mdxBarFace: CodeBarFace = {
    face: "mdx",
    language: "MDX",
    languageId: "mdx",
    actionId: "xlide.mdx.run",
    isItem: isSetTab,
    itemTitle: (fullName) => setNameOf(fullName),
    evaluateTitle: "Query the set's members as typed, before applying it (F5)",
    applyTitle: "Apply the set to its PivotTable (Ctrl+S)",
    discardTitle: "Discard what was typed and show the PivotTable's set again",
    itemIcon: "codicon-symbol-array",
  };

  // OFFICE SCRIPTS share them too, though they are files in OneDrive (scripts/officeScripts.ts).
  const officeScripts = new OfficeScripts({
    bridge,
    documents,
    shell: () => shell,
    workspace: () => workspace,
    replaceText: (model, text) => applyTextMinimal(model, text),
    prompt: (title, label, initial, confirm, submit) => openQuickPqPrompt(title, label, initial, confirm, submit),
    reportDirty: () => reportNamesDirty(),
    saveToLibrary: (name, body, description, source) => codeLibrary.saveToLibrary("script", name, body, description, source),
  });

  // THE CODE LIBRARY (library/codeLibrary.ts): code kept in a local SQLite database. Putting an item
  // to use goes through the editors that already make each kind of thing.
  const codeLibrary: CodeLibrary = new CodeLibrary({
    bridge,
    documents,
    shell: () => shell,
    workspace: () => workspace,
    replaceText: (model, text) => applyTextMinimal(model, text),
    prompt: (title, label, initial, confirm, submit) => openQuickPqPrompt(title, label, initial, confirm, submit),
    reportDirty: () => reportNamesDirty(),
    inserters: {
      workbooks: () => nameStore.getWorkbooks().map((wb) => wb.display),
      vbaProjects: () => (shell?.currentProjects() ?? []).filter((p) => !p.locked).map((p) => p.name),
      insertName: async (project, name, refersTo, comment) => {
        const reply = applyNamesReply(
          await bridge.requestNames({ action: "add", project }, JSON.stringify({ name, refersTo, ...(comment ? { comment } : {}) })),
          `Defined '${name}' in ${project}`);
        if (!reply?.ok) void refreshNamesList();
      },
      insertQuery: async (project, name, formula, description) => {
        const added = uniquePqName(project, name);
        const reply = await pqCreateQuery(project, added, formula, description);
        shell?.notify(reply.ok ? `Added the query '${added}' to ${project}.` : (reply.refusal ?? "The query was not added."));
        if (reply.ok) openPowerQueryCodeTab(project, added);
      },
      insertPython: (project, code) => { void pythonCells.newCell(project, code); },
      insertScript: (name, body) => officeScripts.newScript(name, body),
    },
  });

  /** One flag for the host: any name, Python cell, ribbon part, Office Script or library item holding text not yet applied. */
  const reportNamesDirty = (): void => {
    const dirty = nameStore.anyDirty() || pythonCells.store.anyDirty() || ribbonEditor.store.anyDirty() || daxEditor.store.anyDirty() || mdxEditor.store.anyDirty()
      || officeScripts.store.anyDirty() || codeLibrary.store.anyDirty();
    if (dirty !== lastReportedNamesDirty) {
      lastReportedNamesDirty = dirty;
      bridge.notifyNamesDirtyState(dirty);
    }
  };

  /** Puts Excel's text into an open name model, as Excel's own change rather than a typed one. */
  const adoptNameText = (model: monaco.editor.ITextModel, text: string): void => {
    if (model.getValue() === text) return;
    suppressNameEcho = true;
    try {
      applyTextMinimal(model, text);
    } finally {
      suppressNameEcho = false;
    }
  };

  /** Open tabs with nothing typed follow Excel: a name changed in the Name Manager shows here. */
  const syncCleanNameModels = (): void => {
    for (const wb of nameStore.getWorkbooks()) {
      for (const one of wb.names) {
        const model = documents.get(one.fullName, wb.display, NAME_FACE);
        if (model && !nameStore.isDirty(wb.display, one.fullName)) {
          adoptNameText(model, one.refersTo);
        }
      }
    }
  };

  const refreshNamesList = async (): Promise<void> => {
    const seq = ++nameRefreshSeq;
    const raw = await bridge.requestNames({ action: "list" });
    if (seq !== nameRefreshSeq) return;
    const reply = raw as unknown as NamesListReply;
    if (reply && reply.ok && Array.isArray(reply.workbooks)) {
      nameStore.setSnapshot(reply);
      syncCleanNameModels();
    }
  };

  const ensureNameModel = (id: DocumentId): monaco.editor.ITextModel | null => {
    if (!isNameFace(id)) return null;
    const project = nameStore.canonicalProject(id.project ?? "");
    const model = documents.openName(id.module, project || id.project, nameStore.getEffective(project, id.module));
    workspace?.setFaceDirty(id, nameStore.isDirty(project, id.module));
    return model;
  };

  const openNameTab = (project: string, fullName: string): void => {
    const canon = nameStore.canonicalProject(project);
    void bridge.requestNames({ action: "open", project: canon, name: fullName }).then((raw) => {
      const reply = raw as unknown as NamesMutationReply;
      if (reply && reply.ok === false && reply.refusal) {
        shell?.notify(reply.refusal);
        void refreshNamesList();
      }
    });
  };

  /** Sends one name's draft to Excel. True when Excel took it (or there was nothing to send). */
  const applyNameDraft = async (project: string, fullName: string): Promise<boolean> => {
    const canon = nameStore.canonicalProject(project);
    const model = documents.get(fullName, canon, NAME_FACE);
    const sent = model && !model.isDisposed() ? model.getValue() : nameStore.getEffective(canon, fullName);
    const raw = await bridge.requestNames(
      { action: "update", project: canon, name: fullName },
      JSON.stringify({ refersTo: sent }),
    );
    const reply = raw as unknown as NamesMutationReply;
    if (reply?.workbook) {
      nameStore.replaceWorkbook(reply.workbook);
    }
    if (!reply?.ok) {
      shell?.notify(reply?.refusal ?? `Excel did not take '${fullName}'.`);
      return false;
    }

    const id: DocumentId = { module: fullName, project: canon, face: NAME_FACE };
    const typedSince = model !== null && !model.isDisposed() && model.getValue() !== sent;
    if (typedSince && model) {
      nameStore.setDraft(canon, fullName, model.getValue());
    } else {
      nameStore.clearDraft(canon, fullName);
      // Excel may have tidied what it took (function names in capitals); the tab shows Excel's text.
      const saved = nameStore.findName(canon, fullName)?.refersTo;
      if (model && saved !== undefined) {
        adoptNameText(model, saved);
      }
    }
    workspace?.setFaceDirty(id, nameStore.isDirty(canon, fullName));
    reportNamesDirty();
    shell?.notify(reply.detail ?? `Applied '${fullName}'.`);
    return true;
  };

  const discardNameDraft = (project: string, fullName: string): void => {
    const canon = nameStore.canonicalProject(project);
    nameStore.clearDraft(canon, fullName);
    const model = documents.get(fullName, canon, NAME_FACE);
    const saved = nameStore.findName(canon, fullName)?.refersTo;
    if (model && saved !== undefined) {
      adoptNameText(model, saved);
    }
    workspace?.setFaceDirty({ module: fullName, project: canon, face: NAME_FACE }, false);
    reportNamesDirty();
  };

  const ensurePowerQueryModel = (id: DocumentId): monaco.editor.ITextModel | null => {
    if (!isPowerQueryFace(id)) return null;
    const project = pqStore.canonicalProject(id.project ?? pqStore.getSnapshot().workbooks[0]?.display ?? "");
    const formula = pqStore.getEffectiveFormula(project, id.module);
    const model = documents.openPowerQuery(id.module, project || id.project, formula);
    if (!pqWatchedDispose.has(model)) {
      pqWatchedDispose.add(model);
      model.onWillDispose(() => {
        if (project) {
          clearPqDiagTimer(project, id.module);
        }
      });
    }
    if (project) {
      const existingDiags = pqStore.getDiagnostics(project, id.module);
      applyPowerQueryMarkers(model, existingDiags);
      if (existingDiags.length === 0 || pqStore.isDirty(project, id.module)) {
        analyzePowerQueryWithEngine(project, id.module, formula);
      }
      workspace?.setFaceDirty(id, pqStore.isDirty(project, id.module));
      pushPowerQueryFindingsToShell();
    }
    return model;
  };

  const applyPendingPqJumpIfActive = (id: DocumentId | null | undefined, editor: monaco.editor.IStandaloneCodeEditor): void => {
    if (!pendingPqJump || !id || !isPowerQueryFace(id)) return;
    if (
      id.module.toLowerCase() === pendingPqJump.queryName.toLowerCase() &&
      (!id.project || namesTheSameProject(id.project, pendingPqJump.project))
    ) {
      const { line, column } = pendingPqJump;
      pendingPqJump = null;
      editor.revealLineInCenter(line);
      editor.setPosition({ lineNumber: line, column: Math.max(1, column) });
      editor.focus();
    }
  };

  const openPowerQueryCodeTab = (project: string, queryName: string, line?: number, column = 1): void => {
    const canonProj = pqStore.canonicalProject(project);
    const id: DocumentId = { module: queryName, project: canonProj, face: POWER_QUERY_FACE };
    ensurePowerQueryModel(id);

    const active = workspace?.activeDocument();
    if (
      active &&
      isPowerQueryFace(active) &&
      active.module.toLowerCase() === queryName.toLowerCase() &&
      (!active.project || namesTheSameProject(active.project, canonProj))
    ) {
      if (line && line > 0) {
        const ed = workspace.activeEditor();
        ed.revealLineInCenter(line);
        ed.setPosition({ lineNumber: line, column: Math.max(1, column) });
        ed.focus();
      }
      return;
    }

    pendingPqJump = line && line > 0 ? { project: canonProj, queryName, line, column } : null;
    void bridge.requestPowerQuery({ action: "open", project: canonProj, name: queryName }).then((raw) => {
      const reply = raw as { ok?: boolean; refusal?: string };
      if (reply && reply.ok === false) {
        if (
          pendingPqJump
          && pendingPqJump.queryName.toLowerCase() === queryName.toLowerCase()
          && namesTheSameProject(pendingPqJump.project, canonProj)
        ) {
          pendingPqJump = null;
        }
        if (reply.refusal) {
          shell?.notify(reply.refusal);
        }
        return;
      }
      applyPendingPqJumpIfActive(workspace?.activeDocument(), workspace.activeEditor());
    });
  };

  let pqApplyQueue: Promise<unknown> = Promise.resolve();
  const serializePqApply = <T>(work: () => Promise<T>): Promise<T> => {
    const next = pqApplyQueue.then(work, work);
    pqApplyQueue = next.catch(() => undefined);
    return next;
  };

  const applyPowerQueryTabDraft = (project: string, queryName: string, thenSaveWorkbook: boolean): Promise<boolean> =>
    serializePqApply(async () => {
      const canonProj = pqStore.canonicalProject(project);
      const model = documents.get(queryName, canonProj, POWER_QUERY_FACE);
      const hadOpenTab = model !== null;
      const formula = model ? model.getValue() : pqStore.getEffectiveFormula(canonProj, queryName);
      const draft = pqStore.getDraft(canonProj, queryName);
      const requestedName = draft?.name?.trim();
      const isRename = Boolean(requestedName && requestedName !== queryName);

      let relatedUpdates: { name: string; formula: string }[] | undefined;
      if (isRename && requestedName) {
        const wb = pqStore.findWorkbook(canonProj);
        relatedUpdates = [];
        for (const other of wb?.queries ?? []) {
          if (other.name === queryName) continue;
          const rewritten = rewriteQueryReferences(pqStore.getEffectiveFormula(canonProj, other.name), queryName, requestedName);
          if (rewritten.count > 0) {
            relatedUpdates.push({ name: other.name, formula: rewritten.formula });
          }
        }
      }

      const selfRewritten = isRename && requestedName ? rewriteQueryReferences(formula, queryName, requestedName) : null;
      const finalFormula = selfRewritten && selfRewritten.count > 0 ? selfRewritten.formula : formula;

      const reply = await pqUpdateQuery(canonProj, queryName, {
        formula: finalFormula,
        ...(draft ? { description: draft.description } : {}),
        ...(isRename && requestedName ? { newName: requestedName } : {}),
        ...(relatedUpdates && relatedUpdates.length > 0 ? { relatedUpdates } : {}),
      });
      if (!reply.ok) {
        shell?.notify(reply.refusal ?? `Could not apply '${queryName}'.`);
        return false;
      }

      const targetName = isRename && requestedName ? requestedName : queryName;
      const editedWhileSaving = model !== null && !model.isDisposed() && model.getValue() !== formula;

      clearPqDiagTimer(canonProj, queryName);
      pqStore.clearDraft(canonProj, queryName);
      workspace.setFaceDirty({ module: queryName, project: canonProj, face: POWER_QUERY_FACE }, false);
      if (relatedUpdates) {
        for (const dep of relatedUpdates) {
          pqStore.clearDraft(canonProj, dep.name);
          syncOpenCodeModel(canonProj, dep.name, dep.formula);
        }
      }
      if (isRename && requestedName) {
        if (hadOpenTab) {
          openPowerQueryCodeTab(canonProj, requestedName);
        }
        if (editedWhileSaving && model && !model.isDisposed()) {
          const liveFormula = model.getValue();
          const stillDirty = pqStore.setDraft(canonProj, requestedName, liveFormula);
          syncOpenCodeModel(canonProj, requestedName, liveFormula);
          workspace.setFaceDirty({ module: requestedName, project: canonProj, face: POWER_QUERY_FACE }, stillDirty);
        } else {
          syncOpenCodeModel(canonProj, requestedName, finalFormula);
        }
      } else if (editedWhileSaving && model && !model.isDisposed()) {
        const liveFormula = model.getValue();
        const stillDirty = pqStore.setDraft(canonProj, targetName, liveFormula);
        workspace.setFaceDirty({ module: targetName, project: canonProj, face: POWER_QUERY_FACE }, stillDirty);
        analyzePowerQueryWithEngine(canonProj, targetName, liveFormula);
      } else {
        syncOpenCodeModel(canonProj, queryName, finalFormula);
      }
      shell?.notify(reply.detail ?? `Applied '${targetName}'.`);
      if (thenSaveWorkbook) {
        bridge.runCommand({ id: "saveOnly", target: "host", icon: "", label: "Save" });
      }
      return true;
    });

  const pqModal = createPowerQueryModal({
    store: pqStore,
    refreshList: refreshPowerQueryList,
    createQuery: pqCreateQuery,
    updateQuery: pqUpdateQuery,
    deleteQuery: pqDeleteQuery,
    refreshQuery: pqRefreshQuery,
    refreshAll: pqRefreshAll,
    loadQuery: pqLoadQuery,
    previewQuery: pqPreviewQuery,
    openInCodeTab: openPowerQueryCodeTab,
    syncOpenCodeModel,
    setCodeTabDirty: (project, queryName, dirty) => {
      const canonProj = pqStore.canonicalProject(project);
      workspace?.setFaceDirty({ module: queryName, project: canonProj, face: POWER_QUERY_FACE }, dirty);
    },
    analyzeQuery: (project, queryName, formula) => analyzePowerQueryWithEngine(project, queryName, formula),
    notifyModalState: (open) => bridge.notifyPowerQueryModalState(open),
  });

  // Shared Power Query M intelligence surface for the xlide-api powerquery route
  // (one brain between the Monaco editor, modal workbench, and external API callers).
  (globalThis as Record<string, unknown>).xlidePowerQuery = {
    analyze: pqAnalyze,
    outline: pqOutline,
    lineage: pqLineage,
    references: pqReferences,
    rewriteReferences: pqRewriteReferences,
    format: pqFormat,
    catalog: pqCatalog,
    openModal: (project?: string, queryName?: string) => pqModal.open({ project, queryName }),
    closeModal: () => {
      const wasOpen = pqModal.isOpen();
      pqModal.close();
      return wasOpen;
    },
    modalState: () => pqModal.state(),
  };

  setPowerQueryLanguageCallbacks({
    resolveContext: (model) => {
      const modalCtx = pqModal.resolveModalContext(model);
      if (modalCtx) {
        const wb = pqStore.findWorkbook(modalCtx.project);
        return {
          project: modalCtx.project,
          queryName: modalCtx.queryName,
          workbookQueries: wb?.queries ?? [],
        };
      }
      const docId = documents.idOf(model);
      if (docId && isPowerQueryFace(docId)) {
        const wb = pqStore.findWorkbook(docId.project);
        return {
          project: wb?.display ?? docId.project ?? "",
          queryName: docId.module,
          workbookQueries: wb?.queries ?? [],
        };
      }
      return null;
    },
    navigateToQuery: (project, queryName) => {
      if (pqModal.isOpen()) {
        pqModal.selectQuery(project, queryName);
      } else {
        openPowerQueryCodeTab(project, queryName);
      }
    },
    getColumnsForQuery: (project, queryName) => pqStore.getSchemaColumns(project, queryName),
    getEffectiveFormula: (project, queryName) => pqStore.getEffectiveFormula(project, queryName),
  });

  workspace = new Workspace(editorArea, emptyView, documents, {
    createEditor: (groupBody) => {
      const editor = monaco.editor.create(groupBody, editorOptions);
      wireEditor(editor);
      return editor;
    },
    activate: (id, fallback) => bridge.activateModule(id.module, id.project ?? undefined, id.face, fallback),
    // The native code window's Object and Procedure lists over each editor (#101).
    codeBar: (editor) => new CodeBar(editor, {
      objects: (id, text) => bridge.requestCodeObjects(id.module, id.project ?? undefined, text),
      eventHandler: (id, object, event) => bridge.goToEventHandler(id.module, id.project ?? null, object, event),
    }),
    pqBar: (editor) => new PqCodeBar(editor, pqStore, {
      applyQuery: (project, queryName) =>
        applyPowerQueryTabDraft(project, queryName, false).then(() => undefined),
      discardQuery: (project, queryName) => discardPowerQueryDraft(project, queryName),
      refreshQuery: (project, queryName) => {
        shell?.notify(`Refreshing Power Query '${queryName}'...`);
        return pqRefreshQuery(project, queryName).then((reply) => {
          shell?.notify(reply.ok ? (reply.detail ?? `Refreshed '${queryName}'.`) : (reply.refusal ?? "Refresh failed."));
        });
      },
      openModal: (project, queryName, tab) => pqModal.open({ project, queryName, inspectorTab: tab }),
      onStatus: (text) => shell?.notify(text),
      previewQuery: pqPreviewQuery,
    }),
    daxBar: (editor) => new DaxCodeBar(editor, {
      run: (project, text, maxRows) => daxEditor.runQuery(project, text, maxRows),
      itemQuery: (project, fullName, text) => daxEditor.measureQuery(project, fullName, text),
      itemInfo: (project, fullName) => {
        const info = daxEditor.measureInfo(project, fullName);
        return info
          ? { meta: [info.table ? `on ${info.table}` : "", info.format ?? "", info.isNew ? "new, not in Excel yet" : info.dirty ? "not applied" : ""].filter(Boolean).join(" · "), dirty: info.dirty }
          : null;
      },
      apply: (project) => daxEditor.applyWorkbook(project),
      discard: (project, fullName) => daxEditor.discardDraft(project, fullName),
      format: (project, fullName) => daxEditor.formatItem(project, fullName),
      newQuery: (project) => daxEditor.newQuery(project),
      onStatus: (text) => shell?.notify(text),
      onChanged: (listener) => daxEditor.store.onChanged(listener),
    }, DAX_BAR_FACE),
    mdxBar: (editor) => new DaxCodeBar(editor, {
      run: (project, text, maxRows) => mdxEditor.runQuery(project, text, maxRows),
      itemQuery: (project, fullName, text) => mdxEditor.itemQuery(project, fullName, text),
      itemInfo: (project, fullName) => mdxEditor.itemInfo(project, fullName),
      apply: (project) => mdxEditor.applyWorkbook(project),
      discard: (project, fullName) => mdxEditor.discardDraft(project, fullName),
      format: (project, fullName) => mdxEditor.formatItem(project, fullName),
      newQuery: (project) => mdxEditor.newQuery(project),
      onStatus: (text) => shell?.notify(text),
      onChanged: (listener) => mdxEditor.store.onChanged(listener),
    }, mdxBarFace),
    ensurePowerQueryModel,
    ensureNameModel,
    ensurePythonModel: (id) => pythonCells.ensureModel(id),
    ensureRibbonModel: (id) => ribbonEditor.ensureModel(id),
    ensureDaxModel: (id) => daxEditor.ensureModel(id),
    ensureMdxModel: (id) => mdxEditor.ensureModel(id),
    tabMenuItems: (id, x, y) => isRibbonFace(id) && id.project ? ribbonEditor.tabMenuItems(id.project, id.module, x, y)
      : isDaxFace(id) && id.project ? daxEditor.tabMenuItems(id.project, id.module, x, y)
      : isMdxFace(id) && id.project ? mdxEditor.tabMenuItems(id.project, id.module) : [],
    ensureScriptModel: (id) => officeScripts.ensureModel(id),
    ensureLibraryModel: (id) => codeLibrary.ensureModel(id),
    canSaveToLibrary: (id) => !isLibraryFace(id) && !isDesignFace(id) && !isHistoryFace(id) && !isRibbonFace(id) && !isDaxFace(id) && !isMdxFace(id)
      && (documents.get(id.module, id.project, id.face) ?? null) !== null,
    saveToLibrary: (id) => {
      const model = documents.get(id.module, id.project, id.face);
      if (!model) return;
      const kind: LibraryKind = isPowerQueryFace(id) ? "pq" : isNameFace(id) ? "name" : isPythonFace(id) ? "python" : isScriptFace(id) ? "script" : "vba";
      const name = isNameFace(id) ? (nameStore.findName(id.project, id.module)?.name ?? id.module) : id.module;
      const description = isNameFace(id) ? (nameStore.findName(id.project, id.module)?.comment ?? "")
        : isPowerQueryFace(id) ? (pqStore.findQuery(id.project, id.module)?.query.description ?? "")
        : isScriptFace(id) ? (officeScripts.store.findScript(id.module)?.description ?? "")
        : "";
      codeLibrary.saveToLibrary(kind, name, model.getValue(), description, id.project ?? "");
    },
    powerQueryProblemCount: (id) => {
      if (!id.project) return 0;
      return pqStore.getDiagnostics(id.project, id.module).length;
    },
    isFaceDirty: (id) => {
      if (isPowerQueryFace(id) && id.project) {
        return pqStore.isDirty(id.project, id.module);
      }
      if (isNameFace(id) && id.project) {
        return nameStore.isDirty(id.project, id.module);
      }
      if (isPythonFace(id)) {
        return pythonCells.isDirty(id);
      }
      if (isRibbonFace(id)) {
        return ribbonEditor.isDirty(id);
      }
      if (isDaxFace(id)) {
        return daxEditor.isDirty(id);
      }
      if (isMdxFace(id)) {
        return mdxEditor.isDirty(id);
      }
      if (isScriptFace(id)) {
        return officeScripts.isDirty(id);
      }
      if (isLibraryFace(id)) {
        return codeLibrary.isDirty(id);
      }
      if (isDesignFace(id)) {
        return designerViews.get(docKeyOf(id.module, id.project, id.face))?.isDirty() ?? false;
      }
      return false;
    },
    canReopenTab: (id) => {
      if (isPowerQueryFace(id)) {
        return pqStore.findQuery(id.project, id.module) !== undefined;
      }
      if (isNameFace(id)) {
        return nameStore.findName(id.project, id.module) !== undefined;
      }
      if (isPythonFace(id)) {
        return pythonCells.canReopen(id);
      }
      if (isRibbonFace(id)) {
        return ribbonEditor.canReopen(id);
      }
      if (isDaxFace(id)) {
        return daxEditor.canReopen(id);
      }
      if (isMdxFace(id)) {
        return mdxEditor.canReopen(id);
      }
      if (isScriptFace(id)) {
        return officeScripts.canReopen(id);
      }
      if (isLibraryFace(id)) {
        return codeLibrary.canReopen(id);
      }
      const projects = shell?.currentProjects() ?? [];
      if (projects.length === 0) return true;
      return projects.some((p) =>
        (!id.project || namesTheSameProject(p.name, id.project))
        && (p.locked === true || p.components.some((c) => c.name.toLowerCase() === id.module.toLowerCase())));
    },
    /*
     * A DESIGNER TAB'S UNAPPLIED EDITS GET THE SAME QUESTION a module's unsaved text gets.
     *
     * Closing one used to be unconditional, and the host's own comment said the page asked its
     * own question - which it did not (found in the 2026-08-16 hunt). So a developer who moved
     * three controls and pressed Ctrl+W lost the three moves with nothing said. The question is
     * the page's because the state is: unapplied markup lives in the view, and nothing host-side
     * can know to hold the close.
     *
     * Save means what Ctrl+S means on this tab - apply the document to the form, then save the
     * project - which is `applyNow`, the same path the key takes. The close follows the apply
     * rather than racing it.
     */
    close: (id, action) => {
      const view = isDesignFace(id)
        ? designerViews.get(docKeyOf(id.module, id.project, id.face))
        : undefined;
      if (view && view.isDirty()) {
        if (action === "save") {
          void view.saveNow().then((outcome) => {
            if (outcome === null || outcome.ok) {
              bridge.closeModule(id.module, id.project ?? undefined, "discard", id.face);
            }
          });
          return;
        }
        if (!action) {
          shell?.confirmClose(id.module, id.project ?? null, async (chosen) => {
            if (chosen === "save") {
              const outcome = await view.saveNow();
              if (outcome !== null && !outcome.ok) {
                return;
              }
            }

            bridge.closeModule(id.module, id.project ?? undefined, "discard", id.face);
          }, id.face);
          return;
        }
      }

      // A name with a definition typed but not applied gets the same question unsaved text gets.
      if (isNameFace(id) && id.project && nameStore.isDirty(id.project, id.module)) {
        const project = id.project;
        if (action === "save") {
          void applyNameDraft(project, id.module).then((ok) => {
            if (ok) bridge.closeModule(id.module, project, "discard", id.face);
          });
          return;
        }
        if (action === "discard") {
          discardNameDraft(project, id.module);
          bridge.closeModule(id.module, project, "discard", id.face);
          return;
        }
        shell?.confirmClose(id.module, project, async (chosen) => {
          if (chosen === "save") {
            if (!(await applyNameDraft(project, id.module))) return;
          } else {
            discardNameDraft(project, id.module);
          }
          bridge.closeModule(id.module, project, "discard", id.face);
        }, id.face);
        return;
      }

      // A library item with code typed but not saved: the same question, and Save keeps it.
      if (isLibraryFace(id) && codeLibrary.isDirty(id)) {
        const project = id.project ?? undefined;
        if (action === "save") {
          void codeLibrary.applyDraft(id.module).then((ok) => {
            if (ok) bridge.closeModule(id.module, project, "discard", id.face);
          });
          return;
        }
        if (action === "discard") {
          codeLibrary.discardDraft(id.module);
          bridge.closeModule(id.module, project, "discard", id.face);
          return;
        }
        shell?.confirmClose(id.module, project ?? "Library", async (chosen) => {
          if (chosen === "save") {
            if (!(await codeLibrary.applyDraft(id.module))) return;
          } else {
            codeLibrary.discardDraft(id.module);
          }
          bridge.closeModule(id.module, project, "discard", id.face);
        }, id.face);
        return;
      }

      // An Office Script with code typed but not saved: the same question, and Save writes the file.
      if (isScriptFace(id) && officeScripts.isDirty(id)) {
        const project = id.project ?? undefined;
        if (action === "save") {
          void officeScripts.applyDraft(id.module).then((ok) => {
            if (ok) bridge.closeModule(id.module, project, "discard", id.face);
          });
          return;
        }
        if (action === "discard") {
          officeScripts.discardDraft(id.module);
          bridge.closeModule(id.module, project, "discard", id.face);
          return;
        }
        shell?.confirmClose(id.module, project ?? "Office Scripts", async (chosen) => {
          if (chosen === "save") {
            if (!(await officeScripts.applyDraft(id.module))) return;
          } else {
            officeScripts.discardDraft(id.module);
          }
          bridge.closeModule(id.module, project, "discard", id.face);
        }, id.face);
        return;
      }

      // A measure with a formula typed but not applied: the same question, and Save applies the
      // workbook's measures.
      if (isDaxFace(id) && id.project && daxEditor.isDirty(id)) {
        const project = id.project;
        if (action === "save") {
          void daxEditor.applyWorkbook(project).then((ok) => {
            if (ok) bridge.closeModule(id.module, project, "discard", id.face);
          });
          return;
        }
        if (action === "discard") {
          daxEditor.discardDraft(project, id.module);
          bridge.closeModule(id.module, project, "discard", id.face);
          return;
        }
        shell?.confirmClose(id.module, project, async (chosen) => {
          if (chosen === "save") {
            if (!(await daxEditor.applyWorkbook(project))) return;
          } else {
            daxEditor.discardDraft(project, id.module);
          }
          bridge.closeModule(id.module, project, "discard", id.face);
        }, id.face);
        return;
      }

      // A set with a formula typed but not applied: the same, and Save applies the workbook's sets.
      if (isMdxFace(id) && id.project && mdxEditor.isDirty(id)) {
        const project = id.project;
        if (action === "save") {
          void mdxEditor.applyWorkbook(project).then((ok) => {
            if (ok) bridge.closeModule(id.module, project, "discard", id.face);
          });
          return;
        }
        if (action === "discard") {
          mdxEditor.discardDraft(project, id.module);
          bridge.closeModule(id.module, project, "discard", id.face);
          return;
        }
        shell?.confirmClose(id.module, project, async (chosen) => {
          if (chosen === "save") {
            if (!(await mdxEditor.applyWorkbook(project))) return;
          } else {
            mdxEditor.discardDraft(project, id.module);
          }
          bridge.closeModule(id.module, project, "discard", id.face);
        }, id.face);
        return;
      }

      // A ribbon part with XML typed but not applied: the same question, and Save applies the
      // workbook's whole ribbon, which closes and reopens it (after its own question).
      if (isRibbonFace(id) && id.project && ribbonEditor.isDirty(id)) {
        const project = id.project;
        if (action === "save") {
          void ribbonEditor.applyWorkbook(project).then((ok) => {
            if (ok) bridge.closeModule(id.module, project, "discard", id.face);
          });
          return;
        }
        if (action === "discard") {
          ribbonEditor.discardDraft(project, id.module);
          bridge.closeModule(id.module, project, "discard", id.face);
          return;
        }
        shell?.confirmClose(id.module, project, async (chosen) => {
          if (chosen === "save") {
            if (!(await ribbonEditor.applyWorkbook(project))) return;
          } else {
            ribbonEditor.discardDraft(project, id.module);
          }
          bridge.closeModule(id.module, project, "discard", id.face);
        }, id.face);
        return;
      }

      // A Python cell with code typed but not applied: the same question, and Save makes Excel run it.
      if (isPythonFace(id) && id.project && pythonCells.isDirty(id)) {
        const project = id.project;
        if (action === "save") {
          void pythonCells.applyDraft(project, id.module).then((ok) => {
            if (ok) bridge.closeModule(id.module, project, "discard", id.face);
          });
          return;
        }
        if (action === "discard") {
          pythonCells.discardDraft(project, id.module);
          bridge.closeModule(id.module, project, "discard", id.face);
          return;
        }
        shell?.confirmClose(id.module, project, async (chosen) => {
          if (chosen === "save") {
            if (!(await pythonCells.applyDraft(project, id.module))) return;
          } else {
            pythonCells.discardDraft(project, id.module);
          }
          bridge.closeModule(id.module, project, "discard", id.face);
        }, id.face);
        return;
      }

      if (isPowerQueryFace(id) && id.project) {
        if (
          pendingPqJump
          && pendingPqJump.queryName.toLowerCase() === id.module.toLowerCase()
          && namesTheSameProject(pendingPqJump.project, id.project)
        ) {
          pendingPqJump = null;
        }
        if (pqStore.isDirty(id.project, id.module)) {
          if (action === "save") {
            void applyPowerQueryTabDraft(id.project, id.module, false).then((ok) => {
              if (ok) {
                bridge.closeModule(id.module, id.project ?? undefined, "discard", id.face);
              }
            });
            return;
          }
          if (action === "discard") {
            clearPqDiagTimer(id.project, id.module);
            pqStore.clearDraft(id.project, id.module);
            const saved = pqStore.findQuery(id.project, id.module);
            if (saved) {
              analyzePowerQueryWithEngine(saved.workbook.display, saved.query.name, saved.query.formula);
            }
            pushPowerQueryFindingsToShell();
            bridge.closeModule(id.module, id.project ?? undefined, "discard", id.face);
            return;
          }
          shell?.confirmClose(id.module, id.project, async (chosen) => {
            if (chosen === "save") {
              const ok = await applyPowerQueryTabDraft(id.project!, id.module, false);
              if (!ok) return;
            } else {
              clearPqDiagTimer(id.project!, id.module);
              pqStore.clearDraft(id.project!, id.module);
              const saved = pqStore.findQuery(id.project!, id.module);
              if (saved) {
                analyzePowerQueryWithEngine(saved.workbook.display, saved.query.name, saved.query.formula);
              }
              pushPowerQueryFindingsToShell();
            }
            bridge.closeModule(id.module, id.project ?? undefined, "discard", id.face);
          }, id.face);
          return;
        }
      }

      bridge.closeModule(id.module, id.project ?? undefined, action, id.face);
    },
    activeChanged: (id, editor) => {
      // The search widget floats over the active group and searches its editor.
      searchWidget.attachTo(editor.getContainerDomNode());
      searchWidget.onActiveEditorChanged();
      searchWidget.setCovered(id !== null && id !== undefined && (isDesignFace(id) || isHistoryFace(id)));
      const isPq = Boolean(id && isPowerQueryFace(id));
      shell?.setActiveModule(id?.module ?? null, id?.project ?? null, id?.face ?? null);
      if (isPq && id) {
        applyPendingPqJumpIfActive(id, editor);
      }
      // The procedure readout follows the editor that now has the caret, and so does the host.
      bridge.announceCaret(true);
    },
    layoutChanged: () => layoutAllViews(),
    designerBody: (id) => (isDesignFace(id) ? designerViewFor(id).root : null),
    designerShown: (body) => {
      for (const view of designerViews.values()) {
        if (view.root === body) {
          view.shown();
          return;
        }
      }
      for (const view of historyViews.values()) {
        if (view.root === body) {
          view.shown();
          return;
        }
      }
    },
    // One membership signal for both kinds of page-built body: the keys carry the face, so a
    // designer's and a history tab's never collide, and each map keeps only what is still open.
    designerRetain: (openKeys) => {
      for (const [key, view] of [...designerViews]) {
        if (!openKeys.has(key)) {
          designerViews.delete(key);
          view.dispose();
        }
      }
      for (const [key, view] of [...historyViews]) {
        if (!openKeys.has(key)) {
          historyViews.delete(key);
          view.dispose();
        }
      }
    },
    designerCommand: (id, command) => {
      const view = designerViews.get(docKeyOf(id.module, id.project, id.face));
      if (!view) {
        return false;
      }
      if (command === "undo") {
        view.undo();
      } else {
        view.redo();
      }
      return true;
    },
    historyBody: (id) => (isHistoryFace(id) ? historyViewFor(id).root : null),
  });
  bridge.workspace = workspace;

  const createMs = performance.now();

  // Automatic layout rides ResizeObserver and tracks the window live; the settle here is
  // only the safety net for a final frame the observer missed. It waits for the resize to
  // pause - running it per event doubled every layout of a drag, which read as latency and
  // churn (2026-08-05) - and a measure that finds nothing changed costs nothing.
  //
  // The live-resize class is the minimap's peace: its canvas repaints a frame behind the
  // layout that moved it, so during a drag its blocks were alternately stale, clipped, and
  // redrawn - a flicker at the right edge. Faded out while events stream and back in at
  // the settle, the same deliberate quiet native apps keep during a live resize.
  function layoutAllViews(): void {
    workspace?.editors().forEach((editor) => editor.layout());
    designerViews.forEach((view) => view.layout());
    historyViews.forEach((view) => view.layout());
  }

  let resizeSettled: ReturnType<typeof setTimeout> | undefined;
  window.addEventListener("resize", () => {
    document.body.classList.add("live-resize");
    clearTimeout(resizeSettled);
    resizeSettled = setTimeout(() => {
      layoutAllViews();
      document.body.classList.remove("live-resize");
    }, 150);
  });

  const analysisRulesAccess = {
    fetch: () => bridge.requestAnalysisRules(),
    set: (code: string, severity: string) => bridge.setRuleSeverity(code, severity),
  };
  const openAnalysisRules = (focusCode?: string): void =>
    openAnalysisRulesDialog(analysisRulesAccess, () => workspace.activeEditor().focus(), focusCode);

  /**
   * A finding's quick fixes, from the host, for a module whose text the page holds: what the
   * lightbulb would show at the squiggle, each with the act of applying it. A host-performed fix
   * posts its command; a text fix edits the module's model, the same road the lightbulb's edit
   * takes, so the host hears it as typing. Null for a module the page has no model for.
   */
  const problemQuickFixes = async (module: string, project: string | null, line: number, column: number, face?: string)
    : Promise<{ title: string; run: () => void }[] | null> => {
    if (face === POWER_QUERY_FACE) {
      const canonProj = pqStore.canonicalProject(project ?? pqStore.getSnapshot().workbooks[0]?.display ?? "");
      if (!canonProj) return [];
      const openModel = documents.get(module, canonProj, POWER_QUERY_FACE);
      const openVersion = openModel && !openModel.isDisposed() ? openModel.getVersionId() : null;
      const closedFormula = openVersion === null ? pqStore.getEffectiveFormula(canonProj, module) : null;
      const diags = pqStore.getDiagnostics(canonProj, module).filter((d) =>
        d.fixTitle
        && d.fixReplacement !== undefined
        && d.startLine <= line
        && d.endLine >= line
        && (d.startLine !== d.endLine || (d.startColumn <= column && d.endColumn >= column) || d.startColumn === column));
      return diags.map((d) => ({
        title: d.fixTitle!,
        run: () => {
          const range = d.fixRange ?? {
            startLine: d.startLine,
            startColumn: d.startColumn,
            endLine: d.endLine,
            endColumn: d.endColumn,
          };
          const existing = documents.get(module, canonProj, POWER_QUERY_FACE);
          if (openVersion !== null) {
            if (!existing || existing.isDisposed() || existing !== openModel || existing.getVersionId() !== openVersion) {
              shell?.notify("The query changed before the fix could be applied. Right-click again.");
              return;
            }
            existing.pushStackElement();
            existing.pushEditOperations(
              [],
              [{
                range: new monaco.Range(range.startLine, range.startColumn, range.endLine, range.endColumn),
                text: d.fixReplacement!,
              }],
              () => null,
            );
            existing.pushStackElement();
            return;
          }
          // Apply edit to draft when the query is not open in a code tab (respecting mixed \r\n / \n line endings).
          const current = pqStore.getEffectiveFormula(canonProj, module);
          if (closedFormula !== null && current !== closedFormula) {
            shell?.notify("The query changed before the fix could be applied. Right-click again.");
            return;
          }
          const lineStarts: number[] = [0];
          for (let i = 0; i < current.length; i++) {
            const code = current.charCodeAt(i);
            if (code === 13) {
              if (i + 1 < current.length && current.charCodeAt(i + 1) === 10) i++;
              lineStarts.push(i + 1);
            } else if (code === 10) {
              lineStarts.push(i + 1);
            }
          }
          const offsetOf = (ln: number, col: number): number => {
            const idx = Math.max(0, Math.min(ln - 1, lineStarts.length - 1));
            return Math.min(current.length, lineStarts[idx]! + Math.max(0, col - 1));
          };
          const startOff = offsetOf(range.startLine, range.startColumn);
          const endOff = offsetOf(range.endLine, range.endColumn);
          const updated = current.slice(0, startOff) + d.fixReplacement! + current.slice(endOff);
          if (existing && !existing.isDisposed()) {
            applyTextMinimal(existing, updated);
          }
          const dirty = pqStore.setDraft(canonProj, module, updated);
          workspace?.setFaceDirty({ module, project: canonProj, face: POWER_QUERY_FACE }, dirty);
          analyzePowerQueryWithEngine(canonProj, module, updated);
          pushPowerQueryFindingsToShell();
          shell?.notify(`Applied quick fix in '${module}' (unapplied draft).`);
        },
      }));
    }
    const model = bridge.modelForLocation({ module, project, line, column, length: 0 });
    if (!model) {
      return null;
    }
    if (line < 1 || line > model.getLineCount()) {
      return [];
    }
    const version = model.getVersionId();
    const word = model.getWordAtPosition({ lineNumber: line, column });
    const start = model.getOffsetAt({ lineNumber: line, column: word?.startColumn ?? column });
    const end = model.getOffsetAt({ lineNumber: line, column: word?.endColumn ?? column });
    // A fix the engine's dry run withheld is not an entry in this menu either (#187).
    const offered = (await bridge.requestCodeActions(start, end, { module, project }))
      .filter((action) => !action.refused);
    if (model.isDisposed() || model.getVersionId() !== version) {
      return [];
    }
    return offered.map((action) => ({
      title: action.title,
      run: () => {
        if (action.command) {
          bridge.hostAction(action.command, action.arguments ?? []);
          return;
        }
        if (model.isDisposed() || model.getVersionId() !== version) {
          shell?.notify("The module changed before the fix could be applied. Right-click again.");
          return;
        }
        model.pushEditOperations([], action.edits.map((edit) => ({
          range: monaco.Range.fromPositions(model.getPositionAt(edit.start), model.getPositionAt(edit.end)),
          text: edit.text,
        })), () => null);
      },
    }));
  };

  let quickFixAtSeq = 0;
  let quickFixAtTimer: number | undefined;

  shell = new Shell(document.body, {
    activateModule: (name, project) => bridge.activateModule(name, project),
    // The layout is a setting: the same one-field post the dialog makes, echoed back.
    changeView: (view) => bridge.changeSetting("explorerView", view),
    changeSort: (sort) => bridge.changeSetting("explorerSort", sort),
    openDesigner: (name, project) => bridge.activateModule(name, project, "design"),
    navigate: (module, line, column, selectLine, project, face) => {
      if (face === POWER_QUERY_FACE) {
        const pqMatch = pqStore.findQuery(project ?? workspace.activeDocument()?.project, module);
        if (pqMatch) {
          openPowerQueryCodeTab(pqMatch.workbook.display, pqMatch.query.name, line, column);
          return;
        }
        return;
      }
      bridge.navigate(module, line, column, selectLine, project);
    },
    // The drop ends in the same state the row's own click ends in - the module's activate, or
    // the procedure's navigate with its line - with only the PLACEMENT added: the workspace
    // remembers the group and index the drop chose and the arriving tab lands there.
    dragFromTree: (payload, start, became) => {
      const isPq = payload.face === POWER_QUERY_FACE;
      const targetProj = isPq && payload.project ? pqStore.canonicalProject(payload.project) : (payload.project ?? null);
      workspace.beginDocumentDrag(
        { module: payload.module, project: targetProj, ...(isPq ? { face: POWER_QUERY_FACE } : {}) },
        payload.member ? `${payload.module} - ${payload.member}` : (isPq ? `${payload.module} [PQ]` : payload.module),
        start,
        {
          became,
          open: isPq
            ? () => {
              if (targetProj) {
                openPowerQueryCodeTab(targetProj, payload.module, payload.line);
              }
            }
            : payload.line === undefined
              ? () => bridge.activateModule(payload.module, payload.project)
              : () => bridge.navigate(payload.module, payload.line!, 1, true, payload.project),
        });
    },
    layoutChanged: () => layoutAllViews(),
    suppressFinding: (module, project, line, code) =>
      bridge.suppressFinding(module, project, line, code),
    quickFixesFor: problemQuickFixes,
    quickFixAt: (module, project, line, column, face) => {
      const seq = ++quickFixAtSeq;
      if (quickFixAtTimer !== undefined) {
        window.clearTimeout(quickFixAtTimer);
        quickFixAtTimer = undefined;
      }
      // Go there, and once the editor is showing that line, open its own quick-fix menu.
      if (face === POWER_QUERY_FACE) {
        const pqMatch = pqStore.findQuery(project ?? workspace.activeDocument()?.project, module);
        if (!pqMatch) return;
        const canonProj = pqMatch.workbook.display;
        openPowerQueryCodeTab(canonProj, pqMatch.query.name, line, column);
        const until = Date.now() + 3000;
        const tick = (): void => {
          quickFixAtTimer = undefined;
          if (seq !== quickFixAtSeq) return;
          const editor = workspace.activeEditor();
          const model = editor.getModel();
          const wanted = documents.get(pqMatch.query.name, canonProj, POWER_QUERY_FACE);
          if (model && wanted && model === wanted && editor.getPosition()?.lineNumber === line) {
            void editor.getAction("editor.action.quickFix")?.run();
            return;
          }
          if (Date.now() < until) {
            quickFixAtTimer = window.setTimeout(tick, 50);
          }
        };
        quickFixAtTimer = window.setTimeout(tick, 50);
        return;
      }
      bridge.navigate(module, line, column, false, project ?? undefined);
      const until = Date.now() + 3000;
      const tick = (): void => {
        quickFixAtTimer = undefined;
        if (seq !== quickFixAtSeq) return;
        const editor = workspace.activeEditor();
        const model = editor.getModel();
        const wanted = bridge.modelForLocation({ module, project, line, column, length: 0 });
        if (model && wanted && model === wanted && editor.getPosition()?.lineNumber === line) {
          void editor.getAction("editor.action.quickFix")?.run();
          return;
        }
        if (Date.now() < until) {
          quickFixAtTimer = window.setTimeout(tick, 50);
        }
      };
      quickFixAtTimer = window.setTimeout(tick, 50);
    },
    turnOffRule: (code) => bridge.setRuleSeverity(code, "off"),
    canTurnOffRule: (code) => turnOffableCodes?.has(code) ?? false,
    canSuppressRule: (code) => code !== SUPPRESSION_DIRECTIVE_CODE,
    openAnalysisRules,
    command: (command) => {
      // The settings dialog is the page's own, not a Monaco action and not the host's.
      if (command.id === "openSettings") {
        openSettingsDialog((key, value) => bridge.changeSetting(key, value), () => workspace.activeEditor().focus());
        return;
      }

      // The agent card: the api's own switch, and the address it hands out. Its own dialog rather
      // than a settings row, because turning it on is opening a door rather than setting a taste.
      if (command.id === "openAnalysisRules") {
        openAnalysisRules();
        return;
      }

      if (command.id === "openSnippets") {
        openSnippetsDialog(() => workspace.activeEditor().focus());
        return;
      }

      if (command.id === "openPowerQuery") {
        if (!pqStore.isSupported()) {
          void refreshPowerQueryList().then(() => {
            if (!pqStore.isSupported()) {
              shell?.notify(pqStore.getSnapshot().refusal ?? "Power Query is only available in Excel.");
              return;
            }
            const activeDoc = workspace.activeDocument();
            pqModal.open({
              project: activeDoc?.project ?? undefined,
              queryName: activeDoc && isPowerQueryFace(activeDoc) ? activeDoc.module : undefined,
            });
          });
          return;
        }
        const activeDoc = workspace.activeDocument();
        pqModal.open({
          project: activeDoc?.project ?? undefined,
          queryName: activeDoc && isPowerQueryFace(activeDoc) ? activeDoc.module : undefined,
        });
        return;
      }

      if (command.id === "openAgent") {
        openAgentDialog(
          (args) => bridge.requestApi(args),
          () => workspace.activeEditor().focus());
        return;
      }

      // The Panes menu: its own dropdown under its own toolbar button, beside settings
      // (developer, 2026-08-06). Showing and hiding a pane is done while working, not
      // visited once like a preference.
      if (command.id === "openSync") {
        openSyncDialog(
          async (args, body) => {
            // EXPORT FLUSHES THE DESIGNERS FIRST (the owner, 2026-08-19): the document is the
            // transaction log and the form only catches up on a save, so an export that
            // skipped the save shipped the LAST save - the same bug Run had, fixed the same
            // way. A document that refuses to apply stops the export and says why, exactly
            // as it stops a run; exporting the stale form instead would be shipping a lie.
            if (args.direction === "export") {
              const flushed = await saveDirtyDesigners();
              if (flushed.refused.length > 0) {
                return {
                  error: "The export did not run. These forms could not be applied first: "
                    + flushed.refused.join("; "),
                } as never;
              }
            }
            return bridge.requestSync(args, body);
          },
          () => workspace.activeEditor().focus(),
          // WHICH PROJECTS ARE OPEN, so the dialog can be pointed at one explicitly and say so
          // in every request. The tree's own list, and the project of the document being looked
          // at as the one to start on - which is the answer to "which file am I working on" that
          // the developer would give.
          {
            names: (shell?.currentProjects() ?? []).map((one) => one.name),
            current: workspace.activeDocument()?.project ?? null,
          });
        return;
      }
      if (command.id === "openHelp") {
        openHelpDialog(() => workspace.activeEditor().focus());
        return;
      }

      // Check for updates: the card opens asking, and the host answers into it. The host does
      // the asking, the judging and the installing; the page only draws where it stands.
      if (command.id === "checkUpdates") {
        openUpdateDialog({ check: true }, () => workspace.activeEditor().focus());
        return;
      }


      // Beside About, because it answers the question About raises. The addresses are opened by
      // the HOST: this page is not allowed to navigate anywhere, and the host will only open the
      // three it holds.
      if (command.id === "openSponsor") {
        openSponsorDialog(
          { openExternal: (url) => bridge.openExternal(url) },
          () => workspace.activeEditor().focus());
        return;
      }

      if (command.id === "openPanes") {
        const button = document.querySelector<HTMLElement>('#toolbar [data-command="openPanes"]');
        if (button && shell) {
          openPanesMenu(shell.paneVisibility(), button);
        }
        return;
      }
      if (command.id === "restorePaneDefaults") {
        shell?.confirmRestorePaneDefaults();
        return;
      }

      bridge.runCommand(command);
    },
    // Undo and redo are built in rather than registered, so they never resolve as actions and
    // would be dropped by a check that only knows about registered ones. The settings dialog
    // and the Panes menu are the page's own and always exist.
    commandAvailable: (command) =>
      command.id === "undo" || command.id === "redo"
      || command.id === "openSettings" || command.id === "openPanes" || command.id === "openHelp"
      || command.id === "openSponsor" || command.id === "openSync" || command.id === "openPowerQuery" || command.id === "openAgent"
      || command.id === "restorePaneDefaults" || command.id === "checkUpdates"
      || command.id === "openAnalysisRules" || command.id === "openSnippets"
      || workspace.activeEditor().getAction(command.id) !== null,
    evaluate: (text) => bridge.evaluate(text),
    toggleLocal: (index, expression, depth, context) =>
      bridge.hostAction("toggleLocal", [String(index), expression, String(depth), context]),
    panelChanged: (name, open) => bridge.panelChanged(name, open),
    menuRequest: (path) => bridge.requestMenu(path),
    menuExecute: (path) => bridge.executeMenu(path),
    menuClosed: () => workspace.activeEditor().focus(),
    /*
     * A ROW ON A FORM'S OWN TAB EDITS THE DOCUMENT; everything else still writes the component.
     *
     * The designer tab is a transaction - drag, resize, delete and the rest all edit the text and
     * wait for Ctrl+S - and the panel was the one surface writing past it, straight to the form
     * over COM. That left its edits off the undo stack entirely and left the form holding values
     * the document had given back, which is both of the owner's reports on 2026-08-17 ("ctrl+z is
     * not undoing it", "ctrl+z updates the markdown editor, but not the designer"). See task #68.
     *
     * DESIGNATED DEVIATION, and docs/userform-designer.md says so: the native Properties window
     * changes the form the moment you leave the row, and this does not while a designer tab is
     * open. It changes the document, and Ctrl+S is the apply - the same bargain every other
     * gesture on the tab already makes.
     *
     * A module's (Name), a worksheet, a form with no designer tab open: no document exists to
     * write, so those go where they always went. So does anything the document cannot spell.
     */
    editProperty: (component, name, value) => {
      const active = workspace.activeDocument();
      const view = active && isDesignFace(active)
        ? designerViews.get(docKeyOf(active.module, active.project, active.face))
        : undefined;
      if (view && view.spells(component, name) && view.writeProperty(component, name, value)) {
        return;
      }

      bridge.editProperty(component, name, value);
    },
    pickPicture: (component, name) => bridge.pickPicture(component, name),
    selectComponent: (name, project) => bridge.selectComponent(name, project),
    renameModule: (name, project, newName) => {
      void bridge.requestModuleRename(name, project, newName).then((answer) => {
        bridge.shell?.notify(answer.refused
          ?? `Renamed ${name} to ${newName}: ${answer.replaced} mention${answer.replaced === 1 ? "" : "s"}`
            + ` in ${answer.modules.length} module${answer.modules.length === 1 ? "" : "s"}.`);
      });
    },
    closeModule: (name, project, action) => bridge.closeModule(name, project, action),
    insertComponent: (kind, project) => bridge.insertComponent(kind, project),
    removeComponent: (name, project, exportFirst) => bridge.removeComponent(name, project, exportFirst),
    requestOutline: (module, project) => bridge.requestOutline(module, project),
    trace: (text) => bridge.trace(text),
    testsShown: () => {
      if (testsPane) {
        testsPane.shown();
      } else {
        bridge.testsAction("show");
      }
    },
    changesShown: () => changesPane?.shown(),
    scmShown: () => scmPane?.shown(),
    tagsShown: () => tagsPane?.shown(),
    outlineShown: () => refreshOutlineNow(true),
    focusEditor: () => workspace.activeEditor().focus(),
    goToLine: () => {
      const ed = workspace.activeEditor();
      ed.focus();
      ed.trigger("statusBar", "editor.action.gotoLine", null);
    },
  });
  bridge.shell = shell;

  // The Tests pane: a projection of the host's setTests message, its gestures posted back
  // through the same channel the xlide api's tests route drives - one brain, two doors.
  testsPane = new TestsPane(document.querySelector("#tests") as HTMLElement, {
    act: (action, test, file, tags, outcomes) => bridge.testsAction(action, test, file, tags, outcomes),
    // The file goes with the module: two open files can each hold an InvoiceTests, and a
    // navigation that named only the module would open whichever answered first.
    navigate: (module, line, file) => bridge.navigate(module, line, 1, true, file),
  });
  bridge.testsChanged = (tests) => {
    testsPane?.update(tests);
    // Which procedures are tests is the runner's list, so a Run lens follows it.
    lenses.testsMoved();
  };

  // The Bookmarks pane: every module's marks, drawn from the store whenever one moves.
  const bookmarksPane = new BookmarksPane(document.querySelector("#bookmarks") as HTMLElement, bookmarks, {
    navigate: (module, line, project) => bridge.navigate(module, line, 1, false, project ?? undefined),
    projectName: (key) =>
      shell?.currentProjects().find((one) => namesTheSameProject(one.name, key))?.name ?? null,
    files: () => (shell?.currentProjects() ?? []).map((one) => one.name).filter((name) => name.length > 0),
    badge: (count) => shell?.setTabBadge("bookmarks", "Bookmarks", count),
    focusEditor: () => workspace.activeEditor().focus(),
  });

  // The Tags pane: structured comment tags across open non-ignored projects (#352).
  tagsPane = new TagsPane(document.querySelector("#tags") as HTMLElement, {
    navigate: (module, line, column, project) => bridge.navigate(module, line, column, false, project ?? undefined),
    request: (refresh) => bridge.requestTags(refresh),
    files: () => (shell?.currentProjects() ?? []).filter((one) => !one.ignored).map((one) => one.name).filter((name) => name.length > 0),
    badge: (count) => shell?.setTabBadge("tags", "Tags", count),
    focusEditor: () => workspace.activeEditor().focus(),
  });
  bridge.tagsChanged = (tags) => tagsPane?.update(tags);

  // The Changes pane: the change log, read when the pane is looked at and at no other time.
  // Its request goes through the same channel the xlide api's `changes` route answers, so the
  // pane and a driver are reading one reply rather than two shapes that can drift.
  /*
   * THE PANE'S WAY INTO THE EDITOR: a summary row's click opens the module and paints its
   * since-accept changes on the lines themselves - green where lines arrived or changed, a red
   * top edge where lines left. Lives here because monaco lives here; the pane only asks.
   *
   * The decorations belong to ONE module at a time - painting a second module takes the first
   * one's paint away, so the highlights read as "what I just asked about" rather than slowly
   * wallpapering every open tab. They ride the model, so they move with edits and go with the
   * tab; a repaint is one summary-row click away.
   */
  let changePaint: {
    model: monaco.editor.ITextModel;
    ids: string[];
    editor: monaco.editor.IStandaloneCodeEditor | null;
    zones: string[];
    disposables: monaco.IDisposable[];
  } | null = null;
  const takeDownPaint = (): void => {
    if (!changePaint) {
      return;
    }

    const current = changePaint;
    changePaint = null;

    for (const disposable of current.disposables) {
      disposable.dispose();
    }

    if (!current.model.isDisposed()) {
      current.model.deltaDecorations(current.ids, []);
    }

    const ghosts = current.zones;
    if (ghosts.length > 0 && current.editor !== null) {
      try {
        current.editor.changeViewZones((zoner) => {
          for (const id of ghosts) {
            zoner.removeZone(id);
          }
        });
      } catch {
        // An editor torn down since takes its zones with it.
      }
    }
  };

  let changePaintSeq = 0;

  const highlightChanges = async (
    module: string, project: string | null, reveal: boolean,
  ): Promise<{ added: number; removed: number } | null> => {
    const seq = ++changePaintSeq;
    const answer = await bridge.requestChanges({
      action: "diff", since: "accept", module, ...(project ? { project } : {}) });
    if (seq !== changePaintSeq) {
      return null;
    }

    const rows = (answer.rows as {
      leftNumber: number | null; rightNumber: number | null; left: string | null; kind: string;
    }[] | undefined) ?? [];

    if (reveal) {
      bridge.navigate(module, 1, 1, false, project ?? undefined);
    }

    // The model may still be opening when revealing; the navigate above is what asks for it.
    // Waited on rather than assumed, and bounded: a module that never arrives answers null,
    // not a hang. A quiet repaint takes whichever open model carries the module and NAVIGATES
    // NOWHERE - a module no longer open just takes its old paint down.
    const arrived = await new Promise<monaco.editor.ITextModel | null>((settle) => {
      const began = Date.now();
      const look = (): void => {
        if (seq !== changePaintSeq) {
          settle(null);
          return;
        }

        const model = reveal
          ? workspace.activeEditor().getModel()
          : bridge.documents.get(module, project);
        const identity = model ? bridge.documents.idOf(model) : null;
        if (model
          && identity
          && identity.module.toLowerCase() === module.toLowerCase()
          && (!project || namesTheSameProject(identity.project, project))) {
          settle(model);
          return;
        }

        if (!reveal || Date.now() - began > 5000) {
          settle(null);
          return;
        }

        setTimeout(look, 50);
      };
      look();
    });

    if (seq !== changePaintSeq) {
      return null;
    }

    if (!arrived || arrived.isDisposed()) {
      takeDownPaint();
      return null;
    }

    const paint: monaco.editor.IModelDeltaDecoration[] = [];
    // A deleted line's CONTENT, not just a mark where it was (the owner, 2026-08-30: "possible
    // to show phantom lines that were removed?"). Consecutive deletions share one ghost block,
    // anchored after the last line that still exists above them.
    const phantoms: { after: number; lines: { number: number | null; text: string }[] }[] = [];
    let added = 0;
    let removed = 0;
    let lastRight = 0;
    for (const row of rows) {
      if ((row.kind === "added" || row.kind === "changed") && row.rightNumber) {
        added += 1;
        paint.push({
          range: new monaco.Range(row.rightNumber, 1, row.rightNumber, 1),
          options: {
            isWholeLine: true,
            className: "changes-line-added",
            // The scrollbar carries the map: a change out of sight is still findable.
            overviewRuler: {
              color: "rgba(63, 185, 80, 0.7)",
              position: monaco.editor.OverviewRulerLane.Left,
            },
          },
        });
      }

      if (row.kind === "removed" || row.kind === "changed") {
        removed += 1;
        if (row.kind === "removed") {
          const ghost = { number: row.leftNumber, text: row.left ?? "" };
          const last = phantoms[phantoms.length - 1];
          if (last && last.after === lastRight) {
            last.lines.push(ghost);
          } else {
            phantoms.push({ after: lastRight, lines: [ghost] });
          }
        }
      }

      if (row.rightNumber !== null && row.rightNumber > 0) {
        lastRight = row.rightNumber;
      }
    }

    const showing = monaco.editor.getEditors()
      .find((one) => one.getModel() === arrived) as monaco.editor.IStandaloneCodeEditor | undefined;
    takeDownPaint();

    // Zones are per EDITOR, and a background tab's model has none showing it: painting its
    // ghosts onto whichever editor is active would float deleted lines into another module.
    // Decorations ride the model and wait for their tab; the ghosts wait for a paint that can
    // see its editor.
    const zoneIds: string[] = [];
    if (showing) {
      // The ghost lines follow the conventions inline diffs have settled on: the deleted text
      // readable at full strength on a red tint - not struck through, not greyed, because the
      // point is READING what left - with the OLD line number in the gutter where a line number
      // goes, in the editor's own measured type, aligned to the content edge. aria-hidden,
      // because it is a picture of absent text: the accessible reading is the diff pane's rows.
      const viewLine = showing.getDomNode()?.querySelector(".view-line");
      const typeface = viewLine ? getComputedStyle(viewLine).font : "";
      const layout = showing.getLayoutInfo();
      showing.changeViewZones((zoner) => {
        for (const ghost of phantoms) {
          const dom = document.createElement("div");
          dom.className = "changes-phantom";
          dom.setAttribute("aria-hidden", "true");
          if (typeface) {
            dom.style.font = typeface;
          }

          for (const line of ghost.lines) {
            const row = document.createElement("div");
            row.className = "changes-phantom-line";

            const number = document.createElement("span");
            number.className = "changes-phantom-number";
            number.style.width = `${Math.max(layout.contentLeft - 8, 0)}px`;
            number.textContent = line.number === null ? "" : String(line.number);

            const text = document.createElement("span");
            text.className = "changes-phantom-text";
            text.textContent = line.text.length > 0 ? line.text : " ";

            row.append(number, text);
            dom.appendChild(row);
          }

          zoneIds.push(zoner.addZone({
            afterLineNumber: ghost.after,
            heightInLines: ghost.lines.length,
            domNode: dom,
          }));

          // The scrollbar's red mark for the deletion, carried by a zero-width decoration on the
          // line the ghost hangs from, so removals register on the map like additions do.
          const anchor = Math.min(Math.max(ghost.after, 1), arrived.getLineCount());
          paint.push({
            range: new monaco.Range(anchor, 1, anchor, 1),
            options: {
              overviewRuler: {
                color: "rgba(248, 81, 73, 0.7)",
                position: monaco.editor.OverviewRulerLane.Left,
              },
            },
          });
        }
      });
    }

    const disposables: monaco.IDisposable[] = [
      arrived.onWillDispose(() => takeDownPaint()),
    ];
    if (showing) {
      disposables.push(
        showing.onDidChangeModel(() => {
          if (showing.getModel() !== arrived) {
            takeDownPaint();
          }
        }),
        showing.onDidDispose(() => takeDownPaint()),
      );
    }
    changePaint = { model: arrived, ids: arrived.deltaDecorations([], paint), editor: showing ?? null, zones: zoneIds, disposables };
    return { added, removed };
  };

  changesPane = new ChangesPane(
    document.querySelector("#changes") as HTMLElement,
    (args) => bridge.requestChanges(args),
    // The tree's own list of open files, and the one being looked at as the one to start on.
    // A file that closes leaves this list, which is what makes its changes drop out of the pane.
    () => ({
      names: (shell?.currentProjects() ?? []).map((one) => one.name),
      current: workspace.activeDocument()?.project ?? null,
    }),
    highlightChanges);

  // The host's tap on the shoulder when it records a change. It does NOT make the pane re-read -
  // the pane's counts are whole-text comparisons and are never taken on the write path - it only
  // lets the pane say that what it is showing has been overtaken.
  bridge.changesStamped = (stamp) => changesPane?.stamped(stamp);

  // The Source Control pane: the same pull shape as the Changes pane, over git. Its Blame
  // button presses the editor layer's own toggle for the module on screen, so the button and
  // the context menu item and the api's act are one action.
  scmPane = new ScmPane(
    document.querySelector("#scm") as HTMLElement,
    (args, body) => bridge.requestScm(args, body),
    () => ({
      names: (shell?.currentProjects() ?? []).map((one) => one.name),
      current: workspace.activeDocument()?.project ?? null,
    }),
    {
      toggle: () => {
        const model = workspace.activeEditor().getModel();
        return model ? blame.toggle(model) : false;
      },
      on: () => {
        const model = workspace.activeEditor().getModel();
        return model ? blame.blameOn(model).on : false;
      },
    });
  blame.onChanged = () => scmPane?.blameChanged();
  blame.onError = (message) => scmPane?.blameFailed(message);

  // The host's tap when the folder or the repository moved: a save exported, a commit landed,
  // a branch changed, a file was edited from outside. The pane and the blame layer follow a
  // moment later; neither is re-read on the write path.
  bridge.scmStamped = (stamp) => {
    scmPane?.stamped(stamp);
    blame.stamped();
  };

  bridge.powerQueryStamped = (stamp) => {
    if (stamp <= pqStore.getLastStamp()) return;
    void refreshPowerQueryList();
  };

  let lastReportedPqDirty = false;
  pqStore.onChanged((reason) => {
    if (reason !== "draft" && reason !== "snapshot") return;
    const dirty = pqStore.hasAnyDirtyDrafts();
    if (dirty !== lastReportedPqDirty) {
      lastReportedPqDirty = dirty;
      bridge.notifyPowerQueryDirtyState(dirty);
    }
  });

  let pqSaveInFlight = false;
  bridge.powerQueryApplySaveRequested = (_queryName, requestedProject) => {
    if (pqSaveInFlight) {
      return;
    }
    pqSaveInFlight = true;
    void (async () => {
      try {
        const modalProject = pqModal.isOpen() ? pqModal.state().project : null;
        if (pqModal.isOpen()) {
          const modalOk = await pqModal.applyCurrent();
          if (!modalOk) return;
        }
        // Wait for any in-flight Apply button write before inspecting remaining dirty drafts.
        await pqApplyQueue;
        const targetProject = modalProject ?? requestedProject ?? workspace.activeDocument()?.project ?? null;
        const dirtyDrafts = pqStore.listDirtyDrafts().filter(
          (item) => !targetProject || namesTheSameProject(item.project, targetProject),
        );
        for (const item of dirtyDrafts) {
          const ok = await applyPowerQueryTabDraft(item.project, item.queryName, false);
          if (!ok) return;
        }
        bridge.runCommand({
          id: "saveOnly",
          target: "host",
          icon: "",
          label: "Save",
          ...(targetProject ? { project: targetProject } : {}),
        });
      } finally {
        pqSaveInFlight = false;
      }
    })();
  };

  // Pick up external Power Query edits (e.g. from Excel's native Power Query Editor) when VBE regains focus.
  // Defer past the focusing click gesture (250ms) so the refresh never races with a click on a tree item.
  let lastPqFocusRefresh = 0;
  let pqFocusRefreshTimer: ReturnType<typeof setTimeout> | undefined;
  window.addEventListener("focus", () => {
    if (!pqStore.isSupported() || pqModal.isOpen()) return;
    const now = Date.now();
    if (now - lastPqFocusRefresh < 2500) return;
    lastPqFocusRefresh = now;
    clearTimeout(pqFocusRefreshTimer);
    pqFocusRefreshTimer = setTimeout(() => {
      if (!pqStore.isSupported() || pqModal.isOpen()) return;
      void refreshPowerQueryList();
    }, 250);
  });

  bridge.onEngineReady = () => {
    if (pqStore.isSupported()) {
      analyzeWorkbookPowerQueriesWithEngine(pqStore.getSnapshot());
    }
  };

  bridge.onPowerQueryTextChanged = (queryName, project, model) => {
    if (suppressPqCodeEcho) return;
    const proj = pqStore.canonicalProject(project ?? pqStore.getSnapshot().workbooks[0]?.display ?? "");
    if (!proj) return;
    const dirty = pqStore.setDraft(proj, queryName, model.getValue());
    workspace.setFaceDirty({ module: queryName, project: proj, face: POWER_QUERY_FACE }, dirty);
    const timerKey = `${proj.toLowerCase()}\0${queryName.toLowerCase()}`;
    const prevTimer = pqDiagTimers.get(timerKey);
    if (prevTimer !== undefined) clearTimeout(prevTimer);
    pqDiagTimers.set(
      timerKey,
      setTimeout(() => {
        pqDiagTimers.delete(timerKey);
        if (model.isDisposed()) return;
        analyzePowerQueryWithEngine(proj, queryName, model.getValue());
        scheduleOutlineRefresh();
      }, 180),
    );
  };

  const openQuickPqPrompt = (
    title: string,
    label: string,
    initialValue: string,
    confirmText: string,
    onSubmit: (value: string) => Promise<void>,
  ): void => {
    const dlg = openModal({ backdropId: "pq-prompt-backdrop", cardId: "pq-prompt", label: title });
    const head = document.createElement("div");
    head.className = "modal-head";
    const h = document.createElement("h2");
    h.className = "modal-title";
    h.textContent = title;
    head.appendChild(h);

    const body = document.createElement("div");
    body.className = "pq-prompt-body";
    const lbl = document.createElement("label");
    lbl.textContent = label;
    lbl.htmlFor = "pq-prompt-input";
    const input = document.createElement("input");
    input.id = "pq-prompt-input";
    input.type = "text";
    input.className = "modal-text-input";
    input.value = initialValue;
    body.append(lbl, input);

    const buttons = document.createElement("div");
    buttons.className = "modal-buttons";
    const cancel = document.createElement("button");
    cancel.type = "button";
    cancel.className = "modal-button";
    cancel.textContent = "Cancel";
    cancel.addEventListener("click", () => dlg.dismiss());
    const ok = document.createElement("button");
    ok.type = "button";
    ok.className = "modal-button primary";
    ok.textContent = confirmText;
    const submit = async (): Promise<void> => {
      dlg.dismiss();
      try {
        await onSubmit(input.value);
      } catch (err) {
        const message = err instanceof Error ? err.message : String(err);
        shell?.notify(`${title} failed: ${message}`);
      }
    };
    ok.addEventListener("click", () => { void submit(); });
    input.addEventListener("keydown", (e) => {
      if (e.key === "Enter") {
        e.preventDefault();
        void submit();
      }
    });
    buttons.append(cancel, ok);
    dlg.card.append(head, body, buttons);
    input.focus();
    input.select();
  };

  const uniquePqName = (project: string, base: string): string => {
    const wb = pqStore.findWorkbook(project);
    const existing = new Set((wb?.queries ?? []).map((q) => q.name.toLowerCase()));
    if (!existing.has(base.toLowerCase())) return base;
    const stem = base.replace(/\d+$/, "");
    let n = 1;
    while (existing.has(`${stem}${n}`.toLowerCase())) n++;
    return `${stem}${n}`;
  };

  const promptNewPowerQuery = (project: string): void => {
    const defName = uniquePqName(project, "Query1");
    openQuickPqPrompt("New Power Query", "Query name", defName, "Create", async (raw) => {
      const name = raw.trim();
      if (!name) return;
      const reply = await pqCreateQuery(project, name, "let\r\n    Source = \"\"\r\nin\r\n    Source", "");
      shell?.notify(reply.ok ? (reply.detail ?? `Created '${name}'.`) : (reply.refusal ?? "Create failed."));
      if (reply.ok) openPowerQueryCodeTab(project, name);
    });
  };

  shell.setPowerQueryStore(pqStore, {
    openCode: (project, queryName, line) => openPowerQueryCodeTab(project, queryName, line),
    openModal: (project, queryName) => pqModal.open({ project, queryName }),
    newQuery: (project) => promptNewPowerQuery(project),
    sectionContext: (project, x, y) => {
      showContextMenu(x, y, [
        { label: "Open Power Query Explorer & Editor...", run: () => pqModal.open({ project }) },
        {},
        {
          label: "New Blank Query...",
          run: () => {
            const defName = uniquePqName(project, "Query1");
            openQuickPqPrompt("New Power Query", "Query name", defName, "Create", async (raw) => {
              const name = raw.trim();
              if (!name) return;
              const reply = await pqCreateQuery(project, name, "let\r\n    Source = \"\"\r\nin\r\n    Source", "");
              shell?.notify(reply.ok ? (reply.detail ?? `Created '${name}'.`) : (reply.refusal ?? "Create failed."));
              if (reply.ok) openPowerQueryCodeTab(project, name);
            });
          },
        },
        {
          label: "New Parameter...",
          run: () => {
            const defName = uniquePqName(project, "Param1");
            openQuickPqPrompt("New Power Query Parameter", "Parameter name", defName, "Create", async (raw) => {
              const name = raw.trim();
              if (!name) return;
              const formula = "\"Value\" meta [IsParameterQuery=true, Type=\"Text\", IsParameterQueryRequired=true]";
              const reply = await pqCreateQuery(project, name, formula, "Power Query parameter.");
              shell?.notify(reply.ok ? (reply.detail ?? `Created '${name}'.`) : (reply.refusal ?? "Create failed."));
              if (reply.ok) openPowerQueryCodeTab(project, name);
            });
          },
        },
        {
          label: "New Function...",
          run: () => {
            const defName = uniquePqName(project, "fnCustom1");
            openQuickPqPrompt("New Power Query Function", "Function name", defName, "Create", async (raw) => {
              const name = raw.trim();
              if (!name) return;
              const formula = "(input as text) as text =>\r\nlet\r\n    Result = Text.Trim(input)\r\nin\r\n    Result";
              const reply = await pqCreateQuery(project, name, formula, "Custom Power Query M function.");
              shell?.notify(reply.ok ? (reply.detail ?? `Created '${name}'.`) : (reply.refusal ?? "Create failed."));
              if (reply.ok) openPowerQueryCodeTab(project, name);
            });
          },
        },
        {},
        {
          label: "Refresh All Queries",
          run: () => {
            shell?.notify(`Refreshing all queries in ${project}...`);
            void pqRefreshAll(project).then((reply) => {
              shell?.notify(reply.ok ? (reply.detail ?? "Refreshed all queries.") : (reply.refusal ?? "RefreshAll failed."));
            });
          },
        },
        {
          label: "Reload from Excel",
          run: () => { void refreshPowerQueryList(); },
        },
      ]);
    },
    queryContext: (project, queryName, x, y) => {
      const found = pqStore.findQuery(project, queryName);
      showContextMenu(x, y, [
        { label: "Open in Code View", run: () => openPowerQueryCodeTab(project, queryName) },
        { label: "Open in Power Query Workbench...", run: () => pqModal.open({ project, queryName }) },
        {},
        {
          label: "Refresh Query",
          run: () => {
            shell?.notify(`Refreshing '${queryName}'...`);
            void pqRefreshQuery(project, queryName).then((reply) => {
              shell?.notify(reply.ok ? (reply.detail ?? `Refreshed '${queryName}'.`) : (reply.refusal ?? "Refresh failed."));
            });
          },
        },
        {
          label: "Rename Query...",
          run: () => {
            openQuickPqPrompt("Rename Power Query", "New name (references in other queries will be updated)", queryName, "Rename", async (raw) => {
              const newName = raw.trim();
              if (!newName || newName === queryName) return;
              const wb = pqStore.findWorkbook(project);
              const draft = pqStore.getDraft(project, queryName);
              const currentFormula = pqStore.getEffectiveFormula(project, queryName);
              const selfRewritten = rewriteQueryReferences(currentFormula, queryName, newName);
              const formulaToSave = selfRewritten.count > 0 ? selfRewritten.formula : currentFormula;

              const relatedUpdates: { name: string; formula: string }[] = [];
              for (const other of wb?.queries ?? []) {
                if (other.name === queryName) continue;
                const rewritten = rewriteQueryReferences(pqStore.getEffectiveFormula(project, other.name), queryName, newName);
                if (rewritten.count > 0) {
                  relatedUpdates.push({ name: other.name, formula: rewritten.formula });
                }
              }
              const canonProj = pqStore.canonicalProject(project);
              const hadOpenTab = documents.get(queryName, canonProj, POWER_QUERY_FACE) !== null;
              const reply = await pqUpdateQuery(canonProj, queryName, {
                newName,
                ...(draft?.dirty || selfRewritten.count > 0 ? { formula: formulaToSave } : {}),
                ...(draft ? { description: draft.description } : {}),
                ...(relatedUpdates.length > 0 ? { relatedUpdates } : {}),
              });
              if (reply.ok) {
                clearPqDiagTimer(canonProj, queryName);
                pqStore.clearDraft(canonProj, queryName);
                for (const dep of relatedUpdates) {
                  clearPqDiagTimer(canonProj, dep.name);
                  pqStore.clearDraft(canonProj, dep.name);
                  syncOpenCodeModel(canonProj, dep.name, dep.formula);
                }
                syncOpenCodeModel(canonProj, newName, formulaToSave);
                if (hadOpenTab && newName !== queryName) {
                  openPowerQueryCodeTab(canonProj, newName);
                }
              }
              shell?.notify(reply.ok ? (reply.detail ?? `Renamed '${queryName}' to '${newName}'.`) : (reply.refusal ?? "Rename failed."));
            });
          },
        },
        {
          label: "Edit Description...",
          run: () => {
            openQuickPqPrompt("Query Description", `Description for ${queryName}`, found?.query.description ?? "", "Save", async (desc) => {
              const reply = await pqUpdateQuery(project, queryName, { description: desc });
              shell?.notify(reply.ok ? `Updated description for '${queryName}'.` : (reply.refusal ?? "Update failed."));
            });
          },
        },
        {
          label: "Duplicate Query",
          run: () => {
            const copyName = uniquePqName(project, `${queryName}_Copy`);
            const formula = pqStore.getEffectiveFormula(project, queryName);
            void pqCreateQuery(project, copyName, formula, found?.query.description ?? "").then((reply) => {
              shell?.notify(reply.ok ? `Duplicated '${queryName}' as '${copyName}'.` : (reply.refusal ?? "Duplicate failed."));
              if (reply.ok) openPowerQueryCodeTab(project, copyName);
            });
          },
        },
        {
          label: "Copy M Formula",
          run: () => {
            void navigator.clipboard?.writeText(pqStore.getEffectiveFormula(project, queryName)).catch(() => {});
            shell?.notify(`Copied M formula for '${queryName}'.`);
          },
        },
        {
          label: "Save to Library...",
          run: () => codeLibrary.saveToLibrary("pq", queryName, pqStore.getEffectiveFormula(project, queryName), found?.query.description ?? "", project),
        },
        {
          label: "Find All References",
          run: () => {
            const wb = pqStore.findWorkbook(project);
            if (!wb) return;
            const refs = findQueryReferences(
              wb.queries.map((q) => ({ name: q.name, formula: pqStore.getEffectiveFormula(project, q.name) })),
              queryName,
            );
            openReferencesDialog(
              queryName,
              refs.map((r) => ({
                module: r.queryName,
                project,
                line: r.line,
                column: r.column,
                length: r.end - r.start,
                preview: r.preview,
              })),
              { navigate: (mod, line) => openPowerQueryCodeTab(project, mod, line) },
            );
          },
        },
        {},
        {
          label: "Delete Query...",
          run: () => {
            void confirmDeletePowerQuery(pqStore, project, queryName).then((choice) => {
              if (!choice.confirmed) return;
              void pqDeleteQuery(project, queryName, choice.deleteConnection).then((reply) => {
                shell?.notify(reply.ok ? (reply.detail ?? `Deleted '${queryName}'.`) : (reply.refusal ?? "Delete failed."));
              });
            });
          },
        },
      ]);
    },
  });

  // DEFINED NAMES in the Explorer: open, make, rename, comment, delete. Every change goes to Excel
  // and the workbook's names come back with the answer, so the tree is never a step behind.
  const applyNamesReply = (raw: Record<string, unknown>, fallback: string): NamesMutationReply => {
    const reply = raw as unknown as NamesMutationReply;
    if (reply?.workbook) {
      nameStore.replaceWorkbook(reply.workbook);
    }
    shell?.notify(reply?.ok ? (reply.detail ?? fallback) : (reply?.refusal ?? `${fallback} failed.`));
    return reply;
  };

  const uniqueName = (project: string, base: string): string => {
    const taken = new Set((nameStore.findWorkbook(project)?.names ?? []).map((one) => one.fullName.toLowerCase()));
    if (!taken.has(base.toLowerCase())) return base;
    const stem = base.replace(/\d+$/, "");
    let n = 1;
    while (taken.has(`${stem}${n}`.toLowerCase())) n++;
    return `${stem}${n}`;
  };

  const promptNewName = (project: string, lambda: boolean): void => {
    const suggested = uniqueName(project, lambda ? "MyFunction1" : "Name1");
    openQuickPqPrompt(
      lambda ? "New LAMBDA Function" : "New Name",
      "Name (Sheet1!Name for a name that belongs to one sheet)",
      suggested,
      "Define",
      async (raw) => {
        const asked = raw.trim();
        if (!asked) return;
        const refersTo = lambda ? "=LAMBDA(x,\n    x\n)" : "=0";
        const reply = applyNamesReply(
          await bridge.requestNames({ action: "add", project }, JSON.stringify({ name: asked, refersTo })),
          `Defined '${asked}'`);
        if (!reply?.ok) void refreshNamesList();
      },
    );
  };

  const renameName = (project: string, fullName: string): void => {
    const found = nameStore.findName(project, fullName);
    openQuickPqPrompt("Rename Name", "New name", found?.name ?? fullName, "Rename", async (raw) => {
      const asked = raw.trim();
      if (!asked || asked === (found?.name ?? fullName)) return;
      const reply = applyNamesReply(
        await bridge.requestNames({ action: "update", project, name: fullName }, JSON.stringify({ newName: asked })),
        `Renamed '${fullName}'`);
      if (reply?.ok && reply.newName) {
        nameStore.renameDraft(project, fullName, reply.newName);
        reportNamesDirty();
      }
    });
  };

  const editNameComment = (project: string, fullName: string): void => {
    const found = nameStore.findName(project, fullName);
    openQuickPqPrompt("Name Comment", `Comment on ${fullName}`, found?.comment ?? "", "Apply", async (raw) => {
      applyNamesReply(
        await bridge.requestNames({ action: "update", project, name: fullName }, JSON.stringify({ comment: raw })),
        `Commented '${fullName}'`);
    });
  };

  const deleteName = (project: string, fullName: string): void => {
    void confirmDeleteName(fullName, project).then(async (confirmed) => {
      if (!confirmed) return;
      nameStore.clearDraft(project, fullName);
      reportNamesDirty();
      applyNamesReply(await bridge.requestNames({ action: "delete", project, name: fullName }), `Deleted '${fullName}'`);
    });
  };

  shell.setNameStore(nameStore, {
    openName: (project, fullName) => openNameTab(project, fullName),
    newName: (project) => promptNewName(project, false),
    nameContext: (project, fullName, x, y) => {
      const found = nameStore.findName(project, fullName);
      const dirty = nameStore.isDirty(project, fullName);
      showContextMenu(x, y, [
        { label: "Open", run: () => openNameTab(project, fullName) },
        { label: "Apply to Excel", enabled: dirty, run: () => { void applyNameDraft(project, fullName); } },
        { label: "Discard Changes", enabled: dirty, run: () => discardNameDraft(project, fullName) },
        {},
        { label: "Rename...", run: () => renameName(project, fullName) },
        { label: "Edit Comment...", run: () => editNameComment(project, fullName) },
        {},
        { label: "Copy Name", run: () => { void navigator.clipboard?.writeText(found?.name ?? fullName).catch(() => {}); } },
        { label: "Copy Definition", run: () => { void navigator.clipboard?.writeText(found?.refersTo ?? "").catch(() => {}); } },
        { label: "Save to Library...", enabled: !!found, run: () => codeLibrary.saveToLibrary("name", found?.name ?? fullName, nameStore.getEffective(project, fullName), found?.comment ?? "", project) },
        {},
        { label: "Delete...", run: () => deleteName(project, fullName) },
      ]);
    },
    sectionContext: (project, x, y) => {
      showContextMenu(x, y, [
        { label: "New Name...", run: () => promptNewName(project, false) },
        { label: "New LAMBDA Function...", run: () => promptNewName(project, true) },
        {},
        { label: "Reload Names from Excel", run: () => { void refreshNamesList().then(() => shell?.notify("Reloaded the names from Excel.")); } },
      ]);
    },
  });

  shell.setPythonStore(pythonCells.store, pythonCells.explorerHandlers());
  bridge.onPythonTextChanged = (fullName, project, model) => pythonCells.onTextChanged(fullName, project, model);
  shell.setRibbonStore(ribbonEditor.store, ribbonEditor.explorerHandlers());
  bridge.onRibbonTextChanged = (fullName, project, model) => ribbonEditor.onTextChanged(fullName, project, model);
  shell.setDaxStore(daxEditor.store, daxEditor.explorerHandlers());
  bridge.onDaxTextChanged = (fullName, project, model) => daxEditor.onTextChanged(fullName, project, model);
  shell.setMdxStore(mdxEditor.store, mdxEditor.explorerHandlers());
  bridge.onMdxTextChanged = (fullName, project, model) => mdxEditor.onTextChanged(fullName, project, model);
  shell.setScriptStore(officeScripts.store, officeScripts.explorerHandlers());
  bridge.onScriptTextChanged = (fullName, model) => officeScripts.onTextChanged(fullName, model);
  shell.setLibraryStore(codeLibrary.store, codeLibrary.explorerHandlers());
  bridge.onLibraryTextChanged = (fullName, model) => codeLibrary.onTextChanged(fullName, model);

  bridge.onNameTextChanged = (fullName, project, model) => {
    if (suppressNameEcho) return;
    const canon = nameStore.canonicalProject(project ?? "");
    if (!canon) return;
    const dirty = nameStore.setDraft(canon, fullName, model.getValue());
    workspace.setFaceDirty({ module: fullName, project: canon, face: NAME_FACE }, dirty);
    reportNamesDirty();
  };

  // Ctrl+S with definitions typed: each goes to Excel, then the workbook saves. A definition Excel
  // refuses stops the save, so nobody is told "saved" over an edit that is still only in the tab.
  bridge.namesApplySaveRequested = () => {
    void (async () => {
      let saveProject: string | undefined;
      for (const pending of nameStore.dirtyNames()) {
        if (!(await applyNameDraft(pending.project, pending.fullName))) {
          return;
        }
        saveProject ??= pending.project;
      }
      const python = await pythonCells.applyAll();
      if (!python.ok) {
        return;
      }
      saveProject ??= python.project;
      if (!(await officeScripts.applyAll())) {
        return;
      }
      if (!(await codeLibrary.applyAll())) {
        return;
      }
      // Measures go into the Data Model, which the workbook's save then keeps.
      const daxProject = daxEditor.store.dirtyWorkbooks()[0];
      if (!(await daxEditor.applyAll())) {
        return;
      }
      saveProject ??= daxProject;
      // Sets go into their PivotTables, which the workbook's save then keeps.
      const mdxProject = mdxEditor.store.dirtyWorkbooks()[0];
      if (!(await mdxEditor.applyAll())) {
        return;
      }
      saveProject ??= mdxProject;
      // Last: applying a ribbon saves its workbook (with the names and cells just applied),
      // closes it and opens it again.
      if (!(await ribbonEditor.applyAll())) {
        return;
      }
      const active = workspace?.activeDocument();
      // Scripts are files and the library a database, saved already, and a ribbon's workbook
      // was saved by its apply: the workbook saves only for what belongs to one.
      const detached = active !== undefined && active !== null && (isScriptFace(active) || isLibraryFace(active) || isRibbonFace(active));
      if (detached && !saveProject) {
        return;
      }
      const project = active && isItemFace(active) && !detached && active.project ? active.project : saveProject;
      bridge.runCommand({ id: "saveOnly", target: "host", icon: "", label: "Save", ...(project ? { project } : {}) });
    })();
  };

  // Completion inside a definition offers the same workbook's other names.
  setFormulaNameSuggestions((model) => {
    const id = documents.idOf(model);
    const wb = id ? nameStore.findWorkbook(id.project) : undefined;
    if (!wb) return [];
    return wb.names
      .filter((one) => one.fullName !== id?.module)
      .map((one) => ({
        name: one.name,
        detail: one.scope ? `${one.kind}, ${one.scope} only` : one.kind,
        documentation: one.comment ? `${one.refersTo}\n\n${one.comment}` : one.refersTo,
      }));
  });

  // Names changed in Excel's own Name Manager show up when this window comes back into focus.
  let lastNamesFocusRefresh = 0;
  window.addEventListener("focus", () => {
    if (!nameStore.isSupported()) return;
    const now = Date.now();
    if (now - lastNamesFocusRefresh < 2500) return;
    lastNamesFocusRefresh = now;
    setTimeout(() => { void refreshNamesList(); void pythonCells.refresh(); void ribbonEditor.refresh(); void daxEditor.refresh(); void mdxEditor.refresh(); void officeScripts.refresh(); void codeLibrary.refresh(); }, 250);
  });
  let lastNamesProjectsKey: string | null = null;

  let outlineSeq = 0;
  let outlineRefreshTimer: ReturnType<typeof setTimeout> | undefined;
  let outlineModule: string | null = null;
  let outlineProject: string | null = null;
  let outlineFace: string | null = null;

  function refreshOutlineNow(force = false): void {
    clearTimeout(outlineRefreshTimer);
    const mod = outlineModule;
    const proj = outlineProject;
    const face = outlineFace;
    if (!mod) {
      shell?.setOutline(null, null, [], undefined, null);
      return;
    }
    if (!force && !shell?.isOutlineVisible()) {
      return;
    }
    if (face === POWER_QUERY_FACE) {
      const model = documents.get(mod, proj, POWER_QUERY_FACE);
      if (model) {
        const analysis = getModelMParse(model);
        const pos = workspace.activeEditor().getPosition();
        shell?.setOutline(mod, proj, toExplorerOutline(analysis.outline), pos?.lineNumber, POWER_QUERY_FACE);
      } else if (proj) {
        const analysis = pqStore.getAnalysis(proj, mod);
        shell?.setOutline(mod, proj, toExplorerOutline(analysis.outline), undefined, POWER_QUERY_FACE);
      } else {
        shell?.setOutline(mod, proj, [], undefined, POWER_QUERY_FACE);
      }
      return;
    }
    const seq = ++outlineSeq;
    void bridge.requestOutlineSymbols(mod, proj ?? undefined).then((symbols) => {
      if (seq !== outlineSeq || mod !== outlineModule || proj !== outlineProject || face !== outlineFace || !symbols) {
        return;
      }
      const pos = workspace.activeEditor().getPosition();
      shell?.setOutline(mod, proj, symbols, pos?.lineNumber, null);
    });
  }

  function scheduleOutlineRefresh(): void {
    if (!shell?.isOutlineVisible()) {
      return;
    }
    clearTimeout(outlineRefreshTimer);
    outlineRefreshTimer = setTimeout(() => refreshOutlineNow(false), 250);
  }

  // Both panes' Current Module scope follows the same tab, and the shell is where every road
  // to a changed active module already meets - the host's own setActive and the workspace's
  // tab activation both land there. The Blame button follows the tab too, since it says whether
  // blame is on for the module NOW on screen.
  shell.activeModuleChanged = (module, project, face) => {
    outlineModule = module;
    outlineProject = project;
    outlineFace = face ?? null;
    refreshOutlineNow(false);
    const vbaMod = face === POWER_QUERY_FACE ? null : module;
    const vbaProj = face === POWER_QUERY_FACE ? null : project;
    testsPane?.setActiveModule(vbaMod, vbaProj);
    tagsPane?.setActiveModule(vbaMod, vbaProj);
    scmPane?.blameChanged();
  };
  // Single-assignment callbacks: a third subscriber chains rather than replaces.
  shell.projectsChanged = () => {
    changesPane?.filesChanged();
    scmPane?.filesChanged();
    tagsPane?.filesChanged();
    const open = shell?.currentProjects() ?? [];
    const pqProjectsKey = open.map((p) => p.name.toLowerCase()).sort().join("\0");
    if (
      lastPqProjectsKey === null
      || ((pqStore.isSupported() || !pqStore.getSnapshot().host) && pqProjectsKey !== lastPqProjectsKey)
    ) {
      lastPqProjectsKey = pqProjectsKey;
      void refreshPowerQueryList();
    }
    if (pqProjectsKey !== lastNamesProjectsKey) {
      lastNamesProjectsKey = pqProjectsKey;
      void refreshNamesList();
      void pythonCells.refresh();
      void ribbonEditor.refresh();
      void daxEditor.refresh();
      void mdxEditor.refresh();
      void officeScripts.refresh();
      void codeLibrary.refresh();
    }
    // Before the pane draws: the marks of a file that closed, or of a module removed or renamed.
    const moduleExists = (projectKey: string, module: string): boolean => {
      const project = open.find((one) => namesTheSameProject(one.name, projectKey));
      return project !== undefined
        && (project.locked === true
          || project.components.some((one) => one.name.toLowerCase() === module.toLowerCase()));
    };
    bookmarks.prune(moduleExists);
    blame.prune(moduleExists);
    bridge.pruneMarkers(moduleExists);
    bookmarksPane.render();
  };

  // Asked once at boot, so a pane restored open by the saved layout holds its state - the
  // support chip included - without waiting for a run, a press, or the first analysis pass
  // to land (the owner: "doesn't show until test is run"). A boot before any project is open
  // answers nothing, and auto-rediscovery corrects the picture at the first pass.
  bridge.testsAction("refresh");
  bridge.requestTags(false);

  // Ctrl+W closes the active group's active tab from anywhere in the surface. The host's key
  /*
   * NO SURFACE FALLS THROUGH TO THE BROWSER'S OWN CONTEXT MENU.
   *
   * This page is an EDITOR, and the menu the host would otherwise show offers Back, Refresh,
   * Save as, Print, Send tab to your devices and Inspect. Refresh and Back throw the developer
   * out of what they were doing; the rest are meaningless here. It surfaced on the empty end of a
   * tab strip (the owner, 2026-08-18) and the same hole was open on every surface that had not
   * thought to write a handler - a panel's background, a status bar, the gap between two docks.
   *
   * ONE BACKSTOP RATHER THAN A HANDLER PER SURFACE. Every place with something to offer already
   * calls preventDefault and shows its own menu, and this runs after them on the way up; it does
   * not replace them, it catches everything they do not claim. A surface that grows a menu later
   * needs nothing from here.
   *
   * A TEXT FIELD IS NOT AN EXCEPTION, though it was for one build. The thought was that the
   * browser's menu at least carries Cut, Copy and Paste - and then the owner right-clicked a
   * Properties value and got Emoji, IMPORT PASSWORDS, Writing direction, Send tab to your devices
   * and Inspect above them. A password importer in a VBA editor is not a convenience. So the
   * field gets the four items it actually needs, ours, and nothing else.
   *
   * Paste is the only one that cannot be done with `execCommand`, which browsers block for
   * reading: it goes through `navigator.clipboard.readText`, measured working in this host before
   * being offered, and says so rather than failing silently if it is ever refused. The text is
   * put in through `setRangeText` and an `input` event, because the row's own listener is what
   * commits a property edit - inserting the characters without it would show a value the model
   * never heard about.
   *
   * Monaco is a real exception and needs nothing: it brings its own menu and claims the event
   * before this ever runs.
   */
  const NON_TEXT_INPUT_TYPES = new Set([
    "checkbox", "radio", "button", "submit", "reset", "range", "color", "file", "hidden", "image",
  ]);
  const supportsSelectionRange = (field: HTMLInputElement | HTMLTextAreaElement): boolean =>
    field instanceof HTMLTextAreaElement || (field.type !== "number" && field.type !== "email");

  document.addEventListener("contextmenu", (event) => {
    if (event.defaultPrevented) {
      return;
    }

    const field = (event.target as HTMLElement | null)
      ?.closest<HTMLInputElement | HTMLTextAreaElement>("input, textarea");
    // Read-only text fields (such as the agent prompt preview) keep the native Copy/Select All menu.
    if (field && !field.disabled && field.readOnly) {
      return;
    }

    event.preventDefault();
    if (!field || field.disabled) {
      return;
    }
    if (field instanceof HTMLInputElement && NON_TEXT_INPUT_TYPES.has(field.type.toLowerCase())) {
      return;
    }

    const canSelectRange = supportsSelectionRange(field);
    const has = canSelectRange
      ? field.selectionStart !== field.selectionEnd
      : (window.getSelection()?.toString().length ?? 0) > 0 || field.value.length > 0;
    const run = (command: string): void => {
      field.focus();
      document.execCommand(command);
    };

    showContextMenu(event.clientX, event.clientY, [
      { label: "Undo", run: () => { run("undo"); } },
      {},
      { label: "Cut", enabled: has, run: () => { run("cut"); } },
      { label: "Copy", enabled: has, run: () => { run("copy"); } },
      {
        label: "Paste",
        run: () => {
          field.focus();
          navigator.clipboard.readText().then((text) => {
            if (canSelectRange) {
              const from = field.selectionStart ?? field.value.length;
              const to = field.selectionEnd ?? from;
              field.setRangeText(text, from, to, "end");
            } else if (!document.execCommand("insertText", false, text)) {
              field.value = text;
            }
            field.dispatchEvent(new Event("input", { bubbles: true }));
          }, () => {
            shell?.notify("Paste from the menu is blocked here. Use Ctrl+V.");
          });
        },
      },
      {},
      { label: "Select All", run: () => { run("selectAll"); } },
    ]);
  });

  // hook claims it first when it is listening; this is the page's own answer for every moment
  // it is not, so the shortcut never depends on which corner of the surface has focus.
  document.addEventListener("keydown", (event) => {
    // Ctrl+P opens/toggles Quick Open and always blocks the browser's Print dialog, even when a
    // modal is open. Stop propagation so Monaco's bubble-phase keybinding service never double-fires.
    if (event.ctrlKey && !event.altKey && !event.shiftKey && event.code === "KeyP") {
      event.preventDefault();
      event.stopPropagation();
      if (shell && (!hasOpenModal() || isQuickOpenOpen())) {
        openQuickOpen();
      }
      return;
    }

    if (hasOpenModal() || !event.ctrlKey || event.altKey) {
      return;
    }

    // Ctrl+Shift+T reopens the most recently closed tab (skipping deleted PQ queries and modules).
    if (event.shiftKey && event.code === "KeyT") {
      const last = workspace.popClosedTab();
      if (last) {
        event.preventDefault();
        workspace.handlers.activate(last);
      }
      return;
    }

    if (event.shiftKey) {
      return;
    }

    // Ctrl+\ splits, the studio's own key for it.
    if (event.code === "Backslash") {
      event.preventDefault();
      workspace.splitActive("right");
      return;
    }

    if (event.code !== "KeyW" && event.code !== "F4") {
      return;
    }

    event.preventDefault();
    workspace.closeActive();
  }, { capture: true });

  // Reachable from a devtools console, which is how the page half of a host defect gets isolated
  // from the transport half.
  (globalThis as { xlideBridge?: EditorBridge }).xlideBridge = bridge;

  // Back from Excel: a sheet tab renamed there shows in the explorer now (#98). Once per return.
  window.addEventListener("focus", () => bridge.surfaceFocused());


  // Tools > Options routes here from the host: the native Options dialog is superseded, and
  // the product's settings are where the choices that matter live.
  bridge.openSettings = () =>
    openSettingsDialog((key, value) => bridge.changeSetting(key, value), () => workspace.activeEditor().focus());

  // The update dialog's one way out: its buttons post to the host through here.
  installUpdateHandlers({ act: (action) => bridge.update(action) });

  // Completions come from the host's engine: the analyzer that verified the Excel object model
  // decides what a receiver offers, and the page only renders the answer. Triggered on the dot
  // for member access, and by ordinary typing for identifiers and keywords.
  //
  // Engine requests are offset-only against the HOST-ACTIVE module (decision 12), so every
  // provider answers only for its model. A background group's model gets no engine answers -
  // honest, where an answer computed against the wrong module's text would not be.
  const completionProvider: monaco.languages.CompletionItemProvider = {
    triggerCharacters: [".", ",", "(", "=", " ", "+"],
    provideCompletionItems: async (model, position, context, token) => {
      const immediate = isImmediateModel(model);
      if (!immediate && model !== bridge.hostActiveModel()) {
        return { suggestions: [] };
      }

      const triggerCharacter = context.triggerKind === monaco.languages.CompletionTriggerKind.TriggerCharacter
        ? context.triggerCharacter
        : undefined;
      if (triggerCharacter) {
        const linePrefix = model.getLineContent(position.lineNumber).slice(0, position.column - 1);
        if (shouldSkipAutoTrigger(linePrefix, triggerCharacter)) {
          return { suggestions: [] };
        }
      }

      const version = model.getVersionId();
      // The Immediate entry line is answered in the scope it will run in (#97).
      const items = immediate
        ? await bridge.requestImmediateCompletions(model.getValue(), model.getOffsetAt(position), triggerCharacter)
        : await bridge.requestCompletions(model.getOffsetAt(position), triggerCharacter);
      if (token.isCancellationRequested || model.isDisposed() || model.getVersionId() !== version) {
        return { suggestions: [] };
      }
      const range = completionRangeAt(model, position);

      // A completion that cannot be typed is not a completion - `_CodeName` under ThisWorkbook
      // inserted a line the VBE refuses outright (the owner, 2026-08-30). The page filtered on
      // the leading underscore for one day; xlide_vscode#56 then gave the model the type
      // library's own hidden attribute and the analyzer's completion declines those members
      // itself, so the convention-keyed stopgap retired in favour of the real mechanism. The
      // behaviour stays pinned in language-features.mjs: if the upstream filter ever loses its
      // data, the gate goes red rather than the menu going wrong.
      return { suggestions: items.map((item) => toSuggestion(item, range)) };
    },
  };

  monaco.languages.registerCompletionItemProvider(VBA_LANGUAGE_ID, completionProvider);
  registerTestDirectiveCompletion(VBA_LANGUAGE_ID);
  // The developer's own snippets (#256), offered beside whatever the engine answers.
  registerSnippetCompletion(VBA_LANGUAGE_ID, isImmediateModel);

  // Client-side 32-entry LRU hover cache keyed by (uri, model version, analysis epoch).
  // Cleared whenever analysis semantics move so repeated hovers over the same symbol answer in 0ms.
  const HOVER_CACHE_MAX = 32;
  let hoverAnalysisEpoch = 0;
  interface HoverCacheEntry {
    key: string;
    start: number;
    end: number;
    hover: HostHoverPayload;
  }
  const hoverCache: HoverCacheEntry[] = [];
  const lookupHoverCache = (key: string, offset: number): HostHoverPayload | undefined => {
    for (let i = 0; i < hoverCache.length; i++) {
      const entry = hoverCache[i]!;
      // Half-open [start, end) matching Monaco's exclusive end offset so adjacent operators/dots
      // at offset === entry.end never inherit the preceding token's hover.
      if (entry.key === key && offset >= entry.start && offset < entry.end) {
        if (i > 0) {
          hoverCache.splice(i, 1);
          hoverCache.unshift(entry);
        }
        return entry.hover;
      }
    }
    return undefined;
  };
  const storeHoverCache = (key: string, hover: HostHoverPayload): void => {
    if (hover.end <= hover.start) {
      return;
    }
    hoverCache.unshift({ key, start: hover.start, end: hover.end, hover });
    if (hoverCache.length > HOVER_CACHE_MAX) {
      hoverCache.length = HOVER_CACHE_MAX;
    }
  };

  // Hovers come from the same engine: the identifier under the cursor described by its
  // declaration line, its origin, and its documentation. The signature renders as VBA code, the
  // way the extension renders it.
  const hoverProvider: monaco.languages.HoverProvider = {
    provideHover: async (model, position, token) => {
      if (token.isCancellationRequested) {
        return null;
      }

      if (isImmediateModel(model)) {
        // Quick info on the entry line, from the scope the line will run in (#97). The span is
        // the host's, mapped back into the line.
        const version = model.getVersionId();
        const hover = await bridge.requestImmediateHover(model.getValue(), model.getOffsetAt(position));
        if (!hover || model.isDisposed() || token.isCancellationRequested || model.getVersionId() !== version) {
          return null;
        }
        const start = model.getPositionAt(hover.start);
        const end = model.getPositionAt(hover.end);
        const contents: monaco.IMarkdownString[] = [{ value: "```vba\n" + hover.signature + "\n```" }];
        if (hover.details.length > 0) {
          contents.push({ value: hover.details.join("  \n") });
        }
        if (hover.documentation) {
          contents.push({ value: hover.documentation });
        }
        return { range: new monaco.Range(start.lineNumber, start.column, end.lineNumber, end.column), contents };
      }

      if (model !== bridge.hostActiveModel()) {
        return null;
      }

      // What the debugger says this is worth, when execution is stopped in this module.
      //
      // First in the hover and answered even when the analyzer has nothing: while stopped, the
      // value is the thing being looked for, and a local has no declaration the analyzer would
      // describe anyway. This is the reading the Locals panel is already showing, asked about
      // one name instead of all of them.
      const word = model.getWordAtPosition(position);
      const live = word ? bridge.localValue(model, word.word) : null;

      // Client-side pre-gate: when the cursor is not on an identifier and there is no live debug
      // value, only lines with `@` (attribute/comment annotations) or `"` (macro-name strings) can
      // resolve a hover. Skip IPC on blank lines, operators, and ordinary punctuation.
      if (!word && !live) {
        const lineText = model.getLineContent(position.lineNumber);
        if (!lineText.includes("@") && !lineText.includes('"')) {
          return null;
        }
      }

      const offset = model.getOffsetAt(position);
      const version = model.getVersionId();
      const cacheKey = `${model.uri.toString()}@${version}#${hoverAnalysisEpoch}`;
      const cached = lookupHoverCache(cacheKey, offset);
      let hover: HostHoverPayload | null;
      if (cached !== undefined) {
        hover = cached;
      } else {
        hover = await bridge.requestHover(offset);
        if (model.isDisposed() || token.isCancellationRequested || model.getVersionId() !== version || model !== bridge.hostActiveModel()) {
          return null;
        }
        // Only cache non-null answers that match the current model version and analysis epoch
        // (never poison the cache with null from a timeout or superseded hover).
        const nowKey = `${model.uri.toString()}@${model.getVersionId()}#${hoverAnalysisEpoch}`;
        if (hover && nowKey === cacheKey) {
          storeHoverCache(cacheKey, hover);
        }
      }

      if (!hover) {
        return live && word
          ? {
            range: new monaco.Range(position.lineNumber, word.startColumn, position.lineNumber, word.endColumn),
            contents: [{ value: "```vba\n" + word.word + " = " + live.value + "\n```" }],
          }
          : null;
      }

      const start = model.getPositionAt(hover.start);
      const end = model.getPositionAt(hover.end);
      const contents: monaco.IMarkdownString[] = [];

      if (live && word) {
        contents.push({ value: "```vba\n" + word.word + " = " + live.value + "\n```" });
      }

      contents.push({ value: "```vba\n" + hover.signature + "\n```" });

      if (hover.details.length > 0) {
        contents.push({ value: hover.details.join("  \n") });
      }

      if (hover.documentation) {
        contents.push({ value: hover.documentation });
      }

      return {
        range: new monaco.Range(start.lineNumber, start.column, end.lineNumber, end.column),
        contents,
      };
    },
  };

  monaco.languages.registerHoverProvider(VBA_LANGUAGE_ID, hoverProvider);

  // Quick fixes. Every fix answers a finding, so the squiggles already on screen say whether
  // there can be any: no marker touching the range means no round trip, which matters because
  // the lightbulb asks again every time the caret settles.
  const TURN_OFF_RULE_COMMAND = "xlide.analysis.turnOffRule";
  const EXTRACT_METHOD_COMMAND = "xlide.refactor.extractMethod";
  const IMPLEMENT_INTERFACE_COMMAND = "xlide.refactor.implementInterface";
  const ENCAPSULATE_FIELD_COMMAND = "xlide.refactor.encapsulateField";
  const EXTRACT_VARIABLE_COMMAND = "xlide.refactor.extractVariable";
  const INLINE_VARIABLE_COMMAND = "xlide.refactor.inlineVariable";
  const MOVE_TO_MODULE_COMMAND = "xlide.refactor.moveToModule";
  const INTRODUCE_PARAMETER_COMMAND = "xlide.refactor.introduceParameter";
  /** A fix the host performs: the action's `command` and `arguments`, posted back as `hostAction`. */
  const HOST_ACTION_COMMAND = "xlide.hostAction";


  /** The codes the analyzer permits turning off, fetched once - a build-time table. */
  let offRulesMemo: Promise<Set<string>> | null = null;
  const offRules = (): Promise<Set<string>> => {
    offRulesMemo ??= bridge.requestAnalysisRules().then((answer) => {
      if (!answer) {
        // "Not yet" rather than "none": the next lightbulb asks again.
        offRulesMemo = null;
        return new Set<string>();
      }

      const set = new Set((answer.rules ?? [])
        .filter((rule) => (rule.allowed ?? []).includes("off"))
        .map((rule) => rule.code));

      // The SYNCHRONOUS copy, for the menus. A context menu builds its items in one tick and a
      // Monaco precondition is read in one tick; neither can await, so they read this and it
      // fills shortly after boot. Until then the machine-wide entries stay hidden, which errs
      // the right way - a menu item that appears late beats one that appears and cannot apply.
      turnOffableCodes = set;
      refreshRuleKeys.forEach((refresh) => refresh());
      return set;
    }).catch(() => {
      offRulesMemo = null;
      return new Set<string>();
    });
    return offRulesMemo;
  };

  /** One refactoring a caret or a selection could mean, and the entry it becomes if it applies. */
  type RefactorOffer = { candidate: HostRefactorCandidate; action: monaco.languages.CodeAction };

  /** A refactoring the lightbulb asked about and did not offer, with the planner's own reason. */
  type Withheld = { title: string; refused: string };

  /**
   * What the lightbulb shows, and beside it what it decided against. Monaco reads `actions`; the
   * dev surface's `quickFixes` act reads `withheld` as well, so the api can tell an absence that
   * was decided from a round trip that never came back.
   */
  type LightbulbList = monaco.languages.CodeActionList & { withheld: Withheld[] };

  /** Every candidate's reason when the host sends no verdicts at all. */
  const UNANSWERED = "The host did not answer, so nothing was offered that might not apply.";

  const codeActionProvider: monaco.languages.CodeActionProvider = {
    provideCodeActions: async (model, range): Promise<LightbulbList> => {
      const none: LightbulbList = { actions: [], withheld: [], dispose: () => { } };
      if (model !== bridge.hostActiveModel()) {
        return none;
      }
      const version = model.getVersionId();

      // FROM THE EDITOR'S SELECTION, not from the range this was asked over. Monaco hands a
      // provider the word or the line under a bare caret, so reading the argument offers
      // "Extract method..." in every lightbulb on the surface - beside the fix for the squiggle
      // the developer opened it for, proposing to extract a line they had not selected.
      const editor = workspace.activeEditor();
      const selection = editor.getSelection();
      const onEditor = selection !== null && model === editor.getModel();
      const selected = onEditor ? extractRange(selection) : null;

      // An `Implements` line is its own affordance: the one place a developer looks when they
      // want the members that line commits them to. A declaration line is the same for the
      // variable it declares.
      const promised = implementsOn(model, range.startLineNumber);
      const declaredField = promised ? null : fieldOn(model, range.startLineNumber);

      const markers = monaco.editor
        .getModelMarkers({ resource: model.uri, owner: MARKER_OWNER })
        .filter((marker) => monaco.Range.areIntersectingOrTouching(marker, range));

      /*
       * THE REFACTORINGS THE CARET COULD MEAN, each one a QUESTION rather than an entry.
       *
       * The shape rules below decide only what to ask: a word under the caret could be a local
       * to inline or to make a parameter, a procedure's header line a procedure to move, a
       * selection an expression or statements to extract. Whether any of them would go through
       * is the engine's answer - each refactoring's own planner, run and thrown away - asked in
       * one round trip before anything is offered. The bulb used to offer every one of them on
       * shape alone and let the refusal arrive after the choice, so it lit on `End Function` to
       * offer inlining a keyword (the owner's screenshot, 2026-09-10).
       *
       * The right-click menu still offers them wherever the caret is and still answers a refusal
       * in words. That is the place to ask why not; the lightbulb is the place that speaks only
       * when it can help.
       */
      const offers: RefactorOffer[] = [];

      // A selection within ONE line is an expression to name; a selection of whole lines is
      // statements to lift. Both are asked about where both could apply, and the titles say
      // which.
      if (onEditor && !selection.isEmpty()) {
        const from = model.getOffsetAt(selection.getStartPosition());
        const to = model.getOffsetAt(selection.getEndPosition());
        if (to > from) {
          offers.push({
            candidate: { kind: "extractVariable", startOffset: from, endOffset: to },
            action: {
              title: "Extract variable...",
              kind: "refactor.extract.constant",
              command: { id: EXTRACT_VARIABLE_COMMAND, title: "Extract variable", arguments: [from, to] },
            },
          });
        }
      }

      if (selected) {
        offers.push({
          candidate: { kind: "extractMethod", startLine: selected.startLine, endLine: selected.endLine },
          action: {
            title: "Extract method...",
            kind: "refactor.extract.function",
            command: {
              id: EXTRACT_METHOD_COMMAND,
              title: "Extract method",
              arguments: [selected.startLine, selected.endLine],
            },
          },
        });
      }

      if (promised) {
        offers.push({
          candidate: { kind: "implementInterface", interfaceName: promised },
          action: {
            title: `Implement members of ${promised}`,
            kind: "refactor.rewrite",
            command: { id: IMPLEMENT_INTERFACE_COMMAND, title: "Implement interface", arguments: [promised] },
          },
        });
      }

      // A caret on a name, which is where inlining a local or making it a parameter is asked for.
      if (onEditor && selection.isEmpty()) {
        const word = model.getWordAtPosition(selection.getStartPosition());
        if (word && !promised && !declaredField) {
          const offset = model.getOffsetAt({ lineNumber: selection.startLineNumber, column: word.startColumn });
          offers.push({
            candidate: { kind: "introduceParameter", offset },
            action: {
              title: `Make '${word.word}' a parameter`,
              kind: "refactor.rewrite",
              command: { id: INTRODUCE_PARAMETER_COMMAND, title: "Introduce parameter", arguments: [offset] },
            },
          });
          offers.push({
            candidate: { kind: "inlineVariable", offset },
            action: {
              title: `Inline '${word.word}'`,
              kind: "refactor.inline",
              command: { id: INLINE_VARIABLE_COMMAND, title: "Inline variable", arguments: [offset] },
            },
          });
        }
      }

      // A procedure's own header line, the way a declaration line answers for its variable and an
      // `Implements` line for its members. Offered from anywhere inside a procedure, the move lit
      // the bulb on every line of every procedure that could go, which says nothing about the
      // line the caret is on. The right-click menu still reaches it from anywhere inside.
      if (onEditor && procedureOn(model, selection.startLineNumber) !== null) {
        const offset = model.getOffsetAt(selection.getStartPosition());
        offers.push({
          candidate: { kind: "moveToModule", offset },
          action: {
            title: "Move to module...",
            kind: "refactor.move",
            command: { id: MOVE_TO_MODULE_COMMAND, title: "Move to module", arguments: [offset] },
          },
        });
      }

      if (declaredField) {
        offers.push({
          candidate: { kind: "encapsulateField", fieldName: declaredField },
          action: {
            title: `Encapsulate '${declaredField}' in a property`,
            kind: "refactor.rewrite",
            command: { id: ENCAPSULATE_FIELD_COMMAND, title: "Encapsulate field", arguments: [declaredField] },
          },
        });
      }

      // Nothing to fix AND nothing to ask about. The early out is what keeps a caret move from
      // costing a host round trip.
      if (markers.length === 0 && offers.length === 0) {
        return none;
      }

      // Both questions at once: the fixes for what is flagged here, and the refactorings' verdicts.
      const [answered, verdicts] = await Promise.all([
        markers.length === 0
          ? Promise.resolve<HostCodeAction[]>([])
          : bridge.requestCodeActions(
            model.getOffsetAt(range.getStartPosition()),
            model.getOffsetAt(range.getEndPosition())),
        offers.length === 0
          ? Promise.resolve<(string | null)[] | null>([])
          : bridge.requestRefactorings(offers.map((one) => one.candidate)),
      ]);

      // Discard stale offsets if the model was edited, switched, or disposed while awaiting.
      if (model.isDisposed() || model.getVersionId() !== version || model !== bridge.hostActiveModel()) {
        return none;
      }

      /*
       * A FIX THE ENGINE TRIED AND WOULD NOT STAND BEHIND is withheld, like a refactoring its
       * planner refuses (#187). The engine applies each fix to a copy of the text and analyses
       * the copy; one that leaves an error the module does not have arrives with the reason
       * instead of being dropped, so the absence has an account the api can read.
       */
      const offered = answered.filter((action) => !action.refused);
      const refusedFixes: Withheld[] = answered
        .filter((action) => !!action.refused)
        .map((action) => ({ title: action.title, refused: action.refused as string }));

      const actions: monaco.languages.CodeAction[] = offered.map((action) => {
        const start = model.getPositionAt(action.start);
        const end = model.getPositionAt(action.end);
        // The finding this fix answers, so the menu groups it under the right squiggle and the
        // marker's own "fix this" affordance finds it.
        const answered = markers.filter((marker) =>
          marker.code === action.code
          && marker.startLineNumber === start.lineNumber
          && marker.startColumn === start.column
          && marker.endLineNumber === end.lineNumber
          && marker.endColumn === end.column);

        // A HOST-PERFORMED fix carries a command and no edits: choosing it posts the command
        // back rather than editing the model. Applying annotations to a module's attributes is
        // one - it re-imports the module, which is not a text edit anybody could apply here.
        if (action.command) {
          return {
            title: action.title,
            kind: "quickfix",
            isPreferred: action.isPreferred,
            ...(answered.length > 0 ? { diagnostics: answered } : {}),
            command: { id: HOST_ACTION_COMMAND, title: action.title, arguments: [action.command, action.arguments ?? []] },
          };
        }

        return {
          title: action.title,
          kind: "quickfix",
          isPreferred: action.isPreferred,
          ...(answered.length > 0 ? { diagnostics: answered } : {}),
          edit: {
            edits: action.edits.map((edit) => ({
              resource: model.uri,
              versionId: version,
              textEdit: {
                range: monaco.Range.fromPositions(
                  model.getPositionAt(edit.start),
                  model.getPositionAt(edit.end)),
                text: edit.text,
              },
            })),
          },
        };
      });

      // THE VERDICTS, by position. What the engine would carry out is offered, after the fixes and
      // in the order the shapes were read; what it would refuse is withheld with the planner's own
      // words; and an unanswered request withholds everything, because an entry nobody vouched
      // for is the thing this exists to stop.
      const withheld: Withheld[] = [...refusedFixes];
      offers.forEach((offer, at) => {
        const verdict = verdicts === null || at >= verdicts.length ? UNANSWERED : verdicts[at];
        if (verdict === null) {
          actions.push(offer.action);
        } else {
          withheld.push({ title: offer.action.title, refused: verdict ?? UNANSWERED });
        }
      });

      /*
       * BESIDE the engine's edits, the machine-wide switch - a command, not an edit, because
       * turning a rule off everywhere changes a settings file and not this module's text.
       *
       * Offered only where the analyzer PERMITS off, read from the same catalog the rules modal
       * renders: an entry that the engine would silently ignore is an entry that teaches people
       * the menu lies. The catalog is fetched once and remembered - it is a build-time table.
       */
      if (markers.length > 0) {
        const turnOffable = await offRules();
        if (model.isDisposed() || model.getVersionId() !== version || model !== bridge.hostActiveModel()) {
          return none;
        }
        bridge.trace(`quickFixes: ${markers.length} marker(s), codes `
          + markers.map((m) => JSON.stringify(m.code)).join(",") + `; offable ${turnOffable.size}`);
        const offeredCodes = new Set<string>();
        for (const marker of markers) {
          const code = typeof marker.code === "string" ? marker.code : marker.code?.value ?? "";
          if (code.length === 0 || offeredCodes.has(code) || !turnOffable.has(code)) {
            continue;
          }

          offeredCodes.add(code);
          actions.push({
            title: `Turn off '${code}' on this machine`,
            kind: "quickfix",
            diagnostics: [marker],
            command: { id: TURN_OFF_RULE_COMMAND, title: "Turn off rule", arguments: [code] },
          });
        }
      }

      return { actions, withheld, dispose: () => { } };
    },
  };

  // The command the lightbulb's machine-wide entry runs. Registered once, page-wide: Monaco
  // routes a code action's `command` through its command service, and an unregistered id is a
  // menu item that silently does nothing.
  monaco.editor.registerCommand(HOST_ACTION_COMMAND, (_accessor, command: string, args: (string | null)[]) => {
    bridge.hostAction(command, args ?? []);
  });
  monaco.editor.registerCommand(TURN_OFF_RULE_COMMAND, (_accessor, code: string) => {
    bridge.setRuleSeverity(code, "off");
  });

  monaco.editor.registerCommand(EXTRACT_METHOD_COMMAND, (_accessor, startLine: number, endLine: number) => {
    beginExtractMethod(bridge, startLine, endLine);
  });

  monaco.editor.registerCommand(IMPLEMENT_INTERFACE_COMMAND, (_accessor, interfaceName: string) => {
    beginImplementInterface(bridge, interfaceName);
  });

  monaco.editor.registerCommand(ENCAPSULATE_FIELD_COMMAND, (_accessor, fieldName: string) => {
    beginEncapsulateField(bridge, fieldName);
  });

  monaco.editor.registerCommand(EXTRACT_VARIABLE_COMMAND, (_accessor, from: number, to: number) => {
    beginExtractVariable(bridge, from, to);
  });

  monaco.editor.registerCommand(INLINE_VARIABLE_COMMAND, (_accessor, offset: number) => {
    beginInlineVariable(bridge, offset);
  });

  monaco.editor.registerCommand(MOVE_TO_MODULE_COMMAND, (_accessor, offset: number) => {
    beginMoveToModule(bridge, offset);
  });

  monaco.editor.registerCommand(INTRODUCE_PARAMETER_COMMAND, (_accessor, offset: number) => {
    beginIntroduceParameter(bridge, offset);
  });

  monaco.languages.registerCodeActionProvider(VBA_LANGUAGE_ID, codeActionProvider, {
    // Declared, not decorative: the editor gates Ctrl+. and Shift+Alt+. on a context key built
    // from exactly this list, so a provider that omits it draws a lightbulb nobody can open from
    // the keyboard. The refactoring is named here for the same reason: without it, Extract
    // method is a menu entry with no key to reach it by.
    providedCodeActionKinds: [
      "quickfix", "refactor.extract.function", "refactor.extract.constant", "refactor.rewrite",
      "refactor.inline", "refactor.move",
    ],
  });

  // Go to definition, across the modules of one project and never past it.
  //
  // Nothing but an answer comes out of here. Every command that asks - F12, Ctrl+click, Shift+F2,
  // and Peek Definition - comes through this one provider, and it cannot tell which is asking, so
  // acting on the answer here means acting the same way for all of them. Peek asked and was
  // taken to the definition instead (the developer, 2026-08-07). Going anywhere is the opener's
  // job, below.
  const definitionProvider: monaco.languages.DefinitionProvider = {
    provideDefinition: async (model, position) => {
      if (model !== bridge.hostActiveModel()) {
        return null;
      }

      const found = await bridge.requestNavigation(model.getOffsetAt(position), false);

      // The text is fetched before the answer is given, for any module the page does not already
      // hold. Peek draws each result by resolving it to a MODEL, and the page holds a module's
      // text once it has been ACTIVATED - not because its pane is open - so peeking into a module
      // nobody had opened drew an empty window (2026-08-07). Asked for without activating
      // anything, which is what makes a peek a peek.
      await Promise.all(found
        .filter((location) => !bridge.modelForLocation(location))
        .map((location) => bridge.ensureDocument(location.module, location.project ?? null)));

      return toEditorLocations(bridge, found);
    },
  };

  monaco.languages.registerDefinitionProvider(VBA_LANGUAGE_ID, definitionProvider);

  // And where a location in another module is opened.
  //
  // The standalone editor's own open handler answers only for the model already attached to the
  // editor that asked; for every other document it returns null and the jump silently does not
  // happen. This is the seam the editor offers for exactly that, and the host fills it: the host
  // owns the modules, including the ones with no tab, so it opens the module, brings its group
  // forward and places the caret - the same path the tree and the references list already take.
  //
  // The answer MUST be true. Anything else is read as "not handled" and falls through to the
  // built-in handler, which then fails, so a navigation that worked reads as one that did nothing.
  monaco.editor.registerEditorOpener({
    openCodeEditor: (source, resource, selectionOrPosition) => {
      // The asking editor's own model stays the editor's business: moving within one module is a
      // move, and routing it through the host would make it a round trip that ends where it began.
      if (source.getModel()?.uri.toString() === resource.toString()) {
        return false;
      }

      const target = offeredTargets.get(resource.toString());
      if (!target) {
        return false;
      }

      const at = selectionOrPosition === undefined
        ? { lineNumber: target.line, column: target.column }
        : "lineNumber" in selectionOrPosition
          ? { lineNumber: selectionOrPosition.lineNumber, column: selectionOrPosition.column }
          : {
            lineNumber: selectionOrPosition.startLineNumber,
            column: selectionOrPosition.startColumn,
          };

      bridge.navigate(target.module, at.lineNumber, at.column, false, target.project ?? undefined);
      return true;
    },
  });

  // No reference provider is registered, deliberately.
  //
  // Registering one buys the editor's own Go to References and Peek References, and both draw
  // their results by resolving each one to a MODEL - which this surface only has for modules with
  // a tab open. So the use in a module nobody has opened, the one worth being shown, is the one
  // they cannot draw: the editor's window showed 3 of the 4 uses xlide's list showed (the
  // developer, 2026-08-06). Find All References below answers the same question over the same
  // engine answers, and renders the line the host sends, so an unopened module lists like any
  // other.
  //
  // Leaving the provider unregistered is also what takes those two commands off the right-click
  // menu and off Shift+F12: both are gated on there being a reference provider at all, so the
  // menu has no entry to duplicate and the key is free for xlide's (the developer, 2026-08-07).

  // Rename, across every module of the project that uses the symbol, whether its tab is open or
  // not (the developer, 2026-08-06).
  //
  // The HOST does the renaming, so this returns no edits. A module with no tab has no model to
  // edit, and those are exactly the ones a rename must not miss - so the work goes where the
  // modules are, and the open tabs are refreshed by the ordinary document sync that follows.
  const renameProvider: monaco.languages.RenameProvider = {
    resolveRenameLocation: (model, position): monaco.languages.RenameLocation & monaco.languages.Rejection => {
      if (model !== bridge.hostActiveModel()) {
        bridge.traceNotHostActive("rename", model);
        return { range: emptyRangeAt(position), text: "", rejectReason: "Rename works in the module the editor is showing." };
      }

      const word = model.getWordAtPosition(position);
      if (!word) {
        return { range: emptyRangeAt(position), text: "", rejectReason: "There is no symbol here to rename." };
      }

      return {
        range: new monaco.Range(position.lineNumber, word.startColumn, position.lineNumber, word.endColumn),
        text: word.word,
      };
    },
    provideRenameEdits: async (model, position, newName) => {
      if (model !== bridge.hostActiveModel()) {
        bridge.traceNotHostActive("rename", model);
        return { edits: [], rejectReason: "Rename works in the module the editor is showing." };
      }

      const answer = await bridge.requestRename(model.getOffsetAt(position), newName);
      if (answer.refused) {
        return { edits: [], rejectReason: answer.refused };
      }

      bridge.shell?.notify(renameSummary(answer, newName));
      return { edits: [] };
    },
  };

  monaco.languages.registerRenameProvider(VBA_LANGUAGE_ID, renameProvider);

  // The lenses' provider and the three commands a lens can carry. See lenses.ts.
  lenses.install(VBA_LANGUAGE_ID);

  // Semantic colouring, over the grammar rather than instead of it. The grammar already paints
  // the project's words from the lists project/open hands it; what it cannot do is tell a class
  // from an enum from a user-defined type, tell a host global from a local that shadows its
  // name, or know that a form's designer declares controls whose method calls should paint as
  // calls (xlide_vscode#20). Those need the analysis, and this is where it arrives.
  //
  // AND WHERE IT REFRESHES. Monaco re-queries tokens on edits and on this event, nothing else -
  // so a query that raced the project seed painted a form's control methods plain and STAYED
  // that way in an untouched module (caught 2026-08-19: NameBox.SetFocus blue while its hover
  // said "TextBox method"; reloading painted it). Diagnostics arriving is the analysis saying
  // something moved, debounced so a pass burst costs one re-query of the visible models.
  /** Token sets turned away for describing some other text. Read through the dev surface. */
  let semanticMisfits = 0;
  reportSemanticMisfits(() => semanticMisfits);

  const semanticRefresh = new monaco.Emitter<void>();
  let semanticRefreshTimer: ReturnType<typeof setTimeout> | undefined;
  bridge.semanticsMayHaveMoved = () => {
    // A use added or taken away anywhere in the project changes a count here, and the analysis
    // moving is the only word of it this page gets.
    hoverAnalysisEpoch++;
    hoverCache.length = 0;
    lenses.analysisMoved();
    scheduleOutlineRefresh();
    clearTimeout(semanticRefreshTimer);
    semanticRefreshTimer = setTimeout(() => semanticRefresh.fire(), 250);
  };
  bridge.onDocumentTextChanged = (module, project) => {
    if (outlineModule
      && outlineFace !== POWER_QUERY_FACE
      && module.toLowerCase() === outlineModule.toLowerCase()
      && ((!project && !outlineProject) || namesTheSameProject(project ?? "", outlineProject ?? ""))) {
      scheduleOutlineRefresh();
    }
  };
  monaco.languages.registerDocumentSemanticTokensProvider(VBA_LANGUAGE_ID, {
    onDidChange: semanticRefresh.event,
    getLegend: () => ({ tokenTypes: SEMANTIC_TOKEN_TYPES, tokenModifiers: SEMANTIC_TOKEN_MODIFIERS }),
    provideDocumentSemanticTokens: async (model) => {
      // THE OFFSETS ARE ABSOLUTE, AND THE TEXT UNDER THEM CAN MOVE.
      //
      // A token is a character range into the text the ANALYSER was given, and it is mapped here
      // against the model as it stands. Those are the same text almost always and not always: the
      // page holds an edit until typing stops before writing it to the module, and an agent
      // writing through the api moves the module while the analysis of the previous version is
      // still in flight. When they differ, every offset lands somewhere that means nothing - and
      // it does not look like an error, it looks like the colours have come apart. The owner
      // caught it mid-write and called it exactly that: "colors are glitched". Measured on the
      // spot: a comment painted as five spans in two colours, breaking at "Idemp|otent" and
      // "the ol|d on|e", the fragments in the colour of a type.
      const askedAt = model.getVersionId();
      const tokens = await bridge.requestSemanticTokens(model, (candidate) => tokensFitTheText({
        positionAt: (offset) => model.getPositionAt(offset),
        lineAt: (lineNumber) => model.getLineContent(lineNumber),
      }, candidate));
      if (!tokens || model.isDisposed()) {
        // Null keeps what is already painted. Returning an empty set would strip the colouring
        // from a module whose analysis merely took too long.
        return null;
      }

      if (model.getVersionId() !== askedAt) {
        // The text moved out from under the answer. Monaco re-queries on the edit that moved it,
        // so the right colouring is already on its way; painting this one first would put the
        // wrong colours on screen for exactly as long as it takes to be corrected.
        return null;
      }

      const fits = tokensFitTheText({
        positionAt: (offset) => model.getPositionAt(offset),
        lineAt: (lineNumber) => model.getLineContent(lineNumber),
      }, tokens);

      if (!fits) {
        semanticMisfits += 1;
        return null;
      }

      // The editor's wire format: five numbers per token, each row relative to the row before.
      const data = new Uint32Array(tokens.length * 5);
      let previousLine = 1;
      let previousColumn = 1;
      let at = 0;

      for (const token of tokens) {
        const start = model.getPositionAt(token.start);
        const end = model.getPositionAt(token.end);
        if (end.lineNumber !== start.lineNumber) {
          // A token the editor cannot express: its rows are single-line by construction.
          continue;
        }

        const typeIndex = SEMANTIC_TOKEN_TYPES.indexOf(token.type);
        if (typeIndex < 0) {
          continue;
        }

        data[at++] = start.lineNumber - previousLine;
        data[at++] = start.lineNumber === previousLine
          ? start.column - previousColumn
          : start.column - 1;
        data[at++] = end.column - start.column;
        data[at++] = typeIndex;
        data[at++] = modifierBits(token.modifiers);

        previousLine = start.lineNumber;
        previousColumn = start.column;
      }

      return { data: data.subarray(0, at) };
    },
    releaseDocumentSemanticTokens: () => { },
  });

  // Call tips, triggered the way the extension triggers them: the opening paren, the comma, and
  // the space, because VBA calls procedures without parentheses too.
  const signatureProvider: monaco.languages.SignatureHelpProvider = {
    signatureHelpTriggerCharacters: ["(", ",", " "],
    signatureHelpRetriggerCharacters: [",", "=", " "],
    provideSignatureHelp: async (model, position, token) => {
      const immediate = isImmediateModel(model);
      if (!immediate && model !== bridge.hostActiveModel()) {
        return null;
      }

      const linePrefix = model.getLineContent(position.lineNumber).slice(0, position.column - 1);
      if (linePrefix.trim().length === 0 || linePrefixIsInComment(linePrefix)) {
        return null;
      }

      const version = model.getVersionId();
      const info = immediate
        ? await bridge.requestImmediateSignatureHelp(model.getValue(), model.getOffsetAt(position))
        : await bridge.requestSignatureHelp(model.getOffsetAt(position));
      if (!info || token.isCancellationRequested || model.isDisposed() || model.getVersionId() !== version) {
        return null;
      }

      const docParts: string[] = [];
      if (info.details && info.details.length > 0) {
        docParts.push(info.details.join("  \n"));
      }
      if (info.documentation) {
        docParts.push(info.documentation);
      }
      const combinedDoc = docParts.join("\n\n");

      const signature: monaco.languages.SignatureInformation = {
        label: info.label,
        parameters: info.parameters.map((parameter) => ({
          label: parameter.label,
          ...(parameter.documentation ? { documentation: { value: parameter.documentation } } : {}),
        })),
        ...(combinedDoc ? { documentation: { value: combinedDoc } } : {}),
      };

      return {
        value: {
          signatures: [signature],
          activeSignature: 0,
          activeParameter: info.activeParameter,
        },
        dispose: () => { },
      };
    },
  };

  monaco.languages.registerSignatureHelpProvider(VBA_LANGUAGE_ID, signatureProvider);

  // And the surface itself, as data and as actions: the xlide api's `ui` and `act` routes. See
  // devsurface.ts for why this is a module rather than a script written fresh per question.
  installDevSurface({
    workspace,
    explorer: shell.explorerTree(),
    bridge,
    problemFixes: problemQuickFixes,
    designer: {
      viewFor: (module, project) => {
        for (const view of designerViews.values()) {
          if (view.id.module.toLowerCase() === module.toLowerCase()
            && (project === null || namesTheSameProject(view.id.project, project))) {
            return view;
          }
        }
        return null;
      },
      saveDirty: saveDirtyDesigners,
    },
    search: searchWidget,
    bookmarks,
    bookmarksPane,
    tagsPane,
    powerQuery: {
      state: () => {
        const snap = pqStore.getSnapshot();
        const modalState = pqModal.state();
        const activeDoc = workspace.activeDocument();
        const activeTab = activeDoc && isPowerQueryFace(activeDoc)
          ? {
            project: activeDoc.project ?? null,
            queryName: activeDoc.module,
            dirty: activeDoc.project ? pqStore.isDirty(activeDoc.project, activeDoc.module) : false,
          }
          : null;
        return {
          supported: pqStore.isSupported(),
          stamp: snap.stamp,
          modalOpen: modalState.open,
          modalProject: modalState.project,
          modalQuery: modalState.queryName,
          activeTab,
          workbooks: snap.workbooks.map((wb) => ({
            display: wb.display,
            queryCount: wb.queries.length,
            dirtyCount: wb.queries.filter((q) => pqStore.isDirty(wb.display, q.name)).length,
          })),
        };
      },
      openModal: (project, queryName) => pqModal.open({ project, queryName }),
      closeModal: () => {
        if (!pqModal.isOpen()) return false;
        pqModal.close();
        return true;
      },
      openCode: (project, queryName, line) => openPowerQueryCodeTab(project, queryName, line),
      applyTab: (project, queryName) => applyPowerQueryTabDraft(project, queryName, false),
      refreshList: refreshPowerQueryList,
      preview: (project: string, queryName: string, opts?: Partial<PreviewRequestOptions> & { formula?: string }) =>
        pqPreviewQuery(project, queryName, {
          mode: opts?.mode ?? "auto",
          maxRows: opts?.maxRows ?? 100,
          step: opts?.step ?? null,
          drillPath: opts?.drillPath ?? [],
          ...(opts?.formula !== undefined ? { formula: opts.formula } : {}),
        }),
      load: (project: string, queryName: string, payload: PowerQueryLoadPayload) =>
        pqLoadQuery(project, queryName, payload),
    },
    blame,
    lenses,
    vim: vimMode,
    providers: {
      hover: hoverProvider,
      completion: completionProvider,
      signature: signatureProvider,
      codeAction: codeActionProvider,
      definition: definitionProvider,
      rename: renameProvider,
    },
    referencesAt: async ({ line, column }) => {
      const editor = workspace.activeEditor();
      const model = editor.getModel();
      return model ? referencesAt(bridge, model, new monaco.Position(line, column)) : null;
    },
    openReferences: async ({ line, column }) => {
      const editor = workspace.activeEditor();
      const model = editor.getModel();
      return model ? showReferencesAt(bridge, model, new monaco.Position(line, column)) : false;
    },
    panes: shell.paneVisibility(),
    openSettings: () => bridge.openSettings?.(),
    statusNotice: () => shell.currentNotice(),
    statusPosition: () => shell.currentPosition(),
    statusModule: () => shell.currentModule(),
    statusProcedure: () => shell.currentProcedure(),
    pressToolbar: (id) => shell.pressToolbarCommand(id),
    toolbarCommands: () => shell.toolbarCommandsShown(),
    openToolbarGroup: (name) => shell.openToolbarGroup(name),
    properties: () => shell.propertiesShown(),
    editProperty: (name, value) => shell.editPropertyByName(name, value),
    openSponsors: () => openSponsorDialog(
      { openExternal: (url) => bridge.openExternal(url) },
      () => workspace.activeEditor().focus()),
    updateDialog: (button) => {
      if (button !== undefined) {
        return pressUpdateButton(button);
      }

      openUpdateDialog({ check: true }, () => workspace.activeEditor().focus());
      return { did: true, detail: "update dialog opened, asking the host to check" };
    },
    // The same call every control in the settings dialog makes: one field, posted to the host
    // from the page. Not the host's settings route, which never passes through the page.
    changeSetting: (key, value) => {
      const settings = currentSettings();
      if (!Object.hasOwn(settings, key)) {
        return false;
      }

      bridge.changeSetting(key as keyof EditorSettings, value as never);
      return true;
    },
  });

  // Once, not per editor: the menu registry is the editor's, and every editor draws from it.
  foldPeekIntoTheMenu();

  // Shift+F2 is what a VBA developer's hands already do, so it names the editor's OWN Go to
  // Definition rather than an xlide action that forwards to it. A forwarding action would appear
  // in the command palette as a second Go to Definition - two entries, two keys, one thing - which
  // is the shape this menu has been getting rid of all morning. A rule adds the key and nothing
  // else, and the palette keeps one entry.
  monaco.editor.addKeybindingRule({
    keybinding: monaco.KeyMod.Shift | monaco.KeyCode.F2,
    command: "editor.action.revealDefinition",
  });

  // KEYS THE HOST TAKES BEFORE THE PAGE SEES THEM, unbound here so the menus stop promising them.
  // F2 is the Object Browser and F8 / Shift+F8 are Step Into and Step Over, claimed in the
  // browser's accelerator hook as the native editor's; the editor's own defaults put Rename on F2,
  // Change All Occurrences on Ctrl+F2 (which the hook reads as F2 too) and the next and previous
  // problem on F8 and Shift+F8, and the context menu and palette drew those keys beside commands
  // that could never receive them (#90). Rename moves to Ctrl+Shift+R, the key a generation of
  // VBA developers learned for it, taken off Refactor, whose menu stays one Ctrl+. away.
  monaco.editor.addKeybindingRules([
    { keybinding: monaco.KeyCode.F2, command: "-editor.action.rename" },
    { keybinding: monaco.KeyMod.CtrlCmd | monaco.KeyMod.Shift | monaco.KeyCode.KeyR, command: "-editor.action.refactor" },
    { keybinding: monaco.KeyMod.CtrlCmd | monaco.KeyMod.Shift | monaco.KeyCode.KeyR, command: "editor.action.rename" },
    { keybinding: monaco.KeyMod.CtrlCmd | monaco.KeyCode.F2, command: "-editor.action.changeAll" },
    { keybinding: monaco.KeyCode.F8, command: "-editor.action.marker.nextInFiles" },
    { keybinding: monaco.KeyMod.Shift | monaco.KeyCode.F8, command: "-editor.action.marker.prevInFiles" },
    { keybinding: monaco.KeyMod.Alt | monaco.KeyCode.F8, command: "editor.action.marker.next" },
    { keybinding: monaco.KeyMod.Shift | monaco.KeyMod.Alt | monaco.KeyCode.F8, command: "editor.action.marker.prev" },

    // THE NATIVE EDITOR'S OTHER KEYS, where the editor's own defaults did something else (the
    // owner, 2026-10-09: "change those to match native"). Ctrl+G, Ctrl+R, F4 and Ctrl+L are
    // answered in registerHostActions; Ctrl+Y, F7 and Shift+F7 by actions of their own below.
    // Here the defaults come off those keys, and the native IntelliSense keys go to the editor's
    // own popups: Ctrl+I quick info, Ctrl+J and Ctrl+Shift+J the member and constant lists, which
    // are one completion list here, and Ctrl+Shift+I parameter info. Redo keeps Ctrl+Shift+Z.
    { keybinding: monaco.KeyMod.CtrlCmd | monaco.KeyCode.KeyG, command: "-editor.action.gotoLine" },
    { keybinding: monaco.KeyMod.CtrlCmd | monaco.KeyMod.Shift | monaco.KeyCode.KeyG, command: "editor.action.gotoLine" },
    { keybinding: monaco.KeyMod.CtrlCmd | monaco.KeyCode.KeyY, command: "-redo" },
    { keybinding: monaco.KeyMod.CtrlCmd | monaco.KeyCode.KeyL, command: "-expandLineSelection" },
    { keybinding: monaco.KeyCode.F7, command: "-editor.action.wordHighlight.next" },
    { keybinding: monaco.KeyMod.Shift | monaco.KeyCode.F7, command: "-editor.action.wordHighlight.prev" },
    { keybinding: monaco.KeyMod.CtrlCmd | monaco.KeyCode.KeyI, command: "-editor.action.triggerSuggest" },
    { keybinding: monaco.KeyMod.CtrlCmd | monaco.KeyCode.KeyI, command: "editor.action.showHover" },
    { keybinding: monaco.KeyMod.CtrlCmd | monaco.KeyCode.KeyJ, command: "editor.action.triggerSuggest" },
    { keybinding: monaco.KeyMod.CtrlCmd | monaco.KeyMod.Shift | monaco.KeyCode.KeyJ, command: "editor.action.triggerSuggest" },
    { keybinding: monaco.KeyMod.CtrlCmd | monaco.KeyMod.Shift | monaco.KeyCode.KeyI, command: "editor.action.triggerParameterHints" },
  ]);

  // The theme follows the Theme setting, and under "system" Windows' app mode as it changes
  // (#114). Applied once now, from the settings the page holds before the host's arrive.
  let settingsArrived = false;
  bridge.applyTheme(currentSettings().theme, { report: false });
  onSettingsApplied((next) => {
    settingsArrived = true;
    bridge.applyTheme(next.theme);
  });
  watchPreferredTheme(() => bridge.applyTheme(currentSettings().theme, { report: settingsArrived }));

  if (!transport) {
    console.log("[xlide demo] window.chrome.webview absent, running the loopback demo");
  }

  // The bundle's own resource entry splits the two costs that scriptMs lumps together:
  // everything before responseEnd is fetching, everything after is compiling and running.
  // A transfer size of zero is the browser's cache answering - the number that says whether
  // a second boot is allowed to be cheaper than the first.
  const bundleEntry = performance
    .getEntriesByType("resource")
    .find((entry) => entry.name.endsWith("/editor.js")) as PerformanceResourceTiming | undefined;
  const navigationEntry = performance
    .getEntriesByType("navigation")[0] as PerformanceNavigationTiming | undefined;

  bridge.start({
    scriptMs: Math.round(scriptMs),
    createMs: Math.round(createMs - scriptMs),
    totalMs: Math.round(performance.now()),
    build: __XLIDE_BUILD__,
    ...(bundleEntry
      ? {
        fetchMs: Math.round(bundleEntry.responseEnd),
        transferBytes: Math.round(bundleEntry.transferSize),
        requestStartMs: Math.round(bundleEntry.requestStart),
      }
      : {}),
    ...(navigationEntry ? { htmlMs: Math.round(navigationEntry.responseEnd) } : {}),
  });

  // After ready, so the reply cannot arrive before the host considers the page up. The bar needs
  // its top-level items before anything is clicked: they carry the Alt accelerators.
  shell.requestMenus();
  void offRules();
}

/**
 * The palette's two block comment entries, which VBA has no use for (#287). The editor registers
 * them for every language, and VBA has only the apostrophe: Toggle Block Comment finds no block
 * comment pair and does nothing, and Fold All Block Comments finds no comment region to fold,
 * since this language folds by procedure.
 *
 * Out of a code editor's palette, not out of the product: the form designer's markup has a block
 * comment, `<!-- -->`, and keeps the entry. A precondition is what the palette reads, and it is
 * copied into each editor as the editor is made, so this runs before the first one; the same
 * precondition is checked when the action's key is pressed, so the keys are inert in VBA too.
 */
const BLOCK_COMMENT_ACTIONS = new Set(["editor.action.blockComment", "editor.foldAllBlockComments"]);

function withdrawBlockCommentActions(): void {
  for (const action of EditorExtensionsRegistry.getEditorActions()) {
    if (BLOCK_COMMENT_ACTIONS.has(action.id)) {
      action.precondition = ContextKeyExpr.and(
        action.precondition, ContextKeyExpr.notEquals("editorLangId", VBA_LANGUAGE_ID));
    }
  }
}

/**
 * Peek Definition, on the menu itself rather than behind a slide-out (the developer, 2026-08-07).
 *
 * The editor registers a "Peek" submenu unconditionally and hangs six commands off it. This
 * surface answers exactly one of them: peek declaration, type definition, implementations,
 * references and call hierarchy are each gated on a provider xlide does not register. So the
 * slide-out holds one item, and reaching it costs a second click and a hover on a menu with room
 * for it.
 *
 * The entry is MOVED, not copied - the same command object, so the label and the Alt+F12 the menu
 * draws beside it are the editor's own and cannot drift from what the key actually does.
 *
 * The submenu itself is left alone. An entry whose children all resolve away is not drawn at all
 * (`menuService`: `if (submenuActions.length > 0)`), so Peek disappears because it is empty rather
 * than because it was hidden - and if xlide ever answers implementations or type definitions, it
 * comes back holding exactly those. Hiding the submenu outright would have left them unreachable.
 *
 * This reaches into a registry entry the editor owns, so it names what it is looking for and does
 * nothing when it is not there: a shape that moves under a version bump brings the slide-out back,
 * and nothing worse.
 */
function foldPeekIntoTheMenu(): void {
  for (const entry of MenuRegistry.getMenuItems(MenuId.EditorContextPeek)) {
    if (entry.command?.id !== "editor.action.peekDefinition") {
      continue;
    }

    MenuRegistry.appendMenuItem(MenuId.EditorContext, {
      command: entry.command,
      // Its own precondition, carried over: inside a peek window there is nothing to peek from,
      // and the entry should be as absent there as it was in the slide-out.
      when: entry.when,
      group: "navigation",
      // Between Go to Definition at 1.1 and Find All References at 1.35.
      order: 1.2,
    });

    entry.when = ContextKeyExpr.false();
  }
}

/**
 * The commands in each editor's context menu and command palette.
 *
 * Only what the VBA host alone can do is sent to it: running a procedure, and the breakpoints
 * the debugger owns. Everything about the code itself is xlide's, because xlide knows more
 * about it - the editor's Go to Definition crosses modules, understands members reached through
 * a receiver, and reads the text as typed rather than as last written back, none of which the
 * host's own does (the developer, 2026-08-06: everything should be xlide).
 *
 * The VBA keys are kept on the xlide commands. Shift+F2 is what a VBA developer's hands already
 * do; what changes is what answers.
 *
 * No command carries its key in its NAME. The menu draws keys in the column at the right, from
 * the keybinding service, so a name that also names the key says it twice and reads as the key
 * being part of what the command is called (the developer, 2026-08-07: the hint on the right and
 * not in the name is best practice). Every command here therefore declares its key.
 */
function registerHostActions(
  editor: monaco.editor.IStandaloneCodeEditor,
  bridge: EditorBridge,
  pqActions: {
    findPowerQueryReferences: (target: monaco.editor.ICodeEditor) => boolean;
    openPowerQueryExplorer: () => void;
    refreshAllPowerQueries: () => void;
    applyCurrentPowerQuery: () => void;
    discardCurrentPowerQuery: () => void;
    refreshCurrentPowerQuery: () => void;
    togglePowerQueryPreview: () => void;
    formatCurrentPowerQuery: (target: monaco.editor.ICodeEditor) => void;
    newPowerQuery: () => void;
    reloadPowerQueryList: () => void;
    isPowerQueryHost: () => boolean;
    registerHostContextRefresher: (fn: () => void) => () => void;
  },
): void {
  const disposables: monaco.IDisposable[] = [];
  const addAction = (descriptor: monaco.editor.IActionDescriptor): void => {
    disposables.push(editor.addAction(descriptor));
  };

  const hostIsExcelKey = editor.createContextKey<boolean>("xlideHostIsExcel", pqActions.isPowerQueryHost());
  const isPowerQueryKey = editor.createContextKey<boolean>(
    "xlideIsPowerQuery",
    editor.getModel()?.getLanguageId() === POWER_QUERY_LANGUAGE_ID,
  );
  const unregisterHostKey = pqActions.registerHostContextRefresher(() => {
    hostIsExcelKey.set(pqActions.isPowerQueryHost());
  });
  disposables.push(
    { dispose: unregisterHostKey },
    editor.onDidChangeModel(() => {
      isPowerQueryKey.set(editor.getModel()?.getLanguageId() === POWER_QUERY_LANGUAGE_ID);
    }),
  );

  // These three keys never reach the page. The browser's accelerator hook claims F5, F8 and F9
  // before the document is offered them, because the surface covers the pane the editor used to
  // receive them through (`AddInSession.OnSurfaceKey`). Declaring them here is therefore a
  // statement of what the key means, which is what the menu draws - and a fallback that does the
  // same thing if the hook ever stops claiming them.
  const hostActions: Array<[string, string, string, number]> = [
    ["xlide.run", "Run Sub/UserForm", "run", monaco.KeyCode.F5],
    ["xlide.toggleBreakpoint", "Toggle Breakpoint", "toggleBreakpoint", monaco.KeyCode.F9],
    ["xlide.runToCursor", "Run To Cursor", "runToCursor",
      monaco.KeyMod.CtrlCmd | monaco.KeyCode.F8],
    // The Call Stack is the native editor's own window still, on the native editor's key.
    ["xlide.callStack", "Call Stack", "callStack", monaco.KeyMod.CtrlCmd | monaco.KeyCode.KeyL],
  ];

  for (const [id, label, command, key] of hostActions) {
    addAction({
      id,
      label,
      contextMenuGroupId: "1_xlide",
      contextMenuOrder: 1,
      precondition: "editorLangId == vba",
      keybindings: [key],
      run: () => bridge.runCommand({ id: command, target: "host", icon: "", label }),
    });
  }

  // THE NATIVE EDITOR'S WINDOW KEYS, answered by the panes that replaced those windows: Ctrl+G
  // the Immediate window, Ctrl+R the Project Explorer, F4 the Properties window. The hook claims
  // these too (VbeCommands.SurfaceCommandForKey), so they work from any pane as they do natively;
  // declared here for the palette and as the fallback, like the three above. Palette only - the
  // context menu is about the code under the pointer.
  const paneActions: Array<[string, string, number, () => void]> = [
    ["xlide.panel.immediate", "Immediate Window", monaco.KeyMod.CtrlCmd | monaco.KeyCode.KeyG,
      () => bridge.shell?.showImmediate()],
    ["xlide.panel.explorer", "Project Explorer", monaco.KeyMod.CtrlCmd | monaco.KeyCode.KeyR,
      () => bridge.shell?.showExplorer()],
    ["xlide.panel.properties", "Properties Window", monaco.KeyCode.F4,
      () => bridge.shell?.revealProperties()],
    ["xlide.panel.outline", "Go to Symbol in Module (Outline)", monaco.KeyMod.CtrlCmd | monaco.KeyMod.Shift | monaco.KeyCode.KeyO,
      () => bridge.shell?.showOutline(true)],
  ];

  for (const [id, label, key, run] of paneActions) {
    addAction({ id, label, keybindings: [key], run });
  }

  // CTRL+Y IS CUT LINE in the native editor, a reflex in every VBA developer's hands; the
  // editor's own Ctrl+Y was Redo, which keeps Ctrl+Shift+Z. The whole line goes, its line
  // break with it, whatever the selection covered; on the last line the break before it goes
  // instead, so the line is gone rather than left blank.
  addAction({
    id: "xlide.cutLine",
    label: "Cut Line",
    keybindings: [monaco.KeyMod.CtrlCmd | monaco.KeyCode.KeyY],
    run: (target) => {
      const model = target.getModel();
      const selection = target.getSelection();
      if (!model || !selection) {
        return;
      }
      const first = selection.startLineNumber;
      const last = selection.endLineNumber > first && selection.endColumn === 1
        ? selection.endLineNumber - 1
        : selection.endLineNumber;
      const whole = last < model.getLineCount()
        ? new monaco.Selection(first, 1, last + 1, 1)
        : first > 1
          ? new monaco.Selection(first - 1, model.getLineMaxColumn(first - 1), last, model.getLineMaxColumn(last))
          : new monaco.Selection(first, 1, last, model.getLineMaxColumn(last));
      target.setSelection(whole);
      target.trigger("keyboard", "editor.action.clipboardCutAction", null);
    },
  });

  // F7 AND SHIFT+F7 ARE VIEW CODE AND VIEW OBJECT, between a form's code and its designer; the
  // editor's own defaults had the next and previous word highlight on them. From a designer tab
  // the key never reaches this editor, so the designer answers F7 itself (designerview.ts).
  addAction({
    id: "xlide.viewCode",
    label: "View Code",
    precondition: "editorLangId == vba",
    keybindings: [monaco.KeyCode.F7],
    run: () => {
      const active = bridge.workspace?.activeDocument();
      if (active && !isPowerQueryFace(active)) {
        bridge.activateModule(active.module, active.project ?? undefined);
      }
    },
  });

  addAction({
    id: "xlide.viewObject",
    label: "View Object",
    precondition: "editorLangId == vba",
    keybindings: [monaco.KeyMod.Shift | monaco.KeyCode.F7],
    run: () => {
      const active = bridge.workspace?.activeDocument();
      if (active && !isPowerQueryFace(active)) {
        bridge.activateModule(active.module, active.project ?? undefined, "design");
      }
    },
  });

  /*
   * SUPPRESSION FROM THE CODE'S OWN RIGHT-CLICK, beside the problems pane and the lightbulb
   * (the owner, 2026-08-27). The menu entries are static - Monaco fixes an action's label at
   * registration - so a context key shows them only while the cursor is on a finding, and the
   * run() re-reads the marker it is standing on.
   *
   * Both go through the HOST's one mechanism: the inline writer picks the right directive by
   * the rule's scope, and the machine-wide change is validated against the analyzer's own
   * guard - a rule that permits nothing gets the refusal in words, not a silent nothing.
   */
  const findingAtCursor = editor.createContextKey<boolean>("xlideFindingAtCursor", false);
  const offableAtCursor = editor.createContextKey<boolean>("xlideRuleOffableAtCursor", false);

  const markerAtCursor = (): monaco.editor.IMarker | null => {
    const model = editor.getModel();
    const position = editor.getPosition();
    if (!model || !position) {
      return null;
    }

    const markers = monaco.editor
      .getModelMarkers({ resource: model.uri, owner: MARKER_OWNER })
      .filter((marker) => marker.startLineNumber <= position.lineNumber
        && marker.endLineNumber >= position.lineNumber
        && (typeof marker.code === "string" ? marker.code : marker.code?.value ?? "").length > 0);

    // The tightest match first: a marker whose columns contain the cursor beats one that merely
    // shares the line, so a line holding two findings suppresses the one under the pointer.
    return markers.find((marker) =>
      marker.startLineNumber === position.lineNumber
      && marker.startColumn <= position.column
      && (marker.endLineNumber > position.lineNumber || marker.endColumn >= position.column))
      ?? markers[0]
      ?? null;
  };

  /*
   * RE-EVALUATED ON EVERY WAY THE ANSWER CAN CHANGE, not only on cursor movement. The first
   * build listened to onDidChangeCursorPosition alone, and the key stayed false forever in the
   * commonest case: a fresh pane opens at (1,1), the finding sits at (1,1), and a cursor that
   * never MOVES fires no event - so the menu items never appeared exactly where the squiggle
   * was. Markers also arrive and leave under a still cursor with every analysis pass.
   */
  const refreshFindingAtCursor = (): void => {
    const marker = markerAtCursor();
    const code = marker
      ? (typeof marker.code === "string" ? marker.code : marker.code?.value ?? "")
      : "";

    // The directive rule's own findings take no suppression comment, so the item is LEFT OUT
    // there rather than offered - the same curation rule every menu in this product follows.
    findingAtCursor.set(marker !== null && code !== SUPPRESSION_DIRECTIVE_CODE);

    // And the machine-wide entry only where the analyzer permits off. Hidden, not greyed:
    // Monaco preconditions hide, and a rule that mirrors a VBE compile failure is not "cannot
    // run right now" - it can never apply, which is this product's definition of left out
    // (the owner, 2026-08-27). The host's worded refusal stays as the backstop for every
    // other entry point.
    offableAtCursor.set(marker !== null && (turnOffableCodes?.has(code) ?? false));
  };
  disposables.push(
    editor.onDidChangeCursorPosition(refreshFindingAtCursor),
    editor.onDidChangeModel(refreshFindingAtCursor),
    monaco.editor.onDidChangeMarkers(refreshFindingAtCursor),
  );
  refreshRuleKeys.push(refreshFindingAtCursor);
  editor.onDidDispose(() => {
    for (const one of disposables) {
      one.dispose();
    }
    disposables.length = 0;
    const index = refreshRuleKeys.indexOf(refreshFindingAtCursor);
    if (index >= 0) {
      refreshRuleKeys.splice(index, 1);
    }
  });
  refreshFindingAtCursor();

  const codeOf = (marker: monaco.editor.IMarker): string =>
    typeof marker.code === "string" ? marker.code : marker.code?.value ?? "";

  addAction({
    id: "xlide.suppressFinding",
    label: "Suppress Finding Here (inline comment)",
    // Its own group, not "1_xlide": Monaco draws its dividers BETWEEN groups, so a distinct id
    // is what puts a line above and below the suppression pair (the owner, 2026-08-27).
    contextMenuGroupId: "1_xlide_suppress",
    contextMenuOrder: 1,
    precondition: "xlideFindingAtCursor",
    run: () => {
      const marker = markerAtCursor();
      const model = editor.getModel();
      const identity = model ? bridge.documents.idOf(model) : null;
      if (!marker || !identity) {
        return;
      }

      bridge.suppressFinding(
        identity.module, identity.project ?? null, marker.startLineNumber, codeOf(marker));
    },
  });

  addAction({
    id: "xlide.turnOffRule",
    label: "Turn Off This Rule on This Machine",
    contextMenuGroupId: "1_xlide_suppress",
    contextMenuOrder: 2,
    precondition: "xlideRuleOffableAtCursor",
    run: () => {
      const marker = markerAtCursor();
      if (marker) {
        bridge.setRuleSeverity(codeOf(marker), "off");
      }
    },
  });

  // The VBE's Last Position steps back through where the caret has been. So does this, and it
  // steps back through every move rather than only the ones that were jumps. It keeps a menu
  // entry because the editor's own menu has no equivalent to duplicate - and its own name,
  // because "Cursor Undo" is not what a VBA developer is looking for.
  addAction({
    id: "xlide.lastPosition",
    label: "Last Position",
    contextMenuGroupId: "1_xlide",
    contextMenuOrder: 2,
    keybindings: [monaco.KeyMod.CtrlCmd | monaco.KeyMod.Shift | monaco.KeyCode.F2],
    run: (target) => { target.trigger("xlide", "cursorUndo", null); },
  });

  // Go to Definition, invoked ON the definition, has nowhere to go - so the editor runs its
  // "alternative definition command", which by default goes to references. That command opens the
  // window this surface cannot use, and it is now gated off anyway, so it would only report having
  // found nothing.
  //
  // Set to nothing rather than to xlide's own list, which was tried and could not work: the editor
  // looks the id up among its SYMBOL NAVIGATION commands and runs it as one of those, so an id
  // that names anything else is not found and the fallback silently never fires (the developer,
  // 2026-08-06: it does nothing). Nothing is what it now honestly does; Find All References is a
  // key and a menu entry away.
  editor.updateOptions({
    gotoLocation: { alternativeDefinitionCommand: "" },
  });

  // Undo Rename, which is what Ctrl+Z means while a rename is the last thing done.
  //
  // A rename edits every module that uses the symbol, and the undo stack is PER MODEL: Ctrl+Z in
  // the module on screen reverses that module's share and leaves the rest renamed, which is a
  // half-renamed project - worse than no undo at all. That is why the reversal is the host's,
  // over the same modules the rename touched.
  //
  // IT WAS A CONTEXT-MENU ITEM, AND THAT WAS THE WRONG PLACE (the owner, 2026-08-30: "i think it
  // should be undo like ctrl z, like other things"). Nobody right-clicks to undo. Worse, the key
  // everybody does press was not merely missing the safe path, it was taking the harmful one:
  // the rename's text arrives as an ordinary adopted edit, so it sits on each model's undo stack
  // and Ctrl+Z really did half-undo the rename. So the reversal keeps its own command, for the
  // api and for the toolbar, and Ctrl+Z now REACHES it.
  addAction({
    id: "xlide.undoRename",
    label: "Undo Rename",
    run: async () => { await bridge.undoRename(); },
  });

  // Ctrl+Z, over the surface's own decision rather than monaco's built-in undo. The toolbar
  // button, the wrench menu and the api reach the same one through `runCommand`, because an undo
  // that means one thing on the key and another on the button is worse than either.
  addAction({
    id: "xlide.undo",
    label: "Undo",
    keybindings: [monaco.KeyMod.CtrlCmd | monaco.KeyCode.KeyZ],
    run: (target) => { bridge.undoOnSurface(target as monaco.editor.IStandaloneCodeEditor); },
  });

  // Find All References, in xlide's own list.
  //
  // The editor's window renders each result by resolving it to a MODEL, and this surface only has
  // models for modules with a tab open - so the use in a module nobody has opened, which is the
  // one worth being shown, is the one it cannot draw. This list renders the line the host sends
  // instead, so an unopened module is listed like any other and clicking it opens it.
  // Extract Method, on the menu as well as the lightbulb. The lightbulb is where a developer
  // who knows the editor looks; the right-click menu is where a developer who knows the VBE
  // looks, and the VBE has no lightbulb at all.
  addAction({
    id: "xlide.extractMethod",
    label: "Extract Method...",
    contextMenuGroupId: "1_modification",
    contextMenuOrder: 1.5,
    precondition: "editorLangId == vba && editorHasSelection",
    run: (target) => {
      const selected = extractRange(target.getSelection());
      if (selected) {
        beginExtractMethod(bridge, selected.startLine, selected.endLine);
      }
    },
  });

  // Implement Interface, on the menu for the same reason Extract Method is: the VBE has no
  // lightbulb, so a developer coming from it looks at the right-click menu first. Offered
  // wherever the caret is - the refusal names what is wrong, and it teaches more than a greyed
  // entry that says nothing.
  addAction({
    id: "xlide.implementInterface",
    label: "Implement Interface",
    contextMenuGroupId: "1_modification",
    contextMenuOrder: 1.6,
    precondition: "editorLangId == vba",
    run: (target) => {
      const at = target.getPosition();
      const named = at ? implementsOn(target.getModel(), at.lineNumber) : null;
      beginImplementInterface(bridge, named ?? undefined);
    },
  });

  // Encapsulate Field, on the menu beside the other two. Offered wherever the caret is; when the
  // line declares nothing the refusal says so, which teaches more than a greyed entry.
  // Extract Variable, beside the other three. A selection is required: there is no expression
  // to name without one, and the entry would be answering a question nobody asked.
  // Inline Variable, beside the rest. No selection needed - the caret on the name is the ask.
  // Move to Module, beside the rest.
  // Introduce Parameter, beside the rest. The caret on the local is the ask.
  addAction({
    id: "xlide.introduceParameter",
    label: "Introduce Parameter",
    contextMenuGroupId: "1_modification",
    contextMenuOrder: 1.57,
    precondition: "editorLangId == vba",
    run: (target) => {
      const model = target.getModel();
      const at = target.getPosition();
      const word = model && at ? model.getWordAtPosition(at) : null;
      if (!model || !at || !word) {
        bridge.shell?.notify("Put the caret on a local variable's name to make it a parameter.");
        return;
      }

      beginIntroduceParameter(
        bridge, model.getOffsetAt({ lineNumber: at.lineNumber, column: word.startColumn }));
    },
  });

  addAction({
    id: "xlide.moveToModule",
    label: "Move to Module...",
    contextMenuGroupId: "1_modification",
    contextMenuOrder: 1.58,
    precondition: "editorLangId == vba",
    run: (target) => {
      const model = target.getModel();
      const at = target.getPosition();
      if (!model || !at) {
        return;
      }

      beginMoveToModule(bridge, model.getOffsetAt(at));
    },
  });

  addAction({
    id: "xlide.inlineVariable",
    label: "Inline Variable",
    contextMenuGroupId: "1_modification",
    contextMenuOrder: 1.56,
    precondition: "editorLangId == vba",
    run: (target) => {
      const model = target.getModel();
      const at = target.getPosition();
      const word = model && at ? model.getWordAtPosition(at) : null;
      if (!model || !at || !word) {
        bridge.shell?.notify("Put the caret on a local variable's name to inline it.");
        return;
      }

      beginInlineVariable(bridge, model.getOffsetAt({ lineNumber: at.lineNumber, column: word.startColumn }));
    },
  });

  addAction({
    id: "xlide.extractVariable",
    label: "Extract Variable...",
    contextMenuGroupId: "1_modification",
    contextMenuOrder: 1.55,
    precondition: "editorLangId == vba && editorHasSelection",
    run: (target) => {
      const model = target.getModel();
      const at = target.getSelection();
      if (!model || !at || at.isEmpty()) {
        return;
      }

      beginExtractVariable(
        bridge, model.getOffsetAt(at.getStartPosition()), model.getOffsetAt(at.getEndPosition()));
    },
  });

  addAction({
    id: "xlide.encapsulateField",
    label: "Encapsulate Field",
    contextMenuGroupId: "1_modification",
    contextMenuOrder: 1.7,
    precondition: "editorLangId == vba",
    run: (target) => {
      const at = target.getPosition();
      const named = at ? fieldOn(target.getModel(), at.lineNumber) : null;
      if (named) {
        beginEncapsulateField(bridge, named);
      } else {
        bridge.shell?.notify("Put the caret on a Public variable's declaration to encapsulate it.");
      }
    },
  });

  addAction({
    id: "xlide.findAllReferences",
    label: "Find All References",
    contextMenuGroupId: "navigation",
    contextMenuOrder: 1.35,
    keybindings: [monaco.KeyMod.Shift | monaco.KeyCode.F12],
    run: (target) => {
      if (pqActions.findPowerQueryReferences(target)) {
        return;
      }
      void showReferences(bridge, target);
    },
  });

  addAction({
    id: "xlide.powerQuery.openExplorer",
    label: "Power Query: Open Explorer & Editor",
    precondition: "xlideHostIsExcel",
    run: () => pqActions.openPowerQueryExplorer(),
  });

  addAction({
    id: "xlide.powerQuery.newQuery",
    label: "Power Query: New Query...",
    precondition: "xlideHostIsExcel",
    run: () => pqActions.newPowerQuery(),
  });

  addAction({
    id: "xlide.powerQuery.refreshAll",
    label: "Power Query: Refresh All Queries",
    precondition: "xlideHostIsExcel",
    run: () => pqActions.refreshAllPowerQueries(),
  });

  addAction({
    id: "xlide.powerQuery.reload",
    label: "Power Query: Reload from Excel",
    precondition: "xlideHostIsExcel",
    run: () => pqActions.reloadPowerQueryList(),
  });

  addAction({
    id: "xlide.powerQuery.apply",
    label: "Power Query: Apply Current Query",
    precondition: "xlideIsPowerQuery",
    run: () => pqActions.applyCurrentPowerQuery(),
  });

  addAction({
    id: "xlide.powerQuery.discard",
    label: "Power Query: Discard Unapplied Changes",
    precondition: "xlideIsPowerQuery",
    run: () => pqActions.discardCurrentPowerQuery(),
  });

  addAction({
    id: "xlide.powerQuery.refreshCurrent",
    label: "Power Query: Refresh Current Query",
    precondition: "xlideIsPowerQuery",
    run: () => pqActions.refreshCurrentPowerQuery(),
  });

  addAction({
    id: "xlide.powerQuery.togglePreview",
    label: "Power Query: Toggle Live Preview",
    precondition: "xlideIsPowerQuery",
    run: () => pqActions.togglePowerQueryPreview(),
  });

  addAction({
    id: "xlide.powerQuery.format",
    label: "Power Query: Format M Formula",
    precondition: "xlideIsPowerQuery",
    run: (target) => pqActions.formatCurrentPowerQuery(target),
  });
}

/**
 * The margin's own menu, per editor. The editor would otherwise offer its text menu there,
 * which is a menu for a place the click was not.
 */
function installMarginMenu(
  editor: monaco.editor.IStandaloneCodeEditor,
  bridge: EditorBridge,
  documents: DocumentStore,
  multiProject: () => boolean,
): void {
  editor.onContextMenu((event) => {
    const kind = event.target.type;
    if (kind !== monaco.editor.MouseTargetType.GUTTER_GLYPH_MARGIN
      && kind !== monaco.editor.MouseTargetType.GUTTER_LINE_NUMBERS) {
      return;
    }

    event.event.preventDefault();
    event.event.stopPropagation();

    const line = event.target.position?.lineNumber;
    const model = editor.getModel();
    const id = model ? documents.idOf(model) : null;
    if (id && isPowerQueryFace(id)) {
      showContextMenu(event.event.posx, event.event.posy, [
        {
          label: "Copy Line Reference",
          enabled: line !== undefined,
          run: () => {
            if (line !== undefined) {
              const ref = multiProject() && id.project ? `${id.project}!${id.module} [PQ]:${line}` : `${id.module} [PQ]:${line}`;
              void navigator.clipboard?.writeText(ref).catch(() => {});
            }
          },
        },
      ]);
      return;
    }
    showContextMenu(event.event.posx, event.event.posy, [
      {
        label: "Toggle Breakpoint",
        enabled: line !== undefined,
        run: () => bridge.toggleBreakpoint(line ?? 1),
      },
      {
        label: "Clear All Breakpoints",
        run: () => bridge.runCommand({
          id: "clearAllBreakpoints",
          target: "host",
          icon: "",
          label: "Clear All Breakpoints",
        }),
      },
      {},
      {
        label: "Toggle Bookmark",
        enabled: line !== undefined && editor.getAction("xlide.bookmark.toggle") !== null,
        run: () => {
          if (line !== undefined) {
            editor.setPosition({ lineNumber: line, column: 1 });
            void editor.getAction("xlide.bookmark.toggle")?.run();
          }
        },
      },
      {
        label: "Copy Line Reference",
        enabled: line !== undefined && id !== null,
        run: () => {
          if (line !== undefined && id !== null) {
            const ref = multiProject() && id.project ? `${id.project}!${id.module}:${line}` : `${id.module}:${line}`;
            void navigator.clipboard?.writeText(ref).catch(() => {});
          }
        },
      },
      {},
      // The blame layer's own action, so the gutter offers it where a line's author is asked
      // about: on the line's number.
      {
        label: "Toggle Blame",
        enabled: editor.getAction("xlide.blame.toggle") !== null,
        run: () => void editor.getAction("xlide.blame.toggle")?.run(),
      },
    ]);
  });
}

/** The analyzer's completion kinds, mapped onto the editor's icons. */
const COMPLETION_KINDS: Record<string, monaco.languages.CompletionItemKind> = {
  method: monaco.languages.CompletionItemKind.Method,
  property: monaco.languages.CompletionItemKind.Property,
  event: monaco.languages.CompletionItemKind.Event,
  constant: monaco.languages.CompletionItemKind.Constant,
  enum: monaco.languages.CompletionItemKind.Enum,
  enumMember: monaco.languages.CompletionItemKind.EnumMember,
  global: monaco.languages.CompletionItemKind.Variable,
  codeName: monaco.languages.CompletionItemKind.File,
  variable: monaco.languages.CompletionItemKind.Variable,
  parameter: monaco.languages.CompletionItemKind.Variable,
  value: monaco.languages.CompletionItemKind.Value,
  procedure: monaco.languages.CompletionItemKind.Function,
  function: monaco.languages.CompletionItemKind.Function,
  runtime: monaco.languages.CompletionItemKind.Function,
  module: monaco.languages.CompletionItemKind.Module,
  type: monaco.languages.CompletionItemKind.Struct,
  object: monaco.languages.CompletionItemKind.Class,
  collection: monaco.languages.CompletionItemKind.Class,
  keyword: monaco.languages.CompletionItemKind.Keyword,
  color: monaco.languages.CompletionItemKind.Color,
};

/** Fast line-local check for whether `prefix` ends inside a VBA string literal or comment. */
function linePrefixIsInStringOrComment(prefix: string): boolean {
  let inString = false;
  for (let i = 0; i < prefix.length; i += 1) {
    const ch = prefix[i]!;
    if (inString) {
      if (ch === "\"") {
        if (prefix[i + 1] === "\"") {
          i += 1;
        } else {
          inString = false;
        }
      }
      continue;
    }
    if (ch === "\"") {
      inString = true;
    } else if (ch === "'") {
      return true;
    }
  }
  return inString;
}

/** True when the end of `prefix` sits inside a VBA comment (but NOT a string literal). */
function linePrefixIsInComment(prefix: string): boolean {
  let inString = false;
  for (let i = 0; i < prefix.length; i += 1) {
    const ch = prefix[i];
    if (inString) {
      if (ch === "\"") {
        if (prefix[i + 1] === "\"") {
          i += 1;
        } else {
          inString = false;
        }
      }
      continue;
    }
    if (ch === "\"") {
      inString = true;
    } else if (ch === "'") {
      return true;
    }
  }
  return false;
}

/**
 * Cheap client-side gate for auto-triggered completions so typing spaces or punctuation in
 * comments, strings, indentation, or after already-completed literals skips IPC completely.
 */
function shouldSkipAutoTrigger(linePrefix: string, triggerCharacter: string): boolean {
  if (linePrefixIsInStringOrComment(linePrefix)) {
    return true;
  }
  if (triggerCharacter === " ") {
    const trimmed = linePrefix.replace(/[ \t]+$/, "");
    if (trimmed.length === 0) {
      return true;
    }
    const last = trimmed[trimmed.length - 1]!;
    if (last === ")" || last === "\"") {
      return true;
    }
  }
  return false;
}

/** Replacement range at `position`, handling `#` directives, `$` suffixes, and `[Bracketed]` members. */
function completionRangeAt(model: monaco.editor.ITextModel, position: monaco.Position): monaco.Range {
  const line = model.getLineContent(position.lineNumber);
  const col0 = position.column - 1;

  // Bracketed member after a dot: `Me.[Unit` or `Me.[Unit Price]`.
  let openBracket = col0;
  while (openBracket > 0 && line[openBracket - 1] !== "[" && line[openBracket - 1] !== "]") {
    openBracket -= 1;
  }
  if (openBracket > 0 && line[openBracket - 1] === "[" && /\.[ \t]*$/.test(line.slice(0, openBracket - 1))) {
    const closeBracket = line.indexOf("]", openBracket);
    const end0 = closeBracket >= 0 ? closeBracket + 1 : col0;
    return new monaco.Range(position.lineNumber, openBracket, position.lineNumber, end0 + 1);
  }

  let start = col0;
  if (start > 0 && line[start - 1] === "$" && /[\p{L}\p{M}0-9_]/u.test(line[start - 2] ?? "")) {
    start -= 1;
  }
  while (start > 0 && /[\p{L}\p{M}0-9_]/u.test(line[start - 1]!)) {
    start -= 1;
  }
  if (start > 0 && line[start - 1] === "#" && /^[ \t]*$/.test(line.slice(0, start - 1))) {
    start -= 1;
  }

  let end = col0;
  while (end < line.length && /[\p{L}\p{M}0-9_]/u.test(line[end]!)) {
    end += 1;
  }
  if (end > start && line[end] === "$") {
    end += 1;
  }

  return new monaco.Range(position.lineNumber, start + 1, position.lineNumber, end + 1);
}

function toSuggestion(item: HostCompletionItem, range: monaco.Range): monaco.languages.CompletionItem {
  const insertText = item.insertText ?? item.label;
  // Show enum/color numeric values inline on every row (Monaco only shows `detail` on the
  // focused row, whereas CompletionItemLabel.description renders on every visible row).
  let label: string | monaco.languages.CompletionItemLabel = item.label;
  if ((item.kind === "enumMember" || item.kind === "color") && item.detail) {
    const eqIndex = item.detail.indexOf(" = ");
    if (eqIndex >= 0) {
      label = {
        label: item.label,
        description: item.detail.slice(eqIndex + 1),
      };
    }
  }

  const suggestion: monaco.languages.CompletionItem = {
    label,
    kind: COMPLETION_KINDS[item.kind] ?? monaco.languages.CompletionItemKind.Text,
    insertText,
    range,
  };

  if (item.detail) {
    suggestion.detail = item.detail;
  }
  if (item.documentation) {
    suggestion.documentation = { value: item.documentation };
  }
  if (item.filterText) {
    suggestion.filterText = item.filterText;
  } else if (typeof label !== "string") {
    suggestion.filterText = item.label;
  }
  if (item.sortText) {
    suggestion.sortText = item.sortText;
  }

  // The engine's snippet placeholders use the editor's own snippet syntax; plain text must not
  // be parsed as it, or a literal dollar sign in an insertion would vanish.
  if (insertText.includes("${") || insertText.includes("$0")) {
    suggestion.insertTextRules = monaco.languages.CompletionItemInsertTextRule.InsertAsSnippet;
  }

  return suggestion;
}

// One bundle, two documents: the editor surface, and the Object Browser palette the host
// opens in its own floating window. The palette wants none of the editor's machinery -
// no Monaco boot, no shell, no bridge - so it takes its own door before any of that starts.
//
// Both documents get the one thing every surface owes: whatever ends in an ellipsis says the
// rest on hover (#193). A listener on the document, so it needs nothing either boot builds.
installOverflowTips();

const entry = new URLSearchParams(window.location.search).get("view") === "objbrowser"
  ? bootObjectBrowserPage
  : boot;

if (document.readyState === "loading") {
  document.addEventListener("DOMContentLoaded", entry, { once: true });
} else {
  entry();
}
