import * as monaco from "monaco-editor/editor/editor.api.js";
import type { EditorBridge, HostLocation, HostRenameAnswer } from "./bridge.js";
import { docUriOf, type DocumentId } from "./documents.js";
import { openExtractDialog } from "./extractdialog.js";
import { localizeHostMessage } from "./hostmessagei18n.js";
import { uiT, uiTPlural } from "./i18n.js";
import "./i18nCatalog.js";
import { openReferencesDialog } from "./referencesdialog.js";
import { formatDiagnosticRuleLabel } from "./rulelabel.js";

export const SUPPRESSION_DIRECTIVE_CODE = "analysis-suppression-directive";

let turnOffableCodesState: Set<string> | null = null;
export function getTurnOffableCodes(): Set<string> | null {
  return turnOffableCodesState;
}
export function setTurnOffableCodes(codes: Set<string> | null): void {
  turnOffableCodesState = codes;
}

let ruleTitlesByCodeState: Map<string, string> = new Map();
export function setRuleTitles(titles: Map<string, string>): void {
  ruleTitlesByCodeState = titles;
}
export function formatRuleLabelForCode(code: string): string {
  return formatDiagnosticRuleLabel(code, ruleTitlesByCodeState.get(code));
}

export const refreshRuleKeys: Array<() => void> = [];

export const SEMANTIC_TOKEN_TYPES = [
  "class",
  "enum",
  "struct",
  "type",
  "variable",
  "function",
  "enumMember",
];

export const SEMANTIC_TOKEN_MODIFIERS = ["defaultLibrary"];

export const offeredTargets = new Map<string, HostLocation>();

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
export function toEditorLocations(
  bridge: EditorBridge,
  locations: readonly HostLocation[],
): monaco.languages.Location[] {
  return locations.map((location) => {
    // An open module's own model URI, not a rebuilt one: both come from the same parts, but the
    // model already exists and its spelling is the one the editor knows it by.
    const uri =
      bridge.modelForLocation(location)?.uri ?? docUriOf(location.module, location.project ?? null);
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
        location.column + location.length,
      ),
    };
  });
}

/**
 * What to tell the developer a rename did. The count of modules matters more than the count of
 * uses: a rename that reached four modules is a rename that reached modules they cannot see, and
 * that is the fact worth putting on screen.
 */
export function renameSummary(answer: HostRenameAnswer, newName: string): string {
  const uses = uiTPlural(
    "ui.vbide.refactor.useCountOne",
    "ui.vbide.refactor.useCountMany",
    answer.replaced,
  );
  if (answer.modules.length === 1) {
    return uiT("ui.vbide.refactor.renamedInModule", {
      name: newName,
      uses,
      module: answer.modules[0] ?? "",
    });
  }
  return uiT("ui.vbide.refactor.renamedInModules", {
    name: newName,
    uses,
    count: answer.modules.length,
    modules: answer.modules.join(", "),
  });
}

/**
 * The lines an extraction would take, or null when the selection is not one it can work on.
 *
 * WHOLE LINES, whatever was dragged. A selection that starts mid-statement is a selection of a
 * statement as far as a developer is concerned, and rounding it here - once - is what keeps the
 * surface, the api and the engine from each rounding it differently. A trailing line the caret
 * merely landed on, column 1 with nothing selected on it, is not part of the selection.
 */
export function extractRange(
  selection: monaco.IRange | null,
): { startLine: number; endLine: number } | null {
  if (!selection) {
    return null;
  }

  const empty =
    selection.startLineNumber === selection.endLineNumber &&
    selection.startColumn === selection.endColumn;
  if (empty) {
    return null;
  }

  const startLine = selection.startLineNumber;
  const endLine =
    selection.endLineNumber > startLine && selection.endColumn === 1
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
export function implementsOn(model: monaco.editor.ITextModel | null, line: number): string | null {
  if (!model || line < 1 || line > model.getLineCount()) {
    return null;
  }

  // The qualified `Project.IStore` form is legal and the engine takes either, so both are matched
  // and the bare name is what the menu says.
  const named =
    /^\s*Implements\s+([\p{L}_][\p{L}\p{M}\p{N}_]*(?:\.[\p{L}_][\p{L}\p{M}\p{N}_]*)?)/iu.exec(
      model.getLineContent(line),
    );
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
export function fieldOn(model: monaco.editor.ITextModel | null, line: number): string | null {
  if (!model || line < 1 || line > model.getLineCount()) {
    return null;
  }

  // NOT `Dim`, which at module level means Private - a thing Encapsulate Field refuses anyway -
  // and inside a procedure means a LOCAL, where the entry was appearing on every `Dim` a
  // developer had their caret in, and taking the place of the Inline entry that belongs there.
  const declared =
    /^\s*(?:Public|Friend|Global)\s+(?:WithEvents\s+)?([\p{L}_][\p{L}\p{M}\p{N}_]*)/iu.exec(
      model.getLineContent(line),
    );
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
export function procedureOn(model: monaco.editor.ITextModel | null, line: number): string | null {
  if (!model || line < 1 || line > model.getLineCount()) {
    return null;
  }

  const declared =
    /^\s*(?:(?:Public|Private|Friend)\s+)?(?:Static\s+)?(?:Sub|Function|Property\s+(?:Get|Let|Set))\s+([\p{L}_][\p{L}\p{M}\p{N}_]*)/iu.exec(
      model.getLineContent(line),
    );
  return declared ? (declared[1] as string) : null;
}

/** Encapsulate Field, from the lightbulb or the menu. Nothing to name: the property takes the
 * variable's own name, which is what keeps every use of it working. */
export function beginEncapsulateField(bridge: EditorBridge, fieldName: string): void {
  void bridge.requestEncapsulateField(fieldName).then((answer) => {
    if (answer.refused) {
      bridge.shell?.notify(localizeHostMessage(answer.refused, uiT));
      return;
    }

    bridge.shell?.notify(
      uiT("ui.vbide.refactor.encapsulatedNotice", {
        field: answer.field,
        backingField: answer.backingField,
        accessors: answer.accessors.join(", "),
      }),
    );
  });
}

/**
 * Implement Interface, from wherever it was asked for. Nothing is asked of the developer: the
 * members, their names and their signatures all belong to the interface.
 */
export function beginImplementInterface(bridge: EditorBridge, interfaceName?: string): void {
  void bridge.requestImplementInterface(interfaceName).then((answer) => {
    if (answer.refused) {
      bridge.shell?.notify(localizeHostMessage(answer.refused, uiT));
      return;
    }

    const members = uiTPlural(
      "ui.vbide.refactor.memberCountOne",
      "ui.vbide.refactor.memberCountMany",
      answer.added.length,
    );
    bridge.shell?.notify(
      uiT("ui.vbide.refactor.implementedInterfaceNotice", {
        members,
        interfaces: answer.interfaces.join(", "),
        added: answer.added.join(", "),
      }),
    );
  });
}

/**
 * Move to Module, from the menu. The module to move INTO is the one thing the developer has to
 * say, so it comes through the same dialog the other two use, with its own words.
 */
export function beginMoveToModule(bridge: EditorBridge, offset: number): void {
  openExtractDialog(
    "",
    async (name) => {
      const answer = await bridge.requestMoveToModule(offset, name);
      if (!answer.refused) {
        if (answer.requalified > 0) {
          const calls = uiTPlural(
            "ui.vbide.refactor.qualifiedCallCountOne",
            "ui.vbide.refactor.qualifiedCallCountMany",
            answer.requalified,
          );
          bridge.shell?.notify(
            uiT("ui.vbide.refactor.movedWithCallsNotice", {
              moved: answer.moved,
              from: answer.from,
              to: answer.to,
              calls,
            }),
          );
        } else {
          bridge.shell?.notify(
            uiT("ui.vbide.refactor.movedNotice", {
              moved: answer.moved,
              from: answer.from,
              to: answer.to,
            }),
          );
        }
      }

      return { signature: answer.to, refused: answer.refused };
    },
    uiT("ui.vbide.refactor.moveToModuleHeading"),
    uiT("ui.vbide.refactor.moveToModuleField"),
  );
}

/**
 * Introduce Parameter, from the lightbulb or the menu. Nothing to name: the parameter takes the
 * local's own name, and the value the callers pass is what the local was assigned.
 */
export function beginIntroduceParameter(bridge: EditorBridge, offset: number): void {
  void bridge.requestIntroduceParameter(offset).then((answer) => {
    if (answer.refused) {
      bridge.shell?.notify(localizeHostMessage(answer.refused, uiT));
      return;
    }

    const sites = uiTPlural(
      "ui.vbide.refactor.callSiteCountOne",
      "ui.vbide.refactor.callSiteCountMany",
      answer.callSites,
    );
    bridge.shell?.notify(
      uiT("ui.vbide.refactor.introducedParameterNotice", {
        parameter: answer.parameter,
        procedure: answer.procedure,
        sites,
        value: answer.value,
      }),
    );
  });
}

/** Inline Variable, from the lightbulb or the menu. Nothing to name: the value is in the code. */
export function beginInlineVariable(bridge: EditorBridge, offset: number): void {
  void bridge.requestInlineVariable(offset).then((answer) => {
    if (answer.refused) {
      bridge.shell?.notify(localizeHostMessage(answer.refused, uiT));
      return;
    }

    const uses = uiTPlural(
      "ui.vbide.refactor.useCountOne",
      "ui.vbide.refactor.useCountMany",
      answer.replaced,
    );
    bridge.shell?.notify(
      uiT("ui.vbide.refactor.inlinedVariableNotice", {
        variable: answer.variable,
        value: answer.value,
        uses,
      }),
    );
  });
}

/**
 * Extract Variable, from the lightbulb or the menu. The name is asked for in the same dialog
 * Extract Method uses - one field, and it stays up carrying a refusal.
 */
export function beginExtractVariable(
  bridge: EditorBridge,
  startOffset: number,
  endOffset: number,
): void {
  openExtractDialog(
    suggestUniqueIdentifier(bridge.hostActiveModel(), "value"),
    async (name) => {
      const answer = await bridge.requestExtractVariable(startOffset, endOffset, name);
      if (!answer.refused) {
        bridge.shell?.notify(
          uiT("ui.vbide.refactor.extractedVariableNotice", {
            variable: answer.variable,
            declaredType: answer.declaredType,
            expression: answer.expression,
          }),
        );
      }

      return { signature: answer.declaredType, refused: answer.refused };
    },
    uiT("ui.vbide.refactor.extractVariableHeading"),
    uiT("ui.vbide.refactor.extractVariableField"),
  );
}

/**
 * Extract Method, from wherever it was asked for: the lightbulb, the right-click menu, or the
 * api. One function, so the three cannot come to mean three different things.
 *
 * The name is asked for here and the work is the host's. Nothing is edited on this side even
 * when the module has a tab open, because the module is the host's copy and the surface's job
 * is to show what it says afterwards - which the ordinary document sync does.
 */
export function beginExtractMethod(bridge: EditorBridge, startLine: number, endLine: number): void {
  openExtractDialog(
    suggestUniqueIdentifier(bridge.hostActiveModel(), "Extracted"),
    async (name) => {
      const answer = await bridge.requestExtractMethod(startLine, endLine, name);
      if (!answer.refused) {
        bridge.shell?.notify(
          uiT("ui.vbide.refactor.extractedMethodNotice", {
            procedure: answer.procedure,
            from: answer.from,
            signature: answer.signature,
          }),
        );
      }

      return { signature: answer.signature, refused: answer.refused };
    },
  );
}

/**
 * Picks `${prefix}N` (starting at 1) by scanning the model text once in O(N) so consecutive
 * extractions never default to an identifier already present in the module.
 */
export function suggestUniqueIdentifier(
  model: monaco.editor.ITextModel | null,
  prefix: string,
): string {
  const text = model?.getValue() ?? "";
  if (!text) {
    return `${prefix}1`;
  }
  const taken = new Set<number>();
  const pattern = new RegExp(`\\b${prefix}(\\d+)\\b`, "gi");
  let match: RegExpExecArray | null;
  while ((match = pattern.exec(text)) !== null) {
    const n = Number(match[1]);
    if (Number.isSafeInteger(n) && n >= 1) {
      taken.add(n);
    }
  }
  let number = 1;
  while (taken.has(number)) {
    number += 1;
  }
  return `${prefix}${number}`;
}

/** Options controlling which sites a references lookup includes (#614). */
export interface ReferencesRequestOptions {
  /** Include the declaration itself (true for Shift+F12, false for CodeLens). */
  includeDeclaration?: boolean;
  /** Exclude self return-value slot writes inside a Function or Property Get (true for CodeLens). */
  excludeReturnAssignments?: boolean;
}

/**
 * Every use of the symbol at the caret, in xlide's own list. One function, so the key and the
 * right-click entry cannot show two different things.
 */
export async function referencesAt(
  bridge: EditorBridge,
  model: monaco.editor.ITextModel,
  position: monaco.Position,
  named?: DocumentId | null,
  options?: ReferencesRequestOptions,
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
    found: await bridge.requestNavigation(
      model.getOffsetAt(position),
      true,
      options?.includeDeclaration ?? true,
      named,
      options?.excludeReturnAssignments ?? false,
    ),
  };
}

export async function showReferences(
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
export async function showReferencesAt(
  bridge: EditorBridge,
  model: monaco.editor.ITextModel,
  position: monaco.Position,
  named?: DocumentId | null,
  options?: ReferencesRequestOptions,
): Promise<boolean> {
  const answer = await referencesAt(bridge, model, position, named, options);
  if (!answer) {
    return false;
  }

  let emptyReason: string | undefined;
  let onRetryAnalysis: (() => void) | undefined;
  if (answer.found.length === 0) {
    const status = bridge.analysisStatus();
    if (status === "unavailable") {
      const base = uiT("ui.vbide.references.engineUnavailable");
      const detail = bridge.analysisStatusDetail();
      emptyReason = detail ? `${base} (${detail})` : base;
      onRetryAnalysis = () => {
        bridge.runCommand({ id: "reanalyse", target: "host" });
      };
    } else if (status === "starting" || status === "restarting") {
      emptyReason = uiT("ui.vbide.references.engineStarting");
    }
  }

  openReferencesDialog(answer.word || uiT("ui.vbide.references.thisSymbol"), answer.found, {
    navigate: (module, line, column, project) =>
      bridge.navigate(module, line, column, false, project ?? undefined),
    ...(emptyReason ? { emptyReason } : {}),
    ...(onRetryAnalysis ? { onRetryAnalysis } : {}),
  });

  return true;
}

/** A range of nothing, which is what a refused rename has to carry alongside its reason. */
export function emptyRangeAt(position: monaco.Position): monaco.Range {
  return new monaco.Range(
    position.lineNumber,
    position.column,
    position.lineNumber,
    position.column,
  );
}

export function modifierBits(modifiers: readonly string[] | null | undefined): number {
  let bits = 0;
  for (const modifier of modifiers ?? []) {
    const at = SEMANTIC_TOKEN_MODIFIERS.indexOf(modifier);
    if (at >= 0) {
      bits |= 1 << at;
    }
  }
  return bits;
}
