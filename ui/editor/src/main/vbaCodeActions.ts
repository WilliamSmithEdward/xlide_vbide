import * as monaco from "monaco-editor/editor/editor.api.js";
import { alignAsInTextEdits, type AlignAsOptions } from "../alignas.js";
import { resolveCodeStyleSettings, type CodeStyleConfig } from "../codestyle/index.js";
import {
  MARKER_OWNER,
  type EditorBridge,
  type HostCodeAction,
  type HostRefactorCandidate,
} from "../bridge.js";
import { POWER_QUERY_FACE } from "../documents.js";
import { onDidChangeUiLanguage, uiT } from "../i18n.js";
import {
  beginEncapsulateField,
  beginExtractMethod,
  beginExtractVariable,
  beginImplementInterface,
  beginInlineVariable,
  beginIntroduceParameter,
  beginMoveToModule,
  extractRange,
  fieldOn,
  implementsOn,
  procedureOn,
  refreshRuleKeys,
  setRuleTitles,
  setTurnOffableCodes,
} from "../mainRefactorings.js";
import { formatDiagnosticRuleLabel } from "../rulelabel.js";
import { currentSettings } from "../settings.js";
import type { Shell } from "../shell.js";
import { VBA_LANGUAGE_ID } from "../vba.js";
import type { Workspace } from "../workspace.js";
import type { PowerQueryRuntime } from "./powerQueryRuntime.js";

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

export interface VbaCodeActionsDeps {
  bridge: EditorBridge;
  getWorkspace: () => Workspace;
  getShell: () => Shell | undefined;
  pqRuntime: PowerQueryRuntime;
}

export interface VbaCodeActionsRegistration {
  codeActionProvider: monaco.languages.CodeActionProvider;
  offRules(): Promise<Set<string>>;
  problemQuickFixes(
    module: string,
    project: string | null,
    line: number,
    column: number,
    face?: string,
  ): Promise<{ title: string; run: () => void }[] | null>;
}

function quickFixAlignOptions(
  cs: CodeStyleConfig,
): Pick<AlignAsOptions, "style" | "minGap" | "maxColumn"> | null {
  if (!cs.enabled || !cs.autoStyle.onQuickFix) {
    return null;
  }
  const resolved = resolveCodeStyleSettings(cs);
  const alignRule = resolved.rules["align-declarations"];
  if (!alignRule) {
    return null;
  }
  const style = alignRule["style"] === "column" ? "column" : "compact";
  const minGap = typeof alignRule["min-gap"] === "number" ? alignRule["min-gap"] : 1;
  const maxColumn = typeof alignRule["max-column"] === "number" ? alignRule["max-column"] : 0;
  return { style, minGap, maxColumn };
}

export function registerVbaCodeActions(deps: VbaCodeActionsDeps): VbaCodeActionsRegistration {
  const { bridge, getWorkspace, getShell, pqRuntime } = deps;

  /**
   * A finding's quick fixes, from the host, for a module whose text the page holds: what the
   * lightbulb would show at the squiggle, each with the act of applying it. A host-performed fix
   * posts its command; a text fix edits the module's model, the same road the lightbulb's edit
   * takes, so the host hears it as typing. Null for a module the page has no model for.
   */
  const problemQuickFixes = async (
    module: string,
    project: string | null,
    line: number,
    column: number,
    face?: string,
  ): Promise<{ title: string; run: () => void }[] | null> => {
    if (face === POWER_QUERY_FACE) {
      return pqRuntime.getQuickFixes(module, project, line, column);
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
    // Warm the localized rule catalog in parallel so Problems menu items have localized rule titles.
    const [rawActions] = await Promise.all([
      bridge.requestCodeActions(start, end, { module, project }),
      loadRuleCatalog(),
    ]);
    const offered = rawActions.filter((action) => !action.refused);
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
          getShell()?.notify(uiT("ui.vbide.vba.moduleChangedBeforeFix"));
          return;
        }
        // Skip multi-line declaration-block widening while paused in Break Mode (#607): VBE7
        // refuses edits to existing Dim lines without Reset, whereas inserting the new Dim alone
        // stays Edit-and-Continue safe.
        const alignOpts = bridge.isInBreakMode()
          ? null
          : quickFixAlignOptions(currentSettings().codeStyle);
        const editsToApply = alignOpts
          ? alignAsInTextEdits(model.getValue(), action.edits, alignOpts)
          : action.edits;
        model.pushEditOperations(
          [],
          editsToApply.map((edit) => ({
            range: monaco.Range.fromPositions(
              model.getPositionAt(edit.start),
              model.getPositionAt(edit.end),
            ),
            text: edit.text,
          })),
          () => null,
        );
      },
    }));
  };

  /**
   * The analyzer rule metadata (which codes permit `off` and each rule's active-locale title),
   * cached per UI language and refreshed automatically on language switch (#606).
   */
  type RuleCatalogSnapshot = { offable: Set<string>; titles: Map<string, string> };
  let ruleCatalogEpoch = 0;
  let ruleCatalogMemo: Promise<RuleCatalogSnapshot> | null = null;
  const loadRuleCatalog = (): Promise<RuleCatalogSnapshot> => {
    const epoch = ruleCatalogEpoch;
    ruleCatalogMemo ??= bridge
      .requestAnalysisRules()
      .then((answer) => {
        if (!answer) {
          // "Not yet" rather than "none": the next lightbulb asks again.
          if (epoch === ruleCatalogEpoch) {
            ruleCatalogMemo = null;
          }
          return { offable: new Set<string>(), titles: new Map<string, string>() };
        }

        const offable = new Set<string>();
        const titles = new Map<string, string>();
        for (const rule of answer.rules ?? []) {
          if ((rule.allowed ?? []).includes("off")) {
            offable.add(rule.code);
          }
          if (typeof rule.title === "string" && rule.title.trim().length > 0) {
            titles.set(rule.code, rule.title);
          }
        }

        if (epoch === ruleCatalogEpoch) {
          // The SYNCHRONOUS copy, for the menus. A context menu builds its items in one tick and a
          // Monaco precondition is read in one tick; neither can await, so they read this and it
          // fills shortly after boot. Until then the machine-wide entries stay hidden, which errs
          // the right way - a menu item that appears late beats one that appears and cannot apply.
          setTurnOffableCodes(offable);
          setRuleTitles(titles);
          refreshRuleKeys.forEach((refresh) => refresh());
        }
        return { offable, titles };
      })
      .catch(() => {
        if (epoch === ruleCatalogEpoch) {
          ruleCatalogMemo = null;
        }
        return { offable: new Set<string>(), titles: new Map<string, string>() };
      });
    return ruleCatalogMemo;
  };
  const offRules = (): Promise<Set<string>> => loadRuleCatalog().then((catalog) => catalog.offable);
  onDidChangeUiLanguage(() => {
    ruleCatalogEpoch++;
    ruleCatalogMemo = null;
    void loadRuleCatalog();
  });

  const codeActionProvider: monaco.languages.CodeActionProvider = {
    provideCodeActions: async (model, range): Promise<LightbulbList> => {
      const none: LightbulbList = { actions: [], withheld: [], dispose: () => {} };
      if (model !== bridge.hostActiveModel()) {
        return none;
      }
      const version = model.getVersionId();

      // FROM THE EDITOR'S SELECTION, not from the range this was asked over. Monaco hands a
      // provider the word or the line under a bare caret, so reading the argument offers
      // "Extract method..." in every lightbulb on the surface - beside the fix for the squiggle
      // the developer opened it for, proposing to extract a line they had not selected.
      const editor = getWorkspace().activeEditor();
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
              title: uiT("ui.vbide.action.extractVariable"),
              kind: "refactor.extract.constant",
              command: {
                id: EXTRACT_VARIABLE_COMMAND,
                title: uiT("ui.vbide.action.extractVariable"),
                arguments: [from, to],
              },
            },
          });
        }
      }

      if (selected) {
        offers.push({
          candidate: {
            kind: "extractMethod",
            startLine: selected.startLine,
            endLine: selected.endLine,
          },
          action: {
            title: uiT("ui.vbide.action.extractMethod"),
            kind: "refactor.extract.function",
            command: {
              id: EXTRACT_METHOD_COMMAND,
              title: uiT("ui.vbide.action.extractMethod"),
              arguments: [selected.startLine, selected.endLine],
            },
          },
        });
      }

      if (promised) {
        offers.push({
          candidate: { kind: "implementInterface", interfaceName: promised },
          action: {
            title: uiT("ui.vbide.lightbulb.implementMembers", { iface: promised }),
            kind: "refactor.rewrite",
            command: {
              id: IMPLEMENT_INTERFACE_COMMAND,
              title: uiT("ui.vbide.action.implementInterface"),
              arguments: [promised],
            },
          },
        });
      }

      // A caret on a name, which is where inlining a local or making it a parameter is asked for.
      if (onEditor && selection.isEmpty()) {
        const word = model.getWordAtPosition(selection.getStartPosition());
        if (word && !promised && !declaredField) {
          const offset = model.getOffsetAt({
            lineNumber: selection.startLineNumber,
            column: word.startColumn,
          });
          offers.push({
            candidate: { kind: "introduceParameter", offset },
            action: {
              title: uiT("ui.vbide.lightbulb.makeParameter", { name: word.word }),
              kind: "refactor.rewrite",
              command: {
                id: INTRODUCE_PARAMETER_COMMAND,
                title: uiT("ui.vbide.action.introduceParameter"),
                arguments: [offset],
              },
            },
          });
          offers.push({
            candidate: { kind: "inlineVariable", offset },
            action: {
              title: uiT("ui.vbide.lightbulb.inlineVariable", { name: word.word }),
              kind: "refactor.inline",
              command: {
                id: INLINE_VARIABLE_COMMAND,
                title: uiT("ui.vbide.action.inlineVariable"),
                arguments: [offset],
              },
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
            title: uiT("ui.vbide.action.moveToModule"),
            kind: "refactor.move",
            command: {
              id: MOVE_TO_MODULE_COMMAND,
              title: uiT("ui.vbide.action.moveToModule"),
              arguments: [offset],
            },
          },
        });
      }

      if (declaredField) {
        offers.push({
          candidate: { kind: "encapsulateField", fieldName: declaredField },
          action: {
            title: uiT("ui.vbide.lightbulb.encapsulateField", { name: declaredField }),
            kind: "refactor.rewrite",
            command: {
              id: ENCAPSULATE_FIELD_COMMAND,
              title: uiT("ui.vbide.action.encapsulateField"),
              arguments: [declaredField],
            },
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
              model.getOffsetAt(range.getEndPosition()),
            ),
        offers.length === 0
          ? Promise.resolve<(string | null)[] | null>([])
          : bridge.requestRefactorings(offers.map((one) => one.candidate)),
      ]);

      // Discard stale offsets if the model was edited, switched, or disposed while awaiting.
      if (
        model.isDisposed() ||
        model.getVersionId() !== version ||
        model !== bridge.hostActiveModel()
      ) {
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
        const matchingMarkers = markers.filter(
          (marker) =>
            marker.code === action.code &&
            marker.startLineNumber === start.lineNumber &&
            marker.startColumn === start.column &&
            marker.endLineNumber === end.lineNumber &&
            marker.endColumn === end.column,
        );

        // A HOST-PERFORMED fix carries a command and no edits: choosing it posts the command
        // back rather than editing the model. Applying annotations to a module's attributes is
        // one - it re-imports the module, which is not a text edit anybody could apply here.
        if (action.command) {
          return {
            title: action.title,
            kind: "quickfix",
            isPreferred: action.isPreferred,
            ...(matchingMarkers.length > 0 ? { diagnostics: matchingMarkers } : {}),
            command: {
              id: HOST_ACTION_COMMAND,
              title: action.title,
              arguments: [action.command, action.arguments ?? []],
            },
          };
        }

        // Skip multi-line declaration-block widening while paused in Break Mode (#607): VBE7
        // refuses edits to existing Dim lines without Reset, whereas inserting the new Dim alone
        // stays Edit-and-Continue safe.
        const alignOpts = bridge.isInBreakMode()
          ? null
          : quickFixAlignOptions(currentSettings().codeStyle);
        const editsToApply = alignOpts
          ? alignAsInTextEdits(model.getValue(), action.edits, alignOpts)
          : action.edits;
        return {
          title: action.title,
          kind: "quickfix",
          isPreferred: action.isPreferred,
          ...(matchingMarkers.length > 0 ? { diagnostics: matchingMarkers } : {}),
          edit: {
            edits: editsToApply.map((edit) => ({
              resource: model.uri,
              versionId: version,
              textEdit: {
                range: monaco.Range.fromPositions(
                  model.getPositionAt(edit.start),
                  model.getPositionAt(edit.end),
                ),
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
        const catalog = await loadRuleCatalog();
        const turnOffable = catalog.offable;
        if (
          model.isDisposed() ||
          model.getVersionId() !== version ||
          model !== bridge.hostActiveModel()
        ) {
          return none;
        }
        bridge.trace(
          `quickFixes: ${markers.length} marker(s), codes ` +
            markers.map((m) => JSON.stringify(m.code)).join(",") +
            `; offable ${turnOffable.size}`,
        );
        const offeredCodes = new Set<string>();
        for (const marker of markers) {
          const code = typeof marker.code === "string" ? marker.code : (marker.code?.value ?? "");
          if (code.length === 0 || offeredCodes.has(code) || !turnOffable.has(code)) {
            continue;
          }

          offeredCodes.add(code);
          const ruleLabel = formatDiagnosticRuleLabel(code, catalog.titles.get(code));
          actions.push({
            title: uiT("ui.vbide.lightbulb.turnOffRule", { code: ruleLabel }),
            kind: "quickfix",
            diagnostics: [marker],
            command: {
              id: TURN_OFF_RULE_COMMAND,
              title: uiT("ui.vbide.action.turnOffRuleMachine"),
              arguments: [code],
            },
          });
        }
      }

      return { actions, withheld, dispose: () => {} };
    },
  };

  // The command the lightbulb's machine-wide entry runs. Registered once, page-wide: Monaco
  // routes a code action's `command` through its command service, and an unregistered id is a
  // menu item that silently does nothing.
  monaco.editor.registerCommand(
    HOST_ACTION_COMMAND,
    (_accessor, command: string, args: (string | null)[]) => {
      bridge.hostAction(command, args ?? []);
    },
  );
  monaco.editor.registerCommand(TURN_OFF_RULE_COMMAND, (_accessor, code: string) => {
    bridge.setRuleSeverity(code, "off");
  });

  monaco.editor.registerCommand(
    EXTRACT_METHOD_COMMAND,
    (_accessor, startLine: number, endLine: number) => {
      beginExtractMethod(bridge, startLine, endLine);
    },
  );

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
      "quickfix",
      "refactor.extract.function",
      "refactor.extract.constant",
      "refactor.rewrite",
      "refactor.inline",
      "refactor.move",
    ],
  });

  return {
    codeActionProvider,
    offRules,
    problemQuickFixes,
  };
}
