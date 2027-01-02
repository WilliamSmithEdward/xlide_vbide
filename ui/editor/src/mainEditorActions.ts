import * as monaco from "monaco-editor/editor/editor.api.js";
import { MenuId, MenuRegistry } from "monaco-editor/platform/actions/common/actions.js";
import { ContextKeyExpr } from "monaco-editor/platform/contextkey/common/contextkey.js";
import { EditorExtensionsRegistry } from "monaco-editor/editor/browser/editorExtensions.js";
import { MARKER_OWNER, type EditorBridge, type HostCompletionItem } from "./bridge.js";
import { modelCanCarryBreakpoint } from "./bridgeHelpers.js";
import { showContextMenu } from "./contextmenu.js";
import { DocumentStore, HISTORY_URI_SCHEME, isHistoryFace, isPowerQueryFace } from "./documents.js";
import { POWER_QUERY_LANGUAGE_ID } from "./powerquery/mLanguage.js";
import { onDidChangeUiLanguage, uiT } from "./i18n.js";
import { alignAsKeywords } from "./alignas.js";
import {
  isLineContinuationCursor,
  linePrefixIsInComment,
  linePrefixIsInStringOrComment,
  shouldSkipAutoTrigger,
} from "./completiongate.js";
import { alignSelectCaseSnippetToCodeStyle, shouldIndentCaseArms } from "./selectcaseindent.js";
import { currentSettings } from "./settings.js";
import {
  buildProcedureDocComment,
  hasDocCommentAbove,
  parseProcedureAtLine,
} from "./doccomment.js";
import { generateClassProperties, wrapProcedureInErrorHandler } from "./vbarefactors.js";
import { indentSnippetBlankLines } from "./smartenteroptions.js";
import { VBA_LANGUAGE_ID } from "./vba.js";
import {
  SUPPRESSION_DIRECTIVE_CODE,
  beginEncapsulateField,
  beginExtractMethod,
  beginExtractVariable,
  beginImplementInterface,
  beginInlineVariable,
  beginIntroduceParameter,
  beginMoveToModule,
  extractRange,
  fieldOn,
  getTurnOffableCodes,
  implementsOn,
  refreshRuleKeys,
  showReferences,
} from "./mainRefactorings.js";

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
const BLOCK_COMMENT_ACTIONS = new Set([
  "editor.action.blockComment",
  "editor.foldAllBlockComments",
]);

export function withdrawBlockCommentActions(): void {
  for (const action of EditorExtensionsRegistry.getEditorActions()) {
    if (BLOCK_COMMENT_ACTIONS.has(action.id)) {
      action.precondition = ContextKeyExpr.and(
        action.precondition,
        ContextKeyExpr.notEquals("editorLangId", VBA_LANGUAGE_ID),
      );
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
export function foldPeekIntoTheMenu(): void {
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
export function registerHostActions(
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
    openLanguagePicker: () => void;
    openCodeStyle: () => void;
  },
): void {
  const disposables: monaco.IDisposable[] = [];
  const actionDisposables: monaco.IDisposable[] = [];
  const addAction = (descriptor: monaco.editor.IActionDescriptor): void => {
    actionDisposables.push(editor.addAction(descriptor));
  };

  const hostIsExcelKey = editor.createContextKey<boolean>(
    "xlideHostIsExcel",
    pqActions.isPowerQueryHost(),
  );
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
  const hostActions: Array<[string, string, string, number, number]> = [
    ["xlide.run", "ui.vbide.action.runSubUserForm", "run", monaco.KeyCode.F5, 1],
    [
      "xlide.runToCursor",
      "ui.vbide.action.runToCursor",
      "runToCursor",
      monaco.KeyMod.CtrlCmd | monaco.KeyCode.F8,
      2,
    ],
    [
      "xlide.toggleBreakpoint",
      "ui.vbide.action.toggleBreakpoint",
      "toggleBreakpoint",
      monaco.KeyCode.F9,
      3,
    ],
    [
      "xlide.quickWatch",
      "ui.vbide.action.quickWatch",
      "quickWatch",
      monaco.KeyMod.Shift | monaco.KeyCode.F9,
      3.5,
    ],
    // The Call Stack is the native editor's own window still, on the native editor's key.
    [
      "xlide.callStack",
      "ui.vbide.action.callStack",
      "callStack",
      monaco.KeyMod.CtrlCmd | monaco.KeyCode.KeyL,
      4,
    ],
  ];

  const registerLocalizedCoreActions = (): void => {
    addAction({
      id: "xlide.selectLanguage",
      label: uiT("ui.vbide.action.selectLanguage"),
      run: () => pqActions.openLanguagePicker(),
    });

    addAction({
      id: "xlide.openCodeStyle",
      label: uiT("ui.vbide.action.openCodeStyle"),
      run: () => pqActions.openCodeStyle(),
    });

    addAction({
      id: "xlide.addWatch",
      label: uiT("ui.vbide.action.addWatch"),
      contextMenuGroupId: "1_xlide_debug",
      contextMenuOrder: 3.4,
      precondition: "editorLangId == vba",
      run: () => bridge.runCommand({ id: "addWatchAtCursor", target: "host" }),
    });

    for (const [id, labelKey, command, key, order] of hostActions) {
      const label = uiT(labelKey);
      addAction({
        id,
        label,
        contextMenuGroupId: "1_xlide_debug",
        contextMenuOrder: order,
        precondition: "editorLangId == vba",
        keybindings: [key],
        run: () => bridge.runCommand({ id: command, target: "host" }),
      });
    }

    const paneActions: Array<[string, string, number, () => void]> = [
      [
        "xlide.panel.immediate",
        "ui.vbide.action.immediateWindow",
        monaco.KeyMod.CtrlCmd | monaco.KeyCode.KeyG,
        () => bridge.shell?.toggleImmediateFocus(),
      ],
      [
        "xlide.panel.explorer",
        "ui.vbide.action.projectExplorer",
        monaco.KeyMod.CtrlCmd | monaco.KeyCode.KeyR,
        () => bridge.shell?.showExplorer(),
      ],
      [
        "xlide.panel.properties",
        "ui.vbide.action.propertiesWindow",
        monaco.KeyCode.F4,
        () => bridge.shell?.revealProperties(),
      ],
      [
        "xlide.panel.outline",
        "ui.vbide.action.outlineGoToSymbol",
        monaco.KeyMod.CtrlCmd | monaco.KeyMod.Shift | monaco.KeyCode.KeyO,
        () => bridge.shell?.showOutline(true),
      ],
    ];

    for (const [id, labelKey, key, run] of paneActions) {
      addAction({ id, label: uiT(labelKey), keybindings: [key], run });
    }

    addAction({
      id: "xlide.cutLine",
      label: uiT("ui.vbide.action.cutLine"),
      keybindings: [monaco.KeyMod.CtrlCmd | monaco.KeyCode.KeyY],
      run: (target) => {
        const model = target.getModel();
        const selection = target.getSelection();
        if (!model || !selection) {
          return;
        }
        const first = selection.startLineNumber;
        const last =
          selection.endLineNumber > first && selection.endColumn === 1
            ? selection.endLineNumber - 1
            : selection.endLineNumber;
        const whole =
          last < model.getLineCount()
            ? new monaco.Selection(first, 1, last + 1, 1)
            : first > 1
              ? new monaco.Selection(
                  first - 1,
                  model.getLineMaxColumn(first - 1),
                  last,
                  model.getLineMaxColumn(last),
                )
              : new monaco.Selection(first, 1, last, model.getLineMaxColumn(last));
        target.setSelection(whole);
        target.trigger("keyboard", "editor.action.clipboardCutAction", null);
      },
    });

    addAction({
      id: "xlide.viewCode",
      label: uiT("ui.vbide.action.viewCode"),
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
      label: uiT("ui.vbide.action.viewObject"),
      precondition: "editorLangId == vba",
      keybindings: [monaco.KeyMod.Shift | monaco.KeyCode.F7],
      run: () => {
        const active = bridge.workspace?.activeDocument();
        if (active && !isPowerQueryFace(active)) {
          bridge.activateModule(active.module, active.project ?? undefined, "design");
        }
      },
    });
  };
  registerLocalizedCoreActions();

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
      .filter(
        (marker) =>
          marker.startLineNumber <= position.lineNumber &&
          marker.endLineNumber >= position.lineNumber &&
          (typeof marker.code === "string" ? marker.code : (marker.code?.value ?? "")).length > 0,
      );

    // The tightest match first: a marker whose columns contain the cursor beats one that merely
    // shares the line, so a line holding two findings suppresses the one under the pointer.
    return (
      markers.find(
        (marker) =>
          marker.startLineNumber === position.lineNumber &&
          marker.startColumn <= position.column &&
          (marker.endLineNumber > position.lineNumber || marker.endColumn >= position.column),
      ) ??
      markers[0] ??
      null
    );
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
      ? typeof marker.code === "string"
        ? marker.code
        : (marker.code?.value ?? "")
      : "";

    // The directive rule's own findings take no suppression comment, so the item is LEFT OUT
    // there rather than offered - the same curation rule every menu in this product follows.
    findingAtCursor.set(marker !== null && code !== SUPPRESSION_DIRECTIVE_CODE);

    // And the machine-wide entry only where the analyzer permits off. Hidden, not greyed:
    // Monaco preconditions hide, and a rule that mirrors a VBE compile failure is not "cannot
    // run right now" - it can never apply, which is this product's definition of left out
    // (the owner, 2026-08-27). The host's worded refusal stays as the backstop for every
    // other entry point.
    offableAtCursor.set(marker !== null && (getTurnOffableCodes()?.has(code) ?? false));
  };
  disposables.push(
    editor.onDidChangeCursorPosition(refreshFindingAtCursor),
    editor.onDidChangeModel(refreshFindingAtCursor),
    monaco.editor.onDidChangeMarkers(refreshFindingAtCursor),
  );
  refreshRuleKeys.push(refreshFindingAtCursor);
  editor.onDidDispose(() => {
    for (const one of actionDisposables) {
      one.dispose();
    }
    actionDisposables.length = 0;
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
    typeof marker.code === "string" ? marker.code : (marker.code?.value ?? "");

  const registerRemainingActions = (): void => {
    addAction({
      id: "xlide.suppressFinding",
      label: uiT("ui.vbide.action.suppressFindingHere"),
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
          identity.module,
          identity.project ?? null,
          marker.startLineNumber,
          codeOf(marker),
        );
      },
    });

    addAction({
      id: "xlide.turnOffRule",
      label: uiT("ui.vbide.action.turnOffRuleMachine"),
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
      label: uiT("ui.vbide.hotkeys.cmd.lastPosition"),
      contextMenuGroupId: "navigation",
      contextMenuOrder: 1.45,
      keybindings: [monaco.KeyMod.CtrlCmd | monaco.KeyMod.Shift | monaco.KeyCode.F2],
      run: (target) => {
        target.trigger("xlide", "cursorUndo", null);
      },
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
      label: uiT("ui.vbide.action.undoRename"),
      run: async () => {
        await bridge.undoRename();
      },
    });

    // Ctrl+Z, over the surface's own decision rather than monaco's built-in undo. The toolbar
    // button, the wrench menu and the api reach the same one through `runCommand`, because an undo
    // that means one thing on the key and another on the button is worse than either.
    addAction({
      id: "xlide.undo",
      label: uiT("ui.vbide.edit.undo"),
      keybindings: [monaco.KeyMod.CtrlCmd | monaco.KeyCode.KeyZ],
      run: (target) => {
        bridge.undoOnSurface(target as monaco.editor.IStandaloneCodeEditor);
      },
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
      label: uiT("ui.vbide.action.extractMethod"),
      contextMenuGroupId: "1_refactor",
      contextMenuOrder: 1,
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
      id: "xlide.alignAs",
      label: uiT("ui.vbide.toolbar.cmd.alignAs"),
      contextMenuGroupId: "1_modification",
      contextMenuOrder: 1.52,
      precondition: "editorLangId == vba && !editorReadonly",
      run: (target) => {
        const model = target.getModel();
        if (!model) {
          return;
        }
        const source = model.getValue();
        const selection = target.getSelection();
        const hasMultiLineSelection = Boolean(
          selection &&
          !selection.isEmpty() &&
          selection.startLineNumber !== selection.endLineNumber,
        );
        const aligned = hasMultiLineSelection
          ? alignAsKeywords(source, {
              startLine: selection!.startLineNumber,
              endLine: selection!.endLineNumber,
            })
          : alignAsKeywords(source);
        if (aligned === source) {
          return;
        }
        const fullRange = model.getFullModelRange();
        target.pushUndoStop();
        model.pushEditOperations(
          target.getSelections() ?? [],
          [{ range: fullRange, text: aligned }],
          () => target.getSelections() ?? [],
        );
        target.pushUndoStop();
      },
    });

    addAction({
      id: "xlide.generateDocComment",
      label: uiT("ui.vbide.action.generateDocComment"),
      contextMenuGroupId: "1_refactor",
      contextMenuOrder: 9,
      precondition: "editorLangId == vba && !editorReadonly",
      run: (target) => {
        const model = target.getModel();
        const pos = target.getPosition();
        if (!model || !pos) {
          return;
        }
        const lines = model.getLinesContent();
        const proc = parseProcedureAtLine(lines, pos.lineNumber);
        if (!proc || hasDocCommentAbove(lines, proc.headerStartLine)) {
          return;
        }
        const text = buildProcedureDocComment(proc, model.getEOL());
        target.pushUndoStop();
        model.pushEditOperations(
          target.getSelections() ?? [],
          [
            {
              range: new monaco.Range(proc.headerStartLine, 1, proc.headerStartLine, 1),
              text,
            },
          ],
          () => target.getSelections() ?? [],
        );
        target.pushUndoStop();
      },
    });

    addAction({
      id: "xlide.implementInterface",
      label: uiT("ui.vbide.action.implementInterface"),
      contextMenuGroupId: "1_refactor",
      contextMenuOrder: 7,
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
      label: uiT("ui.vbide.action.introduceParameter"),
      contextMenuGroupId: "1_refactor",
      contextMenuOrder: 4,
      precondition: "editorLangId == vba",
      run: (target) => {
        const model = target.getModel();
        const at = target.getPosition();
        const word = model && at ? model.getWordAtPosition(at) : null;
        if (!model || !at || !word) {
          bridge.shell?.notify(uiT("ui.vbide.refactor.caretParameter"));
          return;
        }

        beginIntroduceParameter(
          bridge,
          model.getOffsetAt({ lineNumber: at.lineNumber, column: word.startColumn }),
        );
      },
    });

    addAction({
      id: "xlide.moveToModule",
      label: uiT("ui.vbide.action.moveToModule"),
      contextMenuGroupId: "1_refactor",
      contextMenuOrder: 5,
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
      label: uiT("ui.vbide.action.inlineVariable"),
      contextMenuGroupId: "1_refactor",
      contextMenuOrder: 3,
      precondition: "editorLangId == vba",
      run: (target) => {
        const model = target.getModel();
        const at = target.getPosition();
        const word = model && at ? model.getWordAtPosition(at) : null;
        if (!model || !at || !word) {
          bridge.shell?.notify(uiT("ui.vbide.refactor.caretInline"));
          return;
        }

        beginInlineVariable(
          bridge,
          model.getOffsetAt({ lineNumber: at.lineNumber, column: word.startColumn }),
        );
      },
    });

    addAction({
      id: "xlide.extractVariable",
      label: uiT("ui.vbide.action.extractVariable"),
      contextMenuGroupId: "1_refactor",
      contextMenuOrder: 2,
      precondition: "editorLangId == vba && editorHasSelection",
      run: (target) => {
        const model = target.getModel();
        const at = target.getSelection();
        if (!model || !at || at.isEmpty()) {
          return;
        }

        beginExtractVariable(
          bridge,
          model.getOffsetAt(at.getStartPosition()),
          model.getOffsetAt(at.getEndPosition()),
        );
      },
    });

    addAction({
      id: "xlide.encapsulateField",
      label: uiT("ui.vbide.action.encapsulateField"),
      contextMenuGroupId: "1_refactor",
      contextMenuOrder: 6,
      precondition: "editorLangId == vba",
      run: (target) => {
        const at = target.getPosition();
        const named = at ? fieldOn(target.getModel(), at.lineNumber) : null;
        if (named) {
          beginEncapsulateField(bridge, named);
        } else {
          bridge.shell?.notify(uiT("ui.vbide.refactor.caretEncapsulate"));
        }
      },
    });

    addAction({
      id: "xlide.findAllReferences",
      label: uiT("ui.vbide.hotkeys.cmd.findAllReferences"),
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
      id: "xlide.showCallHierarchy",
      label: uiT("ui.vbide.action.showCallHierarchy"),
      contextMenuGroupId: "navigation",
      contextMenuOrder: 1.38,
      keybindings: [monaco.KeyMod.Shift | monaco.KeyMod.Alt | monaco.KeyCode.KeyH],
      precondition: "editorLangId == vba",
      run: () => {
        bridge.productivity?.showCallHierarchy();
      },
    });

    addAction({
      id: "xlide.showInDependencyGraph",
      label: uiT("ui.vbide.depgraph.showInGraph"),
      contextMenuGroupId: "navigation",
      contextMenuOrder: 1.39,
      precondition: "editorLangId == vba",
      run: (ed) => {
        const model = ed.getModel();
        const id = model ? bridge.documents.idOf(model) : null;
        if (id && !isPowerQueryFace(id) && !isHistoryFace(id)) {
          void bridge.productivity?.openDependencyGraph(id.project ?? undefined, {
            tab: "modules",
            focusModule: id.module,
            initialScope: "1-hop",
          });
        } else {
          void bridge.productivity?.openDependencyGraph();
        }
      },
    });

    addAction({
      id: "xlide.showProcedureInDependencyGraph",
      label: uiT("ui.vbide.depgraph.showProcInGraph"),
      contextMenuGroupId: "navigation",
      contextMenuOrder: 1.395,
      precondition: "editorLangId == vba",
      run: (ed) => {
        const model = ed.getModel();
        const id = model ? bridge.documents.idOf(model) : null;
        void bridge.productivity?.openDependencyGraph(
          id && !isPowerQueryFace(id) && !isHistoryFace(id) ? (id.project ?? undefined) : undefined,
          {
            tab: "procedures",
            focusCaretProcedure: true,
          },
        );
      },
    });

    addAction({
      id: "xlide.wrapErrorHandler",
      label: uiT("ui.vbide.action.wrapErrorHandler"),
      contextMenuGroupId: "1_refactor",
      contextMenuOrder: 10,
      precondition: "editorLangId == vba && !editorReadonly",
      run: (target) => {
        const model = target.getModel();
        const pos = target.getPosition();
        if (!model || !pos) return;
        const res = wrapProcedureInErrorHandler(model.getValue(), pos.lineNumber);
        if (!res.changed) {
          bridge.shell?.notify(
            uiT(
              res.reason === "already-handled"
                ? "ui.vbide.refactor.errorHandlerExists"
                : "ui.vbide.refactor.caretProcedure",
            ),
          );
          return;
        }
        target.executeEdits("xlide.wrapErrorHandler", [
          { range: model.getFullModelRange(), text: res.source },
        ]);
      },
    });

    addAction({
      id: "xlide.wrapErrorHandlerStateGuard",
      label: uiT("ui.vbide.action.wrapErrorHandlerStateGuard"),
      precondition: "editorLangId == vba && !editorReadonly",
      run: (target) => {
        const model = target.getModel();
        const pos = target.getPosition();
        if (!model || !pos) return;
        const res = wrapProcedureInErrorHandler(model.getValue(), pos.lineNumber, {
          guardExcelState: true,
        });
        if (!res.changed) {
          bridge.shell?.notify(
            uiT(
              res.reason === "already-handled"
                ? "ui.vbide.refactor.errorHandlerExists"
                : "ui.vbide.refactor.caretProcedure",
            ),
          );
          return;
        }
        target.executeEdits("xlide.wrapErrorHandlerStateGuard", [
          { range: model.getFullModelRange(), text: res.source },
        ]);
      },
    });

    addAction({
      id: "xlide.generateClassProperties",
      label: uiT("ui.vbide.action.generateClassProperties"),
      contextMenuGroupId: "1_refactor",
      contextMenuOrder: 8,
      precondition: "editorLangId == vba && !editorReadonly",
      run: (target) => {
        const model = target.getModel();
        const sel = target.getSelection();
        if (!model || !sel) return;
        const res = generateClassProperties(
          model.getValue(),
          sel.startLineNumber,
          sel.endLineNumber,
        );
        if (!res.changed) {
          bridge.shell?.notify(uiT("ui.vbide.refactor.noClassFields"));
          return;
        }
        target.executeEdits("xlide.generateClassProperties", [
          { range: model.getFullModelRange(), text: res.source },
        ]);
      },
    });

    addAction({
      id: "xlide.fixMissingOptionExplicit",
      label: uiT("ui.vbide.action.fixMissingOptionExplicit"),
      precondition: "editorLangId == vba",
      run: () => {
        bridge.productivity?.fixMissingOptionExplicit();
      },
    });

    addAction({
      id: "xlide.moduleDependencyGraph",
      label: uiT("ui.vbide.depgraph.title"),
      run: () => {
        void bridge.productivity?.openDependencyGraph();
      },
    });

    addAction({
      id: "xlide.procedureDependencyGraph",
      label: uiT("ui.vbide.depgraph.procGraphCommand"),
      run: () => {
        void bridge.productivity?.openDependencyGraph(undefined, {
          tab: "procedures",
          focusCaretProcedure: true,
        });
      },
    });

    addAction({
      id: "xlide.workbookHealth",
      label: uiT("ui.vbide.health.title"),
      run: () => {
        bridge.productivity?.openWorkbookHealth();
      },
    });

    addAction({
      id: "xlide.profileProcedure",
      label: uiT("ui.vbide.action.profileProcedure"),
      contextMenuGroupId: "1_xlide_debug",
      contextMenuOrder: 5,
      precondition: "editorLangId == vba",
      run: () => {
        void bridge.productivity?.profileActiveProcedure();
      },
    });

    addAction({
      id: "xlide.newModuleFromTemplate",
      label: uiT("ui.vbide.templates.title"),
      run: () => {
        bridge.productivity?.openModuleTemplates();
      },
    });

    addAction({
      id: "xlide.projectReplace",
      label: uiT("ui.vbide.projreplace.title"),
      keybindings: [monaco.KeyMod.CtrlCmd | monaco.KeyMod.Shift | monaco.KeyCode.KeyH],
      run: () => {
        bridge.productivity?.openProjectReplace();
      },
    });

    addAction({
      id: "xlide.powerQuery.openExplorer",
      label: uiT("ui.vbide.pq.cmd.openWorkbench"),
      precondition: "xlideHostIsExcel",
      run: () => pqActions.openPowerQueryExplorer(),
    });

    addAction({
      id: "xlide.powerQuery.newQuery",
      label: uiT("ui.vbide.pq.cmd.newQuery"),
      precondition: "xlideHostIsExcel",
      run: () => pqActions.newPowerQuery(),
    });

    addAction({
      id: "xlide.powerQuery.refreshAll",
      label: uiT("ui.vbide.pq.cmd.refreshAll"),
      precondition: "xlideHostIsExcel",
      run: () => pqActions.refreshAllPowerQueries(),
    });

    addAction({
      id: "xlide.powerQuery.reload",
      label: uiT("ui.vbide.pq.cmd.reloadFromExcel"),
      precondition: "xlideHostIsExcel",
      run: () => pqActions.reloadPowerQueryList(),
    });

    addAction({
      id: "xlide.powerQuery.apply",
      label: uiT("ui.vbide.pq.cmd.applyCurrent"),
      precondition: "xlideIsPowerQuery",
      run: () => pqActions.applyCurrentPowerQuery(),
    });

    addAction({
      id: "xlide.powerQuery.discard",
      label: uiT("ui.vbide.pq.cmd.discardCurrent"),
      precondition: "xlideIsPowerQuery",
      run: () => pqActions.discardCurrentPowerQuery(),
    });

    addAction({
      id: "xlide.powerQuery.refreshCurrent",
      label: uiT("ui.vbide.pq.cmd.refreshCurrent"),
      precondition: "xlideIsPowerQuery",
      run: () => pqActions.refreshCurrentPowerQuery(),
    });

    addAction({
      id: "xlide.powerQuery.togglePreview",
      label: uiT("ui.vbide.pq.cmd.toggleLivePreview"),
      precondition: "xlideIsPowerQuery",
      run: () => pqActions.togglePowerQueryPreview(),
    });

    addAction({
      id: "xlide.powerQuery.format",
      label: uiT("ui.vbide.pq.cmd.formatMFormula"),
      precondition: "xlideIsPowerQuery",
      run: (target) => pqActions.formatCurrentPowerQuery(target),
    });

    addAction({
      id: "xlide.breakpoint.editCondition",
      label: uiT("ui.vbide.breakpoints.editCondition"),
      precondition: "editorLangId == vba && !editorReadonly",
      keybindings: [monaco.KeyMod.Shift | monaco.KeyMod.Alt | monaco.KeyCode.F9],
      run: (target) => {
        const model = target.getModel();
        const pos = target.getPosition();
        const id = model ? bridge.documents.idOf(model) : null;
        if (!model || !pos || !id || id.face) {
          return;
        }
        const line = pos.lineNumber;
        const hasBp = bridge.hasBreakpointOnModelLine(model, line);
        const canBreak = modelCanCarryBreakpoint(model, line);
        if (!hasBp && !canBreak) {
          bridge.shell?.notify(uiT("ui.vbide.editor.breakpointRefusedHover"));
          return;
        }
        if (!hasBp && canBreak) {
          bridge.toggleBreakpointForModel(model, line);
        }
        bridge.openBreakpointRuleEditor(id.project ?? null, id.module, line);
      },
    });

    addAction({
      id: "xlide.breakpoint.addLogpoint",
      label: uiT("ui.vbide.breakpoints.addLogpoint"),
      precondition: "editorLangId == vba && !editorReadonly",
      run: (target) => {
        const model = target.getModel();
        const pos = target.getPosition();
        const id = model ? bridge.documents.idOf(model) : null;
        if (!model || !pos || !id || id.face) {
          return;
        }
        const line = pos.lineNumber;
        const hasBp = bridge.hasBreakpointOnModelLine(model, line);
        const canBreak = modelCanCarryBreakpoint(model, line);
        if (!hasBp && !canBreak) {
          bridge.shell?.notify(uiT("ui.vbide.editor.breakpointRefusedHover"));
          return;
        }
        if (!hasBp && canBreak) {
          bridge.toggleBreakpointForModel(model, line);
        }
        bridge.openBreakpointRuleEditor(id.project ?? null, id.module, line, "logMessage");
      },
    });

    addAction({
      id: "xlide.breakpoint.next",
      label: uiT("ui.vbide.breakpoints.next"),
      run: () => bridge.stepBreakpoint(1),
    });

    addAction({
      id: "xlide.breakpoint.previous",
      label: uiT("ui.vbide.breakpoints.previous"),
      run: () => bridge.stepBreakpoint(-1),
    });
  };
  registerRemainingActions();
  const unsubLang = onDidChangeUiLanguage(() => {
    for (const one of actionDisposables) {
      one.dispose();
    }
    actionDisposables.length = 0;
    registerLocalizedCoreActions();
    registerRemainingActions();
  });
  disposables.push({ dispose: unsubLang });
}

/**
 * The margin's own menu, per editor. The editor would otherwise offer its text menu there,
 * which is a menu for a place the click was not.
 */
export function installMarginMenu(
  editor: monaco.editor.IStandaloneCodeEditor,
  bridge: EditorBridge,
  documents: DocumentStore,
  multiProject: () => boolean,
): void {
  editor.onContextMenu((event) => {
    const kind = event.target.type;
    if (
      kind !== monaco.editor.MouseTargetType.GUTTER_GLYPH_MARGIN &&
      kind !== monaco.editor.MouseTargetType.GUTTER_LINE_NUMBERS
    ) {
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
          label: uiT("ui.vbide.margin.copyLineReference"),
          enabled: line !== undefined,
          run: () => {
            if (line !== undefined) {
              const ref =
                multiProject() && id.project
                  ? `${id.project}!${id.module} [PQ]:${line}`
                  : `${id.module} [PQ]:${line}`;
              void navigator.clipboard?.writeText(ref).catch(() => {});
            }
          },
        },
      ]);
      return;
    }
    const isReadOnlyOrHistory =
      editor.getOption(monaco.editor.EditorOption.readOnly) ||
      model?.uri.scheme === HISTORY_URI_SCHEME ||
      Boolean(id && isHistoryFace(id));
    if (isReadOnlyOrHistory) {
      showContextMenu(event.event.posx, event.event.posy, [
        {
          label: uiT("ui.vbide.margin.copyLineReference"),
          enabled: line !== undefined && id !== null,
          run: () => {
            if (line !== undefined && id !== null) {
              const ref =
                multiProject() && id.project
                  ? `${id.project}!${id.module}:${line}`
                  : `${id.module}:${line}`;
              void navigator.clipboard?.writeText(ref).catch(() => {});
            }
          },
        },
        {},
        {
          label: uiT("ui.vbide.margin.toggleBlame"),
          enabled: editor.getAction("xlide.blame.toggle") !== null,
          run: () => void editor.getAction("xlide.blame.toggle")?.run(),
        },
      ]);
      return;
    }
    const isCodeDoc = model !== null && id !== null && !id.face;
    const hasBp = line !== undefined && isCodeDoc && bridge.hasBreakpointOnModelLine(model, line);
    const isBpEnabled =
      hasBp && line !== undefined && bridge.isBreakpointEnabledOnModelLine(model, line);
    const canBreak = line !== undefined && isCodeDoc && modelCanCarryBreakpoint(model, line);
    const bpSummary = bridge.breakpointSummary();
    showContextMenu(event.event.posx, event.event.posy, [
      {
        label: hasBp ? uiT("ui.vbide.breakpoints.remove") : uiT("ui.vbide.action.toggleBreakpoint"),
        enabled: line !== undefined && isCodeDoc && (hasBp || canBreak),
        run: () => {
          if (line !== undefined && model !== null) {
            bridge.toggleBreakpointForModel(model, line);
          }
        },
      },
      ...(hasBp && line !== undefined && id !== null
        ? [
            {
              label: uiT(
                isBpEnabled ? "ui.vbide.breakpoints.disable" : "ui.vbide.breakpoints.enable",
              ),
              run: () => bridge.toggleBreakpointEnabled(id.project ?? null, id.module, line),
            },
          ]
        : []),
      {
        label: uiT("ui.vbide.breakpoints.editCondition"),
        enabled: line !== undefined && isCodeDoc && (hasBp || canBreak),
        run: () => {
          if (line === undefined || id === null || model === null) {
            return;
          }
          if (!hasBp && canBreak) {
            bridge.toggleBreakpointForModel(model, line);
          }
          bridge.openBreakpointRuleEditor(id.project ?? null, id.module, line);
        },
      },
      {
        label: uiT("ui.vbide.breakpoints.addLogpoint"),
        enabled: line !== undefined && isCodeDoc && (hasBp || canBreak),
        run: () => {
          if (line === undefined || id === null || model === null) {
            return;
          }
          if (!hasBp && canBreak) {
            bridge.toggleBreakpointForModel(model, line);
          }
          bridge.openBreakpointRuleEditor(id.project ?? null, id.module, line, "logMessage");
        },
      },
      ...(bpSummary.total > 0
        ? [
            {
              label: uiT(
                bpSummary.anyEnabled
                  ? "ui.vbide.breakpoints.disableAll"
                  : "ui.vbide.breakpoints.enableAll",
              ),
              run: () => bridge.toggleAllBreakpointsEnabled(),
            },
          ]
        : []),
      {
        label: uiT("ui.vbide.margin.clearAllBreakpoints"),
        run: () =>
          bridge.runCommand({
            id: "clearAllBreakpoints",
            target: "host",
          }),
      },
      {},
      {
        label: uiT("ui.vbide.margin.toggleBookmark"),
        enabled: line !== undefined && editor.getAction("xlide.bookmark.toggle") !== null,
        run: () => {
          if (line !== undefined) {
            editor.setPosition({ lineNumber: line, column: 1 });
            void editor.getAction("xlide.bookmark.toggle")?.run();
          }
        },
      },
      {
        label: uiT("ui.vbide.margin.copyLineReference"),
        enabled: line !== undefined && id !== null,
        run: () => {
          if (line !== undefined && id !== null) {
            const ref =
              multiProject() && id.project
                ? `${id.project}!${id.module}:${line}`
                : `${id.module}:${line}`;
            void navigator.clipboard?.writeText(ref).catch(() => {});
          }
        },
      },
      {},
      // The blame layer's own action, so the gutter offers it where a line's author is asked
      // about: on the line's number.
      {
        label: uiT("ui.vbide.margin.toggleBlame"),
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
  library: monaco.languages.CompletionItemKind.Module,
  type: monaco.languages.CompletionItemKind.Struct,
  primitive: monaco.languages.CompletionItemKind.Struct,
  userType: monaco.languages.CompletionItemKind.Struct,
  ambiguous: monaco.languages.CompletionItemKind.Struct,
  external: monaco.languages.CompletionItemKind.Interface,
  host: monaco.languages.CompletionItemKind.Class,
  class: monaco.languages.CompletionItemKind.Class,
  document: monaco.languages.CompletionItemKind.Class,
  userform: monaco.languages.CompletionItemKind.Class,
  object: monaco.languages.CompletionItemKind.Class,
  collection: monaco.languages.CompletionItemKind.Class,
  keyword: monaco.languages.CompletionItemKind.Keyword,
  color: monaco.languages.CompletionItemKind.Color,
};

export { isLineContinuationCursor, linePrefixIsInComment, shouldSkipAutoTrigger };

/** Replacement range at `position`, handling `#` directives, `$` suffixes, and `[Bracketed]` members. */
export function completionRangeAt(
  model: monaco.editor.ITextModel,
  position: monaco.Position,
): monaco.Range {
  const line = model.getLineContent(position.lineNumber);
  const col0 = position.column - 1;

  // Bracketed identifier or member: `Me.[Unit`, `Me.[Unit Price]`, or bare `[Control Name]`.
  let openBracket = col0;
  while (openBracket > 0 && line[openBracket - 1] !== "[" && line[openBracket - 1] !== "]") {
    openBracket -= 1;
  }
  if (
    openBracket > 0 &&
    line[openBracket - 1] === "[" &&
    !linePrefixIsInStringOrComment(line.slice(0, openBracket - 1))
  ) {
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

export interface CompletionRequestSnapshot {
  readonly version: number;
  readonly immediate: boolean;
  readonly lineNumber: number;
  readonly column: number;
  readonly range: monaco.Range;
  readonly rangeStartOffset: number;
  readonly linePrefixBeforeRange: string;
  readonly lineSuffixAfterRange: string;
  readonly tokenPrefixAtRequest: string;
}

export function captureCompletionRequestSnapshot(
  model: monaco.editor.ITextModel,
  position: monaco.Position,
  immediate: boolean,
): CompletionRequestSnapshot {
  const range = completionRangeAt(model, position);
  const line = model.getLineContent(position.lineNumber);
  return {
    version: model.getVersionId(),
    immediate,
    lineNumber: position.lineNumber,
    column: position.column,
    range,
    rangeStartOffset: model.getOffsetAt({
      lineNumber: position.lineNumber,
      column: range.startColumn,
    }),
    linePrefixBeforeRange: line.slice(0, range.startColumn - 1),
    lineSuffixAfterRange: line.slice(range.endColumn - 1),
    tokenPrefixAtRequest: line.slice(
      range.startColumn - 1,
      Math.max(range.startColumn - 1, position.column - 1),
    ),
  };
}

const IN_FLIGHT_COMPLETION_TOKEN_RE = /^(?:#?[\p{L}\p{M}_][\p{L}\p{M}0-9_]*\$?|\[[^\]\r\n]*\]?)?$/u;

/**
 * Checks whether an async completion response whose IPC round-trip overlapped further same-word
 * typing or idle same-line canonical recasing still applies cleanly to `model` (#651).
 */
export function isCompletionResponseStillApplicable(
  model: monaco.editor.ITextModel,
  hostActiveModel: monaco.editor.ITextModel | null,
  snapshot: CompletionRequestSnapshot,
): boolean {
  if (model.isDisposed()) {
    return false;
  }
  if (!snapshot.immediate && model !== hostActiveModel) {
    return false;
  }
  if (model.getVersionId() === snapshot.version) {
    return true;
  }
  if (snapshot.lineNumber < 1 || snapshot.lineNumber > model.getLineCount()) {
    return false;
  }
  const lineNow = model.getLineContent(snapshot.lineNumber);
  const prefixLen = snapshot.linePrefixBeforeRange.length;
  const suffixLen = snapshot.lineSuffixAfterRange.length;
  if (lineNow.length < prefixLen + suffixLen) {
    return false;
  }
  const currentStartOffset = model.getOffsetAt({
    lineNumber: snapshot.lineNumber,
    column: snapshot.range.startColumn,
  });
  if (currentStartOffset !== snapshot.rangeStartOffset) {
    return false;
  }
  if (lineNow.slice(0, prefixLen).toLowerCase() !== snapshot.linePrefixBeforeRange.toLowerCase()) {
    return false;
  }
  if (
    suffixLen > 0 &&
    lineNow.slice(lineNow.length - suffixLen).toLowerCase() !==
      snapshot.lineSuffixAfterRange.toLowerCase()
  ) {
    return false;
  }
  const currentToken = lineNow.slice(prefixLen, lineNow.length - suffixLen);
  if (isLineContinuationCursor(lineNow.slice(0, lineNow.length - suffixLen))) {
    return false;
  }
  const reqTokenPrefix = snapshot.tokenPrefixAtRequest;
  if (
    currentToken.length < reqTokenPrefix.length ||
    currentToken.slice(0, reqTokenPrefix.length).toLowerCase() !== reqTokenPrefix.toLowerCase()
  ) {
    return false;
  }
  if (
    (currentToken.startsWith("#") && !reqTokenPrefix.startsWith("#")) ||
    (currentToken.startsWith("[") && !reqTokenPrefix.startsWith("["))
  ) {
    return false;
  }
  return IN_FLIGHT_COMPLETION_TOKEN_RE.test(currentToken);
}

export function toSuggestion(
  item: HostCompletionItem,
  range: monaco.Range,
  bracketedRange = false,
): monaco.languages.CompletionItem {
  const styledInsertText = alignSelectCaseSnippetToCodeStyle(
    item.insertText ?? item.label,
    shouldIndentCaseArms(currentSettings().codeStyle),
  );
  const isSnippet = styledInsertText.includes("${") || styledInsertText.includes("$0");
  const rawInsertText =
    bracketedRange &&
    !isSnippet &&
    !(styledInsertText.startsWith("[") && styledInsertText.endsWith("]"))
      ? `[${styledInsertText}]`
      : styledInsertText;
  const insertText = isSnippet ? indentSnippetBlankLines(rawInsertText) : rawInsertText;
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
  if (bracketedRange && !isSnippet) {
    const baseFilter = item.filterText ?? item.label;
    suggestion.filterText = baseFilter.startsWith("[") ? baseFilter : `[${baseFilter}]`;
  } else if (item.filterText) {
    suggestion.filterText = item.filterText;
  } else if (typeof label !== "string") {
    suggestion.filterText = item.label;
  }
  if (item.sortText) {
    suggestion.sortText = item.sortText;
  }

  // The engine's snippet placeholders use the editor's own snippet syntax; plain text must not
  // be parsed as it, or a literal dollar sign in an insertion would vanish.
  if (isSnippet) {
    suggestion.insertTextRules = monaco.languages.CompletionItemInsertTextRule.InsertAsSnippet;
  }

  return suggestion;
}
