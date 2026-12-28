import type * as monaco from "monaco-editor/editor/editor.api.js";
import type { DocumentId, DocumentStore } from "../documents.js";
import { localizeHostMessage } from "../hostmessagei18n.js";
import { uiT, uiTPlural } from "../i18n.js";
import type { Shell } from "../shell.js";
import type { Workspace } from "../workspace.js";
import type {
  HostAnalysisRules,
  HostCodeAction,
  HostEncapsulateAnswer,
  HostExtractAnswer,
  HostExtractVariableAnswer,
  HostImplementAnswer,
  HostInlineVariableAnswer,
  HostIntroduceParameterAnswer,
  HostMoveToModuleAnswer,
  HostRefactorCandidate,
  HostRenameAnswer,
  HostTextEdit,
  HostTransport,
} from "../bridgeTypes.js";
import type { PendingRequests } from "./hostMessages.js";

export interface RefactoringHooks {
  readonly transport: HostTransport;
  readonly documents: DocumentStore;
  readonly pending: PendingRequests;
  getShell(): Shell | null;
  getWorkspace(): Workspace | null;
}

/**
 * Coordinates host-executed refactorings, multi-module rename undo tracking,
 * code actions, canonical casing, and analyzer rule overrides.
 */
export class BridgeRefactorings {
  private readonly hooks: RefactoringHooks;

  /**
   * The rename Ctrl+Z would take back, while it is still the next thing to undo.
   *
   * `settled` holds, per module the rename touched, the version id that module reached once the
   * host's new text arrived. Monaco returns an alternative version id to an earlier value when
   * the developer undoes back to that state, so comparing against it answers "has anything been
   * typed here since the rename" without keeping a copy of the text.
   */
  private renameUndoable: {
    modules: Set<string>;
    project: string | null;
    settled: Map<string, number>;
  } | null = null;

  constructor(hooks: RefactoringHooks) {
    this.hooks = hooks;
  }

  clearUndoable(): void {
    this.renameUndoable = null;
  }

  /**
   * Records the settled alternative version id when a renamed module's text is adopted.
   * Anything typed afterwards moves the id away from this value, which is how Ctrl+Z knows
   * to take that back first.
   */
  noteModelAdopted(adoptedId: DocumentId, model: monaco.editor.ITextModel): void {
    const renamed = this.renameUndoable;
    if (
      renamed &&
      (renamed.project ?? null) === (adoptedId.project ?? null) &&
      renamed.modules.has(adoptedId.module.toLowerCase())
    ) {
      renamed.settled.set(adoptedId.module.toLowerCase(), model.getAlternativeVersionId());
    }
  }

  /**
   * Is the last rename the next thing an undo in this model should reverse?
   *
   * Both halves matter. The module must be one the rename WROTE - undoing in a module it never
   * touched is an ordinary undo - and that module must be exactly where the rename left it, so
   * anything typed since is taken back first, in the order it was done.
   *
   * Matched on the project as well as the name, because two projects can both hold a Module1
   * and only one of them was renamed.
   */
  renameIsNextUndo(model: monaco.editor.ITextModel): boolean {
    const pending = this.renameUndoable;
    const id = this.hooks.documents.idOf(model);
    if (!pending || !id || id.face || (pending.project ?? null) !== (id.project ?? null)) {
      return false;
    }

    const settled = pending.settled.get(id.module.toLowerCase());
    return settled !== undefined && settled === model.getAlternativeVersionId();
  }

  /**
   * A rename landed: from here until it is undone or superseded, Ctrl+Z means put it back.
   *
   * THE NEW TEXT HAS ALREADY ARRIVED BY NOW. The host sends each rewritten module and only then
   * answers the request - measured in the message log, the texts at seq 501 and the result at
   * 502 - so recording the settle point only as text arrives recorded nothing at all, and undo
   * fell through to monaco's, reversing one module's share of the rename and leaving the rest
   * (the first cut of this, 2026-08-30). Read here, where the models are already updated, and
   * again on any later adopt, so neither order can miss it.
   */
  private renameLanded(answer: HostRenameAnswer, project: string | null): HostRenameAnswer {
    if (answer.refused || answer.modules.length === 0) {
      // Preserve an existing undoable multi-module rename when a later attempt is refused,
      // matching the host's _undoableRename lifecycle.
      return answer;
    }

    const settled = new Map<string, number>();
    for (const module of answer.modules) {
      const model = this.hooks.documents.get(module, project);
      if (model) {
        settled.set(module.toLowerCase(), model.getAlternativeVersionId());
      }
    }

    this.renameUndoable = {
      modules: new Set(answer.modules.map((one) => one.toLowerCase())),
      project,
      settled,
    };
    return answer;
  }

  /** The project the rename is about: whichever one the developer is renaming in. */
  private activeProject(): string | null {
    const model = this.hooks.getWorkspace()?.activeEditor().getModel() ?? null;
    return (model ? this.hooks.documents.idOf(model)?.project : null) ?? null;
  }

  requestRenameUndo(): Promise<HostRenameAnswer> {
    // Clear synchronously before posting so a rapid double Ctrl+Z cannot dispatch a duplicate
    // undoRename while the first is still in flight, and so a stale reply cannot clear a newer rename.
    this.renameUndoable = null;
    return this.hooks.pending.renames.ask(
      () => ({ modules: [], replaced: 0, refused: uiT("ui.vbide.refactor.undoTimedOut") }),
      30000,
      (id) => this.hooks.transport.post({ type: "undoRename", id }),
    );
  }

  /**
   * The host's whole-project reversal of the last rename, saying what it did.
   *
   * Said out loud because there is no dialog and no diff: several modules the developer may not
   * have open just changed back, and "nothing appeared to happen" is the only other report.
   */
  async undoRename(): Promise<void> {
    const answer = await this.requestRenameUndo();
    this.hooks
      .getShell()
      ?.notify(
        answer.refused
          ? localizeHostMessage(answer.refused, uiT)
          : uiTPlural(
              "ui.vbide.refactor.renameUndoneOne",
              "ui.vbide.refactor.renameUndoneMany",
              answer.modules.length,
            ),
      );
  }

  /**
   * What undo means on this surface: the rename, when that is what the developer just did, and
   * monaco's own undo the rest of the time.
   *
   * The question is narrow on purpose. Only when the model in front of them is one the last
   * rename WROTE, and is still exactly where that rename left it, does undo mean the rename.
   * Type one character first and Ctrl+Z takes that character back, in the order it was done,
   * like anywhere else.
   */
  undoOnSurface(editor: monaco.editor.IStandaloneCodeEditor): void {
    const model = editor.getModel();
    if (model && this.renameIsNextUndo(model)) {
      void this.undoRename();
      return;
    }

    editor.trigger("xlide", "undo", null);
  }

  requestModuleRename(
    module: string,
    project: string | null,
    newName: string,
  ): Promise<HostRenameAnswer> {
    return this.hooks.pending.renames
      .ask(
        () => ({ modules: [], replaced: 0, refused: uiT("ui.vbide.refactor.renameTimedOut") }),
        30000,
        (id) =>
          this.hooks.transport.post({
            type: "renameModule",
            id,
            module,
            newName,
            ...(project ? { project } : {}),
          }),
      )
      .then((answer) => this.renameLanded(answer, project ?? this.activeProject()));
  }

  /**
   * Lifts the selected lines into their own procedure, through the host.
   *
   * The HOST does the writing, the way rename does, so nothing is edited here: the module comes
   * back through the ordinary document sync. What is recorded here is that the next Ctrl+Z means
   * put it back - an edit the host made is not on this editor's undo stack, and without this the
   * key would take back whatever the developer typed before it instead.
   */
  requestExtractMethod(
    startLine: number,
    endLine: number,
    newName: string,
  ): Promise<HostExtractAnswer> {
    const project = this.activeProject();
    return this.hooks.pending.extracts
      .ask(
        () => ({
          procedure: null,
          from: null,
          signature: null,
          module: null,
          refused: uiT("ui.vbide.refactor.extractionTimedOut"),
        }),
        30000,
        (id) =>
          this.hooks.transport.post({ type: "extractMethod", id, startLine, endLine, newName }),
      )
      .then((answer) => {
        this.renameLanded(
          {
            modules: answer.refused || !answer.module ? [] : [answer.module],
            replaced: 1,
            refused: answer.refused,
          },
          project,
        );
        return answer;
      });
  }

  /**
   * Writes the stubs a class owes an interface it declares, through the host.
   *
   * Nothing is asked of the developer, because nothing about the members is theirs to decide: the
   * names and signatures are the interface's. Undo is armed the way an extraction's is.
   */
  requestImplementInterface(interfaceName?: string): Promise<HostImplementAnswer> {
    const project = this.activeProject();
    return this.hooks.pending.implements
      .ask(
        () => ({
          interfaces: [],
          added: [],
          module: null,
          refused: uiT("ui.vbide.refactor.requestTimedOut"),
        }),
        30000,
        (id) =>
          this.hooks.transport.post({
            type: "implementInterface",
            id,
            ...(interfaceName ? { interfaceName } : {}),
          }),
      )
      .then((answer) => {
        this.renameLanded(
          {
            modules: answer.refused || !answer.module ? [] : [answer.module],
            replaced: answer.added.length,
            refused: answer.refused,
          },
          project,
        );
        return answer;
      });
  }

  /**
   * Puts a property pair in front of one module variable, through the host.
   *
   * Nothing outside the module changes, because the property keeps the variable's name - which is
   * also why there is nothing to ask the developer. Undo is armed the way the others are.
   */
  requestEncapsulateField(fieldName: string): Promise<HostEncapsulateAnswer> {
    const project = this.activeProject();
    return this.hooks.pending.encapsulations
      .ask(
        () => ({
          field: null,
          backingField: null,
          accessors: [],
          module: null,
          refused: uiT("ui.vbide.refactor.requestTimedOut"),
        }),
        30000,
        (id) => this.hooks.transport.post({ type: "encapsulateField", id, fieldName }),
      )
      .then((answer) => {
        this.renameLanded(
          {
            modules: answer.refused || !answer.module ? [] : [answer.module],
            replaced: answer.accessors.length,
            refused: answer.refused,
          },
          project,
        );
        return answer;
      });
  }

  /**
   * Gives a selected expression a name, through the host.
   *
   * OFFSETS, not lines: an expression is part of a line. The type and whether the assignment
   * needs `Set` are the analyzer's answers, so nothing here decides them.
   */
  requestExtractVariable(
    startOffset: number,
    endOffset: number,
    newName: string,
  ): Promise<HostExtractVariableAnswer> {
    const project = this.activeProject();
    return this.hooks.pending.variables
      .ask(
        () => ({
          variable: null,
          declaredType: null,
          isObject: false,
          expression: null,
          module: null,
          refused: uiT("ui.vbide.refactor.extractionTimedOut"),
        }),
        30000,
        (id) =>
          this.hooks.transport.post({
            type: "extractVariable",
            id,
            startOffset,
            endOffset,
            newName,
          }),
      )
      .then((answer) => {
        this.renameLanded(
          {
            modules: answer.refused || !answer.module ? [] : [answer.module],
            replaced: 1,
            refused: answer.refused,
          },
          project,
        );
        return answer;
      });
  }

  /**
   * Replaces a local with what it was assigned, through the host. Nothing to ask the developer:
   * what the name stands for is already in the code.
   */
  requestInlineVariable(offset: number): Promise<HostInlineVariableAnswer> {
    const project = this.activeProject();
    return this.hooks.pending.inlines
      .ask(
        () => ({
          variable: null,
          value: null,
          replaced: 0,
          module: null,
          refused: uiT("ui.vbide.refactor.requestTimedOut"),
        }),
        30000,
        (id) => this.hooks.transport.post({ type: "inlineVariable", id, offset }),
      )
      .then((answer) => {
        this.renameLanded(
          {
            modules: answer.refused || !answer.module ? [] : [answer.module],
            replaced: answer.replaced,
            refused: answer.refused,
          },
          project,
        );
        return answer;
      });
  }

  /**
   * Moves a procedure into another module, through the host. Several modules can be rewritten -
   * the two it moves between, and anything holding a qualified call - so the undo slot is armed
   * with all of them, the way a rename's is.
   */
  requestMoveToModule(offset: number, targetModule: string): Promise<HostMoveToModuleAnswer> {
    const project = this.activeProject();
    return this.hooks.pending.moves
      .ask(
        () => ({
          moved: null,
          from: null,
          to: null,
          modules: [],
          requalified: 0,
          refused: uiT("ui.vbide.refactor.moveTimedOut"),
        }),
        30000,
        (id) => this.hooks.transport.post({ type: "moveToModule", id, offset, targetModule }),
      )
      .then((answer) => {
        this.renameLanded(
          {
            modules: answer.refused ? [] : answer.modules,
            replaced: answer.modules.length,
            refused: answer.refused,
          },
          project,
        );
        return answer;
      });
  }

  /**
   * Turns a local into a parameter, through the host. Every caller is rewritten too, so the undo
   * slot is armed with all of them.
   */
  requestIntroduceParameter(offset: number): Promise<HostIntroduceParameterAnswer> {
    const project = this.activeProject();
    return this.hooks.pending.parameters
      .ask(
        () => ({
          parameter: null,
          declaredType: null,
          value: null,
          procedure: null,
          modules: [],
          callSites: 0,
          refused: uiT("ui.vbide.refactor.requestTimedOut"),
        }),
        30000,
        (id) => this.hooks.transport.post({ type: "introduceParameter", id, offset }),
      )
      .then((answer) => {
        this.renameLanded(
          {
            modules: answer.refused ? [] : answer.modules,
            replaced: answer.callSites,
            refused: answer.refused,
          },
          project,
        );
        return answer;
      });
  }

  requestRename(offset: number, newName: string): Promise<HostRenameAnswer> {
    const project = this.activeProject();
    return this.hooks.pending.renames
      .ask(
        () => ({ modules: [], replaced: 0, refused: uiT("ui.vbide.refactor.renameTimedOut") }),
        30000,
        (id) => this.hooks.transport.post({ type: "rename", id, offset, newName }),
      )
      .then((answer) => this.renameLanded(answer, project));
  }

  /**
   * Asks the host for the analyzer rule catalog and the machine's standing overrides. Null when
   * the engine is not up yet - which is "not yet", never "no rules", so a caller keeps what it
   * has rather than rendering an empty catalog as the truth.
   */
  requestAnalysisRules(): Promise<HostAnalysisRules | null> {
    return this.hooks.pending.analysisRules.ask(
      () => null,
      5000,
      (id) => this.hooks.transport.post({ type: "analysisRules", id }),
    );
  }

  /**
   * Changes one analyzer rule's severity for this machine: off, warning, error, information, or
   * "default" to clear the override. The host validates against the analyzer's own guard, saves
   * to the settings file, and provokes the reanalysis that moves every pane's findings.
   */
  setRuleSeverity(code: string, severity: string): void {
    this.hooks.transport.post({ type: "setRuleSeverity", code, severity });
  }

  /**
   * Asks the host to write an inline suppression - `' @xlide-analysis-disable-next-line <code>`
   * above the finding's line - into a module by name, open or not. The host flushes the active
   * editor first, so the directive lands in the text as typed.
   */
  suppressFinding(module: string, project: string | null, line: number, code: string): void {
    this.hooks.transport.post({ type: "suppressFinding", module, project, line, code });
  }

  /**
   * The fixes the host offers over a span. Of the shown module by default; the Problems pane
   * names a finding's module, which need not be the shown one.
   */
  requestCodeActions(
    start: number,
    end: number,
    target?: { module: string; project: string | null },
  ): Promise<HostCodeAction[]> {
    return this.hooks.pending.codeActions.ask(
      () => [],
      2000,
      (id) =>
        this.hooks.transport.post({
          type: "codeAction",
          id,
          start,
          end,
          ...(target ? { module: target.module, project: target.project } : {}),
        }),
    );
  }

  /**
   * Asks the host which of the lightbulb's candidate refactorings would go through, before any is
   * offered: one verdict per candidate, in order - null where it would, the planner's refusal
   * where it would not. Null for the whole answer when none came back or it does not line up
   * with what was asked, which the lightbulb reads as nothing vouched for.
   */
  requestRefactorings(candidates: HostRefactorCandidate[]): Promise<(string | null)[] | null> {
    return this.hooks.pending.refactorings
      .ask(
        () => [],
        2000,
        (id) => this.hooks.transport.post({ type: "refactorings", id, candidates }),
      )
      .then((verdicts) =>
        verdicts.length !== candidates.length
          ? null
          : verdicts.map((one) =>
              one.applies === true
                ? null
                : (one.refused ?? uiT("ui.vbide.refactor.refusedNoReason")),
            ),
      );
  }

  /**
   * Asks the host for the case corrections over a span. Resolves empty rather than rejecting: a
   * recase that fails is a line left as typed, and the next pass over it will ask again.
   *
   * `fullLength` is the length of the text the offsets belong to. The host answers from its own
   * shadow of this model, rebuilt from the changes posted above, and offsets carry no evidence
   * of which text they were taken from: against the wrong one they land inside other words. The
   * host compares the two and refuses rather than answering about a text it does not hold
   * (lessons.md 83).
   */
  requestCanonicalCase(
    start: number,
    end: number,
    fullLength: number,
    options: { single?: boolean; completeHeader?: boolean } = {},
  ): Promise<HostTextEdit[]> {
    return this.hooks.pending.canonicalCases.ask(
      () => [],
      2000,
      (id) =>
        this.hooks.transport.post({
          type: "canonicalCase",
          id,
          start,
          end,
          fullLength,
          ...(options.single ? { single: true } : {}),
          ...(options.completeHeader ? { completeHeader: true } : {}),
        }),
    );
  }
}
