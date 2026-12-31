import * as monaco from "monaco-editor/editor/editor.api.js";
import type { CodeTagItem } from "../codetags.js";
import { setSystemColours } from "../colourpicker.js";
import {
  docKeyOf,
  isPowerQueryFace,
  knownFace,
  type DocumentId,
  type DocumentStore,
} from "../documents.js";
import { setHelpAnalysisStatus, setInstallPath } from "../helpdialog.js";
import { localizeHostMessage } from "../hostmessagei18n.js";
import { uiT } from "../i18n.js";
import { restoreUiPreferences } from "../preferences.js";
import type { ReferenceMapData } from "../referencemap.js";
import type { SearchWidget } from "../searchwidget.js";
import { applySettings } from "../settings.js";
import type { Shell } from "../shell.js";
import type { CommandRef } from "../toolbar.js";
import { applyUpdateState } from "../updatedialog.js";
import { updateVbaLanguageFacts } from "../vba.js";
import type { Workspace } from "../workspace.js";
import { pageSeverity, RequestTable } from "../bridgeHelpers.js";
import type {
  AnalysisStatus,
  FormMarkupApplied,
  FormMarkupDraft,
  FormMarkupKind,
  FormMarkupLintFinding,
  FormMarkupPayload,
  HostAnalysisRules,
  HostCodeAction,
  HostCodeObject,
  HostCompletionItem,
  HostEncapsulateAnswer,
  HostExtractAnswer,
  HostExtractVariableAnswer,
  HostHoverPayload,
  HostImplementAnswer,
  HostInlineVariableAnswer,
  HostIntroduceParameterAnswer,
  HostLocation,
  HostMarker,
  HostMessage,
  HostMoveToModuleAnswer,
  HostOutlinePayload,
  HostRefactorVerdict,
  HostRenameAnswer,
  HostSemanticToken,
  HostSignatureInfo,
  HostTextEdit,
  HostTransport,
  SetTestsState,
  TestRow,
} from "../bridgeTypes.js";

/**
 * Holds every pending request-reply table between the editor surface and the host.
 * Each table tracks its own monotonic ids and timeouts independently.
 */
export class PendingRequests {
  readonly completions = new RequestTable<HostCompletionItem[]>();
  readonly hovers = new RequestTable<HostHoverPayload | null>();
  readonly signatures = new RequestTable<HostSignatureInfo | null>();
  readonly canonicalCases = new RequestTable<HostTextEdit[]>();
  readonly codeActions = new RequestTable<HostCodeAction[]>();
  /** The lightbulb's verdicts. An empty answer is no answer, and offers nothing. */
  readonly refactorings = new RequestTable<HostRefactorVerdict[]>();
  readonly analysisRules = new RequestTable<HostAnalysisRules | null>();
  readonly semanticTokens = new RequestTable<HostSemanticToken[] | null>();
  readonly navigations = new RequestTable<HostLocation[]>();
  /** A lens's count of uses. Null is a count nobody could give, which the lens says in words. */
  readonly referenceCounts = new RequestTable<number | null>();
  readonly renames = new RequestTable<HostRenameAnswer>();
  readonly extracts = new RequestTable<HostExtractAnswer>();
  readonly implements = new RequestTable<HostImplementAnswer>();
  readonly encapsulations = new RequestTable<HostEncapsulateAnswer>();
  readonly variables = new RequestTable<HostExtractVariableAnswer>();
  readonly inlines = new RequestTable<HostInlineVariableAnswer>();
  readonly moves = new RequestTable<HostMoveToModuleAnswer>();
  readonly parameters = new RequestTable<HostIntroduceParameterAnswer>();
  readonly outlines = new RequestTable<HostOutlinePayload | null>();
  readonly referenceMaps = new RequestTable<{
    map: ReferenceMapData | null;
    error?: string;
  }>();
  readonly codeObjects = new RequestTable<HostCodeObject[] | null>();
  readonly autoSize = new RequestTable<{ width: number; height: number } | null>();
  readonly localEdit = new RequestTable<{ ok: boolean; error?: string }>();
  readonly syncs = new RequestTable<Record<string, unknown>>();
  readonly changes = new RequestTable<Record<string, unknown>>();
  readonly scm = new RequestTable<Record<string, unknown>>();
  readonly powerQuery = new RequestTable<Record<string, unknown>>();
  readonly api = new RequestTable<Record<string, unknown>>();
}

export interface ResumeDocumentDragPayload {
  phase: "start" | "move" | "drop" | "cancel";
  module: string;
  project?: string;
  line?: number;
  member?: string;
  kind?: number;
  isProjectMap: boolean;
  clientX: number;
  clientY: number;
}

/** Narrow context passed from EditorBridge into handleHostMessage. */
export interface HostMessageContext {
  readonly transport: HostTransport;
  readonly documents: DocumentStore;
  readonly pending: PendingRequests;
  getShell(): Shell | null;
  getWorkspace(): Workspace | null;
  getSearchWidget(): SearchWidget | null;
  activeEditor(): monaco.editor.IStandaloneCodeEditor | null;
  openDocument(moduleName: string, project: string | null, text: string): void;
  noteHostSeq(moduleName: string, project: string | null, seq: number | undefined): void;
  resendDocument(moduleName: string, project: string | null): void;
  adoptLines(
    moduleName: string,
    project: string | null,
    seq: number,
    lines: { line: number; expected: string; text: string }[],
  ): void;
  clearDocuments(): void;
  renameProject(oldProject: string, newProject: string): void;
  syncDocument(moduleName: string, project: string | null, text: string): void;
  clearStubReveal(): void;
  consumeStubReveal(module: string | undefined): {
    module: string;
    project: string | null;
  } | null;
  setPendingCaret(caret: {
    module: string;
    project: string | null;
    line: number;
    column: number;
    selectLine: boolean;
    end?: { line: number; column: number };
    preserveFocus?: boolean;
  }): void;
  applyPendingCaret(): void;
  navigate(
    module: string,
    line: number,
    column: number,
    selectLine?: boolean,
    project?: string,
    endColumn?: number,
  ): void;
  runEditorCommand(id: string): void;
  runCommand(command: CommandRef): void;
  setHostActive(active: DocumentId | null, revision: number | null): void;
  setAnalysisStatus(status: AnalysisStatus, detail?: string): void;
  setDiagnostics(moduleName: string, project: string | null, markers: HostMarker[]): boolean;
  invalidateDocCaches(docKey: string): void;
  scheduleSemanticsMoved(): void;
  onAnalysisMoved(): void;
  setCurrentLine(line: number | null): void;
  setBreakpoints(
    lines: number[],
    target?: { module?: string | null; project?: string | null; clearAll?: boolean },
  ): void;
  dispatchFormMarkup(moduleName: string, project: string | null, payload: FormMarkupPayload): void;
  dispatchFormMarkupApplied(
    moduleName: string,
    project: string | null,
    outcome: FormMarkupApplied,
  ): void;
  dispatchFormMarkupLint(
    moduleName: string,
    project: string | null,
    findings: FormMarkupLintFinding[],
    draft: FormMarkupDraft | null,
  ): void;
  dispatchFormMarkupVocabulary(kinds: FormMarkupKind[]): void;
  dispatchDesignerApplySave(moduleName: string, project: string | null, run: boolean): void;
  onResumeDocumentDrag(payload: ResumeDocumentDragPayload): void;
  onChangesStamped(stamp: number): void;
  onScmStamped(stamp: number): void;
  onPowerQueryStamped(stamp: number): void;
  onPowerQueryApplySave(queryName: string, project: string | null): void;
  onFormatBeforeSave(moduleName: string, project: string | null): void;
  notifyEngineReady(): void;
  setLocals(
    stopped: boolean,
    context: string | null,
    rows: { expression: string; value: string; kind: string; depth?: number }[],
  ): void;
  setCallStack(
    stopped: boolean,
    frames: {
      index: number;
      project: string | null;
      module: string;
      procedure: string;
      line: number | null;
      raw: string;
      navigable?: boolean;
    }[],
    activeIndex: number,
    fullChain: boolean,
  ): void;
  setDebugState(
    mode: string,
    pendingEdits?: string | null,
    blockingModule?: string | null,
    blockingReason?: string | null,
  ): void;
  setTests(state: SetTestsState, rows: readonly TestRow[]): void;
  setTags(tags: CodeTagItem[]): void;
}

function parseJsonReply(json: string, fallback: Record<string, unknown>): Record<string, unknown> {
  try {
    return JSON.parse(json) as Record<string, unknown>;
  } catch {
    return fallback;
  }
}

/** Routes one inbound HostMessage to the appropriate bridge handler or pending request table. */
export function handleHostMessage(ctx: HostMessageContext, message: HostMessage): void {
  const shell = ctx.getShell();
  const workspace = ctx.getWorkspace();

  switch (message.type) {
    case "openDocument":
      ctx.openDocument(message.moduleName, message.project ?? null, message.text);
      ctx.noteHostSeq(message.moduleName, message.project ?? null, message.seq);
      return;
    case "resendDocument":
      ctx.resendDocument(message.moduleName, message.project ?? null);
      return;
    case "adoptLines":
      ctx.adoptLines(message.moduleName, message.project ?? null, message.seq, message.lines);
      return;
    case "clearDocuments":
      ctx.clearDocuments();
      return;
    case "syncDocument":
      ctx.syncDocument(message.moduleName, message.project ?? null, message.text);
      ctx.noteHostSeq(message.moduleName, message.project ?? null, message.seq);
      return;
    case "notice":
      // A refusal notice from OnDesignerEventStub means no setCaret will follow.
      ctx.clearStubReveal();
      shell?.notify(localizeHostMessage(message.text, uiT), message.sticky === true);
      return;
    case "editorCommand":
      ctx.runEditorCommand(message.id);
      return;
    case "immediateResult":
      shell?.appendImmediate(message.text, message.failed ? "failed" : "result");
      return;
    case "setModules": {
      // The open list is the models' truth too: a pane closed anywhere disposes its model
      // here, undo history and all, the same moment its tab leaves the strip. Designer and
      // history tabs ride the list wearing their face; their keys differ from the code
      // panes', so the model store - which only ever holds code documents - is untouched.
      const open: DocumentId[] = message.modules.map((module, index) => {
        const face = knownFace((message.faces ?? [])[index]);
        return {
          module,
          project: (message.projects ?? [])[index] ?? null,
          ...(face ? { face } : {}),
        };
      });
      ctx.documents.closeMissing(open.filter((id) => !id.face || isPowerQueryFace(id)));

      const activeFace = knownFace(message.activeFace);
      const hostActive: DocumentId | null = message.active
        ? {
            module: message.active,
            project: message.activeProject ?? null,
            ...(activeFace ? { face: activeFace } : {}),
          }
        : null;

      // Before setOpen, which is where the page answers this list when it answers at all.
      ctx.setHostActive(hostActive, typeof message.revision === "number" ? message.revision : null);

      workspace?.setOpen(open, message.dirty ?? [], hostActive);
      shell?.setWorkspaceEmpty(open.length === 0);
      const resolvedActive = workspace?.activeDocument() ?? hostActive ?? null;
      shell?.setActiveModule(
        resolvedActive?.module ?? null,
        resolvedActive?.project ?? null,
        resolvedActive?.face ?? null,
      );

      // A navigation whose module just became the shown one lands its caret now.
      ctx.applyPendingCaret();
      return;
    }
    case "renameProject":
      ctx.renameProject(message.oldProject, message.newProject);
      return;
    case "setFindings": {
      const mapped = message.findings.map((finding) => ({
        ...finding,
        severity: pageSeverity(finding.severity),
      }));
      shell?.setFindings(mapped);
      workspace?.setFindings(mapped);
      return;
    }
    case "setAnalysisStatus":
      setHelpAnalysisStatus(message.status, message.detail);
      ctx.setAnalysisStatus(message.status, message.detail);
      return;
    case "setProjects":
      shell?.setProjects(message.projects, message.host);
      return;
    case "setDiagnostics": {
      const docKey = docKeyOf(message.moduleName, message.project ?? null);
      const changed = ctx.setDiagnostics(
        message.moduleName,
        message.project ?? null,
        message.markers.map((marker) => ({ ...marker, severity: pageSeverity(marker.severity) })),
      );
      // Semantics ride the same analysis the markers do, and monaco re-queries tokens only
      // on EDITS - so colouring computed before the project seeded stood stale until the
      // developer happened to type (caught 2026-08-19: NameBox.SetFocus plain in a fresh
      // session while hover called it a method; a reload painted it). Whoever registers
      // the provider hangs a refresh here.
      if (changed) {
        ctx.invalidateDocCaches(docKey);
        ctx.scheduleSemanticsMoved();
      }
      return;
    }
    case "analysisMoved":
      ctx.onAnalysisMoved();
      return;
    case "setCurrentLine":
      ctx.setCurrentLine(message.line);
      return;
    case "setBreakpoints":
      ctx.setBreakpoints(message.lines, {
        module: message.module ?? null,
        project: message.project ?? null,
        clearAll: message.clearAll === true,
      });
      return;
    case "confirmClose":
      shell?.confirmClose(message.name, message.project ?? null);
      return;
    case "confirmBreakEdit":
      shell?.confirmBreakEdit(
        message.name,
        () =>
          ctx.transport.post({
            type: "confirmBreakEditApply",
            ...(message.followUp ? { followUp: message.followUp } : {}),
            ...(message.closeModule ? { closeModule: message.closeModule } : {}),
            ...(message.closeProject ? { closeProject: message.closeProject } : {}),
          }),
        {
          reason: message.reason ?? null,
          followUp: message.followUp ?? null,
        },
      );
      return;
    case "formMarkup":
      // Keyed by the FORM, not the tab: the answer describes the module, and whoever draws
      // it - today the designer tab's two halves - subscribes under the form's own key.
      ctx.dispatchFormMarkup(message.moduleName, message.project ?? null, message);
      return;
    case "formMarkupApplied":
      ctx.dispatchFormMarkupApplied(message.moduleName, message.project ?? null, message);
      return;
    case "formMarkupLint":
      ctx.dispatchFormMarkupLint(
        message.moduleName,
        message.project ?? null,
        message.findings,
        message.draft ? { form: message.draftForm ?? null, controls: message.draft } : null,
      );
      return;
    case "formMarkupVocabulary":
      // Not keyed by form: the vocabulary is the LANGUAGE's, so every listener hears it and
      // the first designer tab to open pays for all of them.
      ctx.dispatchFormMarkupVocabulary(message.kinds);
      return;
    case "designerApplySave":
      ctx.dispatchDesignerApplySave(
        message.moduleName,
        message.project ?? null,
        message.run === true,
      );
      return;
    case "revealLine":
      ctx.activeEditor()?.revealLineInCenterIfOutsideViewport(message.line);
      return;
    case "setCaret": {
      // A stub gesture's landing: the host just wrote (or found) the handler and this caret
      // is its line, so the reveal happens NOW, with the real line, through the same
      // navigate the row menu's Go-to rides - code face fronted, Sub focused. One writer,
      // nothing to race (2026-08-19; the placeholder this replaces lost by 5ms).
      const reveal = ctx.consumeStubReveal(message.module);
      if (reveal) {
        ctx.navigate(
          reveal.module,
          message.line,
          message.column,
          true,
          reveal.project ?? undefined,
        );
        return;
      }

      // NAMED WITH ITS MODULE, the caret waits for that module to be the one showing: the
      // host has just asked for it, and the page activates documents on its own time, so a
      // caret placed at once lands in whichever editor is still active. With an end it is a
      // SELECTION - the token a compile error named, selected as the native editor selects it
      // after the error box closes (#86).
      if (message.module !== undefined) {
        ctx.setPendingCaret({
          module: message.module,
          project: message.project ?? null,
          line: message.line,
          column: message.column,
          selectLine: false,
          ...(message.endLine !== undefined && message.endColumn !== undefined
            ? { end: { line: message.endLine, column: message.endColumn } }
            : {}),
          ...(message.preserveFocus ? { preserveFocus: true } : {}),
        });
        ctx.applyPendingCaret();
        return;
      }

      // The caret decides what an editor command acts on, and the host copies it into the
      // native pane before running one, so this is how anything outside the page aims a
      // Run or a Step at a particular procedure. With an end, it is a selection.
      const editor = ctx.activeEditor();
      if (message.endLine !== undefined && message.endColumn !== undefined) {
        const span = new monaco.Range(
          message.line,
          message.column,
          message.endLine,
          message.endColumn,
        );
        editor?.setSelection(span);
        editor?.revealRangeInCenterIfOutsideViewport(span);
        return;
      }
      editor?.setPosition({ lineNumber: message.line, column: message.column });
      editor?.revealLineInCenterIfOutsideViewport(message.line);
      return;
    }
    case "setMenu":
      shell?.setMenu(message.path, message.items);
      return;
    case "setChrome":
      shell?.setMenuBarVisible(message.menuBar);
      return;
    case "setNativeImmediate":
      shell?.setNativeImmediateOpen(message.open);
      return;
    case "resumeDocumentDrag":
      ctx.onResumeDocumentDrag({
        phase: message.phase,
        module: message.module,
        ...(message.project ? { project: message.project } : {}),
        ...(typeof message.line === "number" ? { line: message.line } : {}),
        ...(message.member ? { member: message.member } : {}),
        ...(typeof message.kind === "number" ? { kind: message.kind } : {}),
        isProjectMap: Boolean(message.isProjectMap),
        clientX: message.clientX,
        clientY: message.clientY,
      });
      return;
    case "setInstallPath":
      setInstallPath(message.path);
      return;
    case "setUpdate":
      applyUpdateState(message.state, message.open);
      return;
    case "setSystemColours":
      // What this machine calls a button face today: the colour picker's System half, which
      // only the host can answer.
      setSystemColours(message.colours);
      return;
    case "setProperties":
      shell?.setProperties(message.component, message.kind, message.properties);
      return;
    case "completionResult":
      ctx.pending.completions.settle(message.id, message.items);
      return;
    case "hoverResult":
      ctx.pending.hovers.settle(message.id, message.hover);
      return;
    case "signatureHelpResult":
      ctx.pending.signatures.settle(message.id, message.signature);
      return;
    case "canonicalCaseResult":
      ctx.pending.canonicalCases.settle(message.id, message.edits);
      return;
    case "analysisRulesResult":
      ctx.pending.analysisRules.settle(
        message.id,
        message.failed ? null : { rules: message.rules, overrides: message.overrides },
      );
      return;
    case "codeActionResult":
      ctx.pending.codeActions.settle(message.id, message.actions);
      return;
    case "refactoringsResult":
      ctx.pending.refactorings.settle(message.id, message.verdicts ?? []);
      return;
    case "renameResult":
      ctx.pending.renames.settle(message.id, {
        modules: message.modules,
        replaced: message.replaced,
        refused: message.refused ?? null,
      });
      return;
    case "introduceParameterResult":
      ctx.pending.parameters.settle(message.id, {
        parameter: message.parameter ?? null,
        declaredType: message.declaredType ?? null,
        value: message.value ?? null,
        procedure: message.procedure ?? null,
        modules: message.modules,
        callSites: message.callSites,
        refused: message.refused ?? null,
      });
      return;
    case "moveToModuleResult":
      ctx.pending.moves.settle(message.id, {
        moved: message.moved ?? null,
        from: message.from ?? null,
        to: message.to ?? null,
        modules: message.modules,
        requalified: message.requalified,
        refused: message.refused ?? null,
      });
      return;
    case "inlineVariableResult":
      ctx.pending.inlines.settle(message.id, {
        variable: message.variable ?? null,
        value: message.value ?? null,
        replaced: message.replaced,
        module: message.module ?? null,
        refused: message.refused ?? null,
      });
      return;
    case "extractVariableResult":
      ctx.pending.variables.settle(message.id, {
        variable: message.variable ?? null,
        declaredType: message.declaredType ?? null,
        isObject: message.isObject,
        expression: message.expression ?? null,
        module: message.module ?? null,
        refused: message.refused ?? null,
      });
      return;
    case "encapsulateResult":
      ctx.pending.encapsulations.settle(message.id, {
        field: message.field ?? null,
        backingField: message.backingField ?? null,
        accessors: message.accessors,
        module: message.module ?? null,
        refused: message.refused ?? null,
      });
      return;
    case "implementResult":
      ctx.pending.implements.settle(message.id, {
        interfaces: message.interfaces,
        added: message.added,
        module: message.module ?? null,
        refused: message.refused ?? null,
      });
      return;
    case "extractResult":
      ctx.pending.extracts.settle(message.id, {
        procedure: message.procedure ?? null,
        from: message.from ?? null,
        signature: message.signature ?? null,
        module: message.module ?? null,
        refused: message.refused ?? null,
      });
      return;
    case "navigationResult":
      ctx.pending.navigations.settle(message.id, message.locations);
      return;
    case "referenceCountResult":
      // Below zero is the host saying it could not ask: no engine, or no such module.
      ctx.pending.referenceCounts.settle(message.id, message.count >= 0 ? message.count : null);
      return;
    case "semanticTokensResult":
      // A failed answer is a shrug, not a statement of colourlessness.
      ctx.pending.semanticTokens.settle(message.id, message.failed ? null : message.tokens);
      return;
    case "syncResult":
      ctx.pending.syncs.settle(
        message.id,
        parseJsonReply(message.json, { error: uiT("ui.vbide.bridge.hostAnswerUnreadable") }),
      );
      return;
    case "changesResult":
      ctx.pending.changes.settle(
        message.id,
        parseJsonReply(message.json, { error: uiT("ui.vbide.bridge.hostAnswerUnreadable") }),
      );
      return;
    case "changesStamp":
      // Carries no counts, so there is nothing to apply - only somebody to tell.
      ctx.onChangesStamped(message.stamp);
      return;
    case "scmResult":
      ctx.pending.scm.settle(
        message.id,
        parseJsonReply(message.json, { error: uiT("ui.vbide.bridge.hostAnswerUnreadable") }),
      );
      return;
    case "scmStamp":
      ctx.onScmStamped(message.stamp);
      return;
    case "powerQueryResult":
      ctx.pending.powerQuery.settle(
        message.id,
        parseJsonReply(message.json, {
          ok: false,
          refusal: uiT("ui.vbide.bridge.pqAnswerUnreadable"),
        }),
      );
      return;
    case "powerQueryStamp":
      ctx.onPowerQueryStamped(message.stamp);
      return;
    case "powerQueryApplySave":
      ctx.onPowerQueryApplySave(message.queryName, message.project ?? null);
      return;
    case "formatBeforeSave":
      ctx.onFormatBeforeSave(message.moduleName, message.project ?? null);
      return;
    case "apiResult":
      ctx.pending.api.settle(
        message.id,
        parseJsonReply(message.json, { error: uiT("ui.vbide.bridge.hostAnswerUnreadable") }),
      );
      return;
    case "referenceMapResult":
      ctx.pending.referenceMaps.settle(message.id, {
        map: message.map ?? null,
        ...(message.error ? { error: message.error } : {}),
      });
      return;
    case "outlineResult":
      // A failed answer is a shrug, not a statement of emptiness.
      ctx.pending.outlines.settle(
        message.id,
        message.failed
          ? null
          : {
              procedures: message.procedures,
              symbols: message.symbols ?? message.procedures,
              ...(message.fallback ? { fallback: true } : {}),
            },
      );
      return;
    case "codeObjectsResult":
      ctx.pending.codeObjects.settle(message.id, message.failed ? null : message.objects);
      return;
    case "designerAutoSizeResult":
      ctx.pending.autoSize.settle(
        message.id,
        message.width === null || message.height === null
          ? null
          : { width: message.width, height: message.height },
      );
      return;
    case "setLanguageFacts":
      updateVbaLanguageFacts(message.types, message.procedures);
      ctx.notifyEngineReady();
      return;
    case "searchResult":
      ctx
        .getSearchWidget()
        ?.showSearchResults(
          message.id,
          message.matches,
          message.truncated,
          message.replaced ?? 0,
          message.invalid ?? false,
          message.singleModule ?? null,
          message.singleProject ?? null,
        );
      return;
    case "setLocals":
      ctx.setLocals(message.stopped ?? false, message.context ?? null, message.rows ?? []);
      return;
    case "setLocalValueResult":
      ctx.pending.localEdit.settle(message.id, {
        ok: Boolean(message.ok),
        ...(message.error ? { error: message.error } : {}),
      });
      return;
    case "setWatches":
      shell?.setWatches(message.stopped, message.rows ?? [], message.context ?? null);
      return;
    case "setCallStack":
      ctx.setCallStack(
        message.stopped ?? false,
        message.frames ?? [],
        message.activeIndex ?? 0,
        message.fullChain === true,
      );
      return;
    case "setDebugState":
      ctx.setDebugState(
        message.mode,
        message.pendingEdits ?? null,
        message.blockingModule ?? null,
        message.blockingReason ?? null,
      );
      return;
    case "setTests":
      ctx.setTests(message, message.rows);
      return;
    case "setTags":
      ctx.setTags(message.tags);
      return;
    case "obLibrariesResult":
    case "obTypesResult":
    case "obMembersResult":
    case "setTheme":
      // The Object Browser is its own page in its own window now; its answers never
      // arrive on the editor's transport. Its theme is told to it, not to the editor.
      return;
    case "setSettings":
      // Handed over whole. Coercing here as well as in applySettings meant two normalisations
      // of the same six values, and the second one silently decided what a missing field meant.
      applySettings(message);
      return;
    case "setUiState":
      restoreUiPreferences(
        message.values,
        (key, value) => ctx.transport.post({ type: "uiStateChanged", key, value }),
        message.preferShared,
      );
      return;
    default: {
      const unknown: never = message;
      console.warn("[xlide] unhandled host message", unknown);
    }
  }
}
