import type * as monaco from "monaco-editor/editor/editor.api.js";
import { docKeyOf, type DocumentId, type DocumentStore } from "../documents.js";
import { uiT } from "../i18n.js";
import { scanProceduresLines } from "../procedureat.js";
import { remember } from "../bridgeHelpers.js";
import type {
  FormMarkupApplied,
  FormMarkupDraft,
  FormMarkupKind,
  FormMarkupLintFinding,
  FormMarkupPayload,
  HostCodeObject,
  HostCompletionItem,
  HostHoverPayload,
  HostLocation,
  HostOutlinePayload,
  HostProcedure,
  HostSemanticToken,
  HostSignatureInfo,
  HostTransport,
} from "../bridgeTypes.js";
import type { PendingRequests } from "./hostMessages.js";

export interface LanguageAndDesignerHooks {
  readonly transport: HostTransport;
  readonly documents: DocumentStore;
  readonly pending: PendingRequests;
  notifySemanticsMayHaveMoved(): void;
}

/**
 * Manages language intelligence queries (completions, hover, signatures, navigation,
 * outlines, semantic tokens with epoch-aware caching) and form designer markup/event RPCs.
 */
export class BridgeLanguageAndDesigner {
  private readonly hooks: LanguageAndDesignerHooks;

  private readonly formMarkupWatchers = new Map<string, (payload: FormMarkupPayload) => void>();
  private readonly formMarkupAppliedWatchers = new Map<
    string,
    (outcome: FormMarkupApplied) => void
  >();
  private readonly formMarkupVocabularyWatchers = new Set<(kinds: FormMarkupKind[]) => void>();
  private readonly formMarkupLintWatchers = new Map<
    string,
    (findings: FormMarkupLintFinding[], draft: FormMarkupDraft | null) => void
  >();
  private readonly designerApplySaveWatchers = new Map<string, (run: boolean) => void>();

  /** In-flight outline requests keyed by document+version+epoch so Explorer and Outline share one RPC. */
  private readonly inFlightOutlines = new Map<string, Promise<HostOutlinePayload | null>>();

  /** Bumped whenever analysis moves so in-flight pre-analysis replies cannot poison caches. */
  private analysisEpoch = 0;
  private readonly docAnalysisEpoch = new Map<string, number>();
  private semanticsMoveQueued = false;

  /**
   * The colouring last answered for a document at a version. A FEW of them, not one: the whole
   * point is switching between tabs, and a cache holding only the newest answer misses every
   * time two modules alternate, which is the case that was reported.
   */
  private readonly colouringByDoc = new Map<string, HostSemanticToken[]>();

  /** The last outline answered for one module at one version, for the same reason. */
  private readonly outlineByDoc = new Map<string, HostOutlinePayload>();

  constructor(hooks: LanguageAndDesignerHooks) {
    this.hooks = hooks;
  }

  invalidateDocCaches(docKey: string): void {
    this.docAnalysisEpoch.set(docKey, (this.docAnalysisEpoch.get(docKey) ?? 0) + 1);
    const prefix = `${docKey}@`;
    for (const k of this.colouringByDoc.keys()) {
      if (k.startsWith(prefix)) {
        this.colouringByDoc.delete(k);
      }
    }
    for (const k of this.outlineByDoc.keys()) {
      if (k.startsWith(prefix)) {
        this.outlineByDoc.delete(k);
      }
    }
    for (const k of this.inFlightOutlines.keys()) {
      if (k.startsWith(prefix)) {
        this.inFlightOutlines.delete(k);
      }
    }
  }

  deleteDocEpoch(docKey: string): void {
    this.docAnalysisEpoch.delete(docKey);
  }

  clearCaches(): void {
    this.colouringByDoc.clear();
    this.outlineByDoc.clear();
    this.inFlightOutlines.clear();
  }

  renameProject(oldProject: string, newProject: string): void {
    const oldLow = oldProject.trim().toLowerCase();
    const nextLow = newProject.trim().toLowerCase();
    if (!oldLow || !nextLow || oldLow === nextLow) {
      return;
    }
    const prefix = `${oldLow}\0`;
    const nextPrefix = `${nextLow}\0`;
    const rekeyMap = <T>(map: Map<string, T>): void => {
      for (const [k, val] of [...map]) {
        if (k.startsWith(prefix)) {
          map.delete(k);
          map.set(`${nextPrefix}${k.slice(prefix.length)}`, val);
        }
      }
    };
    rekeyMap(this.formMarkupWatchers);
    rekeyMap(this.formMarkupAppliedWatchers);
    rekeyMap(this.formMarkupLintWatchers);
    rekeyMap(this.designerApplySaveWatchers);
    rekeyMap(this.docAnalysisEpoch);
    this.clearCaches();
  }

  onAnalysisMoved(): void {
    this.analysisEpoch += 1;
    this.colouringByDoc.clear();
    this.outlineByDoc.clear();
    this.hooks.notifySemanticsMayHaveMoved();
  }

  scheduleSemanticsMoved(): void {
    if (this.semanticsMoveQueued) {
      return;
    }
    this.semanticsMoveQueued = true;
    queueMicrotask(() => {
      this.semanticsMoveQueued = false;
      this.hooks.notifySemanticsMayHaveMoved();
    });
  }

  // --- Form Designer markup & watchers ---

  /**
   * Asks the host for a form's projection - the markup text and the spec it prints - and
   * routes the answer to whoever watches that form. The answer is a broadcast rather than a
   * reply: an apply, a later request, or another view of the same form all land here, and the
   * designer tab wants each one, not only the one it asked for.
   */
  requestFormMarkup(module: string, project: string | null): void {
    this.hooks.transport.post({
      type: "requestFormMarkup",
      module,
      ...(project ? { project } : {}),
    });
  }

  private static removeWatcher<T>(map: Map<string, T>, watcher: T): void {
    for (const [k, candidate] of map) {
      if (candidate === watcher) {
        map.delete(k);
      }
    }
  }

  /** Watches a form's projection answers; returns the unwatch. One watcher per form. */
  onFormMarkup(
    module: string,
    project: string | null,
    watcher: (payload: FormMarkupPayload) => void,
  ): () => void {
    const key = docKeyOf(module, project);
    this.formMarkupWatchers.set(key, watcher);
    return () => {
      BridgeLanguageAndDesigner.removeWatcher(this.formMarkupWatchers, watcher);
    };
  }

  dispatchFormMarkup(moduleName: string, project: string | null, payload: FormMarkupPayload): void {
    this.formMarkupWatchers.get(docKeyOf(moduleName, project))?.(payload);
  }

  /** Applies the designer tab's document to the form; the outcome and a fresh projection
   * come back through the watchers. */
  applyFormMarkup(module: string, project: string | null, markup: string): void {
    this.hooks.transport.post({
      type: "applyFormMarkup",
      module,
      ...(project ? { project } : {}),
      markup,
    });
  }

  /** Watches a form's apply outcomes; returns the unwatch. One watcher per form. */
  onFormMarkupApplied(
    module: string,
    project: string | null,
    watcher: (outcome: FormMarkupApplied) => void,
  ): () => void {
    const key = docKeyOf(module, project);
    this.formMarkupAppliedWatchers.set(key, watcher);
    return () => {
      BridgeLanguageAndDesigner.removeWatcher(this.formMarkupAppliedWatchers, watcher);
    };
  }

  dispatchFormMarkupApplied(
    moduleName: string,
    project: string | null,
    outcome: FormMarkupApplied,
  ): void {
    this.formMarkupAppliedWatchers.get(docKeyOf(moduleName, project))?.(outcome);
  }

  /** Asks the host to lint the document as it stands; findings return through the watcher. */
  lintFormMarkup(module: string, project: string | null, markup: string): void {
    this.hooks.transport.post({
      type: "lintFormMarkup",
      module,
      ...(project ? { project } : {}),
      markup,
    });
  }

  /** Asks for the markup language's vocabulary - every kind and its properties, measured. Not
   * keyed by form: the answer is the same for every document, and the module travels only so
   * the host can describe the Form itself from a live one. */
  requestFormMarkupVocabulary(module: string, project: string | null): void {
    this.hooks.transport.post({
      type: "requestFormMarkupVocabulary",
      module,
      ...(project ? { project } : {}),
    });
  }

  /** Watches for the vocabulary; returns the unwatch. Every designer view listens, because any
   * of them may be the one whose request is answered. */
  onFormMarkupVocabulary(watcher: (kinds: FormMarkupKind[]) => void): () => void {
    this.formMarkupVocabularyWatchers.add(watcher);
    return () => {
      this.formMarkupVocabularyWatchers.delete(watcher);
    };
  }

  dispatchFormMarkupVocabulary(kinds: FormMarkupKind[]): void {
    for (const watcher of this.formMarkupVocabularyWatchers) {
      watcher(kinds);
    }
  }

  /** Watches a form's lint answers; returns the unwatch. One watcher per form. */
  onFormMarkupLint(
    module: string,
    project: string | null,
    watcher: (findings: FormMarkupLintFinding[], draft: FormMarkupDraft | null) => void,
  ): () => void {
    const key = docKeyOf(module, project);
    this.formMarkupLintWatchers.set(key, watcher);
    return () => {
      BridgeLanguageAndDesigner.removeWatcher(this.formMarkupLintWatchers, watcher);
    };
  }

  dispatchFormMarkupLint(
    moduleName: string,
    project: string | null,
    findings: FormMarkupLintFinding[],
    draft: FormMarkupDraft | null,
  ): void {
    this.formMarkupLintWatchers.get(docKeyOf(moduleName, project))?.(findings, draft);
  }

  /** The host's Ctrl+S asking a designer tab to apply-then-save; keyed by the form. `run` is
   * F5 asking for the same apply with the form launched INSTEAD of the save - Run never
   * writes the file. */
  onDesignerApplySave(
    module: string,
    project: string | null,
    watcher: (run: boolean) => void,
  ): () => void {
    const key = docKeyOf(module, project);
    this.designerApplySaveWatchers.set(key, watcher);
    return () => {
      BridgeLanguageAndDesigner.removeWatcher(this.designerApplySaveWatchers, watcher);
    };
  }

  dispatchDesignerApplySave(moduleName: string, project: string | null, run: boolean): void {
    this.designerApplySaveWatchers.get(docKeyOf(moduleName, project))?.(run);
  }

  /** A canvas double-click: the host writes or shows the control's default event handler.
   * A null control means the form itself. */
  designerEventStub(module: string, project: string | null, control: string | null): void {
    this.hooks.transport.post({
      type: "designerEventStub",
      module,
      ...(project ? { project } : {}),
      ...(control ? { control } : {}),
    });
  }

  /**
   * Bring to Front / Send to Back: MSForms' ZOrder, on the MODEL rather than on the document.
   *
   * The one canvas gesture that does not go through the text, because the dialect cannot say
   * what it does - the Controls collection a projection walks is not in z-order and does not
   * move when ZOrder is called. So this lands like a Properties panel edit: at once, with no
   * Ctrl+S in between.
   */
  designerZOrder(module: string, project: string | null, control: string, front: boolean): void {
    this.hooks.transport.post({
      type: "designerZOrder",
      module,
      ...(project ? { project } : {}),
      control,
      front,
    });
  }

  /** One of a control's properties, written straight at the model through the host's own
   * SetControlProperty - the same call the Properties panel and the api route make. The tab-order
   * dialog is what asks: a Move Up is a TabIndex write, and MSForms renumbers the rest. */
  designerSetProperty(
    module: string,
    project: string | null,
    control: string,
    property: string,
    value: string,
  ): void {
    this.hooks.transport.post({
      type: "designerSetProperty",
      module,
      ...(project ? { project } : {}),
      control,
      property,
      value,
    });
  }

  /** The canvas selection changed: the Properties panel follows it host-side. A null
   * control is the form's ground - the component itself. */
  designerSelection(module: string, project: string | null, control: string | null): void {
    this.hooks.transport.post({
      type: "designerSelection",
      module,
      ...(project ? { project } : {}),
      ...(control ? { control } : {}),
    });
  }

  /**
   * What MSForms' own AutoSize would make a control, for the canvas's "Size to Fit".
   *
   * The host measures and puts the control straight back; nothing is changed by asking. Null is
   * a control with no natural size - an AutoSize it does not have, or one it would not answer -
   * and the caller says so rather than resizing anything to nothing.
   */
  requestDesignerAutoSize(
    module: string,
    project: string | null,
    control: string,
  ): Promise<{ width: number; height: number } | null> {
    return this.hooks.pending.autoSize.ask(
      () => null,
      8000,
      (id) =>
        this.hooks.transport.post({
          type: "designerAutoSize",
          id,
          module,
          control,
          ...(project ? { project } : {}),
        }),
    );
  }

  /** Updates a variable's value in the paused Break Mode scope from the Locals pane (#549). */
  setLocalValue(expression: string, value: string): Promise<{ ok: boolean; error?: string }> {
    return this.hooks.pending.localEdit.ask(
      () => ({ ok: false, error: uiT("ui.vbide.host.locals.assignNoResponse") }),
      6000,
      (id) =>
        this.hooks.transport.post({
          type: "setLocalValue",
          id,
          expression,
          value,
        }),
    );
  }

  // --- Language intelligence & cached queries ---

  /**
   * Asks the host what can be typed at an offset. Resolves empty rather than rejecting when the
   * host is slow or gone, because a completion that fails is a list that does not open, not an
   * error anybody should see.
   */
  requestCompletions(offset: number, triggerCharacter?: string): Promise<HostCompletionItem[]> {
    return this.hooks.pending.completions.ask(
      () => [],
      2000,
      (id) =>
        this.hooks.transport.post(
          triggerCharacter
            ? { type: "completion", id, offset, triggerCharacter }
            : { type: "completion", id, offset },
        ),
    );
  }

  requestImmediateCompletions(
    text: string,
    offset: number,
    triggerCharacter?: string,
  ): Promise<HostCompletionItem[]> {
    return this.hooks.pending.completions.ask(
      () => [],
      2000,
      (id) =>
        this.hooks.transport.post(
          triggerCharacter
            ? { type: "immediateCompletion", id, text, offset, triggerCharacter }
            : { type: "immediateCompletion", id, text, offset },
        ),
    );
  }

  requestImmediateHover(text: string, offset: number): Promise<HostHoverPayload | null> {
    return this.hooks.pending.hovers.ask(
      () => null,
      2000,
      (id) => this.hooks.transport.post({ type: "immediateHover", id, text, offset }),
    );
  }

  requestImmediateSignatureHelp(text: string, offset: number): Promise<HostSignatureInfo | null> {
    return this.hooks.pending.signatures.ask(
      () => null,
      2000,
      (id) => this.hooks.transport.post({ type: "immediateSignatureHelp", id, text, offset }),
    );
  }

  /**
   * Asks the host what the identifier at an offset is. Resolves null rather than rejecting when
   * the host is slow or gone: a hover that fails is a tooltip that does not appear, not an error.
   */
  requestHover(offset: number): Promise<HostHoverPayload | null> {
    this.hooks.pending.hovers.settleAll(() => null);
    return this.hooks.pending.hovers.ask(
      () => null,
      2000,
      (id) => this.hooks.transport.post({ type: "hover", id, offset }),
    );
  }

  /**
   * Asks the host for the call tip at an offset. Resolves null rather than rejecting: a tip that
   * fails is a tip that does not show.
   */
  requestSignatureHelp(offset: number): Promise<HostSignatureInfo | null> {
    return this.hooks.pending.signatures.ask(
      () => null,
      2000,
      (id) => this.hooks.transport.post({ type: "signatureHelp", id, offset }),
    );
  }

  /**
   * The objects a module can handle events of, read from the text on screen: a WithEvents line
   * typed a moment ago is in the list before the host has seen it.
   */
  requestCodeObjects(
    module: string,
    project: string | undefined,
    text: string,
  ): Promise<HostCodeObject[] | null> {
    return this.hooks.pending.codeObjects.ask(
      () => null,
      8000,
      (id) =>
        this.hooks.transport.post({
          type: "codeObjects",
          id,
          module,
          ...(project ? { project } : {}),
          text,
        }),
    );
  }

  /** An event picked in the Procedure list: the host goes to its handler, writing it first if need be. */
  goToEventHandler(module: string, project: string | null, object: string, event: string): void {
    this.hooks.transport.post({
      type: "eventHandler",
      module,
      ...(project ? { project } : {}),
      object,
      event,
    });
  }

  private localOutlineFallback(model: monaco.editor.ITextModel | null): HostOutlinePayload | null {
    if (!model || model.isDisposed()) {
      return null;
    }
    const ranges = scanProceduresLines(model.getLineCount(), (line) => model.getLineContent(line));
    const procedures: HostProcedure[] = ranges.map((range) => ({
      name: range.name,
      kind: range.kind,
      line: range.header,
      endLine: range.end,
    }));
    return { procedures, symbols: procedures, fallback: true };
  }

  requestOutlineFull(module: string, project?: string): Promise<HostOutlinePayload | null> {
    // Held the same way the colouring is, and for the same measurement: a 7,200-procedure module
    // answers 343,317 characters, and the tree asked for it again on every activation.
    const model = this.hooks.documents.get(module, project ?? null);
    const docKey = docKeyOf(module, project ?? null);
    const epoch = this.analysisEpoch;
    const docEpoch = this.docAnalysisEpoch.get(docKey) ?? 0;
    const key = model ? `${docKey}@${model.getVersionId()}#${epoch}:${docEpoch}` : null;
    if (key) {
      const held = this.outlineByDoc.get(key);
      if (held) {
        return Promise.resolve(held);
      }
      const pending = this.inFlightOutlines.get(key);
      if (pending) {
        return pending;
      }
    }

    const request = this.hooks.pending.outlines
      .ask(
        () => null,
        8000,
        (id) =>
          this.hooks.transport.post({
            type: "outline",
            id,
            module,
            ...(project ? { project } : {}),
          }),
      )
      .then((payload) => {
        const currentModel = this.hooks.documents.get(module, project ?? null);
        // Never leave an open module with zero procedures in Explorer when the host timed out,
        // failed, or answered empty on a module whose live text clearly declares procedures (#562).
        if (payload === null) {
          return this.localOutlineFallback(currentModel);
        }

        if (payload.procedures.length === 0 && currentModel && !currentModel.isDisposed()) {
          const local = this.localOutlineFallback(currentModel);
          if (local && local.procedures.length > 0) {
            return local;
          }
        }

        if (
          key &&
          !payload.fallback &&
          this.analysisEpoch === epoch &&
          (this.docAnalysisEpoch.get(docKey) ?? 0) === docEpoch
        ) {
          remember(this.outlineByDoc, key, payload);
        }

        return payload;
      })
      .finally(() => {
        if (key && this.inFlightOutlines.get(key) === request) {
          this.inFlightOutlines.delete(key);
        }
      });

    if (key) {
      this.inFlightOutlines.set(key, request);
    }
    return request;
  }

  requestOutline(module: string, project?: string): Promise<HostProcedure[] | null> {
    return this.requestOutlineFull(module, project).then((payload) =>
      payload ? payload.procedures : null,
    );
  }

  requestOutlineSymbols(module: string, project?: string): Promise<HostProcedure[] | null> {
    return this.requestOutlineFull(module, project).then((payload) =>
      payload ? payload.symbols : null,
    );
  }

  /**
   * Asks the host where the symbol at an offset is declared, or everywhere in the project it is
   * used. Resolves empty rather than rejecting: navigation that fails is a click that does not
   * move the cursor.
   */
  requestNavigation(
    offset: number,
    references: boolean,
    includeDeclaration = true,
    of?: DocumentId | null,
    excludeReturnAssignments = false,
  ): Promise<HostLocation[]> {
    // NAMED, when the asker knows which module it means. Unnamed, the host answers for the
    // module it is showing, which is right for a key pressed in the focused editor and wrong for
    // a lens clicked in the other half of a split: the click and the activation it causes are
    // two messages, and the question must not depend on which one the host reads first.
    const named = of ? { module: of.module, ...(of.project ? { project: of.project } : {}) } : {};
    return this.hooks.pending.navigations.ask(
      () => [],
      8000,
      (id) =>
        this.hooks.transport.post(
          references
            ? {
                type: "references",
                id,
                offset,
                includeDeclaration,
                ...(excludeReturnAssignments ? { excludeReturnAssignments: true } : {}),
                ...named,
              }
            : { type: "definition", id, offset },
        ),
    );
  }

  /**
   * Asks the host how many places in the project use the symbol at an offset of one module, its
   * declaration aside. Named by module, the way colouring is: a split draws lenses in two modules
   * at once, and a count for "whichever the host is showing" would land over the wrong one.
   * Null is a count nobody could give - no engine, no such module, or no answer in time.
   */
  requestReferenceCount(model: monaco.editor.ITextModel, offset: number): Promise<number | null> {
    const shown = this.hooks.documents.idOf(model);
    if (!shown) {
      return Promise.resolve(null);
    }

    return this.hooks.pending.referenceCounts.ask(
      () => null,
      8000,
      (id) =>
        this.hooks.transport.post({
          type: "referenceCount",
          id,
          module: shown.module,
          ...(shown.project ? { project: shown.project } : {}),
          offset,
        }),
    );
  }

  /**
   * Asks the host to colour a model. Addressed by the model's own document, not by whichever is
   * host-active: the editor colours every model it is showing, and a split shows two.
   *
   * Resolves null rather than empty when the host cannot answer, so the caller can keep the
   * colouring already on screen - a module that suddenly loses its analysed colours reads as the
   * analysis having broken, which is exactly what it would be lying about.
   */
  requestSemanticTokens(
    model: monaco.editor.ITextModel,
    accept?: (tokens: HostSemanticToken[]) => boolean,
  ): Promise<HostSemanticToken[] | null> {
    const shown = this.hooks.documents.idOf(model);
    if (!shown) {
      return Promise.resolve(null);
    }

    // ANSWERED FROM HERE WHEN NOTHING CAN HAVE CHANGED IT. The editor asks its provider every
    // time a model is shown, so switching to a tab re-fetched the whole module's colouring: on a
    // 64,802-line module that is 1,328,608 characters across the bridge for an answer identical
    // to the one already painted, and it made every switch cost a third of a second with the
    // host's message pump stalling inside it (measured 2026-08-21).
    //
    // Two things change the answer and both are known here: the model's own version, which moves
    // on every edit, and the analysis moving under it, which is exactly what semanticsMayHaveMoved
    // announces - and that clears this.
    const askedVersion = model.getVersionId();
    const docKey = docKeyOf(shown.module, shown.project ?? null);
    const epoch = this.analysisEpoch;
    const docEpoch = this.docAnalysisEpoch.get(docKey) ?? 0;
    const key = `${docKey}@${askedVersion}#${epoch}:${docEpoch}`;
    const held = this.colouringByDoc.get(key);
    if (held) {
      return Promise.resolve(held);
    }

    return this.hooks.pending.semanticTokens
      .ask(
        () => null,
        8000,
        (id) =>
          this.hooks.transport.post({
            type: "semanticTokens",
            id,
            module: shown.module,
            ...(shown.project ? { project: shown.project } : {}),
          }),
      )
      .then((tokens) => {
        // Null is "the host could not answer", which the caller turns into "keep what is
        // painted". Holding on to that would keep the module uncoloured until something else
        // moved, so only a real answer matching the current version, epoch, and text is kept.
        if (
          tokens &&
          !model.isDisposed() &&
          model.getVersionId() === askedVersion &&
          this.analysisEpoch === epoch &&
          (this.docAnalysisEpoch.get(docKey) ?? 0) === docEpoch &&
          (!accept || accept(tokens))
        ) {
          remember(this.colouringByDoc, key, tokens);
        }

        return tokens;
      });
  }
}
