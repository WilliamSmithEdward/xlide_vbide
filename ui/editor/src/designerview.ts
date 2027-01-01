/*
 * The form designer tab's body: the markup document and the visual form, side by side.
 *
 * One view per form, owned by the page and reparented between editor groups as its tab moves,
 * so the markup editor's scroll, caret and undo ride along. Both halves are drawn from one
 * answer (the host walks the form once and sends the markup text with the spec it printed)
 * so the document and the picture cannot describe two different moments of the form.
 *
 * Both halves edit the same markup document: canvas gestures rewrite control lines as single
 * undoable edits, the draft preview reflects them immediately, Ctrl+S applies to the form,
 * and Ctrl+Z reverses them from either half.
 */

import * as monaco from "monaco-editor/editor/editor.api.js";
import type {
  FormMarkupApplied,
  FormMarkupControl,
  FormMarkupDraft,
  FormMarkupLintFinding,
  FormMarkupPayload,
} from "./bridge.js";
import { getSystemColours } from "./colourpicker.js";
import { PT, TYPING_DEBOUNCE, type Box, type DesignerViewDeps } from "./designerTypes.js";
import type { DocumentId } from "./documents.js";
import { addZoomActions } from "./editorzoom.js";
import {
  FORM_MARKUP_LANGUAGE,
  markupVocabulary,
  registerMarkupLanguage,
  setMarkupVocabulary,
} from "./formmarkuplang.js";
import type { PictureLayer } from "./formpicture.js";
import { localizeHostMessage } from "./hostmessagei18n.js";
import { isImeComposing, onDidChangeUiLanguage, uiT } from "./i18n.js";
import { editorHoverOptions } from "./hoverPopup.js";
import {
  currentSettings,
  editorFontFamilyCss,
  editorFontPixels,
  interfaceScale,
  onSettingsApplied,
} from "./settings.js";
import { ArrangeClipboardController } from "./designer/arrangeAndClipboard.js";
import { CanvasGestureController } from "./designer/canvasGestures.js";
import {
  applyCanvasZoom,
  buildCanvasSnapshot,
  computeFitZoom,
  dressCanvasSelection,
  dressDraftPayload,
  formatBoundsReadout,
  openPagesForControl,
  readOpenChildName,
  renderFormCanvas,
  resolveOpenTabIndex,
  type CanvasSnapshot,
} from "./designer/canvasRender.js";
import {
  addFromToolboxAct,
  deleteControlAct,
  dragControlAct,
  marqueeOverAct,
  openTabMenuAct,
  openTabOnAct,
  resizeControlAct,
  type DebugActsHost,
} from "./designer/debugActs.js";
import {
  HeaderLineIndex,
  blockOf,
  completionsFromModel,
  deleteFromModel,
  deleteGroupFromModel,
  headerHintFromModel,
  headerOf,
  hoverFromModel,
  readLintMarkers,
  readTagMeta,
  renameControlInModel,
  resolveControlAtMarkupCaret,
  showLintMarkers,
  spellsProperty,
  writeBoxesToModel,
  writePropertyToModel,
} from "./designer/documentOps.js";
import {
  buildDraftControlProperties,
  isValidDraftControlName,
} from "./designer/draftProperties.js";
import { baseBox, paintBox, paintCanvasGrid } from "./designer/geometry.js";
import {
  MarkupAnnotationsController,
  buildDesignerChrome,
  installDesignerSplitter,
  type DesignerChrome,
} from "./designer/markupHandlers.js";

/** Markup editors made so far, so each one's Ctrl+S context key has a name of its own. */
let markupEditors = 0;

export type { DesignerViewDeps } from "./designerTypes.js";

export class DesignerView {
  readonly root: HTMLElement;
  readonly id: DocumentId;

  private readonly chrome: DesignerChrome;
  private orientation: "stacked" | "beside" = "stacked";
  private collapsed: "markup" | "canvas" | null = null;

  private readonly editor: monaco.editor.IStandaloneCodeEditor;
  private readonly model: monaco.editor.ITextModel;
  private readonly index: HeaderLineIndex;
  private readonly deps: DesignerViewDeps;
  private readonly request: () => void;

  private readonly unwatch: () => void;
  private readonly unwatchApplied: () => void;
  private readonly unwatchLint: () => void;
  private readonly unwatchApplySave: () => void;
  private readonly unwatchVocabulary: () => void;
  private readonly unwatchSettings: () => void;
  private readonly unwatchLanguage: () => void;
  private readonly endSplitterDrag: () => void;
  private readonly disposables: monaco.IDisposable[] = [];

  private readonly annotations: MarkupAnnotationsController;
  private readonly gestures: CanvasGestureController;
  private readonly arrangeClipboard: ArrangeClipboardController;
  private readonly debugHost: DebugActsHost;

  private lintTimer: ReturnType<typeof setTimeout> | undefined;
  private selectionSyncTimer: ReturnType<typeof setTimeout> | undefined;
  private lastPayload: FormMarkupPayload | null = null;
  private shownPayload: FormMarkupPayload | null = null;
  private readonly shownPage = new Map<string, string>();
  private readonly shownTab = new Map<string, number>();

  private zoom = 1;
  private formGround: PictureLayer | null = null;
  private draftShown = false;

  private selectedName: string | null = null;
  private readonly extras = new Set<string>();
  private followingSelection = false;

  private readonly pendingLintVersions: number[] = [];
  private lastCursorSyncLine = 0;
  private lastContentEditVersion = -1;

  private canonical: string | null = null;
  private dirty = false;
  private awaitingAdopt = false;
  private syncSelectionOnNextUpdate = false;
  private pendingFinish: { run: boolean } | null = null;
  private readonly pendingActOutcomes: ((outcome: FormMarkupApplied) => void)[] = [];

  private readonly onWindowBlur = (): void => {
    this.gestures.cancelDrag();
    this.gestures.cancelToolboxDrag();
  };

  constructor(id: DocumentId, deps: DesignerViewDeps) {
    this.id = id;
    this.deps = deps;
    this.request = deps.request;

    const chrome = buildDesignerChrome({
      id,
      deps,
      onToggleCollapse: (which) => {
        this.setCollapsed(this.collapsed === which ? null : which);
      },
      onToolboxPress: (event) => this.gestures.onToolboxPress(event),
      onShowTabOrder: () => {
        this.showTabOrder();
      },
      onSetZoom: (what) => {
        this.setZoom(what);
      },
    });

    this.chrome = chrome;
    this.root = chrome.root;

    this.chrome.canvasScroll.addEventListener(
      "wheel",
      (event) => {
        this.chrome.canvasScroll.scrollTop += event.deltaY;
        this.chrome.canvasScroll.scrollLeft += event.deltaX;
        event.preventDefault();
      },
      { passive: false },
    );

    this.chrome.canvasScroll.addEventListener("pointerdown", (event) =>
      this.gestures.onCanvasPress(event),
    );
    this.chrome.canvasScroll.addEventListener("pointermove", (event) =>
      this.gestures.onCanvasDragMove(event),
    );
    this.chrome.canvasScroll.addEventListener("pointerup", (event) =>
      this.gestures.onCanvasDrop(event),
    );
    this.chrome.canvasScroll.addEventListener("pointercancel", () => this.gestures.cancelDrag());
    this.chrome.canvasScroll.addEventListener("lostpointercapture", () =>
      this.gestures.cancelDrag(),
    );
    this.chrome.canvasScroll.addEventListener("keydown", (event) =>
      this.gestures.onCanvasKey(event),
    );
    this.chrome.canvasScroll.addEventListener("contextmenu", (event) =>
      this.arrangeClipboard.onCanvasMenu(event),
    );
    window.addEventListener("blur", this.onWindowBlur);

    this.root.addEventListener(
      "keydown",
      (event) => {
        if (isImeComposing(event)) {
          return;
        }
        if (
          (event.ctrlKey || event.metaKey) &&
          !event.altKey &&
          (event.key === "s" || event.key === "S")
        ) {
          event.preventDefault();
          event.stopPropagation();
          this.applyNow();
          return;
        }

        if (
          event.key === "F7" &&
          !event.ctrlKey &&
          !event.metaKey &&
          !event.altKey &&
          !event.shiftKey
        ) {
          event.preventDefault();
          event.stopPropagation();
          this.deps.viewCode();
        }
      },
      { capture: true },
    );

    registerMarkupLanguage();
    this.model = monaco.editor.createModel(
      "",
      FORM_MARKUP_LANGUAGE,
      monaco.Uri.parse(
        `xlide-form://form/${encodeURIComponent((id.project ?? "").toLowerCase())}/${encodeURIComponent(id.module)}`,
      ),
    );
    this.index = new HeaderLineIndex(this.model);

    this.editor = monaco.editor.create(this.chrome.markupHost, {
      model: this.model,
      automaticLayout: true,
      fontFamily: editorFontFamilyCss(currentSettings()),
      fontSize: editorFontPixels(currentSettings()),
      tabSize: 4,
      insertSpaces: true,
      detectIndentation: false,
      minimap: { enabled: false },
      lineNumbers: "on",
      folding: false,
      wordWrap: "off",
      scrollBeyondLastLine: false,
      renderLineHighlight: "none",
      occurrencesHighlight: "off",
      hover: editorHoverOptions(currentSettings().hoverPopup, "design"),
      fixedOverflowWidgets: true,
      padding: { top: 8, bottom: 8 },
      contextmenu: false,
    });

    this.annotations = new MarkupAnnotationsController(this.editor, this.model, this.index, deps);
    this.arrangeClipboard = new ArrangeClipboardController({
      model: this.model,
      index: this.index,
      canvasScroll: this.chrome.canvasScroll,
      deps,
      getShownPayload: () => this.shownPayload,
      getSelectedName: () => this.selectedName,
      selection: () => this.selection(),
      select: (name, extend, reveal) => this.select(name, extend, reveal),
      dressSelection: () => this.dressSelection(),
      kindOf: (name) => this.kindOf(name),
      parentOf: (name) => this.parentOf(name),
      isContainer: (name) => this.isContainer(name),
      elementFor: (name) => this.elementFor(name),
      openChildOf: (container) => this.openChildOf(container),
      openTab: (tab) => this.openTab(tab),
      setShownPage: (containerKey, pageName) => {
        this.shownPage.set(containerKey, pageName);
      },
      setShownTab: (containerKey, tabIndex) => {
        this.shownTab.set(containerKey, tabIndex);
      },
      writeBoxes: (moves) => this.writeBoxes(moves),
      lintNow: () => this.lintNow(),
      deleteSelection: () => this.deleteSelection(),
      deleteFromDocument: (name) => this.deleteFromDocument(name),
    });

    this.gestures = new CanvasGestureController({
      model: this.model,
      index: this.index,
      canvasScroll: this.chrome.canvasScroll,
      deps,
      getSelectedName: () => this.selectedName,
      getExtras: () => this.extras,
      selection: () => this.selection(),
      select: (name, extend, reveal) => this.select(name, extend, reveal),
      syncSelection: () => this.syncSelection(),
      dressSelection: () => this.dressSelection(),
      redraw: () => this.redraw(),
      kindOf: (name) => this.kindOf(name),
      elementOf: (name) => this.elementOf(name),
      elementFor: (name) => this.elementFor(name),
      drawnZoom: () => this.drawnZoom(),
      getZoom: () => this.zoom,
      setZoom: (what) => this.setZoom(what),
      toPoints: (pixels) => this.toPoints(pixels),
      toPixels: (points) => this.toPixels(points),
      openTab: (tab) => this.openTab(tab),
      writeBoxes: (moves) => this.writeBoxes(moves),
      updateBoundsReadout: (live) => this.updateBoundsReadout(live),
      lintNow: () => this.lintNow(),
      copySelection: () => this.copySelection(),
      cutSelection: () => this.cutSelection(),
      pasteClipboard: () => this.pasteClipboard(),
      duplicateSelection: () => this.duplicateSelection(),
      deleteSelection: () => this.deleteSelection(),
    });

    this.debugHost = {
      canvasScroll: this.chrome.canvasScroll,
      toolbox: this.chrome.toolbox,
      getSelectedName: () => this.selectedName,
      selection: () => this.selection(),
      select: (name, extend, reveal) => this.select(name, extend, reveal),
      elementFor: (name) => this.elementFor(name),
      headerLineOf: (name) => this.index.lineOf(name),
      toPoints: (pixels) => this.toPoints(pixels),
      toPixels: (points) => this.toPixels(points),
      resetLastGuides: () => this.gestures.resetLastGuides(),
      guideNote: () => this.gestures.guideNote(),
      clearLastDroppedToolName: () => this.gestures.clearLastDroppedToolName(),
      consumeLastDroppedToolName: () => this.gestures.consumeLastDroppedToolName(),
    };

    const markupKey = `xlideMarkup${++markupEditors}`;
    const applyCommand = `xlide.designer.apply.${markupKey}`;
    this.editor.createContextKey(markupKey, true);
    this.disposables.push(
      monaco.editor.registerCommand(applyCommand, () => {
        if (this.editor.hasTextFocus()) {
          this.applyNow();
        }
      }),
      monaco.editor.addKeybindingRule({
        keybinding: monaco.KeyMod.CtrlCmd | monaco.KeyCode.KeyS,
        command: applyCommand,
        when: `${markupKey} && !inReferenceSearchEditor && !isInEmbeddedEditor && editorTextFocus`,
      }),
    );

    this.editor.onMouseDown((event) => this.annotations.onMarkupClick(event));
    this.editor.onContextMenu((event) => this.annotations.onMarkupMenu(event));
    this.editor.onDidChangeCursorPosition((event) => {
      if (this.followingSelection) {
        this.lastCursorSyncLine = event.position.lineNumber;
        return;
      }
      const line = event.position.lineNumber;
      if (event.reason === monaco.editor.CursorChangeReason.Explicit) {
        const multiTagLine = (this.model.getLineContent(line).match(/</g)?.length ?? 0) > 1;
        if (line === this.lastCursorSyncLine && !multiTagLine) {
          if (event.source === "mouse") {
            this.syncSelection();
          }
          return;
        }
        this.lastCursorSyncLine = line;
        this.selectFromMarkup(
          line,
          multiTagLine ? event.position.column : undefined,
          event.source === "mouse",
        );
      } else if (event.reason === monaco.editor.CursorChangeReason.NotSet) {
        if (
          this.model.getVersionId() === this.lastContentEditVersion &&
          line === this.lastCursorSyncLine
        ) {
          return;
        }
        this.lastCursorSyncLine = line;
        this.selectFromMarkup(line);
      }
    });

    this.model.onDidChangeContent(() => {
      this.lastContentEditVersion = this.model.getVersionId();
      const nowDirty = this.computeIsDirty();
      if (nowDirty !== this.dirty) {
        this.dirty = nowDirty;
        deps.dirtyChanged(nowDirty);
      }

      clearTimeout(this.lintTimer);
      this.lintTimer = undefined;
      if (this.canonical !== null && !nowDirty) {
        monaco.editor.setModelMarkers(this.model, "xlide-form", []);
        this.previewDraft([], null);
        return;
      }

      this.lintTimer = setTimeout(() => this.requestLint(), TYPING_DEBOUNCE);
    });

    this.endSplitterDrag = installDesignerSplitter({
      splitter: this.chrome.splitter,
      markupHalf: this.chrome.markupHalf,
      getOrientation: () => this.orientation,
      setOrientation: (orientation) => this.setOrientation(orientation),
      layout: () => this.layout(),
    });

    this.unwatch = deps.watch((payload) => this.update(payload));
    this.unwatchApplied = deps.watchApplied((outcome) => this.onApplied(outcome));
    this.unwatchLint = deps.watchLint((findings, draft) => {
      const replyVersion = this.pendingLintVersions.shift();
      if (this.model.isDisposed()) {
        return;
      }
      if (this.canonical !== null && !this.dirty) {
        monaco.editor.setModelMarkers(this.model, "xlide-form", []);
        this.previewDraft(findings, draft);
        return;
      }
      if (replyVersion !== undefined && replyVersion !== this.model.getVersionId()) {
        return;
      }
      showLintMarkers(this.model, findings);
      this.previewDraft(findings, draft);
    });
    this.unwatchApplySave = deps.watchApplySave((run) => this.applyNow(run));

    this.unwatchVocabulary = deps.watchVocabulary((kinds) => {
      setMarkupVocabulary(kinds);
      if (this.selectedName && this.isDraftControl(this.selectedName)) {
        this.syncSelection();
      }
    });
    if (
      markupVocabulary().length === 0 ||
      !markupVocabulary().some((kind) => kind.kind.toLowerCase() === "form")
    ) {
      deps.requestVocabulary();
    }

    addZoomActions(this.editor);

    this.unwatchSettings = onSettingsApplied((next) => {
      this.showGrid();
      this.editor.updateOptions({
        fontFamily: editorFontFamilyCss(next),
        fontSize: editorFontPixels(next),
        hover: editorHoverOptions(next.hoverPopup, "design"),
      });
      this.applyZoom();
    });
    this.unwatchLanguage = onDidChangeUiLanguage(() => {
      this.chrome.retranslate();
      this.showGrid();
    });
    this.showGrid();

    this.refreshHandlers();
    this.setOrientation("stacked");
    this.refreshCollapseTitles();
  }

  private setCollapsed(which: "markup" | "canvas" | null): void {
    this.collapsed = which;
    this.root.classList.toggle("hide-markup", which === "markup");
    this.root.classList.toggle("hide-canvas", which === "canvas");
    if (which === null) {
      this.chrome.splitter.removeAttribute("aria-disabled");
      this.chrome.splitter.tabIndex = 0;
    } else {
      this.chrome.splitter.setAttribute("aria-disabled", "true");
      this.chrome.splitter.tabIndex = -1;
    }
    this.refreshCollapseTitles();
    this.layout();
  }

  private refreshCollapseTitles(): void {
    this.chrome.hideMarkupButton.title =
      this.collapsed === "markup"
        ? uiT("ui.vbide.designer.showDocument")
        : uiT("ui.vbide.designer.hideDocument");
    this.chrome.hideMarkupButton.setAttribute("aria-label", this.chrome.hideMarkupButton.title);
    this.chrome.hideCanvasButton.title =
      this.collapsed === "canvas"
        ? uiT("ui.vbide.designer.showForm")
        : uiT("ui.vbide.designer.hideForm");
    this.chrome.hideCanvasButton.setAttribute("aria-label", this.chrome.hideCanvasButton.title);
  }

  private drawnZoom(): number {
    return this.zoom / interfaceScale(currentSettings());
  }

  private toPoints(pixels: number): number {
    return pixels / (PT * this.drawnZoom());
  }

  private toPixels(points: number): number {
    return points * PT * this.drawnZoom();
  }

  applyNow(run = false): void {
    this.chrome.errorStrip.hidden = true;
    if (!this.dirty) {
      this.deps.saveOrRun(run);
      return;
    }

    this.pendingFinish = { run };
    this.deps.apply(this.model.getValue());
  }

  isDirty(): boolean {
    return this.dirty;
  }

  private computeIsDirty(): boolean {
    if (this.canonical === null) {
      return false;
    }
    if (this.model.getValueLength() !== this.canonical.length) {
      return true;
    }
    return this.model.getValue() !== this.canonical;
  }

  private requestLint(): void {
    if (this.model.isDisposed()) {
      return;
    }
    if (this.canonical !== null && !this.dirty) {
      monaco.editor.setModelMarkers(this.model, "xlide-form", []);
      this.previewDraft([], null);
      return;
    }
    this.pendingLintVersions.push(this.model.getVersionId());
    this.deps.lint(this.model.getValue());
  }

  private lintNow(): void {
    clearTimeout(this.lintTimer);
    this.lintTimer = undefined;
    this.requestLint();
  }

  saveNow(): Promise<FormMarkupApplied | null> {
    if (!this.dirty) {
      return Promise.resolve(null);
    }

    return new Promise((settle) => {
      this.pendingActOutcomes.push(settle);
      this.chrome.errorStrip.hidden = true;
      this.pendingFinish = { run: false };
      this.deps.apply(this.model.getValue());
    });
  }

  applyDocument(markup: string): Promise<FormMarkupApplied> {
    this.model.setValue(markup);
    return new Promise((settle) => {
      this.pendingActOutcomes.push(settle);
      this.chrome.errorStrip.hidden = true;
      this.pendingFinish = { run: false };
      this.deps.apply(this.model.getValue());
    });
  }

  markupText(): string {
    return this.model.getValue();
  }

  markupCaret(line: number): string {
    const lines = this.model.getLineCount();
    if (!Number.isFinite(line) || line < 1 || line > lines) {
      return `line ${line} is outside the document's ${lines}`;
    }

    this.lastCursorSyncLine = line;
    this.followingSelection = true;
    try {
      this.editor.focus();
      this.editor.setPosition({ lineNumber: line, column: 1 });
      this.editor.revealLineInCenterIfOutsideViewport(line);
    } finally {
      this.followingSelection = false;
    }
    this.applyMarkupSelection(line);
    this.editor.focus();
    return `caret on line ${line}, selecting ${this.selectedName === "" ? "the form" : this.selectedName}`;
  }

  lintMarkers(): { line: number; message: string; severity: string }[] {
    return readLintMarkers(this.model);
  }

  setDocument(markup: string): void {
    this.model.setValue(markup);
  }

  owns(target: string): boolean {
    return target.toLowerCase() === this.id.module.toLowerCase() || this.kindOf(target) !== "";
  }

  private isAppliedControl(name: string): boolean {
    return (
      name !== "" &&
      (this.lastPayload?.controls ?? []).some(
        (row) => row.name.toLowerCase() === name.toLowerCase(),
      )
    );
  }

  private isDraftControl(name: string): boolean {
    return name !== "" && !this.isAppliedControl(name) && this.kindOf(name) !== "";
  }

  writeProperty(target: string, property: string, value: string): boolean {
    if (property === "(Name)" && this.isDraftControl(target)) {
      const next = value.trim();
      if (next === target) {
        return true;
      }
      if (!isValidDraftControlName(next)) {
        this.deps.notify(uiT("ui.vbide.designer.invalidControlName", { name: next }));
        this.syncSelection();
        return true;
      }
      const lowerNext = next.toLowerCase();
      const taken = this.index.takenNames();
      if (
        lowerNext === this.id.module.toLowerCase() ||
        (lowerNext !== target.toLowerCase() && taken.has(lowerNext))
      ) {
        this.deps.notify(
          uiT("ui.vbide.designer.duplicateControlName", { name: next, form: this.id.module }),
        );
        this.syncSelection();
        return true;
      }
      if (renameControlInModel(this.model, this.index, target, next)) {
        if (this.selectedName?.toLowerCase() === target.toLowerCase()) {
          this.selectedName = next;
        }
        this.followingSelection = true;
        try {
          this.annotations.revealInMarkup(next, false);
        } finally {
          this.followingSelection = false;
        }
        this.lintNow();
        this.syncSelection();
      }
      return true;
    }

    const handled = writePropertyToModel({
      model: this.model,
      index: this.index,
      moduleName: this.id.module,
      canonical: this.canonical,
      kindOf: (n) => this.kindOf(n),
      spells: (t, p) => this.spells(t, p),
      target,
      property,
      value,
      onEdited: () => this.lintNow(),
    });
    if (handled && this.isDraftControl(target)) {
      this.syncSelection();
    }
    return handled;
  }

  spells(target: string, property: string): boolean {
    if (property === "(Name)" && this.isDraftControl(target)) {
      return true;
    }
    if (
      spellsProperty(this.id.module, this.owns(target), (n) => this.kindOf(n), target, property)
    ) {
      return true;
    }
    if (this.isDraftControl(target) && /^[A-Za-z_][\w.]*$/.test(property)) {
      const meta = readTagMeta(this.model, this.index, target);
      return (
        meta?.attributes.some((attr) => attr.name.toLowerCase() === property.toLowerCase()) === true
      );
    }
    return false;
  }

  completions(
    line: number,
    column: number,
  ): {
    label: string;
    detail: string | null;
    documentation: string | null;
    insert: string;
    replaces: { from: number; to: number };
  }[] {
    this.followingSelection = true;
    try {
      return completionsFromModel(this.editor, this.model, line, column);
    } finally {
      this.followingSelection = false;
    }
  }

  hover(line: number, column: number): string[] {
    this.followingSelection = true;
    try {
      return hoverFromModel(this.editor, this.model, line, column);
    } finally {
      this.followingSelection = false;
    }
  }

  headerHint(
    line: number,
    column: number,
  ): { label: string; active: number; parameter: string } | null {
    this.followingSelection = true;
    try {
      return headerHintFromModel(this.editor, this.model, line, column);
    } finally {
      this.followingSelection = false;
    }
  }

  private onApplied(outcome: FormMarkupApplied): void {
    const waiters = this.pendingActOutcomes.splice(0);
    for (const settle of waiters) {
      settle(outcome);
    }

    const finish = this.pendingFinish;
    this.pendingFinish = null;

    if (outcome.ok) {
      this.chrome.errorStrip.hidden = true;
      this.awaitingAdopt = true;
      if (this.dirty) {
        this.dirty = false;
        this.deps.dirtyChanged(false);
      }

      if (finish) {
        this.deps.saveOrRun(finish.run);
      }

      return;
    }

    this.chrome.errorStrip.textContent = outcome.refused
      ? localizeHostMessage(outcome.refused, uiT)
      : uiT("ui.vbide.designer.updateFailed");
    this.chrome.errorStrip.hidden = false;
  }

  shown(): void {
    if (this.selectedName !== null) {
      this.syncSelectionOnNextUpdate = true;
    }
    this.layout();
    this.request();
  }

  layout(): void {
    this.editor.layout();
  }

  update(payload: FormMarkupPayload): void {
    void this.annotations.paintHandlers();

    if (payload.markup === null) {
      this.chrome.notice.textContent = payload.reason
        ? localizeHostMessage(payload.reason, uiT)
        : uiT("ui.vbide.designer.loadFailed");
      this.chrome.notice.hidden = false;
      return;
    }

    this.chrome.notice.hidden = true;
    this.chrome.notice.textContent = "";

    const adopt = this.awaitingAdopt || !this.dirty;
    const first = this.canonical === null;
    const afterApply = this.awaitingAdopt;
    this.awaitingAdopt = false;
    this.canonical = payload.markup;
    this.lastCursorSyncLine = 0;

    if (
      adopt &&
      (this.model.getValueLength() !== payload.markup.length ||
        this.model.getValue() !== payload.markup)
    ) {
      const held = this.selectedName;
      this.followingSelection = true;
      const state = this.editor.saveViewState();
      if (first) {
        this.model.setValue(payload.markup);
      } else {
        this.model.pushEditOperations(
          [],
          [
            {
              range: this.model.getFullModelRange(),
              text: payload.markup,
            },
          ],
          () => null,
        );
      }

      if (state) {
        this.editor.restoreViewState(state);
      }

      if (held !== null && held !== "") {
        this.annotations.revealInMarkup(held);
      }

      this.followingSelection = false;
    }

    const nowDirty = this.computeIsDirty();
    if (nowDirty !== this.dirty) {
      this.dirty = nowDirty;
      this.deps.dirtyChanged(nowDirty);
    }
    if (!nowDirty) {
      clearTimeout(this.lintTimer);
      this.lintTimer = undefined;
      monaco.editor.setModelMarkers(this.model, "xlide-form", []);
    }

    const resyncSelection = afterApply || this.syncSelectionOnNextUpdate;
    this.syncSelectionOnNextUpdate = false;
    this.lastPayload = payload;
    this.setDraftShown(false);
    this.renderCanvas(payload);

    if (resyncSelection) {
      this.syncSelection();
    }
  }

  private previewDraft(findings: FormMarkupLintFinding[], draft: FormMarkupDraft | null): void {
    if (!this.dirty) {
      if (this.draftShown && this.lastPayload) {
        this.setDraftShown(false);
        this.renderCanvas(this.lastPayload);
        if (this.selectedName !== null) {
          if (this.selectedName !== "" && !this.owns(this.selectedName)) {
            this.select("", false, false);
          } else {
            this.syncSelection();
          }
        }
      }
      return;
    }

    if (draft === null || findings.some((finding) => finding.severity === "error")) {
      return;
    }

    this.setDraftShown(true);
    this.lastCursorSyncLine = 0;
    this.renderCanvas(dressDraftPayload(draft, this.lastPayload));

    if (this.selectedName !== null && this.selectedName !== "") {
      if (!this.owns(this.selectedName)) {
        this.select("", false, false);
      } else if (this.isDraftControl(this.selectedName)) {
        this.syncSelection();
      }
    }
  }

  private setDraftShown(shown: boolean): void {
    this.draftShown = shown;
    this.chrome.canvasScroll.classList.toggle("draft", shown);
  }

  canvasSnapshot(): CanvasSnapshot {
    const pos = this.editor.getPosition();
    return buildCanvasSnapshot({
      canvasScroll: this.chrome.canvasScroll,
      draft: this.draftShown,
      dirty: this.dirty,
      undoable: this.model.canUndo(),
      selected: this.selectedName,
      markupLine: pos?.lineNumber ?? 0,
      markupColumn: pos?.column ?? 0,
      markupBlock:
        this.selectedName === null ? null : blockOf(this.model, this.index, this.selectedName),
      group: this.selection(),
    });
  }

  select(name: string, extend = false, reveal = true): void {
    clearTimeout(this.selectionSyncTimer);
    this.selectionSyncTimer = undefined;

    if (extend) {
      this.extendSelection(name);
      return;
    }

    this.extras.clear();
    this.selectedName = name;

    if (name !== "" && this.openPagesFor(name)) {
      this.redraw();
    } else {
      this.dressSelection();
    }

    this.followingSelection = true;
    try {
      this.annotations.revealInMarkup(name, reveal);
    } finally {
      this.followingSelection = false;
    }

    this.syncSelection();
  }

  syncSelection(): void {
    if (this.selectedName === null) {
      return;
    }

    if (this.selectedName === "") {
      this.deps.selection(null);
      return;
    }

    if (this.isAppliedControl(this.selectedName)) {
      this.deps.selection(this.selectedName);
      return;
    }

    const meta = readTagMeta(this.model, this.index, this.selectedName);
    const row =
      (this.shownPayload?.controls ?? []).find(
        (one) => one.name.toLowerCase() === this.selectedName!.toLowerCase(),
      ) ?? null;
    const kind = row?.type || meta?.tagName || "";
    if (!kind) {
      this.deps.selection(null);
      return;
    }

    const properties = buildDraftControlProperties({
      name: this.selectedName,
      kind,
      attributes: meta?.attributes ?? [],
      row,
      vocabulary: markupVocabulary(),
      systemColours: getSystemColours(),
    });
    this.deps.showDraftProperties(this.selectedName, kind, properties);
  }

  private extendSelection(name: string): void {
    const anchor = this.selectedName;
    if (name === "" || anchor === null || anchor === "") {
      this.select(name);
      return;
    }

    const key = name.toLowerCase();
    const held = [...this.extras].find((one) => one.toLowerCase() === key);
    if (held !== undefined) {
      this.extras.delete(held);
    } else if (anchor.toLowerCase() === key) {
      const next = [...this.extras][0];
      if (next === undefined) {
        return;
      }

      this.extras.delete(next);
      this.selectedName = next;
    } else {
      if (this.parentOf(name).toLowerCase() !== this.parentOf(anchor).toLowerCase()) {
        this.select(name);
        return;
      }

      this.extras.add(name);
    }

    this.dressSelection();
    this.syncSelection();
  }

  private selection(): string[] {
    return this.selectedName === null ? [] : [this.selectedName, ...this.extras];
  }

  private parentOf(name: string): string {
    return (
      (this.shownPayload?.controls ?? []).find(
        (one) => one.name.toLowerCase() === name.toLowerCase(),
      )?.parent ?? ""
    );
  }

  requestEventStub(control: string | null): void {
    this.deps.eventStub(control);
  }

  private openTabOf(row: FormMarkupControl, pages: FormMarkupControl[], count: number): number {
    return resolveOpenTabIndex(row, pages, count, this.shownPage, this.shownTab);
  }

  private applyZoom(): void {
    applyCanvasZoom(this.chrome.canvasScroll, this.zoom, this.drawnZoom(), this.chrome.zoomButton);
  }

  setZoom(what: number | "fit"): string {
    const form = this.chrome.canvasScroll.querySelector<HTMLElement>(".dc-form");
    if (!form) {
      return "the canvas is not showing a form";
    }

    if (what === "fit") {
      this.zoom = computeFitZoom(this.chrome.canvasScroll, form);
    } else {
      this.zoom = Math.max(0.25, Math.min(4, what));
    }

    this.applyZoom();
    return `zoom ${Math.round(this.zoom * 100)}%`;
  }

  zoomPercent(): number {
    return Math.round(this.zoom * 100);
  }

  private redraw(): void {
    if (this.shownPayload) {
      this.renderCanvas(this.shownPayload);
    }
  }

  private openPagesFor(name: string): boolean {
    return openPagesForControl(this.shownPayload, this.shownPage, name);
  }

  private openTab(tab: HTMLElement): string {
    const strip = tab.closest<HTMLElement>(".dc-page-strip");
    const container = strip?.dataset.container;
    if (!container) {
      return "that tab belongs to nothing on the canvas";
    }

    const page = tab.dataset.page;
    if (page) {
      this.shownPage.set(container.toLowerCase(), page);
    } else {
      this.shownTab.set(container.toLowerCase(), Number(tab.dataset.tab ?? 0));
    }

    this.redraw();
    this.select(page ?? container);
    return `opened ${page ?? `tab ${Number(tab.dataset.tab ?? 0) + 1} of ${container}`}`;
  }

  undo(): void {
    if (!this.model.isDisposed()) {
      this.model.undo();
    }
  }

  redo(): void {
    if (!this.model.isDisposed()) {
      this.model.redo();
    }
  }

  showTabOrder(): string {
    return this.arrangeClipboard.showTabOrder();
  }

  private isContainer(name: string): boolean {
    const kind = this.kindOf(name);
    return kind === "Frame" || kind === "MultiPage";
  }

  zorder(names: string[], front: boolean): string {
    return this.arrangeClipboard.zorder(names, front);
  }

  format(how: string): Promise<string> {
    return this.arrangeClipboard.format(how);
  }

  arrange(how: string): string {
    return this.arrangeClipboard.arrange(how);
  }

  private openChildOf(container: string): string {
    return readOpenChildName(this.chrome.canvasScroll, container);
  }

  private kindOf(name: string): string {
    const fromPayload = (this.shownPayload?.controls ?? []).find(
      (row) => row.name.toLowerCase() === name.toLowerCase(),
    )?.type;
    if (fromPayload) {
      return fromPayload;
    }
    const loc = this.index.locationOf(name);
    return loc && loc.tagName.toLowerCase() !== "form" ? loc.tagName : "";
  }

  knows(name: string): boolean {
    return name === "" || this.kindOf(name) !== "";
  }

  private writeBoxes(moves: { name: string; box: Box; sized: boolean }[]): boolean {
    const painted = writeBoxesToModel({
      model: this.model,
      index: this.index,
      elementOf: (name) => this.elementOf(name),
      moves,
    });
    if (!painted) {
      return false;
    }

    let selectedPainted: { name: string; box: Box } | undefined;
    for (const { name, element, box } of painted) {
      paintBox(element, box);
      if (name === this.selectedName) {
        selectedPainted = { name, box };
      }
    }

    if (selectedPainted && this.extras.size === 0) {
      this.updateBoundsReadout(selectedPainted);
    }

    this.lintNow();
    return true;
  }

  copySelection(): string {
    return this.arrangeClipboard.copySelection();
  }

  cutSelection(): string {
    return this.arrangeClipboard.cutSelection();
  }

  duplicateSelection(): string {
    return this.arrangeClipboard.duplicateSelection();
  }

  pasteClipboard(): string {
    return this.arrangeClipboard.pasteClipboard();
  }

  private deleteSelection(): boolean {
    const names = this.selection().filter((one) => one !== "");
    if (names.length === 0) {
      return false;
    }

    return names.length === 1 ? this.deleteFromDocument(names[0] ?? "") : this.deleteGroup(names);
  }

  private deleteGroup(names: string[]): boolean {
    if (!deleteGroupFromModel(this.model, this.index, names)) {
      return false;
    }
    this.select("");
    this.lintNow();
    return true;
  }

  private deleteFromDocument(name: string): boolean {
    if (!deleteFromModel(this.model, this.index, name)) {
      return false;
    }
    this.select("");
    this.lintNow();
    return true;
  }

  private showGrid(): void {
    paintCanvasGrid(
      this.chrome.canvasScroll,
      this.chrome.snapToggle,
      this.chrome.alignToggle,
      this.formGround,
    );
  }

  private elementOf(name: string): HTMLElement | null {
    return name === ""
      ? this.chrome.canvasScroll.querySelector<HTMLElement>(".dc-form")
      : this.elementFor(name);
  }

  private elementFor(name: string): HTMLElement | null {
    return this.chrome.canvasScroll.querySelector<HTMLElement>(
      `.dc[data-control="${CSS.escape(name)}"]`,
    );
  }

  dragControl(name: string, dx: number, dy: number, alt = false): string {
    return dragControlAct(this.debugHost, name, dx, dy, alt);
  }

  resizeControl(name: string, edge: string, dx: number, dy: number, alt = false): string {
    return resizeControlAct(this.debugHost, name, edge, dx, dy, alt);
  }

  addFromToolbox(kind: string, left: number, top: number): string {
    return addFromToolboxAct(this.debugHost, kind, left, top);
  }

  deleteControl(name: string): string {
    return deleteControlAct(this.debugHost, name);
  }

  marqueeOver(left: number, top: number, right: number, bottom: number): string {
    return marqueeOverAct(this.debugHost, left, top, right, bottom);
  }

  openTabOn(container: string, which: string): string {
    return openTabOnAct(this.debugHost, container, which);
  }

  openTabMenu(container: string, which: string): string {
    return openTabMenuAct(this.debugHost, container, which);
  }

  private updateBoundsReadout(live?: { name: string; box: Box }): void {
    const name = live ? live.name : this.selectedName;
    if (name === null) {
      this.chrome.boundsReadout.textContent = "";
      return;
    }

    if (this.extras.size > 0) {
      this.chrome.boundsReadout.textContent = formatBoundsReadout(name, this.extras.size, null);
      return;
    }

    let box: Box | null = live ? live.box : null;
    if (!box) {
      const header = headerOf(this.model, this.index, name);
      const el = this.elementOf(name);
      if (header && el) {
        box = baseBox(header, el);
      }
    }

    this.chrome.boundsReadout.textContent = formatBoundsReadout(name, 0, box);
  }

  private dressSelection(): void {
    dressCanvasSelection({
      canvasScroll: this.chrome.canvasScroll,
      selectedName: this.selectedName,
      extras: this.extras,
      boundsReadout: this.chrome.boundsReadout,
      elementFor: (name) => this.elementFor(name),
      updateBoundsReadout: () => this.updateBoundsReadout(),
    });
  }

  refreshHandlers(): void {
    this.annotations.refreshHandlers();
  }

  private applyMarkupSelection(line: number, column?: number, explicit = false): void {
    clearTimeout(this.selectionSyncTimer);
    this.selectionSyncTimer = undefined;
    if (this.model.isDisposed()) {
      return;
    }
    const found = resolveControlAtMarkupCaret(
      this.model,
      (name) => this.kindOf(name),
      line,
      column,
    );
    if (this.selectedName !== found) {
      this.select(found, false, false);
    } else if (explicit) {
      this.syncSelection();
    }
  }

  private selectFromMarkup(line: number, column?: number, explicit = false): void {
    clearTimeout(this.selectionSyncTimer);
    this.selectionSyncTimer = setTimeout(() => {
      this.selectionSyncTimer = undefined;
      this.applyMarkupSelection(line, column, explicit);
    }, 80);
  }

  private renderCanvas(payload: FormMarkupPayload): void {
    this.gestures.abortForRender();
    this.shownPayload = payload;
    this.formGround = renderFormCanvas({
      canvasScroll: this.chrome.canvasScroll,
      moduleName: this.id.module,
      payload,
      openTabOf: (row, pages, count) => this.openTabOf(row, pages, count),
    });
    this.applyZoom();
    this.dressSelection();
    this.showGrid();
  }

  private setOrientation(orientation: "stacked" | "beside"): void {
    this.orientation = orientation;
    this.root.classList.toggle("stacked", orientation === "stacked");
    this.chrome.splitter.setAttribute(
      "aria-orientation",
      orientation === "stacked" ? "horizontal" : "vertical",
    );
    this.chrome.markupHalf.style.removeProperty("--designer-markup-size");
    this.layout();
  }

  dispose(): void {
    const waiters = this.pendingActOutcomes.splice(0);
    for (const settle of waiters) {
      settle({
        ok: false,
        added: [],
        removed: [],
        set: 0,
        refused: uiT("ui.vbide.designer.closedBeforeFinish"),
      });
    }
    this.pendingFinish = null;
    this.arrangeClipboard.dispose();
    this.annotations.dispose();
    this.gestures.cancelToolboxDrag();
    this.gestures.cancelDrag();
    this.endSplitterDrag();
    window.removeEventListener("blur", this.onWindowBlur);
    clearTimeout(this.lintTimer);
    clearTimeout(this.selectionSyncTimer);
    this.unwatch();
    this.unwatchApplied();
    this.unwatchLint();
    this.unwatchApplySave();
    this.unwatchVocabulary();
    this.unwatchSettings();
    this.unwatchLanguage();
    this.chrome.toolboxEdges.dispose();
    for (const one of this.disposables) {
      one.dispose();
    }
    this.disposables.length = 0;
    this.editor.dispose();
    monaco.editor.setModelMarkers(this.model, "xlide-form", []);
    this.model.dispose();
    this.root.remove();
  }
}
