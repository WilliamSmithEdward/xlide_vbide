import type * as monaco from "monaco-editor/editor/editor.api.js";
import { formatBadgeCount } from "../badges.js";
import type { CodeBar } from "../codebar.js";
import { closeContextMenu } from "../contextmenu.js";
import {
  docKeyOf,
  isDesignFace,
  isHistoryFace,
  isPowerQueryFace,
  type DocumentId,
} from "../documents.js";
import { installEdgeScroll, type EdgeScroll } from "../edgescroll.js";
import { getActiveUiLanguage, uiT } from "../i18n.js";
import "../i18nCatalog.js";
import type { PqCodeBar } from "../powerquery/pqbar.js";
import { labelOf, type EditorGroupHost, type Tab } from "./types.js";
import { sf, sfSlot } from "../sf.js";

let nextGroupNumber = 1;

export class EditorGroup {
  readonly root: HTMLElement;
  readonly strip: HTMLElement;
  private readonly tabbar: HTMLElement;
  private readonly scroller: EdgeScroll;
  readonly body: HTMLElement;
  readonly editor: monaco.editor.IStandaloneCodeEditor;
  /** The Object and Procedure lists over the editor (#101). */
  readonly codeBar: CodeBar | null;
  /** The Power Query header bar over the editor when showing a `face: "pq"` tab. */
  readonly pqBar: PqCodeBar | null;

  tabs: Tab[] = [];
  /** A restored, unused split remains available for the next document opened in it. */
  reserved = false;
  active: DocumentId | null = null;

  /**
   * The documents this group has shown, most recent first - what it falls back to when it loses
   * its active tab. Position in the strip is where a tab was dropped and says nothing about what
   * anyone was reading.
   */
  private shownHere: string[] = [];

  /** A document this group means to show as soon as the page has its text. */
  pending: DocumentId | null = null;

  /** Each document's scroll and caret in THIS group, restored when its tab returns. */
  private readonly viewStates = new Map<string, monaco.editor.ICodeEditorViewState | null>();

  /** What the strip last rendered, so an echo that changes nothing rebuilds nothing. */
  private lastTabsKey: string | null = null;

  /** Closes this group while it stands empty; hidden otherwise. */
  readonly closer: HTMLButtonElement;

  /** The designer body currently over this group's editor, if any. */
  private designerMount: HTMLElement | null = null;

  constructor(private readonly workspace: EditorGroupHost) {
    this.root = document.createElement("div");
    this.root.className = "editor-group";
    this.root.dataset.sf = sf("xl-editor-group");
    this.root.dataset.group = String(nextGroupNumber++);

    this.strip = document.createElement("div");
    this.strip.className = "group-tabs";
    this.strip.dataset.sf = sfSlot("xl-tabbar", "@tabs");
    this.strip.setAttribute("role", "tablist");
    this.strip.setAttribute("aria-label", uiT("ui.vbide.tabs.openModulesAria"));

    // The strip is wrapped so its edges have somewhere to sit that does not scroll with it.
    // The strip itself keeps its class and its element identity, because the tab drag handlers
    // and every selector that names it are attached to exactly this node.
    this.tabbar = document.createElement("div");
    this.tabbar.className = "group-tabbar";
    this.tabbar.dataset.sf = sf("xl-tabbar");

    // The way out of a split a past session saved. It comes back empty by design, to take the
    // next document opened in it, and until this there was no way to say "not this time": it
    // stood until a tab had been dragged in and out again.
    this.closer = document.createElement("button");
    this.closer.type = "button";
    this.closer.className = "group-close";
    this.closer.dataset.sf = sfSlot("xl-tabbar", "@close");
    const closeEmptyLabel = uiT("ui.vbide.tabs.closeEmptyGroup");
    this.closer.title = closeEmptyLabel;
    this.closer.setAttribute("aria-label", closeEmptyLabel);
    this.closer.hidden = true;
    const cross = document.createElement("span");
    cross.className = "codicon codicon-close";
    cross.setAttribute("aria-hidden", "true");
    this.closer.append(cross);
    this.closer.addEventListener("click", () => this.workspace.closeEmptyGroup(this));
    this.tabbar.append(this.strip, this.closer);

    this.body = document.createElement("div");
    this.body.className = "group-body";

    this.root.append(this.tabbar, this.body);
    this.scroller = installEdgeScroll(this.strip, "tab-edge");
    this.editor = workspace.handlers.createEditor(this.body);
    this.codeBar = workspace.handlers.codeBar?.(this.editor) ?? null;
    if (this.codeBar) {
      this.root.insertBefore(this.codeBar.root, this.body);
    }

    this.pqBar = workspace.handlers.pqBar?.(this.editor) ?? null;
    if (this.pqBar) {
      this.root.insertBefore(this.pqBar.root, this.body);
      this.root.appendChild(this.pqBar.previewDrawer);
    }

    // Focus anywhere inside the group makes it the active group; the editor's own focus is
    // the usual way in, the strip the other.
    this.editor.onDidFocusEditorWidget(() => this.workspace.groupFocused(this));
    this.root.addEventListener("focusin", () => this.workspace.groupFocused(this));
    this.root.addEventListener("pointerdown", () => this.workspace.groupFocused(this), true);

    this.workspace.installStrip(this);
  }

  key(tab: DocumentId): string {
    return docKeyOf(tab.module, tab.project, tab.face);
  }

  holds(id: DocumentId): boolean {
    const key = this.key(id);
    return this.tabs.some((tab) => this.key(tab.id) === key);
  }

  /** Shows a document this group holds: model on the editor, view states swapped. A designer
   * tab shows its own body over the editor instead - the editor keeps its model and its state,
   * it is simply not the thing on screen while a form is. */
  show(id: DocumentId): void {
    // A group shows what it HOLDS. Asked for anything else it would draw a module with no tab in
    // its own strip and report it as active - which a group waiting on a document whose tab closed
    // meanwhile did (2026-08-07).
    if (!this.holds(id)) {
      return;
    }

    if (isDesignFace(id) || isHistoryFace(id)) {
      const body = isDesignFace(id)
        ? this.workspace.handlers.designerBody(id)
        : this.workspace.handlers.historyBody(id);
      if (!body) {
        return;
      }

      if (
        this.active &&
        (!this.active.face || isPowerQueryFace(this.active)) &&
        this.editor.getModel()
      ) {
        this.viewStates.set(this.key(this.active), this.editor.saveViewState());
      }

      if (this.editor.getModel()) {
        this.editor.setModel(null);
      }

      this.mountDesigner(body);
      this.setActive(id);
      return;
    }

    const model = isPowerQueryFace(id)
      ? (this.workspace.documents.get(id.module, id.project, id.face) ??
        this.workspace.handlers.ensurePowerQueryModel?.(id) ??
        null)
      : this.workspace.documents.get(id.module, id.project);
    if (!model) {
      return;
    }

    this.unmountDesigner();

    const outgoing = this.editor.getModel();
    if (outgoing === model) {
      this.setActive(id);
      return;
    }

    if (outgoing) {
      const previous = this.active;
      if (previous && (!previous.face || isPowerQueryFace(previous))) {
        this.viewStates.set(this.key(previous), this.editor.saveViewState());
      }
    }

    this.editor.setModel(model);
    const held = this.viewStates.get(this.key(id));
    if (held) {
      this.editor.restoreViewState(held);
    }

    this.setActive(id);
  }

  /** Puts a designer body over the editor. The body belongs to the DOCUMENT, not the group:
   * it is reparented here and taken along when the tab moves, view state and all. */
  private mountDesigner(body: HTMLElement): void {
    if (this.designerMount === body) {
      return;
    }

    this.unmountDesigner();
    const editorNode = this.editor.getDomNode();
    if (editorNode) {
      editorNode.hidden = true;
    }
    this.designerMount = body;
    this.body.appendChild(body);
    this.workspace.handlers.designerShown(body);
  }

  private unmountDesigner(): void {
    if (!this.designerMount) {
      return;
    }

    this.designerMount.remove();
    this.designerMount = null;
    const editorNode = this.editor.getDomNode();
    if (editorNode) {
      editorNode.hidden = false;
      this.editor.layout();
    }
  }

  private setActive(id: DocumentId): void {
    /*
     * A CONTEXT MENU IS ABOUT THE THING THAT WAS CLICKED, so it goes when that thing stops being
     * what is on screen.
     *
     * Closed here because this is the one place every path through show() arrives at - the design
     * face, the code face, and the re-activation of a model already loaded.
     *
     * ONLY WHEN WHAT IS ON SCREEN ACTUALLY CHANGES, though. A save republishes the project and
     * the page re-activates the tab that is already active, which is not a change of subject.
     */
    if (this.active === null || this.key(this.active) !== this.key(id)) {
      closeContextMenu();
    }

    this.active = id;
    this.pending = null;
    this.codeBar?.show(id);
    this.pqBar?.show(id);

    const key = this.key(id);
    this.shownHere = [key, ...this.shownHere.filter((held) => held !== key)];

    this.renderTabs();
  }

  /**
   * The surviving tab this group showed most recently, whether or not the page holds its text.
   *
   * promote() answers the narrower question, "what can I show right now", and returns nothing
   * when the page has no text for any survivor. This one answers "what SHOULD be shown", which is
   * what a caller needs when it is willing to go and fetch it.
   */
  mostRecentlyShown(): DocumentId | undefined {
    for (const key of this.shownHere) {
      const found = this.tabs.find((tab) => this.key(tab.id) === key);
      if (found) {
        return found.id;
      }
    }

    return undefined;
  }

  /** The MRU stack itself, for the xlide api: what a close will fall back through, in order. */
  shownOrder(): string[] {
    return [...this.shownHere];
  }

  /**
   * Forgets every tab and everything remembered ABOUT those tabs.
   */
  forget(): void {
    this.tabs = [];
    this.active = null;
    this.codeBar?.show(null);
    this.pqBar?.show(null);
    this.pending = null;
    this.shownHere = [];
    this.viewStates.clear();
    this.unmountDesigner();
    this.editor.setModel(null);
  }

  /**
   * Shows something after the active tab left, and says whether it managed to.
   */
  promote(): boolean {
    const survivors = this.tabs.map((tab) => tab.id);
    const remembered = this.shownHere
      .map((key) => survivors.find((id) => this.key(id) === key))
      .filter((id): id is DocumentId => id !== undefined);

    for (const id of [...remembered, ...survivors]) {
      // A designer or history tab can always show: its body is built on demand rather than
      // waiting on text the host has not published.
      if (
        isDesignFace(id) ||
        isHistoryFace(id) ||
        isPowerQueryFace(id) ||
        this.workspace.documents.get(id.module, id.project)
      ) {
        this.show(id);
        if (this.active !== null) {
          return true;
        }
      }
    }

    return false;
  }

  /** Whether this group is one the developer may close by hand: empty, held open, not alone. */
  closable(): boolean {
    return this.reserved && this.tabs.length === 0 && this.workspace.groupCount() > 1;
  }

  /** Shows the close control exactly when it would do something. */
  showCloser(): void {
    this.closer.hidden = !this.closable();
  }

  /** Draws the strip from the tabs whether or not its key says anything changed. */
  redrawTabs(): void {
    this.lastTabsKey = null;
    this.renderTabs();
  }

  /** Where a document's caret and scroll stand in this group: live when it is showing. */
  viewStateOf(id: DocumentId): monaco.editor.ICodeEditorViewState | null {
    const key = this.key(id);
    if (id.face && !isPowerQueryFace(id)) {
      return null;
    }

    const showing =
      this.active !== null &&
      this.key(this.active) === key &&
      this.editor.getModel() === this.workspace.documents.get(id.module, id.project, id.face);
    return showing ? this.editor.saveViewState() : (this.viewStates.get(key) ?? null);
  }

  /** Takes a document's caret and scroll from the group it came from, for the next show. */
  adoptViewState(id: DocumentId, state: monaco.editor.ICodeEditorViewState | null): void {
    if (state) {
      this.viewStates.set(this.key(id), state);
    }
  }

  /** Drops a document from this group; true when it was the active one. */
  remove(id: DocumentId): boolean {
    const key = this.key(id);
    const wasActive = this.active !== null && this.key(this.active) === key;

    this.tabs = this.tabs.filter((tab) => this.key(tab.id) !== key);
    this.viewStates.delete(key);
    this.shownHere = this.shownHere.filter((held) => held !== key);

    if (this.pending && this.key(this.pending) === key) {
      this.pending = null;
    }

    if (wasActive) {
      this.active = null;
      this.codeBar?.show(null);
      this.pqBar?.show(null);
      if (isDesignFace(id) || isHistoryFace(id)) {
        this.unmountDesigner();
      } else if (this.editor.getModel()) {
        this.editor.setModel(null);
      }
    } else if (!id.face || isPowerQueryFace(id)) {
      const removedModel = this.workspace.documents.get(id.module, id.project, id.face);
      if (removedModel && this.editor.getModel() === removedModel) {
        this.editor.setModel(null);
      }
    }

    this.renderTabs();
    return wasActive;
  }

  /**
   * Rebuilds the strip when anything it draws has changed. The render key covers it all.
   */
  renderTabs(): void {
    this.showCloser();
    const counts = this.workspace.openNameCounts;
    const pqCounts = this.workspace.openPqNameCounts;
    const isColliding = (id: DocumentId): boolean =>
      isPowerQueryFace(id)
        ? (pqCounts.get(id.module.toLowerCase()) ?? 0) > 1
        : (counts.get(id.module.toLowerCase()) ?? 0) > 1;
    const renderKey =
      getActiveUiLanguage() +
      " " +
      this.tabs
        .map((tab) => {
          const badge = this.workspace.problemBadgeFor(tab.id);
          return (
            this.key(tab.id) +
            "\0" +
            tab.id.module +
            "\0" +
            (tab.id.project ?? "") +
            " " +
            badge.count +
            ":" +
            badge.badgeType +
            (tab.dirty ? " d" : "") +
            (isColliding(tab.id) ? " +" : "")
          );
        })
        .join(" ") +
      " " +
      (this.active
        ? `${this.key(this.active)}\0${this.active.module}\0${this.active.project ?? ""}`
        : "");

    if (renderKey === this.lastTabsKey) {
      return;
    }

    this.lastTabsKey = renderKey;

    const fragment = document.createDocumentFragment();

    for (const { id, dirty } of this.tabs) {
      const isActive = this.active !== null && this.key(this.active) === this.key(id);
      const collides = isColliding(id);
      const { count, badgeType } = this.workspace.problemBadgeFor(id);

      const tab = document.createElement("button");
      tab.type = "button";
      tab.className =
        "tab" +
        (isActive ? " active" : "") +
        (dirty ? " dirty" : "") +
        (isDesignFace(id) ? " design" : "") +
        (isHistoryFace(id) ? " history" : "") +
        (isPowerQueryFace(id) ? " pq" : "");
      tab.dataset.module = id.module;
      tab.dataset.project = id.project ?? "";
      if (id.face) {
        tab.dataset.face = id.face;
      }
      const shown = labelOf(id);
      const visibleLabel = collides && id.project ? `${shown} (${id.project})` : shown;
      tab.textContent = visibleLabel;

      tab.title = id.project ? `${shown} (${id.project})` : shown;
      tab.setAttribute("role", "tab");
      tab.setAttribute("aria-selected", String(isActive));
      tab.draggable = false;

      let problemTitle: string | null = null;
      if (count > 0) {
        const badge = document.createElement("span");
        badge.className = "tab-badge";
        badge.dataset.badgeType = badgeType;
        badge.dataset.count = String(count);
        badge.textContent = formatBadgeCount(count);
        problemTitle =
          count === 1
            ? uiT("ui.vbide.tabs.problemOne", { module: id.module })
            : uiT("ui.vbide.tabs.problemMany", { count, module: id.module });
        badge.title = problemTitle;
        badge.setAttribute("aria-hidden", "true");
        tab.appendChild(badge);
      }

      const dirtyLabel = isPowerQueryFace(id)
        ? uiT("ui.vbide.tabs.dirtyPq")
        : isDesignFace(id)
          ? uiT("ui.vbide.tabs.dirtyDesigner")
          : uiT("ui.vbide.tabs.dirtyVba");

      const unsaved = document.createElement("span");
      unsaved.className = "tab-dirty codicon codicon-circle-filled";
      unsaved.hidden = !dirty;
      // Keep the icon-font glyph out of the AXTree/UIA accessible name so PUA U+EA71 never leaks;
      // localized dirty status is exposed cleanly on the tab's aria-label instead (#670).
      unsaved.setAttribute("aria-hidden", "true");
      unsaved.title = dirtyLabel;
      tab.appendChild(unsaved);

      if (dirty || problemTitle !== null) {
        const ariaParts = [visibleLabel];
        if (problemTitle !== null) {
          ariaParts.push(problemTitle);
        }
        if (dirty) {
          ariaParts.push(dirtyLabel);
        }
        tab.setAttribute("aria-label", ariaParts.join(", "));
      }

      const close = document.createElement("span");
      close.className = "tab-close codicon codicon-close";
      close.title = isActive
        ? uiT("ui.vbide.tabs.closeShortcut")
        : uiT("ui.vbide.tabs.closeNamed", { name: id.module });
      close.setAttribute("aria-hidden", "true");
      tab.appendChild(close);

      fragment.appendChild(tab);
    }

    this.strip.replaceChildren(fragment);
    const activeTab = this.strip.querySelector<HTMLElement>(".tab.active");
    if (activeTab) {
      activeTab.scrollIntoView({ block: "nearest", inline: "nearest" });
    }
    this.scroller.update();
  }

  adoptViewStatesFrom(other: EditorGroup): void {
    if (other === this) {
      return;
    }
    if (
      other.active &&
      (!other.active.face || isPowerQueryFace(other.active)) &&
      other.editor.getModel()
    ) {
      other.viewStates.set(other.key(other.active), other.editor.saveViewState());
    }
    for (const [key, state] of other.viewStates) {
      if (!this.viewStates.has(key) && state) {
        this.viewStates.set(key, state);
      }
    }
  }

  renameProject(oldProject: string, newProject: string): void {
    const oldLow = oldProject.trim().toLowerCase();
    const nextTrimmed = newProject.trim();
    if (!oldLow || !nextTrimmed || oldLow === nextTrimmed.toLowerCase()) {
      return;
    }
    const prefix = `${oldLow}\0`;
    const nextPrefix = `${nextTrimmed.toLowerCase()}\0`;
    let touched = false;
    let activeRenamed = false;
    for (const tab of this.tabs) {
      if ((tab.id.project ?? "").toLowerCase() === oldLow) {
        tab.id = { ...tab.id, project: nextTrimmed };
        touched = true;
      }
    }
    if (this.active && (this.active.project ?? "").toLowerCase() === oldLow) {
      this.active = { ...this.active, project: nextTrimmed };
      touched = true;
      activeRenamed = true;
    }
    if (this.pending && (this.pending.project ?? "").toLowerCase() === oldLow) {
      this.pending = { ...this.pending, project: nextTrimmed };
      touched = true;
    }
    this.shownHere = this.shownHere.map((k) =>
      k.startsWith(prefix) ? `${nextPrefix}${k.slice(prefix.length)}` : k,
    );
    for (const [k, state] of [...this.viewStates]) {
      if (k.startsWith(prefix)) {
        this.viewStates.delete(k);
        this.viewStates.set(`${nextPrefix}${k.slice(prefix.length)}`, state);
      }
    }
    if (touched) {
      this.lastTabsKey = null;
      this.renderTabs();
    }
    if (activeRenamed && this.active) {
      this.codeBar?.show(this.active);
      this.pqBar?.show(this.active);
    }
  }

  dispose(): void {
    this.codeBar?.dispose();
    this.pqBar?.dispose();
    this.scroller.dispose();
    this.unmountDesigner();
    this.editor.setModel(null);
    this.editor.dispose();
    this.root.remove();
  }
}
