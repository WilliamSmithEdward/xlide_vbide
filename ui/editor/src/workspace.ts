/*
 * The editor area: one or more groups, each a tab strip over a Monaco editor, arranged in a
 * split tree - the ergonomics of the studio's editor grid, built in this codebase's own idiom
 * (decision 13).
 *
 * Ownership is split three ways. The HOST owns which documents are open and which is active:
 * its pane list arrives through setOpen, and every activation is asked for, never assumed.
 * The DEVELOPER owns geography: which group a tab sits in, the order within the strip, and
 * where the splitters rest, all of which survive every host echo. The WORKSPACE owns the
 * mapping between the two: new documents join the active group, closed ones leave wherever
 * they sit, a group whose last tab leaves dissolves, and the host-active document is always
 * the active tab of some group.
 *
 * A document lives in exactly ONE group. Splitting moves the tab rather than duplicating it,
 * because the host's open list is a set - one pane per module - and a model shown twice would
 * need two view states for one identity. (The native editor's own Window > Split is a
 * different feature, and it went with the Window menu.)
 *
 * The pointer-handling here inherits the tab strip's scar tissue wholesale: press identities
 * are captured as data because a host echo can rebuild the pressed element mid-gesture;
 * drags suppress the click they would otherwise become; pointercancel is handled everywhere,
 * because the host steals focus mid-press on all sorts of occasions.
 */

import * as monaco from "monaco-editor/editor/editor.api.js";
import { closeContextMenu } from "./contextmenu.js";
import { installEdgeScroll, type EdgeScroll } from "./edgescroll.js";
import { showContextMenu } from "./contextmenu.js";
import { getActiveUiLanguage, uiT } from "./i18n.js";
import "./i18nCatalog.js";
import {
  docKeyOf,
  historyShortOf,
  isDesignFace,
  isHistoryFace,
  isPowerQueryFace,
  knownFace,
  type DocumentId,
  type DocumentStore,
} from "./documents.js";
import type { PqCodeBar } from "./powerquery/pqbar.js";
import {
  groupHolding,
  prune,
  resizeAt,
  splitBeside,
  type TreeGroup,
  type TreeNode,
  type TreeSplit,
} from "./docktree.js";
import {
  ALL_ZONES,
  DragCompass,
  EDGE_ZONES,
  STRIP_DRAG_REACH,
  zoneRect,
  type DropZone,
} from "./dragcompass.js";
import { installSplitterDrag } from "./livedrag.js";
import { readUiPreference, watchUiPreference, writeUiPreference } from "./preferences.js";
import type { CodeBar } from "./codebar.js";

interface WorkspaceHandlers {
  /** Creates and wires a Monaco editor for a new group. The workspace owns its layout only. */
  createEditor(container: HTMLElement): monaco.editor.IStandaloneCodeEditor;
  /**
   * The developer picked a tab or focused a group; the host is asked to activate. `fallback` is
   * the other kind: the page's own choice in answer to the tab list it is adopting, which the
   * host may find out of date by the time it arrives and leave alone.
   */
  activate(id: DocumentId, fallback?: boolean): void;
  /** The developer closed a tab, however they did it; action carries a confirm answer. */
  close(id: DocumentId, action?: string): void;
  /** The active (document, editor) pair changed on this side; the frame follows. */
  activeChanged(id: DocumentId | null, editor: monaco.editor.IStandaloneCodeEditor): void;
  /** Group geometry changed, so anything measuring the page re-measures. */
  layoutChanged(): void;
  /** The body a design-face tab shows - one per document, built on demand, reparented as the
   * tab moves. Null refuses the show (an id that is not a form's designer). */
  designerBody(id: DocumentId): HTMLElement | null;
  /** A designer or history body just went on screen (mounted or re-mounted); it lays itself out. */
  designerShown(body: HTMLElement): void;
  /** The non-code face keys still open after a host list landed - designer and history tabs
   * alike. Views not named are dead - this is the ONE membership signal that cannot mistake a
   * between-groups move for a close, because moves never pass through the host's list. */
  designerRetain(openKeys: Set<string>): void;
  /** Runs an editor command (undo/redo) on a mounted designer tab; returns true when handled. */
  designerCommand?(id: DocumentId, command: "undo" | "redo"): boolean;
  /** The body a history-face tab shows: a module's text at a commit, read-only, built on
   * demand and reparented as the tab moves. Null refuses the show. */
  historyBody(id: DocumentId): HTMLElement | null;
  /** The code window's Object and Procedure lists for a group's editor (#101); null for none. */
  codeBar?(editor: monaco.editor.IStandaloneCodeEditor): CodeBar | null;
  /** The Power Query header bar shown above a `face: "pq"` tab; null for none. */
  pqBar?(editor: monaco.editor.IStandaloneCodeEditor): PqCodeBar | null;
  /** Ensures a Monaco model exists for a Power Query tab when first displayed. */
  ensurePowerQueryModel?(id: DocumentId): monaco.editor.ITextModel | null;
  /** Problem count badge for a Power Query tab. */
  powerQueryProblemCount?(id: DocumentId): number;
  /** Initial / current page-owned dirty state for non-code faces (e.g. Power Query drafts). */
  isFaceDirty?(id: DocumentId): boolean;
  /** Returns false to skip a closed tab whose underlying query or module no longer exists. */
  canReopenTab?(id: DocumentId): boolean;
  /** Hides red diagnostic problem count badges on editor tabs via the badge context menu (#470). */
  hideTabProblemBadges?(): void;
}

/** What the strip and the api call a tab: the face said the same way in both places. */
function labelOf(id: DocumentId): string {
  if (isDesignFace(id)) {
    return `${id.module} [Design]`;
  }

  if (isHistoryFace(id)) {
    return `${id.module} @ ${historyShortOf(id.face)}`;
  }

  if (isPowerQueryFace(id)) {
    return `${id.module} [PQ]`;
  }

  return id.module;
}

/** How far one arrow key moves a splitter. */
const KEYBOARD_STEP = 24;

/** No group may be squeezed below this many pixels on its split axis. */
const MIN_GROUP_SIZE = 120;

/**
 * The editor area's split tree IS docktree's tree, with an EditorGroup as the payload - the
 * tested algebra, not a third transcription of it. A leaf is a TreeGroup holding exactly one
 * EditorGroup (the group manages its own tabs internally), which is what lets prune and
 * splitBeside apply unchanged: this file re-implemented both, and its absorb had already
 * diverged by not renormalising sizes (the audit's B29). The DOM element each split renders
 * into is NOT on the node - it is created fresh by every buildDom pass and handed to the
 * splitters directly, which is what the old element field actually was.
 */
type LayoutNode = TreeNode<EditorGroup>;
type StoredGroupGeometry =
  | { kind: "group" }
  | {
      kind: "split";
      direction: "row" | "column";
      children: StoredGroupGeometry[];
      sizes: number[];
    };

/** The leaf shape: one editor group riding docktree's group node. */
function leafOf(group: EditorGroup): TreeGroup<EditorGroup> {
  return { kind: "group", tabs: [group], active: group };
}

/** One tab as a group holds it. */
interface Tab {
  id: DocumentId;
  dirty: boolean;
}

/** One tab as the xlide api reports it: what it holds, and what the strip draws for it. */
interface TabSnapshot {
  module: string;
  project: string | null;
  /** "design" for a form's designer tab; absent for a code pane. */
  face?: string;
  /** The label as rendered, project and all when the name collides. */
  label: string;
  active: boolean;
  dirty: boolean;
  problems: number;
}

interface GroupSnapshot {
  number: number;
  active: boolean;
  pending: DocumentId | null;
  /** Document keys, most recently shown first: what a close falls back through. */
  recent: string[];
  tabs: TabSnapshot[];
}

export interface WorkspaceSnapshot {
  groups: GroupSnapshot[];
  active: DocumentId | null;
  empty: boolean;
}

let nextGroupNumber = 1;

class EditorGroup {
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

  constructor(private readonly workspace: Workspace) {
    this.root = document.createElement("div");
    this.root.className = "editor-group";
    this.root.dataset.sf = "xl-editor-group";
    this.root.dataset.group = String(nextGroupNumber++);

    this.strip = document.createElement("div");
    this.strip.className = "group-tabs";
    this.strip.dataset.sf = "@tabs";
    this.strip.setAttribute("role", "tablist");
    this.strip.setAttribute("aria-label", uiT("ui.vbide.tabs.openModulesAria"));

    // The strip is wrapped so its edges have somewhere to sit that does not scroll with it.
    // The strip itself keeps its class and its element identity, because the tab drag handlers
    // and every selector that names it are attached to exactly this node.
    this.tabbar = document.createElement("div");
    this.tabbar.className = "group-tabbar";
    this.tabbar.dataset.sf = "xl-tabbar";

    // The way out of a split a past session saved. It comes back empty by design, to take the
    // next document opened in it, and until this there was no way to say "not this time": it
    // stood until a tab had been dragged in and out again.
    this.closer = document.createElement("button");
    this.closer.type = "button";
    this.closer.className = "group-close";
    this.closer.dataset.sf = "@close";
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

  /** The designer body currently over this group's editor, if any. */
  private designerMount: HTMLElement | null = null;

  /** Puts a designer body over the editor. The body belongs to the DOCUMENT, not the group:
   * it is reparented here and taken along when the tab moves, view state and all. */
  private mountDesigner(body: HTMLElement): void {
    if (this.designerMount === body) {
      return;
    }

    this.unmountDesigner();
    const editorNode = this.editor.getDomNode();
    if (editorNode) {
      editorNode.style.display = "none";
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
      editorNode.style.display = "";
      this.editor.layout();
    }
  }

  private setActive(id: DocumentId): void {
    /*
     * A CONTEXT MENU IS ABOUT THE THING THAT WAS CLICKED, so it goes when that thing stops being
     * what is on screen.
     *
     * The designer's canvas menu was photographed standing over `Runner`, a standard code module:
     * Bring to Front, Send to Back, Center in Container, Size to Grid, Tab Order, none of which
     * mean anything there. It cannot be OPENED over one - the menu hangs off a contextmenu
     * listener on the canvas - it survived the tab switching beneath it, and in the photograph it
     * had survived the form being DELETED as well.
     *
     * Not merely wrong to look at: every item on it acts on the designer's remembered selection,
     * so Delete on that menu deletes a control from a form the developer is no longer looking at.
     *
     * Closed here because this is the one place every path through show() arrives at - the design
     * face, the code face, and the re-activation of a model already loaded.
     *
     * ONLY WHEN WHAT IS ON SCREEN ACTUALLY CHANGES, though. A save republishes the project and
     * the page re-activates the tab that is already active, which is not a change of subject:
     * the menu still means what it meant a moment ago. Closing on that no-op took the designer's
     * tab menu out from under a developer who had just saved, and in the gate it took it out
     * BETWEEN the menu opening and an item being chosen on it - the menu read "New Tab | Delete
     * Tab" and the click that followed landed on nothing at all (2026-09-13). The key carries
     * the face, so a form's design tab and its code tab are still two different subjects.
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
   * Shows something after the active tab left, and says whether it managed to.
   *
   * The most recently shown survivor, not the departed tab's neighbour in the strip: what a group
   * should fall back to is what was last being read in it (the developer, 2026-08-07).
   *
   * A tab that has never been shown HERE may have no model at all - the host publishes a module's
   * text when it is activated, not when its pane opens, so a workspace opened onto eight modules
   * holds text for the one that was looked at. A group whose every survivor is untouched cannot
   * show anything by itself, and returns false rather than leaving a blank pane unexplained.
   */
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
   *
   * The per-tab state has to go with the tabs. Emptying `tabs` alone left the MRU stack and the
   * saved view states holding documents that were no longer open: the stack then decided which
   * tab a close falls back to, using entries from before the workspace was emptied, which is the
   * blank-view defect of 2026-08-07 arriving through a second door. The view states are a leak
   * besides - one monaco view state per document ever shown, for the life of the page.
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

    // A group awaiting text for the tab that just left would wait forever: show() refuses a
    // document the group no longer holds, so nothing would ever clear `pending`, and the
    // fallback below skips any group that has one. Latent rather than seen - the host re-opens
    // every live document at ready, so the page rarely lacks a survivor's text - but a stuck
    // `pending` disables the fallback permanently, which is too sharp an edge to leave.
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
   *
   * Including whether each name COLLIDES, which is not a fact about this group. A twin tab
   * opening in another group changes what this group's label should say while changing nothing
   * about its own tabs, so a key built from its own tabs alone held it back: the newly opened
   * tab showed its project and the one already there stayed bare, which reads as arbitrary
   * (the developer, 2026-08-07). Both names are ambiguous, so both are qualified.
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
        .map(
          (tab) =>
            this.key(tab.id) +
            "\0" +
            tab.id.module +
            "\0" +
            (tab.id.project ?? "") +
            "" +
            this.workspace.problemCountFor(tab.id) +
            (tab.dirty ? "d" : "") +
            (isColliding(tab.id) ? "+" : ""),
        )
        .join("") +
      "" +
      (this.active
        ? `${this.key(this.active)}\0${this.active.module}\0${this.active.project ?? ""}`
        : "");

    if (renderKey === this.lastTabsKey) {
      return;
    }

    this.lastTabsKey = renderKey;

    // A name two projects share earns its project in the label; a unique name stays bare.
    // Counted across EVERY group: the collision is real wherever the twin tab sits.
    const fragment = document.createDocumentFragment();

    for (const { id, dirty } of this.tabs) {
      const isActive = this.active !== null && this.key(this.active) === this.key(id);
      const collides = isColliding(id);
      const count = this.workspace.problemCountFor(id);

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
      // The project is added to the LABEL only when two open tabs share a module name, which is
      // exactly when the bare name is ambiguous. Putting it on every tab costs strip width, and
      // the strip runs out: it grew scroll arrows for that reason.
      //
      // Bracketed rather than dashed, because the project qualifies the name rather than
      // standing beside it as a second thing of equal weight. A designer tab says its face the
      // same way: the module worn a second way needs telling apart from its code tab above all.
      // A history tab says its commit, because two of them may stand for one module.
      const shown = labelOf(id);
      tab.textContent = collides && id.project ? `${shown} (${id.project})` : shown;

      // The tooltip always carries it, collision or not. Otherwise a bare tab offers no way at
      // all to find out which project it belongs to, and the answer to "which one is this?"
      // should not depend on some other tab happening to share its name (the developer,
      // 2026-08-07).
      tab.title = id.project ? `${shown} (${id.project})` : shown;
      tab.setAttribute("role", "tab");
      tab.setAttribute("aria-selected", String(isActive));
      tab.draggable = false;

      if (count > 0) {
        const badge = document.createElement("span");
        badge.className = "tab-badge";
        badge.textContent = String(count);
        badge.title =
          count === 1
            ? uiT("ui.vbide.tabs.problemOne", { module: id.module })
            : uiT("ui.vbide.tabs.problemMany", { count, module: id.module });
        tab.appendChild(badge);
      }

      // The unsaved dot sits where the close box sits: the dot while the project is dirty,
      // the X the moment the pointer arrives. Both are always in the tree; the stylesheet
      // decides which one shows.
      const unsaved = document.createElement("span");
      unsaved.className = "tab-dirty codicon codicon-circle-filled";
      unsaved.title = isPowerQueryFace(id)
        ? uiT("ui.vbide.tabs.dirtyPq")
        : isDesignFace(id)
          ? uiT("ui.vbide.tabs.dirtyDesigner")
          : uiT("ui.vbide.tabs.dirtyVba");
      tab.appendChild(unsaved);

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

export class Workspace {
  readonly handlers: WorkspaceHandlers;
  readonly documents: DocumentStore;

  private readonly area: HTMLElement;
  private readonly emptyView: HTMLElement;

  private layout: LayoutNode;
  private groups: EditorGroup[] = [];
  private activeGroup: EditorGroup;

  /** Precomputed finding counts per (project, module) and unscoped module for O(1) tab badges. */
  private findingsByScoped = new Map<string, number>();
  private findingsUnscoped = new Map<string, number>();

  /** How many open tabs share each lowercased module name, across every group. */
  openNameCounts = new Map<string, number>();
  openPqNameCounts = new Map<string, number>();

  /** True from a drag until the click it would otherwise become has been swallowed. */
  private dragSuppressesClick = false;

  /** The tab whose close box the pointer went down on, held as data a rebuild cannot destroy. */
  private pressedClose: DocumentId | null = null;

  /** The last active pair announced, so echoes do not restate it. */
  private lastAnnounced = "";
  private lastAnnouncedGroup: EditorGroup | null = null;

  /** Recently closed tabs, most recent last, for Ctrl+Shift+T / Reopen Closed Tab. */
  private readonly closedTabs: DocumentId[] = [];

  constructor(
    area: HTMLElement,
    emptyView: HTMLElement,
    documents: DocumentStore,
    handlers: WorkspaceHandlers,
  ) {
    this.area = area;
    this.emptyView = emptyView;
    this.documents = documents;
    this.handlers = handlers;

    const first = new EditorGroup(this);
    this.groups = [first];
    this.activeGroup = first;
    this.layout = leafOf(first);
    this.render();

    // Empty until the host says otherwise: the first publish decides.
    this.setEmpty(true);
    this.announceActive();
    readUiPreference("editorGroups");
    watchUiPreference("editorGroups", (raw) => this.restoreGeometry(raw));
  }

  private rememberGeometry(): void {
    let active = 0,
      index = 0;
    const shape = (node: LayoutNode): StoredGroupGeometry => {
      if (node.kind === "group") {
        if (node.tabs[0] === this.activeGroup) active = index;
        index++;
        return { kind: "group" };
      }
      return {
        kind: "split",
        direction: node.direction,
        sizes: node.sizes,
        children: node.children.map(shape),
      };
    };
    const tree = shape(this.layout);
    writeUiPreference("editorGroups", JSON.stringify({ tree, active }));
  }

  private restoreGeometry(raw: string): void {
    try {
      const saved = JSON.parse(raw) as { tree: StoredGroupGeometry; active: number };
      let leaves = 0;
      const valid = (node: StoredGroupGeometry, depth: number): boolean => {
        if (!node || depth > 16) return false;
        if (node.kind === "group") return ++leaves <= 32;
        return (
          node.kind === "split" &&
          (node.direction === "row" || node.direction === "column") &&
          Array.isArray(node.children) &&
          node.children.length >= 2 &&
          node.children.length <= 8 &&
          Array.isArray(node.sizes) &&
          node.sizes.length === node.children.length &&
          node.sizes.every((size) => Number.isFinite(size) && size > 0) &&
          Number.isFinite(node.sizes.reduce((total, size) => total + size, 0)) &&
          node.children.every((child) => valid(child, depth + 1))
        );
      };
      if (!valid(saved.tree, 0) || leaves === 0) return;
      const active = Number.isInteger(saved.active)
        ? Math.max(0, Math.min(leaves - 1, saved.active))
        : 0;
      const original = this.activeGroup;
      const oldGroups = this.groups;
      const tabs = oldGroups.flatMap((group) => group.tabs);
      original.tabs = tabs;
      original.renderTabs();
      const groups: EditorGroup[] = [];
      let index = 0;
      const build = (node: StoredGroupGeometry): LayoutNode => {
        if (node.kind === "group") {
          const group = index++ === active ? original : new EditorGroup(this);
          group.reserved = group !== original;
          groups.push(group);
          return leafOf(group);
        }
        const sum = node.sizes.reduce((total, size) => total + size, 0);
        return {
          kind: "split",
          direction: node.direction,
          sizes: node.sizes.map((size) => size / sum),
          children: node.children.map(build),
        };
      };
      this.layout = build(saved.tree);
      this.groups = groups;
      for (const group of oldGroups) {
        if (group !== original) {
          original.adoptViewStatesFrom(group);
          group.dispose();
        }
      }
      this.activeGroup = original;
      if (!original.active && original.tabs.length > 0) {
        original.promote();
      }
      this.render();
      this.markActiveGroup();
      this.handlers.layoutChanged();
      this.announceActive();
    } catch (error) {
      console.warn("[xlide] editor group geometry could not be restored", error);
    }
  }

  /** The editor of the active group - what "the editor" means for every editor-wide feature. */
  activeEditor(): monaco.editor.IStandaloneCodeEditor {
    return this.activeGroup.editor;
  }

  /** The active group's Object and Procedure lists (#101), for the xlide api. */
  activeCodeBar(): CodeBar | null {
    return this.activeGroup.codeBar;
  }

  /** The active group's Power Query header bar (and preview drawer), for commands. */
  activePqBar(): PqCodeBar | null {
    return this.activeGroup.pqBar;
  }

  /** The active group's active document, or null when the workspace is empty. */
  activeDocument(): DocumentId | null {
    return this.activeGroup.active;
  }

  /** Routes undo/redo to the active Form Designer tab when one is showing. */
  runActiveDesignerCommand(command: "undo" | "redo"): boolean {
    const active = this.activeGroup.active;
    if (!active || !isDesignFace(active)) {
      return false;
    }
    return this.handlers.designerCommand?.(active, command) ?? false;
  }

  /** The editor currently showing a model, or null when no group has it up. */
  editorShowing(model: monaco.editor.ITextModel): monaco.editor.IStandaloneCodeEditor | null {
    for (const group of this.groups) {
      if (group.active?.face && !isPowerQueryFace(group.active)) {
        continue;
      }
      if (group.editor.getModel() === model) {
        return group.editor;
      }
    }
    return null;
  }

  /** Every editor, for feature wiring that must reach them all. */
  editors(): monaco.editor.IStandaloneCodeEditor[] {
    return this.groups.map((group) => group.editor);
  }

  groupCount(): number {
    return this.groups.length;
  }

  /** Re-renders every editor group's tab strip and aria landmarks after a UI language switch. */
  refreshLocalization(): void {
    const closeEmptyLabel = uiT("ui.vbide.tabs.closeEmptyGroup");
    for (const group of this.groups) {
      group.strip.setAttribute("aria-label", uiT("ui.vbide.tabs.openModulesAria"));
      group.closer.title = closeEmptyLabel;
      group.closer.setAttribute("aria-label", closeEmptyLabel);
      group.codeBar?.refreshLocalization();
      group.renderTabs();
    }
    for (const splitter of this.area.querySelectorAll<HTMLElement>(".group-splitter")) {
      splitter.setAttribute("aria-label", uiT("ui.vbide.tabs.resizeGroupsAria"));
    }
  }

  /**
   * What the strip would say, as data. For the xlide api's `ui` route.
   *
   * Reported from the tabs themselves rather than read back out of the DOM, because a probe
   * that scrapes the strip is measuring the render and calling it the state, and a stale
   * render is precisely the defect worth catching. The label is computed the same way
   * renderTabs computes it, so a disagreement between this and the screen IS the bug.
   */
  snapshot(): WorkspaceSnapshot {
    return {
      groups: this.groups.map((group) => ({
        number: Number(group.root.dataset.group ?? "0"),
        active: group === this.activeGroup,
        pending: group.pending ? { ...group.pending } : null,
        closable: group.closable(),
        recent: group.shownOrder(),
        tabs: group.tabs.map(({ id, dirty }) => {
          const shown = labelOf(id);
          return {
            module: id.module,
            project: id.project,
            ...(id.face ? { face: id.face } : {}),
            label:
              ((isPowerQueryFace(id)
                ? this.openPqNameCounts.get(id.module.toLowerCase())
                : this.openNameCounts.get(id.module.toLowerCase())) ?? 0) > 1 && id.project
                ? `${shown} (${id.project})`
                : shown,
            active: group.active !== null && group.key(group.active) === group.key(id),
            dirty,
            problems: this.problemCountFor(id),
          };
        }),
      })),
      active: this.activeDocument(),
      empty: this.groups.every((group) => group.tabs.length === 0),
    };
  }

  /**
   * Adopts the host's open list. Membership is the host's; geography is the developer's:
   * tabs still open keep their group and position, new ones join the active group, closed
   * ones leave wherever they sit, and a group emptied by the diff dissolves.
   */
  setOpen(open: DocumentId[], dirty: boolean[], active: DocumentId | null): void {
    const openKeys = new Map(
      open.map((id, index) => [docKeyOf(id.module, id.project, id.face), index] as const),
    );

    this.openNameCounts = new Map();
    this.openPqNameCounts = new Map();
    for (const id of open) {
      if (isPowerQueryFace(id)) {
        const lower = id.module.toLowerCase();
        this.openPqNameCounts.set(lower, (this.openPqNameCounts.get(lower) ?? 0) + 1);
        continue;
      }
      // A designer tab does not make its own module's name ambiguous - [Design] already
      // tells the two faces apart. Only same-named modules across projects collide.
      if (id.face) {
        continue;
      }
      const lower = id.module.toLowerCase();
      this.openNameCounts.set(lower, (this.openNameCounts.get(lower) ?? 0) + 1);
    }

    // Remove closed tabs, refresh dirty flags on the survivors. A DESIGN face keeps its own
    // dot: unapplied markup is this page's state, the host publishes false for those tabs,
    // and letting the echo overwrite it would blink the dot off mid-edit.
    for (const group of [...this.groups]) {
      for (const tab of [...group.tabs]) {
        const key = docKeyOf(tab.id.module, tab.id.project, tab.id.face);
        const index = openKeys.get(key);
        if (index === undefined) {
          group.remove(tab.id);
        } else {
          const nextId = open[index]!;
          tab.id = nextId;
          if (group.active && group.key(group.active) === key) {
            group.active = nextId;
          }
          if (!tab.id.face) {
            tab.dirty = dirty[index] ?? false;
          } else if (isPowerQueryFace(tab.id) && this.handlers.isFaceDirty) {
            tab.dirty = this.handlers.isFaceDirty(tab.id);
          }
        }
      }
    }

    // Add new tabs to the active group, in the host's order among themselves - unless a drop
    // already chose where one of them goes, in which case the placement hint says the group
    // and the index, and is spent on the tab it named.
    const held = new Set(
      this.groups.flatMap((group) =>
        group.tabs.map((tab) => docKeyOf(tab.id.module, tab.id.project, tab.id.face)),
      ),
    );
    open.forEach((id, index) => {
      if (!held.has(docKeyOf(id.module, id.project, id.face))) {
        const initialDirty = id.face
          ? (this.handlers.isFaceDirty?.(id) ?? false)
          : (dirty[index] ?? false);
        const hint =
          this.placement !== null &&
          this.placement.key === docKeyOf(id.module, id.project, id.face) &&
          this.groups.includes(this.placement.group)
            ? this.placement
            : null;

        if (hint) {
          hint.group.tabs.splice(Math.min(hint.index, hint.group.tabs.length), 0, {
            id,
            dirty: initialDirty,
          });
          this.clearPlacement(false);
        } else {
          this.activeGroup.tabs.push({ id, dirty: initialDirty });
        }
      }
    });

    // Groups emptied by the diff dissolve; the last one stays as the empty workspace.
    for (const group of this.groups) if (group.tabs.length > 0) group.reserved = false;
    const stood = this.groups.length;
    this.dissolveEmptyGroups();

    // A SPLIT THAT CLOSED IS FORGOTTEN. The arrangement was saved when a group was made and
    // not when one dissolved, so a split whose last tab was closed came back empty the next
    // time the page loaded, and one more for each time it had happened. Only while something
    // is still open: a file closing takes every tab with it, and the arrangement it was
    // closed in is the one to come back to.
    if (this.groups.length < stood && this.groups.some((group) => group.tabs.length > 0)) {
      this.rememberGeometry();
    }

    this.setEmpty(open.length === 0);

    if (active) {
      this.reveal(active);
    }

    // A group whose active tab closed goes back to what it was showing before it: only the
    // HOST-active document gets a reveal above, and a background group must not sit blank either.
    //
    // promote() can only choose among documents the page HAS TEXT for, and the page gets a
    // module's text when it is activated, not when its tab appears. So a group whose every
    // survivor is untouched had nothing to promote to and sat blank with a full tab strip above
    // it (the developer, 2026-08-07: closing a tab went to a blank view). When that happens the
    // host is asked for the best candidate and the group shows it when the text arrives, which is
    // the same fallback moving a tab out of a group already used.
    //
    // ASKED AGAIN ON EVERY LIST THAT FINDS THE GROUP STILL WAITING. The ask is an answer to this
    // list, and the host leaves alone an answer to a list it has since replaced, so a group that
    // asked once and never again could wait forever. Asking again answers the newer list; the
    // host takes the first answer that is current, and the text it sends clears the wait.
    for (const group of this.groups) {
      if (
        group.active ||
        group.tabs.length === 0 ||
        (active && group.holds(active)) ||
        group.promote()
      ) {
        continue;
      }

      const next = group.pending ?? group.mostRecentlyShown() ?? group.tabs[0]?.id;
      if (next) {
        group.pending = next;
        this.handlers.activate(next, true);
      }
    }

    this.announceActive();

    /*
     * THE HOST IS TOLD WHAT THE PAGE IS SHOWING, when the host itself named nothing.
     *
     * Closing the active module's pane leaves the host with no active module: it sends the
     * remaining tabs with `active: null`. The page promotes one of them to show - the strip and
     * the editor look completely normal - and the host still believes nothing is active.
     *
     * That is not cosmetic. Every language provider answers only for the HOST-active module and
     * returns nothing otherwise, so hover, completions, signature help and quick fixes all go
     * silent on a tab that looks and behaves like any other. Switching tabs cures it, because
     * that finally tells the host something, which is exactly how it was reported (the
     * developer, 2026-08-08: "hover is not working on the Watch sub keyword").
     *
     * One statement, and it converges: the host activates what it is told, republishes with that
     * active, and this branch does not run again.
     *
     * AN ANSWER, AND MARKED AS ONE. The list naming nothing is usually a beat of the host's own
     * close, and the host's own choice follows it within milliseconds. Sent as the developer's
     * request, this reached the host after it had moved on - after it had added a class and
     * shown it - and took the surface back to the module before (2026-09-22). Marked, it is
     * taken only while no newer list has gone out; if one has, this page has it too and decides
     * again from that.
     */
    const shown = this.activeGroup.active ?? this.groups.find((group) => group.active)?.active;
    if (!active && shown && open.length > 0) {
      this.handlers.activate(shown, true);
    }

    for (const group of this.groups) {
      group.renderTabs();
    }

    this.handlers.designerRetain(
      new Set(
        open
          .filter((id) => isDesignFace(id) || isHistoryFace(id))
          .map((id) => docKeyOf(id.module, id.project, id.face)),
      ),
    );
  }

  /** A design-face tab's unapplied-edit dot, owned by the page rather than the host. */
  setFaceDirty(id: DocumentId, dirty: boolean): void {
    for (const group of this.groups) {
      const tab = group.tabs.find((one) => group.key(one.id) === group.key(id));
      if (tab && tab.dirty !== dirty) {
        tab.dirty = dirty;
        group.renderTabs();
      }
    }
  }

  /** Re-renders every strip, for badge changes. */
  setFindings(findings: { module: string; project?: string | null }[]): void {
    this.findingsByScoped.clear();
    this.findingsUnscoped.clear();
    for (const finding of findings) {
      const moduleLower = finding.module.toLowerCase();
      if (finding.project == null) {
        this.findingsUnscoped.set(moduleLower, (this.findingsUnscoped.get(moduleLower) ?? 0) + 1);
      } else {
        const key = `${finding.project.toLowerCase()}\0${moduleLower}`;
        this.findingsByScoped.set(key, (this.findingsByScoped.get(key) ?? 0) + 1);
      }
    }
    for (const group of this.groups) {
      group.renderTabs();
    }
  }

  /** How many findings a tab's badge carries. Non-code faces carry no code problem badge. */
  /** Redraws any group whose tab strip changed (e.g. after Power Query problem counts change). */
  redrawTabs(): void {
    for (const group of this.groups) {
      group.renderTabs();
    }
  }

  problemCountFor(id: DocumentId): number {
    if (isPowerQueryFace(id)) {
      return this.handlers.powerQueryProblemCount?.(id) ?? 0;
    }
    if (id.face) {
      return 0;
    }
    const moduleLower = id.module.toLowerCase();
    const scoped =
      this.findingsByScoped.get(`${(id.project ?? "").toLowerCase()}\0${moduleLower}`) ?? 0;
    const unscoped = this.findingsUnscoped.get(moduleLower) ?? 0;
    return scoped + unscoped;
  }

  /**
   * Makes the host-active document the visible tab of its group. The host's word outranks
   * every page-local choice: the debugger steps into a module and the native editor
   * activates its pane, and the surface must be looking at the same code.
   */
  reveal(id: DocumentId): void {
    const owner = this.groups.find((group) => group.holds(id));
    if (!owner) {
      return;
    }

    owner.show(id);
    if (!id.face && (!owner.active || owner.key(owner.active) !== owner.key(id))) {
      owner.pending = id;
    }

    if (this.activeGroup !== owner) {
      this.activeGroup = owner;
      this.markActiveGroup();
    }

    this.announceActive();
  }

  /**
   * A document's text arrived. Any group that asked for it shows it.
   *
   * A group that loses its active tab can only fall back to a document the page already holds,
   * and the page holds a module's text once it has been activated - not merely because its pane
   * is open. So a group with nothing to fall back to asks the host and waits here, rather than
   * calling show() on a document that does not exist yet and silently staying blank.
   */
  documentOpened(module: string, project: string | null): void {
    const key = docKeyOf(module, project);
    let activeUpdated = false;
    for (const group of this.groups) {
      if (
        group.pending &&
        docKeyOf(group.pending.module, group.pending.project, group.pending.face) === key
      ) {
        group.show(group.pending);
        if (group === this.activeGroup && group.active !== null) {
          activeUpdated = true;
        }
      }
    }
    if (activeUpdated) {
      this.announceActive();
    }
  }

  /** Empties everything: the host said every pane is closed. */
  clear(): void {
    this.clearPlacement(false);
    this.openNameCounts.clear();
    this.openPqNameCounts.clear();
    for (const group of [...this.groups]) {
      group.forget();
      group.renderTabs();
    }
    this.dissolveEmptyGroups();
    this.handlers.designerRetain(new Set());
    this.setEmpty(true);
    this.announceActive();
  }

  private setEmpty(empty: boolean): void {
    this.emptyView.hidden = !empty;
    this.area.classList.toggle("empty", empty);
  }

  /**
   * Whether the empty view is up. A different question from having no tabs: the two disagreeing
   * is a defect, and one that only shows as a blank editor with a tab strip above it.
   */
  emptyViewShown(): boolean {
    return !this.emptyView.hidden;
  }

  /** The group under focus changed. */
  groupFocused(group: EditorGroup): void {
    if (this.activeGroup === group) {
      return;
    }

    this.activeGroup = group;
    this.markActiveGroup();

    // Focusing a group activates its document, so the native active pane - the compile and
    // run target - follows the developer's eyes. Ordered BEFORE any engine request the new
    // focus produces, which is what keeps offset-only requests honest (decision 12).
    if (group.active) {
      this.handlers.activate(group.active);
    }

    this.announceActive();
    this.rememberGeometry();
  }

  private markActiveGroup(): void {
    for (const group of this.groups) {
      group.root.classList.toggle(
        "active-group",
        group === this.activeGroup && this.groups.length > 1,
      );
    }
  }

  private announceActive(): void {
    const id = this.activeGroup.active;
    const key = id
      ? `${docKeyOf(id.module, id.project, id.face)}\0${id.module}\0${id.project ?? ""}`
      : "";
    if (key === this.lastAnnounced && this.lastAnnouncedGroup === this.activeGroup) {
      return;
    }

    this.lastAnnounced = key;
    this.lastAnnouncedGroup = this.activeGroup;
    this.handlers.activeChanged(id, this.activeGroup.editor);
  }

  /** Runs a callback on every open group's Monaco editor (e.g. toggling word wrap). */
  forEachEditor(fn: (editor: monaco.editor.IStandaloneCodeEditor) => void): void {
    for (const group of this.groups) {
      fn(group.editor);
    }
  }

  /** Activates the next or previous tab of the active group, wrapping, and names the choice. */
  cycleTab(delta: number): string | null {
    const group = this.activeGroup;
    if (group.tabs.length === 0) {
      return null;
    }

    const activeKey = group.active
      ? docKeyOf(group.active.module, group.active.project, group.active.face)
      : null;
    const at = Math.max(
      0,
      group.tabs.findIndex(
        (tab) => docKeyOf(tab.id.module, tab.id.project, tab.id.face) === activeKey,
      ),
    );
    const next = group.tabs[(at + delta + group.tabs.length) % group.tabs.length];
    if (!next || docKeyOf(next.id.module, next.id.project, next.id.face) === activeKey) {
      return null;
    }

    this.selectTab(next.id);
    return next.id.module;
  }

  /** Records a closed tab so Ctrl+Shift+T / Reopen Closed Tab can restore it. */
  private rememberClosed(id: DocumentId): void {
    if (isHistoryFace(id)) {
      return;
    }
    const key = docKeyOf(id.module, id.project, id.face);
    const existing = this.closedTabs.findIndex(
      (one) => docKeyOf(one.module, one.project, one.face) === key,
    );
    if (existing >= 0) {
      this.closedTabs.splice(existing, 1);
    }
    this.closedTabs.push({
      module: id.module,
      project: id.project,
      ...(id.face ? { face: id.face } : {}),
    });
    if (this.closedTabs.length > 20) {
      this.closedTabs.shift();
    }
  }

  /** Closes a tab and records it in the recently-closed stack. */
  private closeTab(id: DocumentId, action?: string): void {
    this.rememberClosed(id);
    this.handlers.close(id, action);
  }

  /** Pops the most recently closed tab that is not currently open and still exists, or null if none. */
  popClosedTab(): DocumentId | null {
    while (this.closedTabs.length > 0) {
      const candidate = this.closedTabs.pop()!;
      if (this.groups.some((g) => g.holds(candidate))) {
        continue;
      }
      if (this.handlers.canReopenTab && !this.handlers.canReopenTab(candidate)) {
        continue;
      }
      return candidate;
    }
    return null;
  }

  /** Whether there is at least one closed tab eligible to reopen. */
  hasClosedTab(): boolean {
    return this.closedTabs.some(
      (candidate) =>
        !this.groups.some((g) => g.holds(candidate)) &&
        (!this.handlers.canReopenTab || this.handlers.canReopenTab(candidate)),
    );
  }

  /**
   * The active group's active tab is asked to close. `action` answers the unsaved-changes
   * question in advance, as the question's own buttons do: "save" or "discard".
   */
  closeActive(action?: string): void {
    const active = this.activeGroup.active;
    if (active) {
      this.closeTab(active, action);
    }
  }

  /**
   * The developer picked a tab: shown NOW, page-locally - the felt win of live models - and
   * the host is asked to activate the native pane behind it. The host's echo confirms, and a
   * refusal reconciles back on the next publish.
   */
  /**
   * Picks a tab exactly as clicking it does, for anything driving the surface from outside.
   *
   * `reveal` is NOT this. Reveal shows a document the page already holds and tells the host
   * nothing, so against a tab whose text has never been fetched it silently does nothing at all:
   * the strip lists every open pane, but the page holds a document only for modules that have
   * been activated. Driving the surface through reveal therefore reported success and moved
   * nothing, which is how it was found (2026-08-07).
   */
  pickTab(id: DocumentId): void {
    this.selectTab(id);
  }

  private selectTab(id: DocumentId, group?: EditorGroup): void {
    const owner = group ?? this.groups.find((candidate) => candidate.holds(id));
    if (!owner) {
      return;
    }

    owner.show(id);
    if (!id.face && (!owner.active || owner.key(owner.active) !== owner.key(id))) {
      owner.pending = id;
    }
    if (this.activeGroup !== owner) {
      this.activeGroup = owner;
      this.markActiveGroup();
    }

    this.handlers.activate(id);
    this.announceActive();
    if (!id.face || isPowerQueryFace(id)) {
      owner.editor.focus();
    }
  }

  /** Splits the active group's active tab into a new group beside or below it. */
  splitActive(direction: "right" | "down"): void {
    const from = this.activeGroup;
    if (from.active) {
      // moveTab refuses the degenerate case - splitting a group by its own only tab.
      this.moveTab(from.active, from, {
        split: { of: from, direction: direction === "right" ? "right" : "bottom" },
      });
    }
  }

  /* ------------------------------------------------------------------ layout tree */

  private render(): void {
    this.area.replaceChildren(this.buildDom(this.layout));
    this.markActiveGroup();

    // Explicit, after every (re)attach: an editor created in a detached container reports a
    // few pixels and its automatic layout does not recover on its own - one measure against
    // the real container gives the observer truth to track from.
    for (const group of this.groups) {
      group.editor.layout();
      // How many groups there are is part of whether an empty one may be closed.
      group.showCloser();
    }

    this.handlers.layoutChanged();
  }

  /**
   * Closes an empty group the developer asked to be rid of. Only one held open for the next
   * document: any other empty group is on its way out or waiting for a tab already sent.
   */
  closeEmptyGroup(group: EditorGroup): boolean {
    if (!group.closable() || !this.groups.includes(group)) {
      return false;
    }

    group.reserved = false;
    this.dissolveEmptyGroups();
    this.rememberGeometry();
    // The button that had the focus is gone with its group.
    this.activeGroup.editor.focus();
    return true;
  }

  /** Closes the nth empty group that may be closed, for the xlide api. False when there is none. */
  closeEmptyGroupAt(index: number): boolean {
    const group = this.groups.filter((one) => one.closable())[index];
    return group ? this.closeEmptyGroup(group) : false;
  }

  private buildDom(node: LayoutNode): HTMLElement {
    if (node.kind === "group") {
      return node.tabs[0]!.root;
    }

    const container = document.createElement("div");
    // split-row, not row: the Problems panel's generic .row rule would reach a bare class.
    container.className = `group-split split-${node.direction}`;

    node.children.forEach((child, index) => {
      if (index > 0) {
        container.appendChild(this.buildSplitter(node, index, container));
      }

      const cell = document.createElement("div");
      cell.className = "group-cell";
      cell.style.flex = `${node.sizes[index] ?? 1} 1 0`;
      cell.appendChild(this.buildDom(child));
      container.appendChild(cell);
    });

    return container;
  }

  /**
   * The draggable divider before child `index` of a split. Keyboard-operable, like every
   * splitter here. The container it measures is the div its own render pass built - handed
   * in rather than kept on the node, because the tree is docktree's pure shape now and the
   * element never outlived a render anyway.
   */
  private buildSplitter(
    node: TreeSplit<EditorGroup>,
    index: number,
    container: HTMLElement,
  ): HTMLElement {
    const splitter = document.createElement("div");
    splitter.className = `group-splitter split-${node.direction}`;
    splitter.dataset.sf = `xl-splitter ${node.direction === "row" ? "vertical" : "horizontal"} thin`;
    splitter.setAttribute("role", "separator");
    splitter.setAttribute("aria-orientation", node.direction === "row" ? "vertical" : "horizontal");
    splitter.setAttribute("aria-label", uiT("ui.vbide.tabs.resizeGroupsAria"));
    splitter.tabIndex = 0;

    const apply = (deltaPixels: number): void => {
      const total = node.direction === "row" ? container.clientWidth : container.clientHeight;
      if (total <= 0) {
        return;
      }

      // The tree's own arithmetic, which is the tested copy; see the same call in paneldocks.
      node.sizes = resizeAt(node.sizes, index, deltaPixels / total, MIN_GROUP_SIZE / total);

      const cells = [...container.children].filter((child) =>
        child.classList.contains("group-cell"),
      ) as HTMLElement[];
      cells.forEach((cell, cellIndex) => {
        cell.style.flex = `${node.sizes[cellIndex] ?? 1} 1 0`;
      });
    };

    installSplitterDrag(splitter, {
      positionOf: (event) => (node.direction === "row" ? event.clientX : event.clientY),
      apply,
      settle: () => this.handlers.layoutChanged(),
      persist: () => this.rememberGeometry(),
    });

    splitter.addEventListener("dblclick", () => {
      if (index <= 0 || index >= node.sizes.length) {
        return;
      }
      const a = node.sizes[index - 1] ?? 0;
      const b = node.sizes[index] ?? 0;
      const half = (a + b) / 2;
      if (half > 0) {
        node.sizes[index - 1] = half;
        node.sizes[index] = half;
        const cells = [...container.children].filter((child) =>
          child.classList.contains("group-cell"),
        ) as HTMLElement[];
        cells.forEach((cell, cellIndex) => {
          cell.style.flex = `${node.sizes[cellIndex] ?? 1} 1 0`;
        });
        this.handlers.layoutChanged();
        this.rememberGeometry();
      }
    });

    splitter.addEventListener("keydown", (event) => {
      const step =
        node.direction === "row"
          ? event.key === "ArrowLeft"
            ? -KEYBOARD_STEP
            : event.key === "ArrowRight"
              ? KEYBOARD_STEP
              : 0
          : event.key === "ArrowUp"
            ? -KEYBOARD_STEP
            : event.key === "ArrowDown"
              ? KEYBOARD_STEP
              : 0;
      if (step !== 0) {
        event.preventDefault();
        apply(step);
        this.handlers.layoutChanged();
        this.rememberGeometry();
      }
    });

    return splitter;
  }

  /** Replaces a leaf with a split holding it and a new group; returns the new group. */
  private splitLeaf(of: EditorGroup, zone: Exclude<DropZone, "center">): EditorGroup {
    // docktree's own split-and-absorb - the tested copy, and the one that renormalises the
    // absorbed sizes. The transcription this replaces did not, which was the audit's B29:
    // arithmetically a no-op while sizes partition one, and a latent wrong the first time
    // they do not.
    const target = groupHolding(this.layout, of);
    if (!target) {
      return this.activeGroup;
    }

    const fresh = new EditorGroup(this);
    this.groups.push(fresh);
    this.layout = splitBeside(this.layout, target, zone, leafOf(fresh)) ?? leafOf(fresh);

    this.render();
    this.rememberGeometry();
    return fresh;
  }

  /** Removes dissolved groups from the tree and merges single-child splits away. */
  private dissolveEmptyGroups(): void {
    // A group standing empty FOR a placement is not empty, it is early: a tree drop on a split
    // zone carves the group before the host round trip delivers the tab, and any publish in
    // between would dissolve it and strand the hint. Same for a group whose pending document
    // is still on its way.
    const spared = (group: EditorGroup): boolean =>
      group.reserved || group === this.placement?.group || group.pending !== null;

    const empty = this.groups.filter((group) => group.tabs.length === 0 && !spared(group));
    if (empty.length === 0 || this.groups.length === 1) {
      return;
    }

    const keep = this.groups.filter((group) => group.tabs.length > 0 || spared(group));
    const survivors = keep.length > 0 ? keep : [this.groups[0]!];

    // Two jobs, kept apart the way paneldocks keeps them: THIS walk only empties the leaves
    // whose group did not survive; the collapse of what that leaves behind - a groupless
    // split, a one-child split, sizes repartitioned to one - is docktree's prune, the tested
    // copy. The transcription this replaces was the third of the audit's B29.
    const filterLeaves = (node: LayoutNode): LayoutNode => {
      if (node.kind === "group") {
        const tabs = node.tabs.filter((group) => survivors.includes(group));
        return { kind: "group", tabs, active: tabs[0] ?? node.active };
      }

      return { ...node, children: node.children.map((child) => filterLeaves(child)) };
    };

    this.layout = prune(filterLeaves(this.layout)) ?? leafOf(survivors[0]!);

    for (const group of this.groups) {
      if (!survivors.includes(group)) {
        group.dispose();
      }
    }
    this.groups = survivors;

    if (!this.groups.includes(this.activeGroup)) {
      this.activeGroup = this.groups[0]!;
    }

    this.render();
    this.announceActive();
  }

  /* ------------------------------------------------------------------ tab moving */

  /**
   * Moves a tab: into another group (at an index), or into a fresh split of a group. The
   * host is not consulted - geography is the developer's - but the active document may
   * change, and that IS the host's, so it is asked.
   */
  private moveTab(
    id: DocumentId,
    from: EditorGroup,
    destination: {
      group?: EditorGroup;
      index?: number;
      split?: { of: EditorGroup; direction: Exclude<DropZone, "center"> };
    },
  ): void {
    const key = docKeyOf(id.module, id.project, id.face);
    const tab = from.tabs.find(
      (candidate) => docKeyOf(candidate.id.module, candidate.id.project, candidate.id.face) === key,
    );
    if (!tab) {
      return;
    }

    let target: EditorGroup;
    if (destination.split) {
      // Splitting a group by its own only tab would dissolve the source and leave the same
      // picture one splitter wider; refused as a no-op.
      if (destination.split.of === from && from.tabs.length < 2) {
        return;
      }
      target = this.splitLeaf(destination.split.of, destination.split.direction);
    } else if (destination.group) {
      target = destination.group;
    } else {
      return;
    }

    if (target === from && destination.index === undefined) {
      return;
    }

    const leavingIndex = from.tabs.findIndex(
      (candidate) => docKeyOf(candidate.id.module, candidate.id.project, candidate.id.face) === key,
    );
    // THE CARET AND THE SCROLL GO WITH THE TAB. Each group keeps them per document and drops
    // them when the document leaves, so moving or splitting a tab keeps its caret and scroll.
    const carried = from.viewStateOf(id);
    const wasActive = from.remove(id);
    target.adoptViewState(id, carried);

    // The source group does not sit blank: it goes back to what it was last showing, the way
    // every tabbed editor promotes on close.
    if (wasActive && from.tabs.length > 0 && from !== target && !from.promote()) {
      // Nothing it still holds has text on this page, so there is nothing to promote TO. The
      // host is asked for the departed tab's neighbour and the group shows it when it arrives;
      // the moved tab is activated after this, at the end, so that is what ends up active.
      const neighbour = from.tabs[Math.min(Math.max(leavingIndex, 0), from.tabs.length - 1)];
      if (neighbour) {
        from.pending = neighbour.id;
        this.handlers.activate(neighbour.id);
      }
    }

    const at =
      destination.index === undefined
        ? target.tabs.length
        : Math.max(
            0,
            Math.min(
              // The index was counted with the tab still in the strip. Within its own group, a
              // place to its right is one nearer once it has been taken out: a tree row dropped
              // just right of its own tab landed one further along.
              target === from && leavingIndex >= 0 && leavingIndex < destination.index
                ? destination.index - 1
                : destination.index,
              target.tabs.length,
            ),
          );
    target.tabs.splice(at, 0, tab);

    target.show(id);
    if (!id.face && (!target.active || target.key(target.active) !== target.key(id))) {
      target.pending = id;
    }
    this.activeGroup = target;
    this.markActiveGroup();
    this.dissolveEmptyGroups();
    for (const group of this.groups) {
      group.renderTabs();
    }

    this.handlers.activate(id);
    this.announceActive();
    if (!id.face || isPowerQueryFace(id)) {
      target.editor.focus();
    }
    this.rememberGeometry();
  }

  /* ------------------------------------------------------------------ drop targeting */

  /**
   * The one bar that says where a strip drop would land. Owned here rather than per drag,
   * because at most one drag exists at a time and the bar must outlive no drag.
   */
  private dropIndicator: HTMLElement | null = null;

  /**
   * Where the NEXT arriving tab of one named document goes, one shot. A tree row dropped on
   * the workspace names a module that may have no tab yet: opening is a host round trip, and
   * when the publish finally carries the new tab, this is how it lands in the group and at
   * the index the drop chose instead of being appended to whatever group is active.
   */
  private placement: { key: string; group: EditorGroup; index: number } | null = null;

  /**
   * Where a pointer mid-drag would land, with the furniture that says so.
   *
   * Over a strip, the landing is an insertion index. The SOURCE strip shows it by live
   * reorder - the dragged tab element itself moves as the pointer crosses its neighbours'
   * midpoints, so the feedback is the reorder. Every other strip shows an INSERTION BAR at
   * the index, and the bar is what makes another group's strip read as a target at all: the
   * cross-strip move worked for a week before anyone could see it, so every cross-group move
   * went the long way through the compass centre instead (the developer, 2026-08-12).
   *
   * Over a group body, the compass names the outcome: centre joins that group's tabs, an
   * edge splits it. A group is offered only the zones it can honour - `zonesFor` is the
   * caller's answer, because what is honourable depends on what is being dragged.
   */
  private landingAt(
    clientX: number,
    clientY: number,
    compass: DragCompass,
    source: { strip: HTMLElement; tab: HTMLElement; group: EditorGroup } | null,
    zonesFor: (candidate: EditorGroup) => DropZone[],
  ): { strip: EditorGroup; index: number } | { group: EditorGroup; zone: DropZone } | null {
    // Each strip catches the drag through its reach band, not just its own rectangle, so a
    // reorder survives the vertical drift a real hand makes (see STRIP_DRAG_REACH).
    for (const candidate of this.groups) {
      const bounds = candidate.strip.getBoundingClientRect();
      if (
        clientY >= bounds.top - STRIP_DRAG_REACH &&
        clientY <= bounds.bottom + STRIP_DRAG_REACH &&
        clientX >= bounds.left &&
        clientX <= bounds.right
      ) {
        if (source && candidate === source.group) {
          const after = this.tabAfter(source.strip, clientX, source.tab);
          compass.clear();
          this.clearDropIndicator();
          if (after === null) {
            if (
              source.tab.parentElement !== source.strip ||
              source.strip.lastElementChild !== source.tab
            ) {
              source.strip.appendChild(source.tab);
            }
          } else if (
            after !== source.tab &&
            (source.tab.parentElement !== source.strip || source.tab.nextElementSibling !== after)
          ) {
            source.strip.insertBefore(source.tab, after);
          }
          return { strip: candidate, index: -1 };
        }

        const tabs = [...candidate.strip.querySelectorAll<HTMLElement>(".tab")];
        const after = this.tabAfter(candidate.strip, clientX, null, tabs);
        const index = after === null ? candidate.tabs.length : tabs.indexOf(after);
        compass.clear();
        this.showDropIndicator(candidate.strip, after);
        return { strip: candidate, index };
      }
    }

    let bodyHit: { candidate: EditorGroup; bounds: DOMRect } | null = null;
    for (const candidate of this.groups) {
      const bounds = candidate.body.getBoundingClientRect();
      if (
        clientX >= bounds.left &&
        clientX <= bounds.right &&
        clientY >= bounds.top &&
        clientY <= bounds.bottom
      ) {
        bodyHit = { candidate, bounds };
        break;
      }
    }

    this.clearDropIndicator();

    if (bodyHit) {
      const zone = compass.over(bodyHit.bounds, clientX, clientY, zonesFor(bodyHit.candidate));
      compass.preview(
        zone ? zoneRect(bodyHit.bounds, zone) : null,
        zone === "center" ? "join" : "new",
      );
      return zone ? { group: bodyHit.candidate, zone } : null;
    }

    compass.clear();
    return null;
  }

  private showDropIndicator(strip: HTMLElement, before: HTMLElement | null): void {
    if (!this.dropIndicator) {
      this.dropIndicator = document.createElement("div");
      this.dropIndicator.className = "tab-drop-indicator";
    }

    if (before) {
      if (
        this.dropIndicator.parentElement !== strip ||
        this.dropIndicator.nextElementSibling !== before
      ) {
        strip.insertBefore(this.dropIndicator, before);
      }
    } else if (
      this.dropIndicator.parentElement !== strip ||
      strip.lastElementChild !== this.dropIndicator
    ) {
      strip.appendChild(this.dropIndicator);
    }
  }

  private clearDropIndicator(): void {
    this.dropIndicator?.remove();
  }

  /**
   * A drag that BRINGS a document, from outside the strips: the tree's module and procedure
   * rows. Same targets, same furniture, same landings as a tab drag - a strip takes it at an
   * index, a body's compass joins or splits - but the thing dragged is a name, not a tab, so
   * a ghost chip follows the pointer where a tab drag moves the tab itself.
   *
   * On release the document's tab is MOVED there when one exists, and otherwise the landing
   * becomes a one-shot placement for the tab the host is about to deliver; either way `open`
   * runs after - the same open the row's own click performs, which for a procedure row is the
   * navigate that carries its line. The gesture and the click end in the same state, which is
   * the property everything on this surface is held to.
   */
  beginDocumentDrag(
    id: DocumentId,
    label: string,
    start: PointerEvent,
    hooks: {
      open: () => void;
      became?: () => void;
      leftWindow?: (options: { shiftKey: boolean }) => void;
      customTarget?: {
        hover: (x: number, y: number) => string | null;
        drop: () => boolean;
        clear: () => void;
      };
    },
  ): void {
    if (start.button !== 0) {
      return;
    }
    this.startDocumentDrag(id, label, start.clientX, start.clientY, start.pointerId, false, hooks);
  }

  /**
   * Resumes an internal XLIDE drag-and-drop gesture driven by the host when an external Windows
   * OLE drag re-enters the XLIDE viewport with the mouse button still held down.
   */
  resumeDocumentDrag(
    id: DocumentId,
    label: string,
    clientX: number,
    clientY: number,
    hooks: {
      open: () => void;
      customTarget?: {
        hover: (x: number, y: number) => string | null;
        drop: () => boolean;
        clear: () => void;
      };
    },
  ): void {
    this.startDocumentDrag(id, label, clientX, clientY, null, true, hooks);
  }

  /** Updates the active host-driven resumed drag to a new viewport position. */
  updateResumedDrag(clientX: number, clientY: number): void {
    this.activeHostDrag?.move(clientX, clientY);
  }

  /** Completes the active host-driven resumed drag at the final viewport position. */
  completeResumedDrag(clientX: number, clientY: number): void {
    this.activeHostDrag?.drop(clientX, clientY);
  }

  /** Cancels the active host-driven resumed drag without dropping (e.g. Escape or re-exiting the window). */
  cancelResumedDrag(): void {
    this.activeHostDrag?.cancel();
  }

  private startDocumentDrag(
    id: DocumentId,
    label: string,
    startX: number,
    startY: number,
    pointerId: number | null,
    hostDriven: boolean,
    hooks: {
      open: () => void;
      became?: () => void;
      leftWindow?: (options: { shiftKey: boolean }) => void;
      customTarget?: {
        hover: (x: number, y: number) => string | null;
        drop: () => boolean;
        clear: () => void;
      };
    },
  ): void {
    this.activeDragEnd?.();
    let moved = false;
    let dragEnded = false;
    let drop:
      { strip: EditorGroup; index: number } | { group: EditorGroup; zone: DropZone } | null = null;
    let ghost: HTMLElement | null = null;
    let rafId = 0;
    let pendingX = startX;
    let pendingY = startY;
    let hasPendingMove = false;
    const compass = new DragCompass();

    const applyFrame = (): void => {
      rafId = 0;
      if (dragEnded || !moved) {
        return;
      }
      hasPendingMove = false;
      const customHint = hooks.customTarget?.hover(pendingX, pendingY) ?? null;
      if (customHint !== null) {
        this.clearDropIndicator();
        drop = null;
        if (ghost) {
          ghost.textContent = customHint;
          ghost.classList.add("drag-ghost-copy");
        }
      } else {
        // Read layout in landingAt before writing the drag ghost's transform.
        const holder = this.groups.find((group) => group.holds(id));
        drop = this.landingAt(pendingX, pendingY, compass, null, (candidate) =>
          holder === candidate && candidate.tabs.length === 1 ? ["center"] : ALL_ZONES,
        );
        if (ghost) {
          ghost.textContent = label;
          ghost.classList.remove("drag-ghost-copy");
        }
      }
      if (ghost) {
        ghost.style.transform = `translate3d(${pendingX + 12}px, ${pendingY + 12}px, 0)`;
      }
    };

    const activateVisuals = (x: number, y: number): void => {
      if (moved) {
        return;
      }
      moved = true;
      hooks.became?.();
      ghost = document.createElement("div");
      ghost.className = "drag-ghost";
      ghost.dataset.sf = "xl-drag-ghost";
      ghost.textContent = label;
      ghost.style.transform = `translate3d(${x + 12}px, ${y + 12}px, 0)`;
      document.body.appendChild(ghost);
      compass.begin(() => {
        drop = null;
        end();
      });
    };

    const matchesPointer = (event: PointerEvent): boolean =>
      pointerId === null || event.pointerId === pointerId;

    const move = (during: PointerEvent): void => {
      if (!matchesPointer(during)) {
        return;
      }
      if ((during.buttons & 1) === 0) {
        drop = null;
        end(new Event("pointercancel"));
        return;
      }
      if (
        !moved &&
        Math.abs(during.clientX - startX) < 5 &&
        Math.abs(during.clientY - startY) < 5
      ) {
        return;
      }

      if (
        hooks.leftWindow &&
        (during.clientX <= 0 ||
          during.clientY <= 0 ||
          during.clientX >= window.innerWidth ||
          during.clientY >= window.innerHeight)
      ) {
        if (!moved) {
          moved = true;
          hooks.became?.();
        }
        drop = null;
        end(new Event("pointercancel"));
        hooks.leftWindow({ shiftKey: during.shiftKey });
        return;
      }

      if (!moved) {
        activateVisuals(during.clientX, during.clientY);
      }

      pendingX = during.clientX;
      pendingY = during.clientY;
      hasPendingMove = true;
      applyFrame();
    };

    const onLeaveViewport = (leave: PointerEvent): void => {
      if (!matchesPointer(leave) || (leave.buttons & 1) === 0 || !hooks.leftWindow) {
        return;
      }
      const outside =
        leave.clientX <= 0 ||
        leave.clientY <= 0 ||
        leave.clientX >= window.innerWidth ||
        leave.clientY >= window.innerHeight;
      if (
        !moved &&
        !outside &&
        Math.abs(leave.clientX - startX) < 4 &&
        Math.abs(leave.clientY - startY) < 4
      ) {
        return;
      }
      if (!moved) {
        moved = true;
        hooks.became?.();
      }
      drop = null;
      end(new Event("pointercancel"));
      hooks.leftWindow({ shiftKey: leave.shiftKey });
    };

    const onBlur = (): void => {
      drop = null;
      end(new Event("pointercancel"));
    };

    const end = (ended?: Event): void => {
      if (ended instanceof PointerEvent && !matchesPointer(ended)) {
        return;
      }
      if (dragEnded) {
        return;
      }
      if (rafId !== 0) {
        window.cancelAnimationFrame(rafId);
        rafId = 0;
      }
      if (ended?.type !== "pointercancel" && moved && hasPendingMove) {
        if (ended instanceof PointerEvent) {
          pendingX = ended.clientX;
          pendingY = ended.clientY;
        }
        applyFrame();
      }
      dragEnded = true;
      if (this.activeDragEnd === cancelDrag) {
        this.activeDragEnd = null;
      }
      if (this.activeHostDrag === hostDragHandle) {
        this.activeHostDrag = null;
      }
      window.removeEventListener("pointermove", move);
      window.removeEventListener("pointerup", end);
      window.removeEventListener("pointercancel", end);
      window.removeEventListener("blur", onBlur);
      document.documentElement.removeEventListener("pointerleave", onLeaveViewport);
      compass.end();
      this.clearDropIndicator();
      ghost?.remove();
      ghost = null;

      if (ended?.type === "pointercancel" || !moved) {
        hooks.customTarget?.clear();
        drop = null;
        return;
      }

      if (hooks.customTarget?.drop()) {
        hooks.customTarget.clear();
        drop = null;
        return;
      }
      hooks.customTarget?.clear();

      const landing = drop;
      drop = null;
      if (!landing) {
        return;
      }

      let target: EditorGroup;
      let index: number;
      if ("strip" in landing) {
        if (!this.groups.includes(landing.strip)) {
          return;
        }
        target = landing.strip;
        index = landing.index === -1 ? target.tabs.length : landing.index;
      } else if (landing.zone === "center") {
        if (!this.groups.includes(landing.group)) {
          return;
        }
        target = landing.group;
        index = landing.group.tabs.length;
      } else {
        if (!this.groups.includes(landing.group)) {
          return;
        }
        target = this.splitLeaf(landing.group, landing.zone);
        index = 0;
      }

      const holder = this.groups.find((group) => group.holds(id));
      if (holder) {
        this.moveTab(id, holder, { group: target, index });
      } else {
        this.clearPlacement(false);
        this.placement = { key: docKeyOf(id.module, id.project, id.face), group: target, index };
        target.pending = id;
        this.dissolveEmptyGroups();
        this.activeGroup = target;
        this.markActiveGroup();
        this.placementTimer = setTimeout(() => this.clearPlacement(true), 3000);
      }

      hooks.open();
    };

    const cancelDrag = (): void => {
      drop = null;
      end(new Event("pointercancel"));
    };
    const hostDragHandle = {
      move: (clientX: number, clientY: number): void => {
        if (dragEnded) {
          return;
        }
        pendingX = clientX;
        pendingY = clientY;
        hasPendingMove = true;
        if (rafId === 0) {
          rafId = window.requestAnimationFrame(applyFrame);
        }
      },
      drop: (clientX: number, clientY: number): void => {
        if (dragEnded) {
          return;
        }
        pendingX = clientX;
        pendingY = clientY;
        hasPendingMove = true;
        end();
      },
      cancel: cancelDrag,
    };
    this.activeDragEnd = cancelDrag;
    if (hostDriven) {
      // Host-driven resumed drag: Win32 polls GetCursorPos + GetAsyncKeyState(VK_LBUTTON)
      // authoritatively so Chromium's missing mouse capture after OLE DoDragDrop never drops
      // or cancels the gesture, and re-exiting the window re-arms OLE drag infinitely.
      this.activeHostDrag = hostDragHandle;
      activateVisuals(startX, startY);
      applyFrame();
    } else {
      window.addEventListener("pointermove", move);
      window.addEventListener("pointerup", end);
      window.addEventListener("pointercancel", end);
      window.addEventListener("blur", onBlur);
      document.documentElement.addEventListener("pointerleave", onLeaveViewport);
    }
  }

  /* ------------------------------------------------------------------ strip wiring */

  private placementTimer: ReturnType<typeof setTimeout> | null = null;
  private activeDragEnd: (() => void) | null = null;
  private activeHostDrag: {
    move: (clientX: number, clientY: number) => void;
    drop: (clientX: number, clientY: number) => void;
    cancel: () => void;
  } | null = null;

  private clearPlacement(dissolve: boolean): void {
    if (this.placementTimer !== null) {
      clearTimeout(this.placementTimer);
      this.placementTimer = null;
    }
    const previous = this.placement;
    this.placement = null;
    if (previous) {
      previous.group.pending = null;
      if (dissolve) {
        this.dissolveEmptyGroups();
      }
    }
  }

  /** Installs every strip behaviour on a group. Called once per group, from its constructor. */
  installStrip(group: EditorGroup): void {
    const strip = group.strip;

    const tabIdOf = (element: HTMLElement | null): DocumentId | null => {
      const tab = element?.closest("[data-module]") as HTMLElement | null;
      if (!tab?.dataset.module) {
        return null;
      }
      // WITH the face: a designer tab rebuilt without it is the same module's CODE identity,
      // and the click then asks the host to activate the code pane - which is exactly how
      // clicking back onto a designer tab did nothing (the developer, 2026-08-13).
      const face = knownFace(tab.dataset.face);
      return {
        module: tab.dataset.module,
        project: tab.dataset.project || null,
        ...(face ? { face } : {}),
      };
    };

    strip.addEventListener("click", (event) => {
      const target = event.target as HTMLElement;
      const id = tabIdOf(target);
      if (!id || target.closest(".tab-close") || this.dragSuppressesClick) {
        return;
      }

      this.selectTab(id, group);
    });

    // The X is armed at pointerdown and fired at pointerup, never on click: the press can
    // rebuild the strip (focus stirs the host, a setModules echo replaces the pressed
    // element), so the press identity is captured as DATA, which no rebuild can destroy.
    strip.addEventListener("pointerdown", (event) => {
      if (event.button !== 0) {
        return;
      }

      const target = event.target as HTMLElement;
      this.pressedClose = target.closest(".tab-close") ? tabIdOf(target) : null;
    });

    strip.addEventListener("pointerup", (event) => {
      const pressed = this.pressedClose;
      this.pressedClose = null;

      if (!pressed || event.button !== 0) {
        return;
      }

      const target = event.target as HTMLElement;
      const under = tabIdOf(target);
      if (
        target.closest(".tab-close") &&
        under &&
        docKeyOf(under.module, under.project, under.face) ===
          docKeyOf(pressed.module, pressed.project, pressed.face)
      ) {
        this.closeTab(pressed);
      }
    });

    strip.addEventListener("pointercancel", () => {
      this.pressedClose = null;
    });

    // The middle button closes, the way every tabbed editor closes - any tab, focused or
    // not. The mousedown is claimed too, so the browser's middle-click autoscroll cannot
    // swallow the click before it becomes an auxclick.
    strip.addEventListener("mousedown", (event) => {
      if (event.button === 1 && (event.target as HTMLElement).closest("[data-module]")) {
        event.preventDefault();
      }
    });

    strip.addEventListener("auxclick", (event) => {
      if (event.button !== 1) {
        return;
      }

      const id = tabIdOf(event.target as HTMLElement);
      if (id) {
        event.preventDefault();
        this.closeTab(id);
      }
    });

    strip.addEventListener("contextmenu", (event) => {
      const badge = (event.target as HTMLElement).closest(".tab-badge") as HTMLElement | null;
      if (badge && this.handlers.hideTabProblemBadges) {
        event.preventDefault();
        event.stopPropagation();
        showContextMenu(event.clientX, event.clientY, [
          {
            label: uiT("ui.vbide.settings.editorHideTabProblemBadges.label"),
            run: () => this.handlers.hideTabProblemBadges?.(),
          },
        ]);
        return;
      }

      const id = tabIdOf(event.target as HTMLElement);

      /*
       * THE EMPTY END OF THE STRIP IS STILL THE STRIP, and it used to fall straight through to
       * the BROWSER's own menu - Back, Refresh, Save as, Print, Send tab to your devices, Inspect
       * (the owner, 2026-08-18, with the screenshot). None of those mean anything here and two of
       * them would take the developer out of the editor entirely.
       *
       * A right-click there has no tab to act on, so it gets the one item that needs none.
       */
      if (!id) {
        event.preventDefault();
        const every = this.groups.flatMap((g) => [...g.tabs]);
        showContextMenu(event.clientX, event.clientY, [
          {
            label: uiT("ui.vbide.tabs.reopenClosed"),
            enabled: this.hasClosedTab(),
            run: () => {
              const last = this.popClosedTab();
              if (last) {
                this.handlers.activate(last);
              }
            },
          },
          {},
          {
            label: uiT("ui.vbide.tabs.menuCloseAll"),
            enabled: every.length > 0,
            run: () => every.forEach((tab) => this.closeTab(tab.id)),
          },
        ]);
        return;
      }

      event.preventDefault();
      const targetKey = docKeyOf(id.module, id.project, id.face);
      const others = this.groups
        .flatMap((g) => g.tabs)
        .filter((tab) => docKeyOf(tab.id.module, tab.id.project, tab.id.face) !== targetKey);
      const tabIndex = group.tabs.findIndex(
        (tab) => docKeyOf(tab.id.module, tab.id.project, tab.id.face) === targetKey,
      );
      const toTheRight = tabIndex >= 0 ? group.tabs.slice(tabIndex + 1) : [];

      showContextMenu(event.clientX, event.clientY, [
        { label: uiT("ui.vbide.tabs.menuClose"), run: () => this.closeTab(id) },
        {
          label: uiT("ui.vbide.tabs.menuCloseOthers"),
          enabled: others.length > 0,
          run: () => others.forEach((tab) => this.closeTab(tab.id)),
        },
        {
          label: uiT("ui.vbide.tabs.menuCloseRight"),
          enabled: toTheRight.length > 0,
          run: () => toTheRight.forEach((tab) => this.closeTab(tab.id)),
        },
        {
          label: uiT("ui.vbide.tabs.menuCloseAll"),
          run: () =>
            this.groups.flatMap((g) => [...g.tabs]).forEach((tab) => this.closeTab(tab.id)),
        },
        {},
        {
          label: uiT("ui.vbide.tabs.reopenClosed"),
          enabled: this.hasClosedTab(),
          run: () => {
            const last = this.popClosedTab();
            if (last) {
              this.handlers.activate(last);
            }
          },
        },
        {
          label: isPowerQueryFace(id)
            ? uiT("ui.vbide.tabs.copyQueryName")
            : uiT("ui.vbide.tabs.copyModuleName"),
          run: () => {
            void navigator.clipboard?.writeText(id.module).catch(() => {});
          },
        },
        // Splitting is not offered here. It is a placement, and every other way of placing a tab
        // is direct: drag it where it should go, or press Ctrl+\. A menu entry that splits
        // somewhere the developer cannot see before choosing is a worse version of the gesture
        // that already exists (developer, 2026-08-06).
      ]);
    });

    this.installTabDrag(group);
  }

  /**
   * Makes the strip's tabs draggable: within the strip to reorder, onto another strip to
   * move, onto a group's body to move there or split it - the drop zone overlay says which.
   *
   * Reordering moves the element in the DOM as the pointer crosses its neighbours'
   * midpoints, so the feedback is the reorder itself; the element is moved rather than
   * re-rendered because the pointer capture that keeps the drag alive belongs to it.
   */
  private installTabDrag(group: EditorGroup): void {
    const strip = group.strip;

    strip.addEventListener("pointerdown", (event) => {
      if (event.button !== 0) {
        return;
      }

      const target = event.target as HTMLElement;
      const tab = target.closest(".tab") as HTMLElement | null;
      if (!tab || target.closest(".tab-close") || !tab.dataset.module) {
        return;
      }

      this.activeDragEnd?.();
      if (!tab.isConnected) {
        return;
      }
      const draggedFace = knownFace(tab.dataset.face);
      const id: DocumentId = {
        module: tab.dataset.module,
        project: tab.dataset.project || null,
        ...(draggedFace ? { face: draggedFace } : {}),
      };
      const startX = event.clientX;
      const startY = event.clientY;
      const pointerId = event.pointerId;
      let moved = false;
      let drop:
        { group: EditorGroup; zone: DropZone } | { strip: EditorGroup; index: number } | null =
        null;

      // The same compass the tool panes use: a code editor tab arranges against the other
      // code editor tabs with the identical gesture (developer, 2026-08-06). The editor is
      // a contained unit, so the compass only ever appears over the editor's own groups -
      // a module tab never leaves the editor area, and a tool pane never enters it.
      const compass = new DragCompass();
      let rafId = 0;
      let pendingX = startX;
      let pendingY = startY;
      let hasPendingMove = false;
      let dragEnded = false;

      const applyFrame = (): void => {
        rafId = 0;
        if (dragEnded || !moved) {
          return;
        }
        hasPendingMove = false;
        // A group is offered only what it can honour. Over the tab's OWN group, centre is
        // where it already is, and a split is impossible when it is the only tab - the tab
        // would leave the group and dissolve it, which is the same picture one splitter
        // wider. Showing a zone that does nothing is a promise the drop cannot keep, and it
        // reads as a bug from outside (developer, 2026-08-06).
        drop = this.landingAt(pendingX, pendingY, compass, { strip, tab, group }, (candidate) =>
          candidate !== group ? ALL_ZONES : group.tabs.length > 1 ? EDGE_ZONES : [],
        );
      };

      const move = (during: PointerEvent): void => {
        if (during.pointerId !== pointerId) {
          return;
        }
        if ((during.buttons & 1) === 0) {
          drop = null;
          end(new Event("pointercancel"));
          return;
        }
        if (
          !moved &&
          Math.abs(during.clientX - startX) < 5 &&
          Math.abs(during.clientY - startY) < 5
        ) {
          return;
        }

        if (!moved) {
          moved = true;
          this.dragSuppressesClick = true;
          tab.classList.add("dragging");
          compass.begin(() => {
            drop = null;
            end();
          });

          try {
            tab.setPointerCapture(pointerId);
          } catch {
            // A pointer that has already gone cannot be captured; the window listeners
            // still finish the drag.
          }
        }

        pendingX = during.clientX;
        pendingY = during.clientY;
        hasPendingMove = true;
        applyFrame();
      };

      const onBlur = (): void => {
        drop = null;
        end(new Event("pointercancel"));
      };

      const end = (ended?: Event): void => {
        if (ended instanceof PointerEvent && ended.pointerId !== pointerId) {
          return;
        }
        if (dragEnded) {
          return;
        }
        if (rafId !== 0) {
          window.cancelAnimationFrame(rafId);
          rafId = 0;
        }
        if (ended?.type !== "pointercancel" && moved && hasPendingMove) {
          if (ended instanceof PointerEvent) {
            pendingX = ended.clientX;
            pendingY = ended.clientY;
          }
          applyFrame();
        }
        dragEnded = true;
        if (this.activeDragEnd === onBlur) {
          this.activeDragEnd = null;
        }
        window.removeEventListener("pointermove", move);
        window.removeEventListener("pointerup", end);
        window.removeEventListener("pointercancel", end);
        window.removeEventListener("blur", onBlur);
        try {
          if (tab.hasPointerCapture(pointerId)) {
            tab.releasePointerCapture(pointerId);
          }
        } catch {
          // Capture already released or never acquired.
        }
        tab.classList.remove("dragging");
        compass.end();
        this.clearDropIndicator();

        if (!moved) {
          return;
        }

        if (ended?.type === "pointercancel") {
          drop = null;
          group.redrawTabs();
          setTimeout(() => {
            this.dragSuppressesClick = false;
          }, 0);
          return;
        }

        const landing = drop;
        drop = null;

        if (!this.groups.includes(group)) {
          // Source group was dissolved while dragging; nothing left to move.
        } else if (landing && "strip" in landing) {
          if (!this.groups.includes(landing.strip)) {
            group.redrawTabs();
          } else if (landing.strip === group) {
            // The DOM already shows the new order; adopt it as the truth. Each tab once: a
            // strip redrawn mid-drag (a count or a dirty mark changing) holds a fresh element
            // for the dragged tab beside the one being dragged, and adopting both left the
            // group holding the tab twice.
            const seen = new Set<Tab>();
            const order = [...strip.querySelectorAll<HTMLElement>("[data-module]")]
              .filter((element) => !!element.dataset.module)
              .map((element) => {
                const key = docKeyOf(
                  element.dataset.module!,
                  element.dataset.project || null,
                  element.dataset.face || null,
                );
                return group.tabs.find(
                  (t) => docKeyOf(t.id.module, t.id.project, t.id.face) === key,
                )!;
              })
              .filter((one) => Boolean(one) && !seen.has(one) && Boolean(seen.add(one)));
            // And none lost: a tab the strip does not show keeps its place at the end.
            group.tabs = [...order, ...group.tabs.filter((one) => !seen.has(one))];
            group.redrawTabs();
          } else {
            this.moveTab(id, group, { group: landing.strip, index: landing.index });
          }
        } else if (landing && "group" in landing) {
          if (!this.groups.includes(landing.group)) {
            group.redrawTabs();
          } else if (landing.zone === "center") {
            if (landing.group !== group) {
              this.moveTab(id, group, { group: landing.group });
            }
          } else {
            this.moveTab(id, group, { split: { of: landing.group, direction: landing.zone } });
          }
        } else {
          // A drag that landed nowhere puts the strip back the way the tabs say it is. Drawn
          // again outright: the drag moved the element without changing anything the strip's
          // own key is built from, so an ordinary render saw nothing to do.
          group.redrawTabs();
        }

        // Cleared after the click this drag produces has already been ignored.
        setTimeout(() => {
          this.dragSuppressesClick = false;
        }, 0);
      };

      this.activeDragEnd = onBlur;
      window.addEventListener("pointermove", move);
      window.addEventListener("pointerup", end);
      // The host steals focus mid-press on all sorts of occasions, and an interrupted
      // pointer stream ends in pointercancel or window blur, never pointerup.
      window.addEventListener("pointercancel", end);
      window.addEventListener("blur", onBlur);
    });
  }

  /** The tab the dragged one should sit before at this pointer position, or null for the end. */
  private tabAfter(
    strip: HTMLElement,
    x: number,
    dragging: HTMLElement | null,
    prequeriedTabs?: readonly HTMLElement[],
  ): HTMLElement | null {
    const candidates = prequeriedTabs ?? strip.querySelectorAll<HTMLElement>(".tab");
    for (const tab of candidates) {
      if (tab === dragging) {
        continue;
      }

      const box = tab.getBoundingClientRect();
      if (x < box.left + box.width / 2) {
        return tab;
      }
    }

    return null;
  }
}
