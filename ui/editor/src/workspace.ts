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
 */

import type * as monaco from "monaco-editor/editor/editor.api.js";
import { badgeTypeForSeverity, mergeProblemBadgeType, type ProblemBadgeSummary } from "./badges.js";
import type { CodeBar } from "./codebar.js";
import { groupHolding, splitBeside } from "./docktree.js";
import {
  docKeyOf,
  isDesignFace,
  isHistoryFace,
  isPowerQueryFace,
  type DocumentId,
  type DocumentStore,
} from "./documents.js";
import type { DropZone } from "./dragcompass.js";
import { uiT } from "./i18n.js";
import "./i18nCatalog.js";
import type { PqCodeBar } from "./powerquery/pqbar.js";
import { readUiPreference, watchUiPreference, writeUiPreference } from "./preferences.js";
import { WorkspaceDragController } from "./workspace/dragdrop.js";
import { EditorGroup } from "./workspace/editorgroup.js";
import {
  buildLayoutDom,
  parseStoredGeometry,
  pruneGroups,
  serializeGeometry,
} from "./workspace/geometry.js";
import {
  labelOf,
  leafOf,
  type DocumentDragHooks,
  type LayoutNode,
  type StoredGroupGeometry,
  type WorkspaceHandlers,
  type WorkspaceSnapshot,
} from "./workspace/types.js";

export type { WorkspaceSnapshot } from "./workspace/types.js";

export class Workspace {
  readonly handlers: WorkspaceHandlers;
  readonly documents: DocumentStore;

  private readonly area: HTMLElement;
  private readonly emptyView: HTMLElement;
  private readonly drag: WorkspaceDragController;

  private layout: LayoutNode;
  private groups: EditorGroup[] = [];
  private activeGroup: EditorGroup;

  /** Precomputed finding counts and highest severity per (project, module) and unscoped module for O(1) tab badges. */
  private findingsByScoped = new Map<string, ProblemBadgeSummary>();
  private findingsUnscoped = new Map<string, ProblemBadgeSummary>();
  private vbaFindings: {
    module: string;
    project?: string | null;
    severity?: "error" | "warning" | "info" | "hint";
  }[] = [];
  private codeStyleFindings: {
    module: string;
    project?: string | null;
    severity?: "error" | "warning" | "info" | "hint";
  }[] = [];

  /** How many open tabs share each lowercased module name, across every group. */
  openNameCounts = new Map<string, number>();
  openPqNameCounts = new Map<string, number>();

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

    this.drag = new WorkspaceDragController({
      handlers: this.handlers,
      getGroups: () => this.groups,
      selectTab: (id, group) => this.selectTab(id, group),
      closeTab: (id, action) => this.closeTab(id, action),
      hasClosedTab: () => this.hasClosedTab(),
      popClosedTab: () => this.popClosedTab(),
      moveTab: (id, from, destination) => this.moveTab(id, from, destination),
      splitLeaf: (of, zone) => this.splitLeaf(of, zone),
      dissolveEmptyGroups: () => this.dissolveEmptyGroups(),
      setActiveGroup: (group) => {
        this.activeGroup = group;
        this.markActiveGroup();
      },
    });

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
    writeUiPreference("editorGroups", serializeGeometry(this.layout, this.activeGroup));
  }

  private restoreGeometry(raw: string): void {
    try {
      const parsed = parseStoredGeometry(raw);
      if (!parsed) {
        return;
      }
      const { tree, active } = parsed;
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
      this.layout = build(tree);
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
      group.redrawTabs();
    }
    for (const splitter of this.area.querySelectorAll<HTMLElement>(".group-splitter")) {
      splitter.setAttribute("aria-label", uiT("ui.vbide.tabs.resizeGroupsAria"));
    }
  }

  /**
   * What the strip would say, as data. For the xlide api's `ui` route.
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
      if (id.face) {
        continue;
      }
      const lower = id.module.toLowerCase();
      this.openNameCounts.set(lower, (this.openNameCounts.get(lower) ?? 0) + 1);
    }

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
        const placement = this.drag.getPlacement();
        const hint =
          placement !== null &&
          placement.key === docKeyOf(id.module, id.project, id.face) &&
          this.groups.includes(placement.group)
            ? placement
            : null;

        if (hint) {
          hint.group.tabs.splice(Math.min(hint.index, hint.group.tabs.length), 0, {
            id,
            dirty: initialDirty,
          });
          this.drag.clearPlacement(false);
        } else {
          this.activeGroup.tabs.push({ id, dirty: initialDirty });
        }
      }
    });

    for (const group of this.groups) {
      if (group.tabs.length > 0) {
        group.reserved = false;
      }
    }
    const stood = this.groups.length;
    this.dissolveEmptyGroups();

    if (this.groups.length < stood && this.groups.some((group) => group.tabs.length > 0)) {
      this.rememberGeometry();
    }

    this.setEmpty(open.length === 0);

    if (active) {
      this.reveal(active);
    }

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
  setFindings(
    findings: {
      module: string;
      project?: string | null;
      severity?: "error" | "warning" | "info" | "hint";
    }[],
  ): void {
    this.vbaFindings = findings;
    this.rebuildFindingCounts();
  }

  /** Replaces live Code Style info findings for tab problem badges (#673). */
  setCodeStyleFindings(
    findings: {
      module: string;
      project?: string | null;
      severity?: "error" | "warning" | "info" | "hint";
    }[],
  ): void {
    this.codeStyleFindings = findings;
    this.rebuildFindingCounts();
  }

  private rebuildFindingCounts(): void {
    this.findingsByScoped.clear();
    this.findingsUnscoped.clear();
    const accumulate = (
      list: readonly {
        module: string;
        project?: string | null;
        severity?: "error" | "warning" | "info" | "hint";
      }[],
    ): void => {
      for (const finding of list) {
        const moduleLower = finding.module.toLowerCase();
        const sev = badgeTypeForSeverity(finding.severity);
        if (finding.project == null) {
          const prev = this.findingsUnscoped.get(moduleLower);
          this.findingsUnscoped.set(moduleLower, {
            count: (prev?.count ?? 0) + 1,
            badgeType: mergeProblemBadgeType(prev?.badgeType, sev),
          });
        } else {
          const key = `${finding.project.toLowerCase()}\0${moduleLower}`;
          const prev = this.findingsByScoped.get(key);
          this.findingsByScoped.set(key, {
            count: (prev?.count ?? 0) + 1,
            badgeType: mergeProblemBadgeType(prev?.badgeType, sev),
          });
        }
      }
    };
    accumulate(this.vbaFindings);
    accumulate(this.codeStyleFindings);
    for (const group of this.groups) {
      group.renderTabs();
    }
  }

  /** Redraws any group whose tab strip changed (e.g. after Power Query problem counts change). */
  redrawTabs(): void {
    for (const group of this.groups) {
      group.renderTabs();
    }
  }

  /** Count and highest severity carried by a tab's badge. Non-code faces carry no code problem badge. */
  problemBadgeFor(id: DocumentId): ProblemBadgeSummary {
    if (isPowerQueryFace(id)) {
      const pqBadge = this.handlers.powerQueryProblemBadge?.(id);
      if (pqBadge) {
        return pqBadge;
      }
      return { count: this.handlers.powerQueryProblemCount?.(id) ?? 0, badgeType: "error" };
    }
    if (id.face) {
      return { count: 0, badgeType: "info" };
    }
    const moduleLower = id.module.toLowerCase();
    const scoped = this.findingsByScoped.get(`${(id.project ?? "").toLowerCase()}\0${moduleLower}`);
    const unscoped = this.findingsUnscoped.get(moduleLower);
    const count = (scoped?.count ?? 0) + (unscoped?.count ?? 0);
    if (count === 0) {
      return { count: 0, badgeType: "info" };
    }
    let badgeType = scoped?.badgeType;
    if (unscoped) {
      badgeType = mergeProblemBadgeType(badgeType, unscoped.badgeType);
    }
    return { count, badgeType: badgeType ?? "error" };
  }

  /** How many findings a tab's badge carries. Non-code faces carry no code problem badge. */
  problemCountFor(id: DocumentId): number {
    return this.problemBadgeFor(id).count;
  }

  /**
   * Makes the host-active document the visible tab of its group. The host's word outranks
   * every page-local choice.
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

  /** A document's text arrived. Any group that asked for it shows it. */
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

  /** Re-keys open tabs across all split groups when an unsaved project is saved under a new name (#658). */
  renameProject(oldProject: string, newProject: string): void {
    const oldLow = oldProject.trim().toLowerCase();
    const nextTrimmed = newProject.trim();
    const nextLow = nextTrimmed.toLowerCase();
    if (!oldLow || !nextLow || oldLow === nextLow) {
      return;
    }
    const renameList = (
      list: {
        module: string;
        project?: string | null;
        severity?: "error" | "warning" | "info" | "hint";
      }[],
    ) =>
      list.map((f) =>
        (f.project ?? "").toLowerCase() === oldLow ? { ...f, project: nextTrimmed } : f,
      );
    this.vbaFindings = renameList(this.vbaFindings);
    this.codeStyleFindings = renameList(this.codeStyleFindings);
    this.rebuildFindingCounts();
    for (const group of this.groups) {
      group.renameProject(oldProject, newProject);
    }
    this.announceActive();
    this.rememberGeometry();
  }

  /** Empties everything: the host said every pane is closed. */
  clear(): void {
    this.drag.clearPlacement(false);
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

  /** Whether the empty view is up. */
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

  /** The active group's active tab is asked to close. */
  closeActive(action?: string): void {
    const active = this.activeGroup.active;
    if (active) {
      this.closeTab(active, action);
    }
  }

  /** Picks a tab exactly as clicking it does, for anything driving the surface from outside. */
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
      this.moveTab(from.active, from, {
        split: { of: from, direction: direction === "right" ? "right" : "bottom" },
      });
    }
  }

  /* ------------------------------------------------------------------ layout tree */

  private render(): void {
    this.area.replaceChildren(
      buildLayoutDom(
        this.layout,
        () => this.handlers.layoutChanged(),
        () => this.rememberGeometry(),
      ),
    );
    this.markActiveGroup();

    for (const group of this.groups) {
      group.editor.layout();
      group.showCloser();
    }

    this.handlers.layoutChanged();
  }

  /** Closes an empty group the developer asked to be rid of. */
  closeEmptyGroup(group: EditorGroup): boolean {
    if (!group.closable() || !this.groups.includes(group)) {
      return false;
    }

    group.reserved = false;
    this.dissolveEmptyGroups();
    this.rememberGeometry();
    this.activeGroup.editor.focus();
    return true;
  }

  /** Closes the nth empty group that may be closed, for the xlide api. False when there is none. */
  closeEmptyGroupAt(index: number): boolean {
    const group = this.groups.filter((one) => one.closable())[index];
    return group ? this.closeEmptyGroup(group) : false;
  }

  /** Replaces a leaf with a split holding it and a new group; returns the new group. */
  private splitLeaf(of: EditorGroup, zone: Exclude<DropZone, "center">): EditorGroup {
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
    const placementGroup = this.drag.getPlacement()?.group;
    const spared = (group: EditorGroup): boolean =>
      group.reserved || group === placementGroup || group.pending !== null;

    const empty = this.groups.filter((group) => group.tabs.length === 0 && !spared(group));
    if (empty.length === 0 || this.groups.length === 1) {
      return;
    }

    const keep = this.groups.filter((group) => group.tabs.length > 0 || spared(group));
    const survivors = keep.length > 0 ? keep : [this.groups[0]!];

    this.layout = pruneGroups(this.layout, survivors);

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
    const carried = from.viewStateOf(id);
    const wasActive = from.remove(id);
    target.adoptViewState(id, carried);

    if (wasActive && from.tabs.length > 0 && from !== target && !from.promote()) {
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

  /* ------------------------------------------------------------------ drag & strip delegation */

  beginDocumentDrag(
    id: DocumentId,
    label: string,
    start: PointerEvent,
    hooks: DocumentDragHooks,
  ): void {
    this.drag.beginDocumentDrag(id, label, start, hooks);
  }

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
    this.drag.resumeDocumentDrag(id, label, clientX, clientY, hooks);
  }

  updateResumedDrag(clientX: number, clientY: number): void {
    this.drag.updateResumedDrag(clientX, clientY);
  }

  completeResumedDrag(clientX: number, clientY: number): void {
    this.drag.completeResumedDrag(clientX, clientY);
  }

  cancelResumedDrag(): void {
    this.drag.cancelResumedDrag();
  }

  installStrip(group: EditorGroup): void {
    this.drag.installStrip(group);
  }
}
