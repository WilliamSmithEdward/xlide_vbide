import type * as monaco from "monaco-editor/editor/editor.api.js";
import type { ProblemBadgeSummary } from "../badges.js";
import type { CodeBar } from "../codebar.js";
import type { TreeGroup, TreeNode } from "../docktree.js";
import {
  isDesignFace,
  isHistoryFace,
  isPowerQueryFace,
  historyShortOf,
  type DocumentId,
  type DocumentStore,
} from "../documents.js";
import type { DropZone } from "../dragcompass.js";
import type { PqCodeBar } from "../powerquery/pqbar.js";
import type { EditorGroup } from "./editorgroup.js";

export interface WorkspaceHandlers {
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
  /** Problem count and highest severity badge for a Power Query tab. */
  powerQueryProblemBadge?(id: DocumentId): ProblemBadgeSummary | null;
  /** Initial / current page-owned dirty state for non-code faces (e.g. Power Query drafts). */
  isFaceDirty?(id: DocumentId): boolean;
  /** Returns false to skip a closed tab whose underlying query or module no longer exists. */
  canReopenTab?(id: DocumentId): boolean;
  /** Hides diagnostic problem count badges on editor tabs via the badge context menu (#470). */
  hideTabProblemBadges?(): void;
  /** Re-enables diagnostic problem count badges on editor tabs when hidden. */
  showTabProblemBadges?(): void;
}

/** How far one arrow key moves a splitter. */
export const KEYBOARD_STEP = 24;

/** No group may be squeezed below this many pixels on its split axis. */
export const MIN_GROUP_SIZE = 120;

/**
 * The editor area's split tree IS docktree's tree, with an EditorGroup as the payload - the
 * tested algebra, not a third transcription of it. A leaf is a TreeGroup holding exactly one
 * EditorGroup (the group manages its own tabs internally), which is what lets prune and
 * splitBeside apply unchanged.
 */
export type LayoutNode = TreeNode<EditorGroup>;

export type StoredGroupGeometry =
  | { kind: "group" }
  | {
      kind: "split";
      direction: "row" | "column";
      children: StoredGroupGeometry[];
      sizes: number[];
    };

/** One tab as a group holds it. */
export interface Tab {
  id: DocumentId;
  dirty: boolean;
}

/** One tab as the xlide api reports it: what it holds, and what the strip draws for it. */
export interface TabSnapshot {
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

export interface GroupSnapshot {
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

export interface EditorGroupHost {
  readonly handlers: WorkspaceHandlers;
  readonly documents: DocumentStore;
  readonly openNameCounts: Map<string, number>;
  readonly openPqNameCounts: Map<string, number>;
  groupCount(): number;
  problemCountFor(id: DocumentId): number;
  problemBadgeFor(id: DocumentId): ProblemBadgeSummary;
  closeEmptyGroup(group: EditorGroup): boolean;
  groupFocused(group: EditorGroup): void;
  installStrip(group: EditorGroup): void;
}

export interface DocumentDragHooks {
  open: () => void;
  became?: () => void;
  leftWindow?: (options: { shiftKey: boolean }) => void;
  customTarget?: {
    hover: (x: number, y: number) => string | null;
    drop: () => boolean;
    clear: () => void;
  };
}

export type DropLanding =
  { strip: EditorGroup; index: number } | { group: EditorGroup; zone: DropZone };

export interface PlacementHint {
  key: string;
  group: EditorGroup;
  index: number;
}

/** What the strip and the api call a tab: the face said the same way in both places. */
export function labelOf(id: DocumentId): string {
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

/** The leaf shape: one editor group riding docktree's group node. */
export function leafOf(group: EditorGroup): TreeGroup<EditorGroup> {
  return { kind: "group", tabs: [group], active: group };
}
