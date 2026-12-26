import { prune, resizeAt, type TreeSplit } from "../docktree.js";
import { uiT } from "../i18n.js";
import "../i18nCatalog.js";
import { installSplitterDrag } from "../livedrag.js";
import type { EditorGroup } from "./editorgroup.js";
import {
  KEYBOARD_STEP,
  MIN_GROUP_SIZE,
  leafOf,
  type LayoutNode,
  type StoredGroupGeometry,
} from "./types.js";
import { sf } from "../sf.js";

export function serializeGeometry(layout: LayoutNode, activeGroup: EditorGroup): string {
  let active = 0;
  let index = 0;
  const shape = (node: LayoutNode): StoredGroupGeometry => {
    if (node.kind === "group") {
      if (node.tabs[0] === activeGroup) {
        active = index;
      }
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
  const tree = shape(layout);
  return JSON.stringify({ tree, active });
}

export function parseStoredGeometry(
  raw: string,
): { tree: StoredGroupGeometry; active: number } | null {
  const saved = JSON.parse(raw) as { tree: StoredGroupGeometry; active: number };
  let leaves = 0;
  const valid = (node: StoredGroupGeometry, depth: number): boolean => {
    if (!node || depth > 16) {
      return false;
    }
    if (node.kind === "group") {
      return ++leaves <= 32;
    }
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
  if (!valid(saved.tree, 0) || leaves === 0) {
    return null;
  }
  const active = Number.isInteger(saved.active)
    ? Math.max(0, Math.min(leaves - 1, saved.active))
    : 0;
  return { tree: saved.tree, active };
}

export function pruneGroups(layout: LayoutNode, survivors: readonly EditorGroup[]): LayoutNode {
  const filterLeaves = (node: LayoutNode): LayoutNode => {
    if (node.kind === "group") {
      const tabs = node.tabs.filter((group) => survivors.includes(group));
      return { kind: "group", tabs, active: tabs[0] ?? node.active };
    }

    return { ...node, children: node.children.map((child) => filterLeaves(child)) };
  };

  return prune(filterLeaves(layout)) ?? leafOf(survivors[0]!);
}

export function buildLayoutDom(
  node: LayoutNode,
  onLayoutChanged: () => void,
  onRememberGeometry: () => void,
): HTMLElement {
  if (node.kind === "group") {
    return node.tabs[0]!.root;
  }

  const container = document.createElement("div");
  // split-row, not row: the Problems panel's generic .row rule would reach a bare class.
  container.className = `group-split split-${node.direction}`;

  node.children.forEach((child, index) => {
    if (index > 0) {
      container.appendChild(
        buildSplitter(node, index, container, onLayoutChanged, onRememberGeometry),
      );
    }

    const cell = document.createElement("div");
    cell.className = "group-cell";
    cell.style.flex = `${node.sizes[index] ?? 1} 1 0`;
    cell.appendChild(buildLayoutDom(child, onLayoutChanged, onRememberGeometry));
    container.appendChild(cell);
  });

  return container;
}

/**
 * The draggable divider before child `index` of a split. Keyboard-operable, like every
 * splitter here. The container it measures is the div its own render pass built - handed
 * in rather than kept on the node, because the tree is docktree's pure shape now.
 */
function buildSplitter(
  node: TreeSplit<EditorGroup>,
  index: number,
  container: HTMLElement,
  onLayoutChanged: () => void,
  onRememberGeometry: () => void,
): HTMLElement {
  const splitter = document.createElement("div");
  splitter.className = `group-splitter split-${node.direction}`;
  splitter.dataset.sf =
    node.direction === "row"
      ? sf("xl-splitter", "vertical", "thin")
      : sf("xl-splitter", "horizontal", "thin");
  splitter.setAttribute("role", "separator");
  splitter.setAttribute("aria-orientation", node.direction === "row" ? "vertical" : "horizontal");
  splitter.setAttribute("aria-label", uiT("ui.vbide.tabs.resizeGroupsAria"));
  splitter.tabIndex = 0;

  const apply = (deltaPixels: number): void => {
    const total = node.direction === "row" ? container.clientWidth : container.clientHeight;
    if (total <= 0) {
      return;
    }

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
    settle: onLayoutChanged,
    persist: onRememberGeometry,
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
      onLayoutChanged();
      onRememberGeometry();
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
      onLayoutChanged();
      onRememberGeometry();
    }
  });

  return splitter;
}
