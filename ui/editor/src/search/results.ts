import type * as monaco from "monaco-editor/editor/editor.api.js";
import { showContextMenu } from "../contextmenu.js";
import { uiT } from "../i18n.js";
import "../i18nCatalog.js";
import { expandReplacement, isValidPattern } from "../searchreplace.js";
import { sfSlot } from "../sf.js";
import { createSearchNote } from "./dom.js";
import type { DeletePreviewTarget, RenderedMatchItem, ScopedPayload } from "./types.js";

export function resolveActiveModuleLabel(
  model: monaco.editor.ITextModel | null,
  activeModuleName?: () => string,
): string {
  const explicit = activeModuleName?.().trim();
  if (explicit) {
    return explicit;
  }
  const rawSeg = decodeURIComponent(model?.uri.path.split("/").pop() ?? "");
  const cleaned = rawSeg.replace(/\.(?:vba|pq|bas|cls|frm)$/i, "").trim();
  return cleaned || uiT("ui.vbide.search.scopeModule");
}

export function extractHitSlice(rawLine: string, col1Based: number, length: number): string {
  const start = Math.max(0, col1Based - 1);
  const end = Math.min(rawLine.length, start + Math.max(0, length));
  return rawLine.slice(start, end);
}

export function buildPreviewMatcher(
  query: string,
  regex: boolean,
  matchCase: boolean,
): RegExp | null {
  if (!regex || !isValidPattern(query)) {
    return null;
  }
  try {
    return new RegExp(query, matchCase ? "gmu" : "gimu");
  } catch {
    return null;
  }
}

export function previewReplacementForMatch(
  rawLine: string,
  col1Based: number,
  length: number,
  replacement: string,
  regex: boolean,
  preserveCase: boolean,
  regexMatcher: RegExp | null,
): string {
  const hitSlice = extractHitSlice(rawLine, col1Based, length);
  if (!regex) {
    return expandReplacement(replacement, [hitSlice], false, preserveCase);
  }
  const startOffset = Math.max(0, col1Based - 1);
  let groups: string[] = [hitSlice];
  let namedGroups: Readonly<Record<string, string | undefined>> | undefined;
  if (regexMatcher) {
    regexMatcher.lastIndex = startOffset;
    const execResult = regexMatcher.exec(rawLine);
    if (execResult && execResult.index === startOffset) {
      groups = [...execResult].map((g) => g ?? "");
      namedGroups = execResult.groups;
    }
  }
  return expandReplacement(replacement, groups, true, preserveCase, namedGroups);
}

/**
 * Maximum leading characters rendered before a match in a `Find All` preview row before
 * left-windowing with a leading ellipsis so right-hand matches on long lines remain visible (#644).
 */
export const PREVIEW_LEFT_WINDOW_THRESHOLD = 44;
export const PREVIEW_LEFT_CONTEXT_CHARS = 20;

export function renderPreviewLine(
  container: HTMLElement,
  rawLine: string,
  col1Based: number,
  length: number,
  replacementText: string | null,
): void {
  const leadingTrimmed = rawLine.length - rawLine.trimStart().length;
  const trimmed = rawLine.trim();
  const rawStart = Math.max(0, col1Based - 1);
  const rawEnd = Math.min(rawLine.length, rawStart + Math.max(0, length));
  const start = Math.max(0, Math.min(trimmed.length, rawStart - leadingTrimmed));
  const end = Math.max(start, Math.min(trimmed.length, rawEnd - leadingTrimmed));

  const hitVisibleInPreview = length === 0 ? rawStart <= rawLine.length : rawStart < rawLine.length;
  const leftWindowed = start > PREVIEW_LEFT_WINDOW_THRESHOLD;

  container.replaceChildren();
  if (leftWindowed) {
    container.title = trimmed;
    const prefixFrom = Math.max(0, start - PREVIEW_LEFT_CONTEXT_CHARS);
    container.appendChild(document.createTextNode(`\u2026${trimmed.slice(prefixFrom, start)}`));
  } else {
    container.removeAttribute?.("title");
    if (start > 0) {
      container.appendChild(document.createTextNode(trimmed.slice(0, start)));
    }
  }

  if (replacementText !== null && hitVisibleInPreview) {
    if (end > start) {
      const del = document.createElement("span");
      del.className = "search-hit search-hit-del";
      del.textContent = trimmed.slice(start, end);
      container.appendChild(del);
    }
    if (replacementText.length > 0) {
      const ins = document.createElement("span");
      ins.className = "search-hit-ins";
      ins.textContent = replacementText.replace(/\r?\n/g, "\u21b5");
      container.appendChild(ins);
    }
  } else if (end > start) {
    const mark = document.createElement("mark");
    mark.className = "search-hit";
    mark.textContent = trimmed.slice(start, end);
    container.appendChild(mark);
  }

  if (end < trimmed.length) {
    container.appendChild(document.createTextNode(trimmed.slice(end)));
  }

  if (container.childNodes.length === 0) {
    container.textContent = trimmed;
  }
}

export interface SearchGroupHandlers {
  readonly showReplaceAction?: boolean | undefined;
  readonly onReplaceGroup?:
    ((project: string | null | undefined, module: string) => void) | undefined;
  readonly onDismissGroup?:
    ((project: string | null | undefined, module: string) => void) | undefined;
  readonly onPreviewDelete?: ((target: DeletePreviewTarget | null) => void) | undefined;
}

export function applyEmptyReplaceDeletePreview(
  resultsContainer: HTMLElement,
  target: DeletePreviewTarget | null,
  activeIndex: number,
): void {
  for (const prev of resultsContainer.querySelectorAll<HTMLElement>(
    "mark.search-hit.search-hit-del",
  )) {
    prev.classList.remove("search-hit-del");
  }
  if (!target || resultsContainer.hidden) {
    return;
  }
  if (target.kind === "all") {
    for (const mark of resultsContainer.querySelectorAll<HTMLElement>("mark.search-hit")) {
      mark.classList.add("search-hit-del");
    }
    return;
  }
  if (target.kind === "current" || target.kind === "row") {
    const idx = target.kind === "row" ? target.index : activeIndex;
    if (idx < 0) {
      return;
    }
    const mark = resultsContainer.querySelector<HTMLElement>(
      `.search-row[data-match-index="${idx}"] mark.search-hit`,
    );
    mark?.classList.add("search-hit-del");
    return;
  }
  for (const mark of resultsContainer.querySelectorAll<HTMLElement>(
    `.search-row[data-group="${CSS.escape(target.groupKey)}"] mark.search-hit`,
  )) {
    mark.classList.add("search-hit-del");
  }
}

export function appendGroupedMatchResults(
  resultsContainer: HTMLElement,
  fragment: DocumentFragment,
  items: readonly RenderedMatchItem[],
  summaryText: string,
  copyAllLines?: () => string,
  groupHandlers?: SearchGroupHandlers,
): void {
  const grouped: {
    key: string;
    project: string | null | undefined;
    module: string;
    label: string;
    items: RenderedMatchItem[];
  }[] = [];
  const byKey = new Map<
    string,
    {
      key: string;
      project: string | null | undefined;
      module: string;
      label: string;
      items: RenderedMatchItem[];
    }
  >();
  for (const item of items) {
    const key = `${(item.project ?? "").toLowerCase()}|${item.module.toLowerCase()}`;
    let bucket = byKey.get(key);
    if (!bucket) {
      bucket = {
        key,
        project: item.project,
        module: item.module,
        label: item.project ? `${item.module} - ${item.project}` : item.module,
        items: [],
      };
      byKey.set(key, bucket);
      grouped.push(bucket);
    }
    bucket.items.push(item);
  }

  const summaryBar = createSearchNote(summaryText);
  let toggleAllBtn: HTMLButtonElement | null = null;
  const syncToggleAll = (): void => {
    if (!toggleAllBtn) {
      return;
    }
    const headers = [...resultsContainer.querySelectorAll<HTMLElement>(".search-group")];
    const anyOpen = headers.some((h) => h.getAttribute("aria-expanded") !== "false");
    toggleAllBtn.textContent = anyOpen
      ? uiT("ui.vbide.outline.collapseAll")
      : uiT("ui.vbide.outline.expandAll");
  };
  if (grouped.length > 1) {
    const toggleAll = document.createElement("button");
    toggleAllBtn = toggleAll;
    toggleAll.type = "button";
    toggleAll.className = "search-collapse-all";
    toggleAll.textContent = uiT("ui.vbide.outline.collapseAll");
    toggleAll.addEventListener("click", () => {
      const headers = [...resultsContainer.querySelectorAll<HTMLElement>(".search-group")];
      const anyOpen = headers.some((h) => h.getAttribute("aria-expanded") !== "false");
      for (const h of headers) {
        h.setAttribute("aria-expanded", anyOpen ? "false" : "true");
        const chev = h.querySelector(".search-group-chevron");
        if (chev) {
          chev.className = `search-group-chevron codicon codicon-chevron-${anyOpen ? "right" : "down"}`;
        }
      }
      for (const r of resultsContainer.querySelectorAll<HTMLElement>(".search-row")) {
        r.hidden = anyOpen;
      }
      syncToggleAll();
    });
    summaryBar.appendChild(toggleAll);
  }
  fragment.appendChild(summaryBar);

  const previewDelete = groupHandlers?.onPreviewDelete;

  for (const bucket of grouped) {
    const header = document.createElement("div");
    header.className = "search-group";
    header.tabIndex = 0;
    header.setAttribute("role", "button");
    header.dataset.group = bucket.key;
    header.setAttribute("aria-expanded", "true");

    const chevron = document.createElement("span");
    chevron.className = "search-group-chevron codicon codicon-chevron-down";
    chevron.setAttribute("aria-hidden", "true");
    const title = document.createElement("span");
    title.className = "search-group-name";
    title.textContent = bucket.label;
    header.append(chevron, title);

    const groupKey = bucket.key;
    const canReplaceGroup = Boolean(
      groupHandlers?.showReplaceAction && groupHandlers?.onReplaceGroup,
    );
    const canDismissGroup = Boolean(groupHandlers?.onDismissGroup);

    if (canReplaceGroup || canDismissGroup) {
      const groupActions = document.createElement("span");
      groupActions.className = "search-row-actions";

      if (canReplaceGroup && groupHandlers?.onReplaceGroup) {
        const replaceGroupBtn = document.createElement("button");
        replaceGroupBtn.type = "button";
        replaceGroupBtn.className = "search-widget-icon";
        replaceGroupBtn.dataset.sf = sfSlot("xl-search-widget", "@icon");
        replaceGroupBtn.dataset.searchGroupAct = "replace";
        const replaceAllTitle = uiT("ui.webviews.moduleSearch.replaceAll");
        replaceGroupBtn.title = replaceAllTitle;
        replaceGroupBtn.setAttribute("aria-label", replaceAllTitle);
        const glyph = document.createElement("span");
        glyph.className = "codicon codicon-replace-all";
        glyph.setAttribute("aria-hidden", "true");
        replaceGroupBtn.appendChild(glyph);
        const runGroupReplace = groupHandlers.onReplaceGroup;
        const bucketProj = bucket.project;
        const bucketMod = bucket.module;
        replaceGroupBtn.addEventListener("click", (event) => {
          event.stopPropagation();
          previewDelete?.(null);
          runGroupReplace(bucketProj, bucketMod);
        });
        if (previewDelete) {
          const target: DeletePreviewTarget = { kind: "group", groupKey };
          replaceGroupBtn.addEventListener("pointerenter", () => previewDelete(target));
          replaceGroupBtn.addEventListener("focusin", () => previewDelete(target));
          replaceGroupBtn.addEventListener("pointerleave", () => previewDelete(null));
          replaceGroupBtn.addEventListener("focusout", () => previewDelete(null));
        }
        groupActions.appendChild(replaceGroupBtn);
      }

      if (canDismissGroup && groupHandlers?.onDismissGroup) {
        const dismissGroupBtn = document.createElement("button");
        dismissGroupBtn.type = "button";
        dismissGroupBtn.className = "search-widget-icon";
        dismissGroupBtn.dataset.sf = sfSlot("xl-search-widget", "@icon");
        dismissGroupBtn.dataset.searchGroupAct = "dismiss";
        const dismissTitle = uiT("ui.vbide.settings.ignored.remove");
        dismissGroupBtn.title = dismissTitle;
        dismissGroupBtn.setAttribute("aria-label", dismissTitle);
        const glyph = document.createElement("span");
        glyph.className = "codicon codicon-close";
        glyph.setAttribute("aria-hidden", "true");
        dismissGroupBtn.appendChild(glyph);
        const runGroupDismiss = groupHandlers.onDismissGroup;
        const bucketProj = bucket.project;
        const bucketMod = bucket.module;
        dismissGroupBtn.addEventListener("click", (event) => {
          event.stopPropagation();
          runGroupDismiss(bucketProj, bucketMod);
        });
        groupActions.appendChild(dismissGroupBtn);
      }

      header.appendChild(groupActions);
    }

    const badge = document.createElement("span");
    badge.className = "search-group-count";
    badge.textContent = String(bucket.items.length);
    header.appendChild(badge);

    const toggleGroup = (): void => {
      const expanded = header.getAttribute("aria-expanded") !== "false";
      header.setAttribute("aria-expanded", expanded ? "false" : "true");
      chevron.className = `search-group-chevron codicon codicon-chevron-${expanded ? "right" : "down"}`;
      for (const r of resultsContainer.querySelectorAll<HTMLElement>(
        `.search-row[data-group="${CSS.escape(groupKey)}"]`,
      )) {
        r.hidden = expanded;
      }
      syncToggleAll();
    };
    header.addEventListener("click", (event) => {
      if ((event.target as Element | null)?.closest?.(".search-row-actions")) {
        return;
      }
      toggleGroup();
    });
    header.addEventListener("keydown", (event) => {
      if ((event.key === "Enter" || event.key === " ") && event.target === header) {
        event.preventDefault();
        toggleGroup();
      }
    });
    fragment.appendChild(header);

    for (const item of bucket.items) {
      const row = document.createElement("div");
      row.className = item.active ? "search-row active" : "search-row";
      row.tabIndex = 0;
      row.dataset.group = groupKey;
      row.dataset.matchIndex = String(item.index);
      row.dataset.copyLine = item.preview.trim();
      row.dataset.copyLocation = `${item.module}:${item.line}`;
      row.setAttribute("role", "listitem");
      if (item.active) {
        row.setAttribute("aria-current", "true");
      }

      const where = document.createElement("span");
      where.className = "search-line";
      where.textContent = String(item.line);
      row.appendChild(where);

      const preview = document.createElement("span");
      preview.className = "search-preview";
      renderPreviewLine(preview, item.preview, item.column, item.length, item.replacementText);
      row.appendChild(preview);

      if (item.onReplace || item.onDismiss) {
        const actions = document.createElement("span");
        actions.className = "search-row-actions";

        if (item.onReplace) {
          const replaceBtn = document.createElement("button");
          replaceBtn.type = "button";
          replaceBtn.className = "search-widget-icon";
          replaceBtn.dataset.sf = sfSlot("xl-search-widget", "@icon");
          replaceBtn.dataset.searchAct = "replace";
          const replaceTitle = uiT("ui.webviews.moduleSearch.replaceOne");
          replaceBtn.title = replaceTitle;
          replaceBtn.setAttribute("aria-label", replaceTitle);
          const glyph = document.createElement("span");
          glyph.className = "codicon codicon-replace";
          glyph.setAttribute("aria-hidden", "true");
          replaceBtn.appendChild(glyph);
          const runReplace = item.onReplace;
          const rowIndex = item.index;
          replaceBtn.addEventListener("click", (event) => {
            event.stopPropagation();
            previewDelete?.(null);
            runReplace();
          });
          if (previewDelete) {
            const target: DeletePreviewTarget = { kind: "row", index: rowIndex };
            replaceBtn.addEventListener("pointerenter", () => previewDelete(target));
            replaceBtn.addEventListener("focusin", () => previewDelete(target));
            replaceBtn.addEventListener("pointerleave", () => previewDelete(null));
            replaceBtn.addEventListener("focusout", () => previewDelete(null));
          }
          actions.appendChild(replaceBtn);
        }

        if (item.onDismiss) {
          const dismissBtn = document.createElement("button");
          dismissBtn.type = "button";
          dismissBtn.className = "search-widget-icon";
          dismissBtn.dataset.sf = sfSlot("xl-search-widget", "@icon");
          dismissBtn.dataset.searchAct = "dismiss";
          const dismissTitle = uiT("ui.vbide.settings.ignored.remove");
          dismissBtn.title = dismissTitle;
          dismissBtn.setAttribute("aria-label", dismissTitle);
          const glyph = document.createElement("span");
          glyph.className = "codicon codicon-close";
          glyph.setAttribute("aria-hidden", "true");
          dismissBtn.appendChild(glyph);
          const runDismiss = item.onDismiss;
          dismissBtn.addEventListener("click", (event) => {
            event.stopPropagation();
            runDismiss();
          });
          actions.appendChild(dismissBtn);
        }

        row.appendChild(actions);
      }

      row.addEventListener("click", (event) => {
        if ((event.target as Element | null)?.closest?.(".search-row-actions")) {
          return;
        }
        item.onActivate();
      });
      row.addEventListener("keydown", (event) => {
        if ((event.key === "Enter" || event.key === " ") && event.target === row) {
          event.preventDefault();
          item.onActivate();
        }
      });
      row.addEventListener("contextmenu", (event) => {
        event.preventDefault();
        showContextMenu(event.clientX, event.clientY, [
          {
            label: uiT("ui.vbide.common.copyLine"),
            run: () => {
              void navigator.clipboard?.writeText(item.preview.trim()).catch(() => {});
            },
          },
          {
            label: uiT("ui.vbide.search.copyModuleLine"),
            run: () => {
              void navigator.clipboard?.writeText(`${item.module}:${item.line}`).catch(() => {});
            },
          },
          {},
          {
            label: uiT("ui.vbide.search.copyAllMatches"),
            run: () => {
              const all = copyAllLines
                ? copyAllLines()
                : items.map((m) => `${m.module} (${m.line}): ${m.preview.trim()}`).join("\n");
              void navigator.clipboard?.writeText(all).catch(() => {});
            },
          },
        ]);
      });

      fragment.appendChild(row);
    }
  }
}

export function syncActiveResultRow(
  resultsContainer: HTMLElement,
  activeIndex: number,
  scroll = false,
): void {
  if (resultsContainer.hidden) {
    return;
  }
  const rows = [...resultsContainer.querySelectorAll<HTMLElement>(".search-row")];
  let activeRow: HTMLElement | null = null;
  for (const row of rows) {
    const isCurrent = Number(row.dataset.matchIndex) === activeIndex && activeIndex >= 0;
    row.classList.toggle("active", isCurrent);
    if (isCurrent) {
      row.setAttribute("aria-current", "true");
      activeRow = row;
    } else {
      row.removeAttribute("aria-current");
    }
  }
  if (scroll && activeRow) {
    if (activeRow.hidden && activeRow.dataset.group) {
      const groupKey = activeRow.dataset.group;
      const header = resultsContainer.querySelector<HTMLElement>(
        `.search-group[data-group="${CSS.escape(groupKey)}"]`,
      );
      if (header && header.getAttribute("aria-expanded") === "false") {
        header.click();
      }
    }
    activeRow.scrollIntoView?.({ block: "nearest" });
  }
}

export function renderScopedPayloadToContainer(
  resultsContainer: HTMLElement,
  payload: ScopedPayload,
  params: {
    previewReplace: boolean;
    showReplaceAction?: boolean;
    currentIndex?: number;
    query: string;
    replacement: string;
    regex: boolean;
    matchCase: boolean;
    preserveCase: boolean;
    navigate: (
      module: string,
      line: number,
      column: number,
      selectLine: boolean,
      project?: string,
      endColumn?: number,
    ) => void;
    onActivateIndex?: (index: number) => void;
    onReplaceIndex?: (index: number) => void;
    onDismissIndex?: (index: number) => void;
    onReplaceGroup?: (project: string | null | undefined, module: string) => void;
    onDismissGroup?: (project: string | null | undefined, module: string) => void;
    onPreviewDelete?: (target: DeletePreviewTarget | null) => void;
  },
): void {
  const scrollTop = resultsContainer.scrollTop;
  const { matches, truncated, replaced, invalid } = payload;
  resultsContainer.hidden = false;

  if (invalid) {
    resultsContainer.replaceChildren(createSearchNote(uiT("ui.vbide.search.runawayNote")));
    return;
  }

  const fragment = document.createDocumentFragment();

  if (replaced > 0) {
    fragment.appendChild(
      createSearchNote(
        replaced === 1
          ? uiT("ui.vbide.search.replacedOne")
          : uiT("ui.vbide.search.replacedMany", { count: replaced }),
      ),
    );
  }

  if (matches.length === 0) {
    fragment.appendChild(
      createSearchNote(
        replaced > 0 && truncated
          ? uiT("ui.vbide.search.moreMatchesRemain")
          : replaced > 0
            ? uiT("ui.vbide.search.noMatchesRemain")
            : uiT("ui.vbide.search.noMatches"),
      ),
    );
    resultsContainer.replaceChildren(fragment);
    return;
  }

  const singleLineMatcher = params.previewReplace
    ? buildPreviewMatcher(params.query, params.regex, params.matchCase)
    : null;
  const activeIdx = params.currentIndex ?? -1;
  const items: RenderedMatchItem[] = matches.map((match, index) => ({
    index,
    active: index === activeIdx,
    module: match.module,
    project: match.project,
    line: match.line,
    column: match.column,
    length: match.length,
    preview: match.preview,
    replacementText: params.previewReplace
      ? previewReplacementForMatch(
          match.preview,
          match.column,
          match.length,
          params.replacement,
          params.regex,
          params.preserveCase,
          singleLineMatcher,
        )
      : null,
    onActivate: () => {
      if (params.onActivateIndex) {
        params.onActivateIndex(index);
        return;
      }
      const endColumn = match.length > 0 ? match.column + match.length : undefined;
      params.navigate(
        match.module,
        match.line,
        match.column,
        false,
        match.project ?? undefined,
        endColumn,
      );
    },
    ...(params.showReplaceAction && params.onReplaceIndex
      ? { onReplace: () => params.onReplaceIndex!(index) }
      : {}),
    ...(params.onDismissIndex ? { onDismiss: () => params.onDismissIndex!(index) } : {}),
  }));

  const summaryText = truncated
    ? uiT("ui.vbide.search.matchCountTruncated", { count: matches.length })
    : matches.length === 1
      ? uiT("ui.vbide.search.matchCountOne")
      : uiT("ui.vbide.search.matchCountMany", { count: matches.length });
  appendGroupedMatchResults(resultsContainer, fragment, items, summaryText, undefined, {
    showReplaceAction: params.showReplaceAction,
    onReplaceGroup: params.onReplaceGroup,
    onDismissGroup: params.onDismissGroup,
    onPreviewDelete: params.onPreviewDelete,
  });
  resultsContainer.replaceChildren(fragment);
  if (scrollTop !== 0) {
    resultsContainer.scrollTop = scrollTop;
  }
}

export function renderLocalResultsToContainer(
  resultsContainer: HTMLElement,
  params: {
    model: monaco.editor.ITextModel | null;
    moduleName: string;
    matches: readonly monaco.editor.FindMatch[];
    currentIndex?: number;
    emptySelectionScope: boolean;
    invalidPattern: boolean;
    runawayPattern: boolean;
    previewReplace: boolean;
    showReplaceAction?: boolean;
    query: string;
    regex: boolean;
    matchCase: boolean;
    replacementFor: (
      match: monaco.editor.FindMatch | undefined,
      prebuiltMatcher?: RegExp | null,
    ) => string;
    onActivateIndex: (index: number) => void;
    onReplaceIndex?: (index: number) => void;
    onDismissIndex?: (index: number) => void;
    onReplaceGroup?: (project: string | null | undefined, module: string) => void;
    onDismissGroup?: (project: string | null | undefined, module: string) => void;
    onPreviewDelete?: (target: DeletePreviewTarget | null) => void;
    copyAllLines: () => string;
  },
): void {
  const scrollTop = resultsContainer.scrollTop;
  resultsContainer.hidden = false;

  if (params.emptySelectionScope) {
    resultsContainer.replaceChildren(createSearchNote(uiT("ui.vbide.search.selectTextPrompt")));
    return;
  }

  if (params.invalidPattern) {
    resultsContainer.replaceChildren(createSearchNote(uiT("ui.vbide.search.invalidRegexNote")));
    return;
  }

  if (params.runawayPattern) {
    resultsContainer.replaceChildren(createSearchNote(uiT("ui.vbide.search.runawayNote")));
    return;
  }

  if (params.matches.length === 0) {
    resultsContainer.replaceChildren(createSearchNote(uiT("ui.vbide.search.noMatches")));
    return;
  }

  const fragment = document.createDocumentFragment();
  const shown = Math.min(params.matches.length, 500);
  const summaryText =
    shown < params.matches.length
      ? uiT("ui.vbide.search.showingFirstMatches", {
          count: params.matches.length,
          shown,
        })
      : params.matches.length === 1
        ? uiT("ui.vbide.search.matchCountOne")
        : uiT("ui.vbide.search.matchCountMany", { count: params.matches.length });

  const namedMatcher =
    params.previewReplace && params.regex && params.query.includes("(?<")
      ? buildPreviewMatcher(params.query, params.regex, params.matchCase)
      : null;

  const items: RenderedMatchItem[] = [];
  for (let i = 0; i < shown; i++) {
    const match = params.matches[i];
    if (!match) {
      continue;
    }
    const range = match.range;
    const line = params.model?.getLineContent(range.startLineNumber) ?? "";
    const sameLineEndCol =
      range.endLineNumber === range.startLineNumber ? range.endColumn : line.length + 1;
    const hitLen = Math.max(0, sameLineEndCol - range.startColumn);
    const index = i;
    items.push({
      index,
      active: index === (params.currentIndex ?? -1),
      module: params.moduleName,
      line: range.startLineNumber,
      column: range.startColumn,
      length: hitLen,
      preview: line,
      replacementText: params.previewReplace ? params.replacementFor(match, namedMatcher) : null,
      onActivate: () => params.onActivateIndex(index),
      ...(params.showReplaceAction && params.onReplaceIndex
        ? { onReplace: () => params.onReplaceIndex!(index) }
        : {}),
      ...(params.onDismissIndex ? { onDismiss: () => params.onDismissIndex!(index) } : {}),
    });
  }

  appendGroupedMatchResults(resultsContainer, fragment, items, summaryText, params.copyAllLines, {
    showReplaceAction: params.showReplaceAction,
    onReplaceGroup: params.onReplaceGroup,
    onDismissGroup: params.onDismissGroup,
    onPreviewDelete: params.onPreviewDelete,
  });

  resultsContainer.replaceChildren(fragment);
  if (scrollTop !== 0) {
    resultsContainer.scrollTop = scrollTop;
  }
}
