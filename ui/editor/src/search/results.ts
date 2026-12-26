import type * as monaco from "monaco-editor/editor/editor.api.js";
import { showContextMenu } from "../contextmenu.js";
import { uiT } from "../i18n.js";
import "../i18nCatalog.js";
import { expandReplacement, isValidPattern } from "../searchreplace.js";
import { createSearchNote } from "./dom.js";
import type { RenderedMatchItem, ScopedPayload } from "./types.js";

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

  container.replaceChildren();
  if (start > 0) {
    container.appendChild(document.createTextNode(trimmed.slice(0, start)));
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

export function appendGroupedMatchResults(
  resultsContainer: HTMLElement,
  fragment: DocumentFragment,
  items: readonly RenderedMatchItem[],
  summaryText: string,
  copyAllLines?: () => string,
): void {
  const grouped: { key: string; label: string; items: RenderedMatchItem[] }[] = [];
  const byKey = new Map<string, { key: string; label: string; items: RenderedMatchItem[] }>();
  for (const item of items) {
    const key = `${(item.project ?? "").toLowerCase()}|${item.module.toLowerCase()}`;
    let bucket = byKey.get(key);
    if (!bucket) {
      bucket = {
        key,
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
    const headers = [...resultsContainer.querySelectorAll<HTMLButtonElement>(".search-group")];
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
      const headers = [...resultsContainer.querySelectorAll<HTMLButtonElement>(".search-group")];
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

  for (const bucket of grouped) {
    const header = document.createElement("button");
    header.type = "button";
    header.className = "search-group";
    header.dataset.group = bucket.key;
    header.setAttribute("aria-expanded", "true");

    const chevron = document.createElement("span");
    chevron.className = "search-group-chevron codicon codicon-chevron-down";
    chevron.setAttribute("aria-hidden", "true");
    const title = document.createElement("span");
    title.className = "search-group-name";
    title.textContent = bucket.label;
    const badge = document.createElement("span");
    badge.className = "search-group-count";
    badge.textContent = String(bucket.items.length);
    header.append(chevron, title, badge);

    const groupKey = bucket.key;
    header.addEventListener("click", () => {
      const expanded = header.getAttribute("aria-expanded") !== "false";
      header.setAttribute("aria-expanded", expanded ? "false" : "true");
      chevron.className = `search-group-chevron codicon codicon-chevron-${expanded ? "right" : "down"}`;
      for (const r of resultsContainer.querySelectorAll<HTMLElement>(
        `.search-row[data-group="${CSS.escape(groupKey)}"]`,
      )) {
        r.hidden = expanded;
      }
      syncToggleAll();
    });
    fragment.appendChild(header);

    for (const item of bucket.items) {
      const row = document.createElement("button");
      row.type = "button";
      row.className = "search-row";
      row.dataset.group = groupKey;
      row.dataset.copyLine = item.preview.trim();
      row.dataset.copyLocation = `${item.module}:${item.line}`;
      row.setAttribute("role", "listitem");

      const where = document.createElement("span");
      where.className = "search-line";
      where.textContent = String(item.line);
      row.appendChild(where);

      const preview = document.createElement("span");
      preview.className = "search-preview";
      renderPreviewLine(preview, item.preview, item.column, item.length, item.replacementText);
      row.appendChild(preview);

      row.addEventListener("click", item.onActivate);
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

export function renderScopedPayloadToContainer(
  resultsContainer: HTMLElement,
  payload: ScopedPayload,
  params: {
    previewReplace: boolean;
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
    ) => void;
  },
): void {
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
  const items: RenderedMatchItem[] = matches.map((match) => ({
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
      params.navigate(match.module, match.line, match.column, true, match.project ?? undefined);
    },
  }));

  const summaryText = truncated
    ? uiT("ui.vbide.search.matchCountTruncated", { count: matches.length })
    : matches.length === 1
      ? uiT("ui.vbide.search.matchCountOne")
      : uiT("ui.vbide.search.matchCountMany", { count: matches.length });
  appendGroupedMatchResults(resultsContainer, fragment, items, summaryText);
  resultsContainer.replaceChildren(fragment);
}

export function renderLocalResultsToContainer(
  resultsContainer: HTMLElement,
  params: {
    model: monaco.editor.ITextModel | null;
    moduleName: string;
    matches: readonly monaco.editor.FindMatch[];
    emptySelectionScope: boolean;
    invalidPattern: boolean;
    runawayPattern: boolean;
    previewReplace: boolean;
    query: string;
    regex: boolean;
    matchCase: boolean;
    replacementFor: (
      match: monaco.editor.FindMatch | undefined,
      prebuiltMatcher?: RegExp | null,
    ) => string;
    onActivateIndex: (index: number) => void;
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
      module: params.moduleName,
      line: range.startLineNumber,
      column: range.startColumn,
      length: hitLen,
      preview: line,
      replacementText: params.previewReplace ? params.replacementFor(match, namedMatcher) : null,
      onActivate: () => params.onActivateIndex(index),
    });
  }

  appendGroupedMatchResults(resultsContainer, fragment, items, summaryText, params.copyAllLines);

  resultsContainer.replaceChildren(fragment);
  if (scrollTop !== 0) {
    resultsContainer.scrollTop = scrollTop;
  }
}
