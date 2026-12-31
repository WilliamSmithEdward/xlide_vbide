import { isImeComposing, uiT } from "../i18n.js";
import "../i18nCatalog.js";
import type { SearchOptions } from "./types.js";
import { sf, sfSlot } from "../sf.js";

/** The most lines a box grows to before it scrolls. */
export const MOST_INPUT_LINES = 6;

export interface SearchWidgetElements {
  readonly root: HTMLElement;
  readonly expandButton: HTMLButtonElement;
  readonly replaceRow: HTMLElement;
  readonly scopeBar: HTMLElement;
  readonly scopeBarIcon: HTMLElement;
  readonly scopeBarLabel: HTMLElement;
  readonly scopeWidenButton: HTMLButtonElement;
  readonly findInput: HTMLTextAreaElement;
  readonly replaceInput: HTMLTextAreaElement;
  readonly caseButton: HTMLButtonElement;
  readonly wordButton: HTMLButtonElement;
  readonly regexButton: HTMLButtonElement;
  readonly codeOnlyButton: HTMLButtonElement;
  readonly preserveCaseButton: HTMLButtonElement;
  readonly scopeSelect: HTMLSelectElement;
  readonly counter: HTMLElement;
  readonly previousButton: HTMLButtonElement;
  readonly nextButton: HTMLButtonElement;
  readonly closeButton: HTMLButtonElement;
  readonly findAllButton: HTMLButtonElement;
  readonly replaceButton: HTMLButtonElement;
  readonly replaceAllButton: HTMLButtonElement;
  readonly results: HTMLElement;
}

/** As many rows as the box has lines, up to the most it grows to. */
export function fitSearchInput(input: HTMLTextAreaElement): void {
  const lines = input.value.split("\n").length;
  input.rows = Math.min(lines, MOST_INPUT_LINES);
}

/** Puts a line break at the caret, as typing one would, and tells the listeners. */
export function breakSearchInputLine(input: HTMLTextAreaElement): void {
  input.setRangeText("\n", input.selectionStart, input.selectionEnd, "end");
  input.dispatchEvent(new Event("input", { bubbles: true }));
}

export function createSearchNote(text: string): HTMLElement {
  const note = document.createElement("div");
  note.className = "search-note";
  const span = document.createElement("span");
  span.textContent = text;
  note.appendChild(span);
  return note;
}

/** Shows or folds the replace row; the chevron and its announcement follow. */
export function setReplaceRowShown(elements: SearchWidgetElements, shown: boolean): void {
  elements.replaceRow.hidden = !shown;
  elements.expandButton.setAttribute("aria-expanded", String(shown));
  const chevron = elements.expandButton.querySelector(".codicon");
  chevron?.classList.toggle("codicon-chevron-right", !shown);
  chevron?.classList.toggle("codicon-chevron-down", shown);
}

function makeInput(
  placeholder: string,
  label: string,
  onInputEdit: (input: HTMLTextAreaElement) => void,
): HTMLTextAreaElement {
  const input = document.createElement("textarea");
  input.rows = 1;
  input.wrap = "off";
  input.spellcheck = false;
  input.autocomplete = "off";
  input.placeholder = placeholder;
  input.title = label;
  input.setAttribute("aria-label", label);
  input.addEventListener("input", () => {
    fitSearchInput(input);
    onInputEdit(input);
  });
  return input;
}

function makeToggle(text: string, title: string): HTMLButtonElement {
  const button = document.createElement("button");
  button.type = "button";
  button.className = "search-toggle";
  button.dataset.sf = sfSlot("xl-search-widget", "@toggle");
  button.textContent = text;
  button.title = title;
  button.setAttribute("aria-pressed", "false");
  return button;
}

function makeIconButton(icon: string, title: string): HTMLButtonElement {
  const button = document.createElement("button");
  button.type = "button";
  button.className = "search-widget-icon";
  button.dataset.sf = sfSlot("xl-search-widget", "@icon");
  button.title = title;
  button.setAttribute("aria-label", title);
  const glyph = document.createElement("span");
  glyph.className = `codicon codicon-${icon}`;
  glyph.setAttribute("aria-hidden", "true");
  button.appendChild(glyph);
  return button;
}

function makeTextButton(text: string): HTMLButtonElement {
  const button = document.createElement("button");
  button.type = "button";
  button.className = "search-widget-run";
  button.dataset.sf = sfSlot("xl-search-widget", "@run");
  button.textContent = text;
  return button;
}

export function createSearchWidgetDom(
  onInputEdit: (input: HTMLTextAreaElement) => void,
  onClose: () => void,
): SearchWidgetElements {
  const root = document.createElement("div");
  root.id = "search-widget";
  root.dataset.sf = sf("xl-search-widget");
  root.hidden = true;

  const findRow = document.createElement("div");
  findRow.className = "search-widget-row";
  findRow.dataset.sf = sfSlot("xl-search-widget", "@row");
  const findInput = makeInput(
    uiT("ui.webviews.moduleSearch.findPlaceholder"),
    uiT("ui.vbide.search.findAria"),
    onInputEdit,
  );
  const caseButton = makeToggle("Aa", uiT("ui.vbide.search.matchCase"));
  const wordButton = makeToggle("ab", uiT("ui.vbide.search.wholeWord"));
  const regexButton = makeToggle(".*", uiT("ui.vbide.search.useRegex"));
  const codeOnlyButton = makeToggle("{}", uiT("ui.vbide.search.codeOnly"));
  const scopeSelect = document.createElement("select");
  scopeSelect.id = "search-scope";
  scopeSelect.dataset.sf = sf("xl-select", "compact");
  scopeSelect.setAttribute("aria-label", uiT("ui.vbide.search.scopeAria"));
  scopeSelect.title = uiT("ui.vbide.search.scopeTitle");
  for (const [value, key] of [
    ["selection", "ui.vbide.search.scopeSelection"],
    ["procedure", "ui.vbide.search.scopeProcedure"],
    ["module", "ui.vbide.search.scopeModule"],
    ["project", "ui.vbide.search.scopeProject"],
    ["all", "ui.vbide.search.scopeAll"],
  ] as const) {
    const option = document.createElement("option");
    option.value = value;
    option.textContent = uiT(key);
    scopeSelect.appendChild(option);
  }
  scopeSelect.value = "module";

  const counter = document.createElement("span");
  counter.className = "search-widget-counter";
  counter.dataset.sf = sfSlot("xl-search-widget", "@counter");
  counter.setAttribute("aria-live", "polite");
  const findAllButton = makeTextButton(uiT("ui.vbide.search.findAll"));
  const previousButton = makeIconButton("arrow-up", uiT("ui.vbide.search.previousMatch"));
  const nextButton = makeIconButton("arrow-down", uiT("ui.vbide.search.nextMatch"));
  const closeButton = makeIconButton("close", uiT("ui.vbide.search.closeEscape"));
  findRow.append(
    findInput,
    caseButton,
    wordButton,
    regexButton,
    codeOnlyButton,
    scopeSelect,
    findAllButton,
    counter,
    previousButton,
    nextButton,
    closeButton,
  );

  const replaceRow = document.createElement("div");
  replaceRow.className = "search-widget-row";
  replaceRow.dataset.sf = sfSlot("xl-search-widget", "@row");
  const replaceInput = makeInput(
    uiT("ui.vbide.search.replacePlaceholder"),
    uiT("ui.vbide.search.replaceAria"),
    onInputEdit,
  );
  const preserveCaseButton = makeToggle("AB", uiT("ui.vbide.search.preserveCase"));
  const replaceButton = makeTextButton(uiT("ui.webviews.moduleSearch.replaceOne"));
  const replaceAllButton = makeTextButton(uiT("ui.webviews.moduleSearch.replaceAll"));
  replaceRow.append(replaceInput, preserveCaseButton, replaceButton, replaceAllButton);

  const scopeBar = document.createElement("div");
  scopeBar.className = "search-scope-bar";
  scopeBar.hidden = true;
  const scopeBarIcon = document.createElement("span");
  scopeBarIcon.className = "search-scope-icon codicon codicon-symbol-method";
  scopeBarIcon.setAttribute("aria-hidden", "true");
  const scopeBarLabel = document.createElement("span");
  scopeBarLabel.className = "search-scope-label";
  const scopeWidenButton = document.createElement("button");
  scopeWidenButton.type = "button";
  scopeWidenButton.className = "search-scope-widen";
  scopeWidenButton.textContent = uiT("ui.vbide.search.widenToModule");
  scopeWidenButton.title = uiT("ui.vbide.search.widenToModuleTitle");
  scopeBar.append(scopeBarIcon, scopeBarLabel, scopeWidenButton);

  const expandButton = document.createElement("button");
  expandButton.type = "button";
  expandButton.className = "search-widget-expand";
  expandButton.dataset.sf = sfSlot("xl-search-widget", "@expand");
  expandButton.title = uiT("ui.vbide.search.toggleReplace");
  expandButton.setAttribute("aria-label", uiT("ui.vbide.search.toggleReplace"));
  expandButton.setAttribute("aria-expanded", "false");
  const chevron = document.createElement("span");
  chevron.className = "codicon codicon-chevron-right";
  chevron.setAttribute("aria-hidden", "true");
  expandButton.appendChild(chevron);
  replaceRow.hidden = true;

  const rows = document.createElement("div");
  rows.className = "search-widget-rows";
  rows.dataset.sf = sfSlot("xl-search-widget", "@rows");
  rows.append(findRow, replaceRow, scopeBar);

  const head = document.createElement("div");
  head.className = "search-widget-head";
  head.dataset.sf = sfSlot("xl-search-widget", "@head");
  head.append(expandButton, rows);

  const results = document.createElement("div");
  results.id = "search-widget-results";
  results.dataset.sf = sfSlot("xl-search-widget", "@results");
  results.setAttribute("role", "list");
  results.setAttribute("aria-label", uiT("ui.vbide.search.resultsAria"));
  results.hidden = true;

  root.append(head, results);
  closeButton.addEventListener("click", onClose);

  return {
    root,
    expandButton,
    replaceRow,
    scopeBar,
    scopeBarIcon,
    scopeBarLabel,
    scopeWidenButton,
    findInput,
    replaceInput,
    caseButton,
    wordButton,
    regexButton,
    codeOnlyButton,
    preserveCaseButton,
    scopeSelect,
    counter,
    previousButton,
    nextButton,
    closeButton,
    findAllButton,
    replaceButton,
    replaceAllButton,
    results,
  };
}

export function refreshSearchDomLocalization(elements: SearchWidgetElements): void {
  elements.findInput.placeholder = uiT("ui.webviews.moduleSearch.findPlaceholder");
  const findAria = uiT("ui.vbide.search.findAria");
  elements.findInput.title = findAria;
  elements.findInput.setAttribute("aria-label", findAria);

  elements.caseButton.title = uiT("ui.vbide.search.matchCase");
  elements.wordButton.title = uiT("ui.vbide.search.wholeWord");
  elements.regexButton.title = uiT("ui.vbide.search.useRegex");
  elements.codeOnlyButton.title = uiT("ui.vbide.search.codeOnly");

  elements.scopeSelect.setAttribute("aria-label", uiT("ui.vbide.search.scopeAria"));
  elements.scopeSelect.title = uiT("ui.vbide.search.scopeTitle");
  const scopeKeys: Record<string, string> = {
    selection: "ui.vbide.search.scopeSelection",
    procedure: "ui.vbide.search.scopeProcedure",
    module: "ui.vbide.search.scopeModule",
    project: "ui.vbide.search.scopeProject",
    all: "ui.vbide.search.scopeAll",
  };
  for (const option of elements.scopeSelect.options) {
    const key = scopeKeys[option.value];
    if (key) {
      option.textContent = uiT(key);
    }
  }

  elements.findAllButton.textContent = uiT("ui.vbide.search.findAll");
  const prevLabel = uiT("ui.vbide.search.previousMatch");
  elements.previousButton.title = prevLabel;
  elements.previousButton.setAttribute("aria-label", prevLabel);
  const nextLabel = uiT("ui.vbide.search.nextMatch");
  elements.nextButton.title = nextLabel;
  elements.nextButton.setAttribute("aria-label", nextLabel);
  const closeLabel = uiT("ui.vbide.search.closeEscape");
  elements.closeButton.title = closeLabel;
  elements.closeButton.setAttribute("aria-label", closeLabel);

  elements.replaceInput.placeholder = uiT("ui.vbide.search.replacePlaceholder");
  const replaceAria = uiT("ui.vbide.search.replaceAria");
  elements.replaceInput.title = replaceAria;
  elements.replaceInput.setAttribute("aria-label", replaceAria);
  elements.preserveCaseButton.title = uiT("ui.vbide.search.preserveCase");
  elements.replaceButton.textContent = uiT("ui.webviews.moduleSearch.replaceOne");
  elements.replaceAllButton.textContent = uiT("ui.webviews.moduleSearch.replaceAll");

  elements.scopeWidenButton.textContent = uiT("ui.vbide.search.widenToModule");
  elements.scopeWidenButton.title = uiT("ui.vbide.search.widenToModuleTitle");

  const toggleReplace = uiT("ui.vbide.search.toggleReplace");
  elements.expandButton.title = toggleReplace;
  elements.expandButton.setAttribute("aria-label", toggleReplace);
  elements.results.setAttribute("aria-label", uiT("ui.vbide.search.resultsAria"));
}

export function readSearchOptions(ui: SearchWidgetElements): SearchOptions {
  return {
    matchCase: ui.caseButton.getAttribute("aria-pressed") === "true",
    wholeWord: ui.wordButton.getAttribute("aria-pressed") === "true",
    regex: ui.regexButton.getAttribute("aria-pressed") === "true",
    codeOnly: ui.codeOnlyButton.getAttribute("aria-pressed") === "true",
    preserveCase: ui.preserveCaseButton.getAttribute("aria-pressed") === "true",
  };
}

export function syncLocalScopeControls(
  ui: SearchWidgetElements,
  isLocalScope: boolean,
  hasScopedMatches = false,
): void {
  const disabled = !isLocalScope && !hasScopedMatches;
  ui.previousButton.disabled = disabled;
  ui.nextButton.disabled = disabled;
  ui.replaceButton.disabled = disabled;
}

export interface SearchWidgetControlCallbacks {
  onQueryChanged(): void;
  onReplacePreviewChanged(): void;
  onScopeChanged(): void;
  onPrevious(): void;
  onNext(): void;
  onReplaceCurrent(): void;
  onReplaceAll(): void;
  onFindAll(): void;
  onKeyDown(event: KeyboardEvent): void;
}

export function wireSearchWidgetControls(
  ui: SearchWidgetElements,
  callbacks: SearchWidgetControlCallbacks,
): void {
  const retoggleQuery = (button: HTMLButtonElement) => {
    button.addEventListener("click", () => {
      button.setAttribute("aria-pressed", String(button.getAttribute("aria-pressed") !== "true"));
      callbacks.onQueryChanged();
    });
  };
  retoggleQuery(ui.caseButton);
  retoggleQuery(ui.wordButton);
  retoggleQuery(ui.regexButton);
  retoggleQuery(ui.codeOnlyButton);

  ui.preserveCaseButton.addEventListener("click", () => {
    ui.preserveCaseButton.setAttribute(
      "aria-pressed",
      String(ui.preserveCaseButton.getAttribute("aria-pressed") !== "true"),
    );
    callbacks.onReplacePreviewChanged();
  });

  ui.findInput.addEventListener("input", () => callbacks.onQueryChanged());
  ui.replaceInput.addEventListener("input", () => callbacks.onReplacePreviewChanged());
  ui.scopeSelect.addEventListener("change", () => callbacks.onScopeChanged());
  ui.scopeWidenButton.addEventListener("click", () => {
    ui.scopeSelect.value = "module";
    ui.scopeSelect.dispatchEvent(new Event("change", { bubbles: true }));
  });

  ui.previousButton.addEventListener("click", () => callbacks.onPrevious());
  ui.nextButton.addEventListener("click", () => callbacks.onNext());
  ui.replaceButton.addEventListener("click", () => callbacks.onReplaceCurrent());
  ui.replaceAllButton.addEventListener("click", () => callbacks.onReplaceAll());
  ui.findAllButton.addEventListener("click", () => callbacks.onFindAll());

  ui.expandButton.addEventListener("click", () => {
    setReplaceRowShown(ui, ui.replaceRow.hidden !== false);
    callbacks.onReplacePreviewChanged();
  });

  ui.root.addEventListener("keydown", (event) => {
    if (isImeComposing(event)) {
      return;
    }
    callbacks.onKeyDown(event);
  });
}
