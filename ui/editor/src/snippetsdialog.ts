/*
 * The snippets dialog: the developer's list of keywords and the code each one stands for (#256).
 *
 * The list on the left, the one being edited on the right. A change is saved the moment it
 * makes a snippet that can be saved, the way the analyzer rules dialog saves a tick: there is
 * no Save button to forget. A snippet that cannot be saved yet - no keyword, a keyword another
 * one has, no code - says why under the fields, and what was last saved stays as it was.
 */

import { uiT } from "./i18n.js";
import "./i18nCatalog.js";
import { openModal } from "./modal.js";
import {
  builtinSnippetsEnabled,
  saveSnippets,
  setBuiltinSnippetsEnabled,
  snippetProblem,
  snippets,
  type Snippet,
} from "./snippets.js";

const EMPTY: Snippet = { keyword: "", description: "", body: "" };

/** Opens the dialog. One at a time: opening while open focuses the one that exists. */
export function openSnippetsDialog(closed: () => void): void {
  if (document.getElementById("snippets-backdrop")) {
    document.querySelector<HTMLElement>("#snippets-card #snippet-keyword")?.focus();
    return;
  }

  let flushOnClose: (() => void) | null = null;
  const { card, dismiss } = openModal({
    backdropId: "snippets-backdrop",
    cardId: "snippets-card",
    label: uiT("ui.vbide.snippets.title"),
    closed: () => {
      flushOnClose?.();
      closed?.();
    },
  });

  const head = document.createElement("div");
  head.id = "snippets-head";
  head.className = "modal-head";
  const title = document.createElement("span");
  title.textContent = uiT("ui.vbide.snippets.title");
  const close = document.createElement("button");
  close.type = "button";
  close.id = "snippets-close";
  close.title = uiT("ui.vbide.settings.closeEsc");
  close.setAttribute("aria-label", uiT("ui.vbide.settings.closeEsc"));
  close.innerHTML = '<span class="codicon codicon-close" aria-hidden="true"></span>';
  close.addEventListener("click", dismiss);
  head.append(title, close);

  const about = document.createElement("div");
  about.className = "snippets-about";
  const aboutText = uiT("ui.vbide.snippets.about");
  const tokenPattern = /\\\$|\$(?:\{\d+:[^}]+\}|\d+|\$)/g;
  let lastIdx = 0;
  for (const match of aboutText.matchAll(tokenPattern)) {
    const at = match.index ?? 0;
    if (at > lastIdx) {
      about.appendChild(document.createTextNode(aboutText.slice(lastIdx, at)));
    }
    const codeSpan = document.createElement("code");
    codeSpan.dir = "ltr";
    codeSpan.textContent = match[0];
    about.appendChild(codeSpan);
    lastIdx = at + match[0].length;
  }
  if (lastIdx < aboutText.length) {
    about.appendChild(document.createTextNode(aboutText.slice(lastIdx)));
  }

  const builtinsRow = document.createElement("label");
  builtinsRow.className = "snippets-builtins-toggle";
  builtinsRow.style.display = "inline-flex";
  builtinsRow.style.alignItems = "center";
  builtinsRow.style.gap = "6px";
  builtinsRow.style.fontSize = "12px";
  builtinsRow.style.cursor = "pointer";
  const builtinsCheck = document.createElement("input");
  builtinsCheck.type = "checkbox";
  builtinsCheck.id = "snippet-builtins-toggle";
  builtinsCheck.checked = builtinSnippetsEnabled();
  builtinsCheck.addEventListener("change", () => {
    setBuiltinSnippetsEnabled(builtinsCheck.checked);
  });
  const builtinsText = document.createElement("span");
  builtinsText.textContent = uiT("ui.vbide.snippets.includeBuiltins");
  builtinsRow.append(builtinsCheck, builtinsText);

  const body = document.createElement("div");
  body.className = "snippets-body";

  // ---- the list ----
  const side = document.createElement("div");
  side.className = "snippets-side";
  const filter = document.createElement("input");
  filter.id = "snippets-filter";
  filter.type = "search";
  filter.className = "modal-text-input";
  filter.placeholder = uiT("ui.vbide.snippets.filterPlaceholder");
  filter.setAttribute("aria-label", uiT("ui.vbide.snippets.filterPlaceholder"));
  filter.dataset.escapeClear = "true";
  const list = document.createElement("div");
  list.id = "snippets-list";
  list.setAttribute("role", "listbox");
  list.setAttribute("aria-label", uiT("ui.vbide.snippets.title"));
  const add = document.createElement("button");
  add.type = "button";
  add.id = "snippet-new";
  add.className = "modal-button";
  add.textContent = uiT("ui.vbide.snippets.new");
  side.append(filter, list, add);

  // ---- the one being edited ----
  const form = document.createElement("div");
  form.className = "snippets-form";

  const field = <T extends HTMLInputElement | HTMLTextAreaElement>(
    control: T,
    id: string,
    text: string,
  ): T => {
    const label = document.createElement("label");
    label.htmlFor = id;
    label.textContent = text;
    control.id = id;
    control.spellcheck = false;
    control.autocomplete = "off";
    form.append(label, control);
    return control;
  };

  const keyword = field(
    document.createElement("input"),
    "snippet-keyword",
    uiT("ui.vbide.snippets.keyword"),
  );
  keyword.type = "text";
  keyword.maxLength = 60;
  const description = field(
    document.createElement("input"),
    "snippet-description",
    uiT("ui.vbide.snippets.descriptionOptional"),
  );
  description.type = "text";
  description.maxLength = 120;
  const code = field(
    document.createElement("textarea"),
    "snippet-body",
    uiT("ui.vbide.snippets.code"),
  );
  code.rows = 10;
  code.wrap = "off";
  code.title = uiT("ui.vbide.snippets.codeTitle");

  const problem = document.createElement("div");
  problem.id = "snippet-problem";
  problem.setAttribute("role", "status");
  keyword.setAttribute("aria-describedby", problem.id);
  code.setAttribute("aria-describedby", problem.id);

  const buttons = document.createElement("div");
  buttons.className = "modal-buttons";
  const duplicate = document.createElement("button");
  duplicate.type = "button";
  duplicate.id = "snippet-duplicate";
  duplicate.className = "modal-button";
  duplicate.textContent = uiT("ui.vbide.snippets.duplicate");
  const remove = document.createElement("button");
  remove.type = "button";
  remove.id = "snippet-delete";
  remove.className = "modal-button";
  remove.textContent = uiT("ui.vbide.snippets.delete");
  const done = document.createElement("button");
  done.type = "button";
  done.className = "modal-button primary";
  done.textContent = uiT("ui.vbide.snippets.done");
  done.addEventListener("click", dismiss);
  buttons.append(duplicate, remove, done);

  form.append(problem, buttons);
  body.append(side, form);
  card.append(head, about, builtinsRow, body);

  // The saved list, and which of its entries the fields are showing. -1 is a snippet that has
  // not been saved yet: it joins the list the first time its fields make one that can be.
  let items: Snippet[] = snippets().map((snippet) => ({ ...snippet }));
  let editing = items.length > 0 ? 0 : -1;

  const draft = (): Snippet => ({
    keyword: keyword.value.trim(),
    description: description.value.trim(),
    body: code.value.replace(/\r\n?/g, "\n"),
  });

  const renderList = (): void => {
    const scrollTop = list.scrollTop;
    const fragment = document.createDocumentFragment();
    const needle = filter.value.trim().toLowerCase();

    if (items.length === 0) {
      const empty = document.createElement("div");
      empty.className = "snippets-empty";
      empty.textContent = uiT("ui.vbide.snippets.empty");
      fragment.appendChild(empty);
    }

    let shownCount = 0;
    items.forEach((snippet, index) => {
      if (
        needle.length > 0 &&
        !snippet.keyword.toLowerCase().includes(needle) &&
        !snippet.description.toLowerCase().includes(needle)
      ) {
        return;
      }
      shownCount++;
      const row = document.createElement("button");
      row.type = "button";
      row.className = "snippets-row";
      row.dataset.index = String(index);
      row.setAttribute("role", "option");
      row.setAttribute("aria-selected", String(index === editing));
      const name = document.createElement("span");
      name.className = "snippets-row-keyword";
      name.textContent = snippet.keyword;
      const what = document.createElement("span");
      what.className = "snippets-row-description";
      what.textContent = snippet.description;
      row.append(name, what);
      row.addEventListener("click", () => show(index));
      fragment.appendChild(row);
    });

    if (items.length > 0 && shownCount === 0) {
      const empty = document.createElement("div");
      empty.className = "snippets-empty";
      empty.textContent = uiT("ui.vbide.snippets.noMatches", { query: filter.value.trim() });
      fragment.appendChild(empty);
    }

    list.replaceChildren(fragment);
    if (scrollTop !== 0) {
      list.scrollTop = scrollTop;
    }

    duplicate.disabled = editing < 0;
    remove.disabled = editing < 0;
  };

  filter.addEventListener("input", renderList);
  filter.addEventListener("keydown", (event) => {
    if (event.key === "Escape" && filter.value.length > 0) {
      event.preventDefault();
      filter.value = "";
      renderList();
    } else if (event.key === "ArrowDown") {
      const first = list.querySelector<HTMLElement>(".snippets-row");
      if (first) {
        event.preventDefault();
        first.focus();
      }
    }
  });

  list.addEventListener("keydown", (event) => {
    if (
      event.key !== "ArrowDown" &&
      event.key !== "ArrowUp" &&
      event.key !== "Home" &&
      event.key !== "End"
    ) {
      return;
    }
    const rows = [...list.querySelectorAll<HTMLElement>(".snippets-row")];
    const current = (event.target as HTMLElement).closest<HTMLElement>(".snippets-row");
    const idx = current ? rows.indexOf(current) : -1;
    if (idx < 0 || rows.length === 0) {
      return;
    }
    event.preventDefault();
    const next =
      event.key === "Home"
        ? rows[0]
        : event.key === "End"
          ? rows[rows.length - 1]
          : event.key === "ArrowDown"
            ? rows[Math.min(rows.length - 1, idx + 1)]
            : rows[Math.max(0, idx - 1)];
    if (next) {
      next.focus();
      const targetIndex = Number(next.dataset.index);
      if (!Number.isNaN(targetIndex)) {
        show(targetIndex);
        list.querySelector<HTMLElement>(`.snippets-row[data-index="${targetIndex}"]`)?.focus();
      }
    }
  });

  duplicate.addEventListener("click", () => {
    const source = items[editing];
    if (!source) {
      return;
    }
    const taken = new Set(items.map((one) => one.keyword.toLowerCase()));
    const maxKeywordLength = 60;
    const makeCopyKey = (suffix: string): string => {
      const base = source.keyword.slice(0, Math.max(1, maxKeywordLength - suffix.length));
      return `${base}${suffix}`;
    };
    let copyKey = makeCopyKey("_copy");
    let n = 2;
    while (taken.has(copyKey.toLowerCase())) {
      copyKey = makeCopyKey(`_copy${n++}`);
    }
    const next: Snippet = { ...source, keyword: copyKey };
    const wrong = snippetProblem(next, items);
    if (wrong !== null) {
      problem.textContent = wrong;
      return;
    }
    items.push(next);
    commitSnippets();
    show(items.length - 1);
    keyword.focus();
    keyword.select();
  });

  let pendingSaveTimer: number | undefined;
  const commitSnippets = (): void => {
    if (pendingSaveTimer !== undefined) {
      window.clearTimeout(pendingSaveTimer);
      pendingSaveTimer = undefined;
    }
    saveSnippets(items);
  };
  const flushSnippetSave = (): void => {
    if (pendingSaveTimer !== undefined) {
      commitSnippets();
    }
  };
  flushOnClose = flushSnippetSave;

  /** Puts a saved snippet, or an empty one, in the fields. */
  const show = (index: number): void => {
    flushSnippetSave();
    editing = index;
    const snippet = items[index] ?? EMPTY;
    keyword.value = snippet.keyword;
    description.value = snippet.description;
    code.value = snippet.body;
    problem.textContent = "";
    keyword.removeAttribute("aria-invalid");
    renderList();
  };

  /** A field changed: save what the fields make, or say why it cannot be saved yet. */
  const changed = (affectsList: boolean): void => {
    const next = draft();
    const others = items.filter((_, index) => index !== editing);

    // An untouched new snippet is not a mistake to report.
    if (editing < 0 && next.keyword.length === 0 && next.body.trim().length === 0) {
      problem.textContent = "";
      keyword.removeAttribute("aria-invalid");
      return;
    }

    const wrong = snippetProblem(next, others);
    problem.textContent = wrong ?? "";
    if (wrong !== null && /keyword/i.test(wrong)) {
      keyword.setAttribute("aria-invalid", "true");
    } else {
      keyword.removeAttribute("aria-invalid");
    }
    if (wrong !== null) {
      return;
    }

    const wasNew = editing < 0;
    if (wasNew) {
      items.push(next);
      editing = items.length - 1;
    } else {
      items[editing] = next;
    }

    if (pendingSaveTimer !== undefined) {
      window.clearTimeout(pendingSaveTimer);
    }
    pendingSaveTimer = window.setTimeout(() => {
      pendingSaveTimer = undefined;
      saveSnippets(items);
    }, 250);
    if (affectsList || wasNew) {
      renderList();
    }
  };

  keyword.addEventListener("input", () => changed(true));
  description.addEventListener("input", () => changed(true));
  code.addEventListener("input", () => changed(false));

  // Tab in the code box is a tab in the code. The way out by keyboard is Escape, or
  // Shift+Tab back to the fields above.
  code.addEventListener("keydown", (event) => {
    if (event.key === "Tab" && !event.shiftKey && !event.ctrlKey && !event.altKey) {
      event.preventDefault();
      event.stopPropagation();
      code.setRangeText("    ", code.selectionStart, code.selectionEnd, "end");
      changed(false);
    }
  });

  add.addEventListener("click", () => {
    show(-1);
    keyword.focus();
  });

  // Asked first: a snippet can be a good deal of typing, and nothing here brings one back.
  remove.addEventListener("click", () => {
    const leaving = items[editing];
    if (!leaving || document.getElementById("snippet-delete-backdrop")) {
      return;
    }

    let confirmed = false;
    const asked = openModal({
      backdropId: "snippet-delete-backdrop",
      cardId: "snippet-delete-card",
      label: uiT("ui.vbide.snippets.deleteTitle"),
      role: "alertdialog",
      closed: () => {
        if (!confirmed) {
          return;
        }

        items = items.filter((_, index) => index !== editing);
        commitSnippets();
        show(Math.min(editing, items.length - 1));
        keyword.focus();
      },
    });

    const question = document.createElement("div");
    question.className = "modal-title";
    question.textContent = uiT("ui.vbide.snippets.deleteQuestion", { keyword: leaving.keyword });
    const detail = document.createElement("div");
    detail.className = "modal-detail";
    detail.textContent = uiT("ui.vbide.snippets.deleteDetail");
    const answers = document.createElement("div");
    answers.className = "modal-buttons";
    const keep = document.createElement("button");
    keep.type = "button";
    keep.className = "modal-button";
    keep.textContent = uiT("ui.vbide.common.cancel");
    keep.addEventListener("click", asked.dismiss);
    const go = document.createElement("button");
    go.type = "button";
    go.id = "snippet-delete-confirm";
    go.className = "modal-button danger";
    go.textContent = uiT("ui.vbide.themes.delete");
    go.addEventListener("click", () => {
      confirmed = true;
      asked.dismiss();
    });
    answers.append(keep, go);
    asked.card.append(question, detail, answers);
    keep.focus();
  });

  show(editing);
  keyword.focus();
}
