/**
 * The About dialog: what this is, which build is running, and where to go next.
 *
 * The version matters more than it looks. Every question that starts "it used to work" is really
 * a question about which build is loaded, and a surface that cannot answer that makes the person
 * asking go and read a registry key.
 */

import { uiT } from "./i18n.js";
import "./i18nCatalog.js";
import { openModal } from "./modal.js";
import { describeUpdateState, openUpdateDialog } from "./updatedialog.js";

declare const __XLIDE_BUILD__: string;
declare const __XLIDE_VERSION__: string;
declare const __XLIDE_BUILD_NUMBER__: number;

const REPOSITORY = "https://github.com/WilliamSmithEdward/xlide_vbide";

/**
 * Where the add-in is loaded from. Only the host knows, and it says so once the surface is ready,
 * which can be after someone has already opened this dialog. Held here rather than passed through
 * every caller, because it is one fact about the session and not an argument to anything.
 */
let installPath: string | null = null;

export function setInstallPath(path: string | null): void {
  installPath = path;
  const shown = document.getElementById("help-install-path");
  if (shown) {
    describeInstall(shown);
  }
}

/**
 * Fills an element with the path and, under it, what kind of build lives there. The kind is on its
 * own line rather than in brackets after the path: a development publish is long enough that the
 * bracket wrapped alone onto the next line and read as something that had come apart.
 */
function describeInstall(into: HTMLElement): void {
  into.replaceChildren();

  if (!installPath) {
    into.textContent = "not reported";
    return;
  }

  const where = document.createElement("span");
  where.className = "help-path";
  where.textContent = installPath;
  into.appendChild(where);

  // The installer puts the product under Programs\xlide; anything else was published by hand.
  if (!/\\Programs\\xlide$/i.test(installPath)) {
    const kind = document.createElement("span");
    kind.className = "help-kind";
    kind.textContent = uiT("ui.vbide.help.devBuild");
    into.appendChild(kind);
  }
}

interface Shortcut {
  keys: string;
  what: string;
}

const SHORTCUTS: Shortcut[] = [
  { keys: "Ctrl+P", what: "Quick open module" },
  { keys: "Ctrl+Shift+O", what: "Outline / Go to symbol in module" },
  { keys: "Ctrl+Shift+G", what: "Go to line" },
  { keys: "Ctrl+Shift+T", what: "Reopen closed tab" },
  { keys: "Ctrl+\\", what: "Split the editor" },
  { keys: "Alt+Z", what: "Toggle word wrap" },
  { keys: "Ctrl+F", what: "Find in this module" },
  { keys: "Ctrl+Shift+F", what: "Find across the project" },
  { keys: "Alt+F8 / Shift+Alt+F8", what: "Next / previous problem" },
  { keys: "Ctrl+.", what: "Quick fix" },
  { keys: "F2", what: "Object browser" },
  { keys: "Shift+F2", what: "Go to definition" },
  { keys: "Shift+F12", what: "Find all references" },
  { keys: "Ctrl+Shift+F2", what: "Last position" },
  { keys: "Ctrl+Shift+R", what: "Rename symbol" },
  { keys: "Ctrl+Y", what: "Cut the current line" },
  { keys: "Ctrl+Shift+Z", what: "Redo" },
  { keys: "Ctrl+= / Ctrl+- / Ctrl+0", what: "Editor zoom in / out / reset" },
  { keys: "Ctrl+I", what: "Quick info" },
  { keys: "Ctrl+J", what: "List members" },
  { keys: "Ctrl+Shift+J", what: "List constants" },
  { keys: "Ctrl+Shift+I", what: "Parameter info" },
  { keys: "F7", what: "View code" },
  { keys: "Shift+F7", what: "View object" },
  { keys: "F4", what: "Properties pane" },
  { keys: "Ctrl+R", what: "Explorer pane" },
  { keys: "Ctrl+G", what: "Immediate pane" },
  { keys: "Ctrl+K", what: "Clear Immediate output (in entry)" },
  { keys: "Ctrl+L", what: "Call stack" },
  { keys: "Ctrl+Shift+C", what: "Compile the project" },
  { keys: "F5", what: "Run" },
  { keys: "F8", what: "Step into" },
  { keys: "Shift+F8", what: "Step over" },
  { keys: "Ctrl+Shift+F8", what: "Step out" },
  { keys: "Ctrl+F8", what: "Run to cursor" },
  { keys: "F9", what: "Toggle a breakpoint" },
  { keys: "Ctrl+F9", what: "Set next statement" },
  { keys: "Ctrl+Shift+F9", what: "Clear all breakpoints" },
];

/**
 * Opens the dialog. One at a time, like the others: opening while open focuses what is there
 * rather than stacking a second card nobody asked for.
 */
export function openHelpDialog(closed?: () => void): void {
  const existing = document.getElementById("help-card");
  if (existing) {
    existing.querySelector<HTMLElement>("#help-close")?.focus();
    return;
  }

  let handingOff = false;
  const { card, dismiss } = openModal({
    backdropId: "help-backdrop",
    cardId: "help-card",
    label: uiT("ui.vbide.toolbar.cmd.openHelp"),
    closed: () => {
      if (!handingOff) {
        closed?.();
      }
    },
  });

  const head = document.createElement("div");
  head.id = "help-head";
  head.className = "modal-head";

  const title = document.createElement("div");
  title.id = "help-title";

  const name = document.createElement("span");
  name.id = "help-name";
  name.textContent = "XLIDE";

  const version = document.createElement("span");
  version.id = "help-version";
  version.textContent = __XLIDE_VERSION__;

  title.append(name, version);

  const close = document.createElement("button");
  close.type = "button";
  close.id = "help-close";
  close.title = uiT("ui.vbide.settings.closeEsc");
  close.setAttribute("aria-label", uiT("ui.vbide.settings.closeEsc"));
  close.innerHTML = '<span class="codicon codicon-close" aria-hidden="true"></span>';

  head.append(title, close);

  const blurb = document.createElement("p");
  blurb.className = "help-blurb";
  blurb.textContent = uiT("ui.vbide.help.blurb");

  const facts = document.createElement("dl");
  facts.className = "help-facts";

  for (const [label, value] of [
    [uiT("ui.vbide.help.version"), __XLIDE_VERSION__],
    [uiT("ui.vbide.help.build"), `${__XLIDE_BUILD_NUMBER__}`],
    [uiT("ui.vbide.help.built"), __XLIDE_BUILD__.replace("T", " ")],
  ] as const) {
    const term = document.createElement("dt");
    term.textContent = label;
    const detail = document.createElement("dd");
    detail.textContent = value;
    facts.append(term, detail);
  }

  const whereTerm = document.createElement("dt");
  whereTerm.textContent = uiT("ui.vbide.help.loadedFrom");
  const whereDetail = document.createElement("dd");
  whereDetail.id = "help-install-path";
  describeInstall(whereDetail);
  facts.append(whereTerm, whereDetail);

  // What the updater knows, and the way to ask it now. The question "is there a newer one" is
  // asked in the same breath as "which one is this", so it is answered in the same place.
  const updateTerm = document.createElement("dt");
  updateTerm.textContent = uiT("ui.vbide.help.updates");
  const updateDetail = document.createElement("dd");
  updateDetail.id = "help-updates";

  const updateStatus = document.createElement("span");
  updateStatus.id = "help-update-status";
  updateStatus.textContent = describeUpdateState();

  const check = document.createElement("button");
  check.type = "button";
  check.id = "help-check-updates";
  check.className = "help-copy";
  check.textContent = uiT("ui.vbide.help.checkUpdates");
  check.addEventListener("click", () => {
    // One card at a time: this one goes, the update card comes, and the focus the About card
    // would have given back goes to the update card instead (without invoking closed twice).
    handingOff = true;
    dismiss();
    openUpdateDialog({ check: true }, closed);
  });

  updateDetail.append(updateStatus, check);
  facts.append(updateTerm, updateDetail);

  const keysTitle = document.createElement("div");
  keysTitle.className = "help-section";
  keysTitle.textContent = uiT("ui.vbide.help.keysTitle");

  const keysFilter = document.createElement("input");
  keysFilter.id = "help-keys-filter";
  keysFilter.type = "search";
  keysFilter.className = "modal-text-input";
  keysFilter.placeholder = uiT("ui.vbide.help.filterShortcuts");
  keysFilter.setAttribute("aria-label", uiT("ui.vbide.help.filterShortcuts"));
  keysFilter.dataset.escapeClear = "true";

  const keys = document.createElement("dl");
  keys.className = "help-keys";

  const renderShortcuts = (): void => {
    const needle = keysFilter.value.trim().toLowerCase();
    const matched = needle.length === 0
      ? SHORTCUTS
      : SHORTCUTS.filter((s) =>
        s.keys.toLowerCase().includes(needle) || s.what.toLowerCase().includes(needle));
    const fragment = document.createDocumentFragment();
    if (matched.length === 0) {
      const empty = document.createElement("div");
      empty.className = "help-keys-empty";
      empty.textContent = `No shortcuts matching "${keysFilter.value.trim()}".`;
      fragment.appendChild(empty);
    } else {
      for (const shortcut of matched) {
        const term = document.createElement("dt");
        const kbd = document.createElement("kbd");
        kbd.textContent = shortcut.keys;
        term.appendChild(kbd);

        const detail = document.createElement("dd");
        detail.textContent = shortcut.what;
        fragment.append(term, detail);
      }
    }
    keys.replaceChildren(fragment);
  };
  keysFilter.addEventListener("input", renderShortcuts);
  keysFilter.addEventListener("keydown", (event) => {
    if (event.key === "Escape" && keysFilter.value.length > 0) {
      event.preventDefault();
      keysFilter.value = "";
      renderShortcuts();
    }
  });
  renderShortcuts();

  const foot = document.createElement("div");
  foot.id = "help-foot";

  // Rendered as text rather than an anchor: the page runs under a policy that forbids navigating
  // anywhere, so a link would look like a link and do nothing when pressed.
  const repo = document.createElement("span");
  repo.className = "help-repo";
  repo.textContent = REPOSITORY;

  const copyDiag = document.createElement("button");
  copyDiag.type = "button";
  copyDiag.className = "help-copy";
  copyDiag.textContent = uiT("ui.vbide.help.copyDiagnostics");
  copyDiag.title = uiT("ui.vbide.help.copyDiagnostics");
  copyDiag.addEventListener("click", () => {
    const lines = [
      `xlide ${__XLIDE_VERSION__} (build ${__XLIDE_BUILD_NUMBER__})`,
      `Built: ${__XLIDE_BUILD__}`,
      ...(installPath ? [`Loaded from: ${installPath}`] : []),
      `Updates: ${updateStatus.textContent ?? "unknown"}`,
    ];
    void navigator.clipboard?.writeText(lines.join("\n")).then(
      () => {
        copyDiag.textContent = uiT("ui.vbide.sponsor.copied");
        window.setTimeout(() => (copyDiag.textContent = uiT("ui.vbide.help.copyDiagnostics")), 1200);
      },
      () => {
        copyDiag.textContent = "Press Ctrl+C";
      },
    );
  });

  const copy = document.createElement("button");
  copy.type = "button";
  copy.className = "help-copy";
  copy.textContent = uiT("ui.vbide.sponsor.copy");
  copy.title = uiT("ui.vbide.sponsor.copy");
  copy.addEventListener("click", () => {
    void navigator.clipboard?.writeText(REPOSITORY).then(
      () => {
        copy.textContent = uiT("ui.vbide.sponsor.copied");
        window.setTimeout(() => (copy.textContent = uiT("ui.vbide.sponsor.copy")), 1200);
      },
      () => {
        copy.textContent = "Press Ctrl+C";
      },
    );
  });

  foot.append(repo, copyDiag, copy);

  card.append(head, blurb, facts, keysTitle, keysFilter, keys, foot);
  close.addEventListener("click", dismiss);
  close.focus();
}
