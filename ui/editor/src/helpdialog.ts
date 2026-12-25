/**
 * The About dialog: what this is, which build is running, and where to go next.
 *
 * The version matters more than it looks. Every question that starts "it used to work" is really
 * a question about which build is loaded, and a surface that cannot answer that makes the person
 * asking go and read a registry key.
 */

import { buildAiHelpContext } from "./aihelp.js";
import { getActiveUiLanguage, uiT } from "./i18n.js";
import "./i18nCatalog.js";
import { openModal } from "./modal.js";
import { currentSettings } from "./settings.js";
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
    into.textContent = uiT("ui.vbide.help.notReported");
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

interface HelpDialogOptions {
  openHotkeys?: () => void;
}

/**
 * Opens the dialog. One at a time, like the others: opening while open focuses what is there
 * rather than stacking a second card nobody asked for.
 */
export function openHelpDialog(closed?: () => void, options?: HelpDialogOptions): void {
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

  if (options?.openHotkeys) {
    const keysTerm = document.createElement("dt");
    keysTerm.textContent = uiT("ui.vbide.help.keysTitle");
    const keysDetail = document.createElement("dd");
    const openKeysBtn = document.createElement("button");
    openKeysBtn.type = "button";
    openKeysBtn.id = "help-open-hotkeys";
    openKeysBtn.className = "help-copy";
    openKeysBtn.textContent = uiT("ui.vbide.hotkeys.openFromAbout");
    openKeysBtn.addEventListener("click", () => {
      handingOff = true;
      dismiss();
      options.openHotkeys?.();
    });
    keysDetail.appendChild(openKeysBtn);
    facts.append(keysTerm, keysDetail);
  }

  const aiTerm = document.createElement("dt");
  aiTerm.textContent = uiT("ui.vbide.help.aiHelpTitle");
  const aiDetail = document.createElement("dd");
  const copyAiBtn = document.createElement("button");
  copyAiBtn.type = "button";
  copyAiBtn.id = "help-copy-ai-context";
  copyAiBtn.className = "help-copy";
  copyAiBtn.textContent = uiT("ui.vbide.help.copyAiContext");
  copyAiBtn.addEventListener("click", () => {
    const prompt = buildAiHelpContext({
      version: __XLIDE_VERSION__,
      buildNumber: __XLIDE_BUILD_NUMBER__,
      uiLanguage: getActiveUiLanguage(),
      settings: currentSettings(),
    });
    void navigator.clipboard?.writeText(prompt).then(
      () => {
        copyAiBtn.textContent = uiT("ui.vbide.sponsor.copied");
        window.setTimeout(() => (copyAiBtn.textContent = uiT("ui.vbide.help.copyAiContext")), 1200);
      },
      () => {
        copyAiBtn.textContent = uiT("ui.vbide.help.pressCtrlC");
      },
    );
  });
  aiDetail.appendChild(copyAiBtn);
  facts.append(aiTerm, aiDetail);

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
        window.setTimeout(
          () => (copyDiag.textContent = uiT("ui.vbide.help.copyDiagnostics")),
          1200,
        );
      },
      () => {
        copyDiag.textContent = uiT("ui.vbide.help.pressCtrlC");
      },
    );
  });

  const copy = document.createElement("button");
  copy.type = "button";
  copy.className = "help-copy";
  copy.textContent = uiT("ui.vbide.sponsor.copy");
  copy.addEventListener("click", () => {
    void navigator.clipboard?.writeText(REPOSITORY).then(
      () => {
        copy.textContent = uiT("ui.vbide.sponsor.copied");
        window.setTimeout(() => (copy.textContent = uiT("ui.vbide.sponsor.copy")), 1200);
      },
      () => {
        copy.textContent = uiT("ui.vbide.help.pressCtrlC");
      },
    );
  });

  foot.append(repo, copyDiag, copy);

  card.append(head, blurb, facts, foot);
  close.addEventListener("click", dismiss);
  close.focus();
}
