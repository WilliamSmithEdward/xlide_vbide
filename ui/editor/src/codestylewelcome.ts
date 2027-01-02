/*
 * Startup Code Style Welcome modal (#570).
 *
 * Introduces the new Code Style toolbar button, presets/custom presets, interactive preview
 * slides, and Auto-Style / Import-Export workflow. Plays cleanly inside the sequential
 * Startup Welcome Queue alongside the Language Welcome popup without stacking backdrops.
 */

import { getActiveUiLanguage, textDirectionForLanguage, uiT } from "./i18n.js";
import "./i18nCatalog.js";
import { createModalCloseButton, focusExistingModal, openModal } from "./modal.js";
import { currentSettings } from "./settings.js";
import type { WelcomeStepIndicator } from "./welcomequeue.js";

export interface CodeStyleWelcomeHandlers {
  updateDismissed(dontShowAgain: boolean): void;
  openCodeStyle(onClosed?: () => void): void;
  closed?: () => void;
}

export interface CodeStyleWelcomeOptions {
  /** Whether to render the "Don't show this again" checkbox (defaults to true). */
  showDontShowAgain?: boolean;
  /** Optional step counter shown in the header when 2+ startup popups are queued. */
  step?: WelcomeStepIndicator;
}

export interface CodeStyleWelcomeSnapshot {
  open: boolean;
  dir: string;
  title: string;
  stepText: string | null;
  dontShowAgainVisible: boolean;
  dontShowAgainChecked: boolean;
  highlightCount: number;
  v2Note: string;
}

export function codeStyleWelcomeSnapshot(): CodeStyleWelcomeSnapshot | null {
  const card = document.getElementById("codestyle-welcome-card");
  if (!card) {
    return null;
  }
  const title = document.getElementById("codestyle-welcome-title");
  const stepBadge = document.getElementById("codestyle-welcome-step");
  const checkbox = document.getElementById("codestyle-welcome-dismiss") as HTMLInputElement | null;
  const highlights = card.querySelectorAll(".codestyle-welcome-item");
  const v2NoteEl = document.getElementById("codestyle-welcome-v2-note");
  return {
    open: true,
    dir: card.getAttribute("dir") ?? "ltr",
    title: title?.textContent ?? "",
    stepText: stepBadge?.textContent ?? null,
    dontShowAgainVisible: checkbox !== null,
    dontShowAgainChecked: checkbox?.checked ?? false,
    highlightCount: highlights.length,
    v2Note: v2NoteEl?.textContent ?? "",
  };
}

interface HighlightSpec {
  readonly icon: string;
  readonly titleKey: string;
  readonly descKey: string;
}

const HIGHLIGHTS: readonly HighlightSpec[] = [
  {
    icon: "symbol-ruler",
    titleKey: "ui.vbide.codestyle.welcome.toolbarTitle",
    descKey: "ui.vbide.codestyle.welcome.toolbarDesc",
  },
  {
    icon: "layers",
    titleKey: "ui.vbide.codestyle.welcome.presetsTitle",
    descKey: "ui.vbide.codestyle.welcome.presetsDesc",
  },
  {
    icon: "eye",
    titleKey: "ui.vbide.codestyle.welcome.slidesTitle",
    descKey: "ui.vbide.codestyle.welcome.slidesDesc",
  },
  {
    icon: "json",
    titleKey: "ui.vbide.codestyle.welcome.autoTitle",
    descKey: "ui.vbide.codestyle.welcome.autoDesc",
  },
];

export function openCodeStyleWelcomeDialog(
  handlers: CodeStyleWelcomeHandlers,
  options?: CodeStyleWelcomeOptions,
): void {
  if (focusExistingModal("codestyle-welcome-backdrop", "#codestyle-welcome-open")) {
    return;
  }

  const settings = currentSettings();
  const showDontShowAgain = options?.showDontShowAgain ?? true;
  const initialDismissed = settings.codeStyleWelcomeDismissed;
  const step = options?.step;
  const lang = getActiveUiLanguage();
  const dir = textDirectionForLanguage(lang);

  let openingCodeStyle = false;
  let checkboxEl: HTMLInputElement | null = null;

  const persistDismissIfChanged = (): void => {
    if (checkboxEl && checkboxEl.checked !== currentSettings().codeStyleWelcomeDismissed) {
      handlers.updateDismissed(checkboxEl.checked);
    }
  };

  const titleText = uiT("ui.vbide.codestyle.welcome.title");

  const { card, dismiss } = openModal({
    backdropId: "codestyle-welcome-backdrop",
    cardId: "codestyle-welcome-card",
    label: titleText,
    closed: () => {
      persistDismissIfChanged();
      if (openingCodeStyle) {
        handlers.openCodeStyle(() => handlers.closed?.());
        return;
      }
      handlers.closed?.();
    },
  });

  card.lang = lang;
  card.dir = dir;

  const head = document.createElement("div");
  head.id = "codestyle-welcome-head";
  head.className = "modal-head";

  const icon = document.createElement("span");
  icon.className = "codicon codicon-symbol-ruler codestyle-welcome-icon";
  icon.setAttribute("aria-hidden", "true");

  const title = document.createElement("span");
  title.id = "codestyle-welcome-title";
  title.textContent = titleText;

  head.append(icon, title);

  const headActions = document.createElement("div");
  headActions.className = "welcome-head-actions";

  if (step && step.total > 1) {
    const stepBadge = document.createElement("span");
    stepBadge.id = "codestyle-welcome-step";
    stepBadge.className = "welcome-step-badge";
    stepBadge.textContent = uiT("ui.vbide.welcome.stepOf", {
      current: step.current,
      total: step.total,
    });
    stepBadge.setAttribute(
      "aria-label",
      uiT("ui.vbide.welcome.stepAria", { current: step.current, total: step.total }),
    );
    headActions.appendChild(stepBadge);
  }

  const closeLabel = uiT("ui.vbide.codestyle.welcome.closeButton");
  const closeX = createModalCloseButton({
    id: "codestyle-welcome-close",
    ariaLabel: closeLabel,
    title: uiT("ui.vbide.lang.closeEsc", { close: closeLabel }),
    onClose: () => dismiss(),
  });
  headActions.appendChild(closeX);
  head.appendChild(headActions);

  const banner = document.createElement("div");
  banner.id = "codestyle-welcome-banner";
  banner.className = "codestyle-welcome-banner";
  banner.textContent = uiT("ui.vbide.codestyle.welcome.banner");

  const list = document.createElement("ul");
  list.id = "codestyle-welcome-highlights";
  list.className = "codestyle-welcome-highlights";

  for (const spec of HIGHLIGHTS) {
    const item = document.createElement("li");
    item.className = "codestyle-welcome-item";

    const itemIcon = document.createElement("span");
    itemIcon.className = `codicon codicon-${spec.icon} codestyle-welcome-icon`;
    itemIcon.setAttribute("aria-hidden", "true");

    const itemBody = document.createElement("div");
    itemBody.className = "codestyle-welcome-item-body";

    const itemTitle = document.createElement("div");
    itemTitle.className = "codestyle-welcome-item-title";
    itemTitle.textContent = uiT(spec.titleKey);

    const itemDesc = document.createElement("div");
    itemDesc.className = "codestyle-welcome-item-desc";
    itemDesc.textContent = uiT(spec.descKey);

    itemBody.append(itemTitle, itemDesc);
    item.append(itemIcon, itemBody);
    list.appendChild(item);
  }

  const v2Note = document.createElement("div");
  v2Note.id = "codestyle-welcome-v2-note";
  v2Note.className = "codestyle-welcome-banner";
  v2Note.textContent = uiT("ui.vbide.codestyle.welcome.v2Note");

  let checkboxRow: HTMLLabelElement | null = null;
  if (showDontShowAgain) {
    checkboxRow = document.createElement("label");
    checkboxRow.className = "codestyle-welcome-checkbox";

    const checkbox = document.createElement("input");
    checkbox.type = "checkbox";
    checkbox.id = "codestyle-welcome-dismiss";
    checkbox.checked = initialDismissed;
    checkboxEl = checkbox;

    const dontShowLabel = document.createElement("span");
    dontShowLabel.id = "codestyle-welcome-dismiss-label";
    dontShowLabel.textContent = uiT("ui.vbide.codestyle.welcome.dontShowAgain");
    checkboxRow.append(checkbox, dontShowLabel);
  }

  const buttons = document.createElement("div");
  buttons.className = "modal-buttons codestyle-welcome-buttons";

  const openButton = document.createElement("button");
  openButton.type = "button";
  openButton.id = "codestyle-welcome-open";
  openButton.className = "modal-button primary";
  openButton.textContent = uiT("ui.vbide.codestyle.welcome.openButton");
  openButton.addEventListener("click", () => {
    openingCodeStyle = true;
    dismiss();
  });

  const closeButton = document.createElement("button");
  closeButton.type = "button";
  closeButton.id = "codestyle-welcome-close-btn";
  closeButton.className = "modal-button";
  closeButton.textContent = closeLabel;
  closeButton.addEventListener("click", () => dismiss());

  buttons.append(openButton, closeButton);

  card.append(head, banner, list, v2Note);
  if (checkboxRow) {
    card.appendChild(checkboxRow);
  }
  card.appendChild(buttons);

  openButton.focus();
}
